"""Security, filename sanitization, and upload-bounding ASGI middleware for Web Studio."""

from __future__ import annotations

import os
import re
from collections.abc import Callable, Coroutine
from typing import Any

from fastapi import HTTPException, Request
from fastapi.responses import JSONResponse, Response
from fastapi.routing import APIRoute
from starlette.datastructures import Headers, MutableHeaders
from starlette.exceptions import HTTPException as StarletteHTTPException
from starlette.formparsers import MultiPartException
from starlette.types import ASGIApp, Message, Receive, Scope, Send

MAX_UPLOAD_BYTES = 10 * 1024 * 1024
UPLOAD_CHUNK_BYTES = 1024 * 1024
MAX_WEB_REGISTERS = 65536
MAX_MULTIPART_OVERHEAD_BYTES = 64 * 1024
MAX_EDIT_BYTES = MAX_WEB_REGISTERS * 512
_INVALID_FILENAME_CHARS = frozenset('<>:"|?*\x00')
_DEVICE_NAME = re.compile(r"(?:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|(?:COM|LPT)[0-9¹²³])", re.I)

UPLOAD_PATHS = frozenset(
    {
        "/api/convert",
        "/api/validate",
        "/api/tag",
        "/api/audit",
        "/api/pillars",
        "/api/discovery/upload",
        "/api/sunspec/evaluate",
    }
)
BATCH_UPLOAD_PATHS = frozenset({"/api/convert/batch"})


def _sanitize_upload_filename(raw_filename: str | None, *, allow_basename: bool = False) -> str:
    """Validate and extract a safe basename free of traversal and OS-illegal characters."""
    if not raw_filename:
        raise HTTPException(status_code=400, detail="Uploaded file must have a filename.")
    normalized = raw_filename.replace("\\", "/").strip()
    safe_filename = normalized.rsplit("/", 1)[-1]
    if (
        not safe_filename
        or (not allow_basename and normalized != safe_filename)
        or safe_filename.endswith((".", " "))
        or len(safe_filename.encode("utf-8")) > 255
        or _DEVICE_NAME.fullmatch(safe_filename.partition(".")[0].rstrip())
        or any(ch in _INVALID_FILENAME_CHARS or ord(ch) < 32 for ch in safe_filename)
    ):
        raise HTTPException(status_code=400, detail="Invalid filename provided.")
    return safe_filename


def _classify_pillar_issues(issues: list[str]) -> dict[str, bool]:
    """Map Apollo 5-Pillar diagnostic messages to structured UI pillar booleans."""
    naming_ok = not any(
        token in iss.lower() for iss in issues for token in ("filename", "prefix", "underscore")
    )
    addressing_ok = not any("address" in iss.lower() for iss in issues)
    fc_ok = not any("function code" in iss.lower() for iss in issues)
    action_ok = not any("action code" in iss.lower() for iss in issues)
    tags_ok = not any("tag" in iss.lower() for iss in issues)
    encoding_ok = not any(
        token in iss.lower()
        for iss in issues
        for token in (
            "bom",
            "utf-8",
            "columns",
            "header",
            "protocol",
            "empty",
            "no register rows",
            "bare lf",
            "double cr",
            "index mismatch",
            "data type",
            "schema",
            "delimiter",
            "unable to read",
        )
    )
    if issues and all((naming_ok, addressing_ok, fc_ok, action_ok, tags_ok, encoding_ok)):
        encoding_ok = False
    return {
        "naming": naming_ok,
        "addressing": addressing_ok,
        "function_codes": fc_ok,
        "action_codes": action_ok,
        "tags": tags_ok,
        "encoding_schema": encoding_ok,
    }


class UploadBodyLimitMiddleware:
    """Limit actual POST bytes before multipart spooling or JSON decoding."""

    def __init__(
        self,
        app: ASGIApp,
        *,
        max_upload_bytes_getter: Callable[[], int] | None = None,
        max_edit_bytes_getter: Callable[[], int] | None = None,
        max_multipart_overhead_bytes_getter: Callable[[], int] | None = None,
    ) -> None:
        self.app = app
        self._max_upload_bytes = max_upload_bytes_getter or (lambda: MAX_UPLOAD_BYTES)
        self._max_edit_bytes = max_edit_bytes_getter or (lambda: MAX_EDIT_BYTES)
        self._max_multipart_overhead_bytes = max_multipart_overhead_bytes_getter or (
            lambda: MAX_MULTIPART_OVERHEAD_BYTES
        )

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope["type"] != "http" or scope["method"] != "POST":
            await self.app(scope, receive, send)
            return

        upload_limit = self._max_upload_bytes()
        maximum = upload_limit
        detail = f"Request exceeds the {maximum} byte limit."
        if scope["path"] in UPLOAD_PATHS or scope["path"] in BATCH_UPLOAD_PATHS:
            maximum = upload_limit + self._max_multipart_overhead_bytes()
            detail = f"Upload request exceeds the {upload_limit // (1024 * 1024)} MiB limit plus bounded multipart metadata."
        elif scope["path"] == "/api/definition/revalidate":
            maximum = self._max_edit_bytes()
            detail = f"Definition exceeds the {maximum} byte limit."
        rejection = JSONResponse(
            status_code=413,
            content={"detail": detail},
        )
        for name, value in scope.get("headers", []):
            if name.lower() == b"content-length":
                try:
                    too_large = int(value) > maximum
                except ValueError:
                    too_large = (
                        False  # The actual-byte limit also covers malformed or absent lengths.
                    )
                if too_large:
                    await rejection(scope, receive, send)
                    return

        total = 0
        exceeded = False

        async def bounded_receive() -> Message:
            nonlocal total, exceeded
            message = await receive()
            if message["type"] == "http.request":
                total += len(message.get("body", b""))
                if total > maximum:
                    exceeded = True
                    # This exception is recognized by all supported Starlette multipart
                    # parsers, which close partial spool files before propagating it.
                    raise MultiPartException("Upload request body exceeds its maximum size.")
            return message

        async def bounded_send(message: Message) -> None:
            if not exceeded:
                await send(message)

        try:
            await self.app(scope, bounded_receive, bounded_send)
        except MultiPartException:
            if not exceeded:
                raise
        if exceeded:
            await rejection(scope, receive, send)


class BrowserSecurityMiddleware:
    """Protect Studio pages and prevent cross-origin browser writes to version history."""

    def __init__(self, app: ASGIApp) -> None:
        self.app = app

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope["type"] != "http":
            await self.app(scope, receive, send)
            return

        async def send_headers(message: Message) -> None:
            if message["type"] == "http.response.start":
                headers = MutableHeaders(scope=message)
                headers["X-Content-Type-Options"] = "nosniff"
                headers["Referrer-Policy"] = "no-referrer"
                headers["X-Frame-Options"] = "DENY"
                policy = (
                    "default-src 'self'; frame-ancestors 'none'; base-uri 'none'; object-src 'none'"
                )
                if scope["path"] in ("/", "/static/index.html"):
                    policy += "; script-src 'self'; style-src 'self' 'unsafe-inline'; connect-src 'self'; img-src 'self' data:; form-action 'self'"
                elif scope["path"] in ("/docs", "/redoc", "/openapi.json"):
                    policy = (
                        "default-src 'self' https://cdn.jsdelivr.net; "
                        "script-src 'self' 'unsafe-inline' https://cdn.jsdelivr.net; "
                        "style-src 'self' 'unsafe-inline' https://cdn.jsdelivr.net; "
                        "img-src 'self' data: https://fastapi.tiangolo.com; "
                        "frame-ancestors 'none'; base-uri 'none'; object-src 'none'"
                    )
                headers["Content-Security-Policy"] = policy
            await send(message)

        if scope["method"] in ("POST", "PUT", "DELETE", "PATCH") and scope["path"].startswith(
            "/api/"
        ):
            headers = Headers(scope=scope)
            origin = headers.get("origin")
            expected = f"{scope['scheme']}://{headers.get('host', '')}"
            raw_allowed = os.environ.get("DEFFILEGEN_CORS_ORIGINS", "").strip()
            allowed_origins = (
                {o.strip() for o in raw_allowed.split(",") if o.strip()} if raw_allowed else set()
            )
            is_allowed_origin = bool(origin and origin in allowed_origins)
            if (origin and origin != expected and not is_allowed_origin) or (
                not is_allowed_origin
                and headers.get("sec-fetch-site")
                in (
                    "cross-site",
                    "same-site",
                )
            ):
                if scope["path"].startswith("/api/versions/"):
                    detail = "Cross-origin version changes are forbidden."
                elif scope["path"] == "/api/discovery/lookup":
                    detail = "Cross-origin discovery lookup requests are forbidden."
                else:
                    detail = "Cross-origin API mutations are forbidden."
                await JSONResponse(
                    status_code=403,
                    content={"detail": detail},
                )(scope, receive, send_headers)
                return
        await self.app(scope, receive, send_headers)


class UploadRoute(APIRoute):
    """Apply file-count limits before FastAPI parses the same cached form."""

    def get_route_handler(self) -> Callable[[Request], Coroutine[Any, Any, Response]]:
        original_handler = super().get_route_handler()

        async def handler(request: Request) -> Response:
            if request.method == "POST" and request.url.path in UPLOAD_PATHS:
                try:
                    await request.form(max_files=1, max_fields=40)
                except StarletteHTTPException as exc:
                    if "Too many files" in str(exc.detail):
                        raise HTTPException(
                            status_code=413, detail="Only one uploaded file is allowed."
                        ) from None
                    raise
            elif request.method == "POST" and request.url.path in BATCH_UPLOAD_PATHS:
                try:
                    await request.form(max_files=20, max_fields=60)
                except StarletteHTTPException as exc:
                    if "Too many files" in str(exc.detail):
                        raise HTTPException(
                            status_code=413,
                            detail="Batch upload exceeds maximum of 20 files.",
                        ) from None
                    raise
            return await original_handler(request)

        return handler


__all__ = [
    "BATCH_UPLOAD_PATHS",
    "BrowserSecurityMiddleware",
    "MAX_EDIT_BYTES",
    "MAX_MULTIPART_OVERHEAD_BYTES",
    "MAX_UPLOAD_BYTES",
    "MAX_WEB_REGISTERS",
    "UPLOAD_CHUNK_BYTES",
    "UPLOAD_PATHS",
    "UploadBodyLimitMiddleware",
    "UploadRoute",
    "_classify_pillar_issues",
    "_sanitize_upload_filename",
]
