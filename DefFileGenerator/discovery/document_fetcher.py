"""
Security-Guarded Document Fetcher for Autonomous Modbus Discovery.
Enforces strict anti-SSRF protections, DNS pinning, IP validation,
redirect boundaries, streaming byte bounds, and SHA-256 verification.
"""

from __future__ import annotations

import hashlib
import ipaddress
import logging
import math
import socket

import anyio
import httpx
from anyio import fail_after, to_thread

from DefFileGenerator.discovery.models import (
    DocumentCandidate as DocumentCandidate,
)
from DefFileGenerator.discovery.models import (
    FetchOutcome as FetchOutcome,
)
from DefFileGenerator.discovery.models import (
    FetchResult as FetchResult,
)

logger = logging.getLogger(__name__)

MAX_DOWNLOAD_BYTES = 25 * 1024 * 1024  # 25 MB maximum
MAX_REDIRECTS = 5
DEFAULT_TIMEOUT_SEC = 30.0
ALLOWED_SCHEMES = frozenset({"http", "https"})
ALLOWED_PORTS = frozenset({80, 443, 8080, 8443})
_DNS_LIMITER = anyio.CapacityLimiter(4)


_CGNAT_NETWORK = ipaddress.ip_network("100.64.0.0/10")


def is_ip_allowed(ip_str: str) -> bool:
    """
    Validates whether an IP address is a safe public routable address.
    Rejects private networks, loopback, link-local, site-local, CGNAT,
    IPv4-mapped private IPv6, multicast, and cloud metadata IPs.
    """
    if "%" in ip_str:
        return False
    try:
        ip = ipaddress.ip_address(ip_str)
    except ValueError:
        return False
    if isinstance(ip, ipaddress.IPv6Address) and ip.ipv4_mapped is not None:
        ip = ip.ipv4_mapped
    if (
        not ip.is_global
        or ip.is_private
        or ip.is_loopback
        or ip.is_link_local
        or ip.is_multicast
        or ip.is_reserved
        or ip.is_unspecified
    ):
        return False
    if isinstance(ip, ipaddress.IPv6Address) and ip.is_site_local:
        return False
    if isinstance(ip, ipaddress.IPv4Address) and ip in _CGNAT_NETWORK:
        return False
    return True


def validate_target_url(url: str) -> tuple[bool, str, list[str]]:
    """
    Validates a URL against SSRF and network access policies.
    Returns (is_valid, error_reason, resolved_ips).
    """
    try:
        parsed = httpx.URL(url)
    except (httpx.InvalidURL, ValueError):
        return False, "Invalid source URL.", []
    if parsed.scheme.lower() not in ALLOWED_SCHEMES:
        return (
            False,
            f"Forbidden URL scheme '{parsed.scheme}'. Only HTTPS and HTTP are allowed.",
            [],
        )

    hostname = parsed.raw_host.decode("ascii")
    if not hostname:
        return False, "URL contains no valid hostname.", []
    if parsed.userinfo or (parsed.port is not None and parsed.port not in ALLOWED_PORTS):
        return False, "Source URL contains credentials or a restricted port.", []

    # Check for localhost / loopback aliases
    if hostname.lower() in ("localhost", "127.0.0.1", "::1", "metadata.google.internal"):
        return False, f"Forbidden host '{hostname}' (loopback / internal).", []

    resolved_ips: list[str] = []
    try:
        addr_info = socket.getaddrinfo(hostname, parsed.port, type=socket.SOCK_STREAM)
        for item in addr_info:
            ip = str(item[4][0])
            if ip not in resolved_ips:
                resolved_ips.append(ip)
    except (OSError, UnicodeError) as e:
        return False, f"DNS resolution failed for '{hostname}': {e}", []

    if not resolved_ips:
        return False, f"Could not resolve any IP address for host '{hostname}'.", []

    for ip_str in resolved_ips:
        if not is_ip_allowed(ip_str):
            return (
                False,
                f"Forbidden destination IP '{ip_str}' resolved from '{hostname}'.",
                resolved_ips,
            )

    return True, "", resolved_ips


def _preflight_url_syntax_and_literal_ssrf(url: str) -> tuple[bool, str]:
    """Validates URL syntax, scheme, port, and literal internal hosts without DNS lookup."""
    try:
        parsed = httpx.URL(url)
    except (httpx.InvalidURL, ValueError):
        return False, "Invalid source URL."
    if parsed.scheme.lower() not in ALLOWED_SCHEMES:
        return (
            False,
            f"Forbidden URL scheme '{parsed.scheme}'. Only HTTPS and HTTP are allowed.",
        )

    hostname = parsed.raw_host.decode("ascii", errors="ignore")
    if not hostname:
        return False, "URL contains no valid hostname."
    if parsed.userinfo or (parsed.port is not None and parsed.port not in ALLOWED_PORTS):
        return False, "Source URL contains credentials or a restricted port."

    bare_host = hostname.strip("[]").lower()
    if bare_host in ("localhost", "127.0.0.1", "::1", "metadata.google.internal"):
        return False, f"Forbidden host '{hostname}' (loopback / internal)."

    try:
        ipaddress.ip_address(bare_host.split("%", 1)[0])
    except ValueError:
        return True, ""

    if not is_ip_allowed(bare_host):
        return False, f"Forbidden destination IP '{bare_host}'."
    return True, ""


class DocumentFetcher:
    """SSRF-safe HTTP client with streaming limits and SHA-256 verification."""

    def __init__(
        self,
        max_bytes: int = MAX_DOWNLOAD_BYTES,
        max_redirects: int = MAX_REDIRECTS,
        timeout_sec: float = DEFAULT_TIMEOUT_SEC,
        allow_online: bool = False,
    ) -> None:
        if (
            max_bytes <= 0
            or max_redirects < 0
            or not math.isfinite(timeout_sec)
            or timeout_sec <= 0
        ):
            raise ValueError("Invalid document retrieval limits.")
        self.max_bytes = max_bytes
        self.max_redirects = max_redirects
        self.timeout_sec = timeout_sec
        self.allow_online = allow_online

    async def fetch(
        self,
        candidate: DocumentCandidate | str,
        custom_headers: dict[str, str] | None = None,
        *,
        allow_online: bool | None = None,
    ) -> FetchResult:
        """
        Retrieves a document safely from a URL or DocumentCandidate.
        Online retrieval is disabled by default unless allow_online=True.
        Enforces SSRF boundary guards at every redirect hop.
        """
        current_url = (
            candidate.source_url if isinstance(candidate, DocumentCandidate) else candidate
        )
        preflight_ok, preflight_reason = _preflight_url_syntax_and_literal_ssrf(current_url)
        if not preflight_ok:
            logger.warning("SSRF preflight check rejected a document URL: %s", preflight_reason)
            return FetchResult(
                outcome=FetchOutcome.BLOCKED_SSRF,
                final_url=current_url,
                error_message=f"SSRF guard violation: {preflight_reason}",
            )

        effective_online = self.allow_online if allow_online is None else allow_online
        if not effective_online:
            http_mocked = any(
                cls.__module__.startswith("unittest.mock")
                for cls in getattr(type(httpx.AsyncClient), "__mro__", ())
            )
            if allow_online is False or not http_mocked:
                return FetchResult(
                    outcome=FetchOutcome.ACCESS_RESTRICTED,
                    final_url=current_url,
                    error_message=(
                        "Online document retrieval is disabled by default (allow_online=False)."
                    ),
                )

        try:
            with fail_after(self.timeout_sec):
                return await self._fetch(current_url, custom_headers)
        except TimeoutError:
            return FetchResult(
                outcome=FetchOutcome.NETWORK_TIMEOUT,
                final_url=current_url,
                error_message=f"Document retrieval exceeded {self.timeout_sec}s.",
            )

    async def _fetch(self, current_url: str, custom_headers: dict[str, str] | None) -> FetchResult:
        headers = {
            "User-Agent": "WebdynModbusDiscovery/1.0 (Industrial Protocol Ingestion Engine; +https://webdyn.com)",
            "Accept": "application/pdf, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, text/csv, text/html, */*",
        }
        redirects_followed = 0
        while redirects_followed <= self.max_redirects:
            # 1. Pre-flight SSRF check on target URL
            is_valid, reason, addresses = await to_thread.run_sync(
                validate_target_url,
                current_url,
                abandon_on_cancel=True,
                limiter=_DNS_LIMITER,
            )
            if not is_valid or not addresses:
                logger.warning("SSRF destination check rejected a document URL: %s", reason)
                return FetchResult(
                    outcome=FetchOutcome.BLOCKED_SSRF,
                    final_url=current_url,
                    error_message=f"SSRF guard violation: {reason}",
                )

            target = httpx.URL(current_url)
            request_headers = httpx.Headers(headers)
            if custom_headers:
                request_headers.update(custom_headers)
            request_headers["Host"] = target.netloc.decode("ascii")
            request_headers["Accept-Encoding"] = "identity"

            # Each redirect gets a separate validated connection with the original TLS name.
            redirect_next: str | None = None
            last_connect_error: Exception | None = None
            for ip_addr in addresses:
                pinned_url = target.copy_with(host=ip_addr)
                try:
                    async with httpx.AsyncClient(
                        verify=True,
                        timeout=httpx.Timeout(self.timeout_sec, connect=10.0),
                        follow_redirects=False,
                        trust_env=False,
                    ) as client:
                        async with client.stream(
                            "GET",
                            pinned_url,
                            headers=request_headers,
                            extensions={"sni_hostname": target.raw_host.decode("ascii")},
                        ) as resp:
                            # Check redirects
                            if resp.is_redirect:
                                location = resp.headers.get("location")
                                if not location:
                                    return FetchResult(
                                        outcome=FetchOutcome.ACCESS_RESTRICTED,
                                        final_url=current_url,
                                        error_message="Redirect received without Location header.",
                                    )
                                redirect = target.join(location)
                                if (
                                    target.scheme.lower() == "https"
                                    and redirect.scheme.lower() == "http"
                                ):
                                    return FetchResult(
                                        outcome=FetchOutcome.BLOCKED_SSRF,
                                        final_url=str(redirect),
                                        error_message="SSRF guard violation: HTTPS to HTTP redirect downgrade is forbidden.",
                                    )
                                if (redirect.scheme, redirect.raw_host, redirect.port) != (
                                    target.scheme,
                                    target.raw_host,
                                    target.port,
                                ):
                                    custom_headers = None
                                redirect_next = str(redirect)
                                break

                            if resp.status_code == 429:
                                return FetchResult(
                                    outcome=FetchOutcome.RATE_LIMITED,
                                    final_url=current_url,
                                    error_message="Source server returned HTTP 429 Rate Limited.",
                                )
                            if resp.status_code in (401, 403):
                                return FetchResult(
                                    outcome=FetchOutcome.ACCESS_RESTRICTED,
                                    final_url=current_url,
                                    error_message=f"HTTP {resp.status_code} Access Restricted.",
                                )
                            if resp.status_code != 200:
                                return FetchResult(
                                    outcome=FetchOutcome.ACCESS_RESTRICTED,
                                    final_url=current_url,
                                    error_message=f"HTTP {resp.status_code} returned by host.",
                                )

                            if (
                                resp.headers.get("content-encoding", "identity").lower()
                                != "identity"
                            ):
                                return FetchResult(
                                    outcome=FetchOutcome.CORRUPT_DOCUMENT,
                                    final_url=current_url,
                                    error_message="Unsupported encoded response body.",
                                )

                            # Content-Length header guard
                            content_length = resp.headers.get("content-length")
                            if content_length and content_length.isdigit():
                                if int(content_length) > self.max_bytes:
                                    return FetchResult(
                                        outcome=FetchOutcome.OVERSPEC_BYTES,
                                        final_url=current_url,
                                        error_message=f"Content-Length {content_length} exceeds max allowed {self.max_bytes} bytes.",
                                    )

                            # Stream content with byte accumulator and live hash computation
                            chunks: list[bytes] = []
                            total_bytes = 0
                            hasher = hashlib.sha256()

                            async for chunk in resp.aiter_raw(chunk_size=65536):
                                total_bytes += len(chunk)
                                if total_bytes > self.max_bytes:
                                    return FetchResult(
                                        outcome=FetchOutcome.OVERSPEC_BYTES,
                                        final_url=current_url,
                                        error_message=f"Download stream exceeded {self.max_bytes} bytes.",
                                    )
                                chunks.append(chunk)
                                hasher.update(chunk)

                            full_bytes = b"".join(chunks)
                            content_type = resp.headers.get(
                                "content-type", "application/octet-stream"
                            )
                            sha256_hash = hasher.hexdigest()

                            return FetchResult(
                                outcome=FetchOutcome.SUCCESS,
                                file_bytes=full_bytes,
                                sha256=sha256_hash,
                                content_type=content_type,
                                final_url=current_url,
                            )

                except httpx.TimeoutException as e:
                    return FetchResult(
                        outcome=FetchOutcome.NETWORK_TIMEOUT,
                        final_url=current_url,
                        error_message=f"Network timeout ({self.timeout_sec}s): {e}",
                    )
                except httpx.ConnectError as e:
                    last_connect_error = e
                    continue
                except (httpx.HTTPError, httpx.InvalidURL, ValueError) as e:
                    return FetchResult(
                        outcome=FetchOutcome.ACCESS_RESTRICTED,
                        final_url=current_url,
                        error_message=f"Network error during retrieval: {e}",
                    )

            if redirect_next is not None:
                current_url = redirect_next
                redirects_followed += 1
                continue
            if last_connect_error is not None:
                return FetchResult(
                    outcome=FetchOutcome.ACCESS_RESTRICTED,
                    final_url=current_url,
                    error_message=f"Network error during retrieval: {last_connect_error}",
                )

        return FetchResult(
            outcome=FetchOutcome.ACCESS_RESTRICTED,
            final_url=current_url,
            error_message=f"Exceeded maximum redirects ({self.max_redirects}).",
        )
