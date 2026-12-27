import io
import unittest
from unittest.mock import patch

from fastapi import HTTPException
from fastapi.testclient import TestClient

import web.app as web_app
from web.app import app


class TestWebEdgeCases(unittest.TestCase):
    def setUp(self):
        self.client = TestClient(app)

    def test_upload_exceeds_max_upload_bytes(self):
        # Create bytes larger than MAX_UPLOAD_BYTES (10 MiB)
        oversized_data = b"0" * (web_app.MAX_UPLOAD_BYTES + 1024)
        file_obj = io.BytesIO(oversized_data)
        response = self.client.post(
            "/api/convert",
            files={"file": ("oversized.csv", file_obj, "text/csv")},
        )
        self.assertEqual(response.status_code, 413)
        self.assertIn("exceeds the 10 MiB limit", response.json()["detail"])

    def test_convert_empty_filename(self):
        file_obj = io.BytesIO(b"data")
        response = self.client.post(
            "/api/convert",
            files={"file": ("", file_obj, "text/csv")},
        )
        self.assertIn(response.status_code, (400, 422))

    def test_convert_invalid_dot_filename(self):
        file_obj = io.BytesIO(b"data")
        response = self.client.post(
            "/api/convert",
            files={"file": (".", file_obj, "text/csv")},
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("Invalid filename provided", response.json()["detail"])

    def test_validate_empty_filename(self):
        file_obj = io.BytesIO(b"data")
        response = self.client.post(
            "/api/validate",
            files={"file": ("", file_obj, "text/csv")},
        )
        self.assertIn(response.status_code, (400, 422))

    def test_validate_invalid_dot_filename(self):
        file_obj = io.BytesIO(b"data")
        response = self.client.post(
            "/api/validate",
            files={"file": ("..", file_obj, "text/csv")},
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("Invalid filename provided", response.json()["detail"])

    def test_validate_unsupported_extension(self):
        file_obj = io.BytesIO(b"data")
        response = self.client.post(
            "/api/validate",
            files={"file": ("doc.pdf", file_obj, "application/pdf")},
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("Unsupported file format", response.json()["detail"])

    def test_convert_exceeds_max_web_registers(self):
        csv_content = "Register,Name,Data Type\n40001,Power,U16\n"
        file_obj = io.BytesIO(csv_content.encode("utf-8"))
        fake_mapped = [{"Address": f"{i}", "Name": f"V_{i}", "Type": "U16"} for i in range(65537)]
        with patch(
            "DefFileGenerator.extractor.Extractor.map_and_clean", return_value=iter(fake_mapped)
        ):
            response = self.client.post(
                "/api/convert",
                files={"file": ("large.csv", file_obj, "text/csv")},
            )
            self.assertEqual(response.status_code, 400)
            self.assertIn("exceeding the maximum allowable limit", response.json()["detail"])

    def test_convert_missing_output_file_returns_500(self):
        csv_content = "Register,Name,Data Type\n40001,Power,U16\n"
        file_obj = io.BytesIO(csv_content.encode("utf-8"))
        with patch("web.app.run_generator"):  # No-op so output file is not written
            response = self.client.post(
                "/api/convert",
                files={"file": ("sample.csv", file_obj, "text/csv")},
            )
            self.assertEqual(response.status_code, 500)
            self.assertIn("Failed to generate output CSV definition", response.json()["detail"])

    def test_convert_extraction_exception_returns_400(self):
        file_obj = io.BytesIO(b"dummy data")
        with patch(
            "DefFileGenerator.extractor.Extractor.extract_from_csv",
            side_effect=RuntimeError("Extraction explosion"),
        ):
            response = self.client.post(
                "/api/convert",
                files={"file": ("sample.csv", file_obj, "text/csv")},
            )
            self.assertEqual(response.status_code, 400)
            self.assertIn(
                "Failed to extract registers from uploaded file", response.json()["detail"]
            )

    def test_convert_extraction_httpexception_reraised(self):
        file_obj = io.BytesIO(b"dummy data")
        with patch(
            "DefFileGenerator.extractor.Extractor.extract_from_csv",
            side_effect=HTTPException(status_code=400, detail="Extraction HTTP error"),
        ):
            response = self.client.post(
                "/api/convert",
                files={"file": ("sample.csv", file_obj, "text/csv")},
            )
            self.assertEqual(response.status_code, 400)
            self.assertEqual(response.json()["detail"], "Extraction HTTP error")

    def test_validate_exception_returns_400(self):
        file_obj = io.BytesIO(b"Header\n1;3;40001;U16;;N;t;1;0;V;4\n")
        with patch(
            "DefFileGenerator.def_gen.Generator.validate_csv_detailed",
            side_effect=RuntimeError("Validation crash"),
        ):
            response = self.client.post(
                "/api/validate",
                files={"file": ("sample.csv", file_obj, "text/csv")},
            )
            self.assertEqual(response.status_code, 400)
            self.assertIn("Failed to validate uploaded definition CSV", response.json()["detail"])

    def test_read_root_when_index_html_missing(self):
        orig_exists = web_app.os.path.exists

        def fake_exists(path):
            if str(path).endswith("index.html"):
                return False
            return orig_exists(path)

        with patch("web.app.os.path.exists", side_effect=fake_exists):
            response = self.client.get("/")
            self.assertEqual(response.status_code, 200)
            self.assertEqual(
                response.json(),
                {"message": "WebdynSunPM API server running. Frontend assets not found."},
            )

    def test_web_missing_filename_fastapi_injection(self) -> None:
        csv_content = "Register,Name,Data Type,Unit,Scale,Access\n40001,Active Power,uint16,W,1,R\n"
        file_obj = io.BytesIO(csv_content.encode("utf-8"))
        response = self.client.post(
            "/api/convert",
            files={"file": (None, file_obj, "text/csv")},
            data={"manufacturer": "TestMfg", "model": "TestModel"},
        )
        self.assertIn(response.status_code, [400, 422])

    def test_web_static_files(self) -> None:
        response = self.client.get("/static/app.js")
        self.assertEqual(response.status_code, 200)

    def test_web_health_and_stats(self) -> None:
        from DefFileGenerator import __version__

        response = self.client.get("/api/health")
        self.assertEqual(response.status_code, 200)
        payload = response.json()
        self.assertEqual(payload.get("status"), "ok")
        self.assertEqual(payload.get("version"), __version__)
        stats = payload.get("stats")
        self.assertIsInstance(stats, dict)
        for key in ("production_models", "definitions_models", "total_certified_models"):
            self.assertIn(key, stats)
            self.assertIsInstance(stats[key], int)
            self.assertNotIsInstance(stats[key], bool)
            self.assertGreaterEqual(stats[key], 0)

    def test_web_root_status(self) -> None:
        response = self.client.get("/")
        self.assertIn(response.status_code, [200, 404])

    def test_web_convert_exception_in_generate(self) -> None:
        csv_content = "Register,Name,Data Type,Unit,Scale,Access\n40001,Active Power,uint16,W,1,R\n"
        file_obj = io.BytesIO(csv_content.encode("utf-8"))
        with patch("web.app.run_generator", side_effect=Exception("Test Exception")):
            response = self.client.post(
                "/api/convert",
                files={"file": ("test.csv", file_obj, "text/csv")},
                data={"manufacturer": "TestMfg", "model": "TestModel"},
            )
            self.assertEqual(response.status_code, 400)
            self.assertIn("Core generator processing failed", response.json()["detail"])

    def test_convert_file_exceeds_max_upload_size_patched(self) -> None:
        with patch("web.app.MAX_UPLOAD_BYTES", 20), patch("web.app.UPLOAD_CHUNK_BYTES", 5):
            files = {"file": ("large_file.csv", b"A" * 50, "text/csv")}
            data = {"manufacturer": "Mfg", "model": "Mod"}
            response = self.client.post("/api/convert", files=files, data=data)
            self.assertEqual(response.status_code, 413)
            self.assertIn("exceeds the", response.json()["detail"])

    def test_convert_file_invalid_extension_txt(self) -> None:
        files = {"file": ("foo.txt", b"header\n1", "text/plain")}
        response = self.client.post("/api/convert", files=files)
        self.assertEqual(response.status_code, 400)

    def test_validate_file_txt_content(self) -> None:
        files = {"file": ("test.txt", b"invalid content", "text/plain")}
        response = self.client.post("/api/validate", files=files)
        self.assertEqual(response.status_code, 200)
        res_json = response.json()
        self.assertIn("valid", res_json)

    def test_web_app_read_root_no_index_dir(self) -> None:
        with patch("web.app.static_dir", "/nonexistent_directory_path_12345"):
            response = self.client.get("/")
            self.assertEqual(response.status_code, 200)
            data = response.json()
            self.assertIn("message", data)

    def test_convert_unsupported_extension_exe(self) -> None:
        response = self.client.post(
            "/api/convert",
            files={"file": ("test.exe", b"exe content", "application/octet-stream")},
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("Unsupported file format", response.json()["detail"])

    def test_convert_no_readable_registers_headers_only(self) -> None:
        csv_bytes = b"ColA,ColB\nValA,ValB\n"
        response = self.client.post(
            "/api/convert",
            files={"file": ("empty.csv", csv_bytes, "text/csv")},
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("No valid registers mapped", response.json()["detail"])

    def test_upload_body_limit_middleware_boundary(self) -> None:
        from web.app import UploadBodyLimitMiddleware

        async def dummy_app(scope, receive, send):
            pass

        middleware = UploadBodyLimitMiddleware(dummy_app)
        self.assertIsNotNone(middleware)

    def test_api_convert_filename_sanitization(self) -> None:
        file_content = b"Name,Address,Type\nFreq,50,U16\n"
        response = self.client.post(
            "/api/convert",
            files={"file": ("  ../../../test_file.csv  ", file_content, "text/csv")},
            data={"manufacturer": "TestMfg", "model": "TestModel"},
        )
        self.assertEqual(response.status_code, 200)

    def test_upload_body_limit_invalid_content_length(self) -> None:
        response = self.client.post(
            "/api/convert",
            headers={"Content-Length": "not_an_integer"},
            files={"file": ("test.csv", b"Name,Address\nVoltage,30001\n", "text/csv")},
            data={"manufacturer": "Test", "model": "Model"},
        )
        self.assertIn(response.status_code, (200, 400, 413, 422))

    def test_upload_body_limit_multipart_exception_propagate(self) -> None:
        import asyncio

        from starlette.formparsers import MultiPartException

        from web.app import UploadBodyLimitMiddleware

        async def dummy_app(scope, receive, send):
            raise MultiPartException("Stream truncated unexpectedly")

        middleware = UploadBodyLimitMiddleware(dummy_app)
        scope = {
            "type": "http",
            "method": "POST",
            "path": "/api/convert",
            "headers": [(b"content-length", b"100")],
        }

        async def receive():
            return {"type": "http.request", "body": b"data"}

        async def send(message):
            pass

        with self.assertRaises(MultiPartException):
            asyncio.run(middleware(scope, receive, send))

    def test_upload_route_other_starlette_http_exception(self) -> None:
        import asyncio
        from unittest.mock import MagicMock

        from fastapi import Request
        from fastapi.routing import APIRoute
        from starlette.exceptions import HTTPException as StarletteHTTPException

        from web.app import UploadRoute

        route = UploadRoute("/test", MagicMock())

        async def custom_handler(request):
            raise StarletteHTTPException(status_code=400, detail="Custom bad request")

        async def dummy_receive():
            return {"type": "http.request", "body": b""}

        with patch.object(APIRoute, "get_route_handler", return_value=custom_handler):
            handler = route.get_route_handler()
            request = Request(
                {
                    "type": "http",
                    "method": "POST",
                    "path": "/api/convert",
                    "headers": [
                        (b"content-type", b"multipart/form-data; boundary=----WebKitFormBoundary")
                    ],
                },
                receive=dummy_receive,
            )
            with self.assertRaises(StarletteHTTPException) as ctx:
                asyncio.run(handler(request))
            self.assertEqual(ctx.exception.detail, "Custom bad request")

    def test_save_upload_exceeds_max_bytes_direct(self) -> None:
        import asyncio
        import os
        import tempfile
        from unittest.mock import AsyncMock, MagicMock

        from fastapi import UploadFile

        async def oversized_read(size):
            return b"A" * (web_app.MAX_UPLOAD_BYTES + 1024)

        mock_file = MagicMock(spec=UploadFile)
        mock_file.read = oversized_read
        mock_file.close = AsyncMock()

        with tempfile.TemporaryDirectory() as tmp_dir:
            dest = os.path.join(tmp_dir, "out.bin")
            with self.assertRaises(HTTPException) as ctx:
                asyncio.run(web_app._save_upload(mock_file, dest))
            self.assertEqual(ctx.exception.status_code, 413)

    def test_convert_document_csv_validation_unexpected_exception(self) -> None:
        csv_payload = "Name,Address,Type,RegisterType\nVoltage,30001,U16,Holding\n"
        call_count = 0

        def mock_validate(output_path, *args, **kwargs):
            nonlocal call_count
            call_count += 1
            if call_count > 1:
                raise RuntimeError("Unexpected CSV validation error")
            from DefFileGenerator.def_gen import ValidationReport

            return ValidationReport(is_valid=True, register_count=1, issues=[])

        with patch("web.app.Generator.validate_csv_detailed", side_effect=mock_validate):
            response = self.client.post(
                "/api/convert",
                files={"file": ("test.csv", csv_payload.encode("utf-8"), "text/csv")},
                data={"manufacturer": "Test", "model": "M1"},
            )
            self.assertEqual(response.status_code, 400)
            self.assertIn("Failed to validate generated definition CSV.", response.json()["detail"])

    def test_convert_xml_and_validation_failure_branches(self) -> None:
        from unittest.mock import MagicMock

        xml_data = (
            b"<root><row><Name>V1</Name><Address>30001</Address><Type>U16</Type></row></root>"
        )
        res_xml = self.client.post(
            "/api/convert", files={"file": ("test.xml", xml_data, "application/xml")}
        )
        self.assertIn(res_xml.status_code, (200, 400))

        valid_input = b"Name,Tag,Address,Type,RegisterType\nV1,t1,30001,U16,Holding\n"
        with patch("DefFileGenerator.def_gen.Generator.validate_csv_detailed") as mock_val:
            mock_val.return_value = MagicMock(is_valid=False, register_count=0, issues=[], stats={})
            res_val_fail = self.client.post(
                "/api/convert", files={"file": ("in.csv", valid_input, "text/csv")}
            )
            self.assertEqual(res_val_fail.status_code, 400)

    def test_validate_empty_and_invalid_csv_headers(self) -> None:
        resp_val = self.client.post("/api/validate", files={"file": ("empty.csv", b"", "text/csv")})
        self.assertIn(resp_val.status_code, (200, 400))

        resp_inv = self.client.post(
            "/api/validate",
            files={"file": ("invalid.csv", b"HeaderA,HeaderB\n1,2\n", "text/csv")},
        )
        self.assertEqual(resp_inv.status_code, 200)
        self.assertIn("valid", resp_inv.json())


def test_save_upload_oversized_async() -> None:
    import asyncio
    import os
    import tempfile
    from unittest.mock import AsyncMock

    import pytest

    mock_file = AsyncMock()
    chunk_10mb = b"x" * (10 * 1024 * 1024 + 1)
    mock_file.read.side_effect = [chunk_10mb, b""]
    mock_file.close = AsyncMock()

    with tempfile.TemporaryDirectory() as tmpdir:
        dest = os.path.join(tmpdir, "test.bin")
        with pytest.raises(HTTPException) as exc_info:
            asyncio.run(web_app._save_upload(mock_file, dest))
        assert exc_info.value.status_code == 413


if __name__ == "__main__":
    unittest.main()
