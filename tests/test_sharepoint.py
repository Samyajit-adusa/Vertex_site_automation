import os
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from urllib.parse import unquote

import httpx
from openpyxl import Workbook

from automation.sharepoint import FOLDER_PATH, excel_values_match, upload_reports, upload_run_files


class SharePointTests(TestCase):
    def test_excel_value_verification_ignores_package_metadata(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "report.xlsx"
            workbook = Workbook()
            workbook.active.append(["Status", "Rate"])
            workbook.active.append(["OK", 0.0625])
            workbook.save(path)
            workbook.close()
            workbook = Workbook()
            workbook.active.append(["Status", "Rate"])
            workbook.active.append(["OK", 0.0625])
            workbook.properties.creator = "SharePoint metadata normalization"
            from io import BytesIO
            remote = BytesIO()
            workbook.save(remote)
            workbook.close()
            self.assertTrue(excel_values_match(path, remote.getvalue()))

    def test_excel_value_verification_rejects_changed_cell(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "report.xlsx"
            workbook = Workbook()
            workbook.active.append(["Status", "Rate"])
            workbook.active.append(["OK", 0.0625])
            workbook.save(path)
            workbook.close()
            workbook = Workbook()
            workbook.active.append(["Status", "Rate"])
            workbook.active.append(["OK", 0.07])
            from io import BytesIO
            remote = BytesIO()
            workbook.save(remote)
            workbook.close()
            self.assertFalse(excel_values_match(path, remote.getvalue()))

    def test_both_reports_uploaded_and_recorded(self):
        with TemporaryDirectory() as directory:
            reports = [Path(directory) / f"{legacy}_Validated.xlsx" for legacy in ("Ahold", "Delhaize")]
            for report in reports:
                report.write_bytes(b"report content")
            manifest = {"files": [{"comparison": {"reports": [str(report)]}} for report in reports]}
            uploads = []
            def handler(request):
                if request.url.host == "login.microsoftonline.com":
                    return httpx.Response(200, json={"access_token": "test-token"})
                self.assertEqual(request.headers["Authorization"], "Bearer test-token")
                if request.method == "PUT":
                    uploads.append(request.url.path)
                    self.assertEqual(request.content, b"report content")
                    return httpx.Response(201, json={"id": str(len(uploads)), "size": len(request.content), "webUrl": "https://test/report"})
                if request.url.path.endswith("/drive"):
                    return httpx.Response(200, json={"id": "drive"})
                if "/root:/" in request.url.path:
                    self.assertIn("General/03 - Executing/01 - QA/Automation", request.url.path)
                    return httpx.Response(200, json={"id": "folder", "folder": {}})
                return httpx.Response(200, json={"id": "site"})
            with patch.dict(os.environ, TENANT_ID="tenant", CLIENT_ID="client", CLIENT_SECRET="fixture-secret"):
                with httpx.Client(transport=httpx.MockTransport(handler)) as client:
                    state = upload_reports(manifest, client)
            self.assertEqual(state["status"], "SUCCESS")
            self.assertEqual(len(state["files"]), 2)
            self.assertEqual(len(uploads), 2)

    def test_run_files_use_category_folders_and_shared_timestamp(self):
        with TemporaryDirectory() as directory:
            files = {}
            for category in ("input", "output", "results"):
                path = Path(directory) / f"{category}.xlsx"
                path.write_bytes(f"{category} workbook".encode())
                files[category] = [{"path": path, "product_class_code": "1001005", "legacy": "Ahold"}]
            folders = {FOLDER_PATH: {"id": "base", "folder": {}}}
            paths_by_id = {"base": FOLDER_PATH}
            uploads = []

            def handler(request):
                if request.url.host == "login.microsoftonline.com":
                    return httpx.Response(200, json={"access_token": "test-token"})
                if request.url.path.endswith("/drive"):
                    return httpx.Response(200, json={"id": "drive"})
                if request.method == "GET" and "/root:/" in request.url.path:
                    path = unquote(request.url.path.split("/root:/", 1)[1])
                    if path in folders:
                        return httpx.Response(200, json=folders[path])
                    return httpx.Response(404, json={"error": "not found"})
                if request.method == "POST" and request.url.path.endswith("/children"):
                    parent_id = request.url.path.split("/items/", 1)[1].split("/children", 1)[0]
                    body = json.loads(request.content)
                    path = f"{paths_by_id[parent_id]}/{body['name']}"
                    folder_id = f"folder-{len(folders)}"
                    folders[path] = {"id": folder_id, "folder": {}}
                    paths_by_id[folder_id] = path
                    return httpx.Response(201, json=folders[path])
                if request.method == "PUT":
                    uploads.append(request.url.path)
                    return httpx.Response(201, json={"id": str(len(uploads)), "size": len(request.content)})
                return httpx.Response(200, json={"id": "site"})

            manifest = {}
            with patch.dict(os.environ, TENANT_ID="tenant", CLIENT_ID="client", CLIENT_SECRET="fixture-secret"):
                with httpx.Client(transport=httpx.MockTransport(handler)) as client:
                    state = upload_run_files(files, "2026_10_12_09_30_45", manifest, client, username="alice")

            self.assertEqual(state["status"], "SUCCESS")
            self.assertEqual([entry["category"] for entry in state["files"]], ["input", "output", "results"])
            self.assertEqual(len(uploads), 3)
            self.assertTrue(any("Dev-ProductClass-input-alice-2026_10_12_09_30_45" in path for path in folders))
            self.assertTrue(any("Dev-ProductClass-results-1001005-Ahold.xlsx" in path for path in uploads))

    def test_auth_failure_does_not_expose_secret(self):
        with TemporaryDirectory() as directory:
            report = Path(directory) / "report.xlsx"
            report.write_bytes(b"test")
            manifest = {"files": [{"comparison": {"reports": [str(report)]}}]}
            with patch.dict(os.environ, TENANT_ID="tenant", CLIENT_ID="client", CLIENT_SECRET="fixture-secret"):
                with httpx.Client(transport=httpx.MockTransport(lambda request: httpx.Response(403))) as client:
                    with self.assertRaises(RuntimeError) as captured:
                        upload_reports(manifest, client)
            self.assertIn("HTTP 403", str(captured.exception))
            self.assertNotIn("fixture-secret", str(captured.exception))
            self.assertTrue(report.exists())

    def test_oauth_error_explains_rejection_without_exposing_credentials(self):
        def handler(request):
            return httpx.Response(400, json={
                "error": "invalid_client",
                "error_description": "The client secret fixture-secret was rejected.",
            })

        with patch.dict(os.environ, TENANT_ID="tenant", CLIENT_ID="client", CLIENT_SECRET="fixture-secret"):
            with httpx.Client(transport=httpx.MockTransport(handler)) as client:
                with self.assertRaises(RuntimeError) as captured:
                    upload_run_files({"input": []}, "2026_10_12_09_30_45", {}, client)
        self.assertIn("invalid_client", str(captured.exception))
        self.assertIn("was rejected", str(captured.exception))
        self.assertNotIn("fixture-secret", str(captured.exception))