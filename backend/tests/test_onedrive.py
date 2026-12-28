import asyncio
import os
import shutil
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import AsyncMock, patch

import httpx
from cryptography.fernet import Fernet
from fastapi.testclient import TestClient
from openpyxl import load_workbook

import main
import onedrive_service as onedrive_module
from invoice_register import INVOICE_SUMMARY_SHEET, add_invoice
from invoice_service import InvoiceAnalysisResult
from onedrive_service import (
    GRAPH_ROOT,
    OneDriveAuthenticationRequired,
    OneDriveService,
    OneDriveUnavailable,
    OneDriveWorkbookConflict,
)
from test_invoice_register import TEMPLATE_PATH, make_invoice, make_png


class FakeHTTPClient:
    def __init__(self, handler, **_kwargs):
        self.handler = handler

    async def __aenter__(self):
        return self

    async def __aexit__(self, _exception_type, _exception, _traceback):
        return None

    async def request(self, method, url, **kwargs):
        return await self.handler(method, url, **kwargs)


class OneDriveTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary_directory.cleanup)
        self.state_path = Path(self.temporary_directory.name) / "credentials.enc"
        self.environment = patch.dict(
            os.environ,
            {
                "MICROSOFT_CLIENT_ID": "test-client-id",
                "MICROSOFT_CLIENT_SECRET": "not-a-real-secret",
                "MICROSOFT_TENANT_ID": "consumers",
                "ONEDRIVE_REDIRECT_URI": "http://localhost:8000/onedrive/callback",
                "ONEDRIVE_FRONTEND_URL": "http://localhost:5173",
                "ONEDRIVE_TOKEN_ENCRYPTION_KEY": Fernet.generate_key().decode(),
                "ONEDRIVE_TOKEN_STORE_PATH": str(self.state_path),
                "ONEDRIVE_LOCK_DIRECTORY": str(
                    Path(self.temporary_directory.name) / "locks"
                ),
            },
            clear=True,
        )
        self.environment.start()
        self.addCleanup(self.environment.stop)
        self.service = OneDriveService()
        with onedrive_module._edit_state() as state:
            state["selected_workbook"] = {
                "drive_id": "drive-existing",
                "item_id": "item-existing",
                "name": "Invoices.xlsx",
                "path": "/Invoices.xlsx",
            }

    def _install_http_handler(self, handler):
        return patch.object(
            onedrive_module.httpx,
            "AsyncClient",
            side_effect=lambda **kwargs: FakeHTTPClient(handler, **kwargs),
        )

    @staticmethod
    def _metadata(etag="tag-1"):
        return {
            "id": "item-existing",
            "name": "Invoices.xlsx",
            "eTag": etag,
            "file": {},
            "parentReference": {
                "driveId": "drive-existing",
                "path": "/drive/root:",
            },
        }

    def _workbook_bytes(self):
        return TEMPLATE_PATH.read_bytes()

    async def test_auth_code_flow_encrypts_token_cache_and_checks_state(self):
        calls = []

        class FakeCache:
            def __init__(self):
                self.serialized = ""
                self.has_state_changed = True

            def deserialize(self, value):
                self.serialized = value

            def serialize(self):
                return self.serialized

        class FakeMsalApp:
            def __init__(self, cache):
                self.cache = cache

            def initiate_auth_code_flow(self, **_kwargs):
                return {"state": "csrf-state", "auth_uri": "https://login.test/auth"}

            def acquire_token_by_auth_code_flow(self, flow, _response):
                calls.append(flow["state"])
                self.cache.serialized = "refresh-token-never-returned-to-browser"
                return {"access_token": "private-access-token"}

            def get_accounts(self):
                return (
                    [{"username": "owner@example.com"}]
                    if self.cache.serialized
                    else []
                )

        with (
            patch.object(onedrive_module.msal, "SerializableTokenCache", FakeCache),
            patch.object(
                onedrive_module,
                "_make_msal_app",
                side_effect=lambda cache: FakeMsalApp(cache),
            ),
        ):
            authorization_url = self.service.connect_url()
            self.assertEqual(authorization_url, "https://login.test/auth")
            with self.assertRaises(OneDriveAuthenticationRequired):
                self.service.complete_auth({"state": "wrong-state", "code": "fake"})
            self.service.complete_auth({"state": "csrf-state", "code": "fake"})
            status = self.service.status()

        self.assertEqual(calls, ["csrf-state"])
        self.assertTrue(status["connected"])
        self.assertEqual(status["account"], "owner@example.com")
        encrypted_store = self.state_path.read_bytes()
        self.assertNotIn(b"refresh-token-never-returned-to-browser", encrypted_store)
        self.assertNotIn(b"private-access-token", encrypted_store)
        self.assertNotIn(b"private-access-token", authorization_url.encode())

    async def test_disconnect_clears_workbook_selection_and_token_cache(self):
        self.service.disconnect()

        self.assertIsNone(self.service.selected_workbook())
        self.assertFalse(self.service.status()["connected"])

    async def test_access_token_refresh_is_silent_and_persists_rotated_cache(self):
        calls = []

        class FakeCache:
            def __init__(self):
                self.serialized = ""
                self.has_state_changed = False

            def deserialize(self, value):
                self.serialized = value

            def serialize(self):
                return self.serialized

        class FakeMsalApp:
            def __init__(self, cache):
                self.cache = cache

            def get_accounts(self):
                return [{"username": "owner@example.com"}]

            def acquire_token_silent(self, scopes, account, force_refresh=False):
                calls.append((scopes, account["username"], force_refresh))
                self.cache.serialized = "rotated-refresh-token"
                self.cache.has_state_changed = True
                return {"access_token": "fresh-access-token"}

        with onedrive_module._edit_state() as state:
            state["token_cache"] = "previous-encrypted-cache"
        with (
            patch.object(onedrive_module.msal, "SerializableTokenCache", FakeCache),
            patch.object(
                onedrive_module,
                "_make_msal_app",
                side_effect=lambda cache: FakeMsalApp(cache),
            ),
        ):
            access_token = self.service._access_token()

        self.assertEqual(access_token, "fresh-access-token")
        self.assertEqual(
            calls,
            [(["Files.ReadWrite"], "owner@example.com", False)],
        )
        self.assertNotIn(b"rotated-refresh-token", self.state_path.read_bytes())

    async def test_lists_same_named_workbooks_without_choosing_one(self):
        with onedrive_module._edit_state() as state:
            state["selected_workbook"] = None

        async def handler(method, url, **_kwargs):
            self.assertEqual(method, "GET")
            self.assertEqual(url, f"{GRAPH_ROOT}/me/drive/root/children?$select=id,name,file,folder,parentReference")
            return httpx.Response(
                200,
                json={
                    "value": [
                        {
                            "id": "item-one",
                            "name": "Invoices.xlsx",
                            "file": {},
                            "parentReference": {
                                "driveId": "drive-one",
                                "path": "/drive/root:",
                            },
                        },
                        {
                            "id": "item-two",
                            "name": "Invoices (1).xlsx",
                            "file": {},
                            "parentReference": {
                                "driveId": "drive-one",
                                "path": "/drive/root:/Archive",
                            },
                        },
                    ]
                },
                request=httpx.Request(method, url),
            )

        with (
            patch.object(self.service, "_access_token", return_value="fake-token"),
            self._install_http_handler(handler),
        ):
            results = await self.service.list_workbooks()

        self.assertEqual({item["item_id"] for item in results}, {"item-one", "item-two"})
        self.assertIsNone(self.service.selected_workbook())

    async def test_selection_persists_drive_and_item_ids(self):
        async def handler(method, url, **_kwargs):
            self.assertEqual(method, "GET")
            self.assertIn("/drives/drive-existing/items/item-existing?", url)
            return httpx.Response(
                200,
                json=self._metadata(),
                request=httpx.Request(method, url),
            )

        with (
            patch.object(self.service, "_access_token", return_value="fake-token"),
            self._install_http_handler(handler),
        ):
            selected = await self.service.select_workbook(
                "drive-existing",
                "item-existing",
            )

        self.assertEqual(selected["item_id"], "item-existing")
        self.assertEqual(self.service.selected_workbook(), selected)

    async def test_download_latest_append_and_conditional_upload_target_same_item(self):
        original_bytes = self._workbook_bytes()
        updated_bytes = None
        requests = []
        metadata_calls = 0

        async def handler(method, url, *, headers=None, content=None, **_kwargs):
            nonlocal updated_bytes, metadata_calls
            requests.append((method, url, headers or {}))
            if method == "GET" and url.endswith("?$select=id,name,eTag,parentReference,file"):
                metadata_calls += 1
                return httpx.Response(
                    200,
                    json=self._metadata(),
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url == "https://download.test/content":
                return httpx.Response(
                    200,
                    content=original_bytes,
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url.endswith("/content"):
                return httpx.Response(
                    302,
                    headers={"location": "https://download.test/content"},
                    request=httpx.Request(method, url),
                )
            if method == "POST" and url.endswith("/createUploadSession"):
                self.assertEqual(headers.get("If-Match"), "tag-1")
                return httpx.Response(
                    200,
                    json={"uploadUrl": "https://upload.test/session"},
                    request=httpx.Request(method, url),
                )
            if method == "PUT" and url == "https://upload.test/session":
                self.assertNotIn("Authorization", headers)
                self.assertEqual(headers["Content-Range"], f"bytes 0-{len(content)-1}/{len(content)}")
                updated_bytes = content
                return httpx.Response(
                    201,
                    json={"id": "item-existing", "name": "Invoices.xlsx", "eTag": "tag-2"},
                    request=httpx.Request(method, url),
                )
            self.fail(f"Unexpected Graph request {method} {url}")

        with (
            patch.object(self.service, "_access_token", return_value="fake-token"),
            self._install_http_handler(handler),
        ):
            result = await self.service.add_invoice(make_invoice("REMOTE-001"), "passed")

        self.assertEqual(result.status, "added")
        self.assertEqual(metadata_calls, 2)
        self.assertTrue(
            any(url.endswith("/items/item-existing/content") for _, url, _ in requests)
        )
        self.assertTrue(
            any("/items/item-existing/createUploadSession" in url for _, url, _ in requests)
        )
        self.assertIsNotNone(updated_bytes)
        workbook = load_workbook(BytesIO(updated_bytes))
        try:
            sheet = workbook[INVOICE_SUMMARY_SHEET]
            row = sheet.max_row
            self.assertEqual(sheet.cell(row, 1).value, "REMOTE-001")
            self.assertEqual(workbook["Items detail"].cell(workbook["Items detail"].max_row, 1).value, "REMOTE-001")
            self.assertEqual(workbook["tax details"].cell(workbook["tax details"].max_row, 1).value, "REMOTE-001")
        finally:
            workbook.close()

    async def test_duplicate_is_checked_on_latest_download_without_upload(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            local_path = Path(temp_dir) / "duplicate.xlsx"
            local_path.write_bytes(self._workbook_bytes())
            with patch.dict(os.environ, {"INVOICE_REGISTER_PATH": str(local_path)}):
                add_invoice(make_invoice("REMOTE-DUP"), "passed")
            latest = local_path.read_bytes()
        requests = []

        async def handler(method, url, **_kwargs):
            requests.append((method, url))
            if method == "GET" and url.endswith("?$select=id,name,eTag,parentReference,file"):
                return httpx.Response(
                    200,
                    json=self._metadata(),
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url == "https://download.test/latest":
                return httpx.Response(
                    200,
                    content=latest,
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url.endswith("/content"):
                return httpx.Response(
                    302,
                    headers={"location": "https://download.test/latest"},
                    request=httpx.Request(method, url),
                )
            self.fail("Duplicate check must not start a OneDrive upload.")

        with (
            patch.object(self.service, "_access_token", return_value="fake-token"),
            self._install_http_handler(handler),
        ):
            result = await self.service.add_invoice(make_invoice("REMOTE-DUP"), "passed")

        self.assertEqual(result.status, "duplicate")
        self.assertFalse(any(method == "POST" or method == "PUT" for method, _ in requests))

    async def test_concurrent_same_invoice_adds_once_to_one_drive(self):
        remote_bytes = self._workbook_bytes()
        etag = "tag-1"
        upload_count = 0

        async def handler(method, url, *, headers=None, content=None, **_kwargs):
            nonlocal remote_bytes, etag, upload_count
            if method == "GET" and url.endswith("?$select=id,name,eTag,parentReference,file"):
                return httpx.Response(
                    200,
                    json=self._metadata(etag),
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url == "https://download.test/current":
                return httpx.Response(
                    200,
                    content=remote_bytes,
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url.endswith("/content"):
                return httpx.Response(
                    302,
                    headers={"location": "https://download.test/current"},
                    request=httpx.Request(method, url),
                )
            if method == "POST" and url.endswith("/createUploadSession"):
                self.assertEqual(headers.get("If-Match"), etag)
                return httpx.Response(
                    200,
                    json={"uploadUrl": "https://upload.test/session"},
                    request=httpx.Request(method, url),
                )
            if method == "PUT":
                upload_count += 1
                remote_bytes = content
                etag = f"tag-{upload_count + 1}"
                return httpx.Response(
                    201,
                    json={
                        "id": "item-existing",
                        "name": "Invoices.xlsx",
                        "eTag": etag,
                    },
                    request=httpx.Request(method, url),
                )
            self.fail(f"Unexpected Graph request {method} {url}")

        with (
            patch.object(self.service, "_access_token", return_value="fake-token"),
            self._install_http_handler(handler),
        ):
            results = await asyncio.gather(
                self.service.add_invoice(make_invoice("REMOTE-RACE"), "passed"),
                self.service.add_invoice(make_invoice("REMOTE-RACE"), "passed"),
            )

        self.assertCountEqual([result.status for result in results], ["added", "duplicate"])
        self.assertEqual(upload_count, 1)

    async def test_etag_conflict_prevents_upload(self):
        original_bytes = self._workbook_bytes()
        calls = []

        async def handler(method, url, **_kwargs):
            calls.append((method, url))
            if method == "GET" and url.endswith("?$select=id,name,eTag,parentReference,file"):
                return httpx.Response(
                    200,
                    json=self._metadata(),
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url == "https://download.test/content":
                return httpx.Response(
                    200,
                    content=original_bytes,
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url.endswith("/content"):
                return httpx.Response(
                    302,
                    headers={"location": "https://download.test/content"},
                    request=httpx.Request(method, url),
                )
            if method == "POST" and url.endswith("/createUploadSession"):
                return httpx.Response(
                    412,
                    request=httpx.Request(method, url),
                )
            self.fail("A stale workbook must not upload its bytes.")

        with (
            patch.object(self.service, "_access_token", return_value="fake-token"),
            self._install_http_handler(handler),
        ):
            with self.assertRaises(OneDriveWorkbookConflict):
                await self.service.add_invoice(make_invoice("REMOTE-CONFLICT"), "passed")

        self.assertFalse(any(method == "PUT" for method, _ in calls))

    async def test_expired_auth_and_failed_upload_are_not_reported_as_success(self):
        with patch.object(
            self.service,
            "_access_token",
            side_effect=OneDriveAuthenticationRequired("expired"),
        ):
            with self.assertRaises(OneDriveAuthenticationRequired):
                await self.service.list_workbooks()

        original_bytes = self._workbook_bytes()
        put_attempts = 0

        async def handler(method, url, **_kwargs):
            nonlocal put_attempts
            if method == "GET" and url.endswith("?$select=id,name,eTag,parentReference,file"):
                return httpx.Response(
                    200,
                    json=self._metadata(),
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url == "https://download.test/content":
                return httpx.Response(
                    200,
                    content=original_bytes,
                    request=httpx.Request(method, url),
                )
            if method == "GET" and url.endswith("/content"):
                return httpx.Response(
                    302,
                    headers={"location": "https://download.test/content"},
                    request=httpx.Request(method, url),
                )
            if method == "POST" and url.endswith("/createUploadSession"):
                return httpx.Response(
                    200,
                    json={"uploadUrl": "https://upload.test/session"},
                    request=httpx.Request(method, url),
                )
            if method == "PUT":
                put_attempts += 1
                return httpx.Response(503, request=httpx.Request(method, url))
            self.fail(f"Unexpected Graph request {method} {url}")

        with (
            patch.object(self.service, "_access_token", return_value="fake-token"),
            patch.object(onedrive_module.asyncio, "sleep", new=AsyncMock()),
            self._install_http_handler(handler),
        ):
            with self.assertRaises(OneDriveUnavailable):
                await self.service.add_invoice(make_invoice("REMOTE-FAIL"), "passed")

        self.assertEqual(put_attempts, onedrive_module.MAX_RETRIES)

    async def test_api_exposes_status_and_never_returns_tokens(self):
        with (
            patch.dict(os.environ, {}, clear=True),
            patch.object(main.onedrive_service, "status", return_value={
                "configured": True,
                "connected": True,
                "account": "owner@example.com",
                "workbook": {"name": "Invoices.xlsx", "item_id": "item-secret"},
            }),
        ):
            response = TestClient(main.app).get("/onedrive/status")

        self.assertEqual(response.status_code, 200)
        self.assertNotIn("access_token", response.text)
        self.assertNotIn("refresh_token", response.text)

    async def test_connect_endpoint_requires_manual_app_registration(self):
        with patch.dict(os.environ, {}, clear=True):
            response = TestClient(main.app).get(
                "/onedrive/connect",
                follow_redirects=False,
            )

        self.assertEqual(response.status_code, 503)
        self.assertIn("MICROSOFT_CLIENT_ID", response.json()["detail"])

    async def test_download_endpoint_streams_the_selected_one_drive_workbook(self):
        workbook_bytes = self._workbook_bytes()
        with patch.object(
            main.onedrive_service,
            "download_selected_workbook",
            new=AsyncMock(return_value=(workbook_bytes, "Invoices.xlsx")),
        ):
            response = TestClient(main.app).get("/onedrive/workbook/download")

        self.assertEqual(response.status_code, 200)
        self.assertIn('filename="Invoices.xlsx"', response.headers["content-disposition"])
        downloaded = load_workbook(BytesIO(response.content))
        try:
            self.assertEqual(
                downloaded.sheetnames,
                ["Invoice summary", "Items detail", "tax details"],
            )
        finally:
            downloaded.close()

    async def test_invoice_upload_uses_local_register_without_graph_calls(self):
        analysis = InvoiceAnalysisResult(
            extraction=make_invoice("LOCAL-SYNCED-API"),
            model="gpt-6-luna",
            provider_usage=None,
        )
        with tempfile.TemporaryDirectory() as temp_dir:
            local_path = Path(temp_dir) / "Invoices.xlsx"
            shutil.copy2(TEMPLATE_PATH, local_path)
            with (
                patch.dict(os.environ, {"INVOICE_REGISTER_PATH": str(local_path)}),
                patch(
                    "main.analyze_invoice_file",
                    new=AsyncMock(return_value=analysis),
                ),
                patch(
                    "main.onedrive_service.status",
                    side_effect=AssertionError("Graph status must not be checked"),
                ) as graph_status,
                patch(
                    "main.onedrive_service.add_invoice",
                    new=AsyncMock(
                        side_effect=AssertionError("Graph must not write invoices")
                    ),
                ) as graph_add_invoice,
            ):
                response = TestClient(main.app).post(
                    "/upload-invoice",
                    files={"file": ("invoice.png", make_png(), "image/png")},
                )
            workbook = load_workbook(local_path)
            try:
                sheet = workbook[INVOICE_SUMMARY_SHEET]
                self.assertEqual(sheet.cell(sheet.max_row, 1).value, "LOCAL-SYNCED-API")
            finally:
                workbook.close()

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()["register"]["status"], "added")
        self.assertEqual(response.json()["register"]["storage"], "local")
        graph_status.assert_not_called()
        graph_add_invoice.assert_not_awaited()


if __name__ == "__main__":
    unittest.main()
