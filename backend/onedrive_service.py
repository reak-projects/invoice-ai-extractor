import asyncio
import fcntl
import json
import os
import tempfile
from contextlib import asynccontextmanager, contextmanager
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from typing import AsyncIterator, Iterator
from urllib.parse import quote, urlparse
from zipfile import BadZipFile

import httpx
import msal
import requests
from cryptography.fernet import Fernet, InvalidToken
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from invoice_models import InvoiceExtraction
from invoice_register import (
    BACKEND_DIR,
    INVOICE_SUMMARY_SHEET,
    InvoiceRegisterResult,
    InvoiceRegisterSchemaError,
    _append_row,
    _identity,
    _invoice_summary_row,
    _is_duplicate,
    _item_row,
    _tax_row,
    _validate_workbook_schema,
)

GRAPH_ROOT = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPES = ["Files.ReadWrite"]
TRANSIENT_STATUSES = {429, 500, 502, 503, 504}
UPLOAD_CHUNK_BYTES = 10 * 1024 * 1024
MAX_RETRIES = 3


class OneDriveError(RuntimeError):
    pass


class OneDriveConfigurationError(OneDriveError):
    pass


class OneDriveAuthenticationRequired(OneDriveError):
    pass


class OneDriveWorkbookNotSelected(OneDriveError):
    pass


class OneDriveWorkbookConflict(OneDriveError):
    pass


class OneDriveUnavailable(OneDriveError):
    pass


class OneDriveGraphError(OneDriveError):
    pass


def _configured_values() -> dict[str, str]:
    return {
        "client_id": os.environ.get("MICROSOFT_CLIENT_ID", "").strip(),
        "client_secret": os.environ.get("MICROSOFT_CLIENT_SECRET", "").strip(),
        "tenant_id": os.environ.get("MICROSOFT_TENANT_ID", "consumers").strip(),
        "redirect_uri": os.environ.get("ONEDRIVE_REDIRECT_URI", "").strip(),
        "frontend_url": os.environ.get(
            "ONEDRIVE_FRONTEND_URL", "http://localhost:5173"
        ).strip(),
        "encryption_key": os.environ.get(
            "ONEDRIVE_TOKEN_ENCRYPTION_KEY", ""
        ).strip(),
    }


def is_configured() -> bool:
    config = _configured_values()
    return all(
        config[key]
        for key in ("client_id", "client_secret", "redirect_uri", "encryption_key")
    )


def _state_path() -> Path:
    configured = os.environ.get("ONEDRIVE_TOKEN_STORE_PATH", "").strip()
    if not configured:
        return BACKEND_DIR / "data" / "onedrive-auth.enc"
    path = Path(configured).expanduser()
    if not path.is_absolute():
        path = BACKEND_DIR / path
    return path.resolve()


def _lock_file(path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)
    lock_path = path.with_name(f"{path.name}.lock")
    descriptor = os.open(lock_path, os.O_CREAT | os.O_RDWR, 0o600)
    lock_file = os.fdopen(descriptor, "a+b")
    fcntl.flock(lock_file.fileno(), fcntl.LOCK_EX)
    return lock_file


def _release_lock(lock_file) -> None:
    fcntl.flock(lock_file.fileno(), fcntl.LOCK_UN)
    lock_file.close()


@contextmanager
def _edit_state() -> Iterator[dict[str, object]]:
    config = _configured_values()
    if not config["encryption_key"]:
        raise OneDriveConfigurationError(
            "Set ONEDRIVE_TOKEN_ENCRYPTION_KEY before enabling OneDrive."
        )
    try:
        cipher = Fernet(config["encryption_key"].encode("ascii"))
    except (ValueError, UnicodeEncodeError) as error:
        raise OneDriveConfigurationError(
            "ONEDRIVE_TOKEN_ENCRYPTION_KEY must be a valid Fernet key."
        ) from error

    path = _state_path()
    try:
        lock_file = _lock_file(path)
    except OSError as error:
        raise OneDriveError(
            "The encrypted OneDrive credential store is unavailable."
        ) from error
    try:
        state: dict[str, object] = {
            "token_cache": None,
            "selected_workbook": None,
            "pending_flows": {},
        }
        if path.exists():
            try:
                raw = cipher.decrypt(path.read_bytes())
                loaded = json.loads(raw)
            except (InvalidToken, json.JSONDecodeError, OSError) as error:
                raise OneDriveError(
                    "The encrypted OneDrive credential store could not be read."
                ) from error
            if not isinstance(loaded, dict):
                raise OneDriveError("The OneDrive credential store is invalid.")
            state.update(loaded)

        original_state = json.dumps(state, separators=(",", ":"))
        yield state

        serialized_state = json.dumps(state, separators=(",", ":"))
        if serialized_state == original_state:
            return
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            encrypted = cipher.encrypt(
                serialized_state.encode("utf-8")
            )
            descriptor, temporary_name = tempfile.mkstemp(
                prefix=f".{path.stem}.",
                suffix=".tmp",
                dir=path.parent,
            )
            temporary_path = Path(temporary_name)
            try:
                os.fchmod(descriptor, 0o600)
                with os.fdopen(descriptor, "wb") as temporary_file:
                    temporary_file.write(encrypted)
                    temporary_file.flush()
                    os.fsync(temporary_file.fileno())
                os.replace(temporary_path, path)
            finally:
                temporary_path.unlink(missing_ok=True)
        except OSError as error:
            raise OneDriveError(
                "The encrypted OneDrive credential store could not be saved."
            ) from error
    finally:
        _release_lock(lock_file)


@contextmanager
def _read_state() -> Iterator[dict[str, object]]:
    with _edit_state() as state:
        yield state


def _make_msal_app(cache: msal.SerializableTokenCache):
    config = _configured_values()
    missing = [
        key
        for key in ("client_id", "client_secret", "redirect_uri")
        if not config[key]
    ]
    if missing:
        raise OneDriveConfigurationError(
            "Configure MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET, and "
            "ONEDRIVE_REDIRECT_URI before connecting OneDrive."
        )
    authority = (
        "https://login.microsoftonline.com/"
        + quote(config["tenant_id"] or "consumers", safe="")
    )
    try:
        return msal.ConfidentialClientApplication(
            client_id=config["client_id"],
            client_credential=config["client_secret"],
            authority=authority,
            token_cache=cache,
        )
    except ValueError as error:
        raise OneDriveConfigurationError(
            "Microsoft application configuration is invalid."
        ) from error


def _cache_from_state(state: dict[str, object]) -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
    serialized = state.get("token_cache")
    if isinstance(serialized, str) and serialized:
        cache.deserialize(serialized)
    return cache


def _account_label(account: dict[str, str] | None) -> str | None:
    if account is None:
        return None
    username = account.get("username")
    return username if isinstance(username, str) else None


def _path_for_item(item: dict[str, object]) -> str:
    parent = item.get("parentReference")
    parent_path = parent.get("path", "") if isinstance(parent, dict) else ""
    prefix = "/drive/root:"
    if isinstance(parent_path, str) and parent_path.startswith(prefix):
        parent_path = parent_path[len(prefix):]
    name = item.get("name")
    return f"{parent_path.rstrip('/')}/{name}" if name else parent_path


class OneDriveService:
    def connect_url(self) -> str:
        config = _configured_values()
        if not is_configured():
            raise OneDriveConfigurationError(
                "Configure MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET, "
                "ONEDRIVE_REDIRECT_URI, and ONEDRIVE_TOKEN_ENCRYPTION_KEY first."
            )
        with _edit_state() as state:
            cache = _cache_from_state(state)
            app = _make_msal_app(cache)
            flow = app.initiate_auth_code_flow(
                scopes=GRAPH_SCOPES,
                redirect_uri=config["redirect_uri"],
            )
            if not flow.get("auth_uri") or not flow.get("state"):
                raise OneDriveError("Microsoft sign-in could not be initiated.")
            pending_flows = state.get("pending_flows")
            if not isinstance(pending_flows, dict):
                pending_flows = {}
            pending_flows[flow["state"]] = flow
            state["pending_flows"] = pending_flows
            return str(flow["auth_uri"])

    def complete_auth(self, auth_response: dict[str, str]) -> None:
        returned_state = auth_response.get("state")
        if not returned_state:
            raise OneDriveAuthenticationRequired("Microsoft sign-in state is missing.")
        failure: str | None = None
        with _edit_state() as state:
            pending_flows = state.get("pending_flows")
            flow = (
                pending_flows.pop(returned_state, None)
                if isinstance(pending_flows, dict)
                else None
            )
            state["pending_flows"] = pending_flows or {}
            if not isinstance(flow, dict):
                failure = "Microsoft sign-in expired or its state did not match."
            elif auth_response.get("error"):
                failure = "Microsoft sign-in was not completed."
            else:
                cache = _cache_from_state(state)
                try:
                    result = _make_msal_app(cache).acquire_token_by_auth_code_flow(
                        flow,
                        auth_response,
                    )
                except ValueError:
                    failure = "Microsoft sign-in state was invalid or expired."
                except requests.RequestException:
                    failure = "Microsoft sign-in is temporarily unavailable."
                else:
                    if not isinstance(result.get("access_token"), str):
                        failure = "Microsoft sign-in did not grant OneDrive access."
                    else:
                        state["token_cache"] = cache.serialize()
                        state["selected_workbook"] = None
        if failure is not None:
            raise OneDriveAuthenticationRequired(failure)

    def disconnect(self) -> None:
        with _edit_state() as state:
            state["token_cache"] = None
            state["selected_workbook"] = None
            state["pending_flows"] = {}

    def status(self) -> dict[str, object]:
        if not is_configured():
            return {
                "configured": False,
                "connected": False,
                "account": None,
                "workbook": None,
            }
        with _read_state() as state:
            cache = _cache_from_state(state)
            accounts = _make_msal_app(cache).get_accounts()
            selected = state.get("selected_workbook")
            return {
                "configured": True,
                "connected": bool(accounts),
                "account": _account_label(accounts[0]) if accounts else None,
                "workbook": selected if isinstance(selected, dict) else None,
            }

    def _access_token(self, *, force_refresh: bool = False) -> str:
        with _edit_state() as state:
            cache = _cache_from_state(state)
            app = _make_msal_app(cache)
            accounts = app.get_accounts()
            if not accounts:
                raise OneDriveAuthenticationRequired(
                    "Connect your Microsoft account before using OneDrive."
                )
            try:
                result = app.acquire_token_silent(
                    GRAPH_SCOPES,
                    account=accounts[0],
                    force_refresh=force_refresh,
                )
            except requests.RequestException as error:
                raise OneDriveUnavailable(
                    "Microsoft sign-in could not refresh its credentials."
                ) from error
            if cache.has_state_changed:
                state["token_cache"] = cache.serialize()
            access_token = result.get("access_token") if result else None
            if not isinstance(access_token, str):
                raise OneDriveAuthenticationRequired(
                    "Microsoft sign-in expired. Connect your account again."
                )
            return access_token

    async def _request(
        self,
        method: str,
        url: str,
        *,
        headers: dict[str, str] | None = None,
        json_body: object | None = None,
        content: bytes | None = None,
        graph_auth: bool = True,
        follow_redirects: bool = False,
    ) -> httpx.Response:
        is_graph = url.startswith(GRAPH_ROOT + "/")
        if graph_auth and not is_graph:
            raise OneDriveError("Refusing to send Microsoft credentials off Graph.")
        refreshed = False
        for attempt in range(MAX_RETRIES):
            request_headers = dict(headers or {})
            if graph_auth:
                token = self._access_token(force_refresh=refreshed)
                request_headers["Authorization"] = f"Bearer {token}"
            try:
                async with httpx.AsyncClient(
                    timeout=60,
                    follow_redirects=follow_redirects,
                ) as client:
                    response = await client.request(
                        method,
                        url,
                        headers=request_headers,
                        json=json_body,
                        content=content,
                    )
            except httpx.TransportError as error:
                if attempt + 1 == MAX_RETRIES:
                    raise OneDriveUnavailable(
                        "Could not reach Microsoft Graph."
                    ) from error
                await asyncio.sleep(0.1 * (attempt + 1))
                continue

            if graph_auth and response.status_code == 401 and not refreshed:
                refreshed = True
                continue
            if response.status_code in TRANSIENT_STATUSES:
                if attempt + 1 == MAX_RETRIES:
                    raise OneDriveUnavailable(
                        "Microsoft OneDrive is temporarily unavailable."
                    )
                await asyncio.sleep(self._retry_delay(response, attempt))
                continue
            return response
        raise OneDriveUnavailable("Microsoft OneDrive is temporarily unavailable.")

    @staticmethod
    def _retry_delay(response: httpx.Response, attempt: int) -> float:
        value = response.headers.get("retry-after")
        if value:
            try:
                return min(max(float(value), 0.0), 5.0)
            except ValueError:
                pass
        return min(0.1 * (2**attempt), 2.0)

    @staticmethod
    def _check_response(response: httpx.Response) -> None:
        if response.status_code == 412:
            raise OneDriveWorkbookConflict(
                "The OneDrive workbook changed during synchronization. "
                "No update was uploaded; retry the invoice."
            )
        if response.status_code == 401:
            raise OneDriveAuthenticationRequired(
                "Microsoft sign-in expired or was revoked. Connect your account again."
            )
        if response.status_code == 403:
            raise OneDriveGraphError(
                "Microsoft denied access to the selected OneDrive workbook. "
                "Check the Files.ReadWrite permission and account access."
            )
        if response.status_code == 404:
            raise OneDriveWorkbookNotSelected(
                "The selected OneDrive workbook is no longer available."
            )
        if response.is_error:
            raise OneDriveGraphError(
                f"Microsoft Graph returned HTTP {response.status_code}."
            )

    async def _graph_json(
        self,
        method: str,
        path_or_url: str,
        *,
        headers: dict[str, str] | None = None,
        json_body: object | None = None,
    ) -> dict[str, object]:
        url = (
            path_or_url
            if path_or_url.startswith(GRAPH_ROOT)
            else f"{GRAPH_ROOT}{path_or_url}"
        )
        response = await self._request(
            method,
            url,
            headers=headers,
            json_body=json_body,
        )
        self._check_response(response)
        try:
            body = response.json()
        except ValueError as error:
            raise OneDriveGraphError(
                "Microsoft Graph returned an invalid response."
            ) from error
        if not isinstance(body, dict):
            raise OneDriveGraphError("Microsoft Graph returned an invalid response.")
        return body

    async def _download_content(self, drive_id: str, item_id: str) -> bytes:
        path = f"/drives/{quote(drive_id, safe='')}/items/{quote(item_id, safe='')}/content"
        response = await self._request("GET", f"{GRAPH_ROOT}{path}")
        if response.status_code in {301, 302, 303, 307, 308}:
            download_url = response.headers.get("location")
            parsed = urlparse(download_url or "")
            if parsed.scheme != "https" or not parsed.netloc:
                raise OneDriveGraphError(
                    "Microsoft Graph returned an invalid workbook download URL."
                )
            response = await self._request(
                "GET",
                download_url,
                graph_auth=False,
                follow_redirects=True,
            )
        self._check_response(response)
        if not response.content:
            raise OneDriveGraphError("The selected OneDrive workbook is empty.")
        return response.content

    async def list_workbooks(self) -> list[dict[str, str]]:
        root = await self._graph_json(
            "GET",
            "/me/drive/root/children?$select=id,name,file,folder,parentReference",
        )
        workbooks: list[dict[str, str]] = []
        pending: list[str] = []
        current_page = root
        visited: set[str] = set()

        while True:
            entries = current_page.get("value", [])
            if not isinstance(entries, list):
                raise OneDriveGraphError("Microsoft Graph returned an invalid file list.")
            for entry in entries:
                if not isinstance(entry, dict):
                    continue
                item_id = entry.get("id")
                name = entry.get("name")
                file_info = entry.get("file")
                folder_info = entry.get("folder")
                parent = entry.get("parentReference")
                drive_id = parent.get("driveId") if isinstance(parent, dict) else None
                if isinstance(folder_info, dict) and isinstance(item_id, str):
                    pending.append(item_id)
                elif (
                    isinstance(item_id, str)
                    and isinstance(drive_id, str)
                    and isinstance(name, str)
                    and name.lower().endswith(".xlsx")
                    and isinstance(file_info, dict)
                ):
                    workbooks.append(
                        {
                            "drive_id": drive_id,
                            "item_id": item_id,
                            "name": name,
                            "path": _path_for_item(entry),
                        }
                    )

            next_link = current_page.get("@odata.nextLink")
            if isinstance(next_link, str):
                parsed = urlparse(next_link)
                if parsed.scheme != "https" or parsed.netloc != "graph.microsoft.com":
                    raise OneDriveGraphError(
                        "Microsoft Graph returned an invalid pagination URL."
                    )
                current_page = await self._graph_json("GET", next_link)
                continue
            if not pending:
                break

            folder_id = pending.pop()
            if folder_id in visited:
                continue
            visited.add(folder_id)
            if len(visited) > 5000:
                raise OneDriveGraphError(
                    "The OneDrive contains too many folders to list safely."
                )
            current_page = await self._graph_json(
                "GET",
                f"/me/drive/items/{quote(folder_id, safe='')}/children"
                "?$select=id,name,file,folder,parentReference",
            )

        return sorted(workbooks, key=lambda workbook: (workbook["path"].casefold(), workbook["name"].casefold()))

    async def select_workbook(self, drive_id: str, item_id: str) -> dict[str, str]:
        if not drive_id.strip() or not item_id.strip():
            raise OneDriveGraphError("Select an Excel workbook from OneDrive.")
        path = (
            f"/drives/{quote(drive_id, safe='')}/items/"
            f"{quote(item_id, safe='')}?$select=id,name,eTag,parentReference,file"
        )
        item = await self._graph_json("GET", path)
        if item.get("id") != item_id:
            raise OneDriveGraphError("Microsoft Graph returned a different workbook.")
        if not isinstance(item.get("file"), dict):
            raise OneDriveGraphError("The selected OneDrive item is not a file.")
        name = item.get("name")
        if not isinstance(name, str) or not name.lower().endswith(".xlsx"):
            raise OneDriveGraphError("Select an existing .xlsx workbook.")
        parent = item.get("parentReference")
        actual_drive_id = parent.get("driveId") if isinstance(parent, dict) else None
        if actual_drive_id != drive_id:
            raise OneDriveGraphError("The selected workbook belongs to another drive.")
        selected = {
            "drive_id": drive_id,
            "item_id": item_id,
            "name": name,
            "path": _path_for_item(item),
        }
        with _edit_state() as state:
            state["selected_workbook"] = selected
        return selected

    def selected_workbook(self) -> dict[str, str] | None:
        with _read_state() as state:
            selected = state.get("selected_workbook")
            return selected if isinstance(selected, dict) else None

    async def download_selected_workbook(self) -> tuple[bytes, str]:
        selected = self.selected_workbook()
        if selected is None:
            raise OneDriveWorkbookNotSelected(
                "Select a OneDrive master workbook before downloading it."
            )
        drive_id = selected.get("drive_id")
        item_id = selected.get("item_id")
        if not isinstance(drive_id, str) or not isinstance(item_id, str):
            raise OneDriveError("The saved OneDrive workbook selection is invalid.")
        content, _etag, metadata = await self._latest_workbook(drive_id, item_id)
        name = metadata.get("name")
        if not isinstance(name, str):
            name = selected.get("name", "Invoices.xlsx")
        return content, name

    @asynccontextmanager
    async def _workbook_lock(self, drive_id: str, item_id: str) -> AsyncIterator[None]:
        key = sha256(f"{drive_id}\0{item_id}".encode()).hexdigest()
        configured_directory = os.environ.get(
            "ONEDRIVE_LOCK_DIRECTORY", ""
        ).strip()
        lock_directory = (
            Path(configured_directory).expanduser()
            if configured_directory
            else BACKEND_DIR / "data"
        )
        if not lock_directory.is_absolute():
            lock_directory = BACKEND_DIR / lock_directory
        path = lock_directory / f"onedrive-{key}"
        try:
            lock_file = await asyncio.to_thread(_lock_file, path)
        except OSError as error:
            raise OneDriveUnavailable(
                "The selected OneDrive workbook could not be locked safely."
            ) from error
        try:
            yield
        finally:
            await asyncio.to_thread(_release_lock, lock_file)

    async def _latest_workbook(
        self,
        drive_id: str,
        item_id: str,
    ) -> tuple[bytes, str, dict[str, object]]:
        path = (
            f"/drives/{quote(drive_id, safe='')}/items/"
            f"{quote(item_id, safe='')}?$select=id,name,eTag,parentReference,file"
        )
        for _attempt in range(3):
            before = await self._graph_json("GET", path)
            etag = before.get("eTag")
            if not isinstance(etag, str) or not etag:
                raise OneDriveGraphError(
                    "Microsoft Graph did not provide an eTag for the selected workbook."
                )
            if before.get("id") != item_id or not isinstance(before.get("file"), dict):
                raise OneDriveWorkbookNotSelected(
                    "The selected OneDrive item is no longer a workbook file."
                )
            name = before.get("name")
            if not isinstance(name, str) or not name.lower().endswith(".xlsx"):
                raise OneDriveWorkbookNotSelected(
                    "The selected OneDrive item is no longer an .xlsx workbook."
                )
            content = await self._download_content(drive_id, item_id)
            after = await self._graph_json("GET", path)
            if after.get("eTag") == etag:
                return content, etag, before
        raise OneDriveWorkbookConflict(
            "The OneDrive workbook changed while it was being downloaded. "
            "Retry after it stops changing."
        )

    async def _upload_with_session(
        self,
        drive_id: str,
        item_id: str,
        etag: str,
        workbook_bytes: bytes,
    ) -> dict[str, object]:
        path = (
            f"/drives/{quote(drive_id, safe='')}/items/"
            f"{quote(item_id, safe='')}/createUploadSession"
        )
        session = await self._graph_json(
            "POST",
            path,
            headers={"If-Match": etag},
            json_body={
                "item": {
                    "@microsoft.graph.conflictBehavior": "replace",
                }
            },
        )
        upload_url = session.get("uploadUrl")
        if not isinstance(upload_url, str):
            raise OneDriveGraphError(
                "Microsoft Graph did not create an upload session."
            )
        parsed = urlparse(upload_url)
        if parsed.scheme != "https" or not parsed.netloc:
            raise OneDriveGraphError(
                "Microsoft Graph returned an invalid upload session URL."
            )

        offset = 0
        while offset < len(workbook_bytes):
            chunk = workbook_bytes[offset:offset + UPLOAD_CHUNK_BYTES]
            end = offset + len(chunk) - 1
            response = await self._request(
                "PUT",
                upload_url,
                headers={
                    "Content-Length": str(len(chunk)),
                    "Content-Range": f"bytes {offset}-{end}/{len(workbook_bytes)}",
                    "Content-Type": "application/octet-stream",
                },
                content=chunk,
                graph_auth=False,
            )
            if response.status_code in {200, 201}:
                try:
                    item = response.json()
                except ValueError as error:
                    raise OneDriveGraphError(
                        "Microsoft Graph returned an invalid upload confirmation."
                    ) from error
                if not isinstance(item, dict) or item.get("id") != item_id:
                    raise OneDriveGraphError(
                        "Microsoft Graph did not confirm updating the selected workbook."
                    )
                return item
            if response.status_code != 202:
                self._check_response(response)
                raise OneDriveGraphError(
                    f"Microsoft Graph returned HTTP {response.status_code} during upload."
                )
            offset += len(chunk)
        raise OneDriveGraphError(
            "Microsoft Graph did not confirm completion of the workbook upload."
        )

    async def add_invoice(
        self,
        invoice: InvoiceExtraction,
        validation_status: str,
    ) -> InvoiceRegisterResult:
        selected = self.selected_workbook()
        if selected is None:
            raise OneDriveWorkbookNotSelected(
                "Connect OneDrive and select the master workbook before registering invoices."
            )
        drive_id = selected.get("drive_id")
        item_id = selected.get("item_id")
        if not isinstance(drive_id, str) or not isinstance(item_id, str):
            raise OneDriveError("The saved OneDrive workbook selection is invalid.")

        async with self._workbook_lock(drive_id, item_id):
            workbook_bytes, etag, metadata = await self._latest_workbook(
                drive_id,
                item_id,
            )
            try:
                workbook = load_workbook(BytesIO(workbook_bytes))
            except (BadZipFile, InvalidFileException, OSError) as error:
                raise OneDriveGraphError(
                    "The selected OneDrive workbook could not be opened."
                ) from error
            try:
                try:
                    _validate_workbook_schema(workbook)
                except InvoiceRegisterSchemaError as error:
                    raise OneDriveGraphError(str(error)) from error
                summary = workbook[INVOICE_SUMMARY_SHEET]
                seller_gstin, invoice_number = _identity(invoice)
                if seller_gstin is None or invoice_number is None:
                    return InvoiceRegisterResult(
                        status="not_added",
                        message=(
                            "Seller GSTIN and invoice number are required for "
                            "safe duplicate detection; invoice not added."
                        ),
                    )
                if _is_duplicate(summary, seller_gstin, invoice_number):
                    return InvoiceRegisterResult(
                        status="duplicate",
                        message="Duplicate invoice detected — not added.",
                    )

                invoice_number_value = invoice.invoice.invoice_number.value
                seller_gstin_value = invoice.seller.gstin.value
                _append_row(
                    workbook[INVOICE_SUMMARY_SHEET],
                    _invoice_summary_row(invoice, validation_status),
                )
                for item in invoice.items:
                    _append_row(
                        workbook["Items detail"],
                        _item_row(invoice_number_value, seller_gstin_value, item),
                    )
                _append_row(workbook["tax details"], _tax_row(invoice))
                output = BytesIO()
                workbook.save(output)
                updated_bytes = output.getvalue()
            finally:
                workbook.close()

            result_item = await self._upload_with_session(
                drive_id,
                item_id,
                etag,
                updated_bytes,
            )
            selected["name"] = str(result_item.get("name", metadata.get("name", "")))
            selected["path"] = _path_for_item(
                {**metadata, "name": selected["name"]}
            )
            with _edit_state() as state:
                state["selected_workbook"] = selected

        return InvoiceRegisterResult(
            status="added",
            message="Invoice successfully added to OneDrive workbook.",
        )


onedrive_service = OneDriveService()
