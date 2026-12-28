import logging
import math
import os
import time
from collections import deque
from pathlib import Path
from threading import Lock
from urllib.parse import urlsplit

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.middleware import Middleware
from fastapi.responses import (
    FileResponse,
    JSONResponse,
    RedirectResponse,
    Response,
    StreamingResponse,
)
from starlette.middleware.base import BaseHTTPMiddleware, RequestResponseEndpoint
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from openai import (
    APIConnectionError,
    APIStatusError,
    APITimeoutError,
    OpenAIError,
)
from pydantic import ValidationError

from invoice_service import (
    InvalidInvoiceFileError,
    InvalidOpenAIResponseError,
    MissingOpenAIAPIKeyError,
    analyze_invoice_file,
    validate_invoice_file,
)
from invoice_register import (
    InvoiceRegisterError,
    InvoiceRegisterResult,
    add_invoice,
    ensure_register_exists,
)
from onedrive_service import (
    OneDriveAuthenticationRequired,
    OneDriveConfigurationError,
    OneDriveError,
    OneDriveWorkbookConflict,
    OneDriveWorkbookNotSelected,
    OneDriveUnavailable,
    onedrive_service,
)
from invoice_validation import validate_invoice_calculations
from usage_tracking import build_api_usage

logger = logging.getLogger(__name__)

DEFAULT_CORS_ORIGINS = (
    "http://localhost:5173",
    "http://127.0.0.1:5173",
)
MAX_MULTIPART_OVERHEAD_BYTES = 512 * 1024
MIB = 1024 * 1024


def _environment_flag(name: str, *, default: bool) -> bool:
    raw_value = os.environ.get(name)
    if raw_value is None:
        return default
    normalized = raw_value.strip().lower()
    if normalized in {"1", "true", "yes", "on"}:
        return True
    if normalized in {"0", "false", "no", "off"}:
        return False
    raise RuntimeError(f"{name} must be set to true or false.")


def _positive_integer_setting(name: str, default: int) -> int:
    raw_value = os.environ.get(name)
    try:
        value = int(raw_value) if raw_value is not None else default
    except ValueError as error:
        raise RuntimeError(f"{name} must be a positive integer.") from error
    if value <= 0:
        raise RuntimeError(f"{name} must be a positive integer.")
    return value


def _cors_allowed_origins() -> list[str]:
    configured = os.environ.get("CORS_ALLOWED_ORIGINS")
    if configured is None:
        return list(DEFAULT_CORS_ORIGINS)

    origins = [origin.strip().rstrip("/") for origin in configured.split(",")]
    origins = [origin for origin in origins if origin]
    if not origins or "*" in origins:
        raise RuntimeError(
            "CORS_ALLOWED_ORIGINS must contain one or more explicit frontend origins."
        )
    for origin in origins:
        parsed = urlsplit(origin)
        if (
            parsed.scheme not in {"http", "https"}
            or not parsed.netloc
            or parsed.path
            or parsed.query
            or parsed.fragment
        ):
            raise RuntimeError(
                "Each CORS_ALLOWED_ORIGINS entry must be an origin without a path."
            )
    return origins


DEMO_MODE = _environment_flag("DEMO_MODE", default=False)
MAX_UPLOAD_BYTES = _positive_integer_setting(
    "MAX_UPLOAD_BYTES", 20 * MIB
)
DEMO_RATE_LIMIT_PER_MINUTE = _positive_integer_setting(
    "DEMO_RATE_LIMIT_PER_MINUTE", 5
)


class DemoUploadRateLimiter:
    def __init__(
        self,
        limit: int,
        window_seconds: int = 60,
        max_clients: int = 10_000,
    ) -> None:
        self.limit = limit
        self.window_seconds = window_seconds
        self.max_clients = max_clients
        self._requests: dict[str, deque[float]] = {}
        self._lock = Lock()

    def consume(self, client_id: str) -> int | None:
        now = time.monotonic()
        cutoff = now - self.window_seconds
        with self._lock:
            requests = self._requests.get(client_id)
            if requests is None:
                if len(self._requests) >= self.max_clients:
                    expired_clients = [
                        key
                        for key, timestamps in self._requests.items()
                        if not timestamps or timestamps[-1] <= cutoff
                    ]
                    for key in expired_clients:
                        del self._requests[key]
                if len(self._requests) >= self.max_clients:
                    return self.window_seconds
                requests = deque()
                self._requests[client_id] = requests

            while requests and requests[0] <= cutoff:
                requests.popleft()
            if len(requests) >= self.limit:
                return max(
                    1,
                    math.ceil(self.window_seconds - (now - requests[0])),
                )
            requests.append(now)
            return None


DEMO_UPLOAD_LIMITER = DemoUploadRateLimiter(DEMO_RATE_LIMIT_PER_MINUTE)


class UploadProtectionMiddleware(BaseHTTPMiddleware):
    async def dispatch(
        self,
        request: Request,
        call_next: RequestResponseEndpoint,
    ) -> Response:
        if request.method == "POST" and request.url.path == "/upload-invoice":
            content_length = request.headers.get("content-length")
            if content_length is not None:
                try:
                    request_bytes = int(content_length)
                except ValueError:
                    return JSONResponse(
                        status_code=400,
                        content={"detail": "Invalid request Content-Length."},
                    )
                if request_bytes > MAX_UPLOAD_BYTES + MAX_MULTIPART_OVERHEAD_BYTES:
                    return JSONResponse(
                        status_code=413,
                        content={
                            "detail": (
                                "The invoice upload exceeds the configured "
                                f"{MAX_UPLOAD_BYTES / MIB:g} MB limit."
                            )
                        },
                    )

            if DEMO_MODE:
                client_id = (
                    request.client.host
                    if request.client is not None
                    else "unknown"
                )
                retry_after = DEMO_UPLOAD_LIMITER.consume(client_id)
                if retry_after is not None:
                    return JSONResponse(
                        status_code=429,
                        content={
                            "detail": (
                                "Demo upload limit reached. Wait before submitting "
                                "another invoice."
                            )
                        },
                        headers={"Retry-After": str(retry_after)},
                    )
        return await call_next(request)


app = FastAPI(
    title="Invoice AI Extractor",
    middleware=[Middleware(UploadProtectionMiddleware)],
)


class OneDriveWorkbookSelection(BaseModel):
    drive_id: str
    item_id: str


def _onedrive_http_exception(error: OneDriveError) -> HTTPException:
    if isinstance(error, OneDriveAuthenticationRequired):
        status_code = 401
    elif isinstance(error, OneDriveWorkbookConflict):
        status_code = 409
    elif isinstance(error, OneDriveWorkbookNotSelected):
        status_code = 409
    elif isinstance(error, (OneDriveConfigurationError, OneDriveUnavailable)):
        status_code = 503
    else:
        status_code = 502
    return HTTPException(status_code=status_code, detail=str(error))


def _require_workbook_operations_enabled() -> None:
    if DEMO_MODE:
        raise HTTPException(
            status_code=404,
            detail="Workbook operations are disabled in public demo mode.",
        )


app.add_middleware(
    CORSMiddleware,
    allow_origins=_cors_allowed_origins(),
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)

ALLOWED_EXTENSIONS = {".jpg", ".jpeg", ".png", ".pdf"}

OPENAI_ERROR_MESSAGES = {
    "insufficient_quota": (
        "OpenAI reports insufficient quota. Check the API project's available "
        "credits and billing status; waiting alone will not resolve this error."
    ),
    "credit_balance_exhausted": (
        "OpenAI reports that the API credit balance is exhausted. Add credits "
        "or update billing for the API project."
    ),
    "rate_limit_exceeded": (
        "OpenAI reports a request rate limit. Wait before trying again or reduce "
        "the request rate."
    ),
    "slow_down": (
        "OpenAI asks the client to slow down. Wait before trying again and reduce "
        "the request rate."
    ),
    "organization_spend_limit_exceeded": (
        "The OpenAI organization spend limit was reached. Review the organization "
        "billing and spend-limit settings."
    ),
    "project_spend_limit_exceeded": (
        "The OpenAI project spend limit was reached. Review the project billing "
        "and spend-limit settings."
    ),
    "invalid_api_key": (
        "OpenAI rejected the API key. Verify the backend's OPENAI_API_KEY and "
        "restart the backend after updating it."
    ),
    "model_not_found": (
        "OpenAI could not find or allow access to the configured model. Verify "
        "OPENAI_VISION_MODEL and the project's model access."
    ),
}


def _diagnostic_text(value: object) -> str | None:
    if not isinstance(value, str) or not value.strip():
        return None
    return " ".join(value.split())[:500]


def _openai_error_details(error: APIStatusError) -> dict[str, object | None]:
    body = error.body
    error_body = body.get("error") if isinstance(body, dict) else None
    if not isinstance(error_body, dict):
        error_body = body if isinstance(body, dict) else {}

    error_type = error_body.get("type") or error.type
    error_code = error_body.get("code") or error.code
    provider_message = _diagnostic_text(error_body.get("message"))
    request_id = error.request_id or error.response.headers.get("x-request-id")

    return {
        "status_code": error.status_code,
        "type": _diagnostic_text(error_type),
        "code": _diagnostic_text(error_code),
        "message": provider_message,
        "request_id": _diagnostic_text(request_id),
    }


def _openai_failure_response(error: APIStatusError) -> tuple[int, dict[str, object]]:
    diagnostics = _openai_error_details(error)
    code = diagnostics["code"] or diagnostics["type"]
    code = code.lower() if isinstance(code, str) else None
    message = OPENAI_ERROR_MESSAGES.get(
        code,
        "OpenAI rejected the invoice analysis request. See provider diagnostics "
        "for the status, error code, and request ID.",
    ) # type: ignore

    logger.warning(
        "OpenAI API request failed status=%s type=%s code=%s request_id=%s message=%s",
        diagnostics["status_code"],
        diagnostics["type"],
        diagnostics["code"],
        diagnostics["request_id"],
        diagnostics["message"],
    )

    status_code = error.status_code
    http_status = 503 if status_code in {401, 403, 429} else 502
    return http_status, {
        "message": message,
        "provider_error": diagnostics,
    }


@app.get("/")
def home():
    return {
        "message": "Invoice AI Extractor API is running",
        "demo_mode": DEMO_MODE,
        "max_upload_bytes": MAX_UPLOAD_BYTES,
    }


@app.get("/download-invoice-register")
def download_invoice_register():
    _require_workbook_operations_enabled()
    try:
        register_path = ensure_register_exists()
    except InvoiceRegisterError as error:
        raise HTTPException(status_code=503, detail=str(error)) from error

    return FileResponse(
        register_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=register_path.name,
    )


@app.get("/onedrive/status")
def get_onedrive_status():
    _require_workbook_operations_enabled()
    try:
        return onedrive_service.status()
    except OneDriveError as error:
        raise _onedrive_http_exception(error) from error


@app.get("/onedrive/connect")
def connect_onedrive():
    _require_workbook_operations_enabled()
    try:
        authorization_url = onedrive_service.connect_url()
    except OneDriveError as error:
        raise _onedrive_http_exception(error) from error
    return RedirectResponse(authorization_url, status_code=302)


@app.get("/onedrive/callback")
def onedrive_callback(request: Request):
    _require_workbook_operations_enabled()
    try:
        onedrive_service.complete_auth(dict(request.query_params))
        outcome = "connected"
    except OneDriveError as error:
        logger.warning("Microsoft account authorization did not complete: %s", error)
        outcome = "error"
    frontend_url = os.environ.get(
        "ONEDRIVE_FRONTEND_URL", "http://localhost:5173"
    ).rstrip("/")
    return RedirectResponse(f"{frontend_url}/?onedrive={outcome}", status_code=302)


@app.get("/onedrive/files")
async def list_onedrive_workbooks():
    _require_workbook_operations_enabled()
    try:
        return {"workbooks": await onedrive_service.list_workbooks()}
    except OneDriveError as error:
        raise _onedrive_http_exception(error) from error


@app.put("/onedrive/workbook")
async def select_onedrive_workbook(selection: OneDriveWorkbookSelection):
    _require_workbook_operations_enabled()
    try:
        workbook = await onedrive_service.select_workbook(
            selection.drive_id,
            selection.item_id,
        )
    except OneDriveError as error:
        raise _onedrive_http_exception(error) from error
    return {"workbook": workbook}


@app.delete("/onedrive/connection")
def disconnect_onedrive():
    _require_workbook_operations_enabled()
    try:
        onedrive_service.disconnect()
    except OneDriveError as error:
        raise _onedrive_http_exception(error) from error
    return {"connected": False, "workbook": None}


@app.get("/onedrive/workbook/download")
async def download_onedrive_workbook():
    _require_workbook_operations_enabled()
    try:
        content, filename = await onedrive_service.download_selected_workbook()
    except OneDriveError as error:
        raise _onedrive_http_exception(error) from error
    safe_filename = filename.replace("\\", "_").replace('"', "_")
    safe_filename = safe_filename.replace("\r", "").replace("\n", "")
    return StreamingResponse(
        iter([content]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{safe_filename}"'},
    )


@app.post("/upload-invoice")
async def upload_invoice(file: UploadFile = File(...)):
    processing_started_at = time.perf_counter()
    filename = file.filename or ""

    try:
        extension = Path(filename).suffix.lower()
        if extension not in ALLOWED_EXTENSIONS:
            raise HTTPException(
                status_code=400,
                detail="Only PDF, JPG, JPEG, and PNG invoice files are supported.",
            )

        file_bytes = await file.read(MAX_UPLOAD_BYTES + 1)
        if len(file_bytes) > MAX_UPLOAD_BYTES:
            raise HTTPException(
                status_code=413,
                detail=(
                    "The invoice file must be "
                    f"{MAX_UPLOAD_BYTES / MIB:g} MB or smaller."
                ),
            )

        mime_type = validate_invoice_file(file_bytes, extension)
        analysis = await analyze_invoice_file(
            file_bytes,
            mime_type,
            Path(filename).name,
        )
    except InvalidInvoiceFileError as error:
        raise HTTPException(status_code=400, detail=str(error)) from error
    except MissingOpenAIAPIKeyError as error:
        raise HTTPException(status_code=503, detail=str(error)) from error
    except APIStatusError as error:
        http_status, detail = _openai_failure_response(error)
        raise HTTPException(status_code=http_status, detail=detail) from error
    except APITimeoutError as error:
        raise HTTPException(
            status_code=504,
            detail="OpenAI did not finish analyzing the invoice in time.",
        ) from error
    except APIConnectionError as error:
        raise HTTPException(
            status_code=502,
            detail="Could not connect to the OpenAI Vision API.",
        ) from error
    except (InvalidOpenAIResponseError, OpenAIError, ValidationError) as error:
        raise HTTPException(
            status_code=502,
            detail="OpenAI returned an unusable invoice extraction response.",
        ) from error
    finally:
        await file.close()

    validations = validate_invoice_calculations(analysis.extraction)
    usage = build_api_usage(
        analysis.model,
        analysis.provider_usage,
        time.perf_counter() - processing_started_at,
    )
    response_data = {
        "filename": filename,
        "content_type": mime_type,
        "message": "Invoice analyzed successfully",
        "extraction": analysis.extraction.model_dump(mode="json"),
        "validations": [
            check.model_dump(mode="json")
            for check in validations
        ],
        "usage": usage.model_dump(mode="json"),
    }

    storage = "demo" if DEMO_MODE else "local"
    if DEMO_MODE:
        register_result = InvoiceRegisterResult(
            status="not_added",
            message=(
                "Public demo mode does not save invoices to a workbook. "
                "The extraction is returned for this request only."
            ),
        )
    elif any(check.status == "failed" for check in validations):
        register_result = InvoiceRegisterResult(
            status="not_added",
            message=(
                "Invoice not registered because validation or required "
                "identification failed. Arithmetic validation failed."
            ),
        )
    else:
        validation_status = (
            "not_verifiable"
            if any(check.status == "not_verifiable" for check in validations)
            else "passed"
        )
        try:
            register_result = add_invoice(
                analysis.extraction,
                validation_status=validation_status,
            )
        except InvoiceRegisterError as error:
            logger.error("Invoice register update failed: %s", error)
            failure_message = (
                f"Excel register write failed; invoice not added. {error}"
            )
            return JSONResponse(
                status_code=503,
                content={
                    **response_data,
                    "detail": failure_message,
                    "register": {
                        "status": "not_added",
                        "message": failure_message,
                    },
                },
            )

    return {
        **response_data,
        "register": {
            "status": register_result.status,
            "message": register_result.message,
            "storage": storage,
        },
    }
