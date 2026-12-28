import base64
import os
import shutil
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

from fastapi import HTTPException
from fastapi.testclient import TestClient
import httpx2
from openai import APIStatusError
from openai.types.responses import ResponseUsage
from PIL import Image, ImageDraw
from starlette.datastructures import UploadFile

import invoice_service
import main
from invoice_models import InvoiceExtraction, NumberValue, TextValue
from invoice_service import MissingOpenAIAPIKeyError
from invoice_validation import validate_invoice_calculations
from usage_tracking import build_api_usage

TEMPLATE_PATH = Path(invoice_service.__file__).resolve().parent / "data" / "Invoices.xlsx"


def text_value(value=None, status="missing"):
    return {"value": value, "status": status}


def number_value(value=None, status="missing"):
    return {"value": value, "status": status}


def sample_invoice():
    return InvoiceExtraction.model_validate(
        {
            "invoice": {
                "invoice_number": text_value("INV-TEST-1", "found"),
                "invoice_date": text_value("2026-01-15", "found"),
                "due_date": text_value(),
                "irn": text_value(),
                "acknowledgement_number": text_value(),
                "acknowledgement_date": text_value(),
            },
            "seller": {
                "company_name": text_value("Seller", "found"),
                "address": text_value(),
                "gstin": text_value("29TESTGSTIN1Z5", "found"),
                "state": text_value(),
            },
            "buyer": {
                "company_name": text_value("Buyer", "found"),
                "address": text_value(),
                "gstin": text_value(),
                "state": text_value(),
            },
            "items": [
                {
                    "description": text_value("Service", "found"),
                    "hsn_sac": text_value(),
                    "quantity": number_value(1, "found"),
                    "unit": text_value("item", "found"),
                    "rate": number_value(100, "found"),
                    "taxable_amount": number_value(100, "found"),
                }
            ],
            "tax": {
                "cgst_rate": number_value(2.5, "found"),
                "cgst_amount": number_value(2.5, "found"),
                "sgst_rate": number_value(2.5, "found"),
                "sgst_amount": number_value(2.5, "found"),
                "igst_rate": number_value(),
                "igst_amount": number_value(),
                "total_tax": number_value(5, "found"),
            },
            "totals": {
                "subtotal": number_value(100, "found"),
                "rounding_adjustment": number_value(0, "found"),
                "grand_total": number_value(105, "found"),
                "amount_in_words": text_value("One hundred five", "found"),
            },
        }
    )


def make_png():
    image = Image.new("RGB", (800, 400), "white")
    draw = ImageDraw.Draw(image)
    draw.text((40, 40), "Synthetic invoice", fill="black")
    result = BytesIO()
    image.save(result, format="PNG")
    return result.getvalue()


def make_pdf():
    return b"%PDF-1.4\n1 0 obj\n<< /Type /Catalog >>\nendobj\n%%EOF"


def sample_provider_usage(input_tokens=100, output_tokens=50, cached_tokens=0):
    return ResponseUsage(
        input_tokens=input_tokens,
        output_tokens=output_tokens,
        total_tokens=(
            input_tokens + output_tokens
            if input_tokens is not None and output_tokens is not None
            else None
        ),
        input_tokens_details={
            "cache_write_tokens": 0,
            "cached_tokens": cached_tokens,
        },
        output_tokens_details={"reasoning_tokens": 0},
    )


class InvoiceValidationTests(unittest.TestCase):
    def test_found_zero_is_distinct_from_missing(self):
        explicit_zero = NumberValue(value=0, status="found")
        missing = NumberValue(value=None, status="missing")
        unreadable = TextValue(value=None, status="unreadable")

        self.assertEqual(explicit_zero.value, 0)
        self.assertEqual(explicit_zero.status, "found")
        self.assertIsNone(missing.value)
        self.assertEqual(missing.status, "missing")
        self.assertIsNone(unreadable.value)
        self.assertEqual(unreadable.status, "unreadable")

    def test_value_status_mismatch_is_rejected(self):
        with self.assertRaises(ValueError):
            NumberValue(value=0, status="missing")

    def test_gst_and_invoice_total_checks(self):
        checks = validate_invoice_calculations(sample_invoice())

        self.assertTrue(checks)
        self.assertTrue(all(check.status == "passed" for check in checks))

    def test_rate_check_is_not_inferred_for_multiple_line_items(self):
        invoice = sample_invoice()
        invoice.items.append(invoice.items[0].model_copy(deep=True))

        checks = validate_invoice_calculations(invoice)
        rate_check = next(
            check for check in checks if check.name == "gst_rate_calculation"
        )
        self.assertEqual(rate_check.status, "not_verifiable")


class UsageTrackingTests(unittest.TestCase):
    def test_calculates_regular_input_and_output_cost(self):
        with patch.dict(os.environ, {}, clear=True):
            usage = build_api_usage(
                "gpt-6-luna",
                sample_provider_usage(
                    input_tokens=1_000_000,
                    output_tokens=2_000_000,
                    cached_tokens=0,
                ),
                2.5,
            )

        self.assertEqual(usage.estimated_cost_usd, 1.1)
        self.assertEqual(usage.input_tokens, 1_000_000)
        self.assertEqual(usage.output_tokens, 2_000_000)
        self.assertEqual(usage.total_tokens, 3_000_000)
        self.assertEqual(usage.cached_tokens, 0)
        self.assertEqual(usage.processing_time_seconds, 2.5)

    def test_calculates_cached_tokens_at_the_discounted_rate(self):
        with patch.dict(os.environ, {}, clear=True):
            usage = build_api_usage(
                "gpt-6-luna",
                sample_provider_usage(
                    input_tokens=1_000_000,
                    output_tokens=200_000,
                    cached_tokens=250_000,
                ),
                1.25,
            )

        self.assertEqual(usage.estimated_cost_usd, 0.1775)

    def test_uses_configured_token_prices(self):
        with patch.dict(
            os.environ,
            {
                "OPENAI_INPUT_PRICE_PER_MILLION_TOKENS_USD": "0.20",
                "OPENAI_OUTPUT_PRICE_PER_MILLION_TOKENS_USD": "0.40",
                "OPENAI_CACHED_INPUT_PRICE_PER_MILLION_TOKENS_USD": "0.02",
            },
            clear=True,
        ):
            usage = build_api_usage(
                "gpt-6-luna",
                sample_provider_usage(
                    input_tokens=1_000_000,
                    output_tokens=200_000,
                    cached_tokens=250_000,
                ),
                1.0,
            )

        self.assertEqual(usage.estimated_cost_usd, 0.235)

    def test_does_not_apply_luna_pricing_to_another_model(self):
        usage = build_api_usage(
            "gpt-4.1-mini",
            sample_provider_usage(),
            1.0,
        )

        self.assertEqual(usage.model, "gpt-4.1-mini")
        self.assertIsNone(usage.estimated_cost_usd)

    def test_missing_usage_or_cache_breakdown_does_not_invent_cost(self):
        no_usage = build_api_usage("gpt-6-luna", None, 0.5)
        incomplete_usage = build_api_usage(
            "gpt-6-luna",
            SimpleNamespace(input_tokens=100, output_tokens=50, total_tokens=150),
            0.75,
        )

        self.assertIsNone(no_usage.input_tokens)
        self.assertIsNone(no_usage.output_tokens)
        self.assertIsNone(no_usage.total_tokens)
        self.assertIsNone(no_usage.cached_tokens)
        self.assertIsNone(no_usage.estimated_cost_usd)
        self.assertIsNone(incomplete_usage.cached_tokens)
        self.assertIsNone(incomplete_usage.estimated_cost_usd)


class DemoConfigurationTests(unittest.TestCase):
    def test_root_exposes_only_public_runtime_mode_and_upload_limit(self):
        with (
            patch.object(main, "DEMO_MODE", True),
            patch.object(main, "MAX_UPLOAD_BYTES", 1234),
            TestClient(main.app) as client,
        ):
            response = client.get("/")

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()["demo_mode"], True)
        self.assertEqual(response.json()["max_upload_bytes"], 1234)

    def test_cors_origins_accept_explicit_origins_and_reject_wildcard(self):
        production_origin = "https://invoice-ai-extractor-phi.vercel.app"
        with patch.dict(
            os.environ,
            {
                "CORS_ALLOWED_ORIGINS": (
                    "http://localhost:5173, http://127.0.0.1:5173, "
                    f"{production_origin}"
                )
            },
            clear=True,
        ):
            self.assertEqual(
                main._cors_allowed_origins(),
                [
                    "http://localhost:5173",
                    "http://127.0.0.1:5173",
                    production_origin,
                ],
            )

        with patch.dict(
            os.environ,
            {"CORS_ALLOWED_ORIGINS": "*"},
            clear=True,
        ):
            with self.assertRaises(RuntimeError):
                main._cors_allowed_origins()

    def test_rate_limiter_rejects_excess_requests_and_allows_other_clients(self):
        limiter = main.DemoUploadRateLimiter(limit=2, window_seconds=60)

        self.assertIsNone(limiter.consume("198.51.100.10"))
        self.assertIsNone(limiter.consume("198.51.100.10"))
        self.assertGreater(limiter.consume("198.51.100.10"), 0)
        self.assertIsNone(limiter.consume("198.51.100.11"))


class BackendEnvironmentTests(unittest.TestCase):
    def test_loads_env_file_and_preserves_existing_process_values(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            env_path = Path(temp_dir) / ".env"
            env_path.write_text(
                "OPENAI_API_KEY=env-file-key\nOPENAI_VISION_MODEL=env-file-model\n",
                encoding="utf-8",
            )
            with patch.dict(
                os.environ,
                {"OPENAI_VISION_MODEL": "process-model"},
                clear=True,
            ):
                invoice_service._load_backend_environment(env_path)

                self.assertEqual(os.environ["OPENAI_API_KEY"], "env-file-key")
                self.assertEqual(
                    os.environ["OPENAI_VISION_MODEL"], "process-model"
                )


class FakeResponses:
    def __init__(self, invoice, usage=None, model="gpt-6-luna", error=None):
        self.invoice = invoice
        self.usage = usage
        self.model = model
        self.error = error
        self.call = None

    async def parse(self, **kwargs):
        self.call = kwargs
        if self.error is not None:
            raise self.error
        return SimpleNamespace(
            output_parsed=self.invoice,
            usage=self.usage,
            model=self.model,
        )


class FakeAsyncOpenAI:
    def __init__(self, invoice, usage=None, model="gpt-6-luna", error=None):
        self.responses = FakeResponses(invoice, usage, model, error)
        self.api_key = None

    async def __aenter__(self):
        return self

    async def __aexit__(self, _exc_type, _exc_value, _traceback):
        return None


class VisionServiceTests(unittest.IsolatedAsyncioTestCase):
    async def test_defaults_to_gpt_6_luna(self):
        fake_client = FakeAsyncOpenAI(
            sample_invoice(), usage=sample_provider_usage()
        )

        with (
            patch.dict(
                os.environ,
                {"OPENAI_API_KEY": "test-key-not-sent"},
                clear=True,
            ),
            patch.object(
                invoice_service, "AsyncOpenAI", return_value=fake_client
            ),
        ):
            result = await invoice_service.analyze_invoice_file(
                b"image-bytes", "image/jpeg", "invoice.jpg"
            )

        self.assertEqual(result.model, "gpt-6-luna")
        call = fake_client.responses.call
        self.assertIsNotNone(call)
        assert call is not None
        self.assertEqual(call["model"], "gpt-6-luna")

    async def test_sends_original_image_with_model_default_detail_and_schema(self):
        invoice = sample_invoice()
        provider_usage = sample_provider_usage()
        fake_client = FakeAsyncOpenAI(
            invoice, usage=provider_usage, model="gpt-6-luna"
        )
        image_bytes = b"original-image-bytes"

        with (
            patch.dict(
                os.environ,
                {
                    "OPENAI_API_KEY": "test-key-not-sent",
                    "OPENAI_VISION_MODEL": "gpt-4.1-mini",
                },
                clear=True,
            ),
            patch.object(invoice_service, "AsyncOpenAI", return_value=fake_client) as sdk,
        ):
            result = await invoice_service.analyze_invoice_file(
                image_bytes, "image/jpeg", "invoice.jpg"
            )

        self.assertIs(result.extraction, invoice)
        self.assertIs(result.provider_usage, provider_usage)
        self.assertEqual(result.model, "gpt-6-luna")
        sdk.assert_called_once_with(api_key="test-key-not-sent", max_retries=0)
        call = fake_client.responses.call
        self.assertIsNotNone(call)
        assert call is not None
        self.assertEqual(call["model"], "gpt-4.1-mini")
        self.assertIs(call["text_format"], InvoiceExtraction)
        image_input = call["input"][1]["content"][1]
        self.assertEqual(image_input["type"], "input_image")
        self.assertEqual(image_input["detail"], "auto")
        encoded = image_input["image_url"].split(",", maxsplit=1)[1]
        self.assertEqual(base64.b64decode(encoded), image_bytes)

    async def test_sends_pdf_as_responses_input_file(self):
        pdf_bytes = make_pdf()
        fake_client = FakeAsyncOpenAI(
            sample_invoice(),
            usage=sample_provider_usage(),
            model="gpt-6-luna",
        )

        with (
            patch.dict(
                os.environ,
                {"OPENAI_API_KEY": "test-key-not-sent"},
                clear=True,
            ),
            patch.object(invoice_service, "AsyncOpenAI", return_value=fake_client),
        ):
            result = await invoice_service.analyze_invoice_file(
                pdf_bytes,
                "application/pdf",
                "supplier-invoice.pdf",
            )

        self.assertEqual(result.model, "gpt-6-luna")
        call = fake_client.responses.call
        self.assertIsNotNone(call)
        assert call is not None
        pdf_input = call["input"][1]["content"][1]
        self.assertEqual(pdf_input["type"], "input_file")
        self.assertEqual(pdf_input["filename"], "supplier-invoice.pdf")
        self.assertEqual(pdf_input["detail"], "auto")
        encoded = pdf_input["file_data"].split(",", maxsplit=1)[1]
        self.assertEqual(base64.b64decode(encoded), pdf_bytes)

    async def test_missing_provider_model_is_not_replaced_by_requested_model(self):
        fake_client = FakeAsyncOpenAI(
            sample_invoice(),
            usage=sample_provider_usage(),
            model=None,
        )

        with (
            patch.dict(
                os.environ,
                {
                    "OPENAI_API_KEY": "test-key-not-sent",
                    "OPENAI_VISION_MODEL": "gpt-6-luna",
                },
                clear=True,
            ),
            patch.object(invoice_service, "AsyncOpenAI", return_value=fake_client),
        ):
            result = await invoice_service.analyze_invoice_file(
                b"image-bytes", "image/jpeg", "invoice.jpg"
            )

        self.assertIsNone(result.model)

    async def test_provider_failure_does_not_create_success_usage(self):
        request = httpx2.Request("POST", "https://api.openai.com/v1/responses")
        response = httpx2.Response(429, request=request, json={"error": "failed"})
        provider_error = APIStatusError(
            "Provider request failed", response=response, body={"error": "failed"}
        )
        fake_client = FakeAsyncOpenAI(sample_invoice(), error=provider_error)

        with (
            patch.dict(
                os.environ,
                {"OPENAI_API_KEY": "test-key-not-sent"},
                clear=True,
            ),
            patch.object(invoice_service, "AsyncOpenAI", return_value=fake_client),
        ):
            with self.assertRaises(APIStatusError):
                await invoice_service.analyze_invoice_file(
                    b"image-bytes", "image/jpeg", "invoice.jpg"
                )

    async def test_missing_api_key_fails_before_client_creation(self):
        with (
            patch.dict(os.environ, {}, clear=True),
            patch.object(invoice_service, "AsyncOpenAI") as sdk,
        ):
            with self.assertRaises(MissingOpenAIAPIKeyError):
                await invoice_service.analyze_invoice_file(
                    b"image", "image/png", "invoice.png"
                )
        sdk.assert_not_called()


class InvoiceEndpointTests(unittest.IsolatedAsyncioTestCase):
    def test_demo_rate_limit_blocks_upload_before_extraction(self):
        limiter = main.DemoUploadRateLimiter(limit=1)
        limiter.consume("testclient")

        with (
            patch.object(main, "DEMO_MODE", True),
            patch.object(main, "DEMO_UPLOAD_LIMITER", limiter),
            patch("main.analyze_invoice_file") as analyze,
            TestClient(main.app) as client,
        ):
            response = client.post(
                "/upload-invoice",
                files={"file": ("invoice.png", b"ignored", "image/png")},
            )

        self.assertEqual(response.status_code, 429)
        self.assertIn("Retry-After", response.headers)
        analyze.assert_not_called()

    def test_request_body_size_limit_rejects_before_extraction(self):
        with (
            patch.object(main, "DEMO_MODE", False),
            patch.object(main, "MAX_UPLOAD_BYTES", 10),
            patch("main.analyze_invoice_file") as analyze,
            TestClient(main.app) as client,
        ):
            response = client.post(
                "/upload-invoice",
                files={
                    "file": (
                        "invoice.pdf",
                        b"x" * (main.MAX_MULTIPART_OVERHEAD_BYTES + 100),
                        "application/pdf",
                    )
                },
            )

        self.assertEqual(response.status_code, 413)
        analyze.assert_not_called()

    async def test_demo_upload_returns_results_without_register_or_onedrive_writes(self):
        analysis = invoice_service.InvoiceAnalysisResult(
            extraction=sample_invoice(),
            model="gpt-6-luna",
            provider_usage=sample_provider_usage(),
        )
        upload = UploadFile(file=BytesIO(make_png()), filename="invoice.png")

        with (
            patch.object(main, "DEMO_MODE", True),
            patch("main.analyze_invoice_file", new=AsyncMock(return_value=analysis)),
            patch("main.add_invoice") as add_invoice,
            patch.object(main.onedrive_service, "status") as onedrive_status,
        ):
            response = await main.upload_invoice(upload)

        self.assertEqual(response["register"]["storage"], "demo")
        self.assertEqual(response["register"]["status"], "not_added")
        self.assertIn("does not save", response["register"]["message"])
        self.assertIn("usage", response)
        add_invoice.assert_not_called()
        onedrive_status.assert_not_called()

    async def test_upload_file_size_limit_is_enforced(self):
        upload = UploadFile(
            file=BytesIO(make_pdf()),
            filename="invoice.pdf",
            headers={"content-type": "application/pdf"},
        )

        with (
            patch.object(main, "MAX_UPLOAD_BYTES", 10),
            patch("main.analyze_invoice_file") as analyze,
        ):
            with self.assertRaises(HTTPException) as raised:
                await main.upload_invoice(upload)

        self.assertEqual(raised.exception.status_code, 413)
        analyze.assert_not_called()

    def test_demo_mode_blocks_register_and_onedrive_endpoints(self):
        with (
            patch.object(main, "DEMO_MODE", True),
            patch("main.ensure_register_exists") as ensure_register,
            patch.object(main.onedrive_service, "status") as onedrive_status,
        ):
            with self.assertRaises(HTTPException) as register_error:
                main.download_invoice_register()
            with self.assertRaises(HTTPException) as onedrive_error:
                main.get_onedrive_status()

        self.assertEqual(register_error.exception.status_code, 404)
        self.assertEqual(onedrive_error.exception.status_code, 404)
        ensure_register.assert_not_called()
        onedrive_status.assert_not_called()

    async def test_image_upload_returns_structured_extraction_and_checks(self):
        image_bytes = make_png()
        invoice = sample_invoice()
        analysis = invoice_service.InvoiceAnalysisResult(
            extraction=invoice,
            model="gpt-6-luna",
            provider_usage=sample_provider_usage(
                input_tokens=400,
                output_tokens=150,
                cached_tokens=100,
            ),
        )
        upload = UploadFile(
            file=BytesIO(image_bytes),
            filename="invoice.png",
            headers={"content-type": "image/png"},
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            register_path = os.path.join(temp_dir, "Invoices.xlsx")
            shutil.copy2(TEMPLATE_PATH, register_path)
            with (
                patch("main.analyze_invoice_file", return_value=analysis) as analyze,
                patch("main.time.perf_counter", side_effect=[100.0, 102.5]),
                patch.dict(
                    os.environ,
                    {
                        "INVOICE_REGISTER_PATH": register_path
                    },
                    clear=True,
                ),
            ):
                response = await main.upload_invoice(upload)

        analyze.assert_awaited_once_with(image_bytes, "image/png", "invoice.png")
        self.assertEqual(response["filename"], "invoice.png")
        self.assertEqual(response["extraction"]["invoice"]["invoice_number"]["value"], "INV-TEST-1")
        self.assertTrue(
            all(check["status"] == "passed" for check in response["validations"])
        )
        self.assertEqual(
            response["usage"],
            {
                "model": "gpt-6-luna",
                "input_tokens": 400,
                "output_tokens": 150,
                "total_tokens": 550,
                "cached_tokens": 100,
                "processing_time_seconds": 2.5,
                "estimated_cost_usd": 0.000106,
            },
        )
        self.assertEqual(response["register"]["status"], "added")

    async def test_pdf_upload_uses_pdf_mime_type_and_registers_result(self):
        pdf_bytes = make_pdf()
        analysis = invoice_service.InvoiceAnalysisResult(
            extraction=sample_invoice(),
            model="gpt-6-luna",
            provider_usage=sample_provider_usage(),
        )
        upload = UploadFile(
            file=BytesIO(pdf_bytes),
            filename="invoice.pdf",
            headers={"content-type": "application/pdf"},
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            register_path = os.path.join(temp_dir, "Invoices.xlsx")
            shutil.copy2(TEMPLATE_PATH, register_path)
            with (
                patch("main.analyze_invoice_file", new=AsyncMock(return_value=analysis)) as analyze,
                patch.dict(
                    os.environ,
                    {"INVOICE_REGISTER_PATH": register_path},
                    clear=True,
                ),
            ):
                response = await main.upload_invoice(upload)

        analyze.assert_awaited_once_with(pdf_bytes, "application/pdf", "invoice.pdf")
        self.assertEqual(response["filename"], "invoice.pdf")
        self.assertEqual(response["content_type"], "application/pdf")
        self.assertEqual(response["register"]["status"], "added")

    async def test_invalid_pdf_contents_are_rejected(self):
        upload = UploadFile(file=BytesIO(b"not a pdf"), filename="invoice.pdf")

        with self.assertRaises(HTTPException) as raised:
            await main.upload_invoice(upload)

        self.assertEqual(raised.exception.status_code, 400)

    async def test_invalid_image_bytes_are_rejected(self):
        upload = UploadFile(file=BytesIO(b"not an image"), filename="invoice.png")

        with self.assertRaises(HTTPException) as raised:
            await main.upload_invoice(upload)

        self.assertEqual(raised.exception.status_code, 400)

    async def test_missing_key_returns_clear_service_error(self):
        upload = UploadFile(file=BytesIO(make_png()), filename="invoice.png")

        with patch.dict(os.environ, {}, clear=True):
            with self.assertRaises(HTTPException) as raised:
                await main.upload_invoice(upload)

        self.assertEqual(raised.exception.status_code, 503)
        self.assertIn("OPENAI_API_KEY", raised.exception.detail)

    async def test_provider_error_details_and_actions_are_returned_and_logged(self):
        cases = {
            "insufficient_quota": "insufficient quota",
            "credit_balance_exhausted": "credit balance",
            "rate_limit_exceeded": "rate limit",
            "slow_down": "slow down",
            "organization_spend_limit_exceeded": "organization spend limit",
            "project_spend_limit_exceeded": "project spend limit",
            "invalid_api_key": "API key",
            "model_not_found": "configured model",
        }

        for error_code, expected_message in cases.items():
            with self.subTest(error_code=error_code):
                provider_message = f"Provider diagnostic for {error_code}"
                body = {
                    "error": {
                        "type": error_code,
                        "code": error_code,
                        "message": provider_message,
                    }
                }
                request = httpx2.Request(
                    "POST", "https://api.openai.com/v1/responses"
                )
                status_code = 401 if error_code == "invalid_api_key" else (
                    404 if error_code == "model_not_found" else 429
                )
                response = httpx2.Response(
                    status_code,
                    request=request,
                    headers={"x-request-id": f"req-{error_code}"},
                    json=body,
                )
                provider_error = APIStatusError(
                    "OpenAI request failed", response=response, body=body
                )
                upload = UploadFile(
                    file=BytesIO(make_png()), filename="private-invoice.png"
                )

                with (
                    patch(
                        "main.analyze_invoice_file",
                        side_effect=provider_error,
                    ),
                    self.assertLogs("main", level="WARNING") as captured,
                ):
                    with self.assertRaises(HTTPException) as raised:
                        await main.upload_invoice(upload)

                detail = raised.exception.detail
                self.assertIn(expected_message.lower(), detail["message"].lower())
                self.assertEqual(
                    detail["provider_error"],
                    {
                        "status_code": status_code,
                        "type": error_code,
                        "code": error_code,
                        "message": provider_message,
                        "request_id": f"req-{error_code}",
                    },
                )
                self.assertIn(error_code, "\n".join(captured.output))
                self.assertNotIn("private-invoice.png", "\n".join(captured.output))
                self.assertNotIn("invoice contents", "\n".join(captured.output))
                self.assertEqual(
                    raised.exception.status_code,
                    503 if status_code in {401, 403, 429} else 502,
                )


if __name__ == "__main__":
    unittest.main()
