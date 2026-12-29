import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

from fastapi.testclient import TestClient
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from PIL import Image

import invoice_register
import main
from invoice_models import InvoiceExtraction
from invoice_register import (
    INVOICE_SUMMARY_SHEET,
    ITEM_DETAILS_SHEET,
    SHEET_HEADERS,
    TAX_DETAILS_SHEET,
    InvoiceRegisterError,
    InvoiceRegisterSchemaError,
    add_invoice,
    ensure_register_exists,
)
from invoice_service import InvoiceAnalysisResult

TEMPLATE_PATH = Path(invoice_register.__file__).resolve().parent / "data" / "Invoices.xlsx"


def text_value(value=None, status="missing"):
    return {"value": value, "status": status}


def number_value(value=None, status="missing"):
    return {"value": value, "status": status}


def make_invoice(
    invoice_number="INV-100",
    seller_gstin="29ABC1234D1Z5",
    item_amounts=None,
    subtotal=None,
):
    if invoice_number is None:
        invoice_number_field = text_value()
    else:
        invoice_number_field = text_value(invoice_number, "found")
    if seller_gstin is None:
        seller_gstin_field = text_value()
    else:
        seller_gstin_field = text_value(seller_gstin, "found")

    amounts = item_amounts if item_amounts is not None else [100]
    invoice_subtotal = sum(amounts) if subtotal is None else subtotal
    return InvoiceExtraction.model_validate(
        {
            "invoice": {
                "invoice_number": invoice_number_field,
                "invoice_date": text_value("2026-02-01", "found"),
                "due_date": text_value(),
                "irn": text_value(),
                "acknowledgement_number": text_value(),
                "acknowledgement_date": text_value(),
            },
            "seller": {
                "company_name": text_value("Seller Ltd", "found"),
                "address": text_value("Seller Road", "found"),
                "gstin": seller_gstin_field,
                "state": text_value("Karnataka", "found"),
            },
            "buyer": {
                "company_name": text_value("Buyer Ltd", "found"),
                "address": text_value("Buyer Road", "found"),
                "gstin": text_value("27BUYERGSTIN1Z5", "found"),
                "state": text_value("Maharashtra", "found"),
            },
            "items": [
                {
                    "description": text_value(f"Service {index}", "found"),
                    "item_code": text_value(),
                    "brand": text_value(),
                    "handwritten_mrp": number_value(),
                    "hsn_sac": text_value("9983", "found"),
                    "quantity": number_value(1, "found"),
                    "unit": text_value("item", "found"),
                    "rate": number_value(amount, "found"),
                    "discount_percentage": number_value(0, "found"),
                    "extra_discount_percentage": number_value(0, "found"),
                    "discount_amount": number_value(0, "found"),
                    "net_rate": number_value(amount, "found"),
                    "gst_percentage": number_value(5, "found"),
                    "taxable_amount": number_value(amount, "found"),
                }
                for index, amount in enumerate(amounts, start=1)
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
                "subtotal": number_value(invoice_subtotal, "found"),
                "rounding_adjustment": number_value(0, "found"),
                "grand_total": number_value(invoice_subtotal + 5, "found"),
                "amount_in_words": text_value("One hundred five", "found"),
            },
        }
    )


def make_png():
    image = Image.new("RGB", (20, 20), "white")
    output = BytesIO()
    image.save(output, format="PNG")
    return output.getvalue()


class InvoiceRegisterTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary_directory.cleanup)
        self.register_path = Path(self.temporary_directory.name) / "Invoices.xlsx"
        shutil.copy2(TEMPLATE_PATH, self.register_path)
        template_workbook = load_workbook(self.register_path)
        try:
            self.initial_max_rows = {
                sheet.title: sheet.max_row
                for sheet in template_workbook.worksheets
            }
            self.initial_rows = {
                sheet.title: [
                    tuple(row)
                    for row in sheet.iter_rows(
                        min_row=2,
                        max_row=sheet.max_row,
                        values_only=True,
                    )
                ]
                for sheet in template_workbook.worksheets
            }
        finally:
            template_workbook.close()
        self.environment = patch.dict(
            os.environ,
            {"INVOICE_REGISTER_PATH": str(self.register_path)},
            clear=True,
        )
        self.environment.start()
        self.addCleanup(self.environment.stop)

    def _load(self):
        return load_workbook(self.register_path)

    def _assert_initial_rows_preserved(self, workbook):
        for sheet_name, rows in self.initial_rows.items():
            sheet = workbook[sheet_name]
            actual_rows = [
                tuple(row)
                for row in sheet.iter_rows(
                    min_row=2,
                    max_row=self.initial_max_rows[sheet_name],
                    values_only=True,
                )
            ]
            self.assertEqual(actual_rows, rows)

    def test_loads_supplied_template_with_existing_sheet_names_and_headers(self):
        source = load_workbook(TEMPLATE_PATH)
        try:
            self.assertEqual(
                source.sheetnames,
                ["Invoice summary", "Items detail", "tax details"],
            )
        finally:
            source.close()

        created_path = ensure_register_exists()

        self.assertEqual(created_path, self.register_path.resolve())
        self.assertTrue(self.register_path.exists())
        workbook = self._load()
        try:
            self.assertEqual(workbook.sheetnames, list(SHEET_HEADERS))
            for sheet_name, headers in SHEET_HEADERS.items():
                self.assertEqual(
                    tuple(cell.value for cell in workbook[sheet_name][1]),
                    headers,
                )
        finally:
            workbook.close()

    def test_rejects_empty_template_without_changing_it(self):
        workbook = self._load()
        try:
            for sheet in workbook.worksheets:
                for row in sheet.iter_rows():
                    for cell in row:
                        cell.value = None
            workbook[TAX_DETAILS_SHEET]["A1"] = "t"
            workbook.save(self.register_path)
        finally:
            workbook.close()

        original_bytes = self.register_path.read_bytes()
        with self.assertRaisesRegex(
            InvoiceRegisterSchemaError, "Verify OneDrive has finished syncing"
        ):
            ensure_register_exists()
        self.assertEqual(self.register_path.read_bytes(), original_bytes)

    def test_missing_master_workbook_is_not_recreated(self):
        self.register_path.unlink()

        with self.assertRaisesRegex(
            InvoiceRegisterError, "OneDrive has downloaded and synced"
        ):
            ensure_register_exists()

        self.assertFalse(self.register_path.exists())

    def test_unavailable_register_folder_is_not_created(self):
        missing_path = (
            Path(self.temporary_directory.name) / "not-synced" / "Invoices.xlsx"
        )
        with patch.dict(os.environ, {"INVOICE_REGISTER_PATH": str(missing_path)}):
            with self.assertRaisesRegex(
                InvoiceRegisterError, "OneDrive is running and has synced"
            ):
                ensure_register_exists()
        self.assertFalse(missing_path.parent.exists())

    def test_adds_summary_multiple_item_rows_tax_and_numeric_cells(self):
        result = add_invoice(
            make_invoice("INV-MULTI", item_amounts=[40, 60]),
            validation_status="not_verifiable",
        )

        self.assertEqual(result.status, "added")
        workbook = self._load()
        try:
            summary = workbook[INVOICE_SUMMARY_SHEET]
            items = workbook[ITEM_DETAILS_SHEET]
            tax = workbook[TAX_DETAILS_SHEET]
            summary_row = self.initial_max_rows[INVOICE_SUMMARY_SHEET] + 1
            first_item_row = self.initial_max_rows[ITEM_DETAILS_SHEET] + 1
            tax_row = self.initial_max_rows[TAX_DETAILS_SHEET] + 1
            self.assertEqual(summary.max_row, summary_row)
            self.assertEqual(items.max_row, first_item_row + 1)
            self.assertEqual(tax.max_row, tax_row)
            self.assertEqual(summary.cell(summary_row, 24).value, "not_verifiable")
            self.assertEqual(summary.cell(summary_row, 12).value, 100)
            self.assertEqual(tax.cell(tax_row, 4).value, 2.5)
            self.assertEqual(tax.cell(tax_row, 5).value, 2.5)
            self.assertEqual(tax.cell(tax_row, 10).value, 5)
            self.assertEqual(items.cell(first_item_row, 1).value, "INV-MULTI")
            self.assertEqual(items.cell(first_item_row + 1, 1).value, "INV-MULTI")
            self.assertIsNone(items.cell(first_item_row, 9).value)
            self.assertIsNone(items.cell(first_item_row, 10).value)
            for cell in (
                summary.cell(summary_row, 12),
                summary.cell(summary_row, 18),
                items.cell(first_item_row, 5),
                items.cell(first_item_row, 7),
                items.cell(first_item_row, 8),
                tax.cell(tax_row, 4),
                tax.cell(tax_row, 10),
            ):
                self.assertIsInstance(cell.value, (int, float))
                self.assertEqual(cell.data_type, "n")
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_multiple_invoices_preserve_earlier_rows(self):
        self.assertEqual(add_invoice(make_invoice("INV-A"), "passed").status, "added")
        self.assertEqual(add_invoice(make_invoice("INV-B"), "passed").status, "added")

        workbook = self._load()
        try:
            self.assertEqual(
                workbook[INVOICE_SUMMARY_SHEET].max_row,
                self.initial_max_rows[INVOICE_SUMMARY_SHEET] + 2,
            )
            self.assertEqual(
                workbook[ITEM_DETAILS_SHEET].max_row,
                self.initial_max_rows[ITEM_DETAILS_SHEET] + 2,
            )
            self.assertEqual(
                workbook[TAX_DETAILS_SHEET].max_row,
                self.initial_max_rows[TAX_DETAILS_SHEET] + 2,
            )
            summary_first_new = self.initial_max_rows[INVOICE_SUMMARY_SHEET] + 1
            self.assertEqual(
                [
                    workbook[INVOICE_SUMMARY_SHEET].cell(row, 1).value
                    for row in (summary_first_new, summary_first_new + 1)
                ],
                ["INV-A", "INV-B"],
            )
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_preserves_existing_rows_and_cell_formatting(self):
        self.assertEqual(add_invoice(make_invoice("INV-OLD"), "passed").status, "added")
        workbook = self._load()
        try:
            fill = PatternFill(fill_type="solid", fgColor="FFFF00")
            summary_old = self.initial_max_rows[INVOICE_SUMMARY_SHEET] + 1
            item_old = self.initial_max_rows[ITEM_DETAILS_SHEET] + 1
            tax_old = self.initial_max_rows[TAX_DETAILS_SHEET] + 1
            for sheet_name, cell_coordinate in (
                (INVOICE_SUMMARY_SHEET, f"A{summary_old}"),
                (ITEM_DETAILS_SHEET, f"C{item_old}"),
                (TAX_DETAILS_SHEET, f"A{tax_old}"),
            ):
                workbook[sheet_name][cell_coordinate].fill = fill
            workbook[INVOICE_SUMMARY_SHEET][f"L{summary_old}"].number_format = '"$"#,##0.00'
            workbook.save(self.register_path)
        finally:
            workbook.close()

        self.assertEqual(add_invoice(make_invoice("INV-NEW"), "passed").status, "added")

        workbook = self._load()
        try:
            summary_new = self.initial_max_rows[INVOICE_SUMMARY_SHEET] + 2
            item_old = self.initial_max_rows[ITEM_DETAILS_SHEET] + 1
            tax_old = self.initial_max_rows[TAX_DETAILS_SHEET] + 1
            self.assertEqual(
                workbook[INVOICE_SUMMARY_SHEET][f"A{summary_old}"].value,
                "INV-OLD",
            )
            self.assertEqual(
                workbook[INVOICE_SUMMARY_SHEET][f"A{summary_new}"].value,
                "INV-NEW",
            )
            self.assertEqual(
                workbook[INVOICE_SUMMARY_SHEET][f"A{summary_old}"].fill.fgColor.rgb,
                "00FFFF00",
            )
            self.assertEqual(
                workbook[ITEM_DETAILS_SHEET][f"C{item_old}"].fill.fgColor.rgb,
                "00FFFF00",
            )
            self.assertEqual(
                workbook[TAX_DETAILS_SHEET][f"A{tax_old}"].fill.fgColor.rgb,
                "00FFFF00",
            )
            self.assertEqual(
                workbook[INVOICE_SUMMARY_SHEET][f"L{summary_old}"].number_format,
                '"$"#,##0.00',
            )
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_workbook_data_survives_a_backend_process_restart(self):
        self.assertEqual(
            add_invoice(make_invoice("INV-PERSIST"), "passed").status,
            "added",
        )
        subprocess.run(
            [
                sys.executable,
                "-c",
                "from invoice_register import ensure_register_exists; "
                "ensure_register_exists()",
            ],
            cwd=Path(invoice_register.__file__).resolve().parent,
            env=os.environ.copy(),
            check=True,
            capture_output=True,
            text=True,
        )

        workbook = self._load()
        try:
            summary_row = self.initial_max_rows[INVOICE_SUMMARY_SHEET] + 1
            item_row = self.initial_max_rows[ITEM_DETAILS_SHEET] + 1
            tax_row = self.initial_max_rows[TAX_DETAILS_SHEET] + 1
            self.assertEqual(
                workbook[INVOICE_SUMMARY_SHEET].cell(summary_row, 1).value,
                "INV-PERSIST",
            )
            self.assertEqual(
                workbook[ITEM_DETAILS_SHEET].cell(item_row, 1).value,
                "INV-PERSIST",
            )
            self.assertEqual(
                workbook[TAX_DETAILS_SHEET].cell(tax_row, 1).value,
                "INV-PERSIST",
            )
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_duplicate_key_ignores_case_and_whitespace(self):
        first = make_invoice("INV 001", "GST IN 123")
        duplicate = make_invoice("inv001", "gstin123")

        self.assertEqual(add_invoice(first, "passed").status, "added")
        result = add_invoice(duplicate, "passed")

        self.assertEqual(result.status, "duplicate")
        workbook = self._load()
        try:
            for sheet_name in SHEET_HEADERS:
                self.assertEqual(
                    workbook[sheet_name].max_row,
                    self.initial_max_rows[sheet_name] + 1,
                )
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_formula_like_invoice_text_is_saved_as_plain_text(self):
        malicious_looking_invoice = make_invoice("=1+1")

        self.assertEqual(
            add_invoice(malicious_looking_invoice, "passed").status,
            "added",
        )
        workbook = self._load()
        try:
            cell = workbook[INVOICE_SUMMARY_SHEET].cell(
                self.initial_max_rows[INVOICE_SUMMARY_SHEET] + 1,
                1,
            )
            self.assertEqual(cell.value, "=1+1")
            self.assertEqual(cell.data_type, "s")
        finally:
            workbook.close()

    def test_missing_identity_is_not_assumed_unique(self):
        missing_invoice_number = add_invoice(
            make_invoice(invoice_number=None), "passed"
        )
        missing_seller_gstin = add_invoice(
            make_invoice("INV-NO-GSTIN", seller_gstin=None), "passed"
        )

        self.assertEqual(missing_invoice_number.status, "not_added")
        self.assertEqual(missing_seller_gstin.status, "not_added")
        self.assertIn("required", missing_invoice_number.message)
        workbook = self._load()
        try:
            for sheet_name in SHEET_HEADERS:
                self.assertEqual(
                    workbook[sheet_name].max_row,
                    self.initial_max_rows[sheet_name],
                )
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_concurrent_adds_do_not_lose_rows_or_duplicate_records(self):
        unique_invoices = [
            make_invoice(f"INV-CONCURRENT-{index}") for index in range(6)
        ]
        with ThreadPoolExecutor(max_workers=6) as executor:
            unique_results = list(
                executor.map(
                    lambda invoice: add_invoice(invoice, "passed"),
                    unique_invoices,
                )
            )
        self.assertTrue(all(result.status == "added" for result in unique_results))

        same_invoice = make_invoice("INV-RACE")
        with ThreadPoolExecutor(max_workers=6) as executor:
            duplicate_results = list(
                executor.map(
                    lambda _index: add_invoice(same_invoice, "passed"),
                    range(6),
                )
            )
        self.assertEqual(
            [result.status for result in duplicate_results].count("added"), 1
        )
        self.assertEqual(
            [result.status for result in duplicate_results].count("duplicate"), 5
        )

        workbook = self._load()
        try:
            for sheet_name in SHEET_HEADERS:
                self.assertEqual(
                    workbook[sheet_name].max_row,
                    self.initial_max_rows[sheet_name] + 7,
                )
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_failed_save_leaves_original_workbook_without_partial_rows(self):
        self.assertEqual(add_invoice(make_invoice("INV-EXISTING"), "passed").status, "added")
        original_bytes = self.register_path.read_bytes()

        with patch.object(
            invoice_register,
            "save_workbook_atomically",
            side_effect=OSError("simulated workbook write failure"),
        ):
            with self.assertRaises(InvoiceRegisterError):
                add_invoice(make_invoice("INV-FAILED"), "passed")

        self.assertEqual(self.register_path.read_bytes(), original_bytes)
        self.assertEqual(list(self.register_path.parent.glob(".*.tmp.xlsx")), [])
        workbook = self._load()
        try:
            for sheet_name in SHEET_HEADERS:
                self.assertEqual(
                    workbook[sheet_name].max_row,
                    self.initial_max_rows[sheet_name] + 1,
                )
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_download_endpoint_returns_the_persistent_register(self):
        response = TestClient(main.app).get("/download-invoice-register")

        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            response.headers["content-disposition"],
            'attachment; filename="Invoices.xlsx"',
        )
        workbook = load_workbook(BytesIO(response.content))
        try:
            self.assertEqual(workbook.sheetnames, list(SHEET_HEADERS))
        finally:
            workbook.close()

    def test_legacy_register_requires_an_explicit_configured_path(self):
        with patch.dict(os.environ, {}, clear=True):
            with self.assertRaisesRegex(
                InvoiceRegisterError,
                "INVOICE_REGISTER_PATH",
            ):
                invoice_register.get_register_path()

    def test_upload_adds_after_validation_and_duplicates_are_not_appended(self):
        invoice = make_invoice("INV-UPLOAD")
        analysis = InvoiceAnalysisResult(
            extraction=invoice,
            model="gpt-6-luna",
            provider_usage=SimpleNamespace(
                input_tokens=100,
                output_tokens=50,
                total_tokens=150,
                input_tokens_details=SimpleNamespace(cached_tokens=0),
            ),
        )

        with patch(
            "main.analyze_invoice_file",
            new=AsyncMock(return_value=analysis),
        ) as analyze:
            client = TestClient(main.app)
            added = client.post(
                "/upload-invoice",
                files={"file": ("invoice.png", make_png(), "image/png")},
            )
            duplicate = client.post(
                "/upload-invoice",
                files={"file": ("invoice.png", make_png(), "image/png")},
            )

        self.assertEqual(added.status_code, 200)
        self.assertEqual(added.json()["register"]["status"], "added")
        self.assertEqual(duplicate.status_code, 200)
        self.assertEqual(duplicate.json()["register"]["status"], "duplicate")
        self.assertEqual(analyze.await_count, 2)
        workbook = self._load()
        try:
            for sheet_name in SHEET_HEADERS:
                self.assertEqual(
                    workbook[sheet_name].max_row,
                    self.initial_max_rows[sheet_name] + 1,
                )
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_failed_arithmetic_validation_does_not_add_invoice(self):
        invoice = make_invoice("INV-INVALID", item_amounts=[90], subtotal=100)
        analysis = InvoiceAnalysisResult(
            extraction=invoice,
            model="gpt-6-luna",
            provider_usage=None,
        )

        with patch(
            "main.analyze_invoice_file",
            new=AsyncMock(return_value=analysis),
        ):
            response = TestClient(main.app).post(
                "/upload-invoice",
                files={"file": ("invoice.png", make_png(), "image/png")},
            )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()["register"]["status"], "not_added")
        self.assertTrue(
            any(check["status"] == "failed" for check in response.json()["validations"])
        )
        workbook = self._load()
        try:
            for sheet_name in SHEET_HEADERS:
                self.assertEqual(
                    workbook[sheet_name].max_row,
                    self.initial_max_rows[sheet_name],
                )
            self._assert_initial_rows_preserved(workbook)
        finally:
            workbook.close()

    def test_register_write_failure_preserves_extraction_and_usage_response(self):
        analysis = InvoiceAnalysisResult(
            extraction=make_invoice("INV-WRITE-FAIL"),
            model="gpt-6-luna",
            provider_usage=None,
        )

        with (
            patch(
                "main.analyze_invoice_file",
                new=AsyncMock(return_value=analysis),
            ),
            patch(
                "main.add_invoice",
                side_effect=InvoiceRegisterError("safe test write error"),
            ),
        ):
            response = TestClient(main.app).post(
                "/upload-invoice",
                files={"file": ("invoice.png", make_png(), "image/png")},
            )

        self.assertEqual(response.status_code, 503)
        body = response.json()
        self.assertIn("extraction", body)
        self.assertIn("usage", body)
        self.assertEqual(body["register"]["status"], "not_added")
        self.assertIn("write failed", body["detail"])

    def test_upload_reports_unsynced_workbook_without_modifying_it(self):
        workbook = self._load()
        try:
            for sheet in workbook.worksheets:
                for row in sheet.iter_rows():
                    for cell in row:
                        cell.value = None
            workbook.save(self.register_path)
        finally:
            workbook.close()
        original_bytes = self.register_path.read_bytes()
        analysis = InvoiceAnalysisResult(
            extraction=make_invoice("INV-NOT-SYNCED"),
            model="gpt-6-luna",
            provider_usage=None,
        )

        with patch(
            "main.analyze_invoice_file",
            new=AsyncMock(return_value=analysis),
        ):
            response = TestClient(main.app).post(
                "/upload-invoice",
                files={"file": ("invoice.png", make_png(), "image/png")},
            )

        self.assertEqual(response.status_code, 503)
        self.assertIn(
            "Verify OneDrive has finished syncing",
            response.json()["register"]["message"],
        )
        self.assertEqual(response.json()["register"]["status"], "not_added")
        self.assertEqual(self.register_path.read_bytes(), original_bytes)


if __name__ == "__main__":
    unittest.main()
