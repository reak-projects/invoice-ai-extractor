import os
import tempfile
import unittest
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from invoice_models import InvoiceExtraction, NumberValue
from purchase_import_writer import (
    FORMULA_COLUMNS,
    PURCHASE_IMPORT_HEADERS,
    PurchaseImportError,
    PurchaseImportSchemaError,
    add_purchase_import_invoice,
    ensure_purchase_import_available,
)


def _text(value=None):
    return {
        "value": value,
        "status": "found" if value is not None else "missing",
    }


def _number(value=None):
    return {
        "value": value,
        "status": "found" if value is not None else "missing",
    }


def _invoice(invoice_number="PUR-001", items=None):
    item_values = items or [
        {
            "description": "Widget",
            "item_code": "ITEM-001",
            "brand": "Widget Brand",
            "hsn_sac": "1234",
            "quantity": 2,
            "unit": "pcs",
            "rate": 50,
            "discount_percentage": 0,
            "extra_discount_percentage": 0,
            "discount_amount": 0,
            "net_rate": 50,
            "gst_percentage": 18,
            "taxable_amount": 100,
        }
    ]
    return InvoiceExtraction.model_validate(
        {
            "invoice": {
                "invoice_number": _text(invoice_number),
                "invoice_date": _text("2026-12-01"),
                "due_date": _text(),
                "irn": _text(),
                "acknowledgement_number": _text(),
                "acknowledgement_date": _text(),
            },
            "seller": {
                "company_name": _text("Supplier Co"),
                "address": _text(),
                "gstin": _text("29TESTGSTIN1Z5"),
                "state": _text(),
            },
            "buyer": {
                "company_name": _text("Buyer Co"),
                "address": _text(),
                "gstin": _text(),
                "state": _text(),
            },
            "items": [
                {
                    "description": _text(item["description"]),
                    "item_code": _text(item.get("item_code")),
                    "brand": _text(item.get("brand")),
                    "handwritten_mrp": _number(item.get("handwritten_mrp")),
                    "hsn_sac": _text(item.get("hsn_sac")),
                    "quantity": _number(item.get("quantity")),
                    "unit": _text(item.get("unit")),
                    "rate": _number(item.get("rate")),
                    "discount_percentage": _number(
                        item.get("discount_percentage")
                    ),
                    "extra_discount_percentage": _number(
                        item.get("extra_discount_percentage")
                    ),
                    "discount_amount": _number(item.get("discount_amount")),
                    "net_rate": _number(item.get("net_rate", item.get("rate"))),
                    "gst_percentage": _number(item.get("gst_percentage", 18)),
                    "taxable_amount": _number(item.get("taxable_amount")),
                }
                for item in item_values
            ],
            "tax": {
                "cgst_rate": _number(9),
                "cgst_amount": _number(9),
                "sgst_rate": _number(9),
                "sgst_amount": _number(9),
                "igst_rate": _number(),
                "igst_amount": _number(),
                "total_tax": _number(18),
            },
            "totals": {
                "subtotal": _number(100),
                "rounding_adjustment": _number(0),
                "grand_total": _number(118),
                "amount_in_words": _text("One hundred eighteen"),
            },
        }
    )


def _workbook_snapshot(path, sheet_name):
    workbook = load_workbook(path, data_only=False)
    try:
        sheet = workbook[sheet_name]
        values = tuple(
            tuple(cell.value for cell in row)
            for row in sheet.iter_rows(
                min_row=1,
                max_row=sheet.max_row,
                max_col=sheet.max_column,
            )
        )
        styles = tuple(
            tuple(
                (
                    cell.style_id,
                    cell.number_format,
                    cell.fill.fill_type,
                    cell.fill.fgColor.rgb,
                )
                for cell in row
            )
            for row in sheet.iter_rows(
                min_row=1,
                max_row=sheet.max_row,
                max_col=sheet.max_column,
            )
        )
        columns = tuple(
            sorted(
                (
                    key,
                    dimension.hidden,
                    dimension.width,
                    dimension.bestFit,
                )
                for key, dimension in sheet.column_dimensions.items()
            )
        )
        rows = tuple(
            sorted(
                (
                    key,
                    dimension.height,
                    dimension.hidden,
                    dimension.outlineLevel,
                    dimension.collapsed,
                )
                for key, dimension in sheet.row_dimensions.items()
            )
        )
        return (
            values,
            styles,
            columns,
            rows,
            tuple(sorted(str(merged) for merged in sheet.merged_cells.ranges)),
            sheet.sheet_state,
            sheet.freeze_panes,
        )
    finally:
        workbook.close()


class PurchaseImportWriterTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary_directory.cleanup)
        self.workbook_path = Path(self.temporary_directory.name) / (
            "purchase_imports_file.xlsx"
        )
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Sheet1"
        sheet.append(PURCHASE_IMPORT_HEADERS)
        sheet.append(["OLD-001", "2026-11-01", None, None, None, None, None,
                      "Existing supplier", "29 OLDGSTIN", *([None] * 37)])
        for column, formula_factory in FORMULA_COLUMNS.items():
            sheet.cell(row=2, column=column, value=formula_factory(2))
        sheet["A2"].fill = PatternFill(fill_type="solid", fgColor="FFFF00")
        sheet["C2"].number_format = "mm-dd-yy"
        sheet["R2"].number_format = '"$"#,##0.00'
        sheet.column_dimensions["C"].hidden = True
        sheet.column_dimensions["C"].width = 28
        sheet.column_dimensions["Q"].width = 16

        sheet2 = workbook.create_sheet("Sheet2")
        sheet2["A1"] = "Do not change"
        sheet2["A2"] = "=1+1"
        sheet2["B2"].fill = PatternFill(fill_type="solid", fgColor="FF00FF")
        sheet2.column_dimensions["B"].hidden = True
        sheet2.column_dimensions["B"].width = 31
        sheet2.sheet_state = "visible"
        workbook.save(self.workbook_path)
        workbook.close()

        self.environment = patch.dict(
            os.environ,
            {"PURCHASE_IMPORTS_PATH": str(self.workbook_path)},
            clear=True,
        )
        self.environment.start()
        self.addCleanup(self.environment.stop)

    def _load(self):
        return load_workbook(self.workbook_path, data_only=False)

    def test_availability_check_returns_the_existing_valid_workbook(self):
        self.assertEqual(
            ensure_purchase_import_available(),
            self.workbook_path.resolve(),
        )

    def test_availability_check_does_not_create_a_missing_workbook(self):
        self.workbook_path.unlink()

        with self.assertRaisesRegex(PurchaseImportError, "was not found"):
            ensure_purchase_import_available()

        self.assertFalse(self.workbook_path.exists())

    def test_appends_one_mapped_item_and_formula_cells(self):
        sheet2_before = _workbook_snapshot(self.workbook_path, "Sheet2")

        result = add_purchase_import_invoice(_invoice())

        self.assertEqual(result.status, "added")
        workbook = self._load()
        try:
            sheet = workbook["Sheet1"]
            row = 3
            self.assertEqual(sheet.max_row, row)
            self.assertEqual(sheet.cell(row, 1).value, "PUR-001")
            self.assertEqual(sheet.cell(row, 2).value, "2026-12-01")
            self.assertEqual(sheet.cell(row, 3).value.date(), date.today())
            self.assertEqual(sheet.cell(row, 7).value, "Widget Brand")
            self.assertEqual(sheet.cell(row, 8).value, "Supplier Co")
            self.assertEqual(sheet.cell(row, 9).value, "29TESTGSTIN1Z5")
            self.assertEqual(sheet.cell(row, 11).value, "ITEM-001")
            self.assertEqual(sheet.cell(row, 12).value, "Widget")
            self.assertEqual(sheet.cell(row, 13).value, "1234")
            self.assertEqual(sheet.cell(row, 14).value, "pcs")
            self.assertEqual(sheet.cell(row, 17).value, 2)
            self.assertEqual(sheet.cell(row, 18).value, 50)
            self.assertEqual(sheet.cell(row, 42).value, 50)
            self.assertEqual(sheet.cell(row, 28).value, 9)
            self.assertEqual(sheet.cell(row, 30).value, 9)
            self.assertIsNone(sheet.cell(row, 32).value)
            self.assertEqual(sheet.cell(row, 36).value, 0)
            self.assertEqual(sheet.cell(row, 19).value, "=Q3*R3")
            self.assertEqual(sheet.cell(row, 29).value, "=S3*AB3%")
            self.assertEqual(sheet.cell(row, 31).value, "=S3*AD3%")
            self.assertEqual(sheet.cell(row, 33).value, "=S3*AF3%")
            self.assertEqual(sheet.cell(row, 37).value, "=S3+AC3+AE3+AG3")
            self.assertEqual(sheet["A2"].value, "OLD-001")
            self.assertEqual(sheet["A2"].fill.fgColor.rgb, "00FFFF00")
            self.assertEqual(sheet["R3"].number_format, '"$"#,##0.00')
            self.assertTrue(sheet.column_dimensions["C"].hidden)
            self.assertEqual(sheet.column_dimensions["C"].width, 28)
            self.assertEqual(sheet["C3"].number_format, "mm-dd-yy")
        finally:
            workbook.close()
        self.assertEqual(
            _workbook_snapshot(self.workbook_path, "Sheet2"),
            sheet2_before,
        )

    def test_appends_multiple_items_with_repeated_invoice_fields(self):
        invoice = _invoice(
            items=[
                {
                    "description": "First item",
                    "quantity": 1,
                    "rate": 25,
                    "taxable_amount": 25,
                },
                {
                    "description": "Second item",
                    "quantity": 3,
                    "rate": 15,
                    "taxable_amount": 45,
                },
            ]
        )

        self.assertEqual(add_purchase_import_invoice(invoice).status, "added")
        workbook = self._load()
        try:
            sheet = workbook["Sheet1"]
            self.assertEqual(sheet.max_row, 4)
            self.assertEqual(sheet["A3"].value, "PUR-001")
            self.assertEqual(sheet["A4"].value, "PUR-001")
            self.assertEqual(sheet["B3"].value, "2026-12-01")
            self.assertEqual(sheet["B4"].value, "2026-12-01")
            self.assertEqual(sheet["C3"].value.date(), date.today())
            self.assertEqual(sheet["C4"].value.date(), date.today())
            self.assertEqual(sheet["H3"].value, "Supplier Co")
            self.assertEqual(sheet["H4"].value, "Supplier Co")
            self.assertEqual(sheet["L3"].value, "First item")
            self.assertEqual(sheet["L4"].value, "Second item")
            self.assertEqual(sheet["Q4"].value, 3)
            self.assertEqual(sheet["S4"].value, "=Q4*R4")
            self.assertEqual(sheet["AK4"].value, "=S4+AC4+AE4+AG4")
        finally:
            workbook.close()

    def test_megha_rate_fields_map_to_the_correct_workbook_columns(self):
        invoice = _invoice(
            "2627/11794",
            items=[
                {
                    "description": "First item",
                    "item_code": "MEI 300610",
                    "brand": "MEI",
                    "hsn_sac": "87089900",
                    "quantity": 2,
                    "rate": 4386,
                    "discount_percentage": 40,
                    "extra_discount_percentage": 10,
                    "discount_amount": 0,
                    "net_rate": 2368.44,
                    "gst_percentage": 18,
                    "taxable_amount": 4736.88,
                },
                {
                    "description": "Second item",
                    "item_code": "6519004E002C",
                    "brand": "CEEKAY",
                    "hsn_sac": "87089300",
                    "quantity": 1,
                    "rate": 2654,
                    "discount_percentage": 29,
                    "extra_discount_percentage": 10,
                    "discount_amount": 50,
                    "net_rate": 1645.91,
                    "gst_percentage": 18,
                    "taxable_amount": 1645.91,
                },
            ],
        )
        invoice.tax.igst_rate = NumberValue(value=0, status="found")
        invoice.tax.igst_amount = NumberValue(value=0, status="found")
        invoice.seller.company_name.value = "MEGHA MOTORS"
        invoice.items[1].handwritten_mrp = NumberValue(value=3715, status="found")
        received_date = date(2026, 12, 29)
        sheet2_before = _workbook_snapshot(self.workbook_path, "Sheet2")

        with patch.dict(
            os.environ,
            {
                "PURCHASE_ITEM_REFERENCE_MAP": (
                    '{"MEI 300610":{"item_code":"MEI CB 300610","brand":"WABCO"},'
                    '"6519004E002C":{"brand":"WABCO"}}'
                ),
                "PURCHASE_SUPPLIER_LABEL_MAP": (
                    '{"MEGHA MOTORS":"MEGHA MOTORS (PURCHASE)"}'
                ),
            },
        ):
            result = add_purchase_import_invoice(
                invoice,
                received_date=received_date,
            )

        self.assertEqual(invoice.items[0].item_code.value, "MEI 300610")
        self.assertEqual(invoice.items[0].brand.value, "MEI")
        self.assertEqual(invoice.seller.company_name.value, "MEGHA MOTORS")
        self.assertEqual(result.status, "added")
        workbook = self._load()
        try:
            sheet = workbook["Sheet1"]
            self.assertEqual(
                [(sheet[f"G{row}"].value, sheet[f"K{row}"].value, sheet[f"M{row}"].value)
                 for row in (3, 4)],
                [
                    ("WABCO", "MEI CB 300610", "87089900"),
                    ("WABCO", "6519004E002C", "87089300"),
                ],
            )
            self.assertEqual(sheet["H3"].value, "MEGHA MOTORS (PURCHASE)")
            self.assertEqual(
                [
                    (
                        sheet[f"C{row}"].value.date(),
                        sheet[f"Q{row}"].value,
                        sheet[f"R{row}"].value,
                        sheet[f"AP{row}"].value,
                    )
                    for row in (3, 4)
                ],
                [
                    (received_date, 2, 2368.44, 4386),
                    (received_date, 1, 1645.91, 2654),
                ],
            )
            for row in (3, 4):
                self.assertEqual(sheet[f"S{row}"].value, f"=Q{row}*R{row}")
                self.assertEqual(sheet[f"AC{row}"].value, f"=S{row}*AB{row}%")
                self.assertEqual(sheet[f"AE{row}"].value, f"=S{row}*AD{row}%")
                self.assertEqual(sheet[f"AG{row}"].value, f"=S{row}*AF{row}%")
                self.assertEqual(
                    sheet[f"AK{row}"].value,
                    f"=S{row}+AC{row}+AE{row}+AG{row}",
                )
                self.assertEqual(sheet[f"AB{row}"].value, 9)
                self.assertEqual(sheet[f"AD{row}"].value, 9)
                self.assertEqual(sheet[f"AF{row}"].value, 0)
        finally:
            workbook.close()

        computed = []
        for quantity, net_rate in ((2, Decimal("2368.44")), (1, Decimal("1645.91"))):
            taxable = Decimal(quantity) * net_rate
            cgst = (taxable * Decimal("9") / 100).quantize(
                Decimal("0.01"),
                rounding=ROUND_HALF_UP,
            )
            sgst = cgst
            computed.append((taxable, cgst, sgst, taxable + cgst + sgst))
        self.assertEqual(
            computed,
            [
                (Decimal("4736.88"), Decimal("426.32"), Decimal("426.32"),
                 Decimal("5589.52")),
                (Decimal("1645.91"), Decimal("148.13"), Decimal("148.13"),
                 Decimal("1942.17")),
            ],
        )
        self.assertEqual(
            _workbook_snapshot(self.workbook_path, "Sheet2"),
            sheet2_before,
        )

    def test_missing_or_unreadable_printed_rate_leaves_workbook_mrp_blank(self):
        for row, status in enumerate(("missing", "unreadable"), start=3):
            with self.subTest(status=status):
                invoice = _invoice(f"NO-RATE-{status}")
                invoice.items[0].rate = NumberValue(value=None, status=status)

                self.assertEqual(
                    add_purchase_import_invoice(invoice).status,
                    "added",
                )
                workbook = self._load()
                try:
                    self.assertIsNone(workbook["Sheet1"][f"AP{row}"].value)
                finally:
                    workbook.close()

    def test_normalized_duplicate_is_rejected_without_partial_rows(self):
        original_sheet2 = _workbook_snapshot(self.workbook_path, "Sheet2")
        invoice = _invoice(" old-001 ")
        invoice.seller.gstin = invoice.seller.gstin.model_copy(
            update={"value": "29 oldgstin"}
        )
        original_bytes = self.workbook_path.read_bytes()

        result = add_purchase_import_invoice(invoice)

        self.assertEqual(result.status, "duplicate")
        self.assertEqual(self.workbook_path.read_bytes(), original_bytes)
        self.assertEqual(
            _workbook_snapshot(self.workbook_path, "Sheet2"),
            original_sheet2,
        )

    def test_missing_optional_extracted_fields_are_left_blank(self):
        invoice = _invoice(
            items=[
                {
                    "description": "Only known fields",
                    "quantity": 1,
                    "rate": 10,
                    "taxable_amount": 10,
                }
            ]
        )
        invoice.invoice.invoice_date = invoice.invoice.invoice_date.model_copy(
            update={"value": None, "status": "missing"}
        )

        self.assertEqual(add_purchase_import_invoice(invoice).status, "added")
        workbook = self._load()
        try:
            sheet = workbook["Sheet1"]
            for column in (2, 4, 5, 6, 10, 14, 15, 16, 20):
                self.assertIsNone(sheet.cell(3, column).value)
            self.assertEqual(sheet.cell(3, 3).value.date(), date.today())
            self.assertIsNone(sheet.cell(3, 7).value)
            self.assertIsNone(sheet.cell(3, 11).value)
            self.assertIsNone(sheet.cell(3, 13).value)
            self.assertEqual(sheet.cell(3, 12).value, "Only known fields")
            self.assertEqual(sheet.cell(3, 19).value, "=Q3*R3")
            self.assertEqual(sheet.cell(3, 42).value, 10)
            self.assertNotEqual(sheet.cell(3, 3).value, "2026-12-01")
        finally:
            workbook.close()

    def test_sheet2_and_existing_sheet1_records_and_formatting_are_preserved(self):
        sheet1_before = _workbook_snapshot(self.workbook_path, "Sheet1")
        sheet2_before = _workbook_snapshot(self.workbook_path, "Sheet2")

        add_purchase_import_invoice(_invoice())

        sheet1_after = _workbook_snapshot(self.workbook_path, "Sheet1")
        sheet2_after = _workbook_snapshot(self.workbook_path, "Sheet2")
        self.assertEqual(sheet1_after[0][1], sheet1_before[0][1])
        self.assertEqual(sheet1_after[2], sheet1_before[2])
        self.assertEqual(sheet2_after, sheet2_before)

    def test_rejects_bad_headers_without_modifying_workbook(self):
        workbook = self._load()
        try:
            workbook["Sheet1"]["A1"] = "Wrong header"
            workbook.save(self.workbook_path)
        finally:
            workbook.close()
        original_bytes = self.workbook_path.read_bytes()

        with self.assertRaises(PurchaseImportSchemaError):
            add_purchase_import_invoice(_invoice())

        self.assertEqual(self.workbook_path.read_bytes(), original_bytes)

    def test_failed_atomic_save_leaves_original_workbook_unchanged(self):
        original_bytes = self.workbook_path.read_bytes()

        with patch(
            "purchase_import_writer.save_workbook_atomically",
            side_effect=OSError("test save failure"),
        ):
            with self.assertRaisesRegex(
                PurchaseImportError,
                "no invoice rows were added",
            ):
                add_purchase_import_invoice(_invoice())

        self.assertEqual(self.workbook_path.read_bytes(), original_bytes)

    def test_missing_workbook_is_not_created(self):
        self.workbook_path.unlink()

        with self.assertRaisesRegex(PurchaseImportError, "No workbook was created"):
            add_purchase_import_invoice(_invoice())

        self.assertFalse(self.workbook_path.exists())

    def test_rejects_unreadable_workbook_without_modifying_it(self):
        self.workbook_path.write_bytes(b"not an xlsx workbook")
        original_bytes = self.workbook_path.read_bytes()

        with self.assertRaisesRegex(PurchaseImportError, "no invoice rows were added"):
            add_purchase_import_invoice(_invoice())

        self.assertEqual(self.workbook_path.read_bytes(), original_bytes)
