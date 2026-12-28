import fcntl
import os
import re
import tempfile
import unicodedata
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterator, Literal
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from invoice_models import InvoiceExtraction

REGISTER_FILENAME = "Invoices.xlsx"
BACKEND_DIR = Path(__file__).resolve().parent
DEFAULT_REGISTER_PATH = Path(
    "/Users/regencypatel/Library/CloudStorage/OneDrive-Personal/Invoices.xlsx"
)

INVOICE_SUMMARY_SHEET = "Invoice summary"
ITEM_DETAILS_SHEET = "Items detail"
TAX_DETAILS_SHEET = "tax details"

SHEET_HEADERS = {
    INVOICE_SUMMARY_SHEET: (
        "Invoice Number",
        "Invoice Date",
        "Due Date",
        "Seller Name",
        "Seller Address",
        "Seller GSTIN",
        "Seller State",
        "Buyer Name",
        "Buyer Address",
        "Buyer GSTIN",
        "Buyer State",
        "Taxable Amount (Subtotal)",
        "CGST Amount",
        "SGST Amount",
        "IGST Amount",
        "Total Tax",
        "Rounding",
        "Grand Total",
        "Amount in Words",
        "IRN",
        "Acknowledgement Number",
        "Acknowledgement Date",
        "Extraction Timestamp (UTC)",
        "Validation Status",
    ),
    ITEM_DETAILS_SHEET: (
        "Invoice Number",
        "Seller GSTIN",
        "Item Description",
        "HSN/SAC",
        "Quantity",
        "Unit",
        "Rate",
        "Taxable Value",
        "GST Rate",
        "GST Amount",
    ),
    TAX_DETAILS_SHEET: (
        "Invoice Number",
        "Seller GSTIN",
        "Taxable Amount (Subtotal)",
        "CGST Rate",
        "CGST Amount",
        "SGST Rate",
        "SGST Amount",
        "IGST Rate",
        "IGST Amount",
        "Total Tax",
        "Rounding",
        "Grand Total",
    ),
}


class InvoiceRegisterError(RuntimeError):
    pass


class InvoiceRegisterSchemaError(InvoiceRegisterError):
    pass


@dataclass(frozen=True)
class InvoiceRegisterResult:
    status: Literal["added", "duplicate", "not_added"]
    message: str


def get_register_path() -> Path:
    configured_path = os.environ.get("INVOICE_REGISTER_PATH", "").strip()
    if configured_path:
        path = Path(configured_path).expanduser()
        if not path.is_absolute():
            path = BACKEND_DIR / path
        return path.resolve()
    return DEFAULT_REGISTER_PATH


@contextmanager
def _exclusive_file_lock(path: Path) -> Iterator[None]:
    if not path.parent.is_dir():
        raise InvoiceRegisterError(
            f"The master workbook folder is unavailable at {path.parent}. "
            "Make sure OneDrive is running and has synced the folder. "
            "No workbook was created."
        )
    lock_path = path.with_name(f"{path.name}.lock")
    with lock_path.open("a+b") as lock_file:
        fcntl.flock(lock_file.fileno(), fcntl.LOCK_EX)
        try:
            yield
        finally:
            fcntl.flock(lock_file.fileno(), fcntl.LOCK_UN)


def _validate_workbook_schema(workbook) -> None:
    expected_sheet_names = list(SHEET_HEADERS)
    if workbook.sheetnames != expected_sheet_names:
        raise InvoiceRegisterSchemaError(
            "The supplied invoice register must contain exactly these worksheets "
            f"in order: {', '.join(expected_sheet_names)}. The workbook was left unchanged."
        )

    for sheet_name, headers in SHEET_HEADERS.items():
        sheet = workbook[sheet_name]

        existing_headers = [cell.value for cell in sheet[1]]
        while existing_headers and existing_headers[-1] is None:
            existing_headers.pop()

        if tuple(existing_headers) != headers:
            raise InvoiceRegisterSchemaError(
                f"Worksheet '{sheet_name}' is missing the expected headers or "
                "has unexpected columns. Verify OneDrive has finished syncing "
                "the master workbook. The workbook was left unchanged."
            )


def _load_existing_workbook(path: Path):
    if not path.is_file():
        raise InvoiceRegisterError(
            f"The configured master workbook was not found at {path}. "
            "Make sure OneDrive has downloaded and synced the file. "
            "The workbook was not created or replaced."
        )
    workbook = load_workbook(path)
    try:
        _validate_workbook_schema(workbook)
    except InvoiceRegisterError:
        workbook.close()
        raise
    return workbook


def _save_atomically(workbook: Workbook, path: Path) -> None:
    descriptor, temporary_name = tempfile.mkstemp(
        prefix=f".{path.stem}.",
        suffix=".tmp.xlsx",
        dir=path.parent,
    )
    os.close(descriptor)
    temporary_path = Path(temporary_name)
    try:
        workbook.save(temporary_path)
        with temporary_path.open("rb+") as temporary_file:
            temporary_file.flush()
            os.fsync(temporary_file.fileno())
        os.replace(temporary_path, path)
    finally:
        try:
            temporary_path.unlink()
        except FileNotFoundError:
            pass


def _field_value(field):
    if field is None or field.status != "found":
        return None
    return field.value


def _normalized_identifier(value: object | None) -> str | None:
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    normalized = unicodedata.normalize("NFKC", str(value))
    normalized = re.sub(r"\s+", "", normalized).casefold()
    return normalized or None


def _identity(invoice: InvoiceExtraction) -> tuple[str | None, str | None]:
    return (
        _normalized_identifier(_field_value(invoice.seller.gstin)),
        _normalized_identifier(_field_value(invoice.invoice.invoice_number)),
    )


def _is_duplicate(
    summary_sheet,
    seller_gstin: str,
    invoice_number: str,
) -> bool:
    headers = {
        cell.value: cell.column - 1
        for cell in summary_sheet[1]
        if cell.value is not None
    }
    seller_column = headers["Seller GSTIN"]
    number_column = headers["Invoice Number"]
    for row in summary_sheet.iter_rows(min_row=2, values_only=True):
        stored_seller = _normalized_identifier(row[seller_column])
        stored_number = _normalized_identifier(row[number_column])
        if stored_seller == seller_gstin and stored_number == invoice_number:
            return True
    return False


def _invoice_summary_row(
    invoice: InvoiceExtraction,
    validation_status: str,
) -> tuple[object, ...]:
    return (
        _field_value(invoice.invoice.invoice_number),
        _field_value(invoice.invoice.invoice_date),
        _field_value(invoice.invoice.due_date),
        _field_value(invoice.seller.company_name),
        _field_value(invoice.seller.address),
        _field_value(invoice.seller.gstin),
        _field_value(invoice.seller.state),
        _field_value(invoice.buyer.company_name),
        _field_value(invoice.buyer.address),
        _field_value(invoice.buyer.gstin),
        _field_value(invoice.buyer.state),
        _field_value(invoice.totals.subtotal),
        _field_value(invoice.tax.cgst_amount),
        _field_value(invoice.tax.sgst_amount),
        _field_value(invoice.tax.igst_amount),
        _field_value(invoice.tax.total_tax),
        _field_value(invoice.totals.rounding_adjustment),
        _field_value(invoice.totals.grand_total),
        _field_value(invoice.totals.amount_in_words),
        _field_value(invoice.invoice.irn),
        _field_value(invoice.invoice.acknowledgement_number),
        _field_value(invoice.invoice.acknowledgement_date),
        datetime.now(timezone.utc).isoformat(timespec="seconds"),
        validation_status,
    )


def _item_row(invoice_number: object, seller_gstin: object, item) -> tuple[object, ...]:
    return (
        invoice_number,
        seller_gstin,
        _field_value(item.description),
        _field_value(item.hsn_sac),
        _field_value(item.quantity),
        _field_value(item.unit),
        _field_value(item.rate),
        _field_value(item.taxable_amount),
        None,
        None,
    )


def _append_row(sheet, values: tuple[object, ...]) -> None:
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if cell.data_type == "f":
            cell.data_type = "s"
    sheet.auto_filter.ref = sheet.dimensions


def _tax_row(invoice: InvoiceExtraction) -> tuple[object, ...]:
    return (
        _field_value(invoice.invoice.invoice_number),
        _field_value(invoice.seller.gstin),
        _field_value(invoice.totals.subtotal),
        _field_value(invoice.tax.cgst_rate),
        _field_value(invoice.tax.cgst_amount),
        _field_value(invoice.tax.sgst_rate),
        _field_value(invoice.tax.sgst_amount),
        _field_value(invoice.tax.igst_rate),
        _field_value(invoice.tax.igst_amount),
        _field_value(invoice.tax.total_tax),
        _field_value(invoice.totals.rounding_adjustment),
        _field_value(invoice.totals.grand_total),
    )


def _validate_register_available(path: Path) -> None:
    with _exclusive_file_lock(path):
        workbook = _load_existing_workbook(path)
        workbook.close()


def ensure_register_exists() -> Path:
    path = get_register_path()
    try:
        _validate_register_available(path)
    except InvoiceRegisterError:
        raise
    except (OSError, InvalidFileException, BadZipFile) as error:
        raise InvoiceRegisterError(
            f"The master workbook at {path} could not be opened safely. "
            "Confirm that OneDrive has finished syncing the file and that it "
            "is a valid, accessible Excel workbook."
        ) from error
    return path


def add_invoice(
    invoice: InvoiceExtraction,
    validation_status: str,
) -> InvoiceRegisterResult:
    path = get_register_path()
    try:
        with _exclusive_file_lock(path):
            workbook = _load_existing_workbook(path)
            try:
                summary_sheet = workbook[INVOICE_SUMMARY_SHEET]
                seller_gstin, invoice_number = _identity(invoice)
                if seller_gstin is None or invoice_number is None:
                    return InvoiceRegisterResult(
                        status="not_added",
                        message=(
                            "Invoice not registered because validation or "
                            "required identification failed. Seller GSTIN and "
                            "invoice number are required for safe duplicate detection."
                        ),
                    )

                if _is_duplicate(summary_sheet, seller_gstin, invoice_number):
                    return InvoiceRegisterResult(
                        status="duplicate",
                        message="Duplicate invoice detected — not added.",
                    )

                invoice_number_value = _field_value(
                    invoice.invoice.invoice_number
                )
                seller_gstin_value = _field_value(invoice.seller.gstin)
                _append_row(
                    workbook[INVOICE_SUMMARY_SHEET],
                    _invoice_summary_row(invoice, validation_status)
                )
                for item in invoice.items:
                    _append_row(
                        workbook[ITEM_DETAILS_SHEET],
                        _item_row(invoice_number_value, seller_gstin_value, item)
                    )
                _append_row(
                    workbook[TAX_DETAILS_SHEET],
                    _tax_row(invoice),
                )
                _save_atomically(workbook, path)
            finally:
                workbook.close()
    except InvoiceRegisterError:
        raise
    except (OSError, InvalidFileException, BadZipFile) as error:
        raise InvoiceRegisterError(
            f"The master workbook at {path} could not be safely updated; "
            "invoice not added. Confirm OneDrive has finished syncing and "
            "that the workbook is not unavailable or locked by another process."
        ) from error

    return InvoiceRegisterResult(
        status="added",
        message="Invoice successfully added to Excel Register.",
    )
