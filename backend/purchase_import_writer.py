import json
import os
from copy import copy
from datetime import date
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from invoice_models import InvoiceExtraction, LineItem
from invoice_register import (
    BACKEND_DIR,
    InvoiceRegisterError,
    InvoiceRegisterResult,
    extracted_field_value,
    exclusive_file_lock,
    normalize_identifier,
    save_workbook_atomically,
)

PURCHASE_IMPORTS_ENV = "PURCHASE_IMPORTS_PATH"
ITEM_REFERENCE_MAP_ENV = "PURCHASE_ITEM_REFERENCE_MAP"
SUPPLIER_LABEL_MAP_ENV = "PURCHASE_SUPPLIER_LABEL_MAP"
SHEET1_NAME = "Sheet1"
SHEET2_NAME = "Sheet2"
PURCHASE_IMPORT_HEADERS = (
    "Inv_No",
    "Inv_Dt",
    "Rec_Dt",
    "Ch_Ref",
    "Ch_Dt",
    "Ord_No.",
    "Brand",
    "Customer",
    "GSTIN",
    "Agent",
    "ItemCode",
    "Material",
    "HSN",
    "Unit",
    "Batch",
    "Pcs",
    "Qty",
    "Rate",
    "Tax_Amt",
    "Oth_Add",
    "Vt%",
    "Vat",
    "A.%",
    "Tax",
    "LR No.",
    "Transporter",
    "Vehicle No.",
    "C%",
    "CGA",
    "S%",
    "SGA",
    "I%",
    "IGA",
    "Cs%",
    "CsAmt",
    "Round",
    "NetA",
    "Frt  T(%)",
    "TAmt",
    "TCS (%)",
    "TCS Amt",
    "MRP",
    "Battery Serial No.",
    "TDS(%)",
    "TDS Amt",
    "TDS Sec",
)
FORMULA_COLUMNS = {
    19: lambda row: f"=Q{row}*R{row}",
    29: lambda row: f"=S{row}*AB{row}%",
    31: lambda row: f"=S{row}*AD{row}%",
    33: lambda row: f"=S{row}*AF{row}%",
    37: lambda row: f"=S{row}+AC{row}+AE{row}+AG{row}",
}


class PurchaseImportError(InvoiceRegisterError):
    pass


class PurchaseImportSchemaError(PurchaseImportError):
    pass


def is_purchase_import_configured() -> bool:
    return bool(os.environ.get(PURCHASE_IMPORTS_ENV, "").strip())


def get_purchase_import_path() -> Path:
    configured_path = os.environ.get(PURCHASE_IMPORTS_ENV, "").strip()
    if not configured_path:
        raise PurchaseImportError(
            f"{PURCHASE_IMPORTS_ENV} must point to an existing purchase import workbook."
        )
    path = Path(configured_path).expanduser()
    if not path.is_absolute():
        path = BACKEND_DIR / path
    return path.resolve()


def _json_mapping(environment_name: str) -> dict[str, object]:
    raw_value = os.environ.get(environment_name, "").strip()
    if not raw_value:
        return {}
    try:
        mapping = json.loads(raw_value)
    except json.JSONDecodeError as error:
        raise PurchaseImportError(
            f"{environment_name} must be a valid JSON object."
        ) from error
    if not isinstance(mapping, dict) or any(
        not isinstance(key, str) for key in mapping
    ):
        raise PurchaseImportError(
            f"{environment_name} must be a valid JSON object."
        )
    return mapping


def _item_reference_map() -> dict[str, dict[str, str]]:
    configured = _json_mapping(ITEM_REFERENCE_MAP_ENV)
    mapping: dict[str, dict[str, str]] = {}
    for raw_item_code, aliases in configured.items():
        normalized_code = normalize_identifier(raw_item_code)
        if (
            not normalized_code
            or normalized_code in mapping
            or not isinstance(aliases, dict)
            or not aliases
            or set(aliases) - {"item_code", "brand"}
        ):
            raise PurchaseImportError(
                f"{ITEM_REFERENCE_MAP_ENV} entries must map unique printed "
                "item codes to item_code and/or brand strings."
            )
        mapped_fields: dict[str, str] = {}
        for field_name, value in aliases.items():
            if not isinstance(value, str) or not value.strip():
                raise PurchaseImportError(
                    f"{ITEM_REFERENCE_MAP_ENV} values must be non-empty strings."
                )
            mapped_fields[field_name] = value.strip()
        mapping[normalized_code] = mapped_fields
    return mapping


def _supplier_label_map() -> dict[str, str]:
    configured = _json_mapping(SUPPLIER_LABEL_MAP_ENV)
    mapping: dict[str, str] = {}
    for raw_supplier, account_label in configured.items():
        normalized_supplier = normalize_identifier(raw_supplier)
        if (
            not normalized_supplier
            or normalized_supplier in mapping
            or not isinstance(account_label, str)
            or not account_label.strip()
        ):
            raise PurchaseImportError(
                f"{SUPPLIER_LABEL_MAP_ENV} must map unique supplier names "
                "to non-empty account labels."
            )
        mapping[normalized_supplier] = account_label.strip()
    return mapping


def _validate_workbook(workbook) -> None:
    if SHEET1_NAME not in workbook.sheetnames or SHEET2_NAME not in workbook.sheetnames:
        raise PurchaseImportSchemaError(
            "The purchase import workbook must contain both Sheet1 and Sheet2."
        )

    sheet = workbook[SHEET1_NAME]
    headers = tuple(
        sheet.cell(row=1, column=column).value
        for column in range(1, len(PURCHASE_IMPORT_HEADERS) + 1)
    )
    if headers != PURCHASE_IMPORT_HEADERS:
        raise PurchaseImportSchemaError(
            "Sheet1 headers do not match the required 46-column purchase import "
            "layout. The workbook was left unchanged."
        )
    if any(
        sheet.cell(row=1, column=column).value is not None
        for column in range(len(PURCHASE_IMPORT_HEADERS) + 1, sheet.max_column + 1)
    ):
        raise PurchaseImportSchemaError(
            "Sheet1 contains unexpected non-empty headers after column AT. "
            "The workbook was left unchanged."
        )


def _last_record_row(sheet) -> int:
    for row_number in range(sheet.max_row, 1, -1):
        if any(
            cell.value is not None and cell.data_type != "f"
            for cell in sheet[row_number]
        ):
            return row_number
    return 1


def _invoice_identity(invoice: InvoiceExtraction) -> tuple[str | None, str | None]:
    return (
        normalize_identifier(extracted_field_value(invoice.seller.gstin)),
        normalize_identifier(
            extracted_field_value(invoice.invoice.invoice_number)
        ),
    )


def _is_duplicate(sheet, seller_gstin: str, invoice_number: str) -> bool:
    for row_number in range(2, _last_record_row(sheet) + 1):
        stored_number = normalize_identifier(sheet.cell(row_number, 1).value)
        stored_gstin = normalize_identifier(sheet.cell(row_number, 9).value)
        if stored_number == invoice_number and stored_gstin == seller_gstin:
            return True
    return False


def _item_values(
    invoice: InvoiceExtraction,
    item: LineItem,
    received_date: date,
    item_reference_map: dict[str, dict[str, str]],
    supplier_label_map: dict[str, str],
) -> dict[int, object | None]:
    printed_item_code = extracted_field_value(item.item_code)
    normalized_item_code = normalize_identifier(printed_item_code)
    item_aliases = (
        item_reference_map.get(normalized_item_code, {})
        if normalized_item_code is not None
        else {}
    )
    printed_brand = extracted_field_value(item.brand)
    seller_name = extracted_field_value(invoice.seller.company_name)
    normalized_seller_name = normalize_identifier(seller_name)
    customer_label = seller_name
    if normalized_seller_name is not None:
        customer_label = supplier_label_map.get(
            normalized_seller_name,
            seller_name,
        )
    return {
        1: extracted_field_value(invoice.invoice.invoice_number),
        2: extracted_field_value(invoice.invoice.invoice_date),
        3: received_date,
        7: item_aliases.get("brand", printed_brand),
        8: customer_label,
        9: extracted_field_value(invoice.seller.gstin),
        11: item_aliases.get("item_code", printed_item_code),
        12: extracted_field_value(item.description),
        13: extracted_field_value(item.hsn_sac),
        14: extracted_field_value(item.unit),
        17: extracted_field_value(item.quantity),
        18: extracted_field_value(item.net_rate),
        28: extracted_field_value(invoice.tax.cgst_rate),
        30: extracted_field_value(invoice.tax.sgst_rate),
        32: extracted_field_value(invoice.tax.igst_rate),
        36: extracted_field_value(invoice.totals.rounding_adjustment),
        # The client's MRP column receives the invoice's printed Rate value.
        42: extracted_field_value(item.rate),
    }


def _copy_row_style(sheet, source_row: int, target_row: int) -> None:
    for column in range(1, len(PURCHASE_IMPORT_HEADERS) + 1):
        source = sheet.cell(source_row, column)
        target = sheet.cell(target_row, column)
        if source.has_style:
            target._style = copy(source._style)
    source_dimension = sheet.row_dimensions[source_row]
    target_dimension = sheet.row_dimensions[target_row]
    target_dimension.height = source_dimension.height
    target_dimension.hidden = source_dimension.hidden
    target_dimension.outlineLevel = source_dimension.outlineLevel
    target_dimension.collapsed = source_dimension.collapsed


def _append_item_row(sheet, row_number: int, values: dict[int, object | None]) -> None:
    for column, value in values.items():
        sheet.cell(row=row_number, column=column, value=value)
    for column, formula_factory in FORMULA_COLUMNS.items():
        sheet.cell(
            row=row_number,
            column=column,
            value=formula_factory(row_number),
        )


def ensure_purchase_import_available() -> Path:
    path = get_purchase_import_path()
    try:
        with exclusive_file_lock(path):
            if not path.is_file():
                raise PurchaseImportError(
                    f"Purchase import workbook was not found at {path}. "
                    "No workbook was created."
                )
            workbook = load_workbook(path)
            try:
                _validate_workbook(workbook)
            finally:
                workbook.close()
    except PurchaseImportError:
        raise
    except InvoiceRegisterError as error:
        raise PurchaseImportError(
            f"Could not lock or open the purchase import workbook at {path}."
        ) from error
    except (OSError, InvalidFileException, BadZipFile) as error:
        raise PurchaseImportError(
            f"The purchase import workbook at {path} could not be opened safely."
        ) from error
    return path


def add_purchase_import_invoice(
    invoice: InvoiceExtraction,
    *,
    received_date: date | None = None,
) -> InvoiceRegisterResult:
    receipt_date = received_date if received_date is not None else date.today()
    path = get_purchase_import_path()
    try:
        with exclusive_file_lock(path):
            if not path.is_file():
                raise PurchaseImportError(
                    f"Purchase import workbook was not found at {path}. "
                    "No workbook was created."
                )
            workbook = load_workbook(path)
            try:
                _validate_workbook(workbook)
                sheet = workbook[SHEET1_NAME]
                seller_gstin, invoice_number = _invoice_identity(invoice)
                if seller_gstin is None or invoice_number is None:
                    return InvoiceRegisterResult(
                        status="not_added",
                        message=(
                            "Invoice not added because seller GSTIN and invoice "
                            "number are required for safe duplicate detection."
                        ),
                    )
                if _is_duplicate(sheet, seller_gstin, invoice_number):
                    return InvoiceRegisterResult(
                        status="duplicate",
                        message="Duplicate invoice detected — not added.",
                    )
                if not invoice.items:
                    return InvoiceRegisterResult(
                        status="not_added",
                        message="Invoice not added because it contains no line items.",
                    )

                item_reference_map = _item_reference_map()
                supplier_label_map = _supplier_label_map()
                last_record_row = _last_record_row(sheet)
                next_row = last_record_row + 1
                source_row = last_record_row if last_record_row > 1 else 2
                for item_index, item in enumerate(invoice.items):
                    target_row = next_row + item_index
                    _copy_row_style(sheet, source_row, target_row)
                    _append_item_row(
                        sheet,
                        target_row,
                        _item_values(
                            invoice,
                            item,
                            receipt_date,
                            item_reference_map,
                            supplier_label_map,
                        ),
                    )

                save_workbook_atomically(workbook, path)
            finally:
                workbook.close()
    except PurchaseImportError:
        raise
    except InvoiceRegisterError as error:
        raise PurchaseImportError(
            f"Could not lock or safely update the purchase import workbook at "
            f"{path}; no invoice rows were added."
        ) from error
    except (OSError, InvalidFileException, BadZipFile) as error:
        raise PurchaseImportError(
            f"Could not safely update the purchase import workbook at {path}; "
            "no invoice rows were added."
        ) from error

    return InvoiceRegisterResult(
        status="added",
        message="Invoice items added to purchase import workbook.",
    )
