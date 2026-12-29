import base64
import os
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

from openai import AsyncOpenAI
from openai.types.responses import ResponseUsage
from PIL import Image, UnidentifiedImageError
from dotenv import load_dotenv

from invoice_models import InvoiceExtraction

SUPPORTED_FILE_TYPES = {
    ".jpg": ("JPEG", "image/jpeg"),
    ".jpeg": ("JPEG", "image/jpeg"),
    ".png": ("PNG", "image/png"),
    ".pdf": (None, "application/pdf"),
}
DEFAULT_VISION_MODEL = "gpt-6-luna"
BACKEND_ENV_PATH = Path(__file__).resolve().parent / ".env"


def _load_backend_environment(env_path: Path = BACKEND_ENV_PATH) -> None:
    load_dotenv(dotenv_path=env_path, override=False)


_load_backend_environment()


@dataclass(frozen=True)
class InvoiceAnalysisResult:
    extraction: InvoiceExtraction
    model: str | None
    provider_usage: ResponseUsage | None


EXTRACTION_INSTRUCTIONS = """
Analyze the supplied invoice image or PDF and extract only information that is visibly
printed on it. Do not infer, calculate, complete, or guess field values.
Ignore handwritten notes, annotations, arrows, circles, strike-throughs, and
corrections when extracting printed fields. Populate `handwritten_mrp` only
when a handwritten value is explicitly identified as MRP; an unlabeled note
is not enough to assign that meaning. Use printed table headers and cell
boundaries to associate each printed value with its own item row.

For every field, return status "found" and its exact value when readable;
status "missing" with value null when the field is not present; or status
"unreadable" with value null when the field is present but cannot be read.
An explicitly printed zero is status "found" with numeric value 0. Keep date
strings in their printed form. Use an empty items array when no line items can
be identified. Include every identifiable line item as a separate array item.
If an invoice contains multiple tax rates but the requested invoice-level rate
cannot be represented as one value, mark that rate unreadable and null rather
than choosing or averaging a rate.

Extract:
INVOICE: invoice number, invoice date, due date, IRN, acknowledgement number,
and acknowledgement date.
SELLER and BUYER: company name, address, GSTIN, and state.
ITEMS: description, item code, brand, HSN/SAC, quantity, and unit. Extract an
item code only when it is printed for that line; it is not the HSN/SAC code and
must not be expanded or normalized. Extract a brand only when explicitly
printed as a brand for that line; do not infer it from a product name or use
the seller/customer name. Otherwise mark each field missing or unreadable.
For each item, extract the printed Rate, DIS%,
Ex. Disc.%, Dis.Amt, N.Rate, GST %, and Amount separately.
The `rate` field is the printed Rate column before discounts; it is not N.Rate.
The `net_rate` field is the printed N.Rate after discounts. The `taxable_amount`
field is the printed Amount before GST. Do not calculate any of these values.
Never substitute a handwritten value or a nearby column value when one printed
field is missing or unreadable.
TAX: CGST rate and amount, SGST rate and amount, IGST rate and amount, and
total tax.
TOTALS: subtotal, rounding adjustment, grand total, and amount in words.
"""


class InvalidInvoiceFileError(ValueError):
    pass


class MissingOpenAIAPIKeyError(RuntimeError):
    def __init__(self):
        super().__init__("OPENAI_API_KEY is not configured in the backend environment.")


class InvalidOpenAIResponseError(RuntimeError):
    pass


def validate_invoice_file(file_bytes: bytes, extension: str) -> str:
    file_type = SUPPORTED_FILE_TYPES.get(extension)
    if file_type is None:
        raise InvalidInvoiceFileError("The uploaded file type is not supported.")
    expected_format, mime_type = file_type
    if not file_bytes:
        raise InvalidInvoiceFileError("The uploaded file is empty.")

    if extension == ".pdf":
        if b"%PDF-" not in file_bytes[:1024] or b"%%EOF" not in file_bytes[-1024:]:
            raise InvalidInvoiceFileError("The uploaded file is not a valid PDF.")
        return mime_type

    try:
        with Image.open(BytesIO(file_bytes)) as image:
            if image.format != expected_format:
                raise InvalidInvoiceFileError(
                    "The image contents do not match the uploaded file extension."
                )
            image.verify()
    except (UnidentifiedImageError, OSError, Image.DecompressionBombError) as error:
        raise InvalidInvoiceFileError(
            "The uploaded file is not a valid, readable invoice image."
        ) from error

    return mime_type


async def analyze_invoice_file(
    file_bytes: bytes,
    mime_type: str,
    filename: str = "invoice.pdf",
) -> InvoiceAnalysisResult:
    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        raise MissingOpenAIAPIKeyError()

    model = os.environ.get("OPENAI_VISION_MODEL", DEFAULT_VISION_MODEL)
    encoded_file = base64.b64encode(file_bytes).decode("ascii")
    file_data_url = f"data:{mime_type};base64,{encoded_file}"
    if mime_type == "application/pdf":
        document_input = {
            "type": "input_file",
            "filename": filename,
            "file_data": file_data_url,
            "detail": "auto",
        }
    else:
        document_input = {
            "type": "input_image",
            "image_url": file_data_url,
            "detail": "auto",
        }

    async with AsyncOpenAI(api_key=api_key, max_retries=0) as client:
        response = await client.responses.parse(
            model=model,
            input=[
                {"role": "system", "content": EXTRACTION_INSTRUCTIONS},
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "input_text",
                            "text": "Extract the invoice details from the supplied image or PDF using the required schema.",
                        },
                        document_input,
                    ],
                },
            ],
            text_format=InvoiceExtraction,
        )

    if not isinstance(response.output_parsed, InvoiceExtraction):
        raise InvalidOpenAIResponseError(
            "The model did not return a structured invoice extraction."
        )

    return InvoiceAnalysisResult(
        extraction=response.output_parsed,
        model=response.model,
        provider_usage=response.usage,
    )
