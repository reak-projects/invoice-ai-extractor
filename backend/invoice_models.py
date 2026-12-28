from typing import Literal

from pydantic import BaseModel, ConfigDict, model_validator

ExtractionStatus = Literal["found", "missing", "unreadable"]
CheckStatus = Literal["passed", "failed", "not_verifiable"]


class StrictModel(BaseModel):
    model_config = ConfigDict(extra="forbid")


class TextValue(StrictModel):
    value: str | None
    status: ExtractionStatus

    @model_validator(mode="after")
    def validate_value_status(self):
        if self.status == "found":
            if self.value is None or not self.value.strip():
                raise ValueError("A found text value must contain readable text.")
        elif self.value is not None:
            raise ValueError("Missing or unreadable text values must be null.")
        return self


class NumberValue(StrictModel):
    value: float | None
    status: ExtractionStatus

    @model_validator(mode="after")
    def validate_value_status(self):
        if self.status == "found" and self.value is None:
            raise ValueError("A found numeric value must not be null.")
        if self.status != "found" and self.value is not None:
            raise ValueError("Missing or unreadable numeric values must be null.")
        return self


class InvoiceFields(StrictModel):
    invoice_number: TextValue
    invoice_date: TextValue
    due_date: TextValue
    irn: TextValue
    acknowledgement_number: TextValue
    acknowledgement_date: TextValue


class PartyFields(StrictModel):
    company_name: TextValue
    address: TextValue
    gstin: TextValue
    state: TextValue


class LineItem(StrictModel):
    description: TextValue
    hsn_sac: TextValue
    quantity: NumberValue
    unit: TextValue
    rate: NumberValue
    taxable_amount: NumberValue


class TaxFields(StrictModel):
    cgst_rate: NumberValue
    cgst_amount: NumberValue
    sgst_rate: NumberValue
    sgst_amount: NumberValue
    igst_rate: NumberValue
    igst_amount: NumberValue
    total_tax: NumberValue


class TotalFields(StrictModel):
    subtotal: NumberValue
    rounding_adjustment: NumberValue
    grand_total: NumberValue
    amount_in_words: TextValue


class InvoiceExtraction(StrictModel):
    invoice: InvoiceFields
    seller: PartyFields
    buyer: PartyFields
    items: list[LineItem]
    tax: TaxFields
    totals: TotalFields


class CalculationCheck(StrictModel):
    name: str
    status: CheckStatus
    expected: float | None
    actual: float | None
    message: str
