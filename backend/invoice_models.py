from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, model_validator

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
    item_code: TextValue = Field(
        description="The printed item/product code; do not use the HSN/SAC code."
    )
    brand: TextValue = Field(
        description="A brand explicitly printed for this line item, not a party name."
    )
    handwritten_mrp: NumberValue = Field(
        description=(
            "A handwritten value only when the document clearly labels it MRP; "
            "unlabeled handwritten amounts are not MRP."
        )
    )
    hsn_sac: TextValue
    quantity: NumberValue
    unit: TextValue
    rate: NumberValue = Field(
        description="The value in the printed Rate column, before discounts; not N.Rate."
    )
    discount_percentage: NumberValue = Field(
        description="The printed DIS% value, when present."
    )
    extra_discount_percentage: NumberValue = Field(
        description="The printed Ex. Disc.% value, when present."
    )
    discount_amount: NumberValue = Field(
        description="The printed Dis.Amt value, when present."
    )
    net_rate: NumberValue = Field(
        description="The printed N.Rate value after discounts; do not derive it."
    )
    gst_percentage: NumberValue = Field(
        description="The printed GST % for this item, when present."
    )
    taxable_amount: NumberValue = Field(
        description="The printed Amount value before GST; do not calculate it."
    )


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
