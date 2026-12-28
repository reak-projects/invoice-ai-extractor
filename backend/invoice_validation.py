from decimal import Decimal

from invoice_models import CalculationCheck, InvoiceExtraction, NumberValue

CENT_TOLERANCE = Decimal("0.02")


def _found_value(field: NumberValue) -> Decimal | None:
    if field.status != "found" or field.value is None:
        return None
    return Decimal(str(field.value))


def _check(
    name: str,
    expected: Decimal,
    actual: Decimal,
    explanation: str,
) -> CalculationCheck:
    passed = abs(expected - actual) <= CENT_TOLERANCE
    return CalculationCheck(
        name=name,
        status="passed" if passed else "failed",
        expected=float(expected),
        actual=float(actual),
        message=(
            explanation
            if passed
            else f"{explanation} Difference exceeds the 0.02 currency-unit tolerance."
        ),
    )


def _not_verifiable(name: str, message: str) -> CalculationCheck:
    return CalculationCheck(
        name=name,
        status="not_verifiable",
        expected=None,
        actual=None,
        message=message,
    )


def validate_invoice_calculations(
    invoice: InvoiceExtraction,
) -> list[CalculationCheck]:
    checks: list[CalculationCheck] = []

    subtotal = _found_value(invoice.totals.subtotal)
    item_amounts = [_found_value(item.taxable_amount) for item in invoice.items]
    if subtotal is not None and invoice.items and all(
        amount is not None for amount in item_amounts
    ):
        checks.append(
            _check(
                "line_items_vs_subtotal",
                sum(
                    (
                        amount
                        for amount in item_amounts
                        if amount is not None
                    ),
                    Decimal("0"),
                ),
                subtotal,
                "Sum of readable line-item taxable amounts compared with subtotal.",
            )
        )
    else:
        checks.append(
            _not_verifiable(
                "line_items_vs_subtotal",
                "Subtotal or every line-item taxable amount was not readable.",
            )
        )

    tax_amounts = (
        invoice.tax.cgst_amount,
        invoice.tax.sgst_amount,
        invoice.tax.igst_amount,
    )
    total_tax = _found_value(invoice.tax.total_tax)
    if total_tax is not None and all(
        amount.status != "unreadable" for amount in tax_amounts
    ):
        component_sum = sum(
            (
                _found_value(amount) or Decimal("0")
                for amount in tax_amounts
            ),
            Decimal("0"),
        )
        checks.append(
            _check(
                "gst_components_vs_total_tax",
                component_sum,
                total_tax,
                "Readable CGST, SGST, and IGST amounts compared with total tax; "
                "missing components remain null in extraction and contribute "
                "nothing to this arithmetic check.",
            )
        )
    else:
        checks.append(
            _not_verifiable(
                "gst_components_vs_total_tax",
                "Total tax or a required GST component amount was unreadable.",
            )
        )

    if len(invoice.items) == 1:
        taxable_base = _found_value(invoice.items[0].taxable_amount)
        tax_components = (
            (invoice.tax.cgst_rate, invoice.tax.cgst_amount),
            (invoice.tax.sgst_rate, invoice.tax.sgst_amount),
            (invoice.tax.igst_rate, invoice.tax.igst_amount),
        )
        if (
            taxable_base is not None
            and all(
                rate.status != "unreadable"
                and amount.status != "unreadable"
                and (rate.status == "found") == (amount.status == "found")
                for rate, amount in tax_components
            )
            and any(
                rate.status == "found" for rate, _ in tax_components
            )
        ):
            expected_tax = Decimal("0")
            for rate, _ in tax_components:
                rate_value = _found_value(rate)
                if rate_value is not None:
                    expected_tax += taxable_base * rate_value / Decimal("100")
            actual_tax = sum(
                (
                    _found_value(amount) or Decimal("0")
                    for _, amount in tax_components
                ),
                Decimal("0"),
            )
            checks.append(
                _check(
                    "gst_rate_calculation",
                    expected_tax,
                    actual_tax,
                    "GST amounts compared with the readable invoice-level rates "
                    "and the single readable taxable base.",
                )
            )
        else:
            checks.append(
                _not_verifiable(
                    "gst_rate_calculation",
                    "Readable rates, amounts, and a single taxable base are "
                    "required for this GST rate check.",
                )
            )
    else:
        checks.append(
            _not_verifiable(
                "gst_rate_calculation",
                "Rate-based GST validation is not inferred across multiple "
                "items because item-level GST rates are not part of this schema.",
            )
        )

    grand_total = _found_value(invoice.totals.grand_total)
    rounding = invoice.totals.rounding_adjustment
    if (
        subtotal is not None
        and grand_total is not None
        and invoice.tax.total_tax.status != "unreadable"
        and rounding.status != "unreadable"
    ):
        expected_total = (
            subtotal
            + (_found_value(invoice.tax.total_tax) or Decimal("0"))
            + (_found_value(rounding) or Decimal("0"))
        )
        checks.append(
            _check(
                "subtotal_tax_rounding_vs_grand_total",
                expected_total,
                grand_total,
                "Subtotal, total tax, and rounding adjustment compared with "
                "grand total; missing optional amounts remain null in extraction "
                "and contribute nothing to this arithmetic check.",
            )
        )
    else:
        checks.append(
            _not_verifiable(
                "subtotal_tax_rounding_vs_grand_total",
                "Subtotal, grand total, total tax, or rounding adjustment was "
                "unreadable.",
            )
        )

    return checks
