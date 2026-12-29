from decimal import Decimal

from invoice_models import CalculationCheck, InvoiceExtraction, LineItem, NumberValue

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


def _not_verifiable(
    name: str,
    message: str,
    *,
    expected: Decimal | None = None,
    actual: Decimal | None = None,
) -> CalculationCheck:
    return CalculationCheck(
        name=name,
        status="not_verifiable",
        expected=float(expected) if expected is not None else None,
        actual=float(actual) if actual is not None else None,
        message=message,
    )


def _complete_gst_component_sum(invoice: InvoiceExtraction) -> Decimal | None:
    cgst, sgst, igst = (
        invoice.tax.cgst_amount,
        invoice.tax.sgst_amount,
        invoice.tax.igst_amount,
    )
    if any(
        amount.status == "unreadable"
        for amount in (cgst, sgst, igst)
    ):
        return None

    domestic_tax = (
        cgst.status == "found"
        and sgst.status == "found"
        and igst.status in {"found", "missing"}
    )
    integrated_tax = (
        igst.status == "found"
        and cgst.status == "missing"
        and sgst.status == "missing"
    )
    if not domestic_tax and not integrated_tax:
        return None

    return sum(
        (
            amount
            for amount in (_found_value(cgst), _found_value(sgst), _found_value(igst))
            if amount is not None
        ),
        Decimal("0"),
    )


def _complete_gst_rate_sum(invoice: InvoiceExtraction) -> Decimal | None:
    cgst, sgst, igst = (
        invoice.tax.cgst_rate,
        invoice.tax.sgst_rate,
        invoice.tax.igst_rate,
    )
    if any(rate.status == "unreadable" for rate in (cgst, sgst, igst)):
        return None

    domestic_tax = (
        cgst.status == "found"
        and sgst.status == "found"
        and igst.status in {"found", "missing"}
    )
    integrated_tax = (
        igst.status == "found"
        and cgst.status == "missing"
        and sgst.status == "missing"
    )
    if not domestic_tax and not integrated_tax:
        return None

    return sum(
        (
            rate
            for rate in (_found_value(cgst), _found_value(sgst), _found_value(igst))
            if rate is not None
        ),
        Decimal("0"),
    )


def _item_taxable_base(item: LineItem) -> Decimal | None:
    quantity = _found_value(item.quantity)
    net_rate = _found_value(item.net_rate)
    if quantity is not None and net_rate is not None:
        return quantity * net_rate
    return _found_value(item.taxable_amount)


def validate_invoice_calculations(
    invoice: InvoiceExtraction,
) -> list[CalculationCheck]:
    checks: list[CalculationCheck] = []

    for index, item in enumerate(invoice.items, start=1):
        quantity = _found_value(item.quantity)
        net_rate = _found_value(item.net_rate)
        taxable_amount = _found_value(item.taxable_amount)
        check_name = f"line_item_{index}_quantity_times_n_rate_vs_amount"
        if (
            quantity is not None
            and net_rate is not None
            and taxable_amount is not None
        ):
            checks.append(
                _check(
                    check_name,
                    quantity * net_rate,
                    taxable_amount,
                    f"Line item {index} quantity multiplied by printed N.Rate "
                    "compared with its printed Amount.",
                )
            )
        else:
            checks.append(
                _not_verifiable(
                    check_name,
                    f"Line item {index} quantity, N.Rate, or printed Amount "
                    "was missing or unreadable.",
                )
            )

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

    component_sum = _complete_gst_component_sum(invoice)
    total_tax = _found_value(invoice.tax.total_tax)
    if component_sum is not None and total_tax is not None:
        checks.append(
            _check(
                "gst_components_vs_total_tax",
                component_sum,
                total_tax,
                "The complete readable GST component sum compared with the "
                "extracted total tax.",
            )
        )
    elif component_sum is not None:
        checks.append(
            _not_verifiable(
                "gst_components_vs_total_tax",
                "GST components sum to "
                f"{component_sum}, but no extracted total tax is available "
                "for comparison; this sum remains calculated, not extracted.",
                expected=component_sum,
            )
        )
    elif total_tax is not None:
        checks.append(
            _not_verifiable(
                "gst_components_vs_total_tax",
                "The extracted total tax is available, but the GST components "
                "are incomplete or unreadable, so their sum cannot be compared.",
                actual=total_tax,
            )
        )
    else:
        checks.append(
            _not_verifiable(
                "gst_components_vs_total_tax",
                "Neither an extracted total tax nor a complete readable GST "
                "component set is available.",
            )
        )

    rate_sum = _complete_gst_rate_sum(invoice)
    item_taxable_bases = [_item_taxable_base(item) for item in invoice.items]
    if (
        rate_sum is not None
        and component_sum is not None
        and invoice.items
        and all(base is not None for base in item_taxable_bases)
    ):
        taxable_base_sum = sum(
            (base for base in item_taxable_bases if base is not None),
            Decimal("0"),
        )
        checks.append(
            _check(
                "gst_rate_calculation",
                taxable_base_sum * rate_sum / Decimal("100"),
                component_sum,
                "Extracted GST components compared with the readable invoice-level "
                "GST rates applied to every item's N.Rate-derived taxable base.",
            )
        )
    else:
        checks.append(
            _not_verifiable(
                "gst_rate_calculation",
                "Complete applicable GST component rates and amounts, plus a "
                "readable taxable base for every item, are required for this "
                "GST rate check.",
            )
        )

    for index, item in enumerate(invoice.items, start=1):
        item_gst_rate = _found_value(item.gst_percentage)
        check_name = f"line_item_{index}_gst_percentage_vs_tax_components"
        if item_gst_rate is not None and rate_sum is not None:
            checks.append(
                _check(
                    check_name,
                    rate_sum,
                    item_gst_rate,
                    f"Line item {index} printed GST percentage compared with "
                    "the readable invoice-level tax component rates.",
                )
            )
        else:
            checks.append(
                _not_verifiable(
                    check_name,
                    f"Line item {index} GST percentage or the complete applicable "
                    "invoice-level tax rates were missing or unreadable.",
                )
            )

    grand_total = _found_value(invoice.totals.grand_total)
    rounding = invoice.totals.rounding_adjustment
    total_tax_for_grand_total = (
        total_tax if total_tax is not None else component_sum
    )
    tax_description = (
        "extracted total tax"
        if total_tax is not None
        else "calculated GST component sum"
    )
    if (
        subtotal is not None
        and grand_total is not None
        and total_tax_for_grand_total is not None
        and rounding.status != "unreadable"
    ):
        expected_total = (
            subtotal
            + total_tax_for_grand_total
            + (_found_value(rounding) or Decimal("0"))
        )
        checks.append(
            _check(
                "subtotal_tax_rounding_vs_grand_total",
                expected_total,
                grand_total,
                "Subtotal, "
                f"{tax_description}, and rounding adjustment compared with "
                "grand total; missing optional amounts remain null in extraction "
                "and contribute nothing to this arithmetic check.",
            )
        )
    else:
        checks.append(
            _not_verifiable(
                "subtotal_tax_rounding_vs_grand_total",
                "Subtotal, grand total, rounding, or a usable extracted total "
                "tax / complete GST component sum was unavailable.",
            )
        )

    return checks
