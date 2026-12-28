import os
from collections.abc import Mapping
from decimal import Decimal, InvalidOperation

from pydantic import BaseModel

MILLION = Decimal("1000000")
LUNA_MODEL_ID = "gpt-6-luna"
PRICING_ENV_DEFAULTS = {
    "OPENAI_INPUT_PRICE_PER_MILLION_TOKENS_USD": "0.10",
    "OPENAI_OUTPUT_PRICE_PER_MILLION_TOKENS_USD": "0.50",
    "OPENAI_CACHED_INPUT_PRICE_PER_MILLION_TOKENS_USD": "0.01",
}


class APIUsage(BaseModel):
    model: str | None
    input_tokens: int | None
    output_tokens: int | None
    total_tokens: int | None
    cached_tokens: int | None
    processing_time_seconds: float
    estimated_cost_usd: float | None


def _read_field(value: object | None, field: str) -> object | None:
    if isinstance(value, Mapping):
        return value.get(field)
    return getattr(value, field, None)


def _token_count(value: object | None) -> int | None:
    if isinstance(value, int) and not isinstance(value, bool) and value >= 0:
        return value
    return None


def _pricing_value(environment_variable: str) -> Decimal:
    raw_value = os.environ.get(
        environment_variable, PRICING_ENV_DEFAULTS[environment_variable]
    )
    try:
        value = Decimal(raw_value)
    except InvalidOperation as error:
        raise ValueError(
            f"{environment_variable} must be a non-negative finite number."
        ) from error
    if not value.is_finite() or value < 0:
        raise ValueError(
            f"{environment_variable} must be a non-negative finite number."
        )
    return value


def _estimated_cost(
    model: str | None,
    input_tokens: int | None,
    output_tokens: int | None,
    cached_tokens: int | None,
) -> float | None:
    if (
        model != LUNA_MODEL_ID
        or input_tokens is None
        or output_tokens is None
        or cached_tokens is None
        or cached_tokens > input_tokens
    ):
        return None

    prices = {
        name: _pricing_value(name)
        for name in PRICING_ENV_DEFAULTS
    }

    regular_input_tokens = input_tokens - cached_tokens
    cost = (
        Decimal(regular_input_tokens)
        * prices["OPENAI_INPUT_PRICE_PER_MILLION_TOKENS_USD"]
        + Decimal(cached_tokens)
        * prices["OPENAI_CACHED_INPUT_PRICE_PER_MILLION_TOKENS_USD"]
        + Decimal(output_tokens)
        * prices["OPENAI_OUTPUT_PRICE_PER_MILLION_TOKENS_USD"]
    ) / MILLION
    return float(cost)


def build_api_usage(
    model: str | None,
    provider_usage: object | None,
    processing_time_seconds: float,
) -> APIUsage:
    input_details = _read_field(provider_usage, "input_tokens_details")
    input_tokens = _token_count(_read_field(provider_usage, "input_tokens"))
    output_tokens = _token_count(_read_field(provider_usage, "output_tokens"))
    total_tokens = _token_count(_read_field(provider_usage, "total_tokens"))
    cached_tokens = _token_count(_read_field(input_details, "cached_tokens"))
    return APIUsage(
        model=model,
        input_tokens=input_tokens,
        output_tokens=output_tokens,
        total_tokens=total_tokens,
        cached_tokens=cached_tokens,
        processing_time_seconds=processing_time_seconds,
        estimated_cost_usd=_estimated_cost(
            model, input_tokens, output_tokens, cached_tokens
        ),
    )
