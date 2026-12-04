"""Shared normalization and comparison rules for UI and report values."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from typing import Any, Literal

ValueKind = Literal["text", "number", "amount", "date"]

MISSING_TEXT_VALUES = frozenset(
    {
        "",
        "null",
        "undefined",
        "-",
        "n/a",
        "na",
        "n.a.",
        "not available",
        "not applicable",
    }
)


@dataclass(frozen=True)
class ValueComparison:
    equal: bool
    reason: str


def is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, bool):
        return False
    return (
        isinstance(value, str)
        and " ".join(value.split()).casefold() in MISSING_TEXT_VALUES
    )


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).split())


def parse_decimal(value: Any) -> Decimal | None:
    """Parse a number or currency string; return None only for approved missing values."""
    if is_missing(value):
        return None
    if isinstance(value, bool):
        raise ValueError("Boolean values are not numeric amounts.")
    if isinstance(value, Decimal):
        result = value
    elif isinstance(value, (int, float)):
        result = Decimal(str(value))
    else:
        text = str(value).strip().replace("$", "").replace(",", "")
        if text.startswith("(") and text.endswith(")"):
            text = "-" + text[1:-1]
        try:
            result = Decimal(text)
        except InvalidOperation as exc:
            raise ValueError(f"Invalid numeric value: {value!r}") from exc
    if not result.is_finite():
        raise ValueError(f"Non-finite numeric value: {value!r}")
    return result


def zero_matches_missing(expected: Any, actual: Any) -> bool:
    """Return whether a missing value is paired with an explicit numeric zero."""
    expected_missing = is_missing(expected)
    actual_missing = is_missing(actual)
    if expected_missing == actual_missing:
        return False

    populated = actual if expected_missing else expected
    try:
        return parse_decimal(populated) == 0
    except ValueError:
        return False


def parse_date(value: Any) -> date | None:
    if is_missing(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = normalize_text(value)
    for date_format in (
        "%Y-%m-%d",
        "%d %b %Y",
        "%d-%b-%Y",
        "%d/%m/%Y",
        "%d %B %Y",
        "%m/%d/%Y",
    ):
        try:
            return datetime.strptime(text, date_format).date()
        except ValueError:
            continue
    return None


def compare_values(
    expected: Any,
    actual: Any,
    *,
    kind: ValueKind = "text",
    allow_zero_missing: bool = True,
    tolerance: Decimal = Decimal("0.02"),
    date_tolerance_days: int = 0,
) -> ValueComparison:
    expected_missing = is_missing(expected)
    actual_missing = is_missing(actual)

    if (
        kind in ("amount", "number")
        and allow_zero_missing
        and zero_matches_missing(expected, actual)
    ):
        return ValueComparison(
            True, "numeric zero is equivalent to an approved missing value"
        )

    if expected_missing and actual_missing:
        return ValueComparison(True, "both values are approved missing representations")
    if expected_missing or actual_missing:
        populated = actual if expected_missing else expected
        if allow_zero_missing and kind in ("amount", "number"):
            try:
                parsed = parse_decimal(populated)
            except ValueError:
                parsed = None
            if parsed == 0:
                return ValueComparison(
                    True, "approved missing value is equivalent to numeric zero"
                )
        return ValueComparison(
            False, "one value is missing while the other contains a value"
        )

    if kind in ("amount", "number"):
        try:
            expected_number = parse_decimal(expected)
            actual_number = parse_decimal(actual)
        except ValueError as exc:
            return ValueComparison(False, str(exc))
        if expected_number is None or actual_number is None:
            return ValueComparison(
                False, "numeric value could not be parsed as a number"
            )
        if kind == "number":
            equal = expected_number == actual_number
        else:
            equal = abs(expected_number - actual_number) <= tolerance
        return ValueComparison(
            equal,
            "numeric values match within tolerance"
            if equal
            else "numeric values differ beyond tolerance",
        )

    if kind == "date":
        expected_date = parse_date(expected)
        actual_date = parse_date(actual)
        if expected_date is not None and actual_date is not None:
            difference = abs((expected_date - actual_date).days)
            equal = difference <= date_tolerance_days
            return ValueComparison(
                equal,
                "dates match"
                if equal
                else f"dates differ by {difference} day(s)",
            )
        equal = normalize_text(expected) == normalize_text(actual)
        return ValueComparison(
            equal,
            "date text matches"
            if equal
            else "date values differ or could not be normalized",
        )

    equal = normalize_text(expected) == normalize_text(actual)
    return ValueComparison(
        equal,
        "text values match"
        if equal
        else "text values differ after whitespace normalization",
    )


def amount_multisets_match(
    expected: list[Decimal],
    actual: list[Decimal],
    *,
    tolerance: Decimal = Decimal("0.02"),
) -> ValueComparison:
    """Compare unordered amount collections while allowing zero/missing entries."""
    expected_nonzero = [amount for amount in expected if amount != 0]
    actual_nonzero = [amount for amount in actual if amount != 0]
    if len(expected_nonzero) != len(actual_nonzero):
        return ValueComparison(
            False,
            "non-zero amount counts differ after zero/missing normalization",
        )

    unmatched = actual_nonzero.copy()
    for expected_amount in sorted(expected_nonzero):
        candidates = [
            (abs(expected_amount - actual_amount), index)
            for index, actual_amount in enumerate(unmatched)
            if abs(expected_amount - actual_amount) <= tolerance
        ]
        if not candidates:
            return ValueComparison(
                False,
                "no exported amount matches the expected amount within tolerance",
            )
        _, match_index = min(candidates)
        unmatched.pop(match_index)
    return ValueComparison(True, "non-zero amount collections match")
