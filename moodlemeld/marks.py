"""Numeric totals and labels shared by the returned marking sheets and workbook."""

from collections.abc import Iterable
from decimal import Decimal


def sum_marks(values: Iterable[int | float]) -> Decimal:
    return sum((Decimal(str(value)) for value in values), start=Decimal(0))


def format_mark(value: int | float | Decimal) -> str:
    if value == 0:
        return "0"
    text = format(Decimal(str(value)), "f")
    return text.rstrip("0").rstrip(".") if "." in text else text
