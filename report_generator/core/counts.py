"""Lossless count interpretation and Excel's 15-digit numerical boundary."""

import math
from decimal import Decimal, InvalidOperation
from numbers import Integral


def count_number(value: object) -> int | float | None:
    """Preserve integers exactly; retain historical fractional split-count values."""
    if value is None or isinstance(value, bool):
        return None
    try:
        count = Decimal(str(value))
    except InvalidOperation:
        return None
    if not count.is_finite():
        return None
    if count == count.to_integral_value():
        return int(count)
    # A fraction too close to an integer must still fail training-count validation.
    fraction = float(count)
    return fraction if math.isfinite(fraction) else None


def training_count(value: object) -> int | None:
    number = count_number(value)
    return number if isinstance(number, int) and number >= 0 else None


def excel_scalar(value: object) -> object:
    """Store long integers as decimal text so Excel and OOXML both retain every digit."""
    if isinstance(value, Integral) and abs(int(value)) >= 10**15:
        return str(value)
    return value
