"""Exact decimal parsing and display for monetary amounts."""

from decimal import Decimal, ROUND_HALF_UP
import re


def parse_money(raw: object) -> Decimal | None:
    if raw is None:
        return None
    if isinstance(raw, bool):
        raise ValueError(f"非法金额: {raw!r}")
    text = str(raw).strip().replace("，", ",").replace("－", "-")
    if text in {"", "-", "—", "–"}:
        return None
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    if not re.fullmatch(r"[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?", text):
        raise ValueError(f"非法金额: {raw!r}")
    amount = Decimal(text.replace(",", ""))
    if not amount.is_finite():
        raise ValueError(f"非法金额: {raw!r}")
    return amount


def display_money(value: Decimal, unit: Decimal = Decimal("1"), decimals: int = 2,
                  zero_blank: bool = True) -> str:
    if unit <= 0 or decimals < 0:
        raise ValueError("单位或小数位错误")
    amount = (value / unit).quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
    if not amount and zero_blank:
        return ""
    return f"{amount:,.{decimals}f}"
