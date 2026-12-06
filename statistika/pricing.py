"""Цены ТМЦ, ручная процентная надбавка и денежная оценка количества."""

from __future__ import annotations

import unicodedata
from decimal import Decimal

from statistika.statement import parse_number


def read_price(value: object) -> Decimal | None:
    # Несколько цен в одной ячейке не являются одной числовой ценой.
    if isinstance(value, str) and len([part for part in value.splitlines() if part.strip()]) > 1:
        return None
    try:
        number = parse_number(value)
    except ValueError:
        return None
    return number if number is not None and number >= 0 else None


def read_markup_percent(value: object) -> Decimal | None:
    """Число или число с «%» из ведомости; отрицательные значения могут быть в источнике."""
    if isinstance(value, str):
        if len([part for part in value.splitlines() if part.strip()]) > 1:
            return None
        value = unicodedata.normalize("NFKC", value).strip().removesuffix("%").strip()
    try:
        return parse_number(value)
    except ValueError:
        return None


def parse_markup_percent(text: str) -> Decimal | None:
    """Число в процентных пунктах: «20» и «20 %» означают 20%, пустое поле снимает правку."""
    if not text.strip():
        return None
    value = read_markup_percent(text)
    if value is None or value < 0:
        raise ValueError("Введите неотрицательную надбавку в процентах, например 20 или 12,5%, либо очистите поле.")
    return value


def amount_at_price(quantity: Decimal | None, price: Decimal | None) -> Decimal | None:
    if quantity == 0:
        return Decimal(0)
    return quantity * price if quantity is not None and price is not None else None
