"""Выбор исходных значений для фильтров просмотра товарных строк."""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass
from typing import Literal

from statistika.statement import Product

ProductFilterColumn = Literal["name", "country"]


@dataclass
class ProductFilters:
    name: str | None = None
    country: str | None = None  # Ключ без учёта регистра; "" означает неуказанную страну, None — все страны.

    def matches(self, product: Product, *, skip: ProductFilterColumn | None = None) -> bool:
        return (
            (skip == "name" or self.name is None or product.name == self.name)
            and (skip == "country" or self.country is None or product.origin_country.casefold() == self.country)
        )


def product_filter_choices(products: Iterable[Product], column: ProductFilterColumn) -> dict[str, str]:
    """Уникальные ключи и отображаемые названия, в алфавитном порядке."""
    choices: dict[str, str] = {}
    for product in products:
        if column == "name":
            choices[product.name] = product.name
        else:
            country = product.origin_country
            choices.setdefault(country.casefold(), country or "Не указана (пустая ячейка)")
    return dict(sorted(choices.items(), key=lambda item: (not item[0], item[1].casefold(), item[1])))
