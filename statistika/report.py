"""Детализация, сводка по группам и Excel, без привязки к Tkinter."""

from __future__ import annotations

import tempfile
from collections import defaultdict
from dataclasses import dataclass, replace
from decimal import Decimal
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from statistika.catalog import GROUPS, Catalog
from statistika.classifier import Classifier
from statistika.pricing import amount_at_price
from statistika.statement import Product, ReportPeriod, SOURCE_COLUMNS
from statistika.volume import VOLUME_GROUPS, find_container_liters

RESULT_COLUMNS = (
    "№ пункта и описание", SOURCE_COLUMNS[0], "Продано за период,\nшт.*", "Продано за период,\nсумма, руб.",
    "Остаток на конец,\nшт.*", "Остаток на конец,\nсумма, руб.",
)
SUMMARY_COLUMNS = (
    RESULT_COLUMNS[0], "Товарных строк", "Продано, ед.", "Продано, руб.", "Остаток, ед.", "Остаток, руб.",
)
QUANTITY_NOTE = "* Количества в единицах ведомости: штуки, банки, упаковки и др."
SUMMARY_NOTE = "Количества сложены без пересчёта единиц. * — частичный итог: не во всех строках есть значение."
ALL_WAREHOUSES = "Все склады"


@dataclass
class ReportRow:
    product: Product
    group: int | None = None
    manual: bool = False
    manual_volume: Decimal | None = None  # Ручные объёмы и надбавки живут только в открытой ведомости.
    manual_markup: Decimal | None = None

    @property
    def metrics(self) -> tuple[Decimal | None, Decimal | None, Decimal | None, Decimal | None]:
        product = self.product
        base = product.supplier_price
        if not product.can_use_markup or base is None or self.manual_markup is None:
            return product.metrics
        retail = base * (1 + self.manual_markup / 100)
        sold, ending = product.sold_quantity, product.ending_quantity
        return sold, amount_at_price(sold, retail), ending, amount_at_price(ending, retail)

    @property
    def volume_values(self) -> tuple[Decimal | None, Decimal | None, Decimal | None]:
        liters = self.manual_volume if self.manual_volume is not None else find_container_liters(self.product.name)
        if liters is None or self.group not in VOLUME_GROUPS:
            return liters, None, None
        # В колонках «дал.» по требованию отчёта используется произведение без деления на 10.
        sold, ending = self.product.sold_quantity, self.product.ending_quantity
        return (
            liters,
            sold * liters if sold is not None else None,
            ending * liters if ending is not None else None,
        )

    def assign(self, group: int | None) -> None:
        if group is not None and group not in GROUPS:
            raise ValueError(f"Группа {group} недоступна для назначения.")
        self.group = group
        self.manual = True


def refresh_groups(rows: Iterable[ReportRow], catalog: Catalog) -> None:
    classifier = Classifier(catalog)
    # Название одинакового товара не получает разные группы из-за склада или исходного раздела.
    by_name: dict[str, int | None] = {}
    for row in rows:
        if not row.manual:
            name = row.product.name
            if name not in by_name:
                by_name[name] = classifier.group_for(name)
            row.group = by_name[name]


def warehouses(rows: Iterable[ReportRow]) -> tuple[str, ...]:
    return tuple(sorted({row.product.warehouse for row in rows if row.product.warehouse}, key=str.casefold))


def in_warehouse(row: ReportRow, warehouse: str | None) -> bool:
    return warehouse is None or row.product.warehouse == warehouse


def markup_groups(rows: Iterable[ReportRow], warehouse: str | None) -> dict[int | None, list[ReportRow]]:
    groups: dict[int | None, list[ReportRow]] = defaultdict(list)
    for row in rows:
        if row.product.can_use_markup and in_warehouse(row, warehouse):
            groups[row.group].append(row)
    return dict(groups)


def fill_markups(rows: Iterable[ReportRow], percent: Decimal, *, replace_existing: bool = False) -> int:
    if not percent.is_finite() or percent < 0:
        raise ValueError("Надбавка должна быть неотрицательным числом.")
    count = 0
    for row in rows:
        if row.product.can_use_markup and (replace_existing or row.manual_markup is None):
            row.manual_markup = percent
            count += 1
    return count


@dataclass(frozen=True)
class Total:
    value: Decimal | None
    known: int
    lines: int

    @property
    def partial(self) -> bool:
        return 0 < self.known < self.lines


def _total(values: Iterable[Decimal | None]) -> Total:
    result = Decimal(0)
    known = lines = 0
    for value in values:
        lines += 1
        if value is not None:
            result += value
            known += 1
    return Total(result if known else None, known, lines)


@dataclass(frozen=True)
class SummaryTotals:
    lines: int
    sold_quantity: Total
    sold_amount: Total
    ending_quantity: Total
    ending_amount: Total
    sold_volume: Total
    ending_volume: Total

    @property
    def metrics(self) -> tuple[Total, ...]:
        """Четыре базовых показателя, используемые также в экспорте Excel."""
        return self.sold_quantity, self.sold_amount, self.ending_quantity, self.ending_amount


@dataclass(frozen=True)
class GroupSummary(SummaryTotals):
    group: int | None


@dataclass(frozen=True)
class CountrySummary(SummaryTotals):
    country: str
    sales_share_percent: Decimal | None = None


def _summary_values(rows: list[ReportRow]) -> tuple[int, Total, Total, Total, Total, Total, Total]:
    metrics = [row.metrics for row in rows]
    volumes = [row.volume_values for row in rows if row.group in VOLUME_GROUPS]
    # Количества складываем в единицах ведомости; для «дал.» учитываем только применимые строки.
    return (
        len(rows),
        _total(sold for sold, _, _, _ in metrics), _total(amount for _, amount, _, _ in metrics),
        _total(ending for _, _, ending, _ in metrics), _total(amount for _, _, _, amount in metrics),
        _total(sold for _, sold, _ in volumes), _total(ending for _, _, ending in volumes),
    )


def summarize_groups(rows: Iterable[ReportRow]) -> tuple[GroupSummary, ...]:
    groups: dict[int | None, list[ReportRow]] = defaultdict(list)
    for row in rows:
        groups[row.group].append(row)
    return tuple(GroupSummary(*_summary_values(groups[group]), group=group) for group in (*GROUPS, None))


def summarize_countries(rows: Iterable[ReportRow]) -> tuple[CountrySummary, ...]:
    countries: dict[str, list[ReportRow]] = defaultdict(list)
    for row in rows:
        countries[row.product.origin_country.casefold()].append(row)
    summaries = tuple(
        CountrySummary(*_summary_values(countries[key]), country=countries[key][0].product.origin_country)
        for key in sorted(countries, key=lambda key: (not key, key))
    )
    # Доля от известных сумм «Продано, руб.» в этой сводке, в том числе строк без страны.
    total = _total(country.sold_amount.value for country in summaries).value
    if not total:
        return summaries
    return tuple(
        replace(country, sales_share_percent=country.sold_amount.value * 100 / total)
        if country.sold_amount.value is not None else country
        for country in summaries
    )


def display_number(value: Decimal | None, *, trim_zeros: bool = False) -> str:
    if value is None:
        return ""
    text = format(value, "f")
    if trim_zeros and "." in text:
        text = text.rstrip("0").rstrip(".")
    return text.replace(".", ",")


def display_quantity(value: Decimal | None, unit: str, *, trim_zeros: bool = False) -> str:
    number = display_number(value, trim_zeros=trim_zeros)
    return f"{number} {unit}" if number and unit and unit != "шт." else number


def display_total(total: Total, *, trim_zeros: bool = False) -> str:
    return display_number(total.value, trim_zeros=trim_zeros) + ("*" if total.partial else "")


def _comment(sheet: Worksheet, row: int, col: int, note: str) -> None:
    comment = Comment(note, "Statistika")
    comment.width = 385
    comment.height = min(290, 65 + len(note) // 55 * 15)
    sheet.cell(row, col).comment = comment


def _header_style(sheet: Worksheet, row: int, widths: tuple[int, ...]) -> None:
    for col, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(col)].width = width
        cell = sheet.cell(row, col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="214060")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[row].height = 38


def _number_format(value: Decimal, unit: str = "", partial: bool = False) -> str:
    suffix = unit.replace('"', "").replace("\\", "")[:30]
    suffix += "*" if partial else ""
    if not suffix:
        return "General"
    base = "0" if value == value.to_integral_value() else "0.###############"
    return f'{base}" {suffix}"'


def _write_summary(
    workbook: Workbook, rows: list[ReportRow], catalog: Catalog, period: ReportPeriod, warehouse: str,
) -> None:
    sheet = workbook.create_sheet("Сводка по группам")
    context = (
        ("Склад", warehouse),
        ("Реализация", period.sales_label or "период в источнике не указан"),
        ("Остатки", period.stock_label or "дата в источнике не указана"),
    )
    for index, (title, value) in enumerate(context, start=1):
        sheet.cell(index, 1, title).font = Font(bold=True)
        sheet.merge_cells(start_row=index, start_column=2, end_row=index, end_column=6)
        cell = sheet.cell(index, 2, value)
        cell.data_type = "s"
        cell.alignment = Alignment(wrap_text=True)
        if len(value) > 90:
            sheet.row_dimensions[index].height = 32
    if period.sales_months:
        _comment(sheet, 2, 2, "Месяцы реализации: " + ", ".join(period.sales_months) + ".")
    sheet.merge_cells("A4:F4")
    sheet["A4"] = SUMMARY_NOTE
    sheet["A4"].alignment = Alignment(wrap_text=True)
    sheet.row_dimensions[4].height = 28
    sheet.append(SUMMARY_COLUMNS)
    _header_style(sheet, 5, (44, 16, 26, 22, 26, 24))
    for index, totals in enumerate(summarize_groups(rows), start=6):
        label = catalog.short_label(totals.group) or "Без группы"
        sheet.append((label, totals.lines, *(total.value for total in totals.metrics)))
        sheet.cell(index, 1).data_type = "s"
        sheet.cell(index, 1).alignment = Alignment(wrap_text=True, vertical="top")
        if totals.group is not None and label != catalog.label(totals.group):
            _comment(sheet, index, 1, catalog.label(totals.group))
        for col, total in enumerate(totals.metrics, start=3):
            if total.value is not None and total.partial:
                sheet.cell(index, col).number_format = _number_format(total.value, partial=True)
            if total.known < total.lines:
                _comment(sheet, index, col, f"Показатель есть для {total.known} из {total.lines} товарных строк.")
        sheet.row_dimensions[index].height = 26
    sheet.freeze_panes = "C6"
    sheet.auto_filter.ref = f"A5:F{sheet.max_row}"


def export_xlsx(
    path: Path, rows: Iterable[ReportRow], catalog: Catalog, column_notes: Iterable[tuple[int, str]] = (), *,
    period: ReportPeriod = ReportPeriod(), warehouse: str | None = None,
) -> None:
    rows = [row for row in rows if in_warehouse(row, warehouse)]
    warehouse_label = warehouse if warehouse is not None else ALL_WAREHOUSES
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Продажи и остатки"
    sheet.append(RESULT_COLUMNS)
    _header_style(sheet, 1, (64, 52, 24, 22, 25, 24))
    _comment(sheet, 1, 2, f"Склад: {warehouse_label}. Период реализации: {period.sales_label or 'не указан'}.")
    notes = dict(column_notes)
    for col in (3, 4, 5, 6):
        parts = [notes.get(col, "")]
        if col in (3, 5):
            parts.append(QUANTITY_NOTE)
        if col == 3 and period.sales_months and "выбранные месяцы" not in notes.get(col, ""):
            parts.append("Месяцы: " + ", ".join(period.sales_months) + ".")
        if note := "\n".join(part for part in parts if part):
            _comment(sheet, 1, col, note)
    for index, row in enumerate(rows, start=2):
        sheet.append((catalog.label(row.group) or None, row.product.name, *row.metrics))
        for col in (1, 2):
            cell = sheet.cell(index, col)
            # Строки источника и справочника не интерпретируются как формулы.
            if cell.value is not None:
                cell.data_type = "s"
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        if row.product.unit and row.product.unit != "шт.":
            for col, value in ((3, row.product.sold_quantity), (5, row.product.ending_quantity)):
                if value is not None:
                    sheet.cell(index, col).number_format = _number_format(value, row.product.unit)
    sheet.freeze_panes = "C2"
    sheet.auto_filter.ref = sheet.dimensions
    _write_summary(workbook, rows, catalog, period, warehouse_label)
    with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as stream:
        temporary = Path(stream.name)
    try:
        workbook.save(temporary)
        temporary.replace(path)
    finally:
        workbook.close()
        temporary.unlink(missing_ok=True)
