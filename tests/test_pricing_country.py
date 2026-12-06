from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from statistika.catalog import builtin_catalog
from statistika.pricing import parse_markup_percent, read_markup_percent
from statistika.report import ReportRow, export_xlsx, fill_markups, in_warehouse, markup_groups, summarize_countries, summarize_groups
from statistika.statement import Product, Sheet, guess_plan, import_products, read_sheet
from statistika.warehouse import SalesQuantity, detect_warehouse_layout, import_warehouse_products

_HEADERS = (
    "Склад", "Группа номенклатуры", "Артикул", "Код", "Страна происхождения", "Номенклатура", "Ед.",
    "Начальный\nостаток", "Приход", "Расход", "Конечный\nостаток", "Минимальный резерв",
    "Цена\nпоследнего \nпоставщика", "Оптовая\nнадбавка", "Розничная \nцена", "Последний поставщик", "+",
    "Июль 2026 г.", "Август 2026 г.", "Сентябрь 2026 г.", "Октябрь 2026 г.",
)


def stock_row(name, *, ending="0.00", supplier="10.25", retail=" ", country="Беларусь", warehouse="Мир"):
    # Значение -100 в выгрузке не является введённой пользователем надбавкой.
    return (warehouse, "Не используется", " ", " ", country, name, "шт", 1, 2, 5, ending, 2,
            supplier, -100, retail, "Поставщик", None, 0, 2, 3, 0)


@pytest.mark.parametrize(("text", "value"), [
    ("20", Decimal(20)), (" 12,5 % ", Decimal("12.5")), ("0", Decimal(0)),
    ("7.25％", Decimal("7.25")), ("", None), (" \t ", None),
])
def test_manual_markup_is_entered_in_percent(text, value):
    assert parse_markup_percent(text) == value


@pytest.mark.parametrize("text", ["-100", "-0,1%", "20%%", "%", "текст", "1e2", "20;25", "NaN", "—"])
def test_invalid_markup_cannot_overwrite_existing_value(text):
    with pytest.raises(ValueError, match="надбавку в процентах"):
        parse_markup_percent(text)


@pytest.mark.parametrize(("raw", "expected"), [
    (-100, Decimal(-100)), ("−100 %", Decimal(-100)), (" 35,25% ", Decimal("35.25")), (0, Decimal(0)),
    (None, None), ("—", None), ("10%\n20%", None), ("20%%", None),
])
def test_source_markup_is_in_percentage_points_and_may_be_negative(raw, expected):
    assert read_markup_percent(raw) == expected


def test_group_markup_fills_only_eligible_rows_in_the_group_and_warehouse():
    sheet = Sheet((
        _HEADERS, stock_row("Пиво 1л"), stock_row("Пиво 0,5л"), stock_row("Пиво 2л", ending=2, retail=8),
        stock_row("Пиво 1л", warehouse="Кореличи"), stock_row("Краска"),
    ))
    result = import_warehouse_products(sheet, detect_warehouse_layout(sheet), SalesQuantity.MONTHS)
    rows = [ReportRow(p, 40 if i < 4 else 53) for i, p in enumerate(result.products)]
    first, second, locked, elsewhere, other_group = rows
    first.manual_markup = Decimal(0)
    assert markup_groups(rows, None)[40] == [first, second, elsewhere]
    groups = markup_groups(rows, "Мир")
    assert groups == {40: [first, second], 53: [other_group]}
    assert fill_markups(groups[40], Decimal(20)) == 1
    assert [row.manual_markup for row in rows] == [0, 20, None, None, None]
    assert (first.metrics[1], second.metrics[1], locked.metrics[1], elsewhere.metrics[1]) == (
        Decimal("51.25"), Decimal("61.5"), Decimal(40), None,
    )
    assert fill_markups(groups[40], Decimal(30)) == 0
    assert fill_markups((*groups[40], locked), Decimal(25), replace_existing=True) == 2
    assert [row.manual_markup for row in rows] == [25, 25, None, None, None]


def test_new_xlsx_prices_country_and_recalculation(tmp_path):
    path = tmp_path / "Ведомость статистика.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Лист_1"
    sheet.append([None, "С 01.07.26 по 31.10.26"])
    sheet.append(_HEADERS)
    sheet.append(stock_row("Пиво 0,5л"))
    sheet.append(stock_row("Пиво 1л", ending="2.50", supplier="2,10", retail="8,90"))
    sheet.append(stock_row("Сверло", ending="2.00", retail="18.99\n19.51", country="Китай"))
    sheet["N4"] = 35
    sheet["N4"].number_format = '0"%"'
    sheet["N5"] = "12,5 %"
    workbook.save(path)
    workbook.close()

    sheet = read_sheet(path, "Лист_1")
    layout = detect_warehouse_layout(sheet)
    assert layout is not None and layout.months_label == "R:U"
    assert (layout.country_column, layout.name_column, layout.ending_column, layout.supplier_price_column, layout.price_column) == (4, 5, 10, 12, 14)
    imported = import_warehouse_products(sheet, layout, SalesQuantity.MONTHS)
    assert imported.has_origin_country
    assert [product.origin_country for product in imported.products] == ["Беларусь", "Беларусь", "Китай"]
    assert [product.supplier_price for product in imported.products] == [Decimal("10.25"), Decimal("2.1"), Decimal("10.25")]
    assert [product.can_use_markup for product in imported.products] == [True, False, False]
    assert layout.markup_column == 13
    assert [product.source_markup for product in imported.products] == [-100, 35, Decimal("12.5")]
    sold_out, in_stock, ambiguous = [ReportRow(p, 40 if p.origin_country == "Беларусь" else 53) for p in imported.products]
    assert sold_out.metrics == (5, None, 0, 0) and sold_out.manual_markup is None
    for row in (sold_out, in_stock, ambiguous):
        row.manual_markup = parse_markup_percent("20")
    assert sold_out.metrics == (5, Decimal("61.5"), 0, 0)
    assert in_stock.metrics == (5, Decimal("44.5"), Decimal("2.5"), Decimal("22.25"))
    assert ambiguous.metrics == (5, None, 2, None)
    assert "поставщика (M)" in dict(imported.column_notes)[4]

    rows = [sold_out, in_stock, ambiguous]
    belarus = summarize_countries(rows)[0]
    assert belarus.country == "Беларусь" and belarus.lines == 2
    assert [total.value for total in belarus.metrics] == [10, Decimal(106), Decimal("2.5"), Decimal("22.25")]
    assert (belarus.sold_volume.value, belarus.ending_volume.value) == (Decimal("7.5"), Decimal("2.5"))
    assert next(g for g in summarize_groups(rows) if g.group == 40).sold_amount == belarus.sold_amount

    target = tmp_path / "Результат.xlsx"
    export_xlsx(target, rows, builtin_catalog(), imported.column_notes)
    workbook = load_workbook(target)
    try:
        detail, summary = workbook.worksheets
        assert detail["D2"].value == 61.5 and detail["F2"].value == 0
        assert detail.max_column == summary.max_column == 6
        beer_line = next(line for line in summary.values if str(line[0]).startswith("№40"))
        assert beer_line[3] == 106
    finally:
        workbook.close()

    early = import_warehouse_products(sheet, layout, SalesQuantity.MONTHS, (1, 1))
    assert [product.source_markup for product in early.products] == [-100, 35, Decimal("12.5")]
    sold_out.product = early.products[0]
    assert sold_out.metrics == (2, Decimal("24.6"), None, None)
    assert sold_out.manual_markup == 20
    sold_out.manual_markup = parse_markup_percent("")
    assert sold_out.metrics == (2, None, None, None)
    sold_out.manual_markup = parse_markup_percent("0")
    assert sold_out.metrics == (2, Decimal("20.5"), None, None)


@pytest.mark.parametrize(("ending", "supplier", "retail", "expected"), [
    (0, "10", None, Decimal(60)),
    (0, 0, "—", Decimal(0)),
    (0, "10", "7", Decimal(35)),
    (0, "10", 0, Decimal(0)),
    (0, "10", "7\n9", None),
    (0, "10\n12", " ", None),
    (0, "-10", " ", None),
    (0, None, " ", None),
    (2, "10", " ", None),
    (None, "10", " ", None),
])
def test_markup_fallback_needs_a_zero_snapshot_valid_supplier_price_and_empty_retail(ending, supplier, retail, expected):
    sheet = Sheet((_HEADERS, stock_row("Товар", ending=ending, supplier=supplier, retail=retail)))
    layout = detect_warehouse_layout(sheet)
    result = import_warehouse_products(sheet, layout, SalesQuantity.MONTHS)
    assert ReportRow(result.products[0], manual_markup=Decimal(20)).metrics[1] == expected


def test_country_summary_respects_scope_and_counts_only_applicable_lines_for_dal():
    def row(name, country, group, sold, amount, end, end_amount, warehouse="Мир"):
        return ReportRow(Product(name, sold, amount, end, end_amount, warehouse=warehouse, origin_country=country), group)

    rows = [
        row("Пиво 0,5л", "Беларусь", 40, Decimal(4), Decimal(20), Decimal(2), Decimal(10)),
        row("Клей", "беларусь", 53, Decimal(3), Decimal(9), Decimal(1), Decimal(3)),
        row("Водка без объёма", "Китай", 38, Decimal(2), None, Decimal(1), None),
        row("Неизвестный", "", None, Decimal(0), Decimal(0), None, None),
        row("Вода 1л", "Беларусь", 45, Decimal(40), Decimal(40), Decimal(5), Decimal(5), warehouse="Кореличи"),
    ]
    countries = summarize_countries(r for r in rows if in_warehouse(r, "Мир"))
    assert [total.country for total in countries] == ["Беларусь", "Китай", ""]
    belarus, china, unknown = countries
    assert belarus.lines == 2 and belarus.sold_quantity.value == 7 and belarus.sold_amount.value == 29
    assert belarus.sold_volume.value == 2 and not belarus.sold_volume.partial
    assert belarus.ending_volume.value == 1 and not belarus.ending_volume.partial
    assert china.sold_amount.value is None and china.sold_volume.value is None
    assert unknown.sold_amount.value == 0 and unknown.ending_amount.value is None


def test_country_sales_share_uses_known_rub_amounts_including_rows_without_country():
    def row(country, sold_amount, warehouse="Мир"):
        return ReportRow(Product("Товар", Decimal(100), sold_amount, Decimal(5), Decimal(200),
                                 warehouse=warehouse, origin_country=country))

    rows = [
        row("Беларусь", Decimal(80)), row("Беларусь", None), row("Россия", Decimal(40)),
        row("Китай", None), row("Польша", Decimal(0)), row("", Decimal(40)),
        row("Россия", Decimal(1000), warehouse="Кореличи"),
    ]
    countries = {c.country: c for c in summarize_countries(r for r in rows if in_warehouse(r, "Мир"))}
    assert countries["Беларусь"].sold_amount.partial
    assert {name: country.sales_share_percent for name, country in countries.items()} == {
        "Беларусь": Decimal(50), "Россия": Decimal(25), "": Decimal(25), "Польша": Decimal(0), "Китай": None,
    }


@pytest.mark.parametrize("amounts", [(None, None), (Decimal(0), None), (Decimal(42), Decimal(-42))])
def test_country_sales_share_remains_blank_if_total_is_missing_or_zero(amounts):
    rows = [ReportRow(Product("Товар", None, value, None, None, origin_country=country))
            for country, value in zip(("Беларусь", "Китай"), amounts, strict=True)]
    assert [c.sales_share_percent for c in summarize_countries(rows)] == [None, None]


def test_optional_duplicate_source_fields_do_not_take_an_arbitrary_column():
    sheet = Sheet(((*_HEADERS, "Страна  происхождения", "Цена последнего поставщика", "Надбавка"), stock_row("Товар")))
    layout = detect_warehouse_layout(sheet)
    assert layout is not None and layout.country_column is None and layout.supplier_price_column is None
    assert layout.markup_column is None
    result = import_warehouse_products(sheet, layout, SalesQuantity.MONTHS)
    assert not result.has_origin_country and result.products[0].supplier_price is None
    assert result.products[0].source_markup is None


def test_general_statement_keeps_explicit_amounts_and_imports_country():
    sheet = Sheet((
        ("Страна происхождения", "Товар", "Продано, шт.", "Сумма продаж", "Конечный остаток, шт.", "Конечный остаток, сумма"),
        ("  Соед.  Королевство ", "Товар", 3, 19.99, 2, 10),
        ("—", "Без страны", 1, 4, 2, 3),
    ))
    result = import_products(sheet, guess_plan(sheet))
    assert result.has_origin_country and [p.origin_country for p in result.products] == ["Соед. Королевство", ""]
    row = ReportRow(result.products[0], manual_markup=Decimal(50))
    assert row.metrics == (3, Decimal("19.99"), 2, 10)
