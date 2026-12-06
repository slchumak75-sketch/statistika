"""Окно программы; вся обработка файлов находится в отдельных модулях."""

from __future__ import annotations

import argparse
import os
import tempfile
import tkinter as tk
import traceback
import webbrowser
from collections.abc import Iterable, Iterator
from decimal import Decimal
from pathlib import Path
from tkinter import filedialog, font, messagebox, ttk

from statistika.catalog import GROUPS, Catalog, CatalogError, load_catalog, local_catalog_path
from statistika.cell_fields import CellFields
from statistika.dialogs import CatalogDialog, ColumnMappingDialog, GroupMarkupDialog, ProductFilterDialog, SheetDialog
from statistika.inline_entry import InlineEntry
from statistika.inline_picker import InlineGroupPicker
from statistika.pricing import parse_markup_percent
from statistika.product_filters import ProductFilterColumn, ProductFilters, product_filter_choices
from statistika.report import (
    ALL_WAREHOUSES, RESULT_COLUMNS, SUMMARY_COLUMNS, CountrySummary, ReportRow, SummaryTotals,
    display_number, display_quantity, display_total, export_xlsx, fill_markups, in_warehouse,
    markup_groups, refresh_groups, summarize_countries, summarize_groups, warehouses,
)
from statistika.report_state import ReportState, load_report_state, save_report_state
from statistika.statement import ImportedProducts, ReportPeriod, Sheet, StatementError, guess_plan, import_products, list_sheets, read_sheet
from statistika.version import UPDATES_URL, VERSION
from statistika.volume import parse_container_liters
from statistika.warehouse import SalesQuantity, WarehouseLayout, detect_warehouse_layout, import_warehouse_products

_BG = "#f1f5fa"
_INK = "#16304c"
_MUTED = "#466078"
_BLUE = "#174f91"
_APP_TITLE = "Статистика — продажи и остатки"
_VOLUME_COLUMNS = ("volume", "sold_volume", "stock_volume")
_VOLUME_TOTAL_HEADERS = ("Продано дал.", "Остаток дал.")
_SOLD_QUANTITY_HEADER = "Продано, шт."
_ALL_ROWS, _ASSIGNED_ROWS, _UNASSIGNED_ROWS = "all", "assigned", "unassigned"
_GROUP_FILTER_PRESETS = {
    _ALL_ROWS: "Все строки", _ASSIGNED_ROWS: "Только с группой", _UNASSIGNED_ROWS: "Только без группы",
}
_PRODUCT_FILTER_HEADERS: dict[ProductFilterColumn, str] = {
    "name": RESULT_COLUMNS[1], "country": "Страна происхождения",
}
_SALES_LABELS = {
    SalesQuantity.MONTHS: "За выбранные месяцы",
    SalesQuantity.UNKNOWN: "Не заполнять",
    SalesQuantity.OUTFLOW: "Расход за весь период",
}


def _markup_text(value: Decimal | None) -> str:
    return "" if value is None else f"{display_number(value, trim_zeros=True)}%"


def _sales_options(layout: WarehouseLayout) -> tuple[SalesQuantity, ...]:
    return (*((SalesQuantity.MONTHS,) if layout.months else ()), SalesQuantity.UNKNOWN, SalesQuantity.OUTFLOW)


def setup_theme(root: tk.Tk) -> None:
    root.configure(background=_BG)
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", background=_BG, foreground=_INK, font="TkDefaultFont")
    style.configure("TButton", padding=(11, 6))
    style.configure("Accent.TButton", background=_BLUE, foreground="#ffffff", bordercolor=_BLUE)
    style.map("Accent.TButton", background=[("disabled", "#dbe4ed"), ("active", "#123e72")], foreground=[("disabled", _MUTED)])
    style.configure("Toolbar.TButton", padding=(7, 4))
    style.configure("Toolbar.Accent.TButton", padding=(7, 4))
    style.configure("DialogTitle.TLabel", font=("Segoe UI", 14, "bold"))
    style.configure("Muted.TLabel", foreground=_MUTED)
    style.configure("Treeview", rowheight=27, background="#ffffff", fieldbackground="#ffffff")
    style.configure("Treeview.Heading", padding=(5, 7), background="#dde8f4", foreground=_INK)
    style.map("Treeview", background=[("selected", "#c6dffa")], foreground=[("selected", _INK)])
    style.configure("Empty.TLabel", background="#ffffff", foreground=_MUTED, padding=10)


class MainWindow:
    def __init__(self, root: tk.Tk, catalog_path: Path) -> None:
        self.root = root
        self.catalog_path = catalog_path
        self.state_path = catalog_path.with_name("report-state.json")
        self.saved_state = ReportState()
        self.catalog = Catalog()
        self.rows: list[ReportRow] = []
        self.source_path: Path | None = None
        self.column_notes: tuple[tuple[int, str], ...] = ()
        self.unsaved: set[int] = set()
        self.period = ReportPeriod()
        self.warehouse_source: tuple[Sheet, WarehouseLayout] | None = None
        self.sales_options: tuple[SalesQuantity, ...] = ()
        self.applied_source = SalesQuantity.UNKNOWN
        self.month_range: tuple[int, int] | None = None
        self.warehouse_options: tuple[str | None, ...] = (None,)
        self.group_filter = tk.StringVar(value=_ALL_ROWS)
        self.product_filters = ProductFilters()
        self.sales_choice = tk.StringVar(value=SalesQuantity.UNKNOWN.value)
        self.stats_text = tk.StringVar(value="Строк: 0")
        self.source_name = ""

        root.title(f"{_APP_TITLE} · {VERSION}")
        root.geometry(f"{min(1280, root.winfo_screenwidth() - 45)}x{min(800, root.winfo_screenheight() - 90)}")
        root.minsize(850, 420)
        root.protocol("WM_DELETE_WINDOW", self.close)
        setup_theme(root)
        menu = tk.Menu(root)
        help_menu = tk.Menu(menu, tearoff=False)
        help_menu.add_command(label="Обновления…", command=self.open_updates)
        menu.add_cascade(label="Справка", menu=help_menu)
        root.configure(menu=menu)
        self._draw()
        try:
            self.catalog = load_catalog(catalog_path)
        except CatalogError as error:
            messagebox.showwarning("Справочник не прочитан", str(error), parent=root)
        try:
            self.saved_state = load_report_state(self.state_path)
        except (OSError, ValueError) as error:
            messagebox.showwarning("Настройки таблицы не прочитаны", str(error), parent=root)
        self.restore_column_widths()
        self.redraw()

    def _draw(self) -> None:
        body = ttk.Frame(self.root, padding=(8, 6))
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(body)
        toolbar.grid(row=0, sticky="ew", pady=(0, 4))
        toolbar.columnconfigure(2, weight=1)
        actions = ttk.Frame(toolbar)
        actions.grid(row=0, column=0, sticky="w")
        ttk.Button(actions, text="Открыть ведомость…", style="Toolbar.Accent.TButton", command=self.open_statement).pack(side="left")
        self.save_button = ttk.Button(actions, text="Сохранить", style="Toolbar.TButton", command=self.save_changes)
        self.save_button.pack(side="left", padx=(4, 0))
        self.export_button = ttk.Button(actions, text="Сохранить Excel…", style="Toolbar.TButton", command=self.save_report)
        self.export_button.pack(side="left", padx=4)
        ttk.Button(actions, text="Справочник групп…", style="Toolbar.TButton", command=self.edit_catalog).pack(side="left")
        stats = ttk.Label(toolbar, textvariable=self.stats_text, style="Muted.TLabel")
        stats.grid(row=0, column=2, sticky="e", padx=(8, 0))

        filters = self.filters = ttk.Frame(toolbar)
        filters.grid(row=0, column=1, sticky="w", padx=(10, 0))
        self.warehouse_fields = ttk.Frame(filters)
        self.warehouse_fields.grid(row=0, column=0, sticky="w")
        ttk.Label(self.warehouse_fields, text="Склад").pack(side="left")
        self.warehouse_selector = ttk.Combobox(self.warehouse_fields, state="disabled", values=(ALL_WAREHOUSES,), width=16)
        self.warehouse_selector.set(ALL_WAREHOUSES)
        self.warehouse_selector.pack(side="left", padx=(4, 10))
        self.warehouse_selector.bind("<<ComboboxSelected>>", lambda _event: self.redraw())

        self.period_fields = ttk.Frame(filters)
        self.period_fields.grid(row=0, column=1, sticky="w")
        ttk.Label(self.period_fields, text="Период с").pack(side="left")
        self.first_month = ttk.Combobox(self.period_fields, state="readonly", width=14)
        self.first_month.pack(side="left", padx=4)
        ttk.Label(self.period_fields, text="по").pack(side="left")
        self.last_month = ttk.Combobox(self.period_fields, state="readonly", width=14)
        self.last_month.pack(side="left", padx=(4, 0))
        for combo in (self.first_month, self.last_month):
            combo.bind("<<ComboboxSelected>>", self.change_period)
        self.period_fields.grid_remove()
        filters.grid_remove()

        def fit_toolbar(_event=None) -> None:
            if not filters.winfo_manager():
                return
            width_needed = actions.winfo_reqwidth() + filters.winfo_reqwidth() + stats.winfo_reqwidth() + 18
            row = int(width_needed > toolbar.winfo_width())
            if int(filters.grid_info()["row"]) != row:
                filters.grid(row=row, column=0 if row else 1, columnspan=3 if row else 1,
                             padx=0 if row else (10, 0), pady=(4, 0) if row else 0)

        for widget in (toolbar, filters, stats):
            widget.bind("<Configure>", fit_toolbar)

        self.tabs = ttk.Notebook(body)
        self.tabs.grid(row=1, sticky="nsew")
        table = self.detail_tab = ttk.Frame(self.tabs)
        self.summary_tab, self.country_tab = ttk.Frame(self.tabs), ttk.Frame(self.tabs)
        self.tabs.add(table, text="Товары")
        self.tabs.add(self.summary_tab, text="Сводка по группам")
        self.tabs.add(self.country_tab, text="Сводка по странам")
        self.tabs.hide(self.country_tab)
        self.tabs.bind("<<NotebookTabChanged>>", lambda _event: self.dismiss_cell_controls())
        table.columnconfigure(0, weight=1)
        table.rowconfigure(0, weight=1)
        columns = (
            ("group", RESULT_COLUMNS[0], 195, 150),
            ("name", _PRODUCT_FILTER_HEADERS["name"], 250, 170),
            ("country", _PRODUCT_FILTER_HEADERS["country"], 170, 145),
            ("volume", "Объём тары, л", 108, 108),
            ("price", "Цена", 82, 70),
            ("markup", "Надбавка ▾", 96, 85),
            ("sold_qty", _SOLD_QUANTITY_HEADER, 102, 102),
            ("sold_amount", "Продано, руб.", 104, 104),
            ("stock_qty", "Остаток, шт.", 102, 102),
            ("stock_amount", "Остаток, руб.", 104, 104),
            ("sold_volume", _VOLUME_TOTAL_HEADERS[0], 102, 102),
            ("stock_volume", _VOLUME_TOTAL_HEADERS[1], 102, 102),
        )
        self.tree = ttk.Treeview(table, columns=[col[0] for col in columns], show="headings", selectmode="browse")
        self.tree.grid(row=0, column=0, sticky="nsew")
        heading_font = font.nametofont("TkDefaultFont", root=self.root)
        for index, (name, title, width, minwidth) in enumerate(columns):
            label = f"{title} ✓ ▾" if name in _PRODUCT_FILTER_HEADERS else (
                f"{title} ▾" if name in ("group", "sold_qty") else title
            )
            minwidth = max(minwidth, heading_font.measure(label) + 14)
            self.tree.heading(name, text=title, anchor="w" if index < 3 else "center")
            self.tree.column(name, width=max(width, minwidth), minwidth=minwidth,
                             anchor="w" if index < 3 else "e", stretch=index < 2)
        self.group_menu = tk.Menu(self.tree, tearoff=False)
        self.sales_menu = tk.Menu(self.tree, tearoff=False)
        self.tree.heading("group", command=self.open_group_filter)
        for column in _PRODUCT_FILTER_HEADERS:
            self.tree.heading(column, command=lambda field=column: self.open_product_filter(field))
        self.tree.heading("markup", command=self.open_group_markup)
        sy = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
        sx = ttk.Scrollbar(table, orient="horizontal", command=self.tree.xview)
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        self.picker = InlineGroupPicker(self.tree, self.assign_group)
        self.cell_entry = InlineEntry(self.tree)
        self.markup_fields = CellFields(
            self.tree, "markup", lambda item: self.rows[int(item)].product.can_use_markup, self.edit_markup,
        )

        def update_scrollbar(bar, first, last) -> None:
            if bar.get() != (float(first), float(last)):
                self.dismiss_cell_controls()
            bar.set(first, last)
            self.markup_fields.refresh()

        self.tree.configure(yscrollcommand=lambda a, b: update_scrollbar(sy, a, b),
                            xscrollcommand=lambda a, b: update_scrollbar(sx, a, b))
        self.tree.tag_configure("odd", background="#f1f6fc")
        self.tree.bind("<Return>", self.edit_selected)
        self.tree.bind("<ButtonRelease-1>", self._click_cell, add="+")
        self.tree.bind("<Double-Button-1>", self._open_cell_entry)
        self.empty = ttk.Label(table, text="", style="Empty.TLabel", justify="center")
        self.summary_tree = self._draw_summary(self.summary_tab, "group", "Группа")
        self.country_tree = self._draw_summary(self.country_tab, "country", "Страна происхождения")

    def _draw_summary(self, tab: ttk.Frame, key: str, title: str) -> ttk.Treeview:
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(0, weight=1)
        share = (("sales_share", "Удельный вес, %", 125),) if key == "country" else ()
        columns = (
            (key, title, 250), ("lines", "Строк", 63),
            ("sold_qty", SUMMARY_COLUMNS[2], 102), ("sold_amount", SUMMARY_COLUMNS[3], 104), *share,
            ("stock_qty", SUMMARY_COLUMNS[4], 102), ("stock_amount", SUMMARY_COLUMNS[5], 104),
            ("sold_volume", _VOLUME_TOTAL_HEADERS[0], 102), ("stock_volume", _VOLUME_TOTAL_HEADERS[1], 102),
        )
        tree = ttk.Treeview(tab, columns=[column for column, _, _ in columns], show="headings", selectmode="browse")
        tree.grid(row=0, column=0, sticky="nsew")
        heading_font = font.nametofont("TkDefaultFont", root=self.root)
        for index, (column, label, width) in enumerate(columns):
            minwidth = max(min(width, 170), heading_font.measure(label) + 14)
            tree.column(column, width=max(width, minwidth), minwidth=minwidth,
                        anchor="w" if not index else "e", stretch=not index)
            tree.heading(column, text=label, anchor="w" if not index else "center")
        sy = ttk.Scrollbar(tab, orient="vertical", command=tree.yview)
        sx = ttk.Scrollbar(tab, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        return tree

    def active_warehouse(self) -> str | None:
        index = self.warehouse_selector.current()
        return self.warehouse_options[index] if index >= 0 else None

    def warehouse_rows(self) -> list[ReportRow]:
        warehouse = self.active_warehouse()
        return [row for row in self.rows if in_warehouse(row, warehouse)]

    def refresh_summaries(self, rows: list[ReportRow]) -> None:
        self.fill_summary(self.summary_tree, (
            (str(group.group), self.catalog.short_label(group.group) or "Без группы", group)
            for group in (summarize_groups(rows) if self.rows else ())
        ))
        countries = summarize_countries(rows) if self.has_country_column() else ()
        self.fill_summary(self.country_tree, (
            (str(index), country.country or "Не указана", country) for index, country in enumerate(countries)
        ))

    @staticmethod
    def fill_summary(tree: ttk.Treeview, rows: Iterable[tuple[str, str, SummaryTotals]]) -> None:
        tree.delete(*tree.get_children())
        for item, label, totals in rows:
            share: tuple[str, ...] = ()
            if isinstance(totals, CountrySummary):
                percent = totals.sales_share_percent
                share = ("" if percent is None else f"{percent:.2f}%".replace(".", ","),)
            tree.insert("", "end", iid=item, values=(
                label, totals.lines,
                display_total(totals.sold_quantity), display_total(totals.sold_amount), *share,
                display_total(totals.ending_quantity, trim_zeros=True), display_total(totals.ending_amount),
                display_total(totals.sold_volume, trim_zeros=True), display_total(totals.ending_volume, trim_zeros=True),
            ))

    def edit_catalog(self) -> None:
        self.dismiss_cell_controls()
        dialog = CatalogDialog(self.root, self.catalog, self.catalog_path)
        dialog.show()
        if dialog.result is not None:
            self.catalog = dialog.result
            self.classify()
            self.redraw(keep_position=True)

    def open_statement(self) -> None:
        self.dismiss_cell_controls()
        filename = filedialog.askopenfilename(
            parent=self.root, title="Выберите ведомость",
            filetypes=[("Табличные ведомости", ("*.xlsx", "*.xls", "*.xlsm", "*.csv", "*.tsv")), ("Все файлы", "*.*")],
        )
        if filename:
            self.open_path(Path(filename))

    def open_path(self, path: Path) -> None:
        try:
            names = list_sheets(path)
            if not names:
                raise StatementError("В книге нет листов с данными.")
        except StatementError as error:
            messagebox.showerror("Не удалось открыть ведомость", str(error), parent=self.root)
            return
        if not self.can_discard():
            return
        sheet_name = names[0]
        if len(names) > 1:
            chooser = SheetDialog(self.root, names)
            chooser.show()
            if chooser.result is None:
                return
            sheet_name = chooser.result

        self.root.configure(cursor="watch")
        self.root.update_idletasks()
        try:
            sheet = read_sheet(path, sheet_name)
            layout = detect_warehouse_layout(sheet)
            if layout is not None:
                result = import_warehouse_products(sheet, layout, _sales_options(layout)[0])
            else:
                if sheet.width < 5:
                    raise StatementError("На листе меньше пяти столбцов с данными. Проверьте файл или выберите другой лист.")
                plan = guess_plan(sheet)
                result = import_products(sheet, plan) if all(column is not None for column in plan.columns) else None
            if result is not None:
                self.display_report(path, sheet_name, result, (sheet, layout) if layout is not None else None)
                return
        except StatementError as error:
            messagebox.showerror("Не удалось открыть ведомость", str(error), parent=self.root)
            return
        finally:
            self.root.configure(cursor="")
        # Ручной выбор нужен только если заголовки не удалось определить однозначно.
        mapping = ColumnMappingDialog(self.root, sheet, plan, sheet_name)
        mapping.show()
        if mapping.result is not None:
            self.display_report(path, sheet_name, mapping.result)

    def classify(self) -> None:
        refresh_groups(self.rows, self.catalog)

    def display_report(
        self, path: Path, sheet_name: str, result: ImportedProducts,
        warehouse_source: tuple[Sheet, WarehouseLayout] | None = None,
    ) -> None:
        self.source_path = path
        self.source_name = f"{path.name} · {sheet_name}"
        self.warehouse_source = warehouse_source
        self.rows = [ReportRow(product) for product in result.products]
        self.saved_state.restore_groups(self.rows)
        self.classify()
        self.unsaved.clear()
        self.group_filter.set(_ALL_ROWS)
        self.product_filters = ProductFilters()
        available = warehouses(self.rows)
        self.warehouse_options = (None, *available)
        self.warehouse_selector.configure(values=(ALL_WAREHOUSES, *available), state="readonly" if available else "disabled")
        self.warehouse_selector.current(0)
        if available:
            self.warehouse_fields.grid()
        else:
            self.warehouse_fields.grid_remove()
        self.setup_period()
        self.set_report_metadata(result)
        self.tabs.select(self.detail_tab)
        if result.has_origin_country:
            self.tabs.add(self.country_tab)
        else:
            self.tabs.hide(self.country_tab)
        self.redraw()

    def setup_period(self) -> None:
        layout = self.warehouse_source[1] if self.warehouse_source is not None else None
        self.sales_options = _sales_options(layout) if layout is not None else ()
        self.applied_source = self.sales_options[0] if self.sales_options else SalesQuantity.UNKNOWN
        labels = tuple(month.label for month in layout.months) if layout is not None else ()
        self.month_range = (0, len(labels) - 1) if labels else None
        for combo in (self.first_month, self.last_month):
            combo.configure(values=labels)
            combo.set("")
        self.tree.heading(
            "sold_qty", text=f"{_SOLD_QUANTITY_HEADER} ▾" if self.sales_options else _SOLD_QUANTITY_HEADER,
            command=self.open_sales_menu if self.sales_options else "",
        )
        self.sync_period_fields()

    def sync_period_fields(self) -> None:
        if self.month_range is not None:
            self.first_month.current(self.month_range[0])
            self.last_month.current(self.month_range[1])
        show_months = self.applied_source == SalesQuantity.MONTHS
        if show_months:
            self.period_fields.grid()
        else:
            self.period_fields.grid_remove()
        if self.warehouse_fields.winfo_manager() or show_months:
            self.filters.grid()
        else:
            self.filters.grid_remove()

    def change_period(self, event=None) -> None:
        if self.applied_source != SalesQuantity.MONTHS:
            return
        first, last = self.first_month.current(), self.last_month.current()
        if first > last:  # Редактируемая граница всегда имеет приоритет.
            if event is not None and event.widget is self.last_month:
                first = last
            else:
                last = first
        self.apply_period(SalesQuantity.MONTHS, (first, last))

    def apply_period(self, source: SalesQuantity, new_range: tuple[int, int] | None) -> None:
        if self.warehouse_source is None or source not in self.sales_options:
            return
        if (source, new_range) == (self.applied_source, self.month_range):
            self.sync_period_fields()
            return
        sheet, layout = self.warehouse_source
        self.root.configure(cursor="watch")
        self.root.update_idletasks()
        try:
            result = import_warehouse_products(sheet, layout, source, new_range if source == SalesQuantity.MONTHS else None)
        except StatementError as error:
            self.sync_period_fields()
            messagebox.showerror("Не удалось изменить период", str(error), parent=self.root)
        else:
            self.applied_source, self.month_range = source, new_range
            self.sync_period_fields()
            for row, product in zip(self.rows, result.products, strict=True):
                row.product = product
            self.set_report_metadata(result)
            self.redraw(keep_position=True)
        finally:
            self.root.configure(cursor="")

    def set_report_metadata(self, result: ImportedProducts) -> None:
        self.period = result.period
        self.column_notes = result.column_notes
        source = ""
        if self.warehouse_source is not None and self.applied_source != SalesQuantity.MONTHS:
            source = " · Продажи не заполняются" if self.applied_source == SalesQuantity.UNKNOWN else " · Расход за весь период"
        stock = f" · Остатки: {self.period.stock_label}" if self.period.stock_label else ""
        self.root.title(f"{_APP_TITLE} · {VERSION} — {self.source_name}{source}{stock}")

    def open_updates(self) -> None:
        self.dismiss_cell_controls()
        webbrowser.open(UPDATES_URL)

    def dismiss_cell_controls(self) -> None:
        self.picker.dismiss()
        self.cell_entry.dismiss()

    def open_group_filter(self) -> None:
        menu = self.group_menu
        menu.delete(0, "end")
        for value, label in _GROUP_FILTER_PRESETS.items():
            menu.add_radiobutton(label=label, variable=self.group_filter, value=value, command=self.redraw)
        menu.add_separator()
        for number in GROUPS:
            label = self.catalog.short_label(number)
            menu.add_radiobutton(label=label if len(label) <= 72 else label[:71] + "…",
                                 variable=self.group_filter, value=str(number), command=self.redraw)
        self.popup_table_menu(menu)

    def open_product_filter(self, column: ProductFilterColumn) -> None:
        if not self.rows or (column == "country" and not self.has_country_column()):
            return
        self.dismiss_cell_controls()
        choices = product_filter_choices((row.product for _, row in self.visible_rows(skip=column)), column)
        previous = getattr(self.product_filters, column)
        dialog = ProductFilterDialog(self.root, _PRODUCT_FILTER_HEADERS[column], choices, previous)
        dialog.show(focus=dialog.search)
        if dialog.accepted and dialog.result != previous:
            setattr(self.product_filters, column, dialog.result)
            self.redraw()

    def has_country_column(self) -> bool:
        return self.tabs.tab(self.country_tab, "state") != "hidden"

    def open_sales_menu(self) -> None:
        if not self.sales_options:
            return
        menu = self.sales_menu
        menu.delete(0, "end")
        self.sales_choice.set(self.applied_source.value)
        for source in self.sales_options:
            menu.add_radiobutton(label=_SALES_LABELS[source], variable=self.sales_choice, value=source.value,
                                 command=lambda mode=source: self.apply_period(mode, self.month_range))
        self.popup_table_menu(menu)

    def popup_table_menu(self, menu: tk.Menu) -> None:
        self.dismiss_cell_controls()
        try:
            menu.tk_popup(*self.tree.winfo_pointerxy())
        finally:
            menu.grab_release()

    @staticmethod
    def matches_group_filter(group: int | None, selected: str) -> bool:
        if selected == _ALL_ROWS:
            return True
        if selected == _ASSIGNED_ROWS:
            return group is not None
        if selected == _UNASSIGNED_ROWS:
            return group is None
        return group is not None and str(group) == selected

    def visible_rows(self, *, skip: ProductFilterColumn | None = None) -> Iterator[tuple[int, ReportRow]]:
        warehouse = self.active_warehouse()
        group_filter = self.group_filter.get()
        for index, row in enumerate(self.rows):
            if (in_warehouse(row, warehouse) and self.matches_group_filter(row.group, group_filter)
                    and self.product_filters.matches(row.product, skip=skip)):
                yield index, row

    def redraw(self, *, keep_position: bool = False) -> None:
        self.dismiss_cell_controls()
        selection = self.tree.selection() if keep_position else ()
        x = self.tree.xview()[0] if keep_position else 0
        y = self.tree.yview()[0] if keep_position else 0
        self.tree.delete(*self.tree.get_children())
        selected_group = self.group_filter.get()
        heading = RESULT_COLUMNS[0] if selected_group == _ALL_ROWS else _GROUP_FILTER_PRESETS.get(
            selected_group, f"Группа №{selected_group}",
        )
        self.tree.heading("group", text=f"{heading} ▾")
        for column, title in _PRODUCT_FILTER_HEADERS.items():
            active = " ✓" if getattr(self.product_filters, column) is not None else ""
            label = f"{title}{active} ▾" if column == "name" or self.has_country_column() else title
            self.tree.heading(column, text=label)
        for visible, (index, row) in enumerate(self.visible_rows()):
            liters, sold_volume, stock_volume = row.volume_values
            sold, sold_amount, ending, ending_amount = row.metrics
            markup = _markup_text(row.manual_markup if row.product.can_use_markup else row.product.source_markup)
            self.tree.insert("", "end", iid=str(index), values=(
                self.catalog.short_label(row.group), row.product.name, row.product.origin_country,
                display_number(liters, trim_zeros=True),
                display_number(row.product.supplier_price), markup,
                display_quantity(sold, row.product.unit), display_number(sold_amount),
                display_quantity(ending, row.product.unit, trim_zeros=True), display_number(ending_amount),
                display_number(sold_volume, trim_zeros=True), display_number(stock_volume, trim_zeros=True),
            ), tags=("odd",) if visible % 2 else ())
        if keep_position:
            self.tree.xview_moveto(x)
            self.tree.yview_moveto(y)
            if selection and self.tree.exists(selection[0]):
                self.tree.selection_set(selection[0])
                self.tree.focus(selection[0])
        self.markup_fields.refresh()
        selected_rows = self.warehouse_rows()
        self.refresh_counters(selected_rows)
        self.refresh_summaries(selected_rows)

    def refresh_counters(self, rows: list[ReportRow]) -> None:
        unassigned = sum(row.group is None for row in rows)
        self.stats_text.set(f"Строк: {len(rows)} · Без группы: {unassigned}")
        if self.tree.get_children():
            self.empty.place_forget()
        else:
            self.empty.configure(text=("В этом фильтре нет строк." if self.rows else
                                       "Откройте ведомость, чтобы начать.\nСправочник 4-торг уже встроен в программу."))
            self.empty.place(relx=0.5, rely=0.48, anchor="center")
        self.export_button.state(["!disabled"] if rows else ["disabled"])

    def selected_index(self) -> int | None:
        selection = self.tree.selection()
        return int(selection[0]) if selection else None

    def clicked_cell(self, event) -> tuple[str, str] | None:
        if self.tree.identify_region(event.x, event.y) != "cell":
            return None
        item = self.tree.identify_row(event.y)
        column = self.tree.identify_column(event.x)
        return (item, self.tree.column(column, "id")) if item and column else None

    def _open_cell_entry(self, event) -> str | None:
        cell = self.clicked_cell(event)
        if cell is None or cell[1] not in ("name", "volume"):
            return None
        item, column = cell
        self.picker.dismiss()
        self.tree.selection_set(item)
        if column == "name":
            self.cell_entry.open(item, column, self.rows[int(item)].product.name)
        else:
            self.cell_entry.open(item, column, self.tree.set(item, column), self.apply_volume)
        return "break"

    def edit_markup(self, item: str) -> None:
        if self.rows[int(item)].product.can_use_markup:
            self.picker.dismiss()
            self.tree.selection_set(item)
            self.tree.focus(item)
            self.cell_entry.open(item, "markup", self.tree.set(item, "markup"), self.apply_markup)

    def update_volume_cells(self, item: str) -> None:
        for column, value in zip(_VOLUME_COLUMNS, self.rows[int(item)].volume_values, strict=True):
            self.tree.set(item, column, display_number(value, trim_zeros=True))

    def apply_volume(self, item: str, text: str) -> bool:
        try:
            liters = parse_container_liters(text)
        except ValueError as error:
            messagebox.showwarning("Объём тары", str(error), parent=self.root)
            return False
        self.rows[int(item)].manual_volume = liters
        self.update_volume_cells(item)
        self.refresh_summaries(self.warehouse_rows())
        return True

    def apply_markup(self, item: str, text: str) -> bool:
        row = self.rows[int(item)]
        if not row.product.can_use_markup:
            return False
        try:
            percent = parse_markup_percent(text)
        except ValueError as error:
            messagebox.showwarning("Надбавка", str(error), parent=self.root)
            return False
        row.manual_markup = percent
        _, sold_amount, _, ending_amount = row.metrics
        self.tree.set(item, "markup", _markup_text(percent))
        self.tree.set(item, "sold_amount", display_number(sold_amount))
        self.tree.set(item, "stock_amount", display_number(ending_amount))
        self.markup_fields.refresh()
        self.refresh_summaries(self.warehouse_rows())
        return True

    def open_group_markup(self) -> None:
        self.dismiss_cell_controls()
        warehouse = self.active_warehouse()
        groups = markup_groups(self.rows, warehouse)
        if not groups:
            messagebox.showinfo("Надбавка для группы", "На выбранном складе нет строк, где можно ввести надбавку.", parent=self.root)
            return
        counts = {group: (len(rows), sum(row.manual_markup is not None for row in rows)) for group, rows in groups.items()}
        dialog = GroupMarkupDialog(self.root, self.catalog, warehouse or ALL_WAREHOUSES, counts)
        selected = self.group_filter.get()
        if selected == _UNASSIGNED_ROWS:
            dialog.preselect(None)
        elif selected.isdecimal():
            dialog.preselect(int(selected))
        dialog.show(focus=dialog.percent if dialog.group.current() >= 0 else dialog.group)
        if dialog.result is not None:
            group, percent, replace_existing = dialog.result
            count = fill_markups(groups[group], percent, replace_existing=replace_existing)
            if count:
                self.redraw(keep_position=True)
                self.stats_text.set(f"Надбавка {_markup_text(percent)} · Строк: {count}")

    def _click_cell(self, event) -> None:
        if (cell := self.clicked_cell(event)) is not None:
            item, column = cell
            if column == "group":
                self.tree.selection_set(item)
                self.edit_selected()
            elif column == "markup":
                self.edit_markup(item)

    def edit_selected(self, _event=None) -> str:
        index = self.selected_index()
        if index is not None:
            self.cell_entry.dismiss()
            self.picker.open(str(index), self.rows[index].group, self.catalog)
        return "break"

    def assign_group(self, item: str, group: int | None) -> None:
        index = int(item)
        row = self.rows[index]
        if row.manual and row.group == group:
            return
        row.assign(group)
        self.unsaved.add(index)
        if not self.matches_group_filter(row.group, self.group_filter.get()):
            next_item = self.tree.next(item) or self.tree.prev(item)
            self.tree.delete(item)
            if next_item:
                self.tree.selection_set(next_item)
                self.tree.focus(next_item)
                self.tree.see(next_item)
        else:
            self.tree.set(item, "group", self.catalog.short_label(row.group))
            self.update_volume_cells(item)
        self.markup_fields.refresh()
        selected_rows = self.warehouse_rows()
        self.refresh_counters(selected_rows)
        self.refresh_summaries(selected_rows)

    def report_tables(self) -> dict[str, ttk.Treeview]:
        return {"products": self.tree, "groups": self.summary_tree, "countries": self.country_tree}

    def restore_column_widths(self) -> None:
        for name, tree in self.report_tables().items():
            saved = self.saved_state.widths.get(name, {})
            for column in tree["columns"]:
                if column in saved:
                    tree.column(column, width=max(tree.column(column, "minwidth"), saved[column]))
        self.markup_fields.refresh()

    def save_changes(self) -> None:
        self.dismiss_cell_controls()
        widths = {name: {column: tree.column(column, "width") for column in tree["columns"]}
                  for name, tree in self.report_tables().items()}
        state = ReportState(widths, self.saved_state.reference)
        try:
            state = state.with_corrections(self.rows[index] for index in sorted(self.unsaved))
            save_report_state(self.state_path, state)
        except (OSError, ValueError) as error:
            messagebox.showerror("Не удалось сохранить изменения", str(error), parent=self.root)
            return
        self.saved_state = state
        if self.unsaved:
            state.restore_groups(self.rows)
            self.unsaved.clear()
            self.redraw(keep_position=True)
        self.stats_text.set("Изменения сохранены")

    def save_report(self) -> None:
        self.dismiss_cell_controls()
        warehouse = self.active_warehouse()
        if not self.warehouse_rows() or self.source_path is None:
            return
        filename = filedialog.asksaveasfilename(
            parent=self.root, title="Сохранить результат", initialdir=str(self.source_path.parent),
            initialfile=f"{self.source_path.stem} — результат.xlsx", defaultextension=".xlsx",
            filetypes=[("Книга Excel", "*.xlsx")],
        )
        if not filename:
            return
        path = Path(filename)
        if path.resolve() == self.source_path.resolve():
            messagebox.showerror("Выберите другое имя", "Результат не должен заменять исходную ведомость.", parent=self.root)
            return
        self.root.configure(cursor="watch")
        self.root.update_idletasks()
        try:
            export_xlsx(path, self.rows, self.catalog, self.column_notes, period=self.period, warehouse=warehouse)
        except (OSError, ValueError) as error:
            messagebox.showerror("Не удалось сохранить Excel", str(error), parent=self.root)
        else:
            count = sum(in_warehouse(row, warehouse) for row in self.rows)
            self.stats_text.set(f"Excel сохранён · Строк: {count}")
        finally:
            self.root.configure(cursor="")

    def can_discard(self) -> bool:
        return not self.unsaved or messagebox.askyesno(
            "Несохранённые назначения",
            "Ручные назначения не запомнены. Продолжить без сохранения?\n"
            "Чтобы восстановить их при следующем открытии, нажмите «Сохранить» на верхней панели.",
            parent=self.root,
        )

    def close(self) -> None:
        if self.can_discard():
            self.root.destroy()


def _double_click_cell(app: MainWindow, item: str, column: str, now: int, *, opens: bool = True) -> None:
    tree, entry = app.tree, app.cell_entry
    x, y, width, height = tree.bbox(item, column)
    for time in (now, now + 80):
        tree.event_generate("<ButtonPress-1>", x=x + width // 2, y=y + height // 2, time=time)
        tree.event_generate("<ButtonRelease-1>", x=x + width // 2, y=y + height // 2, time=time + 20)
        app.root.update()
    assert entry.item == (item if opens else None) and bool(entry.winfo_ismapped()) == opens, (
        f"Неожиданное состояние редактора {item}/{column}: {entry.item!r}"
    )


def _check_volume_cells(app: MainWindow, base: Path) -> Path:
    """Проверка ввода и пересчёта в таблице, а не только чисел модели."""
    from itertools import count
    from unittest.mock import patch

    root, tree, entry = app.root, app.tree, app.cell_entry
    source = base / "Напитки ТМЦ.csv"
    name = 'Пиво "Портер 8/20" 0,5л'
    source.write_text(
        "С 01.10.26 по 15.11.26\n"
        "Склад;Группа номенклатуры;Номенклатура;Ед.;Начальный остаток;Приход;Расход;"
        "Конечный остаток;Розничная цена;Октябрь 2026 г.;Ноябрь 2026 г.\n"
        f"Мир;Напитки;{name};шт.;2;5;6;3,00;4,50;2;4\n"
        'Мир;Напитки;Пиво "Без маркировки" 0,5;шт.;2;5;3;4,00;12;1;2\n'
        "Кореличи;Краски;Краска БТ-177 Бронза 0,5л;шт.;1;2;1;2,50;7;1;0\n"
        'Кореличи;Напитки;Пиво "Светлое" 1л;шт.;2;3;3;2,00;6;1;2\n',
        encoding="utf-8",
    )
    app.open_path(source)
    root.update()
    assert [row.group for row in app.rows] == [40, 40, 53, 40]
    assert tree["columns"][1:4] == ("name", "country", "volume") and tree["columns"][-2:] == _VOLUME_COLUMNS[1:]
    assert all(tree.set(item, "country") == "" for item in tree.get_children())
    assert tuple(tree.heading(col, "text") for col in _VOLUME_COLUMNS) == ("Объём тары, л", "Продано дал.", "Остаток дал.")
    assert tree.set("0", "stock_qty") == "3" and tree.set("2", "stock_qty") == "2,5"
    summary = app.summary_tree
    assert summary["columns"][-2:] == _VOLUME_COLUMNS[1:]
    assert tuple(summary.heading(col, "text") for col in _VOLUME_COLUMNS[1:]) == ("Продано дал.", "Остаток дал.")

    def volumes(item: str = "0") -> tuple[str, ...]:
        return tuple(tree.set(item, column) for column in _VOLUME_COLUMNS)

    def group_volumes(group: str) -> tuple[str, ...]:
        return tuple(summary.set(group, column) for column in _VOLUME_COLUMNS[1:])

    assert volumes() == ("0,5", "3", "1,5")
    assert volumes("1") == ("", "", "") and volumes("2") == ("0,5", "", "")
    assert group_volumes("40") == ("6*", "3,5*") and group_volumes("53") == ("", "")
    app.tabs.select(app.summary_tab)
    root.update()
    assert summary.winfo_ismapped()
    app.tabs.select(app.detail_tab)
    root.update()
    timestamps = count(1000, 1000)

    tree.focus_force()
    root.update()
    _double_click_cell(app, "0", "name", next(timestamps))
    assert entry.instate(["readonly"]) and entry.get() == name
    fragment = "Портер 8/20"
    start = name.index(fragment)
    entry.selection_range(start, start + len(fragment))
    entry.event_generate("<<Copy>>")
    assert root.clipboard_get() == fragment
    entry.delete(0, "end")
    assert entry.get() == tree.set("0", "name") == name

    def enter_volume(text: str, key: str, item: str = "0") -> None:
        _double_click_cell(app, item, "volume", next(timestamps))
        assert not entry.instate(["readonly"])
        entry.delete(0, "end")
        entry.insert(0, text)
        entry.focus_force()
        entry.event_generate(key)
        root.update()

    enter_volume("750 мл", "<Return>")
    assert entry.item is None and volumes() == ("0,75", "4,5", "2,25")
    assert group_volumes("40") == ("7,5*", "4,25*")
    enter_volume("1,25", "<Escape>")
    assert entry.item is None and app.rows[0].manual_volume == Decimal("0.75")
    with patch.object(messagebox, "showwarning") as warning:
        enter_volume("-5", "<Return>")
        warning.assert_called_once()
    assert entry.item == "0" and volumes() == ("0,75", "4,5", "2,25")
    entry.dismiss(focus_tree=True)
    enter_volume("0,5", "<Return>", "1")
    assert volumes("1") == ("0,5", "1,5", "2") and group_volumes("40") == ("9", "6,25")
    enter_volume("", "<Return>", "1")
    assert volumes("1") == ("", "", "") and app.rows[1].manual_volume is None
    assert group_volumes("40") == ("7,5*", "4,25*")

    app.warehouse_selector.current(app.warehouse_options.index("Мир"))
    app.group_filter.set("53")
    app.redraw()
    assert not tree.get_children() and group_volumes("40") == ("4,5*", "2,25*")
    app.group_filter.set(_ALL_ROWS)
    app.redraw()
    app.assign_group("0", 46)
    assert volumes() == ("0,75", "", "") and group_volumes("46") == group_volumes("40") == ("", "")
    app.assign_group("0", 45)
    assert volumes() == ("0,75", "4,5", "2,25") and group_volumes("45") == ("4,5", "2,25")
    app.group_filter.set("45")
    app.redraw()
    app.last_month.current(0)
    app.last_month.event_generate("<<ComboboxSelected>>")
    root.update()
    assert app.active_warehouse() == "Мир" and app.group_filter.get() == "45"
    assert tree.get_children() == ("0",) and app.rows[0].manual_volume == Decimal("0.75")
    assert volumes() == ("0,75", "1,5", "") and group_volumes("45") == ("1,5", "")
    return source


def _click_markup_cell(app: MainWindow, item: str, now: int, *, opens: bool) -> None:
    tree = app.tree
    tree.see(item)
    app.root.update()
    x, y, width, height = tree.bbox(item, "markup")
    left, right = max(1, x), min(tree.winfo_width() - 1, x + width)
    assert left < right
    px, py = (left + right) // 2, y + height // 2
    field = next((widget for widget in app.markup_fields.fields if widget.winfo_ismapped()
                  and widget.winfo_x() <= px < widget.winfo_x() + widget.winfo_width()
                  and widget.winfo_y() <= py < widget.winfo_y() + widget.winfo_height()), None)
    assert bool(field) == opens, f"Неожиданная рамка надбавки в строке {item}"
    if field is not None:
        field.event_generate("<ButtonPress-1>", x=px - field.winfo_x(), y=py - field.winfo_y(), time=now)
    else:
        tree.event_generate("<ButtonPress-1>", x=px, y=py, time=now)
        tree.event_generate("<ButtonRelease-1>", x=px, y=py, time=now + 20)
    app.root.update()
    assert app.cell_entry.item == (item if opens else None) and bool(app.cell_entry.winfo_ismapped()) == opens


def _check_price_and_country(app: MainWindow, base: Path) -> Path:
    from itertools import count
    from unittest.mock import patch

    from openpyxl import load_workbook

    source = base / "Ведомость со странами.csv"
    source.write_text(
        "С 01.10.26 по 15.11.26\n"
        "Склад;Страна происхождения;Номенклатура;Ед.;Начальный остаток;Приход;Расход;Конечный остаток;"
        "Цена последнего поставщика;Оптовая надбавка;Розничная цена;Октябрь 2026 г.;Ноябрь 2026 г.\n"
        "Мир;Беларусь;Пиво 0,5л;шт.;2;2;4;0,00;10,00;-100; ;1;3\n"
        "Мир;Россия;Пиво 1л;шт.;4;1;2;3,00;5,00;60;8,00;1;1\n"
        "Кореличи;Беларусь;Пиво 1л;шт.;3;2;3;2,00;3,00;33;4,00;2;1\n"
        "Мир; ;Краска БТ-177 Бронза 0,5л;шт.;2;1;1;2,00;9,00;17;10,00;0;1\n"
        "Мир;Россия;Пиво 0,33л;шт.;3;0;3;0,00;5,00;-100;;2;1\n"
        "Кореличи;Россия;Пиво светлое 0,5л;шт.;2;1;3;0;6;-100;;1;2\n"
        "Мир;Россия;Водка 0,5л;шт.;1;1;2;0;8;-100;;1;1\n",
        encoding="utf-8",
    )
    with patch.object(app, "can_discard", return_value=True):
        app.open_path(source)
    root, tree, entry, countries = app.root, app.tree, app.cell_entry, app.country_tree
    root.update()
    assert tree["columns"][1:6] == ("name", "country", "volume", "price", "markup")
    assert tree.heading("name", "text") == "Наименование товара ▾"
    assert tree.heading("country", "text") == "Страна происхождения ▾"
    assert tuple(tree.set(item, "country") for item in tree.get_children()) == (
        "Беларусь", "Россия", "Беларусь", "", "Россия", "Россия", "Россия",
    )
    assert tree.heading("price", "text") == "Цена" and tree.heading("markup", "text") == "Надбавка ▾"
    assert tree.set("0", "price") == "10,00" and tree.set("0", "markup") == tree.set("0", "sold_amount") == ""
    assert tree.set("0", "stock_amount") == "0" and tree.set("1", "sold_amount") == "16,00"

    def country_value(name: str, column: str) -> str:
        item = next(item for item in countries.get_children() if countries.set(item, "country") == name)
        return countries.set(item, column)

    assert app.tabs.tab(app.country_tab, "state") == "normal"
    assert countries.heading("country", "text") == "Страна происхождения"
    assert countries["columns"][3:5] == ("sold_amount", "sales_share")
    assert countries.heading("sales_share", "text") == "Удельный вес, %"
    assert country_value("Не указана", "lines") == "1" and country_value("Беларусь", "sold_amount") == "12,00*"
    assert country_value("Беларусь", "sales_share") == "31,58%" and country_value("Не указана", "sales_share") == "26,32%"
    assert country_value("Беларусь", "sold_volume") == "5"
    app.tabs.select(app.country_tab)
    root.update()
    assert countries.winfo_ismapped()
    app.tabs.select(app.detail_tab)
    tree.focus_force()
    root.update()
    timestamps = count(20000, 1000)

    def choose_filter(column: ProductFilterColumn, search: str | None, expected: str = "") -> None:
        def choose(dialog, *, focus):
            assert focus is dialog.search
            if search is None:
                dialog.reset_button.invoke()
                return
            dialog.query.set("нет такого товара или страны для CI")
            assert dialog.options.size() == 0 and dialog.apply_button.instate(["disabled"])
            dialog.query.set(search)
            assert dialog.options.get(0, "end") == (expected,)
            dialog.apply_button.invoke()

        with patch.object(ProductFilterDialog, "show", choose):
            root.tk.call(tree.heading(column, "command"))
        root.update()

    choose_filter("name", "ПИВО 1Л", "Пиво 1л")
    assert tree.get_children() == ("1", "2") and "✓" in tree.heading("name", "text")
    choose_filter("country", "белАрусЬ", "Беларусь")
    assert tree.get_children() == ("2",) and "✓" in tree.heading("country", "text")
    assert country_value("Беларусь", "sold_amount") == "12,00*"
    choose_filter("name", None)
    assert tree.get_children() == ("0", "2")
    choose_filter("country", None)
    choose_filter("country", "не указана", "Не указана (пустая ячейка)")
    assert tree.get_children() == ("3",) and tree.set("3", "country") == ""
    choose_filter("country", None)
    assert len(tree.get_children()) == 7 and app.product_filters == ProductFilters()

    def enter_markup(item: str, value: str) -> None:
        _click_markup_cell(app, item, next(timestamps), opens=True)
        entry.delete(0, "end")
        entry.insert(0, value)
        entry.focus_force()
        entry.event_generate("<Return>")
        root.update()

    enter_markup("0", "20%")
    assert entry.item is None and tree.set("0", "markup") == "20%" and app.rows[0].metrics[1] == Decimal(48)
    assert Decimal(tree.set("0", "sold_amount").replace(",", ".")) == 48
    assert Decimal(country_value("Беларусь", "sold_amount").replace(",", ".")) == 60
    assert country_value("Беларусь", "sales_share") == "69,77%"
    beer_amount = app.summary_tree.set("40", "sold_amount")
    assert beer_amount.endswith("*") and Decimal(beer_amount[:-1].replace(",", ".")) == 76
    with patch.object(messagebox, "showwarning") as warning:
        enter_markup("0", "-100")
        warning.assert_called_once()
    assert entry.item == "0" and tree.set("0", "markup") == "20%"
    entry.dismiss(focus_tree=True)
    _click_markup_cell(app, "1", next(timestamps), opens=False)
    assert not app.apply_markup("1", "100") and app.rows[1].manual_markup is None
    assert tree.set("1", "markup") == "60%" and tree.set("1", "sold_amount") == "16,00" and app.rows[1].metrics[3] == 24

    app.warehouse_selector.current(app.warehouse_options.index("Мир"))
    app.group_filter.set("53")
    app.redraw()
    assert tree.get_children() == ("3",) and country_value("Беларусь", "lines") == "1"
    assert Decimal(country_value("Беларусь", "sold_amount").replace(",", ".")) == 48
    assert country_value("Беларусь", "sales_share") == "64,86%"
    app.last_month.current(0)
    app.last_month.event_generate("<<ComboboxSelected>>")
    root.update()
    assert app.rows[0].manual_markup == 20 and country_value("Беларусь", "stock_amount") == ""
    assert Decimal(country_value("Беларусь", "sold_amount").replace(",", ".")) == 12
    assert country_value("Беларусь", "sales_share") == "60,00%"
    app.group_filter.set(_ALL_ROWS)
    app.redraw()
    root.update()
    assert tree.set("1", "stock_qty") == "" and tree.set("1", "markup") == "60%"
    _click_markup_cell(app, "1", next(timestamps), opens=False)

    app.group_filter.set("40")
    app.redraw()
    choose_filter("name", "Пиво 0,5л", "Пиво 0,5л")
    assert tree.get_children() == ("0",)

    def fill_group_markup(dialog, *, focus):
        assert focus is dialog.percent and dialog.groups[dialog.group.current()] == 40
        assert not dialog.replace_existing.get() and dialog.target_count() == 1
        dialog.percent.insert(0, "30%")
        dialog.apply_button.invoke()

    with patch.object(GroupMarkupDialog, "show", fill_group_markup):
        root.tk.call(tree.heading("markup", "command"))
    root.update()
    assert tree.get_children() == ("0",) and tree.set("0", "markup") == "20%"
    assert [row.manual_markup for row in app.rows] == [20, None, None, None, 30, None, None]
    russian_amount = country_value("Россия", "sold_amount")
    assert app.rows[4].metrics[1] == 13 and russian_amount.endswith("*")
    assert Decimal(russian_amount[:-1].replace(",", ".")) == 21
    assert country_value("Беларусь", "sales_share") == "36,36%"
    target = base / "Экспорт при фильтрах.xlsx"
    with patch.object(filedialog, "asksaveasfilename", return_value=str(target)):
        app.save_report()
    book = load_workbook(target)
    try:
        detail, summary = book.worksheets
        assert detail.max_row == 6 and detail.max_column == summary.max_column == 6
        assert [cell.value for cell in detail["D"][1:]] == [12, 8, 0, 13, None]
    finally:
        book.close()
    app.apply_period(SalesQuantity.UNKNOWN, app.month_range)
    assert app.product_filters.name == "Пиво 0,5л" and tree.get_children() == ("0",)
    assert all(countries.set(item, "sales_share") == "" for item in countries.get_children())
    return source


def _check_markup_scrolling(app: MainWindow, source: Path) -> None:
    lines = source.read_text(encoding="utf-8").splitlines(keepends=True)
    path = source.with_name("Прокрутка.csv")
    path.write_text("".join(lines[:2] + lines[2:4] * 40), encoding="utf-8")
    app.open_path(path)
    root, tree = app.root, app.tree
    root.update()
    _click_markup_cell(app, "0", 42000, opens=True)
    assert 0 < len(app.markup_fields.fields) < len(app.rows)
    tree.yview_moveto(1)
    root.update()
    assert app.cell_entry.item is None
    _click_markup_cell(app, "78", 43000, opens=True)
    x = tree.bbox("78", "markup")[0]
    tree.xview_moveto(1)
    root.update()
    assert app.cell_entry.item is None and tree.bbox("78", "markup")[0] < x
    _click_markup_cell(app, "78", 44000, opens=True)


def _self_test(marker: Path) -> int:
    """Проверка запуска собранного EXE, Tk и упакованных данных на Windows-раннере."""
    from unicodedata import normalize
    from unittest.mock import patch

    from openpyxl import Workbook, load_workbook

    from statistika.catalog import RecognitionRule
    from statistika.classifier import Classifier

    def unexpected_dialog(title, message, **_kwargs):
        raise AssertionError(f"{title}: {message}")

    try:
        with (tempfile.TemporaryDirectory() as directory,
              patch.dict(os.environ),
              patch.object(messagebox, "showerror", side_effect=unexpected_dialog),
              patch.object(messagebox, "showwarning", side_effect=unexpected_dialog)):
            base = Path(directory)
            profile = base / "user-profile"
            os.environ.update(LOCALAPPDATA=str(profile), XDG_DATA_HOME=str(profile))
            catalog_path = local_catalog_path()
            assert catalog_path == profile / "Statistika" / "catalog.json"
            load_catalog(catalog_path)  # При ошибке ресурса не показывать модальное окно в CI.
            statement = base / "Ведомость.csv"
            statement.write_text(
                "Товар;Продано, шт.;Сумма продаж;Конечный остаток, шт.;Конечный остаток, сумма\n"
                "Носки мужские;2;5,20;3;7,80\n"
                "Неизвестный товар;1;2;0;0\n",
                encoding="utf-8",
            )
            root = tk.Tk()
            root.withdraw()
            try:
                app = MainWindow(root, catalog_path)
                errors: list[str] = []
                root.report_callback_exception = lambda *exc: errors.append("".join(traceback.format_exception(*exc)))
                root.deiconify()
                root.update()
                catalog_editor = CatalogDialog(root, app.catalog, catalog_path)
                catalog_editor.deiconify()
                root.update()
                assert tuple(catalog_editor.tabs.tab(tab_id, "text") for tab_id in catalog_editor.tabs.tabs()) == (
                    "Пункты PDF", "Правила распознавания",
                )
                catalog_editor.tabs.select(catalog_editor.points_tab)
                root.update()
                catalog_editor.points_text.insert("end", "\n75. Дополнительный пункт CI.")
                catalog_editor.tabs.select(catalog_editor.rules_tab)
                root.update()
                editor = catalog_editor.rule_editor
                assert editor.tree["columns"] == ("enabled", "phrase", "exclude", "delete")
                assert editor.tree.heading("exclude", "text") == "Исключение"
                assert not hasattr(editor, "group") and not hasattr(catalog_editor, "restore_button")

                def assert_phrases_in_order() -> None:
                    phrases: dict[str, list[str]] = {}
                    for item in editor.tree.get_children():
                        if ":" in item:
                            phrases.setdefault(item.split(":")[0], []).append(editor.tree.set(item, "phrase"))
                    assert phrases and all(
                        values == sorted(values, key=lambda value: normalize("NFKC", value).casefold().replace("ё", "е\uffff"))
                        for values in phrases.values()
                    )

                assert_phrases_in_order()
                editor.query.set("ГЕЛЬ")
                assert {"57", "63"} <= {item.split(":")[0] for item in editor.tree.get_children()}
                assert_phrases_in_order()
                catalog_editor.rule_group.current(1 + GROUPS.index(57))
                catalog_editor.rule_group.event_generate("<<ComboboxSelected>>")
                root.update()
                assert {item.split(":")[0] for item in editor.tree.get_children() if ":" in item} == {"57"}
                assert catalog_editor.rule_description.get() == app.catalog.label(57)
                catalog_editor.rule_group.current(0)
                catalog_editor.rule_group.event_generate("<<ComboboxSelected>>")
                root.update()

                editor.phrase.insert(0, "Фраза без группы CI")
                with patch.object(messagebox, "showwarning") as warning:
                    assert not editor.include_phrase()
                    warning.assert_called_once()
                assert not editor.rules
                editor.phrase.delete(0, "end")
                catalog_editor.rule_group.current(1 + GROUPS.index(53))
                catalog_editor.rule_group.event_generate("<<ComboboxSelected>>")
                root.update()
                assert catalog_editor.rule_description.get() == app.catalog.label(53)

                def click_phrase(item: str, column: str) -> None:
                    editor.tree.see(item)
                    root.update()
                    x, y, width, height = editor.tree.bbox(item, column)
                    editor.tree.event_generate("<ButtonRelease-1>", x=x + width // 2, y=y + height // 2)
                    root.update()

                original_rule = RecognitionRule("шпатель", at_start=True, also=("фасадный",))
                index = app.catalog.recognition_rules(53).index(original_rule)
                rule_item = f"53:{index}"
                editor.query.set("ШПАТЕЛЬ ФАСАДНЫЙ")
                assert editor.tree.set(rule_item, "enabled") == "☑"
                click_phrase(rule_item, "enabled")
                assert editor.tree.set(rule_item, "enabled") == "☐" and editor.rules[53][index].disabled

                editor.phrase.insert(0, "Пробная фраза CI")
                editor.include_button.invoke()
                enabled_phrase = RecognitionRule("Пробная фраза CI")
                exclusion = RecognitionRule("Пробная фраза CI", exclude=True)
                added = f"53:{len(editor.rules[53]) - 1}"
                assert editor.rules[53][-1] == enabled_phrase and editor.tree.set(added, "exclude") == ""
                click_phrase(added, "exclude")
                assert editor.rules[53][-1] == exclusion and editor.tree.set(added, "exclude") == "Исключение"
                assert editor.tree.set(added, "enabled") == "☑"
                assert editor.tree.set(added, "phrase") == "Пробная фраза CI"
                click_phrase(added, "exclude")
                assert editor.rules[53][-1] == enabled_phrase and editor.tree.set(added, "exclude") == ""
                click_phrase(added, "exclude")
                editor.phrase.insert(0, "Временная фраза CI")
                editor.include_button.invoke()
                temporary = f"53:{len(editor.rules[53]) - 1}"
                assert editor.tree.set(temporary, "delete") == "Удалить"
                click_phrase(temporary, "delete")
                assert not editor.tree.exists(temporary) and editor.rules[53][-1] == exclusion
                catalog_editor.save_button.invoke()
                saved = load_catalog(catalog_path)
                assert saved == catalog_editor.result
                assert saved.points == {**app.catalog.points, 75: "Дополнительный пункт CI."} and saved.source == app.catalog.source
                assert saved.rules[53][index] == RecognitionRule("шпатель", at_start=True, also=("фасадный",), disabled=True)
                assert saved.rules[53][-1] == exclusion
                classifier = Classifier(saved)
                assert classifier.group_for("Муфта PPR 40 мм") == 53
                assert classifier.group_for("Муфта PPR 40 мм — пробная фраза CI") is None

                assert len(app.catalog.points) == 74 and not app.catalog.missing
                with patch.object(ColumnMappingDialog, "show", side_effect=AssertionError("Лишнее окно сопоставления")):
                    app.open_path(statement)
                assert not app.period_fields.winfo_manager()
                root.update()
                assert [row.group for row in app.rows] == [100, None]
                assert len(app.tree.get_children()) == 2
                for column, unit in (("sold_qty", "шт."), ("sold_amount", "руб."), ("stock_qty", "шт."), ("stock_amount", "руб.")):
                    assert unit in app.tree.heading(column, "text")

                def choose_group_filter(value: str) -> None:
                    with patch.object(app.group_menu, "tk_popup") as popup:
                        root.tk.call(app.tree.heading("group", "command"))
                        popup.assert_called_once()
                    option = next(index for index in range(app.group_menu.index("end") + 1)
                                  if app.group_menu.type(index) == "radiobutton" and app.group_menu.entrycget(index, "value") == value)
                    app.group_menu.invoke(option)
                    root.update()

                choose_group_filter(_UNASSIGNED_ROWS)
                assert app.tree.get_children() == ("1",)
                choose_group_filter(_ALL_ROWS)
                assert app.tree.get_children() == ("0", "1") and app.tree.heading("group", "text").endswith("▾")
                x, y, width, height = app.tree.bbox("1", "#1")
                app.tree.event_generate("<ButtonRelease-1>", x=x + width // 2, y=y + height // 2)
                root.update()
                assert app.picker.item == "1" and app.picker.options.size() == len(GROUPS) + 1
                assert app.picker.options.curselection() == (0,)
                app.picker.options.selection_clear(0, "end")
                app.picker.options.selection_set(1)
                app.picker.choose()
                assert app.rows[1].manual and app.rows[1].group == GROUPS[0]
                app.edit_selected()
                assert app.picker.item == "1"
                app.picker.options.selection_clear(0, "end")
                app.picker.options.selection_set(0)
                app.picker.choose()
                assert app.rows[1].manual and app.rows[1].group is None
                export_xlsx(base / "result.xlsx", app.rows, app.catalog)
                assert (base / "result.xlsx").is_file()

                # Нераспознанный файл всё ещё можно сопоставить вручную, а книга с несколькими листами предлагает только выбор листа.
                manual_path = base / "Без заголовка.xlsx"
                workbook = Workbook()
                workbook.active.title = "Обложка"
                workbook.create_sheet("Данные").append(["Гольфы", 2, 3, 4, 5])
                workbook.save(manual_path)
                workbook.close()

                def choose_second(dialog):
                    dialog.sheets.current(1)
                    dialog.submit()

                def map_columns(dialog):
                    assert not hasattr(dialog, "preview") and dialog.first.get() == "0"
                    for column, combo in enumerate(dialog.columns, 1):
                        combo.current(column)
                    dialog.submit()

                with patch.object(SheetDialog, "show", choose_second), patch.object(ColumnMappingDialog, "show", map_columns), \
                        patch.object(app, "can_discard", return_value=True):
                    app.open_path(manual_path)
                assert len(app.rows) == 1 and app.rows[0].group == 100
                assert app.rows[0].product.metrics == (2, 3, 4, 5)

                warehouse = base / "Остатки ТМЦ.csv"
                warehouse.write_text(
                    "С 01.10.26 по 15.11.26\n"
                    "Склад;Группа номенклатуры;Номенклатура;Ед.;Начальный остаток;Приход;Расход;"
                    "Конечный остаток;Розничная цена;Октябрь 2026 г.;Ноябрь 2026 г.\n"
                    "Мир;АРХИВ;Американка 1/2 прямая Kalde;шт.;2;3;2;3;4,80;4;1\n"
                    "Кореличи;Абразивы;Американка 1/2 прямая Kalde;шт.;5;4;1;8;12;6;3\n"
                    "Мир;Электрика;Автомат ВА 47-29 1п 16А IEK;шт.;1;2;4;5;2,50;0;2\n"
                    "Мир;Клеи;Клей Бустилат 0,9кг;банка;1;5;3;4;3;2;3\n",
                    encoding="utf-8",
                )
                with patch.object(ColumnMappingDialog, "show", side_effect=AssertionError("Лишнее окно импорта")):
                    app.open_path(warehouse)
                root.update()
                assert [row.group for row in app.rows] == [53, 53, 53, 53]
                assert app.applied_source == SalesQuantity.MONTHS and app.period.sales_months == ("Октябрь 2026", "Ноябрь 2026")
                assert app.rows[0].product.metrics == (5, 24, 3, Decimal("14.4"))
                assert app.period_fields.winfo_ismapped() and app.warehouse_fields.winfo_ismapped()
                assert not hasattr(app, "sales_selector") and not hasattr(app, "edit_button")
                geometry = root.geometry()
                toolbar = app.filters.master
                for width in (1240, 850):
                    root.geometry(f"{width}x540")
                    root.update()
                    assert app.last_month.winfo_ismapped()
                    assert app.last_month.winfo_rootx() + app.last_month.winfo_width() <= toolbar.winfo_rootx() + toolbar.winfo_width()
                root.geometry(geometry)
                root.update()
                app.warehouse_selector.current(app.warehouse_options.index("Мир"))
                app.warehouse_selector.event_generate("<<ComboboxSelected>>")
                root.update()
                assert app.tree.get_children() == ("0", "2", "3")
                assert app.summary_tree.set("53", "lines") == "3"
                assert app.summary_tree.set("53", "sold_qty") == "12"
                choose_group_filter("53")
                assert "№53" in app.tree.heading("group", "text")
                assert app.tree.set("2", "group") == app.catalog.short_label(53)
                app.assign_group("0", 100)
                assert app.tree.get_children() == ("2", "3")
                assert [row.group for row in app.rows] == [100, 53, 53, 53]
                assert app.unsaved == {0}

                # Изменение периода не читает файл заново и не теряет склад, фильтр и ручные назначения.
                with patch("statistika.app.read_sheet", side_effect=AssertionError("Повторное чтение файла")):
                    app.last_month.current(0)
                    app.last_month.event_generate("<<ComboboxSelected>>")
                    root.update()
                    assert app.period.sales_months == ("Октябрь 2026",)
                    assert app.rows[0].product.metrics == (4, Decimal("19.2"), None, None)
                    assert app.rows[2].product.metrics == (0, 0, None, None)
                    # Конец раньше нового начала: обе границы становятся ноябрём.
                    app.first_month.current(1)
                    app.first_month.event_generate("<<ComboboxSelected>>")
                    root.update()
                assert app.last_month.current() == 1
                assert app.period.sales_months == ("Ноябрь 2026",) and app.period.stock_label == "15.11.2026"
                assert app.rows[0].product.metrics == (1, Decimal("4.8"), 3, Decimal("14.4"))
                assert app.active_warehouse() == "Мир" and app.group_filter.get() == "53"
                assert app.rows[0].manual and app.rows[0].group == 100 and app.unsaved == {0}
                assert app.tree.get_children() == ("2", "3") and app.tree.set("2", "sold_amount") == "5,00"
                assert app.summary_tree.set("53", "sold_qty") == "5"  # 2 шт. + 3 банки
                assert app.summary_tree.set("100", "sold_qty") == "1"

                def choose_sales_source(source: SalesQuantity) -> None:
                    with patch.object(app.sales_menu, "tk_popup") as popup:
                        root.tk.call(app.tree.heading("sold_qty", "command"))
                        popup.assert_called_once()
                    option = next(index for index in range(app.sales_menu.index("end") + 1)
                                  if app.sales_menu.entrycget(index, "value") == source.value)
                    app.sales_menu.invoke(option)
                    root.update()

                assert app.tree.heading("sold_qty", "text") == "Продано, шт. ▾"
                choose_sales_source(SalesQuantity.OUTFLOW)
                assert app.rows[0].product.metrics[:2] == (2, Decimal("9.6")) and not app.period_fields.winfo_manager()
                choose_sales_source(SalesQuantity.UNKNOWN)
                assert app.rows[0].product.metrics[:2] == (None, None) and not app.period_fields.winfo_manager()
                choose_sales_source(SalesQuantity.MONTHS)
                assert app.period.sales_months == ("Ноябрь 2026",) and app.period_fields.winfo_ismapped()

                target = base / "warehouse-result.xlsx"
                with patch.object(filedialog, "asksaveasfilename", return_value=str(target)):
                    app.save_report()
                workbook = load_workbook(target)
                try:
                    detail, summary = workbook.worksheets
                    assert detail.max_row == 4 and detail.max_column == 6
                    assert tuple(cell.value for cell in detail[2][2:]) == (1, 4.8, 3, 14.4)
                    assert detail["A3"].value == app.catalog.label(53)
                    assert detail.auto_filter.ref == "A1:F4"
                    assert tuple(cell.value for cell in summary[6 + GROUPS.index(53)][2:]) == (5, 14, 9, 24.5)
                finally:
                    workbook.close()
                assert app.unsaved == {0}  # Экспорт не меняет сохранённые назначения программы.
                original = warehouse.read_bytes()
                app.tree.column("name", width=334)
                app.tree.column("price", width=151)
                app.summary_tree.column("sold_amount", width=164)
                app.country_tree.column("stock_amount", width=162)
                root.update()
                saved_name_width = app.tree.column("name", "width")
                assert app.save_button.cget("text") == "Сохранить"
                app.save_button.invoke()
                assert not app.unsaved and app.state_path.is_file() and warehouse.read_bytes() == original
                assert app.stats_text.get() == "Изменения сохранены"
                assert app.rows[1].manual and app.rows[1].group == 100  # То же наименование на другом складе.
                volume_source = _check_volume_cells(app, base)
                assert app.tabs.tab(app.country_tab, "state") == "hidden"
                price_source = _check_price_and_country(app, base)
                _check_markup_scrolling(app, price_source)
                assert not errors, "\n".join(errors)
            finally:
                root.destroy()

            # Новый запуск восстанавливает раскладку и группы, но сам файл не открывает.
            root = tk.Tk()
            root.withdraw()
            try:
                restarted = MainWindow(root, local_catalog_path())
                assert restarted.catalog == saved and not restarted.rows and restarted.source_path is None
                root.deiconify()
                root.update()
                assert restarted.tree.column("name", "width") == saved_name_width
                assert restarted.tree.column("price", "width") == 151
                assert restarted.summary_tree.column("sold_amount", "width") == 164
                assert restarted.country_tree.column("stock_amount", "width") == 162
                restarted.open_path(warehouse)
                assert restarted.rows[0].manual and restarted.rows[0].group == 100 and not restarted.unsaved
                assert warehouse.read_bytes() == original
                next_source = base / "Новая поставка.csv"
                next_source.write_text(
                    "Товар;Продано, шт.;Сумма продаж;Конечный остаток, шт.;Конечный остаток, сумма\n"
                    "АМЕРИКАНКА   1/2 прямая Kalde;1;4;2;8\n"
                    "Американка 3/4 прямая Kalde;1;5;2;10\n",
                    encoding="utf-8",
                )
                restarted.open_path(next_source)
                assert [(r.group, r.manual) for r in restarted.rows] == [(100, True), (53, False)]
                restarted.open_path(volume_source)
                assert restarted.active_warehouse() is None and restarted.group_filter.get() == _ALL_ROWS
                assert restarted.period.sales_months == ("Октябрь 2026", "Ноябрь 2026")
                assert restarted.rows[0].group == 40 and not restarted.rows[0].manual
                assert restarted.rows[0].manual_volume is None and restarted.tree.set("0", "volume") == "0,5"
                restarted.open_path(price_source)
                assert restarted.rows[0].manual_markup is None and restarted.tree.set("0", "sold_amount") == ""
                assert {path for path in profile.rglob("*") if path.is_file()} == {catalog_path, restarted.state_path}
            finally:
                root.destroy()
        marker.write_text("OK\n", encoding="utf-8")
        return 0
    except Exception:
        marker.write_text(traceback.format_exc(), encoding="utf-8")
        return 1


def main() -> int:
    parser = argparse.ArgumentParser(description="Статистика — продажи и остатки")
    parser.add_argument("--version", action="version", version=f"Statistika {VERSION}")
    parser.add_argument("--self-test", type=Path, metavar="RESULT_FILE", help="проверить запуск и сохранить результат")
    args = parser.parse_args()
    if args.self_test is not None:
        return _self_test(args.self_test)
    root = tk.Tk()
    MainWindow(root, local_catalog_path())
    root.mainloop()
    return 0
