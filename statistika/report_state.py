"""Локальное сохранение столбцов и ручных групп по ведомостям, отдельно от Excel."""

from __future__ import annotations

import json
import os
import tempfile
from collections import Counter
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, field
from pathlib import Path

from statistika.catalog import GROUPS
from statistika.report import ReportRow

RowKey = tuple[str, str, str, str, int]
Assignments = dict[RowKey, int | None]
ColumnWidths = dict[str, dict[str, int]]


def _file_key(path: Path) -> str:
    return os.path.normcase(str(path.resolve()))


def _keyed_rows(rows: Iterable[ReportRow]) -> Iterator[tuple[RowKey, ReportRow]]:
    duplicates: Counter[tuple[str, str, str, str]] = Counter()
    for row in rows:
        product = row.product
        identity = (product.name, product.warehouse, product.origin_country.casefold(), product.unit)
        # Одинаковые наименования, даже на одном складе, остаются отдельными товарными строками.
        yield (*identity, duplicates[identity]), row
        duplicates[identity] += 1


@dataclass
class ReportState:
    widths: ColumnWidths = field(default_factory=dict)
    documents: dict[str, dict[str, Assignments]] = field(default_factory=dict)

    def restore_groups(self, path: Path, sheet: str, rows: Iterable[ReportRow]) -> None:
        groups = self.documents.get(_file_key(path), {}).get(sheet, {})
        if groups:
            for key, row in _keyed_rows(rows):
                if key in groups:
                    row.assign(groups[key])

    def with_saved_groups(self, path: Path, sheet: str, rows: Iterable[ReportRow]) -> ReportState:
        key = _file_key(path)
        groups = {row_key: row.group for row_key, row in _keyed_rows(rows) if row.manual}
        return ReportState(self.widths, {**self.documents, key: {**self.documents.get(key, {}), sheet: groups}})


def load_report_state(path: Path) -> ReportState:
    try:
        state = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return ReportState()
    if not isinstance(state, dict) or state.get("version") != 1:
        raise ValueError("Неизвестный формат сохранённых настроек таблицы.")
    widths, documents = state.get("widths"), state.get("documents")
    if not isinstance(widths, dict) or not isinstance(documents, dict):
        raise ValueError("Некорректные настройки таблицы.")
    state = ReportState()
    for table, columns in widths.items():
        if isinstance(columns, dict):
            state.widths[table] = {column: width for column, width in columns.items()
                                   if type(width) is int and 0 < width <= 10000}
    for filename, sheets in documents.items():
        if not isinstance(sheets, dict):
            continue
        for sheet, assignments in sheets.items():
            if not isinstance(assignments, list):
                continue
            groups: Assignments = {}
            for record in assignments:
                if not isinstance(record, list) or len(record) != 6:
                    continue
                name, warehouse, country, unit, index, group = record
                if (all(isinstance(text, str) for text in (name, warehouse, country, unit))
                        and type(index) is int and index >= 0
                        and (group is None or (type(group) is int and group in GROUPS))):
                    groups[name, warehouse, country, unit, index] = group
            state.documents.setdefault(filename, {})[sheet] = groups
    return state


def save_report_state(path: Path, state: ReportState) -> None:
    data = {
        "version": 1, "widths": state.widths,
        "documents": {filename: {sheet: [[*key, group] for key, group in assignments.items()]
                                 for sheet, assignments in sheets.items()}
                      for filename, sheets in state.documents.items()},
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, delete=False) as stream:
            temporary = Path(stream.name)
            json.dump(data, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
