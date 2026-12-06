"""Локальный эталон принадлежности товаров к группам и ширины столбцов."""

from __future__ import annotations

import json
import tempfile
import unicodedata
from collections.abc import Iterable
from dataclasses import dataclass, field
from pathlib import Path

from statistika.catalog import GROUPS
from statistika.report import ReportRow

Assignments = dict[str, int | None]
ColumnWidths = dict[str, dict[str, int]]


def _product_key(name: str) -> str:
    # Полное наименование, не фраза поиска: «Пиво 0,5 л» и «Пиво 1 л» различаются.
    return " ".join(unicodedata.normalize("NFC", name).casefold().split())


def _valid_group(group: object) -> bool:
    return group is None or (type(group) is int and group in GROUPS)


def _collect_corrections(entries: Iterable[tuple[str, int | None]]) -> Assignments:
    groups: Assignments = {}
    for name, group in entries:
        key = _product_key(name)
        if key in groups and groups[key] != group:
            raise ValueError(f"Товару «{name}» назначены разные группы. Выберите для него одну группу и повторите сохранение.")
        groups[key] = group
    return groups


@dataclass
class ReportState:
    widths: ColumnWidths = field(default_factory=dict)
    reference: Assignments = field(default_factory=dict)

    def restore_groups(self, rows: Iterable[ReportRow]) -> None:
        if self.reference:
            for row in rows:
                key = _product_key(row.product.name)
                if key in self.reference:
                    row.assign(self.reference[key])

    def with_corrections(self, rows: Iterable[ReportRow]) -> ReportState:
        corrected = _collect_corrections((row.product.name, row.group) for row in rows if row.manual)
        return ReportState(self.widths, {**self.reference, **corrected})


def _read_legacy_groups(documents: dict) -> Assignments:
    # Версия 1 сохраняла группы по пути и листу. Переносим однозначные правки в общий эталон.
    groups: dict[str, set[int | None]] = {}
    for sheets in documents.values():
        if not isinstance(sheets, dict):
            continue
        for assignments in sheets.values():
            if not isinstance(assignments, list):
                continue
            for record in assignments:
                if isinstance(record, list) and len(record) == 6 and isinstance(record[0], str) and _valid_group(record[-1]):
                    groups.setdefault(_product_key(record[0]), set()).add(record[-1])
    return {key: next(iter(candidates)) for key, candidates in groups.items() if key and len(candidates) == 1}


def load_report_state(path: Path) -> ReportState:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return ReportState()
    if not isinstance(data, dict) or data.get("version") not in (1, 2):
        raise ValueError("Неизвестный формат сохранённых настроек таблицы.")
    widths = data.get("widths")
    entries = data.get("documents" if data["version"] == 1 else "reference")
    if not isinstance(widths, dict) or not isinstance(entries, dict):
        raise ValueError("Некорректные настройки таблицы.")
    state = ReportState()
    for table, columns in widths.items():
        if isinstance(columns, dict):
            state.widths[table] = {column: width for column, width in columns.items()
                                   if type(width) is int and 0 < width <= 10000}
    state.reference = (_read_legacy_groups(entries) if data["version"] == 1 else
                       {key: group for key, group in entries.items() if key and _valid_group(group)})
    return state


def save_report_state(path: Path, state: ReportState) -> None:
    data = {"version": 2, "widths": state.widths, "reference": state.reference}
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
