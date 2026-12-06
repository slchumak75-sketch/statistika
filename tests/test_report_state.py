from dataclasses import replace
from pathlib import Path

import pytest

from statistika.catalog import builtin_catalog
from statistika.report import ReportRow, refresh_groups
from statistika.report_state import ReportState, load_report_state, save_report_state
from statistika.statement import Product


def test_saved_groups_restore_per_file_and_sheet_without_merging_duplicate_rows(tmp_path):
    settings_path = tmp_path / "profile" / "report-state.json"
    source_path = tmp_path / "Ведомость.xlsx"
    original = b"original workbook"
    source_path.write_bytes(original)
    beer = Product("Пиво 0,5л", None, None, None, None, warehouse="Мир", origin_country="Беларусь", unit="шт.")
    paint = replace(beer, name="Краска БТ-177 Бронза")
    elsewhere = replace(beer, warehouse="Кореличи")
    rows = [ReportRow(p) for p in (beer, paint, beer, elsewhere)]
    rows[1].assign(100)
    rows[2].assign(None)
    assert load_report_state(settings_path) == ReportState()
    state = ReportState(widths={"products": {"name": 314, "country": 222}, "groups": {"group": 360}})
    state = state.with_saved_groups(source_path, "Лист_1", rows)
    state = state.with_saved_groups(source_path, "Лист_2", [ReportRow(beer, 35, manual=True)])
    save_report_state(settings_path, state)
    stored = load_report_state(settings_path)
    assert stored == state and source_path.read_bytes() == original

    # Перестановка разных товаров и смена периода не меняют принадлежность сохранённых правок.
    reopened = [ReportRow(p) for p in (paint, beer, replace(beer, sold_quantity=3), elsewhere)]
    stored.restore_groups(source_path, "Лист_1", reopened)
    refresh_groups(reopened, builtin_catalog())
    assert [(row.group, row.manual) for row in reopened] == [(100, True), (40, False), (None, True), (40, False)]
    for name, sheet, expected in (
        (source_path, "Лист_2", 35), (source_path, "Лист_3", None), (tmp_path / "другая.xlsx", "Лист_1", None),
    ):
        row = ReportRow(beer)
        stored.restore_groups(name, sheet, [row])
        assert row.group == expected and row.manual == (expected is not None)


def test_state_write_failure_leaves_the_previous_settings_and_no_temporary_file(tmp_path, monkeypatch):
    path = tmp_path / "report-state.json"
    save_report_state(path, ReportState(widths={"products": {"name": 254}}))
    old = path.read_bytes()

    def replace_failure(*_args):
        raise PermissionError("write blocked")

    monkeypatch.setattr(Path, "replace", replace_failure)
    with pytest.raises(PermissionError):
        save_report_state(path, ReportState(widths={"products": {"name": 300}}))
    assert path.read_bytes() == old and list(tmp_path.iterdir()) == [path]


def test_unknown_settings_version_is_reported(tmp_path):
    path = tmp_path / "report-state.json"
    path.write_text('{"version": 2}', encoding="utf-8")
    with pytest.raises(ValueError, match="формат"):
        load_report_state(path)
