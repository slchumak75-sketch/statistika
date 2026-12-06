import json
from dataclasses import replace
from pathlib import Path
from unittest.mock import patch

import pytest

from statistika.catalog import builtin_catalog
from statistika.report import ReportRow, refresh_groups
from statistika.report_state import ReportState, load_report_state, save_report_state
from statistika.statement import Product


def test_reference_overrides_auto_groups_across_warehouses_and_files(tmp_path):
    path = tmp_path / "profile" / "report-state.json"
    beer = Product("Пиво 0,5л", None, None, None, None, warehouse="Мир", origin_country="Беларусь", unit="шт.")
    paint = replace(beer, name="Краска БТ-177 Бронза")
    different_beer = replace(beer, name="Пиво 1л")
    assert load_report_state(path) == ReportState()
    state = ReportState(widths={"products": {"name": 314, "country": 222}})
    state = state.with_corrections([ReportRow(beer, 35, manual=True), ReportRow(paint, manual=True)])
    state = state.with_corrections([ReportRow(beer, 43, manual=True), ReportRow(different_beer, 40)])
    save_report_state(path, state)
    stored = load_report_state(path)
    assert stored == state
    rows = [ReportRow(p) for p in (different_beer, paint, replace(beer, name="  ПИВО   0,5Л  ", warehouse="Кореличи"), beer)]
    stored.restore_groups(rows)
    refresh_groups(rows, builtin_catalog())
    assert [(row.group, row.manual) for row in rows] == [(40, False), (None, True), (43, True), (43, True)]


def test_conflicting_edits_for_the_same_name_cannot_silently_change_the_reference():
    product = Product("Вода", None, None, None, None)
    state = ReportState(reference={"вода": 45})
    with pytest.raises(ValueError, match="назначены разные группы"):
        state.with_corrections([ReportRow(product, 53, manual=True), ReportRow(product, 57, manual=True)])
    assert state.reference == {"вода": 45}


def test_reads_previous_widths_and_only_unambiguous_legacy_groups(tmp_path):
    path = tmp_path / "report-state.json"
    path.write_text(json.dumps({
        "version": 1,
        "widths": {"products": {"name": 355}},
        "documents": {"старый.xlsx": {"Лист1": [
            ["Пиво  1л", "Мир", "", "шт.", 0, None], ["Клей", "Мир", "", "шт.", 0, 53],
            ["Клей", "Кореличи", "", "шт.", 0, 57], ["Вода", "Мир", "", "шт.", 0, 45],
        ]}},
    }), encoding="utf-8")
    state = load_report_state(path)
    assert state.widths == {"products": {"name": 355}}
    assert state.reference == {"пиво 1л": None, "вода": 45}


def test_state_write_failure_leaves_the_previous_settings_and_no_temporary_file(tmp_path):
    path = tmp_path / "report-state.json"
    save_report_state(path, ReportState(widths={"products": {"name": 254}}))
    old = path.read_bytes()
    with patch.object(Path, "replace", side_effect=PermissionError("write blocked")), pytest.raises(PermissionError):
        save_report_state(path, ReportState(widths={"products": {"name": 300}}))
    assert path.read_bytes() == old and list(tmp_path.iterdir()) == [path]


def test_unknown_settings_version_is_reported(tmp_path):
    path = tmp_path / "report-state.json"
    path.write_text('{"version": 3}', encoding="utf-8")
    with pytest.raises(ValueError, match="формат"):
        load_report_state(path)
