"""P2 archive isolation and immutable version comparison."""

import sqlite3
import os

import pytest
from openpyxl import load_workbook

from catie.repository import archive_run, compare_runs, list_runs
from catie.studio import run_studio
from test_p11 import _files


def test_archive_diff_and_project_isolation(tmp_path):
    config, tb, adjustments = _files(tmp_path)
    database = tmp_path / "runs.sqlite3"
    first = run_studio(tb, adjustments, config, tmp_path / "out")
    first_id = archive_run(database, first)
    with pytest.raises(sqlite3.IntegrityError):
        archive_run(database, first)
    book = load_workbook(tb)
    book.active["F2"] = 51
    book.active["H2"] = 141
    book.save(tb)
    second = run_studio(tb, adjustments, config, tmp_path / "out")
    second_id = archive_run(database, second)
    differences = compare_runs(database, "demo", first_id, second_id)
    cash = next(row for row in differences if row.kind == "fact" and row.key == "BS_CASH")
    assert str(cash.change) == "1"
    assert len(list_runs(database, "demo")) == 2
    other_config = load_workbook(config)
    other_config["Project"]["B2"] = "other"
    other_config.save(config)
    third = run_studio(tb, adjustments, config, tmp_path / "out")
    third_id = archive_run(database, third)
    with pytest.raises(ValueError, match="同一项目"):
        compare_runs(database, "demo", first_id, third_id)
    assert len(list_runs(database, "other")) == 1
    connection = sqlite3.connect(database)
    try:
        assert connection.execute("SELECT typeof(amount_text) FROM amounts LIMIT 1").fetchone()[0] == "text"
    finally:
        connection.close()


def test_gui_constructs_offscreen(monkeypatch):
    pytest.importorskip("PySide6")
    from PySide6.QtWidgets import QApplication
    from catie.gui import main

    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    monkeypatch.setattr(QApplication, "exec", lambda self: 0)
    assert main() == 0
