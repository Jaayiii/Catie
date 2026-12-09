from pathlib import Path
from dataclasses import replace

import pytest

from catie.light import Result, Source


def test_result_table_and_detail_panel(tmp_path, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    widgets = pytest.importorskip("PySide6.QtWidgets")
    from catie import gui

    shown = []
    monkeypatch.setattr(widgets.QApplication, "exec", lambda self: 0)
    monkeypatch.setattr(widgets.QMainWindow, "show", lambda self: shown.append(self))
    assert gui.main() == 0
    window = shown[0]
    result = Result("C001", "纵向加计", "异常", "B2+B3 → 90; G001_B8 → 100",
                    left=90, right=100, difference=-10,
                    sources=(Source("GET", Path("get.xlsx"), "明细情况", "B8"),),
                    object_name="货币资金附注期末合计", logic="合计应等于明细之和",
                    left_meaning="明细求和", right_meaning="披露合计",
                    edit_location="明细情况!B8", source_location="GET:明细情况!B8",
                    suggestion="复核附注合计", current_amount=100, expected_amount=90)
    passed = replace(result, rule_id="C002", status="通过", suggestion="无需修改")
    window._finished(tmp_path / "checks.xlsx", [result, passed], "")
    assert window.table.columnCount() == 11
    assert window.table.item(0, 3).text() == "货币资金附注期末合计"
    assert window.table.item(0, 2).background().color().name() != window.table.item(1, 2).background().color().name()
    assert window.table.item(0, 2).font().bold()
    assert window.table.item(0, 3).foreground().color().name() == "#243041"
    assert "color: #172B45" in window.table.styleSheet()
    assert "修改建议：复核附注合计" in window.detail.toPlainText()
    assert "当前金额：100" in window.detail.toPlainText()
    window.table.setCurrentCell(1, 0)
    assert "修改建议：无需修改" in window.detail.toPlainText()
    window.close()
