from pathlib import Path
from dataclasses import replace

import pytest

from catie.light import Result, Source


@pytest.fixture
def filtered_window(tmp_path, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    widgets = pytest.importorskip("PySide6.QtWidgets")
    from catie import gui

    shown = []
    monkeypatch.setattr(widgets.QApplication, "exec", lambda self: 0)
    monkeypatch.setattr(widgets.QMainWindow, "show", lambda self: shown.append(self))
    gui.main()
    window = shown[0]
    results = [
        Result("C001", "纵向加计", "通过", object_name="货币资金", edit_location="现金!B8"),
        Result("C002", "纵向加计", "异常", object_name="存货", reason="合计差异", edit_location="存货!B9"),
        Result("T003", "勾稽", "异常", object_name="现金对照", reason="余额不同",
               sources=(Source("GET", tmp_path / "cash.xlsx", "现金", "C8"),),
               edit_location="现金!C8", source_location="现金!C8", suggestion="核对 TB 口径"),
        Result("T004", "勾稽", "无法检查", object_name="应收账款", reason="公式缓存缺失"),
    ]
    window._finished(tmp_path / "checks.xlsx", results, "")
    yield window
    window.close()


def visible_ids(window):
    return [window.table.item(row, 0).text() for row in range(window.table.rowCount())
            if not window.table.isRowHidden(row)]


def test_clickable_legend_and_combined_result_filters(filtered_window):
    window = filtered_window
    window.status_buttons["异常"].click()
    assert visible_ids(window) == ["C002", "T003"]
    assert window.status_filter.currentText() == "异常"
    assert window.status_buttons["异常"].text() == "异常 (2)"
    window.status_buttons["异常"].click()
    assert window.status_buttons["异常"].isChecked()
    window.category_filter.setCurrentText("勾稽")
    window.keyword_filter.setText("现金 tb")
    assert visible_ids(window) == ["T003"]
    assert "规则编号：T003" in window.detail.toPlainText()
    assert window.target_jump.text() == "现金!C8"
    assert window.filter_count.text() == "显示 1 / 4 项"
    assert len(window.results) == 4 and window.output.name == "checks.xlsx"
    window.keyword_filter.setText("不存在的内容")
    assert visible_ids(window) == []
    assert window.detail.toPlainText() == ""
    assert window.target_jump.text() == window.source_jump.text() == ""
    assert "无匹配结果" in window.filter_count.text()
    window.reset_filters.click()
    assert visible_ids(window) == ["C001", "C002", "T003", "T004"]
    assert window.status_buttons["全部"].isChecked()


def test_column_popup_and_multiple_column_filters(filtered_window, monkeypatch):
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QDialog, QListWidget

    window = filtered_window

    def choose_failures(dialog):
        options = dialog.findChild(QListWidget, "column_filter_values")
        for index in range(options.count()):
            item = options.item(index)
            item.setCheckState(Qt.Checked if item.data(Qt.UserRole) == "异常" else Qt.Unchecked)
        return QDialog.Accepted

    monkeypatch.setattr(QDialog, "exec", choose_failures)
    window.table.horizontalHeader().sectionClicked.emit(2)
    assert visible_ids(window) == ["C002", "T003"]
    assert "●" in window.table.horizontalHeaderItem(2).text()
    window._set_column_filter(1, {"勾稽"})
    assert visible_ids(window) == ["T003"]
    window._set_column_filter(9, {""})
    assert visible_ids(window) == []
    window._set_column_filter(9, window._column_values(9))
    assert visible_ids(window) == ["T003"]
    window._set_column_filter(0, set())
    assert visible_ids(window) == []
    window.reset_filters.click()
    assert len(visible_ids(window)) == 4
    assert all("●" not in window.table.horizontalHeaderItem(i).text() for i in range(11))


def test_concise_feedback_is_visible_and_full_reason_remains_searchable(filtered_window):
    window = filtered_window
    result = replace(window.results[2], status="待确认/未启用", feedback="待绑定：附注合计",
                     reason="待绑定取数位置；规则未启用；需要核实实际金额列")
    window._finished(window.output, [result], "")
    assert window.table.horizontalHeader().visualIndex(10) == 3
    assert window.table.item(0, 10).text() == "待绑定：附注合计"
    assert "实际金额列" in window.table.item(0, 10).toolTip()
    assert "反馈要点：待绑定：附注合计" in window.detail.toPlainText()
    assert "实际金额列" in window.detail.toPlainText()
    window.keyword_filter.setText("cash.xlsx")
    assert visible_ids(window) == ["T003"]


def test_filtered_source_jump_keeps_original_row_and_new_run_resets_filters(filtered_window, monkeypatch):
    import sys
    from types import SimpleNamespace

    window = filtered_window
    opened = []

    class Sheet:
        def Activate(self):
            pass

        def Range(self, address):
            return address

    class Book:
        def Activate(self):
            pass

        def Worksheets(self, name):
            opened.append(name)
            return Sheet()

        def Close(self, **kwargs):
            pass

    book = Book()
    window.excel = SimpleNamespace(
        Workbooks=SimpleNamespace(Open=lambda path, **kwargs: opened.append(path) or book),
        Goto=lambda address, scroll: opened.append(address), Quit=lambda: None,
    )
    monkeypatch.setitem(sys.modules, "pythoncom", SimpleNamespace(CoUninitialize=lambda: None))
    monkeypatch.setitem(sys.modules, "win32com.client", SimpleNamespace(DispatchEx=lambda _: window.excel))
    window.status_buttons["异常"].click()
    window.category_filter.setCurrentText("勾稽")
    assert window.table.currentRow() == 2
    window._jump_to(window.table.currentRow(), True)
    assert opened[0].endswith("cash.xlsx") and opened[-1] == "C8"
    before = list(opened)
    window._jump_to(0, True)
    assert opened == before
    window._finished(window.output, [Result("NEW", "横向加计", "通过")], "")
    assert visible_ids(window) == ["NEW"]
    assert window.category_filter.currentText() == "全部类型"
    assert window.status_buttons["异常"].text() == "异常 (0)"
    assert "规则编号：NEW" in window.detail.toPlainText()
    window._finished(window.output, [], "")
    assert window.filter_count.text() == "显示 0 / 0 项"
    assert not window.detail.toPlainText()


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
