"""Small PySide6 front end for completed Excel workbooks."""

from decimal import Decimal
from pathlib import Path
import sys

from .bindings import confirm_location, suggest_locations
from .light import check, load_rules


def main():
    try:
        from PySide6.QtCore import QThread, Signal
        from PySide6.QtWidgets import (QApplication, QComboBox, QDialog, QFileDialog, QFormLayout,
                                       QHBoxLayout, QLabel, QLineEdit, QMainWindow,
                                       QMessageBox, QPushButton, QTableWidget,
                                       QTableWidgetItem, QVBoxLayout, QWidget)
    except ImportError as error:
        raise RuntimeError("图形界面需要 PySide6；请安装 audit-catie[gui]") from error

    class Worker(QThread):
        done = Signal(object, object, str)

        def __init__(self, options):
            super().__init__()
            self.options = options

        def run(self):
            try:
                path, results = check(**self.options)
                self.done.emit(path, results, "")
            except Exception as error:
                self.done.emit(None, None, str(error))

    class Window(QMainWindow):
        def __init__(self):
            super().__init__()
            self.setWindowTitle("CATIE Excel 勾稽检查")
            self.resize(1100, 650)
            self.worker = None
            self.results = []
            self.output = None
            self.excel = None
            self.books = {}
            panel = QWidget()
            self.setCentralWidget(panel)
            layout = QVBoxLayout(panel)
            form = QFormLayout()
            layout.addLayout(form)
            self.get_path = self._path(form, "已完成附注 GET 表", False)
            self.report_path = self._path(form, "已完成财务报表", False)
            self.rules_path = self._path(form, "CATIE 检查规则", False)
            self.out_path = self._path(form, "结果目录", True)
            self.scope = QComboBox()
            self.scope.addItems(["全部", "附注检查", "纵向加计", "横向加计", "勾稽"])
            form.addRow("检查范围", self.scope)
            self.report_scope = QComboBox()
            self.report_scope.addItems(["请选择", "合并", "母公司"])
            form.addRow("报表口径", self.report_scope)
            self.tolerance = QLineEdit("0.01")
            form.addRow("金额容差（元）", self.tolerance)
            buttons = QHBoxLayout()
            layout.addLayout(buttons)
            self.start = QPushButton("开始检查")
            self.start.clicked.connect(self._start)
            buttons.addWidget(self.start)
            self.bind = QPushButton("识别并确认待绑定位置")
            self.bind.clicked.connect(self._binding_dialog)
            buttons.addWidget(self.bind)
            self.export = QPushButton("打开结果文件")
            self.export.clicked.connect(self._open_result)
            self.export.setEnabled(False)
            buttons.addWidget(self.export)
            self.status = QLabel("双击结果行可在 Excel 中定位来源单元格")
            layout.addWidget(self.status)
            self.table = QTableWidget(0, 8)
            self.table.setHorizontalHeaderLabels(["规则", "类型", "状态", "计算过程", "左侧", "右侧", "差异", "原因/来源"])
            self.table.cellDoubleClicked.connect(self._jump)
            layout.addWidget(self.table)

        def _path(self, form, title, directory):
            box = QWidget()
            row = QHBoxLayout(box)
            row.setContentsMargins(0, 0, 0, 0)
            edit = QLineEdit()
            row.addWidget(edit)
            browse = QPushButton("选择")
            browse.clicked.connect(lambda: edit.setText(
                QFileDialog.getExistingDirectory(self, title) if directory else
                QFileDialog.getOpenFileName(self, title, "", "Excel (*.xlsx)")[0]))
            row.addWidget(browse)
            form.addRow(title, box)
            return edit

        def _start(self):
            if self.report_scope.currentText() == "请选择":
                QMessageBox.warning(self, "CATIE", "请先选择合并或母公司报表口径")
                return
            try:
                tolerance = Decimal(self.tolerance.text().strip())
                if tolerance < 0:
                    raise ValueError()
            except Exception:
                QMessageBox.warning(self, "CATIE", "金额容差须为非负数")
                return
            options = dict(get_path=Path(self.get_path.text()), report_path=Path(self.report_path.text()),
                           rules_path=Path(self.rules_path.text()), out=Path(self.out_path.text()),
                           scope=self.scope.currentText(), report_scope=self.report_scope.currentText(),
                           tolerance=tolerance)
            self.start.setEnabled(False)
            self.export.setEnabled(False)
            self.status.setText("正在检查……")
            self.worker = Worker(options)
            self.worker.done.connect(self._finished)
            self.worker.start()

        def _binding_dialog(self):
            if self.report_scope.currentText() == "请选择":
                QMessageBox.warning(self, "CATIE", "请先选择合并或母公司报表口径")
                return
            try:
                _, locations, _, _ = load_rules(Path(self.rules_path.text()))
            except Exception as error:
                QMessageBox.warning(self, "规则文件错误", str(error))
                return
            dialog = QDialog(self)
            dialog.setWindowTitle("待绑定位置：人工确认")
            dialog.resize(820, 500)
            layout = QVBoxLayout(dialog)
            form = QFormLayout()
            layout.addLayout(form)
            code = QComboBox()
            code.addItems([item for item, row in locations.items()
                           if str(row.get("定位状态") or "").strip() != "已确认"])
            form.addRow("数据编码", code)
            candidate_table = QTableWidget(0, 4)
            candidate_table.setHorizontalHeaderLabels(["工作表", "单元格", "当前内容", "匹配依据"])
            layout.addWidget(candidate_table)
            location_sheet = QLineEdit()
            location_cell = QLineEdit()
            form.addRow("确认工作表", location_sheet)
            form.addRow("确认单元格", location_cell)
            message = QLabel("识别结果仅是候选；需人工确认报表口径与金额含义")
            layout.addWidget(message)
            buttons = QHBoxLayout()
            layout.addLayout(buttons)
            search = QPushButton("识别候选")
            buttons.addWidget(search)
            confirm = QPushButton("确认并写入规则文件")
            buttons.addWidget(confirm)

            def find_candidates():
                try:
                    suggestions = suggest_locations(Path(self.rules_path.text()), code.currentText(),
                                                     get_path=self.get_path.text() or None,
                                                     report_path=self.report_path.text() or None)
                except Exception as error:
                    QMessageBox.warning(dialog, "识别失败", str(error))
                    return
                candidate_table.setRowCount(len(suggestions.candidates))
                for index, candidate in enumerate(suggestions.candidates):
                    for column, value in enumerate((candidate.sheet, candidate.address,
                                                    candidate.value, candidate.match)):
                        candidate_table.setItem(index, column, QTableWidgetItem(value))
                suffix = "；候选超过显示上限，请缩小搜索范围" if suggestions.truncated else ""
                message.setText(f"找到 {len(suggestions.candidates)} 个候选{suffix}；重复匹配不会自动确认")

            def choose_candidate(row, _column):
                location_sheet.setText(candidate_table.item(row, 0).text())
                location_cell.setText(candidate_table.item(row, 1).text())

            def save_binding():
                try:
                    backup = confirm_location(Path(self.rules_path.text()), code.currentText(),
                                              report_scope=self.report_scope.currentText(),
                                              sheet=location_sheet.text(), address=location_cell.text(),
                                              get_path=self.get_path.text() or None,
                                              report_path=self.report_path.text() or None)
                except Exception as error:
                    QMessageBox.warning(dialog, "确认失败", str(error))
                    return
                QMessageBox.information(dialog, "已保存定位", f"位置已保存到规则文件。确认前备份：{backup}\n检查规则仍保持原启用状态。")
                dialog.accept()

            search.clicked.connect(find_candidates)
            candidate_table.cellClicked.connect(choose_candidate)
            confirm.clicked.connect(save_binding)
            dialog.exec()

        def _finished(self, path, results, error):
            self.start.setEnabled(True)
            if error:
                self.status.setText(error)
                QMessageBox.warning(self, "CATIE 检查失败", error)
                return
            self.results = results
            self.output = path
            self.export.setEnabled(True)
            self.table.setRowCount(len(results))
            for row, item in enumerate(results):
                values = (item.rule_id, item.category, item.status, item.expression,
                          item.left, item.right, item.difference,
                          item.reason + (" | " if item.reason and item.sources else "") +
                          "; ".join(source.label() for source in item.sources))
                for col, value in enumerate(values):
                    self.table.setItem(row, col, QTableWidgetItem("" if value is None else str(value)))
            self.status.setText(f"完成：{len(results)} 项检查；结果已导出至 {path}")

        def _open_result(self):
            if self.output:
                import os
                os.startfile(self.output)

        def _jump(self, row, _column):
            if row >= len(self.results) or not self.results[row].sources:
                return
            source = self.results[row].sources[-1]
            try:
                import pythoncom
                from win32com.client import DispatchEx
                if self.excel is None:
                    pythoncom.CoInitialize()
                    self.excel = DispatchEx("Excel.Application")
                    self.excel.Visible = True
                key = str(source.path.resolve())
                if key not in self.books:
                    self.books[key] = self.excel.Workbooks.Open(key, UpdateLinks=0, ReadOnly=True)
                self.books[key].Activate()
                self.books[key].Worksheets(source.sheet).Activate()
                self.excel.Goto(self.books[key].Worksheets(source.sheet).Range(source.address), True)
            except Exception as error:
                QMessageBox.information(self, "定位失败", f"{source.path}\n{source.sheet}!{source.address}\n{error}")

        def closeEvent(self, event):
            if self.excel is not None:
                try:
                    for book in self.books.values():
                        book.Close(SaveChanges=False)
                    self.excel.Quit()
                    import pythoncom
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
            super().closeEvent(event)

    app = QApplication.instance() or QApplication(sys.argv)
    window = Window()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
