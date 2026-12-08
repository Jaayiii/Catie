"""PySide6 front end for Studio runs and scoped version review."""

from pathlib import Path
import sys

from .repository import archive_run, compare_runs, list_runs
from .studio import run_studio
from .workflows import run_checker, run_linker


def main() -> int:
    try:
        from PySide6.QtCore import QThread, Signal
        from PySide6.QtWidgets import (QApplication, QCheckBox, QFileDialog, QFormLayout,
                                       QHBoxLayout, QLabel, QLineEdit, QMainWindow,
                                       QMessageBox, QPushButton, QTableWidget,
                                       QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget)
    except ImportError as error:
        raise RuntimeError("图形界面需要 PySide6；请安装 audit-catie[gui]") from error

    class Worker(QThread):
        finished_run = Signal(str, str, int)

        def __init__(self, mode, request):
            super().__init__()
            self.mode = mode
            self.request = request

        def run(self):
            try:
                if self.mode == "checker":
                    path, code = run_checker(**self.request)
                elif self.mode == "linker":
                    path, code = run_linker(**self.request), 0
                else:
                    path, code = run_studio(**self.request), 0
                self.finished_run.emit(str(path), "", code)
            except Exception as error:
                self.finished_run.emit("", str(error), 2)

    class Window(QMainWindow):
        def __init__(self):
            super().__init__()
            self.setWindowTitle("CATIE 审计底稿草稿")
            self.resize(900, 600)
            self.worker = None
            tabs = QTabWidget()
            self.setCentralWidget(tabs)
            tabs.addTab(self._checker_tab(), "CATIE Checker")
            tabs.addTab(self._linker_tab(), "CATIE Linker")
            tabs.addTab(self._run_tab(), "生成底稿")
            tabs.addTab(self._history_tab(), "版本复核")

        def _checker_tab(self):
            tab = QWidget()
            layout = QVBoxLayout(tab)
            form = QFormLayout()
            layout.addLayout(form)
            self.check_word = self._field(form, "已完成 Word 报告")
            self.check_report = self._field(form, "财务报表 Excel", optional=True)
            self.check_notes = self._field(form, "附注 Excel", optional=True)
            self.check_get = self._field(form, "GET 工作簿", optional=True)
            self.check_config = self._field(form, "检查配置")
            self.check_out = self._field(form, "输出目录", directory=True)
            self.check_button = QPushButton("运行独立检查")
            self.check_button.clicked.connect(self._start_checker)
            layout.addWidget(self.check_button)
            self.check_status = QLabel("可只提供 Word；Excel 来源为可选核对项")
            layout.addWidget(self.check_status)
            layout.addStretch()
            return tab

        def _linker_tab(self):
            tab = QWidget()
            layout = QVBoxLayout(tab)
            form = QFormLayout()
            layout.addLayout(form)
            self.link_excel = self._field(form, "现有审计底稿 Excel")
            self.link_word = self._field(form, "Word 报告模板")
            self.link_config = self._field(form, "映射配置")
            self.link_statement = self._field(form, "四表 Excel 模板", optional=True)
            self.link_out = self._field(form, "输出目录", directory=True)
            self.link_button = QPushButton("生成 Word 草稿")
            self.link_button.clicked.connect(self._start_linker)
            layout.addWidget(self.link_button)
            self.link_status = QLabel("需要本机 Word、Excel 和 pywin32")
            layout.addWidget(self.link_status)
            layout.addStretch()
            return tab

        def _field(self, form, label, *, directory=False, optional=False):
            box = QWidget()
            layout = QHBoxLayout(box)
            layout.setContentsMargins(0, 0, 0, 0)
            edit = QLineEdit()
            button = QPushButton("浏览")
            button.clicked.connect(lambda: self._browse(edit, directory))
            layout.addWidget(edit)
            layout.addWidget(button)
            form.addRow(label + ("（可选）" if optional else ""), box)
            return edit

        def _browse(self, edit, directory):
            selected = QFileDialog.getExistingDirectory(self, "选择目录") if directory else QFileDialog.getOpenFileName(self, "选择文件", "", "Excel/SQLite (*.xlsx *.sqlite3);;所有文件 (*)")[0]
            if selected:
                edit.setText(selected)

        def _run_tab(self):
            tab = QWidget()
            layout = QVBoxLayout(tab)
            form = QFormLayout()
            layout.addLayout(form)
            self.tb = self._field(form, "TB 工作簿")
            self.adjustments = self._field(form, "调整工作簿")
            self.config = self._field(form, "配置工作簿")
            self.auxiliary = self._field(form, "辅助台账", optional=True)
            self.template = self._field(form, "四表模板", optional=True)
            self.out = self._field(form, "输出目录", directory=True)
            self.database = self._field(form, "SQLite 数据库", optional=True)
            self.p12 = QCheckBox("生成 P1-2 四表与附注")
            layout.addWidget(self.p12)
            self.run_button = QPushButton("生成草稿")
            self.run_button.clicked.connect(self._start)
            layout.addWidget(self.run_button)
            self.run_status = QLabel("输出均为待人工复核草稿")
            layout.addWidget(self.run_status)
            layout.addStretch()
            return tab

        def _start(self):
            required = (self.tb, self.adjustments, self.config, self.out)
            if any(not field.text().strip() for field in required):
                QMessageBox.warning(self, "缺少输入", "请填写 TB、调整、配置和输出目录。")
                return
            request = dict(tb_path=Path(self.tb.text()), adjustments_path=Path(self.adjustments.text()),
                           config_path=Path(self.config.text()), out=Path(self.out.text()),
                           p12=self.p12.isChecked(), auxiliary_path=Path(self.auxiliary.text()) if self.auxiliary.text() else None,
                           statement_template=Path(self.template.text()) if self.template.text() else None)
            database = Path(self.database.text()) if self.database.text() else None
            self._launch("studio", request, self.run_button, self.run_status, database)

        def _start_checker(self):
            if any(not field.text().strip() for field in (self.check_word, self.check_config, self.check_out)):
                QMessageBox.warning(self, "缺少输入", "请填写 Word、检查配置和输出目录。")
                return
            request = dict(word=Path(self.check_word.text()), config_path=Path(self.check_config.text()),
                           out=Path(self.check_out.text()),
                           report_excel=Path(self.check_report.text()) if self.check_report.text() else None,
                           notes_excel=Path(self.check_notes.text()) if self.check_notes.text() else None,
                           get_path=Path(self.check_get.text()) if self.check_get.text() else None)
            self._launch("checker", request, self.check_button, self.check_status)

        def _start_linker(self):
            if any(not field.text().strip() for field in (self.link_excel, self.link_word, self.link_config, self.link_out)):
                QMessageBox.warning(self, "缺少输入", "请填写 Excel 底稿、Word 模板、映射配置和输出目录。")
                return
            request = dict(excel=Path(self.link_excel.text()), word=Path(self.link_word.text()),
                           config=Path(self.link_config.text()), out=Path(self.link_out.text()),
                           statement_template=Path(self.link_statement.text()) if self.link_statement.text() else None)
            self._launch("linker", request, self.link_button, self.link_status)

        def _launch(self, mode, request, button, status, database=None):
            if self.worker is not None and self.worker.isRunning():
                QMessageBox.information(self, "正在处理", "请等待当前任务完成。")
                return
            button.setEnabled(False)
            status.setText("正在处理…")
            self.worker = Worker(mode, request)
            self.worker.finished_run.connect(lambda path, error, code: self._done(path, error, code, database, button, status))
            self.worker.start()

        def _done(self, path, error, code, database, button, status):
            button.setEnabled(True)
            if error:
                status.setText("失败：" + error)
                return
            if database:
                try:
                    archive_run(database, Path(path))
                except Exception as archive_error:
                    status.setText(f"草稿已生成：{path}；归档失败：{archive_error}")
                    return
            if button is not self.run_button:
                status.setText(("检查完成，存在异常或待复核：" if code == 1 else "草稿已生成：") + path)
                return
            from openpyxl import load_workbook
            book = load_workbook(path, read_only=True, data_only=True)
            try:
                pending = sum(1 for row in list(book["P12Coverage"].values)[1:]
                              if row[2] not in {"READY", "N_A"}) if "P12Coverage" in book else 0
            finally:
                book.close()
            status.setText(f"草稿已生成：{path}；待复核 {pending} 项")

        def closeEvent(self, event):
            if self.worker is not None and self.worker.isRunning():
                event.ignore()
                QMessageBox.information(self, "正在处理", "请等待当前底稿生成完成。")
            else:
                event.accept()

        def _history_tab(self):
            tab = QWidget()
            layout = QVBoxLayout(tab)
            form = QFormLayout()
            layout.addLayout(form)
            self.history_db = self._field(form, "SQLite 数据库")
            self.project = QLineEdit()
            form.addRow("项目 ID", self.project)
            row = QHBoxLayout()
            refresh = QPushButton("列出运行")
            refresh.clicked.connect(self._refresh)
            compare = QPushButton("比较选中的两次运行")
            compare.clicked.connect(self._compare)
            row.addWidget(refresh)
            row.addWidget(compare)
            layout.addLayout(row)
            self.runs = QTableWidget(0, 5)
            self.runs.setHorizontalHeaderLabels(["run_id", "主体", "范围", "期间", "创建时间 UTC"])
            layout.addWidget(self.runs)
            self.differences = QTableWidget(0, 5)
            self.differences.setHorizontalHeaderLabels(["类型", "项目", "原金额", "新金额", "差额"])
            layout.addWidget(self.differences)
            return tab

        def _refresh(self):
            try:
                rows = list_runs(Path(self.history_db.text()), self.project.text().strip())
                self._fill(self.runs, rows)
            except Exception as error:
                QMessageBox.warning(self, "读取失败", str(error))

        def _compare(self):
            selected = sorted({index.row() for index in self.runs.selectedIndexes()})
            if len(selected) != 2:
                QMessageBox.warning(self, "选择运行", "请选择同一项目的两行运行记录。")
                return
            try:
                before = self.runs.item(selected[0], 0).text()
                after = self.runs.item(selected[1], 0).text()
                rows = compare_runs(Path(self.history_db.text()), self.project.text().strip(), before, after)
                self._fill(self.differences, [(row.kind, row.key, row.before, row.after, row.change) for row in rows])
            except Exception as error:
                QMessageBox.warning(self, "比较失败", str(error))

        @staticmethod
        def _fill(table, rows):
            table.setRowCount(len(rows))
            for row_no, values in enumerate(rows):
                for col_no, value in enumerate(values):
                    table.setItem(row_no, col_no, QTableWidgetItem("缺失" if value is None else str(value)))
            table.resizeColumnsToContents()

    app = QApplication(sys.argv)
    window = Window()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
