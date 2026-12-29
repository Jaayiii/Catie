"""Small PySide6 front end for completed Excel workbooks."""

from decimal import Decimal
from pathlib import Path
import sys

from .bindings import confirm_location, suggest_locations
from .get_generator import generate_get
from .light import check, load_rules
from .excel_io import EXCEL_FILTER


def main():
    try:
        from PySide6.QtCore import QThread, Signal, Qt
        from PySide6.QtGui import QColor
        from PySide6.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QComboBox, QDialog,
                                       QDialogButtonBox, QFileDialog, QFormLayout, QListWidget, QListWidgetItem,
                                       QHBoxLayout, QLabel, QLineEdit, QMainWindow,
                                       QMessageBox, QPushButton, QSplitter, QStyle, QTableWidget,
                                       QTableWidgetItem, QTextEdit, QVBoxLayout, QWidget)
    except ImportError as error:
        raise RuntimeError("图形界面需要 PySide6；请安装 audit-catie[gui]") from error

    status_colors = {
        "通过": ("#E8F5EA", "#176136"),
        "异常": ("#FDECEC", "#A92323"),
        "无法检查": ("#FFF1D6", "#805400"),
        "未填写/待确认": ("#EAF2FF", "#1855A3"),
        "待确认/未启用": ("#F3EAFB", "#69408F"),
        "不适用": ("#F1F3F5", "#58616B"),
    }
    status_help = {
        "不适用": "报表金额为空或规则适用条件不成立，本次不执行；零金额仍正常核对。",
        "待确认/未启用": "规则尚未启用；反馈要点说明待绑定位置、待确认口径或待确认的规则关系。",
        "未填写/待确认": "需确认附注金额或明细的填列要求，具体位置见反馈要点及详情。",
        "无法检查": "定位、配置、公式缓存或计算条件不满足，不能作为报表空值处理。",
    }

    class JumpField(QLineEdit):
        def __init__(self, jump):
            super().__init__()
            self.jump = jump
            self.setReadOnly(True)

        def mouseDoubleClickEvent(self, event):
            self.jump()
            super().mouseDoubleClickEvent(event)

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

    class GetWorker(QThread):
        done = Signal(str, str)

        def __init__(self, word, output):
            super().__init__()
            self.word, self.output = word, output

        def run(self):
            try:
                path, count = generate_get(self.word, self.output)
                self.done.emit(f"已生成 {count} 张附注表格：{path}", "")
            except Exception as error:
                self.done.emit("", str(error))

    class Window(QMainWindow):
        def __init__(self):
            super().__init__()
            self.setWindowTitle("CATIE Excel 勾稽检查")
            self.resize(1440, 900)
            self.worker = None
            self.results = []
            self.column_filters = {}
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
            self.scope.addItems(["全部", "附注检查", "纵向加计", "横向加计", "勾稽", "附注之间勾稽检查"])
            form.addRow("检查范围", self.scope)
            self.report_scope = QComboBox()
            self.report_scope.addItems(["请选择", "合并", "母公司"])
            form.addRow("报表口径", self.report_scope)
            self.tolerance = QLineEdit("0.01")
            form.addRow("金额容差（元）", self.tolerance)
            self.use_cache = QCheckBox("使用现有公式缓存（参考核对口径）")
            self.use_cache.setChecked(True)
            form.addRow("公式取值", self.use_cache)
            buttons = QHBoxLayout()
            layout.addLayout(buttons)
            self.start = QPushButton("开始检查")
            self.start.clicked.connect(self._start)
            buttons.addWidget(self.start)
            self.bind = QPushButton("识别并确认待绑定位置")
            self.bind.clicked.connect(self._binding_dialog)
            buttons.addWidget(self.bind)
            self.generate = QPushButton("从 Word 生成 GET")
            self.generate.clicked.connect(self._generate_get)
            buttons.addWidget(self.generate)
            self.export = QPushButton("打开结果文件")
            self.export.clicked.connect(self._open_result)
            self.export.setEnabled(False)
            buttons.addWidget(self.export)
            self.status = QLabel("双击结果行可在 Excel 中定位来源单元格")
            layout.addWidget(self.status)
            legend = QHBoxLayout()
            layout.addLayout(legend)
            self.status_buttons = {}
            for label, (background, foreground) in {"全部": ("#EEF2F7", "#334155"), **status_colors}.items():
                button = QPushButton(f"{label} (0)")
                button.setCheckable(True)
                button.setChecked(label == "全部")
                button.setToolTip((f"按{label}状态筛选" if label != "全部" else "显示全部状态")
                                  + "；可与其他条件组合，数量为全部结果中的数量。" + status_help.get(label, ""))
                button.setStyleSheet(
                    f"QPushButton {{ background: {background}; color: {foreground}; padding: 6px 8px;"
                    " border: 1px solid transparent; border-radius: 4px; }"
                    f"QPushButton:checked {{ border: 2px solid {foreground}; font-weight: bold; }}")
                button.clicked.connect(lambda _checked=False, status=label: self._select_status(status))
                self.status_buttons[label] = button
                legend.addWidget(button)
            filters = QHBoxLayout()
            layout.addLayout(filters)
            filters.addWidget(QLabel("结果筛选"))
            self.status_filter = QComboBox()
            self.status_filter.addItems(["全部状态", *status_colors])
            filters.addWidget(self.status_filter)
            self.category_filter = QComboBox()
            self.category_filter.addItem("全部类型")
            filters.addWidget(self.category_filter)
            self.keyword_filter = QLineEdit()
            self.keyword_filter.setPlaceholderText("搜索规则、对象、位置或原因；多个关键词用空格分隔")
            self.keyword_filter.setClearButtonEnabled(True)
            filters.addWidget(self.keyword_filter, 1)
            self.reset_filters = QPushButton("清除筛选")
            self.reset_filters.clicked.connect(self._reset_filters)
            filters.addWidget(self.reset_filters)
            self.filter_count = QLabel("显示 0 / 0 项")
            filters.addWidget(self.filter_count)
            self.status_filter.currentTextChanged.connect(self._apply_filters)
            self.category_filter.currentTextChanged.connect(self._apply_filters)
            self.keyword_filter.textChanged.connect(self._apply_filters)
            self.table = QTableWidget(0, 11)
            self.table.setStyleSheet(
                "QTableWidget::item:selected { background-color: #D5E5F7; color: #172B45; }")
            self.result_headers = ["规则", "类型", "状态", "核对对象", "逻辑说明", "计算过程",
                                   "左侧", "右侧", "差异", "修改位置", "反馈要点"]
            self.table.setHorizontalHeaderLabels(self.result_headers)
            for col in range(len(self.result_headers)):
                self.table.horizontalHeaderItem(col).setIcon(self.style().standardIcon(QStyle.SP_ArrowDown))
            self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
            self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
            self.table.setSelectionMode(QAbstractItemView.SingleSelection)
            self.table.horizontalHeader().sectionClicked.connect(self._column_filter_dialog)
            self.table.horizontalHeader().setToolTip("点击列标题，按本列取值筛选；● 表示该列已筛选")
            self.table.horizontalHeader().moveSection(10, 3)
            self.table.setColumnWidth(3, 180)
            self.table.setColumnWidth(4, 260)
            self.table.setColumnWidth(5, 270)
            self.table.setColumnWidth(9, 180)
            self.table.setColumnWidth(10, 300)
            self.table.currentCellChanged.connect(lambda row, _col, _previous_row, _previous_col:
                                                  self._show_detail(row))
            self.table.cellDoubleClicked.connect(self._jump)
            self.result_splitter = QSplitter(Qt.Vertical)
            layout.addWidget(self.result_splitter, 1)
            self.result_splitter.addWidget(self.table)
            detail_panel = QWidget()
            detail_layout = QVBoxLayout(detail_panel)
            detail_layout.setContentsMargins(0, 0, 0, 0)
            self.result_splitter.addWidget(detail_panel)
            detail_layout.addWidget(QLabel("规则详情"))
            jump_form = QFormLayout()
            detail_layout.addLayout(jump_form)
            self.target_jump = JumpField(lambda: self._jump_to(self.table.currentRow(), True))
            self.source_jump = JumpField(lambda: self._jump_to(self.table.currentRow(), False))
            jump_form.addRow("修改位置（双击跳转）", self.target_jump)
            jump_form.addRow("来源位置（双击跳转）", self.source_jump)
            self.detail = QTextEdit()
            self.detail.setReadOnly(True)
            self.detail.setMinimumHeight(110)
            self.detail.setPlaceholderText("选择一条检查结果查看完整说明、取数位置和修改建议")
            detail_layout.addWidget(self.detail)
            self.result_splitter.setStretchFactor(0, 3)
            self.result_splitter.setStretchFactor(1, 1)
            self.result_splitter.setSizes([380, 190])

        def _select_status(self, status):
            self.status_filter.setCurrentIndex(0 if status == "全部" else self.status_filter.findText(status))
            self._apply_filters()

        def _reset_filters(self):
            self.column_filters.clear()
            for control in (self.status_filter, self.category_filter, self.keyword_filter):
                control.blockSignals(True)
            self.status_filter.setCurrentIndex(0)
            self.category_filter.setCurrentIndex(0)
            self.keyword_filter.clear()
            for control in (self.status_filter, self.category_filter, self.keyword_filter):
                control.blockSignals(False)
            self._apply_filters()

        def _column_values(self, column):
            return sorted({self.table.item(row, column).text() for row in range(self.table.rowCount())},
                          key=str.casefold)

        def _set_column_filter(self, column, values):
            values = set(values)
            if values == set(self._column_values(column)):
                self.column_filters.pop(column, None)
            else:
                self.column_filters[column] = values
            self._apply_filters()

        def _column_filter_dialog(self, column):
            if not self.results:
                return
            dialog = QDialog(self)
            dialog.setWindowTitle(f"筛选：{self.result_headers[column]}")
            dialog.resize(480, 430)
            layout = QVBoxLayout(dialog)
            search = QLineEdit()
            search.setPlaceholderText("搜索本列取值")
            layout.addWidget(search)
            options = QListWidget()
            options.setObjectName("column_filter_values")
            layout.addWidget(options)
            selected = self.column_filters.get(column)
            for value in self._column_values(column):
                item = QListWidgetItem(value or "（空白）", options)
                item.setData(Qt.UserRole, value)
                item.setToolTip(value or "空白单元格")
                item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
                item.setCheckState(Qt.Checked if selected is None or value in selected else Qt.Unchecked)

            def search_values(text):
                for index in range(options.count()):
                    item = options.item(index)
                    item.setHidden(text.casefold() not in item.text().casefold())

            search.textChanged.connect(search_values)
            choices = QHBoxLayout()
            layout.addLayout(choices)

            def select_visible(checked):
                for index in range(options.count()):
                    item = options.item(index)
                    if not item.isHidden():
                        item.setCheckState(Qt.Checked if checked else Qt.Unchecked)

            for title, checked in (("勾选搜索结果", True), ("取消勾选搜索结果", False)):
                button = QPushButton(title)
                button.clicked.connect(lambda _=False, checked=checked: select_visible(checked))
                choices.addWidget(button)
            only_search = QPushButton("仅勾选搜索结果")

            def select_only_search():
                for index in range(options.count()):
                    item = options.item(index)
                    item.setCheckState(Qt.Unchecked if item.isHidden() else Qt.Checked)

            only_search.clicked.connect(select_only_search)
            choices.addWidget(only_search)
            actions = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            actions.button(QDialogButtonBox.Ok).setText("应用筛选")
            actions.button(QDialogButtonBox.Cancel).setText("取消")
            actions.accepted.connect(dialog.accept)
            actions.rejected.connect(dialog.reject)
            layout.addWidget(actions)
            if dialog.exec() == QDialog.Accepted:
                self._set_column_filter(column, {options.item(i).data(Qt.UserRole)
                                                for i in range(options.count())
                                                if options.item(i).checkState() == Qt.Checked})

        def _apply_filters(self, *_):
            status = self.status_filter.currentText() if self.status_filter.currentIndex() > 0 else None
            category = self.category_filter.currentText() if self.category_filter.currentIndex() > 0 else None
            words = self.keyword_filter.text().casefold().split()
            visible = []
            for row, result in enumerate(self.results):
                cells = [self.table.item(row, col).text() for col in range(self.table.columnCount())]
                text = "\n".join([*cells, result.suggestion, result.source_location, result.reason,
                                   *(origin.label() for origin in result.sources),
                                   result.left_meaning, result.right_meaning]).casefold()
                matches = ((status is None or result.status == status)
                           and (category is None or result.category == category)
                           and all(word in text for word in words)
                           and all(cells[col] in values for col, values in self.column_filters.items()))
                self.table.setRowHidden(row, not matches)
                if matches:
                    visible.append(row)
            for label, button in self.status_buttons.items():
                count = len(self.results) if label == "全部" else sum(r.status == label for r in self.results)
                button.setText(f"{label} ({count})")
                button.setChecked(label == (status or "全部"))
            for col, title in enumerate(self.result_headers):
                self.table.horizontalHeaderItem(col).setText(title + (" ●" if col in self.column_filters else ""))
            message = f"显示 {len(visible)} / {len(self.results)} 项"
            if self.results and not visible:
                message += "；无匹配结果"
            self.filter_count.setText(message)
            current = self.table.currentRow()
            if visible:
                row = current if current in visible else visible[0]
                self.table.setCurrentCell(row, 0)
                self._show_detail(row)
            else:
                self.table.clearSelection()
                self.table.setCurrentCell(-1, -1)
                self._show_detail(-1)

        def _path(self, form, title, directory):
            box = QWidget()
            row = QHBoxLayout(box)
            row.setContentsMargins(0, 0, 0, 0)
            edit = QLineEdit()
            row.addWidget(edit)
            browse = QPushButton("选择")
            browse.clicked.connect(lambda: edit.setText(
                QFileDialog.getExistingDirectory(self, title) if directory else
                QFileDialog.getOpenFileName(self, title, "", EXCEL_FILTER)[0]))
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
                           tolerance=tolerance, recalculate=not self.use_cache.isChecked())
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

        def _generate_get(self):
            word = QFileDialog.getOpenFileName(self, "选择 Word 附注模板", "", "Word (*.docx)")[0]
            if not word:
                return
            output = QFileDialog.getSaveFileName(self, "新 GET 工作簿", "", EXCEL_FILTER)[0]
            if not output:
                return
            self.generate.setEnabled(False)
            self.status.setText("正在按 Word 原始网格生成 GET……")
            self.get_worker = GetWorker(word, output)

            def finished(message, error):
                self.generate.setEnabled(True)
                if error:
                    self.status.setText(error)
                    QMessageBox.warning(self, "GET 生成失败", error)
                else:
                    self.status.setText(message)
                    self.get_path.setText(output)

            self.get_worker.done.connect(finished)
            self.get_worker.start()

        def _finished(self, path, results, error):
            self.start.setEnabled(True)
            if error:
                self.status.setText(error)
                QMessageBox.warning(self, "CATIE 检查失败", error)
                return
            self.results = results
            self.output = path
            self.export.setEnabled(True)
            self.table.blockSignals(True)
            self.table.setRowCount(len(results))
            for row, item in enumerate(results):
                values = (item.rule_id, item.category, item.status, item.object_name,
                          item.logic, item.expression, item.left, item.right, item.difference,
                          item.edit_location,
                          item.feedback or item.reason)
                for col, value in enumerate(values):
                    cell = QTableWidgetItem("" if value is None else str(value))
                    if col == 10:
                        cell.setToolTip("\n".join(filter(None, [item.reason,
                                            *(source.label() for source in item.sources)])))
                    background, foreground = status_colors.get(item.status, ("#FFFFFF", "#263238"))
                    cell.setBackground(QColor(background))
                    cell.setForeground(QColor("#243041"))
                    if col == 2:
                        cell.setForeground(QColor(foreground))
                        font = cell.font()
                        font.setBold(True)
                        cell.setFont(font)
                    self.table.setItem(row, col, cell)
            self.table.blockSignals(False)
            self.category_filter.blockSignals(True)
            self.category_filter.clear()
            self.category_filter.addItems(["全部类型", *dict.fromkeys(item.category for item in results)])
            self.category_filter.blockSignals(False)
            self._reset_filters()
            mismatched = sum("取数配置不匹配" in item.reason for item in results)
            hint = f"；{mismatched} 项取数配置不匹配，请核对规则模板、报表口径及定位" if mismatched else ""
            self.status.setText(f"完成：{len(results)} 项检查{hint}；结果已导出至 {path}")

        def _show_detail(self, row):
            if row < 0 or row >= len(self.results) or self.table.isRowHidden(row):
                self.detail.clear()
                self.target_jump.clear()
                self.source_jump.clear()
                return
            item = self.results[row]
            self.target_jump.setText(item.edit_location)
            self.source_jump.setText(item.source_location)
            background, foreground = status_colors.get(item.status, ("#FFFFFF", "#263238"))
            self.detail.setStyleSheet(
                f"QTextEdit {{ background-color: {background}; border: 1px solid {foreground}; color: #263238; }}")
            fields = (("规则编号", item.rule_id), ("检查类型", item.category),
                      ("反馈要点", item.feedback or item.reason),
                      ("核对对象", item.object_name), ("规则说明", item.logic),
                      ("左侧含义", item.left_meaning), ("右侧含义", item.right_meaning),
                      ("计算过程", item.expression), ("修改位置", item.edit_location),
                      ("来源位置", item.source_location), ("修改建议", item.suggestion),
                      ("当前金额", item.current_amount), ("应有金额", item.expected_amount),
                      ("差异金额", item.difference), ("检查状态", item.status),
                      ("原因", item.reason))
            self.detail.setPlainText("\n".join(f"{name}：{'' if value is None else value}"
                                               for name, value in fields))

        def _open_result(self):
            if self.output:
                import os
                os.startfile(self.output)

        def _jump(self, row, column):
            self._jump_to(row, column != 10)

        def _jump_to(self, row, target):
            if row < 0 or row >= len(self.results) or self.table.isRowHidden(row) or not self.results[row].sources:
                return
            item = self.results[row]
            wanted = item.edit_location if target else item.source_location
            matching = [origin for origin in item.sources
                        if f"{origin.sheet}!{origin.address}" in wanted]
            if target:
                source = matching[0] if matching else item.sources[-1]
            else:
                target_sources = [origin for origin in item.sources
                                  if f"{origin.sheet}!{origin.address}" in item.edit_location]
                alternatives = [origin for origin in item.sources if origin not in target_sources]
                source = next((origin for origin in matching if origin in alternatives),
                              alternatives[0] if alternatives else item.sources[0])
            try:
                import pythoncom
                from win32com.client import DispatchEx
                if self.excel is None:
                    pythoncom.CoInitialize()
                    self.excel = DispatchEx("Excel.Application")
                    self.excel.Visible = True
                    self.excel.AutomationSecurity = 3
                key = str(source.path.resolve())
                if key not in self.books:
                    self.books[key] = self.excel.Workbooks.Open(key, UpdateLinks=0, ReadOnly=True, Editable=True)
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
