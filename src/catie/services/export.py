"""Export reviewable check workbooks."""

from pathlib import Path

from openpyxl import Workbook

from catie.models import CheckResult, DocumentSnapshot


def export_results(path: Path, snapshot: DocumentSnapshot, results: list[CheckResult],
                   run_id: str, config_hash: str) -> None:
    """Write Summary, Results, Coverage, Trace and RunInfo sheets."""
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"
    summary.append(["状态", "数量"])
    for status in ("PASS", "FAIL", "SKIP", "REVIEW", "ERROR", "N_A"):
        summary.append([status, sum(result.status == status for result in results)])
    financial_categories = {"CASTING", "CROSS_CASTING", "TIE_IN", "CROSS_PERIOD", "TEXT"}
    checked = sum(result.status in {"PASS", "FAIL"} for result in results if result.category in financial_categories)
    applicable = sum(result.category in financial_categories and result.status != "N_A" for result in results)
    summary.append(["检查覆盖率", checked / applicable if applicable else 0])
    summary.append(["已识别表格", len({r.table_index for r in results if r.table_index and r.category in {"CASTING", "CROSS_CASTING"}})])
    summary.append(["全部表格", len(snapshot.tables)])
    sheet = workbook.create_sheet("Results")
    sheet.append(["检查编号", "类型", "状态", "表格", "表序号", "行", "列", "左侧金额", "右侧金额", "差异", "容差", "原因", "来源坐标", "严重性", "单位", "期间"])
    for r in results:
        sheet.append([r.rule_id, r.category, r.status, r.table_id, r.table_index, r.row, r.col,
                      str(r.left) if r.left is not None else None,
                      str(r.right) if r.right is not None else None,
                      str(r.difference) if r.difference is not None else None,
                      str(r.tolerance) if r.tolerance is not None else None, r.reason, ";".join(r.coordinates),
                      r.severity, r.unit, r.period])
    coverage = workbook.create_sheet("Coverage")
    coverage.append(["表序号", "标题", "状态", "原因"])
    for table in snapshot.tables:
        related = [r for r in results if r.table_index == table.index and r.category != "SOURCE_MAP"]
        status = "CHECKED" if any(r.status in {"PASS", "FAIL"} for r in related) and all(r.status not in {"SKIP", "REVIEW", "ERROR"} for r in related) else "PARTIAL" if any(r.category != "COVERAGE" for r in related) else "REVIEW"
        coverage.append([table.index, table.heading, status, "; ".join(r.reason for r in related if r.reason)])
    trace = workbook.create_sheet("Trace")
    trace.append(["表序号", "行", "列", "XML坐标", "文本", "金额", "合并格"])
    for table in snapshot.tables:
        for row in table.rows:
            for cell in row:
                if cell is not None:
                    trace.append([table.index, cell.row, cell.col, cell.xml_id, cell.text,
                                  str(cell.amount) if cell.amount is not None else None, cell.merged])
    info = workbook.create_sheet("RunInfo")
    for key, value in (("run_id", run_id), ("document", str(snapshot.path)), ("document_sha256", snapshot.sha256),
                       ("config_sha256", config_hash), ("unsupported", ";".join(snapshot.unsupported))):
        info.append([key, value])
    workbook.save(path)
