"""Generate synthetic Excel workbooks; never writes customer workbooks."""

from pathlib import Path

from openpyxl import Workbook


def generate(directory: Path):
    directory.mkdir(parents=True, exist_ok=True)
    paths = [directory / name for name in ("示例_GET.xlsx", "示例_财务报表.xlsx", "CATIE检查规则_示例.xlsx")]
    if any(path.exists() for path in paths):
        raise FileExistsError("样例文件已存在；请另选空目录")
    get = Workbook()
    ws = get.active
    ws.title = "货币资金附注"
    for row in (("项目", "期末", "期初"), ("库存现金", 100, 80), ("银行存款", 900, 720),
                ("其中：受限资金", 50, 40), ("合计", 1000, 800)):
        ws.append(row)
    get.save(paths[0])
    report = Workbook()
    ws = report.active
    ws.title = "资产负债表"
    for row in (("项目", "期末", "期初"), ("货币资金", 1000, 800)):
        ws.append(row)
    report.save(paths[1])
    rules = Workbook()
    ws = rules.active
    ws.title = "01_基础参数"
    ws.append(("参数", "参数值", "说明"))
    for row in (("GET表金额单位", "元", ""), ("财务报表金额单位", "元", ""),
                ("金额检查容差", "0.01", ""), ("比例检查容差", "0.0001", ""),
                ("是否重新计算Excel", "否", "示例无公式")):
        ws.append(row)
    ws = rules.create_sheet("02_数据定位")
    ws.append(("数据编码", "文件类型", "工作表", "单元格", "数据名称", "表格标题", "行关键词", "列关键词", "定位状态", "口径备注", "搜索范围"))
    for row in (("N_END", "GET", "货币资金附注", "", "期末", "", "合计", "期末", "已确认", "", "A1:C5"),
                ("N_OPEN", "GET", "货币资金附注", "", "期初", "", "合计", "期初", "已确认", "", "A1:C5"),
                ("R_END", "REPORT", "资产负债表", "B2", "期末", "", "", "", "已确认", "", ""),
                ("R_OPEN", "REPORT", "资产负债表", "C2", "期初", "", "", "", "已确认", "", "")):
        ws.append(row)
    ws = rules.create_sheet("03_纵横向检查")
    ws.append(("规则编号", "工作表", "检查类型", "目标单元格", "计算表达式", "目标数据编码", "启用", "适用条件", "依据URL"))
    ws.append(("CAST_END", "货币资金附注", "纵向", "", "SUM(B2:B3)", "N_END", "是", "", ""))
    ws.append(("CAST_OPEN", "货币资金附注", "纵向", "", "SUM(C2:C3)", "N_OPEN", "是", "", ""))
    ws = rules.create_sheet("04_勾稽检查")
    ws.append(("规则编号", "检查事项", "左侧表达式", "右侧表达式", "容差", "启用", "适用条件", "依据URL"))
    ws.append(("TIE_END", "资产负债表期末与附注", "R_END", "N_END", "0.01", "是", "", ""))
    ws.append(("TIE_OPEN", "资产负债表期初与附注", "R_OPEN", "N_OPEN", "0.01", "是", "", ""))
    ws = rules.create_sheet("05_自动识别")
    ws.append(("识别类型", "关键词", "处理方法", "启用"))
    ws.append(("未配置附注", "合计", "安全明细加计", "是"))
    rules.save(paths[2])
    return paths


if __name__ == "__main__":
    generate(Path(__file__).parent / "light_sample")
