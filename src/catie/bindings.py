"""Propose and explicitly confirm Excel locations in the five-sheet rules file."""

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import os
import re
import shutil
from uuid import uuid4

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

from .light import _text, load_rules
from .excel_io import XML_FORMATS, open_excel, readable_excel, validate_excel, save_rule_changes


@dataclass(frozen=True)
class Candidate:
    sheet: str
    address: str
    value: str
    match: str


@dataclass(frozen=True)
class Suggestions:
    code: str
    kind: str
    candidates: tuple[Candidate, ...]
    truncated: bool = False


def _normalize(value):
    return re.sub(r"\s+", "", _text(value)).replace("：", ":")


def _matches(value, pattern):
    actual = _normalize(value)
    return bool(actual and any(actual == _normalize(part) for part in pattern.split("|") if _normalize(part)))


def _candidate_match(value, pattern, *, row=False, allow_approx=False):
    if _matches(value, pattern):
        return "精确"
    if not allow_approx:
        return ""
    actual = _normalize(value)
    target = _normalize(pattern)
    if row and target == "列报合计" and actual in {"合计", "总计"}:
        return "近似"
    aliases = {
        "期末余额": {"期末", "年末余额"},
        "期初余额": {"期初", "年初余额", "上年年末余额"},
        "本期发生额": {"本期金额", "本期"},
        "上期发生额": {"上期金额", "上期"},
    }
    return "近似" if not row and actual in aliases.get(target, set()) else ""


def _source_path(kind, get_path, report_path):
    source = get_path if kind == "GET" else report_path
    if source is None:
        raise ValueError(f"请先选择 {kind} 工作簿")
    path = Path(source).resolve()
    return validate_excel(path)


def suggest_locations(rules_path, code, *, get_path=None, report_path=None, limit=100):
    """Return candidates only; no location is confirmed or saved here."""
    _, locations, _, _ = load_rules(Path(rules_path))
    if code not in locations:
        raise ValueError(f"数据编码不存在: {code}")
    row = locations[code]
    kind = _text(row.get("文件类型")).upper()
    if kind not in {"GET", "REPORT"}:
        raise ValueError(f"{code}: 文件类型无效")
    path = _source_path(kind, get_path, report_path)
    sheet_hint = _text(row.get("工作表"))
    title = _text(row.get("表格标题"))
    row_key = _text(row.get("行关键词"))
    col_key = _text(row.get("列关键词"))
    fixed = _text(row.get("单元格"))
    area = _text(row.get("搜索范围"))
    with open_excel(path, read_only=True, data_only=False) as book:
        names = [name for name in book.sheetnames if not name.startswith("_") and book[name].sheet_state == "visible"]
        names.sort(key=lambda name: (name != sheet_hint, not bool(title and title in name), name))
        found = []
        seen = set()
        for name in names:
            ws = book[name]
            if fixed and name == sheet_hint:
                try:
                    value = ws[fixed].value
                    found.append(Candidate(name, fixed, _text(value), "已配置固定地址，待人工核对"))
                except ValueError:
                    pass
                continue
            if not row_key or not col_key:
                continue
            if area and name == sheet_hint:
                try:
                    left, top, right, bottom = range_boundaries(area)
                except ValueError:
                    continue
                if None in (left, top, right, bottom):
                    continue
            else:
                left, top, right, bottom = 1, 1, min(ws.max_column or 30, 30), min(ws.max_row or 500, 500)
            right, bottom = min(right, left + 49), min(bottom, top + 999)
            if top > bottom or left > right:
                continue
            rows = list(ws.iter_rows(min_row=top, max_row=bottom, min_col=left, max_col=right, values_only=True))
            title_seen = any(_matches(value, title) for values in rows[:10] for value in values) if title else False
            strong_sheet = name == sheet_hint or title_seen or bool(title and title in name)
            for offset, values in enumerate(rows):
                row_number = top + offset
                row_match = next((quality for value in values[:3]
                                  if (quality := _candidate_match(value, row_key, row=True,
                                                                  allow_approx=strong_sheet))), "")
                if not row_match:
                    continue
                for col_offset in range(len(values)):
                    header_hits = [(index, quality) for index in range(offset)
                                   if (quality := _candidate_match(rows[index][col_offset], col_key,
                                                                   allow_approx=strong_sheet))]
                    if not header_hits:
                        continue
                    address = ws.cell(row_number, left + col_offset).coordinate
                    if (name, address) in seen:
                        continue
                    seen.add((name, address))
                    match = "工作表名称吻合" if name == sheet_hint else "表格标题吻合" if title_seen or title and title in name else "行列关键词吻合"
                    if row_match == "近似" or any(quality == "近似" for _, quality in header_hits):
                        match += "；关键词近似，请核对列报口径"
                    found.append(Candidate(name, address, _text(values[col_offset]), match))
                    if len(found) > limit:
                        return Suggestions(code, kind, tuple(found[:limit]), True)
        return Suggestions(code, kind, tuple(found))


def confirm_location(rules_path, code, *, report_scope, sheet, address,
                     get_path=None, report_path=None):
    """Save one user-approved location, preserving all disabled rule flags."""
    if report_scope not in {"合并", "母公司"}:
        raise ValueError("请明确选择合并或母公司报表口径")
    rules_path = Path(rules_path).resolve()
    validate_excel(rules_path)
    _, locations, _, _ = load_rules(rules_path)
    if code not in locations:
        raise ValueError(f"数据编码不存在: {code}")
    kind = _text(locations[code].get("文件类型")).upper()
    if kind not in {"GET", "REPORT"}:
        raise ValueError(f"{code}: 文件类型无效")
    path = _source_path(kind, get_path, report_path)
    sheet = _text(sheet)
    address = _text(address).replace("$", "").upper()
    try:
        left, top, right, bottom = range_boundaries(address)
    except ValueError as error:
        raise ValueError("单元格地址无效") from error
    if None in (left, top, right, bottom) or left != right or top != bottom:
        raise ValueError("请确认单个单元格")
    with open_excel(path, read_only=True, data_only=False) as source:
        if sheet not in source or source[sheet].sheet_state != "visible":
            raise ValueError(f"源工作表不存在或不可见: {sheet}")
        source[sheet][address]  # A confirmed blank amount remains a recorded coverage issue.
    with readable_excel(rules_path) as readable:
        book = load_workbook(readable, keep_vba=rules_path.suffix.lower() in {".xlsm", ".xltm"})
    backup = None
    temp = None
    try:
        ws = book["02_数据定位"]
        headers = {_text(cell.value): cell.column for cell in ws[1] if _text(cell.value)}
        required = ("数据编码", "工作表", "单元格", "定位状态")
        if any(name not in headers for name in required):
            raise ValueError("02_数据定位 缺少必要列")
        row_number = locations[code]["__row__"]
        if _text(ws.cell(row_number, headers["数据编码"]).value) != code:
            raise ValueError("规则文件已变化，请重新加载后确认")
        changes = []
        for name in ("报表范围", "确认来源文件", "确认时间"):
            if name not in headers:
                column = ws.max_column + 1
                ws.cell(1, column, name)
                changes.append((ws.title, 1, column, name))
                headers[name] = column
        for name, value in (("工作表", sheet), ("单元格", address), ("定位状态", "已确认"),
                            ("报表范围", report_scope), ("确认来源文件", path.name),
                            ("确认时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))):
            ws.cell(row_number, headers[name], value)
            changes.append((ws.title, row_number, headers[name], value))
        suffix = uuid4().hex[:8]
        backup = rules_path.with_name(f"{rules_path.stem}_确认前备份_{suffix}{rules_path.suffix}")
        temp = rules_path.with_name(f".{rules_path.stem}_{suffix}.tmp{rules_path.suffix}")
        shutil.copy2(rules_path, backup)
        if rules_path.suffix.lower() in XML_FORMATS:
            book.save(temp)
        else:
            save_rule_changes(rules_path, temp, changes)
        os.replace(temp, rules_path)
        return backup
    finally:
        book.close()
        if temp is not None and temp.exists():
            temp.unlink()
