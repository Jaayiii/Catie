"""Command line entry point for the Excel checking tool."""

import argparse
from decimal import Decimal, InvalidOperation
from pathlib import Path
import sys

from .light import FAIL, SKIP, UNFILLED, check
from .get_generator import generate_get


def main(argv=None):
    parser = argparse.ArgumentParser(prog="catie")
    command = parser.add_subparsers(dest="command", required=True)
    run = command.add_parser("check", help="检查已完成的 GET 表和财务报表")
    for option in ("get", "report", "rules", "out"):
        run.add_argument(f"--{option}", required=True, type=Path)
    run.add_argument("--scope", choices=("全部", "附注检查", "纵向加计", "横向加计", "勾稽", "附注之间勾稽检查"), default="全部")
    run.add_argument("--report-scope", choices=("合并", "母公司"), help="本次输入文件的报表口径")
    run.add_argument("--tolerance", help="金额容差（元）；默认使用规则文件参数")
    run.add_argument("--no-recalculate", action="store_true", help="禁用临时副本 Excel COM 重算")
    generate = command.add_parser("generate-get", help="从 Word 附注表格生成新的 GET 工作簿")
    generate.add_argument("--word", type=Path, required=True)
    generate.add_argument("--out", type=Path, required=True, help="新的 Excel 文件路径（xlsx/xlsm/xlsb/xls/xltx/xltm/xlt）")
    args = parser.parse_args(argv)
    try:
        if args.command == "generate-get":
            output, count = generate_get(args.word, args.out)
            print(f"{output}\n已导出 {count} 张附注表格")
            return 0
        tolerance = Decimal(args.tolerance) if args.tolerance is not None else None
        output, results = check(args.get, args.report, args.rules, args.out, scope=args.scope,
                                report_scope=args.report_scope,
                                tolerance=tolerance, recalculate=False if args.no_recalculate else None)
        print(output)
        return 1 if any(item.status in {FAIL, SKIP, UNFILLED} for item in results) else 0
    except (ValueError, OSError, KeyError, RuntimeError, InvalidOperation) as error:
        print(f"CATIE 错误: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
