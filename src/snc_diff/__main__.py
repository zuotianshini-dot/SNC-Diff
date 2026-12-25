"""SNC Diff 启动入口。"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="SNC Diff — 办公文档对比工具")
    parser.add_argument("file_a", nargs="?", help="原文件 / 基准文件")
    parser.add_argument("file_b", nargs="?", help="对比文件 / 目标文件")
    parser.add_argument("--cli", action="store_true", help="命令行模式，不启动图形界面")
    parser.add_argument("--html", help="导出 HTML 报告路径")
    parser.add_argument("--xlsx", help="导出 Excel 报告路径")
    parser.add_argument(
        "--engine",
        default="auto",
        choices=["auto", "wps", "microsoft", "builtin"],
        help="解析引擎",
    )
    args = parser.parse_args(argv)

    if args.cli or (args.file_a and args.file_b and (args.html or args.xlsx)):
        if not args.file_a or not args.file_b:
            parser.error("命令行模式需要提供两个文件路径")
        return _run_cli(args)

    from snc_diff.gui.app import run_app

    return run_app(
        sys.argv if argv is None else argv,
        file_a=args.file_a,
        file_b=args.file_b,
    )


def _run_cli(args: argparse.Namespace) -> int:
    from snc_diff.compare_service import CompareService

    service = CompareService(engine=args.engine)
    result = service.compare(args.file_a, args.file_b)
    summary = result.summary
    print(f"相似度: {summary.similarity:.1f}%")
    print(f"相同: {summary.identical}  修改: {summary.modified}  新增: {summary.added}  删除: {summary.deleted}")
    if args.html:
        path = service.export_html(result, args.html)
        print(f"已导出 HTML: {path}")
    if args.xlsx:
        path = service.export_excel(result, args.xlsx)
        print(f"已导出 Excel: {path}")
    if not args.html and not args.xlsx:
        for item in result.items:
            if item.status == "identical":
                continue
            print(f"[{item.status_zh}] {item.location}")
            if item.left_text:
                print(f"  A: {item.left_text}")
            if item.right_text:
                print(f"  B: {item.right_text}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
