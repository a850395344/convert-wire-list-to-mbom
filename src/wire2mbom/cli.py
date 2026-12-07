# -*- coding: utf-8 -*-
"""命令行入口（无界面核心流程，可单独跑、可被 pytest/批处理调用）。

用法：
    python run_cli.py convert --src "xxx回路表.xls" --out "xxx_MBOM.xlsx"
    python run_cli.py convert --src ... --out ... --template f57a_wirelist
    python run_cli.py templates
    python run_cli.py check-update
"""
from __future__ import annotations

import argparse
import sys
import time

from .config import loader
from .core.pipeline import Pipeline
from .storage.db import Database
from .storage.logging_setup import setup_logging


def _print_result(result) -> None:
    print("=" * 72)
    print("源文件：%s" % result.src_path)
    print("模板  ：%s" % result.template_id)
    if result.meta.get("_sheet_name"):
        print("Sheet ：%s（表头第 %s 行）" % (
            result.meta.get("_sheet_name"), result.meta.get("_header_row", "-")))
    print("输出行：%d    错误：%d    警告：%d    耗时：%d ms" % (
        len(result.rows), len(result.errors), len(result.warnings), result.elapsed_ms))
    if result.output_path:
        print("导出  ：%s" % result.output_path)
    stats = result.stats or {}
    if stats.get("组数"):
        print("组数  ：%s" % stats["组数"])
    if result.issues:
        print("-" * 72)
        for i in result.issues[:30]:
            row = "行%-5s" % i.src_row if i.src_row else "      "
            print("  [%s] %s %-8s %s" % (i.level.upper(), row, i.field or "-", i.message))
        if len(result.issues) > 30:
            print("  …… 其余 %d 条见导出文件的校验页/日志" % (len(result.issues) - 30))
    print("=" * 72)


def cmd_convert(args) -> int:
    setup_logging()
    db = Database()
    template = loader.load_template(args.template)
    points = None
    if getattr(args, "points", None):
        from .core.points import PointsError, load_points
        try:
            points = load_points(args.points)
        except PointsError as e:
            print("点位表读取失败：%s" % e)
            return 2
    pipeline = Pipeline(template=template, kanban_lookup=db.kanban_lookup, points=points)
    result = pipeline.run(
        args.src,
        args.out if not args.no_export else None,
        sheet=getattr(args, "sheet", None),
    )
    db.save_run(result)
    _print_result(result)
    if not result.ok:
        return 2
    return 0


def cmd_templates(_args) -> int:
    for t in loader.list_templates():
        print("%-20s %s" % (t["id"], t["name"]))
    return 0


def cmd_changelog(_args) -> int:
    text = loader.read_changelog_text()
    print(text)
    return 0


def cmd_check_update(_args) -> int:
    from .updater.gitee import check_latest
    cfg = loader.load_updater()
    print("当前版本：%s" % loader.current_version())
    info = check_latest(cfg)
    if not info:
        print("检查失败（网络/仓库配置问题），详见日志")
        return 1
    if info.get("no_release"):
        print("仓库还没有发布任何 Release（最新版本 = 当前版本）")
        return 0
    print("最新版本：%s" % info.get("version"))
    print("下载地址：%s" % info.get("asset_url") or "-")
    print("更新说明：%s" % (info.get("body") or "").strip()[:300])
    return 0


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="wire2mbom", description="线表转 MBOM（核心 CLI）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("convert", help="转换并导出 MBOM")
    p.add_argument("--src", required=True, help="线表 Excel（.xls/.xlsx）")
    p.add_argument("--points", help="点位表（压接线/搭铁线点位，可选；模板可用 run_gui 里下载）")
    p.add_argument("--out", required=False, help="输出 MBOM 路径（默认同目录 *_MBOM.xlsx）")
    p.add_argument("--template", default=None, help="模板 id（默认第一个）")
    p.add_argument("--sheet", default=None, help="指定 Sheet 名称或序号（从 0 开始，默认自动选表）")
    p.add_argument("--no-export", action="store_true", help="只转换不导出（测试用）")
    p.set_defaults(func=cmd_convert)

    p2 = sub.add_parser("templates", help="列出可用线表模板")
    p2.set_defaults(func=cmd_templates)

    p3 = sub.add_parser("check-update", help="检查 Gitee 最新 Release")
    p3.set_defaults(func=cmd_check_update)

    p4 = sub.add_parser("changelog", help="打印版本日志（CHANGELOG.md）")
    p4.set_defaults(func=cmd_changelog)

    args = ap.parse_args(argv)
    if args.cmd == "convert" and not args.out:
        from pathlib import Path
        src = Path(args.src)
        args.out = str(src.with_name(src.stem + "_MBOM.xlsx"))
    return int(args.func(args))


if __name__ == "__main__":
    sys.exit(main())
