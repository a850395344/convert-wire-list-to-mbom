# -*- coding: utf-8 -*-
"""用正式 43 列 MBOM 模板导出搭铁连通 Demo。

搭铁识别只认用户上传的点位表；这里用样例点位表模拟用户上传。
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from wire2mbom.core.pipeline import Pipeline  # noqa: E402
from wire2mbom.core.points import PointsError, load_points  # noqa: E402

SRC = Path(r"C:\Users\85039\Music\8320205FJ1_地板线束总成_回路表.xls")
POINTS = ROOT / "docs" / "demo" / "搭铁Demo_点位表.xlsx"
OUT = ROOT / "docs" / "demo" / "搭铁Demo_MBOM_标准模板.xlsx"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src", nargs="?", default=str(SRC))
    ap.add_argument("--points", default=str(POINTS))
    ap.add_argument("--out", default=str(OUT))
    args = ap.parse_args()
    if not Path(args.points).exists():
        raise SystemExit("缺少样例点位表：%s" % args.points)
    try:
        points = load_points(args.points)
    except PointsError as e:
        raise SystemExit("点位表读取失败：%s" % e)
    result = Pipeline(points=points).run(Path(args.src), Path(args.out))
    print("saved:", result.output_path)
    print("rows:", len(result.rows), "groups:", result.stats.get("总组数"),
          "aggregation:", len(result.aggregation))
    print("errors:", len(result.errors), "warnings:", len(result.warnings))
    for row in result.rows:
        if row.get("_ground_group"):
            print("ground example:", row.get("_ground_group"), row.get("材料名称"),
                  row.get("图纸号"), row.get("焊点代号"), row.get("备注"))
            break


if __name__ == "__main__":
    main()
