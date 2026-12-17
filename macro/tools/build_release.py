# -*- coding: utf-8 -*-
"""Build the single-file macro workbook (.xlsm) from macro/src and python config.

Requires a local Excel/WPS COM with VBProject access for development builds only.
The resulting workbook is standalone: no Python, exe, or external JSON is needed at runtime.
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
MACRO = TOOLS.parent
REPO = MACRO.parent
SRC = MACRO / "src"
CHANGELOG_SRC = REPO / "CHANGELOG.md"


def run(cmd: list[str], *, cwd: Path | None = None) -> None:
    print("+", " ".join(str(x) for x in cmd))
    r = subprocess.run(cmd, cwd=str(cwd) if cwd else None)
    if r.returncode != 0:
        raise SystemExit(r.returncode)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(MACRO / "dist" / "wire2mbom_macro_v1.0.1.xlsm"))
    ap.add_argument("--keep-temp", action="store_true")
    args = ap.parse_args()
    out = Path(args.out).resolve()
    stage = Path(tempfile.gettempdir()) / f"w2m_release_{os.getpid()}"
    src_stage = stage / "src"
    src_stage.mkdir(parents=True, exist_ok=True)
    try:
        # Always regenerate embedded config from the same JSON used by the Python core.
        run([sys.executable, "-X", "utf8", str(TOOLS / "gen_config_vba.py")])
        base = stage / "console_base.xlsx"
        run([sys.executable, "-X", "utf8", str(TOOLS / "build_console_base.py"), str(base)])
        for p in SRC.iterdir():
            if p.suffix.lower() == ".bas" or p.name == "ThisWorkbook.vba.txt":
                shutil.copy2(p, src_stage / p.name)
        built = stage / "built.xlsm"
        ps = shutil.which("powershell.exe") or shutil.which("powershell")
        if not ps:
            raise SystemExit("powershell.exe not found")
        run([ps, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(TOOLS / "inject_vba.ps1"),
             "-BaseWorkbook", str(base), "-OutXlsm", str(built), "-SourceDir", str(src_stage)])
        run([ps, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(TOOLS / "add_console_shapes.ps1"),
             "-WorkbookPath", str(built)])
        if not built.exists() or built.stat().st_size < 200_000:
            raise SystemExit("build failed: output missing or too small")
        out.parent.mkdir(parents=True, exist_ok=True)
        if out.exists():
            out.unlink()
        shutil.copy2(built, out)
        # 版本日志工作表在运行时从成品同目录的 CHANGELOG.md 读取，随成品一起交付。
        if CHANGELOG_SRC.exists():
            changelog_dst = out.parent / "CHANGELOG.md"
            shutil.copy2(CHANGELOG_SRC, changelog_dst)
            print(f"OK {changelog_dst} ({changelog_dst.stat().st_size} bytes)")
        print(f"OK {out} ({out.stat().st_size} bytes)")
    finally:
        if not args.keep_temp:
            shutil.rmtree(stage, ignore_errors=True)


if __name__ == "__main__":
    main()
