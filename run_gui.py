# -*- coding: utf-8 -*-
"""开发期启动器：python run_gui.py"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))

try:
    from wire2mbom.ui.app import main  # noqa: E402
except ImportError as e:
    print("启动失败：%s" % e)
    print("请先安装依赖：pip install -r requirements.txt（界面需要 PySide6）")
    sys.exit(1)

if __name__ == "__main__":
    sys.exit(main())
