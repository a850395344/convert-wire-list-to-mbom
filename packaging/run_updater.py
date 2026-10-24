# -*- coding: utf-8 -*-
"""Updater.exe 入口（打包用）：python packaging/run_updater.py --target ... --pid ... --zip ..."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from wire2mbom.updater.main import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
