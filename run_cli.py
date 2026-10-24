# -*- coding: utf-8 -*-
"""开发期启动器：python run_cli.py ..."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))

from wire2mbom.cli import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
