# -*- coding: utf-8 -*-
"""界面冒烟 + 截图（离屏渲染，用于视觉验收；不是产品功能）。

运行：python out\gui_smoke.py
产物：docs/screens/*.png
"""
import os
import sys
import time
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from PySide6.QtCore import QEventLoop, QTimer  # noqa: E402
from PySide6.QtGui import QFontDatabase  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from wire2mbom.config import loader  # noqa: E402
from wire2mbom.ui import animations  # noqa: E402
from wire2mbom.ui.changelog_dialog import ChangelogDialog  # noqa: E402
from wire2mbom.ui.main_window import MainWindow  # noqa: E402
from wire2mbom.ui.settings_dialog import SettingsDialog  # noqa: E402
from wire2mbom.ui.theme import TOKENS, apply_theme  # noqa: E402
from wire2mbom.ui.widgets import Toast  # noqa: E402

SRC = Path(r"C:\Users\85039\Music\8320205FJ1_地板线束总成_回路表.xls")
SHOTS = ROOT / "docs" / "screens"
SHOTS.mkdir(parents=True, exist_ok=True)


def load_windows_fonts() -> None:
    """离屏渲染时 Qt 找不到系统字体：手动注册 Windows 字体，保证中文可读。"""
    fonts = [
        r"C:\Windows\Fonts\msyh.ttc",      # 微软雅黑
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\segoeui.ttf",
        r"C:\Windows\Fonts\consola.ttf",   # 等宽（日志）
    ]
    for f in fonts:
        if Path(f).exists():
            QFontDatabase.addApplicationFont(f)
    fams = QFontDatabase.families()
    print("fonts:", [x for x in fams if "YaHei" in x or "Consol" in x or "Segoe" in x][:6])


def wait(ms: int = 300) -> None:
    loop = QEventLoop()
    QTimer.singleShot(ms, loop.quit)
    loop.exec()


def main() -> int:
    app = QApplication(sys.argv)
    load_windows_fonts()
    app.setStyle("Fusion")
    apply_theme(app, TOKENS)

    win = MainWindow()
    win.setWindowOpacity(1.0)
    win.resize(1500, 920)
    win.show()
    wait(900)  # 首次进入出场动画
    win.grab().save(str(SHOTS / "01-empty.png"))
    print("shot: 01-empty")

    if not SRC.exists():
        print("缺少样例线表：", SRC)
        return 2
    win.open_file(str(SRC))
    wait(350)
    win.grab().save(str(SHOTS / "02-opened.png"))
    print("shot: 02-opened")

    # 转换（走真实 worker）
    loop = QEventLoop()
    win.do_convert()
    if win._worker is not None:
        win._worker.finished_ok.connect(loop.quit)
        win._worker.failed.connect(loop.quit)
    QTimer.singleShot(180_000, loop.quit)
    t0 = time.time()
    loop.exec()
    wait(700)
    ok = win.result is not None
    print("convert: %s  rows=%s  elapsed=%.1fs" % (
        ok, len(win.result.rows) if ok else "-", time.time() - t0))
    if not ok:
        return 3

    win.grab().save(str(SHOTS / "03-result-preview.png"))
    print("shot: 03-result-preview")

    names = ["04-issues", "05-summary", "06-trace", "07-log"]
    for i, name in enumerate(names, start=1):
        win.tabs.setCurrentIndex(i)
        wait(320)
        win.grab().save(str(SHOTS / ("%s.png" % name)))
        print("shot:", name)

    # Toast 结果提示
    win.tabs.setCurrentIndex(0)
    Toast.show_toast(win, "转换完成：%d 行，%d 个警告"
                     % (len(win.result.rows), len(win.result.warnings)), "ok")
    wait(260)
    win.grab().save(str(SHOTS / "08-toast.png"))
    print("shot: 08-toast")

    # 版本日志
    dlg = ChangelogDialog(win)
    dlg.resize(820, 640)
    dlg.show()
    wait(300)
    dlg.grab().save(str(SHOTS / "09-changelog.png"))
    dlg.close()
    print("shot: 09-changelog")

    # 设置
    sdlg = SettingsDialog(win.db, win)
    sdlg.show()
    wait(250)
    sdlg.grab().save(str(SHOTS / "10-settings.png"))
    sdlg.close()
    print("shot: 10-settings")

    # 关闭动效后再截一张，验证“动效关闭 = 状态直接到位”
    animations.set_animations_enabled(False)
    win.tabs.setCurrentIndex(1)
    wait(150)
    win.grab().save(str(SHOTS / "11-no-motion.png"))
    print("shot: 11-no-motion")

    win.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
