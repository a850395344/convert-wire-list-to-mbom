# -*- coding: utf-8 -*-
"""开发期启动器：python run_gui.py"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))


def _selftest(argv: list[str]) -> int:
    """--selftest <线表> <结果.json>：不开界面，验证打包版能否读表。"""
    # onefile 带 splash 时，不关掉闪屏会让自检进程挂住
    try:
        import pyi_splash  # type: ignore

        pyi_splash.close()
    except Exception:
        pass

    import json
    import traceback

    from wire2mbom.config import loader
    from wire2mbom.core.pipeline import Pipeline

    import os
    import tempfile

    src = argv[0] if argv else ""
    out = argv[1] if len(argv) > 1 else str(
        Path(tempfile.gettempdir()) / "wire2mbom_selftest.json")
    try:
        result = Pipeline(template=loader.load_template()).run(src)
        if not result.rows and result.errors:
            payload = {"ok": False, "src": src, "rows": 0,
                       "errors": len(result.errors),
                       "error": result.errors[0].message,
                       "warnings": len(result.warnings)}
        else:
            payload = {"ok": True, "src": src, "rows": len(result.rows),
                       "errors": len(result.errors), "warnings": len(result.warnings),
                       "groups": result.stats.get("总组数")}
    except Exception as e:  # noqa: BLE001
        payload = {"ok": False, "src": src, "error": repr(e),
                   "trace": traceback.format_exc()}
    Path(out).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    # 双击运行也能看到结果：弹一个系统消息框（自动化测试用 WIRE2MBOM_SELFTEST_QUIET=1 关掉）
    if os.environ.get("WIRE2MBOM_SELFTEST_QUIET") != "1":
        try:
            import ctypes

            if payload["ok"]:
                text = ("读取成功\n\n%s\n输出行：%s\n错误：%s\n警告：%s" % (
                    Path(src).name, payload["rows"], payload["errors"], payload["warnings"]))
                flags = 0x40  # MB_ICONINFORMATION
            else:
                text = ("读取失败\n\n%s\n\n%s" % (Path(src).name,
                                                 payload.get("error", "未知错误")))
                flags = 0x10  # MB_ICONERROR
            text += "\n\n结果文件：" + out
            ctypes.windll.user32.MessageBoxW(0, text, "线表转 MBOM 自检", flags)
        except Exception:
            pass
    return 0 if payload["ok"] else 1


if __name__ == "__main__" and "--apply-update" in sys.argv:
    from wire2mbom.updater.apply import cli_apply

    sys.exit(cli_apply(sys.argv))


if __name__ == "__main__" and "--make-template" in sys.argv:
    # --make-template <输出.xlsx>：打包后验证模板生成（不打开界面）
    from wire2mbom.core.points import write_template

    i = sys.argv.index("--make-template")
    target = sys.argv[i + 1] if len(sys.argv) > i + 1 else "点位表模板.xlsx"
    print(write_template(target))
    sys.exit(0)


if __name__ == "__main__" and "--selftest" in sys.argv:
    i = sys.argv.index("--selftest")
    sys.exit(_selftest(sys.argv[i + 1:]))

try:
    from wire2mbom.ui.app import main  # noqa: E402
except ImportError as e:
    print("启动失败：%s" % e)
    print("请先安装依赖：pip install -r requirements.txt（界面需要 PySide6）")
    sys.exit(1)

if __name__ == "__main__":
    sys.exit(main())
