# -*- coding: utf-8 -*-
"""单文件版自更新：等待旧进程退出 → 备份并替换 exe → 重启。

不依赖 PySide6，必须在界面初始化之前执行（run_gui.py 的 --apply-update 分支）。
"""
from __future__ import annotations

import ctypes
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path


def _msgb(head: str, text: str, error: bool = True) -> None:
    """更新器最早期也可能失败，用系统消息框保证用户能看到。"""
    try:
        ctypes.windll.user32.MessageBoxW(0, text, head, 0x10 if error else 0x40)
    except Exception:
        pass


def wait_pid(pid: int, timeout: float = 90.0) -> bool:
    """等旧进程退出；拿不到句柄就当作已退出。"""
    if pid <= 0:
        return True
    try:
        kernel32 = ctypes.windll.kernel32
    except Exception:
        return True
    SYNCHRONIZE = 0x00100000
    h = kernel32.OpenProcess(SYNCHRONIZE, False, int(pid))
    if not h:
        return True
    try:
        kernel32.WaitForSingleObject(h, int(timeout * 1000))
        return True
    finally:
        kernel32.CloseHandle(h)


def apply_update(target: str, new: str, pid: int = 0, restart: bool = True) -> tuple[bool, str]:
    """把 new 覆盖到 target；旧的保留为 target.bak 以便回退。"""
    target_p, new_p = Path(target), Path(new)
    if not new_p.exists():
        return False, "新版本文件不存在。"
    wait_pid(pid)
    bak = target_p.with_name(target_p.name + ".bak")
    try:
        if bak.exists():
            bak.unlink()
    except OSError:
        pass
    replaced = False
    for _ in range(12):
        try:
            os.replace(target_p, bak)
            replaced = True
            break
        except OSError:
            time.sleep(0.5)
    if not replaced:
        return False, "旧版本文件仍被占用，无法替换，请手动关闭程序后重试。"
    try:
        shutil.copy2(new_p, target_p)
    except OSError as e:
        try:
            if bak.exists() and not target_p.exists():
                os.replace(bak, target_p)
        except OSError:
            pass
        return False, "写入新版本失败：%s" % e
    if restart:
        try:
            subprocess.Popen([str(target_p)], cwd=str(target_p.parent), close_fds=True)
        except OSError as e:
            return True, "已更新，但自动重启失败，请手动打开：%s" % e
    return True, "更新完成。"


def cli_apply(argv: list[str]) -> int:
    """解析：--target <exe> --new <exe> --pid <pid> [--no-restart]"""
    args: dict[str, str] = {}
    i = 0
    while i < len(argv):
        a = argv[i]
        if a in ("--target", "--new", "--pid") and i + 1 < len(argv):
            args[a.lstrip("-")] = argv[i + 1]
            i += 2
        else:
            i += 1
    try:
        pid = int(args.get("pid") or 0)
    except ValueError:
        pid = 0
    ok, msg = apply_update(args.get("target", ""), args.get("new", ""), pid,
                           restart="--no-restart" not in argv)
    if not ok:
        _msgb("线表转 MBOM 更新失败", msg)
    return 0 if ok else 1
