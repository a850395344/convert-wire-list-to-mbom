# -*- coding: utf-8 -*-
"""独立 Updater：等待主程序退出 → 解压更新包 → 覆盖文件 → 重启主程序。

打包成 Updater.exe 使用；也可源码运行：
    python -m wire2mbom.updater --target <主程序目录> --pid <主程序PID> --zip <更新包>
    python -m wire2mbom.updater --check
"""
from __future__ import annotations

import argparse
import logging
import os
import shutil
import subprocess
import sys
import time
import zipfile
from pathlib import Path

from ..config import loader

log = logging.getLogger("wire2mbom.updater")


def wait_pid_exit(pid: int, timeout: int = 120) -> bool:
    """等待进程退出（Windows 用 tasklist 轮询，跨平台兼容）。"""
    if pid <= 0:
        return True
    deadline = time.time() + timeout
    while time.time() < deadline:
        if not _pid_alive(pid):
            return True
        time.sleep(1.0)
    return not _pid_alive(pid)


def _pid_alive(pid: int) -> bool:
    if sys.platform.startswith("win"):
        try:
            out = subprocess.run(["tasklist", "/FI", "PID eq %d" % pid, "/NH"],
                                 capture_output=True, text=True, timeout=10)
            return str(pid) in (out.stdout or "")
        except Exception:
            return False
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def extract_zip(zip_path: str | os.PathLike, dest: str | os.PathLike) -> Path:
    dest = Path(dest)
    if dest.exists():
        shutil.rmtree(dest, ignore_errors=True)
    dest.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path) as z:
        z.extractall(dest)
    # 如果 zip 里多包了一层目录，返回实际程序根目录
    items = [p for p in dest.iterdir() if p.name not in ("__MACOSX",)]
    if len(items) == 1 and items[0].is_dir() and not (dest / "wire2mbom.exe").exists():
        return items[0]
    return dest


def apply_update(src_dir: Path, target_dir: Path) -> list[str]:
    """把更新包内容覆盖到主程序目录；保留 config/ 和 userdata/。"""
    keep = {"config", "userdata", "logs"}
    copied = []
    for item in src_dir.iterdir():
        if item.name in keep:
            continue
        dst = target_dir / item.name
        if item.is_dir():
            if dst.exists():
                shutil.rmtree(dst, ignore_errors=True)
            shutil.copytree(item, dst)
        else:
            if dst.exists():
                dst.unlink()
            shutil.copy2(item, dst)
        copied.append(item.name)
    return copied


def restart(target_dir: Path, exe_name: str) -> None:
    exe = target_dir / exe_name
    if not exe.exists():
        exe = target_dir / "wire2mbom.exe"
    if not exe.exists():
        log.warning("找不到主程序：%s", exe)
        return
    subprocess.Popen([str(exe)], cwd=str(target_dir), close_fds=True)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="wire2mbom-updater")
    ap.add_argument("--target", default=None, help="主程序目录（默认 Updater 所在目录）")
    ap.add_argument("--pid", type=int, default=0, help="等待退出的主程序 PID")
    ap.add_argument("--zip", default=None, help="已下载的更新包 zip")
    ap.add_argument("--restart", action="store_true", help="覆盖完成后重启主程序")
    ap.add_argument("--check", action="store_true", help="只检查最新版本")
    args = ap.parse_args(argv)

    logging.basicConfig(level=logging.INFO,
                        format="%(asctime)s [%(levelname)s] %(message)s")

    if args.check:
        from .gitee import check_latest
        info = check_latest(loader.load_updater())
        print(info or "检查失败")
        return 0 if info else 1

    target = Path(args.target) if args.target else Path(sys.executable).resolve().parent
    if not args.zip:
        log.error("缺少 --zip 更新包")
        return 2
    if args.pid:
        log.info("等待主程序退出（PID=%s）…", args.pid)
        wait_pid_exit(args.pid)
    tmp = loader.data_dir() / "update_tmp"
    root = extract_zip(args.zip, tmp)
    log.info("解压完成：%s", root)
    copied = apply_update(root, target)
    log.info("已覆盖 %d 项：%s", len(copied), "、".join(copied[:8]))
    shutil.rmtree(tmp, ignore_errors=True)
    if args.restart:
        restart(target, str(loader.load_updater().get("restart_main", "wire2mbom.exe")))
    return 0


if __name__ == "__main__":
    sys.exit(main())
