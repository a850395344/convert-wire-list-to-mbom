# -*- coding: utf-8 -*-
"""配置加载：JSON 规则 / 线表模板 / 更新配置。

路径约定（打包后与源码运行一致）：
    源码运行：<项目根>/config/...
    打包 onedir：<exe 同级>/config/...
    用户数据：%LOCALAPPDATA%/wire2mbom/（SQLite、日志、导出默认目录）
"""
from __future__ import annotations

import json
import os
import shutil
import sys
from pathlib import Path
from typing import Any


class ConfigError(Exception):
    """配置文件缺失或格式错误。"""


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def app_dir() -> Path:
    """程序目录（源码运行时 = 项目根；打包后 = exe 所在目录）。"""
    if is_frozen():
        return Path(sys.executable).resolve().parent
    # __file__ = <root>/src/wire2mbom/config/loader.py
    return Path(__file__).resolve().parents[3]


def bundled_config_dir() -> Path:
    """PyInstaller 打包内置的默认配置目录（_MEIPASS/config）。"""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return Path(meipass) / "config"
    return app_dir() / "config"


def config_dir() -> Path:
    """可写配置目录：环境变量 > exe 同级 config > 项目 config。"""
    env = os.environ.get("WIRE2MBOM_CONFIG")
    if env:
        return Path(env)
    cand = app_dir() / "config"
    if cand.exists():
        return cand
    return bundled_config_dir()


def data_dir() -> Path:
    """用户数据目录（SQLite、日志、默认导出目录）。"""
    env = os.environ.get("WIRE2MBOM_DATA")
    if env:
        p = Path(env)
    elif is_frozen():
        base = os.environ.get("LOCALAPPDATA") or str(Path.home())
        p = Path(base) / "wire2mbom"
    else:
        p = app_dir() / "userdata"
    p.mkdir(parents=True, exist_ok=True)
    return p


def logs_dir() -> Path:
    p = data_dir() / "logs"
    p.mkdir(parents=True, exist_ok=True)
    return p


def db_path() -> Path:
    return data_dir() / "wire2mbom.sqlite3"


def ensure_user_config() -> None:
    """打包运行时，把内置默认配置复制到 exe 同级 config（首次运行）。"""
    if not is_frozen():
        return
    target = app_dir() / "config"
    if target.exists():
        return
    src = bundled_config_dir()
    if src.exists():
        try:
            shutil.copytree(src, target)
        except Exception:  # 只读目录等情况：忽略，仍可用内置配置
            pass


def load_json(rel: str, default: Any = None) -> Any:
    p = config_dir() / rel
    if not p.exists():
        p = bundled_config_dir() / rel
    if not p.exists():
        if default is not None:
            return default
        raise ConfigError("配置文件不存在：%s" % rel)
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        raise ConfigError("配置文件 JSON 格式错误：%s（%s）" % (rel, e)) from e


def load_rules() -> dict:
    cfg = load_json("business_rules.json")
    required = ("material_rules", "weld", "mbom_output", "kanban")
    missing = [k for k in required if k not in cfg]
    if missing:
        raise ConfigError("business_rules.json 缺少字段：%s" % "、".join(missing))
    return cfg


def list_templates() -> list[dict]:
    """列出 config/templates/*.json 模板。"""
    seen: dict[str, dict] = {}
    for base in (config_dir() / "templates", bundled_config_dir() / "templates"):
        if not base.exists():
            continue
        for p in sorted(base.glob("*.json")):
            try:
                t = json.loads(p.read_text(encoding="utf-8"))
            except Exception:
                continue
            tid = t.get("id") or p.stem
            if tid not in seen:
                seen[tid] = {"id": tid, "name": t.get("name") or tid, "path": str(p)}
    return list(seen.values())


def load_template(template_id: str | None = None) -> dict:
    templates = list_templates()
    if not templates:
        raise ConfigError("config/templates 下没有线表模板 JSON")
    if template_id:
        for t in templates:
            if t["id"] == template_id:
                return load_json("templates/%s.json" % Path(t["path"]).stem)
        raise ConfigError("找不到模板：%s" % template_id)
    return load_json("templates/%s.json" % Path(templates[0]["path"]).stem)


def load_updater() -> dict:
    cfg = load_json("updater.json", default={}) or {}
    local = load_json("updater.local.json", default={}) or {}
    for k, v in local.items():
        if k.startswith("_") or v in (None, ""):
            continue
        cfg[k] = v
    cfg.setdefault("owner", "yangchenzhao1")
    cfg.setdefault("repo", "convert-wire-list-to-mbom")
    cfg.setdefault("api_base", "https://gitee.com/api/v5")
    return cfg


def save_updater_local(patch: dict) -> None:
    p = config_dir() / "updater.local.json"
    cur = {}
    if p.exists():
        try:
            cur = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            cur = {}
    cur.update(patch)
    p.write_text(json.dumps(cur, ensure_ascii=False, indent=2), encoding="utf-8")


def current_version() -> str:
    try:
        from ..version import __version__
        return __version__
    except Exception:
        return "0.0.0"


def changelog_path() -> Path:
    """CHANGELOG.md 位置：exe 同级 > 内置资源 > 项目根。"""
    cands = [app_dir() / "CHANGELOG.md", Path.cwd() / "CHANGELOG.md"]
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        cands.insert(1, Path(meipass) / "CHANGELOG.md")
    cands.append(app_dir().parent / "CHANGELOG.md")
    for p in cands:
        if p and p.exists():
            return p
    return cands[0]


def read_changelog_text() -> str:
    try:
        return changelog_path().read_text(encoding="utf-8")
    except Exception:
        return "# 版本日志\n\n（未找到 CHANGELOG.md）"
