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
import tempfile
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


def _seed_config(local_dir: Path) -> None:
    """把内置默认配置复制到可写配置目录（只补齐缺失文件，不覆盖用户修改）。"""
    src = bundled_config_dir()
    if not src.exists():
        return
    try:
        local_dir.mkdir(parents=True, exist_ok=True)
        for p in src.rglob("*"):
            if p.is_dir():
                continue
            rel = p.relative_to(src)
            if rel.name in ("updater.local.json", "local_settings.json"):
                continue
            dst = local_dir / rel
            if not dst.exists():
                dst.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(p, dst)
    except Exception:
        pass


def config_dir() -> Path:
    """可写配置目录。

    源码运行：项目 config/
    打包运行：%LOCALAPPDATA%/wire2mbom/config（安装到 Program Files 后仍可写；
             首次运行从内置 config 补齐默认文件）
    """
    env = os.environ.get("WIRE2MBOM_CONFIG")
    if env:
        return Path(env)
    if is_frozen():
        p = data_dir() / "config"
        # 首次运行及旧版本升级都要补齐新内置文件（例如 templates/00_auto_wirelist.json）。
        # _seed_config 只补缺失文件，不覆盖用户已有配置。
        _seed_config(p)
        return p
    cand = app_dir() / "config"
    if cand.exists():
        return cand
    return bundled_config_dir()


def data_dir() -> Path:
    """用户数据目录（SQLite、日志、默认导出目录）。

    优先 %LOCALAPPDATA%/wire2mbom；不可写时退到程序目录 userdata，再退到系统临时目录。
    """
    env = os.environ.get("WIRE2MBOM_DATA")
    if env:
        p = Path(env)
    elif is_frozen():
        base = os.environ.get("LOCALAPPDATA") or str(Path.home())
        p = Path(base) / "wire2mbom"
    else:
        p = app_dir() / "userdata"

    err = None
    for cand in (p, app_dir() / "userdata", Path(tempfile.gettempdir()) / "wire2mbom"):
        try:
            cand.mkdir(parents=True, exist_ok=True)
            return cand
        except PermissionError as e:
            err = e
            continue
    raise PermissionError("无法创建数据目录：%s（%s）" % (p, err))


def logs_dir() -> Path:
    p = data_dir() / "logs"
    p.mkdir(parents=True, exist_ok=True)
    return p


def db_path() -> Path:
    return data_dir() / "wire2mbom.sqlite3"


def _deep_fill(default, cur):
    """把 bundled 默认里新增的键补进用户配置；用户已有值优先。"""
    if isinstance(default, dict) and isinstance(cur, dict):
        out = dict(cur)
        for k, v in default.items():
            if k not in out:
                out[k] = v
            else:
                out[k] = _deep_fill(v, out[k])
        return out
    return cur


def ensure_user_config() -> None:
    """打包运行时确保 %LOCALAPPDATA%/wire2mbom/config 存在并补齐默认文件。

    旧版本升级后，用户 config 里缺的新键会自动从内置默认补齐（用户已改的值保留）。
    """
    if not is_frozen():
        return
    config_dir()
    try:
        base = config_dir()
        src = bundled_config_dir()
        # 旧版用户目录里可能只有 f57a_wirelist.json；升级后先把新版内置且缺失的模板/配置文件补齐。
        if base.resolve() != src.resolve():
            _seed_config(base)
        for sp in src.rglob("*.json"):
            rel = sp.relative_to(src)
            if rel.name.endswith(".local.json"):
                continue
            dst = base / rel
            if not dst.exists() or base.resolve() == src.resolve():
                continue
            try:
                default = json.loads(sp.read_text(encoding="utf-8"))
                cur = json.loads(dst.read_text(encoding="utf-8"))
            except Exception:
                continue
            merged = _deep_fill(default, cur)
            if rel.name == "business_rules.json":
                merged = _merge_default_field_aliases(default, merged)
            if merged != cur:
                dst.write_text(json.dumps(merged, ensure_ascii=False, indent=2),
                               encoding="utf-8")
    except Exception:
        pass


def _merge_default_field_aliases(default: dict, merged: dict) -> dict:
    """升级时把新版默认新增的字段别名追加到已有用户词表（保留用户已有条目与顺序）。"""
    d_aliases = default.get("field_aliases")
    u_aliases = merged.get("field_aliases")
    if not isinstance(d_aliases, dict) or not isinstance(u_aliases, dict):
        return merged
    for field, d_vals in d_aliases.items():
        if not isinstance(d_vals, list):
            continue
        cur = u_aliases.get(field)
        if not isinstance(cur, list):
            continue
        out = list(cur)
        seen = set(cur)
        for val in d_vals:
            if val not in seen:
                out.append(val)
                seen.add(val)
        u_aliases[field] = out
    return merged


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
    """列出 config/templates/*.json 模板；通用自动模板始终优先作为默认，兼容旧用户目录仅含 f57a 的情况。"""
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
    # dict 保序；sorted 稳定。即使旧配置目录未能落盘补齐，也优先选 00_auto_wirelist（通用自适应）。
    return sorted(seen.values(), key=lambda t: (0 if t["id"] == "auto_wirelist" else 1))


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


def read_user_changelog() -> str:
    """面向用户的版本日志：优先用户目录，其次内置。"""
    for p in (config_dir() / "CHANGELOG_USER.md", changelog_path().parent / "CHANGELOG_USER.md"):
        try:
            if p.exists():
                return p.read_text(encoding="utf-8")
        except Exception:
            continue
    return read_changelog_text()


def read_changelog_text() -> str:
    try:
        return changelog_path().read_text(encoding="utf-8")
    except Exception:
        return "# 版本日志\n\n（未找到 CHANGELOG.md）"
