# -*- coding: utf-8 -*-
"""回归：打包版升级自动补齐 00_auto_wirelist 且默认优先；旧用户词表保留并补入新版别名。"""
from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
CONFIG = ROOT / "config"
from wire2mbom.config import loader


def _old_user_config(tmp_path: Path) -> Path:
    cfg = tmp_path / "config"
    (cfg / "templates").mkdir(parents=True)
    # 旧版用户目录：只有旧的固定 F57A 模板，没有后来的通用自适应模板。
    (cfg / "templates" / "f57a_wirelist.json").write_text(
        (CONFIG / "templates" / "f57a_wirelist.json").read_text(encoding="utf-8"), encoding="utf-8")
    rules = json.loads((CONFIG / "business_rules.json").read_text(encoding="utf-8"))
    # 模拟旧版词表：缺少新版新增别名，同时保留用户自定义条目。
    rules["field_aliases"]["左防水栓"].remove("左防水")
    rules["field_aliases"]["右防水栓"].remove("右防水")
    rules["field_aliases"]["左防水栓"].append("用户自定义-L")
    (cfg / "business_rules.json").write_text(json.dumps(rules, ensure_ascii=False, indent=2), encoding="utf-8")
    return cfg


def test_frozen_upgrade_seeds_missing_auto_template_and_prefers_it(tmp_path, monkeypatch):
    cfg = _old_user_config(tmp_path)
    assert not (cfg / "templates" / "00_auto_wirelist.json").exists()
    monkeypatch.delenv("WIRE2MBOM_CONFIG", raising=False)
    monkeypatch.setattr(loader, "is_frozen", lambda: True)
    monkeypatch.setattr(loader, "data_dir", lambda: tmp_path)
    monkeypatch.setattr(loader, "bundled_config_dir", lambda: CONFIG)
    loader.ensure_user_config()
    seeded = cfg / "templates" / "00_auto_wirelist.json"
    assert seeded.exists()
    assert json.loads(seeded.read_text(encoding="utf-8"))["id"] == "auto_wirelist"
    assert loader.list_templates()[0]["id"] == "auto_wirelist"
    chosen = loader.load_template()
    assert chosen["id"] == "auto_wirelist" and chosen.get("auto_detect") is True
    # 额外确认：新版通用模板的变体列是数据驱动自动探测，不再固定从第 20 列读 12 列。
    assert chosen["variants"].get("auto_detect") is True
    # 旧用户 business_rules 补齐新版别名的同时保留用户自定义条目。
    rules = loader.load_rules()
    assert "左防水" in rules["field_aliases"]["左防水栓"]
    assert "右防水" in rules["field_aliases"]["右防水栓"]
    assert "用户自定义-L" in rules["field_aliases"]["左防水栓"]


def test_default_template_prefers_auto_even_if_only_old_f57a_in_user_config(tmp_path, monkeypatch):
    cfg = tmp_path / "only_old"
    (cfg / "templates").mkdir(parents=True)
    (cfg / "templates" / "f57a_wirelist.json").write_text(
        (CONFIG / "templates" / "f57a_wirelist.json").read_text(encoding="utf-8"), encoding="utf-8")
    monkeypatch.setattr(loader, "config_dir", lambda: cfg)
    monkeypatch.setattr(loader, "bundled_config_dir", lambda: CONFIG)
    templates = loader.list_templates()
    assert [t["id"] for t in templates[:2]] == ["auto_wirelist", "f57a_wirelist"]
    assert loader.load_template()["id"] == "auto_wirelist"
    # 显式选择旧固定模板仍可用（兼容旧项目手工指定），不是删除它。
    assert loader.load_template("f57a_wirelist")["id"] == "f57a_wirelist"
