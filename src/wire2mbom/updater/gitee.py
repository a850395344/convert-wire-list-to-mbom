# -*- coding: utf-8 -*-
"""Gitee Release 检查与下载（不依赖第三方库，用 urllib）。"""
from __future__ import annotations

import json
import logging
import os
import re
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

log = logging.getLogger(__name__)


def _headers(cfg: dict) -> dict:
    h = {"User-Agent": "wire2mbom-updater/1.0", "Accept": "application/json"}
    token = str(cfg.get("token") or "").strip()
    if token:
        h["Authorization"] = "token " + token
    return h


def _api_url(cfg: dict, path: str, params: dict | None = None) -> str:
    base = str(cfg.get("api_base") or "https://gitee.com/api/v5").rstrip("/")
    url = "%s/repos/%s/%s%s" % (base, cfg.get("owner"), cfg.get("repo"), path)
    q = dict(params or {})
    token = str(cfg.get("token") or "").strip()
    if token:
        q["access_token"] = token
    if q:
        url += "?" + urllib.parse.urlencode(q)
    return url


def _get_json(url: str, cfg: dict, timeout: int = 20):
    req = urllib.request.Request(url, headers=_headers(cfg))
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def version_tuple(v: str) -> tuple:
    nums = re.findall(r"\d+", str(v or ""))
    return tuple(int(n) for n in nums[:4]) if nums else (0,)


def is_newer(latest: str, current: str) -> bool:
    return version_tuple(latest) > version_tuple(current)


def check_latest(cfg: dict) -> dict | None:
    """查询最新 Release。返回 {version, tag, body, asset_url, asset_name, html_url}。"""
    try:
        data = _get_json(_api_url(cfg, "/releases/latest"), cfg)
    except urllib.error.HTTPError as e:
        log.warning("Gitee latest 接口 HTTP %s，尝试 releases 列表", e.code)
        try:
            arr = _get_json(_api_url(cfg, "/releases", {"per_page": 1, "page": 1}), cfg)
            data = arr[0] if arr else None
        except Exception as e2:
            log.error("Gitee 更新检查失败：%s", e2)
            return None
    except Exception as e:
        log.error("Gitee 更新检查失败：%s", e)
        return None
    if not data:
        return {"version": "", "tag": "", "body": "", "html_url": "",
                "asset_url": "", "asset_name": "", "no_release": True}
    tag = str(data.get("tag_name") or data.get("name") or "")
    version = re.sub(r"^[vV]", "", tag)
    pattern = str(cfg.get("asset_pattern") or "wire2mbom-{version}.zip")
    want = pattern.format(version=version)
    asset_url, asset_name = "", ""
    for a in data.get("assets") or []:
        name = str(a.get("name") or "")
        url = str(a.get("browser_download_url") or a.get("url") or "")
        if name == want or (not want and name.endswith(".zip")):
            asset_url, asset_name = url, name
            break
    if not asset_url:
        for a in data.get("assets") or []:
            name = str(a.get("name") or "")
            if name.endswith(".zip"):
                asset_url, asset_name = str(a.get("browser_download_url") or a.get("url")), name
                break
    # 单文件版资产（可选）：asset_exe_pattern 形如 wire2mbom-{version}.exe
    assets = list(data.get("assets") or [])
    exe_pattern = str(cfg.get("asset_exe_pattern") or "")
    exe_url, exe_name = "", ""
    if exe_pattern:
        want_exe = exe_pattern.format(version=version)
        for a in assets:
            if str(a.get("name") or "") == want_exe:
                exe_name = want_exe
                exe_url = str(a.get("browser_download_url") or a.get("url") or "")
                break
    return {
        "version": version,
        "tag": tag,
        "body": data.get("body") or "",
        "html_url": data.get("html_url") or "",
        "asset_url": asset_url,
        "asset_name": asset_name,
        "assets": assets,
        "exe_url": exe_url,
        "exe_name": exe_name,
    }


def download(url: str, dest: str | os.PathLike, cfg: dict, progress=None) -> str:
    """下载更新 zip，返回本地路径。"""
    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers=_headers(cfg))
    with urllib.request.urlopen(req, timeout=60) as resp, open(dest, "wb") as f:
        total = int(resp.headers.get("Content-Length") or 0)
        done = 0
        while True:
            chunk = resp.read(256 * 1024)
            if not chunk:
                break
            f.write(chunk)
            done += len(chunk)
            if progress and total:
                progress(min(99, int(done * 100 / total)))
    log.info("更新包已下载：%s", dest)
    return str(dest)
