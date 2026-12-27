# -*- coding: utf-8 -*-
"""从 Python 核心同一份 JSON 生成 VBA 内置配置模块 mConfig.bas。

纯 VBA 工作簿不依赖外部 JSON；修改 config/*.json 后重新运行本脚本并重建工作簿即可同步规则。
"""
from __future__ import annotations

import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
SRC = ROOT / "wire2mbom"
OUT = SRC / "macro" / "src" / "mConfig.bas"


def vba_unicode_expr(s: str) -> str:
    """Emit unsupported code-page characters with ChrW so WPS VBE keeps them intact."""
    parts: list[str] = []
    buf: list[str] = []

    def flush() -> None:
        if buf:
            parts.append('"' + "".join(buf).replace('"', '""') + '"')
            buf.clear()

    for ch in s:
        try:
            ch.encode("gbk")
            buf.append(ch)
        except UnicodeEncodeError:
            flush()
            cp = ord(ch)
            if cp <= 0xFFFF:
                parts.append(f"ChrW(&H{cp:04X})")
            else:
                cp -= 0x10000
                hi = 0xD800 + (cp >> 10)
                lo = 0xDC00 + (cp & 0x3FF)
                parts.append(f"ChrW(&H{hi:04X}) & ChrW(&H{lo:04X})")
    flush()
    return " & ".join(parts) if parts else '""'


def vba_scalar(v) -> str:
    if v is True:
        return "True"
    if v is False:
        return "False"
    if v is None:
        return "Null"
    if isinstance(v, str):
        try:
            v.encode("gbk")
        except UnicodeEncodeError:
            return vba_unicode_expr(v)
        return '"' + v.replace('"', '""') + '"'
    if isinstance(v, float):
        s = repr(v)
        return s if ("." in s or "e" in s.lower()) else s + "#"
    return str(v)


class Gen:
    def __init__(self, prefix: str):
        self.prefix = prefix
        self.counter = 0
        self.funcs: list[str] = []

    def new_var(self) -> str:
        self.counter += 1
        return f"v{self.counter}"

    def emit_value(self, lines: list[str], value, indent: str = "    ") -> str:
        if isinstance(value, dict):
            name = self.new_func(value, hint="d")
            return f"{name}()"
        if isinstance(value, list):
            if not value:
                return "Array()"
            if all(not isinstance(x, (dict, list)) for x in value):
                return "Array(" + ", ".join(vba_scalar(x) for x in value) + ")"
            if all(isinstance(x, dict) for x in value):
                name = self.new_func(value, hint="lst")
                return f"{name}()"
            parts = [self.emit_value(lines, x, indent) for x in value]
            return "Array(" + ", ".join(parts) + ")"
        return vba_scalar(value)

    def new_func(self, value, hint: str = "v") -> str:
        self.counter += 1
        name = f"{self.prefix}_{hint}{self.counter}"
        lines = [f"Private Function {name}() As Variant"]
        expr = self.emit_value(lines, value)
        lines.append(f"    {name} = {expr}")
        lines.append("End Function")
        self.funcs.append("\r\n".join(lines))
        return name

    def emit_value(self, lines: list[str], value, indent: str = "    ") -> str:  # type: ignore[override]
        if isinstance(value, dict):
            if not value:
                return "NewDict()"
            var = self.new_var()
            lines.append(f"{indent}Dim {var} As Object")
            lines.append(f"{indent}Set {var} = NewDict()")
            for k, v in value.items():
                if str(k).startswith("$"):
                    continue
                ve = self.emit_value(lines, v, indent)
                lines.append(f"{indent}{var}.Add {vba_scalar(str(k))}, {ve}")
            return var
        if isinstance(value, list):
            if not value:
                return "Array()"
            if all(not isinstance(x, (dict, list)) for x in value):
                return "Array(" + ", ".join(vba_scalar(x) for x in value) + ")"
            if all(isinstance(x, dict) for x in value):
                vars_ = []
                for x in value:
                    vars_.append(self.emit_value(lines, x, indent))
                return "Array(" + ", ".join(vars_) + ")"
            parts = [self.emit_value(lines, x, indent) for x in value]
            return "Array(" + ", ".join(parts) + ")"
        return vba_scalar(value)


def gen_func(prefix: str, value) -> str:
    g = Gen(prefix)
    lines: list[str] = []
    expr = g.emit_value(lines, value)
    top = [
        f"Private Function {prefix}() As Variant",
        "    On Error Resume Next",  # placeholder removed below
    ]
    top = [f"Private Function {prefix}() As Variant"]
    # All declarations must be at top of VBA procedure.
    decls = [l.strip() for l in lines if l.strip().startswith("Dim ")]
    body = [l for l in lines if not l.strip().startswith("Dim ")]
    top += ["    " + d for d in decls]
    top += body
    assign = "Set " if isinstance(value, dict) else ""
    top.append(f"    {assign}{prefix} = {expr}")
    top.append("End Function")
    funcs = [l for l in g.funcs]
    funcs.append("\r\n".join(top))
    return "\r\n\r\n".join(funcs)


def main() -> None:
    import re
    ver_src = (SRC / "src" / "wire2mbom" / "version.py").read_text(encoding="utf-8")
    m_core = re.search(r'__version__\s*=\s*"([^"]+)"', ver_src)
    m_macro = re.search(r'__macro_version__\s*=\s*"([^"]+)"', ver_src)
    core_ver = m_core.group(1) if m_core else "0.0.0"
    macro_ver = m_macro.group(1) if m_macro else "0.0.0"

    rules = json.loads((SRC / "config" / "business_rules.json").read_text(encoding="utf-8"))
    templates = {}
    for p in sorted((SRC / "config" / "templates").glob("*.json")):
        tid = json.loads(p.read_text(encoding="utf-8")).get("id") or p.stem
        templates[tid] = json.loads(p.read_text(encoding="utf-8"))

    header = [
        "Option Explicit",
        "",
        "' AUTO-GENERATED by macro/tools/gen_config_vba.py from the same JSON as the Python engine.",
        "' 纯 VBA 单文件内置配置：业务规则、线表模板与版本号随工作簿保存，运行时不需要外部文件。",
        "",
        f'Public Const CFG_CORE_VERSION As String = "{core_ver}"',
        f'Public Const CFG_MACRO_VERSION As String = "{macro_ver}"',
        "",
        "Public gRules As Object",
        "Public gTemplates As Object",
        "",
        "Public Sub CFG_Ensure()",
        "    If gRules Is Nothing Then",
        "        CFG_RulesInit",
        "    End If",
        "End Sub",
        "",
        "Public Sub CFG_RulesInit()",
        "    If Not gRules Is Nothing Then Exit Sub",
        "    Set gRules = CFG_Rules()",
        "    Set gTemplates = CFG_Templates()",
        "End Sub",
        "",
        "Public Function CFG_RulesObject() As Object",
        "    CFG_Ensure",
        "    Set CFG_RulesObject = gRules",
        "End Function",
        "",
        "Public Function CFG_TemplateObject(Optional ByVal tid As String = \"\") As Object",
        "    CFG_Ensure",
        "    If Len(tid) = 0 Then tid = \"auto_wirelist\"",
        "    If gTemplates.Exists(tid) Then",
        "        Set CFG_TemplateObject = gTemplates(tid)",
        "    Else",
        "        Set CFG_TemplateObject = gTemplates(\"auto_wirelist\")",
        "    End If",
        "End Function",
        "",
    ]
    parts = ["\r\n".join(header)]
    parts.append(gen_func("CFG_Rules", rules))
    parts.append(gen_func("CFG_Templates", templates))
    parts.append("")
    OUT.write_bytes("\r\n".join(parts).encode("utf-8"))
    print(f"generated {OUT} ({OUT.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
