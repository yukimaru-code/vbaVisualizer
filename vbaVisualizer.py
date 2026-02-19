#!/usr/bin/env python3
"""
Excelマクロ構造可視化ツール (GUI版)

.xlsm ファイルから VBA コードを抽出し、モジュール一覧・プロシージャ一覧・
呼び出し関係（コールグラフ）を解析して Mermaid 形式で可視化する。

機能:
  - ドラッグ＆ドロップまたはファイル選択ダイアログで .xlsm を指定
  - モジュール一覧・プロシージャ一覧を JSON 出力
  - Mermaid フローチャート (.md) を出力
  - 解析不能な呼び出しを警告ログに記録
"""

import json
import logging
import os
import re
import sys
import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
from pathlib import Path
from dataclasses import dataclass, field, asdict
from typing import Optional

# ---------------------------------------------------------------------------
# ドラッグ＆ドロップ対応: tkinterdnd2 があれば使う、なければフォールバック
# ---------------------------------------------------------------------------
TkDnD_AVAILABLE = False
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    TkDnD_AVAILABLE = True
except ImportError:
    pass

# ---------------------------------------------------------------------------
# oletools による VBA 抽出
# ---------------------------------------------------------------------------
try:
    from oletools.olevba import VBA_Parser, TYPE_OLE, TYPE_OpenXML, TYPE_Word2003_XML, TYPE_MHTML
    OLETOOLS_AVAILABLE = True
except ImportError:
    OLETOOLS_AVAILABLE = False


# ---------------------------------------------------------------------------
# データ構造
# ---------------------------------------------------------------------------
APP_TITLE = "VBA構造可\u8996化ツール"


@dataclass
class Procedure:
    name: str
    module: str
    kind: str          # Sub / Function / Property
    access: str        # Public / Private / Friend
    start_line: int
    end_line: int
    body: str = ""


@dataclass
class Module:
    name: str
    module_type: str   # Module / Class / UserForm
    source: str = ""
    procedures: list = field(default_factory=list)


@dataclass
class CallEdge:
    caller: str        # Module.Proc
    callee: str        # Module.Proc
    call_type: str     # direct / qualified


@dataclass
class AnalysisResult:
    filename: str
    modules: list = field(default_factory=list)
    edges: list = field(default_factory=list)
    warnings: list = field(default_factory=list)


# ---------------------------------------------------------------------------
# VBA 組み込み関数 / Excel 標準関数の除外リスト
# ---------------------------------------------------------------------------
VBA_BUILTINS = {
    # VBA Runtime
    "abs", "array", "asc", "atn", "cbool", "cbyte", "ccur", "cdate", "cdbl",
    "cdec", "chr", "cint", "clng", "clnglng", "clngptr", "cos", "csng",
    "cstr", "cvar", "cvdate", "cverr", "date", "dateadd", "datediff",
    "datepart", "dateserial", "datevalue", "day", "ddb", "dir", "doevents",
    "environ", "eof", "error", "exp", "fileattr", "filecopy", "filedatetime",
    "filelen", "filter", "fix", "format", "formatcurrency", "formatdatetime",
    "formatnumber", "formatpercent", "freefile", "fv", "getattr", "getobject",
    "getsetting", "hex", "hour", "iif", "imestatus", "input", "inputbox",
    "instr", "instrrev", "int", "ipmt", "irr", "isarray", "isdate", "isempty",
    "iserror", "ismissing", "isnull", "isnumeric", "isobject", "join", "lbound",
    "lcase", "left", "len", "loc", "lof", "log", "ltrim", "mid", "minute",
    "mirr", "mkdir", "month", "monthname", "msgbox", "now", "nper", "npv",
    "oct", "open", "partition", "pmt", "ppmt", "print", "pv", "qbcolor",
    "rate", "replace", "reset", "rgb", "right", "rmdir", "rnd", "round",
    "rtrim", "second", "seek", "setattr", "sgn", "shell", "sin", "sln",
    "space", "spc", "split", "sqr", "str", "strcomp", "strconv", "string",
    "strreverse", "switch", "syd", "tab", "tan", "time", "timer", "timeserial",
    "timevalue", "trim", "typename", "ubound", "ucase", "val", "vartype",
    "weekday", "weekdayname", "year",
    # Excel specific
    "range", "cells", "sheets", "worksheets", "activecell", "activesheet",
    "activeworkbook", "selection", "thisworkbook", "application", "debug",
    "err", "me", "nothing",
    # Common statements treated as keywords
    "redim", "set", "let", "get", "put", "close", "kill", "name", "write",
    "lock", "unlock", "width", "line", "circle", "pset", "scale", "cls",
    "beep", "load", "unload", "randomize", "stop", "end", "exit",
    "on", "goto", "gosub", "return", "resume", "with", "raiseevent",
}

# Patterns that indicate dynamic / unresolvable calls
DYNAMIC_CALL_PATTERNS = [
    re.compile(r'\bApplication\s*\.\s*Run\b', re.IGNORECASE),
    re.compile(r'\bCallByName\b', re.IGNORECASE),
    re.compile(r'\bEval\b', re.IGNORECASE),
]


# ---------------------------------------------------------------------------
# VBA 解析コア
# ---------------------------------------------------------------------------
# Procedure declaration regex
RE_PROC_START = re.compile(
    r'^\s*(?P<access>Public\s+|Private\s+|Friend\s+)?'
    r'(?:Static\s+)?'
    r'(?P<kind>Sub|Function|Property\s+(?:Get|Let|Set))\s+'
    r'(?P<name>\w+)',
    re.IGNORECASE | re.MULTILINE,
)

RE_PROC_END = re.compile(
    r'^\s*End\s+(?:Sub|Function|Property)',
    re.IGNORECASE | re.MULTILINE,
)


def parse_procedures(module: Module) -> list:
    """モジュールのソースからプロシージャを抽出する。"""
    procedures = []
    lines = module.source.split('\n')
    current_proc = None
    body_lines = []
    nest_depth = 0

    for i, line in enumerate(lines, 1):
        stripped = line.strip()

        # Check for procedure start
        m = RE_PROC_START.match(stripped)
        if m and current_proc is None:
            access = (m.group('access') or 'Public').strip()
            kind_raw = m.group('kind').strip()
            # Normalize Property Get/Let/Set
            if kind_raw.lower().startswith('property'):
                kind = kind_raw
            else:
                kind = kind_raw
            current_proc = Procedure(
                name=m.group('name'),
                module=module.name,
                kind=kind,
                access=access,
                start_line=i,
                end_line=i,
            )
            body_lines = [line]
            continue

        # Check for procedure end
        if current_proc and RE_PROC_END.match(stripped):
            current_proc.end_line = i
            body_lines.append(line)
            current_proc.body = '\n'.join(body_lines)
            procedures.append(current_proc)
            current_proc = None
            body_lines = []
            continue

        if current_proc:
            body_lines.append(line)

    return procedures


def build_call_graph(result: AnalysisResult):
    """全プロシージャ間の呼び出し関係を解析する。"""
    # Build procedure name lookup
    all_procs = {}
    name_counts = {}

    for mod in result.modules:
        for proc in mod.procedures:
            fqn = f"{mod.name}.{proc.name}"
            all_procs[fqn] = proc
            name_lower = proc.name.lower()
            name_counts[name_lower] = name_counts.get(name_lower, 0) + 1

    # Reverse map: plain name -> list of FQN
    name_to_fqn = {}
    for fqn, proc in all_procs.items():
        name_lower = proc.name.lower()
        if name_lower not in name_to_fqn:
            name_to_fqn[name_lower] = []
        name_to_fqn[name_lower].append(fqn)

    # Call detection patterns
    # 1) "Call ModName.ProcName" or "ModName.ProcName" or "ModName.ProcName(...)"
    re_qualified = re.compile(r'\b(\w+)\.(\w+)\s*[\(\s]?', re.IGNORECASE)
    # 2) "Call ProcName" / "ProcName arg" / "ProcName(...)"
    re_call_explicit = re.compile(r'\bCall\s+(\w+)', re.IGNORECASE)
    re_func_call = re.compile(r'\b(\w+)\s*\(', re.IGNORECASE)

    module_names = {m.name.lower() for m in result.modules}

    for caller_fqn, caller_proc in all_procs.items():
        body = caller_proc.body
        found_edges = set()

        # Check for dynamic calls -> warnings
        for pat in DYNAMIC_CALL_PATTERNS:
            for m in pat.finditer(body):
                line_num = body[:m.start()].count('\n') + caller_proc.start_line
                result.warnings.append(
                    f"[{caller_fqn}] 行{line_num}: 動的呼び出し検出 '{m.group()}' — 解析不能"
                )

        # --- Qualified calls: Module.Proc ---
        for m in re_qualified.finditer(body):
            mod_name = m.group(1)
            proc_name = m.group(2)
            if mod_name.lower() in module_names:
                target_fqn = None
                for fqn in all_procs:
                    parts = fqn.split('.')
                    if parts[0].lower() == mod_name.lower() and parts[1].lower() == proc_name.lower():
                        target_fqn = fqn
                        break
                if target_fqn and target_fqn != caller_fqn:
                    edge_key = (caller_fqn, target_fqn)
                    if edge_key not in found_edges:
                        found_edges.add(edge_key)
                        result.edges.append(CallEdge(
                            caller=caller_fqn,
                            callee=target_fqn,
                            call_type="qualified",
                        ))

        # --- "Call ProcName" ---
        for m in re_call_explicit.finditer(body):
            proc_name = m.group(1)
            _resolve_unqualified_call(
                proc_name, caller_fqn, caller_proc, all_procs,
                name_to_fqn, found_edges, result,
            )

        # --- "ProcName(...)" ---
        for m in re_func_call.finditer(body):
            proc_name = m.group(1)
            # Skip VBA keywords/builtins and the procedure's own name
            if proc_name.lower() in VBA_BUILTINS:
                continue
            if proc_name.lower() in {
                'if', 'then', 'else', 'elseif', 'end', 'for', 'next',
                'do', 'while', 'wend', 'loop', 'each', 'in', 'to',
                'step', 'case', 'select', 'with', 'dim', 'as',
                'byval', 'byref', 'optional', 'paramarray',
                'const', 'static', 'type', 'enum', 'sub', 'function',
                'property', 'private', 'public', 'friend',
                'not', 'and', 'or', 'xor', 'eqv', 'imp', 'mod',
                'like', 'is', 'new', 'typeof', 'addressof',
                'true', 'false',
            }:
                continue
            _resolve_unqualified_call(
                proc_name, caller_fqn, caller_proc, all_procs,
                name_to_fqn, found_edges, result,
            )

        # --- Bare ProcName usage (no parens): line-by-line check ---
        for line in body.split('\n'):
            stripped = line.strip()
            # Skip declarations, comments, empty lines
            if not stripped or stripped.startswith("'") or stripped.lower().startswith("rem "):
                continue
            if RE_PROC_START.match(stripped) or RE_PROC_END.match(stripped):
                continue
            # Skip lines already handled by explicit Call
            if re.match(r'\s*Call\s+', stripped, re.IGNORECASE):
                continue

            # Check for bare procedure name as statement
            # Pattern: "ProcName" or "ProcName arg1, arg2"
            m_bare = re.match(r'^(\w+)(?:\s+\S.*)?$', stripped)
            if m_bare:
                proc_name = m_bare.group(1)
                if proc_name.lower() in VBA_BUILTINS:
                    continue
                if proc_name.lower() in {
                    'if', 'then', 'else', 'elseif', 'end', 'for', 'next',
                    'do', 'while', 'wend', 'loop', 'each', 'in', 'to',
                    'step', 'case', 'select', 'with', 'dim', 'as',
                    'byval', 'byref', 'optional', 'paramarray',
                    'const', 'static', 'type', 'enum', 'sub', 'function',
                    'property', 'private', 'public', 'friend',
                    'not', 'and', 'or', 'xor', 'eqv', 'imp', 'mod',
                    'like', 'is', 'new', 'typeof', 'addressof',
                    'true', 'false', 'option', 'attribute',
                    'set', 'let', 'get', 'put', 'call',
                }:
                    continue
                _resolve_unqualified_call(
                    proc_name, caller_fqn, caller_proc, all_procs,
                    name_to_fqn, found_edges, result,
                )


def _resolve_unqualified_call(
    proc_name, caller_fqn, caller_proc, all_procs,
    name_to_fqn, found_edges, result,
):
    """プロシージャ名を解決し、エッジを追加する。"""
    name_lower = proc_name.lower()
    if name_lower not in name_to_fqn:
        return

    candidates = name_to_fqn[name_lower]
    if len(candidates) == 1:
        target_fqn = candidates[0]
    else:
        # 同一モジュール内を優先
        same_mod = [c for c in candidates if c.startswith(caller_proc.module + '.')]
        target_fqn = same_mod[0] if same_mod else candidates[0]

    if target_fqn != caller_fqn:
        edge_key = (caller_fqn, target_fqn)
        if edge_key not in found_edges:
            found_edges.add(edge_key)
            result.edges.append(CallEdge(
                caller=caller_fqn,
                callee=target_fqn,
                call_type="direct",
            ))


# ---------------------------------------------------------------------------
# VBA 抽出 (oletools)
# ---------------------------------------------------------------------------
def extract_vba_from_xlsm(filepath: str) -> AnalysisResult:
    """
    .xlsm ファイルから VBA ソースを抽出し、解析結果を返す。
    """
    result = AnalysisResult(filename=os.path.basename(filepath))

    if not OLETOOLS_AVAILABLE:
        result.warnings.append("oletools がインストールされていません。pip install oletools を実行してください。")
        return result

    try:
        vba_parser = VBA_Parser(filepath)
    except Exception as e:
        result.warnings.append(f"ファイルを開けません: {e}")
        return result

    if not vba_parser.detect_vba_macros():
        result.warnings.append("VBA マクロが検出されませんでした。")
        vba_parser.close()
        return result

    # Extract all VBA source
    for (filename, stream_path, vba_filename, vba_code) in vba_parser.extract_macros():
        if not vba_code or not vba_code.strip():
            continue

        # Determine module type
        mod_type = "Module"
        if "Class" in (stream_path or ""):
            mod_type = "Class"
        elif vba_filename and vba_filename.lower().endswith('.frm'):
            mod_type = "UserForm"

        # Try to get actual module name from Attribute VB_Name
        mod_name = vba_filename or "Unknown"
        m = re.search(r'Attribute\s+VB_Name\s*=\s*"([^"]+)"', vba_code)
        if m:
            mod_name = m.group(1)

        module = Module(
            name=mod_name,
            module_type=mod_type,
            source=vba_code,
        )
        module.procedures = parse_procedures(module)
        result.modules.append(module)

    vba_parser.close()

    # Build call graph
    build_call_graph(result)

    return result


def extract_vba_from_source_files(directory: str) -> AnalysisResult:
    """
    .bas / .cls / .frm ファイルから VBA ソースを読み込んで解析する。
    (ダミーテスト用のフォールバック)
    """
    result = AnalysisResult(filename=os.path.basename(directory))
    dir_path = Path(directory)

    for ext, mod_type in [('.bas', 'Module'), ('.cls', 'Class'), ('.frm', 'UserForm')]:
        for f in sorted(dir_path.glob(f'*{ext}')):
            code = f.read_text(encoding='utf-8', errors='replace')
            mod_name = f.stem
            m = re.search(r'Attribute\s+VB_Name\s*=\s*"([^"]+)"', code)
            if m:
                mod_name = m.group(1)

            module = Module(
                name=mod_name,
                module_type=mod_type,
                source=code,
            )
            module.procedures = parse_procedures(module)
            result.modules.append(module)

    build_call_graph(result)
    return result


# ---------------------------------------------------------------------------
# 出力生成
# ---------------------------------------------------------------------------
def generate_modules_json(result: AnalysisResult) -> str:
    """モジュール一覧 JSON を生成する。"""
    data = []
    for mod in result.modules:
        data.append({
            "name": mod.name,
            "type": mod.module_type,
            "procedure_count": len(mod.procedures),
        })
    return json.dumps(data, indent=2, ensure_ascii=False)


def generate_procedures_json(result: AnalysisResult) -> str:
    """プロシージャ一覧 JSON を生成する。"""
    data = []
    for mod in result.modules:
        for proc in mod.procedures:
            data.append({
                "module": proc.module,
                "name": proc.name,
                "kind": proc.kind,
                "access": proc.access,
                "lines": f"{proc.start_line}-{proc.end_line}",
            })
    return json.dumps(data, indent=2, ensure_ascii=False)


def generate_mermaid(result: AnalysisResult) -> str:
    """Mermaid フローチャート（全体）を生成する。小規模プロジェクト用。"""
    lines = ["```mermaid", "graph TD"]
    for mod in result.modules:
        safe_mod = mod.name.replace(" ", "_")
        lines.append(f"  subgraph {safe_mod}[\"{mod.name} ({mod.module_type})\"]")
        for proc in mod.procedures:
            node_id = f"{safe_mod}__{proc.name}"
            label = f"{mod.name}.{proc.name}"
            icon = "🔵" if proc.kind.lower() == "sub" else "🟢" if proc.kind.lower() == "function" else "🟡"
            lines.append(f"    {node_id}[\"{icon} {label}\"]")
        lines.append("  end")
    for edge in result.edges:
        caller_parts = edge.caller.split('.')
        callee_parts = edge.callee.split('.')
        caller_id = f"{caller_parts[0].replace(' ', '_')}__{caller_parts[1]}"
        callee_id = f"{callee_parts[0].replace(' ', '_')}__{callee_parts[1]}"
        if edge.call_type == "qualified":
            lines.append(f"  {caller_id} ==>|qualified| {callee_id}")
        else:
            lines.append(f"  {caller_id} --> {callee_id}")
    lines.append("```")
    return "\n".join(lines)


def generate_mermaid_summary(result: AnalysisResult) -> str:
    """モジュール間の呼び出し関係サマリ図（Mermaid）を生成する。大規模プロジェクトでも読める。"""
    lines = ["```mermaid", "graph LR"]
    # Module nodes
    for mod in result.modules:
        safe = mod.name.replace(" ", "_")
        proc_count = len(mod.procedures)
        type_icon = {"Module": "📦", "Class": "🏗️", "UserForm": "📋"}.get(mod.module_type, "📄")
        lines.append(f"  {safe}[\"{type_icon} {mod.name}<br/>{proc_count} procs\"]")
    # Module-level edges with call count
    mod_edges = {}
    for edge in result.edges:
        src_mod = edge.caller.split('.')[0]
        dst_mod = edge.callee.split('.')[0]
        if src_mod != dst_mod:
            key = (src_mod, dst_mod)
            mod_edges[key] = mod_edges.get(key, 0) + 1
    for (src, dst), count in sorted(mod_edges.items()):
        safe_src = src.replace(" ", "_")
        safe_dst = dst.replace(" ", "_")
        lines.append(f"  {safe_src} -->|{count} calls| {safe_dst}")
    lines.append("```")
    return "\n".join(lines)


def generate_html_report(result: AnalysisResult) -> str:
    """インタラクティブな HTML レポートを生成する。Mermaid CDN で描画。"""
    base = Path(result.filename).stem
    # Build summary mermaid (without markdown fences)
    summary_mermaid = generate_mermaid_summary(result)
    summary_mermaid = summary_mermaid.replace("```mermaid\n", "").replace("\n```", "")

    # Per-module sections
    module_sections = []
    for mod in result.modules:
        if not mod.procedures:
            continue
        proc_rows = ""
        for p in mod.procedures:
            icon = "🔵" if p.kind.lower() == "sub" else "🟢" if p.kind.lower() == "function" else "🟡"
            proc_rows += f"<tr><td>{icon} {p.name}</td><td>{p.kind}</td><td>{p.access}</td><td>L{p.start_line}-{p.end_line}</td></tr>\n"
        module_sections.append({
            "name": mod.name,
            "type": mod.module_type,
            "proc_count": len(mod.procedures),
            "proc_rows": proc_rows,
        })

    # Build module detail HTML
    module_html = ""
    for i, ms in enumerate(module_sections):
        type_icon = {"Module": "📦", "Class": "🏗️", "UserForm": "📋"}.get(ms["type"], "📄")
        module_html += f'''
    <div class="module-card">
      <div class="module-header" onclick="toggleSection('mod-{i}')">
        <h3>{type_icon} {ms["name"]} <span class="badge">{ms["type"]}</span> <span class="badge count">{ms["proc_count"]} procs</span></h3>
        <span class="toggle" id="toggle-mod-{i}">▶</span>
      </div>
      <div class="module-body" id="mod-{i}" style="display:none">
        <table class="proc-table">
          <thead><tr><th>名前</th><th>種別</th><th>アクセス</th><th>行範囲</th></tr></thead>
          <tbody>{ms["proc_rows"]}</tbody>
        </table>
      </div>
    </div>\n'''

    # Warnings HTML
    warnings_html = ""
    if result.warnings:
        warnings_html = '<div class="warnings"><h3>⚠ 解析警告</h3><ul>'
        for w in result.warnings:
            warnings_html += f"<li>{w}</li>\n"
        warnings_html += "</ul></div>"

    # Stats
    total_mods = len(result.modules)
    total_procs = sum(len(m.procedures) for m in result.modules)
    total_edges = len(result.edges)

    html = f'''<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>VBA構造解析 — {base}</title>
  <script src="https://cdn.jsdelivr.net/npm/mermaid@11/dist/mermaid.min.js"></script>
  <style>
    * {{ margin: 0; padding: 0; box-sizing: border-box; }}
    body {{ font-family: "Segoe UI", "Meiryo", sans-serif; background: #0f0f23; color: #cdd6f4; padding: 24px; }}
    h1 {{ color: #89b4fa; font-size: 28px; margin-bottom: 4px; }}
    h2 {{ color: #a6adc8; font-size: 18px; margin: 24px 0 12px; border-bottom: 1px solid #313244; padding-bottom: 8px; }}
    h3 {{ color: #cdd6f4; font-size: 16px; margin: 0; }}
    h4 {{ color: #a6adc8; font-size: 14px; margin: 16px 0 8px; }}
    .stats {{ display: flex; gap: 16px; margin: 16px 0 24px; flex-wrap: wrap; }}
    .stat-card {{ background: #1e1e2e; border: 1px solid #313244; border-radius: 12px; padding: 16px 24px; min-width: 140px; }}
    .stat-card .number {{ font-size: 32px; font-weight: bold; color: #89b4fa; }}
    .stat-card .label {{ font-size: 13px; color: #6c7086; margin-top: 4px; }}
    .summary-section {{ background: #1e1e2e; border: 1px solid #313244; border-radius: 12px; padding: 24px; margin-bottom: 24px; overflow-x: auto; }}
    .module-card {{ background: #1e1e2e; border: 1px solid #313244; border-radius: 12px; margin-bottom: 8px; overflow: hidden; }}
    .module-header {{ display: flex; justify-content: space-between; align-items: center; padding: 14px 20px; cursor: pointer; transition: background 0.2s; }}
    .module-header:hover {{ background: #181825; }}
    .module-body {{ padding: 0 20px 20px; }}
    .badge {{ font-size: 11px; background: #313244; color: #a6adc8; padding: 2px 10px; border-radius: 99px; margin-left: 8px; font-weight: normal; }}
    .badge.count {{ background: #89b4fa22; color: #89b4fa; }}
    .toggle {{ font-size: 14px; color: #6c7086; transition: transform 0.2s; }}
    .proc-table {{ width: 100%; border-collapse: collapse; margin-bottom: 12px; font-size: 13px; }}
    .proc-table th {{ text-align: left; padding: 8px 12px; background: #181825; color: #a6adc8; border-bottom: 1px solid #313244; }}
    .proc-table td {{ padding: 6px 12px; border-bottom: 1px solid #181825; }}
    .warnings {{ background: #f9e2af11; border: 1px solid #f9e2af33; border-radius: 12px; padding: 16px 20px; margin-top: 24px; }}
    .warnings h3 {{ color: #f9e2af; margin-bottom: 8px; }}
    .warnings li {{ font-size: 13px; color: #f9e2af; margin: 4px 0; list-style: none; }}
    .warnings li::before {{ content: "⚠ "; }}
    .mermaid {{ background: #181825; border-radius: 8px; padding: 16px; margin: 8px 0; overflow: auto; }}
    .mermaid svg {{ display: block; width: max-content !important; max-width: none !important; height: auto; }}
    .subtitle {{ color: #6c7086; font-size: 14px; margin-bottom: 20px; }}
  </style>
</head>
<body>
  <h1>📊 VBA構造解析レポート</h1>
  <p class="subtitle">{base}</p>

  <div class="stats">
    <div class="stat-card"><div class="number">{total_mods}</div><div class="label">モジュール</div></div>
    <div class="stat-card"><div class="number">{total_procs}</div><div class="label">プロシージャ</div></div>
    <div class="stat-card"><div class="number">{total_edges}</div><div class="label">呼び出し関係</div></div>
    <div class="stat-card"><div class="number">{len(result.warnings)}</div><div class="label">警告</div></div>
  </div>

  <h2>モジュール間 呼び出し関係（サマリ）</h2>
  <div class="summary-section">
    <div class="mermaid">{summary_mermaid}</div>
  </div>

  <h2>モジュール詳細</h2>
  {module_html}

  {warnings_html}

  <script>
    mermaid.initialize({{
      startOnLoad: true,
      theme: "dark",
      securityLevel: "loose",
      maxTextSize: 2000000,
      maxEdges: 50000
    }});
    function toggleSection(id) {{
      var el = document.getElementById(id);
      var toggle = document.getElementById("toggle-" + id);
      if (el.style.display === "none") {{
        el.style.display = "block";
        toggle.textContent = "▼";
        // Re-render mermaid in newly visible section
        el.querySelectorAll(".mermaid:not([data-processed])").forEach(function(m) {{
          mermaid.run({{ nodes: [m] }});
        }});
      }} else {{
        el.style.display = "none";
        toggle.textContent = "▶";
      }}
    }}
  </script>
</body>
</html>'''
    return html


def generate_warnings_log(result: AnalysisResult) -> str:
    """警告ログを生成する。"""
    if not result.warnings:
        return "解析警告なし\n"
    return "\n".join(result.warnings) + "\n"


def save_outputs(result: AnalysisResult, output_dir: str) -> list:
    """解析結果をファイルに保存し、保存したファイルパスのリストを返す。"""
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)
    base = Path(result.filename).stem
    saved = []

    # Modules JSON
    p = out / f"{base}_modules.json"
    p.write_text(generate_modules_json(result), encoding='utf-8')
    saved.append(str(p))

    # Procedures JSON
    p = out / f"{base}_procedures.json"
    p.write_text(generate_procedures_json(result), encoding='utf-8')
    saved.append(str(p))

    # HTML Report (main output for large projects)
    p = out / f"{base}_report.html"
    p.write_text(generate_html_report(result), encoding='utf-8')
    saved.append(str(p))

    # Module summary Mermaid (always small and readable)
    p = out / f"{base}_summary.md"
    content = f"# {base} — モジュール間呼び出し関係\n\n{generate_mermaid_summary(result)}\n"
    p.write_text(content, encoding='utf-8')
    saved.append(str(p))

    # Warnings
    if result.warnings:
        p = out / f"{base}_warnings.log"
        p.write_text(generate_warnings_log(result), encoding='utf-8')
        saved.append(str(p))

    return saved


def namespace_result(result: AnalysisResult, namespace: str) -> AnalysisResult:
    """モジュール/プロシージャ名に namespace を付与して衝突を回避する。"""
    if not namespace:
        return result

    ns = namespace.replace(".", "_")
    mod_map = {}

    for mod in result.modules:
        old_name = mod.name
        new_name = f"{ns}::{old_name}"
        mod_map[old_name] = new_name
        mod.name = new_name
        for proc in mod.procedures:
            proc.module = new_name

    def _rewrite_fqn(fqn: str) -> str:
        if "." not in fqn:
            return fqn
        mod_name, proc_name = fqn.split(".", 1)
        mod_name = mod_map.get(mod_name, mod_name)
        return f"{mod_name}.{proc_name}"

    for edge in result.edges:
        edge.caller = _rewrite_fqn(edge.caller)
        edge.callee = _rewrite_fqn(edge.callee)

    rewritten = []
    for w in result.warnings:
        m = re.match(r"^\[([^\]]+)\](.*)$", w)
        if not m:
            rewritten.append(w)
            continue
        rewritten.append(f"[{_rewrite_fqn(m.group(1))}]{m.group(2)}")
    result.warnings = rewritten

    return result


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------
class VBAGraphApp:
    """メインアプリケーション GUI"""

    BG_COLOR = "#1e1e2e"
    FG_COLOR = "#cdd6f4"
    ACCENT = "#89b4fa"
    ACCENT_HOVER = "#74c7ec"
    SURFACE = "#313244"
    SURFACE2 = "#45475a"
    GREEN = "#a6e3a1"
    RED = "#f38ba8"
    YELLOW = "#f9e2af"
    TEXT_BG = "#181825"

    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("960x720")
        self.root.minsize(800, 600)
        self.root.configure(bg=self.BG_COLOR)

        # Style
        self.style = ttk.Style()
        self.style.theme_use("clam")
        self._configure_styles()

        self._build_ui()

        # DnD
        if TkDnD_AVAILABLE:
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind('<<Drop>>', self._on_drop)

    def _configure_styles(self):
        s = self.style
        s.configure(".", background=self.BG_COLOR, foreground=self.FG_COLOR,
                     font=("Segoe UI", 10))
        s.configure("TFrame", background=self.BG_COLOR)
        s.configure("TLabel", background=self.BG_COLOR, foreground=self.FG_COLOR,
                     font=("Segoe UI", 10))
        s.configure("Title.TLabel", font=("Meiryo UI", 18, "bold"),
                     foreground=self.ACCENT, background=self.BG_COLOR)
        s.configure("Subtitle.TLabel", font=("Meiryo UI", 11),
                     foreground=self.FG_COLOR, background=self.BG_COLOR)
        s.configure("Accent.TButton", font=("Segoe UI", 11, "bold"),
                     foreground="#1e1e2e", background=self.ACCENT,
                     padding=(16, 8))
        s.map("Accent.TButton",
              background=[("active", self.ACCENT_HOVER), ("pressed", self.ACCENT_HOVER)])
        s.configure("TButton", font=("Segoe UI", 10),
                     foreground=self.FG_COLOR, background=self.SURFACE,
                     padding=(12, 6))
        s.map("TButton",
              background=[("active", self.SURFACE2)])
        s.configure("Drop.TFrame", background=self.SURFACE, relief="flat")
        s.configure("Status.TLabel", font=("Segoe UI", 9),
                     foreground=self.YELLOW, background=self.BG_COLOR)
        s.configure("TNotebook", background=self.BG_COLOR)
        s.configure("TNotebook.Tab", font=("Segoe UI", 10),
                     background=self.SURFACE, foreground=self.FG_COLOR,
                     padding=(12, 6))
        s.map("TNotebook.Tab",
              background=[("selected", self.ACCENT)],
              foreground=[("selected", "#1e1e2e")])

    def _build_ui(self):
        # Header
        header = ttk.Frame(self.root, padding=(20, 16, 20, 0))
        header.pack(fill=tk.X)
        ttk.Label(header, text=f"📊 {APP_TITLE}", style="Title.TLabel").pack(anchor=tk.W)
        ttk.Label(header, text=".xlsm ファイルの VBA マクロ構造を解析し、コールグラフを生成します",
                  style="Subtitle.TLabel").pack(anchor=tk.W, pady=(2, 0))

        # Drop zone
        drop_frame = ttk.Frame(self.root, padding=(20, 12))
        drop_frame.pack(fill=tk.X)

        self.drop_zone = tk.Frame(
            drop_frame, bg=self.SURFACE, highlightbackground=self.ACCENT,
            highlightthickness=2, cursor="hand2", height=100,
        )
        self.drop_zone.pack(fill=tk.X)
        self.drop_zone.pack_propagate(False)

        dnd_text = "📁 ここに .xlsm ファイルをドラッグ＆ドロップ" if TkDnD_AVAILABLE else "📁 下のボタンでファイルを選択"
        self.drop_label = tk.Label(
            self.drop_zone, text=dnd_text,
            bg=self.SURFACE, fg=self.FG_COLOR,
            font=("Segoe UI", 12), cursor="hand2",
        )
        self.drop_label.pack(expand=True)
        self.drop_zone.bind("<Button-1>", lambda e: self._browse_file())
        self.drop_label.bind("<Button-1>", lambda e: self._browse_file())

        # Button bar
        btn_frame = ttk.Frame(self.root, padding=(20, 4))
        btn_frame.pack(fill=tk.X)

        self.btn_browse = ttk.Button(
            btn_frame, text="📂 ファイル選択",
            command=self._browse_file,
        )
        self.btn_browse.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_analyze = ttk.Button(
            btn_frame, text="▶ 解析実行",
            style="Accent.TButton",
            command=self._run_analysis,
            state=tk.DISABLED,
        )
        self.btn_analyze.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_save = ttk.Button(
            btn_frame, text="💾 結果を保存",
            command=self._save_results,
            state=tk.DISABLED,
        )
        self.btn_save.pack(side=tk.LEFT)

        # Status
        self.status_var = tk.StringVar(value="ファイルを選択してください")
        ttk.Label(btn_frame, textvariable=self.status_var,
                  style="Status.TLabel").pack(side=tk.RIGHT)

        # Notebook (tabs)
        self.notebook = ttk.Notebook(self.root, padding=0)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=20, pady=(8, 20))

        # Tab: Modules
        tab_modules = ttk.Frame(self.notebook)
        self.notebook.add(tab_modules, text="  モジュール一覧  ")
        self.txt_modules = scrolledtext.ScrolledText(
            tab_modules, wrap=tk.WORD, font=("Consolas", 10),
            bg=self.TEXT_BG, fg=self.FG_COLOR,
            insertbackground=self.FG_COLOR,
            selectbackground=self.ACCENT, selectforeground="#1e1e2e",
            relief="flat", borderwidth=0, padx=12, pady=8,
        )
        self.txt_modules.pack(fill=tk.BOTH, expand=True)

        # Tab: Procedures
        tab_procs = ttk.Frame(self.notebook)
        self.notebook.add(tab_procs, text="  プロシージャ一覧  ")
        self.txt_procs = scrolledtext.ScrolledText(
            tab_procs, wrap=tk.WORD, font=("Consolas", 10),
            bg=self.TEXT_BG, fg=self.FG_COLOR,
            insertbackground=self.FG_COLOR,
            selectbackground=self.ACCENT, selectforeground="#1e1e2e",
            relief="flat", borderwidth=0, padx=12, pady=8,
        )
        self.txt_procs.pack(fill=tk.BOTH, expand=True)

        # Tab: Mermaid
        tab_mermaid = ttk.Frame(self.notebook)
        self.notebook.add(tab_mermaid, text="  Mermaid サマリ  ")
        self.txt_mermaid = scrolledtext.ScrolledText(
            tab_mermaid, wrap=tk.WORD, font=("Consolas", 10),
            bg=self.TEXT_BG, fg=self.FG_COLOR,
            insertbackground=self.FG_COLOR,
            selectbackground=self.ACCENT, selectforeground="#1e1e2e",
            relief="flat", borderwidth=0, padx=12, pady=8,
        )
        self.txt_mermaid.pack(fill=tk.BOTH, expand=True)

        # Tab: Warnings
        tab_warnings = ttk.Frame(self.notebook)
        self.notebook.add(tab_warnings, text="  警告ログ  ")
        self.txt_warnings = scrolledtext.ScrolledText(
            tab_warnings, wrap=tk.WORD, font=("Consolas", 10),
            bg=self.TEXT_BG, fg=self.YELLOW,
            insertbackground=self.FG_COLOR,
            selectbackground=self.ACCENT, selectforeground="#1e1e2e",
            relief="flat", borderwidth=0, padx=12, pady=8,
        )
        self.txt_warnings.pack(fill=tk.BOTH, expand=True)

        # State
        self.selected_files = []
        self.last_result = None

    # --- File selection ---
    def _browse_file(self):
        paths = filedialog.askopenfilenames(
            title="xlsm ファイルを選択",
            filetypes=[
                ("Excel マクロ", "*.xlsm"),
                ("VBA ソースフォルダ", "*.bas *.cls *.frm"),
                ("すべて", "*.*"),
            ],
        )
        if paths:
            self._set_files(list(paths))

    def _on_drop(self, event):
        """tkinterdnd2 ドロップイベント"""
        raw = event.data
        # Parse DnD data (may contain {path with spaces})
        files = []
        if '{' in raw:
            import re as re2
            files = re2.findall(r'\{([^}]+)\}', raw)
        else:
            files = raw.split()
        # Filter to .xlsm
        valid = [f for f in files if f.lower().endswith('.xlsm')]
        if not valid:
            self.status_var.set("⚠ .xlsm ファイルのみ対応しています")
            return
        self._set_files(valid)

    def _set_files(self, paths: list):
        self.selected_files = paths
        names = ', '.join(os.path.basename(p) for p in paths)
        self.drop_label.config(text=f"📄 {names}")
        self.btn_analyze.config(state=tk.NORMAL)
        self.status_var.set(f"{len(paths)} ファイル選択済み — [解析実行] を押してください")

    # --- Analysis ---
    def _run_analysis(self):
        if not self.selected_files:
            return

        self.status_var.set("⏳ 解析中...")
        self.root.update_idletasks()

        all_results = []
        multi_input = len(self.selected_files) > 1
        for fp in self.selected_files:
            if os.path.isdir(fp):
                r = extract_vba_from_source_files(fp)
            elif fp.lower().endswith('.xlsm'):
                r = extract_vba_from_xlsm(fp)
            else:
                # Try as VBA source directory parent
                r = extract_vba_from_source_files(os.path.dirname(fp))
            if multi_input:
                ns = Path(fp).stem if os.path.isfile(fp) else os.path.basename(os.path.normpath(fp))
                r = namespace_result(r, ns)
            all_results.append(r)

        # Merge results for display
        combined = AnalysisResult(
            filename=', '.join(r.filename for r in all_results),
        )
        for r in all_results:
            combined.modules.extend(r.modules)
            combined.edges.extend(r.edges)
            combined.warnings.extend(r.warnings)

        self.last_result = combined
        self._display_results(combined)

        total_mods = len(combined.modules)
        total_procs = sum(len(m.procedures) for m in combined.modules)
        total_edges = len(combined.edges)
        self.status_var.set(
            f"✅ 完了 — {total_mods} モジュール, {total_procs} プロシージャ, "
            f"{total_edges} 呼び出し関係, {len(combined.warnings)} 警告"
        )
        self.btn_save.config(state=tk.NORMAL)

    def _display_results(self, result: AnalysisResult):
        # Modules
        self.txt_modules.delete("1.0", tk.END)
        self.txt_modules.insert(tk.END, generate_modules_json(result))

        # Procedures
        self.txt_procs.delete("1.0", tk.END)
        self.txt_procs.insert(tk.END, generate_procedures_json(result))

        # Mermaid
        self.txt_mermaid.delete("1.0", tk.END)
        self.txt_mermaid.insert(tk.END, generate_mermaid_summary(result))

        # Warnings
        self.txt_warnings.delete("1.0", tk.END)
        self.txt_warnings.insert(tk.END, generate_warnings_log(result))

    # --- Save ---
    def _save_results(self):
        if not self.last_result:
            return

        out_dir = filedialog.askdirectory(title="保存先フォルダを選択")
        if not out_dir:
            return

        saved = save_outputs(self.last_result, out_dir)
        self.status_var.set(f"💾 {len(saved)} ファイルを保存しました")
        messagebox.showinfo(
            "保存完了",
            f"{len(saved)} ファイルを保存しました。",
        )


# ---------------------------------------------------------------------------
# CLI フォールバック（GUI なしで使いたい場合）
# ---------------------------------------------------------------------------
def run_cli(args):
    """コマンドライン実行"""
    import argparse
    parser = argparse.ArgumentParser(description=APP_TITLE)
    parser.add_argument("files", nargs="+", help=".xlsm ファイルのパス")
    parser.add_argument("--output-dir", "-o", default=".", help="出力ディレクトリ")
    parser.add_argument("--no-gui", action="store_true", help="GUI なしで実行")
    parsed = parser.parse_args(args)

    for fp in parsed.files:
        print(f"\n{'='*60}")
        print(f"解析中: {fp}")
        print('='*60)

        if os.path.isdir(fp):
            result = extract_vba_from_source_files(fp)
        else:
            result = extract_vba_from_xlsm(fp)

        saved = save_outputs(result, parsed.output_dir)
        for s in saved:
            print(f"  保存: {s}")

        if result.warnings:
            print(f"\n⚠ 警告 ({len(result.warnings)}):")
            for w in result.warnings:
                print(f"  {w}")


# ---------------------------------------------------------------------------
# エントリーポイント
# ---------------------------------------------------------------------------
def main():
    # If CLI args provided (besides script name), run in CLI mode
    if len(sys.argv) > 1 and ("--no-gui" in sys.argv or not sys.argv[1].startswith("-")):
        # Check if first arg looks like a file path
        if os.path.exists(sys.argv[1]) or "--no-gui" in sys.argv:
            run_cli(sys.argv[1:])
            return

    # GUI mode
    if TkDnD_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()

    app = VBAGraphApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
