#!/usr/bin/env python3
"""
vbaVisualizer.py のユニットテスト

VBA ソースコードの文字列をモック入力として渡し、
プロシージャ抽出・コールグラフ構築ロジックを検証する。
"""

import json
import sys
import os
import tempfile
import importlib.util
import unittest

# テスト対象のインポート
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_TARGET_PATH = os.path.join(_SCRIPT_DIR, "vbaVisualizer.py")
_SPEC = importlib.util.spec_from_file_location("vbaVisualizer_main", _TARGET_PATH)
_MOD = importlib.util.module_from_spec(_SPEC)
_SPEC.loader.exec_module(_MOD)

Module = _MOD.Module
Procedure = _MOD.Procedure
AnalysisResult = _MOD.AnalysisResult
CallEdge = _MOD.CallEdge
parse_procedures = _MOD.parse_procedures
build_call_graph = _MOD.build_call_graph
generate_modules_json = _MOD.generate_modules_json
generate_procedures_json = _MOD.generate_procedures_json
generate_mermaid = _MOD.generate_mermaid
generate_html_report = _MOD.generate_html_report
extract_vba_from_source_files = _MOD.extract_vba_from_source_files
save_outputs = _MOD.save_outputs


class TestParseProcedures(unittest.TestCase):
    """プロシージャ抽出のテスト"""

    def test_basic_sub(self):
        mod = Module(name="Mod1", module_type="Module", source="""
Public Sub Main()
    MsgBox "Hello"
End Sub
""")
        procs = parse_procedures(mod)
        self.assertEqual(len(procs), 1)
        self.assertEqual(procs[0].name, "Main")
        self.assertEqual(procs[0].kind, "Sub")
        self.assertEqual(procs[0].access, "Public")

    def test_basic_function(self):
        mod = Module(name="Mod1", module_type="Module", source="""
Public Function CalcTotal(a As Long, b As Long) As Long
    CalcTotal = a + b
End Function
""")
        procs = parse_procedures(mod)
        self.assertEqual(len(procs), 1)
        self.assertEqual(procs[0].name, "CalcTotal")
        self.assertEqual(procs[0].kind, "Function")

    def test_private_sub(self):
        mod = Module(name="Mod1", module_type="Module", source="""
Private Sub Helper()
    Debug.Print "helper"
End Sub
""")
        procs = parse_procedures(mod)
        self.assertEqual(len(procs), 1)
        self.assertEqual(procs[0].access, "Private")

    def test_multiple_procedures(self):
        mod = Module(name="Mod1", module_type="Module", source="""
Public Sub ProcA()
    ' body a
End Sub

Private Function ProcB() As String
    ProcB = "hello"
End Function

Public Sub ProcC()
    ' body c
End Sub
""")
        procs = parse_procedures(mod)
        self.assertEqual(len(procs), 3)
        names = [p.name for p in procs]
        self.assertEqual(names, ["ProcA", "ProcB", "ProcC"])

    def test_property_get(self):
        mod = Module(name="cls1", module_type="Class", source="""
Public Property Get Name() As String
    Name = m_name
End Property
""")
        procs = parse_procedures(mod)
        self.assertEqual(len(procs), 1)
        self.assertIn("Property", procs[0].kind)

    def test_no_access_modifier(self):
        """アクセス修飾子なし → Public として扱う"""
        mod = Module(name="Mod1", module_type="Module", source="""
Sub NoModifier()
    ' body
End Sub
""")
        procs = parse_procedures(mod)
        self.assertEqual(len(procs), 1)
        self.assertEqual(procs[0].access, "Public")  # default

    def test_static_sub(self):
        mod = Module(name="Mod1", module_type="Module", source="""
Private Static Sub StaticProc()
    Static count As Long
    count = count + 1
End Sub
""")
        procs = parse_procedures(mod)
        self.assertEqual(len(procs), 1)
        self.assertEqual(procs[0].name, "StaticProc")


class TestBuildCallGraph(unittest.TestCase):
    """コールグラフ構築のテスト"""

    def _make_result_with_modules(self, modules_data):
        result = AnalysisResult(filename="test.xlsm")
        for name, mod_type, source in modules_data:
            mod = Module(name=name, module_type=mod_type, source=source)
            mod.procedures = parse_procedures(mod)
            result.modules.append(mod)
        build_call_graph(result)
        return result

    def test_explicit_call(self):
        """Call ProcName 形式"""
        result = self._make_result_with_modules([
            ("Mod1", "Module", """
Public Sub Main()
    Call Helper
End Sub

Public Sub Helper()
    Debug.Print "hi"
End Sub
"""),
        ])
        self.assertEqual(len(result.edges), 1)
        self.assertEqual(result.edges[0].caller, "Mod1.Main")
        self.assertEqual(result.edges[0].callee, "Mod1.Helper")

    def test_function_call_with_parens(self):
        """ProcName(...) 形式"""
        result = self._make_result_with_modules([
            ("Mod1", "Module", """
Public Sub Main()
    Dim x As Long
    x = CalcTotal(10, 20)
End Sub

Public Function CalcTotal(a As Long, b As Long) As Long
    CalcTotal = a + b
End Function
"""),
        ])
        edges = [(e.caller, e.callee) for e in result.edges]
        self.assertIn(("Mod1.Main", "Mod1.CalcTotal"), edges)

    def test_cross_module_call(self):
        """モジュール間呼び出し"""
        result = self._make_result_with_modules([
            ("Mod1", "Module", """
Public Sub Main()
    Call Mod2.ReadData
End Sub
"""),
            ("Mod2", "Module", """
Public Sub ReadData()
    Debug.Print "reading"
End Sub
"""),
        ])
        edges = [(e.caller, e.callee) for e in result.edges]
        self.assertIn(("Mod1.Main", "Mod2.ReadData"), edges)

    def test_qualified_call(self):
        """Module.Proc 形式 (qualified)"""
        result = self._make_result_with_modules([
            ("Mod1", "Module", """
Public Sub Main()
    Mod2.Process
End Sub
"""),
            ("Mod2", "Module", """
Public Sub Process()
    Debug.Print "process"
End Sub
"""),
        ])
        qualified = [e for e in result.edges if e.call_type == "qualified"]
        self.assertTrue(len(qualified) >= 1)

    def test_builtin_excluded(self):
        """VBA 組み込み関数は除外される"""
        result = self._make_result_with_modules([
            ("Mod1", "Module", """
Public Sub Main()
    MsgBox "hello"
    Debug.Print Len("test")
    Dim x As Long
    x = Int(3.14)
End Sub
"""),
        ])
        # No edges should be created to built-in functions
        self.assertEqual(len(result.edges), 0)

    def test_dynamic_call_warning(self):
        """Application.Run は解析不能警告"""
        result = self._make_result_with_modules([
            ("Mod1", "Module", """
Public Sub Main()
    Application.Run "DynamicProc"
End Sub
"""),
        ])
        self.assertTrue(any("動的呼び出し" in w for w in result.warnings))

    def test_no_self_reference(self):
        """自己参照エッジは作らない"""
        result = self._make_result_with_modules([
            ("Mod1", "Module", """
Public Function Factorial(n As Long) As Long
    If n <= 1 Then
        Factorial = 1
    Else
        Factorial = n * Factorial(n - 1)
    End If
End Function
"""),
        ])
        # Recursive call to self should NOT create an edge
        self_edges = [e for e in result.edges if e.caller == e.callee]
        self.assertEqual(len(self_edges), 0)

    def test_same_name_different_modules(self):
        """同名プロシージャが複数モジュールにある場合"""
        result = self._make_result_with_modules([
            ("Mod1", "Module", """
Public Sub Init()
    Call Process
End Sub

Public Sub Process()
    Debug.Print "mod1 process"
End Sub
"""),
            ("Mod2", "Module", """
Public Sub Process()
    Debug.Print "mod2 process"
End Sub
"""),
        ])
        # Should resolve to same-module Process (Mod1.Process)
        edges = [(e.caller, e.callee) for e in result.edges]
        self.assertIn(("Mod1.Init", "Mod1.Process"), edges)


class TestOutputGeneration(unittest.TestCase):
    """出力生成のテスト"""

    def _make_sample_result(self):
        result = AnalysisResult(filename="test.xlsm")
        mod1 = Module(name="Module1", module_type="Module", source="")
        mod1.procedures = [
            Procedure(name="Main", module="Module1", kind="Sub",
                      access="Public", start_line=1, end_line=5),
            Procedure(name="CalcTotal", module="Module1", kind="Function",
                      access="Public", start_line=7, end_line=10),
        ]
        mod2 = Module(name="Module2", module_type="Module", source="")
        mod2.procedures = [
            Procedure(name="ReadData", module="Module2", kind="Sub",
                      access="Public", start_line=1, end_line=8),
        ]
        result.modules = [mod1, mod2]
        result.edges = [
            CallEdge(caller="Module1.Main", callee="Module1.CalcTotal", call_type="direct"),
            CallEdge(caller="Module1.Main", callee="Module2.ReadData", call_type="qualified"),
        ]
        result.warnings = ["[Module1.Main] 行3: 動的呼び出し検出 'Application.Run' — 解析不能"]
        return result

    def test_modules_json(self):
        result = self._make_sample_result()
        output = generate_modules_json(result)
        data = json.loads(output)
        self.assertEqual(len(data), 2)
        self.assertEqual(data[0]["name"], "Module1")
        self.assertEqual(data[0]["procedure_count"], 2)
        self.assertEqual(data[1]["name"], "Module2")

    def test_procedures_json(self):
        result = self._make_sample_result()
        output = generate_procedures_json(result)
        data = json.loads(output)
        self.assertEqual(len(data), 3)
        self.assertEqual(data[0]["module"], "Module1")
        self.assertEqual(data[0]["name"], "Main")

    def test_mermaid_output(self):
        result = self._make_sample_result()
        output = generate_mermaid(result)
        self.assertIn("graph TD", output)
        self.assertIn("subgraph Module1", output)
        self.assertIn("subgraph Module2", output)
        self.assertIn("Module1__Main", output)
        self.assertIn("Module2__ReadData", output)
        self.assertIn("-->", output)
        self.assertIn("==>", output)

    def test_mermaid_has_icons(self):
        result = self._make_sample_result()
        output = generate_mermaid(result)
        self.assertIn("🔵", output)  # Sub
        self.assertIn("🟢", output)  # Function

    def test_html_report_has_summary(self):
        result = self._make_sample_result()
        output = generate_html_report(result)
        self.assertIn("モジュール間 呼び出し関係（サマリ）", output)
        self.assertIn("Module1", output)
        self.assertIn("Module2", output)
        self.assertNotIn("プロシージャ間 呼び出し関係（全体）", output)
        self.assertNotIn("注目プロシージャ 部分グラフ", output)

    def test_save_outputs_files(self):
        result = self._make_sample_result()
        with tempfile.TemporaryDirectory() as tmp:
            saved = save_outputs(result, tmp)
            names = {os.path.basename(p) for p in saved}
            self.assertIn("test_modules.json", names)
            self.assertIn("test_procedures.json", names)
            self.assertIn("test_report.html", names)
            self.assertIn("test_summary.md", names)
            self.assertNotIn("test_callgraph.md", names)
            self.assertFalse(any(n.startswith("test_proc_") and n.endswith(".md") for n in names))
            self.assertNotIn("test_proc_nodes.csv", names)
            self.assertNotIn("test_proc_edges.csv", names)


class TestSourceFileExtraction(unittest.TestCase):
    """VBA ソースファイルからの抽出テスト"""

    def test_extract_from_bas_files(self):
        """create_test_vbaVisualizer.py で生成される .bas/.cls を解析する"""
        vba_dir = os.path.join(os.path.dirname(__file__), "vba_source")
        if not os.path.exists(vba_dir):
            # VBA ソースを生成
            from create_test_vbaVisualizer import VBA_MODULES
            os.makedirs(vba_dir, exist_ok=True)
            for name, info in VBA_MODULES.items():
                ext = ".bas" if info["type"] == "Module" else ".cls"
                with open(os.path.join(vba_dir, f"{name}{ext}"), "w", encoding="utf-8") as f:
                    f.write(info["code"])

        result = extract_vba_from_source_files(vba_dir)

        # Check modules
        self.assertTrue(len(result.modules) >= 3)
        mod_names = [m.name for m in result.modules]
        self.assertIn("Module1", mod_names)
        self.assertIn("Module2", mod_names)
        self.assertIn("clsLogger", mod_names)

        # Check procedures
        total_procs = sum(len(m.procedures) for m in result.modules)
        self.assertTrue(total_procs >= 10)

        # Check edges
        self.assertTrue(len(result.edges) > 0)

        # Check dynamic call warning
        self.assertTrue(any("動的呼び出し" in w for w in result.warnings))

        # Print summary for visual verification
        print(f"\n{'='*60}")
        print(f"テスト結果サマリ")
        print(f"{'='*60}")
        print(f"モジュール数: {len(result.modules)}")
        for m in result.modules:
            print(f"  [MOD] {m.name} ({m.module_type})")
            for p in m.procedures:
                print(f"      {'[SUB]' if p.kind == 'Sub' else '[FUNC]'} {p.access} {p.kind} {p.name} [L{p.start_line}-{p.end_line}]")
        print(f"\n呼び出し関係 ({len(result.edges)}):")
        for e in result.edges:
            arrow = "==>" if e.call_type == "qualified" else "-->"
            print(f"  {e.caller} {arrow} {e.callee}")
        print(f"\n警告 ({len(result.warnings)}):")
        for w in result.warnings:
            safe_w = w.encode("cp932", errors="replace").decode("cp932")
            print(f"  [WARN] {safe_w}")


if __name__ == "__main__":
    unittest.main(verbosity=2)
