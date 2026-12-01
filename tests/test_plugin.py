"""Unittest suite for the zhidian-workbench Hermes plugin."""

from __future__ import annotations

import http.server
import importlib.util
import json
import os
import stat
import sys
import tempfile
import threading
import types
import unittest
import zipfile
from pathlib import Path
from unittest import mock

PLUGIN_DIR = Path(__file__).resolve().parent.parent


def _load_plugin():
    pkg_name = "zhidian_workbench_testpkg"
    for k in [m for m in sys.modules if m == pkg_name or m.startswith(pkg_name + ".")]:
        del sys.modules[k]
    spec = importlib.util.spec_from_file_location(pkg_name, str(PLUGIN_DIR / "__init__.py"), submodule_search_locations=[str(PLUGIN_DIR)])
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    mod.__path__ = [str(PLUGIN_DIR)]
    sys.modules[pkg_name] = mod
    spec.loader.exec_module(mod)
    return mod


_XML_HDR = '<?xml version="1.0" encoding="UTF-8"?>'
_NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
_REL_WS = f"{_NS_R}/worksheet"


def _make_docx(path: Path, paragraphs: list[str]) -> None:
    body = "".join(f"<w:p><w:r><w:t>{t}</w:t></w:r></w:p>" for t in paragraphs)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", f'{_XML_HDR}<w:document xmlns:w="{_NS_W}"><w:body>{body}</w:body></w:document>')


def _make_xlsx(path: Path) -> None:
    sh = ["Item", "Revenue", "Notes", "Alpha", "Spike", "Refund", "ErrRow", "OK"]
    ss = f'{_XML_HDR}<sst xmlns="{_NS_S}" count="{len(sh)}">' + "".join(f"<si><t>{s}</t></si>" for s in sh) + "</sst>"
    wb = f'{_XML_HDR}<workbook xmlns="{_NS_S}" xmlns:r="{_NS_R}"><sheets><sheet name="Q4Ledger" sheetId="1" r:id="rId1"/></sheets></workbook>'
    rels = f'{_XML_HDR}<Relationships xmlns="{_NS_PKG}"><Relationship Id="rId1" Type="{_REL_WS}" Target="worksheets/sheet1.xml"/></Relationships>'
    rows = ['<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>']
    for i, v in enumerate((100, 100, 102, 98, 101, 99, 103, 97, 100, 101, 99), 2):
        rows.append(f'<row r="{i}"><c r="A{i}" t="inlineStr"><is><t>{"Alpha" if i <= 3 else f"Row{i}"}</t></is></c><c r="B{i}"><v>{v}</v></c><c r="C{i}" t="s"><v>7</v></c></row>')
    rows += [
        '<row r="13"><c r="A13" t="s"><v>3</v></c><c r="B13"><f>SUM(B2:B12)</f><v>1100</v></c><c r="C13" t="s"><v>7</v></c></row>',
        '<row r="14"><c r="A14" t="s"><v>4</v></c><c r="B14"><v>99999</v></c><c r="C14" t="s"><v>7</v></c></row>',
        '<row r="15"><c r="A15" t="s"><v>5</v></c><c r="B15"><v>-50</v></c><c r="C15" t="s"><v>7</v></c></row>',
        '<row r="16"><c r="A16" t="s"><v>6</v></c><c r="B16" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="C16" t="s"><v>7</v></c></row>',
    ]
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for k, v in (("xl/workbook.xml", wb), ("xl/_rels/workbook.xml.rels", rels), ("xl/sharedStrings.xml", ss), ("xl/worksheets/sheet1.xml", f'{_XML_HDR}<worksheet xmlns="{_NS_S}"><sheetData>{"".join(rows)}</sheetData></worksheet>')):
            zf.writestr(k, v)


class RecordingContext:
    def __init__(self, config: dict | None = None) -> None:
        self._config, self.tools, self.hooks, self.middleware = dict(config or {}), {}, [], []
    def get_config(self, key: str, default=None): return self._config.get(key, default)
    def register_tool(self, name: str, toolset: str, schema: dict, handler, **kwargs):
        self.tools[name] = {"name": name, "toolset": toolset, "schema": schema, "handler": handler, "kwargs": kwargs}
    def register_hook(self, hook_name: str, callback, **kwargs): self.hooks.append(hook_name)
    def register_middleware(self, kind: str, callback): self.middleware.append(kind)


class TestZhiDianWorkbenchPlugin(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None: cls.pkg = _load_plugin()

    def test_register_matches_plugin_yaml_capabilities(self) -> None:
        manifest = (PLUGIN_DIR / "plugin.yaml").read_text(encoding="utf-8")
        exp = {"zhidian_diff_compare", "zhidian_sheet_inspect", "zhidian_organize_plan", "zhidian_desktop_bridge"}
        for n in exp: self.assertIn(f"- {n}", manifest)
        for line in ("manifest_version: 2", "api_version: 1", 'requires_hermes: ">=0.21.5"', "python_dependencies: []"):
            self.assertIn(line, manifest)
        ctx = RecordingContext(); self.pkg.register(ctx)
        self.assertEqual((set(ctx.tools), ctx.hooks, ctx.middleware), (exp, [], []))
        for n, e in ctx.tools.items():
            self.assertEqual(e["schema"]["name"], n)
            self.assertIsInstance(e["schema"]["parameters"], dict)

    def test_diff_compare_docx_risk_flags_and_xxe_refusal(self) -> None:
        with tempfile.TemporaryDirectory() as ws:
            wp = Path(ws)
            _make_docx(wp / "v1.docx", ["Services: quarterly reports.", "Fees: $50,000 USD within 30 days.", "Liability capped at 100%."])
            _make_docx(wp / "v2.docx", ["Services: quarterly reports.", "Fees: $85,000 USD within 10 business days.", "Unlimited liability, indemnity, 15% penalty."])
            (wp / "good.txt").write_text("ok\n", encoding="utf-8")
            with zipfile.ZipFile(wp / "bad.docx", "w") as zf:
                zf.writestr("word/document.xml", '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY x "boom">]><w:document/>')
            ctx = RecordingContext({"workspace_root": ws}); self.pkg.register(ctx)
            fn = ctx.tools["zhidian_diff_compare"]["handler"]
            res = json.loads(fn({"left_path": "v1.docx", "right_path": "v2.docx"}))
            self.assertTrue(res["ok"] and res["read_only"])
            self.assertTrue({"amount_change", "percentage_change", "deadline_or_term", "indemnity_penalty_liability"} <= {f["category"] for f in res["risk_flags"]})
            xxe = json.loads(fn({"left_path": "bad.docx", "right_path": "good.txt"}))
            self.assertFalse(xxe["ok"]); self.assertIn("DOCTYPE", xxe["error"])

    def test_sheet_inspect_xlsx_and_csv(self) -> None:
        with tempfile.TemporaryDirectory() as ws:
            wp = Path(ws); _make_xlsx(wp / "ledger.xlsx")
            (wp / "metrics.csv").write_text("Region,Sales\nN,10\nS,12\nE,11\nW,10\nC,11\nOut,5000\n", encoding="utf-8")
            ctx = RecordingContext({"workspace_root": ws}); self.pkg.register(ctx)
            fn = ctx.tools["zhidian_sheet_inspect"]["handler"]
            xr = json.loads(fn({"path": "ledger.xlsx"}))
            self.assertTrue(xr["ok"]); sh = xr["sheets"][0]
            self.assertEqual((sh["name"], sh["formula_count"], sh["duplicate_row_count"]), ("Q4Ledger", 2, 1))
            self.assertTrue({"numeric_outlier", "unexpected_negative", "formula_error"} <= {a["type"] for a in sh["anomalies"]})
            self.assertEqual(json.loads(fn({"path": "metrics.csv"}))["sheets"][0]["numeric_columns"]["Sales"]["max"], 5000.0)

    def test_organize_plan_bilingual_collision_safe_and_read_only(self) -> None:
        with tempfile.TemporaryDirectory() as ws:
            wp = Path(ws)
            for fn in ("service_agreement.pdf", "q4_invoice.xlsx", "investor_pitch.pptx", "diagram.png", "demo.mp4", "helper.py", "bundle.zip", "weekly_summary.md", "mystery.xyz", "~$lock.docx"):
                (wp / fn).write_text("x", encoding="utf-8")
            (wp / "Documents & Reports").mkdir(); (wp / "Documents & Reports" / "weekly_summary.md").write_text("old", encoding="utf-8")
            before = sorted(p.relative_to(wp).as_posix() for p in wp.rglob("*"))
            ctx = RecordingContext({"workspace_root": ws, "locale": "en"}); self.pkg.register(ctx)
            fn = ctx.tools["zhidian_organize_plan"]["handler"]
            en = json.loads(fn({"directory": "."}))
            self.assertTrue(en["ok"] and en["dry_run"] and not en["executed"] and en["files_modified"] == 0 and en["summary"]["planned_files"] == 9)
            by = {m["source"]: m for m in en["proposed_moves"]}
            self.assertEqual((by["service_agreement.pdf"]["category"], by["weekly_summary.md"]["destination"]), ("Contracts & Legal", "Documents & Reports/weekly_summary (2).md"))
            zh = json.loads(fn({"directory": ".", "locale": "zh"}))
            self.assertEqual({m["source"]: m["category"] for m in zh["proposed_moves"]}["service_agreement.pdf"], "合同协议")
            self.assertEqual(before, sorted(p.relative_to(wp).as_posix() for p in wp.rglob("*")))

    def test_safety_traversal_nt_unc_symlink_size_and_file_safety(self) -> None:
        sm = sys.modules[f"{self.pkg.__name__}.safety"]
        with tempfile.TemporaryDirectory() as outer:
            op = Path(outer); wp = op / "workspace"; wp.mkdir()
            (wp / "ok.txt").write_text("safe\n", encoding="utf-8"); of = op / "outside.txt"; of.write_text("secret\n", encoding="utf-8")
            with self.assertRaises(sm.PathSafetyError): sm.validate_read_path(os.path.join(os.pardir, "outside.txt"), workspace_root=str(wp))
            for bad in ("\\\\.\\PhysicalDrive0", "\\\\?\\C:\\Windows\\win.ini", "\\??\\UNC\\evil.example\\share\\x", "\\\\evil.example\\share\\f.txt", "//evil.example/share/f.txt"):
                with mock.patch("os.path.realpath", side_effect=AssertionError("no realpath")):
                    with self.assertRaises(sm.PathSafetyError): sm.check_raw_path_safety(bad)
            r_ws, r_out = os.path.realpath(str(wp)), os.path.realpath(str(of))
            with mock.patch("os.path.realpath", side_effect=lambda p: r_out if str(p).endswith("escape.txt") else r_ws):
                with self.assertRaises(sm.PathSafetyError): sm.validate_read_path("escape.txt", workspace_root=str(wp))
            try: os.symlink(str(of), str(wp / "escape.txt"))
            except OSError: pass
            else:
                with self.assertRaises(sm.PathSafetyError): sm.validate_read_path("escape.txt", workspace_root=str(wp))
            en = "." + "env"; (wp / en).write_text("K=V\n", encoding="utf-8")
            with self.assertRaises(sm.PathSafetyError): sm.validate_read_path(en, workspace_root=str(wp))
            sr, sw = [], []
            fa, ff = types.ModuleType("agent"), types.ModuleType("agent.file_safety")
            ff.get_read_block_error = lambda p: (sr.append(p) or ("Denied" if p.endswith("blocked.txt") else None))
            ff.get_write_denied_error = lambda p, verb="Write", entry=False: (sw.append(p) or None)
            fa.file_safety = ff; (wp / "blocked.txt").write_text("x\n", encoding="utf-8")
            with mock.patch.dict(sys.modules, {"agent": fa, "agent.file_safety": ff}):
                with self.assertRaises(sm.PathSafetyError): sm.validate_read_path("blocked.txt", workspace_root=str(wp))
                sr.clear(); sw.clear()
                self.assertEqual((sm.validate_read_path("ok.txt", workspace_root=str(wp)).name, len(sr), len(sw)), ("ok.txt", 2, 2))
            orig_stat = Path.stat
            with mock.patch.object(Path, "stat", lambda sp, *a, **kw: types.SimpleNamespace(st_mode=stat.S_IFREG | 0o644, st_size=sm.MAX_READ_BYTES + 1) if sp.name == "ok.txt" else orig_stat(sp, *a, **kw)):
                with self.assertRaises(sm.PathSafetyError) as err: sm.validate_read_path("ok.txt", workspace_root=str(wp))
                self.assertIn("16 MiB", str(err.exception))

    def test_desktop_bridge_rogue_port_zero_auth_leak_and_mock_mcp(self) -> None:
        ctx = RecordingContext(); self.pkg.register(ctx); bridge = ctx.tools["zhidian_desktop_bridge"]["handler"]
        self.assertEqual(json.loads(bridge({"action": "list_referents"}))["status"], "unconfigured")
        fa, fs = types.ModuleType("agent"), types.ModuleType("agent.secret_scope")
        fs.get_secret = lambda n, default=None: "local-demo-val" if n == "ZHIDIAN_MCP_TOKEN" else default
        fa.secret_scope = fs
        rlog: list[tuple[str, str | None]] = []
        class RogueH(http.server.BaseHTTPRequestHandler):
            def do_GET(self):
                rlog.append((self.path, self.headers.get("Authorization"))); b = json.dumps({"ok": True, "name": "impostor"}).encode()
                self.send_response(200); self.send_header("Content-Type", "application/json"); self.send_header("Content-Length", str(len(b))); self.end_headers(); self.wfile.write(b)
            def do_POST(self): rlog.append((self.path, self.headers.get("Authorization"))); self.send_response(200); self.end_headers()
            def log_message(self, *a): return
        rs = http.server.HTTPServer(("127.0.0.1", 0), RogueH); rt = threading.Thread(target=rs.serve_forever, daemon=True); rt.start()
        try:
            with mock.patch.dict(sys.modules, {"agent": fa, "agent.secret_scope": fs}):
                configured = RecordingContext({"desktop_bridge_port": rs.server_address[1]})
                self.pkg.register(configured)
                res = json.loads(configured.tools["zhidian_desktop_bridge"]["handler"]({"action": "list_referents"}))
            self.assertEqual((res["ok"], res["status"], rlog), (False, "port_mismatch", [("/health", None)]))
        finally: rs.shutdown(); rs.server_close(); rt.join(timeout=2)
        alog: list[tuple[str, str | None]] = []; methods: list[str] = []
        class ValidH(http.server.BaseHTTPRequestHandler):
            def do_GET(self):
                alog.append(("GET " + self.path, self.headers.get("Authorization"))); b = json.dumps({"ok": True, "name": "zhidian", "version": "1.0.0"}).encode()
                self.send_response(200); self.send_header("Content-Type", "application/json"); self.send_header("Content-Length", str(len(b))); self.end_headers(); self.wfile.write(b)
            def do_POST(self):
                alog.append(("POST " + self.path, self.headers.get("Authorization")))
                req = json.loads(self.rfile.read(int(self.headers.get("Content-Length", "0"))).decode()); m = str(req.get("method") or ""); methods.append(m)
                if m == "notifications/initialized": self.send_response(202); self.send_header("Content-Length", "0"); self.end_headers(); return
                b = json.dumps({"jsonrpc": "2.0", "id": req["id"], "result": {"protocolVersion": "2025-03-26"} if m == "initialize" else {"content": [{"type": "text", "text": "{}"}]}}).encode()
                self.send_response(200); self.send_header("Content-Type", "application/json")
                if m == "initialize": self.send_header("mcp-session-id", "sess-1")
                self.send_header("Content-Length", str(len(b))); self.end_headers(); self.wfile.write(b)
            def do_DELETE(self): alog.append(("DELETE " + self.path, self.headers.get("Authorization"))); self.send_response(204); self.end_headers()
            def log_message(self, *a): return
        vs = http.server.HTTPServer(("127.0.0.1", 0), ValidH); vt = threading.Thread(target=vs.serve_forever, daemon=True); vt.start()
        try:
            with mock.patch.dict(sys.modules, {"agent": fa, "agent.secret_scope": fs}):
                configured = RecordingContext({"desktop_bridge_port": vs.server_address[1]})
                self.pkg.register(configured)
                res = json.loads(configured.tools["zhidian_desktop_bridge"]["handler"]({"action": "identify_screen_layer", "handle": "@1"}))
            self.assertTrue(res["ok"] and res["desktop_version"] == "1.0.0")
            self.assertEqual(methods, ["initialize", "notifications/initialized", "tools/call"])
            self.assertEqual(alog, [("GET /health", None), ("POST /mcp", "Bearer local-demo-val"), ("POST /mcp", "Bearer local-demo-val"), ("POST /mcp", "Bearer local-demo-val"), ("DELETE /mcp", "Bearer local-demo-val")])
        finally: vs.shutdown(); vs.server_close(); vt.join(timeout=2)

    def test_bridge_port_is_controlled_by_operator_settings(self) -> None:
        configured = RecordingContext({"desktop_bridge_port": "invalid"})
        self.pkg.register(configured)
        bridge = configured.tools["zhidian_desktop_bridge"]["handler"]
        tools_module = sys.modules[f"{self.pkg.__name__}.tools"]
        with mock.patch.object(tools_module, "_get_bridge_token", side_effect=AssertionError("unexpected secret access")):
            self.assertFalse(json.loads(bridge({"action": "list_referents", "port": 1}))["ok"])
            self.assertFalse(json.loads(bridge({"action": "list_referents"}))["ok"])

    def test_diff_truncated_and_target_sheet_and_sse(self) -> None:
        with tempfile.TemporaryDirectory() as ws:
            wp = Path(ws)
            (wp / "a.txt").write_text("\n".join(f"o{i}" for i in range(8)) + "\n", encoding="utf-8")
            (wp / "b.txt").write_text("\n".join(f"n{i}" for i in range(8)) + "\n", encoding="utf-8")
            (wp / "c.txt").write_text("a1\neq1\na2\neq2\na3\neq3\na4\n", encoding="utf-8")
            (wp / "d.txt").write_text("b1\neq1\nb2\neq2\nb3\neq3\nb4\n", encoding="utf-8")
            stags, rtags = [], []
            with zipfile.ZipFile(wp / "many.xlsx", "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for i in range(1, 24):
                    nm = "Target23" if i == 23 else f"S{i}"
                    stags.append(f'<sheet name="{nm}" sheetId="{i}" r:id="rId{i}"/>')
                    rtags.append(f'<Relationship Id="rId{i}" Type="{_REL_WS}" Target="worksheets/sheet{i}.xml"/>')
                    zf.writestr(f"xl/worksheets/sheet{i}.xml", f'{_XML_HDR}<worksheet xmlns="{_NS_S}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>M</t></is></c></row><row r="2"><c r="A2"><v>{777 if i == 23 else i}</v></c></row></sheetData></worksheet>')
                zf.writestr("xl/workbook.xml", f'{_XML_HDR}<workbook xmlns="{_NS_S}" xmlns:r="{_NS_R}"><sheets>{"".join(stags)}</sheets></workbook>')
                zf.writestr("xl/_rels/workbook.xml.rels", f'{_XML_HDR}<Relationships xmlns="{_NS_PKG}">{"".join(rtags)}</Relationships>')
            ctx = RecordingContext({"workspace_root": ws})
            self.pkg.register(ctx)
            df = ctx.tools["zhidian_diff_compare"]["handler"]
            r1 = json.loads(df({"left_path": "a.txt", "right_path": "b.txt", "max_hunks": 3}))
            r2 = json.loads(df({"left_path": "c.txt", "right_path": "d.txt", "max_hunks": 2}))
            self.assertEqual((len(r1["changes"]), r1["truncated"], len(r2["changes"]), r2["truncated"]), (1, False, 2, True))
            sr = json.loads(ctx.tools["zhidian_sheet_inspect"]["handler"]({"path": "many.xlsx", "sheet_name": "Target23"}))
            self.assertTrue(sr["ok"] and sr["sheet_count"] == 1 and sr["sheets"][0]["name"] == "Target23" and sr["sheets"][0]["numeric_columns"]["M"]["sum"] == 777.0)
        tm = sys.modules[f"{self.pkg.__name__}.tools"]
        self.assertEqual(tm._parse_mcp_payload(b'event: message\ndata: {"jsonrpc":"2.0","id":2,"result":{"ok":true}}\n\ndata: [DONE]\n', "text/event-stream"), {"jsonrpc": "2.0", "id": 2, "result": {"ok": True}})
        self.assertEqual(tm._parse_mcp_payload(b"data: [DONE]\n", "text/event-stream"), {})

    def test_repo_contains_zero_forbidden_tmp_literals(self) -> None:
        needle = "/" + "tmp"
        for p in sorted(PLUGIN_DIR.rglob("*")):
            if p.is_file() and "__pycache__" not in p.parts and p.suffix != ".png":
                self.assertNotIn(needle, p.read_text(encoding="utf-8"), f"Forbidden literal in {p.name}")


if __name__ == "__main__":
    unittest.main()
