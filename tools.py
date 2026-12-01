"""Pure-Python 3.11+ stdlib tools for the ZhiDian Workbench Hermes plugin."""

from __future__ import annotations

import csv
import difflib
import http.client
import io
import json
import math
import posixpath
import re
import statistics
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

from .safety import (
    MAX_XML_UNCOMPRESSED_BYTES,
    PathSafetyError,
    is_safe_contained_entry,
    safe_read_zip_member,
    validate_read_path,
)

ZHIDIAN_REPO_URL = "https://github.com/misakamikotoghr-5205/ZhiDian-Open"
PLUGIN_VERSION = "1.0.0"

_DIFF_EXTENSIONS = frozenset({".txt", ".md", ".csv", ".docx"})
_SHEET_EXTENSIONS = frozenset({".csv", ".tsv", ".xlsx"})
_BRIDGE_ACTIONS = frozenset({"list_referents", "identify_screen_layer", "list_active_files"})
_BRIDGE_TIMEOUT_SECONDS = 2.0
_BRIDGE_MAX_RESPONSE_BYTES = 512 * 1024
_FORMULA_ERRORS = frozenset({"#DIV/0!", "#REF!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"})

_RISK_RULES: tuple[tuple[str, str, re.Pattern[str]], ...] = (
    (
        "amount_change",
        "high",
        re.compile(
            r"(?:[$€£¥]\s*\d[\d,]*(?:\.\d+)?)|(?:\b(?:USD|EUR|GBP|CNY|RMB)\s*\d[\d,]*(?:\.\d+)?)"
            r"|(?:\d[\d,]*(?:\.\d+)?\s*(?:million|billion|thousand|USD|EUR|CNY|RMB|万元|亿元|元))",
            re.IGNORECASE,
        ),
    ),
    (
        "percentage_change",
        "high",
        re.compile(r"(?:\d+(?:\.\d+)?\s*%)|(?:\d+(?:\.\d+)?\s*(?:bps|basis points|个百分点))", re.IGNORECASE),
    ),
    (
        "deadline_or_term",
        "medium",
        re.compile(
            r"(?:\b\d{4}-\d{2}-\d{2}\b)|(?:\b\d+\s+(?:calendar\s+|business\s+)?(?:days?|weeks?|months?|years?)\b)"
            r"|(?:\b(?:deadline|due date|notice period|renewal term|effective date|expiration)\b)"
            r"|(?:\d+\s*(?:个?工作日|日内|天内|个月|年))",
            re.IGNORECASE,
        ),
    ),
    (
        "indemnity_penalty_liability",
        "high",
        re.compile(
            r"(?:\b(?:indemnif\w*|hold harmless|liquidated damages|penalt(?:y|ies)|liability|unlimited liability|"
            r"consequential damages|terminat(?:e|ion)|breach|default|arbitration|jurisdiction|governing law|"
            r"non-compete|exclusiv(?:e|ity)|confidential\w*|waiv(?:e|er)|sole discretion)\b)"
            r"|(?:违约|赔偿|免责|责任上限|解除|仲裁|管辖|保密|竞业|不可抗力)",
            re.IGNORECASE,
        ),
    ),
)

CATEGORY_MAP: tuple[tuple[str, str, str], ...] = (
    ("contracts", "Contracts & Legal", "合同协议"),
    ("finance", "Finance & Spreadsheets", "财务表格"),
    ("presentations", "Presentations & Decks", "汇报演示"),
    ("documents", "Documents & Reports", "文档资料"),
    ("images", "Images & Design", "图片素材"),
    ("media", "Audio & Video", "音视频"),
    ("code", "Code & Engineering", "代码开发"),
    ("archives", "Archives & Installers", "压缩与安装包"),
    ("other", "Other", "其他"),
)
_CAT_BY_KEY = {k: (en, zh) for k, en, zh in CATEGORY_MAP}

_EXT_TO_CAT: dict[str, str] = {
    ext: cat
    for cat, exts in (
        ("media", (".mp4", ".mov", ".mkv", ".avi", ".webm", ".wmv", ".flv", ".mp3", ".wav", ".flac", ".aac", ".m4a", ".ogg")),
        ("archives", (".zip", ".7z", ".rar", ".tar", ".gz", ".bz2", ".xz", ".exe", ".msi", ".dmg", ".pkg", ".deb", ".rpm", ".apk", ".iso")),
        ("code", (".js", ".mjs", ".cjs", ".ts", ".tsx", ".jsx", ".py", ".java", ".go", ".rs", ".c", ".cpp", ".h", ".cs", ".rb", ".php", ".sh", ".ps1", ".sql", ".json", ".yaml", ".yml", ".toml", ".xml", ".html", ".css", ".scss", ".vue", ".svelte", ".ipynb")),
        ("presentations", (".ppt", ".pptx", ".key", ".odp")),
        ("finance", (".xls", ".xlsx", ".xlsm", ".csv", ".tsv", ".ods", ".numbers")),
        ("images", (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".svg", ".tif", ".tiff", ".ico", ".psd", ".ai", ".heic", ".avif")),
        ("documents", (".doc", ".docx", ".pdf", ".md", ".txt", ".rtf", ".odt", ".wps", ".pages", ".epub")),
    )
    for ext in exts
}

_KEYWORD_CAT_RULES: tuple[tuple[str, float, re.Pattern[str]], ...] = (
    ("contracts", 0.92, re.compile(r"(?:(?<![A-Za-z0-9])(?:contract|agreement|msa|sow|mou|nda|legal|terms|lease|tender|proposal|addendum)(?![A-Za-z0-9]))|(?:合同|协议|保密|授权书|委托书|条款|甲方|乙方|签章|标书|招标|法务|租赁)", re.IGNORECASE)),
    ("finance", 0.90, re.compile(r"(?:(?<![A-Za-z0-9])(?:invoice|receipt|budget|finance|ledger|payroll|tax|quote|billing|expense|reconcil\w*|statement|pnl)(?![A-Za-z0-9]))|(?:报销|发票|预算|决算|财务|账单|对账|结算|税务|工资|薪资|流水|利润表|现金流|报价单|台账)", re.IGNORECASE)),
    ("presentations", 0.88, re.compile(r"(?:(?<![A-Za-z0-9])(?:pitch|deck|slides|keynote|roadmap|review|demo|showcase|presentation)(?![A-Za-z0-9]))|(?:汇报|路演|演示|宣讲|答辩|述职|复盘|课件)", re.IGNORECASE)),
    ("documents", 0.80, re.compile(r"(?:(?<![A-Za-z0-9])(?:minutes|report|summary|manual|spec|readme|guide|policy|memo|resume|cv|whitepaper|plan|notes)(?![A-Za-z0-9]))|(?:纪要|周报|月报|季报|年报|总结|报告|调研|说明书|手册|规范|白皮书|简历|论文|笔记|方案)", re.IGNORECASE)),
)

_IGNORED_FILE_SUFFIXES = (".tmp", ".temp", ".part", ".crdownload", ".download", ".lnk", ".swp", ".bak")
_IGNORED_EXACT_NAMES = frozenset({"thumbs.db", "desktop.ini", ".ds_store"})
_IGNORED_DIR_NAMES = frozenset({".git", ".hg", ".svn", "node_modules", "__pycache__", ".venv", "venv", ".mypy_cache", ".pytest_cache", ".ruff_cache", ".cache"})
_CELL_REF_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


@dataclass(frozen=True)
class PluginSettings:
    workspace_root: str = ""
    desktop_bridge_port: int = 47600
    locale: str = "en"


def _json_resp(payload: dict[str, Any]) -> str:
    return json.dumps(payload, ensure_ascii=False, indent=2)


def _err(message: str, **extra: Any) -> str:
    return _json_resp({"ok": False, "error": message, **extra})


def _clamp(value: Any, default: int, lo: int, hi: int) -> int:
    try:
        return max(lo, min(hi, int(value)))
    except (TypeError, ValueError):
        return default


# Tool 1: zhidian_diff_compare


def _extract_docx_clauses(path: Path) -> list[str]:
    try:
        with zipfile.ZipFile(path, "r") as zf:
            xml_bytes = safe_read_zip_member(zf, "word/document.xml", max_bytes=MAX_XML_UNCOMPRESSED_BYTES)
    except zipfile.BadZipFile as exc:
        raise PathSafetyError(f"Invalid .docx '{path.name}': {exc}") from exc
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as exc:
        raise PathSafetyError(f"Malformed XML in '{path.name}': {exc}") from exc
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    tp, tt, tb, br = f"{ns}p", f"{ns}t", f"{ns}tab", (f"{ns}br", f"{ns}cr")
    out: list[str] = []
    for p in root.iter(tp):
        s = "".join(e.text if e.tag == tt and e.text else ("\t" if e.tag == tb else (" " if e.tag in br else "")) for e in p.iter()).strip()
        if s:
            out.append(s)
    return out


def _extract_clauses(path: Path) -> list[str]:
    ext = path.suffix.lower()
    if ext not in _DIFF_EXTENSIONS:
        raise PathSafetyError(f"Unsupported extension '{ext or '(none)'}'. Supported: {', '.join(sorted(_DIFF_EXTENSIONS))}.")
    if ext == ".docx":
        return _extract_docx_clauses(path)
    try:
        text = path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        text = path.read_text(encoding="utf-8", errors="replace")
    return [line.rstrip() for line in text.splitlines()]


def _flag_risks(change_type: str, left_text: str, right_text: str) -> list[dict[str, Any]]:
    flags: list[dict[str, Any]] = []
    for cat, sev, pat in _RISK_RULES:
        lh = sorted({m.group(0).strip() for m in pat.finditer(left_text)})
        rh = sorted({m.group(0).strip() for m in pat.finditer(right_text)})
        if not lh and not rh:
            continue
        if change_type == "modified" and lh == rh and cat in ("amount_change", "percentage_change"):
            continue
        flags.append({"category": cat, "severity": sev, "left_matches": lh[:8], "right_matches": rh[:8]})
    return flags


def zhidian_diff_compare(args: dict[str, Any], *, settings: Optional[PluginSettings] = None, **kwargs: Any) -> str:
    del kwargs
    if not isinstance(args, dict):
        return _err("Arguments must be a JSON object.")
    la, ra = args.get("left_path"), args.get("right_path")
    if not la or not ra:
        return _err("Both 'left_path' and 'right_path' are required.")
    ws = (settings or PluginSettings()).workspace_root or None
    max_h = _clamp(args.get("max_hunks", 50), 50, 1, 200)
    try:
        lf = validate_read_path(str(la), workspace_root=ws, require_file=True)
        rf = validate_read_path(str(ra), workspace_root=ws, require_file=True)
        ll, rl = _extract_clauses(lf), _extract_clauses(rf)
    except (PathSafetyError, OSError) as exc:
        return _err(str(exc), read_only=True)
    m = difflib.SequenceMatcher(None, ll, rl)
    changes: list[dict[str, Any]] = []
    rflags: list[dict[str, Any]] = []
    added = removed = modified = unchanged = total_hunks = 0
    for tag, i1, i2, j1, j2 in m.get_opcodes():
        if tag == "equal":
            unchanged += i2 - i1
            continue
        total_hunks += 1
        ls, rs = ll[i1:i2], rl[j1:j2]
        ct = "added" if tag == "insert" else ("removed" if tag == "delete" else "modified")
        if ct == "added":
            added += len(rs)
        elif ct == "removed":
            removed += len(ls)
        else:
            modified += max(len(ls), len(rs))
        lt, rt = "\n".join(ls), "\n".join(rs)
        hr = _flag_risks(ct, lt, rt)
        for item in hr:
            rflags.append({"change_type": ct, "left_range": [i1 + 1, i2], "right_range": [j1 + 1, j2], **item})
        if len(changes) < max_h:
            changes.append({"type": ct, "left_range": [i1 + 1, i2], "right_range": [j1 + 1, j2], "left_text": lt[:1200], "right_text": rt[:1200], "risk_categories": [x["category"] for x in hr]})
    return _json_resp({
        "ok": True, "read_only": True,
        "left": {"name": lf.name, "format": lf.suffix.lower(), "clauses": len(ll)},
        "right": {"name": rf.name, "format": rf.suffix.lower(), "clauses": len(rl)},
        "summary": {
            "added_lines": added, "removed_lines": removed, "modified_lines": modified, "unchanged_lines": unchanged,
            "total_hunks": total_hunks, "similarity_ratio": round(m.ratio(), 4),
            "total_risk_flags": len(rflags), "high_risk_flags": sum(1 for x in rflags if x["severity"] == "high"),
        },
        "risk_flags": rflags[:100], "changes": changes, "truncated": total_hunks > max_h,
    })


# Tool 2: zhidian_sheet_inspect


def _col_idx(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _try_float(value: Any) -> Optional[float]:
    if isinstance(value, bool) or value is None:
        return None
    s = str(value).strip().replace(",", "").lstrip("$€£¥").rstrip("%")
    if not s:
        return None
    try:
        n = float(s)
        return n if math.isfinite(n) else None
    except ValueError:
        return None


def _profile_table(name: str, rows: list[list[str]], formula_count: int, max_sample_rows: int) -> dict[str, Any]:
    if not rows:
        return {"name": name, "row_count": 0, "data_row_count": 0, "column_count": 0, "headers": [], "formula_count": formula_count, "duplicate_row_count": 0, "numeric_columns": {}, "anomalies": [], "sample_rows": []}
    cc = max(len(r) for r in rows)
    headers = [h.strip() or f"Column_{i + 1}" for i, h in enumerate(rows[0] + [""] * (cc - len(rows[0])))]
    data_rows = [r + [""] * (cc - len(r)) for r in rows[1:]]
    seen: set[tuple[str, ...]] = set()
    dups = 0
    anomalies: list[dict[str, Any]] = []
    for ri, row in enumerate(data_rows, 2):
        key = tuple(c.strip() for c in row)
        if any(key):
            if key in seen:
                dups += 1
            else:
                seen.add(key)
        for ci, cell in enumerate(row):
            if cell.strip() in _FORMULA_ERRORS:
                anomalies.append({"type": "formula_error", "row": ri, "column": headers[ci], "value": cell.strip()})
    num_cols: dict[str, dict[str, Any]] = {}
    for ci, hdr in enumerate(headers):
        vals: list[tuple[int, float]] = []
        miss = ne = 0
        for ri, row in enumerate(data_rows, 2):
            c = row[ci].strip()
            if not c:
                miss += 1
                continue
            ne += 1
            p = _try_float(c)
            if p is not None:
                vals.append((ri, p))
        if data_rows and miss / len(data_rows) > 0.25 and ne > 0:
            anomalies.append({"type": "high_missing_rate", "column": hdr, "missing_count": miss, "missing_ratio": round(miss / len(data_rows), 4)})
        if ne > 0 and len(vals) >= max(1, int(ne * 0.6)):
            nums = [v for _, v in vals]
            mv = statistics.fmean(nums)
            sv = statistics.pstdev(nums) if len(nums) >= 2 else 0.0
            num_cols[hdr] = {"count": len(nums), "missing": miss, "sum": round(sum(nums), 6), "min": round(min(nums), 6), "max": round(max(nums), 6), "mean": round(mv, 6), "median": round(statistics.median(nums), 6), "stdev": round(sv, 6)}
            if len(nums) >= 5 and sv > 0:
                for ri, v in vals:
                    z = abs((v - mv) / sv)
                    if z >= 3.0:
                        anomalies.append({"type": "numeric_outlier", "row": ri, "column": hdr, "value": round(v, 6), "z_score": round(z, 3)})
            if len(nums) >= 4 and sum(1 for v in nums if v > 0) / len(nums) >= 0.75:
                for ri, v in [(r, v) for r, v in vals if v < 0][:5]:
                    anomalies.append({"type": "unexpected_negative", "row": ri, "column": hdr, "value": round(v, 6)})
    return {
        "name": name, "row_count": len(rows), "data_row_count": len(data_rows), "column_count": cc,
        "headers": headers, "formula_count": formula_count, "duplicate_row_count": dups,
        "numeric_columns": num_cols, "anomalies": anomalies[:100],
        "sample_rows": [{headers[i]: row[i] for i in range(cc)} for row in data_rows[:max_sample_rows]],
    }


def _parse_xlsx(path: Path, target_sheet: Optional[str] = None, max_sheets: int = 20) -> list[tuple[str, list[list[str]], int]]:
    try:
        zf = zipfile.ZipFile(path, "r")
    except zipfile.BadZipFile as exc:
        raise PathSafetyError(f"Invalid .xlsx archive '{path.name}': {exc}") from exc
    with zf:
        names = set(zf.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            for si in ET.fromstring(safe_read_zip_member(zf, "xl/sharedStrings.xml")).iter():
                if si.tag.rsplit("}", 1)[-1] == "si":
                    shared.append("".join(t.text for t in si.iter() if t.tag.rsplit("}", 1)[-1] == "t" and t.text))
        rels: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            for rel in ET.fromstring(safe_read_zip_member(zf, "xl/_rels/workbook.xml.rels")).iter():
                if rel.tag.rsplit("}", 1)[-1] == "Relationship":
                    rid, tgt = rel.attrib.get("Id", ""), rel.attrib.get("Target", "")
                    if rid and tgt:
                        rels[rid] = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath(posixpath.join("xl", tgt))
        specs: list[tuple[str, str]] = []
        if "xl/workbook.xml" in names:
            for el in ET.fromstring(safe_read_zip_member(zf, "xl/workbook.xml")).iter():
                if el.tag.rsplit("}", 1)[-1] == "sheet":
                    rid = next((v for k, v in el.attrib.items() if k.endswith("}id") or k == "r:id"), "")
                    if rels.get(rid) in names:
                        specs.append((el.attrib.get("name", "Sheet"), rels[rid]))
        if not specs:
            specs = [(Path(m).stem, m) for m in sorted(n for n in names if n.startswith("xl/worksheets/") and n.endswith(".xml"))]

        selected_specs = [(sn, mem) for sn, mem in specs if sn == target_sheet] if target_sheet else specs
        out: list[tuple[str, list[list[str]], int]] = []
        for sname, member in selected_specs[:max_sheets]:
            rows: list[list[str]] = []
            formulas = 0
            for row_el in ET.fromstring(safe_read_zip_member(zf, member)).iter():
                if row_el.tag.rsplit("}", 1)[-1] != "row":
                    continue
                rvals: dict[int, str] = {}
                nxt = 0
                for c_el in row_el:
                    if c_el.tag.rsplit("}", 1)[-1] != "c":
                        continue
                    m = _CELL_REF_RE.match(c_el.attrib.get("r", ""))
                    ci = _col_idx(m.group(1)) if m else nxt
                    nxt = ci + 1
                    ct, vt, inline = c_el.attrib.get("t", ""), "", []
                    for ch in c_el:
                        loc = ch.tag.rsplit("}", 1)[-1]
                        if loc == "f":
                            formulas += 1
                        elif loc == "v" and ch.text is not None:
                            vt = ch.text
                        elif loc == "is":
                            inline.extend(t.text for t in ch.iter() if t.tag.rsplit("}", 1)[-1] == "t" and t.text)
                    if ct == "s":
                        rvals[ci] = shared[int(vt)] if vt.isdigit() and 0 <= int(vt) < len(shared) else vt
                    elif ct == "inlineStr":
                        rvals[ci] = "".join(inline)
                    elif ct == "b":
                        rvals[ci] = "TRUE" if vt == "1" else "FALSE"
                    else:
                        rvals[ci] = vt
                if rvals:
                    rows.append([rvals.get(c, "") for c in range(max(rvals) + 1)])
            out.append((sname, rows, formulas))
        return out


def zhidian_sheet_inspect(args: dict[str, Any], *, settings: Optional[PluginSettings] = None, **kwargs: Any) -> str:
    del kwargs
    if not isinstance(args, dict) or not args.get("path"):
        return _err("'path' is required.")
    ws_root = (settings or PluginSettings()).workspace_root or None
    sheet_name = str(args["sheet_name"]).strip() if args.get("sheet_name") else None
    max_sample = _clamp(args.get("max_sample_rows", 5), 5, 0, 25)
    try:
        sf = validate_read_path(str(args["path"]), workspace_root=ws_root, require_file=True)
        ext = sf.suffix.lower()
        if ext not in _SHEET_EXTENSIONS:
            return _err(f"Unsupported extension '{ext or '(none)'}'. Supported: {', '.join(sorted(_SHEET_EXTENSIONS))}.", read_only=True)
        if ext in (".csv", ".tsv"):
            rows = [list(r) for r in csv.reader(io.StringIO(sf.read_text(encoding="utf-8-sig", errors="replace")), delimiter="\t" if ext == ".tsv" else ",")]
            profiled = [_profile_table(sf.stem, rows, sum(1 for r in rows for c in r if c.lstrip().startswith("=")), max_sample)]
        else:
            parsed = _parse_xlsx(sf, target_sheet=sheet_name)
            if sheet_name and not parsed:
                return _err(f"Worksheet '{sheet_name}' not found in '{sf.name}'.", read_only=True)
            profiled = [_profile_table(s, r, f, max_sample) for s, r, f in parsed]
    except (PathSafetyError, ET.ParseError, OSError) as exc:
        return _err(str(exc), read_only=True)
    return _json_resp({"ok": True, "read_only": True, "file": sf.name, "format": sf.suffix.lower(), "sheet_count": len(profiled), "sheets": profiled})


# Tool 3: zhidian_organize_plan


def _is_ignored(name: str) -> bool:
    low = name.casefold()
    return low in _IGNORED_EXACT_NAMES or low.startswith(("~$", ".~lock.", "~wrl", ".#")) or low.endswith(_IGNORED_FILE_SUFFIXES)


def _classify_file(file_path: Path, locale: str) -> dict[str, Any]:
    ext, stem = file_path.suffix.lower(), file_path.stem

    def _pack(ck: str, conf: float, reason: str) -> dict[str, Any]:
        en, zh = _CAT_BY_KEY[ck]
        return {"category_key": ck, "category": zh if locale == "zh" else en, "category_en": en, "category_zh": zh, "confidence": conf, "reason": reason}

    if _EXT_TO_CAT.get(ext) in ("media", "archives", "code"):
        ck = _EXT_TO_CAT[ext]
        return _pack(ck, 0.94, f"Extension '{ext}' maps to {_CAT_BY_KEY[ck][0]}.")
    for ck, w, pat in _KEYWORD_CAT_RULES:
        if pat.search(stem):
            return _pack(ck, w, f"Filename keyword matches {_CAT_BY_KEY[ck][0]}.")
    if ext in (".txt", ".md") and file_path.stat().st_size <= 64 * 1024:
        try:
            snippet = file_path.read_text(encoding="utf-8-sig", errors="replace")[:1000]
        except OSError:
            snippet = ""
        if len(snippet.strip()) >= 8:
            for ck, w, pat in _KEYWORD_CAT_RULES:
                if pat.search(snippet):
                    return _pack(ck, round(w - 0.04, 2), f"Content excerpt matches {_CAT_BY_KEY[ck][0]}.")
    if ext in _EXT_TO_CAT:
        ck = _EXT_TO_CAT[ext]
        return _pack(ck, {"presentations": 0.90, "finance": 0.84, "images": 0.88, "documents": 0.78}[ck], f"Extension '{ext}' defaults to {_CAT_BY_KEY[ck][0]}.")
    return _pack("other", 0.40, f"Unrecognized extension '{ext or '(none)'}'.")


def _safe_dest(base_dir: Path, folder: str, filename: str, taken: set[str]) -> tuple[str, bool]:
    stem, suffix = Path(filename).stem, Path(filename).suffix
    cand, n, collided = filename, 2, False
    while True:
        rel = f"{folder}/{cand}"
        if rel.casefold() not in taken and not (base_dir / folder / cand).exists():
            taken.add(rel.casefold())
            return rel, collided
        collided, cand, n = True, f"{stem} ({n}){suffix}", n + 1


def zhidian_organize_plan(args: dict[str, Any], *, settings: Optional[PluginSettings] = None, **kwargs: Any) -> str:
    del kwargs
    if not isinstance(args, dict):
        return _err("Arguments must be a JSON object.")
    cfg = settings or PluginSettings()
    ws_root = cfg.workspace_root or None
    locale = "zh" if str(args.get("locale") or cfg.locale or "en").strip().lower().startswith("zh") else "en"
    recursive = bool(args.get("recursive", False))
    max_files = _clamp(args.get("max_files", 200), 200, 1, 1000)
    try:
        tdir = validate_read_path(str(args.get("directory") or "."), workspace_root=ws_root, require_file=False, require_dir=True)
    except PathSafetyError as exc:
        return _err(str(exc), dry_run=True, executed=False)

    root_real = str(validate_read_path(".", workspace_root=ws_root, require_file=False, require_dir=True))
    cat_folders = {(zh if locale == "zh" else en).casefold() for _, en, zh in CATEGORY_MAP}
    candidates: list[Path] = []
    skipped: list[dict[str, str]] = []

    def _collect(cur: Path) -> None:
        try:
            entries = sorted(cur.iterdir(), key=lambda p: p.name.casefold())
        except OSError as exc:
            skipped.append({"path": cur.name, "reason": f"unreadable: {exc}"})
            return
        for ent in entries:
            if len(candidates) >= max_files:
                return
            if ent.is_symlink():
                skipped.append({"path": ent.name, "reason": "symlink skipped for safety"})
                continue
            if ent.is_dir():
                if ent.name.casefold() in _IGNORED_DIR_NAMES or ent.name.startswith(".") or (ent.name.casefold() in cat_folders and cur == tdir):
                    continue
                if recursive:
                    if is_safe_contained_entry(ent, root_real):
                        _collect(ent)
                    else:
                        skipped.append({"path": ent.name, "reason": "blocked by safety guard"})
                continue
            if not ent.is_file():
                continue
            if _is_ignored(ent.name):
                skipped.append({"path": ent.name, "reason": "temporary or system lock file"})
            elif not is_safe_contained_entry(ent, root_real):
                skipped.append({"path": ent.name, "reason": "blocked by file_safety or containment"})
            else:
                candidates.append(ent)

    _collect(tdir)
    taken: set[str] = set()
    moves: list[dict[str, Any]] = []
    counts: dict[str, int] = {}
    for item in candidates:
        cls = _classify_file(item, locale)
        folder = cls["category"]
        dest, col = _safe_dest(tdir, folder, item.name, taken)
        counts[folder] = counts.get(folder, 0) + 1
        moves.append({"source": item.relative_to(tdir).as_posix(), "destination": dest, "category": folder, "category_en": cls["category_en"], "category_zh": cls["category_zh"], "confidence": cls["confidence"], "reason": cls["reason"], "collision_resolved": col})

    return _json_resp({
        "ok": True, "dry_run": True, "read_only": True, "executed": False, "files_modified": 0,
        "locale": locale, "directory": tdir.name or ".",
        "summary": {"planned_files": len(moves), "skipped_entries": len(skipped), "collision_resolutions": sum(1 for m in moves if m["collision_resolved"]), "by_category": counts},
        "categories": [{"key": k, "en": en, "zh": zh} for k, en, zh in CATEGORY_MAP],
        "proposed_moves": moves, "skipped": skipped[:100],
    })


# Tool 4: zhidian_desktop_bridge (Rule 11 compliant, loopback-only)


def _get_bridge_token() -> Optional[str]:
    try:
        from agent.secret_scope import get_secret

        value = get_secret("ZHIDIAN_MCP_TOKEN")
    except ImportError:
        return None
    cleaned = str(value).strip() if value is not None else ""
    return cleaned or None


def _parse_mcp_payload(raw_bytes: bytes, content_type: str) -> dict[str, Any]:
    text = raw_bytes.decode("utf-8", errors="replace").strip()
    if not text:
        return {}
    if "text/event-stream" in content_type.lower() or text.startswith(("event:", "data:")):
        for line in reversed(text.splitlines()):
            s = line.strip()
            if s.startswith("data:") and s[5:].strip():
                try:
                    parsed = json.loads(s[5:].strip())
                except ValueError:
                    continue
                if isinstance(parsed, dict):
                    return parsed
        return {}
    parsed = json.loads(text)
    return parsed if isinstance(parsed, dict) else {"raw": parsed}


def _loopback_http(
    port: int, method: str, path: str, *, headers: dict[str, str], body: bytes | None = None, max_bytes: int = _BRIDGE_MAX_RESPONSE_BYTES
) -> tuple[int, dict[str, str], bytes]:
    req_headers = {"Host": f"127.0.0.1:{port}", "User-Agent": f"hermes-zhidian-workbench/{PLUGIN_VERSION}", **headers}
    conn = http.client.HTTPConnection("127.0.0.1", port, timeout=_BRIDGE_TIMEOUT_SECONDS)
    try:
        conn.request(method, path, body=body, headers=req_headers)
        resp = conn.getresponse()
        raw = resp.read(max_bytes + 1)
        if len(raw) > max_bytes:
            raise ValueError(f"Desktop bridge response exceeded {max_bytes // 1024} KiB cap.")
        return resp.status, {k.lower(): v for k, v in resp.getheaders()}, raw
    finally:
        conn.close()


def _verify_health(port: int) -> tuple[bool, str, dict[str, Any]]:
    try:
        status, _, body = _loopback_http(port, "GET", "/health", headers={"Accept": "application/json"}, max_bytes=65536)
    except OSError as exc:
        return False, "offline", {"detail": str(exc)}
    if status != 200:
        return False, "port_mismatch", {"http_status": status}
    try:
        data = json.loads(body.decode("utf-8", errors="strict"))
    except (UnicodeDecodeError, ValueError):
        return False, "port_mismatch", {"http_status": status}
    if isinstance(data, dict) and data.get("ok") is True and data.get("name") == "zhidian":
        return True, "ok", data
    return False, "port_mismatch", {"http_status": status}


def _mcp_post(port: int, token: str, payload: dict[str, Any], sid: Optional[str] = None) -> tuple[int, dict[str, str], dict[str, Any]]:
    hdrs = {"Content-Type": "application/json", "Accept": "application/json, text/event-stream", "Authorization": f"Bearer {token}"}
    if sid:
        hdrs["mcp-session-id"] = sid
    status, rh, raw = _loopback_http(port, "POST", "/mcp", headers=hdrs, body=json.dumps(payload).encode("utf-8"))
    return status, rh, _parse_mcp_payload(raw, rh.get("content-type", ""))


def _mcp_close(port: int, token: str, sid: str) -> None:
    try:
        _loopback_http(port, "DELETE", "/mcp", headers={"Authorization": f"Bearer {token}", "mcp-session-id": sid}, max_bytes=1024)
    except (OSError, ValueError):
        pass


def zhidian_desktop_bridge(args: dict[str, Any], *, settings: Optional[PluginSettings] = None, **kwargs: Any) -> str:
    del kwargs
    if not isinstance(args, dict):
        return _err("Arguments must be a JSON object.")
    action = str(args.get("action") or "").strip()
    if action not in _BRIDGE_ACTIONS:
        return _err(f"Invalid 'action' ({action!r}). Allowed: {', '.join(sorted(_BRIDGE_ACTIONS))}.")
    port = (settings or PluginSettings()).desktop_bridge_port
    if "port" in args:
        return _err("Set the desktop bridge port in the plugin settings.")
    if not 1 <= port <= 65535:
        return _err("Set a valid desktop_bridge_port in the plugin settings.")

    token = _get_bridge_token()
    if not token:
        return _json_resp({
            "ok": False, "status": "unconfigured", "action": action,
            "message": "ZHIDIAN_MCP_TOKEN not set in Hermes secrets; offline tools work everywhere.",
            "setup_hint": "Set ZHIDIAN_MCP_TOKEN from ZhiDian Desktop Settings -> MCP.",
            "desktop_url": ZHIDIAN_REPO_URL,
        })

    healthy, hstat, hinfo = _verify_health(port)
    if not healthy:
        if hstat == "offline":
            return _json_resp({"ok": False, "status": "offline", "action": action, "port": port, "message": f"ZhiDian Desktop unreachable on 127.0.0.1:{port}.", "desktop_url": ZHIDIAN_REPO_URL})
        return _json_resp({"ok": False, "status": "port_mismatch", "action": action, "port": port, "error": f"Port {port} failed /health check; Authorization NOT sent."})

    sid: Optional[str] = None
    try:
        init_req = {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-03-26", "capabilities": {}, "clientInfo": {"name": "hermes-zhidian-workbench", "version": PLUGIN_VERSION}}}
        st, rh, init_res = _mcp_post(port, token, init_req)
        if st == 401:
            return _json_resp({"ok": False, "status": "unauthorized", "action": action, "port": port, "error": "Rejected ZHIDIAN_MCP_TOKEN (HTTP 401)."})
        if st != 200 or "error" in init_res:
            return _err(f"MCP initialize failed (HTTP {st}).", status="bridge_error", detail=init_res.get("error"))
        sid = rh.get("mcp-session-id")
        nst, _, nres = _mcp_post(port, token, {"jsonrpc": "2.0", "method": "notifications/initialized"}, sid=sid)
        if nst not in (200, 202, 204) or "error" in nres:
            return _err(f"MCP initialized notification failed (HTTP {nst}).", status="bridge_error", detail=nres.get("error"))
        targs = {"handle": str(args.get("handle") or "latest")} if action == "identify_screen_layer" else {}
        cst, _, cres = _mcp_post(port, token, {"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {"name": action, "arguments": targs}}, sid=sid)
        if cst != 200 or "error" in cres:
            return _err(f"Desktop action '{action}' failed (HTTP {cst}).", status="bridge_error", detail=cres.get("error"))
        return _json_resp({"ok": True, "read_only": True, "action": action, "desktop_version": hinfo.get("version"), "result": cres.get("result")})
    except (OSError, ValueError) as exc:
        return _err(f"Loopback bridge error: {exc}", status="bridge_error", action=action)
    finally:
        if sid:
            _mcp_close(port, token, sid)


# OpenAI-compatible Tool Schemas

DIFF_COMPARE_SCHEMA: dict[str, Any] = {
    "name": "zhidian_diff_compare",
    "description": "Read-only redline diff + legal/financial risk flagging for .txt/.md/.csv/.docx inside workspace_root.",
    "parameters": {"type": "object", "properties": {"left_path": {"type": "string"}, "right_path": {"type": "string"}, "max_hunks": {"type": "integer", "default": 50}}, "required": ["left_path", "right_path"]},
}
SHEET_INSPECT_SCHEMA: dict[str, Any] = {
    "name": "zhidian_sheet_inspect",
    "description": "Read-only profiler for .csv/.tsv/.xlsx inside workspace_root (stats, formulas, duplicates, errors, outliers).",
    "parameters": {"type": "object", "properties": {"path": {"type": "string"}, "sheet_name": {"type": "string"}, "max_sample_rows": {"type": "integer", "default": 5}}, "required": ["path"]},
}
ORGANIZE_PLAN_SCHEMA: dict[str, Any] = {
    "name": "zhidian_organize_plan",
    "description": "Dry-run 9-category bilingual (en/zh) classification & collision-safe move preview inside workspace_root.",
    "parameters": {"type": "object", "properties": {"directory": {"type": "string", "default": "."}, "locale": {"type": "string", "enum": ["en", "zh"], "default": "en"}, "recursive": {"type": "boolean", "default": False}, "max_files": {"type": "integer", "default": 200}}, "required": []},
}
DESKTOP_BRIDGE_SCHEMA: dict[str, Any] = {
    "name": "zhidian_desktop_bridge",
    "description": "Optional loopback (127.0.0.1) read-only query to ZhiDian Desktop (/health-verified, uses ZHIDIAN_MCP_TOKEN).",
    "parameters": {"type": "object", "properties": {"action": {"type": "string", "enum": ["list_referents", "identify_screen_layer", "list_active_files"]}, "handle": {"type": "string", "default": "latest"}}, "required": ["action"], "additionalProperties": False},
}
