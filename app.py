#!/usr/bin/env python3
"""
TraceESG - Multi-Agent ESG Intelligence Platform  (single-file version)
================================================================
Multi-agent system: 12 agents, deterministic calculation, hybrid RAG,
conflict detection, compliance engine, audit trail, FastAPI + dashboard.

Run:        python app.py                 -> dashboard at http://localhost:8000  (click "Live demo")
Self-test:  python app.py selftest
Schema:     python app.py schema          -> writes schema.sql
Dataset:    python app.py dataset         -> writes ./dataset (sample evidence + blank questionnaire + ground truth)
Evaluate:   python app.py eval --extraction gt_metrics.csv --answers gt_answers.csv

Install:    pip install fastapi uvicorn python-multipart openpyxl pymupdf python-docx
Optional:   pip install pytesseract pillow   (OCR for scanned PDFs; also install Tesseract)
            pip install sentence-transformers numpy   (set USE_EMBEDDINGS=1)
.env keys:  ANTHROPIC_API_KEY=...   LLM_MODEL=claude-sonnet-4-6   (LLM optional, see README)
"""
import os, re, io, sys, csv, json, time, math, hashlib, sqlite3, threading, traceback, argparse
from datetime import datetime
from collections import Counter
from pathlib import Path
from urllib.parse import urlparse, urljoin, unquote, parse_qs, quote_plus
from urllib import robotparser, request as urlreq
from html.parser import HTMLParser

BASE = Path(__file__).resolve().parent


def load_env():
    p = BASE / ".env"
    if p.exists():
        for line in p.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


load_env()
DATA = BASE / "data"
UPLOADS = DATA / "uploads"
OUT = DATA / "outputs"
for _d in (DATA, UPLOADS, OUT):
    _d.mkdir(parents=True, exist_ok=True)
DB_PATH = os.getenv("ESG_DB", str(DATA / "esg.db"))
RULES_PATH = BASE / "compliance_rules.json"

# =====================================================================
# 1. DATABASE
# =====================================================================
SCHEMA = """
CREATE TABLE IF NOT EXISTS documents(id INTEGER PRIMARY KEY, filename TEXT, kind TEXT, path TEXT, sha TEXT, dup_of INT,
  company TEXT, year INT, source_url TEXT, retrieved_at TEXT, status TEXT, note TEXT, uploaded_at TEXT);
CREATE TABLE IF NOT EXISTS evidence(id INTEGER PRIMARY KEY, doc_id INT, text TEXT, loc TEXT, is_primary INT,
  content_hash TEXT, dup_of INT);
CREATE TABLE IF NOT EXISTS metrics(id INTEGER PRIMARY KEY, evidence_id INT, doc_id INT, metric_key TEXT, raw_name TEXT,
  value REAL, unit TEXT, norm_value REAL, norm_unit TEXT, year INT, facility TEXT, confidence REAL, estimated INT,
  loc TEXT, method TEXT);
CREATE TABLE IF NOT EXISTS questions(id INTEGER PRIMARY KEY, doc_id INT, ref TEXT, text TEXT);
CREATE TABLE IF NOT EXISTS runs(id INTEGER PRIMARY KEY, objective TEXT, status TEXT, params TEXT, plan TEXT,
  fault_agent TEXT, fault_mode TEXT, current_step TEXT, started_at TEXT, ended_at TEXT);
CREATE TABLE IF NOT EXISTS tasks(id INTEGER PRIMARY KEY, run_id INT, agent TEXT, status TEXT, input TEXT, output TEXT,
  retries INT DEFAULT 0, error TEXT, started_at TEXT, ended_at TEXT);
CREATE TABLE IF NOT EXISTS answers(id INTEGER PRIMARY KEY, run_id INT, question_id INT, answer TEXT, metric_id INT,
  evidence_id INT, calc_id INT, confidence REAL, status TEXT, method TEXT, rationale TEXT, validated INT DEFAULT 0,
  independent_sources INT DEFAULT 0, alternatives TEXT);
CREATE TABLE IF NOT EXISTS llm_calls(id INTEGER PRIMARY KEY, run_id INT, task_id INT, agent TEXT, model TEXT,
  tokens_in INT, tokens_out INT, latency_ms INT, cost REAL, error TEXT, ts TEXT);
CREATE TABLE IF NOT EXISTS emission_factors(id INTEGER PRIMARY KEY, key TEXT, value REAL, unit TEXT, source TEXT,
  version TEXT, added_at TEXT);
CREATE TABLE IF NOT EXISTS calculations(id INTEGER PRIMARY KEY, run_id INT, name TEXT, year INT, formula TEXT,
  inputs TEXT, factor_id INT, result REAL, unit TEXT, evidence_ids TEXT, note TEXT);
CREATE TABLE IF NOT EXISTS conflicts(id INTEGER PRIMARY KEY, run_id INT, metric_key TEXT, year INT, metric_a INT,
  metric_b INT, reason TEXT, status TEXT, resolution TEXT);
CREATE TABLE IF NOT EXISTS compliance_findings(id INTEGER PRIMARY KEY, run_id INT, rule_id TEXT, framework TEXT,
  description TEXT, status TEXT, detail TEXT);
CREATE TABLE IF NOT EXISTS approvals(id INTEGER PRIMARY KEY, run_id INT, answer_id INT, conflict_id INT, action TEXT,
  actor TEXT, note TEXT, ts TEXT);
CREATE TABLE IF NOT EXISTS agent_registry(name TEXT PRIMARY KEY, description TEXT, input_schema TEXT,
  output_schema TEXT, tools TEXT, status TEXT, last_error TEXT);
CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY, run_id INT, ts TEXT, actor TEXT, event TEXT, detail TEXT);
"""


def db():
    con = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    con.row_factory = sqlite3.Row
    try:
        con.execute("PRAGMA journal_mode=WAL")
    except Exception:
        pass
    return con


def Q(sql, args=()):
    con = db()
    try:
        return [dict(r) for r in con.execute(sql, args).fetchall()]
    finally:
        con.close()


def Q1(sql, args=()):
    r = Q(sql, args)
    return r[0] if r else None


def X(sql, args=()):
    con = db()
    try:
        cur = con.execute(sql, args)
        con.commit()
        return cur.lastrowid
    finally:
        con.close()


def now():
    return datetime.now().isoformat(timespec="milliseconds")


def audit(run_id, actor, event, detail=""):
    X("INSERT INTO audit(run_id,ts,actor,event,detail) VALUES(?,?,?,?,?)", (run_id, now(), actor, event, str(detail)[:2000]))


def init_db():
    con = db()
    con.executescript(SCHEMA)
    con.commit()
    con.close()
    if not Q1("SELECT id FROM emission_factors LIMIT 1"):
        # IMPORTANT: verify these values + versions against the official publications before you submit.
        seed = [
            ("grid_india_location", 0.716, "tCO2/MWh",
             "CEA CO2 Baseline Database for the Indian Power Sector (weighted avg) - VERIFY exact version/year", "seed-v1"),
            ("diesel", 2.68, "kgCO2e/litre", "IPCC 2006 / DEFRA-style default for diesel - VERIFY against current DEFRA/IPCC", "seed-v1"),
        ]
        for k, v, u, s, ver in seed:
            X("INSERT INTO emission_factors(key,value,unit,source,version,added_at) VALUES(?,?,?,?,?,?)", (k, v, u, s, ver, now()))
    if not RULES_PATH.exists():
        RULES_PATH.write_text(json.dumps(DEFAULT_RULES, indent=2), encoding="utf-8")


def get_factor(key):
    return Q1("SELECT * FROM emission_factors WHERE key=? ORDER BY id DESC LIMIT 1", (key,))


# =====================================================================
# 2. UNITS + TAXONOMY
# =====================================================================
UNITS = {}


def _u(dim, factor, *aliases):
    for a in aliases:
        UNITS[a] = (dim, factor)


_u("energy", 1, "kwh", "kilowatthour", "kilowatthours")
_u("energy", 1000, "mwh", "megawatthour", "megawatthours")
_u("energy", 1e6, "gwh")
_u("energy", 277.7778, "gj", "gigajoule", "gigajoules", "gigajoule")
_u("energy", 277777.8, "tj", "terajoule", "terajoules")
_u("energy", 0.2777778, "mj", "megajoule", "megajoules")
_u("volume", 0.001, "l", "litre", "litres", "liter", "liters")
_u("volume", 1, "kl", "kilolitre", "kilolitres", "kiloliter", "kiloliters", "m3", "cubicmetre", "cubicmetres")
_u("volume", 1000, "megalitre", "megalitres", "megaliter", "megaliters")
_u("mass", 0.001, "kg", "kgs", "kilogram", "kilograms")
_u("mass", 1, "t", "tonne", "tonnes", "mt", "metrictonne", "metrictonnes", "ton", "tons")
_u("mass", 1000, "kt", "kilotonne", "kilotonnes")
_u("emissions", 1, "tco2e", "tco2", "tco2eq", "tonnesco2e", "tonneco2e", "tonnesco2", "metrictonnesco2e", "metrictonnesco2",
   "tonnesco2eq", "co2e", "co2")
_u("emissions", 0.001, "kgco2e", "kgco2", "kgco2eq")
_u("emissions", 1000, "ktco2e", "ktco2", "ktco2eq")
_u("emissions", 1e6, "mtco2e", "mtco2", "mtco2eq")
_u("currency", 1, "crore", "inrcrore", "cr", "rscrore", "inrcrores", "crores")
_u("currency", 0.01, "lakh", "inrlakh", "lakhs")
_u("currency", 0.1, "inrmillion", "million")
_u("currency", 100, "inrbillion", "billion")
_u("count", 1, "count", "employees", "persons", "people", "nos", "number", "numbers", "")
BASE_UNIT = {"energy": "kWh", "volume": "kL", "mass": "tonne", "emissions": "tCO2e", "currency": "INR crore", "count": "count"}


def unit_key(u):
    u = (u or "").lower().replace("₂", "2").replace("³", "3")
    u = re.sub(r"\bof\b", "", u)
    return re.sub(r"[^a-z0-9]", "", u)


def to_base(value, unit):
    """Return (dim, base_value, base_unit); dim None if the unit is unknown."""
    k = unit_key(unit)
    if k in UNITS:
        dim, f = UNITS[k]
        return dim, value * f, BASE_UNIT[dim]
    return None, value, unit


TAXONOMY = {
    "electricity_consumption": dict(label="Total electricity consumption", dim="energy", neg=["renewable"],
        kw=["total electricity consumption", "electricity consumption", "electricity consumed", "purchased electricity",
            "electrical energy consumed", "power consumption", "power purchased", "electricity purchased", "grid electricity",
            "amount of power", "units of electricity"]),
    "renewable_electricity": dict(label="Electricity consumption from renewable sources", dim="energy", neg=[],
        kw=["electricity consumption from renewable", "renewable electricity", "electricity from renewable",
            "consumption from renewable sources", "renewable energy consumed"]),
    "total_energy_consumption": dict(label="Total energy consumption", dim="energy", neg=["renewable"],
        kw=["total energy consumption", "total energy consumed", "energy consumption"]),
    "diesel_consumption": dict(label="Diesel consumption", dim="volume", neg=[],
        kw=["diesel consumption", "diesel consumed", "high speed diesel", "consumption of diesel"]),
    "water_withdrawal": dict(label="Total water withdrawal", dim="volume", neg=[],
        kw=["total water withdrawal", "water withdrawal", "water withdrawn"]),
    "water_consumption": dict(label="Total water consumption", dim="volume", neg=[],
        kw=["total water consumption", "water consumed", "water consumption"]),
    "waste_generated": dict(label="Total waste generated", dim="mass", neg=[],
        kw=["total waste generated", "waste generated", "total waste"]),
    "scope1_emissions": dict(label="Scope 1 GHG emissions (direct)", dim="emissions", neg=[],
        kw=["scope 1 emissions", "scope 1", "scope1", "direct emissions"]),
    "scope2_emissions": dict(label="Scope 2 GHG emissions (indirect, purchased energy)", dim="emissions", neg=[],
        kw=["scope 2 emissions", "scope 2", "scope2", "indirect emissions from purchased"]),
    "scope3_emissions": dict(label="Scope 3 GHG emissions (value chain)", dim="emissions", neg=[],
        kw=["scope 3 emissions", "scope 3", "scope3", "value chain emissions"]),
    "total_employees": dict(label="Total number of employees", dim="count", neg=["female", "women"],
        kw=["total employees", "number of employees", "employee headcount"]),
    "female_employees": dict(label="Number of female / women employees", dim="count", neg=[],
        kw=["female employees", "women employees", "number of women employees", "number of female"]),
    "revenue": dict(label="Revenue / turnover", dim="currency", neg=[],
        kw=["revenue from operations", "total revenue", "turnover"]),
}
def load_taxonomy_extra():
    """Optional taxonomy_extra.json: add metrics without touching code.
    Format: {"metric_key": {"label": "...", "dim": "energy|volume|mass|emissions|currency|count", "kw": ["phrase", ...], "neg": []}}"""
    p = BASE / "taxonomy_extra.json"
    if not p.exists():
        return 0
    n = 0
    try:
        for k, v in json.loads(p.read_text(encoding="utf-8")).items():
            if k not in TAXONOMY and v.get("dim") in BASE_UNIT and v.get("kw") and not k.startswith("_"):
                TAXONOMY[k] = dict(label=v.get("label", k), dim=v["dim"], neg=v.get("neg", []), kw=v["kw"])
                n += 1
    except Exception as e:
        print("taxonomy_extra.json ignored:", e)
    return n


load_taxonomy_extra()
CALC_KEY_MAP = {"scope2_emissions": "scope2_location", "scope1_emissions": "scope1_diesel_only"}

# =====================================================================
# 3. LLM WRAPPER (optional, logged: tokens / latency / cost / errors)
# =====================================================================
_ctx = threading.local()


class LLMUnavailable(Exception):
    pass


def have_llm():
    return bool(os.getenv("ANTHROPIC_API_KEY"))


def llm(prompt, system="You are a precise ESG data analyst. Reply with JSON only when asked.", max_tokens=1500):
    key = os.getenv("ANTHROPIC_API_KEY")
    if not key:
        raise LLMUnavailable("ANTHROPIC_API_KEY not set")
    model = os.getenv("LLM_MODEL", "claude-sonnet-4-6")
    body = json.dumps({"model": model, "max_tokens": max_tokens, "system": system,
                       "messages": [{"role": "user", "content": prompt}]}).encode()
    req = urlreq.Request("https://api.anthropic.com/v1/messages", data=body, method="POST", headers={
        "content-type": "application/json", "x-api-key": key, "anthropic-version": "2023-06-01"})
    t0 = time.time()
    err, text, tin, tout = None, "", 0, 0
    try:
        with urlreq.urlopen(req, timeout=90) as r:
            data = json.loads(r.read().decode())
        text = "".join(b.get("text", "") for b in data.get("content", []))
        tin = data.get("usage", {}).get("input_tokens", 0)
        tout = data.get("usage", {}).get("output_tokens", 0)
    except Exception as e:
        err = str(e)[:300]
    lat = int((time.time() - t0) * 1000)
    cost = tin / 1e6 * float(os.getenv("PRICE_IN", "3")) + tout / 1e6 * float(os.getenv("PRICE_OUT", "15"))
    X("INSERT INTO llm_calls(run_id,task_id,agent,model,tokens_in,tokens_out,latency_ms,cost,error,ts) VALUES(?,?,?,?,?,?,?,?,?,?)",
      (getattr(_ctx, "run_id", None), getattr(_ctx, "task_id", None), getattr(_ctx, "agent", ""), model, tin, tout, lat, cost, err, now()))
    if err:
        raise RuntimeError("LLM call failed: " + err)
    return text


def parse_json(text):
    m = re.search(r"(\[.*\]|\{.*\})", text or "", re.S)
    if not m:
        raise ValueError("no JSON in LLM output")
    return json.loads(m.group(1))


# =====================================================================
# 4. DOCUMENT READERS  (PDF / scanned PDF OCR / Excel / Word / CSV / text / HTML)
# =====================================================================
def chunk_text(text, max_chars=1000):
    paras = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
    out, cur = [], ""
    for p in paras:
        if len(cur) + len(p) + 1 > max_chars and cur:
            out.append(cur)
            cur = ""
        while len(p) > max_chars:
            out.append(p[:max_chars])
            p = p[max_chars:]
        cur = (cur + "\n" + p).strip()
    if cur:
        out.append(cur)
    return out


def read_pdf(path):
    try:
        import fitz  # pymupdf
    except ImportError:
        raise RuntimeError("PyMuPDF missing: pip install pymupdf")
    chunks, doc = [], fitz.open(path)
    for i, page in enumerate(doc, start=1):
        text = page.get_text("text") or ""
        if len(text.strip()) < 30:  # scanned page -> OCR
            try:
                import pytesseract
                from PIL import Image
                pix = page.get_pixmap(dpi=200)
                img = Image.open(io.BytesIO(pix.tobytes("png")))
                text = pytesseract.image_to_string(img)
                loc_suffix = " (OCR)"
            except Exception as e:
                text, loc_suffix = "", ""
                chunks.append({"loc": f"p.{i}", "text": f"[scanned page - OCR unavailable: {str(e)[:80]}]", "struct": []})
        else:
            loc_suffix = ""
        for c in chunk_text(text):
            chunks.append({"loc": f"p.{i}{loc_suffix}", "text": c, "struct": []})
        try:  # tables keep row structure (units + values stay together)
            for t in page.find_tables().tables:
                rows = t.extract()
                for j in range(0, len(rows), 12):
                    txt = "\n".join(" | ".join((c or "").replace("\n", " ") for c in r) for r in rows[j:j + 12])
                    if txt.strip():
                        chunks.append({"loc": f"p.{i} table", "text": txt, "struct": []})
        except Exception:
            pass
    return chunks


def read_docx(path):
    import docx
    d = docx.Document(path)
    chunks, buf = [], []
    for n, p in enumerate(d.paragraphs, start=1):
        if p.text.strip():
            buf.append(p.text.strip())
        if len(buf) >= 6:
            chunks.append({"loc": f"para {n-len(buf)+1}-{n}", "text": "\n".join(buf), "struct": []})
            buf = []
    if buf:
        chunks.append({"loc": "para end", "text": "\n".join(buf), "struct": []})
    for ti, t in enumerate(d.tables, start=1):
        hint = None
        for ri, row in enumerate(t.rows, start=1):
            cells = [c.text.strip() for c in row.cells]
            if ri <= 2 and not hint:
                hint = find_year(" ".join(cells))  # header row such as "Indicator | FY 2023-24 | Unit"
            if any(cells):
                chunks.append({"loc": f"table {ti} row {ri}", "text": " | ".join(cells), "struct": [], "year": hint if ri > 1 else None})
    return chunks


def xlsx_grids(path):
    """Return [{name, hidden, grid{(r,c):val}}], handling merged cells, hidden sheets and formulas."""
    import openpyxl
    wb_v = openpyxl.load_workbook(path, data_only=True)
    wb_f = openpyxl.load_workbook(path, data_only=False)
    out = []
    for ws in wb_v.worksheets:
        wf = wb_f[ws.title]
        grid = {}
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None:
                    fv = wf.cell(c.row, c.column).value
                    if isinstance(fv, str) and fv.startswith("="):
                        v = f"[formula without cached value: {fv[:40]}]"
                if v is not None and str(v).strip() != "":
                    grid[(c.row, c.column)] = v
        for mr in ws.merged_cells.ranges:
            v = ws.cell(mr.min_row, mr.min_col).value
            if v is not None:
                for r in range(mr.min_row, mr.max_row + 1):
                    for c in range(mr.min_col, mr.max_col + 1):
                        grid[(r, c)] = v
        out.append({"name": ws.title, "hidden": ws.sheet_state != "visible", "grid": grid})
    return out


def csv_grid(path):
    grid = {}
    with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
        for r, row in enumerate(csv.reader(f), start=1):
            for c, v in enumerate(row, start=1):
                if v.strip():
                    grid[(r, c)] = v.strip()
    return [{"name": "csv", "hidden": False, "grid": grid}]


def col_letter(c):
    s = ""
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def to_number(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    if isinstance(v, str):
        s = v.replace(",", "").strip()
        if re.fullmatch(r"-?\d+(\.\d+)?", s):
            return float(s)
    return None


YEAR_RE = re.compile(r"(?:FY|F\.Y\.?|financial year|year)?\s*['’]?(20\d{2})(?:\s*[-–/]\s*(\d{2,4}))?", re.I)


def find_year(text):
    m = YEAR_RE.search(text or "")
    if not m:
        return None
    y = int(m.group(1))
    return y + 1 if m.group(2) else y  # convention: "2023-24" -> 2024 (year the FY ends)


NUM = r"\d{1,3}(?:,\d{2,3})+(?:\.\d+)?|\d+(?:\.\d+)?"
UNIT_PAT = (r"(?:(?:mt|kt|t|kg)\s?co\s?[2₂]\s?(?:e|eq)?|(?:metric\s+)?tonn?es?\s+(?:of\s+)?co\s?[2₂]\s?(?:e|eq)?|"
            r"kwh|mwh|gwh|gj|tj|mj|giga\s?joules?|tera\s?joules?|kilo\s?lit(?:re|er)s?|mega\s?lit(?:re|er)s?|kl|m3|m³|lit(?:re|er)s?|"
            r"kgs?|(?:metric\s+)?tonnes?|tons?|kt|(?:(?:inr|rs\.?|₹)\s*)?(?:crores?|lakhs?))")


def unit_in(text):
    m = re.search(r"(?<![a-z])" + UNIT_PAT + r"(?![a-z])", text or "", re.I)
    return m.group(0) if m else None


def label_key(label):
    """Longest matching taxonomy keyword wins; respects negative words."""
    t = (label or "").lower()
    best = None
    for key, d in TAXONOMY.items():
        for kw in d["kw"]:
            if re.search(r"\b" + re.escape(kw) + r"\b", t) and not any(n in t for n in d["neg"]):
                if not best or len(kw) > best[1]:
                    best = (key, len(kw))
    return best[0] if best else None


def year_near(text, start, end, default):
    """Financial year for a match: nearest year BEFORE it in the same sentence, else AFTER it in the sentence,
    else the chunk's year. Sentence boundaries: newline, '. ' and ';'."""
    cut = [text.rfind(x, 0, start) for x in ("\n", ". ", ";")]
    s0 = max(cut) + 1 if max(cut) >= 0 else 0
    nxt = [i for i in (text.find("\n", end), text.find(". ", end), text.find(";", end)) if i >= 0]
    e0 = min(nxt) if nxt else len(text)
    before = [find_year(mm.group(0)) for mm in YEAR_RE.finditer(text[s0:start])]
    if before:
        return before[-1]
    after = [find_year(mm.group(0)) for mm in YEAR_RE.finditer(text[end:e0])]
    return after[0] if after else default


def regex_metrics(text, default_year=None):
    """Deterministic fallback extraction: keyword ... number unit."""
    found = []
    year_in_chunk = find_year(text) or default_year
    for key, d in TAXONOMY.items():
        upat = UNIT_PAT + (r"|count|employees|persons|people|nos" if d["dim"] == "count" else "")
        for kw in sorted(d["kw"], key=len, reverse=True):
            pat = r"\b" + re.escape(kw) + r"\b[^\n]{0,80}?(?<![\d,.])(" + NUM + r")[\s|:,]*(" + upat + r")(?![a-z])"
            for m in re.finditer(pat, text, re.I):
                span = m.group(0).lower()
                if any(n in span for n in d["neg"]):
                    continue
                val = float(m.group(1).replace(",", ""))
                found.append(dict(key=key, raw_name=kw, value=val, unit=m.group(2), year=year_near(text, m.start(1), m.end(2), year_in_chunk), facility=None,
                                  estimated=int(any(w in (span + text[m.end():m.end() + 30].lower()) for w in ("estimat", "approx"))), confidence=0.75))
                # comparative figure in the same sentence: "... compared with 46,500 MWh in FY 2022-23"
                cm = re.match(r"[^\n.;]{0,25}?(?:compared\s+(?:with|to)|versus|vs\.?|against|from)\s+(?:[a-z ]{0,25}?)(" + NUM + r")\s*(" + upat + r")\s*(?:in|for|during)?\s*((?:FY|F\.Y\.?|financial year)?\s*['’]?20\d{2}(?:\s*[-–/]\s*\d{2,4})?)",
                              text[m.end():m.end() + 120], re.I)
                if cm and find_year(cm.group(3)):
                    found.append(dict(key=key, raw_name=kw, value=float(cm.group(1).replace(",", "")), unit=cm.group(2), year=find_year(cm.group(3)),
                                      facility=None, estimated=0, confidence=0.7))
            if any(f["key"] == key for f in found):
                break
    return found


def excel_structured(sheet):
    """Row-aware metrics from a sheet: label cell + numeric cells + unit from cell/header."""
    grid = sheet["grid"]
    if not grid:
        return {}
    rows = sorted({r for r, _ in grid})
    # header row = row (among first 12) with most text cells
    best_r, best_n = None, 0
    for r in rows[:12]:
        txt = [v for (rr, c), v in grid.items() if rr == r and isinstance(v, str)]
        # distinct labels (a merged title repeats one string) + bonus for cells that carry a year such as "FY 2023-24"
        n = len(set(txt)) + 3 * sum(1 for v in set(txt) if find_year(v))
        if n > best_n:
            best_r, best_n = r, n
    header = {c: str(v) for (r, c), v in grid.items() if r == best_r} if best_r else {}
    out = {}
    for r in rows[:5000]:
        cells = {c: v for (rr, c), v in grid.items() if rr == r}
        for c, v in cells.items():
            if not isinstance(v, str):
                continue
            key = label_key(v)
            if not key:
                continue
            row_unit = unit_in(v) or next((unit_in(str(x)) for cc, x in cells.items() if cc != c and isinstance(x, str) and unit_in(str(x)) and len(str(x)) < 25), None)
            for c2, v2 in cells.items():
                n = to_number(v2)
                if c2 == c or n is None:
                    continue
                if 1990 <= n <= 2100 and float(n).is_integer():  # year-looking cell, not a value
                    continue
                h = header.get(c2, "")
                row_year = next((int(x) for cc, x in cells.items() if cc != c2 and to_number(x) and 1990 <= to_number(x) <= 2100 and float(to_number(x)).is_integer()), None)
                unit = row_unit or unit_in(h) or ("count" if TAXONOMY[key]["dim"] == "count" else None)
                if not unit:
                    continue
                out.setdefault(r, []).append(dict(key=key, raw_name=v.strip()[:80], value=n, unit=unit,
                                                   year=find_year(h) or find_year(" ".join(str(x) for x in cells.values() if isinstance(x, str))) or row_year,
                                                   facility=None, estimated=0, confidence=0.85, loc=f"{sheet['name']}!{col_letter(c2)}{r}"))
            break
    return out


def read_grids(grids):
    chunks = []
    for sh in grids:
        struct = excel_structured(sh)
        rows = sorted({r for r, _ in sh["grid"]})
        for r in rows[:5000]:
            cells = sorted((c, v) for (rr, c), v in sh["grid"].items() if rr == r)
            txt = " | ".join(str(v) for _, v in cells)
            if not txt.strip():
                continue
            loc = f"{sh['name']}{' (hidden)' if sh['hidden'] else ''}!{col_letter(cells[0][0])}{r}:{col_letter(cells[-1][0])}{r}"
            chunks.append({"loc": loc, "text": txt, "struct": struct.get(r, [])})
    return chunks


class _Html(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts, self.links, self.skip = [], [], 0

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag in ("script", "style", "noscript"):
            self.skip += 1
        if tag == "a" and a.get("href"):
            self.links.append((a["href"], (a.get("rel") or "").lower()))
        if tag in ("p", "br", "tr", "li", "h1", "h2", "h3", "div"):
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in ("script", "style", "noscript") and self.skip:
            self.skip -= 1
        if tag in ("td", "th"):
            self.parts.append(" | ")

    def handle_data(self, d):
        if not self.skip and d.strip():
            self.parts.append(d.strip() + " ")


def html_to_text(html):
    p = _Html()
    p.feed(html)
    return re.sub(r"\n\s*\n+", "\n\n", "".join(p.parts)), p.links


# =====================================================================
# 5. INGESTION (shared by Document Extraction + Web Scraping agents)
# =====================================================================
def sha_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def register_document(path, kind="evidence", company="", year=None, source_url=None, filename=None):
    path = str(path)
    sha = sha_file(path)
    dup = Q1("SELECT id FROM documents WHERE sha=? AND kind=? AND dup_of IS NULL", (sha, kind))
    return X("INSERT INTO documents(filename,kind,path,sha,dup_of,company,year,source_url,retrieved_at,status,uploaded_at) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
             (filename or Path(path).name, kind, path, sha, dup["id"] if dup else None, company, year, source_url,
              now() if source_url else None, "uploaded", now()))


def add_metric(evidence_id, doc_id, m, method, default_year=None):
    tax = TAXONOMY.get(m["key"])
    if not tax:
        return None
    unit = m.get("unit") or ("count" if tax["dim"] == "count" else "")
    dim, nv, nu = to_base(float(m["value"]), unit)
    if dim != tax["dim"]:  # unknown unit or wrong dimension -> reject (guardrail)
        return None
    year = m.get("year") or default_year
    if Q1("SELECT id FROM metrics WHERE evidence_id=? AND metric_key=? AND value=? AND IFNULL(year,0)=IFNULL(?,0) AND IFNULL(loc,'')=IFNULL(?,'')",
          (evidence_id, m["key"], float(m["value"]), year, m.get("loc"))):
        return None
    return X("INSERT INTO metrics(evidence_id,doc_id,metric_key,raw_name,value,unit,norm_value,norm_unit,year,facility,confidence,estimated,loc,method) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
             (evidence_id, doc_id, m["key"], m.get("raw_name"), float(m["value"]), unit, nv, nu, year, m.get("facility"),
              float(m.get("confidence", 0.5)), int(m.get("estimated") or 0), m.get("loc"), method))


def llm_extract(text):
    allowed = "\n".join(f'- "{k}": {v["label"]} (dimension: {v["dim"]})' for k, v in TAXONOMY.items())
    prompt = f"""Extract ESG metrics that are EXPLICITLY stated in the text. Never compute, estimate or guess.
Allowed metric_key values:
{allowed}
Return a JSON list (empty list if none). Each item: {{"metric_key","raw_name","value"(number),"unit","year"(int FY end year or null),"facility"(string or null),"estimated"(true if text says estimated),"confidence"(0-1)}}.
Use the unit exactly as written in the text (or from the table heading in the text).
TEXT:
{text[:3500]}"""
    items = parse_json(llm(prompt, max_tokens=1200))
    out = []
    for it in items if isinstance(items, list) else []:
        try:
            out.append(dict(key=it["metric_key"], raw_name=it.get("raw_name"), value=float(it["value"]), unit=it.get("unit") or "",
                            year=int(it["year"]) if it.get("year") else None, facility=it.get("facility"),
                            estimated=int(bool(it.get("estimated"))), confidence=float(it.get("confidence", 0.7)) * 0.95))
        except Exception:
            continue
    return out


def find_question_column(sheet):
    grid = sheet["grid"]
    cols = {}
    for (r, c), v in grid.items():
        if isinstance(v, str) and len(v) > 15:
            cols.setdefault(c, []).append((r, v))
    best, best_score = None, 0
    for c, items in cols.items():
        score = sum(1 for _, v in items if "?" in v or re.search(r"\b(total|provide|details|disclose|what|how|please|number|state)\b", v, re.I))
        score += len(items) * 0.2
        if score > best_score:
            best, best_score = c, score
    return best, cols.get(best, [])


def ingest_questionnaire(doc_id):
    d = Q1("SELECT * FROM documents WHERE id=?", (doc_id,))
    ext = Path(d["path"]).suffix.lower()
    grids = csv_grid(d["path"]) if ext in (".csv", ".txt") else xlsx_grids(d["path"])
    n = 0
    for sh in grids:
        col, items = find_question_column(sh)
        if col is None:
            continue
        first_row = min((r for r, _ in items), default=0)
        for r, v in sorted(items):
            if v.strip().lower() in ("question", "questions", "particulars", "description"):
                continue
            if r == first_row and r <= 2 and "?" not in v and len(v) < 40:  # header cell, not a question
                continue
            X("INSERT INTO questions(doc_id,ref,text) VALUES(?,?,?)", (doc_id, f"{sh['name']}!{col_letter(col)}{r}", v.strip()))
            n += 1
    return n


def ingest_document(doc_id):
    d = Q1("SELECT * FROM documents WHERE id=?", (doc_id,))
    if d["kind"] == "questionnaire":
        n = ingest_questionnaire(doc_id)
        X("UPDATE documents SET status='extracted', note=? WHERE id=?", (f"{n} questions", doc_id))
        return {"doc": d["filename"], "questions": n}
    if d["dup_of"]:
        X("UPDATE documents SET status='extracted', note=? WHERE id=?", (f"duplicate of doc {d['dup_of']} - not counted as independent evidence", doc_id))
        return {"doc": d["filename"], "duplicate_of": d["dup_of"]}
    ext = Path(d["path"]).suffix.lower()
    if ext == ".pdf":
        chunks = read_pdf(d["path"])
    elif ext == ".docx":
        chunks = read_docx(d["path"])
    elif ext in (".xlsx", ".xlsm"):
        chunks = read_grids(xlsx_grids(d["path"]))
    elif ext == ".csv":
        chunks = read_grids(csv_grid(d["path"]))
    elif ext in (".html", ".htm"):
        txt, _ = html_to_text(Path(d["path"]).read_text(encoding="utf-8", errors="replace"))
        chunks = [{"loc": f"text {i+1}", "text": c, "struct": []} for i, c in enumerate(chunk_text(txt))]
    else:
        txt = Path(d["path"]).read_text(encoding="utf-8", errors="replace")
        chunks = [{"loc": f"text {i+1}", "text": c, "struct": []} for i, c in enumerate(chunk_text(txt))]
    is_primary = 0 if d["kind"] == "web" else 1
    n_ev, n_met, llm_budget = 0, 0, int(os.getenv("MAX_LLM_CHUNKS", "60"))
    for ch in chunks:
        h = hashlib.sha1(re.sub(r"\s+", " ", ch["text"].lower()).encode()).hexdigest()
        dup = Q1("SELECT id FROM evidence WHERE content_hash=? AND doc_id!=? AND dup_of IS NULL", (h, doc_id))
        ev = X("INSERT INTO evidence(doc_id,text,loc,is_primary,content_hash,dup_of) VALUES(?,?,?,?,?,?)",
               (doc_id, ch["text"], ch["loc"], is_primary, h, dup["id"] if dup else None))
        n_ev += 1
        got = list(ch["struct"])
        method = "excel_structured"
        if not got:
            got, method = regex_metrics(ch["text"], ch.get("year") or d["year"]), "regex"
            if have_llm() and llm_budget > 0 and re.search(r"\d", ch["text"]) and any(label_key(ch["text"]) or kw in ch["text"].lower() for kw in ("scope", "emission", "energy", "water", "waste", "employee", "electricity")):
                llm_budget -= 1
                try:
                    got, method = got + llm_extract(ch["text"]), "regex+llm"
                except Exception:
                    pass
        for m in got:
            m.setdefault("loc", ch["loc"])
            if add_metric(ev, doc_id, m, method, d["year"]):
                n_met += 1
    X("UPDATE documents SET status='extracted', note=? WHERE id=?", (f"{n_ev} chunks, {n_met} metrics", doc_id))
    return {"doc": d["filename"], "chunks": n_ev, "metrics": n_met}


# =====================================================================
# 6. HYBRID RETRIEVAL (BM25 + char-ngram cosine [+ optional embeddings])
# =====================================================================
STOP = set("the of and a an in to for is are was were be by on at as or with from this that it its per".split())


def toks(s):
    return [t for t in re.findall(r"[a-z0-9]+", (s or "").lower()) if t not in STOP]


def ngrams(s, n=3):
    s = re.sub(r"\s+", " ", (s or "").lower())
    return Counter(s[i:i + n] for i in range(max(0, len(s) - n + 1)))


def cosine(a, b):
    num = sum(v * b.get(k, 0) for k, v in a.items())
    den = math.sqrt(sum(v * v for v in a.values())) * math.sqrt(sum(v * v for v in b.values()))
    return num / den if den else 0.0


class Hybrid:
    def __init__(self, items):  # items: [(id, text)]
        self.ids = [i for i, _ in items]
        self.texts = [t for _, t in items]
        self.tok = [toks(t) for t in self.texts]
        self.ng = [ngrams(t) for t in self.texts]
        self.N = len(items)
        self.avg = (sum(len(t) for t in self.tok) / self.N) if self.N else 1
        self.df = Counter(w for t in self.tok for w in set(t))
        self.emb = None
        if os.getenv("USE_EMBEDDINGS") == "1" and self.N:
            try:
                from sentence_transformers import SentenceTransformer
                self.model = SentenceTransformer("all-MiniLM-L6-v2")
                self.emb = self.model.encode(self.texts, normalize_embeddings=True)
            except Exception:
                self.emb = None

    def search(self, query, k=5, allow=None):
        if not self.N:  # no evidence indexed (e.g. only a questionnaire was uploaded) -> nothing to retrieve
            return []
        qt, qn = toks(query), ngrams(query)
        bm, cs = [], []
        for i in range(self.N):
            tf = Counter(self.tok[i])
            s = 0.0
            for w in qt:
                if w in tf:
                    idf = math.log(1 + (self.N - self.df[w] + 0.5) / (self.df[w] + 0.5))
                    s += idf * tf[w] * 2.2 / (tf[w] + 1.2 * (0.25 + 0.75 * len(self.tok[i]) / self.avg))
            bm.append(s)
            cs.append(cosine(qn, self.ng[i]))
        sem = [0.0] * self.N
        if self.emb is not None:
            qe = self.model.encode([query], normalize_embeddings=True)[0]
            sem = [float(x) for x in self.emb @ qe]
        mb, mc, ms = max(bm) or 1, max(cs) or 1, max(sem) or 1
        wb, wc, ws = (0.4, 0.2, 0.4) if self.emb is not None else (0.6, 0.4, 0.0)
        scored = [(self.ids[i], wb * bm[i] / mb + wc * cs[i] / mc + ws * sem[i] / ms, bm[i], cs[i]) for i in range(self.N)
                  if allow is None or self.ids[i] in allow]
        scored.sort(key=lambda x: -x[1])
        return scored[:k]


TAX_INDEX = None
INDEXES = {}


def tax_index():
    global TAX_INDEX
    if TAX_INDEX is None:
        TAX_INDEX = Hybrid([(k, v["label"] + " " + " ".join(v["kw"])) for k, v in TAXONOMY.items()])
    return TAX_INDEX


def run_doc_ids(run_id, kinds=("evidence", "web")):
    p = get_params(run_id)
    ids = p.get("doc_ids", [])
    if not ids:
        return []
    rows = Q(f"SELECT id FROM documents WHERE id IN ({','.join('?'*len(ids))}) AND kind IN ({','.join('?'*len(kinds))})", (*ids, *kinds))
    return [r["id"] for r in rows]


def get_index(run_id, rebuild=False):
    if rebuild or run_id not in INDEXES:
        ids = run_doc_ids(run_id)
        ev = Q(f"SELECT id,text FROM evidence WHERE doc_id IN ({','.join('?'*len(ids)) or 'NULL'}) AND dup_of IS NULL", tuple(ids)) if ids else []
        INDEXES[run_id] = Hybrid([(e["id"], e["text"]) for e in ev])
    return INDEXES[run_id]


def get_params(run_id):
    r = Q1("SELECT params FROM runs WHERE id=?", (run_id,))
    return json.loads(r["params"]) if r and r["params"] else {}


def set_params(run_id, p):
    X("UPDATE runs SET params=? WHERE id=?", (json.dumps(p), run_id))


# =====================================================================
# 7. AGENT FRAMEWORK (registry, retries, logging, fault injection)
# =====================================================================
REGISTRY = {}
ALLOWED_AGENTS = []


class InjectedFault(Exception):
    pass


class AgentFailure(Exception):
    pass


class Agent:
    name, description = "", ""
    tools, input_schema, output_schema = [], {}, {}

    def run(self, run_id, params):
        raise NotImplementedError

    def set_status(self, status, err=None):
        X("UPDATE agent_registry SET status=?, last_error=COALESCE(?,last_error) WHERE name=?", (status, err, self.name))

    def execute(self, run_id, params, max_retries=2):
        task_id = X("INSERT INTO tasks(run_id,agent,status,input,started_at) VALUES(?,?,?,?,?)",
                    (run_id, self.name, "running", json.dumps({"params_keys": list(params)}), now()))
        self.set_status("running")
        _ctx.run_id, _ctx.task_id, _ctx.agent = run_id, task_id, self.name
        err = ""
        for attempt in range(max_retries + 1):
            try:
                r = Q1("SELECT fault_agent,fault_mode FROM runs WHERE id=?", (run_id,))
                if r and r["fault_agent"] == self.name and (r["fault_mode"] == "hard" or (r["fault_mode"] == "once" and attempt == 0)):
                    raise InjectedFault(f"fault injection: {self.name} ({r['fault_mode']}) attempt {attempt+1}")
                out = self.run(run_id, params)
                X("UPDATE tasks SET status='done', output=?, retries=?, error=?, ended_at=? WHERE id=?",
                  (json.dumps(out, default=str)[:4000], attempt, err or None, now(), task_id))
                self.set_status("idle")
                return out
            except Exception as e:
                err = f"{type(e).__name__}: {e}"
                X("UPDATE tasks SET status='retrying', retries=?, error=? WHERE id=?", (attempt + 1, err[:1500], task_id))
                audit(run_id, self.name, "agent_error", f"attempt {attempt+1}: {err}")
                if attempt < max_retries:
                    time.sleep(0.8 * (attempt + 1))
        X("UPDATE tasks SET status='failed', error=?, ended_at=? WHERE id=?", (err[:1500], now(), task_id))
        self.set_status("error", err[:300])
        raise AgentFailure(f"{self.name} failed after {max_retries+1} attempts: {err}")


def register(cls):
    a = cls()
    REGISTRY[a.name] = a
    X("INSERT OR REPLACE INTO agent_registry(name,description,input_schema,output_schema,tools,status) VALUES(?,?,?,?,?,?)",
      (a.name, a.description, json.dumps(a.input_schema), json.dumps(a.output_schema), json.dumps(a.tools), "idle"))
    return cls


def register_all():
    for cls in (Orchestrator, Planner, Research, WebSearch, WebScraping, DocumentExtraction, ESGMapping, RAG, Calculation,
                Compliance, Verification, ReportGeneration):
        register(cls)


# ---- Web helpers (robots.txt + rate limit + URL/time tracking) ----
_robots, _last_hit = {}, {}
UA = "ESG-Intelligence-Bot/1.0 (+student project)"


def allowed_by_robots(url):
    u = urlparse(url)
    root = f"{u.scheme}://{u.netloc}"
    if root not in _robots:
        rp = robotparser.RobotFileParser()
        try:
            rp.set_url(root + "/robots.txt")
            rp.read()
        except Exception:
            rp = None
        _robots[root] = rp
    rp = _robots[root]
    return True if rp is None else rp.can_fetch(UA, url)


def polite_get(url, binary=False):
    host = urlparse(url).netloc
    wait = 1.5 - (time.time() - _last_hit.get(host, 0))
    if wait > 0:
        time.sleep(wait)
    _last_hit[host] = time.time()
    req = urlreq.Request(url, headers={"User-Agent": UA})
    with urlreq.urlopen(req, timeout=25) as r:
        return r.read(), r.headers.get("Content-Type", "")


# =====================================================================
# 8. THE 12 AGENTS
# =====================================================================
class Orchestrator(Agent):
    name = "orchestrator"
    description = "Runs the planned workflow step by step, checkpoints every task, retries/resumes after failure."
    tools = ["agent_registry", "sqlite"]
    input_schema = {"run_id": "int"}
    output_schema = {"status": "str"}

    def run(self, run_id, params):
        return run_workflow(run_id)


class Planner(Agent):
    name = "planner"
    description = "Turns the ESG objective + available inputs into an ordered task plan."
    tools = ["llm(optional)"]
    input_schema = {"objective": "str", "urls": "list", "use_web": "bool"}
    output_schema = {"steps": "list", "reasoning": "str"}

    def run(self, run_id, params):
        use_web = bool(params.get("use_web") or params.get("urls"))
        steps = ["document_extraction", "research", "web_search", "web_scraping",
                 "rag", "calculation", "esg_mapping", "verification", "compliance", "report_generation"]
        reasoning = ("rule-based plan: all agents run; web agents do real work only when web research or URLs were requested"
                     if use_web else "rule-based plan: all agents run; web agents log 'skipped' (web research not requested)")
        if have_llm():
            try:
                resp = parse_json(llm(f"""Objective: {params.get('objective')}
Inputs: use_web={use_web}, urls={params.get('urls')}, documents={len(params.get('doc_ids', []))}.
Available ordered steps: {steps}. Return JSON {{"steps":[...subset in same order...],"reasoning":"..."}}.
You MUST keep every step (web steps skip themselves when not needed).""", max_tokens=400))
                cand = [s for s in resp.get("steps", []) if s in steps]
                must = set(steps)
                if must.issubset(cand):
                    steps, reasoning = [s for s in steps if s in cand], "LLM plan: " + str(resp.get("reasoning", ""))[:300]
            except Exception:
                pass
        X("UPDATE runs SET plan=? WHERE id=?", (json.dumps(steps), run_id))
        return {"steps": steps, "reasoning": reasoning}


class DocumentExtraction(Agent):
    name = "document_extraction"
    description = "Reads PDF (OCR if scanned) / Excel (merged, hidden, formulas) / Word / CSV; extracts metrics and questionnaire questions with page/cell refs."
    tools = ["pymupdf", "pytesseract", "openpyxl", "python-docx", "llm(optional)"]
    input_schema = {"doc_ids": "list"}
    output_schema = {"documents": "list"}

    def run(self, run_id, params):
        res = []
        for did in params.get("doc_ids", []):
            d = Q1("SELECT status FROM documents WHERE id=?", (did,))
            if d and d["status"] == "extracted":
                continue
            try:
                res.append(ingest_document(did))
            except Exception as e:
                X("UPDATE documents SET status='error', note=? WHERE id=?", (str(e)[:200], did))
                res.append({"doc_id": did, "error": str(e)[:200]})
                audit(run_id, self.name, "document_error", f"doc {did}: {e}")
        if res and all("error" in r for r in res):
            raise RuntimeError("all documents failed: " + res[0]["error"])
        return {"documents": res}


class Research(Agent):
    name = "research"
    description = "Finds evidence gaps (metrics with no evidence) and generates targeted search queries."
    tools = ["sqlite"]
    input_schema = {"company": "str"}
    output_schema = {"gaps": "list", "queries": "list"}

    def run(self, run_id, params):
        ids = run_doc_ids(run_id)
        have = set()
        if ids:
            have = {r["metric_key"] for r in Q(f"SELECT DISTINCT metric_key FROM metrics WHERE doc_id IN ({','.join('?'*len(ids))})", tuple(ids))}
        gaps = [k for k in TAXONOMY if k not in have]
        company = params.get("company") or ""
        year = params.get("year") or ""
        queries = [f"{company} {TAXONOMY[k]['label']} {year} sustainability report".strip() for k in gaps[:5]]
        p = get_params(run_id)
        p["queries"] = queries
        set_params(run_id, p)
        return {"gaps": gaps, "queries": queries}


class WebSearch(Agent):
    name = "web_search"
    description = "Searches the web (DuckDuckGo HTML) for sustainability sources for the evidence gaps."
    tools = ["duckduckgo-html"]
    input_schema = {"queries": "list"}
    output_schema = {"urls": "list"}

    def run(self, run_id, params):
        p = get_params(run_id)
        urls, errors = [], []
        if p.get("use_web"):
            for qy in p.get("queries", [])[:3]:
                try:
                    body, _ = polite_get("https://html.duckduckgo.com/html/?q=" + quote_plus(qy))
                    for href in re.findall(r'class="result__a"[^>]*href="([^"]+)"', body.decode("utf-8", "replace"))[:3]:
                        if "uddg=" in href:
                            href = unquote(parse_qs(urlparse(href).query).get("uddg", [href])[0])
                        urls.append({"url": href, "query": qy, "found_at": now()})
                except Exception as e:
                    errors.append(f"{qy}: {str(e)[:100]}")
        p["search_urls"] = [u["url"] for u in urls]
        set_params(run_id, p)
        if not p.get("use_web"):
            return {"skipped": "web research not requested", "urls": [], "errors": []}
        return {"urls": urls, "errors": errors}


class WebScraping(Agent):
    name = "web_scraping"
    description = "Fetches pages/PDFs respecting robots.txt + rate limit; follows pagination; stores URL + retrieval timestamp."
    tools = ["urllib", "robotparser"]
    input_schema = {"urls": "list"}
    output_schema = {"docs": "list"}

    def run(self, run_id, params):
        p = get_params(run_id)
        todo = list(dict.fromkeys(p.get("urls", []) + p.get("search_urls", [])))[:8]
        got, errors, seen = [], [], set()
        while todo and len(seen) < 12:
            url = todo.pop(0)
            if url in seen:
                continue
            seen.add(url)
            try:
                if not allowed_by_robots(url):
                    errors.append(f"blocked by robots.txt: {url}")
                    continue
                body, ctype = polite_get(url)
                is_pdf = "pdf" in ctype.lower() or url.lower().endswith(".pdf")
                fn = re.sub(r"[^A-Za-z0-9._-]", "_", urlparse(url).netloc + urlparse(url).path)[-80:] or "page"
                path = UPLOADS / (f"web_{int(time.time())}_{fn}" + ("" if is_pdf else ".html"))
                path.write_bytes(body)
                did = register_document(path, "web", p.get("company", ""), p.get("year"), source_url=url, filename=fn)
                ingest_document(did)
                p.setdefault("doc_ids", []).append(did)
                got.append({"url": url, "doc_id": did, "retrieved_at": now()})
                if not is_pdf:
                    _, links = html_to_text(body.decode("utf-8", "replace"))
                    for href, rel in links:
                        if "next" in rel:  # pagination
                            todo.append(urljoin(url, href))
            except Exception as e:
                errors.append(f"{url}: {str(e)[:100]}")
        set_params(run_id, p)
        if not todo and not seen:
            return {"skipped": "no URLs to scrape", "docs": [], "errors": []}
        return {"docs": got, "errors": errors}


class RAG(Agent):
    name = "rag"
    description = "Builds the hybrid (BM25 + n-gram/semantic) evidence index; separates primary vs secondary evidence; flags duplicate evidence."
    tools = ["bm25", "char-ngram", "sentence-transformers(optional)"]
    input_schema = {"doc_ids": "list"}
    output_schema = {"chunks": "int", "primary": "int", "secondary": "int", "duplicates": "int"}

    def run(self, run_id, params):
        ids = run_doc_ids(run_id)
        idx = get_index(run_id, rebuild=True)
        if not ids:
            return {"chunks": 0, "primary": 0, "secondary": 0, "duplicates": 0}
        ph = ",".join("?" * len(ids))
        s = Q1(f"SELECT SUM(is_primary=1 AND dup_of IS NULL) p, SUM(is_primary=0 AND dup_of IS NULL) s, SUM(dup_of IS NOT NULL) d FROM evidence WHERE doc_id IN ({ph})", tuple(ids))
        return {"chunks": idx.N, "primary": s["p"] or 0, "secondary": s["s"] or 0, "duplicates": s["d"] or 0,
                "embeddings": idx.emb is not None}


def best_metrics(key, doc_ids, year=None, strict=False):
    """Metrics for a key, best first. strict=True never falls back to a different year (used by calculations)."""
    if not doc_ids:
        return []
    ph = ",".join("?" * len(doc_ids))
    rows = Q(f"""SELECT m.*, d.filename, d.kind, e.is_primary FROM metrics m JOIN documents d ON d.id=m.doc_id
                 JOIN evidence e ON e.id=m.evidence_id WHERE m.metric_key=? AND m.doc_id IN ({ph}) AND d.dup_of IS NULL""", (key, *doc_ids))
    if year:
        exact = [r for r in rows if r["year"] == year]
        rows = exact if (exact or strict) else rows
    rows.sort(key=lambda r: (-(r["is_primary"] or 0), -(r["confidence"] or 0), -(r["year"] or 0)))
    return rows


class Calculation(Agent):
    name = "calculation"
    description = "Deterministic Scope 1 (diesel) / Scope 2 (location+market) / intensity with unit conversion and versioned emission factors. No LLM math."
    tools = ["python", "emission_factors table"]
    input_schema = {"metrics": "table"}
    output_schema = {"calculations": "list"}

    def run(self, run_id, params):
        ids = run_doc_ids(run_id)
        X("DELETE FROM calculations WHERE run_id=?", (run_id,))
        years = {r["year"] for r in Q(f"SELECT DISTINCT year FROM metrics WHERE doc_id IN ({','.join('?'*len(ids)) or 'NULL'}) AND metric_key IN ('electricity_consumption','diesel_consumption')", tuple(ids))} if ids else set()
        out = []
        grid, dz = get_factor("grid_india_location"), get_factor("diesel")
        for y in sorted(years, key=lambda v: (v is None, v)):
            e = (best_metrics("electricity_consumption", ids, y, strict=True) or [None])[0]
            if e and grid:
                mwh = e["norm_value"] / 1000.0
                res = mwh * grid["value"]
                out.append(self._save(run_id, "scope2_location", y, f"electricity[MWh] x grid_factor[{grid['unit']}]",
                                      {"electricity_kWh": e["norm_value"], "electricity_MWh": mwh, "factor": grid["value"], "reported": f"{e['value']} {e['unit']}"},
                                      grid["id"], res, "tCO2e", [e["evidence_id"]], f"factor {grid['version']}"))
                r = (best_metrics("renewable_electricity", ids, y, strict=True) or [None])[0]
                if r:
                    net = max(e["norm_value"] - r["norm_value"], 0) / 1000.0
                    out.append(self._save(run_id, "scope2_market_simplified", y, "(electricity - renewable)[MWh] x grid_factor (simplified: no supplier-specific factor)",
                                          {"net_MWh": net, "factor": grid["value"]}, grid["id"], net * grid["value"], "tCO2e",
                                          [e["evidence_id"], r["evidence_id"]], "market-based approximation; replace with supplier factors if available"))
            dsl = (best_metrics("diesel_consumption", ids, y, strict=True) or [None])[0]
            if dsl and dz:
                litres = dsl["norm_value"] * 1000.0
                res = litres * dz["value"] / 1000.0
                out.append(self._save(run_id, "scope1_diesel_only", y, f"diesel[L] x {dz['unit']} / 1000",
                                      {"diesel_litres": litres, "factor": dz["value"]}, dz["id"], res, "tCO2e", [dsl["evidence_id"]],
                                      "PARTIAL Scope 1 - diesel only; other fuels not included"))
            rev = (best_metrics("revenue", ids, y, strict=True) or [None])[0]
            s1 = (best_metrics("scope1_emissions", ids, y, strict=True) or [None])[0]
            s2 = (best_metrics("scope2_emissions", ids, y, strict=True) or [None])[0]
            if rev and s1 and s2 and rev["norm_value"]:
                tot = s1["norm_value"] + s2["norm_value"]
                out.append(self._save(run_id, "intensity_scope12_per_revenue", y, "(scope1+scope2)[tCO2e] / revenue[INR crore]",
                                      {"scope1": s1["norm_value"], "scope2": s2["norm_value"], "revenue_crore": rev["norm_value"]}, None,
                                      tot / rev["norm_value"], "tCO2e / INR crore", [s1["evidence_id"], s2["evidence_id"], rev["evidence_id"]], "reported inputs"))
        return {"calculations": out}

    def _save(self, run_id, name, year, formula, inputs, factor_id, result, unit, ev_ids, note):
        cid = X("INSERT INTO calculations(run_id,name,year,formula,inputs,factor_id,result,unit,evidence_ids,note) VALUES(?,?,?,?,?,?,?,?,?,?)",
                (run_id, name, year, formula, json.dumps(inputs), factor_id, result, unit, json.dumps(ev_ids), note))
        return {"id": cid, "name": name, "year": year, "result": round(result, 4), "unit": unit}


def fmt(v):
    return f"{v:,.2f}".rstrip("0").rstrip(".") if isinstance(v, float) else str(v)


def clean_question(t):
    """Remove numbering / stray digits so '1. Describe board oversight' cannot match the keyword 'scope 1'."""
    t = re.sub(r"^\s*(?:q\s*)?\d+(?:\.\d+)*[\.\):]?\s+", "", t or "", flags=re.I)
    t = re.sub(r"\[\d+\]", " ", t)
    if not re.search(r"\bscope\b", t, re.I):
        t = re.sub(r"\b\d+\b", " ", t)
    return t


class ESGMapping(Agent):
    name = "esg_mapping"
    description = "Semantically maps every questionnaire question (any wording / column layout) to metrics or evidence and writes a sourced answer."
    tools = ["hybrid retrieval", "llm(optional)"]
    input_schema = {"questions": "table"}
    output_schema = {"answers": "int"}

    def classify(self, questions):
        """question -> taxonomy key (lexical hybrid; LLM refines in batches when available)."""
        res = {}
        ti = tax_index()
        for qu in questions:
            top = ti.search(clean_question(qu["text"]), k=1)
            res[qu["id"]] = top[0][0] if top and top[0][1] >= 0.35 and top[0][2] > 0 else None
        if have_llm():
            keys = "\n".join(f'- {k}: {v["label"]}' for k, v in TAXONOMY.items())
            for i in range(0, len(questions), 25):
                batch = questions[i:i + 25]
                try:
                    resp = parse_json(llm("Map each ESG questionnaire question to ONE metric_key from the list, or null if it is not asking for one of these numeric metrics.\n"
                                          f"{keys}\nReturn JSON object {{question_id: key_or_null}}.\nQuestions:\n" +
                                          "\n".join(f'{q["id"]}: {q["text"][:300]}' for q in batch), max_tokens=800))
                    for qid, k in resp.items():
                        if int(qid) in res and (k is None or k in TAXONOMY):
                            res[int(qid)] = k
                except Exception:
                    pass
        return res

    def run(self, run_id, params):
        p = get_params(run_id)
        qdocs = [d["id"] for d in Q(f"SELECT id FROM documents WHERE kind='questionnaire' AND id IN ({','.join('?'*len(p.get('doc_ids', []))) or 'NULL'})", tuple(p.get("doc_ids", [])))]
        questions = Q(f"SELECT * FROM questions WHERE doc_id IN ({','.join('?'*len(qdocs)) or 'NULL'})", tuple(qdocs)) if qdocs else []
        ids = run_doc_ids(run_id)
        X("DELETE FROM answers WHERE run_id=?", (run_id,))
        if not questions:
            return {"answers": 0, "note": "no questionnaire uploaded"}
        keymap = self.classify(questions)
        idx = get_index(run_id)
        n = 0
        for qu in questions:
            key = keymap.get(qu["id"])
            yrs = [int(y) + (1 if m else 0) for y, m in re.findall(r"(20\d{2})(\s*[-–/]\s*\d{2,4})?", qu["text"])]
            a = None
            if key:
                want = yrs[0] if yrs else None
                ms = best_metrics(key, ids, want)
                if ms:
                    m = ms[0]
                    year_note = ""
                    if not want:
                        latest = max((r["year"] or 0) for r in ms)
                        ms = [r for r in ms if (r["year"] or 0) == latest] or ms
                        m = ms[0]
                    elif m["year"] != want:  # asked for FY X but evidence only has another / unknown year -> never auto-fill silently
                        year_note = (f"; REQUESTED FY {want} NOT FOUND - nearest evidence is FY {m['year']}" if m["year"]
                                     else f"; evidence does not state its financial year (requested FY {want})")
                    conv = f" (= {fmt(m['norm_value'])} {m['norm_unit']})" if m["unit"] != m["norm_unit"] else ""
                    a = dict(answer=f"{fmt(m['value'])} {m['unit']}{conv}" + (f" [FY {m['year']}]" if m["year"] else ""), metric_id=m["id"],
                             evidence_id=m["evidence_id"], confidence=m["confidence"],
                             status="auto_filled" if (m["confidence"] >= 0.7 and not year_note) else "needs_review", method=f"metric:{key}:{m['method']}",
                             rationale=f"Matched to {TAXONOMY[key]['label']} from {m['filename']} ({m['loc']})" + ("; value is ESTIMATED" if m["estimated"] else "") + year_note)
                    if year_note:
                        a["confidence"] = min(a["confidence"], 0.4)
                else:
                    cm = Q1("SELECT * FROM calculations WHERE run_id=? AND name=? ORDER BY year DESC LIMIT 1", (run_id, CALC_KEY_MAP.get(key, "-"))) if key in CALC_KEY_MAP else None
                    if cm:
                        evs = json.loads(cm["evidence_ids"] or "[]")
                        a = dict(answer=f"{fmt(round(cm['result'], 2))} {cm['unit']} [FY {cm['year']}] (calculated)", metric_id=None,
                                 evidence_id=evs[0] if evs else None, confidence=0.6, status="needs_review", method=f"calculation:{cm['name']}",
                                 rationale=f"No reported value found; calculated deterministically: {cm['formula']}. {cm['note']}")
                        a["calc_id"] = cm["id"]
            if a is None:  # open question -> retrieve evidence, LLM answers only from the excerpts
                hits = idx.search(qu["text"], k=3)
                if have_llm() and hits and hits[0][2] > 0:
                    ex = {h[0]: Q1("SELECT e.text,e.loc,d.filename FROM evidence e JOIN documents d ON d.id=e.doc_id WHERE e.id=?", (h[0],)) for h in hits}
                    try:
                        resp = parse_json(llm("Answer the question using ONLY the excerpts. If the answer is not present set found=false. "
                                              'Return {"found":bool,"answer":str,"evidence_id":int,"confidence":0-1}.\nQuestion: ' + qu["text"] + "\n" +
                                              "\n".join(f"[evidence_id={k}] {v['text'][:900]}" for k, v in ex.items()), max_tokens=500))
                        if resp.get("found") and int(resp.get("evidence_id", -1)) in ex:
                            a = dict(answer=str(resp["answer"])[:600], metric_id=None, evidence_id=int(resp["evidence_id"]),
                                     confidence=float(resp.get("confidence", 0.6)), status="needs_review", method="rag+llm",
                                     rationale="Answer synthesised from retrieved excerpt (LLM) - verify wording")
                    except Exception:
                        pass
            if a is None:
                a = dict(answer="", metric_id=None, evidence_id=None, confidence=0, status="not_found", method="none",
                         rationale="No evidence found in uploaded/web sources - this is a MISSING DISCLOSURE, not a non-compliance finding")
            X("INSERT INTO answers(run_id,question_id,answer,metric_id,evidence_id,calc_id,confidence,status,method,rationale) VALUES(?,?,?,?,?,?,?,?,?,?)",
              (run_id, qu["id"], a["answer"], a.get("metric_id"), a.get("evidence_id"), a.get("calc_id"), a["confidence"], a["status"], a["method"], a["rationale"]))
            n += 1
        return {"answers": n, "mapped_to_metrics": sum(1 for v in keymap.values() if v)}


class Verification(Agent):
    name = "verification"
    description = "Detects conflicts (value/unit/period/boundary/actual-vs-estimated, reported-vs-calculated), counts independent sources, validates answers. Never silently picks a value."
    tools = ["python"]
    input_schema = {"run_id": "int"}
    output_schema = {"conflicts": "int", "validated": "int"}

    def run(self, run_id, params):
        ids = run_doc_ids(run_id)
        X("DELETE FROM conflicts WHERE run_id=?", (run_id,))
        n_conf = 0
        rows = Q(f"""SELECT m.*, d.filename, d.dup_of AS ddup FROM metrics m JOIN documents d ON d.id=m.doc_id
                     WHERE m.doc_id IN ({','.join('?'*len(ids)) or 'NULL'}) AND d.dup_of IS NULL""", tuple(ids)) if ids else []
        groups = {}
        for m in rows:
            groups.setdefault((m["metric_key"], m["year"], m["facility"] or ""), []).append(m)
        for (key, year, fac), ms in groups.items():
            for i in range(len(ms)):
                for j in range(i + 1, len(ms)):
                    a, b = ms[i], ms[j]
                    if a["norm_value"] is None or b["norm_value"] is None:
                        continue
                    diff = abs(a["norm_value"] - b["norm_value"]) / max(abs(a["norm_value"]), abs(b["norm_value"]), 1e-9)
                    if diff > 0.005:
                        reason = "actual vs estimated" if a["estimated"] != b["estimated"] else \
                                 ("unit differs (values still differ after normalisation)" if unit_key(a["unit"]) != unit_key(b["unit"]) else "value mismatch")
                        reason += f" | {a['filename']} {a['loc']}: {fmt(a['value'])} {a['unit']} vs {b['filename']} {b['loc']}: {fmt(b['value'])} {b['unit']} (diff {diff*100:.1f}%)"
                        X("INSERT INTO conflicts(run_id,metric_key,year,metric_a,metric_b,reason,status) VALUES(?,?,?,?,?,?,?)",
                          (run_id, key, year, a["id"], b["id"], reason, "open"))
                        n_conf += 1
        # reported vs calculated
        for c in Q("SELECT * FROM calculations WHERE run_id=? AND name IN ('scope2_location')", (run_id,)):
            for m in best_metrics("scope2_emissions", ids, c["year"])[:1]:
                if m["year"] == c["year"] and abs(m["norm_value"] - c["result"]) / max(m["norm_value"], 1e-9) > 0.05:
                    X("INSERT INTO conflicts(run_id,metric_key,year,metric_a,metric_b,reason,status) VALUES(?,?,?,?,?,?,?)",
                      (run_id, "scope2_emissions", c["year"], m["id"], None,
                       f"reported vs calculated: reported {fmt(m['norm_value'])} tCO2e vs calculated {fmt(round(c['result'],1))} tCO2e (location-based, factor/boundary may differ)", "open"))
                    n_conf += 1
        # answer-level checks
        validated = 0
        for a in Q("SELECT * FROM answers WHERE run_id=?", (run_id,)):
            status, rationale, alts = a["status"], a["rationale"], None
            indep = 0
            if a["metric_id"]:
                m = Q1("SELECT * FROM metrics WHERE id=?", (a["metric_id"],))
                same = [x for x in rows if x["metric_key"] == m["metric_key"] and x["year"] == m["year"] and abs((x["norm_value"] or 0) - (m["norm_value"] or 0)) <= 0.005 * max(abs(m["norm_value"] or 0), 1e-9)]
                indep = len({x["doc_id"] for x in same})
                cf = Q("SELECT * FROM conflicts WHERE run_id=? AND metric_key=? AND IFNULL(year,0)=IFNULL(?,0) AND status='open'", (run_id, m["metric_key"], m["year"]))
                if cf:
                    cands = [x for x in rows if x["metric_key"] == m["metric_key"] and x["year"] == m["year"]]
                    alts = json.dumps([{"metric_id": x["id"], "value": x["value"], "unit": x["unit"], "file": x["filename"], "loc": x["loc"], "estimated": x["estimated"]} for x in cands])
                    status = "conflict"
                    rationale = "CONFLICT - " + cf[0]["reason"] + ". Evidence requested; needs human decision."
            ok = int(bool(a["evidence_id"]) and status in ("auto_filled", "approved") and (a["confidence"] or 0) >= 0.5)
            validated += ok
            X("UPDATE answers SET status=?, rationale=?, validated=?, independent_sources=?, alternatives=? WHERE id=?",
              (status, rationale + (f" | {indep} independent source(s)" if indep else ""), ok, indep, alts, a["id"]))
        return {"conflicts": n_conf, "validated": validated}


DEFAULT_RULES = {"rules": [
    {"id": "BRSR-P6-E1", "framework": "BRSR", "description": "Disclose total energy / electricity consumption", "metric_keys": ["electricity_consumption", "total_energy_consumption"], "applicable": True, "material": True},
    {"id": "BRSR-P6-E3", "framework": "BRSR", "description": "Disclose water withdrawal", "metric_keys": ["water_withdrawal"], "applicable": True, "material": True},
    {"id": "BRSR-P6-E7a", "framework": "BRSR", "description": "Disclose Scope 1 emissions", "metric_keys": ["scope1_emissions"], "applicable": True, "material": True},
    {"id": "BRSR-P6-E7b", "framework": "BRSR", "description": "Disclose Scope 2 emissions", "metric_keys": ["scope2_emissions"], "applicable": True, "material": True},
    {"id": "BRSR-P6-E9", "framework": "BRSR", "description": "Disclose waste generated", "metric_keys": ["waste_generated"], "applicable": True, "material": True},
    {"id": "IFRS-S2-29a3", "framework": "IFRS S2", "description": "Disclose Scope 3 emissions", "metric_keys": ["scope3_emissions"], "applicable": True, "material": False},
    {"id": "EXAMPLE-LIMIT", "framework": "Custom", "description": "Example limit rule: water consumption must not exceed max (edit/remove)", "metric_keys": ["water_consumption"], "applicable": False, "material": True, "max_norm_value": 1000000}
]}


class Compliance(Agent):
    name = "compliance"
    description = "Configurable framework rules (compliance_rules.json): applicability + materiality check, then disclosed / MISSING DISCLOSURE / NON-COMPLIANCE."
    tools = ["json rules"]
    input_schema = {"rules": "json"}
    output_schema = {"findings": "list"}

    def run(self, run_id, params):
        rules = json.loads(RULES_PATH.read_text(encoding="utf-8")).get("rules", [])
        ids = run_doc_ids(run_id)
        X("DELETE FROM compliance_findings WHERE run_id=?", (run_id,))
        out = []
        open_keys = {c["metric_key"] for c in Q("SELECT metric_key FROM conflicts WHERE run_id=? AND status='open'", (run_id,))}
        for r in rules:
            if not r.get("applicable", True) or not r.get("material", True):
                st, det = "not_applicable", "Rule not applicable or not material per configuration - no finding raised"
            else:
                ms = [m for k in r["metric_keys"] for m in best_metrics(k, ids)]
                calc = any(Q1("SELECT id FROM calculations WHERE run_id=? AND name=?", (run_id, CALC_KEY_MAP[k])) for k in r["metric_keys"] if k in CALC_KEY_MAP)
                if ms:
                    if r.get("max_norm_value") is not None and max(m["norm_value"] for m in ms) > r["max_norm_value"]:
                        st, det = "non_compliance", f"Evidence shows value {fmt(max(m['norm_value'] for m in ms))} above limit {r['max_norm_value']} ({ms[0]['filename']} {ms[0]['loc']})"
                    elif any(k in open_keys for k in r["metric_keys"]):
                        st, det = "needs_resolution", "Disclosed but conflicting values exist - resolve conflict before reporting"
                    else:
                        st, det = "disclosed", f"Evidence: {ms[0]['filename']} {ms[0]['loc']}"
                elif calc:
                    st, det = "partially_evidenced", "No reported value; only a deterministic calculation exists - request reported figure"
                else:
                    st, det = "missing_disclosure", "No evidence found. This is a MISSING DISCLOSURE (request data from the owner) - NOT a non-compliance finding"
            X("INSERT INTO compliance_findings(run_id,rule_id,framework,description,status,detail) VALUES(?,?,?,?,?,?)",
              (run_id, r["id"], r["framework"], r["description"], st, det))
            out.append({"rule": r["id"], "status": st})
        return {"findings": out}


class ReportGeneration(Agent):
    name = "report_generation"
    description = "Writes the filled questionnaire (answer + source + status columns) and an audit workbook with conflicts, calculations, compliance."
    tools = ["openpyxl"]
    input_schema = {"run_id": "int"}
    output_schema = {"files": "list"}

    def run(self, run_id, params):
        return {"files": build_report(run_id)}


def build_report(run_id):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    files = []
    answers = Q("""SELECT a.*, q.text qtext, q.ref, q.doc_id qdoc, e.loc eloc, d.filename src, d.source_url
                   FROM answers a JOIN questions q ON q.id=a.question_id LEFT JOIN evidence e ON e.id=a.evidence_id
                   LEFT JOIN documents d ON d.id=e.doc_id WHERE a.run_id=? ORDER BY a.id""", (run_id,))
    # 1) auto-fill a copy of every uploaded Excel questionnaire
    for qd in {a["qdoc"] for a in answers}:
        doc = Q1("SELECT * FROM documents WHERE id=?", (qd,))
        if Path(doc["path"]).suffix.lower() in (".xlsx", ".xlsm"):
            wb = openpyxl.load_workbook(doc["path"])
            heads = {}
            for a in [x for x in answers if x["qdoc"] == qd]:
                sheet, cell = a["ref"].split("!")
                ws = wb[sheet]
                row = int(re.sub(r"[A-Z]+", "", cell))
                if sheet not in heads:
                    mc = ws.max_column
                    # the buyer's own "Answer / Response" column (if any) gets the answer; evidence columns are appended after it
                    ans_col = None
                    for hr in range(1, max(2, row)):
                        for c in range(1, mc + 1):
                            hv = ws.cell(hr, c).value
                            if isinstance(hv, str) and re.match(r"\s*(answer|response|supplier response|your response)\b", hv, re.I):
                                ans_col = c
                    hdr_row = 1
                    for hr in range(1, row):
                        if ans_col and isinstance(ws.cell(hr, ans_col).value, str):
                            hdr_row = hr
                    heads[sheet] = (mc, ans_col, hdr_row)
                    for i, h in enumerate(("AI Answer" if not ans_col else "AI Answer (copy)", "Source (file / page-cell)", "Status", "Confidence", "Rationale")):
                        ws.cell(hdr_row, mc + 1 + i, h).font = Font(bold=True)
                mc, ans_col, _hr = heads[sheet]
                src = f"{a['src'] or ''} {a['eloc'] or ''}" + (f" <{a['source_url']}>" if a["source_url"] else "")
                for i, v in enumerate((a["answer"], src.strip(), a["status"], a["confidence"], a["rationale"])):
                    ws.cell(row, mc + 1 + i, v)
                if ans_col and not ws.cell(row, ans_col).value:  # never present an unresolved value as final
                    if a["status"] in ("auto_filled", "approved") and a["answer"]:
                        ws.cell(row, ans_col, a["answer"])
                    elif a["status"] == "needs_review" and a["answer"]:
                        ws.cell(row, ans_col, "[DRAFT - needs review] " + a["answer"])
                    elif a["status"] == "conflict":
                        ws.cell(row, ans_col, "[CONFLICT - pending human decision, see audit report]")
            p = OUT / f"run{run_id}_filled_{Path(doc['path']).stem}.xlsx"
            wb.save(p)
            files.append(str(p))
    # 2) audit workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Questionnaire"
    ws.append(["Question", "Answer", "Status", "Validated", "Confidence", "Source file", "Page/Cell", "Independent sources", "Rationale"])
    for a in answers:
        ws.append([a["qtext"], a["answer"], a["status"], a["validated"], a["confidence"], a["src"], a["eloc"], a["independent_sources"], a["rationale"]])
    for title, sql, cols in (
        ("Conflicts", "SELECT metric_key,year,reason,status,resolution FROM conflicts WHERE run_id=?", ["metric", "year", "reason", "status", "resolution"]),
        ("Calculations", "SELECT name,year,formula,inputs,result,unit,note FROM calculations WHERE run_id=?", ["name", "year", "formula", "inputs", "result", "unit", "note"]),
        ("Compliance", "SELECT rule_id,framework,description,status,detail FROM compliance_findings WHERE run_id=?", ["rule", "framework", "description", "status", "detail"]),
        ("Approvals", "SELECT ts,actor,action,answer_id,conflict_id,note FROM approvals WHERE run_id=?", ["time", "actor", "action", "answer", "conflict", "note"])):
        s = wb.create_sheet(title)
        s.append(cols)
        for r in Q(sql, (run_id,)):
            s.append(list(r.values()))
    p = OUT / f"run{run_id}_esg_report.xlsx"
    wb.save(p)
    files.append(str(p))
    return files


# =====================================================================
# 9. WORKFLOW ENGINE (checkpoint + resume)
# =====================================================================
STEP_ORDER = ["planner", "document_extraction", "research", "web_search", "web_scraping", "rag", "calculation", "esg_mapping",
              "verification", "compliance", "report_generation"]


def run_workflow(run_id):
    run = Q1("SELECT * FROM runs WHERE id=?", (run_id,))
    params = get_params(run_id)
    X("UPDATE runs SET status='running', ended_at=NULL WHERE id=?", (run_id,))
    otask = X("INSERT INTO tasks(run_id,agent,status,started_at) VALUES(?,?,?,?)", (run_id, "orchestrator", "running", now()))
    audit(run_id, "orchestrator", "workflow_started" if run["current_step"] is None else "workflow_resumed", run["objective"])
    try:
        plan = json.loads(run["plan"]) if run["plan"] else None
        for step in (["planner"] if plan is None else []) + (plan or []):
            if step != "planner" and not plan:
                break
            done = Q1("SELECT id FROM tasks WHERE run_id=? AND agent=? AND status='done'", (run_id, step))
            if done:
                continue  # checkpoint: already completed in an earlier attempt
            X("UPDATE runs SET current_step=? WHERE id=?", (step, run_id))
            time.sleep(float(params.get("pace") or 0))  # demo pacing so agents are visible live
            REGISTRY[step].execute(run_id, get_params(run_id))
            if step == "planner":
                plan = json.loads(Q1("SELECT plan FROM runs WHERE id=?", (run_id,))["plan"])
                for s in plan:
                    done = Q1("SELECT id FROM tasks WHERE run_id=? AND agent=? AND status='done'", (run_id, s))
                    if done:
                        continue
                    X("UPDATE runs SET current_step=? WHERE id=?", (s, run_id))
                    time.sleep(float(get_params(run_id).get("pace") or 0))
                    REGISTRY[s].execute(run_id, get_params(run_id))
                break
        X("UPDATE runs SET status='completed', current_step='finished', ended_at=? WHERE id=?", (now(), run_id))
        X("UPDATE tasks SET status='done', ended_at=? WHERE id=?", (now(), otask))
        audit(run_id, "orchestrator", "workflow_completed", "")
        return {"status": "completed"}
    except Exception as e:
        X("UPDATE runs SET status='failed', ended_at=? WHERE id=?", (now(), run_id))
        X("UPDATE tasks SET status='failed', error=?, ended_at=? WHERE id=?", (str(e)[:500], now(), otask))
        audit(run_id, "orchestrator", "workflow_failed", str(e)[:500])
        return {"status": "failed", "error": str(e)}


def start_run(objective, params, fault_agent="", fault_mode=""):
    rid = X("INSERT INTO runs(objective,status,params,fault_agent,fault_mode,started_at) VALUES(?,?,?,?,?,?)",
            (objective, "queued", json.dumps(params), fault_agent or "", fault_mode or "", now()))
    audit(rid, "user", "run_created", json.dumps({k: v for k, v in params.items() if k != "queries"})[:500])
    threading.Thread(target=run_workflow, args=(rid,), daemon=True).start()
    return rid


def resume_run(rid):
    X("UPDATE runs SET fault_agent='', fault_mode='' WHERE id=?", (rid,))
    audit(rid, "user", "resume_requested", "fault injection cleared; continuing from last checkpoint")
    threading.Thread(target=run_workflow, args=(rid,), daemon=True).start()


# =====================================================================
# 10. EVALUATION (ground-truth accuracy scores)
# =====================================================================
def read_csv_rows(src):
    text = src.decode("utf-8-sig") if isinstance(src, bytes) else Path(src).read_text(encoding="utf-8-sig")
    return list(csv.DictReader(io.StringIO(text)))


def evaluate(run_id, metrics_csv=None, answers_csv=None):
    ids = run_doc_ids(run_id)
    res = {"run_id": run_id}
    if metrics_csv:
        gt = read_csv_rows(metrics_csv)  # columns: metric_key,value,unit,year (year optional)
        hit = 0
        for g in gt:
            dim, nv, _ = to_base(float(g["value"]), g["unit"])
            cands = best_metrics(g["metric_key"], ids, int(g["year"]) if g.get("year") else None)
            ok = any(abs(c["norm_value"] - nv) <= 0.01 * max(abs(nv), 1e-9) and (not g.get("year") or c["year"] == int(g["year"])) for c in cands)
            hit += ok
        extracted = Q1(f"SELECT COUNT(*) n FROM metrics WHERE doc_id IN ({','.join('?'*len(ids)) or 'NULL'})", tuple(ids))["n"] if ids else 0
        res["extraction_accuracy_recall"] = round(hit / len(gt), 4) if gt else None
        res["extraction_ground_truth_rows"], res["extraction_hits"], res["metrics_extracted_total"] = len(gt), hit, extracted
    ans = Q("SELECT a.*, q.text qtext FROM answers a JOIN questions q ON q.id=a.question_id WHERE a.run_id=?", (run_id,))
    if answers_csv:
        gt = read_csv_rows(answers_csv)  # columns: question_contains,expected_value,expected_unit
        ok_n = 0
        for g in gt:
            a = next((x for x in ans if g["question_contains"].lower() in x["qtext"].lower()), None)
            if a and a["answer"]:
                m = re.search(r"(" + NUM + r")", a["answer"])
                if m:
                    got = float(m.group(1).replace(",", ""))
                    exp = float(g["expected_value"])
                    # unit-aware: "85,000 litres" must equal an expected "85 kL"
                    gu = re.split(r"[(\[=]", a["answer"][m.end():].strip())[0].strip()
                    gd, gv, _ = to_base(got, gu)
                    ed, ev_, _ = to_base(exp, g.get("expected_unit") or "")
                    if gd and gd == ed:
                        got, exp = gv, ev_
                    ok_n += abs(got - exp) <= 0.01 * max(abs(exp), 1e-9)
        res["autofill_accuracy"], res["autofill_ground_truth_rows"] = (round(ok_n / len(gt), 4) if gt else None), len(gt)
    answered = [a for a in ans if a["status"] != "not_found"]
    res["evidence_coverage"] = round(sum(1 for a in ans if a["evidence_id"]) / len(ans), 4) if ans else None
    res["validation_pass_rate"] = round(sum(a["validated"] for a in answered) / len(answered), 4) if answered else None
    res["questions_total"], res["questions_answered"] = len(ans), len(answered)
    return res


# =====================================================================
# 11. FASTAPI APP + DASHBOARD
# =====================================================================
def build_dataset(dest):
    """Writes a realistic sample ESG dataset: evidence files, a BLANK buyer questionnaire, and ground truth.
    Agents get ONLY evidence + blank questionnaire. Ground truth is used only by the Accuracy tab."""
    import shutil
    dest = Path(dest)
    ev, qd, gt = dest / "evidence", dest / "questionnaire", dest / "ground_truth"
    for d in (ev, qd, gt):
        d.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d%H%M%S%f")  # keeps files unique so repeat demos are not flagged as duplicates
    # FY 2023-24 = current year; FY 2022-23 = comparative
    cur = [("Total electricity consumption", "12,450", "MWh"), ("Electricity consumption from renewable sources", "3,110", "MWh"),
           ("Diesel consumption", "85,000", "litres"), ("Total water withdrawal", "148,000", "kL"),
           ("Total waste generated", "1,840", "tonnes"), ("Scope 1 emissions", "4,120", "tCO2e"), ("Scope 2 emissions", "9,980", "tCO2e")]
    prev = [("Total electricity consumption", "11,900", "MWh"), ("Scope 1 emissions", "4,350", "tCO2e"), ("Scope 2 emissions", "9,720", "tCO2e")]
    rows = [(f"{n} (FY 2023-24)", v, u) for n, v, u in cur] + [(f"{n} (FY 2022-23)", v, u) for n, v, u in prev]
    story = [("About GreenField Industries", "GreenField Industries Ltd is a mid-sized auto-components manufacturer with three plants in southern India. "
              "This report covers our environmental and social performance for the financial year 2023-24."),
             ("Our approach", "Our sustainability committee reports to the Board. We target a steady rise in renewable electricity, lower water intensity "
              "and zero waste to landfill from our largest plant. Data in this report is drawn from plant meters and finance records."),
             ("Key performance data", "The table below lists our headline ESG indicators with the year each figure refers to.")]
    rep = ev / "01_GreenField_Sustainability_Report_FY2023-24"
    try:
        import docx
        d = docx.Document()
        d.core_properties.title = "GreenField Sustainability Report " + stamp
        d.add_heading("GreenField Industries Ltd - Sustainability Report FY 2023-24", 0)
        for h, t in story:
            d.add_heading(h, 1)
            d.add_paragraph(t)
        tb = d.add_table(rows=1, cols=3)
        tb.style = "Table Grid"
        for c, h in zip(tb.rows[0].cells, ("Indicator", "Value", "Unit")):
            c.text = h
        for r in rows:
            for c, v in zip(tb.add_row().cells, r):
                c.text = v
        rep = rep.with_suffix(".docx")
        d.save(rep)
    except Exception:
        rep = rep.with_suffix(".txt")
        rep.write_text("GreenField Industries Ltd - Sustainability Report FY 2023-24\n\n" + "\n\n".join(t for _, t in story) + "\n\n" +
                       "\n".join(f"{n} | {v} | {u}" for n, v, u in rows) + "\n", encoding="utf-8")
    dup = ev / ("01_GreenField_Sustainability_Report_FY2023-24_COPY" + rep.suffix)
    shutil.copy(rep, dup)  # identical file -> shows duplicate-evidence detection
    sup = ev / "03_Supplier_Energy_Disclosure_FY2023-24.txt"
    sup.write_text("Supplier energy disclosure sheet - GreenField Industries Ltd, FY 2023-24.\n\n"
                   "Total electricity consumption 13,100 MWh (estimated from billing, not metered).\n", encoding="utf-8")
    import openpyxl
    wb = openpyxl.Workbook()
    wb.properties.title = "GreenField plant workbook " + stamp
    ws = wb.active
    ws.title = "ESG data"
    ws.append(["Parameter", "Unit", "FY 2022-23", "FY 2023-24"])
    for r in (("Total water consumption", "kL", 91200, 96500), ("Total energy consumption", "GJ", 201300, 215400),
              ("Total employees", "count", 4060, 4210), ("Female employees", "count", 770, 812),
              ("Revenue from operations", "INR crore", 2180, 2350)):
        ws.append(list(r))
    xl = ev / "02_Plant_Data_Workbook_FY2023-24.xlsx"
    wb.save(xl)
    qs = ["What is the total electricity consumption in FY 2023-24 (in MWh)?",
          "Provide electricity consumption from renewable sources in FY 2023-24.",
          "Provide total energy consumption in FY 2023-24 (in GJ).",
          "Provide diesel consumption in FY 2023-24 (in kilolitres).",
          "Provide total water withdrawal in FY 2023-24 (in kilolitres).",
          "Provide total water consumption in FY 2023-24 (in kilolitres).",
          "Provide total waste generated in FY 2023-24 (in tonnes).",
          "What are the Scope 1 GHG emissions in FY 2023-24?",
          "What are the Scope 2 GHG emissions in FY 2023-24?",
          "What are the Scope 3 GHG emissions in FY 2023-24?",
          "Provide the total number of employees in FY 2023-24.",
          "Provide the number of female employees in FY 2023-24.",
          "Provide revenue from operations in FY 2023-24 (in INR crore).",
          "What was the total electricity consumption in FY 2022-23 (in MWh)?"]
    qb = openpyxl.Workbook()
    qb.properties.title = "Buyer ESG questionnaire " + stamp
    qs_ws = qb.active
    qs_ws.title = "Questionnaire"
    qs_ws.append(["S.No", "Question", "Answer", "Remarks"])
    for i, t in enumerate(qs, 1):
        qs_ws.append([i, t, None, None])
    qf = qd / "Buyer_ESG_Questionnaire_BLANK.xlsx"
    qb.save(qf)
    (gt / "gt_metrics.csv").write_text(
        "metric_key,value,unit,year\nelectricity_consumption,12450,MWh,2024\nrenewable_electricity,3110,MWh,2024\n"
        "diesel_consumption,85,kL,2024\nwater_withdrawal,148000,kL,2024\nwaste_generated,1840,tonnes,2024\n"
        "scope1_emissions,4120,tCO2e,2024\nscope2_emissions,9980,tCO2e,2024\nelectricity_consumption,11900,MWh,2023\n"
        "scope1_emissions,4350,tCO2e,2023\nscope2_emissions,9720,tCO2e,2023\nwater_consumption,96500,kL,2024\n"
        "total_energy_consumption,215400,GJ,2024\ntotal_employees,4210,count,2024\nfemale_employees,812,count,2024\n"
        "revenue,2350,INR crore,2024\n", encoding="utf-8")
    (gt / "gt_answers.csv").write_text(
        "question_contains,expected_value,expected_unit\ntotal electricity consumption in FY 2023-24,12450,MWh\n"
        "renewable sources,3110,MWh\ntotal energy consumption,215400,GJ\ndiesel consumption,85,kL\n"
        "total water withdrawal,148000,kL\ntotal water consumption,96500,kL\ntotal waste generated,1840,tonnes\n"
        "Scope 1,4120,tCO2e\nScope 2,9980,tCO2e\ntotal number of employees,4210,count\nfemale employees,812,count\n"
        "revenue from operations,2350,INR crore\ntotal electricity consumption in FY 2022-23,11900,MWh\n", encoding="utf-8")
    (dest / "README.txt").write_text(
        "GreenField Industries Ltd - sample ESG dataset (synthetic)\n"
        "evidence/       -> upload as Evidence (report, plant workbook, supplier sheet, an exact duplicate of the report)\n"
        "questionnaire/  -> upload as Questionnaire (BLANK: the agents fill it)\n"
        "ground_truth/   -> only for the Accuracy tab, never read by the agents\n"
        "Built-in challenges: unit conversion (litres -> kL), two years, supplier estimate that conflicts with the report,\n"
        "an exact duplicate file, and Scope 3 that is not disclosed anywhere.\n", encoding="utf-8")
    return {"evidence": [rep, xl, sup, dup], "questionnaire": qf, "dir": dest}


def make_demo():
    """One-click live demo: builds the sample dataset, registers it and starts a paced run."""
    ds = build_dataset(UPLOADS / ("demo_" + datetime.now().strftime("%Y%m%d-%H%M%S-%f")))
    company = "GreenField Industries Ltd"
    ids = [register_document(f, "evidence", company, 2024) for f in ds["evidence"]]
    ids.append(register_document(ds["questionnaire"], "questionnaire", company, 2024))
    params = {"objective": "Live demo: auto-fill buyer ESG questionnaire", "company": company, "year": 2024,
              "doc_ids": ids, "urls": [], "use_web": False, "pace": 0.8}
    return start_run(params["objective"], params)


def create_app():
    from fastapi import FastAPI, UploadFile, File, Form, HTTPException
    from fastapi.responses import HTMLResponse, FileResponse
    from typing import List, Optional
    app = FastAPI(title="TraceESG")
    init_db()
    register_all()

    @app.get("/", response_class=HTMLResponse)
    def home():
        return HTML

    @app.get("/api/health")
    def health():
        return {"ok": True, "llm": have_llm(), "model": os.getenv("LLM_MODEL", "claude-sonnet-4-6")}

    @app.get("/api/agents")
    def agents():
        return Q("SELECT * FROM agent_registry")

    @app.post("/api/documents")
    async def upload(files: List[UploadFile] = File(...), kind: str = Form("evidence"), company: str = Form(""), year: Optional[str] = Form(None)):
        out = []
        for f in files:
            p = UPLOADS / f"{int(time.time()*1000)}_{re.sub(r'[^A-Za-z0-9._-]', '_', f.filename)}"
            p.write_bytes(await f.read())
            did = register_document(p, kind, company, int(year) if year and year.isdigit() else None, filename=f.filename)
            out.append(Q1("SELECT id,filename,kind,dup_of FROM documents WHERE id=?", (did,)))
        return out

    @app.get("/api/documents")
    def docs():
        return Q("SELECT id,filename,kind,status,note,dup_of,company,year,source_url,retrieved_at,uploaded_at FROM documents ORDER BY id DESC")

    @app.post("/api/runs")
    def new_run(body: dict):
        ids = body.get("doc_ids") or [d["id"] for d in Q("SELECT id FROM documents WHERE status!='error'")]
        params = {"objective": body.get("objective", ""), "company": body.get("company", ""), "year": body.get("year"),
                  "doc_ids": ids, "urls": [u for u in body.get("urls", []) if u.strip()], "use_web": bool(body.get("use_web"))}
        if not ids:
            raise HTTPException(400, "upload at least one document first")
        return {"run_id": start_run(body.get("objective", "ESG run"), params, body.get("fault_agent", ""), body.get("fault_mode", ""))}

    @app.get("/api/runs")
    def runs():
        return Q("""SELECT r.id,r.objective,r.status,r.current_step,r.started_at,r.ended_at,
                    (SELECT COUNT(*) FROM answers a WHERE a.run_id=r.id) q,
                    (SELECT COUNT(*) FROM answers a WHERE a.run_id=r.id AND a.status IN ('auto_filled','approved')) filled,
                    (SELECT COUNT(*) FROM conflicts c WHERE c.run_id=r.id AND c.status='open') conflicts
                    FROM runs r ORDER BY r.id DESC LIMIT 50""")

    @app.get("/api/runs/{rid}")
    def run_detail(rid: int):
        r = Q1("SELECT * FROM runs WHERE id=?", (rid,))
        if not r:
            raise HTTPException(404)
        r["tasks"] = Q("SELECT id,agent,status,retries,error,started_at,ended_at,output FROM tasks WHERE run_id=? ORDER BY id", (rid,))
        return r

    @app.post("/api/runs/{rid}/resume")
    def resume(rid: int):
        resume_run(rid)
        return {"ok": True}

    @app.get("/api/runs/{rid}/answers")
    def r_answers(rid: int):
        return Q("""SELECT a.*, q.text question, q.ref qref, e.loc eloc, d.filename src, d.source_url, d.kind skind, e.is_primary
                    FROM answers a JOIN questions q ON q.id=a.question_id LEFT JOIN evidence e ON e.id=a.evidence_id
                    LEFT JOIN documents d ON d.id=e.doc_id WHERE a.run_id=? ORDER BY a.id""", (rid,))

    @app.get("/api/runs/{rid}/conflicts")
    def r_conf(rid: int):
        rows = Q("SELECT * FROM conflicts WHERE run_id=?", (rid,))
        for c in rows:
            for side, mid in (("a", c["metric_a"]), ("b", c["metric_b"])):
                c[side] = Q1("SELECT m.value,m.unit,m.estimated,m.loc,m.year,d.filename FROM metrics m JOIN documents d ON d.id=m.doc_id WHERE m.id=?", (mid,)) if mid else None
        return rows

    @app.get("/api/runs/{rid}/calculations")
    def r_calc(rid: int):
        return Q("""SELECT c.*, f.source factor_source, f.version factor_version, f.value factor_value FROM calculations c
                    LEFT JOIN emission_factors f ON f.id=c.factor_id WHERE c.run_id=?""", (rid,))

    @app.get("/api/runs/{rid}/compliance")
    def r_comp(rid: int):
        return Q("SELECT * FROM compliance_findings WHERE run_id=?", (rid,))

    @app.get("/api/runs/{rid}/monitoring")
    def r_mon(rid: int):
        return {"llm_calls": Q("SELECT * FROM llm_calls WHERE run_id=? ORDER BY id DESC LIMIT 100", (rid,)),
                "totals": Q1("SELECT COUNT(*) calls, COALESCE(SUM(tokens_in),0) tin, COALESCE(SUM(tokens_out),0) tout, COALESCE(SUM(cost),0) cost, COALESCE(AVG(latency_ms),0) lat, SUM(error IS NOT NULL) errors FROM llm_calls WHERE run_id=?", (rid,)),
                "per_agent": Q("""SELECT agent, COUNT(*) tasks, SUM(status='failed') failed, SUM(retries) retries,
                                  ROUND(AVG((julianday(ended_at)-julianday(started_at))*86400),1) avg_seconds FROM tasks WHERE run_id=? GROUP BY agent""", (rid,)),
                "llm_per_agent": Q("SELECT agent, COUNT(*) calls, SUM(tokens_in+tokens_out) tokens, ROUND(SUM(cost),4) cost FROM llm_calls WHERE run_id=? GROUP BY agent", (rid,))}

    @app.get("/api/runs/{rid}/audit")
    def r_audit(rid: int):
        return {"events": Q("SELECT * FROM audit WHERE run_id=? ORDER BY id", (rid,)), "approvals": Q("SELECT * FROM approvals WHERE run_id=? ORDER BY id", (rid,))}

    @app.get("/api/answers/{aid}/lineage")
    def lineage(aid: int):
        a = Q1("SELECT * FROM answers WHERE id=?", (aid,))
        if not a:
            raise HTTPException(404)
        return {"answer": a, "question": Q1("SELECT * FROM questions WHERE id=?", (a["question_id"],)),
                "evidence": Q1("SELECT e.*, d.filename, d.source_url, d.retrieved_at FROM evidence e JOIN documents d ON d.id=e.doc_id WHERE e.id=?", (a["evidence_id"],)) if a["evidence_id"] else None,
                "metric": Q1("SELECT * FROM metrics WHERE id=?", (a["metric_id"],)) if a["metric_id"] else None,
                "calculation": Q1("SELECT * FROM calculations WHERE id=?", (a["calc_id"],)) if a["calc_id"] else None,
                "tasks": Q("SELECT id,agent,status,started_at,ended_at FROM tasks WHERE run_id=? AND agent IN ('document_extraction','rag','calculation','esg_mapping','verification') AND status='done'", (a["run_id"],)),
                "approvals": Q("SELECT * FROM approvals WHERE answer_id=?", (aid,))}

    @app.post("/api/answers/{aid}/decision")
    def decide(aid: int, body: dict):
        a = Q1("SELECT * FROM answers WHERE id=?", (aid,))
        act = body.get("action")
        if act not in ("approve", "reject"):
            raise HTTPException(400, "action must be approve or reject")
        X("UPDATE answers SET status=?, validated=? WHERE id=?", ("approved" if act == "approve" else "rejected", 1 if act == "approve" and a["evidence_id"] else 0, aid))
        X("INSERT INTO approvals(run_id,answer_id,action,actor,note,ts) VALUES(?,?,?,?,?,?)", (a["run_id"], aid, act, body.get("actor", "reviewer"), body.get("note", ""), now()))
        audit(a["run_id"], body.get("actor", "reviewer"), f"answer_{act}d", f"answer {aid}")
        return {"ok": True}

    @app.post("/api/conflicts/{cid}/resolve")
    def resolve(cid: int, body: dict):
        c = Q1("SELECT * FROM conflicts WHERE id=?", (cid,))
        m = Q1("SELECT m.*, d.filename FROM metrics m JOIN documents d ON d.id=m.doc_id WHERE m.id=?", (body.get("chosen_metric_id"),))
        if not c or not m:
            raise HTTPException(400, "conflict or chosen metric not found")
        X("UPDATE conflicts SET status='resolved', resolution=? WHERE id=?", (f"human chose metric {m['id']} ({m['filename']} {m['loc']}): {body.get('note','')}", cid))
        for a in Q("SELECT a.id FROM answers a WHERE a.run_id=? AND a.status='conflict' AND a.metric_id IN (SELECT id FROM metrics WHERE metric_key=? AND IFNULL(year,0)=IFNULL(?,0))", (c["run_id"], c["metric_key"], c["year"])):
            X("UPDATE answers SET answer=?, metric_id=?, evidence_id=?, status='approved', validated=1, rationale=? WHERE id=?",
              (f"{fmt(m['value'])} {m['unit']}" + (f" [FY {m['year']}]" if m["year"] else ""), m["id"], m["evidence_id"], f"Conflict resolved by human: {body.get('note','')}", a["id"]))
        X("INSERT INTO approvals(run_id,conflict_id,action,actor,note,ts) VALUES(?,?,?,?,?,?)", (c["run_id"], cid, "resolve_conflict", body.get("actor", "reviewer"), body.get("note", ""), now()))
        audit(c["run_id"], body.get("actor", "reviewer"), "conflict_resolved", f"conflict {cid} -> metric {m['id']}")
        return {"ok": True}

    @app.post("/api/runs/{rid}/report")
    def regen(rid: int):
        return {"files": [Path(f).name for f in build_report(rid)]}

    @app.get("/api/runs/{rid}/report")
    def report(rid: int):
        if not Q1("SELECT id FROM answers WHERE run_id=? LIMIT 1", (rid,)):
            raise HTTPException(404, "report not generated yet")
        build_report(rid)  # regenerate so approvals / conflict resolutions made in the UI are included
        p = OUT / f"run{rid}_esg_report.xlsx"
        return FileResponse(p, filename=p.name)

    @app.get("/api/runs/{rid}/filled")
    def filled(rid: int):
        if Q1("SELECT id FROM answers WHERE run_id=? LIMIT 1", (rid,)):
            build_report(rid)  # always reflect the latest human decisions
        fs = sorted(OUT.glob(f"run{rid}_filled_*.xlsx"))
        if not fs:
            raise HTTPException(404, "no filled questionnaire (needs an .xlsx questionnaire)")
        return FileResponse(fs[-1], filename=fs[-1].name)

    @app.get("/api/evidence/{eid}")
    def evidence(eid: int):
        return Q1("SELECT e.*, d.filename, d.source_url, d.retrieved_at FROM evidence e JOIN documents d ON d.id=e.doc_id WHERE e.id=?", (eid,))

    @app.get("/api/emission_factors")
    def factors():
        return Q("SELECT * FROM emission_factors ORDER BY id DESC")

    @app.post("/api/emission_factors")
    def add_factor(body: dict):
        return {"id": X("INSERT INTO emission_factors(key,value,unit,source,version,added_at) VALUES(?,?,?,?,?,?)",
                        (body["key"], float(body["value"]), body["unit"], body["source"], body["version"], now()))}

    @app.post("/api/eval")
    async def eval_api(run_id: int = Form(...), metrics_gt: Optional[UploadFile] = File(None), answers_gt: Optional[UploadFile] = File(None)):
        return evaluate(run_id, await metrics_gt.read() if metrics_gt else None, await answers_gt.read() if answers_gt else None)

    @app.post("/api/demo")
    def demo():
        return {"run_id": make_demo()}

    return app


HTML = r"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><title>TraceESG | Multi-Agent ESG Intelligence</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=IBM+Plex+Mono:wght@400;500&display=swap" rel="stylesheet">
<style>
:root{--paper:#edf0f5;--surface:#fff;--raise:#f7f9fc;--ink:#16202e;--ink2:#566379;--line:#dbe1ea;--navy:#14213d;--navy2:#22345c;--amber:#e3a008;--ok:#17744a;--okbg:#dcf2e6;--warn:#8f5d00;--warnbg:#fbeecb;--bad:#a93223;--badbg:#f7dcd6;--info:#264f9c;--infobg:#e0eafa;--mute:#e6eaf1;--mutetx:#5b677c;--shadow:0 1px 2px rgba(20,33,61,.06),0 4px 14px rgba(20,33,61,.05)}
[data-theme=dark]{--paper:#0b111c;--surface:#141d2d;--raise:#1a2539;--ink:#e5eaf3;--ink2:#97a4bc;--line:#26324a;--okbg:#12382a;--ok:#56c991;--warnbg:#3a2e0c;--warn:#e8bb48;--badbg:#401c16;--bad:#f28b79;--infobg:#172947;--info:#86aef0;--mute:#1d2840;--mutetx:#9aa7bf;--shadow:0 1px 2px rgba(0,0,0,.3),0 4px 14px rgba(0,0,0,.25)}
*{box-sizing:border-box}html,body{height:100%}body{margin:0;font:14px/1.5 "IBM Plex Sans",system-ui,-apple-system,"Segoe UI",sans-serif;background:var(--paper);color:var(--ink);display:grid;grid-template-columns:232px 1fr}
button{font:inherit}button:focus-visible,a:focus-visible,input:focus-visible,select:focus-visible,textarea:focus-visible,summary:focus-visible{outline:2px solid var(--amber);outline-offset:2px}
aside{background:var(--navy);color:#d7deee;padding:18px 12px;display:flex;flex-direction:column;gap:2px;position:sticky;top:0;height:100vh;overflow:auto}
.brand{display:flex;gap:10px;align-items:center;padding:4px 8px 18px;color:#fff;font-weight:600;line-height:1.2}
.brand i{width:30px;height:30px;border-radius:50%;border:3px solid var(--amber);display:grid;place-items:center;flex:none}.brand i:after{content:"";width:9px;height:9px;border-radius:50%;background:var(--amber)}
.brand small{display:block;font-weight:400;color:#93a3c4;font-size:11.5px}
.grp{font-size:11.5px;color:#7f90b3;padding:12px 10px 4px}
aside button.nav{all:unset;box-sizing:border-box;display:flex;gap:10px;align-items:center;padding:8px 10px;border-radius:7px;cursor:pointer;color:#c3cee6;font-size:13.5px}
aside button.nav svg{width:16px;height:16px;flex:none;stroke:currentColor;fill:none;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round}
aside button.nav span{flex:1}aside button.nav:hover{background:var(--navy2)}aside button.nav.on{background:var(--navy2);color:#fff;box-shadow:inset 3px 0 0 var(--amber)}
aside button.nav:focus-visible{outline:2px solid var(--amber)}
.badge{background:var(--amber);color:#2a1d00;border-radius:9px;font-size:11px;padding:0 7px;font-weight:600}
.sidefoot{margin-top:auto;padding:10px;font-size:12px;color:#8fa0c2}
.main{min-width:0;display:flex;flex-direction:column}
header.top{display:flex;gap:12px;align-items:center;padding:11px 26px;background:var(--surface);border-bottom:1px solid var(--line);position:sticky;top:0;z-index:5}
header.top h1{font-size:17px;margin:0;font-weight:600;flex:1}
#prog{height:3px;background:var(--line);position:sticky;top:58px;z-index:5}#prog i{display:block;height:100%;background:var(--amber);transition:width .4s}
select,input[type=text],input:not([type]),textarea{font:inherit;color:var(--ink);background:var(--surface);border:1px solid var(--line);border-radius:7px;padding:7px 9px;width:100%}
header.top select{width:auto;min-width:200px}
.content{padding:22px 26px 60px;max-width:1320px;width:100%}
.panel{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:16px 18px;margin-bottom:16px;box-shadow:var(--shadow)}
.panel h2{font-size:14px;margin:0 0 12px;font-weight:600;display:flex;gap:8px;align-items:baseline}.panel h2 span{color:var(--ink2);font-weight:400;font-size:13px}.panel h2 .sp{flex:1}
.row{display:flex;gap:16px;flex-wrap:wrap}.row>*{flex:1;min-width:280px}.row.tight>*{min-width:200px}
.btn{border:1px solid var(--line);background:var(--surface);color:var(--ink);padding:7px 13px;border-radius:7px;cursor:pointer;text-decoration:none;display:inline-block}
.btn:hover{border-color:var(--ink2)}.btn.pri{background:var(--navy);color:#fff;border-color:var(--navy)}.btn.pri:hover{background:var(--navy2)}
.btn.ok{color:var(--ok);border-color:var(--ok)}.btn.no{color:var(--bad);border-color:var(--bad)}.btn.sm{padding:3px 9px;font-size:12.5px}.btn.ico{padding:6px 9px}
.chip{display:inline-block;padding:1px 9px;border-radius:10px;font-size:12px;font-weight:500;white-space:nowrap}
.c-ok{background:var(--okbg);color:var(--ok)}.c-warn{background:var(--warnbg);color:var(--warn)}.c-bad{background:var(--badbg);color:var(--bad)}.c-mute{background:var(--mute);color:var(--mutetx)}.c-info{background:var(--infobg);color:var(--info)}
.live{display:inline-flex;align-items:center;gap:6px}.live:before{content:"";width:8px;height:8px;border-radius:50%;background:var(--amber);animation:pulse 1.2s ease-in-out infinite}
table{width:100%;border-collapse:collapse}th,td{text-align:left;padding:8px 10px;border-bottom:1px solid var(--line);vertical-align:top}th{font-size:12.5px;color:var(--ink2);font-weight:500;background:var(--raise)}
tbody tr:hover td{background:var(--raise)}.scroll{overflow-x:auto}.mut{color:var(--ink2)}.small{font-size:12.5px}.mono{font-family:"IBM Plex Mono",ui-monospace,monospace;font-size:12.5px}
.hero{display:flex;gap:18px;align-items:center;flex-wrap:wrap}.hero h2{font-size:18px;margin:0 0 2px}.hero .meta{display:flex;gap:22px;flex-wrap:wrap;color:var(--ink2);font-size:12.5px;margin-top:6px}.hero .meta b{color:var(--ink);font-weight:600;font-variant-numeric:tabular-nums}
.stages{display:grid;grid-template-columns:repeat(6,1fr);gap:0}
.stage{padding:0 10px;border-right:1px dashed var(--line)}.stage:first-child{padding-left:0}.stage:last-child{border:0;padding-right:0}
.stage h5{margin:0 0 8px;font-size:12px;font-weight:500;color:var(--ink2)}
.an{display:block;width:100%;text-align:left;padding:8px 10px;border:1px solid var(--line);border-left-width:4px;border-radius:8px;margin-bottom:8px;background:var(--raise);color:inherit;cursor:pointer}
.an:hover{border-color:var(--ink2)}.an b{display:flex;justify-content:space-between;gap:6px;font-weight:500;font-size:13px}.an small{display:block;color:var(--ink2);font-size:11.5px;margin-top:1px}
.an.pending{border-left-color:var(--line);opacity:.75}.an.done{border-left-color:var(--ok)}.an.skipped{border-left-color:var(--mutetx);border-style:dashed;border-left-style:solid}
.an.failed{border-left-color:var(--bad);background:var(--badbg)}.an.running,.an.retrying{border-left-color:var(--amber);animation:glow 1.2s ease-in-out infinite}
@keyframes glow{50%{box-shadow:0 0 0 4px rgba(227,160,8,.22)}}@keyframes pulse{50%{opacity:.35}}@media(prefers-reduced-motion:reduce){.an,.live:before{animation:none!important}}
.strip{display:flex;flex-wrap:wrap;gap:8px 0}.strip>div{padding:2px 22px 2px 0;margin-right:22px;border-right:1px solid var(--line)}.strip>div:last-child{border:0;margin:0}
.strip b{font-size:24px;font-weight:600;display:block;line-height:1.2;font-variant-numeric:tabular-nums}.strip span{color:var(--ink2);font-size:12.5px}
.legend{display:flex;gap:6px 14px;flex-wrap:wrap;font-size:12.5px;color:var(--ink2);margin-top:6px}.legend em{display:inline-block;width:9px;height:9px;border-radius:2px;margin-right:5px;font-style:normal}
.dn{display:flex;gap:18px;align-items:center;flex-wrap:wrap}
.gantt{display:grid;grid-template-columns:150px 1fr 74px;gap:6px 10px;align-items:center;font-size:12.5px}
.gbar{height:14px;background:var(--mute);border-radius:3px;position:relative}.gbar i{position:absolute;top:0;bottom:0;border-radius:3px;min-width:4px;background:var(--ok)}
.gbar i.failed{background:var(--bad)}.gbar i.running{background:var(--amber)}.gbar i.skipped{background:var(--mutetx);opacity:.5}
.meter{width:54px;height:6px;background:var(--mute);border-radius:3px;display:inline-block;vertical-align:middle;margin-right:6px;overflow:hidden}.meter i{display:block;height:100%;background:var(--info)}
.drop{display:block;border:1.5px dashed var(--ink2);border-radius:10px;padding:22px;text-align:center;cursor:pointer;color:var(--ink2)}
.drop:hover,.drop.over{border-color:var(--amber);background:var(--warnbg);color:var(--ink)}.drop b{color:var(--ink);display:block;margin-bottom:2px}
.filters{display:flex;gap:6px;flex-wrap:wrap;align-items:center;margin-bottom:12px}.filters button{border:1px solid var(--line);background:var(--surface);color:var(--ink);padding:3px 11px;border-radius:14px;cursor:pointer;font-size:12.5px}
.filters button.on{background:var(--navy);color:#fff;border-color:var(--navy)}.filters input{width:220px;margin-left:auto}
.ans{font-weight:600;font-variant-numeric:tabular-nums}.link{color:var(--info);cursor:pointer;text-decoration:underline;background:none;border:0;padding:0;font:inherit;text-align:left}
.cmp{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin:10px 0}.cmp>div{border:1px solid var(--line);border-radius:8px;padding:10px 12px}.cmp b{font-size:18px}
.vbar{height:6px;border-radius:3px;background:var(--info);margin-top:6px}
.drawer{position:fixed;top:0;right:0;bottom:0;width:min(560px,100%);background:var(--surface);border-left:1px solid var(--line);box-shadow:-8px 0 30px rgba(0,0,0,.18);z-index:20;overflow:auto;padding:20px 22px;transform:translateX(105%);transition:transform .18s}
.drawer.open{transform:none}@media(prefers-reduced-motion:reduce){.drawer{transition:none}}
.step{position:relative;padding:0 0 16px 24px;border-left:2px solid var(--line);margin-left:6px}.step:before{content:"";position:absolute;left:-7px;top:3px;width:12px;height:12px;border-radius:50%;background:var(--navy);border:2px solid var(--surface)}
[data-theme=dark] .step:before{background:var(--amber)}.step h4{margin:0 0 3px;font-size:13px}.step:last-child{border-color:transparent}
pre.ev{background:var(--paper);border:1px solid var(--line);border-radius:7px;padding:9px 11px;white-space:pre-wrap;word-break:break-word;font:12.5px/1.45 "IBM Plex Mono",monospace;max-height:220px;overflow:auto;margin:6px 0}
mark{background:var(--warnbg);color:inherit;padding:0 2px;border-radius:3px;outline:1px solid var(--amber)}
.log{background:#0b1322;color:#c7d2e6;border-radius:9px;padding:10px 13px;font:12px/1.65 "IBM Plex Mono",monospace;max-height:300px;overflow:auto}
.log div{white-space:pre-wrap}.log .ts{color:#6b7b99}.log .ok{color:#56c991}.log .err{color:#f28b79}.log .inf{color:#8fb0ee}
.toasts{position:fixed;bottom:18px;left:50%;transform:translateX(-50%);display:flex;flex-direction:column;gap:8px;z-index:50}
.toast{background:var(--navy);color:#fff;padding:9px 16px;border-radius:8px;box-shadow:0 6px 20px rgba(0,0,0,.25);font-size:13px}.toast.bad{background:var(--bad)}
.empty{padding:26px;text-align:center;color:var(--ink2)}.kv{display:grid;grid-template-columns:130px 1fr;gap:3px 10px;font-size:13px}.kv span:nth-child(odd){color:var(--ink2)}
details summary{cursor:pointer;color:var(--ink2)}.bars div{display:grid;grid-template-columns:150px 1fr 74px;gap:10px;align-items:center;margin:5px 0;font-size:12.5px}.bars i{display:block;height:10px;background:var(--info);border-radius:3px;min-width:3px}
.chk{display:flex;gap:10px;align-items:flex-start;padding:6px 0;border-bottom:1px solid var(--line)}.chk:last-child{border:0}.chk .tick{width:18px;height:18px;border-radius:50%;flex:none;display:grid;place-items:center;font-size:11px;font-weight:700;margin-top:1px}
.chk .tick.y{background:var(--ok);color:#fff}.chk .tick.n{border:1.5px solid var(--ink2);color:transparent}.chk small{display:block;color:var(--ink2);font-size:12px}
.fw{margin-bottom:10px}.fw .seg{display:flex;height:8px;border-radius:4px;overflow:hidden;background:var(--mute);margin:4px 0}.fw .seg i{display:block}
.spark{width:100%;height:60px}
@media(max-width:1100px){.stages{grid-template-columns:repeat(3,1fr);gap:14px 0}.stage:nth-child(3n){border:0}}
@media(max-width:900px){body{grid-template-columns:1fr}aside{position:static;height:auto;flex-direction:row;flex-wrap:wrap}.sidefoot,.grp{display:none}.stages{grid-template-columns:1fr}.stage{border:0;padding:0}#prog{top:0}}

:root{--paper:#eff5f2;--navy:#0b3d33;--navy2:#14594a;--amber:#10b981;--info:#0f766e;--infobg:#d9f3ee;--shadow:0 1px 2px rgba(11,61,51,.06),0 8px 24px rgba(11,61,51,.07)}
[data-theme=dark]{--paper:#07120f;--surface:#0e1c18;--raise:#13261f;--line:#1f3a31;--info:#5eead4;--infobg:#0f2f2a;--navy:#0b3d33;--navy2:#14594a}
body,button,select,input,textarea{font-family:"Plus Jakarta Sans",system-ui,sans-serif}
body{background:radial-gradient(1100px 480px at 85% -10%,rgba(16,185,129,.14),transparent),var(--paper)}
aside{background:linear-gradient(180deg,#0b3d33,#052019)}
.brand{font-size:17px;font-weight:800;letter-spacing:-.01em}.brand i{border-color:#34d399;box-shadow:0 0 18px rgba(52,211,153,.55)}.brand i:after{background:#34d399}
aside button.nav{transition:background .15s,transform .15s}aside button.nav:hover{transform:translateX(3px)}
header.top{background:color-mix(in srgb,var(--surface) 82%,transparent);backdrop-filter:blur(12px)}
header.top h1{font-weight:800;letter-spacing:-.01em}
#prog i{background:linear-gradient(90deg,#10b981,#06b6d4)}
.panel{border-radius:16px;transition:box-shadow .2s,transform .2s}.panel:hover{box-shadow:0 14px 34px rgba(11,61,51,.13)}
.btn{border-radius:10px;transition:transform .15s,box-shadow .15s,border-color .15s}.btn:hover{transform:translateY(-1px)}
.btn.pri{background:linear-gradient(135deg,#0f766e,#10b981);border:0;color:#fff}
.btn.demo{background:linear-gradient(135deg,#f59e0b,#ef4444);color:#fff;border:0;font-weight:700;box-shadow:0 4px 16px rgba(239,68,68,.35)}
.an{border-radius:12px;transition:transform .15s}.an:hover{transform:translateY(-2px)}
.chip{font-weight:600}
.vhero{position:relative;overflow:hidden;border-radius:24px;padding:48px 42px;color:#fff;margin-bottom:18px;background:linear-gradient(135deg,#064e3b,#0f766e 55%,#0e7490);box-shadow:0 20px 50px rgba(6,78,59,.35)}
.vhero:before,.vhero:after{content:"";position:absolute;border-radius:50%;background:rgba(255,255,255,.08);animation:float 9s ease-in-out infinite}
.vhero:before{width:340px;height:340px;right:-80px;top:-120px}.vhero:after{width:220px;height:220px;right:160px;bottom:-110px;animation-delay:-4s}
@keyframes float{50%{transform:translateY(18px)}}@media(prefers-reduced-motion:reduce){.vhero:before,.vhero:after{animation:none}}
.vhero>*{position:relative;z-index:1}.vhero .tag{display:inline-block;background:rgba(255,255,255,.16);padding:4px 12px;border-radius:20px;font-size:12px;font-weight:600;margin-bottom:14px}
.vhero h1{font-size:44px;line-height:1.1;margin:0 0 10px;font-weight:800;letter-spacing:-.03em}.vhero p{max-width:580px;font-size:16px;opacity:.92;margin:0 0 22px}
.vhero .btn{padding:11px 20px;font-size:15px;font-weight:700}.vhero .btn.go{background:#fff;color:#064e3b;border:0;box-shadow:0 8px 22px rgba(0,0,0,.25)}
.vhero .btn.ghost{background:rgba(255,255,255,.12);color:#fff;border-color:rgba(255,255,255,.35)}
.vfeat{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:14px}.vfeat .panel{margin:0}.vfeat b{display:block;font-size:15px;margin-bottom:4px}.vfeat span{color:var(--ink2);font-size:13px}
.vfeat em{font-style:normal;font-size:26px;display:block;margin-bottom:6px}
.pulse{transform-box:fill-box;transform-origin:center;animation:pl 2.2s ease-in-out infinite}@keyframes pl{50%{transform:scale(1.4)}}@media(prefers-reduced-motion:reduce){.pulse{animation:none}}
.logo{flex:none;display:block}.brand .logo{filter:drop-shadow(0 0 10px rgba(52,211,153,.45))}
.vbrand{display:flex;align-items:center;gap:16px;margin-bottom:12px}.vbrand h1{margin:0}.vbrand .logo{filter:drop-shadow(0 8px 20px rgba(0,0,0,.3))}
</style></head><body>
<aside id="side"></aside>
<div class="main">
<header class="top"><h1 id="title">Overview</h1><select id="runsel" aria-label="Select run"></select><button class="btn demo" onclick="demo()">▶ Live demo</button><span id="mode" class="chip c-mute"></span><button class="btn ico" id="theme" aria-label="Toggle theme" title="Toggle light / dark">Theme</button></header>
<div id="prog"><i style="width:0"></i></div>
<div class="content" id="main"></div>
</div>
<div class="drawer" id="drawer" role="dialog" aria-label="Details"></div>
<div class="toasts" id="toasts"></div>
<script>
const $=(s,r=document)=>r.querySelector(s);
const esc=s=>String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const AG=["orchestrator","planner","document_extraction","research","web_search","web_scraping","rag","calculation","esg_mapping","verification","compliance","report_generation"];
const LBL={orchestrator:"Orchestrator",planner:"Planner",document_extraction:"Document extraction",research:"Research",web_search:"Web search",web_scraping:"Web scraping",rag:"Hybrid RAG",calculation:"Calculation",esg_mapping:"ESG mapping",verification:"Verification",compliance:"Compliance",report_generation:"Report generation"};
const STAGES=[["Plan",["orchestrator","planner"]],["Collect",["document_extraction","research","web_search","web_scraping"]],["Index",["rag"]],["Analyse",["calculation","esg_mapping"]],["Verify",["verification","compliance"]],["Deliver",["report_generation"]]];
const IC={overview:"M4 4h7v7H4zM13 4h7v4h-7zM13 10h7v10h-7zM4 13h7v7H4z",run:"M12 5v14M5 12h14",workflow:"M4 6h6v4H4zM14 14h6v4h-6zM10 8h4a2 2 0 0 1 2 2v4",questionnaire:"M8 6h12M8 12h12M8 18h12M4 6h.01M4 12h.01M4 18h.01",review:"M12 3l9 16H3zM12 10v4M12 17h.01",calc:"M5 3h14v18H5zM8 7h8M8 12h.01M12 12h.01M16 12h.01M8 16h.01M12 16h.01M16 16h.01",monitor:"M3 12h4l3-8 4 16 3-8h4",audit:"M12 3l8 3v6c0 5-3.5 8-8 9-4.5-1-8-4-8-9V6zM9 12l2 2 4-4",runs:"M4 5h16M4 12h16M4 19h16",eval:"M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18zM12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8z",agents:"M7 7h10v10H7zM9 3v4M15 3v4M9 17v4M15 17v4M3 9h4M3 15h4M17 9h4M17 15h4"};
const NAV=[["Workspace",[["overview","Overview"],["run","New run"],["runs","All runs"]]],["Execution",[["workflow","Workflow"],["monitor","Monitoring"],["agents","Agent registry"]]],["Results",[["questionnaire","Questionnaire"],["review","Conflicts & compliance"],["calc","Calculations"]]],["Trust",[["audit","Audit trail"],["eval","Accuracy"]]]];
const TITLE={};NAV.forEach(g=>g[1].forEach(([k,l])=>TITLE[k]=l));
const TONE={done:"ok",completed:"ok",auto_filled:"ok",approved:"ok",disclosed:"ok",resolved:"ok",running:"warn",retrying:"warn",queued:"warn",needs_review:"warn",needs_resolution:"warn",partially_evidenced:"warn",open:"warn",idle:"mute",failed:"bad",conflict:"bad",non_compliance:"bad",rejected:"bad",error:"bad",not_found:"mute",missing_disclosure:"mute",not_applicable:"mute",skipped:"mute",uploaded:"info",extracted:"ok",pending:"mute"};
const chip=s=>`<span class="chip c-${TONE[s]||"mute"}">${esc(String(s).replace(/_/g," "))}</span>`;
let S={tab:"overview",rid:null,d:null,docs:[],sel:new Set(),filter:"all",q:"",agents:[],health:{},timer:null,runs:[],evalDone:false};
async function j(u,o){const r=await fetch(u,o);const t=await r.text();if(!r.ok){let m=t;try{m=JSON.parse(t).detail||t}catch(e){}throw new Error(m)}return t?JSON.parse(t):{}}
const post=(u,b)=>j(u,{method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify(b||{})});
function toast(m,k){const t=document.createElement("div");t.className="toast "+(k||"");t.textContent=m;$("#toasts").appendChild(t);setTimeout(()=>t.remove(),k=="bad"?6000:3200)}
const ms=(a,b)=>a&&b?Math.max(0,Date.parse(b)-Date.parse(a)):null;
const dur=v=>v==null?"-":v<1000?v+" ms":(v/1000).toFixed(1)+" s";
const tm=s=>s?String(s).slice(11,23):"";
const pct=(a,b)=>b?Math.round(100*a/b):0;
const num=v=>Number(v).toLocaleString(undefined,{maximumFractionDigits:2});
const jp=(s,d)=>{try{const v=JSON.parse(s);return v==null?d:v}catch(e){return d}};

async function boot(){
  let th="light";try{th=localStorage.getItem("esg-theme")||(matchMedia("(prefers-color-scheme: dark)").matches?"dark":"light")}catch(e){}
  document.documentElement.dataset.theme=th;
  $("#theme").onclick=()=>{const n=document.documentElement.dataset.theme=="dark"?"light":"dark";document.documentElement.dataset.theme=n;try{localStorage.setItem("esg-theme",n)}catch(e){}};
  S.health=await j("/api/health").catch(()=>({}));S.agents=await j("/api/agents").catch(()=>[]);
  $("#mode").textContent=S.health.llm?"LLM on · "+S.health.model:"LLM off · regex extraction";$("#mode").className="chip "+(S.health.llm?"c-ok":"c-mute");
  await refreshRuns(true);await loadDocs();S.docs.forEach(d=>{if(d.status!="error")S.sel.add(d.id)});render();
}
async function refreshRuns(pick){
  S.runs=await j("/api/runs").catch(()=>[]);const s=$("#runsel");
  s.innerHTML=S.runs.map(x=>`<option value="${x.id}">Run #${x.id} · ${x.status}</option>`).join("")||"<option>No runs yet</option>";
  if(pick&&!S.rid&&S.runs.length)S.rid=S.runs[0].id;s.value=S.rid||"";
  s.onchange=async()=>{S.rid=+s.value;await loadRun();render()};
  if(S.rid)await loadRun();
}
async function loadDocs(){S.docs=await j("/api/documents").catch(()=>[]);S.agents=await j("/api/agents").catch(()=>S.agents)}
async function loadRun(){
  if(!S.rid){S.d=null;return}const id=S.rid;
  const R=await Promise.all([j(`/api/runs/${id}`),j(`/api/runs/${id}/answers`),j(`/api/runs/${id}/conflicts`),j(`/api/runs/${id}/compliance`),j(`/api/runs/${id}/calculations`),j(`/api/runs/${id}/monitoring`),j(`/api/runs/${id}/audit`)]).catch(e=>{toast(e.message,"bad");return null});
  if(R)S.d={run:R[0],answers:R[1],conf:R[2],comp:R[3],calc:R[4],mon:R[5],aud:R[6]};
  clearTimeout(S.timer);
  if(S.d&&["queued","running"].includes(S.d.run.status))S.timer=setTimeout(async()=>{await refreshRuns();await loadDocs();render()},1500);
}
function go(t){S.tab=t;closeDrawer();render();window.scrollTo(0,0)}
const icon=k=>`<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${IC[k]}"/></svg>`;
function render(){
  const d=S.d,open=d?d.conf.filter(c=>c.status=="open").length:0;
  $("#side").innerHTML=`<div class="brand">${logoSVG(36)}<div>TraceESG<small>Multi-agent ESG intelligence</small></div></div>`+
    NAV.map(([g,items])=>`<div class="grp">${g}</div>`+items.map(([k,l])=>`<button class="nav ${S.tab==k?"on":""}" onclick="go('${k}')">${icon(k)}<span>${l}</span>${k=="review"&&open?`<b class="badge">${open}</b>`:""}</button>`).join("")).join("")+
    `<div class="sidefoot">12 AI agents · SQLite · FastAPI<br>Every answer carries its source.</div>`;
  $("#title").textContent=TITLE[S.tab]||"";
  $("#prog i").style.width=d?progress()+"%":"0";
  const needRun=!["run","runs","agents","eval"].includes(S.tab)&&!d;
  $("#main").innerHTML=needRun?`${heroHTML()}`:(V[S.tab]||V.overview)();
  if(S.tab=="run")bindRun();
  document.querySelectorAll(".log").forEach(l=>l.scrollTop=l.scrollHeight);
}
function latest(){const m={};((S.d&&S.d.run.tasks)||[]).forEach(t=>{m[t.agent]=t});return m}
function state(t){if(!t)return"pending";if(t.status=="done"&&/"skipped"/.test(t.output||""))return"skipped";return t.status}
function progress(){const r=S.d.run;if(r.status=="completed")return 100;const plan=jp(r.plan,[]),L=latest();const total=plan.length+2;const done=AG.filter(a=>L[a]&&L[a].status=="done"&&a!="orchestrator").length;return Math.min(99,pct(done,total))}
function summ(a,t){if(!t)return"";if(/"skipped"/.test(t.output||""))return"skipped";const o=jp(t.output,null);if(!o)return t.status=="done"?"done":"";
  const n=x=>(x||[]).length,pl=(c,w)=>c+" "+w+(c==1?"":"s");switch(a){case"planner":return pl(n(o.steps),"step")+" planned";case"document_extraction":{const d=o.documents||[];return d.reduce((s,x)=>s+(x.metrics||0),0)+" metrics · "+d.reduce((s,x)=>s+(x.questions||0),0)+" questions"}
  case"research":return pl(n(o.gaps),"evidence gap");case"rag":return (o.chunks||0)+" chunks indexed";case"calculation":return pl(n(o.calculations),"calculation");case"esg_mapping":return (o.answers||0)+" answers";
  case"verification":return pl(o.conflicts||0,"conflict")+" · "+(o.validated||0)+" valid";case"compliance":return pl(n(o.findings),"rule")+" checked";case"report_generation":return pl(n(o.files),"file");default:return""}}
function stages(){const L=latest(),plan=jp(S.d.run.plan,[]);
  return `<div class="stages">${STAGES.map(([n,ags])=>`<div class="stage"><h5>${n}</h5>${ags.map(a=>{const t=L[a],st=state(t),sub=t?(summ(a,t)||dur(ms(t.started_at,t.ended_at))):(plan.includes(a)||["orchestrator","planner"].includes(a)?"waiting":"not planned");
    return `<button class="an ${st}" onclick="openAgent('${a}')"><b>${LBL[a]}<span class="small mut">${t&&t.ended_at&&st!="skipped"?dur(ms(t.started_at,t.ended_at)):""}</span></b><small>${esc(sub)}${t&&t.retries?` · ${t.retries} retr${t.retries>1?"ies":"y"}`:""}</small></button>`}).join("")}</div>`).join("")}</div>`}
function counts(){const a=S.d.answers,c=k=>a.filter(x=>x.status==k).length;return{total:a.length,filled:c("auto_filled")+c("approved"),review:c("needs_review"),conflict:c("conflict"),nf:c("not_found"),rej:c("rejected"),ev:a.filter(x=>x.evidence_id).length}}
function donut(parts,center){let off=25;return `<svg viewBox="0 0 36 36" width="132" height="132" role="img" aria-label="Answer status breakdown"><circle cx="18" cy="18" r="15.9155" fill="none" stroke="var(--mute)" stroke-width="4"/>${parts.map(([c,v])=>{const s=v>0?`<circle cx="18" cy="18" r="15.9155" fill="none" stroke="${c}" stroke-width="4" stroke-dasharray="${v} ${100-v}" stroke-dashoffset="${off}"/>`:"";off-=v;return s}).join("")}<text x="18" y="19.6" text-anchor="middle" font-size="6.6" font-weight="600" fill="var(--ink)">${center}</text></svg>`}
function feed(){const d=S.d,ev=[];d.run.tasks.forEach(t=>{ev.push({ts:t.started_at,l:"inf",m:`${LBL[t.agent]||t.agent} started`});
  if(t.ended_at)ev.push({ts:t.ended_at,l:t.status=="failed"?"err":"ok",m:`${LBL[t.agent]||t.agent} ${t.status} in ${dur(ms(t.started_at,t.ended_at))}${t.retries?` after ${t.retries} retr${t.retries>1?"ies":"y"}`:""}`})});
  d.aud.events.forEach(e=>{if(["agent_error","workflow_failed","resume_requested","workflow_resumed","answer_approved","answer_rejected","conflict_resolved","document_error"].includes(e.event))ev.push({ts:e.ts,l:/error|failed|rejected/.test(e.event)?"err":"inf",m:`${e.actor}: ${e.event.replace(/_/g," ")}${e.detail?" · "+String(e.detail).slice(0,110):""}`})});
  ev.sort((a,b)=>String(a.ts).localeCompare(String(b.ts)));return ev.slice(-16)}
function coverage(){const d=S.d,k=counts(),T=d.run.tasks;
  const items=[["Documents uploaded",S.docs.length>0,"New run → drop a report"],["Questionnaire auto-filled with a source for each answer",k.filled>0,k.total?pct(k.ev,k.total)+"% of answers carry evidence":"Upload a questionnaire"],
   ["Deterministic calculations",d.calc.length>0,"Needs electricity or diesel metrics"],["Conflict detection",d.conf.length>0,"Upload two files with different values for one metric"],
   ["Real-time status, traces and cost monitoring",T.length>0,"Workflow and Monitoring tabs"],["Recovery from an agent failure",T.some(t=>t.retries>0)||d.aud.events.some(e=>e.event=="workflow_resumed"),"New run → failure-recovery demo controls"],
   ["Approval and audit history",d.aud.approvals.length>0,"Approve or reject an answer"],["Accuracy scores on a ground-truth set",S.evalDone,"Accuracy tab → upload ground-truth CSVs"]];
  return items.map(([l,ok,h])=>`<div class="chk"><span class="tick ${ok?"y":"n"}">${ok?"✓":""}</span><div>${l}<small>${ok?"Shown in this run":esc(h)}</small></div></div>`).join("")}
function fwBlocks(){const g={};S.d.comp.forEach(c=>{(g[c.framework]=g[c.framework]||[]).push(c)});
  const col={disclosed:"var(--ok)",needs_resolution:"var(--amber)",partially_evidenced:"var(--amber)",missing_disclosure:"var(--mutetx)",non_compliance:"var(--bad)",not_applicable:"var(--line)"};
  return Object.keys(g).map(f=>{const L=g[f];return `<div class="fw"><div class="small"><b>${esc(f)}</b> <span class="mut">${L.length} rule${L.length>1?"s":""}</span></div><div class="seg">${L.map(c=>`<i title="${esc(c.rule_id)}: ${c.status}" style="flex:1;background:${col[c.status]||"var(--line)"}"></i>`).join("")}</div><div class="small mut">${["disclosed","needs_resolution","partially_evidenced","missing_disclosure","non_compliance","not_applicable"].map(s=>{const n=L.filter(c=>c.status==s).length;return n?n+" "+s.replace(/_/g," "):""}).filter(Boolean).join(" · ")}</div></div>`}).join("")||'<div class="empty">Runs after verification.</div>'}

const V={
overview(){
  const d=S.d,r=d.run,k=counts(),cost=d.mon.totals.cost||0,end=r.ended_at||new Date().toISOString().slice(0,23),el=ms(r.started_at,end);
  const live=["queued","running"].includes(r.status);
  const fill=pct(k.filled,k.total),rv=pct(k.review,k.total),cf=pct(k.conflict+k.rej,k.total),nf=Math.max(0,100-fill-rv-cf);
  return `<div class="panel"><div class="hero"><div style="flex:1;min-width:260px"><h2>Run #${r.id} ${live?`<span class="chip c-warn live">${r.status}</span>`:chip(r.status)}</h2><div class="mut small">${esc(r.objective)}</div>
    <div class="meta"><span>Elapsed <b>${dur(el)}</b></span><span>Agents done <b>${AG.filter(a=>latest()[a]&&latest()[a].status=="done").length}/12</b></span><span>Retries <b>${r.tasks.reduce((s,t)=>s+(t.retries||0),0)}</b></span><span>LLM cost <b>$${cost.toFixed(4)}</b></span></div></div>
    <div style="display:flex;gap:8px;flex-wrap:wrap">${r.status=="failed"?`<button class="btn pri" onclick="resume()">Resume from checkpoint</button>`:""}<a class="btn" href="/api/runs/${r.id}/filled">Filled questionnaire</a><a class="btn" href="/api/runs/${r.id}/report">Audit report</a></div></div></div>
  <div class="panel"><h2>Agent pipeline<span>${live?"live · click any agent for its trace":"click any agent for its trace, output and LLM calls"}</span></h2>${stages()}</div>
  <div class="row"><div class="panel"><h2>Questionnaire results</h2><div class="dn">${donut([["var(--ok)",fill],["var(--amber)",rv],["var(--bad)",cf],["var(--mutetx)",nf]],pct(k.ev,k.total)+"%")}
    <div><div class="strip"><div><b>${k.total}</b><span>questions</span></div><div><b>${k.filled}</b><span>filled</span></div><div><b>${k.review}</b><span>review</span></div><div><b>${k.conflict}</b><span>conflict</span></div></div>
    <div class="legend"><span><em style="background:var(--ok)"></em>Filled ${k.filled}</span><span><em style="background:var(--amber)"></em>Needs review ${k.review}</span><span><em style="background:var(--bad)"></em>Conflict / rejected ${k.conflict+k.rej}</span><span><em style="background:var(--mutetx)"></em>No evidence ${k.nf}</span></div><div class="small mut" style="margin-top:6px">Ring shows evidence coverage.</div></div></div></div>
  <div class="panel"><h2>Assignment coverage<span>what this run demonstrates</span></h2>${coverage()}</div></div>
  <div class="row"><div class="panel"><h2>Live feed<span>agent and reviewer events</span></h2><div class="log" id="logbox">${feed().map(e=>`<div><span class="ts">${tm(e.ts)}</span> <span class="${e.l}">${esc(e.m)}</span></div>`).join("")||"No events yet."}</div></div>
  <div class="panel"><h2>Compliance by framework</h2>${fwBlocks()}</div></div>`;
},
runs(){
  return `<div class="panel"><h2>All runs<span>${S.runs.length}</span></h2>${S.runs.length?`<div class="scroll"><table><tr><th>Run</th><th>Objective</th><th>Status</th><th>Duration</th><th>Questions</th><th>Filled</th><th>Open conflicts</th><th></th></tr>${S.runs.map(r=>`<tr><td><b>#${r.id}</b></td><td class="small">${esc((r.objective||"").slice(0,90))}</td><td>${chip(r.status)}</td><td class="mono">${dur(ms(r.started_at,r.ended_at))}</td><td>${r.q}</td><td>${r.filled}</td><td>${r.conflicts}</td><td><button class="btn sm" onclick="pickRun(${r.id})">Open</button></td></tr>`).join("")}</table></div>`:'<div class="empty">No runs yet.</div>'}</div>`;
},
run(){
  const sel=S.docs.filter(d=>S.sel.has(d.id)).length;
  return `<div class="panel"><h2>1 · Add documents<span>files upload as soon as you drop or choose them</span></h2>
    <div class="row tight" style="margin-bottom:12px"><div><label class="small mut">Company</label><input id="company" placeholder="e.g. Infosys"></div><div><label class="small mut">Reporting year (FY end)</label><input id="year" placeholder="2024"></div></div>
    <div class="row"><label class="drop" id="dz-evidence"><input type="file" multiple hidden id="f-evidence"><b>Evidence documents</b>PDF, scanned PDF, Excel, Word or CSV · drop here or click</label>
    <label class="drop" id="dz-questionnaire"><input type="file" multiple hidden id="f-questionnaire"><b>Questionnaire</b>Excel or CSV · drop here or click</label></div></div>
  <div class="panel"><h2>Documents<span>${sel} of ${S.docs.length} included in the next run</span></h2>${S.docs.length?`<div class="scroll"><table><tr><th></th><th>File</th><th>Type</th><th>Status</th><th>Note</th></tr>${S.docs.map(d=>`<tr><td><input type="checkbox" ${S.sel.has(d.id)?"checked":""} onchange="togSel(${d.id},this.checked)" aria-label="Include ${esc(d.filename)}"></td><td>${esc(d.filename)}</td><td>${chip(d.kind)}</td><td>${chip(d.status)}</td><td class="small mut">${esc(d.note||"")}${d.dup_of?" · duplicate of #"+d.dup_of:""}</td></tr>`).join("")}</table></div>`:'<div class="empty">No documents yet. Drop a report above.</div>'}</div>
  <div class="panel"><h2>2 · Start workflow</h2><label class="small mut">Objective</label><textarea id="obj" rows="2">Auto-fill the BRSR questionnaire from the uploaded documents with evidence, calculate emissions and flag conflicts.</textarea>
    <div class="row" style="margin-top:10px"><div><label class="small mut">URLs to scrape (one per line, optional)</label><textarea id="urls" rows="2"></textarea></div>
    <div><label class="small"><input type="checkbox" id="useweb" style="width:auto"> Search the web for evidence gaps</label>
    <details style="margin-top:10px"><summary>Failure-recovery demo controls</summary><label class="small mut">Fail this agent</label><select id="fa"><option value="">None</option>${["document_extraction","rag","calculation","esg_mapping","verification","report_generation"].map(a=>`<option value="${a}">${LBL[a]}</option>`).join("")}</select>
    <label class="small mut">How</label><select id="fm"><option value="once">Once, then auto-retry succeeds</option><option value="hard">Every attempt, then resume manually</option></select></details></div></div>
    <p><button class="btn pri" onclick="startRun()">Start workflow</button></p></div>`;
},
workflow(){
  const r=S.d.run,T=r.tasks.filter(t=>t.started_at);if(!T.length)return'<div class="panel empty">No tasks yet.</div>';
  const t0=Math.min(...T.map(t=>Date.parse(t.started_at))),t1=Math.max(...T.map(t=>Date.parse(t.ended_at||t.started_at)),t0+1),W=t1-t0||1;
  return `<div class="panel"><h2>Execution timeline<span>run #${r.id} ${chip(r.status)}</span></h2>${r.status=="failed"?`<p>An agent failed after retries. Earlier steps are saved. <button class="btn pri sm" onclick="resume()">Resume from checkpoint</button></p>`:""}
  <div class="gantt">${T.map(t=>{const st=state(t),l=(Date.parse(t.started_at)-t0)/W*100,w=((Date.parse(t.ended_at||t.started_at)-Date.parse(t.started_at))/W)*100;
    return `<span>${LBL[t.agent]||t.agent}</span><div class="gbar"><i class="${st}" style="left:${l}%;width:${Math.max(w,.6)}%"></i></div><span class="mono">${dur(ms(t.started_at,t.ended_at))}</span>`}).join("")}</div></div>
  <div class="panel"><h2>Agent traces<span>click a row for input, output and errors</span></h2><div class="scroll"><table><tr><th>#</th><th>Agent</th><th>Status</th><th>Retries</th><th>Started</th><th>Ended</th><th>Output / error</th></tr>${r.tasks.map(t=>`<tr style="cursor:pointer" onclick="openAgent('${t.agent}')"><td>${t.id}</td><td>${LBL[t.agent]||t.agent}</td><td>${chip(state(t))}</td><td>${t.retries}</td><td class="mono">${tm(t.started_at)}</td><td class="mono">${tm(t.ended_at)}</td><td class="small ${t.error&&t.status!="done"?"":"mut"}">${esc((t.error||t.output||"").slice(0,220))}</td></tr>`).join("")}</table></div></div>
  <div class="panel"><h2>Live feed</h2><div class="log">${feed().map(e=>`<div><span class="ts">${tm(e.ts)}</span> <span class="${e.l}">${esc(e.m)}</span></div>`).join("")}</div></div>`;
},
questionnaire(){
  const A=S.d.answers,k=counts(),F=S.filter,rv=A.filter(x=>["approved","rejected"].includes(x.status)).length;
  const flt={all:()=>true,filled:x=>["auto_filled","approved"].includes(x.status),review:x=>x.status=="needs_review",conflict:x=>x.status=="conflict",nf:x=>x.status=="not_found",rej:x=>x.status=="rejected"};
  const L=[["all","All",k.total],["filled","Filled",k.filled],["review","Needs review",k.review],["conflict","Conflict",k.conflict],["nf","Not found",k.nf],["rej","Rejected",k.rej]];
  return `<div class="panel"><div class="strip" style="margin-bottom:12px"><div><b>${k.total}</b><span>questions</span></div><div><b>${pct(k.ev,k.total)}%</b><span>evidence coverage</span></div><div><b>${A.filter(x=>x.validated).length}</b><span>pass validation</span></div><div><b>${rv}</b><span>reviewed by a person</span></div></div>
  <div class="filters">${L.map(([id,l,n])=>`<button class="${F==id?"on":""}" onclick="S.filter='${id}';render()">${l} ${n}</button>`).join("")}<button class="btn sm ok" style="border-radius:7px" onclick="approveAll()">Approve all auto-filled</button><input id="qs" placeholder="Search questions and answers" value="${esc(S.q)}" oninput="S.q=this.value;qfilter()"></div>
  <div class="scroll"><table><tr><th style="width:30%">Question</th><th>Answer</th><th>Status</th><th>Confidence</th><th>Source</th><th></th></tr>${A.filter(flt[F]).map(x=>`<tr data-t="${esc((x.question+" "+x.answer).toLowerCase())}"><td>${esc(x.question)}</td><td><span class="ans">${x.status=="conflict"&&x.alternatives?esc(jp(x.alternatives,[]).map(m=>num(m.value)+" "+m.unit).join("  vs  "))+'<span class="chip c-bad" style="margin-left:6px">your decision</span>':esc(x.answer)||'<span class="mut">No answer</span>'}</span><div class="small mut">${esc(x.rationale)}</div></td><td>${chip(x.status)}</td>
  <td class="small"><span class="meter"><i style="width:${Math.round((x.confidence||0)*100)}%"></i></span>${(x.confidence||0).toFixed(2)}</td>
  <td class="small">${x.src?`<button class="link" onclick="openAns(${x.id})">${esc(x.src)}<br>${esc(x.eloc||"")}</button><div class="mut">${x.is_primary?"primary":"secondary"}${x.independent_sources?` · ${x.independent_sources} independent`:""}</div>`:'<span class="mut">none</span>'}</td>
  <td style="white-space:nowrap"><button class="btn sm" onclick="openAns(${x.id})">Lineage</button> <button class="btn sm ok" onclick="decide(${x.id},'approve')">Approve</button> <button class="btn sm no" onclick="decide(${x.id},'reject')">Reject</button></td></tr>`).join("")||'<tr><td colspan="6" class="empty">Nothing in this view.</td></tr>'}</table></div></div>`;
},
review(){
  const C=S.d.conf;
  return `<div class="panel"><h2>Conflicts<span>values are never picked silently</span></h2>${C.length?C.map(c=>{const mx=Math.max(c.a?c.a.value:0,c.b?c.b.value:0,1),same=c.a&&c.b&&c.a.unit==c.b.unit;
    return `<div style="border-top:1px solid var(--line);padding:12px 0"><b>${esc((c.metric_key||"").replace(/_/g," "))}</b> ${c.year?`· FY ${c.year}`:""} ${chip(c.status)}<div class="small mut">${esc(c.reason.split(" | ")[0])}</div>
    <div class="cmp">${[c.a,c.b].map((m,i)=>`<div><span class="small mut">${i?"Source B":"Source A"}${m&&m.estimated?" · estimated":""}</span><br>${m?`<b>${num(m.value)} ${esc(m.unit)}</b><div class="small">${esc(m.filename)} · ${esc(m.loc||"")}</div>${same?`<div class="vbar" style="width:${Math.max(4,m.value/mx*100)}%"></div>`:""}`:'<span class="mut">Calculated value</span><div class="small">'+esc(c.reason.split(" | ").pop())+"</div>"}</div>`).join("")}</div>
    ${c.status=="open"?`<div style="display:flex;gap:8px;flex-wrap:wrap"><input id="cn${c.id}" placeholder="Reason for your decision" style="flex:1;min-width:220px">${c.a?`<button class="btn sm ok" onclick="resolve(${c.id},${c.metric_a})">Accept A</button>`:""}${c.b?`<button class="btn sm ok" onclick="resolve(${c.id},${c.metric_b})">Accept B</button>`:""}</div>`:`<div class="small mut">${esc(c.resolution||"")}</div>`}</div>`}).join(""):'<div class="empty">No conflicts detected in this run.</div>'}</div>
  <div class="panel"><h2>Compliance findings<span>rules in compliance_rules.json</span></h2><div class="scroll"><table><tr><th>Rule</th><th>Framework</th><th>Requirement</th><th>Finding</th><th>Detail</th></tr>${S.d.comp.map(c=>`<tr><td class="mono">${esc(c.rule_id)}</td><td>${esc(c.framework)}</td><td>${esc(c.description)}</td><td>${chip(c.status)}</td><td class="small mut">${esc(c.detail)}</td></tr>`).join("")}</table></div>
  <p class="small mut">A missing disclosure means no evidence was found yet. It becomes a non-compliance finding only when evidence shows a rule is broken.</p></div>`;
},
calc(){
  const C=S.d.calc;
  return `<div class="panel"><h2>Deterministic calculations<span>Python only, no LLM arithmetic</span></h2>${C.length?`<div class="scroll"><table><tr><th>Calculation</th><th>FY</th><th>Formula</th><th>Inputs</th><th>Result</th><th>Emission factor</th></tr>${C.map(c=>`<tr><td>${esc(c.name.replace(/_/g," "))}</td><td>${c.year||""}</td><td class="small">${esc(c.formula)}</td><td class="mono small">${esc(c.inputs)}</td><td><span class="ans">${num(c.result)}</span> ${esc(c.unit)}<div class="small mut">${esc(c.note)}</div></td><td class="small">${c.factor_value!=null?`${c.factor_value}<div class="mut">${esc(c.factor_source||"")} · ${esc(c.factor_version||"")}</div>`:"-"}</td></tr>`).join("")}</table></div>`:'<div class="empty">Nothing to calculate yet. It needs electricity or diesel metrics.</div>'}</div>`;
},
monitor(){
  const m=S.d.mon,t=m.totals,T=S.d.run.tasks.filter(x=>x.ended_at&&x.agent!="orchestrator"),mx=Math.max(1,...T.map(x=>ms(x.started_at,x.ended_at)||0)),errs=S.d.run.tasks.filter(x=>x.error),done=S.d.run.tasks.filter(x=>x.status=="done").length,fail=S.d.run.tasks.filter(x=>x.status=="failed").length;
  const calls=m.llm_calls.slice().reverse(),lm=Math.max(1,...calls.map(c=>c.latency_ms));
  const spark=calls.length>1?`<svg class="spark" viewBox="0 0 100 40" preserveAspectRatio="none" role="img" aria-label="LLM latency per call"><polyline fill="none" stroke="var(--info)" stroke-width="1.5" vector-effect="non-scaling-stroke" points="${calls.map((c,i)=>`${i/(calls.length-1)*100},${38-c.latency_ms/lm*34}`).join(" ")}"/></svg>`:'<div class="empty">Latency chart appears after two or more LLM calls.</div>';
  return `<div class="panel"><div class="strip"><div><b>${pct(done,done+fail)}%</b><span>task success</span></div><div><b>${S.d.run.tasks.reduce((s,x)=>s+(x.retries||0),0)}</b><span>agent retries</span></div><div><b>${errs.length}</b><span>errors logged</span></div><div><b>${t.calls}</b><span>LLM calls</span></div><div><b>${num(t.tin+t.tout)}</b><span>tokens</span></div><div><b>$${(+t.cost).toFixed(4)}</b><span>cost</span></div><div><b>${Math.round(t.lat)} ms</b><span>avg LLM latency</span></div></div></div>
  <div class="row"><div class="panel"><h2>Time per agent</h2><div class="bars">${T.map(x=>{const v=ms(x.started_at,x.ended_at)||0;return `<div><span>${LBL[x.agent]||x.agent}</span><i style="width:${Math.max(1,v/mx*100)}%"></i><span class="mono">${dur(v)}</span></div>`}).join("")}</div></div>
  <div class="panel"><h2>LLM latency<span>per call, oldest to newest</span></h2>${spark}<h2 style="margin-top:12px">Cost and tokens by agent</h2>${m.llm_per_agent.length?`<table><tr><th>Agent</th><th>Calls</th><th>Tokens</th><th>Cost</th></tr>${m.llm_per_agent.map(a=>`<tr><td>${LBL[a.agent]||a.agent}</td><td>${a.calls}</td><td>${num(a.tokens)}</td><td>$${a.cost}</td></tr>`).join("")}</table>`:'<div class="empty">No LLM calls. Add ANTHROPIC_API_KEY to .env to enable LLM extraction and cost tracking.</div>'}</div></div>
  <div class="panel"><h2>Errors<span>${errs.length}</span></h2>${errs.length?errs.map(x=>`<div class="small" style="padding:6px 0;border-bottom:1px solid var(--line)"><b>${LBL[x.agent]||x.agent}</b> ${chip(x.status)} <span class="mut">${x.retries} retries</span><div class="mono mut">${esc((x.error||"").slice(0,240))}</div></div>`).join(""):'<div class="empty">No agent errors in this run.</div>'}</div>
  ${m.llm_calls.length?`<div class="panel"><h2>LLM call log</h2><div class="scroll"><table><tr><th>Time</th><th>Agent</th><th>Model</th><th>In</th><th>Out</th><th>Latency</th><th>Cost</th><th>Error</th></tr>${m.llm_calls.map(a=>`<tr><td class="mono">${tm(a.ts)}</td><td>${LBL[a.agent]||a.agent}</td><td>${esc(a.model)}</td><td>${a.tokens_in}</td><td>${a.tokens_out}</td><td>${a.latency_ms} ms</td><td>$${(+a.cost).toFixed(4)}</td><td class="small">${esc(a.error||"")}</td></tr>`).join("")}</table></div></div>`:""}`;
},
audit(){
  const a=S.d.aud;
  return `<div class="panel"><h2>Approval history<span>${a.approvals.length}</span></h2>${a.approvals.length?`<table><tr><th>Time</th><th>Reviewer</th><th>Decision</th><th>Item</th><th>Note</th></tr>${a.approvals.map(x=>`<tr><td class="mono">${tm(x.ts)}</td><td>${esc(x.actor)}</td><td>${esc(x.action.replace(/_/g," "))}</td><td>${x.answer_id?"Answer #"+x.answer_id:"Conflict #"+x.conflict_id}</td><td class="small">${esc(x.note)}</td></tr>`).join("")}</table>`:'<div class="empty">No reviewer decisions yet. Approve or reject an answer in Questionnaire.</div>'}</div>
  <div class="panel"><h2>Event log<span>${a.events.length}</span></h2><div class="scroll"><table><tr><th>Time</th><th>Actor</th><th>Event</th><th>Detail</th></tr>${a.events.map(e=>`<tr><td class="mono">${tm(e.ts)}</td><td>${esc(e.actor)}</td><td>${esc(e.event.replace(/_/g," "))}</td><td class="small mut">${esc((e.detail||"").slice(0,200))}</td></tr>`).join("")}</table></div></div>`;
},
eval(){
  return `<div class="panel"><h2>Accuracy against ground truth</h2><p class="small mut">Metrics file columns: <span class="mono">metric_key,value,unit,year</span><br>Answers file columns: <span class="mono">question_contains,expected_value,expected_unit</span></p>
  <div class="row"><div><label class="small mut">Ground-truth metrics CSV</label><input type="file" id="gm"></div><div><label class="small mut">Ground-truth answers CSV</label><input type="file" id="ga"></div></div>
  <p><button class="btn pri" onclick="runEval()">Compute scores for run #${S.rid||"-"}</button></p><div id="evout"></div></div>`;
},
agents(){
  return `<div class="panel"><h2>Agent registry<span>${S.agents.length} agents · click one for its schema and history</span></h2><div class="scroll"><table><tr><th>Agent</th><th>Status</th><th>Role</th><th>Tools</th><th>Input</th><th>Output</th></tr>${S.agents.map(a=>`<tr style="cursor:pointer" onclick="openAgent('${a.name}')"><td><b>${LBL[a.name]||a.name}</b></td><td>${chip(a.status)}${a.last_error?`<div class="small mut mono">${esc(a.last_error.slice(0,80))}</div>`:""}</td><td class="small">${esc(a.description)}</td><td class="small">${jp(a.tools,[]).map(t=>`<span class="chip c-mute">${esc(t)}</span>`).join(" ")}</td><td class="mono small">${esc(a.input_schema)}</td><td class="mono small">${esc(a.output_schema)}</td></tr>`).join("")}</table></div></div>`;
}};

/* actions */
function qfilter(){const v=S.q.toLowerCase();document.querySelectorAll("tr[data-t]").forEach(r=>r.style.display=r.dataset.t.includes(v)?"":"none")}
async function pickRun(id){S.rid=id;$("#runsel").value=id;await loadRun();go("overview")}
function bindRun(){["evidence","questionnaire"].forEach(kind=>{const z=$("#dz-"+kind),f=$("#f-"+kind);
  f.onchange=()=>up(f.files,kind);["dragenter","dragover"].forEach(e=>z.addEventListener(e,ev=>{ev.preventDefault();z.classList.add("over")}));
  ["dragleave","drop"].forEach(e=>z.addEventListener(e,ev=>{ev.preventDefault();z.classList.remove("over")}));z.addEventListener("drop",ev=>up(ev.dataTransfer.files,kind))})}
async function up(files,kind){if(!files.length)return;const fd=new FormData();[...files].forEach(f=>fd.append("files",f));fd.append("kind",kind);fd.append("company",$("#company").value);fd.append("year",$("#year").value);
  try{const r=await j("/api/documents",{method:"POST",body:fd});r.forEach(d=>S.sel.add(d.id));toast(`Uploaded ${r.length} file${r.length>1?"s":""}`);await loadDocs();render()}catch(e){toast("Upload failed: "+e.message,"bad")}}
function togSel(id,on){on?S.sel.add(id):S.sel.delete(id);render()}
async function startRun(){const ids=[...S.sel];if(!ids.length)return toast("Add and select at least one document first","bad");
  try{const r=await post("/api/runs",{doc_ids:ids,objective:$("#obj").value,company:$("#company").value,year:+$("#year").value||null,urls:$("#urls").value.split("\n"),use_web:$("#useweb").checked,fault_agent:$("#fa").value,fault_mode:$("#fm").value});
    S.rid=r.run_id;toast("Workflow started");S.tab="overview";await refreshRuns();render()}catch(e){toast(e.message,"bad")}}
async function resume(){await post(`/api/runs/${S.rid}/resume`);toast("Resuming from the last checkpoint");setTimeout(async()=>{await refreshRuns();render()},500)}
async function decide(id,a,note){try{await post(`/api/answers/${id}/decision`,{action:a,actor:"reviewer",note:note||""});toast(a=="approve"?"Approved":"Rejected");await loadRun();render();if($("#drawer").classList.contains("open")&&$("#drawer").dataset.kind=="ans")openAns(id)}catch(e){toast(e.message,"bad")}}
async function approveAll(){const L=S.d.answers.filter(x=>x.status=="auto_filled");if(!L.length)return toast("No auto-filled answers waiting for approval");
  for(const x of L)await post(`/api/answers/${x.id}/decision`,{action:"approve",actor:"reviewer",note:"bulk approve of auto-filled answers"}).catch(()=>{});toast(`Approved ${L.length} answers`);await loadRun();render()}
async function resolve(cid,mid){const note=($("#cn"+cid)||{}).value||"";if(!note.trim())return toast("Add a reason for your decision first","bad");
  try{await post(`/api/conflicts/${cid}/resolve`,{chosen_metric_id:mid,note,actor:"reviewer"});toast("Conflict resolved");await loadRun();render()}catch(e){toast(e.message,"bad")}}
async function runEval(){const fd=new FormData();fd.append("run_id",S.rid);if($("#gm").files[0])fd.append("metrics_gt",$("#gm").files[0]);if($("#ga").files[0])fd.append("answers_gt",$("#ga").files[0]);
  try{const r=await j("/api/eval",{method:"POST",body:fd});S.evalDone=true;const P=(l,v,n)=>`<tr><td>${l}</td><td><b>${v==null?"-":(v*100).toFixed(1)+"%"}</b></td><td class="small mut">${n||""}</td></tr>`;const f=v=>v!=null?(v*100).toFixed(1)+"%":"n/a";
    const txt=`Extraction accuracy (recall): ${f(r.extraction_accuracy_recall)} (n=${r.extraction_ground_truth_rows||0}); Auto-fill accuracy: ${f(r.autofill_accuracy)} (n=${r.autofill_ground_truth_rows||0}); Evidence coverage: ${f(r.evidence_coverage)}; Validation pass rate: ${f(r.validation_pass_rate)}`;
    $("#evout").innerHTML=`<table style="max-width:520px">${P("Extraction accuracy (recall)",r.extraction_accuracy_recall,"n="+(r.extraction_ground_truth_rows||0))}${P("Auto-fill accuracy",r.autofill_accuracy,"n="+(r.autofill_ground_truth_rows||0))}${P("Evidence coverage",r.evidence_coverage,r.questions_total+" questions")}${P("Validation pass rate",r.validation_pass_rate,r.questions_answered+" answered")}</table>
    <p><button class="btn sm" id="cp">Copy summary for the submission form</button></p><details><summary>Raw result</summary><pre class="ev">${esc(JSON.stringify(r,null,2))}</pre></details>`;
    $("#cp").onclick=()=>{navigator.clipboard.writeText(txt);toast("Copied")}}catch(e){toast(e.message,"bad")}}
function hl(text,m){let h=esc(text);if(!m)return h;const v=m.value;for(const c of [Number(v).toLocaleString("en-US"),String(v),Number(v).toLocaleString("en-IN")]){if(c&&h.includes(c))return h.replace(c,"<mark>"+c+"</mark>")}return h}
function drawer(html,kind){const d=$("#drawer");d.innerHTML=html;d.dataset.kind=kind;d.classList.add("open")}
async function openAns(id){
  const e=await j(`/api/answers/${id}/lineage`).catch(x=>{toast(x.message,"bad")});if(!e)return;const a=e.answer,ev=e.evidence,m=e.metric,c=e.calculation,T=e.tasks||[];
  drawer(`<div style="display:flex;justify-content:space-between;align-items:start;gap:10px"><div><div class="small mut">Answer #${a.id} · audit lineage</div><h3 style="margin:2px 0 6px">${esc(a.answer)||"No answer"}</h3>${chip(a.status)}</div><button class="btn sm" onclick="closeDrawer()" aria-label="Close">Close</button></div>
  <div style="margin-top:18px"><div class="step"><h4>Question</h4><div class="small">${esc(e.question.text)}</div><div class="small mut mono">${esc(e.question.ref)}</div></div>
  <div class="step"><h4>Agents that handled it</h4><div class="small">${T.map(t=>`<a class="link" onclick="openAgent('${t.agent}')">${LBL[t.agent]||t.agent}</a> <span class="mut">${dur(ms(t.started_at,t.ended_at))}</span>`).join(" → ")||"-"}</div></div>
  <div class="step"><h4>Source evidence</h4>${ev?`<div class="small"><b>${esc(ev.filename)}</b> · ${esc(ev.loc)}<br><span class="mut">${ev.is_primary?"Primary":"Secondary"} source${ev.source_url?" · "+esc(ev.source_url):""}${ev.retrieved_at?" · retrieved "+esc(ev.retrieved_at):""}</span></div><pre class="ev">${hl(ev.text,m)}</pre>`:'<div class="small mut">No evidence. Treated as a missing disclosure.</div>'}</div>
  ${m?`<div class="step"><h4>Extracted metric</h4><div class="kv"><span>Metric</span><span>${esc(m.metric_key)}</span><span>Reported</span><span>${num(m.value)} ${esc(m.unit)}</span><span>Normalised</span><span>${num(m.norm_value)} ${esc(m.norm_unit)}</span><span>Year</span><span>${m.year||"-"}</span><span>Confidence</span><span>${(m.confidence||0).toFixed(2)} · ${esc(m.method)}${m.estimated?" · estimated":""}</span><span>Location</span><span class="mono">${esc(m.loc||"")}</span></div></div>`:""}
  ${c?`<div class="step"><h4>Calculation</h4><div class="small">${esc(c.formula)}<br><span class="mono">${esc(c.inputs)}</span><br><b>${num(c.result)} ${esc(c.unit)}</b> · ${esc(c.note)}</div></div>`:""}
  <div class="step"><h4>Verification</h4><div class="small">${esc(a.rationale)}</div></div>
  <div class="step"><h4>Decision</h4>${(e.approvals||[]).map(x=>`<div class="small"><span class="mono mut">${tm(x.ts)}</span> ${esc(x.actor)} ${esc(x.action)}d ${x.note?"· "+esc(x.note):""}</div>`).join("")||'<div class="small mut">No reviewer decision yet.</div>'}<input id="dnote" placeholder="Optional note for the audit trail" style="margin:8px 0">
    <button class="btn sm ok" onclick="decide(${a.id},'approve',$('#dnote').value)">Approve</button> <button class="btn sm no" onclick="decide(${a.id},'reject',$('#dnote').value)">Reject</button></div></div>`,"ans");
}
function openAgent(name){
  const reg=S.agents.find(a=>a.name==name)||{},tasks=S.d?S.d.run.tasks.filter(t=>t.agent==name):[],calls=S.d?S.d.mon.llm_calls.filter(c=>c.agent==name):[],evs=S.d?S.d.aud.events.filter(e=>e.actor==name):[];
  drawer(`<div style="display:flex;justify-content:space-between;align-items:start;gap:10px"><div><div class="small mut">Agent</div><h3 style="margin:2px 0 6px">${LBL[name]||name}</h3>${chip(reg.status||"idle")}</div><button class="btn sm" onclick="closeDrawer()" aria-label="Close">Close</button></div>
  <p class="small">${esc(reg.description||"")}</p><div class="kv"><span>Tools</span><span>${jp(reg.tools,[]).map(t=>`<span class="chip c-mute">${esc(t)}</span>`).join(" ")||"-"}</span><span>Input schema</span><span class="mono">${esc(reg.input_schema||"")}</span><span>Output schema</span><span class="mono">${esc(reg.output_schema||"")}</span></div>
  <h4 style="margin:18px 0 6px">Executions in this run</h4>${tasks.length?tasks.map(t=>`<div class="panel" style="padding:10px 12px;margin-bottom:8px;box-shadow:none"><div style="display:flex;justify-content:space-between"><span>Task #${t.id} ${chip(state(t))}</span><span class="mono mut">${tm(t.started_at)} · ${dur(ms(t.started_at,t.ended_at))} · ${t.retries} retries</span></div>
    ${t.error?`<div class="small" style="color:var(--bad);margin-top:6px">Error</div><pre class="ev">${esc(t.error)}</pre>`:""}${t.output?`<div class="small mut" style="margin-top:6px">Output</div><pre class="ev">${esc((()=>{const o=jp(t.output,null);return o?JSON.stringify(o,null,2):t.output})())}</pre>`:""}</div>`).join(""):'<div class="small mut">This agent has not run in the selected run.</div>'}
  <h4 style="margin:18px 0 6px">LLM calls</h4>${calls.length?`<table><tr><th>Time</th><th>Tokens</th><th>Latency</th><th>Cost</th></tr>${calls.map(c=>`<tr><td class="mono">${tm(c.ts)}</td><td>${c.tokens_in}/${c.tokens_out}</td><td>${c.latency_ms} ms</td><td>$${(+c.cost).toFixed(4)}</td></tr>`).join("")}</table>`:'<div class="small mut">No LLM calls by this agent.</div>'}
  ${evs.length?`<h4 style="margin:18px 0 6px">Audit events</h4>${evs.map(e=>`<div class="small"><span class="mono mut">${tm(e.ts)}</span> ${esc(e.event.replace(/_/g," "))} <span class="mut">${esc((e.detail||"").slice(0,120))}</span></div>`).join("")}`:""}`,"agent");
}
function closeDrawer(){$("#drawer").classList.remove("open")}
document.addEventListener("keydown",e=>{if(e.key=="Escape")closeDrawer()});
function logoSVG(n){return `<svg class="logo" width="${n}" height="${n}" viewBox="0 0 64 64" role="img" aria-label="TraceESG logo"><defs><linearGradient id="tg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#10b981"/><stop offset="1" stop-color="#0f766e"/></linearGradient></defs><rect width="64" height="64" rx="16" fill="url(#tg)"/><rect x=".8" y=".8" width="62.4" height="62.4" rx="15.2" fill="none" stroke="#fff" stroke-opacity=".3" stroke-width="1.6"/><circle cx="28" cy="28" r="16" fill="#ecfdf5" fill-opacity=".14" stroke="#fff" stroke-width="5"/><path d="M40 40L53 53" stroke="#fff" stroke-width="6.5" stroke-linecap="round"/><path d="M19 35C19 24 26 18 38 18C38 29 31 36 21 36Z" fill="#fff"/><path d="M20 35L33 22" stroke="#0f766e" stroke-width="1.8" stroke-linecap="round"/><circle cx="53" cy="53" r="2.2" fill="#fbbf24"/></svg>`}
function heroHTML(){return `<section class="vhero"><span class="tag">12 AI agents · evidence-first · audit-ready</span><div class="vbrand">${logoSVG(68)}<h1>TraceESG</h1></div>
<p>A multi-agent AI platform that reads sustainability reports, auto-fills ESG questionnaires, checks BRSR / IFRS compliance, and traces every answer back to its evidence.</p>
<button class="btn go" onclick="demo()">▶ Launch live demo</button> <button class="btn ghost" onclick="go('run')">Use my own files</button></section>
<div class="vfeat"><div class="panel"><em>🔎</em><b>Evidence-first</b><span>Each answer links to the exact page, sheet or paragraph.</span></div>
<div class="panel"><em>⚖️</em><b>Conflict detection</b><span>Disagreeing sources are caught and sent for human review.</span></div>
<div class="panel"><em>🧮</em><b>Deterministic maths</b><span>Scope 1 and 2 use versioned emission factors, never LLM guesses.</span></div>
<div class="panel"><em>🛡️</em><b>Full audit trail</b><span>Approvals, retries and failures are all logged and resumable.</span></div></div>`}
async function demo(){toast("Starting the live demo...");try{const r=await post("/api/demo");S.rid=r.run_id;S.tab="workflow";await refreshRuns();await loadDocs();S.docs.forEach(d=>{if(d.status!="error")S.sel.add(d.id)});render();toast("Demo running: watch the agents work live")}catch(e){toast(e.message,"bad")}}
(()=>{const l=document.createElement("link");l.rel="icon";l.href="data:image/svg+xml,"+encodeURIComponent(logoSVG(64));document.head.appendChild(l)})();
boot();
</script></body></html>"""


# =====================================================================
# 12. SELF-TESTS  (python app.py selftest  /  pytest app.py)
# =====================================================================
def _fresh_db():
    global DB_PATH
    import tempfile
    DB_PATH = os.path.join(tempfile.mkdtemp(), "test.db")
    init_db()
    register_all()
    INDEXES.clear()


def test_units():
    assert to_base(1, "MWh")[1] == 1000
    assert abs(to_base(1, "GJ")[1] - 277.7778) < 1e-3
    assert to_base(5, "kL")[1] == 5 and to_base(2000, "litres")[1] == 2
    assert to_base(3, "tCO2e")[0] == "emissions"
    assert to_base(1, "weird")[0] is None


def test_regex_extraction():
    m = regex_metrics("Total electricity consumption (A) for FY 2023-24 was 1,200 MWh. Scope 1 emissions: 350 tCO2e.")
    keys = {x["key"]: x for x in m}
    assert keys["electricity_consumption"]["value"] == 1200 and keys["electricity_consumption"]["year"] == 2024
    assert keys["scope1_emissions"]["value"] == 350
    assert "renewable_electricity" not in keys
    r = regex_metrics("Electricity consumption from renewable sources 500 MWh")
    assert {x["key"] for x in r} == {"renewable_electricity"}


def test_pipeline_calc_and_conflict():
    _fresh_db()
    tmp = Path(DB_PATH).parent
    a, b = tmp / "a.txt", tmp / "b.txt"
    a.write_text("Annual report FY 2023-24.\n\nTotal electricity consumption: 1,000 MWh.\n\nTotal water withdrawal 5,000 kL.")
    b.write_text("Supplier sheet FY 2023-24.\n\nTotal electricity consumption 1,200 MWh (estimated).")
    q = tmp / "q.csv"
    q.write_text("S.No,Question\n1,What is the total electricity consumption in FY 2023-24?\n2,Provide total water withdrawal (in kilolitres)?\n3,Provide total waste generated (in tonnes)?\n")
    ids = [register_document(a, "evidence"), register_document(b, "evidence"), register_document(q, "questionnaire")]
    dup = register_document(a, "evidence")  # same file again -> duplicate evidence
    assert Q1("SELECT dup_of FROM documents WHERE id=?", (dup,))["dup_of"] == ids[0]
    rid = X("INSERT INTO runs(objective,status,params,started_at) VALUES(?,?,?,?)", ("test", "queued", json.dumps({"doc_ids": ids + [dup]}), now()))
    assert run_workflow(rid)["status"] == "completed"
    c = Q1("SELECT * FROM calculations WHERE run_id=? AND name='scope2_location'", (rid,))
    assert c is not None
    assert abs(c["result"] - 1.0 * get_factor("grid_india_location")["value"] * 1000) < 1e-6  # 1000 MWh x factor
    conf = Q("SELECT * FROM conflicts WHERE run_id=? AND metric_key='electricity_consumption'", (rid,))
    assert conf and "estimated" in conf[0]["reason"]
    ans = Q("SELECT a.*, q.text FROM answers a JOIN questions q ON q.id=a.question_id WHERE a.run_id=?", (rid,))
    assert any(x["status"] == "conflict" for x in ans)
    water = next(x for x in ans if "water" in x["text"].lower())
    assert water["status"] == "auto_filled" and "5,000" in water["answer"] and water["evidence_id"]
    waste = next(x for x in ans if "waste" in x["text"].lower())
    assert waste["status"] == "not_found"
    comp = {r["rule_id"]: r["status"] for r in Q("SELECT * FROM compliance_findings WHERE run_id=?", (rid,))}
    assert comp["BRSR-P6-E9"] == "missing_disclosure" and comp["IFRS-S2-29a3"] == "not_applicable"
    assert Q1("SELECT COUNT(*) n FROM evidence WHERE doc_id=?", (dup,))["n"] == 0  # duplicate not re-counted


def test_fault_recovery():
    _fresh_db()
    tmp = Path(DB_PATH).parent
    a = tmp / "a.txt"
    a.write_text("FY 2023-24 Total water withdrawal 100 kL.")
    did = register_document(a, "evidence")
    rid = X("INSERT INTO runs(objective,status,params,fault_agent,fault_mode,started_at) VALUES(?,?,?,?,?,?)",
            ("t", "queued", json.dumps({"doc_ids": [did]}), "calculation", "hard", now()))
    assert run_workflow(rid)["status"] == "failed"
    assert Q1("SELECT status FROM tasks WHERE run_id=? AND agent='document_extraction'", (rid,))["status"] == "done"
    X("UPDATE runs SET fault_agent='', fault_mode='' WHERE id=?", (rid,))
    assert run_workflow(rid)["status"] == "completed"
    assert Q1("SELECT COUNT(*) n FROM tasks WHERE run_id=? AND agent='document_extraction'", (rid,))["n"] == 1  # not re-run after resume


def selftest():
    tests = [test_units, test_regex_extraction, test_pipeline_calc_and_conflict, test_fault_recovery]
    for t in tests:
        t()
        print("PASS", t.__name__)
    print(f"{len(tests)} tests passed")


# =====================================================================
# MAIN
# =====================================================================
if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", nargs="?", default="serve", choices=["serve", "selftest", "schema", "eval", "dataset"])
    ap.add_argument("--run", type=int)
    ap.add_argument("--extraction")
    ap.add_argument("--answers")
    ap.add_argument("--port", type=int, default=int(os.getenv("PORT", "8000")))
    a = ap.parse_args()
    if a.cmd == "selftest":
        selftest()
    elif a.cmd == "dataset":
        build_dataset(BASE / "dataset")
        print("wrote ./dataset  (evidence/, questionnaire/, ground_truth/)")
    elif a.cmd == "schema":
        Path("schema.sql").write_text(SCHEMA.strip() + "\n", encoding="utf-8")
        print("wrote schema.sql")
    elif a.cmd == "eval":
        init_db()
        rid = a.run or Q1("SELECT MAX(id) m FROM runs")["m"]
        print(json.dumps(evaluate(rid, a.extraction, a.answers), indent=2))
    else:
        import uvicorn
        print(f"Dashboard: http://localhost:{a.port}   (LLM {'ON' if have_llm() else 'OFF - regex extraction mode'})")
        uvicorn.run(create_app(), host="0.0.0.0", port=a.port)
