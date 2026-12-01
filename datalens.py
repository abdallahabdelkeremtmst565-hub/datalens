#!/usr/bin/env python3
"""DataLens: drop in CSV / Excel / Word / PDF / JSON files, browse them as tables,
query them with read-only SQL, ask in plain English, and chart the answer.
Zero third-party dependencies (Python 3.9+). See README for upstream credits."""
import csv, io, json, math, os, re, sqlite3, subprocess, sys, threading, zipfile, hmac, secrets
import time
import xml.etree.ElementTree as ET
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, unquote, quote

__version__ = "0.14.0"
MAX_UPLOAD = int(os.environ.get("MAX_UPLOAD_MB", "20")) * 1024 * 1024
MAX_ROWS = 5000          # rows returned per query
TOKEN = os.environ.get("TOKEN") or ""
HERE = os.path.dirname(os.path.abspath(__file__))
URI = "file:datalens_mem?mode=memory&cache=shared"
DB = sqlite3.connect(URI, uri=True, check_same_thread=False)   # writer / keeper connection
QUERY_SECONDS = float(os.environ.get("QUERY_SECONDS", "3"))
MAX_TABLES, MAX_COLS, MAX_SHEETS = 100, 1000, 50
LOCK = threading.Lock()
META = {}  # table -> {"source": filename, "cols": [...]}

# ---------- converters (idea: Microsoft markitdown, re-implemented without deps) ----------
MAX_ROW_LOAD, MAX_CELLS, PART_CAP, MAX_SHARED = 200000, 2_000_000, 50 * 1024 * 1024, 1_000_000
MAX_INPUT = 50 * 1024 * 1024          # bytes accepted for any single input file
MAX_CELL_CHARS, MAX_PDF_BYTES = 5000, 20_000_000
class Grid(list):
    """Rows of cells plus an optional human-readable note about truncation."""
    note = ""

def clean_name(s, used=()):
    # \w keeps non-ASCII letters (Arabic, accented Latin, CJK...) so original headers survive.
    s = re.sub(r"[^\w]+", "_", str(s).strip()).strip("_").lower()[:60] or "col"
    if s[0].isdigit(): s = "c_" + s
    base, n = s, 2
    while s in used: s, n = f"{base}_{n}", n + 1
    return s

def capped(grid, rows_seen=None, extra=""):
    """Enforce the row, column and total-cell caps while keeping a note."""
    if not grid: return grid
    g = Grid(); width = min(max(len(grid[0]), 1), MAX_COLS); limit = min(MAX_ROW_LOAD + 1, MAX_CELLS // width + 1)
    for i, r in enumerate(grid):
        if i >= limit: break
        g.append(r[:MAX_COLS])
    total = rows_seen if rows_seen is not None else len(grid); nn = []
    if len(grid[0]) > MAX_COLS or any(len(r) > MAX_COLS for r in grid[:limit]): nn.append(f"Only the first {MAX_COLS} columns were loaded.")
    if len(g) < total: nn.append(f"Only the first {len(g) - 1:,} of {total - 1:,} data rows were loaded (limits: {MAX_ROW_LOAD:,} rows, {MAX_CELLS:,} cells).")
    if extra: nn.append(extra)
    g.note = " ".join(nn)
    return g

def rows_from_csv(data):
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    text = data.decode("utf-8-sig", "replace")
    try: dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error: dialect = csv.excel
    old = csv.field_size_limit(1_000_000)
    out = Grid(); seen = 0; width = None; wide = False; clipped = False
    try:
        for r in csv.reader(io.StringIO(text), dialect):
            if not any(c.strip() for c in r): continue
            seen += 1
            if len(r) > MAX_COLS: wide = True
            if width is None: width = min(len(r), MAX_COLS) or 1
            if len(out) <= min(MAX_ROW_LOAD, MAX_CELLS // width):
                if any(len(c) > MAX_CELL_CHARS for c in r[:MAX_COLS]): clipped = True
                out.append([c[:MAX_CELL_CHARS] for c in r[:MAX_COLS]])
    except csv.Error as e: raise ValueError("could not read CSV: " + str(e)[:100])
    finally: csv.field_size_limit(old)
    nn = []
    if wide: nn.append(f"Only the first {MAX_COLS} columns were loaded.")
    if len(out) < seen: nn.append(f"Only the first {len(out) - 1:,} of {seen - 1:,} data rows were loaded (limits: {MAX_ROW_LOAD:,} rows, {MAX_CELLS:,} cells).")
    if clipped: nn.append(f"Cells longer than {MAX_CELL_CHARS:,} characters were shortened.")
    out.note = " ".join(nn)
    return out

def safe_zip(data):
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    z = zipfile.ZipFile(io.BytesIO(data))
    infos = z.infolist()
    if len(infos) > 5000: raise ValueError("archive has too many parts")
    if sum(i.file_size for i in infos) > 200 * 1024 * 1024 or any(i.file_size > PART_CAP for i in infos): raise ValueError("archive part is too large (limit 50 MB per part)")
    return z

def _no_dtd(*a): raise ValueError("XML with DTD/entities is not allowed")
def _read_part(z, name, cap=PART_CAP):
    try: raw = z.open(name).read(cap + 1)
    except KeyError: raise ValueError(f"file is missing the part {name}")
    if len(raw) > cap: raise ValueError("part too large")
    return raw
def safe_xml(raw):
    """Parse small XML but refuse any DOCTYPE/entity, in any encoding."""
    if not (raw.startswith(b"<") or raw.startswith(b"\xef\xbb\xbf<")): raise ValueError("unsupported XML encoding")
    from xml.parsers import expat
    p = expat.ParserCreate(); p.StartDoctypeDeclHandler = _no_dtd; p.EntityDeclHandler = _no_dtd
    try: p.Parse(raw, True); return ET.fromstring(raw)
    except (expat.ExpatError, ET.ParseError) as e: raise ValueError("bad XML: " + str(e)[:100])

class _Stop(Exception): pass
def stream_xml(z, name, start, end, chars):
    """Feed a zip part to expat in chunks (no tree in memory); DOCTYPE/entities refused; byte-capped."""
    from xml.parsers import expat
    p = expat.ParserCreate(namespace_separator="}"); p.StartDoctypeDeclHandler = _no_dtd; p.EntityDeclHandler = _no_dtd
    loc = lambda n: n.rsplit("}", 1)[-1]
    p.StartElementHandler = lambda n, a: start(loc(n), a); p.EndElementHandler = lambda n: end(loc(n)); p.CharacterDataHandler = chars
    try: f = z.open(name)
    except KeyError: raise ValueError(f"file is missing the part {name}")
    fed = 0; first = True
    try:
        while True:
            chunk = f.read(65536)
            if not chunk: break
            if first:
                if not (chunk.startswith(b"<") or chunk.startswith(b"\xef\xbb\xbf<")): raise ValueError("unsupported XML encoding")
                first = False
            fed += len(chunk)
            if fed > PART_CAP: raise ValueError("part too large")
            p.Parse(chunk, False)
        p.Parse(b"", True)
    except _Stop: pass
    except expat.ExpatError as e: raise ValueError("bad XML: " + str(e)[:100])

def _col_index(ref):
    m = re.match(r"([A-Z]{1,3})\d*$", ref or "")
    if not m: return None
    idx = 0
    for ch in m.group(1): idx = idx * 26 + ord(ch) - 64
    if idx > MAX_COLS: raise ValueError(f"sheet has more than {MAX_COLS} columns")
    return idx - 1

def _shared_strings(z):
    out = []; st = {"in_t": False, "cur": []}
    def start(n, a):
        if n == "t": st["in_t"] = True
        elif n == "si": st["cur"] = []
    def end(n):
        if n == "t": st["in_t"] = False
        elif n == "si":
            out.append("".join(st["cur"])[:5000])
            if len(out) > MAX_SHARED: raise ValueError("too many shared strings")
    def chars(d):
        if st["in_t"] and sum(map(len, st["cur"])) < 5000: st["cur"].append(d)
    stream_xml(z, "xl/sharedStrings.xml", start, end, chars)
    return out

def _sheet_grid(z, path, ss):
    grid = Grid(); st = {"cells": None, "ref": None, "t": None, "buf": None, "tag": None, "seen": 0, "width": 0}
    def start(n, a):
        if n == "row": st["cells"] = {}
        elif n == "c": st["ref"], st["t"], st["buf"] = a.get("r"), a.get("t"), None
        elif n in ("v", "t") and st["cells"] is not None: st["tag"] = n; st["buf"] = (st["buf"] or []) if n == "t" else []
    def chars(d):
        if st["tag"] and st["buf"] is not None and sum(map(len, st["buf"])) < 5000: st["buf"].append(d)
    def end(n):
        if n in ("v", "t"): st["tag"] = None if n == "v" else st["tag"]
        if n == "c" and st["cells"] is not None and st["buf"] is not None:
            i = _col_index(st["ref"])
            if i is not None:
                val = "".join(st["buf"])
                if st["t"] == "s":
                    try: val = ss[int(val)]
                    except (ValueError, IndexError): val = ""
                if val != "": st["cells"][i] = val
        elif n == "row" and st["cells"]:
            st["seen"] += 1; width = max(st["cells"]) + 1; st["width"] = max(st["width"], width)
            if len(grid) <= MAX_ROW_LOAD and (len(grid) + 1) * max(st["width"], 1) <= MAX_CELLS: grid.append([st["cells"].get(k, "") for k in range(width)])
            elif st["seen"] > MAX_ROW_LOAD + 50: raise _Stop()
            st["cells"] = None
    stream_xml(z, path, start, end, chars)
    if st["seen"] > len(grid): grid.note = f"Only the first {len(grid) - 1:,} data rows were loaded (limits: {MAX_ROW_LOAD:,} rows, {MAX_CELLS:,} cells)."
    return grid

def tables_from_xlsx(data):
    z = safe_zip(data); out = {}
    ss = _shared_strings(z) if "xl/sharedStrings.xml" in z.namelist() else []
    wb = safe_xml(_read_part(z, "xl/workbook.xml", 5_000_000))
    rel = {r.get("Id"): r.get("Target") for r in safe_xml(_read_part(z, "xl/_rels/workbook.xml.rels", 5_000_000))}
    rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    skipped = 0
    for n_sheet, sh in enumerate(wb.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet")):
        if n_sheet >= MAX_SHEETS: skipped += 1; continue
        target = (rel.get(sh.get(rid)) or "").lstrip("/")
        if not target: continue
        out[sh.get("name") or f"sheet{n_sheet + 1}"] = _sheet_grid(z, target if target.startswith("xl/") else "xl/" + target, ss)
    if skipped and out: g = next(iter(out.values())); g.note = (g.note + f" {skipped} more sheet(s) were not read (limit {MAX_SHEETS}).").strip()
    return out

def tables_from_docx(data):
    z = safe_zip(data)
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    root = safe_xml(_read_part(z, "word/document.xml")); out = {}
    skipped = 0
    for i, tbl in enumerate(root.iter(W + "tbl"), 1):
        if i > MAX_SHEETS: skipped += 1; continue
        grid = capped([["".join(t.text or "" for t in tc.iter(W + "t")) for tc in tr.iter(W + "tc")] for tr in tbl.iter(W + "tr")])
        if grid: out[f"table_{i}"] = grid
    paras = ["".join(t.text or "" for t in p.iter(W + "t")) for p in root.iter(W + "p")]
    out["text"] = capped([["line", "text"]] + [[str(i), p[:MAX_CELL_CHARS]] for i, p in enumerate(paras, 1) if p.strip()], extra=(f"{skipped} more table(s) were not read (limit {MAX_SHEETS})." if skipped else ""))
    return out

def tables_from_pdf(data):
    """Read text with poppler's pdftotext (must be installed). Output is capped while it is being read."""
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    import threading
    try: p = subprocess.Popen(["pdftotext", "-layout", "-", "-"], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)
    except OSError: raise ValueError("PDF import needs poppler's 'pdftotext' on your PATH (apt install poppler-utils / brew install poppler)")
    timer = threading.Timer(30, p.kill); timer.start()
    def feed():
        try: p.stdin.write(data)
        except (BrokenPipeError, OSError): pass
        finally:
            try: p.stdin.close()
            except OSError: pass
    feeder = threading.Thread(target=feed, daemon=True); feeder.start()
    raw = p.stdout.read(MAX_PDF_BYTES + 1); cut = len(raw) > MAX_PDF_BYTES
    if cut: p.kill()
    p.wait(); timer.cancel()
    if p.returncode not in (0, None) and not cut and not raw: raise ValueError("could not read this PDF (is it encrypted or damaged?)")
    txt = raw[:MAX_PDF_BYTES].decode("utf-8", "replace")
    rows = [["page", "line", "text"]]; clipped = False; stop = False
    for pg, page in enumerate(txt.split("\f"), 1):
        for n, line in enumerate((l for l in page.splitlines() if l.strip()), 1):
            if len(line.strip()) > MAX_CELL_CHARS: clipped = True
            rows.append([str(pg), str(n), line.strip()[:MAX_CELL_CHARS]])
            if len(rows) > MAX_ROW_LOAD + 1: stop = True; break
        if stop: break
    extra = []
    if cut: extra.append(f"PDF text was cut after {MAX_PDF_BYTES // 1_000_000} MB.")
    if stop: extra.append("PDF text was cut at the row limit.")
    if len(txt.strip()) == 0: extra.append("No text found. Scanned PDFs need OCR first.")
    return {"text": capped(rows, extra=" ".join(extra))}

def tables_from_json(data):
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    try: obj = json.loads(data.decode("utf-8-sig"))
    except RecursionError: raise ValueError("JSON nested too deeply")
    if isinstance(obj, dict):
        lists = [v for v in obj.values() if isinstance(v, list) and v and isinstance(v[0], dict)]
        obj = lists[0] if lists else [obj]
    if not (isinstance(obj, list) and obj and isinstance(obj[0], dict)): raise ValueError("JSON must be a list of objects")
    keys = {}; more_keys = False               # dict keeps order, O(1) membership
    for r in obj[:MAX_ROW_LOAD + 1]:
        if not isinstance(r, dict): continue
        for k in r:
            if k in keys: continue
            if len(keys) >= MAX_COLS: more_keys = True; continue
            keys[k] = None
    keys = list(keys)
    cell = lambda v: json.dumps(v)[:MAX_CELL_CHARS] if isinstance(v, (dict, list)) else ("" if v is None else v)
    rows = [[cell(r.get(k)) for k in keys] if isinstance(r, dict) else [""] * len(keys) for r in obj[:MAX_ROW_LOAD + 1]]
    g = capped([[str(k) for k in keys]] + rows, rows_seen=len(obj) + 1, extra=(f"Only the first {MAX_COLS} distinct keys were kept." if more_keys else ""))
    return {"data": g}

def convert(filename, data):
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    ext = os.path.splitext(filename.lower())[1]
    if ext in (".csv", ".tsv", ".txt"): return {"": rows_from_csv(data)}
    if ext == ".xlsx": return tables_from_xlsx(data)
    if ext == ".docx": return tables_from_docx(data)
    if ext == ".pdf": return tables_from_pdf(data)
    if ext == ".json": return tables_from_json(data)
    raise ValueError("Unsupported file type: " + (ext or "none"))

def num(v):
    s = str(v).replace(",", "").replace("$", "").strip()
    if not s or "_" in s or len(s) > 40: return None
    try: x = float(s)
    except ValueError: return None
    return x if math.isfinite(x) else None

def looks_like_header(row):
    """A header row is all text. A first row holding numbers is data, even when it comes first
    (summary tabs like a label/value sheet whose first row is Total, 5000)."""
    filled = [str(c).strip() for c in row if str(c).strip() != ""]
    return bool(filled) and all(num(c) is None for c in filled)

def with_generated_header(grid, note=""):
    """Prepend col_1..col_N as the header when the first row is data; keeps the row and says so."""
    hdr = [f"col_{i + 1}" for i in range(len(grid[0]))]
    g = Grid([hdr] + [list(r) for r in grid])
    g.note = (note + " The first row looked like data, not column names, so the columns are named col_1, col_2, ... and that row was kept as data.").strip()
    return g

def _cell(v, t):
    if str(v).strip() == "": return None
    if t == "INTEGER": return int(_clean(v))
    if t == "REAL": return num(v)
    return v

INT_RE = re.compile(r"^[+-]?\d+$"); LEAD0_RE = re.compile(r"^[+-]?0\d")
def _clean(v): return str(v).replace(",", "").replace("$", "").strip()
def infer_type(vals):
    """INTEGER (exact, 64-bit), REAL (up to 15 significant digits) or TEXT. Anything that a number type
    would change (leading zeros, more than 15 digits, beyond 64-bit) stays TEXT so the exact digits survive."""
    if not vals: return "TEXT", ""
    c = [_clean(v) for v in vals]
    if all(INT_RE.match(x) for x in c):
        if any(LEAD0_RE.match(x) for x in c): return "TEXT", "leading zeros"
        if any(len(x.lstrip("+-").lstrip("0")) > 19 for x in c): return "TEXT", "numbers larger than 64 bits"   # int() would overflow the digit cap
        if all(abs(int(x)) <= 9223372036854775807 for x in c): return "INTEGER", ""
        return "TEXT", "numbers larger than 64 bits"
    if all(num(v) is not None for v in vals):
        if any(len(re.sub(r"\D", "", x.lower().split("e")[0]).lstrip("0")) > 15 for x in c): return "TEXT", "more digits than a decimal number can hold exactly"
        return "REAL", ""
    return "TEXT", ""

def load_table(base, grid):
    if len(grid) < 1: raise ValueError("empty table")
    if len(META) >= MAX_TABLES: raise ValueError("too many tables loaded")
    wide = len(grid[0]) > MAX_COLS
    note0 = getattr(grid, 'note', '')
    grid = Grid(r[:MAX_COLS] for r in grid); grid.note = note0
    if not looks_like_header(grid[0]): grid = with_generated_header(grid, note0)
    used = []; cols = []
    for h in grid[0]: cols.append(clean_name(h, cols))
    body = [r + [""] * (len(cols) - len(r)) for r in grid[1:]]
    types = []; kept = []
    for i in range(len(cols)):
        t, why = infer_type([r[i] for r in body if str(r[i]).strip() != ""]); types.append(t)
        if why: kept.append((cols[i], why))
    notes = [getattr(grid, "note", "").strip()] if getattr(grid, "note", "") else []
    for cname, why in kept[:10]: notes.append(f'Column {cname} is kept as text to preserve its exact digits ({why}). Sums and averages need a number column.')
    if wide: notes.append(f"Only the first {MAX_COLS} columns were loaded.")
    name = clean_name(base, META.keys())
    with LOCK:
        DB.execute(f'CREATE TABLE "{name}" (' + ",".join(f'"{c}" {t}' for c, t in zip(cols, types)) + ")")
        DB.executemany(f'INSERT INTO "{name}" VALUES ({",".join("?" * len(cols))})',
            [[_cell(r[i], types[i]) for i in range(len(cols))] for r in body])
        DB.commit()
    META[name] = {"source": base, "cols": [{"name": c, "type": t} for c, t in zip(cols, types)], "notes": notes}
    return name

def ingest(filename, data):
    filename = os.path.basename(filename)[:120] or "upload"
    stem = os.path.splitext(filename)[0]; made = []
    for sheet, grid in convert(filename, data).items():
        made.append(load_table(f"{stem}_{sheet}" if sheet else stem, grid))
    return made

# ---------- read-only SQL (idea: Datasette's read-only SQL console) ----------
BAD_FUNCS = {"load_extension", "randomblob", "zeroblob", "readfile", "writefile", "fts3_tokenizer"}
def _auth(action, a, b, db, src):
    if action == sqlite3.SQLITE_FUNCTION: return sqlite3.SQLITE_DENY if (b or "").lower() in BAD_FUNCS else sqlite3.SQLITE_OK
    return sqlite3.SQLITE_OK if action in (sqlite3.SQLITE_SELECT, sqlite3.SQLITE_READ, 33) else sqlite3.SQLITE_DENY  # 33 = SQLITE_RECURSIVE

def run_sql(sql, params=(), limit=None):
    """Each query gets its own read-only connection with a time limit, so one slow query never blocks others."""
    sql = sql.strip().rstrip(";")
    if len(sql) > 20000: raise ValueError("query too long")
    if ";" in sql or not re.match(r"(?is)^\s*(select|with)\b", sql): raise ValueError("Only a single SELECT query is allowed")
    con = sqlite3.connect(URI, uri=True, timeout=5)
    try:
        con.execute("PRAGMA query_only=1"); con.set_authorizer(_auth)
        deadline = time.monotonic() + QUERY_SECONDS
        con.set_progress_handler(lambda: 1 if time.monotonic() > deadline else 0, 10000)
        try:
            cur = con.execute(sql, params); cols = [d[0] for d in cur.description]
            cap = limit or MAX_ROWS; rows = cur.fetchmany(cap + 1)
        except sqlite3.OperationalError as e:
            if "interrupted" in str(e): raise ValueError(f"query stopped after {QUERY_SECONDS:g}s limit")
            raise
    finally: con.close()
    truncated = len(rows) > cap
    rows = [tuple(("<blob %d bytes>" % len(v)) if isinstance(v, bytes) else (v[:5000] if isinstance(v, str) else (str(v) if isinstance(v, int) and abs(v) > 2 ** 53 else v)) for v in r) for r in rows[:cap]]   # big ints go out as text: JSON/JS would round them
    return {"columns": cols, "rows": rows, "truncated": truncated}

# ---------- plain-English questions (idea: Vanna's text-to-SQL, rule-based, no paid LLM) ----------
def _find(words, cols):
    best = None
    for c in cols:
        parts = c["name"].split("_"); hits = sum(1 for p in parts if p and any(w == p or w.rstrip("s") == p.rstrip("s") for w in words))
        if hits and (best is None or hits > best[0]): best = (hits, c)
    return best[1] if best else None

class NeedAgg(Exception):
    """The question names a number column but not what to do with it (total, average, count)."""

def ask(question, table, agg=None):
    if agg not in (None, "SUM", "AVG", "COUNT", "MAX", "MIN"): raise ValueError("unknown aggregate")
    sql, why, notes = _ask(question, table, agg); return sql, why, notes

def _ask(question, table, agg_override=None):
    cols = META[table]["cols"]; q = question.lower().strip("?! .")
    nums = [c for c in cols if c["type"] in ("REAL", "INTEGER")]; txts = [c for c in cols if c["type"] == "TEXT"]
    words = re.findall(r"[a-z0-9]+", q); t = f'"{table}"'
    m_n = re.search(r"\b(top|bottom|first|best|worst)\s+(\d+)", q); limit = int(m_n.group(2)) if m_n else 10
    order = "ASC" if re.search(r"\b(bottom|lowest|least|worst|smallest)\b", q) else "DESC"
    agg = "SUM"; explicit = False
    for w, f in (("average", "AVG"), ("avg", "AVG"), ("mean", "AVG"), ("maximum", "MAX"), ("max", "MAX"), ("minimum", "MIN"), ("min", "MIN"), ("total", "SUM"), ("sum", "SUM")):
        if re.search(rf"\b{w}\b", q): agg = f; explicit = True; break
    by = re.split(r"\b(?:by|per|for each|each|across)\b", q, maxsplit=1)
    left, right = by[0].split(), (by[1].split() if len(by) > 1 else [])
    wants_count = re.search(r"\b(how many|count|number of)\b", q)
    if wants_count and not right:
        return f"SELECT COUNT(*) AS rows FROM {t}", "Counting all rows.", []
    if wants_count and right:
        gd = _find(right, cols)
        if gd:
            lim = f" LIMIT {limit}" if m_n else ""
            return (f'SELECT "{gd["name"]}", COUNT(*) AS row_count FROM {t} GROUP BY "{gd["name"]}" ORDER BY 2 {order}{lim}', f"Number of rows for each {gd['name']}.", [])
    measure = _find(left, nums) or _find(words, nums) or (nums[0] if nums else None)
    dim = _find(right, cols) if right else None
    a, b = _find(left, txts), (_find(right, nums) if right else None)
    if a and b: measure, dim = b, a   # "top 3 product by revenue"
    if dim is None and re.search(r"\b(top|bottom|best|worst|highest|lowest)\b", q): dim = _find(left, txts) or (txts[0] if txts else None)
    if dim is None and right == [] and re.search(r"\b(over time|trend|monthly|by month)\b", q):
        dim = next((c for c in cols if "date" in c["name"] or "month" in c["name"]), None)
    notes = []
    named = lambda side: _find(side, nums)
    if measure and not (named(left) or named(words) or (b and b is measure)): notes.append(f'No number column matched your words, so I used "{measure["name"]}".')
    if measure and len([c for c in nums if _find(words, [c])]) > 1: notes.append(f'More than one number column matched, I picked "{measure["name"]}".')
    if dim and len([c for c in txts if _find(right or left, [c])]) > 1: notes.append(f'More than one category column matched, I picked "{dim["name"]}".')
    if measure and not explicit and agg_override is None: raise NeedAgg(measure["name"])   # never assume SUM: ask first
    if agg_override: agg = agg_override
    if agg == "COUNT":
        if re.search(r"\b(over time|trend|monthly|per month|by month)\b", q):
            d = next((c for c in cols if "date" in c["name"]), None)
            if d: return f'SELECT substr("{d["name"]}",1,7) AS month, COUNT(*) AS row_count FROM {t} GROUP BY month ORDER BY month', "Number of rows per month.", notes
        if dim: return f'SELECT "{dim["name"]}", COUNT(*) AS row_count FROM {t} GROUP BY "{dim["name"]}" ORDER BY 2 {order}' + (f" LIMIT {limit}" if m_n else ""), f"Number of rows for each {dim['name']}.", notes
        return f"SELECT COUNT(*) AS row_count FROM {t}", "Counting all rows.", notes
    if re.search(r"\b(over time|trend|monthly|per month|by month)\b", q):
        d = next((c for c in cols if "date" in c["name"]), None)
        if d and measure:
            return (f'SELECT substr("{d["name"]}",1,7) AS month, {agg}("{measure["name"]}") AS {agg.lower()}_{measure["name"]} FROM {t} GROUP BY month ORDER BY month',
                    f"{agg} of {measure['name']} per month.", notes)
    if measure and dim:
        lim = f" LIMIT {limit}" if m_n else ""   # no silent cut: a plain "by region" returns every group (run_sql caps with a stated truncation)
        return (f'SELECT "{dim["name"]}", {agg}("{measure["name"]}") AS {agg.lower()}_{measure["name"]} FROM {t} GROUP BY "{dim["name"]}" ORDER BY 2 {order}{lim}',
                f"{agg} of {measure['name']} grouped by {dim['name']}.", notes)
    if measure:
        return f'SELECT {agg}("{measure["name"]}") AS {agg.lower()}_{measure["name"]} FROM {t}', f"{agg} of {measure['name']} over all rows.", notes
    return f"SELECT * FROM {t} LIMIT 20", "I could not match your words to columns, so here are the first rows. Try: top 5 <category> by <number column>.", ["No columns matched your question."]

GENERATED_RE = re.compile(r"^col(_\d+)?$")   # placeholder names from missing headers: never a real join key
def join_hints():
    """Suggest joins: columns with the same name and type in two different tables."""
    out = []; names = list(META)
    for i, a in enumerate(names):
        for b in names[i + 1:]:
            for ca in META[a]["cols"]:
                if GENERATED_RE.match(ca["name"]): continue
                for cb in META[b]["cols"]:
                    if ca["name"] == cb["name"] and ca["type"] == cb["type"]:
                        out.append({"a": a, "b": b, "column": ca["name"], "sql": f'SELECT * FROM "{a}" JOIN "{b}" ON "{a}"."{ca["name"]}" = "{b}"."{ca["name"]}" LIMIT 50'})
    return out

def profile(table):
    out = []
    for c in META[table]["cols"]:
        n = f'"{c["name"]}"'
        r = run_sql(f'SELECT COUNT({n}), COUNT(*)-COUNT({n}), COUNT(DISTINCT {n})' + (f', MIN({n}), MAX({n}), ROUND(AVG({n}),2)' if c["type"] != "TEXT" else "") + f' FROM "{table}"')["rows"][0]
        d = {"name": c["name"], "type": c["type"], "filled": r[0], "missing": r[1], "distinct": r[2]}
        if c["type"] != "TEXT": d.update(min=r[3], max=r[4], avg=r[5])
        else: d["top"] = run_sql(f'SELECT {n}, COUNT(*) FROM "{table}" WHERE {n} IS NOT NULL GROUP BY {n} ORDER BY 2 DESC LIMIT 3')["rows"]
        out.append(d)
    return out

def to_markdown(table, limit=200):
    """Returns (text, total_rows, shown_rows). A cut is stated in the text itself."""
    total = run_sql(f'SELECT COUNT(*) FROM "{table}"')["rows"][0][0]
    r = run_sql(f'SELECT * FROM "{table}" LIMIT {limit}', limit=limit)
    esc = lambda v: re.sub(r"([\\`*_{}\[\]<>|#])", r"\\\1", str(v if v is not None else "")).replace("\n", " ")
    lines = ["| " + " | ".join(esc(c) for c in r["columns"]) + " |", "|" + "---|" * len(r["columns"])] + ["| " + " | ".join(esc(v) for v in row) + " |" for row in r["rows"]]
    if total > len(r["rows"]): lines += ["", f"_Showing the first {len(r['rows']):,} of {total:,} rows. Use the full Markdown download for everything._"]
    return "\n".join(lines), total, len(r["rows"])

def to_csv(table):
    r = run_sql(f'SELECT * FROM "{table}"', limit=1_000_000); buf = io.StringIO(); w = csv.writer(buf); w.writerow(r["columns"])
    for row in r["rows"]: w.writerow(["'" + v if isinstance(v, str) and v[:1] in ("=", "+", "-", "@", "\t", "\r") else v for v in row])  # block CSV formula injection
    return buf.getvalue()

# ---------- HTTP ----------
CSP = "default-src 'self'; style-src 'self'; script-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'self'; frame-ancestors 'none'"
def _read(name):
    with open(os.path.join(HERE, name), "rb") as f: return f.read()

def _cd(name, ext):
    """Content-Disposition with an ASCII fallback plus an RFC 5987 UTF-8 filename (Arabic names survive)."""
    fb = re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("_") or "export"
    return {"Content-Disposition": f"attachment; filename=\"{fb}.{ext}\"; filename*=UTF-8''{quote(name, safe='')}.{ext}"}

class H(BaseHTTPRequestHandler):
    server_version = "DataLens/" + __version__
    timeout = 15   # drop slow/stalled clients
    def log_message(self, *a): pass
    def _send(self, code, body, ctype="application/json", extra=None):
        b = body if isinstance(body, bytes) else (body if isinstance(body, str) else json.dumps(body, default=str)).encode()
        self.send_response(code)
        for k, v in {"Content-Type": ctype + "; charset=utf-8", "Content-Length": len(b), "X-Content-Type-Options": "nosniff", "Cache-Control": "no-store", "Content-Security-Policy": CSP, "X-Frame-Options": "DENY", **(extra or {})}.items(): self.send_header(k, str(v))
        self.end_headers(); self.wfile.write(b)
    def _authed(self):
        if not TOKEN: return True
        got = self.headers.get("Authorization", "").removeprefix("Bearer ") or (re.search(r"dl_token=([^;]+)", self.headers.get("Cookie", "")) or [None, ""])[1]
        return hmac.compare_digest(got.encode(), TOKEN.encode())
    def _guard(self):
        u = urlparse(self.path)
        host = self.headers.get("Host", "").rsplit(":", 1)[0].strip("[]").lower()
        if host not in ALLOWED_HOSTS: self._send(403, {"error": "bad host"}); return None   # DNS-rebinding guard
        org = self.headers.get("Origin")
        if self.command == "POST" and org and urlparse(org).netloc.lower() != self.headers.get("Host", "").lower(): self._send(403, {"error": "cross-origin"}); return None

        if TOKEN and u.path == "/" and parse_qs(u.query).get("token", [""])[0] and hmac.compare_digest(parse_qs(u.query)["token"][0].encode(), TOKEN.encode()):
            self._send(302, b"", "text/plain", {"Location": "/", "Set-Cookie": f"dl_token={TOKEN}; HttpOnly; SameSite=Strict; Path=/" + ("; Secure" if os.environ.get("COOKIE_SECURE") else "")}); return None
        if not self._authed(): self._send(401, {"error": "token required"}); return None
        return u
    def do_HEAD(self): self.do_GET()
    def do_GET(self):
        u = self._guard()
        if not u: return
        p = unquote(u.path); qs = parse_qs(u.query)   # browsers percent-encode non-ASCII table names
        try:
            if p == "/": return self._send(200, _read("index.html"), "text/html")
            if p == "/favicon.ico": return self._send(204, b"", "image/x-icon")
            if p in ("/app.js", "/app.css"): return self._send(200, _read(p[1:]), "text/javascript" if p.endswith("js") else "text/css")
            if p == "/api/joins": return self._send(200, join_hints())
            if p == "/api/tables": return self._send(200, [{"name": k, **v} for k, v in META.items()])
            m = re.match(r"/api/(profile|md)/([\w]+)$", p)
            if m and m[2] in META:
                if m[1] == "profile": return self._send(200, profile(m[2]))
                text, total, shown = to_markdown(m[2]); return self._send(200, {"markdown": text, "total": total, "shown": shown, "truncated": total > shown})
            m = re.match(r"/export/([\w]+)\.md$", p)
            if m and m[1] in META: return self._send(200, to_markdown(m[1], limit=200000)[0], "text/markdown", _cd(m[1], "md"))
            m = re.match(r"/export/([\w]+)\.csv$", p)
            if m and m[1] in META: return self._send(200, to_csv(m[1]), "text/csv", _cd(m[1], "csv"))
            m = re.match(r"/api/table/([\w]+)$", p)
            if m and m[1] in META:
                off = max(0, int(qs.get("offset", ["0"])[0])); lim = min(500, max(1, int(qs.get("limit", ["50"])[0])))
                like = qs.get("q", [""])[0]; where, args = "", []
                if like:
                    where = " WHERE " + " OR ".join(f'CAST("{c["name"]}" AS TEXT) LIKE ?' for c in META[m[1]]["cols"]); args = [f"%{like}%"] * len(META[m[1]]["cols"])
                sort = qs.get("sort", [""])[0]; order = ""
                if sort in [c["name"] for c in META[m[1]]["cols"]]: order = f' ORDER BY "{sort}" ' + ("DESC" if qs.get("dir", [""])[0] == "desc" else "ASC")
                r = run_sql(f'SELECT * FROM "{m[1]}"{where}{order} LIMIT {lim} OFFSET {off}', args)
                r["total"] = run_sql(f'SELECT COUNT(*) FROM "{m[1]}"{where}', args)["rows"][0][0]
                return self._send(200, r)
            self._send(404, {"error": "not found"})
        except Exception as e: self._send(400, {"error": str(e)})
    def do_POST(self):
        u = self._guard()
        if not u: return
        try:
            n = int(self.headers.get("Content-Length", "0"))
            if n < 0: raise ValueError("bad length")
            if n > MAX_UPLOAD: return self._send(413, {"error": "file too large"})
            body = self.rfile.read(n)
            if u.path == "/api/upload":
                names = ingest(unquote(self.headers.get("X-Filename", "upload.csv")), body)
                return self._send(200, {"tables": names, "warnings": [f"{n}: {w}" for n in names for w in META[n]["notes"]]})
            req = json.loads(body or b"{}")
            if u.path == "/api/sql": return self._send(200, run_sql(req.get("sql", "")))
            if u.path == "/api/ask":
                t = req.get("table", "")
                if t not in META: raise ValueError("No file is loaded yet. Drop a file above first." if not t else f'No table named "{t}" is loaded. Pick one from the tables list.')
                try: sql, why, notes = ask(req.get("question", ""), t, req.get("agg"))
                except NeedAgg as e:
                    return self._send(200, {"choose": ["SUM", "AVG", "COUNT"], "measure": str(e), "explanation": f'Do you want the total, the average, or the number of rows for "{e}"? I will not guess.'})
                r = run_sql(sql); r.update(sql=sql, explanation=why, notes=notes)
                return self._send(200, r)
            self._send(404, {"error": "not found"})
        except Exception as e: self._send(400, {"error": str(e)[:300] or "bad request"})

ALLOWED_HOSTS = {"127.0.0.1", "localhost", "::1"} | {h.strip().lower() for h in os.environ.get("ALLOWED_HOSTS", "").split(",") if h.strip()}
class Srv(ThreadingHTTPServer): daemon_threads = True; request_queue_size = 64

def main():
    global TOKEN
    port = int(os.environ.get("PORT", "8765")); host = os.environ.get("HOST", "127.0.0.1")
    if host not in ("127.0.0.1", "localhost") and not TOKEN: TOKEN = secrets.token_urlsafe(16); print("Public bind needs a token. Generated:", TOKEN)
    if host not in ("127.0.0.1", "localhost"): ALLOWED_HOSTS.add(host.lower())
    for f in sys.argv[1:]: print("loaded", ingest(f, open(f, "rb").read()))
    if host not in ("127.0.0.1", "localhost"):
        print("WARNING: bound to a non-local address. This server speaks plain HTTP, has one shared token, no accounts, no rate limiting and no per-user isolation. Put it behind an HTTPS reverse proxy (see README) and do not share it between people.")
    print(f"DataLens {__version__} on http://{host}:{port}" + (f"/?token={TOKEN}" if TOKEN else ""))
    Srv((host, port), H).serve_forever()
if __name__ == "__main__": main()
