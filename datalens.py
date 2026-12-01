#!/usr/bin/env python3
"""DataLens: drop in CSV / Excel / Word / PDF / JSON files, browse them as tables,
query them with read-only SQL, ask in plain English, and chart the answer.
Zero third-party dependencies (Python 3.9+). See README for upstream credits."""
import csv, io, json, os, re, sqlite3, subprocess, sys, threading, zipfile, hmac, secrets
import time
import xml.etree.ElementTree as ET
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, unquote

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
def clean_name(s, used=()):
    s = re.sub(r"[^0-9a-zA-Z_]+", "_", str(s).strip()).strip("_").lower() or "col"
    if s[0].isdigit(): s = "c_" + s
    base, n = s, 2
    while s in used: s, n = f"{base}_{n}", n + 1
    return s

def rows_from_csv(data):
    text = data.decode("utf-8-sig", "replace")
    try: dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error: dialect = csv.excel
    return [r for r in csv.reader(io.StringIO(text), dialect) if any(c.strip() for c in r)]

def safe_zip(data):
    z = zipfile.ZipFile(io.BytesIO(data))
    if sum(i.file_size for i in z.infolist()) > 100 * 1024 * 1024: raise ValueError("archive expands to more than 100 MB")
    return z
def safe_xml(raw):
    """Parse XML but refuse any DOCTYPE/entity, in any encoding."""
    if not (raw.startswith(b"<") or raw.startswith(b"\xef\xbb\xbf<")): raise ValueError("unsupported XML encoding")
    def no_dtd(*a): raise ValueError("XML with DTD/entities is not allowed")
    from xml.parsers import expat
    p = expat.ParserCreate(); p.StartDoctypeDeclHandler = no_dtd; p.EntityDeclHandler = no_dtd
    try: p.Parse(raw, True); return ET.fromstring(raw)
    except (expat.ExpatError, ET.ParseError) as e: raise ValueError("bad XML: " + str(e)[:100])

def _x(tag): return "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}" + tag
def tables_from_xlsx(data):
    z = safe_zip(data); out = {}
    ss = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in safe_xml(z.read("xl/sharedStrings.xml")).iter(_x("si")):
            ss.append("".join(t.text or "" for t in si.iter(_x("t"))))
    wb = safe_xml(z.read("xl/workbook.xml"))
    rel = {r.get("Id"): r.get("Target") for r in safe_xml(z.read("xl/_rels/workbook.xml.rels"))}
    rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    for n_sheet, sh in enumerate(wb.iter(_x("sheet"))):
        if n_sheet >= MAX_SHEETS: break
        target = rel[sh.get(rid)].lstrip("/")
        path = target if target.startswith("xl/") else "xl/" + target
        grid = []
        for row in safe_xml(z.read(path)).iter(_x("row")):
            cells = {}
            for c in row.iter(_x("c")):
                m = re.match(r"[A-Z]{1,4}", c.get("r") or "")
                if not m: continue
                col = m.group(0)
                idx = 0
                for ch in col[:4]: idx = idx * 26 + ord(ch) - 64
                if len(col) > 3 or idx > MAX_COLS: raise ValueError(f"sheet has more than {MAX_COLS} columns")
                v = c.find(_x("v")); t = c.get("t")
                if t == "inlineStr": val = "".join(x.text or "" for x in c.iter(_x("t")))
                elif v is None: continue
                elif t == "s": val = ss[int(v.text)]
                else: val = v.text
                cells[idx - 1] = val
            if len(grid) >= 200001: break
            if cells: grid.append([cells.get(i, "") for i in range(max(cells) + 1)])
        out[sh.get("name")] = grid
    return out

def tables_from_docx(data):
    z = safe_zip(data)
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    root = safe_xml(z.read("word/document.xml")); out = {}
    for i, tbl in enumerate(root.iter(W + "tbl"), 1):
        grid = [["".join(t.text or "" for t in tc.iter(W + "t")) for tc in tr.iter(W + "tc")] for tr in tbl.iter(W + "tr")]
        if grid: out[f"table_{i}"] = grid
    paras = ["".join(t.text or "" for t in p.iter(W + "t")) for p in root.iter(W + "p")]
    out["text"] = [["line", "text"]] + [[str(i), p] for i, p in enumerate(paras, 1) if p.strip()]
    return out

def tables_from_pdf(data):
    try: txt = subprocess.run(["pdftotext", "-layout", "-", "-"], input=data, capture_output=True, timeout=30, check=True).stdout[:20_000_000].decode("utf-8", "replace")
    except (OSError, subprocess.SubprocessError): raise ValueError("PDF needs the 'pdftotext' tool (poppler) installed, or the file is not a readable PDF")
    out = {"text": [["page", "line", "text"]]}
    for p, page in enumerate(txt.split("\f"), 1):
        for n, line in enumerate((l for l in page.splitlines() if l.strip()), 1): out["text"].append([str(p), str(n), line.strip()])
    return out

def tables_from_json(data):
    try: obj = json.loads(data.decode("utf-8-sig"))
    except RecursionError: raise ValueError("JSON nested too deeply")
    if isinstance(obj, dict):
        lists = [v for v in obj.values() if isinstance(v, list) and v and isinstance(v[0], dict)]
        obj = lists[0] if lists else [obj]
    if not (isinstance(obj, list) and obj and isinstance(obj[0], dict)): raise ValueError("JSON must be a list of objects")
    keys = []
    for r in obj:
        for k in r:
            if k not in keys: keys.append(k)
    return {"data": [keys] + [[json.dumps(r.get(k)) if isinstance(r.get(k), (dict, list)) else r.get(k, "") for k in keys] for r in obj]}

def convert(filename, data):
    ext = os.path.splitext(filename.lower())[1]
    if ext in (".csv", ".tsv", ".txt"): return {"": rows_from_csv(data)}
    if ext == ".xlsx": return tables_from_xlsx(data)
    if ext == ".docx": return tables_from_docx(data)
    if ext == ".pdf": return tables_from_pdf(data)
    if ext == ".json": return tables_from_json(data)
    raise ValueError("Unsupported file type: " + (ext or "none"))

def num(v):
    try: return float(str(v).replace(",", "").replace("$", "").strip())
    except ValueError: return None

def load_table(base, grid):
    if len(grid) < 1: raise ValueError("empty table")
    if len(META) >= MAX_TABLES: raise ValueError("too many tables loaded")
    wide = len(grid[0]) > MAX_COLS
    grid = [r[:MAX_COLS] for r in grid]
    used = []; cols = []
    for h in grid[0]: cols.append(clean_name(h, cols))
    body = [r + [""] * (len(cols) - len(r)) for r in grid[1:]]
    types = []
    for i in range(len(cols)):
        vals = [r[i] for r in body if str(r[i]).strip() != ""]
        if vals and all(num(v) is not None for v in vals): types.append("REAL")
        else: types.append("TEXT")
    notes = []
    if len(body) > 200000: notes.append(f"Only the first 200,000 of {len(body):,} rows were loaded.")
    if wide: notes.append(f"Only the first {MAX_COLS} columns were loaded.")
    name = clean_name(base, META.keys())
    with LOCK:
        DB.execute(f'CREATE TABLE "{name}" (' + ",".join(f'"{c}" {t}' for c, t in zip(cols, types)) + ")")
        DB.executemany(f'INSERT INTO "{name}" VALUES ({",".join("?" * len(cols))})',
            [[(num(r[i]) if types[i] == "REAL" and str(r[i]).strip() != "" else (r[i] if str(r[i]).strip() != "" else None)) for i in range(len(cols))] for r in body[:200000]])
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

def run_sql(sql, params=()):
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
            rows = cur.fetchmany(MAX_ROWS + 1)
        except sqlite3.OperationalError as e:
            if "interrupted" in str(e): raise ValueError(f"query stopped after {QUERY_SECONDS:g}s limit")
            raise
    finally: con.close()
    rows = [tuple(("<blob %d bytes>" % len(v)) if isinstance(v, bytes) else (v[:5000] if isinstance(v, str) else v) for v in r) for r in rows[:MAX_ROWS]]
    return {"columns": cols, "rows": rows, "truncated": len(rows) > MAX_ROWS}

# ---------- plain-English questions (idea: Vanna's text-to-SQL, rule-based, no paid LLM) ----------
def _find(words, cols):
    best = None
    for c in cols:
        parts = c["name"].split("_"); hits = sum(1 for p in parts if p and any(w == p or w.rstrip("s") == p.rstrip("s") for w in words))
        if hits and (best is None or hits > best[0]): best = (hits, c)
    return best[1] if best else None

def ask(question, table):
    sql, why, notes = _ask(question, table); return sql, why, notes

def _ask(question, table):
    cols = META[table]["cols"]; q = question.lower().strip("?! .")
    nums = [c for c in cols if c["type"] == "REAL"]; txts = [c for c in cols if c["type"] == "TEXT"]
    words = re.findall(r"[a-z0-9]+", q); t = f'"{table}"'
    m_n = re.search(r"\b(top|bottom|first|best|worst)\s+(\d+)", q); limit = int(m_n.group(2)) if m_n else 10
    order = "ASC" if re.search(r"\b(bottom|lowest|least|worst|smallest)\b", q) else "DESC"
    agg = "SUM"
    for w, f in (("average", "AVG"), ("avg", "AVG"), ("mean", "AVG"), ("maximum", "MAX"), ("max", "MAX"), ("minimum", "MIN"), ("min", "MIN"), ("total", "SUM"), ("sum", "SUM")):
        if re.search(rf"\b{w}\b", q): agg = f; break
    by = re.split(r"\b(?:by|per|for each|each|across)\b", q, maxsplit=1)
    left, right = by[0].split(), (by[1].split() if len(by) > 1 else [])
    if re.search(r"\b(how many|count|number of)\b", q) and not right:
        return f"SELECT COUNT(*) AS rows FROM {t}", "Counting all rows.", []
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
    if re.search(r"\b(average|avg|mean|total|sum|max|min)", q) is None and measure: notes.append("You did not say total or average, so I used SUM.")
    if re.search(r"\b(over time|trend|monthly|per month|by month)\b", q):
        d = next((c for c in cols if "date" in c["name"]), None)
        if d and measure:
            return (f'SELECT substr("{d["name"]}",1,7) AS month, {agg}("{measure["name"]}") AS {agg.lower()}_{measure["name"]} FROM {t} GROUP BY month ORDER BY month',
                    f"{agg} of {measure['name']} per month.", notes)
    if measure and dim:
        lim = f" LIMIT {limit}" if m_n or len(cols) > 0 else ""
        return (f'SELECT "{dim["name"]}", {agg}("{measure["name"]}") AS {agg.lower()}_{measure["name"]} FROM {t} GROUP BY "{dim["name"]}" ORDER BY 2 {order}{lim}',
                f"{agg} of {measure['name']} grouped by {dim['name']}.", notes)
    if measure:
        return f'SELECT {agg}("{measure["name"]}") AS {agg.lower()}_{measure["name"]} FROM {t}', f"{agg} of {measure['name']} over all rows.", notes
    return f"SELECT * FROM {t} LIMIT 20", "I could not match your words to columns, so here are the first rows. Try: top 5 <category> by <number column>.", ["No columns matched your question."]

def join_hints():
    """Suggest joins: columns with the same name and type in two different tables."""
    out = []; names = list(META)
    for i, a in enumerate(names):
        for b in names[i + 1:]:
            for ca in META[a]["cols"]:
                for cb in META[b]["cols"]:
                    if ca["name"] == cb["name"] and ca["type"] == cb["type"]:
                        out.append({"a": a, "b": b, "column": ca["name"], "sql": f'SELECT * FROM "{a}" JOIN "{b}" ON "{a}"."{ca["name"]}" = "{b}"."{ca["name"]}" LIMIT 50'})
    return out

def profile(table):
    out = []
    for c in META[table]["cols"]:
        n = f'"{c["name"]}"'
        r = run_sql(f'SELECT COUNT({n}), COUNT(*)-COUNT({n}), COUNT(DISTINCT {n})' + (f', MIN({n}), MAX({n}), ROUND(AVG({n}),2)' if c["type"] == "REAL" else "") + f' FROM "{table}"')["rows"][0]
        d = {"name": c["name"], "type": c["type"], "filled": r[0], "missing": r[1], "distinct": r[2]}
        if c["type"] == "REAL": d.update(min=r[3], max=r[4], avg=r[5])
        else: d["top"] = run_sql(f'SELECT {n}, COUNT(*) FROM "{table}" WHERE {n} IS NOT NULL GROUP BY {n} ORDER BY 2 DESC LIMIT 3')["rows"]
        out.append(d)
    return out

def to_markdown(table, limit=200):
    r = run_sql(f'SELECT * FROM "{table}" LIMIT {limit}')
    esc = lambda v: str(v if v is not None else "").replace("|", "\\|").replace("\n", " ")
    return "\n".join(["| " + " | ".join(r["columns"]) + " |", "|" + "---|" * len(r["columns"])] + ["| " + " | ".join(esc(v) for v in row) + " |" for row in r["rows"]])

def to_csv(table):
    r = run_sql(f'SELECT * FROM "{table}"'); buf = io.StringIO(); w = csv.writer(buf); w.writerow(r["columns"])
    for row in r["rows"]: w.writerow(["'" + v if isinstance(v, str) and v[:1] in ("=", "+", "-", "@", "\t", "\r") else v for v in row])  # block CSV formula injection
    return buf.getvalue()

# ---------- HTTP ----------
CSP = "default-src 'self'; style-src 'self' 'unsafe-inline'; script-src 'self' 'unsafe-inline'; img-src 'self' data:; frame-ancestors 'none'"
class H(BaseHTTPRequestHandler):
    server_version = "DataLens"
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
            self._send(302, b"", "text/plain", {"Location": "/", "Set-Cookie": f"dl_token={TOKEN}; HttpOnly; SameSite=Strict; Path=/"}); return None
        if not self._authed(): self._send(401, {"error": "token required"}); return None
        return u
    def do_HEAD(self): self.do_GET()
    def do_GET(self):
        u = self._guard()
        if not u: return
        p = u.path; qs = parse_qs(u.query)
        try:
            if p == "/": return self._send(200, open(os.path.join(HERE, "index.html"), "rb").read(), "text/html")
            if p == "/api/joins": return self._send(200, join_hints())
            if p == "/api/tables": return self._send(200, [{"name": k, **v} for k, v in META.items()])
            m = re.match(r"/api/(profile|md)/([\w]+)$", p)
            if m and m[2] in META: return self._send(200, profile(m[2]) if m[1] == "profile" else {"markdown": to_markdown(m[2])})
            m = re.match(r"/export/([\w]+)\.csv$", p)
            if m and m[1] in META: return self._send(200, to_csv(m[1]), "text/csv", {"Content-Disposition": f'attachment; filename="{m[1]}.csv"'})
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
                if req.get("table") not in META: raise ValueError("pick a table first")
                sql, why, notes = ask(req.get("question", ""), req["table"]); r = run_sql(sql); r.update(sql=sql, explanation=why, notes=notes)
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
    print(f"DataLens on http://{host}:{port}" + (f"/?token={TOKEN}" if TOKEN else ""))
    Srv((host, port), H).serve_forever()
if __name__ == "__main__": main()
