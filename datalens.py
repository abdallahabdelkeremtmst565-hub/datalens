#!/usr/bin/env python3
"""DataLens: drop in CSV / Excel / Word / PDF / JSON files, browse them as tables,
query them with read-only SQL, ask in plain English, and chart the answer.
Zero third-party dependencies (Python 3.10+). See README for upstream credits."""
import csv, datetime, decimal, heapq, io, json, math, os, re, sqlite3, subprocess, sys, threading, zipfile, zlib, hmac, secrets
import time
import xml.etree.ElementTree as ET
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import threading
from urllib.parse import urlparse, parse_qs, unquote, quote

__version__ = "0.19.28"
MAX_UPLOAD = int(os.environ.get("MAX_UPLOAD_MB", "20")) * 1024 * 1024
MAX_ROWS = 5000          # rows returned per query
TOKEN = os.environ.get("TOKEN") or ""
MIN_TOKEN_LEN = 16   # an operator-set token shorter than this is refused at startup (guessable tokens are worse than generated ones)
COMMON_WORDS = ("password", "qwerty", "letmein", "changeme", "welcome", "iloveyou", "admin", "secret", "dragon",
                "monkey", "football", "sunshine", "master", "shadow", "superman", "hunter", "trustno1")   # classic top-password list

def _adjacent_run(s):
    """Longest same-direction run of alphabetically/digitally adjacent characters."""
    best, cur, direction = 1, 1, 0
    for a, b in zip(s, s[1:]):
        diff = ord(b) - ord(a)
        if diff in (1, -1) and diff == direction: cur += 1
        elif diff in (1, -1): cur, direction = 2, diff
        else: cur, direction = 1, 0
        if cur > best: best = cur
    return best
def weak_token(t):
    """Why an operator token is too weak, or "" when it passes. Weak means: under MIN_TOKEN_LEN, fewer than 8
    distinct characters, a common password word, an ascending/descending run of 4+ characters (0123456789abcdef
    is 16 distinct characters and still instant to guess), or a block repeated to reach the length (Pally v0.19.26).
    A predictable pattern is guessable however long it is; the generated token re-rolls until it passes the same bar."""
    if len(t) < MIN_TOKEN_LEN: return "only %d characters" % len(t)
    if len(set(t)) < 8: return "only %d distinct characters" % len(set(t))
    low = t.lower()
    squashed = re.sub(r"[^a-z0-9]", "", low)   # separator games collapse before the word scan: p-a-s-s-w-o-r-d is still password (Pally v0.19.28)
    for w in COMMON_WORDS:
        if w in low or w in squashed: return "contains the common word " + repr(w)
    tr = str.maketrans({"4": "a", "0": "o", "3": "e", "1": "i", "5": "s", "7": "t", "$": "s", "@": "a", "8": "b", "6": "g", "2": "z"})
    leet, leet_squashed = low.translate(tr), squashed.translate(tr)
    for w in COMMON_WORDS:
        if w in leet or w in leet_squashed: return "contains the common word " + repr(w) + " with letter-for-digit substitutions"   # p4ssw0rd and p-4-s-s-w-0-r-d are still password (cyber v0.19.27 / Pally v0.19.28)
    if _adjacent_run(low) >= 4: return "an ascending or descending run of %d adjacent characters" % _adjacent_run(low)   # case-insensitive: zYxWvUtSrQpOnMlK is the same descending run (cyber v0.19.27)
    if max(_adjacent_run(low[::2]), _adjacent_run(low[1::2])) >= 4: return "an alternating sequence (every second character forms a run, like a1b2c3d4)"   # cyber v0.19.27
    if t in (t + t)[1:-1]: return "a shorter block repeated to reach the length"
    return ""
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
MAX_TOTAL_INPUT = 200 * 1024 * 1024   # bytes accepted across all files in one session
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
    text = text.replace("\r\n", "\n").replace("\r", "\n")   # lone-\r and mixed endings: csv.reader only handles \n
    if "\x00" in text: raise ValueError("could not read CSV: NUL bytes - this looks like a binary file, not CSV")   # 3.13's csv accepts NUL, 3.10 rejects it: one contract on every version
    try: dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error: dialect = csv.excel
    if dialect.delimiter == ",":
        try: peek = [r for r in csv.reader(io.StringIO(text[:4096]), dialect) if any(c.strip() for c in r)][:50]
        except csv.Error as e: raise ValueError("could not read CSV: " + str(e)[:100])   # NUL bytes and friends fail here, before the main loop
        if len(peek) > 1 and len(peek[0]) == 1 and all(len(r) == 2 and re.fullmatch(r"[+-]?[\d.]+", r[0].strip()) and re.fullmatch(r"[+-]?\d+", r[1].strip()) for r in peek[1:]):
            dialect = csv.excel(); dialect.delimiter = ";"   # the comma is a decimal mark (rate / 0,001 / 0,002), not a delimiter
    old = csv.field_size_limit(MAX_INPUT)   # a field can be as big as the file; the 5,000-char clip shortens it
    out = Grid(); seen = 0; cells = 0; wide = False; clipped = False; full = False
    try:
        for r in csv.reader(io.StringIO(text), dialect):
            if not any(c.strip() for c in r): continue
            seen += 1
            if len(r) > MAX_COLS: wide = True; r = r[:MAX_COLS]
            # count ACTUAL parsed cells row by row: ragged rows (narrow header, wide body or the
            # reverse) are charged what they really hold, never a running-max-width estimate
            if not full and len(out) <= MAX_ROW_LOAD and cells + len(r) <= MAX_CELLS:
                if max(map(len, r), default=0) > MAX_CELL_CHARS:
                    clipped = True; r = [c[:MAX_CELL_CHARS] for c in r]
                out.append(r); cells += len(r)
            else: full = True   # the first row that does not fit ENDS loading: loaded rows are always a true prefix, so "first N of M" is exact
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
    try: z = zipfile.ZipFile(io.BytesIO(data)); infos = z.infolist()
    except zipfile.BadZipFile as e: raise ValueError("bad zip file: " + str(e)[:100])   # same clean contract as every other reader error
    if len(infos) > 5000: raise ValueError("archive has too many parts")
    if sum(i.file_size for i in infos) > 200 * 1024 * 1024 or any(i.file_size > PART_CAP for i in infos): raise ValueError("archive part is too large (limit 50 MB per part)")
    if any(i.file_size > 1024 * 1024 and i.file_size > 100 * max(i.compress_size, 1) for i in infos): raise ValueError("archive looks like a zip bomb (over 100:1 compression)")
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
    out = []; st = {"in_t": False, "cur": [], "clen": 0, "clipped": False}
    def start(n, a):
        if n == "t": st["in_t"] = True
        elif n == "si": st["cur"], st["clen"] = [], 0
    def end(n):
        if n == "t": st["in_t"] = False
        elif n == "si":
            out.append("".join(st["cur"])[:5000])
            if len(out) > MAX_SHARED: raise ValueError("too many shared strings")
    def chars(d):
        if st["in_t"]:
            if st["clen"] + len(d) > 5000: st["clipped"] = True
            if st["clen"] < 5000: st["cur"].append(d); st["clen"] += len(d)
    stream_xml(z, "xl/sharedStrings.xml", start, end, chars)
    res = Grid(out); res.clipped = st["clipped"]; return res

XL_DATE_FMTS = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47} | set(range(50, 59))   # built-in date/time number formats
def _date_style_ids(z):
    """Style indexes whose number format is a date or time, so serial numbers can become ISO dates."""
    if "xl/styles.xml" not in z.namelist(): return set()
    M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    root = safe_xml(_read_part(z, "xl/styles.xml", 5_000_000))
    custom = {}
    nf = root.find(M + "numFmts")
    if nf is not None:
        for x in nf.iter(M + "numFmt"):
            try: custom[int(x.get("numFmtId"))] = x.get("formatCode", "")
            except (TypeError, ValueError): pass
    cache = {}
    def is_date(i):
        if i in cache: return cache[i]
        r = False
        if i in XL_DATE_FMTS: r = True
        else:
            code = (custom.get(i) or "")[:255].lower()   # Excel caps format codes at 255 chars: regexes below stay trivial
            if code:
                code = re.sub(r'"[^"]*"|\\.', "", code)         # quoted literals and escaped chars
                code = re.sub(r"\[[^\[\]]*\]", "", code)      # [Red], [$-409], [h] sections (linear: stops at the next "[")
                r = bool(re.search(r"[yd]", code) or re.search(r"(^|[^a-z])m{1,5}([^a-z]|$)", code))
        cache[i] = r
        return r
    out = set(); cx = root.find(M + "cellXfs")
    if cx is not None:
        xfs = list(cx.iter(M + "xf"))
        used = set()   # only formats an xf actually references are ever evaluated
        for xf in xfs:
            try: used.add(int(xf.get("numFmtId", "0")))
            except (TypeError, ValueError): pass
        for idx, xf in enumerate(xfs):
            try:
                n = int(xf.get("numFmtId", "0"))
                if n in used and is_date(n): out.add(idx)
            except (TypeError, ValueError): pass
    return out

def _xl_serial(v):
    """An Excel day serial becomes an ISO date (with time when it has a fraction); anything else is unchanged."""
    try: x = float(v)
    except ValueError: return v
    if not (0 < x < 2958466): return v   # 2958465 = 9999-12-31
    d = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=x)
    return d.date().isoformat() if x == int(x) else d.strftime("%Y-%m-%d %H:%M")

def _sheet_grid(z, path, ss, date_styles=frozenset()):
    grid = Grid(); st = {"cells": None, "ref": None, "t": None, "s": None, "buf": None, "blen": 0, "tag": None, "seen": 0, "width": 0, "clipped": False}
    def start(n, a):
        if n == "row": st["cells"] = {}
        elif n == "c": st["ref"], st["t"], st["s"], st["buf"], st["blen"] = a.get("r"), a.get("t"), a.get("s"), None, 0
        elif n in ("v", "t") and st["cells"] is not None: st["tag"] = n; st["buf"] = (st["buf"] or []) if n == "t" else []; st["blen"] = st["blen"] if n == "t" else 0
    def chars(d):
        if st["tag"] and st["buf"] is not None:
            if st["blen"] + len(d) > 5000: st["clipped"] = True
            if st["blen"] < 5000: st["buf"].append(d); st["blen"] += len(d)
    def end(n):
        if n in ("v", "t"): st["tag"] = None if n == "v" else st["tag"]
        if n == "c" and st["cells"] is not None and st["buf"] is not None:
            i = _col_index(st["ref"])
            if i is not None:
                val = "".join(st["buf"])[:5000]
                if st["t"] == "s":
                    try: val = ss[int(val)]
                    except (ValueError, IndexError): val = ""
                elif st["t"] in (None, "n") and val and st["s"] is not None:
                    try:
                        if int(st["s"]) in date_styles: val = _xl_serial(val)
                    except ValueError: pass
                if val != "": st["cells"][i] = val
        elif n == "row" and st["cells"]:
            st["seen"] += 1; width = max(st["cells"]) + 1; st["width"] = max(st["width"], width)
            if len(grid) <= MAX_ROW_LOAD and (len(grid) + 1) * max(st["width"], 1) <= MAX_CELLS: grid.append([st["cells"].get(k, "") for k in range(width)])
            elif st["seen"] > MAX_ROW_LOAD + 50: raise _Stop()
            st["cells"] = None
    stream_xml(z, path, start, end, chars)
    if st["seen"] > len(grid): grid.note = f"Only the first {len(grid) - 1:,} data rows were loaded (limits: {MAX_ROW_LOAD:,} rows, {MAX_CELLS:,} cells)."
    if st["clipped"]: grid.clipped = True
    return grid

def tables_from_xlsx(data):
    z = safe_zip(data); out = {}
    ss = _shared_strings(z) if "xl/sharedStrings.xml" in z.namelist() else []
    ds = _date_style_ids(z)
    wb = safe_xml(_read_part(z, "xl/workbook.xml", 5_000_000))
    rel = {r.get("Id"): r.get("Target") for r in safe_xml(_read_part(z, "xl/_rels/workbook.xml.rels", 5_000_000))}
    rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    skipped = 0
    for n_sheet, sh in enumerate(wb.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet")):
        if n_sheet >= MAX_SHEETS: skipped += 1; continue
        target = (rel.get(sh.get(rid)) or "").lstrip("/")
        if not target: continue
        out[sh.get("name") or f"sheet{n_sheet + 1}"] = _sheet_grid(z, target if target.startswith("xl/") else "xl/" + target, ss, ds)
    if skipped and out: g = next(iter(out.values())); g.note = (g.note + f" {skipped} more sheet(s) were not read (limit {MAX_SHEETS}).").strip()
    if getattr(ss, "clipped", False) or any(getattr(g, "clipped", False) for g in out.values()):
        for g in out.values(): g.note = (g.note + f" Cells longer than {MAX_CELL_CHARS:,} characters were shortened.").strip()
    return out

def tables_from_docx(data):
    """Streamed (no document tree in memory), with the same row/cell caps as the other loaders."""
    z = safe_zip(data); out = {}
    st = {"depth": 0, "ntbl": 0, "tbl": None, "row": None, "cell": None, "width": 0, "seen": 0, "paras": [], "pseen": 0, "pbuf": None, "clipped": False}
    def start(n, a):
        if n == "tbl":
            st["depth"] += 1
            if st["depth"] == 1:
                st["ntbl"] += 1
                if st["ntbl"] <= MAX_SHEETS: st["tbl"], st["width"], st["seen"] = Grid(), 0, 0
        elif st["depth"] == 1 and st["tbl"] is not None:
            if n == "tr": st["row"] = []
            elif n == "tc": st["cell"], st["clen"] = [], 0
        elif not st["depth"] and n == "p": st["pbuf"], st["plen"] = [], 0
    def chars(d):
        if st["cell"] is not None:
            if st["clen"] + len(d) > MAX_CELL_CHARS: st["clipped"] = True
            if st["clen"] < MAX_CELL_CHARS: st["cell"].append(d); st["clen"] += len(d)
        elif st["pbuf"] is not None:
            if st["plen"] + len(d) > MAX_CELL_CHARS: st["clipped"] = True
            if st["plen"] < MAX_CELL_CHARS: st["pbuf"].append(d); st["plen"] += len(d)
    def end(n):
        if n == "tc" and st["depth"] == 1 and st["cell"] is not None:
            if st["row"] is not None: st["row"].append("".join(st["cell"])[:MAX_CELL_CHARS])   # a <tc> with no <tr> is dropped, not crashed on (fuzz find)
            st["cell"] = None
        elif n == "tr" and st["depth"] == 1 and st["row"] is not None:
            if st["row"]:
                st["seen"] += 1; st["width"] = max(st["width"], len(st["row"]))
                if len(st["tbl"]) <= MAX_ROW_LOAD and (len(st["tbl"]) + 1) * max(st["width"], 1) <= MAX_CELLS: st["tbl"].append(st["row"])
            st["row"] = None
        elif n == "tbl":
            if st["depth"] == 1 and st["tbl"] is not None:
                g = st["tbl"]
                if st["seen"] > len(g): g.note = f"Only the first {len(g) - 1:,} data rows were loaded (limits: {MAX_ROW_LOAD:,} rows, {MAX_CELLS:,} cells)."
                if st["clipped"]: g.note = (g.note + f" Cells longer than {MAX_CELL_CHARS:,} characters were shortened.").strip()
                if g: out[f"table_{st['ntbl']}"] = g
                st["tbl"] = None
            st["depth"] -= 1
        elif n == "p" and st["pbuf"] is not None:
            txt = "".join(st["pbuf"]).strip()
            if txt:
                st["pseen"] += 1
                if len(st["paras"]) <= MAX_ROW_LOAD: st["paras"].append(txt[:MAX_CELL_CHARS])
            st["pbuf"] = None
    stream_xml(z, "word/document.xml", start, end, chars)
    skipped = max(0, st["ntbl"] - MAX_SHEETS); extra = []
    if skipped: extra.append(f"{skipped} more table(s) were not read (limit {MAX_SHEETS}).")
    if st["pseen"] > len(st["paras"]): extra.append(f"Only the first {len(st['paras']):,} text lines were loaded (row limit {MAX_ROW_LOAD:,}).")
    if st["clipped"]: extra.append(f"Text longer than {MAX_CELL_CHARS:,} characters was shortened.")
    out["text"] = capped([["line", "text"]] + [[str(i), p] for i, p in enumerate(st["paras"], 1)], extra=" ".join(extra))
    return out

def tables_from_pdf(data):
    """Read text with poppler's pdftotext (must be installed). Output is capped while it is being read."""
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    import threading
    try: p = subprocess.Popen(["/bin/sh", "-c", "ulimit -v 1048576 2>/dev/null; ulimit -t 25 2>/dev/null; exec pdftotext -layout - -"], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)   # memory and CPU of the converter are bounded
    except OSError: raise ValueError("PDF import needs poppler's 'pdftotext' on your PATH (apt install poppler-utils / brew install poppler)")
    timed_out = []
    timer = threading.Timer(30, lambda: (timed_out.append(1), p.kill())); timer.start()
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
    if p.returncode == 127: raise ValueError("PDF import needs poppler's 'pdftotext' on your PATH (apt install poppler-utils / brew install poppler)")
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
    if timed_out: extra.append("pdftotext took longer than 30 s and was stopped, so the text is partial.")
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
    clipped = False
    def cell(v):
        nonlocal clipped
        if isinstance(v, (dict, list)): v = json.dumps(v)
        if v is None: return ""
        if not isinstance(v, str): return str(v)   # every loader yields text cells; JSON scalars are no exception (fuzz find: [{"":1}] put an int in the grid)
        if len(v) > MAX_CELL_CHARS: clipped = True; return v[:MAX_CELL_CHARS]
        return v
    rows = [[cell(r.get(k)) for k in keys] if isinstance(r, dict) else [""] * len(keys) for r in obj[:MAX_ROW_LOAD + 1]]
    extra = f"Only the first {MAX_COLS} distinct keys were kept." if more_keys else ""
    if clipped: extra = (extra + f" Cells longer than {MAX_CELL_CHARS:,} characters were shortened.").strip()
    g = capped([[str(k) for k in keys]] + rows, rows_seen=len(obj) + 1, extra=extra)
    return {"data": g}

def convert(filename, data):
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    ext = os.path.splitext(filename.lower())[1]
    if ext in (".csv", ".tsv", ".txt"): return {"": rows_from_csv(data)}
    if ext in (".xlsx", ".docx"):
        try: return tables_from_xlsx(data) if ext == ".xlsx" else tables_from_docx(data)
        except (NotImplementedError, RuntimeError, OSError, zlib.error, zipfile.BadZipFile) as e:   # zipfile/zlib reject a hostile container with these; BadZipFile escapes part OPEN (name/CRC mismatch), OSError escapes the decompressor mid-part ("Invalid data stream")
            raise ValueError("not a supported %s file: %s" % (ext, str(e)[:120])) from None
    if ext == ".pdf": return tables_from_pdf(data)
    if ext == ".json": return tables_from_json(data)
    raise ValueError("Unsupported file type: " + (ext or "none"))

# Number parsing is vendored from the shared numparse module (identical copy in DataLens, ReportKit, DiffSheet).
from numparse import num, num_eu, column_decimal_comma, clean as _clean, ambiguous_comma, decimal_comma_shape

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

def _cell(v, t, decimal_comma=False):
    if str(v).strip() == "": return None
    if t == "INTEGER": return int(_clean(v, decimal_comma))
    if t == "REAL": return (num_eu if decimal_comma else num)(v)
    return v

INT_RE = re.compile(r"^[+-]?\d+$", re.ASCII); LEAD0_RE = re.compile(r"^[+-]?0\d", re.ASCII)   # ASCII-only: JS \d never matches Unicode digits
def infer_clean(col, decimal="auto"):
    """One pass over a column: canonicalize every value and infer INTEGER (exact, 64-bit), REAL (up to 15
    significant digits) or TEXT. Anything a number type would change (leading zeros, more than 15 digits,
    beyond 64-bit, underflow to zero) stays TEXT so the exact digits survive. decimal: "auto" decides the
    comma reading per column, "comma"/"dot" forces it. Returns (cleaned, type, why, decimal_comma);
    the caller reuses cleaned for the insert instead of parsing twice."""
    if decimal not in ("auto", "comma", "dot"): raise ValueError(f"unknown decimal mode {decimal!r}")
    dc = False
    if decimal == "comma": dc = True
    elif decimal == "dot": dc = False
    elif any(type(v) is str and "," in v for v in col):   # cheap substring scan; commas decide decimal-comma
        vals = [str(v).strip() for v in col if str(v).strip() != ""]
        if not vals: return [""] * len(col), "TEXT", "", False
        dc = column_decimal_comma(vals)
    cleaned = [""] * len(col); all_int = True; lead0 = False; big = False; all_num = True; sig_over = False; seen = False
    underflow = False; notnum = False
    for i, v in enumerate(col):
        sv = v if type(v) is str else str(v)
        sv = sv.strip()
        if not sv: continue   # cleaned[i] stays ""
        seen = True
        c = _clean(sv, dc) if ("," in sv or "$" in sv) else sv   # inline the _clean fast path
        cleaned[i] = c
        if len(c) > 15 and len(re.sub(r"\D", "", c.lower().split("e")[0], flags=re.ASCII).lstrip("0")) > 15: sig_over = True   # numparse.sig_digits inlined for the hot loop
        if all_int and INT_RE.match(c):
            # an INT_RE match is always num()-parseable, so skip the float() check; num() still rejects len > 40
            if len(c) > 40: all_num = False
            if LEAD0_RE.match(c): lead0 = True
            elif len(c) >= 19 and (len(c.lstrip("+-").lstrip("0")) > 19 or abs(int(c)) > 9223372036854775807): big = True
            continue
        all_int = False
        if all_num:
            if len(c) > 40 or "_" in c: all_num = False; notnum = True   # the same guards num() applies
            else:
                try: x = float(c)
                except ValueError: all_num = False; notnum = True
                else:
                    if not math.isfinite(x): all_num = False; notnum = True
                    elif x == 0.0 and re.search(r"[1-9]", c.lower().split("e")[0]): all_num = False; underflow = True   # num()'s underflow guard: 1e-999 is not 0
    if not seen: return cleaned, "TEXT", "", dc   # an all-blank column stays TEXT, as before
    if all_int:
        if lead0: return cleaned, "TEXT", "leading zeros", dc
        if big: return cleaned, "TEXT", "numbers larger than 64 bits", dc
        return cleaned, "INTEGER", "", dc
    if all_num:
        if sig_over: return cleaned, "TEXT", "more digits than a decimal number can hold exactly", dc
        return cleaned, "REAL", "decimal comma" if dc else "", dc
    if underflow and not notnum: return cleaned, "TEXT", "values smaller than a float can hold (they would read as zero)", dc
    return cleaned, "TEXT", "", dc

def infer_type(vals):
    return infer_clean(vals)[1:3]

def load_table(base, grid, decimal="auto"):
    if len(grid) < 1: raise ValueError("empty table")
    if len(META) >= MAX_TABLES: raise ValueError("too many tables loaded")
    wide = len(grid[0]) > MAX_COLS
    note0 = getattr(grid, 'note', '')
    grid = Grid(r[:MAX_COLS] for r in grid); grid.note = note0
    if not looks_like_header(grid[0]): grid = with_generated_header(grid, note0)
    used = []; cols = []
    for h in grid[0]: cols.append(clean_name(h, cols))
    extra_cells = sum(1 for r in grid[1:] if len(r) > len(cols))
    body = [r if len(r) == len(cols) else (r + [""] * (len(cols) - len(r)))[:len(cols)] for r in grid[1:]]   # most rows are already full width
    columns = list(zip(*body)) if body else [[] for _ in cols]   # one C-speed transpose instead of a genexpr per column
    types = []; kept = []; cleaned_cols = []; amb = []
    for i in range(len(cols)):
        cl, t, why, dc = infer_clean(columns[i], decimal); types.append(t); cleaned_cols.append(cl)
        if why: kept.append((cols[i], why))
        if t in ("INTEGER", "REAL"):
            amb_t = sum(1 for v in columns[i] if type(v) is str and "," in v and ambiguous_comma(v))
            amb_d = sum(1 for v in columns[i] if type(v) is str and "," in v and decimal_comma_shape(v))
            if dc:
                if amb_t: amb.append(f'Column {cols[i]}: {amb_t:,} value(s) like "1,234" were read with the comma as a decimal mark (1,234 = 1.234). If they are thousands, reload with the dot locale.')
            else:
                if amb_t: amb.append(f'Column {cols[i]}: values like "1,234" are ambiguous; they were read as thousands (1,234 = 1234). If the comma is a decimal mark, reload with the comma locale.')
                if amb_d: amb.append(f'Column {cols[i]}: values like "1,25" are not valid thousands groups, so the comma was read as a decimal mark (1,25 = 1.25). Check they are right.')
    notes = [getattr(grid, "note", "").strip()] if getattr(grid, "note", "") else []
    for cname, why in kept[:10]:
        if why == "decimal comma": notes.append(f"Column {cname} uses a decimal comma: values like 1.234,56 were read as 1234.56. Check they are right." + (" (comma locale chosen at upload)" if decimal == "comma" else ""))
        else: notes.append(f'Column {cname} is kept as text to preserve its exact digits ({why}). Sums and averages need a number column.')
    notes += amb[:max(0, 10 - len(kept))]   # ambiguity warnings share the 10-note budget
    if wide: notes.append(f"Only the first {MAX_COLS} columns were loaded.")
    if extra_cells: notes.append(f"{extra_cells} row(s) had more cells than the header; the extra cells were dropped.")
    with LOCK:
        if len(META) >= MAX_TABLES: raise ValueError("too many tables loaded")   # authoritative check, inside the lock
        name = clean_name(base, list(META.keys()))   # dedup against the live table set, inside the lock
        for _try in range(1000):
            try:
                DB.execute(f'CREATE TABLE "{name}" (' + ",".join(f'"{c}" {t}' for c, t in zip(cols, types)) + ")")
                break
            except sqlite3.OperationalError as e:
                if "already exists" not in str(e): raise
                name = clean_name(name, list(META.keys()))   # leftover table outside META: take the next suffix
        else: raise ValueError("could not allocate a table name")
        final_cols = []
        for i in range(len(cols)):
            t = types[i]
            if t == "TEXT": final_cols.append([None if str(v).strip() == "" else v for v in columns[i]])
            else:
                conv = int if t == "INTEGER" else float
                final_cols.append([None if c == "" else conv(c) for c in cleaned_cols[i]])
        DB.executemany(f'INSERT INTO "{name}" VALUES ({",".join("?" * len(cols))})', list(zip(*final_cols)))
        DB.commit()
        META[name] = {"source": base, "cols": [{"name": c, "type": t} for c, t in zip(cols, types)], "notes": notes}
    return name

def ingest(filename, data, decimal="auto"):
    filename = os.path.basename(filename)[:120] or "upload"
    stem = os.path.splitext(filename)[0]; made = []
    for sheet, grid in convert(filename, data).items():
        sheet = str(sheet).strip()   # a whitespace-only sheet name must not leave a dangling "_" on the table name
        made.append(load_table(f"{stem}_{sheet}" if sheet else stem, grid, decimal))
    return made

# ---------- read-only SQL (idea: Datasette's read-only SQL console) ----------
BAD_FUNCS = {"load_extension", "randomblob", "zeroblob", "readfile", "writefile", "fts3_tokenizer"}
def _auth(action, a, b, db, src):
    if action == sqlite3.SQLITE_FUNCTION: return sqlite3.SQLITE_DENY if (b or "").lower() in BAD_FUNCS else sqlite3.SQLITE_OK
    return sqlite3.SQLITE_OK if action in (sqlite3.SQLITE_SELECT, sqlite3.SQLITE_READ, 33) else sqlite3.SQLITE_DENY  # 33 = SQLITE_RECURSIVE

class _DSum:
    """Exact decimal SUM: values add up from their shortest-round-trip text, so 0.1 + 0.2 = 0.3 (money-safe).
    The working precision spans the exponents seen (plus slack), so totals of any size stay exact and
    print in full digits, never rounded at 28 places, never in E-notation."""
    def __init__(self): self.t, self.n, self.hi, self.lo = decimal.Decimal(0), 0, 0, 0
    def step(self, v):
        if v is None: return
        try:
            if isinstance(v, int): add, hi, lo = decimal.Decimal(v), len(str(abs(v))) - 1, 0
            else:
                add = decimal.Decimal(str(v))
                if not add.is_finite(): self.t, self.n = self.t + add, self.n + 1; return   # inf/nan propagate to the overflow warning
                hi, lo = add.adjusted(), add.as_tuple().exponent
        except decimal.InvalidOperation: return
        self.hi = max(self.hi, hi); self.lo = min(self.lo, lo)
        with decimal.localcontext() as ctx:
            ctx.prec = max(50, self.hi - self.lo + 12)   # a total grows at most 6 digits past the largest input (row cap)
            self.t += add
        self.n += 1
    def finalize(self):
        if not self.n: return None
        if not self.t.is_finite(): return float(self.t)
        if self.t == int(self.t):
            i = int(self.t)
            return i if abs(i) <= 9223372036854775807 else format(self.t, "f")   # integral totals are exact ints, never 29999999997.0; sqlite binds ints only to 64 bits, so bigger ones go out as exact text
        s = format(self.t, "f")   # fixed-point, never E-notation
        f = float(s)
        return f if decimal.Decimal(str(f)) == self.t else s   # float when it shows the same digits, else the exact text

class _DAvg:
    """Exact decimal AVG: values average from their shortest-round-trip text, so avg(0.1, 0.2) = 0.15 and huge
    integers do not round. Same input-sized precision as DSUM: no 28-digit rounding, no E-notation."""
    def __init__(self): self.t, self.n, self.hi, self.lo = decimal.Decimal(0), 0, 0, 0
    def step(self, v):
        if v is None: return
        try:
            if isinstance(v, int): add, hi, lo = decimal.Decimal(v), len(str(abs(v))) - 1, 0
            else:
                add = decimal.Decimal(str(v))
                if not add.is_finite(): self.t, self.n = self.t + add, self.n + 1; return   # inf/nan propagate to the overflow warning
                hi, lo = add.adjusted(), add.as_tuple().exponent
        except decimal.InvalidOperation: return
        self.hi = max(self.hi, hi); self.lo = min(self.lo, lo)
        with decimal.localcontext() as ctx:
            ctx.prec = max(50, self.hi - self.lo + 12)
            self.t += add
        self.n += 1
    def finalize(self):
        if not self.n: return None
        if not self.t.is_finite(): return float(self.t)
        with decimal.localcontext() as ctx:
            ctx.prec = max(50, self.hi - self.lo + 12)
            avg = self.t / self.n   # a non-terminating quotient rounds here, far beyond any float
        if avg == int(avg):
            i = int(avg)
            return i if abs(i) <= 9223372036854775807 else format(avg, "f")   # sqlite binds ints only to 64 bits
        s = format(avg, "f")   # fixed-point, never E-notation
        f = float(s)
        return f if decimal.Decimal(str(f)) == avg else s   # float when it shows the same digits, else the exact text

def _sum_overflow_returns_null():
    """Some SQLite builds (e.g. the 3.45-3.49 family on the CI runners) return NULL when SUM
    overflows a double; 3.37 and 3.50+ return +/-Inf. Probe several overflow shapes once so the
    behavior is deterministic; any NULL - or a probe that cannot run at all - means we swap in
    _SafeSum rather than trust a build we could not characterize."""
    shapes = (
        "select sum(x) from (select 1e308 x union all select 1e308)",
        "select sum(x) from (select -1e308 x union all select -1e308)",
        "select sum(x) from (select 1.7976931348623157e308 x union all select 1.7976931348623157e308)",
    )
    try:
        c = sqlite3.connect(":memory:")
        try: return any(c.execute(q).fetchone()[0] is None for q in shapes)
        finally: c.close()
    except sqlite3.Error: return True   # uncharacterizable build: the deterministic path is safer

_SUM_OVERFLOW_NULL = _sum_overflow_returns_null()

_SQLITE_WS = " \t\n\x0b\x0c\r"   # the whitespace SQLite's text-to-number cast skips (ASCII isspace)
_TEXT_INT_RE = re.compile(r"[+-]?\d+", re.ASCII)   # re.ASCII: SQLite never reads Unicode digits as numbers
_TEXT_NUM_PREFIX_RE = re.compile(r"[ \t\n\x0b\x0c\r]*[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", re.ASCII)

class _SafeSum:
    """Deterministic stand-in for SUM on builds where a float overflow would come back NULL
    (silent wrong answer). Mirrors SQLite's own rules: NULLs are skipped, an empty or all-NULL
    set is NULL, whole numbers sum exactly and raise 'integer overflow' the moment the running
    total crosses 64 bits, float totals saturate to +/-inf instead of NULL, and text goes through
    SQLite's cast (longest ASCII numeric prefix; no prefix -> 0.0; integer-shaped text stays an
    integer). Validated against native SQLite over 50k adversarial fuzz cases: exact match except
    a 1-ulp class in real-mode sums whose integer total passes ~2^61 before the switch (C-library
    rounding noise at 1e-19 relative; a float SUM is order-dependent there by nature)."""
    def __init__(self): self.total = 0; self.count = 0; self.real = False
    def step(self, v):
        if v is None: return
        self.count += 1
        if isinstance(v, (int, float)):
            if isinstance(v, int) and not self.real:
                self.total += v
                if not -(2 ** 63) <= self.total <= 2 ** 63 - 1: raise sqlite3.OperationalError("integer overflow")   # SQLite raises the moment the running total crosses 64 bits
                return
            self._add_real(float(v)); return
        # SQLite's text-to-number cast: a well-formed integer literal (optional sign, ASCII digits,
        # surrounding ASCII whitespace) that fits 64 bits stays an integer; anything else contributes
        # its longest ASCII numeric prefix as a float (12abc -> 12.0), or 0.0 when it has none (nan,
        # inf, abc). Verified against SQLite 3.37.2 and 3.50.4.
        t = str(v).strip(_SQLITE_WS)
        if _TEXT_INT_RE.fullmatch(t):
            i = int(t)
            if -(2 ** 63) <= i <= 2 ** 63 - 1 and not self.real:
                self.total += i
                if not -(2 ** 63) <= self.total <= 2 ** 63 - 1: raise sqlite3.OperationalError("integer overflow")
                return
        m = _TEXT_NUM_PREFIX_RE.match(str(v))
        self._add_real(float(m.group(0)) if m else 0.0)
    def _add_real(self, f):
        if self.real: self.total = float(self.total) + f
        else: self.real = True; self.total = float(self.total) + f   # (double)iSum, then one double add: SQLite's switch
    def finalize(self):
        if self.count == 0: return None
        if self.real: return float(self.total)
        if not -(2 ** 63) <= self.total <= 2 ** 63 - 1: raise sqlite3.OperationalError("integer overflow")
        return self.total

def run_sql(sql, params=(), limit=None, cell_clip=5000):
    """Each query gets its own read-only connection with a time limit, so one slow query never blocks others.
    Every way the output is cut or changed lands in warnings: row cap, cell clip, big ints as text, float overflow."""
    sql = sql.strip().rstrip(";")
    if len(sql) > 20000: raise ValueError("query too long")
    if ";" in sql or not re.match(r"(?is)^\s*(select|with)\b", sql): raise ValueError("Only a single SELECT query is allowed")
    con = sqlite3.connect(URI, uri=True, timeout=5)
    try:
        con.execute("PRAGMA query_only=1"); con.set_authorizer(_auth); con.create_aggregate("DSUM", 1, _DSum); con.create_aggregate("DAVG", 1, _DAvg)
        sum_int_overflow = []
        if _SUM_OVERFLOW_NULL:   # make float overflow surface as inf, not a silent NULL
            class _S(_SafeSum):
                def finalize(self):
                    try: return super().finalize()
                    except sqlite3.OperationalError: sum_int_overflow.append(1); raise   # sqlite3 replaces a callback's error text
            con.create_aggregate("SUM", 1, _S)
        if hasattr(con, "setlimit"): con.setlimit(sqlite3.SQLITE_LIMIT_LENGTH, 10_000_000)   # a query cannot build a string/blob over 10 MB
        deadline = time.monotonic() + QUERY_SECONDS
        con.set_progress_handler(lambda: 1 if time.monotonic() > deadline else 0, 10000)
        try:
            cur = con.execute(sql, params); cols = [d[0] for d in cur.description]
            cap = limit or MAX_ROWS; rows = cur.fetchmany(cap + 1)
        except sqlite3.OperationalError as e:
            if "interrupted" in str(e): raise ValueError(f"query stopped after {QUERY_SECONDS:g}s limit")
            if "integer overflow" in str(e) or sum_int_overflow: raise ValueError("the whole-number total is too large for SQLite's SUM (it holds 64 bits). Use DSUM(column) for an exact total of any size, or SUM(CAST(column AS REAL)) for an approximate one.")
            raise
    finally: con.close()
    truncated = len(rows) > cap
    clip = bigint = nonfin = False; out = []
    for r in rows[:cap]:
        o = []
        for v in r:
            if isinstance(v, bytes): o.append("<blob %d bytes>" % len(v))
            elif isinstance(v, str):
                if cell_clip and len(v) > cell_clip: clip = True; v = v[:cell_clip]
                o.append(v)
            elif isinstance(v, int) and abs(v) > 2 ** 53: bigint = True; o.append(str(v))   # big ints go out as text: JSON/JS would round them
            elif isinstance(v, float) and not math.isfinite(v):
                nonfin = True; o.append("inf" if v > 0 else ("-inf" if v < 0 else "nan"))   # bare Infinity is not valid JSON and would break the page
            else: o.append(v)
        out.append(tuple(o))
    warnings = []
    if clip: warnings.append(f"Some text cells were shortened to {cell_clip:,} characters.")
    if bigint: warnings.append("Whole numbers above 2^53 are shown as text so no digit is lost in the page.")
    if nonfin: warnings.append("A result overflowed what a float can hold (shown as inf). Use DSUM(column) for an exact total.")
    return {"columns": cols, "rows": out, "truncated": truncated, "cells_clipped": clip, "warnings": warnings}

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
    wants_time = re.search(r"\b(over time|trend|monthly|per month|by month)\b", q)
    date_col = next((c for c in cols if "date" in c["name"]), None)
    if wants_time and not date_col: notes.append("No date column to group by month, so this is the overall figure.")
    afn = agg
    if measure and measure["type"] in ("REAL", "INTEGER"):
        if agg == "SUM": afn = "DSUM"   # exact decimal sums: money-safe and never hit SQLite's 64-bit SUM overflow
        elif agg == "AVG": afn = "DAVG"   # exact decimal averages: no float rounding on big integers
    if agg == "COUNT":
        if wants_time and date_col:
            return f'SELECT substr("{date_col["name"]}",1,7) AS month, COUNT(*) AS row_count FROM {t} GROUP BY month ORDER BY month', "Number of rows per month.", notes
        if dim: return f'SELECT "{dim["name"]}", COUNT(*) AS row_count FROM {t} GROUP BY "{dim["name"]}" ORDER BY 2 {order}' + (f" LIMIT {limit}" if m_n else ""), f"Number of rows for each {dim['name']}.", notes
        return f"SELECT COUNT(*) AS row_count FROM {t}", "Counting all rows.", notes
    if wants_time and date_col and measure:
        return (f'SELECT substr("{date_col["name"]}",1,7) AS month, {afn}("{measure["name"]}") AS {agg.lower()}_{measure["name"]} FROM {t} GROUP BY month ORDER BY month',
                f"{agg} of {measure['name']} per month.", notes)
    if measure and dim:
        lim = f" LIMIT {limit}" if m_n else ""   # no silent cut: a plain "by region" returns every group (run_sql caps with a stated truncation)
        return (f'SELECT "{dim["name"]}", {afn}("{measure["name"]}") AS {agg.lower()}_{measure["name"]} FROM {t} GROUP BY "{dim["name"]}" ORDER BY 2 {order}{lim}',
                f"{agg} of {measure['name']} grouped by {dim['name']}.", notes)
    if measure:
        return f'SELECT {afn}("{measure["name"]}") AS {agg.lower()}_{measure["name"]} FROM {t}', f"{agg} of {measure['name']} over all rows.", notes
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
    cols = META[table]["cols"]
    parts = []; widths = []
    for c in cols:
        n = f'"{c["name"]}"'
        parts.append(f'COUNT({n}), COUNT(*)-COUNT({n}), COUNT(DISTINCT {n})' + (f', MIN({n}), MAX({n}), DAVG({n})' if c["type"] != "TEXT" else ""))
        widths.append(6 if c["type"] != "TEXT" else 3)
    row = run_sql(f'SELECT {", ".join(parts)} FROM "{table}"')["rows"][0]   # one scan for every column's counts
    out = []; pos = 0
    for c, w in zip(cols, widths):
        r = row[pos:pos + w]; pos += w
        d = {"name": c["name"], "type": c["type"], "filled": r[0], "missing": r[1], "distinct": r[2]}
        if c["type"] != "TEXT": d.update(min=r[3], max=r[4], avg=r[5])
        else:
            n = f'"{c["name"]}"'
            d["top"] = run_sql(f'SELECT {n}, COUNT(*) FROM "{table}" WHERE {n} IS NOT NULL GROUP BY {n} ORDER BY 2 DESC LIMIT 3')["rows"]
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
    r = run_sql(f'SELECT * FROM "{table}"', limit=1_000_000, cell_clip=None); buf = io.StringIO(); w = csv.writer(buf); w.writerow(r["columns"])   # no cell clip in the export: full values
    for row in r["rows"]: w.writerow(["'" + v if isinstance(v, str) and v[:1] in ("=", "+", "-", "@", "\t", "\r") else v for v in row])  # block CSV formula injection
    return buf.getvalue()

# ---------- HTTP ----------
CSP = "default-src 'self'; style-src 'self'; script-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'self'; frame-ancestors 'none'"
LOGIN_HTML = ("<!doctype html><html><head><meta charset=utf-8><title>DataLens login</title></head><body>"
              "<h1>DataLens</h1><p>This instance is protected by a token. Paste it to continue; it is stored as an "
              "HttpOnly cookie and never appears in the page URL.</p>"
              "<form method=post action=/login><input type=password name=token autocomplete=current-password autofocus>"
              "<button type=submit>Log in</button></form></body></html>")   # no styling: CSP allows no inline style or script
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
    def _presented_credential(self, u):
        """Only a credential that was actually PRESENTED counts toward the failure bucket (cyber v0.19.25): a bare
        request with no token must not, or one unauthenticated crawler behind the shared proxy IP locks every visitor out.
        A ?token= param counts only when the opt-in URL login is on AND the request is for the root, the one path
        where the URL login is honored (Pally v0.19.26): anywhere else the param is ignored entirely, so a crawler
        cannot burn the bucket by appending junk parameters to API URLs."""
        if self.headers.get("Authorization", "").removeprefix("Bearer "): return True
        if re.search(r"dl_session=([A-Za-z0-9_-]+)", self.headers.get("Cookie", "")): return True
        return bool(TOKEN and os.environ.get("ALLOW_URL_TOKEN") == "1" and u.path == "/" and parse_qs(u.query).get("token", [""])[0])
    def _authed(self):
        if not TOKEN: return True
        got = self.headers.get("Authorization", "").removeprefix("Bearer ")
        if got: return hmac.compare_digest(got.encode(), TOKEN.encode())
        sid = (re.search(r"dl_session=([A-Za-z0-9_-]+)", self.headers.get("Cookie", "")) or [None, ""])[1]
        return bool(sid) and session_valid(sid)   # the cookie holds a revocable, expiring session id, not the token
    def _cookie_flags(self):
        """HttpOnly + SameSite=Strict always; Secure only when the request really arrived over TLS: either forced with
        COOKIE_SECURE=1, or the explicitly trusted proxy (BEHIND_PROXY=1) says X-Forwarded-Proto: https. An untrusted
        X-Forwarded-Proto header is never believed, so the cookie is never marked Secure on a plain-HTTP deployment
        where the browser would then refuse to store it."""
        f = "; HttpOnly; SameSite=Strict; Path=/"
        if os.environ.get("COOKIE_SECURE") or (os.environ.get("BEHIND_PROXY") == "1" and self.headers.get("X-Forwarded-Proto", "").lower() == "https"): f += "; Secure"
        return f
    def _login(self):
        """Cookie-only login: the form posts the token here, the cookie carries it from then on, and the token never
        appears in a URL at all (unlike the one-time ?token= link, which can land in proxy logs)."""
        if self.headers.get("Origin") and urlparse(self.headers["Origin"]).netloc.lower() != self.headers.get("Host", "").lower(): return self._send(403, {"error": "cross-origin"})
        try: n = int(self.headers.get("Content-Length", "0") or 0)
        except ValueError: n = -1
        if n < 0 or n > 4096: return self._send(400, {"error": "bad length"})
        if locked_out(self.client_address[0]): return self._send(429, {"error": "too many failed token attempts; slow down"})   # locked: the token is not even checked
        got = parse_qs(self.rfile.read(n).decode("utf-8", "replace")).get("token", [""])[0]
        if hmac.compare_digest(got.encode(), TOKEN.encode()):
            self._send(303, b"", "text/plain", {"Location": "/", "Set-Cookie": "dl_session=" + session_new() + self._cookie_flags()})
        elif got and auth_fail(self.client_address[0]): self._send(429, {"error": "too many failed token attempts; slow down"})   # an empty post presents nothing: no bucket (v0.19.25)
        else: self._send(401, LOGIN_HTML, "text/html")
    def _logout(self):
        """Revoke the session server-side and expire the cookie; a copied cookie is dead from then on."""
        m = re.search(r"dl_session=([A-Za-z0-9_-]+)", self.headers.get("Cookie", ""))
        if m: session_drop(m[1])
        self._send(303, b"", "text/plain", {"Location": "/", "Set-Cookie": "dl_session=" + self._cookie_flags() + "; Max-Age=0"})
    def _host_allowed(self):
        host = self.headers.get("Host", "").rsplit(":", 1)[0].strip("[]").lower()
        return host in ALLOWED_HOSTS
    def _guard(self):
        u = urlparse(self.path)
        if not self._host_allowed(): self._send(403, {"error": "bad host"}); return None   # DNS-rebinding guard
        org = self.headers.get("Origin")
        if self.command == "POST" and org and urlparse(org).netloc.lower() != self.headers.get("Host", "").lower(): self._send(403, {"error": "cross-origin"}); return None

        if locked_out(self.client_address[0]): self._send(429, {"error": "too many failed token attempts; slow down"}); return None   # locked: the token is not even checked (cyber)
        if TOKEN and os.environ.get("ALLOW_URL_TOKEN") == "1" and u.path == "/" and parse_qs(u.query).get("token", [""])[0] and hmac.compare_digest(parse_qs(u.query)["token"][0].encode(), TOKEN.encode()):
            self._send(302, b"", "text/plain", {"Location": "/", "Set-Cookie": "dl_session=" + session_new() + self._cookie_flags()}); return None   # one-time link (opt-in): move the token into a session cookie, then strip it from the address bar
        if not self._authed():
            if self._presented_credential(u) and auth_fail(self.client_address[0]): self._send(429, {"error": "too many failed token attempts; slow down"})
            elif self.command in ("GET", "HEAD") and not u.path.startswith(("/api/", "/export/")): self._send(401, LOGIN_HTML, "text/html")   # browsers get the cookie-only login form, not a JSON error
            else: self._send(401, {"error": "token required"})
            return None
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
        if not self._host_allowed(): return self._send(403, {"error": "bad host"})   # the DNS-rebinding guard runs before EVERY route, /login included (cyber)
        if TOKEN and urlparse(self.path).path == "/login": return self._login()   # the login form must reach here unauthenticated
        u = self._guard()
        if not u: return
        if u.path == "/logout": return self._logout()
        try:
            n = int(self.headers.get("Content-Length", "0"))
            if n < 0: raise ValueError("bad length")
            if n > MAX_UPLOAD:
                self.close_connection = True   # the unread body must not poison the next request on this connection
                return self._send(413, {"error": "file too large"}, extra={"Connection": "close"})
            if u.path == "/api/upload" and not self.server._uploads.acquire(blocking=False):
                self.close_connection = True
                return self._send(503, {"error": "too many uploads in progress; retry in a few seconds"}, extra={"Retry-After": "2", "Connection": "close"})
            try:
                body = self.rfile.read(n)
                if len(body) != n: return self._send(400, {"error": "incomplete body"})   # cap is enforced on the bytes read, not only the declared length
                if u.path == "/api/upload":
                    dec = self.headers.get("X-Decimal", "auto").lower()
                    if dec not in ("auto", "dot", "comma"): raise ValueError("X-Decimal must be auto, dot or comma")
                    names = ingest(unquote(self.headers.get("X-Filename", "upload.csv")), body, dec)
                    return self._send(200, {"tables": names, "warnings": [f"{n}: {w}" for n in names for w in META[n]["notes"]]})
            finally:
                if u.path == "/api/upload": self.server._uploads.release()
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
class Srv(ThreadingHTTPServer):
    """Thread-per-connection, but capped: at most 64 requests being worked on; the rest wait in the accept queue."""
    daemon_threads = True; request_queue_size = 256   # pending connections wait here instead of being refused
    def __init__(self, addr, *a, **k):
        if ":" in str(addr[0]):   # an IPv6 bind needs AF_INET6; the default AF_INET crashes on "::1"
            import socket
            self.address_family = socket.AF_INET6
        super().__init__(addr, *a, **k)
        self._busy = threading.BoundedSemaphore(64); self._uploads = threading.BoundedSemaphore(3)   # at most 3 uploads parsed at once: 3 x MAX_UPLOAD of RAM
    def process_request(self, req, addr):
        self._busy.acquire()
        try: super().process_request(req, addr)
        except Exception: self._busy.release(); raise
    def process_request_thread(self, req, addr):
        try: super().process_request_thread(req, addr)
        finally: self._busy.release()

LOOPBACK_HOSTS = ("127.0.0.1", "localhost", "::1")
AUTH_FAILS = {}
SESSIONS = {}   # session id -> monotonic expiry; the cookie carries only the id, never the token
CLOCK = time.monotonic   # the one time base for lockout windows and session expiry; tests inject a fake clock here instead of mutating bucket internals (Pally v0.19.26)
SESSION_TTL = 12 * 3600   # a login lives 12 hours server-side, then the cookie is dead even if copied
SESSION_MAX = 1024

def session_new():
    with LOCK:
        now = CLOCK()
        for s, exp in list(SESSIONS.items()):
            if exp <= now: del SESSIONS[s]
        if len(SESSIONS) >= SESSION_MAX: del SESSIONS[min(SESSIONS, key=SESSIONS.get)]   # evict the soonest-expiring
        sid = secrets.token_urlsafe(24); SESSIONS[sid] = now + SESSION_TTL
        return sid

def session_valid(sid):
    with LOCK:
        exp = SESSIONS.get(sid)
        if exp is None: return False
        if exp <= CLOCK(): del SESSIONS[sid]; return False
        return True

def session_drop(sid):
    with LOCK: SESSIONS.pop(sid, None)

def locked_out(ip, limit=10, window=600):
    """True while a bucket is over the failure limit: the token is not even CHECKED until the window expires,
    so a correct token during a lockout still gets 429 (cyber)."""
    now = CLOCK()
    with LOCK:
        n, start = AUTH_FAILS.get(ip, (0, now))
        return now - start <= window and n >= limit

def auth_fail(ip, limit=10, window=600):
    """Basic rate limiting on token failures: over `limit` failures per `window` seconds from one IP is throttled (429)."""
    now = CLOCK()
    with LOCK:
        if len(AUTH_FAILS) > 10000:   # bound the map WITHOUT resetting live lockouts (cyber v0.19.27): expire dead buckets
            for k0, (n0, s0) in list(AUTH_FAILS.items()):   # first, then evict non-locked buckets oldest-first - an active
                if now - s0 > window: del AUTH_FAILS[k0]   # locked bucket is only ever evicted by 10000+ OTHER locked buckets
            if len(AUTH_FAILS) > 10000:
                n_evict = len(AUTH_FAILS) - 10000
                for k0 in heapq.nsmallest(n_evict, AUTH_FAILS, key=lambda k0: (AUTH_FAILS[k0][0] >= limit, AUTH_FAILS[k0][1])): del AUTH_FAILS[k0]   # partial selection, not a full sort under the lock: same victims (non-locked first, then oldest), O(n log n_evict) (Pally v0.19.28)
        n, start = AUTH_FAILS.get(ip, (0, now))
        if now - start > window: n, start = 0, now
        AUTH_FAILS[ip] = (n + 1, start)
        return n + 1 > limit
def check_bind(host):
    """Non-loopback binds need a token AND an explicit proxy/TLS acknowledgment (BEHIND_PROXY=1); refuse otherwise.
    Sets check_bind.loopback so main() can phrase its banner; returns True when the bind is non-local."""
    global TOKEN
    why = weak_token(TOKEN) if TOKEN else ""
    if why:
        raise SystemExit("refusing a weak TOKEN (%s): set at least %d random characters with real variety - a repeated pattern is not a token - or unset TOKEN and one will be generated for a public bind." % (why, MIN_TOKEN_LEN))
    host_l = host.lower()
    check_bind.loopback = host_l in LOOPBACK_HOSTS
    if check_bind.loopback: return False
    if os.environ.get("BEHIND_PROXY") != "1":
        raise SystemExit("refusing to bind a non-local address (%s): this server speaks plain HTTP with one shared token and no per-user isolation. Put it behind an HTTPS reverse proxy (see README) and set BEHIND_PROXY=1 to acknowledge, or bind 127.0.0.1." % host)
    if not TOKEN:
        TOKEN = secrets.token_urlsafe(16)
        while weak_token(TOKEN): TOKEN = secrets.token_urlsafe(16)   # the generated token must pass the same bar (essentially always does)
        check_bind.generated = True
    ALLOWED_HOSTS.add(host_l)
    return True

def ingest_argv(files):
    """Load argv files one by one: a hostile container or a vanished path skips with a one-liner, never a traceback, never aborts the rest."""
    total = 0
    for f in files:
        try:
            size = os.path.getsize(f)
            if size > MAX_INPUT: print(f"skipped {f}: larger than {MAX_INPUT // 1024 // 1024} MB"); continue   # checked before reading a byte
            total += size
            if total > MAX_TOTAL_INPUT: print(f"skipped {f} and the rest: total input over {MAX_TOTAL_INPUT // 1024 // 1024} MB"); break
            with open(f, "rb") as fh: data = fh.read(MAX_INPUT + 1)   # capped: a file that grows after the size check is still refused
            if len(data) > MAX_INPUT: print(f"skipped {f}: larger than {MAX_INPUT // 1024 // 1024} MB"); continue
            print("loaded", ingest(f, data))
        except (ValueError, OSError, zipfile.BadZipFile) as e:   # BadZipFile is not a ValueError: a smashed central directory must skip, not abort
            print(f"skipped {f}: {str(e)[:200]}")
    return total

def main():
    global TOKEN
    try:
        import resource
        soft, hard = resource.getrlimit(resource.RLIMIT_AS)
        resource.setrlimit(resource.RLIMIT_AS, (min(soft, 2 * 1024**3) if soft >= 0 else 2 * 1024**3, hard))   # a runaway allocation fails the query instead of killing the process
    except Exception: pass
    port = int(os.environ.get("PORT", "8765")); host = os.environ.get("HOST", "127.0.0.1")
    check_bind(host)
    ingest_argv(sys.argv[1:])
    if check_bind.loopback is False:
        print("WARNING: bound to a non-local address. This server speaks plain HTTP, has one shared token, no accounts and no per-user isolation: everyone with the token sees the same uploaded data. Keep it behind the HTTPS reverse proxy you acknowledged with BEHIND_PROXY=1 (see README) and do not share it between people.")
    if getattr(check_bind, "generated", False):   # the token goes to a 0600 file, never the logs: logs get shared, the file does not
        tok_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".datalens-token")
        fd = os.open(tok_path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        os.fchmod(fd, 0o600)   # a pre-existing 0644 file keeps its mode through O_TRUNC - force it back
        with os.fdopen(fd, "w") as f: f.write(TOKEN + "\n")
        print("Public bind needs a token. Generated one and wrote it to", tok_path, "(mode 0600) - it is not printed here.")
    print(f"DataLens {__version__} on http://{host}:{port}" + (" (token auth on)" if TOKEN else ""))
    Srv((host, port), H).serve_forever()
if __name__ == "__main__": main()
