import sqlite3, time
import os, subprocess
import io, json, os, subprocess, sys, zipfile, unittest, importlib
import datalens as d

def make_docx():
    b = io.BytesIO(); z = zipfile.ZipFile(b, "w")
    W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    cell = lambda t: f"<w:tc><w:p><w:r><w:t>{t}</w:t></w:r></w:p></w:tc>"
    row = lambda *c: "<w:tr>" + "".join(cell(x) for x in c) + "</w:tr>"
    z.writestr("word/document.xml", f'<w:document {W}><w:body><w:p><w:r><w:t>Intro line</w:t></w:r></w:p><w:tbl>{row("item","qty")}{row("pen","3")}{row("ink","5")}</w:tbl></w:body></w:document>')
    z.close(); return b.getvalue()

def make_xlsx():
    import openpyxl
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Q1"
    ws.append(["city", "sales"]); ws.append(["Cairo", 10]); ws.append(["Giza", 7])
    b = io.BytesIO(); wb.save(b); return b.getvalue()

class T(unittest.TestCase):
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')
    def test_csv_types_and_names(self):
        t = d.ingest("My Data.csv", b"Region Name,Amount $\nA,1\nB,2\nA,3\n")[0]
        self.assertEqual(t, "my_data"); self.assertEqual([c["name"] for c in d.META[t]["cols"]], ["region_name", "amount"])
        self.assertEqual(d.META[t]["cols"][1]["type"], "INTEGER")
    def test_ask_group(self):
        t = d.ingest("s.csv", b"region,amount\nA,1\nB,5\nA,3\n")[0]
        sql, _, _n = d.ask("total amount by region", t); self.assertEqual(d.run_sql(sql)["rows"][0], ("B", 5))
        self.assertEqual(dict(d.run_sql(sql)["rows"]), {"A": 4, "B": 5})
        sql, _, _n = d.ask("top 1 region by total amount", t); self.assertEqual(d.run_sql(sql)["rows"], [("B", 5.0)])
    def test_docx(self):
        names = d.ingest("r.docx", make_docx()); self.assertIn("r_table_1", names)
        self.assertEqual(d.run_sql('SELECT SUM(qty) FROM r_table_1')["rows"][0][0], 8.0)
    def test_xlsx(self):
        names = d.ingest("b.xlsx", make_xlsx()); self.assertEqual(names, ["b_q1"])
        self.assertEqual(d.run_sql("SELECT sales FROM b_q1 WHERE city='Giza'")["rows"][0][0], 7.0)
    def test_json(self):
        t = d.ingest("x.json", json.dumps({"items": [{"a": 1, "b": "x"}, {"a": 2, "b": "y"}]}).encode())[0]
        self.assertEqual(d.run_sql(f"SELECT SUM(a) FROM {t}")["rows"][0][0], 3.0)
    def test_sql_is_read_only(self):
        t = d.ingest("s.csv", b"a\n1\n")[0]
        for bad in ["DROP TABLE s", "select 1; select 2", "with x as (select 1) delete from s", "PRAGMA writable_schema=1", "ATTACH DATABASE 'x' AS y", "select load_extension('x')"]:
            with self.assertRaises(Exception, msg=bad): d.run_sql(bad)
        self.assertEqual(d.run_sql("select count(*) from s")["rows"][0][0], 1)
    def test_csv_export_blocks_formulas(self):
        t = d.ingest("s.csv", b"a\n=cmd()\nok\n")[0]; out = d.to_csv(t); self.assertIn("'=cmd()", out)
    def test_xml_entities_rejected(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w"); z.writestr("word/document.xml", '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "aaaa">]><x>&a;</x>'); z.close()
        with self.assertRaises(ValueError): d.ingest("x.docx", b.getvalue())
    def test_slow_query_stops_and_others_work(self):
        import threading, time
        d.ingest("s.csv", b"a\n1\n"); d.QUERY_SECONDS = 1
        slow = "WITH RECURSIVE c(x) AS (SELECT 1 UNION ALL SELECT x+1 FROM c) SELECT count(*) FROM c"
        res = {}
        th = threading.Thread(target=lambda: res.update(e=self._err(slow))); th.start(); time.sleep(0.2)
        t0 = time.time(); self.assertEqual(d.run_sql("select count(*) from s")["rows"][0][0], 1); self.assertLess(time.time() - t0, 0.5)
        th.join(); self.assertIn("limit", res["e"]); d.QUERY_SECONDS = 3
    def _err(self, q):
        try: d.run_sql(q)
        except ValueError as e: return str(e)
    def test_blob_bomb_functions_denied(self):
        d.ingest("s.csv", b"a\n1\n")
        for q in ["select zeroblob(1000000000)", "select randomblob(1000000000)"]:
            with self.assertRaises(Exception): d.run_sql(q)
    def test_xlsx_far_column_rejected(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w")
        z.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="ZZZZ1"><v>1</v></c></row></sheetData></worksheet>')
        z.close()
        with self.assertRaises(ValueError): d.ingest("x.xlsx", b.getvalue())
    def test_join_hints(self):
        d.ingest("a.csv", b"region,x\nN,1\n"); d.ingest("b.csv", b"region,y\nN,2\n")
        j = d.join_hints(); self.assertEqual(len(j), 1); self.assertEqual(d.run_sql(j[0]["sql"])["rows"][0][-1], 2.0)
    def test_utf16_dtd_rejected(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w"); z.writestr("word/document.xml", '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "aaaa">]><x>&a;</x>'.encode("utf-16")); z.close()
        with self.assertRaises(ValueError): d.ingest("x.docx", b.getvalue())
    def test_deep_json(self):
        with self.assertRaises(ValueError): d.ingest("x.json", b"[" * 100000)
    def test_truncation_warning(self):
        t = d.ingest("big.csv", b"a\n" + b"1\n" * 200005)[0]
        self.assertTrue(d.META[t]["notes"]); self.assertEqual(d.run_sql(f"select count(*) from {t}")["rows"][0][0], 200000)
    def test_ambiguity_notes(self):
        t = d.ingest("m.csv", b"region,sales,cost\nA,1,2\nB,3,4\n")[0]
        _, _, notes = d.ask("top 2 region by total margin", t); self.assertTrue(any("No number column" in n for n in notes))
    def _xlsx(self, sheet_xml, shared=None, styles=None, stored=False):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_STORED if stored else zipfile.ZIP_DEFLATED)
        z.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        if shared: z.writestr("xl/sharedStrings.xml", shared)
        if styles: z.writestr("xl/styles.xml", styles)
        z.close(); return b.getvalue()
    def test_xlsx_dates_become_iso(self):
        styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts><cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/></cellXfs></styleSheet>'
        xml = ('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
               '<row r="1"><c r="A1" t="inlineStr"><is><t>date</t></is></c><c r="B1" t="inlineStr"><is><t>n</t></is></c><c r="C1" t="inlineStr"><is><t>when</t></is></c></row>'
               '<row r="2"><c r="A2" s="1"><v>46023</v></c><c r="B2"><v>5</v></c><c r="C2" s="2"><v>46023</v></c></row>'
               '<row r="3"><c r="A3" s="1"><v>46023.5</v></c><c r="B3"><v>7</v></c><c r="C3" s="2"><v>44927</v></c></row></sheetData></worksheet>')
        t = d.ingest("dates.xlsx", self._xlsx(xml, styles=styles))[0]
        rows = d.run_sql(f"select * from {t}")["rows"]
        self.assertEqual([r[0] for r in rows], ["2026-01-01", "2026-01-01 12:00"])   # built-in date format
        self.assertEqual([r[2] for r in rows], ["2026-01-01", "2023-01-01"])   # custom dd/mm/yyyy format
        self.assertEqual([r[1] for r in rows], [5, 7])   # plain numbers untouched
    def test_xlsx_huge_format_code_is_fast(self):
        import time as _t
        import random
        evil = "".join(random.Random(7).choice("[[[abcdefgh") for _ in range(1_000_000))   # quadratic-regex bait: 1 MB of brackets, no closing one, incompressible
        styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="' + evil + '"/></numFmts><cellXfs count="1"><xf numFmtId="164"/></cellXfs></styleSheet>'
        xml = '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c></row><row r="2"><c r="A2" s="0"><v>5</v></c></row></sheetData></worksheet>'
        t0 = _t.time(); t = d.ingest("evil.xlsx", self._xlsx(xml, styles=styles))[0]
        self.assertLess(_t.time() - t0, 1)
        self.assertEqual(d.run_sql(f"select a from {t}")["rows"], [(5,)])
    def test_xlsx_empty_row_bomb_is_fast_and_bounded(self):
        import time, resource
        xml = '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + '<row r="1"/>' * 3_000_000 + '</sheetData></worksheet>'
        data = self._xlsx(xml); t0 = time.time()
        try: d.ingest("bomb.xlsx", data)
        except ValueError: pass
        self.assertLess(time.time() - t0, 20); self.assertLess(resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024, 600)
    def test_xlsx_many_rows_streams_and_notes(self):
        rows = "".join(f'<row r="{i}"><c r="A{i}"><v>{i}</v></c><c r="B{i}" t="inlineStr"><is><t>x</t></is></c></row>' for i in range(1, 250001))
        data = self._xlsx('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + rows + '</sheetData></worksheet>')
        t = d.ingest("big.xlsx", data)[0]; self.assertLessEqual(d.run_sql(f"select count(*) from {t}")["rows"][0][0], 200001)   # first row is numeric, so it is kept as data under a generated header
        self.assertEqual([c["name"] for c in d.META[t]["cols"]], ["col_1", "col_2"])
        self.assertTrue(d.META[t]["notes"])
    def test_xlsx_shared_strings(self):
        data = self._xlsx('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row><row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>5</v></c></row></sheetData></worksheet>',
            '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>city</t></si><si><t>n</t></si><si><t>Cairo</t></si></sst>')
        t = d.ingest("s.xlsx", data)[0]; self.assertEqual(d.run_sql(f"select city, n from {t}")["rows"], [("Cairo", 5.0)])
    def test_wide_csv_is_capped_and_fast(self):
        import time
        data = (",".join(f"c{i}" for i in range(1000)) + "\n" + "\n".join(",".join(["1.5"] * 1000) for _ in range(10000))).encode(); t0 = time.time()
        t = d.ingest("wide.csv", data)[0]; self.assertLess(time.time() - t0, 30); self.assertTrue(d.META[t]["notes"])
    def test_json_many_keys_fast(self):
        import time
        data = json.dumps([{f"k{i}_{j}": 1 for i in range(50)} for j in range(2000)]).encode(); t0 = time.time()
        d.ingest("k.json", data); self.assertLess(time.time() - t0, 20)
    def test_num_rejects_nonfinite(self):
        for v in ["nan", "inf", "-inf", "1e999", "1_000", "Infinity"]: self.assertIsNone(d.num(v), v)
        self.assertEqual(d.num("1,234.5"), 1234.5)
    def test_csv_giant_field(self):
        d.ingest("g.csv", b"a\n" + b"x" * 500000 + b"\n")
    def test_grouped_count(self):
        t = d.ingest("s.csv", b"region,amount\nA,10\nA,20\nB,5\n")[0]
        for q in ["count by region", "how many rows per region", "number of orders by region"]:
            sql, _, _n = d.ask(q, t); self.assertIn("COUNT(*)", sql, q); self.assertEqual(dict(d.run_sql(sql)["rows"]), {"A": 2, "B": 1}, q)
        sql, _, _n = d.ask("total amount by region", t); self.assertEqual(dict(d.run_sql(sql)["rows"]), {"A": 30, "B": 5})
    def test_table_cap_holds_under_concurrent_uploads(self):
        import threading
        old = d.MAX_TABLES; d.MAX_TABLES = len(d.META) + 5
        try:
            errs = []
            def up(i):
                try: d.ingest(f"c{i}.csv", b"a\n1\n")
                except ValueError as e: errs.append(str(e))
            ts = [threading.Thread(target=up, args=(i,)) for i in range(20)]
            [t.start() for t in ts]; [t.join() for t in ts]
            self.assertLessEqual(len(d.META), d.MAX_TABLES)   # the cap holds even with a race
            self.assertEqual(len(errs), 15)   # exactly five uploads got in
        finally: d.MAX_TABLES = old
    def test_same_name_uploads_all_load(self):
        import threading
        res, errs = [], []
        def up():
            try: res.extend(d.ingest("same.csv", b"a\n1\n"))
            except Exception as e: errs.append(str(e))
        ts = [threading.Thread(target=up) for _ in range(20)]
        [t.start() for t in ts]; [t.join() for t in ts]
        self.assertEqual(errs, [])   # no spurious "already exists" 400s
        self.assertEqual(len(set(res)), 20)   # twenty distinct suffixed tables
    def test_lone_decimal_comma_is_real_and_warns(self):
        t = d.ingest("m.csv", 'price\n"1,25"\n"2,50"\n'.encode())[0]
        self.assertEqual(d.META[t]["cols"][0]["type"], "REAL")
        self.assertTrue(any("decimal comma" in n for n in d.META[t]["notes"]))
        self.assertEqual(d.run_sql(f"select price from {t}")["rows"], [(1.25,), (2.5,)])   # not 125 and 250
    def test_docx_clip_is_noted(self):
        W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        big = "x" * 6000
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED)
        z.writestr("word/document.xml", f"<w:document {W}><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>h</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>{big}</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>")
        z.close(); t = d.ingest("c.docx", b.getvalue())[0]
        self.assertTrue(any("shortened" in n for n in d.META[t]["notes"]))
    def test_xlsx_clip_is_noted(self):
        big = "y" * 6000
        xml = ('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
               '<row r="1"><c r="A1" t="inlineStr"><is><t>h</t></is></c></row>'
               f'<row r="2"><c r="A2" t="inlineStr"><is><t>{big}</t></is></c></row></sheetData></worksheet>')
        t = d.ingest("c.xlsx", self._xlsx(xml, stored=True))[0]
        self.assertTrue(any("shortened" in n for n in d.META[t]["notes"]))
    def test_json_clip_is_noted(self):
        t = d.ingest("c.json", json.dumps([{"a": "z" * 6000}]).encode())[0]
        self.assertTrue(any("shortened" in n for n in d.META[t]["notes"]))
    def test_pdf_timeout_is_disclosed(self):
        import subprocess, threading
        class FakePipe:
            def write(self, b): pass
            def close(self): pass
        class FakeP:
            def __init__(self, *a, **k): self.stdin = FakePipe(); self.stdout = self; self.returncode = -9
            def read(self, n=-1): return b"partial text"
            def kill(self): pass
            def wait(self): return -9
        class FireNow:
            def __init__(s, sec, fn): s.fn = fn
            def start(s): s.fn()
            def cancel(s): pass
        oldp, oldt = subprocess.Popen, threading.Timer
        subprocess.Popen, threading.Timer = FakeP, FireNow
        try: out = d.tables_from_pdf(b"%PDF-1.4 fake")
        finally: subprocess.Popen, threading.Timer = oldp, oldt
        self.assertIn("partial", out["text"].note)
    def test_thousands_pattern_is_not_flagged(self):
        t = d.ingest("m.csv", b"amount\n1,234\n2,345\n")[0]
        self.assertEqual(d.META[t]["cols"][0]["type"], "INTEGER")
        self.assertFalse(any("decimal comma" in n for n in d.META[t]["notes"]))   # unambiguous thousands: no warning
        self.assertEqual(d.run_sql(f'select DSUM("amount") from {t}')["rows"][0][0], 3579)
    def test_integer_sum_overflow_errors_but_dsum_is_exact(self):
        t = d.ingest("big.csv", b"a\n9223372036854775807\n1\n")[0]
        with self.assertRaises(Exception): d.run_sql(f"select sum(a) from {t}")   # SQLite errors, never wraps silently
        self.assertEqual(d.run_sql(f'select DSUM("a") from {t}')["rows"][0][0], "9223372036854775808")   # DSUM stays exact, as text
    def test_davg_is_exact(self):
        t = d.ingest("m.csv", b"a\n0.1\n0.2\n")[0]
        self.assertEqual(d.run_sql(f'select DAVG("a") from {t}')["rows"][0][0], 0.15)
        t = d.ingest("h.csv", b"a\n9007199254740993\n9007199254740993\n")[0]
        self.assertEqual(d.run_sql(f'select DAVG("a") from {t}')["rows"][0][0], "9007199254740993")   # float AVG would round to ...992
    def test_ask_avg_uses_exact_decimals(self):
        t = d.ingest("m.csv", b"amount\n0.1\n0.2\n")[0]
        sql, _, _n = d.ask("average amount", t)
        self.assertIn("DAVG", sql); self.assertEqual(d.run_sql(sql)["rows"][0][0], 0.15)
    def test_dsum_total_beyond_28_digits_stays_exact(self):
        t = d.ingest("x.csv", b"a\n123456789012345678901234567890\n123456789012345678901234567890\n")[0]   # TEXT column: beyond 64 bits
        r = d.run_sql(f'select DSUM("a") from {t}')
        self.assertEqual(r["rows"][0][0], "246913578024691357802469135780")   # was 2.469135780246913578024691358E+29: rounded at 28 digits, E-notation
        r = d.run_sql(f'select DAVG("a") from {t}')
        self.assertEqual(r["rows"][0][0], "123456789012345678901234567890")
    def test_dsum_integral_total_is_an_int(self):
        t = d.ingest("x.csv", b"a\n9999999999\n9999999999\n9999999999\n")[0]
        self.assertEqual(d.run_sql(f'select DSUM("a") from {t}')["rows"][0][0], 29999999997)   # exact int, not 29999999997.0
    def test_dsum_huge_plus_tiny_keeps_both_ends(self):
        t = d.ingest("x.csv", b"a\n1e308\n0.5\n")[0]
        out = d.run_sql(f'select DSUM("a") from {t}')["rows"][0][0]
        self.assertTrue(str(out).endswith(".5"), out)   # the 0.5 survives: precision spans the full exponent range
        self.assertNotIn("E", str(out))   # never E-notation
    def test_cli_skips_oversize_before_reading(self):
        import sys, os, tempfile, io as _io, contextlib, resource
        f = tempfile.NamedTemporaryFile(suffix=".csv", delete=False); f.write(b"a\n" + b"1\n" * 100); f.close()
        f2 = tempfile.NamedTemporaryFile(suffix=".csv", delete=False); f2.write(b"a\n1\n"); f2.close()
        class FakeSrv:
            def __init__(self, *a): pass
            def serve_forever(self): pass
        old = (sys.argv, d.MAX_INPUT, d.MAX_TOTAL_INPUT, d.Srv, resource.getrlimit(resource.RLIMIT_AS))
        sys.argv, d.MAX_INPUT, d.MAX_TOTAL_INPUT, d.Srv = ["datalens.py", f.name, f2.name], 10, 1000, FakeSrv
        try:
            with contextlib.redirect_stdout(_io.StringIO()) as cap: d.main()
            out = cap.getvalue()
        finally:
            sys.argv, d.MAX_INPUT, d.MAX_TOTAL_INPUT, d.Srv, _ = old
            resource.setrlimit(resource.RLIMIT_AS, old[4]); os.unlink(f.name); os.unlink(f2.name)
        self.assertIn("skipped", out); self.assertIn(d.clean_name(os.path.basename(f2.name).split(".")[0]), out)   # compare against the SANITIZED table name: a random temp name ending in "_" loses it (clean_name strips trailing underscores)
    def test_dsum_aggregate_is_exact(self):
        t = d.ingest("m.csv", b"amount\n0.1\n0.2")[0]
        self.assertEqual(d.run_sql(f'SELECT DSUM("amount") FROM {t}')["rows"][0][0], 0.3)   # plain SUM gives 0.30000000000000004
    def test_ask_sum_uses_exact_decimals(self):
        t = d.ingest("m.csv", b"amount\n0.1\n0.2")[0]
        sql, _, _n = d.ask("total amount", t)
        self.assertIn("DSUM", sql); self.assertEqual(d.run_sql(sql)["rows"][0][0], 0.3)
    def test_decimal_comma_numbers_warn(self):
        t = d.ingest("m.csv", 'price\n"1.234,56"\n"2.500,00"\n'.encode())[0]   # quoted, so the comma is not a field break
        self.assertEqual(d.META[t]["cols"][0]["type"], "REAL")
        self.assertTrue(any("decimal comma" in n for n in d.META[t]["notes"]))
        self.assertEqual(d.run_sql(f'SELECT DSUM("price") FROM {t}')["rows"][0][0], 3734.56)
    def test_docx_many_runs_fast(self):
        import time
        W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        runs = "<w:r><w:t>a</w:t></w:r>" * 400_000   # many tiny text runs: must stay linear
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED)
        zi = zipfile.ZipInfo("word/document.xml"); zi.compress_type = zipfile.ZIP_STORED   # stored, so the zip-ratio guard does not eat the fixture
        z.writestr(zi, f"<w:document {W}><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>h</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p>{runs}</w:p></w:tc></w:tr></w:tbl></w:body></w:document>")
        z.close(); t0 = time.time(); t = d.ingest("runs.docx", b.getvalue())[0]
        self.assertLess(time.time() - t0, 2)
    def test_xlsx_many_text_runs_fast(self):
        import time
        runs = "<t>a</t>" * 400_000
        xml = ('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
               '<row r="1"><c r="A1" t="inlineStr"><is><t>h</t></is></c></row>'
               '<row r="2"><c r="A2" t="inlineStr"><is>' + runs + '</is></c></row></sheetData></worksheet>')
        t0 = time.time(); d.ingest("fast.xlsx", self._xlsx(xml, stored=True)); self.assertLess(time.time() - t0, 2)
    def test_docx_nested_table_then_more_cells(self):
        W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        inner = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        cell = lambda t: f"<w:tc><w:p><w:r><w:t>{t}</w:t></w:r></w:p></w:tc>"
        doc = (f"<w:document {W}><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p>{inner}</w:tc>{cell('b')}</w:tr>"
               f"<w:tr>{cell('c')}{cell('d')}</w:tr></w:tbl></w:body></w:document>")
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w"); z.writestr("word/document.xml", doc); z.close()
        t = d.ingest("n.docx", b.getvalue())[0]
        self.assertEqual([c["name"] for c in d.META[t]["cols"]], ["ax", "b"])
        self.assertEqual(d.run_sql(f"select * from {t}")["rows"], [("c", "d")])
    def test_truncated_flag_is_correct(self):
        t = d.ingest("big.csv", b"a\n" + b"1\n" * 6001)[0]
        r = d.run_sql(f"select * from {t}"); self.assertEqual(len(r["rows"]), 5000); self.assertTrue(r["truncated"])
        r = d.run_sql(f"select * from {t} limit 5000"); self.assertFalse(r["truncated"])
        self.assertEqual(d.to_csv(t).count("\n"), 6002)   # export is the full table: header + 6001 rows
    def test_bad_inputs(self):
        for name, data in [("x.exe", b"MZ"), ("x.xlsx", b"notzip"), ("x.json", b"{}"), ("x.csv", b"")]:
            with self.assertRaises(Exception, msg=name): d.ingest(name, data)
    def test_zip_ratio_bomb_rejected(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED); z.writestr("word/document.xml", "a" * (3 * 1024 * 1024)); z.close()
        with self.assertRaises(ValueError): d.ingest("b.docx", b.getvalue())   # 3 MB from a few KB: over the 100:1 ratio cap
    def test_zip_bomb_guard(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED); z.writestr("xl/workbook.xml", "0" * (101 * 1024 * 1024)); z.close()
        with self.assertRaises(Exception): d.ingest("x.xlsx", b.getvalue())
def make_pdf(lines):
    """Smallest valid PDF with the given text lines (no libraries needed)."""
    text = "BT /F1 12 Tf 72 720 Td 14 TL " + " ".join(f"({l}) Tj T*" for l in lines) + " ET"
    objs = ["<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
            f"<< /Length {len(text)} >>\nstream\n{text}\nendstream", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    out = b"%PDF-1.4\n"; offs = []
    for i, o in enumerate(objs, 1): offs.append(len(out)); out += f"{i} 0 obj\n{o}\nendobj\n".encode()
    x = len(out); out += f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode() + b"".join(f"{o:010d} 00000 n \n".encode() for o in offs)
    return out + f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{x}\n%%EOF\n".encode()

HAVE_PDFTOTEXT = subprocess.run(["which", "pdftotext"], capture_output=True).returncode == 0
class Release(unittest.TestCase):
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')
    @unittest.skipUnless(HAVE_PDFTOTEXT, "pdftotext (poppler) not installed")
    def test_pdf_text_loaded(self):
        t = d.ingest("a.pdf", make_pdf(["Hello", "World"]))[0]
        self.assertEqual([r[0] for r in d.run_sql(f"select text from {t}")["rows"]], ["Hello", "World"])
    def test_pdf_without_poppler_clear_error(self):
        old = os.environ["PATH"]; os.environ["PATH"] = "/nonexistent"
        try:
            with self.assertRaises(ValueError) as cm: d.ingest("a.pdf", make_pdf(["x"]))
        finally: os.environ["PATH"] = old
        self.assertIn("poppler", str(cm.exception))
    def test_every_truncation_warns(self):
        wide = (",".join(f"c{i}" for i in range(1001)) + "\n" + ",".join("1" for _ in range(1001))).encode()
        self.assertIn("1000 columns", " ".join(d.META[d.ingest("w.csv", wide)[0]]["notes"]))
        self.assertIn("shortened", " ".join(d.META[d.ingest("l.csv", b"a\n" + b"x" * 6000 + b"\n")[0]]["notes"]))
        self.assertIn("distinct keys", " ".join(d.META[d.ingest("k.json", json.dumps([{f"k{i}": 1 for i in range(1100)}]).encode())[0]]["notes"]))
        self.assertIn("data rows were loaded", " ".join(d.META[d.ingest("r.csv", b"a\n" + b"1\n" * 200005)[0]]["notes"]))
    def test_input_byte_cap(self):
        old = d.MAX_INPUT; d.MAX_INPUT = 100
        try:
            for n in ("a.csv", "a.json", "a.pdf"):
                with self.assertRaises(ValueError): d.ingest(n, b"x" * 500)
        finally: d.MAX_INPUT = old

class Precision(unittest.TestCase):
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')
    def test_big_integers_stay_exact(self):
        t = d.ingest("ids.csv", b"id,n\n9007199254740993,1\n9007199254740995,2\n")[0]
        self.assertEqual(d.META[t]["cols"][0]["type"], "INTEGER")
        rows = d.run_sql(f"select id from {t} order by id")["rows"]; self.assertEqual(rows, [("9007199254740993",), ("9007199254740995",)])   # text on the wire, JS would round
        self.assertIn("9007199254740993", d.to_csv(t))
        self.assertEqual(d.DB.execute(f"select id from {t} order by id").fetchone()[0], 9007199254740993)
    def test_exactness_guards(self):
        t = d.ingest("x.csv", b"huge,zip,dec,money\n9223372036854775808,00123,0.12345678901234567890,\"$1,234.50\"\n1,00456,0.5,10\n")[0]
        ty = {c["name"]: c["type"] for c in d.META[t]["cols"]}
        self.assertEqual(ty, {"huge": "TEXT", "zip": "TEXT", "dec": "TEXT", "money": "REAL"})
        self.assertEqual(d.run_sql(f"select zip, dec from {t}")["rows"][0], ("00123", "0.12345678901234567890"))
        self.assertTrue(any("kept as text" in n for n in d.META[t]["notes"]))
    def test_integer_math_exact(self):
        t = d.ingest("m.csv", b"a\n9007199254740993\n1\n")[0]
        self.assertEqual(d.run_sql(f"select sum(a) from {t}")["rows"][0][0], "9007199254740994")
    def test_ask_never_assumes_sum(self):
        t = d.ingest("s.csv", b"region,amount\nA,10\nA,20\nB,5\n")[0]
        with self.assertRaises(d.NeedAgg): d.ask("amount by region", t)
        with self.assertRaises(d.NeedAgg): d.ask("top 3 region by amount", t)
        self.assertEqual(dict(d.run_sql(d.ask("amount by region", t, "AVG")[0])["rows"]), {"A": 15.0, "B": 5.0})
        self.assertEqual(dict(d.run_sql(d.ask("amount by region", t, "COUNT")[0])["rows"]), {"A": 2, "B": 1})
        self.assertEqual(dict(d.run_sql(d.ask("average amount by region", t)[0])["rows"]), {"A": 15.0, "B": 5.0})   # explicit word, no question
    def test_grouped_ask_returns_every_group(self):
        rows = "".join(f"R{i},{i}\n" for i in range(15))
        t = d.ingest("r.csv", ("region,units\n" + rows).encode())[0]
        sql, why, _n = d.ask("total units by region", t)
        self.assertNotIn("LIMIT", sql)   # no silent top-10 cut
        self.assertEqual(len(d.run_sql(sql)["rows"]), 15)
        sql, _w, _n = d.ask("top 5 region by total units", t)
        self.assertIn("LIMIT 5", sql); self.assertEqual(len(d.run_sql(sql)["rows"]), 5)
    def test_over_time_without_date_column_says_so(self):
        t = d.ingest("nodate.csv", b"region,amount\nA,10\nB,5\n")[0]
        sql, _w, notes = d.ask("total amount over time", t)
        self.assertTrue(any("No date column" in n for n in notes))   # stated, not silently the grand total
        t = d.ingest("withdate.csv", b"order_date,amount\n2026-01-01,10\n2026-02-01,5\n")[0]
        sql, _w, notes = d.ask("total amount over time", t)
        self.assertIn("GROUP BY month", sql); self.assertFalse(any("No date column" in n for n in notes))
    def test_markdown_truncation_is_stated(self):
        t = d.ingest("m.csv", b"a\n" + b"x\n" * 205)[0]
        text, total, shown = d.to_markdown(t); self.assertEqual((total, shown), (205, 200)); self.assertIn("first 200 of 205 rows", text)
        full, total, shown = d.to_markdown(t, limit=200000); self.assertEqual(shown, 205); self.assertNotIn("Showing the first", full)
    def test_function_level_input_caps(self):
        old = d.MAX_INPUT; d.MAX_INPUT = 100
        try:
            for fn in (d.rows_from_csv, d.tables_from_xlsx, d.tables_from_docx, d.tables_from_pdf, d.tables_from_json, d.safe_zip):
                with self.assertRaises(ValueError, msg=fn.__name__): fn(b"x" * 500)
        finally: d.MAX_INPUT = old
    @unittest.skipUnless(HAVE_PDFTOTEXT, "pdftotext (poppler) not installed")
    def test_pdf_output_bounded_in_direct_call(self):
        old = d.MAX_PDF_BYTES; d.MAX_PDF_BYTES = 200
        try: t = d.tables_from_pdf(make_pdf([f"line number {i} with some padding text" for i in range(60)]))["text"]
        finally: d.MAX_PDF_BYTES = old
        self.assertIn("cut after", t.note); self.assertLess(len(t), 40)

class Headers(unittest.TestCase):
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')
    def test_arabic_headers_kept(self):
        t = d.ingest("expenses.csv", "البند,المبلغ\nقهوة,15\nغداء,60\n".encode())[0]
        self.assertEqual([c["name"] for c in d.META[t]["cols"]], ["البند", "المبلغ"])
        self.assertEqual(d.META[t]["cols"][1]["type"], "INTEGER")
        self.assertEqual(d.run_sql(f'select "المبلغ" from "{t}" order by 1')["rows"][0][0], 15)
    def test_summary_tab_first_row_is_data(self):
        t = d.ingest("summary.csv", b"Total,5000\nAverage,200\n")[0]
        self.assertEqual([c["name"] for c in d.META[t]["cols"]], ["col_1", "col_2"])
        self.assertEqual(d.run_sql(f"select * from {t}")["rows"], [("Total", 5000), ("Average", 200)])
        self.assertTrue(any("col_1" in n for n in d.META[t]["notes"]))
    def test_generated_names_never_join(self):
        d.ingest("a.csv", b"Total,1\nAvg,2\n"); d.ingest("b.csv", b"Sum,3\nCnt,4\n")
        self.assertEqual(d.join_hints(), [])   # col_1/col_2 on both sides are placeholders, not keys
    def test_giant_integer_cell_kept_as_text(self):
        t = d.ingest("g.csv", b"n\n" + b"9" * 4500 + b"\n1\n")[0]   # int() on 4300+ digits raises; must stay TEXT
        self.assertEqual(d.META[t]["cols"][0]["type"], "TEXT")
        self.assertTrue(any("larger than 64 bits" in n for n in d.META[t]["notes"]))
        self.assertEqual(d.run_sql(f"select max(length(n)) from {t}")["rows"][0][0], 4500)

class HTTPTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import threading, http.client
        d.TOKEN = "tok123"; cls.srv = d.Srv(("127.0.0.1", 0), d.H); cls.port = cls.srv.server_address[1]
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')   # a subclass may run right after another server class with no T in between
        d.ingest("s.csv", b"region,amount\nA,1\nB,2\n")
    @classmethod
    def tearDownClass(cls): cls.srv.shutdown(); d.TOKEN = ""
    def _headers(self, method, path, body=None, headers=None):
        import http.client
        c = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5)
        c.request(method, path, body, headers or {}); r = c.getresponse(); r.read()
        return r.status, {k.lower(): v for k, v in r.getheaders()}
    def req(self, method, path, body=None, headers=None):
        import http.client
        c = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5); c.request(method, path, body, headers or {}); r = c.getresponse(); return r.status, r.read()
    def test_needs_token(self):
        self.assertEqual(self.req("GET", "/api/tables")[0], 401)
        self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 200)
        self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer nope"})[0], 401)
    def test_host_and_origin(self):
        a = {"Authorization": "Bearer tok123"}
        self.assertEqual(self.req("GET", "/api/tables", headers={**a, "Host": "evil.example"})[0], 403)
        self.assertEqual(self.req("POST", "/api/sql", '{"sql":"select 1"}', {**a, "Origin": "http://evil.example"})[0], 403)
    def test_hostile_requests(self):
        a = {"Authorization": "Bearer tok123"}
        self.assertEqual(self.req("POST", "/api/sql", "not json", a)[0], 400)
        self.assertEqual(self.req("POST", "/api/sql", '{"sql":"drop table s"}', a)[0], 400)
        self.assertEqual(self.req("POST", "/api/upload", b"x", {**a, "X-Filename": "a.exe"})[0], 400)
        st, body = self.req("POST", "/api/upload", b"x\n1\n", {**a, "X-Filename": "../../etc/passwd.csv"})
        self.assertEqual(st, 200); self.assertEqual(json.loads(body)["tables"], ["passwd"])   # path parts are dropped, nothing touches the disk
        self.assertEqual(self.req("GET", "/api/table/nope", headers=a)[0], 404)
        self.assertEqual(self.req("GET", "/api/table/s?limit=abc", headers=a)[0], 400)
        self.assertEqual(self.req("POST", "/api/sql", '{"sql":"select 1"}', {**a, "Content-Length": "-5"})[0], 400)
    def test_api_ask_asks_before_assuming_and_markdown_export(self):
        a = {"Authorization": "Bearer tok123"}
        st, body = self.req("POST", "/api/ask", json.dumps({"table": "s", "question": "amount by region"}), a); j = json.loads(body)
        self.assertEqual(st, 200); self.assertEqual(j["choose"], ["SUM", "AVG", "COUNT"]); self.assertNotIn("rows", j)
        st, body = self.req("POST", "/api/ask", json.dumps({"table": "s", "question": "amount by region", "agg": "SUM"}), a); self.assertEqual(json.loads(body)["rows"][0][0], "B")
        self.assertEqual(self.req("POST", "/api/ask", json.dumps({"table": "s", "question": "amount by region", "agg": "DROP"}), a)[0], 400)
        st, body = self.req("GET", "/api/md/s", headers=a); self.assertIn("truncated", json.loads(body))
        self.assertEqual(self.req("GET", "/export/s.md", headers=a)[0], 200)
    def test_ask_without_table_says_what_to_do(self):
        a = {"Authorization": "Bearer tok123"}
        st, body = self.req("POST", "/api/ask", json.dumps({"question": "how many rows"}), a)
        self.assertEqual(st, 400); self.assertIn("No file is loaded yet", json.loads(body)["error"])
        st, body = self.req("POST", "/api/ask", json.dumps({"table": "nope", "question": "how many rows"}), a)
        self.assertEqual(st, 400); self.assertIn('No table named "nope"', json.loads(body)["error"])
    def test_arabic_table_name_routes(self):
        import urllib.parse, http.client
        a = {"Authorization": "Bearer tok123"}
        st, body = self.req("POST", "/api/upload", "البند,المبلغ\nقهوة,15\n".encode(), {**a, "X-Filename": urllib.parse.quote("مبيعات.csv")})
        self.assertEqual(st, 200); enc = urllib.parse.quote(json.loads(body)["tables"][0])
        for path in (f"/api/table/{enc}", f"/api/profile/{enc}", f"/api/md/{enc}"):
            self.assertEqual(self.req("GET", path, headers=a)[0], 200, path)   # percent-encoded non-ASCII names must resolve
        for path in (f"/export/{enc}.csv", f"/export/{enc}.md"):
            c = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5); c.request("GET", path, headers=a); r = c.getresponse(); r.read()
            cd = r.getheader("Content-Disposition") or ""
            self.assertEqual(r.status, 200, path)
            self.assertIn('filename="export.', cd)   # ASCII fallback for older clients
            self.assertIn("filename*=UTF-8''" + enc, cd)   # real name survives as RFC 5987
    def test_upload_size_limit(self):
        old = d.MAX_UPLOAD; d.MAX_UPLOAD = 10
        try: self.assertEqual(self.req("POST", "/api/upload", b"a,b\n" + b"1,2\n" * 20, {"Authorization": "Bearer tok123", "X-Filename": "big.csv"})[0], 413)
        finally: d.MAX_UPLOAD = old
    def test_security_headers_and_no_store(self):
        import http.client
        c = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5); c.request("GET", "/api/tables", headers={"Authorization": "Bearer tok123"}); r = c.getresponse(); r.read()
        csp = r.getheader("Content-Security-Policy"); self.assertNotIn("unsafe-inline", csp); self.assertIn("script-src 'self'", csp)
        self.assertEqual(self.req("GET", "/app.js", headers={"Authorization": "Bearer tok123"})[0], 200); self.assertEqual(self.req("GET", "/app.css", headers={"Authorization": "Bearer tok123"})[0], 200)
        self.assertNotIn(b"<script>", self.req("GET", "/", headers={"Authorization": "Bearer tok123"})[1]); self.assertNotIn(b"style=", self.req("GET", "/", headers={"Authorization": "Bearer tok123"})[1])
        for h in ("Content-Security-Policy", "X-Content-Type-Options", "X-Frame-Options"): self.assertTrue(r.getheader(h))
        self.assertEqual(r.getheader("Cache-Control"), "no-store")
    @unittest.skipUnless(os.name == "posix" and os.path.exists("/proc/self/status"), "needs setrlimit and /proc")
    def test_memory_bomb_fails_and_server_survives(self):
        import resource
        bomb = "with recursive r(x) as (select 'aaaaaaaa' union all select x||x from r limit 40) select max(length(x)) from r"
        a = {"Authorization": "Bearer tok123"}
        soft, hard = resource.getrlimit(resource.RLIMIT_AS)
        with open("/proc/self/status") as f: vm = int(next(l for l in f if l.startswith("VmSize:")).split()[1]) * 1024
        resource.setrlimit(resource.RLIMIT_AS, (vm + 400 * 1024**2, hard))   # same mechanism main() applies, tightened for the test
        try:
            st, _body = self.req("POST", "/api/sql", json.dumps({"sql": bomb}), a)
            self.assertEqual(st, 400)   # an error, not a dead process
        finally:
            resource.setrlimit(resource.RLIMIT_AS, (soft, hard))
        self.assertEqual(self.req("GET", "/api/tables", headers=a)[0], 200)   # the server survived
    def test_stalled_client_is_dropped(self):
        import socket, time
        self.assertEqual(d.H.timeout, 15)
        s = socket.create_connection(("127.0.0.1", self.port)); s.send(b"POST /api/sql HTTP/1.1\r\nHost: 127.0.0.1\r\nContent-Length: 100\r\n\r\n")
        self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 200)  # other clients still served
        s.close()
class DecimalCommaTests(unittest.TestCase):
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')
    def test_decimal_comma_column(self):
        t = d.ingest("de.csv", b"rate;value\na;1,25\nb;1234,56\nc;0,001\n")[0]
        self.assertEqual(d.META[t]["cols"][1]["type"], "REAL")
        self.assertTrue(any("decimal comma" in n for n in d.META[t]["notes"]))
        self.assertEqual(d.run_sql(f'SELECT "value" FROM {t} ORDER BY rowid')["rows"], [(1.25,), (1234.56,), (0.001,)])
    def test_ambiguous_value_follows_the_column(self):
        t = d.ingest("de.csv", b"a;x\n1;0,001\n2;1,25\n")[0]
        self.assertEqual(d.META[t]["cols"][1]["type"], "REAL")
        self.assertEqual(d.run_sql(f'SELECT x FROM {t} ORDER BY rowid')["rows"], [(0.001,), (1.25,)])
    def test_single_column_decimal_comma_csv(self):
        t = d.ingest("r.csv", b"rate\n0,001\n0,002\n0,010\n")[0]
        self.assertEqual(d.META[t]["cols"][0]["type"], "REAL")
        self.assertEqual(d.run_sql(f'SELECT rate FROM {t} ORDER BY rowid')["rows"], [(0.001,), (0.002,), (0.01,)])
    def test_extra_cells_warned_and_dropped(self):
        t = d.ingest("x.csv", b"a\n1\n2,99\n")[0]
        self.assertTrue(any("more cells than the header" in n for n in d.META[t]["notes"]))
        self.assertEqual(d.run_sql(f'SELECT a FROM {t} ORDER BY rowid')["rows"], [(1,), (2,)])
    def test_thousands_ints_still_plain(self):
        t = d.ingest("k.csv", b"a;n\nx;1,234\ny;2,345\n")[0]
        self.assertEqual(d.META[t]["cols"][1]["type"], "INTEGER")
        self.assertFalse(any("decimal comma" in n for n in d.META[t]["notes"]))
class LoadHardeningTests(unittest.TestCase):
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')
    def test_concurrent_same_name_uploads_all_succeed(self):
        import threading
        errs = []
        def up():
            try: d.ingest("sales.csv", b"a,b\n1,2\n3,4\n")
            except Exception as e: errs.append(str(e))
        ts = [threading.Thread(target=up) for _ in range(20)]
        [t.start() for t in ts]; [t.join() for t in ts]
        self.assertEqual(errs, []); self.assertEqual(len(d.META), 20)
    def test_tight_loop_query_is_time_limited(self):
        import time
        old = d.QUERY_SECONDS; d.QUERY_SECONDS = 0.3
        try:
            t0 = time.time()
            with self.assertRaises(ValueError): d.run_sql("WITH RECURSIVE c(x) AS (SELECT 1 UNION ALL SELECT x+1 FROM c) SELECT max(x) FROM c")
            self.assertLess(time.time() - t0, 5)
        finally: d.QUERY_SECONDS = old
    def test_profile_tiny_average_is_not_zero(self):
        t = d.ingest("tiny.csv", b"x\n0.0000123\n0.0000456\n")[0]
        avg = [c for c in d.profile(t) if c["name"] == "x"][0]["avg"]
        self.assertNotEqual(avg, 0); self.assertAlmostEqual(float(avg), 0.00002895)

class UploadLimitTests(HTTPTests):
    def test_upload_semaphore_returns_503_with_retry_after(self):
        a = {"Authorization": "Bearer tok123"}
        for _ in range(3): self.srv._uploads.acquire()   # exhaust the upload slots
        try:
            st, body = self.req("POST", "/api/upload", b"a\n1\n", {**a, "X-Filename": "q.csv"})
            self.assertEqual(st, 503)
        finally:
            for _ in range(3): self.srv._uploads.release()
        st, body = self.req("POST", "/api/upload", b"a\n1\n", {**a, "X-Filename": "q.csv"})
        self.assertEqual(st, 200)   # slots free again
    def test_413_closes_the_connection(self):
        import socket
        s = socket.create_connection(("127.0.0.1", self.port)); s.settimeout(5)
        s.send(b"POST /api/upload HTTP/1.1\r\nHost: 127.0.0.1\r\nAuthorization: Bearer tok123\r\nX-Filename: big.csv\r\nContent-Length: " + str(d.MAX_UPLOAD + 1).encode() + b"\r\n\r\n")
        resp = s.recv(65536)
        self.assertIn(b"413", resp.split(b"\r\n")[0]); self.assertIn(b"Connection: close", resp)
        s.close()
        self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 200)   # the server survived

class LocaleParseTests(unittest.TestCase):
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')
    def test_locale_auto_thousands(self):
        t = d.ingest("n.csv", b"n\n1,234\n2,345\n")[0]
        self.assertEqual(d.META[t]["cols"][0]["type"], "INTEGER")
        self.assertEqual(d.run_sql(f"SELECT n FROM {t} ORDER BY rowid")["rows"], [(1234,), (2345,)])
        self.assertFalse(any("decimal comma" in x for x in d.META[t]["notes"]))   # clean thousands groups: no warning needed
    def test_locale_auto_decimal_comma(self):
        t = d.ingest("n.csv", b"n\n1,25\n2,50\n")[0]
        self.assertEqual(d.META[t]["cols"][0]["type"], "REAL")
        self.assertEqual(d.run_sql(f"SELECT n FROM {t} ORDER BY rowid")["rows"], [(1.25,), (2.5,)])
        self.assertTrue(any("decimal comma" in x for x in d.META[t]["notes"]))
    def test_locale_ambiguous_value_follows_the_column(self):
        t = d.ingest("n.csv", b"n\n1,25\n0,001\n")[0]
        self.assertEqual(d.run_sql(f"SELECT n FROM {t} ORDER BY rowid")["rows"], [(1.25,), (0.001,)])   # 0,001 is decimal because its sibling 1,25 can only be decimal
        t = d.ingest("m.csv", b"m\n1,234\n0,001\n")[0]
        self.assertEqual(d.run_sql(f"SELECT m FROM {t} ORDER BY rowid")["rows"], [(1.234,), (0.001,)])   # and 1,234 turns decimal too: the column has one locale
    def test_ragged_rows_count_real_cells(self):
        # a narrow header must not let wide rows bypass the cell budget (running max width)
        wide_row = ",".join(["x"] * 500)
        g = d.rows_from_csv(("a\n" + (wide_row + "\n") * 5000).encode())
        self.assertLessEqual(len(g), d.MAX_CELLS // 500 + 2)
        self.assertIn("Only the first", g.note)
    def test_huge_field_is_clipped_not_an_error(self):
        g = d.rows_from_csv(b"a,b\n" + b"x" * 2_000_000 + b",1\n")   # was: csv.Error "field larger than field limit"
        self.assertEqual(len(g[1][0]), d.MAX_CELL_CHARS)
        self.assertIn("shortened", g.note)
    def test_locale_forced_comma(self):
        t = d.ingest("x.csv", b"v\n1,234\n2,345\n", "comma")[0]
        self.assertEqual(d.run_sql(f"SELECT v FROM {t} ORDER BY rowid")["rows"], [(1.234,), (2.345,)])
        self.assertTrue(any("comma locale chosen at upload" in n for n in d.META[t]["notes"]))
        self.assertTrue(any("decimal mark" in n and "1,234" in n for n in d.META[t]["notes"]))
    def test_locale_forced_dot_and_ambiguity_note(self):
        t = d.ingest("x.csv", b"v\n1,234\n2,345\n", "dot")[0]
        self.assertEqual(d.run_sql(f"SELECT v FROM {t} ORDER BY rowid")["rows"], [(1234,), (2345,)])
        self.assertTrue(any("read as thousands" in n for n in d.META[t]["notes"]))
    def test_auto_ambiguity_notes(self):
        t = d.ingest("x.csv", b"v\n1,234\n2,345\n")[0]   # auto decides dot: all groups are 3 digits
        self.assertEqual(d.run_sql(f"SELECT v FROM {t} ORDER BY rowid")["rows"], [(1234,), (2345,)])
        self.assertTrue(any("read as thousands" in n for n in d.META[t]["notes"]))
        t = d.ingest("y.csv", b"v\n1,25\n2,75\n", "dot")[0]   # forced dot: a decimal-comma shape is called out
        self.assertTrue(any("not valid thousands groups" in n for n in d.META[t]["notes"]))
    def test_malformed_separators_become_text_not_a_number(self):
        t = d.ingest("x.csv", b'v\n"1,2,3"\n"4,5,6"\n')[0]   # quoted: one field with two commas
        self.assertEqual(d.META[t]["cols"][0]["type"], "TEXT")   # never strip-and-fabricate 123
    def test_underflow_column_stays_text(self):
        t = d.ingest("x.csv", b"v\n1e-400\n2e-500\n")[0]
        self.assertEqual(d.META[t]["cols"][0]["type"], "TEXT")
        self.assertTrue(any("would read as zero" in n for n in d.META[t]["notes"]))
    def test_sum_overflow_guides_to_dsum(self):
        t = d.ingest("x.csv", b"a\n9223372036854775807\n9223372036854775807\n")[0]
        with self.assertRaises(ValueError) as cm: d.run_sql(f"SELECT SUM(a) FROM {t}")
        self.assertIn("DSUM", str(cm.exception))
        sql, _, _n = d.ask("total a", t); self.assertIn("DSUM", sql)   # ask never overflows
        self.assertEqual(d.run_sql(sql)["rows"][0][0], "18446744073709551614")
    def test_float_overflow_warns_as_inf_text(self):
        t = d.ingest("x.csv", b"a\n1e308\n1e308\n")[0]
        r = d.run_sql(f"SELECT SUM(a) FROM {t}")
        self.assertEqual(r["rows"][0][0], "inf")   # bare Infinity is not valid JSON and would break the page
        self.assertTrue(any("overflowed" in w for w in r["warnings"]))
        json.dumps(r)
    def test_query_cell_clip_and_bigint_warnings(self):
        t = d.ingest("x.csv", b"a\n9007199254740993\n")[0]
        r = d.run_sql(f"SELECT a FROM {t}")
        self.assertEqual(r["rows"][0][0], "9007199254740993")
        self.assertTrue(any("2^53" in w for w in r["warnings"]))
        r = d.run_sql("SELECT printf('%.6000c', 'x')")
        self.assertEqual(len(r["rows"][0][0]), 5000)
        self.assertTrue(any("shortened" in w for w in r["warnings"]))


class CrEndings(unittest.TestCase):
    """Lone-\r and mixed line endings load like \n (cyber level-5: they hard-failed the csv reader)."""
    def test_cr_only_and_mixed_csv(self):
        for blob, want in ((b"a,b\r1,2\r3,4", [(2,), (4,)]), (b"a,b\r\n1,2\r3,4\n5,6", [(2,), (4,), (6,)])):
            t = d.ingest("s.csv", blob)[0]
            self.assertEqual(d.run_sql(f"SELECT b FROM {t}")["rows"], want)



class Pally70c851c(unittest.TestCase):
    """(a) ragged rows are charged their ACTUAL parsed cells against the 2M cell cap;
    (b) ambiguous auto locale warns and the explicit locale picks the reading;
    (c) query results flag cell clipping at 5,000 chars."""
    def test_ragged_rows_count_actual_cells(self):
        import io as _io, csv as _csv
        b = _io.StringIO(); w = _csv.writer(b, lineterminator="\n")
        w.writerow(["a", "b"])
        for i in range(100000): w.writerow([i, i])
        for i in range(3000): w.writerow([str(i)] * 1000)   # wide tail: 3M more cells offered
        t = d.ingest("ragged.csv", b.getvalue().encode())[0]
        n = d.run_sql(f"SELECT COUNT(*) FROM {t}")["rows"][0][0]
        self.assertGreater(n, 100500, "the wide tail must load until the ACTUAL 2M cells are used, not a width estimate")
        self.assertLessEqual(n, 100000 + 1 + (d.MAX_CELLS - 200002) // 1000 + 1)
        self.assertTrue(any("Only the first" in x for x in d.META[t]["notes"]))
    def test_ambiguous_auto_warns_and_explicit_locale_decides(self):
        t = d.ingest("amb.csv", b"v\n1,234\n2,345\n")[0]
        self.assertTrue(any("ambiguous" in x for x in d.META[t]["notes"]), d.META[t]["notes"])
        self.assertEqual(d.run_sql(f"SELECT v FROM {t}")["rows"][0][0], 1234)   # auto reads thousands here
        t2 = d.ingest("amb2.csv", b"v\n1,234\n2,345\n", decimal="comma")[0]
        self.assertEqual(d.run_sql(f"SELECT v FROM {t2}")["rows"][0][0], 1.234)
    def test_cells_clipped_flag_and_warning(self):
        t = d.ingest("long.csv", b"v\n" + b"x\n" * 6000)[0]
        r = d.run_sql(f"SELECT group_concat(v, '') FROM {t}")
        self.assertTrue(r["cells_clipped"])
        self.assertLessEqual(len(r["rows"][0][0]), 5000)
        self.assertTrue(any("shortened" in x for x in r["warnings"]))


class SafeSumTests(unittest.TestCase):
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')
    def _sum(self, vals):
        c = d._SafeSum()
        for v in vals: c.step(v)
        return c.finalize()
    def test_safesum_mirrors_sqlite_semantics(self):
        self.assertIsNone(self._sum([])); self.assertIsNone(self._sum([None, None]))   # empty / all-NULL is NULL
        self.assertEqual(self._sum([1, 2, 3]), 6); assert isinstance(self._sum([1, 2]), int)   # whole numbers stay whole
        self.assertEqual(self._sum([1, 0.5]), 1.5); self.assertEqual(self._sum(["3", "0.5"]), 3.5)   # float or numeric text makes a float
        self.assertEqual(self._sum(["abc", 1]), 1.0)   # other text counts as 0.0, as SQLite does
        with self.assertRaises(sqlite3.OperationalError): self._sum([9223372036854775807, 9223372036854775807])   # 64-bit wall
        self.assertEqual(self._sum([1e308, 1e308]), float("inf"))   # saturates to inf, never the silent NULL some builds give
    def test_safesum_text_cast_mirrors_sqlite(self):
        # Cyber v0.19.10 findings, verified against SQLite 3.37.2 and 3.50.4: SUM('12abc','1') = 13.0,
        # SUM('nan','inf','5') = 5.0, SUM('10',5) = 15 (integer).
        r = self._sum(["12abc", "1"]); self.assertEqual(r, 13.0); self.assertIsInstance(r, float)   # longest numeric prefix
        r = self._sum(["nan", "inf", "5"]); self.assertEqual(r, 5.0)   # no numeric prefix counts 0: never poisons the total
        r = self._sum(["10", 5]); self.assertEqual(r, 15); self.assertIsInstance(r, int)   # integer-shaped text stays integer
        self.assertEqual(self._sum(["  42  "]), 42); self.assertIsInstance(self._sum(["  42  "]), int)   # surrounding whitespace ok
        self.assertEqual(self._sum(["1e2"]), 100.0); self.assertEqual(self._sum(["12."]), 12.0)   # exponent/dot shapes are real
        self.assertEqual(self._sum(["9999999999999999999999", 1]), 1e22)   # past 64 bits: integer text degrades to real, as SQLite
        self.assertEqual(self._sum(["\u0661\u0662", "5"]), 5.0)   # Arabic-Indic digits are not numbers to SQLite (re.ASCII)
    def test_text_sum_matches_on_every_sqlite_build(self):
        old = d._SUM_OVERFLOW_NULL
        try:
            for flag in (False, True):
                d._SUM_OVERFLOW_NULL = flag
                t = d.ingest("x.csv", b"a\n12abc\n1\n")[0]   # TEXT column: the cast path
                self.assertEqual(d.run_sql(f"SELECT SUM(a) FROM {t}")["rows"][0][0], 13.0, flag)
                t = d.ingest("y.csv", b"a\n10\n5\n")[0]   # NUM column of ints: stays integer
                self.assertEqual(d.run_sql(f"SELECT SUM(a) FROM {t}")["rows"][0][0], 15, flag)
        finally: d._SUM_OVERFLOW_NULL = old
    def test_overflow_is_inf_on_every_sqlite_build(self):
        # Native behavior differs by SQLite build (the 3.45-3.49 family on the CI runners returns NULL
        # for SUM(1e308 + 1e308); 3.37/3.50 return Inf). DataLens must give the same JSON-safe "inf"
        # text plus warning either way. Part 1 runs the REAL build exactly as the probe configured it
        # (never force the flag off: on a NULL build that contradicts reality - the v0.19.11 CI red).
        # Part 2 forces the _SafeSum swap, which must behave identically on any build.
        t = d.ingest("x.csv", b"a\n1e308\n1e308\n")[0]
        r = d.run_sql(f"SELECT SUM(a) FROM {t}")
        self.assertEqual(r["rows"][0][0], "inf")
        self.assertTrue(any("overflowed" in w for w in r["warnings"]))
        json.dumps(r)
        old = d._SUM_OVERFLOW_NULL
        try:
            d._SUM_OVERFLOW_NULL = True
            r = d.run_sql(f"SELECT SUM(a) FROM {t}")
            self.assertEqual(r["rows"][0][0], "inf")
            self.assertTrue(any("overflowed" in w for w in r["warnings"]))
        finally: d._SUM_OVERFLOW_NULL = old
    def test_probe_agrees_with_the_real_build(self):
        # The probe must reflect what THIS SQLite actually does with a SUM float overflow, across
        # every probed shape. Re-run the probe itself: the module global can legitimately differ
        # mid-suite because other tests force and restore it.
        con = sqlite3.connect(":memory:")
        try:
            natives = [con.execute(q).fetchone()[0] for q in (
                "select sum(x) from (select 1e308 x union all select 1e308)",
                "select sum(x) from (select -1e308 x union all select -1e308)",
                "select sum(x) from (select 1.7976931348623157e308 x union all select 1.7976931348623157e308)")]
        finally: con.close()
        self.assertEqual(d._sum_overflow_returns_null(), any(v is None for v in natives))
    def test_safesum_keeps_integer_overflow_guidance(self):
        old = d._SUM_OVERFLOW_NULL
        try:
            d._SUM_OVERFLOW_NULL = True
            t = d.ingest("x.csv", b"a\n9223372036854775807\n9223372036854775807\n")[0]
            with self.assertRaises(ValueError) as cm: d.run_sql(f"SELECT SUM(a) FROM {t}")
            self.assertIn("DSUM", str(cm.exception))   # the swap must not lose the int64 guidance
            r = d.run_sql(f"SELECT SUM(a+0.0) FROM {t}")   # ...while a float SUM still answers
            self.assertEqual(r["rows"][0][0], 1.8446744073709552e19)
        finally: d._SUM_OVERFLOW_NULL = old

class PallyV013(unittest.TestCase):
    """Pally v0.19.12 (8.0): cell-budget loads must be a true prefix (no skip-then-load), and non-loopback
    binds must be refused without an explicit secure config."""

    def test_skip_then_load_never_happens(self):   # rows_from_csv unit-level
        old = d.MAX_CELLS; d.MAX_CELLS = 5
        try:
            g = d.rows_from_csv(b"a,b\n1,2\n3,4,5\n6,7\n")   # row 3 (3 cells) blows the budget, row 4 is small
            self.assertEqual(len(g), 2, "the small row after the wide one must NOT load")   # header + first data row only
            self.assertIn("first 1 of 3", g.note)   # exact prefix, exact counts
        finally: d.MAX_CELLS = old

    def test_bind_guard(self):
        old_tok, old_env = d.TOKEN, dict(os.environ)
        old_hosts = set(d.ALLOWED_HOSTS)
        try:
            d.TOKEN = ""
            self.assertFalse(d.check_bind("127.0.0.1")); self.assertEqual(d.TOKEN, "")   # loopback needs nothing
            self.assertFalse(d.check_bind("::1")); self.assertFalse(d.check_bind("localhost"))
            os.environ.pop("BEHIND_PROXY", None)
            with self.assertRaises(SystemExit) as cm:
                d.check_bind("0.0.0.0")   # no proxy acknowledgment: refuse
            self.assertIn("BEHIND_PROXY=1", str(cm.exception)); self.assertEqual(d.TOKEN, "")   # no token printed before the refusal
            os.environ["BEHIND_PROXY"] = "1"
            self.assertTrue(d.check_bind("0.0.0.0")); self.assertTrue(d.TOKEN)   # acknowledged: token generated
            self.assertIn("0.0.0.0", d.ALLOWED_HOSTS)
            d.TOKEN = "mine-strong-token-16+"; self.assertTrue(d.check_bind("10.0.0.5")); self.assertEqual(d.TOKEN, "mine-strong-token-16+")   # an operator token at least MIN_TOKEN_LEN long is kept as-is
        finally:
            d.TOKEN = old_tok; os.environ.clear(); os.environ.update(old_env); d.ALLOWED_HOSTS.clear(); d.ALLOWED_HOSTS.update(old_hosts)


class PallyV013HTTP(HTTPTests):
    """The skip-then-load regression through the real upload path (Pally item 2)."""

    def test_upload_with_oversize_row_loads_only_a_prefix(self):
        old = d.MAX_CELLS; d.MAX_CELLS = 5
        try:
            a = {"Authorization": "Bearer tok123"}
            st, body = self.req("POST", "/api/upload", b"a,b\n1,2\n3,4,5\n6,7\n", {**a, "X-Filename": "rag.csv"})
            self.assertEqual(st, 200)
            name = json.loads(body)["tables"][0]
            st, body = self.req("GET", "/api/table/" + name, headers=a)
            rows = json.loads(body)["rows"]
            self.assertEqual(rows, [[1, 2]], rows)   # the row after the budget blowout must NOT appear (numbers come back parsed)
            st, body = self.req("GET", "/api/tables", headers=a)
            notes = next(t["notes"] for t in json.loads(body) if t["name"] == name)
            self.assertTrue(any("first 1 of 3" in n for n in notes), notes)
        finally:
            d.MAX_CELLS = old; d.META.pop("rag", None)


class FuzzZipAndIpv6(unittest.TestCase):
    def test_docx_cell_without_row_does_not_crash(self):   # fuzz find: <w:tc> outside <w:tr> hit None.append
        W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        b = io.BytesIO()
        with zipfile.ZipFile(b, "w") as z:
            z.writestr("word/document.xml", f"<w:document {W}><w:body><w:tbl><w:tc><w:p><w:r><w:t>orphan</w:t></w:r></w:p></w:tc><w:tr><w:tc><w:p><w:r><w:t>kept</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>")
        b.seek(0)
        t = d.convert("d.docx", b.getvalue())
        rows = list(next(iter(t.values())))
        self.assertIn(["kept"], rows); self.assertNotIn(["orphan"], rows)   # the orphan cell is dropped, the real row survives

    @staticmethod
    def _corrupt_xlsx(kind):
        b = io.BytesIO()
        with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("xl/workbook.xml", "<workbook/>"); z.writestr("xl/worksheets/sheet1.xml", "<worksheet>" + "x" * 200 + "</worksheet>")
        raw = bytearray(b.getvalue()); loc = raw.find(b"PK\x03\x04"); cen = raw.find(b"PK\x01\x02")
        if kind == "method": raw[loc + 8] = 99; raw[cen + 10] = 99
        elif kind == "encrypted": raw[loc + 6] |= 1; raw[cen + 8] |= 1
        else:
            hdr_end = loc + 30 + int.from_bytes(raw[loc + 26:loc + 28], "little") + int.from_bytes(raw[loc + 28:loc + 30], "little")
            size = int.from_bytes(raw[loc + 18:loc + 22], "little")
            for i in range(hdr_end, min(hdr_end + size, len(raw))): raw[i] ^= 0xFF
        return bytes(raw)

    def test_json_scalar_cells_are_text_like_every_loader(self):   # same fuzz find as reportkit
        g = d.convert("f.json", b'[{"":1}]')["data"]
        for row in g:
            for c in row: self.assertIsInstance(c, str, repr(c))
    def test_hostile_zip_containers_are_clean_value_errors(self):   # fuzz.py find: zip-layer errors escaped convert()
        for kind in ("method", "encrypted", "deflate"):
            with self.assertRaises(ValueError, msg=kind) as cm: d.convert("f.xlsx", self._corrupt_xlsx(kind))
            self.assertIn("not a supported", str(cm.exception), kind)

    def test_ipv6_bind_uses_inet6(self):
        try:
            srv = d.Srv(("::1", 0), d.H)
        except OSError:
            self.skipTest("IPv6 unavailable on this host")   # the guard is the address_family pick; exercised where IPv6 exists
        else:
            import socket
            self.assertEqual(srv.address_family, socket.AF_INET6)
            srv.server_close()


class V0195(unittest.TestCase):
    """Cyber v0.19.14 round: merged Srv.__init__ (dead-code guard) + CLI per-file resilience."""
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')

    def test_srv_address_family_not_dead(self):
        import socket
        class _H:   # never instantiated: bind_and_activate=False means no socket work at all
            pass
        v6 = d.Srv(("::1", 0), _H, bind_and_activate=False)
        try:
            self.assertEqual(v6.address_family, socket.AF_INET6)   # fails if a second __init__ ever overrides the merged one again
        finally: v6.server_close()
        v4 = d.Srv(("127.0.0.1", 0), _H, bind_and_activate=False)
        try:
            self.assertEqual(v4.address_family, socket.AF_INET)
        finally: v4.server_close()
        self.assertTrue(hasattr(v6, "_busy") and hasattr(v6, "_uploads"))   # the semaphore half survived the merge

    def test_cli_hostile_container_skips_and_continues(self):
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            bad = os.path.join(td, "evil.zip"); open(bad, "wb").write(b"PK\x03\x04" + b"\x00" * 40)   # not a real zip
            good = os.path.join(td, "ok.csv"); open(good, "w").write("a,b\n1,2\n")
            missing = os.path.join(td, "gone.csv")
            out = io.StringIO()
            import contextlib
            with contextlib.redirect_stdout(out):
                d.ingest_argv([bad, missing, good])
            lines = out.getvalue().splitlines()
            self.assertTrue(any(l.startswith("skipped") and "evil.zip" in l for l in lines), lines)
            self.assertTrue(any(l.startswith("skipped") and "gone.csv" in l for l in lines), lines)
            self.assertTrue(any(l.startswith("loaded") and "ok" in l for l in lines), lines)   # the file after the bad ones still loaded
            self.assertIn("ok", d.META)   # setUp isolates the DB, so the good file's table is named exactly "ok"

    def test_cli_read_capped_when_file_grows(self):
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            big = os.path.join(td, "big.csv")
            with open(big, "wb") as f: f.truncate(d.MAX_INPUT + 1)
            real_getsize = os.path.getsize
            os.path.getsize = lambda p: 1 if p == big else real_getsize(p)
            try:
                out = io.StringIO()
                import contextlib
                with contextlib.redirect_stdout(out):
                    d.ingest_argv([big])
            finally: os.path.getsize = real_getsize
            self.assertIn("skipped", out.getvalue())

class V0196(unittest.TestCase):
    """Cyber v0.19.15: a smashed central directory raises BadZipFile, not ValueError - it must skip, not abort."""
    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')

    def test_smashed_central_directory_skips_and_continues(self):
        import tempfile, zipfile as zf, contextlib
        with tempfile.TemporaryDirectory() as td:
            good = os.path.join(td, "ok.csv"); open(good, "w").write("a,b\n1,2\n")
            b = io.BytesIO()
            with zf.ZipFile(b, "w") as z: z.writestr("doc.xml", "x" * 100)
            raw = b.getvalue()
            i = raw.rfind(b"PK\x05\x06")   # end of central directory record
            assert i > 0
            bad = os.path.join(td, "bad.xlsx"); open(bad, "wb").write(raw[:i + 8])   # central directory smashed by truncation
            try:
                zf.ZipFile(bad).namelist(); raised = None
            except Exception as e: raised = type(e).__name__
            self.assertEqual(raised, "BadZipFile")   # the fixture really hits BadZipFile, not ValueError
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                d.ingest_argv([bad, good])
            lines = out.getvalue().splitlines()
            self.assertTrue(any(l.startswith("skipped") and "bad.xlsx" in l for l in lines), lines)
            self.assertTrue(any(l.startswith("loaded") for l in lines), lines)   # the file after it still loaded

class NamingContract(unittest.TestCase):
    """The ingest() table-naming contract, pinned so a reviewer can read it from the tests:
    names come from the file stem (plus the sheet title for multi-table files), pass through
    clean_name, never carry a trailing/leading underscore, and dedup as name, name_2, name_3."""

    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')

    def test_csv_name_is_normalized_stem(self):
        self.assertEqual(d.ingest("My Data.csv", b"a\n1\n"), ["my_data"])

    def test_names_never_end_with_underscore(self):
        for f in ["sales.csv", "Weird  Name .csv", "__x__.csv"]:
            for name in d.ingest(f, b"a\n1\n"): self.assertFalse(name.endswith("_") or name.startswith("_"), (f, name))

    def test_dedup_suffix_scheme(self):
        self.assertEqual(d.ingest("s.csv", b"a\n1\n"), ["s"])
        self.assertEqual(d.ingest("s.csv", b"a\n2\n"), ["s_2"])
        self.assertEqual(d.ingest("s.csv", b"a\n3\n"), ["s_3"])

    def test_xlsx_sheet_title_is_normalized(self):
        try: import openpyxl
        except ImportError: self.skipTest("openpyxl not installed")
        def wb_with(title):
            import io as _io
            wb = openpyxl.Workbook(); ws = wb.active; ws.title = title
            ws.append(["a"]); ws.append([1])
            b = _io.BytesIO(); wb.save(b); return b.getvalue()
        self.assertEqual(d.ingest("b.xlsx", wb_with("Q1")), ["b_q1"])
        try: data = wb_with("Q1 ")   # a trailing space in the sheet title must not leave "b_q1_"
        except ValueError: self.skipTest("openpyxl rejects this sheet title")
        names = d.ingest("b2.xlsx", data)
        self.assertEqual(len(names), 1); self.assertFalse(names[0].endswith("_"), names)

class V01920(unittest.TestCase):
    """v0.19.20: the token never reaches the logs, auth failures are rate limited, README image links resolve."""

    def setUp(self):
        d.META.clear()
        for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall(): d.DB.execute(f'drop table "{n}"')

    def test_generated_token_goes_to_0600_file_not_logs(self):
        import sys, os, io as _io, contextlib, stat
        class FakeSrv:
            def __init__(self, a, h): pass
            def serve_forever(self): pass
        old_env = {k: os.environ.get(k) for k in ("HOST", "BEHIND_PROXY", "TOKEN")}
        old_srv, old_token, old_gen = d.Srv, d.TOKEN, getattr(d.check_bind, "generated", False)
        os.environ["HOST"] = "0.0.0.0"; os.environ["BEHIND_PROXY"] = "1"; os.environ.pop("TOKEN", None)
        d.Srv, d.TOKEN, d.check_bind.generated = FakeSrv, "", False
        tok_path = os.path.join(os.path.dirname(os.path.abspath(d.__file__)), ".datalens-token")
        try:
            sys.argv = ["datalens.py"]
            with contextlib.redirect_stdout(_io.StringIO()) as cap: d.main()
            out = cap.getvalue()
            self.assertNotIn(d.TOKEN, out)                 # the token itself is never printed
            self.assertNotIn("?token=", out)               # no tokenized URL either
            self.assertIn(".datalens-token", out)
            self.assertEqual(stat.S_IMODE(os.stat(tok_path).st_mode), 0o600)
            self.assertEqual(open(tok_path).read().strip(), d.TOKEN)
        finally:
            sys.argv = ["datalens.py"]
            d.Srv, d.TOKEN, d.check_bind.generated = old_srv, old_token, old_gen
            for k, v in old_env.items():
                if v is None: os.environ.pop(k, None)
                else: os.environ[k] = v
            if os.path.exists(tok_path): os.unlink(tok_path)

    def test_auth_fail_throttles_after_limit(self):
        d.AUTH_FAILS.clear()
        try:
            for i in range(10): self.assertFalse(d.auth_fail("1.2.3.4"), i)   # first 10 failures: plain 401
            self.assertTrue(d.auth_fail("1.2.3.4"))                            # 11th: throttled
            self.assertFalse(d.auth_fail("5.6.7.8"))                           # per-IP, not global
        finally: d.AUTH_FAILS.clear()

    def test_readme_asset_links_exist(self):
        import re, os
        root = os.path.dirname(os.path.abspath(__file__))
        readme = open(os.path.join(root, "README.md"), encoding="utf-8").read()
        links = re.findall(r"!\[[^\]]*\]\(([^)]+)\)", readme)
        self.assertTrue(links, "no image links found in README")   # the check must not silently pass on an empty match
        for l in links:
            self.assertFalse(l.endswith(".png"), l)   # the web editor cannot host binaries: screenshots are SVG
            self.assertTrue(os.path.exists(os.path.join(root, l)), l)

class V01921(unittest.TestCase):
    """Cyber LOW on v0.19.20: a pre-existing world-readable .datalens-token must be forced back to 0600 on rewrite."""

    def test_preexisting_loose_token_file_tightened(self):
        import sys, os, io as _io, contextlib, stat
        class FakeSrv:
            def __init__(self, a, h): pass
            def serve_forever(self): pass
        old_env = {k: os.environ.get(k) for k in ("HOST", "BEHIND_PROXY", "TOKEN")}
        old_srv, old_token = d.Srv, d.TOKEN
        os.environ["HOST"] = "0.0.0.0"; os.environ["BEHIND_PROXY"] = "1"; os.environ.pop("TOKEN", None)
        d.Srv, d.TOKEN = FakeSrv, ""
        tok_path = os.path.join(os.path.dirname(os.path.abspath(d.__file__)), ".datalens-token")
        try:
            with open(tok_path, "w") as f: f.write("old-stale-token\n")
            os.chmod(tok_path, 0o644)   # the loose pre-existing file from the cyber report
            sys.argv = ["datalens.py"]
            with contextlib.redirect_stdout(_io.StringIO()): d.main()
            self.assertEqual(stat.S_IMODE(os.stat(tok_path).st_mode), 0o600)   # tightened, not inherited
            self.assertEqual(open(tok_path).read().strip(), d.TOKEN)           # fresh token, not the stale one
        finally:
            sys.argv = ["datalens.py"]
            d.Srv, d.TOKEN = old_srv, old_token
            for k, v in old_env.items():
                if v is None: os.environ.pop(k, None)
                else: os.environ[k] = v
            if os.path.exists(tok_path): os.unlink(tok_path)

class V01922(HTTPTests):
    """v0.19.22 (Pally): cookie login flow, Secure flag rules, README throttle wording. Inherits the HTTP harness."""

    def setUp(self): d.AUTH_FAILS.clear()
    def tearDown(self): d.AUTH_FAILS.clear()


    def test_url_token_sets_httponly_cookie_and_strips_url(self):
        old = os.environ.get("ALLOW_URL_TOKEN"); os.environ["ALLOW_URL_TOKEN"] = "1"   # URL login is opt-in (v0.19.24)
        try:
            st, hd = self._headers("GET", "/?token=tok123")
            self.assertEqual(st, 302); self.assertEqual(hd["location"], "/")
            sc = hd["set-cookie"]
            self.assertIn("dl_session=", sc); self.assertIn("HttpOnly", sc); self.assertIn("SameSite=Strict", sc)
            self.assertNotIn("tok123", hd["location"]); self.assertNotIn("tok123", sc)   # the cookie carries a session id, never the token
            st, _ = self._headers("GET", "/api/tables", headers={"Cookie": sc.split(";")[0]})
            self.assertEqual(st, 200)   # the session cookie alone authenticates
        finally:
            if old is None: os.environ.pop("ALLOW_URL_TOKEN", None)
            else: os.environ["ALLOW_URL_TOKEN"] = old

    def test_login_form_and_post(self):
        st, body = self.req("GET", "/")
        self.assertEqual(st, 401); self.assertIn(b'action=/login', body)   # browsers get the form, not a JSON error
        st, body = self.req("GET", "/api/tables")
        self.assertEqual(st, 401); self.assertNotIn(b"login", body.lower())   # API clients still get JSON
        st, hd = self._headers("POST", "/login", "token=tok123", {"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(st, 303); self.assertEqual(hd["location"], "/"); self.assertIn("dl_session=", hd["set-cookie"]); self.assertIn("HttpOnly", hd["set-cookie"])
        self.assertNotIn("tok123", hd["set-cookie"])
        st, _ = self._headers("POST", "/login", "token=wrong", {"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(st, 401)
        st, _ = self._headers("POST", "/login", "token=tok123", {"Origin": "http://evil.example"})
        self.assertEqual(st, 403)   # same cross-origin guard as everything else

    def test_secure_cookie_only_over_trusted_tls(self):
        old = os.environ.get("BEHIND_PROXY"); old_u = os.environ.get("ALLOW_URL_TOKEN")
        os.environ["BEHIND_PROXY"] = "1"; os.environ["ALLOW_URL_TOKEN"] = "1"
        try:
            st, hd = self._headers("GET", "/?token=tok123", headers={"X-Forwarded-Proto": "https"})
            self.assertIn("; Secure", hd["set-cookie"])   # trusted proxy says TLS: cookie is HTTPS-only
            st, hd = self._headers("POST", "/login", "token=tok123", {"X-Forwarded-Proto": "https"})
            self.assertIn("; Secure", hd["set-cookie"])
        finally:
            if old is None: os.environ.pop("BEHIND_PROXY", None)
            else: os.environ["BEHIND_PROXY"] = old
            if old_u is None: os.environ.pop("ALLOW_URL_TOKEN", None)
            else: os.environ["ALLOW_URL_TOKEN"] = old_u
        st, hd = self._headers("POST", "/login", "token=tok123", {"X-Forwarded-Proto": "https"})
        self.assertNotIn("; Secure", hd["set-cookie"])   # header alone, proxy not trusted: no Secure (plain-HTTP deploys keep working)

    def test_readme_throttle_and_proxy_docs(self):
        rd = open(os.path.join(os.path.dirname(os.path.abspath(d.__file__)), "README.md"), encoding="utf-8").read()
        self.assertNotIn("no rate limiting, no accounts", rd)   # the contradiction Pally flagged
        self.assertIn("failed-auth throttle only", rd)
        self.assertIn("Protected-proxy deployment", rd)
        self.assertIn("can still reach proxy and access logs", rd)   # the first-URL caveat is documented
        self.assertIn("Authorization: Bearer", rd)

class V01923(HTTPTests):
    """Cyber v0.19.23: the host guard runs before the /login route; weak operator tokens are refused at startup."""
    def test_login_runs_host_guard(self):
        body = "token=tok123"   # a VALID token must still not bypass the DNS-rebinding guard
        self.assertEqual(self.req("POST", "/login", body, {"Host": "evil.example"})[0], 403)
        self.assertEqual(self.req("POST", "/login", body)[0], 303)   # same request, proper Host: works
    def test_weak_token_refused(self):
        old = d.TOKEN
        try:
            d.TOKEN = "short"
            self.assertRaises(SystemExit, d.check_bind, "127.0.0.1")
            os.environ["BEHIND_PROXY"] = "1"
            self.assertRaises(SystemExit, d.check_bind, "0.0.0.0")   # weak token refused, never auto-kept
        finally:
            d.TOKEN = old; os.environ.pop("BEHIND_PROXY", None)
        self.assertEqual(d.TOKEN, old)   # the refusal never mutates the token
    def test_strong_token_accepted(self):
        old = d.TOKEN
        try:
            d.TOKEN = "x9Kq2vLm8Tz4RwPa"
            self.assertFalse(d.check_bind("127.0.0.1"))   # loopback with a strong token: no refusal
        finally: d.TOKEN = old
class V01924(HTTPTests):
    """Cyber/Pally v0.19.24: real lockout, URL-token opt-in, expiring revocable sessions, weak-pattern token refusal."""

    def setUp(self): d.AUTH_FAILS.clear(); d.SESSIONS.clear(); self._old_u = os.environ.pop("ALLOW_URL_TOKEN", None)
    def tearDown(self):
        d.AUTH_FAILS.clear(); d.SESSIONS.clear()
        if self._old_u is not None: os.environ["ALLOW_URL_TOKEN"] = self._old_u

    def test_url_token_off_by_default(self):
        st, hd = self._headers("GET", "/?token=tok123")
        self.assertEqual(st, 401)   # no redirect, no cookie: URL login is disabled unless ALLOW_URL_TOKEN=1
        self.assertNotIn("set-cookie", hd)
        os.environ["ALLOW_URL_TOKEN"] = "1"
        st, hd = self._headers("GET", "/?token=tok123")
        self.assertEqual(st, 302); self.assertIn("dl_session=", hd["set-cookie"])

    def test_lockout_blocks_even_correct_token(self):
        # every request here arrives from 127.0.0.1 - exactly the several-users-behind-one-proxy-IP bucket (cyber)
        t0 = [time.monotonic()]; old_clock = d.CLOCK; d.CLOCK = lambda: t0[0]   # injected clock: no bucket internals touched (v0.19.26)
        try:
            for _ in range(10):
                self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer wrong"})[0], 401)
            self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 429)   # correct token, still locked
            st, _ = self._headers("POST", "/login", "token=tok123")
            self.assertEqual(st, 429)   # the login form is locked too: the token is not even compared
            t0[0] += 601   # window expired
            self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 200)   # lockout lifts
        finally: d.CLOCK = old_clock

    def test_sessions_expire_and_logout_revokes(self):
        t0 = [time.monotonic()]; old_clock = d.CLOCK; d.CLOCK = lambda: t0[0]   # injected clock: no session internals touched (v0.19.26)
        try:
            st, hd = self._headers("POST", "/login", "token=tok123")
            cookie = hd["set-cookie"].split(";")[0]
            self.assertEqual(self.req("GET", "/api/tables", headers={"Cookie": cookie})[0], 200)
            self.assertEqual(self.req("GET", "/api/tables", headers={"Cookie": "dl_session=forged"})[0], 401)
            self.assertEqual(self.req("GET", "/api/tables", headers={"Cookie": "dl_token=tok123"})[0], 401)   # the old bare-token cookie is gone
            t0[0] += d.SESSION_TTL + 1   # server-side expiry: a copied cookie dies on schedule
            self.assertEqual(self.req("GET", "/api/tables", headers={"Cookie": cookie})[0], 401)
            st, hd = self._headers("POST", "/login", "token=tok123"); cookie = hd["set-cookie"].split(";")[0]
            st, hd = self._headers("POST", "/logout", "", {"Cookie": cookie})
            self.assertEqual(st, 303); self.assertIn("Max-Age=0", hd["set-cookie"])
            self.assertEqual(self.req("GET", "/api/tables", headers={"Cookie": cookie})[0], 401)   # revoked server-side
        finally: d.CLOCK = old_clock

    def test_weak_token_patterns_refused(self):
        old = d.TOKEN
        try:
            for weak in ("a" * 16, "abcd" * 4, "0123456789abcdef"):   # 16 distinct characters is not enough: an obvious sequence is still weak (Pally v0.19.26)
                d.TOKEN = weak; self.assertRaises(SystemExit, d.check_bind, "127.0.0.1")
        finally: d.TOKEN = old

class V01925(HTTPTests):
    """Cyber v0.19.25: a bare request with no credential never counts toward the failure bucket - one
    unauthenticated crawler behind the shared proxy IP must not lock every visitor out."""

    def setUp(self): d.AUTH_FAILS.clear(); d.SESSIONS.clear(); self._old_u = os.environ.pop("ALLOW_URL_TOKEN", None)
    def tearDown(self):
        d.AUTH_FAILS.clear(); d.SESSIONS.clear()
        if self._old_u is not None: os.environ["ALLOW_URL_TOKEN"] = self._old_u

    def test_no_token_requests_never_count(self):
        # the crawler case: 30 bare requests, every one a plain 401, none throttled, the bucket untouched
        for _ in range(30):
            self.assertEqual(self.req("GET", "/api/tables")[0], 401)
            self.assertEqual(self.req("GET", "/")[0], 401)
        self.assertNotIn("127.0.0.1", d.AUTH_FAILS)
        self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 200)   # no lockout

    def test_wrong_presented_tokens_still_count(self):
        for _ in range(10):
            self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer wrong"})[0], 401)
        self.assertTrue(d.locked_out("127.0.0.1"))
        self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 429)   # lockout intact for real guessing

    def test_bogus_session_cookie_counts_as_presented(self):
        for _ in range(10):
            self.assertEqual(self.req("GET", "/api/tables", headers={"Cookie": "dl_session=forged"})[0], 401)
        self.assertTrue(d.locked_out("127.0.0.1"))

    def test_login_form_empty_post_does_not_count_but_wrong_token_does(self):
        for _ in range(15):
            self.assertEqual(self._headers("POST", "/login", "token=")[0], 401)   # an empty post presents nothing
        self.assertNotIn("127.0.0.1", d.AUTH_FAILS)
        for _ in range(10):
            self.assertEqual(self._headers("POST", "/login", "token=wrong")[0], 401)
        self.assertTrue(d.locked_out("127.0.0.1"))

    def test_url_token_param_counts_only_when_opted_in(self):
        os.environ["ALLOW_URL_TOKEN"] = "1"
        for _ in range(10):
            self.assertEqual(self.req("GET", "/?token=wrong")[0], 401)
        self.assertTrue(d.locked_out("127.0.0.1"))   # opt-in on: a wrong URL token is a real guess
        d.AUTH_FAILS.clear(); os.environ.pop("ALLOW_URL_TOKEN")
        for _ in range(15):
            self.assertEqual(self.req("GET", "/?token=wrong")[0], 401)   # opt-in off: the param is ignored entirely
        self.assertNotIn("127.0.0.1", d.AUTH_FAILS)   # a crawler cannot burn the bucket with junk parameters

class V01926(HTTPTests):
    """Pally v0.19.26: ?token= counts only where URL login is honored (the root), predictable tokens are
    refused, lockout/session boundaries are tested with an injected clock, README Bearer/proxy notes pinned."""

    def setUp(self): d.AUTH_FAILS.clear(); d.SESSIONS.clear(); self._old_u = os.environ.pop("ALLOW_URL_TOKEN", None)
    def tearDown(self):
        d.AUTH_FAILS.clear(); d.SESSIONS.clear(); os.environ.pop("ALLOW_URL_TOKEN", None)
        if self._old_u is not None: os.environ["ALLOW_URL_TOKEN"] = self._old_u

    def test_url_token_off_root_never_counts(self):
        os.environ["ALLOW_URL_TOKEN"] = "1"
        for _ in range(15):   # a CORRECT token on a non-root path gets 401 (URL login is honored only at /) and no bucket entry
            self.assertEqual(self.req("GET", "/api/tables?token=tok123")[0], 401)
        self.assertNotIn("127.0.0.1", d.AUTH_FAILS)
        for _ in range(15):   # a wrong one off-root is ignored too: junk params cannot burn the bucket
            self.assertEqual(self.req("GET", "/api/tables?token=wrong")[0], 401)
        self.assertNotIn("127.0.0.1", d.AUTH_FAILS)
        self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 200)   # no lockout
        st, hd = self._headers("GET", "/?token=tok123")   # the root still honors the one-time link
        self.assertEqual(st, 302); self.assertIn("dl_session=", hd["set-cookie"])
        for _ in range(10):   # and the root still counts real guesses
            self.assertEqual(self.req("GET", "/?token=wrong")[0], 401)
        self.assertTrue(d.locked_out("127.0.0.1"))

    def test_predictable_tokens_refused(self):
        self.assertEqual(d.weak_token("x9Kq2vLm8Tz4RwPa"), "")   # strong: no reason
        for weak, why in (("0123456789abcdef", "run"), ("abcdefghijklmnop", "run"), ("zyxwvutsrqponmlk", "run"),
                          ("x9Kq2vLmx9Kq2vLm", "repeated"), ("Password!z9Xq2vLm8T", "common word")):
            self.assertIn(why, d.weak_token(weak), weak)
        old = d.TOKEN
        try:
            for weak in ("0123456789abcdef", "abcdefghijklmnop", "zyxwvutsrqponmlk", "x9Kq2vLmx9Kq2vLm", "Password!z9Xq2vLm8T"):
                d.TOKEN = weak
                with self.assertRaises(SystemExit, msg=weak): d.check_bind("127.0.0.1")
            d.TOKEN = "x9Kq2vLm8Tz4RwPa"; self.assertFalse(d.check_bind("127.0.0.1"))   # real variety still accepted
        finally: d.TOKEN = old

    def test_lockout_window_boundary_with_injected_clock(self):
        t0 = [5000.0]; old_clock = d.CLOCK; d.CLOCK = lambda: t0[0]
        try:
            for _ in range(10):
                self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer wrong"})[0], 401)
            self.assertTrue(d.locked_out("127.0.0.1"))
            self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 429)
            t0[0] += 600   # the window edge itself is still inside the lockout (now - start <= window)
            self.assertTrue(d.locked_out("127.0.0.1"))
            self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 429)
            t0[0] += 0.001   # just past the edge: the lockout lifts exactly on schedule
            self.assertFalse(d.locked_out("127.0.0.1"))
            self.assertEqual(self.req("GET", "/api/tables", headers={"Authorization": "Bearer tok123"})[0], 200)
        finally: d.CLOCK = old_clock

    def test_session_ttl_boundary_with_injected_clock(self):
        t0 = [9000.0]; old_clock = d.CLOCK; d.CLOCK = lambda: t0[0]
        try:
            st, hd = self._headers("POST", "/login", "token=tok123")
            self.assertEqual(st, 303)
            cookie = hd["set-cookie"].split(";")[0]
            t0[0] += d.SESSION_TTL - 0.001   # one tick before expiry: still valid
            self.assertEqual(self.req("GET", "/api/tables", headers={"Cookie": cookie})[0], 200)
            t0[0] += 0.002   # one tick past: the cookie is dead exactly on schedule
            self.assertEqual(self.req("GET", "/api/tables", headers={"Cookie": cookie})[0], 401)
        finally: d.CLOCK = old_clock

    def test_readme_bearer_and_per_client_notes(self):
        rd = open(os.path.join(os.path.dirname(os.path.abspath(d.__file__)), "README.md"), encoding="utf-8").read()
        self.assertNotIn("either sets a session cookie", rd)   # Bearer never sets a cookie: the old claim was wrong (Pally)
        self.assertIn("no cookie is set for Bearer", rd)
        self.assertIn("limit_req_zone", rd); self.assertIn("per-client", rd)   # per-client limiting at the proxy is documented
class V01927(unittest.TestCase):
    """Pally/cyber v0.19.27: bounded lockout eviction, alternating/leet weak tokens, README accuracy."""
    def setUp(self): d.AUTH_FAILS.clear(); d.SESSIONS.clear()
    def tearDown(self): d.AUTH_FAILS.clear(); d.SESSIONS.clear()

    def test_flood_cannot_reset_an_active_lockout(self):
        t0 = [1000.0]; old_clock = d.CLOCK; d.CLOCK = lambda: t0[0]
        try:
            for _ in range(10): d.auth_fail("127.0.0.1")   # an active locked bucket
            self.assertTrue(d.locked_out("127.0.0.1"))
            d.AUTH_FAILS["stale"] = (3, t0[0] - 601)   # an expired bucket: evicted first
            t0[0] += 1
            for i in range(10005): d.auth_fail("10.%d.%d.%d" % ((i >> 16) & 255, (i >> 8) & 255, i & 255))   # a flood of fresh fake sources
            self.assertTrue(d.locked_out("127.0.0.1"))   # the active lockout SURVIVES (was: clear() reset it)
            self.assertNotIn("stale", d.AUTH_FAILS)   # expired buckets go first
            self.assertLessEqual(len(d.AUTH_FAILS), 10001)   # the map stays bounded
        finally: d.CLOCK = old_clock

    def test_eviction_prefers_non_locked_then_locked_oldest_first(self):
        t0 = [2000.0]; old_clock = d.CLOCK; d.CLOCK = lambda: t0[0]
        try:
            for _ in range(10): d.auth_fail("9.9.9.9")   # locked EARLY: oldest locked bucket
            t0[0] += 50
            for _ in range(10): d.auth_fail("8.8.8.8")   # locked LATER
            for i in range(10000): d.auth_fail("7.0.%d.%d" % (i // 256, i % 256))   # one-failure flood -> eviction trips
            self.assertTrue(d.locked_out("8.8.8.8"))   # newer locked bucket kept while older entries exist to evict
            self.assertLessEqual(len(d.AUTH_FAILS), 10001)
            for _ in range(10):   # lock the flood survivors too, then push 2 more locked buckets: the OLDEST locked one finally goes
                pass
            d.AUTH_FAILS.clear()
            for _ in range(10): d.auth_fail("9.9.9.9")
            t0[0] += 50
            for i in range(10001):
                d.AUTH_FAILS["6.0.%d.%d" % (i // 256, i % 256)] = (10, t0[0])   # 10001 other LOCKED buckets
            d.auth_fail("5.5.5.5")   # trips eviction with everything locked
            self.assertFalse(d.locked_out("9.9.9.9"))   # oldest locked bucket evicted last-resort, documented bound
            self.assertLessEqual(len(d.AUTH_FAILS), 10001)
        finally: d.CLOCK = old_clock

    def test_weak_token_alternating_and_leet(self):
        r = d.weak_token("a1b2c3d4e5f6g7h8")
        self.assertIn("alternating", r)   # every second character forms a run
        r = d.weak_token("x9p4ssw0rdKq2vLm8T")
        self.assertIn("substitution", r)   # p4ssw0rd is still "password"
        self.assertIn("run", d.weak_token("0123456789abcdef"))   # direct runs still named as runs
        self.assertEqual(d.weak_token("x9Kq2vLm8Tz4RwPa"), "")   # real variety still passes
        self.assertEqual(d.weak_token("zYxWvUtSrQpOnMlK").count("run"), 1)   # v0.19.27 mixed-case run still refused
        # Pally v0.19.28: separator-obfuscated words collapse before the scan
        self.assertIn("password", d.weak_token("x9p-a-s-s-w-o-r-dKq2v"))   # dashes do not hide a common word
        self.assertIn("substitution", d.weak_token("x9p-4-s-s-w-0-r-dKq2v"))   # dashes plus leet still collapse
        self.assertEqual(d.weak_token("x9Kq-2vLm-8Tz4-RwPa"), "")   # a strong hyphenated token is not a false positive

    def test_readme_accuracy(self):
        rd = open("README.md").read()
        self.assertNotIn("60r/m", rd)   # the old shorthand is NOT the mholt/caddy-ratelimit syntax
        for bit in ("zone per_client", "{http.request.remote.host}", "window 1m", "events 60"):
            self.assertIn(bit, rd)   # the Caddy example now matches the plugin README
        self.assertIn("heuristic", rd)   # the weak-token check is labelled a heuristic, not a guarantee
        self.assertIn("browser history", rd)   # URL-token leak caveat includes browser history
        self.assertIn("do NOT remove the shared-proxy-IP lockout", rd)   # per-client limits don't remove the shared lockout

if __name__ == "__main__": unittest.main()
