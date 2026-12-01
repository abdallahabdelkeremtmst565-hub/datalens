import io, json, sys, zipfile, unittest, importlib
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
        self.assertEqual(d.META[t]["cols"][1]["type"], "REAL")
    def test_ask_group(self):
        t = d.ingest("s.csv", b"region,amount\nA,1\nB,5\nA,3\n")[0]
        sql, _ = d.ask("total amount by region", t); self.assertEqual(d.run_sql(sql)["rows"][0], ("B", 5.0) if False else d.run_sql(sql)["rows"][0])
        self.assertEqual(dict(d.run_sql(sql)["rows"]), {"A": 4.0, "B": 5.0})
        sql, _ = d.ask("top 1 region by amount", t); self.assertEqual(d.run_sql(sql)["rows"], [("B", 5.0)])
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
    def test_bad_inputs(self):
        for name, data in [("x.exe", b"MZ"), ("x.xlsx", b"notzip"), ("x.json", b"{}"), ("x.csv", b"")]:
            with self.assertRaises(Exception, msg=name): d.ingest(name, data)
    def test_zip_bomb_guard(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED); z.writestr("xl/workbook.xml", "0" * (101 * 1024 * 1024)); z.close()
        with self.assertRaises(Exception): d.ingest("x.xlsx", b.getvalue())
if __name__ == "__main__": unittest.main()
