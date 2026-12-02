"""DataLens harder tier: DSUM/DAVG against an exact Fraction oracle, aggregate invariants,
INTEGER round-trips through SQLite, and a large-ingest performance budget. Seeded, stdlib only.

The oracle reads the STORED values back with a plain SELECT and sums them with exact rational
arithmetic, so it is independent of DSUM's decimal machinery: any rounding, truncation or
fabrication inside DSUM/DAVG shows up as a divergence.
"""
import csv, io, random, time, unittest
from decimal import Decimal
from fractions import Fraction

import datalens as d

SEED = 20261202


def reset():
    d.META.clear()
    for (n,) in d.DB.execute("select name from sqlite_master where type='table'").fetchall():
        d.DB.execute(f'drop table "{n}"')


def csv_bytes(rows):
    b = io.StringIO()
    w = csv.writer(b, lineterminator="\n")
    for r in rows: w.writerow(r)
    return b.getvalue().encode()


def ingest_vals(vals, name="t.csv"):
    t = d.ingest(name, csv_bytes([["v"]] + [[v] for v in vals]))[0]
    return t, [r[0] for r in d.run_sql(f'SELECT "v" FROM {t}', limit=300000)["rows"]]


def exact_sum(stored):
    return sum((Fraction(Decimal(str(v))) for v in stored), Fraction(0))


def as_fraction(got):
    return Fraction(Decimal(str(got)))


class TestDsumDavgOracle(unittest.TestCase):
    def test_fuzz_nul_csv_and_bad_part_read(self):
        with self.assertRaises(ValueError): d.convert("o.csv", b"\x00")   # NUL hit the dialect peek, not the guarded main loop
        import io as _io, zipfile as _zf
        b = _io.BytesIO()
        with _zf.ZipFile(b, "w") as z: z.writestr("xl/sharedStrings.xml", "<sst/>")
        raw = bytearray(b.getvalue()); i = raw.find(b"xl/sharedStrings.xml")
        raw[i:i+4] = b"xl/x"   # local header name differs from the central directory
        with self.assertRaises(ValueError): d.convert("o.xlsx", bytes(raw))   # BadZipFile from the part READ, normalized
        b = _io.BytesIO()
        with _zf.ZipFile(b, "w", _zf.ZIP_BZIP2) as z: z.writestr("word/document.xml", "<w:document xmlns:w='x'><w:body/></w:document>" * 20)
        raw = bytearray(b.getvalue()); raw[70] ^= 0xFF   # smash the compressed payload: the decompressor fails mid-part
        with self.assertRaises(ValueError): d.convert("o.docx", bytes(raw))   # OSError from the decompressor, normalized
    def setUp(self): reset()

    def _mixed_values(self, n, rng):
        vals = []
        for _ in range(n):
            kind = rng.randrange(4)
            if kind == 0: vals.append(str(rng.randrange(-10**6, 10**6)))
            elif kind == 1: vals.append(f"{rng.randrange(-10**9, 10**9)}.{rng.randrange(0, 10**4):04d}")
            elif kind == 2: vals.append(str(rng.randrange(10**15, 10**18)))   # past float-exact integers
            else: vals.append(f"0.{rng.randrange(1, 10**9):09d}")
        return vals

    def test_dsum_matches_exact_oracle(self):
        vals = self._mixed_values(2000, random.Random(SEED))
        t, stored = ingest_vals(vals)
        got = d.run_sql(f'SELECT DSUM("v") FROM {t}')["rows"][0][0]
        self.assertEqual(as_fraction(got), exact_sum(stored), "DSUM must equal the exact sum of the stored values")

    def test_davg_matches_exact_oracle(self):
        vals = self._mixed_values(2000, random.Random(SEED + 1))
        t, stored = ingest_vals(vals)
        got = d.run_sql(f'SELECT DAVG("v") FROM {t}')["rows"][0][0]
        want = exact_sum(stored) / len(stored)
        diff = abs(as_fraction(got) - want)
        self.assertLessEqual(diff, max(Fraction(1), abs(want)) * Fraction(1, 10**35),
                             "DAVG rounds far past float precision but never at 28 digits")
        # and it must beat plain float AVG on money-style decimals
        t2, _ = ingest_vals(["0.1", "0.2"], name="m.csv")
        self.assertEqual(d.run_sql(f'SELECT DAVG("v") FROM {t2}')["rows"][0][0], 0.15)

    def test_dsum_order_invariance(self):
        vals = self._mixed_values(1500, random.Random(SEED + 2))
        t1, _ = ingest_vals(vals, name="a.csv")
        shuffled = vals[:]
        random.Random(SEED + 3).shuffle(shuffled)
        t2, _ = ingest_vals(shuffled, name="b.csv")
        r1 = d.run_sql(f'SELECT DSUM("v") FROM {t1}')["rows"][0][0]
        r2 = d.run_sql(f'SELECT DSUM("v") FROM {t2}')["rows"][0][0]
        self.assertEqual(str(r1), str(r2), "DSUM must not depend on row order")

    def test_dsum_additivity(self):
        vals = self._mixed_values(1500, random.Random(SEED + 4))
        half = len(vals) // 2
        tall, _ = ingest_vals(vals, name="tall.csv")
        t1, _ = ingest_vals(vals[:half], name="h1.csv")
        t2, _ = ingest_vals(vals[half:], name="h2.csv")
        total = as_fraction(d.run_sql(f'SELECT DSUM("v") FROM {tall}')["rows"][0][0])
        parts = as_fraction(d.run_sql(f'SELECT DSUM("v") FROM {t1}')["rows"][0][0]) + \
                as_fraction(d.run_sql(f'SELECT DSUM("v") FROM {t2}')["rows"][0][0])
        self.assertEqual(total, parts, "DSUM(A + B) must equal DSUM(A) + DSUM(B) exactly")

    def test_dsum_groupby_matches_oracle_per_group(self):
        rng = random.Random(SEED + 5)
        rows = [["g" + str(i % 7), v] for i, v in enumerate(self._mixed_values(1400, rng))]
        t = d.ingest("g.csv", csv_bytes([["g", "v"]] + rows))[0]
        got = dict(d.run_sql(f'SELECT "g", DSUM("v") FROM {t} GROUP BY "g"')["rows"])
        stored = [r for r in d.run_sql(f'SELECT "g", "v" FROM {t}', limit=300000)["rows"]]
        want = {}
        for g, v in stored: want[g] = want.get(g, Fraction(0)) + Fraction(Decimal(str(v)))
        self.assertEqual(set(got), set(want))
        for g in want: self.assertEqual(as_fraction(got[g]), want[g], f"group {g}")


class TestIntegerRoundTrip(unittest.TestCase):
    def setUp(self): reset()

    def test_int64_round_trip_within_contract(self):
        # INTEGER columns hold exact 64-bit values of at most 15 significant digits
        rng = random.Random(SEED + 6)
        vals = [rng.randrange(-10**15, 10**15) for _ in range(300)] + [7, -999999999999999, 999999999999999]
        t = d.ingest("i2.csv", csv_bytes([["v"]] + [[str(v)] for v in vals]))[0]
        back = [r[0] for r in d.run_sql(f'SELECT "v" FROM {t}')["rows"]]
        self.assertEqual(sorted(back), sorted(vals), "in-contract integers must come back exactly")

    def test_beyond_contract_digits_preserved_as_text(self):
        # more than 15 significant digits: the column stays TEXT so no digit is ever rounded away
        vals = [2**62, -2**62, 9223372036854775807, -9223372036854775808, 1234567890123456789]
        t = d.ingest("i.csv", csv_bytes([["v"]] + [[str(v)] for v in vals]))[0]
        self.assertEqual(d.META[t]["cols"][0]["type"], "TEXT")
        back = [r[0] for r in d.run_sql(f'SELECT "v" FROM {t}')["rows"]]
        self.assertEqual(sorted(back), sorted(str(v) for v in vals), "every digit must survive, as text")
        # and DSUM still adds a digit-TEXT column exactly, returning text past 64 bits
        got = d.run_sql(f'SELECT DSUM("v") FROM {t}')["rows"][0][0]
        self.assertEqual(as_fraction(got), Fraction(sum(vals)))


class TestIngestPerformance(unittest.TestCase):
    def test_200k_row_ingest_budget(self):
        reset()
        rng = random.Random(SEED + 7)
        rows = [["id", "city", "amount", "qty"]] + \
               [[str(i), "c" + str(i % 100), f"{i % 9000}.{i % 100:02d}", str(i % 40)] for i in range(200000)]
        t0 = time.monotonic()
        t = d.ingest("big.csv", csv_bytes(rows))[0]
        el = time.monotonic() - t0
        self.assertEqual(d.run_sql(f"SELECT COUNT(*) FROM {t}")["rows"][0][0], 200000)
        self.assertLess(el, 60, f"200k-row ingest took {el:.1f}s (budget 60s)")
        print(f"\n200k-row ingest: {el:.2f}s")


if __name__ == "__main__":
    unittest.main(verbosity=1)
