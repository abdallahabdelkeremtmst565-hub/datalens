#!/usr/bin/env python3
"""Differential and property tests for numparse.py: an independent oracle parser (hand-written scanner,
exact Fraction math, no regexes) plus randomized and systematic corpora. Run: python3 test_numparse_diff.py
Vendored into DataLens, ReportKit and DiffSheet next to numparse.py. Stdlib only."""
import math, random, sys, unittest
from fractions import Fraction
from numparse import num, num_eu, _trim, clean, column_decimal_comma, parse_column


def _ad(g):
    r"""ASCII digits only: Python str.isdigit() accepts Arabic-Indic digits, the parsers (and JS \d) refuse them."""
    return g.isascii() and g.isdigit()


def oracle(v, eu=False):
    """Independent reference for num()/num_eu(): same spec, different strategy. Positional separator rules
    instead of a pattern catalog, Fraction instead of float(). Returns the float num() should return, or None."""
    s = _trim(str(v).replace("$", ""))   # JS-trim semantics, same as numparse (str.strip would also strip \x1c-\x1f)
    if not s or "_" in s or len(s) > 40: return None
    if s[:1] in "+-": sign, s = s[0], s[1:]
    else: sign = ""
    if not s: return None
    mant, has_e, exp = s.lower().partition("e")
    if has_e:
        e = exp.lstrip("+-")
        if not _ad(e): return None
        try: e10 = int(exp)
        except ValueError: return None
    else: e10 = 0
    dots = mant.count("."); commas = mant.count(",")
    if not mant or any(c not in "0123456789.," for c in mant): return None
    if not mant.replace(",", "").replace(".", ""): return None   # separators only: "," "." ",."
    # Both separators: the LAST one is the decimal mark; the other must form valid 3-digit groups. Same rule in both modes.
    if dots and commas:
        if mant.rindex(",") > mant.rindex("."):   # EU: dot groups, comma decimal
            body, _, tail = mant.rpartition(",")
            groups = body.split(".")
            if not _ad(tail) or not all(_ad(g) for g in groups): return None
            if not (all(len(g) == 3 for g in groups[1:]) and 1 <= len(groups[0]) <= 3 and groups[0][0] != "0"): return None
            digits = "".join(groups) + "." + tail
        else:   # US: comma groups, dot decimal
            body, _, tail = mant.rpartition(".")
            groups = body.split(",")
            if not _ad(tail) or not all(_ad(g) for g in groups): return None
            if not (all(len(g) == 3 for g in groups[1:]) and 1 <= len(groups[0]) <= 3 and groups[0][0] != "0"): return None
            digits = "".join(groups) + "." + tail
    elif commas:
        groups = mant.split(",")
        thousands = len(groups) >= 2 and all(_ad(g) for g in groups) and all(len(g) == 3 for g in groups[1:]) and 1 <= len(groups[0]) <= 3 and groups[0][0] != "0"
        if not eu and thousands: digits = "".join(groups)
        elif len(groups) == 2 and all(_ad(g) for g in groups): digits = groups[0] + "." + groups[1]   # one comma: a decimal mark
        else: return None   # several commas that are not valid groups: refuse, never strip-and-fabricate
    elif dots > 1: return None
    else: digits = mant
    parts = digits.split(".")
    if len(parts) > 2 or not all(_ad(p) or p == "" for p in parts) or (parts[0] == "" and parts[-1] == ""): return None
    try:
        fr = Fraction(int(parts[0] or 0)) + (Fraction(int(parts[1]), 10 ** len(parts[1])) if len(parts) == 2 and parts[1] else 0)
        if sign == "-": fr = -fr
        if e10 >= 0: fr *= 10 ** e10
        else: fr /= 10 ** (-e10)
        x = float(fr)
    except (ValueError, OverflowError): return None   # certain overflow: num() refuses non-finite
    if not math.isfinite(x): return None
    if x == 0.0 and fr != 0: return None
    return x


def corpus(seed):
    """Random numeric-looking strings across every shape: groups, separators, exponents, signs, junk."""
    rng = random.Random(seed)
    out = []
    for _ in range(20000):
        kind = rng.randrange(10)
        n = lambda a=1, b=4: "".join(rng.choice("0123456789") for _ in range(rng.randint(a, b)))
        if kind == 0: s = n()
        elif kind == 1: s = n() + "." + n(1, 6)
        elif kind == 2: s = ",".join([n(1, 3)] + [n(3, 3) for _ in range(rng.randint(1, 3))])
        elif kind == 3: s = n() + "," + n(1, 4)                       # ambiguous / decimal-comma shapes
        elif kind == 4: s = n() + "." + n(3, 3) + "," + n(1, 3)       # EU full shape
        elif kind == 5: s = n() + "," + n(3, 3) + "." + n(1, 3)       # US full shape
        elif kind == 6: s = n() + "e" + rng.choice("+-") + str(rng.randint(0, 1100))
        elif kind == 7: s = rng.choice(["1,2,3", ",5", "5,", "1,,2", "0,001", "00,12", "1.2.3", "1.234,567,89", "1 2", "1_2", "abc", "", "$" + n(), n(1, 2) + ",," + n(1, 2),
            "\u0661\u0662\u0663", "\u0661,\u0662\u0663", "\uff11\uff12", ",\t.29", ". 976,2$76", "1, 234", "5 e3", "1,234e2", "1e\u0662"])
        elif kind == 8: s = "0," + n(3, 3)                            # 0-padded comma group
        else: s = n(1, 45)                                            # long digit strings (40-char guard)
        if rng.randrange(4) == 0: s = rng.choice("+-") + s
        if rng.randrange(4) == 0:   # wrapped in whitespace JS trim removes - or separators only Python strip() removes (\x1c-\x1f, \x85)
            w = rng.choice([" ", "\t", "\r\n", "\x0b", "\xa0", "\u2003", "\x1c", "\x1d", "\x1e", "\x1f", "\x85"])
            s = w + s + rng.choice(["", w])
        out.append(s)
    return out


class TestDifferential(unittest.TestCase):
    def test_against_oracle_systematic(self):
        vals = ["0", "0.0", "-0", "1", "-1", "+1", "1.5", "1,5", "1,234", "12,345", "123,456", "1,234,567",
                "1,234.56", "1.234,56", "12.345.678,90", "1,234,567.89", "0,001", "0.001", "1,25", "1234,56",
                "1e3", "1E+3", "1e-3", "-1.5e10", "1e-999", "1e999", "9" * 40, "1" * 41, "$1,234.56", " 7 ",
                "1,2,3", ",5", "5,", "1,,2", "1.2.3", "1,23,456", "0,12,34", "abc", "", "  ", "1_000", "inf", "nan", "1e", "e5", "1,234e2", "0,001e-2"]
        for v in vals:
            self.assertEqual(num(v), oracle(v, False), f"num({v!r})")
            self.assertEqual(num_eu(v), oracle(v, True), f"num_eu({v!r})")

    def test_against_oracle_random(self):
        for v in corpus(20261202):
            self.assertEqual(num(v), oracle(v, False), f"num({v!r})")
            self.assertEqual(num_eu(v), oracle(v, True), f"num_eu({v!r})")

    def test_invariants(self):
        for v in corpus(7) + ["0,001", "1,234", "1e-999", "9" * 39]:
            for f in (num, num_eu):
                x = f(v)
                if x is None: continue
                self.assertTrue(math.isfinite(x), v)
                mantissa = str(v).replace("$", "").strip().lower().split("e")[0]
                if any(c in "123456789" for c in mantissa): self.assertNotEqual(x, 0.0, f"{f.__name__}({v!r}) underflowed to zero")
            x = num(v)
            if x is not None:
                self.assertEqual(num(clean(v)), x, f"clean round-trip: {v!r}")
                self.assertEqual(num(clean(v, True)), num_eu(v) if num_eu(clean(v, True)) is not None else num(clean(v, True)), v)

    def test_parse_column_matches_column_decision(self):
        rng = random.Random(99)
        for _ in range(300):
            vals = [rng.choice(["1,25", "0,001", "1,234", "2,345", "10", "1.5", "abc", "", "1.234,56"]) for _ in range(rng.randint(1, 8))]
            parsed, dc = parse_column(vals)
            expect_dc = column_decimal_comma([v for v in vals if str(v).strip()])
            self.assertEqual(dc, expect_dc)
            f = num_eu if dc else num
            for v, p in zip(vals, parsed):
                self.assertEqual(p, f(v) if str(v).strip() else None, (vals, v))


class TestPerformance(unittest.TestCase):
    def test_parse_budget(self):
        import time
        vals = corpus(3) * 5   # 100k values
        t0 = time.time()
        for v in vals: num(v); num_eu(v)
        dt = time.time() - t0   # 200k parses
        self.assertLess(dt, 30, f"200k parses took {dt:.1f}s (budget 30s; local ~0.5s)")


if __name__ == "__main__":
    unittest.main(verbosity=1)
