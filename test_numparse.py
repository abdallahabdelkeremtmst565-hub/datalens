#!/usr/bin/env python3
"""Tests for numparse.py - run: python3 test_numparse.py  (stdlib unittest, no deps)."""
import unittest
from numparse import (num, num_eu, column_decimal_comma, parse_column, clean, sig_digits,
                      fits_float, ambiguous_comma, decimal_comma_shape, FLOAT_SIG_DIGITS, INT64_MAX)


class TestNum(unittest.TestCase):
    def test_plain(self):
        self.assertEqual(num("123"), 123.0)
        self.assertEqual(num("-12.5"), -12.5)
        self.assertEqual(num("+7"), 7.0)
        self.assertEqual(num("0"), 0.0)
        self.assertEqual(num("-0"), 0.0)
        self.assertEqual(num("  42  "), 42.0)
        self.assertEqual(num("$1,234"), 1234.0)
        self.assertEqual(num("1e3"), 1000.0)
        self.assertEqual(num("-2.5E-2"), -0.025)

    def test_thousands_pattern(self):
        self.assertEqual(num("1,234"), 1234.0)
        self.assertEqual(num("1,234,567"), 1234567.0)
        self.assertEqual(num("12,345"), 12345.0)
        self.assertEqual(num("1,234.56"), 1234.56)
        self.assertEqual(num("-9,999"), -9999.0)

    def test_decimal_comma(self):
        self.assertEqual(num("1,25"), 1.25)
        self.assertEqual(num("0,001"), 0.001)          # 0-padded group: decimal, NOT thousands
        self.assertEqual(num("00,123"), 0.123)
        self.assertEqual(num("1234,56"), 1234.56)      # 4-digit first group: decimal
        self.assertEqual(num("1.234,56"), 1234.56)
        self.assertEqual(num("-0,5"), -0.5)

    def test_malformed_commas_refused(self):
        # A comma that fits no known pattern is malformed; never strip-and-fabricate.
        self.assertIsNone(num("1,2,3"))                # was 123 before: fabricated digits
        self.assertIsNone(num("1,23,456"))
        self.assertIsNone(num("1,,234"))
        self.assertIsNone(num(",5"))
        self.assertIsNone(num("5,"))
        self.assertIsNone(num("1,234,56"))             # group of 2 inside
        self.assertIsNone(num("1.2.3"))
        self.assertIsNone(num("1.234,567,89"))

    def test_not_numbers(self):
        for v in ["", "  ", "abc", "12a", "1_000", "0x10", "inf", "-inf", "nan", "1/2", "12%", "--1"]:
            self.assertIsNone(num(v), v)
        self.assertIsNone(num("1" * 41))               # >40 chars refused
        self.assertEqual(num("1" * 40), float("1" * 40))   # 40 chars OK

    def test_unrepresentable_refused(self):
        self.assertIsNone(num("1e999"))                # inf
        self.assertIsNone(num("-1e999"))               # -inf
        self.assertIsNone(num("1e-999"))               # underflows to 0.0: unrepresentable, not zero
        self.assertIsNone(num("-1e-999"))
        self.assertEqual(num("1e-310"), 1e-310)        # subnormal but nonzero: kept
        self.assertEqual(num("0.000"), 0.0)            # a real zero is kept
        self.assertEqual(num("0,000"), 0.0)

    def test_big_int_is_float(self):
        # num() only promises a faithful float; the 64-bit rule belongs to callers.
        self.assertEqual(num(str(INT64_MAX)), float(INT64_MAX))


class TestNumEu(unittest.TestCase):
    def test_decimal_comma_read(self):
        self.assertEqual(num_eu("1,25"), 1.25)
        self.assertEqual(num_eu("0,001"), 0.001)
        self.assertEqual(num_eu("1,234"), 1.234)       # ambiguous value: decimal comma when the column says so
        self.assertEqual(num_eu("1.234,56"), 1234.56)
        self.assertEqual(num_eu("12.345.678,9"), 12345678.9)
        self.assertEqual(num_eu("-1.234,5"), -1234.5)

    def test_us_shape_stays_us(self):
        self.assertEqual(num_eu("1,234.5"), 1234.5)    # dot after comma: US shape wins even in a comma column
        self.assertEqual(num_eu("1234"), 1234.0)

    def test_malformed_refused(self):
        self.assertIsNone(num_eu("1,2,3"))
        self.assertIsNone(num_eu("1.234.567,89.1"))
        self.assertIsNone(num_eu("abc"))
        self.assertIsNone(num_eu("1e-999"))
        self.assertIsNone(num_eu("1e999"))


class TestColumnDecision(unittest.TestCase):
    def test_decimal_comma_columns(self):
        self.assertTrue(column_decimal_comma(["1,25", "2,5", "3,75"]))
        self.assertTrue(column_decimal_comma(["1.234,56", "2.000,00"]))
        self.assertTrue(column_decimal_comma(["0,001"]))        # 0-padded group: decimal
        self.assertTrue(column_decimal_comma(["1234,56"]))      # 4-digit first group: decimal
        self.assertTrue(column_decimal_comma(["1,234", "0,001"]))  # column evidence disambiguates 1,234

    def test_thousands_columns(self):
        self.assertFalse(column_decimal_comma(["1,234", "2,345", "10,000"]))
        self.assertFalse(column_decimal_comma(["1,234.56", "2,000.00"]))
        self.assertFalse(column_decimal_comma(["1234", "5678"]))     # no commas at all
        self.assertFalse(column_decimal_comma([]))

    def test_parse_column(self):
        vals, dc = parse_column(["1,25", "2,5", ""])
        self.assertTrue(dc)
        self.assertEqual(vals[:2], [1.25, 2.5])
        self.assertIsNone(vals[2])
        vals, dc = parse_column(["1,234", "2,345"])
        self.assertFalse(dc)
        self.assertEqual(vals, [1234.0, 2345.0])
        vals, dc = parse_column(["1,234"], decimal="comma")
        self.assertTrue(dc)
        self.assertEqual(vals, [1.234])
        vals, dc = parse_column(["0,001"], decimal="dot")
        self.assertFalse(dc)
        self.assertEqual(vals, [0.001])
        with self.assertRaises(ValueError):
            parse_column(["1"], decimal="french")


class TestClean(unittest.TestCase):
    def test_canonical_text(self):
        self.assertEqual(clean("1,234"), "1234")
        self.assertEqual(clean("1,234.56"), "1234.56")
        self.assertEqual(clean("1,25"), "1.25")
        self.assertEqual(clean("0,001"), "0.001")
        self.assertEqual(clean("1.234,56"), "1234.56")
        self.assertEqual(clean("$ 12 "), "12")
        self.assertEqual(clean("1234"), "1234")
        self.assertEqual(clean("1,234", decimal_comma=True), "1.234")
        self.assertEqual(clean("1,2,3"), "1,2,3")      # no known pattern: unchanged, never stripped

    def test_round_trip(self):
        for v in ["1,234", "1,25", "0,001", "1.234,56", "1,234.56", "-12.5", "1e3", "42"]:
            self.assertEqual(num(clean(v)), num(v), v)
            self.assertEqual(num_eu(clean(v, True)), num_eu(v), v)


class TestSigDigits(unittest.TestCase):
    def test_counts(self):
        self.assertEqual(sig_digits("1234"), 4)
        self.assertEqual(sig_digits("0.001"), 1)
        self.assertEqual(sig_digits("-0.010"), 2)
        self.assertEqual(sig_digits("1.23456789012345678"), 18)
        self.assertEqual(sig_digits("1e5"), 1)          # exponent digits don't count
        self.assertEqual(sig_digits("0"), 0)
        self.assertEqual(sig_digits("0.000"), 0)

    def test_fits_float(self):
        self.assertEqual(FLOAT_SIG_DIGITS, 15)
        self.assertTrue(fits_float("1.23456789012345"))    # 15
        self.assertFalse(fits_float("1.234567890123456"))  # 16: rounds
        self.assertTrue(fits_float("0.00000000000001"))


class TestAmbiguity(unittest.TestCase):
    def test_ambiguous_comma(self):
        self.assertTrue(ambiguous_comma("1,234"))
        self.assertTrue(ambiguous_comma("-12,345"))
        self.assertFalse(ambiguous_comma("1,234.56"))   # decimal tail: clearly US
        self.assertFalse(ambiguous_comma("1,25"))       # can only be a decimal comma
        self.assertFalse(ambiguous_comma("0,001"))      # 0-padded: only a decimal comma
        self.assertFalse(ambiguous_comma("1234"))

    def test_decimal_comma_shape(self):
        self.assertTrue(decimal_comma_shape("1,25"))
        self.assertTrue(decimal_comma_shape("0,001"))
        self.assertTrue(decimal_comma_shape("1234,56"))
        self.assertFalse(decimal_comma_shape("1,234"))  # could be thousands
        self.assertFalse(decimal_comma_shape("1,234.56"))
        self.assertFalse(decimal_comma_shape("abc"))


class TestCanonicalCopy(unittest.TestCase):
    def test_numparse_is_the_canonical_copy(self):
        # The same numparse.py is vendored into DataLens, ReportKit and DiffSheet. Each repo's CI runs
        # this test and fails if its copy drifts from the canonical file. When the canonical changes,
        # copy it to all three tools and update this digest in all three copies of test_numparse.py.
        import hashlib, pathlib
        digest = hashlib.sha256(pathlib.Path(__file__).with_name("numparse.py").read_bytes()).hexdigest()
        self.assertEqual(digest, "5315fab3ab7b8147cd1857e37936b0527eefa9b85985a292dd6fe875dad0d1a7",
                         "numparse.py drifted from the canonical copy; update all three tools together")


if __name__ == "__main__":
    unittest.main(verbosity=1)
