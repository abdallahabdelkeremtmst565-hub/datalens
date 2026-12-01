#!/usr/bin/env python3
"""numparse - the shared number parser for DataLens, ReportKit and DiffSheet.

One canonical implementation of the locale-aware number rules every tool uses,
vendored VERBATIM into each project (change it in one place, copy to the others,
run every suite):

- Both locales read explicitly: "1,234.56" and "1.234,56" both parse.
- A lone comma is a thousands separator only in a full thousands pattern ("1,234",
  never 0-padded, 3-digit groups); otherwise it is a decimal mark ("1,25", "0,001").
- A comma that fits NEITHER pattern is refused (None), never silently stripped:
  "1,2,3" is malformed, not 123.
- Ambiguous one-comma values like "1,234" follow the COLUMN: column_decimal_comma
  looks at the sibling values and parse_column applies the verdict.
- Values a float cannot hold are refused, not rounded: non-finite results
  ("1e999") and values that underflow to zero ("1e-999") return None.
  The 64-bit-integer and 15-significant-digit rules are the caller's job
  (see sig_digits); num() only promises a faithful float.

Standard library only.
"""
import math, re

__version__ = "1.0.0"

FLOAT_SIG_DIGITS = 15         # a float holds at most this many significant digits exactly
INT64_MAX = 9223372036854775807

THOUSANDS_RE = re.compile(r"[+-]?[1-9]\d{0,2}(,\d{3})+(\.\d+)?")   # fullmatch: 1,234 / 1,234.56 (never 0,123)
DECIMAL_COMMA_RE = re.compile(r"[+-]?\d+,\d+")                     # fullmatch: 1,25 / 0,001
AMBIGUOUS_COMMA_RE = re.compile(r"[+-]?[1-9]\d{0,2}(,\d{3})+")     # fullmatch: 1,234 with no decimal tail: thousands or decimal, the locale decides
NON_DIGIT_RE = re.compile(r"\D")
NONZERO_RE = re.compile(r"[1-9]")


def ambiguous_comma(s):
    """True for values like 1,234 that read as 1234 (dot locale) or 1.234 (comma locale): warn, never guess quietly."""
    return bool(AMBIGUOUS_COMMA_RE.fullmatch(str(s).strip()))


def decimal_comma_shape(s):
    """True for values like 1,25 or 0,001 whose comma can only be a decimal mark (never a valid thousands group)."""
    s = str(s).strip()
    return bool(DECIMAL_COMMA_RE.fullmatch(s)) and not bool(re.fullmatch(r"[+-]?[1-9]\d{0,2},\d{3}", s))


def num(v):
    """Parse a typed number, US-leaning on ambiguity. None when the text is not a faithful float."""
    s = str(v).replace("$", "").strip()
    if not s or "_" in s or len(s) > 40: return None
    if "," in s:
        if "." in s and s.rindex(",") > s.rindex("."): s = s.replace(".", "").replace(",", ".")   # 1.234,56
        elif THOUSANDS_RE.fullmatch(s): s = s.replace(",", "")                                    # 1,234 / 1,234.5
        elif DECIMAL_COMMA_RE.fullmatch(s): s = s.replace(",", ".")                               # 1,25 / 0,001
        else: return None   # a comma that fits no known pattern ("1,2,3"): refuse, never strip-and-fabricate
    try: x = float(s)
    except ValueError: return None
    if not math.isfinite(x): return None
    if x == 0.0 and NONZERO_RE.search(s.lower().split("e")[0]): return None   # underflowed to 0.0: unrepresentable, not zero
    return x


def num_eu(v):
    """num() with every comma read as a decimal mark: used when the column's locale is decimal-comma."""
    s = str(v).replace("$", "").strip()
    if not s or "_" in s or len(s) > 40: return None
    if "," in s:
        if "." in s and s.rindex(".") > s.rindex(","): s = s.replace(",", "")   # a US-shaped value stays US
        else: s = s.replace(".", "").replace(",", ".")   # 0,001 / 1,25 / 1.234,56 (malformed tails fail at float())
    try: x = float(s)
    except ValueError: return None
    if not math.isfinite(x): return None
    if x == 0.0 and NONZERO_RE.search(s.lower().split("e")[0]): return None
    return x


def column_decimal_comma(vals):
    """True when a column reads its commas as decimal marks: a value has both separators with the comma last (1.234,56),
    or a comma group that cannot be a thousands group (1,25, 1234,56, 0,001: thousands groups are 3 digits and never 0-padded).
    Ambiguous values like 1,234 follow the column."""
    for v in vals:
        s = str(v).strip()
        if "," not in s: continue
        if "." in s and s.rindex(",") > s.rindex("."): return True
        if DECIMAL_COMMA_RE.fullmatch(s) and not re.fullmatch(r"[+-]?[1-9]\d{0,2},\d{3}", s): return True
    return False


def parse_column(vals, decimal="auto"):
    """Parse a whole column under one locale decision.
    decimal: "auto" (decide from the column), "comma" (force decimal-comma), "dot" (force num()).
    Returns (parsed, decimal_comma_used): one entry per value, None for blanks and unparseable text."""
    if decimal not in ("auto", "comma", "dot"): raise ValueError(f"unknown decimal mode {decimal!r}")
    dc = decimal == "comma" or (decimal != "dot" and column_decimal_comma(v for v in vals if str(v).strip() != ""))
    f = num_eu if dc else num
    return [f(v) if str(v).strip() != "" else None for v in vals], dc


def clean(v, decimal_comma=False):
    """Canonicalize a typed number to the exact text num()/num_eu() parses (so int()/float() reproduce it).
    With decimal_comma=True every comma is a decimal mark. A value that fits no known pattern is returned unchanged."""
    s = str(v).replace("$", "").strip()
    if "," not in s: return s
    if decimal_comma:
        if "." in s and s.rindex(".") > s.rindex(","): return s.replace(",", "")   # US shape stays US (matches num_eu)
        return s.replace(".", "").replace(",", ".")
    if "." in s and s.rindex(",") > s.rindex("."): return s.replace(".", "").replace(",", ".")
    if THOUSANDS_RE.fullmatch(s): return s.replace(",", "")
    if DECIMAL_COMMA_RE.fullmatch(s): return s.replace(",", ".")
    return s


def sig_digits(s):
    """Significant digits in a cleaned numeric string (mantissa only, leading zeros ignored).
    Compare with FLOAT_SIG_DIGITS for the 15-digit rule."""
    return len(NON_DIGIT_RE.sub("", str(s).lower().split("e")[0]).lstrip("0"))


def fits_float(s):
    """True when a float keeps every significant digit of this cleaned numeric string."""
    return sig_digits(s) <= FLOAT_SIG_DIGITS


if __name__ == "__main__":
    import sys
    for v in sys.argv[1:]:
        print(f"{v!r}: num={num(v)!r} num_eu={num_eu(v)!r} clean={clean(v)!r} sig_digits={sig_digits(clean(v))}")
