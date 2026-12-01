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

# Every digit class is re.ASCII: JavaScript \d is ASCII-only, Python's matches Arabic-Indic and other
# Unicode digits, and the browser copy must reach the same verdict on the same bytes.
THOUSANDS_RE = re.compile(r"[+-]?[1-9]\d{0,2}(,\d{3})+(\.\d+)?", re.ASCII)   # fullmatch: 1,234 / 1,234.56 (never 0,123)
EU_RE = re.compile(r"[+-]?[1-9]\d{0,2}(\.\d{3})+,\d+", re.ASCII)              # fullmatch: 1.234,56 / 12.345.678,9 (dots are valid 3-digit groups)
DECIMAL_COMMA_RE = re.compile(r"[+-]?\d+,\d+", re.ASCII)                     # fullmatch: 1,25 / 0,001
AMBIGUOUS_COMMA_RE = re.compile(r"[+-]?[1-9]\d{0,2}(,\d{3})+", re.ASCII)     # fullmatch: 1,234 with no decimal tail: thousands or decimal, the locale decides
TWO_GROUP_RE = re.compile(r"[+-]?[1-9]\d{0,2},\d{3}", re.ASCII)              # fullmatch: exactly one 3-digit comma group (1,234)
NON_DIGIT_RE = re.compile(r"\D", re.ASCII)
NONZERO_RE = re.compile(r"[1-9]")
EXP_RE = re.compile(r"[+-]?\d+", re.ASCII)                                   # fullmatch: a clean exponent tail
FINAL_RE = re.compile(r"[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?", re.ASCII)   # fullmatch: the anchored ASCII contract the browser copy validates before parsing


_WS = " \t\n\x0b\x0c\r\xa0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u2028\u2029\u202f\u205f\u3000\ufeff"
def _trim(s):
    """Exactly the characters JavaScript's String.prototype.trim() removes. Python's str.strip()
    also strips \x1c-\x1f and \x85, which JS keeps - that gap breaks py/JS parity in DiffSheet."""
    return s.strip(_WS)

def ambiguous_comma(s):
    """True for values like 1,234 that read as 1234 (dot locale) or 1.234 (comma locale): warn, never guess quietly."""
    return bool(AMBIGUOUS_COMMA_RE.fullmatch(_trim(str(s))))


def decimal_comma_shape(s):
    """True for values like 1,25 or 0,001 whose comma can only be a decimal mark (never a valid thousands group)."""
    s = _trim(str(s))
    return bool(DECIMAL_COMMA_RE.fullmatch(s)) and not bool(TWO_GROUP_RE.fullmatch(s))


def num(v):
    """Parse a typed number, US-leaning on ambiguity. None when the text is not a faithful float."""
    s = _trim(str(v).replace("$", ""))
    if not s or "_" in s or len(s) > 40: return None
    mant, exp = s, ""
    if "e" in s.lower():
        head, _, tail = s.lower().partition("e")
        if not EXP_RE.fullmatch(tail): return None   # one clean exponent marker or none
        mant, exp = head, "e" + tail
    if "," in mant:
        if "." in mant and mant.rindex(",") > mant.rindex("."):   # 1.234,56: the dots must be valid 3-digit groups, never stripped blind
            if not EU_RE.fullmatch(mant): return None
            mant = mant.replace(".", "").replace(",", ".")
        elif THOUSANDS_RE.fullmatch(mant): mant = mant.replace(",", "")                                    # 1,234 / 1,234.5
        elif DECIMAL_COMMA_RE.fullmatch(mant): mant = mant.replace(",", ".")                               # 1,25 / 0,001
        else: return None   # a comma that fits no known pattern ("1,2,3"): refuse, never strip-and-fabricate
    if not FINAL_RE.fullmatch(mant + exp): return None   # interior whitespace, Unicode digits and stray markers never reach float()
    try: x = float(mant + exp)
    except ValueError: return None
    if not math.isfinite(x): return None
    if x == 0.0 and NONZERO_RE.search(mant): return None   # underflowed to 0.0: unrepresentable, not zero
    return x


def num_eu(v):
    """num() with every comma read as a decimal mark: used when the column's locale is decimal-comma."""
    s = _trim(str(v).replace("$", ""))
    if not s or "_" in s or len(s) > 40: return None
    mant, exp = s, ""
    if "e" in s.lower():
        head, _, tail = s.lower().partition("e")
        if not EXP_RE.fullmatch(tail): return None   # one clean exponent marker or none
        mant, exp = head, "e" + tail
    if "," in mant:
        if "." in mant and mant.rindex(".") > mant.rindex(","):   # a US-shaped value stays US, but only with valid thousands groups
            if not THOUSANDS_RE.fullmatch(mant): return None
            mant = mant.replace(",", "")
        elif "." in mant:   # 1.234,56: the dots must be valid 3-digit groups, never stripped blind
            if not EU_RE.fullmatch(mant): return None
            mant = mant.replace(".", "").replace(",", ".")
        else:   # 0,001 / 1,25: exactly one comma with digits on both sides is a decimal mark
            if not DECIMAL_COMMA_RE.fullmatch(mant): return None
            mant = mant.replace(",", ".")
    if not FINAL_RE.fullmatch(mant + exp): return None   # interior whitespace, Unicode digits and stray markers never reach float()
    try: x = float(mant + exp)
    except ValueError: return None
    if not math.isfinite(x): return None
    if x == 0.0 and NONZERO_RE.search(mant): return None   # underflowed to 0.0: unrepresentable, not zero
    return x


def column_decimal_comma(vals):
    """True when a column reads its commas as decimal marks: a value has both separators with the comma last (1.234,56),
    or a comma group that cannot be a thousands group (1,25, 1234,56, 0,001: thousands groups are 3 digits and never 0-padded).
    Ambiguous values like 1,234 follow the column."""
    for v in vals:
        s = _trim(str(v))
        if "," not in s: continue
        if "." in s and s.rindex(",") > s.rindex("."): return True
        if DECIMAL_COMMA_RE.fullmatch(s) and not TWO_GROUP_RE.fullmatch(s): return True
    return False


def parse_column(vals, decimal="auto"):
    """Parse a whole column under one locale decision.
    decimal: "auto" (decide from the column), "comma" (force decimal-comma), "dot" (force num()).
    Returns (parsed, decimal_comma_used): one entry per value, None for blanks and unparseable text."""
    if decimal not in ("auto", "comma", "dot"): raise ValueError(f"unknown decimal mode {decimal!r}")
    dc = decimal == "comma" or (decimal != "dot" and column_decimal_comma(v for v in vals if _trim(str(v)) != ""))
    f = num_eu if dc else num
    return [f(v) if _trim(str(v)) != "" else None for v in vals], dc


def clean(v, decimal_comma=False):
    """Canonicalize a typed number to the exact text num()/num_eu() parses (so int()/float() reproduce it).
    With decimal_comma=True every comma is a decimal mark. A value that fits no known pattern is returned unchanged."""
    s = _trim(str(v).replace("$", ""))
    if "," not in s: return s
    mant, exp = s, ""
    if "e" in s.lower():
        head, _, tail = s.lower().partition("e")
        if not EXP_RE.fullmatch(tail): return s   # no clean exponent: leave the text untouched
        mant, exp = head, "e" + tail
    if decimal_comma:
        if "." in mant and mant.rindex(".") > mant.rindex(","): return mant.replace(",", "") + exp if THOUSANDS_RE.fullmatch(mant) else s   # US shape stays US (matches num_eu)
        if "." in mant and not EU_RE.fullmatch(mant): return s
        return mant.replace(".", "").replace(",", ".") + exp if ("." in mant or DECIMAL_COMMA_RE.fullmatch(mant)) else s
    if "." in mant and mant.rindex(",") > mant.rindex("."): return mant.replace(".", "").replace(",", ".") + exp if EU_RE.fullmatch(mant) else s
    if THOUSANDS_RE.fullmatch(mant): return mant.replace(",", "") + exp
    if DECIMAL_COMMA_RE.fullmatch(mant): return mant.replace(",", ".") + exp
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
