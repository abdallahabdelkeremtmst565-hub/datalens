# Data contract

Shared shapes for the files these tools produce and consume. One contract, so a run of one tool can feed
another (or a CI job, or a spreadsheet) without a conversation about formats. Everything here is plain
UTF-8; CSV files follow RFC 4180 with one header row, exactly the columns below, in the order below.

Numbers are always written so the shared number parser (numparse.py) reads them back exactly:
dot decimal mark, no thousands separators, no currency symbols, no underscores. Non-numeric text is
quoted when it contains a comma or quote. Empty cells are empty, never `NULL`, `N/A` or `-`.

## events.csv — product/usage events, one row per event

| column | type | rules |
|---|---|---|
| ts | string | ISO 8601 in UTC with a `Z`: `2026-12-02T01:15:00Z` |
| session_id | string | opaque, stable within one session; no personal data |
| event | string | lower_snake verb: `page_view`, `click`, `signup`, `purchase` |
| path | string | URL path beginning with `/` |
| referrer | string | full URL, or empty when there is none |
| value | number or empty | optional magnitude (price, duration); dot decimal |

Example:
```csv
ts,session_id,event,path,referrer,value
2026-12-02T01:15:00Z,s_8f31,page_view,/pricing,https://example.com/,
2026-12-02T01:15:41Z,s_8f31,signup,/signup/complete,,0
2026-12-02T01:16:02Z,s_8f31,purchase,/checkout/complete,,49.5
```

## findings.csv — review/audit findings, one row per finding

| column | type | rules |
|---|---|---|
| severity | enum | exactly one of `critical`, `high`, `medium`, `low`, `info` |
| code | string | stable machine id, UPPER_SNAKE: `WEAK_PASSWORD_POLICY` |
| message | string | one plain sentence: what was found and where it hurts |
| page | string | path or URL the finding is about |
| fix | string | one actionable sentence; what to change, not just what is wrong |

Example:
```csv
severity,code,message,page,fix
high,SESSION_NO_TIMEOUT,Sessions never expire, so a stolen cookie works forever.,/login,"Set an idle timeout, e.g. 30 minutes."
low,MISSING_LANG,The html element has no lang attribute.,/,"Add lang=""en"" to the html element."
```

## run.json — one JSON object describing one tool run

```json
{
  "tool": "reportkit",
  "version": "0.3.12",
  "date": "2026-12-02T01:20:00Z",
  "input_hash": "sha256:078df144…",
  "rows": { "input": 152340, "output": 152340 },
  "metrics": { "seconds": 3.8, "columns": 14, "warnings": 2 }
}
```

| field | rules |
|---|---|
| tool | the tool's name, lower case |
| version | its `__version__` at run time |
| date | ISO 8601 UTC with `Z` |
| input_hash | `sha256:` + hex digest of the exact input bytes read |
| rows | object with at least `input` and `output` row counts |
| metrics | object of tool-specific numbers (durations, counts); names are lower_snake |

Invariants every producer keeps: `input_hash` covers the bytes before any parsing; `rows.input` is the
row count actually read (after caps, with a metric or warning when capping happened); `metrics` values
are numbers, booleans or short strings, never nested objects. Consumers must ignore fields they do not
know, so tools can add fields without breaking readers.
