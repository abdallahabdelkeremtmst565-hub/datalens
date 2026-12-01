# DataLens

Drop in a CSV, Excel, Word, PDF or JSON file. Browse it as a table, query it with read-only SQL, ask a question in plain English, and see the answer as a chart. One Python file, no pip install, no account, nothing leaves your machine.

![Light mode](docs/01-light-data.svg)

## Why

Most people with a spreadsheet and a question do not want to set up a database, a notebook or a paid AI service. DataLens merges three good ideas into one small tool (see [NOTICE.md](NOTICE.md)):

- **File to table** (markitdown idea): `.csv .tsv .xlsx .docx .pdf .json` all become SQLite tables. Word tables become tables, Word and PDF text becomes a `text` table, every Excel sheet becomes its own table.
- **Browse and SQL** (Datasette idea): search, sort, page, CSV export, and a SQL console that is read-only at the SQLite authorizer level.
- **Ask in English** (Vanna idea): "top 5 product by revenue", "average units by region", "total revenue per month". It shows the SQL it wrote. Rule-based, so it is free, instant and private. It is not an LLM and says so.

Extras: **Joins** (suggests joins between files that share a column), bar/line chart switch, saved questions (kept in your browser only), a column **Profile** view (missing values, distinct counts, min/avg/max) and a **Markdown** view of any table.

## Run

```
python3 datalens.py sample/sales.csv        # Python 3.9+, no dependencies
# open http://127.0.0.1:8765
```

**PDF needs poppler.** PDF text is read with the `pdftotext` program: install it first (`sudo apt install poppler-utils` or `brew install poppler`). Without it PDF uploads give a clear error and everything else works. Everything else is pure standard library. Version: `python3 datalens.py` prints it at start-up and in the `Server` header.

| Variable | Default | Meaning |
|---|---|---|
| `PORT` | 8765 | Port |
| `HOST` | 127.0.0.1 | Bind address. Any other value forces a token |
| `TOKEN` | none | Require `Authorization: Bearer` or `/?token=` (sets a cookie) |
| `MAX_UPLOAD_MB` | 20 | Upload size cap |

## Screenshots

| Ask, dark | SQL, light |
|---|---|
| ![](docs/02-dark-ask.svg) | ![](docs/03-light-sql.svg) |

| Profile, dark | Mobile ask | Mobile dark |
|---|---|---|
| ![](docs/04-dark-profile.svg) | ![](docs/05-mobile-ask.svg) | ![](docs/06-mobile-dark-data.svg) |

Ambiguous questions get a "Check:" note:

![](docs/07-ask-check-note.svg)

Line chart in dark mode:

![](docs/08-dark-line-chart.svg)

The sample data in `sample/sales.csv` is synthetic.

## Security notes

- SQL: one `SELECT`/`WITH` only, enforced by `sqlite3.set_authorizer` (no writes, `ATTACH`, `PRAGMA` or extensions), plus a 5,000 row cap on screen. When a result is cut, the UI says so; Export CSV always exports the full table.
- Uploads: size cap, 100 MB uncompressed cap for Office files, XML with DTD/entities rejected (any encoding). Files are parsed in memory and fed to `pdftotext` through a pipe, so DataLens itself writes no upload to disk. Nothing is executed.
- UI renders all data with `textContent` (no HTML injection), strict CSP (`script-src 'self'; style-src 'self'`, no inline script or style), `nosniff`, `no-store`, frame-deny.
- CSV export prefixes cells starting with `= + - @` to block spreadsheet formula injection.
- Every query runs on its own read-only connection with a time limit (`QUERY_SECONDS`, default 3), so a slow query cannot block others. `zeroblob`/`randomblob`/`load_extension` are denied.
- Host header allow-list (DNS rebinding) and same-origin check on POST; client socket timeout; limits on columns (1000), sheets (50), tables (100).
- Data lives in memory only and is gone when the server stops.

## Using it beyond your own machine

The server speaks plain HTTP. On `127.0.0.1` that is fine. If you bind to another address, a token is required, but the token and your data cross the network unencrypted. Put it behind an HTTPS reverse proxy (Caddy, nginx) or an SSH tunnel, and set `ALLOWED_HOSTS` to the hostname you use.

### Remote instances: what is not there

DataLens is a single-user tool. There is **no rate limiting, no accounts and no per-user isolation**: everyone who has the token sees and can overwrite the same in-memory tables, and one shared token is the only gate. Do not host it as a multi-user service. If you expose it, put it behind a proxy that rate-limits and handles HTTPS.

## Limits

- Files are cut at 200,000 rows, 2,000,000 cells and 1,000 columns, cells at 5,000 characters, and inputs over 50 MB are refused. Every cut shows a yellow warning (nothing is cut silently).
- When a plain-English question is ambiguous (several matching columns, or no match), the answer shows a yellow "Check:" note saying which column it picked. Read the SQL before trusting the number.

- Plain-English questions cover aggregates, grouped counts ("count by region"), top/bottom N, per-month trends and counts. Anything harder: use the SQL tab.
- Scanned PDFs need OCR first. Tables inside PDFs are read as text lines, not as tables.

## Tests

```
python3 test.py        # 37 checks, including an HTTP suite (token, Host/Origin, size limit, hostile input); the xlsx check needs openpyxl only to build its test file
```

Browser smoke test (needs Chrome and `pip install websocket-client`): `python3 e2e_browser.py` drives the real UI under the strict CSP (sort, search, theme, Ask, charts, saved questions, SQL block, Profile, Markdown, upload, drag and drop) and fails on any script or CSP error.

CI (`.github/workflows/ci.yml`) runs the tests on Python 3.9, 3.10 and 3.12 with poppler installed so the PDF tests run there too.

## License

MIT, see [LICENSE](LICENSE). Upstream credits in [NOTICE.md](NOTICE.md).
