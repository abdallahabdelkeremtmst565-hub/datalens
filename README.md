# DataLens

Drop in a CSV, Excel, Word, PDF or JSON file. Browse it as a table, query it with read-only SQL, ask a question in plain English, and see the answer as a chart. Two Python files (`datalens.py` + the shared `numparse.py` number parser), no pip install, no account, nothing leaves your machine. (PDF text is read with `pdftotext` from poppler - install it first, see below.)

![Light mode](docs/01-light-data.svg)

## Why

Most people with a spreadsheet and a question do not want to set up a database, a notebook or a paid AI service. DataLens merges three good ideas into one small tool (see [NOTICE.md](NOTICE.md)):

- **File to table** (markitdown idea): `.csv .tsv .xlsx .docx .pdf .json` all become SQLite tables. Word tables become tables, Word and PDF text becomes a `text` table, every Excel sheet becomes its own table, and Excel date cells become ISO dates (not serial numbers).
- **Browse and SQL** (Datasette idea): search, sort, page, CSV export, and a SQL console that is read-only at the SQLite authorizer level.
- **Ask in English** (Vanna idea): "top 5 product by total revenue", "average units by region", "total revenue per month". It shows the SQL it wrote. If you do not say total, average or count, it asks which you mean instead of guessing (one click). Rule-based, so it is free, instant and private. It is not an LLM and says so. Matching words to columns is heuristic; the matched columns and the generated SQL are always shown, so check them before trusting an answer.

Extras: **Joins** (suggests joins between files that share a column; generated placeholder columns like col_1 are never treated as join keys), bar/line chart switch, saved questions (kept in your browser only), a column **Profile** view (missing values, distinct counts, min/avg/max) and a **Markdown** view of any table.

Headers in any alphabet are kept as written (Arabic, accented Latin, CJK...). If the first row looks like data rather than column names (a summary tab such as `Total,5000`), it is kept as data and the columns are named col_1, col_2, ... with a note saying so.

## Run

```
python3 datalens.py sample/sales.csv        # Python 3.10+, no dependencies
python3 datalens.py sample/sales.csv sample/regions.csv   # two files: the Joins tab links them on region
# open http://127.0.0.1:8765
```

**PDF needs poppler.** PDF text is read with the `pdftotext` program: install it first (`sudo apt install poppler-utils` or `brew install poppler`). Without it PDF uploads give a clear error and everything else works. Everything else is pure standard library. Version: `python3 datalens.py` prints it at start-up and in the `Server` header.

| Variable | Default | Meaning |
|---|---|---|
| `PORT` | 8765 | Port |
| `HOST` | 127.0.0.1 | Bind address. A non-loopback address is REFUSED unless it has a token and `BEHIND_PROXY=1` acknowledging the HTTPS proxy. A generated token is written to `.datalens-token` (0600 permissions), never printed |
| `TOKEN` | none | Require `Authorization: Bearer` on every request (no cookie is set for Bearer - send the header each time) or the login form (which sets a session cookie). A `TOKEN` you set yourself must be at least 16 characters with real variety - short or repeated-pattern tokens are refused at startup. The refusal is a heuristic screen for predictable shapes (runs like `0123`, alternating sequences like `a1b2c3d4`, common words, and letter-for-digit substitutions like `p4ssw0rd`), not a strength guarantee - use a generated random token |
| `ALLOW_URL_TOKEN` | off | Set to `1` to allow one-time `/?token=` links (they set a session cookie and redirect to `/`). Prefer the login form or `Authorization: Bearer`: a `?token=` URL can reach proxy and access logs and sits in browser history, which is why it is off by default |
| `MAX_UPLOAD_MB` | 20 | Upload size cap |

## Screenshots

| Ask, dark | SQL, light |
|---|---|
| ![](docs/02-dark-ask.svg) | ![](docs/03-light-sql.svg) |

| Profile, dark | Mobile ask | Mobile dark |
|---|---|---|
| ![](docs/04-dark-profile.svg) | ![](docs/05-mobile-ask.svg) | ![](docs/06-mobile-dark-data.svg) |

If you do not say total, average or count, it asks first:

![](docs/07-ask-check-note.svg)

Line chart in dark mode:

![](docs/08-dark-line-chart.svg)

The sample data in `sample/sales.csv` is synthetic.

## Security notes

- SQL: one `SELECT`/`WITH` only, enforced by `sqlite3.set_authorizer` (no writes, `ATTACH`, `PRAGMA` or extensions), plus a 5,000 row cap on screen. When a result is cut, the UI says so; Export CSV always exports the full table.
- Uploads: size cap enforced on the declared Content-Length and on the bytes actually read, 200 MB total / 50 MB per-part uncompressed caps for Office files (plus 5,000 parts and a 100:1 compression-ratio cap), XML with DTD/entities rejected (any encoding). Files are parsed in memory and fed to `pdftotext` through a pipe, so DataLens itself writes no upload to disk. Nothing is executed.
- UI renders all data with `textContent` (no HTML injection), strict CSP (`script-src 'self'; style-src 'self'`, no inline script or style), `nosniff`, `no-store`, frame-deny.
- CSV export prefixes cells starting with `= + - @` to block spreadsheet formula injection.
- Every query runs on its own read-only connection with a time limit (`QUERY_SECONDS`, default 3), so a slow query cannot block others. `zeroblob`/`randomblob`/`load_extension` are denied. The server also caps its own address space at 2 GB (a runaway allocation fails the query instead of killing the process), caps query-built strings at 10 MB on Python 3.11+, and works on at most 64 requests at once.
- Host header allow-list (DNS rebinding) and same-origin check on POST; client socket timeout; limits on columns (1000), sheets (50), tables (100).
- Data lives in memory only and is gone when the server stops.

## Numbers are kept exact

Whole numbers are stored as 64-bit integers, so `9007199254740993` stays `9007199254740993` (results send numbers above 2^53 to the browser as text, because JavaScript would round them). Decimals use floating point only when they fit in 15 significant digits. Anything a number type would change (IDs with leading zeros like `00123`, numbers beyond 64 bits, decimals with more than 15 digits) is kept as **text**, and the upload warning names the column. Text columns cannot be summed, so cast in SQL if you really want that. A value that would underflow to zero in a float (`1e-400`) is kept as text too, never shown as `0`. And a comma that fits no known number pattern (`1,2,3`) is rejected as text rather than silently stripped into `123`.

Both number locales are read (`1,234.56` and `1.234,56`), decided per column, and you can force one with the **Decimal mark** selector next to the drop zone (auto / dot / comma, applies to files dropped after changing it). Ambiguous values are never read silently: the upload warnings say when `1,234` was read as thousands or as `1.234`, and when `1,25` in a dot-locale column was read with the comma as a decimal mark. Sums and averages in plain-English questions use exact decimal arithmetic (`DSUM` / `DAVG` aggregates, also available in the SQL console), so `0.1 + 0.2` totals `0.3` and whole-number totals never hit SQLite's 64-bit `SUM` overflow. If you call `SUM` yourself on huge integers and it overflows, the error message points you to `DSUM`; if a floating-point total overflows, the result shows `inf` with a visible warning instead of breaking the page.

Every way a result is cut or changed is announced in the page: the 5,000-row query cap, cells shortened to 5,000 characters, and big integers sent as text each carry their own warning line.

## Using it beyond your own machine

The server speaks plain HTTP. On `127.0.0.1` that is fine. If you bind to another address, a token is required and a warning is printed at start-up, but the token and your data cross the network unencrypted. Pick one of these:

1. **SSH tunnel (simplest, one person):** keep DataLens on `127.0.0.1` on the server and run `ssh -L 8765:127.0.0.1:8765 you@server` on your laptop. Open `http://127.0.0.1:8765`.
2. **HTTPS reverse proxy:** keep DataLens on `127.0.0.1`, let the proxy terminate TLS and add rate limiting. Caddy example:
   ```
   data.example.com {
       rate_limit {                       # needs the caddy-ratelimit plugin: xcaddy build --with github.com/mholt/caddy-ratelimit
           zone per_client {
               key    {http.request.remote.host}   # one bucket per client IP
               window 1m
               events 60
           }
       }
       reverse_proxy 127.0.0.1:8765
   }
   ```
   (nginx: `limit_req_zone $binary_remote_addr`.)
   Then start DataLens with `TOKEN=... ALLOWED_HOSTS=data.example.com BEHIND_PROXY=1 python3 datalens.py`. When the trusted proxy forwards `X-Forwarded-Proto: https`, the login cookie is automatically marked `Secure` (HTTPS-only); `COOKIE_SECURE=1` forces that flag if your proxy does not forward the header. See the protected-proxy deployment section below.
3. Binding a non-loopback address without `BEHIND_PROXY=1` is refused at startup; with it, a token is required (generated when `TOKEN` is unset, and written to `.datalens-token` with 0600 permissions - never printed to the logs). Failed token attempts are rate limited: 10 failures per 10 minutes from one IP locks that IP out until the window expires - during a lockout even a correct token gets 429 (the token is not even checked). Login sessions expire after 12 hours and can be revoked: `POST /logout` invalidates the session server-side and clears the cookie.

### Protected-proxy deployment

One shared dataset, stated up front: remote mode has no accounts and no per-user isolation, so everyone who gets in sees and can overwrite the same tables. A protected deployment is one HTTPS proxy in front of one instance for one person or one trusting team - not a multi-user service.

- Run DataLens on `127.0.0.1` with `TOKEN=...` (or the generated `.datalens-token`), let the proxy terminate TLS, and set `BEHIND_PROXY=1` plus `ALLOWED_HOSTS=` your public host name.
- **Logging in:** the two routes that keep the token out of every URL are `Authorization: Bearer <token>` (API use) and the login form at `/` (paste the token; it sets an `HttpOnly; SameSite=Strict` session cookie without the token ever appearing in a URL). One-time `https://host/?token=...` links exist but are OFF by default (`ALLOW_URL_TOKEN=1` enables them): they redirect to the clean `/` with the same cookie, yet the first URL itself can still reach proxy and access logs and sits in browser history - which is why those links are off by default. Sessions expire after 12 hours and `POST /logout` revokes them; the cookie carries a session id, never the token itself.
- With `BEHIND_PROXY=1` and `X-Forwarded-Proto: https` from the proxy, the cookie gets the `Secure` attribute automatically; `COOKIE_SECURE=1` forces it. Without TLS the flag is never set, so local use keeps working.
- Rate limiting note: DataLens throttles failed token attempts itself (10 per 10 minutes per socket IP, then a lockout where even a correct token gets 429 until the window expires). Only a wrong credential that was actually presented counts - a bare request with no token at all never touches the bucket, so an unauthenticated crawler cannot trigger a lockout. With `BEHIND_PROXY=1` the bucket is still shared: every visitor arrives from the proxy's IP, so ten wrong-token guesses by anyone behind that proxy lock out every visitor behind it until the window expires. Real request rate limiting belongs to the proxy (the Caddy example above), and because the failure bucket is shared behind it, add per-client limiting there keyed by the real client address (nginx `limit_req_zone $binary_remote_addr`, Caddy `rate_limit` by client IP, or your proxy's equivalent) so one visitor's guesses cannot exhaust the bucket for everyone. Per-client limits at the proxy only reduce how fast bad guesses arrive - they do NOT remove the shared-proxy-IP lockout itself, since every visitor's failures still land in one bucket at the proxy's IP.

One shared dataset: remote mode has no accounts and no per-user isolation. Everyone with the token sees every uploaded file, and uploads replace the same shared tables. It is single-tenant by design; do not share one instance between people.

Per-user isolation is **not supported**: one process holds one dataset behind one token. If two people need separate data, run two instances on two ports with two tokens.

### Remote instances: what is not there

DataLens is a single-user tool. There is a **failed-auth throttle only** (10 failed token attempts per 10 minutes per socket IP, then a lockout with 429 even for a correct token until the window expires - and behind a proxy that bucket is shared, since every visitor arrives from the proxy's IP), **no general rate limiting, no accounts and no per-user isolation**: everyone who has the token sees and can overwrite the same in-memory tables, and one shared token is the only gate. Do not host it as a multi-user service. If you expose it, put it behind a proxy that rate-limits and handles HTTPS.

## Limits

- Files are cut at 200,000 rows, 2,000,000 cells and 1,000 columns, cells at 5,000 characters, and inputs over 50 MB are refused. Every cut shows a yellow warning (nothing is cut silently). Loading stops at the first row that does not fit the budget, so the "first N of M rows" warning always describes an exact prefix.
- Speed, measured on an ordinary Linux container with Python 3.10: a 64,000-row, 4-column CSV loads in about 0.45 s, and a grouped total over it answers in about 0.08 s. Loading parses and types every value once, so bigger files cost mostly load time.
- When a plain-English question is ambiguous (several matching columns, or no match), the answer shows a yellow "Check:" note saying which column it picked. Read the SQL before trusting the number.

- The Markdown view shows 200 rows and says so when it cuts; the Markdown and CSV downloads are the full table.
- Plain-English questions cover aggregates, grouped counts ("count by region"), top/bottom N, per-month trends and counts. Anything harder: use the SQL tab.
- Scanned PDFs need OCR first. Tables inside PDFs are read as text lines, not as tables.

## Tests

```
python3 test.py        # 221 checks, including an HTTP suite (token, Host/Origin, size limit, hostile input); the xlsx check needs openpyxl only to build its test file
```

Browser smoke test (needs Chrome and `pip install websocket-client`): `python3 e2e_browser.py` drives the real UI under the strict CSP (sort, search, theme, Ask, charts, saved questions, SQL block, Profile, Markdown, upload, drag and drop) and fails on any script or CSP error.

CI (`.github/workflows/ci.yml`) runs the tests on Python 3.10, 3.12 and 3.13 (3.9 cannot be installed on the GitHub runner) with poppler installed so the PDF tests run there too, and a separate job runs the browser end-to-end test in headless Chrome.

## License

MIT, see [LICENSE](LICENSE). Upstream credits in [NOTICE.md](NOTICE.md).
