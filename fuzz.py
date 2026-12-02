#!/usr/bin/env python3
"""fuzz.py - a tiny coverage-guided fuzzer for the zero-dependency tools (DataLens, ReportKit, DiffSheet, PageAudit).

No packages, no services: a coverage-guided mutation loop in one stdlib file. Each project keeps an
identical copy of this harness plus its own fuzz_targets.py with seeds, drivers and invariants.

How it works:
- Coverage: sys.settrace records executed LINE EDGES inside the target source file. New edges make a
  mutated input interesting; it joins the corpus. This finds deeper parser states than blind mutation.
- Mutators: bit/byte flips, span delete/copy/insert, splice of two corpus inputs, token injection,
  number-shape tweaks, and (for zip containers) a REZIP mutator: unzip, mutate one member (the XML),
  write a fresh valid zip - so mutations reach the XML parser instead of dying at the zip layer.
- Oracles: each driver declares which exceptions are expected; anything else, any assertion failure,
  or an input that runs over the per-input time budget is a crash. Crashes are saved to fuzz_crashes/
  and delta-minimized (chunks removed while the crash still reproduces).

Usage: python3 fuzz.py [--seconds N] [--seed N] [--target NAME] [--keep] (see fuzz_targets.py for targets).
Replaying a crash: python3 fuzz.py --replay fuzz_crashes/<file>. The harness itself never catches
KeyboardInterrupt and never writes outside fuzz_interesting/ and fuzz_crashes/ next to the driver.
"""
import hashlib, io, os, random, sys, time, zipfile

__version__ = "1.0.0"

MAX_INPUT = 4096          # mutated inputs never grow past this
SLOW_SECONDS = 2.0        # one input slower than this is a hang-crash


class Crash(Exception):
    """An invariant inside a driver failed (drivers raise this, or any unexpected exception counts)."""


def trace_edges(filename, edges):
    """A sys.settrace tracer that records (prev_line, line) edges executed in `filename` into `edges`."""
    state = {"prev": None}
    def local(frame, event, arg):
        if event == "line":
            cur = frame.f_lineno
            if state["prev"] is not None: edges.add((state["prev"], cur))
            state["prev"] = cur
        elif event in ("call", "return"):
            state["prev"] = None if event == "call" else state["prev"]
        return local
    def global_tracer(frame, event, arg):
        if event == "call" and frame.f_code.co_filename == filename:
            state["prev"] = None
            return local
        return None
    return global_tracer


def mutate(buf, rng, tokens):
    """One random mutation step (byte-level + token-level)."""
    if not buf: return bytes([rng.randrange(256)])
    b = bytearray(buf)
    op = rng.randrange(9)
    if op == 0:                      # bit flip
        i = rng.randrange(len(b)); b[i] ^= 1 << rng.randrange(8)
    elif op == 1:                    # byte set
        i = rng.randrange(len(b)); b[i] = rng.randrange(256)
    elif op == 2:                    # insert random byte
        b.insert(rng.randrange(len(b) + 1), rng.randrange(256))
    elif op == 3 and len(b) > 1:     # delete a span
        i = rng.randrange(len(b)); del b[i:i + 1 + rng.randrange(min(32, len(b) - i))]
    elif op == 4:                    # duplicate a span
        i = rng.randrange(len(b)); n = 1 + rng.randrange(min(32, len(b) - i))
        b[i:i] = b[i:i + n]
    elif op == 5 and tokens:         # inject a token
        t = rng.choice(tokens); i = rng.randrange(len(b) + 1); b[i:i] = t
    elif op == 6:                    # truncate
        del b[rng.randrange(len(b)):]
    elif op == 7:                    # overwrite span with one byte
        i = rng.randrange(len(b)); n = 1 + rng.randrange(min(16, len(b) - i))
        b[i:i + n] = bytes([rng.randrange(256)]) * n
    else:                            # swap two bytes
        i, j = rng.randrange(len(b)), rng.randrange(len(b)); b[i], b[j] = b[j], b[i]
    return bytes(b[:MAX_INPUT])


def splice(a, b_, rng):
    """Cross two corpus inputs."""
    if not a or not b_: return a or b_
    i, j = rng.randrange(len(a) + 1), rng.randrange(len(b_) + 1)
    return (a[:i] + b_[j:])[:MAX_INPUT]


def rezip_mutate(buf, rng, tokens):
    """Open the input as a zip, mutate ONE member's bytes, and write a fresh valid zip.
    Falls back to plain mutation when the input is not a readable zip. This is what lets
    XML-level mutations reach the parser: raw zip-byte mutation mostly dies in the zip layer."""
    try:
        z = zipfile.ZipFile(io.BytesIO(buf))
        names = z.namelist()
        if not names: return mutate(buf, rng, tokens)
        pick = rng.choice(names)
        members = {n: z.read(n) for n in names[:20]}   # cap members read, corpus files are tiny
    except Exception:
        return mutate(buf, rng, tokens)
    members[pick] = mutate(members.get(pick, b""), rng, tokens)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", rng.choice([zipfile.ZIP_DEFLATED, zipfile.ZIP_STORED])) as z2:
        for n, data in members.items(): z2.writestr(n, data)
    return out.getvalue()[:MAX_INPUT]


def minimize(inp, is_crash):
    """Delta-minimize: greedily remove chunks while the crash still reproduces."""
    changed = True
    while changed and len(inp) > 1:
        changed = False
        for chunks in (8, 4, 2):
            n = max(1, len(inp) // chunks)
            i = 0
            while i < len(inp):
                cand = inp[:i] + inp[i + n:]
                if cand and is_crash(cand): inp, changed = cand, True
                else: i += n
    return inp


def fuzz(driver, seconds=30, seed=1, keep=False, out_dir="."):
    """Run a coverage-guided campaign against driver(inp) -> None.

    driver.expected is a tuple of exception types that count as a clean rejection.
    driver.tokens is a list of byte tokens for mutation; driver.zip_aware enables the rezip mutator;
    driver.filename is the source file whose line edges are the coverage signal.
    Returns (stats dict, list of crash file paths).
    """
    rng = random.Random(seed)
    corpus = [bytes(s) for s in driver.seeds if s is not None]
    if not corpus: corpus = [b""]
    cov, crashes, crash_files = set(), {}, []
    int_dir = os.path.join(out_dir, "fuzz_interesting"); cr_dir = os.path.join(out_dir, "fuzz_crashes")
    execs, t_end = 0, time.monotonic() + seconds

    def attempt(inp):
        edges = set()
        tr = trace_edges(driver.filename, edges)
        t0 = time.monotonic()
        sys.settrace(tr)
        try:
            driver.run(inp)
        except driver.expected:
            pass
        except BaseException as e:
            sys.settrace(None)
            raise e
        finally:
            sys.settrace(None)
        if time.monotonic() - t0 > SLOW_SECONDS:
            raise Crash("input ran %.1fs (over the %ss budget)" % (time.monotonic() - t0, SLOW_SECONDS))
        return edges

    def is_crash(inp):
        try:
            sys.settrace(trace_edges(driver.filename, set()))
            driver.run(inp)
        except driver.expected:
            return False
        except BaseException:
            return True
        finally:
            sys.settrace(None)
        return False

    while time.monotonic() < t_end:
        parent = rng.choice(corpus[-64:])   # recent, interesting inputs breed most children
        if rng.random() < 0.15 and len(corpus) > 1:
            inp = splice(parent, rng.choice(corpus), rng)
        elif getattr(driver, "zip_aware", False) and rng.random() < 0.6:
            inp = rezip_mutate(parent, rng, driver.tokens)
        else:
            inp = mutate(parent, rng, driver.tokens)
        if not inp: continue
        try:
            edges = attempt(inp)
        except BaseException as e:
            if isinstance(e, (KeyboardInterrupt, SystemExit)) and not isinstance(e, Crash):
                raise
            key = (type(e).__name__, str(e)[:80])
            if key not in crashes:
                small = minimize(inp, is_crash)
                h = hashlib.sha256(small).hexdigest()[:16]
                path = os.path.join(cr_dir, "crash-%s-%s.bin" % (driver.name, h))
                os.makedirs(cr_dir, exist_ok=True)
                with open(path, "wb") as f: f.write(small)
                crashes[key] = path; crash_files.append(path)
            continue
        execs += 1
        new = edges - cov
        if new:
            cov |= new; corpus.append(inp)
            if keep:
                os.makedirs(int_dir, exist_ok=True)
                with open(os.path.join(int_dir, "cov-%s.bin" % hashlib.sha256(inp).hexdigest()[:16]), "wb") as f: f.write(inp)
    return {"execs": execs, "corpus": len(corpus), "edges": len(cov), "crashes": len(crash_files)}, crash_files


def replay(driver, path):
    """Replay one saved input; returns the exception raised, or None when it no longer crashes."""
    with open(path, "rb") as f: inp = f.read()
    try:
        driver.run(inp)
    except driver.expected:
        return None
    except BaseException as e:
        return e
    return None
