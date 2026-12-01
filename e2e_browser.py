# Real-browser smoke test for the UI under the strict CSP. Needs Chrome and `pip install websocket-client`.
# Usage: python3 e2e_browser.py   (prints PASS/FAIL per behaviour, exits 1 on any FAIL)
import json, subprocess, time, urllib.request, websocket, sys, os, base64, shutil, tempfile
port = 9333
chrome = next((shutil.which(c) for c in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser") if shutil.which(c)), None)
if not chrome: sys.exit("no Chrome/Chromium binary found (tried google-chrome, google-chrome-stable, chromium, chromium-browser)")
print("browser:", chrome, "-", subprocess.run([chrome, "--version"], capture_output=True, text=True).stdout.strip())
chrome_log = tempfile.NamedTemporaryFile(mode="w+", prefix="e2e-chrome-", suffix=".log", delete=False)   # stderr lands here and is shown if the connect fails
profile = tempfile.mkdtemp(prefix="e2e-chrome-profile-")   # a fresh profile: no leftover state from earlier runs
proc = subprocess.Popen([chrome, "--headless=new", "--no-sandbox", "--disable-gpu", "--disable-dev-shm-usage", f"--remote-debugging-port={port}", f"--user-data-dir={profile}", "--window-size=1200,900", "about:blank"], stdout=subprocess.DEVNULL, stderr=chrome_log)
srv = subprocess.Popen([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "datalens.py"), os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample/sales.csv")], env={**os.environ, "PORT": "8791"}, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
def chrome_failed(msg):
    chrome_log.seek(0); err = chrome_log.read().strip()
    sys.exit(msg + (f"\nChrome exited with {proc.poll()}." if proc.poll() is not None else "") + ("\nChrome stderr:\n" + err[-3000:] if err else ""))
deadline = time.time() + 15   # slow CI runners: poll Chrome's debug port instead of a fixed sleep
while True:
    try: tabs = json.load(urllib.request.urlopen(f"http://127.0.0.1:{port}/json")); break
    except Exception:
        if proc.poll() is not None: chrome_failed("Chrome died before its debug port opened.")
        if time.time() > deadline: chrome_failed("Chrome's debug port never opened within 15s.")
        time.sleep(0.25)
ws = websocket.create_connection([t for t in tabs if t["type"] == "page"][0]["webSocketDebuggerUrl"]); ws.settimeout(5)
n = 0; problems = []
def send(m, p=None):
    global n; n += 1; ws.send(json.dumps({"id": n, "method": m, "params": p or {}}))
    while True:
        try: r = json.loads(ws.recv())
        except websocket.WebSocketTimeoutException: return {}
        if r.get("id") == n: return r.get("result", {})
        ev(r)
def ev(r):
    m = r.get("method")
    if m == "Runtime.exceptionThrown": problems.append("EXC " + json.dumps(r["params"]["exceptionDetails"])[:300])
    if m == "Log.entryAdded" and r["params"]["entry"]["level"] in ("error", "warning"): problems.append("LOG " + r["params"]["entry"]["text"][:200])
    if m == "Audits.issueAdded": problems.append("ISSUE " + json.dumps(r["params"]["issue"]["details"])[:260])
def js(expr):
    r = send("Runtime.evaluate", {"expression": expr, "awaitPromise": True, "returnByValue": True}); 
    if "exceptionDetails" in r: problems.append("EVALEXC " + json.dumps(r["exceptionDetails"])[:900])
    return r.get("result", {}).get("value")
def pump(sec=0.8):
    end = time.time() + sec
    while time.time() < end:
        try: ev(json.loads(ws.recv()))
        except websocket.WebSocketTimeoutException: break
for d in ("Runtime", "Log", "Audits", "Page"): send(d + ".enable")
send("Page.navigate", {"url": "http://127.0.0.1:8791/"}); time.sleep(1.5); pump()
FAILED = []
def check(name, cond):
    print(("PASS " if cond else "FAIL ") + name)
    if not cond: FAILED.append(name)
check("table select populated", js("document.querySelector('#tsel').options.length") == 1)
check("data rows", js("document.querySelectorAll('tbody tr').length") == 50)
js("[...document.querySelectorAll('th')][3].click()"); time.sleep(.6); pump()
check("sort by units works", js("document.querySelector('tbody tr td:nth-child(4)').textContent") == "1")
js("document.querySelector('#view input').value='Mug';document.querySelector('#view input').dispatchEvent(new KeyboardEvent('keydown',{key:'Enter'}))"); time.sleep(.6); pump()
check("search filters", js("[...document.querySelectorAll('tbody tr td:nth-child(3)')].every(t=>t.textContent=='Mug')"))
js("document.querySelector('#theme').click()"); check("theme toggles", js("document.documentElement.dataset.theme") in ("dark", "light"))
js("[...document.querySelectorAll('#tabs button')].find(b=>b.textContent=='Ask').click()"); time.sleep(.5)
js("document.querySelector('#view input').value='count by region';document.querySelector('#view input').dispatchEvent(new KeyboardEvent('keydown',{key:'Enter'}))"); time.sleep(.8); pump()
check("ask returns grouped count", js("document.querySelector('#view code').textContent").startswith('SELECT "region", COUNT(*)'))
js("document.querySelector('#view input').value='revenue by region';document.querySelector('#view input').dispatchEvent(new KeyboardEvent('keydown',{key:'Enter'}))"); time.sleep(.8); pump()
check("ask asks before assuming SUM", js("[...document.querySelectorAll('#view button')].filter(b=>/Total|Average|Number of rows/.test(b.textContent)).length") == 3)
js("[...document.querySelectorAll('#view button')].find(b=>b.textContent.startsWith('Total')).click()"); time.sleep(.8); pump()
check("choice runs the chosen aggregate", "SUM(" in (js("document.querySelector('#view code')?.textContent") or ""))
js("document.querySelector('#view input').value='count by region';document.querySelector('#view input').dispatchEvent(new KeyboardEvent('keydown',{key:'Enter'}))"); time.sleep(.8); pump()
check("chart svg drawn", js("document.querySelectorAll('#view svg rect').length") == 4)
js("[...document.querySelectorAll('#view button')].find(b=>b.textContent=='line chart').click()"); time.sleep(.4)
check("line chart switch", js("document.querySelectorAll('#view svg polyline').length") == 1)
js("[...document.querySelectorAll('#view button')].find(b=>b.textContent=='Save').click()"); time.sleep(.5)
check("saved question chip", js("[...document.querySelectorAll('#view .chip')].some(b=>b.textContent.startsWith('* count by region'))"))
js("[...document.querySelectorAll('#tabs button')].find(b=>b.textContent=='SQL').click()"); time.sleep(.8); pump()
check("sql runs", js("document.querySelectorAll('#view tbody tr').length") > 0)
js("var ta=document.querySelector('#view textarea');ta.value='delete from sales';[...document.querySelectorAll('#view button')].find(b=>b.textContent.startsWith('Run')).click()"); time.sleep(.6); pump()
check("sql write blocked with error shown", "Only a single SELECT" in (js("document.querySelector('#view .err')?.textContent") or ""))
problems.clear()  # the 400 above is the expected write-block response
js("[...document.querySelectorAll('#tabs button')].find(b=>b.textContent=='Profile').click()"); time.sleep(.6)
check("profile cards", js("document.querySelectorAll('#view .pc').length") == 6)
js("[...document.querySelectorAll('#tabs button')].find(b=>b.textContent=='Markdown').click()"); time.sleep(.6)
check("markdown view", "| order\\_date" in (js("document.querySelector('#view textarea').value") or ""))
# upload through the real file input handler
js("""(async()=>{const f=new File(['city,pop\\nCairo,10\\nGiza,5\\n'],'cities.csv',{type:'text/csv'});const dt=new DataTransfer();dt.items.add(f);const i=document.querySelector('#file');i.files=dt.files;i.dispatchEvent(new Event('change'))})()"""); time.sleep(1.2); pump()
check("upload adds table", js("[...document.querySelector('#tsel').options].map(o=>o.value).includes('cities')"))
js("[...document.querySelectorAll('#tabs button')].find(b=>b.textContent=='Joins').click()"); time.sleep(.6)
check("joins tab renders", js("document.querySelector('#view p')!=null"))
# drag and drop handler
js("""(async()=>{const f=new File(['a\\n1\\n'],'dropped.csv');const dt=new DataTransfer();dt.items.add(f);document.querySelector('#drop').dispatchEvent(new DragEvent('drop',{dataTransfer:dt,bubbles:true,cancelable:true}))})()"""); time.sleep(1.2); pump()
check("drop adds table", js("[...document.querySelector('#tsel').options].map(o=>o.value).includes('dropped')"))
# Arabic filename + headers through the real upload flow (percent-encoded routes)
js("""(async()=>{const f=new File(['البند,المبلغ\\nقهوة,15\\n'],'مبيعات.csv',{type:'text/csv'});const dt=new DataTransfer();dt.items.add(f);const i=document.querySelector('#file');i.files=dt.files;i.dispatchEvent(new Event('change'))})()"""); time.sleep(1.2); pump()
check("arabic upload adds table", js("[...document.querySelector('#tsel').options].map(o=>o.value).includes('مبيعات')"))
js("[...document.querySelectorAll('#tabs button')].find(b=>b.textContent=='Data').click()"); time.sleep(.8); pump()
check("arabic table loads via encoded route", js("document.querySelectorAll('#view tbody tr').length") == 1)
check("arabic header cell is dir=auto", js("document.querySelector('#view th')?.getAttribute('dir')") == "auto")
check("no inline style attributes blocked (no CSP issues)", not [p for p in problems if "Content Security" in p or "EXC" in p or "csp" in p.lower() or "ContentSecurity" in p])
print("problems:", problems or "none")
proc.terminate(); srv.terminate(); sys.exit(1 if FAILED else 0)
