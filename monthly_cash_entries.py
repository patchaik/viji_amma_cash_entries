#!/usr/bin/env python3
"""
monthly_cash_entries.py: a small local web app for entering Viji's cash
transactions month by month.

It opens a grid in your browser:
  * rows    = expense / income names (the cash book's Items list, the cash
              items in india_plan.xlsx, and anything already used),
  * columns = Jan ... Dec of the year,
  * cells   = what is recorded for that item in that month.

The data is the year's cash book, viji_cashbook_YYYY.xlsx, which already holds
everything typed in from the notebook photos (the WhatsApp JPEGs) and Viji's
accounts. Click a cell to see its entries, change or delete them, or add new
ones. A cell the plan expects in a month that has nothing yet gets a red dashed
outline; the ⋯ button on a row fills all such months in one go.

Every save first copies the cash book to india_accounts/backups/, then rewrites
the Cash Book sheet in date order (formulas and formatting are kept). The
"Rebuild dashboard" button runs indian_accounts_dashboard.py for the folder.

Usage:
    python3 monthly_cash_entries.py                 # the current year's folder
    python3 monthly_cash_entries.py 2026            # india_accounts/2026
    python3 monthly_cash_entries.py /path/to/2026 --port 8765 --no-browser

Close the workbook in Excel before saving from the app.
Requires: openpyxl (pip install openpyxl).
"""

import argparse
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import webbrowser
from copy import copy
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

try:
    import openpyxl
except ImportError:
    sys.exit("This tool needs openpyxl:  pip install openpyxl")

HERE = Path(__file__).resolve().parent
DASHBOARD = HERE / "indian_accounts_dashboard.py"
BACKUPS = HERE / "backups"
CARRY = {"OPENING BALANCE", "BALANCE ADJUSTMENT"}
IN_NAMES = {"OTHER INCOME", "MONEY SENT TO VIJI", "CASH WITHDRAWN FROM BANK"}
NO_ITEM = "(no item)"


# --------------------------------------------------------------------------
# Cash book I/O
# --------------------------------------------------------------------------

def find_cashbook(folder: Path) -> Path:
    books = sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx"
                   and "cashbook" in p.name.lower().replace("_", "").replace(" ", "")
                   and not p.name.startswith("~$"))
    if not books:
        sys.exit(f"No viji_cashbook_*.xlsx in {folder}. Copy last year's cash book there "
                 f"(renamed for this year), clear its entries, and try again.")
    return books[0]


def _sheet(wb):
    return wb["Cash Book"] if "Cash Book" in wb.sheetnames else wb.worksheets[0]


def _layout(ws):
    """Header row and column numbers (1-based) of the Cash Book sheet."""
    for r in range(1, 21):
        names = [str(c.value or "").strip().upper() for c in ws[r]]
        if any(n.startswith("DATE") for n in names) and any("MONEY IN" in n for n in names):
            cols = {}
            for i, n in enumerate(names, start=1):
                if n.startswith("DATE"): cols.setdefault("date", i)
                elif n.startswith("DESCRIPTION"): cols.setdefault("desc", i)
                elif n.startswith("ITEM"): cols.setdefault("item", i)
                elif "MONEY IN" in n: cols.setdefault("in", i)
                elif "MONEY OUT" in n: cols.setdefault("out", i)
                elif "CASH IN HAND" in n or n.startswith("BALANCE"): cols.setdefault("bal", i)
                elif n.startswith("NOTE"): cols.setdefault("notes", i)
            missing = {"date", "desc", "item", "in", "out"} - set(cols)
            if missing:
                raise RuntimeError(f"Cash Book header is missing: {', '.join(sorted(missing))}")
            return r, cols
    raise RuntimeError("Could not find the Cash Book header row (Date … Money In … Money Out).")


def _num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[₹,\s]", "", str(v))
    try:
        return float(s)
    except ValueError:
        return 0.0


def _as_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def read_book(path: Path):
    wb = openpyxl.load_workbook(path)
    ws = _sheet(wb)
    hdr, cols = _layout(ws)
    entries = []
    for r in range(hdr + 1, ws.max_row + 1):
        g = lambda k: ws.cell(r, cols[k]).value if k in cols else None
        i_, o_ = _num(g("in")), _num(g("out"))
        desc = str(g("desc") or "").strip()
        if not i_ and not o_ and not desc:
            continue
        d = _as_date(g("date"))
        entries.append({"date": d.isoformat() if d else "", "desc": desc,
                        "item": str(g("item") or "").strip(), "in": i_, "out": o_,
                        "notes": str(g("notes") or "").strip()})
    items = []
    if "Items" in wb.sheetnames:
        for (v,) in wb["Items"].iter_rows(min_row=2, max_col=1, values_only=True):
            if v and str(v).strip():
                items.append(str(v).strip())
    return entries, items


def write_book(path: Path, entries, new_items):
    """Back up the cash book, then rewrite the Cash Book rows in date order."""
    BACKUPS.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    shutil.copy2(path, BACKUPS / f"{path.stem}.{stamp}{path.suffix}")

    wb = openpyxl.load_workbook(path)
    ws = _sheet(wb)
    hdr, cols = _layout(ws)
    first = hdr + 1
    keyed = sorted(enumerate(entries), key=lambda x: (x[1]["date"] or "9999", x[0]))
    entries = [e for _, e in keyed]
    last_used = max([first - 1] + [r for r in range(first, ws.max_row + 1)
                                   if any(ws.cell(r, cols[k]).value not in (None, "")
                                          for k in ("date", "desc", "item", "in", "out"))])
    write_cols = [cols[k] for k in ("date", "desc", "item", "in", "out", "notes") if k in cols]
    for r in range(first, max(last_used, first + len(entries) - 1) + 1):
        if r > ws.max_row or (r > first and ws.cell(r, cols["date"]).has_style is False):
            for c in range(1, ws.max_column + 1):      # new row past the template: copy the style above
                src, dst = ws.cell(r - 1, c), ws.cell(r, c)
                if src.has_style:
                    dst._style = copy(src._style)
        if "bal" in cols and not ws.cell(r, cols["bal"]).value:
            prev = ws.cell(first, cols["bal"]).value
            if isinstance(prev, str) and prev.startswith("="):
                D, E = (openpyxl.utils.get_column_letter(cols[k]) for k in ("in", "out"))
                ws.cell(r, cols["bal"]).value = (f'=IF(AND({D}{r}="",{E}{r}=""),"",'
                                                 f'SUM(${D}${first}:{D}{r})-SUM(${E}${first}:{E}{r}))')
        for c in write_cols:
            ws.cell(r, c).value = None
    for i, e in enumerate(entries):
        r = first + i
        d = _as_date(e["date"])
        ws.cell(r, cols["date"]).value = datetime(d.year, d.month, d.day) if d else None
        ws.cell(r, cols["desc"]).value = e["desc"] or None
        ws.cell(r, cols["item"]).value = e["item"] or None
        ws.cell(r, cols["in"]).value = e["in"] or None
        ws.cell(r, cols["out"]).value = e["out"] or None
        if "notes" in cols:
            ws.cell(r, cols["notes"]).value = e.get("notes") or None
    if new_items and "Items" in wb.sheetnames:
        its = wb["Items"]
        have = {str(v).strip().upper() for (v,) in its.iter_rows(min_row=2, max_col=1, values_only=True) if v}
        row = its.max_row + 1
        for name in new_items:
            if name.upper() not in have:
                its.cell(row, 1).value = name
                have.add(name.upper())
                row += 1
    tmp = path.with_name(f".~{path.name}")
    wb.save(tmp)
    os.replace(tmp, path)


# --------------------------------------------------------------------------
# Plan (india_plan.xlsx), read through the dashboard script's own loader
# --------------------------------------------------------------------------

def load_dashboard_module():
    if not DASHBOARD.is_file():
        return None
    spec = importlib.util.spec_from_file_location("india_dash", DASHBOARD)
    mod = importlib.util.module_from_spec(spec)
    try:
        spec.loader.exec_module(mod)
    except Exception as exc:
        print(f"  ! could not load {DASHBOARD.name}: {exc}", file=sys.stderr)
        return None
    return mod


def plan_info(folder: Path, year: int):
    """{item: {"type": ..., "mode": ..., "expected": {month: amount}}} for the year."""
    mod = load_dashboard_module()
    if not mod:
        return {}, None
    pf = mod.find_plan_file(folder)
    if not pf:
        return {}, None
    plan = mod.load_plan(pf)
    out = {}
    for it in (plan or {}).get("items", []):
        rec = out.setdefault(it["item"], {"type": it["type"], "mode": it["mode"], "expected": {}})
        if it["mode"] != "Cash" or it["when"] is None or it["type"] not in ("Income", "Expense"):
            continue
        for m in it["when"]:
            if mod._active(it, year, m):
                rec["expected"][m] = it["amount"]
    return out, pf.name


def direction(name, plan):
    u = name.upper()
    if u in CARRY:
        return "carry"
    p = plan.get(name)
    if p and p["type"] == "Income":
        return "in"
    if p and p["type"] in ("Expense", "Investment"):
        return "out"
    if u.startswith("RENTAL") or u in IN_NAMES or "INCOME" in u:
        return "in"
    return "out"


# --------------------------------------------------------------------------
# App state + HTTP
# --------------------------------------------------------------------------

class App:
    def __init__(self, folder: Path, year: int):
        self.folder, self.year = folder, year
        self.book = find_cashbook(folder)
        self.lock = threading.Lock()

    def data(self):
        entries, sheet_items = read_book(self.book)
        plan, plan_file = plan_info(self.folder, self.year)
        names, seen = [], set()

        def add(n):
            if n and n.upper() not in seen:
                seen.add(n.upper()); names.append(n)
        for n in sheet_items:
            add(n)
        for n, p in plan.items():
            if p["mode"] == "Cash" and p["type"] in ("Income", "Expense"):
                add(n)
        for e in entries:
            add(e["item"] or NO_ITEM)
        items = [{"name": n, "dir": direction(n, plan) if n != NO_ITEM else "out",
                  "expected": plan.get(n, {}).get("expected", {}),
                  "in_plan": n in plan} for n in names]
        return {"year": self.year, "book": self.book.name, "folder": str(self.folder),
                "plan_file": plan_file, "mtime": self.book.stat().st_mtime,
                "entries": [{**e, "id": i} for i, e in enumerate(entries)], "items": items,
                "today": date.today().isoformat(), "no_item": NO_ITEM}

    def save(self, body):
        with self.lock:
            if abs(self.book.stat().st_mtime - float(body.get("mtime", 0))) > 1e-6:
                return 409, {"error": f"{self.book.name} was changed outside this window. Reload to see "
                                      f"the latest version; your unsaved changes were not written."}
            entries, sheet_items = read_book(self.book)
            dels = set(int(i) for i in body.get("deletes", []))
            for u in body.get("updates", []):
                i = int(u["id"])
                if 0 <= i < len(entries):
                    entries[i].update(self._clean(u, entries[i]["item"]))
            kept = [e for i, e in enumerate(entries) if i not in dels]
            adds = [self._clean(a, a.get("item", "")) for a in body.get("adds", [])]
            for a in adds:
                if not a["date"]:
                    return 400, {"error": "Every new entry needs a date."}
                if not (a["in"] or a["out"]):
                    return 400, {"error": f"“{a['desc'] or a['item']}” has no amount."}
                if not a["date"].startswith(str(self.year)):
                    return 400, {"error": f"{a['date']} is not in {self.year}."}
            known = {n.upper() for n in sheet_items}
            new_items = sorted({a["item"] for a in adds if a["item"] and a["item"].upper() not in known})
            try:
                write_book(self.book, kept + adds, new_items)
            except PermissionError:
                return 423, {"error": f"Could not write {self.book.name}; close it in Excel and try again."}
            return 200, {"saved": len(adds), "updated": len(body.get("updates", [])), "deleted": len(dels)}

    @staticmethod
    def _clean(e, item):
        d = _as_date(e.get("date"))
        item = (e.get("item", item) or "").strip()
        return {"date": d.isoformat() if d else "", "desc": str(e.get("desc") or "").strip(),
                "item": "" if item == NO_ITEM else item,
                "in": max(0.0, _num(e.get("in"))), "out": max(0.0, _num(e.get("out"))),
                "notes": str(e.get("notes") or "").strip()}

    def rebuild(self):
        if not DASHBOARD.is_file():
            return 404, {"error": f"{DASHBOARD.name} not found next to this script."}
        p = subprocess.run([sys.executable, str(DASHBOARD), str(self.folder)],
                           capture_output=True, text=True, timeout=300)
        out = (p.stdout + p.stderr).strip().splitlines()
        return (200 if p.returncode == 0 else 500), {"log": "\n".join(out[-12:])}

    def dashboard_path(self):
        return self.folder / f"{self.year}_india_accounts_dashboard.html"


def make_handler(app: App):
    class H(BaseHTTPRequestHandler):
        def log_message(self, *a):
            pass

        def _send(self, code, body, ctype="application/json; charset=utf-8"):
            data = body if isinstance(body, bytes) else (
                json.dumps(body, ensure_ascii=False).encode() if not isinstance(body, str) else body.encode())
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(data)

        def do_GET(self):
            try:
                if self.path in ("/", "/index.html"):
                    return self._send(200, PAGE, "text/html; charset=utf-8")
                if self.path == "/api/data":
                    return self._send(200, app.data())
                if self.path == "/dashboard":
                    p = app.dashboard_path()
                    if p.is_file():
                        return self._send(200, p.read_bytes(), "text/html; charset=utf-8")
                    return self._send(404, "Dashboard not built yet — use Rebuild dashboard.", "text/plain")
                self._send(404, {"error": "not found"})
            except Exception as exc:
                self._send(500, {"error": str(exc)})

        def do_POST(self):
            if self.headers.get("Origin") not in (None, f"http://{self.headers.get('Host')}"):
                return self._send(403, {"error": "cross-origin request refused"})
            try:
                n = int(self.headers.get("Content-Length") or 0)
                body = json.loads(self.rfile.read(n) or b"{}")
                if self.path == "/api/save":
                    return self._send(*app.save(body))
                if self.path == "/api/rebuild":
                    return self._send(*app.rebuild())
                self._send(404, {"error": "not found"})
            except Exception as exc:
                self._send(500, {"error": str(exc)})
    return H


PAGE = r'''<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Monthly cash entries</title>
<style>
:root { --bg:#f7f7f5; --card:#fff; --text:#1d1d1b; --muted:#6b6b66; --line:#e4e3de; --accent:#2f5d8a;
        --good:#1f7a4d; --bad:#b3362c; --hover:#eef3f8; --hl:#fff7d6; }
@media (prefers-color-scheme: dark) { :root { --bg:#161615; --card:#1f1f1d; --text:#ecebe6; --muted:#9a9993;
        --line:#34332f; --accent:#7fb0e0; --good:#5cc38e; --bad:#ef7d72; --hover:#26303a; --hl:#3a3420; } }
* { box-sizing: border-box; }
body { margin:0; font:14px/1.45 -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; background:var(--bg); color:var(--text); }
header { display:flex; flex-wrap:wrap; gap:12px; align-items:center; padding:16px 22px; border-bottom:1px solid var(--line); background:var(--card); position:sticky; top:0; z-index:5; }
header h1 { font-size:18px; margin:0 12px 0 0; }
.sub { color:var(--muted); font-size:12.5px; }
.spacer { flex:1; }
button { font:inherit; border:1px solid var(--line); background:var(--card); color:var(--text); padding:6px 12px; border-radius:7px; cursor:pointer; }
button:hover { background:var(--hover); }
button.primary { background:var(--accent); color:#fff; border-color:var(--accent); }
button.danger { color:var(--bad); }
main { padding:18px 22px 60px; }
.wrap { overflow:auto; background:var(--card); border:1px solid var(--line); border-radius:10px; }
table.grid { border-collapse:separate; border-spacing:0; width:100%; }
.grid th, .grid td { padding:6px 8px; border-bottom:1px solid var(--line); white-space:nowrap; }
.grid thead th { position:sticky; top:0; background:var(--card); font-size:12px; color:var(--muted); text-align:right; z-index:2; }
.grid thead th:first-child, .grid td:first-child { position:sticky; left:0; background:var(--card); text-align:left; z-index:1; min-width:230px; }
.grid thead th:first-child { z-index:3; }
.grid td.c { text-align:right; cursor:pointer; min-width:74px; font-variant-numeric:tabular-nums; }
.grid td.c:hover { background:var(--hover); }
.grid td.c.exp { outline:1px dashed var(--bad); outline-offset:-4px; color:var(--muted); }
.grid td.c.cur { background:var(--hl); }
.grid tr.group td { background:var(--bg); font-weight:600; font-size:12px; text-transform:uppercase; letter-spacing:.04em; color:var(--muted); cursor:default; }
.grid tr.tot td { font-weight:600; }
.grid td.yr { text-align:right; font-weight:600; font-variant-numeric:tabular-nums; }
.in { color:var(--good); } .out { color:var(--bad); }
.rowname { display:flex; align-items:center; gap:8px; }
.rowname .more { margin-left:auto; padding:0 7px; border:none; color:var(--muted); }
.tag { font-size:11px; color:var(--muted); }
.legend { margin:10px 2px 14px; color:var(--muted); font-size:12.5px; }
.legend span.box { display:inline-block; width:22px; height:12px; outline:1px dashed var(--bad); vertical-align:-2px; margin-right:4px; }
aside { position:fixed; top:0; right:0; bottom:0; width:min(640px, 100%); background:var(--card); border-left:1px solid var(--line);
        box-shadow:-8px 0 30px rgba(0,0,0,.12); transform:translateX(100%); transition:transform .18s; z-index:10; display:flex; flex-direction:column; }
aside.open { transform:none; }
aside .hd { padding:16px 18px; border-bottom:1px solid var(--line); display:flex; align-items:center; gap:10px; }
aside .hd h2 { margin:0; font-size:16px; }
aside .bd { padding:14px 18px; overflow:auto; flex:1; }
aside .ft { padding:12px 18px; border-top:1px solid var(--line); display:flex; gap:8px; justify-content:flex-end; }
.ed { width:100%; border-collapse:collapse; }
.ed td, .ed th { padding:4px; text-align:left; font-size:12.5px; }
.ed input { width:100%; font:inherit; padding:5px 6px; border:1px solid var(--line); border-radius:6px; background:var(--bg); color:var(--text); }
.ed input.amt { text-align:right; width:100px; }
.ed input.dt { width:135px; }
.ed tr.del input { text-decoration:line-through; opacity:.5; }
.msg { margin:0 0 12px; padding:9px 12px; border-radius:8px; font-size:13px; display:none; white-space:pre-wrap; }
.msg.ok { display:block; background:color-mix(in srgb, var(--good) 14%, transparent); }
.msg.err { display:block; background:color-mix(in srgb, var(--bad) 14%, transparent); }
.dirty { color:var(--bad); font-weight:600; }
</style></head>
<body>
<header>
  <h1>Monthly cash entries</h1>
  <div class="sub" id="src"></div>
  <div class="spacer"></div>
  <button id="addItem">+ New expense / income</button>
  <button id="reload">Reload</button>
  <button id="rebuild" class="primary">Rebuild dashboard</button>
  <a id="dash" href="/dashboard" target="_blank" class="sub">Open dashboard ↗</a>
</header>
<main>
  <div class="msg" id="msg"></div>
  <div class="legend">Click a cell to see, change or add that month's entries. <span class="box"></span>expected by the plan but nothing recorded yet (amount shown in grey). Use ⋯ on a row to fill every such month at once.</div>
  <div class="wrap"><table class="grid" id="grid"><thead></thead><tbody></tbody></table></div>
</main>
<aside id="drawer">
  <div class="hd"><h2 id="dTitle"></h2><div class="spacer"></div><button id="dClose">✕</button></div>
  <div class="bd">
    <div class="msg" id="dMsg"></div>
    <table class="ed"><thead><tr><th>Date</th><th>Description</th><th id="dAmtHd">Amount ₹</th><th>Notes</th><th></th></tr></thead><tbody id="dRows"></tbody></table>
    <p><button id="dAdd">+ Add entry</button></p>
    <p class="sub" id="dHint"></p>
  </div>
  <div class="ft"><button id="dCancel">Cancel</button><button id="dSave" class="primary">Save</button></div>
</aside>
<script>
const MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
let D = null, extraItems = [];
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const inr = n => "₹" + Math.round(n).toLocaleString("en-IN");
const amtOf = e => e.in || e.out;
const itemKey = e => e.item || D.no_item;
function msg(el, text, ok) { el.textContent = text; el.className = "msg " + (text ? (ok ? "ok" : "err") : ""); }

async function load() {
  const r = await fetch("/api/data"); D = await r.json();
  if (D.error) { msg($("msg"), D.error); return; }
  $("src").innerHTML = `${esc(D.book)} · ${D.entries.length} entries` + (D.plan_file ? ` · expected amounts from ${esc(D.plan_file)}` : "");
  document.title = `Monthly cash entries — ${D.year}`;
  render();
}
function itemsAll() {
  const names = new Set(D.items.map(i => i.name.toUpperCase()));
  return D.items.concat(extraItems.filter(i => !names.has(i.name.toUpperCase())));
}
function cellEntries(name, m) {
  return D.entries.filter(e => itemKey(e) === name && e.date && +e.date.slice(5, 7) === m && e.date.startsWith(String(D.year)));
}
function nowMonth() { const t = D.today; return +t.slice(0, 4) > D.year ? 12 : (+t.slice(0, 4) < D.year ? 0 : +t.slice(5, 7)); }

function render() {
  const g = $("grid"), cm = nowMonth();
  g.querySelector("thead").innerHTML = `<tr><th>${D.year}</th>${MONTHS.map((m, i) => `<th>${m}</th>`).join("")}<th>Year</th></tr>`;
  const groups = [["in", "Money in"], ["out", "Money out"], ["carry", "Opening balance & adjustments"]];
  let html = "";
  const colIn = Array(12).fill(0), colOut = Array(12).fill(0), colCarry = Array(12).fill(0);
  for (const [dir, label] of groups) {
    const rows = itemsAll().filter(i => i.dir === dir);
    if (!rows.length) continue;
    html += `<tr class="group"><td colspan="14">${label}</td></tr>`;
    for (const it of rows) {
      let yr = 0, anyExp = false;
      const tds = MONTHS.map((_, i) => {
        const m = i + 1, es = cellEntries(it.name, m);
        const v = es.reduce((a, e) => a + (dir === "out" ? e.out - e.in : dir === "in" ? e.in - e.out : e.in - e.out), 0);
        yr += v;
        if (dir === "in") colIn[i] += v; else if (dir === "out") colOut[i] += v; else colCarry[i] += v;
        const exp = it.expected[m];
        const missing = !es.length && exp && m <= cm;
        if (missing) anyExp = true;
        const cls = `c ${missing ? "exp" : ""} ${m === cm ? "cur" : ""}`;
        const txt = es.length ? `<span class="${dir === "carry" ? "" : dir}">${inr(v)}</span>` + (es.length > 1 ? `<span class="tag"> ×${es.length}</span>` : "")
                  : missing ? inr(exp) : "";
        const tip = es.map(e => `${e.date}  ${e.desc}  ${inr(amtOf(e))}`).join("\n") || (exp ? `Expected ${inr(exp)}` : "");
        return `<td class="${cls}" data-item="${esc(it.name)}" data-m="${m}" title="${esc(tip)}">${txt}</td>`;
      }).join("");
      html += `<tr><td><div class="rowname"><span>${esc(it.name)}</span>${it.in_plan ? '<span class="tag">plan</span>' : ""}
        ${dir !== "carry" ? `<button class="more" data-item="${esc(it.name)}" title="Fill months">⋯</button>` : ""}</div></td>${tds}
        <td class="yr ${dir === "carry" ? "" : dir}">${yr ? inr(yr) : ""}</td></tr>`;
    }
  }
  let run = 0;
  const hand = MONTHS.map((_, i) => (run += colIn[i] - colOut[i] + colCarry[i]));
  const sum = a => a.reduce((x, y) => x + y, 0);
  html += `<tr class="group"><td colspan="14">Totals</td></tr>
    <tr class="tot"><td>Money in</td>${colIn.map(v => `<td class="c in">${v ? inr(v) : ""}</td>`).join("")}<td class="yr in">${inr(sum(colIn))}</td></tr>
    <tr class="tot"><td>Money out</td>${colOut.map(v => `<td class="c out">${v ? inr(v) : ""}</td>`).join("")}<td class="yr out">${inr(sum(colOut))}</td></tr>
    <tr class="tot"><td>Cash in hand at month end</td>${hand.map((v, i) => `<td class="c">${i + 1 <= Math.max(cm, 1) ? inr(v) : ""}</td>`).join("")}<td></td></tr>`;
  g.querySelector("tbody").innerHTML = html;
  g.querySelectorAll("td.c[data-item]").forEach(td => td.addEventListener("click", () => openCell(td.dataset.item, +td.dataset.m)));
  g.querySelectorAll("button.more").forEach(b => b.addEventListener("click", ev => { ev.stopPropagation(); fillRow(b.dataset.item); }));
}

// ---------- drawer ----------
let cur = null;     // {item, m, dir, rows:[{id?, date, desc, amt, notes, del}]}
function defaultDesc(item) {
  if (item === D.no_item) return "";
  const m = item.match(/^Rental\s*[–-]\s*(.*?)(\s*\(.*\))?$/i);
  return m ? `Rent from ${m[1]}` : item;
}
function openCell(item, m) {
  const it = itemsAll().find(i => i.name === item);
  const dir = it ? it.dir : "out";
  const es = cellEntries(item, m);
  cur = {item, m, dir, rows: es.map(e => ({id: e.id, date: e.date, desc: e.desc, amt: amtOf(e), notes: e.notes, del: false, orig: e}))};
  if (!es.length) addRow();
  $("dTitle").textContent = `${item} · ${MONTHS[m - 1]} ${D.year}`;
  $("dAmtHd").textContent = dir === "in" ? "Money in ₹" : dir === "out" ? "Money out ₹" : "Amount ₹ (− for out)";
  const exp = it && it.expected[m];
  $("dHint").textContent = (exp ? `The plan expects ${inr(exp)} this month. ` : "") +
    `Saving writes to ${D.book} (a backup is kept in india_accounts/backups/).`;
  msg($("dMsg"), "");
  drawRows();
  $("drawer").classList.add("open");
}
function addRow() {
  const it = itemsAll().find(i => i.name === cur.item);
  const exp = it && it.expected[cur.m];
  cur.rows.push({id: null, date: `${D.year}-${String(cur.m).padStart(2, "0")}-01`, desc: defaultDesc(cur.item),
                 amt: exp || "", notes: "Added with monthly_cash_entries.py", del: false});
}
function drawRows() {
  $("dRows").innerHTML = cur.rows.map((r, i) => `<tr class="${r.del ? "del" : ""}">
    <td><input class="dt" type="date" data-i="${i}" data-k="date" value="${esc(r.date)}"></td>
    <td><input data-i="${i}" data-k="desc" value="${esc(r.desc)}"></td>
    <td><input class="amt" type="number" step="1" data-i="${i}" data-k="amt" value="${esc(r.amt)}"></td>
    <td><input data-i="${i}" data-k="notes" value="${esc(r.notes)}"></td>
    <td><button class="danger" data-del="${i}" title="${r.del ? "Keep" : "Delete"}">${r.del ? "↺" : "🗑"}</button></td></tr>`).join("");
  $("dRows").querySelectorAll("input").forEach(inp => inp.addEventListener("input", () => { cur.rows[+inp.dataset.i][inp.dataset.k] = inp.value; }));
  $("dRows").querySelectorAll("button[data-del]").forEach(b => b.addEventListener("click", () => {
    const r = cur.rows[+b.dataset.del];
    if (r.id === null) cur.rows.splice(+b.dataset.del, 1); else r.del = !r.del;
    drawRows();
  }));
}
function toEntry(r) {
  const a = Number(r.amt) || 0;
  const into = cur.dir === "in" || (cur.dir === "carry" && a >= 0);
  return {date: r.date, desc: r.desc, item: cur.item, in: into ? Math.abs(a) : 0, out: into ? 0 : Math.abs(a), notes: r.notes};
}
async function save(payload, okText) {
  const r = await fetch("/api/save", {method: "POST", headers: {"Content-Type": "application/json"},
                                      body: JSON.stringify({mtime: D.mtime, ...payload})});
  const j = await r.json();
  if (!r.ok) return j.error || "Save failed";
  await load();
  msg($("msg"), okText(j) + " Rebuild the dashboard to see it there.", true);
  return null;
}
$("dSave").addEventListener("click", async () => {
  const adds = [], updates = [], deletes = [];
  for (const r of cur.rows) {
    if (r.id === null) { if (Number(r.amt)) adds.push(toEntry(r)); continue; }
    if (r.del) { deletes.push(r.id); continue; }
    const e = toEntry(r), o = r.orig;
    if (e.date !== o.date || e.desc !== o.desc || e.in !== o.in || e.out !== o.out || e.notes !== o.notes) updates.push({id: r.id, ...e});
  }
  if (!adds.length && !updates.length && !deletes.length) { $("drawer").classList.remove("open"); return; }
  if (adds.some(a => !a.date.startsWith(String(D.year)))) return msg($("dMsg"), `Dates must be in ${D.year}.`);
  const err = await save({adds, updates, deletes}, j => `Saved: ${j.saved} added, ${j.updated} changed, ${j.deleted} deleted.`);
  if (err) msg($("dMsg"), err); else $("drawer").classList.remove("open");
});
$("dAdd").addEventListener("click", () => { addRow(); drawRows(); });
$("dCancel").addEventListener("click", () => $("drawer").classList.remove("open"));
$("dClose").addEventListener("click", () => $("drawer").classList.remove("open"));

// ---------- fill a row ----------
async function fillRow(item) {
  const it = itemsAll().find(i => i.name === item), cm = nowMonth();
  const empty = MONTHS.map((_, i) => i + 1).filter(m => m <= cm && !cellEntries(item, m).length);
  if (!empty.length) return alert(`${item} already has entries for every month up to ${MONTHS[Math.max(cm, 1) - 1]}.`);
  const sugg = (it.expected[empty[empty.length - 1]] || Object.values(it.expected).pop() || "");
  const ans = prompt(`Add one entry to each empty month of ${item}:\n${empty.map(m => MONTHS[m - 1]).join(", ")}\n\n` +
                     `Amount per month (₹):`, sugg);
  if (ans === null) return;
  const amt = Number(String(ans).replace(/[₹,\s]/g, ""));
  if (!amt) return alert("Enter an amount.");
  const months = prompt(`Which months? (e.g. "Jan-Nov", "Jan,Feb,Mar", or leave as is)`,
                        empty.map(m => MONTHS[m - 1]).join(","));
  if (months === null) return;
  const pick = parseMonths(months).filter(m => empty.includes(m));
  if (!pick.length) return alert("None of those months are empty.");
  cur = {item, m: pick[0], dir: it.dir};
  const adds = pick.map(m => toEntry({date: `${D.year}-${String(m).padStart(2, "0")}-01`, desc: defaultDesc(item), amt,
                                       notes: "Added with monthly_cash_entries.py"}));
  if (!confirm(`Add ${adds.length} entr${adds.length === 1 ? "y" : "ies"} of ${inr(amt)} to ${item} ` +
               `(${pick.map(m => MONTHS[m - 1]).join(", ")}) — ${inr(amt * adds.length)} in all?`)) return;
  const err = await save({adds, updates: [], deletes: []}, j => `Added ${j.saved} entries to ${item}.`);
  if (err) msg($("msg"), err);
}
function parseMonths(s) {
  const idx = t => MONTHS.findIndex(m => m.toLowerCase() === t.trim().slice(0, 3).toLowerCase()) + 1;
  const out = new Set();
  s.split(/[,;\s]+/).filter(Boolean).forEach(part => {
    const [a, b] = part.split("-");
    const x = idx(a), y = b ? idx(b) : x;
    if (x && y) for (let m = Math.min(x, y); m <= Math.max(x, y); m++) out.add(m);
  });
  return [...out].sort((a, b) => a - b);
}

// ---------- header buttons ----------
$("addItem").addEventListener("click", () => {
  const name = (prompt("Name of the new expense or income (e.g. “Gas cylinder”, “Rental – Ilangovan (cash)”):") || "").trim();
  if (!name) return;
  const isIn = confirm(`Is “${name}” money coming IN?\n\nOK = money in · Cancel = money out`);
  extraItems.push({name, dir: isIn ? "in" : "out", expected: {}, in_plan: false});
  render();
  msg($("msg"), `“${name}” added as a row. It is saved to the cash book with its first entry.`, true);
});
$("reload").addEventListener("click", () => { msg($("msg"), ""); load(); });
$("rebuild").addEventListener("click", async () => {
  msg($("msg"), "Rebuilding the dashboard…", true);
  const r = await fetch("/api/rebuild", {method: "POST", headers: {"Content-Type": "application/json"}, body: "{}"});
  const j = await r.json();
  msg($("msg"), (r.ok ? "Dashboard rebuilt.\n" : "Rebuild failed.\n") + (j.log || j.error || ""), r.ok);
});
document.addEventListener("keydown", e => { if (e.key === "Escape") $("drawer").classList.remove("open"); });
load();
</script>
</body></html>
'''


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("folder", nargs="?", default=None,
                    help="year folder (e.g. 2026 or /path/to/india_accounts/2026); default: this year")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true", help="don't open the browser")
    args = ap.parse_args()

    raw = args.folder or str(date.today().year)
    folder = Path(raw).expanduser()
    if not folder.is_dir():
        folder = HERE / raw
    if not folder.is_dir():
        sys.exit(f"Folder not found: {raw}")
    folder = folder.resolve()
    m = re.search(r"(19|20)\d{2}", folder.name)
    if not m:
        sys.exit(f"Can't tell the year from the folder name '{folder.name}' — use a folder like .../2026")
    app = App(folder, int(m.group(0)))

    srv = ThreadingHTTPServer(("127.0.0.1", args.port), make_handler(app))
    url = f"http://127.0.0.1:{args.port}/"
    print(f"Monthly cash entries — {app.book}\nOpen {url}  (Ctrl+C to stop)")
    if not args.no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")


if __name__ == "__main__":
    main()
