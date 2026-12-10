#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
تطبيق الديد ستوك  |  Dead Stock App
===================================
نافذة محلية بسيطة: بتقرا قاعدة بيانات SQLite (data/dead_stock.db) وبتعرض
تقرير الديد ستوك بالعربي، وبتحدّث نفسها من تصدير M3 جديد.

    python app.py

المكتبة المطلوبة: openpyxl فقط (وبتتسطّب لوحدها في build_exe.bat).
"""

import html
import io
import os
import re
import sqlite3
import sys
import threading
import time
import traceback
import urllib.parse
import urllib.request
import webbrowser
from contextlib import redirect_stdout
from datetime import datetime
from email.parser import BytesParser
from email.policy import default as email_policy
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

BASE = os.path.dirname(os.path.abspath(sys.argv[0] if getattr(sys, "frozen", False) else __file__))
DATA = BASE  # كل حاجة في نفس الفولدر: مفيش مجلدات جوه بعض
DB_PATH = os.path.join(DATA, "dead_stock.db")
CURRENT_REPORT = os.path.join(DATA, "current_report.xlsx")
PORT = int(os.environ.get("DEADSTOCK_PORT", "0") or 0)  # 0 = النظام يختار بورت فاضي
PORT_FILE = os.path.join(DATA, ".deadstock_port")
PING_PATH = "/__deadstock_ping"
PING_BODY = "deadstock-app/2"

os.makedirs(DATA, exist_ok=True)

# --------------------------------------------------------------------- قاعدة البيانات

SCHEMA = """
CREATE TABLE IF NOT EXISTS periods (
    period TEXT PRIMARY KEY,
    report_date TEXT,
    source_file TEXT,
    created_at TEXT
);
CREATE TABLE IF NOT EXISTS items (
    company TEXT, period TEXT, whs TEXT, item TEXT, category TEXT,
    price REAL, on_hand REAL, value REAL, lines TEXT, l_rec TEXT, l_iss TEXT
);
CREATE INDEX IF NOT EXISTS ix_items_co ON items(company, period);
CREATE TABLE IF NOT EXISTS cat_stats (
    company TEXT, period TEXT, category TEXT, n_items INTEGER, qty REAL,
    value REAL, share REAL, prev_value REAL, change REAL, change_pct REAL
);
CREATE TABLE IF NOT EXISTS wh_stats (
    company TEXT, period TEXT, whs TEXT, n_items INTEGER, qty REAL,
    value REAL, share REAL, prev_value REAL, change REAL
);
CREATE TABLE IF NOT EXISTS issues (
    company TEXT, period TEXT, kind TEXT, whs TEXT, item TEXT, details TEXT
);
"""


def connect():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.executescript(SCHEMA)
    return con


def num(v, default=0.0):
    if v is None or v == "":
        return default
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def dstr(v):
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if v is None:
        return ""
    s = str(v)
    return s[:10] if re.match(r"^\d{4}-\d{2}-\d{2}", s) else s


def read_report(path):
    """يقرا تقرير اكسيل ويطلع (periods, items, cats, whs, issues)."""
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    periods, items, cats, whs, issues = [], [], [], [], []

    report_date = ""
    if "Summary" in wb.sheetnames:
        for row in wb["Summary"].iter_rows(min_row=1, max_row=4, values_only=True):
            cell = row[0]
            if cell and "تاريخ التقرير" in str(cell):
                m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(cell))
                if m:
                    report_date = "%s-%02d-%02d" % (m.group(3), int(m.group(2)), int(m.group(1)))

    # شيتات الـ Snapshot: اسمها شركة-فترة، وأول صف فيه Whs و Item number
    for name in wb.sheetnames:
        ws = wb[name]
        header = [str(c).strip() if c is not None else "" for c in
                  next(ws.iter_rows(min_row=1, max_row=1, values_only=True), [])]
        if "Whs" not in header or "Item number" not in header:
            continue
        if "-" not in name:
            continue
        company, period = name.rsplit("-", 1)
        periods.append((period, report_date, os.path.basename(path), datetime.now().isoformat(timespec="seconds")))
        idx = {h: i for i, h in enumerate(header) if h}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row is None or idx.get("Item number", 0) >= len(row):
                continue
            item = row[idx["Item number"]]
            if item is None or str(item).strip() == "":
                continue
            if str(item).strip().startswith("الإجمالي"):
                continue
            if not str(row[idx.get("Whs", 0)] or "").strip():
                continue
            items.append((
                company, period,
                str(row[idx.get("Whs", 0)] or "").strip(),
                str(item).strip(),
                str(row[idx.get("Category", 4)] or "").strip(),
                num(row[idx["Price"]]) if "Price" in idx else 0.0,
                num(row[idx["On-hand"]]) if "On-hand" in idx else 0.0,
                num(row[idx["Total Value 60"]]) if "Total Value 60" in idx else 0.0,
                str(row[idx.get("Lines", 0)] or "").strip(),
                dstr(row[idx["L rec"]]) if "L rec" in idx else "",
                dstr(row[idx["L iss"]]) if "L iss" in idx else "",
            ))

    # By Category / By Warehouse
    if "By Category" in wb.sheetnames:
        for row in wb["By Category"].iter_rows(min_row=4, values_only=True):
            if not row or not row[0]:
                continue
            comp = str(row[0]).strip()
            if comp.startswith("إجمالي"):
                continue
            period = periods[0][0] if periods else ""
            cats.append((comp, period, str(row[1] or "").strip(), int(num(row[2])), num(row[3]),
                         num(row[4]), num(row[5]), num(row[6]), num(row[7]), num(row[8])))

    if "By Warehouse" in wb.sheetnames:
        for row in wb["By Warehouse"].iter_rows(min_row=4, values_only=True):
            if not row or not row[0]:
                continue
            comp = str(row[0]).strip()
            if comp.startswith("إجمالي"):
                continue
            period = periods[0][0] if periods else ""
            whs.append((comp, period, str(row[1] or "").strip(), int(num(row[2])), num(row[3]),
                        num(row[4]), num(row[5]), num(row[6]), num(row[7])))

    if "Issues" in wb.sheetnames:
        for row in wb["Issues"].iter_rows(min_row=4, values_only=True):
            if not row or not row[0]:
                continue
            period = periods[0][0] if periods else ""
            issues.append((str(row[0]).strip(), period, str(row[1] or ""), str(row[2] or ""),
                           str(row[3] or ""), str(row[4] or "")))

    # كام شركة في الملف ده
    companies = sorted({p[0] for p in [(i[0],) for i in items]})
    return periods, items, cats, whs, issues, companies


def rebuild_db(report_path):
    """يبني/يحدّث قاعدة البيانات من تقرير. الشركات اللي في التقرير بس بتتبدّل."""
    periods, items, cats, whs, issues, companies = read_report(report_path)
    con = connect()
    with con:
        for comp in companies:
            con.execute("DELETE FROM items WHERE company=?", (comp,))
            con.execute("DELETE FROM cat_stats WHERE company=?", (comp,))
            con.execute("DELETE FROM wh_stats WHERE company=?", (comp,))
            con.execute("DELETE FROM issues WHERE company=?", (comp,))
        con.executemany("INSERT OR REPLACE INTO periods VALUES (?,?,?,?)", periods)
        con.executemany("INSERT INTO items VALUES (?,?,?,?,?,?,?,?,?,?,?)", items)
        con.executemany("INSERT INTO cat_stats VALUES (?,?,?,?,?,?,?,?,?,?)", cats)
        con.executemany("INSERT INTO wh_stats VALUES (?,?,?,?,?,?,?,?,?)", whs)
        con.executemany("INSERT INTO issues VALUES (?,?,?,?,?,?)", issues)
    con.close()
    return len(items), companies


# --------------------------------------------------------------------- التنسيق

def money(v, short=False):
    v = num(v)
    if short and abs(v) >= 1_000_000:
        return "%.2f مليون" % (v / 1_000_000)
    return "{:,.0f}".format(v)


def pct(v):
    return "%.1f%%" % (num(v) * 100)


def pct_signed(v):
    v = num(v) * 100
    if v < 0:
        return "\u2212%.1f%%" % abs(v)
    return "+%.1f%%" % v


def esc(s):
    return html.escape(str(s or ""))


CSS = """
:root{--navy:#1F3864;--blue:#2F5597;--light:#E8EEF7;--grey:#6B7280;--red:#B3261E;--green:#1E7B4D;--bg:#F5F7FB}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:#17202E;font-family:"Segoe UI",Tahoma,"Noto Naskh Arabic",Arial,sans-serif;font-size:15px;line-height:1.6}
header{background:linear-gradient(135deg,#1F3864,#2F5597);color:#fff;padding:18px 16px 22px}
header h1{margin:0;font-size:20px;font-weight:700}
header .sub{opacity:.85;font-size:13px;margin-top:4px}
.tabs{position:sticky;top:0;z-index:9;display:flex;gap:2px;overflow-x:auto;background:#fff;border-bottom:1px solid #E3E9F2;box-shadow:0 2px 6px rgba(16,24,40,.07);padding:0 8px}
.tabs::-webkit-scrollbar{height:0}
.tabs button{flex:0 0 auto;width:auto;margin:0;padding:13px 15px;background:transparent;color:#41506B;border:0;border-bottom:3px solid transparent;border-radius:0;font-family:inherit;font-size:14px;font-weight:600;cursor:pointer;white-space:nowrap}
.tabs button:hover{color:var(--navy);background:#F5F8FE}
.tabs button[aria-selected=true]{color:var(--navy);border-bottom-color:var(--navy);background:#fff}
.tabs button:focus-visible{outline:2px solid var(--blue);outline-offset:-3px}
.tabs .n{display:inline-block;background:var(--light);color:var(--navy);border-radius:999px;padding:0 7px;font-size:12px;font-weight:700;margin-inline-start:6px}
.tabs button[aria-selected=true] .n{background:var(--navy);color:#fff}
.wrap{padding:14px 14px 40px;max-width:1120px;margin:0 auto}
.tab{display:none}
.tab.active{display:block}
.card{background:#fff;border-radius:14px;padding:14px;margin:12px 0;box-shadow:0 1px 3px rgba(16,24,40,.08)}
.kpi{display:flex;gap:10px;flex-wrap:wrap}
.kpi .box{flex:1 1 200px;background:#fff;border-radius:14px;padding:12px;box-shadow:0 1px 3px rgba(16,24,40,.08)}
.kpi .box .lbl{font-size:12px;color:var(--grey)}
.kpi .box .val{font-size:22px;font-weight:700;color:var(--navy);margin-top:2px}
.kpi .box .note{font-size:12px;color:var(--grey)}
.down{color:var(--red)}.up{color:var(--green)}
h2{font-size:16px;margin:0 0 10px;color:var(--navy)}
table{width:100%;border-collapse:collapse;font-size:13px}
th,td{padding:7px 6px;text-align:right;border-bottom:1px solid #EEF1F6;vertical-align:middle}
th{color:var(--grey);font-weight:600;font-size:12px}
tr:last-child td{border-bottom:none}
.bar{height:6px;border-radius:4px;background:var(--light);overflow:hidden;margin-top:4px}
.bar>i{display:block;height:100%;background:var(--blue);border-radius:4px}
.tot td{font-weight:700;background:#F7F9FD}
.tag{display:inline-block;background:var(--light);color:var(--navy);border-radius:999px;padding:2px 9px;font-size:12px;margin-inline-end:4px}
.muted{color:var(--grey);font-size:12px}
form.refresh label{display:block;font-size:13px;margin:10px 0 4px;color:#25324A}
input[type=file]{width:100%;background:#F7F9FD;border:1px dashed #C6D2E6;border-radius:10px;padding:9px;font-size:13px}
button{background:var(--navy);color:#fff;border:0;border-radius:10px;padding:11px 16px;font-size:15px;font-weight:600;margin-top:12px;width:100%}
button.ghost{background:#fff;color:var(--navy);border:1px solid #C6D2E6}
a.btn{display:inline-block;text-decoration:none;color:var(--navy);font-size:13px}
.log{background:#0F172A;color:#D7E3F4;border-radius:10px;padding:10px;font-size:12px;white-space:pre-wrap;direction:ltr;text-align:left;max-height:220px;overflow:auto}
.ok{background:#E7F4EC;color:#1E7B4D;border-radius:10px;padding:10px;font-size:13px;margin-bottom:10px}
.err{background:#FCE9E7;color:#B3261E;border-radius:10px;padding:10px;font-size:13px;margin-bottom:10px}
.footer{text-align:center;color:var(--grey);font-size:12px;margin-top:18px}
"""

# التبويبات: المفتاح اللي بيتبني منه الشاشة، والاسم اللي على الزرار
TABS = [
    ("overview", "نظرة عامة"),
    ("cats", "حسب التصنيف"),
    ("whs", "حسب المخزن"),
    ("items", "أعلى الأصناف"),
    ("issues", "مراجعة"),
    ("refresh", "تحديث التقرير"),
]

TAB_SCRIPT = """
(function(){
  var bar = document.getElementById('tabs');
  if (!bar) { return; }
  var btns = [].slice.call(bar.querySelectorAll('button'));
  var panes = [].slice.call(document.querySelectorAll('section.tab'));
  function names() { return btns.map(function(b) { return b.getAttribute('data-tab'); }); }
  function show(name, focus) {
    var all = names();
    if (all.indexOf(name) < 0) { name = all[0]; }
    btns.forEach(function(b) {
      var on = b.getAttribute('data-tab') === name;
      b.setAttribute('aria-selected', on ? 'true' : 'false');
      b.tabIndex = on ? 0 : -1;
      if (on && focus) { b.focus(); }
    });
    panes.forEach(function(p) { p.classList.toggle('active', p.id === 'tab-' + name); });
    if (location.hash !== '#' + name) {
      try { history.replaceState(null, '', '#' + name); } catch (e) { location.hash = name; }
    }
    window.scrollTo(0, 0);
  }
  bar.addEventListener('click', function(e) {
    var b = e.target.closest ? e.target.closest('button') : null;
    if (b) { show(b.getAttribute('data-tab'), false); }
  });
  bar.addEventListener('keydown', function(e) {
    var i = names().indexOf(document.activeElement.getAttribute('data-tab'));
    if (i < 0) { return; }
    var all = names();
    if (e.key === 'ArrowLeft') { e.preventDefault(); show(all[(i + 1) % all.length], true); }
    if (e.key === 'ArrowRight') { e.preventDefault(); show(all[(i - 1 + all.length) % all.length], true); }
  });
  window.addEventListener('hashchange', function() { show((location.hash || '').slice(1), false); });
  show((location.hash || '').slice(1), false);
})();
"""


def page(title, sections, labels=None, header_sub="", active="overview", banner=""):
    """sections: dict key -> HTML. المفاتيح من TABS، وكل واحد بيطلع شاشة (تبويب) لوحده."""
    labels = labels or dict(TABS)
    keys = [k for k, _ in TABS if k in sections]
    if not keys:
        keys = list(sections)
    if active not in keys:
        active = keys[0]
    nav = []
    for k in keys:
        label = labels.get(k, k)
        extra = ""
        if isinstance(label, tuple):
            label, extra = label
            extra = '<span class="n">%s</span>' % esc(extra)
        on = k == active
        nav.append('<button type="button" role="tab" data-tab="%s" aria-selected="%s" '
                   'aria-controls="tab-%s" tabindex="%s">%s%s</button>'
                   % (k, "true" if on else "false", k, "0" if on else "-1", esc(label), extra))
    body = []
    for k in keys:
        body.append('<section class="tab%s" id="tab-%s" role="tabpanel">%s</section>'
                    % (" active" if k == active else "", k, sections[k]))
    return """<!doctype html>
<html dir="rtl" lang="ar"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>%s</title><style>%s</style></head>
<body>
<header><h1>تقرير الديد ستوك</h1><div class="sub">%s</div></header>
<nav class="tabs" id="tabs" role="tablist">%s</nav>
<div class="wrap">%s%s
<div class="footer">البرنامج بيشتغل على جهازك — مفيش أي بيانات بتطلع على الإنترنت</div>
</div>
<script>%s</script>
</body></html>""" % (esc(title), CSS, header_sub, "".join(nav), banner, "".join(body), TAB_SCRIPT)


# --------------------------------------------------------------------- الشاشات

def dashboard(msg="", err="", active="overview"):
    con = connect()
    cur = con.cursor()
    periods = [dict(r) for r in cur.execute("SELECT * FROM periods ORDER BY period DESC")]
    total_value = num(cur.execute("SELECT SUM(value) FROM items").fetchone()[0])
    total_items = cur.execute("SELECT COUNT(*) FROM items").fetchone()[0]
    prev_total = num(cur.execute("SELECT SUM(prev_value) FROM cat_stats").fetchone()[0])
    change = total_value - prev_total
    change_pct = (change / prev_total) if prev_total else 0
    period = periods[0]["period"] if periods else ""
    rdate = periods[0]["report_date"] if periods else ""

    comps = []
    for r in cur.execute("SELECT company, COUNT(*) n, SUM(value) v FROM items GROUP BY company ORDER BY v DESC").fetchall():
        pv = num(cur.execute("SELECT SUM(prev_value) FROM cat_stats WHERE company=?", (r["company"],)).fetchone()[0])
        comps.append({"company": r["company"], "n": r["n"], "v": num(r["v"]), "pv": pv})

    cats = [dict(r) for r in cur.execute(
        "SELECT company, category, n_items, qty, value, share, prev_value, change FROM cat_stats "
        "WHERE value > 0 ORDER BY value DESC")]
    whs = [dict(r) for r in cur.execute(
        "SELECT company, whs, n_items, qty, value, share, prev_value, change FROM wh_stats "
        "ORDER BY value DESC")]
    top = [dict(r) for r in cur.execute(
        "SELECT company, whs, item, category, price, on_hand, value, l_rec, l_iss FROM items "
        "ORDER BY value DESC LIMIT 25")]
    issues = [dict(r) for r in cur.execute(
        "SELECT company, kind, whs, item, details FROM issues ORDER BY kind, company, whs, item")]
    n_issues = len(issues)
    hist = [dict(r) for r in cur.execute("SELECT period, report_date FROM periods ORDER BY period DESC LIMIT 6")]
    con.close()

    cls = "down" if change < 0 else "up"
    banner = ""
    if msg:
        banner += '<div class="ok">%s</div>' % esc(msg)
    if err:
        banner += '<div class="err">%s</div>' % esc(err)
    sections = {}
    labels = dict(TABS)

    # ---------------- نظرة عامة
    out = ['<div class="kpi">']
    out.append('<div class="box"><div class="lbl">إجمالي قيمة الديد ستوك</div><div class="val">%s</div>'
               '<div class="note">جنيه مصري</div></div>' % money(total_value))
    out.append('<div class="box"><div class="lbl">عدد الأصناف</div><div class="val">%s</div>'
               '<div class="note">%s</div></div>' % ("{:,.0f}".format(total_items),
                                                     "مخزن " + ", ".join(sorted({w["whs"] for w in whs}))[:28]))
    out.append('<div class="box"><div class="lbl">التغيير عن الفترة السابقة</div>'
               '<div class="val %s">%s</div><div class="note">%s بـ %s عن الفترة السابقة</div></div>'
               % (cls, money(abs(change)), "أقل" if change < 0 else "أكتر", pct(abs(change_pct))))
    out.append('</div>')

    out.append('<div class="card"><h2>الشركات</h2><table>')
    out.append('<tr><th>الشركة</th><th>أصناف</th><th>القيمة</th><th>التغيير</th></tr>')
    for c in comps:
        ch = c["v"] - c["pv"] if c["pv"] else 0
        out.append('<tr><td><b>%s</b></td><td>%s</td><td>%s</td><td class="%s">%s</td></tr>'
                   % (esc(c["company"]), "{:,}".format(c["n"]), money(c["v"]),
                      "down" if ch < 0 else "up", money(abs(ch))))
    out.append('<tr class="tot"><td>الإجمالي</td><td>%s</td><td>%s</td><td class="%s">%s</td></tr>'
               % ("{:,}".format(total_items), money(total_value), cls, money(abs(change))))
    out.append('</table></div>')

    if len(hist) > 1:
        out.append('<div class="card"><h2>اللقطات المحفوظة</h2><table><tr><th>الفترة</th><th>تاريخ التقرير</th></tr>')
        for h in hist:
            out.append('<tr><td>%s</td><td>%s</td></tr>' % (esc(h["period"]), esc(h["report_date"])))
        out.append('</table></div>')
    sections["overview"] = "".join(out)

    # ---------------- حسب التصنيف
    maxv = max([c["value"] for c in cats], default=1) or 1
    out = ['<div class="card"><h2>حسب التصنيف</h2><table>']
    out.append('<tr><th>التصنيف</th><th>أصناف</th><th>القيمة</th><th>%</th></tr>')
    for c in cats[:14]:
        w = max(2, int(100 * c["value"] / maxv))
        out.append('<tr><td>%s<div class="bar"><i style="width:%d%%"></i></div>'
                   '<div class="muted">%s</div></td><td>%d</td><td>%s</td><td>%s</td></tr>'
                   % (esc(c["category"].replace(" Dead stock", " ")), w, esc(c["company"]),
                      c["n_items"], money(c["value"]), pct(c["share"])))
    out.append('</table></div>')
    if len(cats) > 14:
        out.append('<div class="muted">فيه %d تصنيف في التقرير، دي أعلى 14 بالقيمة.</div>' % len(cats))
    sections["cats"] = "".join(out)
    labels["cats"] = ("حسب التصنيف", str(len(cats)))

    # ---------------- حسب المخزن
    maxw = max([w["value"] for w in whs], default=1) or 1
    out = ['<div class="card"><h2>حسب المخزن</h2><table>']
    out.append('<tr><th>المخزن</th><th>أصناف</th><th>القيمة</th><th>%</th></tr>')
    for w in whs:
        width = max(2, int(100 * w["value"] / maxw))
        out.append('<tr><td><b>%s</b> <span class="muted">%s</span>'
                   '<div class="bar"><i style="width:%d%%"></i></div></td>'
                   '<td>%d</td><td>%s</td><td>%s</td></tr>'
                   % (esc(w["whs"]), esc(w["company"]), width, w["n_items"],
                      money(w["value"]), pct(w["share"])))
    out.append('</table></div>')
    sections["whs"] = "".join(out)
    labels["whs"] = ("حسب المخزن", str(len(whs)))

    # ---------------- أعلى الأصناف
    out = ['<div class="card"><h2>أعلى 25 صنف بالقيمة</h2><table>']
    out.append('<tr><th>الصنف</th><th>مخزن</th><th>كمية</th><th>قيمة</th></tr>')
    for t in top:
        out.append('<tr><td>%s<div class="muted">%s</div></td><td>%s</td><td>%s</td><td>%s</td></tr>'
                   % (esc(t["item"]), esc(t["category"].replace(" Dead stock", "")), esc(t["whs"]),
                      "{:,.0f}".format(num(t["on_hand"])), money(t["value"])))
    out.append('</table></div>')
    sections["items"] = "".join(out)

    # ---------------- مراجعة
    out = ['<div class="card"><h2>أصناف محتاجة مراجعة</h2>']
    if issues:
        out.append('<div class="muted">%s صنف. دي الأصناف اللي البرنامج مش عارف يحسب لها قيمة صح، '
                   'شوفها في التقرير قبل ما تعتمده.</div>' % "{:,}".format(n_issues))
        out.append('<table><tr><th>المشكلة</th><th>الشركة</th><th>المخزن</th><th>الصنف</th><th>تفاصيل</th></tr>')
        for it in issues:
            out.append('<tr><td><span class="tag">%s</span></td><td>%s</td><td>%s</td><td>%s</td>'
                       '<td class="muted">%s</td></tr>'
                       % (esc(it["kind"]), esc(it["company"]), esc(it["whs"]), esc(it["item"]),
                          esc(it["details"])))
        out.append('</table>')
    else:
        out.append('<div class="ok">مفيش أصناف محتاجة مراجعة في التقرير الحالي.</div>')
    out.append('</div>')
    sections["issues"] = "".join(out)
    labels["issues"] = ("مراجعة", str(n_issues))

    # ---------------- تحديث
    out = ["""<div class="card" id="refresh"><h2>تحديث من تصدير M3 جديد</h2>
<form class="refresh" method="post" action="/refresh" enctype="multipart/form-data">
<div class="muted">ارفع تصدير المخزون من M3. البرنامج هيبني تقرير جديد ويحدّث الأرقام.
الأسعار والتصنيفات بتتوارث من التقرير الحالي (%s).</div>
<label>تصدير S.W1 (اختياري لو مش هتحدّثها)</label>
<input type="file" name="exp_sw1" accept=".xlsx">
<label>تصدير S.A.I (اختياري لو مش هتحدّثها)</label>
<input type="file" name="exp_sai" accept=".xlsx">
<button type="submit">تحديث التقرير</button>
</form></div>""" % esc(period)]
    sections["refresh"] = "".join(out)

    return page("الديد ستوك", sections, labels=labels,
                header_sub="الفترة %s &nbsp;•&nbsp; تاريخ التقرير %s" % (esc(period), esc(rdate)),
                active=active, banner=banner)


# --------------------------------------------------------------------- التحديث

def run_refresh(files, log):
    """files: dict name->(filename, bytes). بيرجّع (رسالة نجاح, خطأ)."""
    saved = {}
    for key, label in (("exp_sw1", "S.W1"), ("exp_sai", "S.A.I")):
        if key in files and files[key][1]:
            fname, blob = files[key]
            safe = re.sub(r"[^A-Za-z0-9_.\-]+", "_", fname)
            path = os.path.join(DATA, "upload_%s_%s" % (key, safe))
            with open(path, "wb") as f:
                f.write(blob)
            saved[label] = path

    if not saved:
        return None, "مفيش ملف مرفوع. اختار تصدير M3 الأول."

    prev = CURRENT_REPORT if os.path.exists(CURRENT_REPORT) else None
    out_path = os.path.join(DATA, "report_%s.xlsx" % datetime.now().strftime("%Y%m%d-%H%M%S"))

    try:
        import deadstock
    except Exception:
        return None, "مش لاقي ملف deadstock.py جنب البرنامج."

    argv = []
    for label, path in saved.items():
        argv += ["--export", path, "--company", label]
        if prev:
            argv += ["--prev", prev]
    argv += ["--out", out_path]

    buf = io.StringIO()
    try:
        with redirect_stdout(buf):
            deadstock.main(argv)
    except SystemExit as e:
        log.append(buf.getvalue())
        return None, "البرنامج وقف: %s" % (e.code if e.code not in (None, 0) else "خطأ غير معروف")
    except Exception:
        log.append(buf.getvalue())
        log.append(traceback.format_exc())
        return None, "حصل خطأ وانت بتبني التقرير. التفاصيل تحت."

    log.append(buf.getvalue())
    if not os.path.exists(out_path):
        return None, "التقرير الجديد ماتعملش."

    n_items, companies = rebuild_db(out_path)
    try:
        import shutil
        shutil.copyfile(out_path, CURRENT_REPORT)
    except Exception:
        pass
    return "تم التحديث ✔ — %s صنف في %s. التقرير الجديد محفوظ جنب البرنامج." % (
        "{:,}".format(n_items), " و ".join(companies)), None


# --------------------------------------------------------------------- السيرفر

class Handler(BaseHTTPRequestHandler):
    server_version = "DeadStock/1.0"

    def log_message(self, fmt, *args):
        pass

    def _send(self, body, code=200, ctype="text/html; charset=utf-8"):
        data = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        try:
            if self.path.startswith(PING_PATH):
                return self._send(PING_BODY, ctype="text/plain; charset=utf-8")
            if self.path.startswith("/health"):
                return self._send("ok", ctype="text/plain; charset=utf-8")
            q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
            return self._send(dashboard(msg=q.get("msg", [""])[0], err=q.get("err", [""])[0]))
        except Exception:
            return self._send("<pre>%s</pre>" % esc(traceback.format_exc()), 500)

    def do_POST(self):
        if not self.path.startswith("/refresh"):
            return self._send("not found", 404)
        length = int(self.headers.get("Content-Length") or 0)
        body = self.rfile.read(length)
        ctype = self.headers.get("Content-Type", "")
        files = {}
        try:
            msg = BytesParser(policy=email_policy).parsebytes(
                b"Content-Type: " + ctype.encode() + b"\r\nMIME-Version: 1.0\r\n\r\n" + body)
            for part in msg.iter_parts():
                name = part.get_param("name", header="content-disposition")
                filename = part.get_filename()
                if name:
                    files[name] = (filename or "", part.get_payload(decode=True) or b"")
        except Exception:
            return self._send(dashboard(err="مش قادر أقرا الملفات المرفوعة.", active="refresh"))

        log = []
        ok, err = run_refresh(files, log)
        if ok:
            return self._send(dashboard(msg=ok, active="refresh"))
        return self._send(dashboard(err=err + "\n" + "\n".join(log)[-1500:], active="refresh"))


def running_instance_url():
    """لو النسخة دي شغالة خلاص، رجّع اللينك بتاعها. بنتأكد إن السيرفر بتاعنا مش بتاع برنامج تاني."""
    try:
        with open(PORT_FILE, "r", encoding="ascii") as f:
            p = int((f.read() or "").strip())
    except Exception:
        return None
    if not p:
        return None
    url = "http://127.0.0.1:%d/" % p
    try:
        with urllib.request.urlopen(url.rstrip("/") + PING_PATH, timeout=1.0) as r:
            if r.read().decode("utf-8", "ignore").strip() == PING_BODY:
                return url
    except Exception:
        return None
    return None


def notify(text):
    """رسالة تبان للمستخدم حتى في النسخة اللي من غير كونسول."""
    print(text, flush=True)
    try:
        if os.name == "nt":
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, text, "Dead Stock", 0x00000040)
    except Exception:
        pass


def open_window(url):
    """نافذة برنامج حقيقية (Edge WebView2). بترجع False لو مش متاحة."""
    try:
        import webview
    except Exception:
        return False
    try:
        webview.create_window("تقرير الديد ستوك", url, width=1280, height=860, min_size=(900, 600))
        webview.start()
        return True
    except Exception:
        return False


def main():
    no_browser = "--no-browser" in sys.argv
    if not os.path.exists(DB_PATH):
        src = CURRENT_REPORT if os.path.exists(CURRENT_REPORT) else None
        if src:
            rebuild_db(src)
    url = running_instance_url()
    if url:
        # النسخة دي شغالة خلاص: افتح نافذة على نفس السيرفر واقفل بهدوء
        print("تطبيق الديد ستوك شغال خلاص على %s" % url, flush=True)
        if not no_browser:
            if not open_window(url):
                notify("The app window could not open on this PC (WebView2 runtime missing). "
                       "Open http://127.0.0.1:%d/ in a browser instead." % int(url.rsplit(":", 1)[1].strip("/")))
        return

    # مش بنحجز بورت ثابت: بنسيب النظام يدينا بورت فاضي عشان منصطدمش ببرنامج تاني.
    srv = None
    for p in ([PORT] if PORT else []) + [0, 0, 0]:
        try:
            srv = ThreadingHTTPServer(("127.0.0.1", p), Handler)
            break
        except OSError:
            srv = None
    if srv is None:
        print("Could not start the local server on this PC.", flush=True)
        return
    port = srv.server_address[1]
    url = "http://127.0.0.1:%d/" % port
    try:
        with open(PORT_FILE, "w", encoding="ascii") as f:
            f.write(str(port))
    except Exception:
        pass
    print("تطبيق الديد ستوك شغال على %s" % url, flush=True)
    threading.Thread(target=srv.serve_forever, daemon=True).start()

    if no_browser:
        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            pass
        return

    # الطريق الطبيعي: نافذة برنامج. مفيش متصفح هنا خالص.
    if open_window(url):
        return

    # لو WebView2 أو pywebview مش موجودين: متصفح مرة واحدة مع سبب واضح.
    notify("The app window needs the Microsoft Edge WebView2 runtime, and it is missing on this PC. "
           "The report will open in your browser instead. Install WebView2 from Microsoft and run the app again to get a window.")
    try:
        webbrowser.open(url)
    except Exception:
        pass
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
