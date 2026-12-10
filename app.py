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
import json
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

# --------------------------------------------------------------------- اللغة / language
LANG = "ar"          # "ar" أو "en" — بتتحفظ في config.json
LANG_PAIRS = [('تقرير الديد ستوك', 'Dead Stock Report'), ('البرنامج بيشتغل على جهازك — مفيش أي بيانات بتطلع على الإنترنت', 'Runs on your machine — no data goes to the internet'), ('إجمالي قيمة الديد ستوك', 'Total dead stock value'), ('التغيير عن الفترة السابقة', 'Change vs previous period'), ('أعلى 25 صنف بالقيمة', 'Top 25 items by value'), ('مفيش أصناف محتاجة مراجعة في التقرير الحالي.', 'No items need review in the current report.'), ('أصناف محتاجة مراجعة', 'Items needing review'), ('اللقطات المحفوظة', 'Saved snapshots'), ('تحديث من تصدير M3 جديد', 'Update from a new M3 export'), ('ارفع تصدير المخزون من M3. البرنامج هيبني تقرير جديد ويحدّث الأرقام.', 'Upload the inventory export from M3. The program builds a new report and updates the figures.'), ('تصدير S.W1 (اختياري لو مش هتحدّثها)', 'S.W1 export (optional if you are not updating it)'), ('تصدير S.A.I (اختياري لو مش هتحدّثها)', 'S.A.I export (optional if you are not updating it)'), ('أو ضيف لقطات قديمة (تقرير قديم فيه شيتات زي S.W1-150626) عشان المقارنة بين تاريخين والترند الربع سنوي يشتغلوا.', 'Or add old snapshots (an older report with sheets like S.W1-150626) so the two-date comparison and the quarterly trend work.'), ('لقطات قديمة (اختياري)', 'Old snapshots (optional)'), ('إضافة اللقطات', 'Add the snapshots'), ('تحديث التقرير', 'Update report'), ('ملخص الشركات', 'Company summary'), ('حسب التصنيف', 'By category'), ('حسب المخزن', 'By warehouse'), ('أعلى الأصناف', 'Top items'), ('نظرة عامة', 'Overview'), ('مراجعة', 'Review'), ('منتج تام', 'Finished goods'), ('نصف مصنع', 'Semi-finished'), ('تحت التشغيل', 'In progress'), ('غير محدد', 'Unclassified'), ('خام', 'Raw material'), ('زي الشيت', 'Like the sheet'), ('جدول', 'Table'), ('رسم', 'Chart'), ('بطاقات', 'Cards'), ('مفيش بيانات كفاية للرسم.', 'Not enough data to draw a chart.'), ('مفيش لقطات محفوظة لسه.', 'No snapshots saved yet.'), ('الشركتين مع بعض', 'Both companies'), ('الشركتين', 'Both companies'), ('عدد الأصناف', 'Number of items'), ('تاريخ التقرير', 'Report date'), ('الشركات', 'Companies'), ('الشركة', 'Company'), ('الشكل', 'Layout'), ('النوع', 'Type'), ('المخزن', 'Warehouse'), ('الفرق', 'Change'), ('الإجمالي', 'Total'), ('أصناف', 'Items'), ('القيمة', 'Value'), ('التغيير', 'Change'), ('الصنف', 'Item'), ('مخزن', 'Warehouse'), ('كمية', 'Qty'), ('قيمة', 'Value'), ('التصنيف', 'Category'), ('المشكلة', 'Issue'), ('تفاصيل', 'Details'), ('الفترة', 'Period'), ('جنيه مصري', 'EGP'), ('اعرض', 'Show'), ('الديد ستوك', 'Dead Stock'), ('مفيش ملف مرفوع. اختار تصدير M3 الأول.', 'No file uploaded. Choose the M3 export first.'), ('مش لاقي ملف deadstock.py جنب البرنامج.', 'Cannot find deadstock.py next to the program.'), ('حصل خطأ وانت بتبني التقرير. التفاصيل تحت.', 'Something went wrong while building the report. Details below.'), ('التقرير الجديد ماتعملش.', 'The new report was not created.'), ('مفيش لقطات في الملف ده — لازم شيتات باسم الشركة والفترة، زي S.W1-150626.', 'No snapshots in this file - it needs sheets named company-period, like S.W1-150626.'), ('خطأ غير معروف', 'unknown error'), ('مش قادر أقرا الملفات المرفوعة.', 'Cannot read the uploaded files.'), ('<label>من ', '<label>From '), ('<label>إلى ', '<label>To '), ('الأصناف المرشحة', 'Candidates'), ('رفع تصدير جديد', 'Upload a new export'), ('التغييرات', 'Changes'), ('الأصناف', 'Items'), ('ملاحظات', 'Notes'), ('مفيش بيانات كفاية للرسم.', 'Not enough data to draw a chart.'), ('السعر صفر في التقرير السابق', 'Price is zero in the previous report'), ('سعر = صفر', 'Price = 0'), ('ناقص سعر', 'Missing price'), ('ناقص تصنيف', 'Missing category'), ('السعر صفر في التقرير السابق ومفيش سعر بديل', 'Price is zero in the previous report and there is no fallback price'), ('مفيش سعر للصنف — القيمة اتحسبت صفر', 'No price for this item - its value was counted as zero'), ('الصنف مش متصنّف', 'Item has no category'), ('متابعة', 'Tracked'), ('اتنقل مخزن', 'Moved warehouse'), ('%vs ', '% vs '), ('مصدر الرقم', 'Source of this figure'), ('الكمية', 'Qty'), ('من التقرير', 'From report'), ('آخر صرف', 'Last issue'), ('سعر', 'Price'), ('جنيه', 'EGP'), ('مفيش أصناف مطابقة.', 'No matching items.'), ('بيعرض أول 400 صنف.', 'Showing the first 400 items.'), ('مفيش تقرير محفوظ.', 'No saved report.'), ('صنف', 'items'), ('خلاصة سريعة', 'Quick summary'), ('أصناف خرجت من التقرير', 'Items dropped from the report'), ('أصناف مرشحة تدخل الديد ستوك', 'Candidates to enter dead stock'), ('حاجات محتاجة مراجعة', 'Things needing review'), ('كل الأصناف', 'All items'), ('القيمة السابقة', 'Previous value'), ('القيمة الحالية', 'Current value'), ('الكمية السابقة', 'Previous qty'), ('الكمية الحالية', 'Current qty'), ('فرق القيمة', 'Value difference'), ('النسبة', 'Share'), ('السبب', 'Reason'), ('التفاصيل', 'Details'), ('مش موجود في التصدير', 'Not in the export'), ('أصناف اتغيرت كميتها', 'Items whose quantity changed'), ('من يوم الصرف', 'Days since issue'), ('خرجوا من التقرير', 'dropped from the report'), ('احسب التقرير', 'Calculate the report'), ('التصنيف', 'Category'), ('السابقة', 'previous'), ('سابقة', 'previous'), ('شركة ', 'Company '), ('شركة', 'Company'), ('كمية حالية', 'Current qty'), ('كمية سابقة', 'Previous qty'), ('حالية', 'current')]
LANG_REGEX = [('عندك لقطة واحدة محفوظة \\(([0-9/]+)\\) — المقارنة بين تاريخين والترند الربع سنوي محتاجين لقطات أقدم\\. كل مرة ترفع تصدير جديد من تبويب «رفع تصدير جديد» الصفحة بتحفظ لقطة في المتصفح، وبعد كده تقدر تقارن بينهم\\.', 'You have one saved snapshot (\\1). The two-date comparison and the quarterly trend need older snapshots: every new export you upload saves a snapshot in this browser, and from then on you can compare them.'), ('مقارنة ([^<]+) مع ([^<]+)</h2>', 'Comparing \\1 with \\2</h2>'), ('الترند الربع سنوي — ([^<]+)</h2>', 'Quarterly trend — \\1</h2>'), ('نصيب كل نوع من ([^<]+)</h2>', 'Share of each type at \\1</h2>'), ('([^<]+) مقابل ([^<]+)</h2>', '\\1 vs \\2</h2>'), ('كان ([0-9,]+) في ([0-9/]+)', 'was \\1 on \\2'), ('>عن ([0-9]{2}/[0-9]{2}/[0-9]{4})', '>vs \\1'), ('الأساس: أصناف عليها مخزون ومفيش لها صرف في آخر (\\d+) شهر \\(Life time Issued\\)، والنوع بيتحدد من كود المخزن: FG منتج تام، RM خام، SF نصف مصنع، PR تحت التشغيل\\.', 'Basis: items with stock and no issue in the last \\1 months (Life time Issued); type comes from the warehouse code: FG finished goods, RM raw material, SF semi-finished, PR in progress.'), ('عندك لقطة واحدة محفوظة \\(([^<]+)\\) — المقارنة بين تاريخين والترند الربع سنوي محتاجين لقطات أقدم\\. ارفع التقرير القديم من تبويب «تحديث التقرير» في خانة «لقطات قديمة»، أو ابعت الملف وأنا أستورده\\.', 'You have one saved snapshot (\\1). The two-date comparison and the quarterly trend need older snapshots: add the old report in the «Update report» tab under «Old snapshots».'), ('فيه (\\d+) تصنيف في التقرير، دي أعلى 14 بالقيمة\\.', 'The report has \\1 categories; these are the top 14 by value.'), ('([0-9,]+) صنف\\. دي الأصناف اللي البرنامج مش عارف يحسب لها قيمة صح، شوفها في التقرير قبل ما تعتمده\\.', '\\1 items. The program cannot value these correctly; check them in the report before you sign off.'), ('أقل بـ ([^<]+) عن الفترة السابقة', 'down \\1 vs the previous period'), ('أكتر بـ ([^<]+) عن الفترة السابقة', 'up \\1 vs the previous period'), ('مخزن ([A-Z0-9][A-Z0-9, ]*)', 'Warehouse \\1'), ('الفترة ([^<]+) &nbsp;•&nbsp; تاريخ التقرير ([^<]+)<', 'Period \\1 &nbsp;•&nbsp; Report date \\2<'), ('الأسعار والتصنيفات بتتوارث من التقرير الحالي \\(([^<]+)\\)', 'Prices and categories carry over from the current report (\\1)'), ('تم التحديث ✔ — ([0-9,]+) صنف في ([^<]+)\\. التقرير الجديد محفوظ جنب البرنامج\\.', 'Updated ✔ — \\1 items in \\2. The new report is saved next to the program.'), ('اتضافت (\\d+) لقطة: ([^<]+) — ([0-9,]+) صنف\\.', 'Added \\1 snapshot(s): \\2 — \\3 items.'), ('البرنامج وقف: ([^<]+)<', 'The program stopped: \\1<'), ('الأساس: أصناف عليها مخزون وقيمتها أكبر من صفر، ومفيش لها صرف في آخر (\\d+) شهر\\. القيمة = الكمية × السعر في التقرير\\.', 'Basis: items with stock and a value above zero that had no issue in the last \\1 months. Value = quantity x price in the report.'), ('شركة ([A-Za-z0-9._]+)', 'Company \\1'), ('العدد: (\\d+) صنف — أصناف ليها مخزون ومش في التقرير، ومفيش صرف ولا استلام من (\\d+) يوم\\.', 'Count: \\1 items - items that have stock but are not in the report, with no issue or receipt for \\2 days.'), ('(\\d+) صنف محتاج مراجعة، و(\\d+) صنف خرجوا من التقرير لأنهم مش موجودين في تصدير M3\\.', '\\1 items need review, and \\2 dropped from the report because they are not in the M3 export.'), ('التقرير السابق \\(اختياري — لو مرفعتوش هستخدم تقرير ([^<)]+) الموجود في الصفحة\\)', 'Previous report (optional - if you skip it I use the \\1 report already in the page)'), ('ارفع تصدير المخزون من M3 لكل شركة\\.[^<]*', 'Upload the M3 inventory export for each company. The page reads the file in your browser and rebuilds the same report: quantity from the export, price and category carried over from the previous report.'), ('كل حاجة بتتحصل جوه متصفحك[^<]*', 'Everything runs inside your browser - no file goes to a server, and the page works offline. On a phone a big export takes longer.')]
_LANG_PAIRS = sorted(LANG_PAIRS, key=lambda kv: -len(kv[0]))
_LANG_REGEX = [(re.compile(a), b) for a, b in LANG_REGEX]


def load_lang():
    global LANG
    try:
        with open(os.path.join(DATA, "config.json"), encoding="utf-8") as f:
            LANG = (json.load(f).get("lang") or "ar")
    except Exception:
        LANG = "ar"
    if LANG not in ("ar", "en"):
        LANG = "ar"


def save_lang(code):
    global LANG
    if code not in ("ar", "en"):
        return
    LANG = code
    path = os.path.join(DATA, "config.json")
    try:
        with open(path, encoding="utf-8") as f:
            cfg = json.load(f)
    except Exception:
        cfg = {}
    cfg["lang"] = code
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def tr(html):
    """بيترجم نصوص الواجهة لو اللغة إنجليزي. بيانات التقرير نفسها مش بتتغير."""
    if LANG != "en":
        return html
    for pat, rep in _LANG_REGEX:
        html = pat.sub(rep, html)
    for ar, en in _LANG_PAIRS:
        if ar in html:
            html = html.replace(ar, en)
    return html


load_lang()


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
    periods_in_file = sorted({p[0] for p in periods})
    with con:
        for comp in companies:
            for per in periods_in_file:
                con.execute("DELETE FROM items WHERE company=? AND period=?", (comp, per))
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
        return ("%.2fM" if LANG == "en" else "%.2f مليون") % (v / 1_000_000)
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
.scope{margin-top:12px}
.scopebar{display:flex;gap:16px;flex-wrap:wrap;align-items:center}
.scopebar .grp{display:flex;gap:6px;align-items:center;flex-wrap:wrap}
.scopebar .lbl{font-size:12px;color:var(--grey)}
.chip{display:inline-block;text-decoration:none;color:#41506B;background:#F2F5FA;border:1px solid #E3E9F2;border-radius:999px;padding:6px 12px;font-size:13px;font-weight:600}
.chip.on{background:var(--navy);color:#fff;border-color:var(--navy)}
.dates{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-top:10px;font-size:13px}
.dates select{font-family:inherit;font-size:13px;padding:6px 8px;border-radius:8px;border:1px solid #C6D2E6;background:#F7F9FD}
button.small{width:auto;margin:0;padding:7px 14px;font-size:13px}
.basis{margin-top:8px}
.note{background:#FFF7E6;color:#8A5A00;border-radius:10px;padding:10px;font-size:13px;margin:12px 0}
.duo{display:flex;gap:12px;flex-wrap:wrap}
.duo>.card{flex:1 1 340px;min-width:300px}
.chart{display:flex;align-items:flex-end;gap:14px;padding:6px 4px 0}
.chart .col{flex:1;display:flex;flex-direction:column;justify-content:flex-end;height:100%}
.chart .stack{flex:1;display:flex;flex-direction:column;justify-content:flex-end;background:#F2F5FA;border-radius:8px 8px 0 0;overflow:hidden;min-height:6px}
.chart .seg{width:100%}
.chart .ct{font-size:12px;color:#41506B;text-align:center;margin-top:6px;font-weight:600}
.chart .cs{font-size:11px;color:var(--grey);text-align:center}
.legend{display:flex;gap:12px;flex-wrap:wrap;margin-top:10px;font-size:12px;color:#41506B}
.legend i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-inline-end:5px}
.mc-head{display:flex;justify-content:space-between;align-items:flex-start;gap:10px}
.mc-name{font-size:13px;color:var(--grey)}
.mc-big{font-size:24px;font-weight:700;color:var(--navy)}
.mc-delta{text-align:left;font-size:15px;font-weight:700}
.mc-chart{margin:8px 0 4px}
.mc-list td{padding:5px 4px}
.dot{display:inline-block;width:8px;height:8px;border-radius:50%;margin-inline-end:6px}
.tot-strip{display:flex;gap:14px;align-items:baseline;font-size:15px}
.tot-strip b{font-size:20px;color:var(--navy)}
header{position:relative}
.lang{position:absolute;inset-inline-end:14px;top:14px;background:rgba(255,255,255,.18);color:#fff;
  border:1px solid rgba(255,255,255,.4);border-radius:999px;padding:5px 13px;font-size:12.5px;
  text-decoration:none;font-weight:600}
.lang:hover{background:rgba(255,255,255,.3)}
html[dir=ltr] th,html[dir=ltr] td{text-align:left}
html[dir=ltr] .basis,html[dir=ltr] .note{text-align:left}
[data-drill]{cursor:zoom-in}
[data-drill]:hover{background:#F3F7FF}
.dlg{position:fixed;inset:0;background:rgba(15,23,42,.45);display:flex;align-items:center;justify-content:center;padding:16px;z-index:60}
.dlg .panel{background:#fff;border-radius:14px;max-width:820px;width:100%;max-height:86vh;overflow:auto;padding:16px;position:relative}
.dlg .x{position:absolute;inset-inline-end:12px;top:10px;background:#EEF2F9;color:#17202E;border:0;border-radius:8px;padding:4px 10px;font-size:14px;cursor:pointer;width:auto;margin:0}
.dlg h3{margin:0 0 8px;color:var(--navy);font-size:16px}
.dlg .src{font-size:13px;color:#25324A;margin:2px 0}
.dlg table.drill{font-size:12.5px}
.dlg .muted{font-size:12px}
"""

# التبويبات: المفتاح اللي بيتبني منه الشاشة، والاسم اللي على الزرار
TABS = [
    ("overview", "نظرة عامة"),
    ("summary", "ملخص الشركات"),
    ("cats", "حسب التصنيف"),
    ("whs", "حسب المخزن"),
    ("items", "أعلى الأصناف"),
    ("issues", "مراجعة"),
    ("refresh", "تحديث التقرير"),
]

DRILL_SCRIPT = """
(function(){
  function close(){ var d=document.getElementById('dlg'); if(d){ d.remove(); } }
  document.addEventListener('dblclick', function(e){
    var el = e.target && e.target.closest ? e.target.closest('[data-drill]') : null;
    if(!el){ return; }
    var key = el.getAttribute('data-drill');
    fetch('/?drill=' + encodeURIComponent(key)).then(function(r){ return r.text(); }).then(function(h){
      close();
      var d = document.createElement('div');
      d.className = 'dlg'; d.id = 'dlg';
      d.innerHTML = '<div class="panel"><button class="x" type="button">✕</button>' + h + '</div>';
      d.addEventListener('click', function(ev){
        if(ev.target === d || (ev.target.className || '').indexOf('x') >= 0){ close(); }
      });
      document.body.appendChild(d);
    });
  });
  document.addEventListener('keydown', function(e){ if(e.key === 'Escape'){ close(); } });
})();
"""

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


def page(title, sections, labels=None, header_sub="", active="overview", banner="", lang_link=""):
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
    html = """<!doctype html>
<html dir="%s" lang="%s"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>%s</title><style>%s</style></head>
<body>
<header><h1>تقرير الديد ستوك</h1>%s<div class="sub">%s</div></header>
<nav class="tabs" id="tabs" role="tablist">%s</nav>
<div class="wrap">%s%s
<div class="footer">البرنامج بيشتغل على جهازك — مفيش أي بيانات بتطلع على الإنترنت</div>
</div>
<script>%s</script><script>%s</script>
</body></html>""" % ("ltr" if LANG == "en" else "rtl", "en" if LANG == "en" else "ar",
                     esc(title), CSS, lang_link, header_sub, "".join(nav), banner, "".join(body), TAB_SCRIPT, DRILL_SCRIPT)
    return tr(html)


# --------------------------------------------------------------------- ملخص الشركات

# أنواع المخزون بتتحدد من كود المخزن في M3: FG منتج تام، RM خام، SF نصف مصنع، PR تحت التشغيل
TYPE_RULES = [("FG", "منتج تام"), ("RM", "خام"), ("SF", "نصف مصنع"), ("PR", "تحت التشغيل")]
TYPE_ORDER = ["منتج تام", "خام", "نصف مصنع", "تحت التشغيل", "غير محدد"]
TYPE_COLORS = {"منتج تام": "#2F5597", "خام": "#B7791F", "نصف مصنع": "#2E7D5B",
               "تحت التشغيل": "#7B5EA7", "غير محدد": "#9AA5B8"}

VIEWS = [("a", "زي الشيت"), ("b", "جدول"), ("c", "رسم"), ("d", "بطاقات")]


def whs_type(whs):
    w = (whs or "").upper()
    for suffix, label in TYPE_RULES:
        if w.endswith(suffix):
            return label
    return "غير محدد"


def no_move_days():
    try:
        with open(os.path.join(DATA, "config.json"), encoding="utf-8") as f:
            return int(json.load(f).get("no_issue_days", 365))
    except Exception:
        return 365


def period_type_totals(cur, period, rdate, days):
    """{(company, type): (n_items, value)} للأصناف اللي مفيش لها صرف في آخر days يوم."""
    sql = ("SELECT company, whs, COUNT(*) AS n, SUM(value) AS v FROM items "
           "WHERE period=? AND on_hand>0 "
           "AND (l_iss IS NULL OR l_iss='' OR julianday(l_iss) < julianday(?)-?) "
           "GROUP BY company, whs")
    out = {}
    for r in cur.execute(sql, (period, rdate, days)):
        key = (r["company"], whs_type(r["whs"]))
        n0, v0 = out.get(key, (0, 0.0))
        out[key] = (n0 + r["n"], v0 + num(r["v"]))
    return out


def dmy(d):
    """2026-06-30 -> 30/06/2026"""
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", d or "")
    return "%s/%s/%s" % (m.group(3), m.group(2), m.group(1)) if m else (d or "")


def quarter_of(d):
    m = re.match(r"^(\d{4})-(\d{2})", d or "")
    if not m:
        return None
    y, mo = int(m.group(1)), int(m.group(2))
    return ("Q%d %d" % ((mo - 1) // 3 + 1, y), y * 4 + (mo - 1) // 3)


def stacked_bars(cols, series, height=210):
    """cols: [(label, sub)]  |  series: [(type, [v0, v1, ...])]"""
    if not cols:
        return '<div class="muted">مفيش بيانات كفاية للرسم.</div>'
    totals = [sum(vals[i] for _, vals in series) for i in range(len(cols))]
    mx = max(totals) or 1
    # with a single column a full-height bar reads as a solid block, so cap it
    fill = 0.55 if len(cols) < 2 else 1.0
    out = ['<div class="chart" style="height:%dpx">' % height]
    for i, (label, sub) in enumerate(cols):
        out.append('<div class="col"><div class="stack">')
        for name, vals in series:
            v = vals[i] if i < len(vals) else 0
            if v <= 0:
                continue
            out.append('<div class="seg" style="height:%.3f%%;background:%s" title="%s: %s"></div>'
                       % (100.0 * fill * v / mx, TYPE_COLORS.get(name, "#9AA5B8"), esc(name), money(v)))
        out.append('</div><div class="ct">%s</div><div class="cs">%s</div></div>' % (esc(label), esc(sub)))
    out.append('</div><div class="legend">')
    for name, _ in series:
        out.append('<span><i style="background:%s"></i>%s</span>' % (TYPE_COLORS.get(name, "#9AA5B8"), esc(name)))
    out.append('</div>')
    return "".join(out)


def delta_chip(v):
    cls = "down" if v < 0 else ("up" if v > 0 else "muted")
    sign = "\u2212" if v < 0 else "+"
    return '<span class="%s">%s%s</span>' % (cls, sign, money(abs(v)))


def qfmt(v):
    n = num(v) or 0
    return ("{:,.0f}".format(n) if abs(n - round(n)) < 0.005 else "{:,.2f}".format(n))


def tcode(label):
    """كود النوع في لينك المصدر — عشان اللغة متأثرش على المفتاح."""
    for code, lab in TYPE_RULES:
        if lab == label:
            return code
    return "OT" if label == "غير محدد" else ""


def tlabel(code):
    for c, lab in TYPE_RULES:
        if c == code:
            return lab
    return "غير محدد" if code == "OT" else ""


def drill_html(key):
    """بيفتح مصدر رقم: الأصناف اللي وراه ومن أنهي تقرير."""
    co, _, code = (key or "").partition("|")
    ty = tlabel(code) if code else ""
    con = connect()
    cur = con.cursor()
    row = cur.execute("SELECT period, report_date FROM periods ORDER BY report_date DESC LIMIT 1").fetchone()
    if not row:
        return '<div class="muted">مفيش تقرير محفوظ.</div>'
    period, rdate = row["period"], row["report_date"]
    days = no_move_days()
    sql = ("SELECT company, whs, item, category, on_hand, price, value, l_iss FROM items "
           "WHERE period=? AND on_hand>0 AND value>0 "
           "AND (l_iss IS NULL OR l_iss='' OR julianday(l_iss) < julianday(?)-?)")
    args = [period, rdate, days]
    if co and co != "all":
        sql += " AND company=?"
        args.append(co)
    rows = [dict(r) for r in cur.execute(sql, args)]
    if ty:
        rows = [r for r in rows if whs_type(r["whs"]) == ty]
    rows.sort(key=lambda r: -(num(r["value"]) or 0))
    total = sum(num(r["value"]) or 0 for r in rows)
    head = ('<h3>مصدر الرقم</h3>'
            '<div class="src">الشركة: <b>%s</b>%s</div>'
            '<div class="src">من التقرير <b>%s</b> — تاريخ التقرير %s • %s صنف • الإجمالي <b>%s</b> جنيه</div>'
            '<div class="muted">الأساس: أصناف عليها مخزون وقيمتها أكبر من صفر، ومفيش لها صرف في آخر %d شهر. '
            'القيمة = الكمية × السعر في التقرير.</div>'
            % (esc("الشركتين" if (not co or co == "all") else co),
               (" • النوع: <b>%s</b>" % esc(ty)) if ty else "",
               esc(period), esc(dmy(rdate)), "{:,}".format(len(rows)), money(total), days // 30))
    if not rows:
        return head + '<div class="muted">مفيش أصناف مطابقة.</div>'
    out = [head, '<table class="drill"><tr><th>مخزن</th><th>الصنف</th><th>التصنيف</th>'
                 '<th>كمية</th><th>سعر</th><th>قيمة</th><th>آخر صرف</th></tr>']
    for r in rows[:400]:
        out.append('<tr><td>%s</td><td>%s</td><td class="muted">%s</td><td>%s</td><td>%s</td>'
                   '<td><b>%s</b></td><td class="muted">%s</td></tr>'
                   % (esc(r["whs"]), esc(r["item"]), esc(r["category"] or ""), qfmt(r["on_hand"]),
                      money(r["price"]), money(r["value"]), esc(dmy(r["l_iss"]) or "—")))
    out.append('</table>')
    if len(rows) > 400:
        out.append('<div class="muted">بيعرض أول 400 صنف من %s.</div>' % "{:,}".format(len(rows)))
    return "".join(out)


def summary_section(cur, co, view, frm, to):
    days = no_move_days()
    prows = [dict(r) for r in cur.execute("SELECT period, report_date FROM periods")]
    prows.sort(key=lambda r: (r["report_date"] or "", r["period"]))
    if not prows:
        return ('<div class="card"><h2>ملخص الشركات</h2><div class="muted">مفيش لقطات محفوظة لسه.</div></div>', {})

    periods = [p["period"] for p in prows]
    dates = {p["period"]: (p["report_date"] or "") for p in prows}
    if frm not in periods:
        frm = periods[-2] if len(periods) > 1 else periods[-1]
    if to not in periods:
        to = periods[-1]

    comps_all = [r[0] for r in cur.execute("SELECT DISTINCT company FROM items ORDER BY company")]
    scope = comps_all if co == "all" else [c for c in comps_all if c == co]
    if not scope:
        scope = comps_all

    cache = {}

    def tot(period):
        if period not in cache:
            cache[period] = period_type_totals(cur, period, dates.get(period, ""), days)
        return cache[period]

    def v_of(period, comps, t):
        d = tot(period)
        return sum(d.get((c, t), (0, 0.0))[1] for c in comps)

    def total_of(period, comps):
        d = tot(period)
        return sum(v for (c, _t), (_n, v) in d.items() if c in comps)

    types = [t for t in TYPE_ORDER
             if v_of(frm, scope, t) or v_of(to, scope, t)] or ["منتج تام"]

    # ------------------------------ شريط التحكم
    def url(**kw):
        q = {"co": co, "view": view, "frm": frm, "to": to}
        q.update(kw)
        return "/?" + urllib.parse.urlencode({k: v for k, v in q.items() if v}) + "#summary"

    bar = ['<div class="card scope"><div class="scopebar">']
    bar.append('<div class="grp"><span class="lbl">الشركة</span>')
    for key, label in [("all", "الشركتين مع بعض")] + [(c, c) for c in comps_all]:
        bar.append('<a class="chip%s" href="%s">%s</a>' % (" on" if (co == key or (co not in comps_all + ["all"] and key == "all")) else "", url(co=key), esc(label)))
    bar.append('</div><div class="grp"><span class="lbl">الشكل</span>')
    for key, label in VIEWS:
        bar.append('<a class="chip%s" href="%s">%s</a>' % (" on" if view == key else "", url(view=key), esc(label)))
    bar.append('</div></div>')
    bar.append('<form class="dates" method="get" action="/#summary">'
               '<input type="hidden" name="co" value="%s"><input type="hidden" name="view" value="%s">'
               '<label>من <select name="frm">%s</select></label>'
               '<label>إلى <select name="to">%s</select></label>'
               '<button type="submit" class="ghost small">اعرض</button></form>'
               % (esc(co), esc(view),
                  "".join('<option value="%s"%s>%s</option>' % (p, " selected" if p == frm else "", esc(dmy(dates[p]) or p)) for p in periods),
                  "".join('<option value="%s"%s>%s</option>' % (p, " selected" if p == to else "", esc(dmy(dates[p]) or p)) for p in periods)))
    bar.append('<div class="muted basis">الأساس: أصناف عليها مخزون ومفيش لها صرف في آخر %d شهر (Life time Issued)، '
               'والنوع بيتحدد من كود المخزن: FG منتج تام، RM خام، SF نصف مصنع، PR تحت التشغيل.</div>' % (days // 30))
    bar.append('</div>')
    head = "".join(bar)

    if len(periods) < 2:
        head += ('<div class="note">عندك لقطة واحدة محفوظة (%s) — المقارنة بين تاريخين والترند الربع سنوي '
                 'محتاجين لقطات أقدم. ارفع التقرير القديم من تبويب «تحديث التقرير» في خانة «لقطات قديمة»، '
                 'أو ابعت الملف وأنا أستورده.</div>' % esc(dmy(dates.get(to, ""))))

    # ------------------------------ أرقام مشتركة
    rows = []
    for c in scope:
        for t in types:
            rows.append((c, t, v_of(frm, [c], t), v_of(to, [c], t)))
    grand_from = total_of(frm, scope)
    grand_to = total_of(to, scope)

    # ------------------------------ الترند الربع سنوي
    quarters = {}
    for p in prows:
        q = quarter_of(p["report_date"] or "")
        if q:
            quarters[q[1]] = (q[0], p["period"], p["report_date"])
    qkeys = sorted(quarters)[-6:]
    qcols = [(quarters[k][0], dmy(quarters[k][2])) for k in qkeys]
    qseries = []
    for t in types:
        qseries.append((t, [v_of(quarters[k][1], scope, t) for k in qkeys]))

    sections = {}

    # ------------------------------ (أ) زي الشيت
    a = [head, '<div class="duo">']
    for c in scope:
        a.append('<div class="card"><h2>%s dead stock</h2><table>'
                 '<tr><th>المخزن</th><th>%s</th><th>%s</th><th>الفرق</th></tr>'
                 % (esc(c), esc(dmy(dates.get(frm, ""))), esc(dmy(dates.get(to, "")))))
        sub_from = sub_to = 0.0
        for t in types:
            v1, v2 = v_of(frm, [c], t), v_of(to, [c], t)
            sub_from += v1
            sub_to += v2
            a.append('<tr data-drill="%s|%s"><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>'
                     % (esc(c), esc(tcode(t)), esc(t), money(v1), money(v2), delta_chip(v2 - v1)))
        a.append('<tr class="tot" data-drill="%s|"><td>الإجمالي</td><td>%s</td><td>%s</td><td>%s</td></tr></table></div>'
                 % (esc(c), money(sub_from), money(sub_to), delta_chip(sub_to - sub_from)))
    a.append('</div>')
    a.append('<div class="card"><h2>الترند الربع سنوي — %s</h2>%s</div>'
             % (esc("الشركتين" if co == "all" else co), stacked_bars(qcols, qseries)))
    sections["a"] = "".join(a)

    # ------------------------------ (ب) جدول
    b = [head, '<div class="card"><h2>مقارنة %s مع %s</h2><table>'
         '<tr><th>الشركة</th><th>النوع</th><th>%s</th><th>%s</th><th>الفرق</th><th>&#37;</th></tr>'
         % (esc(dmy(dates.get(to, ""))), esc(dmy(dates.get(frm, ""))),
            esc(dmy(dates.get(frm, ""))), esc(dmy(dates.get(to, ""))))]
    for c in scope:
        c_from = c_to = 0.0
        for t in types:
            v1, v2 = v_of(frm, [c], t), v_of(to, [c], t)
            c_from += v1
            c_to += v2
            pct = ("%+.1f%%" % (100.0 * (v2 - v1) / v1)) if v1 else "—"
            b.append('<tr data-drill="%s|%s"><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td class="muted">%s</td></tr>'
                     % (esc(c), esc(tcode(t)), esc(c), esc(t), money(v1), money(v2), delta_chip(v2 - v1), pct))
        b.append('<tr class="tot" data-drill="%s|"><td>%s</td><td>الإجمالي</td><td>%s</td><td>%s</td><td>%s</td><td></td></tr>'
                 % (esc(c), esc(c), money(c_from), money(c_to), delta_chip(c_to - c_from)))
    if len(scope) > 1:
        b.append('<tr class="tot" data-drill="all|"><td colspan="2">الشركتين</td><td>%s</td><td>%s</td><td>%s</td><td></td></tr>'
                 % (money(grand_from), money(grand_to), delta_chip(grand_to - grand_from)))
    b.append('</table></div>')

    b.append('<div class="card"><h2>نصيب كل نوع من %s</h2><table>' % esc(dmy(dates.get(to, ""))))
    for t in types:
        v = v_of(to, scope, t)
        share = (100.0 * v / grand_to) if grand_to else 0
        b.append('<tr><td>%s<div class="bar"><i style="width:%.1f%%;background:%s"></i></div></td>'
                 '<td>%s</td><td>%s</td></tr>'
                 % (esc(t), share, TYPE_COLORS.get(t, "#9AA5B8"), money(v), "%.1f%%" % share))
    b.append('</table></div>')
    sections["b"] = "".join(b)

    # ------------------------------ (ج) رسم
    c_html = [head]
    c_html.append('<div class="card"><h2>الترند الربع سنوي — %s</h2>%s</div>'
                  % (esc("الشركتين" if co == "all" else co), stacked_bars(qcols, qseries, height=260)))
    c_html.append('<div class="card"><h2>%s مقابل %s</h2><div class="kpi">' % (esc(dmy(dates.get(to, ""))), esc(dmy(dates.get(frm, "")))))
    for c in scope:
        v1, v2 = total_of(frm, [c]), total_of(to, [c])
        c_html.append('<div class="box" data-drill="%s|"><div class="lbl">%s</div><div class="val">%s</div>'
                      '<div class="note">كان %s في %s &nbsp;•&nbsp; %s</div></div>'
                      % (esc(c), esc(c), money(v2), money(v1), esc(dmy(dates.get(frm, ""))), delta_chip(v2 - v1)))
    if len(scope) > 1:
        c_html.append('<div class="box"><div class="lbl">الشركتين</div><div class="val">%s</div>'
                      '<div class="note">كان %s &nbsp;•&nbsp; %s</div></div>'
                      % (money(grand_to), money(grand_from), delta_chip(grand_to - grand_from)))
    c_html.append('</div></div>')
    sections["c"] = "".join(c_html)

    # ------------------------------ (د) بطاقات
    d = [head, '<div class="duo">']
    for c in scope:
        v1, v2 = total_of(frm, [c]), total_of(to, [c])
        d.append('<div class="card" data-drill="%s|"><div class="mc-head"><div><div class="mc-name">%s</div>'
                 '<div class="mc-big">%s</div></div><div class="mc-delta">%s<div class="muted">عن %s</div></div></div>'
                 % (esc(c), esc(c), money(v2), delta_chip(v2 - v1), esc(dmy(dates.get(frm, "")))))
        d.append('<div class="mc-chart">%s</div>' % stacked_bars(
            qcols, [(t, [v_of(quarters[k][1], [c], t) for k in qkeys]) for t in types], height=120))
        d.append('<table class="mc-list">')
        for t in types:
            t1, t2 = v_of(frm, [c], t), v_of(to, [c], t)
            share = (100.0 * t2 / v2) if v2 else 0
            d.append('<tr><td><i class="dot" style="background:%s"></i>%s</td><td>%s</td>'
                     '<td class="muted">%s</td><td>%s</td></tr>'
                     % (TYPE_COLORS.get(t, "#9AA5B8"), esc(t), money(t2), "%.0f%%" % share, delta_chip(t2 - t1)))
        d.append('</table></div>')
    d.append('</div>')
    if len(scope) > 1:
        d.append('<div class="card tot-strip"><span>الشركتين مع بعض</span><b>%s</b>'
                 '<span class="muted">عن %s</span>%s</div>'
                 % (money(grand_to), esc(dmy(dates.get(frm, ""))), delta_chip(grand_to - grand_from)))
    sections["d"] = "".join(d)

    body = sections.get(view) or sections["b"]
    labels = {"summary": ("ملخص الشركات", "{:,}".format(len(periods)))}
    return body, labels

# --------------------------------------------------------------------- الشاشات

def dashboard(msg="", err="", active="overview", co="all", view="b", frm="", to=""):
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
    try:
        summary_html, summary_labels = summary_section(cur, co, view, frm, to)
    except Exception:
        summary_html, summary_labels = ('<div class="err">%s</div>' % esc(traceback.format_exc()), {})
    con.close()

    cls = "down" if change < 0 else "up"
    banner = ""
    if msg:
        banner += '<div class="ok">%s</div>' % esc(msg)
    if err:
        banner += '<div class="err">%s</div>' % esc(err)
    sections = {}
    labels = dict(TABS)
    sections["summary"] = summary_html
    labels.update(summary_labels or {})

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
</form>
<form class="refresh" method="post" action="/refresh" enctype="multipart/form-data">
<div class="muted">أو ضيف لقطات قديمة (تقرير قديم فيه شيتات زي S.W1-150626) عشان المقارنة بين تاريخين والترند الربع سنوي يشتغلوا.</div>
<label>لقطات قديمة (اختياري)</label>
<input type="file" name="old_report" accept=".xlsx">
<button type="submit" class="ghost">إضافة اللقطات</button>
</form></div>""" % esc(period)]
    sections["refresh"] = "".join(out)

    lq = {"lang": "en" if LANG == "ar" else "ar", "co": co, "view": view, "frm": frm, "to": to}
    lang_link = '<a class="lang" href="/?%s#%s">%s</a>' % (
        urllib.parse.urlencode({k: v for k, v in lq.items() if v}), esc(active),
        "English" if LANG == "ar" else "العربية")
    return page("الديد ستوك", sections, labels=labels,
                header_sub="الفترة %s &nbsp;•&nbsp; تاريخ التقرير %s" % (esc(period), esc(rdate)),
                active=active, banner=banner, lang_link=lang_link)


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


def import_snapshots(path):
    """يضيف لقطات قديمة (شيتات شركة-فترة) من غير ما يلمس اللقطة الحالية."""
    periods, items, cats, whs, issues, companies = read_report(path)
    if not periods:
        return None, "مفيش لقطات في الملف ده — لازم شيتات باسم الشركة والفترة، زي S.W1-150626."
    con = connect()
    with con:
        for p in periods:
            con.execute("INSERT OR REPLACE INTO periods VALUES (?,?,?,?)", p)
            con.execute("DELETE FROM items WHERE period=?", (p[0],))
        con.executemany("INSERT INTO items VALUES (?,?,?,?,?,?,?,?,?,?,?)", items)
    con.close()
    ds = sorted({p[0] for p in periods})
    return "اتضافت %d لقطة: %s — %s صنف." % (len(ds), "، ".join(ds), "{:,}".format(len(items))), None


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
            if q.get("lang", [""])[0] in ("ar", "en"):
                save_lang(q.get("lang", [""])[0])
            if q.get("drill"):
                return self._send(tr(drill_html(q.get("drill", [""])[0])), ctype="text/html; charset=utf-8")
            return self._send(dashboard(msg=q.get("msg", [""])[0], err=q.get("err", [""])[0],
                                        co=q.get("co", ["all"])[0], view=q.get("view", ["b"])[0],
                                        frm=q.get("frm", [""])[0], to=q.get("to", [""])[0]))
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

        if "old_report" in files and files["old_report"][1]:
            fname, blob = files["old_report"]
            safe = re.sub(r"[^A-Za-z0-9_.\-]+", "_", fname or "snapshots.xlsx")
            path = os.path.join(DATA, "import_%s" % safe)
            with open(path, "wb") as f:
                f.write(blob)
            ok, err = import_snapshots(path)
            if ok:
                return self._send(dashboard(msg=ok, active="summary"))
            return self._send(dashboard(err=err, active="summary"))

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
        webview.create_window("Dead Stock Report" if LANG == "en" else "تقرير الديد ستوك", url, width=1280, height=860, min_size=(900, 600))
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
