#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Dead Stock report builder  |  تقرير الديد ستوك
================================================
يبني تقرير الديد ستوك من تصدير M3 (Sheet0 + Inventory History) بدل ما تعمله بايدك.

    python deadstock.py --export "export.xlsx" --prev "dead stock.xlsx" --out "report.xlsx"

المكتبة المطلوبة: openpyxl فقط.
"""

import argparse
import datetime as dt
import json
import os
import re
import sys

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit(
        "مكتبة openpyxl مش متسطّبة.\n"
        "شغّل:  pip install openpyxl\n"
        "(or: py -m pip install openpyxl)"
    )

# ---------------------------------------------------------------- ألوان وستايل
NAVY = "1F3864"
BLUE = "2F5597"
LIGHT = "D9E2F3"
GREY = "F2F2F2"
YELLOW = "FFF2CC"
RED = "FCE4E4"
GREEN = "E2EFDA"

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header(ws, row, ncols, fill=NAVY, height=30):
    ws.row_dimensions[row].height = height
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def style_title(ws, row, text, ncols, size=14, fill=LIGHT, color=NAVY):
    ws.cell(row=row, column=1, value=text)
    ws.cell(row=row, column=1).font = Font(bold=True, size=size, color=color)
    ws.cell(row=row, column=1).fill = PatternFill("solid", fgColor=fill)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max(2, ncols))
    ws.cell(row=row, column=1).alignment = Alignment(horizontal="right", vertical="center",
                                                     readingOrder=2)
    ws.row_dimensions[row].height = 24


def style_section(ws, row, text, ncols):
    style_title(ws, row, text, ncols, size=11, fill=GREY, color=NAVY)


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ---------------------------------------------------------------- أدوات مساعدة
def norm(x):
    """توحيد النص للمقارنة: بدون مسافات زيادة، حروف كبيرة."""
    if x is None:
        return ""
    return re.sub(r"\s+", " ", str(x)).strip().upper()


def clean_text(x):
    if x is None:
        return ""
    return re.sub(r"\s+", " ", str(x)).strip()


def to_date(v):
    """يحوّل أي خلية تاريخ (datetime / نص / رقم سيريال) لتاريخ."""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)):
        if 20000 < v < 80000:  # Excel serial
            return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
        return None
    s = str(v).strip()
    if not s or s in ("0", "-", "None"):
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y",
                "%d.%m.%Y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(s[:19], fmt).date()
        except ValueError:
            continue
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def to_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def is_error_value(v):
    return isinstance(v, str) and v.strip().startswith("#")


def parse_sheet_date(name):
    """يحوّل اسم شيت تاريخ (311026 / 15-06-26 / 15-01-2026 / 28-02) لتاريخ."""
    s = name.strip()
    if not re.fullmatch(r"[\d\-\./]+", s):
        return None
    parts = [p for p in re.split(r"[\-\./]", s) if p]
    try:
        if len(parts) == 1 and len(parts[0]) == 6:
            d, m, y = int(parts[0][:2]), int(parts[0][2:4]), int(parts[0][4:])
            y += 2000
        elif len(parts) == 3:
            d, m = int(parts[0]), int(parts[1])
            y = int(parts[2])
            if len(parts[2]) <= 2:
                y += 2000
        elif len(parts) == 2:
            d, m = int(parts[0]), int(parts[1])
            y = None
        else:
            return None
        if not (1 <= d <= 31 and 1 <= m <= 12):
            return None
        if y is None:
            return ("no_year", m, d)
        return dt.date(y, m, d)
    except (ValueError, IndexError):
        return None


# ---------------------------------------------------------------- قراءة تصدير M3
EXPORT_COLS = {
    "whs": ["WHS", "WH"],
    "item": ["ITEM NUMBER", "ITEM NO", "ITEM"],
    "name": ["NAME", "DESCRIPTION", "ITEM NAME"],
    "onhand": ["ON-HAND", "ON HAND", "ONHAND", "ON HAND QTY"],
    "loc": ["LOCATION"],
    "lot": ["LOT NUMBER", "LOT NO", "LOT"],
    "alloc": ["ALLOCATBLE", "ALLOCATABLE", "ALLOC QTY"],
    "sts": ["STS", "STATUS"],
    "price": ["PRICE", "PRICE 60", "UNIT PRICE"],
}


def find_header_row(ws, must_have=("ITEM NUMBER",), scan=12):
    for r in range(1, min(scan, ws.max_row) + 1):
        vals = [norm(c.value) for c in ws[r]]
        if all(any(h in v for v in vals) for h in must_have):
            return r, vals
    return None, None


def col_index(header_vals, names, last=False):
    """يرجّع إندكس (0-based) لأول/آخر عمود اسمه من names."""
    hits = []
    for i, h in enumerate(header_vals):
        for n in names:
            if h == n or h.startswith(n + " ") or h.startswith(n):
                hits.append(i)
                break
    if not hits:
        return None
    return hits[-1] if last else hits[0]


def read_inventory(path):
    """يقرأ تصدير M3: الشيت اللي فيه Item number + On-hand (+ شيت الهيستوري اختياري)."""
    if str(path).lower().endswith(".xls"):
        sys.exit(
            "الملف ده .xls مش .xlsx — افتحه في Excel واعمله Save As → Excel Workbook (*.xlsx)\n"
            "وبعدين شغّل البرنامج عليه تاني."
        )
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    main_ws = None
    for ws in wb.worksheets:
        hr, hvals = find_header_row(ws, ("ITEM NUMBER",))
        if hr is None:
            continue
        if col_index(hvals, EXPORT_COLS["onhand"]) is not None:
            main_ws = (ws, hr, hvals)
            break
    if main_ws is None:
        names = ", ".join(wb.sheetnames)
        wb.close()
        sys.exit(
            "مش لاقي شيت المخزون في الملف (محتاج عمود Item number + On-hand).\n"
            "الشيتات الموجودة: " + names
        )

    ws, hr, hvals = main_ws
    idx = {k: col_index(hvals, v) for k, v in EXPORT_COLS.items()}
    idx["lrec"] = col_index(hvals, ["L REC"], last=True)
    idx["liss"] = col_index(hvals, ["L ISS"], last=True)
    if idx["lrec"] is None or idx["liss"] is None:
        # بعض التصديرات بتسميها Last receipt / Last issue
        idx["lrec"] = idx["lrec"] if idx["lrec"] is not None else col_index(hvals, ["LAST RECEIPT"])
        idx["liss"] = idx["liss"] if idx["liss"] is not None else col_index(hvals, ["LAST ISSUE"])

    missing = [k for k in ("whs", "item", "onhand") if idx[k] is None]
    if missing:
        wb.close()
        sys.exit("أعمدة ناقصة في شيت المخزون: " + ", ".join(missing))

    def get(row, key):
        i = idx.get(key)
        if i is None or i >= len(row):
            return None
        return row[i]

    rows = []
    for row in ws.iter_rows(min_row=hr + 1, values_only=True):
        item = get(row, "item")
        if item is None or str(item).strip() == "":
            continue
        oh = to_num(get(row, "onhand"))
        rows.append({
            "whs": clean_text(get(row, "whs")),
            "item": clean_text(item),
            "key": norm(item),
            "name": clean_text(get(row, "name")),
            "loc": clean_text(get(row, "loc")),
            "lot": clean_text(get(row, "lot")),
            "alloc": to_num(get(row, "alloc")),
            "sts": clean_text(get(row, "sts")),
            "onhand": oh if oh is not None else 0.0,
            "lrec": to_date(get(row, "lrec")),
            "liss": to_date(get(row, "liss")),
            "price": to_num(get(row, "price")),
        })
    wb.close()
    if not rows:
        sys.exit("شيت المخزون فاضي — مفيش صفوف.")
    return rows


def aggregate(rows, warehouses=None):
    """يجمع سطور المخزون على مستوى (مخزن + صنف)."""
    agg = {}
    for r in rows:
        if warehouses and norm(r["whs"]) not in warehouses:
            continue
        k = (norm(r["whs"]), r["key"])
        a = agg.get(k)
        if a is None:
            a = agg[k] = {
                "whs": r["whs"], "item": r["item"], "key": r["key"], "name": r["name"],
                "loc": r["loc"], "lots": set(), "onhand": 0.0,
                "lrec": None, "liss": None, "price": None,
            }
        a["onhand"] += r["onhand"] or 0.0
        if r["lot"]:
            a["lots"].add(r["lot"])
        for f in ("lrec", "liss"):
            v = r[f]
            if v and (a[f] is None or v > a[f]):
                a[f] = v
        if a["price"] is None and r["price"]:
            a["price"] = r["price"]
        if not a["name"] and r["name"]:
            a["name"] = r["name"]
    return agg


# ---------------------------------------------------------------- قراءة التقرير السابق
REG_COLS = {
    "whs": ["WHS", "WH"],
    "item": ["ITEM NUMBER", "ITEM NAME"],
    "onhand": ["ON-HAND", "ON HAND"],
    "check": ["CHECK ON HAND"],
    "category": ["CATEGORY", "CAT."],
    "price": ["PRICE 60", "PRICE"],
    "value": ["TOTAL VALUE 60", "TOTAL VALUE"],
    "lines": ["LINES", "LINE"],
    "lrec": ["L REC"],
    "liss": ["L ISS"],
}


def pick_latest_snapshot(wb):
    """يختار آخر شيت تاريخ في تقرير المستخدم."""
    dated = []
    for name in wb.sheetnames:
        d = parse_sheet_date(name)
        if d is None:
            continue
        dated.append((name, d))
    if not dated:
        return None, None
    years = [d.year for _, d in dated if isinstance(d, dt.date)]
    default_year = max(years) if years else dt.date.today().year
    fixed = []
    for name, d in dated:
        if isinstance(d, tuple):  # ("no_year", m, d)
            _, m, dd = d
            try:
                d = dt.date(default_year, m, dd)
            except ValueError:
                continue
        fixed.append((name, d))
    if not fixed:
        return None, None
    # استبعد الشيتات اللي تاريخها في المستقبل (ممكن يكون اسم الشيت متكتب غلط)
    today = dt.date.today() + dt.timedelta(days=7)
    recent = [t for t in fixed if t[1] <= today] or fixed
    recent.sort(key=lambda t: t[1])
    return recent[-1]


def read_register(path, sheet=None):
    """يقرأ تقرير الديد ستوك السابق (آخر شيت تاريخ) كسجل أصناف."""
    if not path:
        return [], None, None
    if str(path).lower().endswith(".xls"):
        sys.exit("تقرير الشهر اللي فات لازم يكون .xlsx (Save As من Excel).")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet:
        if sheet not in wb.sheetnames:
            sys.exit("الشيت '%s' مش موجود. المتاح: %s" % (sheet, ", ".join(wb.sheetnames)))
        ws = wb[sheet]
        asof = parse_sheet_date(sheet)
    else:
        name, asof = pick_latest_snapshot(wb)
        if name is None:
            wb.close()
            sys.exit("مش لاقي شيت تاريخ (زي 311026) في التقرير السابق.")
        ws = wb[name]

    hr, hvals = find_header_row(ws, ("ITEM NUMBER",))
    if hr is None:
        # بعض الشيتات بتسمي العمود Item Name
        hr, hvals = find_header_row(ws, ("ITEM NAME",))
    if hr is None:
        wb.close()
        sys.exit("مش لاقي رأس الجدول (Item number) في شيت %s" % ws.title)

    idx = {k: col_index(hvals, v) for k, v in REG_COLS.items()}
    if idx["item"] is None:
        wb.close()
        sys.exit("عمود Item number مش موجود في الشيت السابق.")

    def get(row, key):
        i = idx.get(key)
        if i is None or i >= len(row):
            return None
        return row[i]

    reg = []
    for row in ws.iter_rows(min_row=hr + 1, values_only=True):
        item = get(row, "item")
        if item is None or str(item).strip() == "":
            continue
        price = to_num(get(row, "price"))
        reg.append({
            "whs": clean_text(get(row, "whs")),
            "item": clean_text(item),
            "key": norm(item),
            "onhand": to_num(get(row, "onhand")) or 0.0,
            "check": to_num(get(row, "check")) or 0.0,
            "category": clean_text(get(row, "category")),
            "price": price,
            "value": to_num(get(row, "value")),
            "lines": clean_text(get(row, "lines")),
            "lrec": to_date(get(row, "lrec")),
            "liss": to_date(get(row, "liss")),
        })
    wb.close()
    return reg, asof, ws.title


def read_price_master(path):
    """أسعار من شيت Details في التقرير السابق (آخر سعر متسجل لكل صنف)."""
    prices = {}
    if not path or str(path).lower().endswith(".xls"):
        return prices
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return prices
    if "Details" not in wb.sheetnames:
        wb.close()
        return prices
    ws = wb["Details"]
    header_row = None
    for r in range(1, min(5, ws.max_row) + 1):
        vals = [norm(c.value) for c in ws[r]]
        if any(v == "ITEM NAME" for v in vals):
            header_row = r
            break
    if header_row is None:
        wb.close()
        return prices
    hvals = [norm(c.value) for c in ws[header_row]]
    price_cols = [i for i, h in enumerate(hvals)
                  if h.startswith("PRICE") and "TOTAL" not in h]
    item_i = hvals.index("ITEM NAME")
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if item_i >= len(row) or not row[item_i]:
            continue
        k = norm(row[item_i])
        for i in reversed(price_cols):
            if i < len(row):
                v = to_num(row[i])
                if v:
                    prices[k] = v
                    break
    wb.close()
    return prices


# ---------------------------------------------------------------- بناء البيانات
def build_company(label, export_path, prev_path, opts):
    inv_rows = read_inventory(export_path)
    reg, prev_asof, prev_sheet = read_register(prev_path, opts.prev_sheet)
    prices = read_price_master(prev_path)

    # المخازن: من الإعدادات، أو من التقرير السابق، أو كل المخازن
    if opts.warehouses:
        whs_filter = {norm(w) for w in opts.warehouses}
    elif reg:
        whs_filter = {norm(r["whs"]) for r in reg if r["whs"]}
    else:
        whs_filter = None

    agg = aggregate(inv_rows, whs_filter)

    # تاريخ التقرير: من الإدخال أو آخر حركة في التصدير
    dates = [d for a in agg.values() for d in (a["lrec"], a["liss"]) if d]
    asof = opts.asof or (max(dates) if dates else dt.date.today())

    reg_keys = {(norm(r["whs"]), r["key"]) for r in reg}
    reg_by_item = {}
    for r in reg:
        reg_by_item.setdefault(r["key"], []).append(r)

    rows, dropped, issues, seen = [], [], [], set()

    for r in reg:
        k = (norm(r["whs"]), r["key"])
        a = agg.get(k)
        moved = False
        if a is None:
            # الصنف اتنقل لمخزن تاني؟ ندوّر عليه في مخزن مش محجوز لصف تاني
            claimed = {norm(o["whs"]) for o in reg_by_item.get(r["key"], [])}
            cands = [v for kk, v in agg.items() if kk[1] == r["key"] and kk[0] not in claimed]
            if len(cands) == 1:
                a = cands[0]
                moved = True
            elif len(cands) > 1:
                a = max(cands, key=lambda x: x["onhand"])
                moved = True
                issues.append({"type": "اتنقل مخزن", "whs": r["whs"], "item": r["item"],
                               "detail": "الصنف موجود في أكتر من مخزن — اتاخد أكبر كمية (%s)" % a["whs"]})
        if a is None or (a["onhand"] or 0) <= 0:
            dropped.append({
                "whs": r["whs"], "item": r["item"], "qty_prev": r["onhand"],
                "value_prev": r["value"] if r["value"] is not None else
                (r["onhand"] * r["price"] if r["price"] else None),
                "category": r["category"],
                "why": "مش موجود في التصدير" if a is None else "المخزون بقى صفر/سالب",
            })
            continue
        seen.add((norm(a["whs"]), a["key"]))
        price = r["price"] if r["price"] is not None else (
            a["price"] if a["price"] is not None else prices.get(r["key"]))
        if moved:
            issues.append({"type": "اتنقل مخزن", "whs": r["whs"], "item": r["item"],
                           "detail": "المخزن في التصدير: %s" % a["whs"]})
        rows.append({
            "company": label, "whs": a["whs"], "item": r["item"], "name": a["name"],
            "category": r["category"], "qty": a["onhand"], "price": price,
            "value": (a["onhand"] * price) if price is not None else None,
            "check": r["check"], "lines": r["lines"],
            "lrec": a["lrec"] or r["lrec"], "liss": a["liss"] or r["liss"],
            "qty_prev": r["onhand"], "price_prev": r["price"],
            "value_prev": r["value"] if r["value"] is not None else
            (r["onhand"] * r["price"] if r["price"] else None),
            "status": "متابعة", "moved_from": r["whs"] if moved else "",
        })

    # مرشحين جداد: في التصدير، مش في السجل، ومحققين شرط الركود
    candidates = []
    for k, a in agg.items():
        if (a["onhand"] or 0) <= 0 or k in seen or a["key"] in reg_by_item:
            continue
        age_iss = (asof - a["liss"]).days if a["liss"] else None
        age_rec = (asof - a["lrec"]).days if a["lrec"] else None
        no_issue = age_iss is None or age_iss >= opts.no_issue_days
        no_rec = age_rec is None or age_rec >= opts.no_receipt_days
        if not (no_issue and no_rec):
            continue
        price = a["price"] if a["price"] is not None else prices.get(a["key"])
        candidates.append({
            "company": label, "whs": a["whs"], "item": a["item"], "name": a["name"],
            "qty": a["onhand"], "price": price,
            "value": (a["onhand"] * price) if price is not None else None,
            "lrec": a["lrec"], "liss": a["liss"],
            "age_iss": age_iss, "age_rec": age_rec, "loc": a["loc"],
            "lots": len(a["lots"]),
        })
    candidates.sort(key=lambda c: (-(c["value"] or 0), -(c["age_iss"] or 0), c["item"]))

    if opts.include_candidates or not reg:
        # أول مرة (مفيش تقرير سابق): ندخل المرشحين على طول عشان التقرير ميبقاش فاضي
        for c in candidates:
            rows.append({
                "company": label, "whs": c["whs"], "item": c["item"], "name": c["name"],
                "category": opts.new_category, "qty": c["qty"], "price": c["price"],
                "value": c["value"], "check": 0.0, "lines": opts.default_lines,
                "lrec": c["lrec"], "liss": c["liss"], "qty_prev": None,
                "price_prev": None, "value_prev": None, "status": "جديد", "moved_from": "",
            })

    # مشاكل
    for r in rows:
        if r["price"] is None:
            issues.append({"type": "ناقص سعر", "whs": r["whs"], "item": r["item"],
                           "detail": "مفيش سعر للصنف — القيمة اتحسبت صفر"})
        elif r["price"] == 0:
            issues.append({"type": "سعر = صفر", "whs": r["whs"], "item": r["item"],
                           "detail": "السعر صفر في التقرير السابق"})
        if not r["category"]:
            issues.append({"type": "ناقص تصنيف", "whs": r["whs"], "item": r["item"],
                           "detail": "الصنف مش متصنّف — لازم تحدد الـ Category"})

    rows.sort(key=lambda r: (-(r["value"] or 0), r["item"]))
    return {
        "label": label, "export": os.path.basename(export_path),
        "prev": os.path.basename(prev_path) if prev_path else "",
        "prev_sheet": prev_sheet, "prev_asof": prev_asof, "asof": asof,
        "rows": rows, "dropped": dropped, "candidates": candidates, "issues": issues,
        "register": reg, "agg": agg, "warehouses": whs_filter,
        "inv_count": len(inv_rows), "inv_items": len({r["key"] for r in inv_rows}),
    }


def cat_display_map(all_rows):
    """توحيد شكل التصنيف: أكتر كتابة متكررة (S.W1 dead stock Seating → S.W1 Dead stock Seating)."""
    counts = {}
    for r in all_rows:
        c = clean_text(r.get("category"))
        if c:
            counts.setdefault(norm(c), {})
            counts[norm(c)][c] = counts[norm(c)].get(c, 0) + 1
    return {k: max(v.items(), key=lambda kv: kv[1])[0] for k, v in counts.items()}


# ---------------------------------------------------------------- تجميع
def group_sum(rows, keyfn, qty_field="qty", val_field="value"):
    out = {}
    for r in rows:
        k = keyfn(r)
        g = out.setdefault(k, {"items": set(), "qty": 0.0, "value": 0.0, "missing": 0})
        g["items"].add((r.get("whs", ""), r.get("item", "")))
        g["qty"] += r.get(qty_field) or 0.0
        if r.get(val_field) is None:
            g["missing"] += 1
        else:
            g["value"] += r.get(val_field) or 0.0
    return out


def fmt_money(v):
    return v if v is not None else 0.0


def reg_value(r):
    if r.get("value") is not None:
        return r["value"]
    if r.get("price") is not None:
        return r["onhand"] * r["price"]
    return None


# ---------------------------------------------------------------- كتابة الشيتات
def write_summary(ws, results, cats, asof):
    ncols = 4
    for res in results:
        ncols = max(ncols, len(res["warehouses"] or {}) + 2)
    style_title(ws, 1, "تقرير الديد ستوك  |  Dead Stock Report", ncols + 1, size=15)
    ws.cell(row=2, column=1, value="تاريخ التقرير: %s" % asof.strftime("%d/%m/%Y")).font = Font(bold=True)
    ws.cell(row=3, column=1,
            value="القيم بالجنيه المصري (EGP) — محسوبة: الكمية × السعر").font = Font(italic=True, size=9)

    row = 5
    grand = 0.0
    for res in results:
        label = res["label"]
        rows = res["rows"]
        whs_list = sorted({r["whs"] for r in rows}) or sorted(res["warehouses"] or [])
        by_cat = group_sum(rows, lambda r: norm(r["category"]) or "—")
        by_cat_wh = group_sum(rows, lambda r: (norm(r["category"]) or "—", r["whs"]))

        total = sum(g["value"] for g in by_cat.values())
        grand += total
        style_section(ws, row, "شركة %s  —  %d صنف  —  القيمة %s ج.م" % (
            label, len(rows), "{:,.0f}".format(total)), len(whs_list) + 2)
        row += 1

        hdr = ["التصنيف / Category"] + whs_list + ["الإجمالي"]
        for i, h in enumerate(hdr, start=1):
            ws.cell(row=row, column=i, value=h)
        style_header(ws, row, len(hdr))
        row += 1

        for ckey in sorted(by_cat, key=lambda k: -by_cat[k]["value"]):
            name = cats.get(ckey, ckey)
            ws.cell(row=row, column=1, value=name)
            for j, w in enumerate(whs_list, start=2):
                g = by_cat_wh.get((ckey, w))
                v = g["value"] if g else None
                c = ws.cell(row=row, column=j, value=v if v else None)
                c.number_format = "#,##0"
            tot = ws.cell(row=row, column=len(whs_list) + 2, value=by_cat[ckey]["value"])
            tot.number_format = "#,##0"
            tot.font = Font(bold=True)
            for j in range(1, len(whs_list) + 3):
                ws.cell(row=row, column=j).border = BORDER
            row += 1

        ws.cell(row=row, column=1, value="إجمالي شركة %s" % label).font = Font(bold=True)
        ws.cell(row=row, column=1).fill = PatternFill("solid", fgColor=LIGHT)
        for j, w in enumerate(whs_list, start=2):
            v = sum(g["value"] for (ck, ww), g in by_cat_wh.items() if ww == w)
            c = ws.cell(row=row, column=j, value=v)
            c.number_format = "#,##0"
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=LIGHT)
        c = ws.cell(row=row, column=len(whs_list) + 2, value=total)
        c.number_format = "#,##0"
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        row += 2

    if len(results) > 1:
        style_section(ws, row, "إجمالي الشركتين", 4)
        row += 1
        ws.cell(row=row, column=1, value="الإجمالي العام").font = Font(bold=True)
        c = ws.cell(row=row, column=2, value=grand)
        c.number_format = "#,##0"
        c.font = Font(bold=True, size=12, color=NAVY)

    set_widths(ws, [42] + [15] * 12)
    ws.freeze_panes = "A6"


def write_by_category(ws, results, cats):
    style_title(ws, 1, "الديد ستوك حسب التصنيف  |  By Category", 10, size=14)
    hdr = ["الشركة", "التصنيف", "عدد الأصناف", "الكمية", "القيمة (EGP)",
           "% الإجمالي", "قيمة الفترة السابقة", "التغيير", "نسبة التغيير"]
    for i, h in enumerate(hdr, start=1):
        ws.cell(row=3, column=i, value=h)
    style_header(ws, 3, len(hdr))

    row = 4
    for res in results:
        cur = group_sum(res["rows"], lambda r: norm(r["category"]) or "—")
        prev_tot = {}
        for r in res["register"]:
            k = norm(r["category"]) or "—"
            g = prev_tot.setdefault(k, {"value": 0.0, "qty": 0.0, "items": set()})
            g["value"] += reg_value(r) or 0.0
            g["qty"] += r["onhand"] or 0.0
            g["items"].add(r["item"])
        total = sum(g["value"] for g in cur.values())
        keys = set(cur) | set(prev_tot)
        for k in sorted(keys, key=lambda x: -(cur.get(x, {}).get("value", 0))):
            c = cur.get(k, {"items": set(), "qty": 0.0, "value": 0.0})
            p = prev_tot.get(k, {"value": 0.0, "qty": 0.0})
            delta = c["value"] - p["value"]
            if abs(delta) < 0.005:
                delta = 0.0
            ws.cell(row=row, column=1, value=res["label"])
            ws.cell(row=row, column=2, value=cats.get(k, k))
            ws.cell(row=row, column=3, value=len(c["items"]))
            ws.cell(row=row, column=4, value=round(c["qty"], 2)).number_format = "#,##0.##"
            ws.cell(row=row, column=5, value=round(c["value"], 2)).number_format = "#,##0"
            ws.cell(row=row, column=6, value=(c["value"] / total) if total else 0).number_format = "0.0%"
            ws.cell(row=row, column=7, value=round(p["value"], 2)).number_format = "#,##0"
            cell = ws.cell(row=row, column=8, value=round(delta, 2))
            cell.number_format = "#,##0;[Red]-#,##0"
            if p["value"]:
                pc = ws.cell(row=row, column=9, value=delta / p["value"])
                pc.number_format = "0.0%;[Red]-0.0%"
            if delta < 0:
                ws.cell(row=row, column=8).font = Font(color="C00000")
            for j in range(1, 10):
                ws.cell(row=row, column=j).border = BORDER
            row += 1
        t_items = sum(len(g["items"]) for g in cur.values())
        t_qty = sum(g["qty"] for g in cur.values())
        t_prev = sum(g["value"] for g in prev_tot.values())
        ws.cell(row=row, column=1, value="إجمالي " + res["label"]).font = Font(bold=True)
        ws.cell(row=row, column=3, value=t_items).font = Font(bold=True)
        ws.cell(row=row, column=4, value=round(t_qty, 2)).number_format = "#,##0.##"
        ws.cell(row=row, column=4).font = Font(bold=True)
        ws.cell(row=row, column=5, value=round(total, 2)).number_format = "#,##0"
        ws.cell(row=row, column=5).font = Font(bold=True)
        ws.cell(row=row, column=7, value=round(t_prev, 2)).number_format = "#,##0"
        ws.cell(row=row, column=7).font = Font(bold=True)
        ws.cell(row=row, column=8, value=round(total - t_prev, 2)).number_format = "#,##0;[Red]-#,##0"
        ws.cell(row=row, column=8).font = Font(bold=True)
        if t_prev:
            ws.cell(row=row, column=9, value=(total - t_prev) / t_prev).number_format = "0.0%;[Red]-0.0%"
            ws.cell(row=row, column=9).font = Font(bold=True)
        for j in range(1, 10):
            ws.cell(row=row, column=j).fill = PatternFill("solid", fgColor=LIGHT)
        row += 2

    set_widths(ws, [17, 34, 13, 14, 16, 13, 18, 16, 13])
    ws.freeze_panes = "A4"


def write_by_warehouse(ws, results, cats):
    style_title(ws, 1, "الديد ستوك حسب المخزن  |  By Warehouse", 9, size=14)
    hdr = ["الشركة", "المخزن", "عدد الأصناف", "الكمية", "القيمة (EGP)",
           "% الإجمالي", "قيمة الفترة السابقة", "التغيير"]
    for i, h in enumerate(hdr, start=1):
        ws.cell(row=3, column=i, value=h)
    style_header(ws, 3, len(hdr))

    row = 4
    for res in results:
        cur = group_sum(res["rows"], lambda r: r["whs"])
        prev_tot = {}
        for r in res["register"]:
            g = prev_tot.setdefault(r["whs"], {"value": 0.0, "qty": 0.0, "items": set()})
            g["value"] += reg_value(r) or 0.0
            g["qty"] += r["onhand"] or 0.0
            g["items"].add(r["item"])
        total = sum(g["value"] for g in cur.values())
        for w in sorted(set(cur) | set(prev_tot), key=lambda x: -(cur.get(x, {}).get("value", 0))):
            c = cur.get(w, {"items": set(), "qty": 0.0, "value": 0.0})
            p = prev_tot.get(w, {"value": 0.0})
            delta = c["value"] - p["value"]
            ws.cell(row=row, column=1, value=res["label"])
            ws.cell(row=row, column=2, value=w)
            ws.cell(row=row, column=3, value=len(c["items"]))
            ws.cell(row=row, column=4, value=round(c["qty"], 2)).number_format = "#,##0.##"
            ws.cell(row=row, column=5, value=round(c["value"], 2)).number_format = "#,##0"
            ws.cell(row=row, column=6, value=(c["value"] / total) if total else 0).number_format = "0.0%"
            ws.cell(row=row, column=7, value=round(p["value"], 2)).number_format = "#,##0"
            cell = ws.cell(row=row, column=8, value=round(delta, 2))
            cell.number_format = "#,##0;[Red]-#,##0"
            if delta < 0:
                cell.font = Font(color="C00000")
            for j in range(1, 9):
                ws.cell(row=row, column=j).border = BORDER
            row += 1
        ws.cell(row=row, column=1, value="إجمالي " + res["label"]).font = Font(bold=True)
        ws.cell(row=row, column=5, value=round(total, 2)).number_format = "#,##0"
        ws.cell(row=row, column=5).font = Font(bold=True)
        for j in range(1, 9):
            ws.cell(row=row, column=j).fill = PatternFill("solid", fgColor=LIGHT)
        row += 2

    set_widths(ws, [17, 14, 13, 14, 16, 13, 18, 16])
    ws.freeze_panes = "A4"


def write_changes(ws, results):
    style_title(ws, 1, "اللي اتغيّر من الفترة السابقة  |  Changes vs previous snapshot", 9, size=14)
    row = 3
    for res in results:
        cur_total = sum(fmt_money(r["value"]) for r in res["rows"])
        prev_total = sum((reg_value(r) or 0.0) for r in res["register"])
        delta = cur_total - prev_total
        pct = (delta / prev_total) if prev_total else 0
        style_section(ws, row, "شركة %s  —  الفترة السابقة: %s  —  الفترة الحالية: %s" % (
            res["label"],
            res["prev_asof"].strftime("%d/%m/%Y") if res["prev_asof"] else "—",
            res["asof"].strftime("%d/%m/%Y")), 9)
        row += 1
        for label, val, numfmt in (
                ("القيمة السابقة", prev_total, "#,##0"),
                ("القيمة الحالية", cur_total, "#,##0"),
                ("الفرق", delta, "#,##0;[Red]-#,##0"),
                ("النسبة", pct, "0.0%;[Red]-0.0%")):
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            lc = ws.cell(row=row, column=1, value=label)
            lc.font = Font(bold=True)
            lc.alignment = Alignment(horizontal="right", vertical="center", readingOrder=2)
            c = ws.cell(row=row, column=3,
                        value=val if numfmt.startswith("0.0%") else round(val, 2))
            c.number_format = numfmt
            c.alignment = Alignment(horizontal="center")
            if numfmt.startswith("#,##0;[Red]") and val < 0:
                c.font = Font(color="C00000", bold=True)
            ws.row_dimensions[row].height = 17
            row += 1
        row += 1

        # أصناف جديدة
        new_rows = [r for r in res["rows"] if r.get("qty_prev") is None]
        if new_rows:
            style_section(ws, row, "أصناف دخلت التقرير (%d)" % len(new_rows), 9)
            row += 1
            hdr = ["المخزن", "الصنف", "التصنيف", "الكمية", "السعر", "القيمة"]
            for i, h in enumerate(hdr, start=1):
                ws.cell(row=row, column=i, value=h)
            style_header(ws, row, len(hdr), fill=BLUE)
            row += 1
            for r in sorted(new_rows, key=lambda x: -(x["value"] or 0)):
                ws.cell(row=row, column=1, value=r["whs"])
                ws.cell(row=row, column=2, value=r["item"])
                ws.cell(row=row, column=3, value=r["category"])
                ws.cell(row=row, column=4, value=round(r["qty"], 2)).number_format = "#,##0.##"
                ws.cell(row=row, column=5, value=r["price"]).number_format = "#,##0.00"
                ws.cell(row=row, column=6, value=r["value"]).number_format = "#,##0"
                row += 1
            row += 1

        # أصناف خرجت
        if res["dropped"]:
            style_section(ws, row, "أصناف خرجت من التقرير (%d) — مخزون صفر أو مش موجود في التصدير"
                          % len(res["dropped"]), 9)
            row += 1
            hdr = ["المخزن", "الصنف", "التصنيف", "الكمية السابقة", "القيمة السابقة", "السبب"]
            for i, h in enumerate(hdr, start=1):
                ws.cell(row=row, column=i, value=h)
            style_header(ws, row, len(hdr), fill=BLUE)
            row += 1
            for r in sorted(res["dropped"], key=lambda x: -(x["value_prev"] or 0)):
                ws.cell(row=row, column=1, value=r["whs"])
                ws.cell(row=row, column=2, value=r["item"])
                ws.cell(row=row, column=3, value=r["category"])
                ws.cell(row=row, column=4, value=r["qty_prev"]).number_format = "#,##0.##"
                ws.cell(row=row, column=5, value=r["value_prev"]).number_format = "#,##0"
                ws.cell(row=row, column=6, value=r["why"])
                row += 1
            row += 1

        # تغيّر الكمية
        moved = [r for r in res["rows"]
                 if r.get("qty_prev") is not None and abs((r["qty"] or 0) - (r["qty_prev"] or 0)) > 0.001]
        moved.sort(key=lambda r: -abs((r["value"] or 0) - (r["value_prev"] or 0)))
        if moved:
            style_section(ws, row, "أصناف اتغيرت كميتها (%d) — مرتبة بأكبر تأثير على القيمة" % len(moved), 9)
            row += 1
            hdr = ["المخزن", "الصنف", "التصنيف", "الكمية السابقة", "الكمية الحالية",
                   "فرق الكمية", "القيمة السابقة", "القيمة الحالية", "فرق القيمة"]
            for i, h in enumerate(hdr, start=1):
                ws.cell(row=row, column=i, value=h)
            style_header(ws, row, len(hdr), fill=BLUE)
            row += 1
            for r in moved[:150]:
                dq = (r["qty"] or 0) - (r["qty_prev"] or 0)
                dv = (r["value"] or 0) - (r["value_prev"] or 0)
                ws.cell(row=row, column=1, value=r["whs"])
                ws.cell(row=row, column=2, value=r["item"])
                ws.cell(row=row, column=3, value=r["category"])
                ws.cell(row=row, column=4, value=r["qty_prev"]).number_format = "#,##0.##"
                ws.cell(row=row, column=5, value=r["qty"]).number_format = "#,##0.##"
                c = ws.cell(row=row, column=6, value=round(dq, 2))
                c.number_format = "#,##0.##;[Red]-#,##0.##"
                ws.cell(row=row, column=7, value=r["value_prev"]).number_format = "#,##0"
                ws.cell(row=row, column=8, value=r["value"]).number_format = "#,##0"
                c = ws.cell(row=row, column=9, value=round(dv, 2))
                c.number_format = "#,##0;[Red]-#,##0"
                if dv < 0:
                    c.font = Font(color="C00000")
                row += 1
            if len(moved) > 150:
                ws.cell(row=row, column=1,
                        value="... وفيه %d صنف كمان (شوف شيت Snapshot)" % (len(moved) - 150)).font = Font(italic=True)
                row += 1
            row += 1

    set_widths(ws, [14, 26, 32, 15, 15, 28, 15, 15, 15])
    ws.freeze_panes = "A4"


def write_snapshot(ws, res):
    hdr = ["Whs", "Item number", "On-hand", "Check on hand", "Category",
           "Price", "Total Value 60", "Lines", "L rec", "L iss"]
    for i, h in enumerate(hdr, start=1):
        ws.cell(row=1, column=i, value=h)
    style_header(ws, 1, len(hdr))
    row = 2
    for r in res["rows"]:
        ws.cell(row=row, column=1, value=r["whs"])
        ws.cell(row=row, column=2, value=r["item"])
        ws.cell(row=row, column=3, value=round(r["qty"], 2)).number_format = "#,##0.##"
        ws.cell(row=row, column=4, value=r["check"] or 0).number_format = "#,##0.##"
        ws.cell(row=row, column=5, value=r["category"])
        ws.cell(row=row, column=6, value=r["price"]).number_format = "#,##0.00"
        ws.cell(row=row, column=7, value=r["value"]).number_format = "#,##0.00"
        ws.cell(row=row, column=8, value=r["lines"])
        c = ws.cell(row=row, column=9, value=r["lrec"])
        c.number_format = "yyyy-mm-dd"
        c = ws.cell(row=row, column=10, value=r["liss"])
        c.number_format = "yyyy-mm-dd"
        row += 1
    # إجمالي
    ws.cell(row=row, column=2, value="الإجمالي").font = Font(bold=True)
    c = ws.cell(row=row, column=7, value=round(sum(fmt_money(r["value"]) for r in res["rows"]), 2))
    c.number_format = "#,##0.00"
    c.font = Font(bold=True)
    ws.auto_filter.ref = "A1:J%d" % (row - 1)
    set_widths(ws, [8, 24, 12, 14, 32, 12, 16, 14, 12, 12])
    ws.freeze_panes = "A2"


def write_candidates(ws, results, opts):
    style_title(ws, 1, "أصناف مرشحة تدخل الديد ستوك (مش في التقرير السابق)", 11, size=13)
    n_all = sum(len(res["candidates"]) for res in results)
    n_priced = sum(1 for res in results for c in res["candidates"] if c["price"])
    ws.cell(row=2, column=1,
            value="العدد: %d صنف — منهم %d ليهم سعر متسجل. الشرط: مخزون > 0، ومفيش صرف من %d يوم، "
                  "ومفيش استلام من %d يوم." % (n_all, n_priced, opts.no_issue_days, opts.no_receipt_days)
            ).font = Font(italic=True, size=9)
    hdr = ["الشركة", "المخزن", "الصنف", "الاسم", "الكمية", "السعر", "القيمة",
           "آخر استلام", "آخر صرف", "من يوم الصرف", "من يوم الاستلام"]
    for i, h in enumerate(hdr, start=1):
        ws.cell(row=4, column=i, value=h)
    style_header(ws, 4, len(hdr))
    row = 5
    total = 0
    for res in results:
        for c in res["candidates"]:
            total += 1
            ws.cell(row=row, column=1, value=res["label"])
            ws.cell(row=row, column=2, value=c["whs"])
            ws.cell(row=row, column=3, value=c["item"])
            ws.cell(row=row, column=4, value=c["name"])
            ws.cell(row=row, column=5, value=round(c["qty"], 2)).number_format = "#,##0.##"
            ws.cell(row=row, column=6, value=c["price"]).number_format = "#,##0.00"
            ws.cell(row=row, column=7, value=c["value"]).number_format = "#,##0"
            for col, key in ((8, "lrec"), (9, "liss")):
                cc = ws.cell(row=row, column=col, value=c[key])
                cc.number_format = "yyyy-mm-dd"
            ws.cell(row=row, column=10, value=c["age_iss"]).number_format = "#,##0"
            ws.cell(row=row, column=11, value=c["age_rec"]).number_format = "#,##0"
            row += 1
    if total == 0:
        ws.cell(row=5, column=1, value="مفيش مرشحين جدد في التصدير ده.").font = Font(italic=True)
    else:
        ws.cell(row=row + 1, column=1,
                value="السعر الفاضي = مفيش سعر متسجل للصنف. حدده قبل ما تدخله في التقرير."
                ).font = Font(italic=True, size=9)
    set_widths(ws, [14, 10, 24, 36, 12, 12, 14, 12, 12, 14, 14])
    ws.freeze_panes = "A5"


def write_issues(ws, results):
    style_title(ws, 1, "حاجات محتاجة مراجعة  |  Things to check", 6, size=13)
    hdr = ["الشركة", "النوع", "المخزن", "الصنف", "التفاصيل"]
    for i, h in enumerate(hdr, start=1):
        ws.cell(row=3, column=i, value=h)
    style_header(ws, 3, len(hdr))
    row = 4
    order = ["ناقص سعر", "سعر = صفر", "ناقص تصنيف", "اتنقل مخزن"]
    for res in results:
        items = sorted(res["issues"], key=lambda i: (order.index(i["type"]) if i["type"] in order else 99,
                                                     i["item"]))
        for i in items:
            ws.cell(row=row, column=1, value=res["label"])
            ws.cell(row=row, column=2, value=i["type"])
            ws.cell(row=row, column=3, value=i["whs"])
            ws.cell(row=row, column=4, value=i["item"])
            ws.cell(row=row, column=5, value=i["detail"])
            if i["type"] == "ناقص سعر":
                for j in range(1, 6):
                    ws.cell(row=row, column=j).fill = PatternFill("solid", fgColor=RED)
            row += 1
    if row == 4:
        ws.cell(row=4, column=1, value="تمام — مفيش مشاكل.").font = Font(italic=True)
    set_widths(ws, [14, 16, 10, 26, 55])
    ws.freeze_panes = "A4"


README_LINES = [
    ("h", "تقرير الديد ستوك — إزاي تشغّل البرنامج"),
    ("p", "البرنامج بيبني تقرير الديد ستوك من تصدير M3 مباشرة، بدل ما تعمله بايدك كل دورة."),
    ("s", "١) الملفات اللي محتاجها"),
    ("p", "• تصدير المخزون من M3 (الشيت اللي فيه Whs و Item number و On-hand و L rec و L iss)."),
    ("p", "• تقرير الشهر اللي فات: نفس ملف الاكسيل اللي فيه شيتات زي 311026 و 151026. البرنامج بياخد منه تصنيف كل صنف والسعر والـ Lines والـ Check on hand."),
    ("p", "الملفين لازم يكونوا xlsx. لو التصدير xls، افتحه في Excel واعمل Save As → Excel Workbook."),
    ("s", "٢) الأمر"),
    ("c", 'python deadstock.py --export "export.xlsx" --prev "dead stock.xlsx" --out "report.xlsx"'),
    ("p", "لو عندك شركتين في نفس التقرير، كرّر الباراميترات بالترتيب زي المثال:"),
    ("c", 'python deadstock.py --export exp1.xlsx --prev rep1.xlsx --company "S.W1" --export exp2.xlsx --prev rep2.xlsx --company "S.A.I" --out report.xlsx'),
    ("s", "٣) الشيتات اللي بتطلع"),
    ("p", "Summary: مصفوفة القيمة بالجنيه لكل تصنيف × مخزن، ولكل شركة إجمالي."),
    ("p", "By Category: كل تصنيف بعدد الأصناف والكمية والقيمة ونسبتها من الإجمالي، ومقارنة بالفترة السابقة."),
    ("p", "By Warehouse: نفس الكلام على مستوى المخزن."),
    ("p", "Changes: إجمالي الفترة السابقة والحالية والفرق بينهم، والأصناف اللي دخلت، واللي خرجت، واللي كميتها اتغيرت مرتبة بأكبر تأثير على القيمة."),
    ("p", "Snapshot: نفس شكل شيتاتك (Whs / Item number / On-hand / Check on hand / Category / Price / Total Value 60 / Lines / L rec / L iss) — تنقله زي ما هو."),
    ("p", "Candidates: أصناف ليها مخزون ومش في التقرير القديم ومحتمل تكون ديد ستوك. دي للمراجعة."),
    ("p", "Issues: أصناف ناقصة سعر أو تصنيف، أو اتنقلت مخزن."),
    ("s", "٤) القاعدة اللي بيختار بيها"),
    ("p", "الأصناف اللي في التقرير القديم ولسه ليها مخزون بتفضل في التقرير، وتصنيفها وسعرها محفوظين. اللي مخزونه بقى صفر بتخرج وتظهر في Changes."),
    ("p", "الأصناف الجديدة تظهر في Candidates لما يكون مفيش صرف من 365 يوم ومفيش استلام من 365 يوم. تقدر تغيّر الرقمين من الأمر:"),
    ("c", 'python deadstock.py --export exp.xlsx --prev report.xlsx --no-issue-days 180 --no-receipt-days 365'),
    ("p", "ولو عايز المرشحين يدخلوا التقرير على طول زوّد --include-candidates، وهيدخلوا بتصنيف NEW - classify لحد ما تصنفهم."),
    ("s", "٥) حاجات لازم تعرفها"),
    ("p", "• تصدير M3 مش فيه سعر. البرنامج بياخد السعر من التقرير القديم، ولو الصنف جديد بيدوّر على آخر سعر ليه في شيت Details. لو ملقاش سعر، الصنف يظهر في Issues والقيمة تتحسب صفر."),
    ("p", "• Check on hand بتتنقل زي ما هي من التقرير القديم، البرنامج مش بيحسبها."),
    ("p", "• تاريخ التقرير بيتاخد من آخر حركة استلام أو صرف في التصدير، إلا لو حددت --as-of 2026-11-30."),
    ("p", "• لو شيت المخزون مش موجود في التصدير، البرنامج بيقولك أسماء الشيتات اللي لقاها ومش بيكمّل."),
    ("p", "• الصنف اللي مش موجود خالص في التصدير بيتحسب إن مخزونه خلص، وبيظهر في Changes تحت أصناف خرجت من التقرير. راجعه لو مش متأكد."),
    ("s", "٦) نصيحة"),
    ("p", "بعد ما تخلص، صنّف الأصناف الجديدة في شيت Snapshot واحفظ الملف. الدورة الجاية استخدم الملف ده كـ prev، وهيكمل من غير ما ينسى حاجة."),
]


def write_readme(ws):
    ws.sheet_view.rightToLeft = True
    ws.column_dimensions["A"].width = 96
    r = 1
    for kind, text in README_LINES:
        c = ws.cell(row=r, column=1, value=text)
        if kind == "h":
            c.font = Font(bold=True, size=15, color=NAVY)
            c.alignment = Alignment(horizontal="right", vertical="center", readingOrder=2)
            ws.row_dimensions[r].height = 30
        elif kind == "s":
            c.font = Font(bold=True, size=11, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=BLUE)
            c.alignment = Alignment(horizontal="right", vertical="center", readingOrder=2)
            ws.row_dimensions[r].height = 22
        elif kind == "c":
            c.font = Font(name="Consolas", size=9, color="1F3864")
            c.fill = PatternFill("solid", fgColor=GREY)
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.row_dimensions[r].height = 16 * max(1, -(-len(text) // 88)) + 6
        else:
            c.font = Font(size=10)
            c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True,
                                    readingOrder=2)
            ws.row_dimensions[r].height = 15 * max(1, -(-len(text) // 88)) + 4
        r += 1


def setup_print(ws, landscape=True, fit=True):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    if fit:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = False


# ---------------------------------------------------------------- CLI
def parse_args(argv=None):
    p = argparse.ArgumentParser(
        description="يبني تقرير الديد ستوك من تصدير M3 (Dead Stock report builder)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="مثال:\n  python deadstock.py --export exp.xlsx --prev report.xlsx --out out.xlsx")
    p.add_argument("--export", action="append", required=True, metavar="FILE",
                   help="ملف تصدير M3 (.xlsx). كرّره لكل شركة.")
    p.add_argument("--prev", action="append", default=None, metavar="FILE",
                   help="تقرير الديد ستوك السابق (.xlsx). كرّره بنفس ترتيب --export.")
    p.add_argument("--prev-sheet", default=None, help="اسم شيت معيّن في التقرير السابق (اختياري).")
    p.add_argument("--company", action="append", default=None, metavar="NAME",
                   help="اسم الشركة/الوحدة. كرّره بنفس الترتيب.")
    p.add_argument("--out", default=None, metavar="FILE", help="ملف التقرير الناتج.")
    p.add_argument("--as-of", default=None, metavar="YYYY-MM-DD", help="تاريخ التقرير (اختياري).")
    p.add_argument("--warehouses", default=None,
                   help="مخازن محددة بفاصلة، مثال: LRM,LFG,PFG (اختياري).")
    p.add_argument("--no-issue-days", type=int, default=None, help="أقل مدة من غير صرف (افتراضي 365).")
    p.add_argument("--no-receipt-days", type=int, default=None, help="أقل مدة من غير استلام (افتراضي 365).")
    p.add_argument("--min-value", type=float, default=None, help="أقل قيمة للصنف المرشح (اختياري).")
    p.add_argument("--include-candidates", action="store_true",
                   help="إضافة المرشحين للتقرير على طول.")
    p.add_argument("--new-category", default="NEW - classify", help="تصنيف المرشحين المضافين.")
    p.add_argument("--default-lines", default="", help="قيمة عمود Lines للمرشحين المضافين.")
    p.add_argument("--config", default=None, help="ملف إعدادات JSON (اختياري).")
    return p.parse_args(argv)


def load_config(path):
    if not path:
        here = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")
        path = here if os.path.exists(here) else None
    if not path or not os.path.exists(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print("تحذير: مش قادر أقرا config.json (%s) — هكمّل بالإعدادات الافتراضية." % e)
        return {}


def main(argv=None):
    opts = parse_args(argv)
    cfg = load_config(opts.config)
    if opts.no_issue_days is None:
        opts.no_issue_days = cfg.get("no_issue_days", 365)
    if opts.no_receipt_days is None:
        opts.no_receipt_days = cfg.get("no_receipt_days", 365)
    if opts.warehouses:
        opts.warehouses = [w.strip() for w in opts.warehouses.split(",") if w.strip()]
    if opts.as_of:
        opts.as_of = to_date(opts.as_of)
        if opts.as_of is None:
            sys.exit("تاريخ --as-of مش مفهوم. اكتبه كده: 2026-11-30")
    opts.asof = opts.as_of
    opts.prev_sheet = opts.prev_sheet

    prevs = opts.prev or []
    for i, path in enumerate(opts.export):
        if not os.path.exists(path):
            sys.exit("مش لاقي الملف: %s" % path)
    for path in prevs:
        if path and not os.path.exists(path):
            sys.exit("مش لاقي التقرير السابق: %s" % path)

    labels = opts.company or []
    results = []
    for i, exp in enumerate(opts.export):
        prev = prevs[i] if i < len(prevs) else None
        label = labels[i] if i < len(labels) else os.path.splitext(os.path.basename(exp))[0]
        print("→ %s: بقرا %s ..." % (label, os.path.basename(exp)))
        res = build_company(label, exp, prev, opts)
        if opts.min_value is not None:
            res["candidates"] = [c for c in res["candidates"]
                                 if (c["value"] or 0) >= opts.min_value]
        results.append(res)
        print("   %d صنف في التقرير | القيمة %s | مرشحين %d | خرجوا %d | مشاكل %d" % (
            len(res["rows"]), "{:,.0f}".format(sum(fmt_money(r["value"]) for r in res["rows"])),
            len(res["candidates"]), len(res["dropped"]), len(res["issues"])))
        if not prev:
            print("   ملاحظة: مفيش تقرير سابق، فكل الأصناف دخلت كمرشحين. الأسعار هتكون فاضية "
                  "لأنها بتتاخد من التقرير السابق — شوف شيت Issues.")

    all_rows = [r for res in results for r in res["rows"]]
    cats = cat_display_map([r for res in results for r in (res["rows"] + res["register"])])
    asof = max(res["asof"] for res in results)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"
    write_summary(ws, results, cats, asof)
    write_by_category(wb.create_sheet("By Category"), results, cats)
    write_by_warehouse(wb.create_sheet("By Warehouse"), results, cats)
    write_changes(wb.create_sheet("Changes"), results)
    for res in results:
        name = ("%s" % res["asof"].strftime("%d%m%y")) if len(results) == 1 else \
            ("%s-%s" % (res["label"][:12], res["asof"].strftime("%d%m%y")))
        write_snapshot(wb.create_sheet(name[:31]), res)
    write_candidates(wb.create_sheet("Candidates"), results, opts)
    write_issues(wb.create_sheet("Issues"), results)
    write_readme(wb.create_sheet("Readme"))
    for sheet in wb.worksheets:
        if sheet.title == "Readme":
            setup_print(sheet, landscape=False)
        else:
            setup_print(sheet)

    out = opts.out or ("Dead_Stock_%s.xlsx" % asof.strftime("%Y-%m-%d"))
    wb.save(out)
    print("\nتم ✔ التقرير اتحفظ في: %s" % out)
    return out


if __name__ == "__main__":
    main()
