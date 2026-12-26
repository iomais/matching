#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
برنامج الحسابات  (بديل بايثون لملف حسابات.xlsx)

التشغيل:
    python hesabat.py                    <- يفتح البرنامج في المتصفح
    python hesabat.py --report           <- يطبع الملخص في الشاشة السوداء
    python hesabat.py --import-xlsx حسابات.xlsx   <- استيراد بيانات من ملف Excel
    python hesabat.py --export-xlsx out.xlsx      <- تصدير تقرير Excel

المتطلبات: بايثون 3.8+ فقط. مكتبة openpyxl مطلوبة لو هتستورد/تصدّر Excel:
    pip install openpyxl

البيانات بتتحفظ تلقائيًا في hesabat_data.json جنب البرنامج،
ونسخة احتياطية يومية في فولدر backups.
"""
import argparse
import datetime
import io
import json
import os
import re
import shutil
import sys
import threading
import warnings
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

APP_DIR = Path(__file__).resolve().parent
DATA_FILE = APP_DIR / "hesabat_data.json"
TYPES = ("sheep", "goats", "cows")          # خراف، ماعز، أبقار
MONTHS_AR = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو",
             "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]


def month_label(key):
    y, m = key.split("-")
    return f"{MONTHS_AR[int(m) - 1]} {y}"


def current_month():
    return datetime.date.today().strftime("%Y-%m")
LOCK = threading.RLock()
DATA = None

# ══════════════════════════════════════════════════════════════════════════
#  1) البيانات والتنظيف
# ══════════════════════════════════════════════════════════════════════════


def empty_data():
    return {
        "version": 1,
        "customers": [],                      # دفاتر العملاء
        "extras": [],                         # بنود أخرى داخل المستحقات (راتب، مصاريف...)
        "opening": {"sheep": 0, "goats": 0, "cows": 0},   # الرصيد الافتتاحي
        "banks": [],                          # البنك الفعلي (بنك أكرم، M-Pesa...)
        "cash_in_hand": 0,                    # النقدية في اليد
        "program_bank": 0,                    # بنك البرنامج
        "program_cash": 0,                    # نقدية البرنامج
        "daily": [],                          # الذبح اليومي
        "annual": [],                         # أرقام سنوي قديمة (للقراءة فقط) - الجديد بيترحّل تلقائي من اليومي
    }


NUM_HINT = ("اكتب الرقم عادي (1000 أو 12.5)، والفاصلة مسموحة كفاصل آلاف بس (1,000). "
            "أي فاصلة تانية بتترفض.")
_AR_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def _bad_num(v, where):
    label = f" في {where}" if where else ""
    return f"قيمة غير صالحة{label}: «{str(v).strip()}». {NUM_HINT}"


def parse_amount(v, where=""):
    """رقم من إدخال أو من ملف. الفاصلة فاصل آلاف بس، وأي قيمة مش رقم -> رسالة واضحة.

    مقبولة: 1000 / 1,000 / 12.5 / ١٢٥ / «1,000.50» / None / "" (فاضي).
    مرفوضة: «12,5» / «1,00» / «،» / أي نص.
    """
    if v is None:
        return None
    if isinstance(v, bool):
        return 1 if v else 0
    if isinstance(v, (int, float)):
        f = float(v)
        if f != f or f in (float("inf"), float("-inf")):
            raise ValueError(_bad_num(v, where))
        return int(f) if f == int(f) else round(f, 4)
    s = str(v).strip()
    if s == "":
        return None
    if "،" in s:                                   # الفاصلة العربية «،» مش رقم
        raise ValueError(_bad_num(v, where))
    t = s.translate(_AR_DIGITS).replace("٬", ",").replace("٫", ".")
    t = t.replace(" ", "").replace("\u00a0", "")
    sign = ""
    if t[:1] in "+-":
        sign, t = t[0], t[1:]
    if not t:
        raise ValueError(_bad_num(v, where))
    int_part, dot, frac = t.partition(".")
    if dot and (not frac or not frac.isdigit()):
        raise ValueError(_bad_num(v, where))
    if "," in int_part:
        groups = int_part.split(",")
        if not (1 <= len(groups[0]) <= 3 and groups[0].isdigit()
                and all(len(g) == 3 and g.isdigit() for g in groups[1:])):
            raise ValueError(_bad_num(v, where))
        int_part = "".join(groups)
    if not int_part.isdigit():
        raise ValueError(_bad_num(v, where))
    f = float(sign + int_part + ("." + frac if dot else ""))
    return int(f) if f == int(f) else round(f, 4)


def to_num(v, nullable=False, where=""):
    """زي parse_amount بس الفاضي = صفر (أو None لو nullable). القيمة الغلط بترمي رسالة."""
    out = parse_amount(v, where)
    if out is None:
        return None if nullable else 0
    return out


def to_date(v):
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, str):
        try:
            return datetime.date.fromisoformat(v.strip()[:10]).isoformat()
        except ValueError:
            return None
    return None


def _uid(used, want=None):
    base = re.sub(r"[^A-Za-z0-9_]", "", str(want or "")) or "c"
    cid, n = base, 1
    while cid in used:
        n += 1
        cid = f"{base}{n}"
    used.add(cid)
    return cid


ROW_LABELS = {"qty": "الكمية", "cows": "أبقار", "goats": "ماعز", "sheep": "خراف",
              "price": "السعر", "total_override": "الإجمالي اليدوي", "paid": "المدفوع"}


def _row_num(r, key, where="", nullable=False):
    label = ROW_LABELS.get(key, key)
    return to_num(r.get(key), nullable=nullable,
                  where=f"{where} — {label}" if where else label)


def clean_row(r, where=""):
    return {
        "date": to_date(r.get("date")),
        "note": str(r.get("note") or "").strip(),
        "qty": _row_num(r, "qty", where),
        "cows": _row_num(r, "cows", where),
        "goats": _row_num(r, "goats", where),
        "sheep": _row_num(r, "sheep", where),
        "price": _row_num(r, "price", where),
        "total_override": _row_num(r, "total_override", where, nullable=True),
        "paid": _row_num(r, "paid", where),
    }


def clean(d):
    """يتأكد إن شكل البيانات سليم ويحوّل الأرقام."""
    if not isinstance(d, dict):
        raise ValueError("بيانات غير صالحة")
    out = empty_data()
    used = set()
    for c in d.get("customers") or []:
        cname = str(c.get("name") or "عميل").strip() or "عميل"
        out["customers"].append({
            "id": _uid(used, c.get("id")),
            "name": cname,
            "in_summary": bool(c.get("in_summary", True)),
            "rows": [clean_row(r, f"العميل «{cname}» — سطر {ri + 1}")
                     for ri, r in enumerate(c.get("rows") or []) if isinstance(r, dict)],
        })
    for e in d.get("extras") or []:
        out["extras"].append({"name": str(e.get("name") or "").strip(),
                              "amount": to_num(e.get("amount"),
                                               where=f"بنود أخرى «{str(e.get('name') or '').strip()}»")})
    op = d.get("opening") or {}
    out["opening"] = {t: to_num(op.get(t), where="الرصيد الافتتاحي") for t in TYPES}
    for b in d.get("banks") or []:
        out["banks"].append({"name": str(b.get("name") or "").strip(),
                             "amount": to_num(b.get("amount"),
                                              where=f"البنك «{str(b.get('name') or '').strip()}»")})
    for k, label in (("cash_in_hand", "النقدية في اليد"),
                     ("program_bank", "بنك البرنامج"),
                     ("program_cash", "نقدية البرنامج")):
        out[k] = to_num(d.get(k), where=label)
    for di, r in enumerate(d.get("daily") or []):
        dw = f"الذبح اليومي — سطر {di + 1}"
        out["daily"].append({"date": to_date(r.get("date")),
                             **{t: to_num(r.get(t), where=dw) for t in TYPES}})
    for ai, r in enumerate(d.get("annual") or []):
        aw = f"الذبح السنوي — سطر {ai + 1}"
        m = int(to_num(r.get("month"), where=f"{aw} — الشهر") or 1)
        row = {"month": min(max(m, 1), 12)}
        y = to_num(r.get("year"), nullable=True)      # سنة الصف (اختياري) - الصفوف القديمة بتفضل من غيرها
        if y is not None and float(y).is_integer() and 1990 <= int(y) <= 2200:
            row["year"] = int(y)
        row.update({t: to_num(r.get(t), where=aw) for t in TYPES})
        out["annual"].append(row)
    return out


# ══════════════════════════════════════════════════════════════════════════
#  2) الحسابات  (نفس معادلات ملف الإكسل)
# ══════════════════════════════════════════════════════════════════════════


def tidy(x):
    x = round(float(x), 4)
    return int(x) if x == int(x) else x


def row_total(r):
    """إجمالي السطر = (الكمية + أبقار + ماعز + خراف) × السعر ، أو الإجمالي اليدوي (للترحيل)."""
    if r.get("total_override") is not None:
        return r["total_override"]
    n = sum(r.get(k) or 0 for k in ("qty", "cows", "goats", "sheep"))
    return n * (r.get("price") or 0)


def split_daily(d):
    """الذبح اليومي: أيام الشهر الحالي بتفضل في اليومي، وأي شهر خلص
    بيتجمّع تلقائي كسطر في الذبح السنوي."""
    cur = current_month()
    now = {t: 0 for t in TYPES}
    done = {}
    for r in d["daily"]:
        mk = (r.get("date") or "")[:7] or cur
        tgt = done.setdefault(mk, {t: 0 for t in TYPES}) if mk < cur else now
        for t in TYPES:
            tgt[t] += r.get(t) or 0
    auto = [{"month": k, **{t: tidy(v[t]) for t in TYPES}} for k, v in sorted(done.items())]
    return {t: tidy(v) for t, v in now.items()}, auto


def compute(d):
    cust_out = {}
    received = {t: 0 for t in TYPES}
    dues = 0
    paid_total = 0
    for c in d["customers"]:
        rows = [tidy(row_total(r)) for r in c["rows"]]
        counts = {k: tidy(sum(r.get(k) or 0 for r in c["rows"]))
                  for k in ("qty", "cows", "goats", "sheep")}
        total = tidy(sum(rows))
        paid = tidy(sum(r.get("paid") or 0 for r in c["rows"]))
        balance = tidy(paid - total)               # الرصيد = المدفوع − الإجمالي
        cust_out[c["id"]] = {"rows": rows, "counts": counts, "total": total,
                             "paid": paid, "balance": balance}
        if c["in_summary"]:
            dues += balance
            paid_total += paid
            for t in TYPES:
                received[t] += counts[t]
    dues += sum(e["amount"] or 0 for e in d["extras"])

    daily, annual_auto = split_daily(d)
    today_iso = datetime.date.today().isoformat()
    today = {t: tidy(sum(r.get(t) or 0 for r in d["daily"] if r.get("date") == today_iso)) for t in TYPES}
    annual = {t: tidy(sum(r[t] or 0 for r in d["annual"]) + sum(a[t] for a in annual_auto))
              for t in TYPES}
    stock = {t: tidy(d["opening"][t] + received[t] - annual[t] - daily[t]) for t in TYPES}

    bank_total = tidy(sum(b["amount"] or 0 for b in d["banks"]))
    recon_total = tidy(bank_total + d["cash_in_hand"] + dues)
    program_total = tidy(d["program_bank"] + d["program_cash"])
    net = tidy(recon_total - program_total)

    return {
        "customers": cust_out,
        "summary": {
            "dues": tidy(dues), "paid_total": tidy(paid_total),
            "received": {t: tidy(v) for t, v in received.items()},
            "daily_totals": daily, "today_totals": today, "annual_totals": annual, "annual_auto": annual_auto, "stock": stock,
            "bank_total": bank_total, "recon_total": recon_total,
            "program_total": program_total, "net": net,
        },
    }


# ══════════════════════════════════════════════════════════════════════════
#  3) الاستيراد من Excel
# ══════════════════════════════════════════════════════════════════════════

HEADERS = {"تاريخ": "date", "ملاحظات": "note", "كمية": "qty", "ابقار": "cows",
           "أبقار": "cows", "ماعز": "goats", "خراف": "sheep", "سعر": "price",
           "اجمالي": "total", "إجمالي": "total",
           "اجمالي مدفوع": "paid", "إجمالي مدفوع": "paid"}
_LINK = re.compile(r"^=\s*'?([^'!]+)'?!B3\s*$")


def _is_formula(v):
    return isinstance(v, str) and v.startswith("=")


def _read_ledger(ws):
    cols = {}
    for cell in ws[4]:
        if isinstance(cell.value, str):
            key = HEADERS.get(cell.value.strip())
            if key and key not in cols:
                cols[key] = cell.column
    if "date" not in cols or "paid" not in cols:
        return None
    rows = []
    for r in range(5, ws.max_row + 1):
        first = ws.cell(r, cols["date"]).value
        if isinstance(first, str) and first.strip() in ("اجمالي", "إجمالي"):
            break

        def g(k):
            return ws.cell(r, cols[k]).value if k in cols else None
        tot = g("total")
        override = None if (tot is None or _is_formula(tot)) else to_num(tot, True)
        row = clean_row({"date": g("date"), "note": g("note"), "qty": g("qty"),
                         "cows": g("cows"), "goats": g("goats"), "sheep": g("sheep"),
                         "price": g("price"), "total_override": override, "paid": g("paid")})
        empty = (row["date"] is None and not row["note"] and row["total_override"] is None
                 and not any(row[k] for k in ("qty", "cows", "goats", "sheep", "price", "paid")))
        if not empty:
            rows.append(row)
    return rows


def import_xlsx(source):
    """source = مسار ملف أو bytes."""
    from openpyxl import load_workbook
    warnings.filterwarnings("ignore")
    raw = source if isinstance(source, (bytes, bytearray)) else Path(source).read_bytes()
    wf = load_workbook(io.BytesIO(raw))
    wv = load_workbook(io.BytesIO(raw), data_only=True)
    data = empty_data()

    tot = wf["Total"] if "Total" in wf.sheetnames else None
    order = []
    if tot is not None:
        for r in range(5, 21):
            m = _LINK.match(str(tot.cell(r, 3).value or ""))
            if m and m.group(1) in wf.sheetnames and m.group(1) not in order:
                order.append(m.group(1))

    ledgers = {}
    for ws in wf.worksheets:
        if ws.title == "Total":
            continue
        rows = _read_ledger(ws)
        if rows is not None:
            ledgers[ws.title] = (ws, rows)
    names = [n for n in order if n in ledgers] + [n for n in ledgers if n not in order]
    used = set()
    for n in names:
        ws, rows = ledgers[n]
        data["customers"].append({
            "id": _uid(used, "c"),
            "name": str(ws["B2"].value or n).strip(),
            "in_summary": (n in order) if order else True,
            "rows": rows,
        })

    if tot is not None:
        v = wv["Total"]
        for r in range(5, 21):                      # بنود أخرى داخل المستحقات
            label, c = tot.cell(r, 2).value, tot.cell(r, 3).value
            if label is None or not str(label).strip():
                continue
            if _is_formula(c) and _LINK.match(c):
                continue                            # ده سطر عميل مش بند
            if _is_formula(c):
                c = v.cell(r, 3).value
            data["extras"].append({"name": str(label).strip(), "amount": to_num(c)})
        data["opening"] = {"sheep": to_num(tot["F4"].value), "goats": to_num(tot["G4"].value),
                           "cows": to_num(tot["H4"].value)}
        for r in range(19, 22):                     # البنوك
            name, amt = tot.cell(r, 22).value, tot.cell(r, 20).value
            if name is not None:
                data["banks"].append({"name": str(name).strip(), "amount": to_num(amt)})
        data["cash_in_hand"] = to_num(tot["F13"].value)
        data["program_bank"] = to_num(tot["F18"].value)
        data["program_cash"] = to_num(tot["F19"].value)
        for dc in (10, 15):                         # جدولا الذبح اليومي (J:M و O:R)
            for r in range(4, 20):
                dt = to_date(tot.cell(r, dc).value)
                if dt:
                    data["daily"].append({"date": dt, "sheep": to_num(tot.cell(r, dc + 1).value),
                                          "goats": to_num(tot.cell(r, dc + 2).value),
                                          "cows": to_num(tot.cell(r, dc + 3).value)})
        import_year = datetime.date.today().year   # جدول الذبح السنوي مفيهوش سنة، فبننسبه لسنة الاستيراد
        for r in range(4, 17):                      # الذبح السنوي (T:W)
            vals = [tot.cell(r, c).value for c in (20, 21, 22)]
            month = tot.cell(r, 23).value
            if isinstance(month, (int, float)) and any(x is not None for x in vals):
                data["annual"].append({"month": int(month), "year": import_year, "sheep": to_num(vals[0]),
                                       "goats": to_num(vals[1]), "cows": to_num(vals[2])})
        data["daily"].sort(key=lambda x: x["date"])
    return clean(data)


# ══════════════════════════════════════════════════════════════════════════
#  4) التصدير إلى Excel
# ══════════════════════════════════════════════════════════════════════════


def _sheet_name(name, used):
    base = re.sub(r"[\[\]:*?/\\]", "", name).strip()[:28] or "عميل"
    n, cand = 1, base
    while cand in used:
        n += 1
        cand = f"{base} {n}"
    used.add(cand)
    return cand


def export_xlsx(d):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    c = compute(d)
    s = c["summary"]
    wb = Workbook()
    ws = wb.active
    ws.title = "الملخص"
    ws.sheet_view.rightToLeft = True
    HEAD = PatternFill("solid", start_color="D9E7E3")

    def F(**k):
        return Font(name="Arial", **k)

    r = 1

    def line(vals, bold=False, fill=None):
        nonlocal r
        for j, v in enumerate(vals, start=1):
            cell = ws.cell(r, j, v)
            cell.font = F(bold=bold)
            if isinstance(v, (int, float)):
                cell.number_format = "#,##0"
            if fill:
                cell.fill = fill
        r += 1

    line(["ملخص الحسابات (القيم محسوبة وقت التصدير)"], True)
    r += 1
    line(["البيان", "المديونية (الرصيد)", "إجمالي مدفوع"], True, HEAD)
    for cu in d["customers"]:
        if cu["in_summary"]:
            x = c["customers"][cu["id"]]
            line([cu["name"], x["balance"], x["paid"]])
    for e in d["extras"]:
        line([e["name"], e["amount"]])
    line(["إجمالي", s["dues"], s["paid_total"]], True)
    r += 1
    line(["رصيد الحيوانات", "خراف", "ماعز", "أبقار"], True, HEAD)
    line(["الرصيد الافتتاحي"] + [d["opening"][t] for t in TYPES])
    line(["مستلم من العملاء"] + [s["received"][t] for t in TYPES])
    line(["الذبح السنوي (مرحّل)"] + [s["annual_totals"][t] for t in TYPES])
    line(["ذبح الشهر الحالي"] + [s["daily_totals"][t] for t in TYPES])
    line(["ذبح اليوم (داخل ذبح الشهر الحالي)"] + [s["today_totals"][t] for t in TYPES])
    line(["الرصيد الحالي"] + [s["stock"][t] for t in TYPES], True)
    r += 1
    line(["المطابقة", "المبلغ"], True, HEAD)
    for b in d["banks"]:
        line([b["name"], b["amount"]])
    line(["البنك الفعلي", s["bank_total"]])
    line(["النقدية في اليد", d["cash_in_hand"]])
    line(["المستحقات", s["dues"]])
    line(["الإجمالي", s["recon_total"]], True)
    line(["بنك البرنامج", d["program_bank"]])
    line(["نقدية البرنامج", d["program_cash"]])
    line(["إجمالي البرنامج", s["program_total"]], True)
    line(["الصافي (يجب أن يكون صفر)", s["net"]], True)
    ws.column_dimensions["A"].width = 34
    for col in "BCD":
        ws.column_dimensions[col].width = 18

    used = {"الملخص"}
    for cu in d["customers"]:
        w = wb.create_sheet(_sheet_name(cu["name"], used))
        w.sheet_view.rightToLeft = True
        w["A1"] = cu["name"]
        w["A1"].font = F(bold=True, size=14)
        hdr = ["تاريخ", "ملاحظات", "كمية", "أبقار", "ماعز", "خراف", "سعر", "إجمالي", "مدفوع"]
        for j, t in enumerate(hdr, 1):
            cell = w.cell(4, j, t)
            cell.font = F(bold=True)
            cell.fill = HEAD
        r0 = 5
        for i, row in enumerate(cu["rows"]):
            rr = r0 + i
            if row["date"]:
                w.cell(rr, 1, datetime.date.fromisoformat(row["date"])).number_format = "dd/mm/yyyy"
            w.cell(rr, 2, row["note"] or None)
            for j, k in ((3, "qty"), (4, "cows"), (5, "goats"), (6, "sheep"), (7, "price")):
                w.cell(rr, j, row[k] or None)
            w.cell(rr, 8, row["total_override"] if row["total_override"] is not None
                   else f"=SUM(C{rr}:F{rr})*G{rr}")
            w.cell(rr, 9, row["paid"] or None)
        t = r0 + max(len(cu["rows"]), 1)
        w.cell(t, 1, "اجمالي")
        for j in (3, 4, 5, 6, 8, 9):
            col = "ABCDEFGHI"[j - 1]
            w.cell(t, j, f"=SUM({col}{r0}:{col}{t - 1})")
        w["A2"] = "الرصيد (مدفوع − إجمالي)"
        w["C2"] = f"=I{t}-H{t}"
        for row in w.iter_rows(min_row=2, max_row=t):
            for cell in row:
                cell.font = F(bold=(cell.row in (2, t)))
                if cell.column in (3, 4, 5, 6, 7, 8, 9):
                    cell.number_format = "#,##0"
        w.column_dimensions["A"].width = 24
        w.column_dimensions["B"].width = 26
        for col in "CDEFGHI":
            w.column_dimensions[col].width = 14

    def simple(title, headers, rows, fmt_first=None):
        w = wb.create_sheet(title)
        w.sheet_view.rightToLeft = True
        for j, t in enumerate(headers, 1):
            cell = w.cell(1, j, t)
            cell.font = F(bold=True)
            cell.fill = HEAD
        for i, vals in enumerate(rows, start=2):
            for j, v in enumerate(vals, 1):
                cell = w.cell(i, j, v)
                cell.font = F()
                if j == 1 and fmt_first:
                    cell.number_format = fmt_first
        t = len(rows) + 2
        w.cell(t, 1, "الإجمالي").font = F(bold=True)
        for j in (2, 3, 4):
            col = "ABCD"[j - 1]
            cell = w.cell(t, j, f"=SUM({col}2:{col}{max(t - 1, 2)})")
            cell.font = F(bold=True)
        for col in "ABCD":
            w.column_dimensions[col].width = 16

    simple("الذبح اليومي", ["التاريخ", "خراف", "ماعز", "أبقار"],
           [[datetime.date.fromisoformat(x["date"]) if x["date"] else None,
             x["sheep"], x["goats"], x["cows"]] for x in d["daily"]], "dd/mm/yyyy")
    simple("الذبح السنوي", ["الشهر", "خراف", "ماعز", "أبقار"],
           [[f"شهر {x['month']} (مسجّل سابقًا)", x["sheep"], x["goats"], x["cows"]] for x in d["annual"]]
           + [[month_label(a["month"]), a["sheep"], a["goats"], a["cows"]] for a in s["annual_auto"]]
           + [[month_label(current_month()) + " (الشهر الحالي)", s["daily_totals"]["sheep"],
               s["daily_totals"]["goats"], s["daily_totals"]["cows"]]])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ══════════════════════════════════════════════════════════════════════════
#  5) التخزين
# ══════════════════════════════════════════════════════════════════════════


def save_data(d):
    with LOCK:
        if DATA_FILE.exists():
            bdir = DATA_FILE.parent / "backups"
            daily = bdir / f"{DATA_FILE.stem}_{datetime.date.today().isoformat()}.json"
            if not daily.exists():
                bdir.mkdir(exist_ok=True)
                shutil.copy2(DATA_FILE, daily)
            shutil.copy2(DATA_FILE, DATA_FILE.with_name(DATA_FILE.name + ".bak"))
        tmp = DATA_FILE.with_name(DATA_FILE.name + ".tmp")
        tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, DATA_FILE)


class DataFileError(Exception):
    """ملف البيانات فيه قيمة غير صالحة — بنقول مكانها بدل ما نصفّرها."""


def load_data():
    if DATA_FILE.exists():
        try:
            return clean(json.loads(DATA_FILE.read_text(encoding="utf-8")))
        except ValueError as e:
            raise DataFileError(
                f"ملف البيانات «{DATA_FILE.name}» فيه قيمة غير صالحة — {e}\n"
                f"الملف ما اتغيرش. صحّح القيمة دي في الملف، أو ارجع لنسخة من فولدر backups."
            ) from e
    seed = APP_DIR / "حسابات.xlsx"
    if seed.exists():
        try:
            d = import_xlsx(seed)
            save_data(d)
            return d
        except Exception as e:                      # noqa
            print("تعذر استيراد حسابات.xlsx:", e)
    return empty_data()


# ══════════════════════════════════════════════════════════════════════════
#  6) الخادم المحلي
# ══════════════════════════════════════════════════════════════════════════


class Handler(BaseHTTPRequestHandler):
    server_version = "Hesabat/1.0"

    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype="application/json; charset=utf-8", extra=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        elif isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _body(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > 50 * 1024 * 1024:
            raise ValueError("الملف كبير جدًا")
        return self.rfile.read(n)

    def _state(self):
        return {"data": DATA, "computed": compute(DATA)}

    def do_GET(self):
        global DATA
        try:
            path = urlparse(self.path).path
            if path == "/":
                self._send(200, INDEX_HTML, "text/html; charset=utf-8")
            elif path == "/api/state":
                with LOCK:
                    self._send(200, self._state())
            elif path == "/api/export":
                with LOCK:
                    blob = export_xlsx(DATA)
                self._send(200, blob, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           {"Content-Disposition": 'attachment; filename="hesabat.xlsx"'})
            elif path == "/api/backup":
                with LOCK:
                    self._send(200, DATA)
            elif path == "/favicon.ico":
                self._send(204, b"", "image/x-icon")
            else:
                self._send(404, {"error": "not found"})
        except ImportError:
            self._send(500, {"error": "مكتبة openpyxl غير مثبتة. شغّل:  pip install openpyxl"})
        except Exception as e:                      # noqa
            self._send(500, {"error": str(e)})

    def do_POST(self):
        global DATA
        try:
            path = urlparse(self.path).path
            raw = self._body()
            if path == "/api/save":
                d = clean(json.loads(raw.decode("utf-8")))
                with LOCK:
                    DATA = d
                    save_data(DATA)
                    self._send(200, {"computed": compute(DATA)})
            elif path in ("/api/restore", "/api/import"):
                d = import_xlsx(raw) if path == "/api/import" else clean(json.loads(raw.decode("utf-8")))
                with LOCK:
                    if DATA_FILE.exists():
                        shutil.copy2(DATA_FILE, DATA_FILE.with_name("hesabat_before_replace.json"))
                    DATA = d
                    save_data(DATA)
                    self._send(200, self._state())
            else:
                self._send(404, {"error": "not found"})
        except ImportError:
            self._send(500, {"error": "مكتبة openpyxl غير مثبتة. شغّل:  pip install openpyxl"})
        except Exception as e:                      # noqa
            self._send(400, {"error": str(e)})


def print_report(d):
    c = compute(d)
    s = c["summary"]
    p = print
    p("=" * 50)
    for cu in d["customers"]:
        x = c["customers"][cu["id"]]
        mark = "" if cu["in_summary"] else "  (خارج الملخص)"
        p(f"{cu['name']:<12} رصيد={x['balance']:>12,}  مدفوع={x['paid']:>12,}{mark}")
    for e in d["extras"]:
        p(f"{e['name']:<30} {e['amount']:>12,}")
    p(f"إجمالي المستحقات = {s['dues']:,}    إجمالي المدفوع = {s['paid_total']:,}")
    p("الرصيد الحالي  خراف={sheep}  ماعز={goats}  أبقار={cows}".format(**s["stock"]))
    p(f"البنك الفعلي={s['bank_total']:,}  الإجمالي={s['recon_total']:,}  "
      f"إجمالي البرنامج={s['program_total']:,}  الصافي={s['net']:,}")
    p("=" * 50)


def main():
    global DATA, DATA_FILE
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:                               # noqa
        pass
    ap = argparse.ArgumentParser(description="Hesabat - accounts program")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--data", help="path of the data json file")
    ap.add_argument("--import-xlsx", metavar="FILE")
    ap.add_argument("--export-xlsx", metavar="FILE")
    ap.add_argument("--report", action="store_true")
    a = ap.parse_args()
    if a.data:
        DATA_FILE = Path(a.data).resolve()
    try:
        if a.import_xlsx:
            DATA = import_xlsx(a.import_xlsx)
            save_data(DATA)
            print("imported ->", DATA_FILE)
        else:
            DATA = load_data()
    except (DataFileError, ValueError) as e:
        sys.exit(f"\n{e}\n")
    if a.export_xlsx:
        Path(a.export_xlsx).write_bytes(export_xlsx(DATA))
        print("exported ->", a.export_xlsx)
    if a.report:
        print_report(DATA)
    if a.import_xlsx or a.export_xlsx or a.report:
        return
    srv = None
    for port in range(a.port, a.port + 20):
        try:
            srv = ThreadingHTTPServer(("127.0.0.1", port), Handler)
            break
        except OSError:
            continue
    if srv is None:
        sys.exit("no free port")
    url = f"http://127.0.0.1:{srv.server_address[1]}/"
    print("Hesabat is running at", url, " (Ctrl+C to stop)")
    if not a.no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nbye")


# ══════════════════════════════════════════════════════════════════════════
#  7) الواجهة (صفحة واحدة)
# ══════════════════════════════════════════════════════════════════════════

INDEX_HTML = r"""<!doctype html>
<html lang="ar" dir="rtl">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>برنامج الحسابات</title>
<style>
:root{--bg:#f4f6f5;--card:#fff;--ink:#1d2430;--mut:#667085;--line:#dfe5e3;--acc:#1f6f5c;--acc2:#e3f0ec;
--pos-bg:#c6efce;--pos:#006100;--neg-bg:#ffc7ce;--neg:#9c0006}
*{box-sizing:border-box}
body{margin:0;font-family:"Segoe UI",Tahoma,Arial,sans-serif;background:var(--bg);color:var(--ink);font-size:15px}
header{background:var(--acc);color:#fff;padding:10px 16px;display:flex;gap:8px;align-items:center;flex-wrap:wrap;position:sticky;top:0;z-index:5}
header h1{font-size:18px;margin:0 0 0 12px}
header .sp{flex:1}
#status{font-size:13px;opacity:.95;min-width:110px}
#status.err{color:#ffd0d0;font-weight:bold}
button,.btn{font:inherit;cursor:pointer;border:1px solid var(--line);background:#fff;color:var(--ink);border-radius:8px;padding:6px 12px}
header button,header .btn{background:rgba(255,255,255,.14);color:#fff;border-color:rgba(255,255,255,.35)}
button:hover,.btn:hover{filter:brightness(.96)}
button.danger{color:var(--neg);border-color:#e9b3b8}
button.x{padding:2px 8px;color:var(--neg);border-color:transparent;background:transparent}
button.add{margin-top:8px;color:var(--acc);border-style:dashed}
#tabs{display:flex;gap:6px;flex-wrap:wrap;padding:10px 16px 0}
#tabs button{border-radius:8px 8px 0 0;border-bottom:none;background:#e9eeed}
#tabs button.on{background:var(--card);font-weight:bold;color:var(--acc);box-shadow:0 -2px 0 var(--acc) inset}
#tabs button.off{opacity:.65}
main{padding:0 16px 40px}
#body{background:transparent;padding-top:12px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(360px,100%),1fr));gap:14px;align-items:start}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px}
.card h2{margin:0 0 10px;font-size:16px;color:var(--acc)}
table{border-collapse:collapse;width:100%}
th,td{padding:5px 6px;border-bottom:1px solid var(--line);text-align:right}
th{background:var(--acc2);font-size:13px;white-space:nowrap}
td.n,th.n{text-align:center}
tfoot td{font-weight:bold;background:#fafcfb}
input{font:inherit;padding:4px 6px;border:1px solid var(--line);border-radius:6px;width:100%;min-width:0;background:#fff}
input[type=checkbox]{width:auto;min-width:0}
input.num{text-align:center}
table:not(.ledger) input.num{min-width:56px}
input[type=number]{-moz-appearance:textfield;appearance:textfield}
input[type=number]::-webkit-inner-spin-button,input[type=number]::-webkit-outer-spin-button{-webkit-appearance:none;margin:0}
input:focus{outline:2px solid #9fd3c4;border-color:var(--acc)}
.scroll{overflow:auto;max-height:68vh;border:1px solid var(--line);border-radius:10px;background:#fff}
.scroll thead th{position:sticky;top:0;z-index:1}
[data-sign]{display:inline-block;padding:1px 9px;border-radius:6px;min-width:36px;text-align:center}
.pos{background:var(--pos-bg);color:var(--pos)}
.neg{background:var(--neg-bg);color:var(--neg)}
.head{display:flex;gap:16px;align-items:center;flex-wrap:wrap;margin-bottom:12px}
.head label{display:flex;gap:6px;align-items:center}
.head input[type=text]{width:200px;max-width:100%}
.big{font-size:17px}
.note{color:var(--mut);font-size:13px;margin:6px 0 0}
a{color:var(--acc);text-decoration:none;font-weight:600}
[hidden]{display:none!important}
button:disabled{opacity:.4;cursor:not-allowed}
header button.ic{padding:5px 9px;display:inline-flex;align-items:center}
header button.ic svg{width:20px;height:20px;fill:#fff}
input:disabled{background:#eef2f1;color:#555;cursor:not-allowed}
tr.carry td{background:#f4f8f7}
.dt{position:relative;display:inline-flex;gap:4px;align-items:center;direction:ltr}
.dt input.dt-t{flex:1;width:auto;min-width:84px;text-align:center;direction:ltr}
.head .dt input.dt-t{flex:none;width:120px}
.dt input.dt-p{position:absolute;left:0;bottom:0;width:1px;height:1px;min-width:0;padding:0;border:0;opacity:0;pointer-events:none}
.dt button.dt-b{padding:2px 6px}
input.rod{direction:ltr}
.pk,.mp{display:inline-flex;gap:6px;align-items:center}
.mp{gap:4px}.mp button{padding:3px 10px}
.sel{font:inherit;padding:4px 6px;border:1px solid var(--line);border-radius:6px;background:#fff}
.yrs{margin-inline-start:18px;font-size:15px;font-weight:400;color:var(--ink);vertical-align:middle}
.yrs .sel{padding:3px 8px}
.yrs button{padding:2px 10px;line-height:1.25}
@keyframes glowtd{0%,55%{background-color:#fff1b8;box-shadow:inset 0 2px 0 #f2b705,inset 0 -2px 0 #f2b705}100%{background-color:transparent;box-shadow:inset 0 0 0 0 transparent}}
@keyframes glowin{0%,55%{background-color:#fff1b8}100%{background-color:#fff}}
tr.glow td{animation:glowtd 2.6s ease-out}
tr.glow input{animation:glowin 2.6s ease-out}
/* ── جداول الدفتر / الذبح اليومي: الأعمدة بتتوزع على عرض الشاشة من غير شريط تمرير ── */
table.ledger{table-layout:fixed;width:100%}
.ledger th,.ledger td{padding:4px 3px}
.ledger input{padding:4px 2px;font-size:14px}
.ledger th{white-space:normal;font-size:12.5px}
.ledger .dt{display:flex;width:100%}
.ledger .c-date{width:136px}.ledger .c-act{width:36px}
.ledger.cust .c-note{width:15%}.ledger.cust .c-q{width:7.5%}.ledger.cust .c-pr{width:8.5%}
.ledger.cust .c-tot{width:11%}.ledger.cust .c-paid{width:10%}
.note-suggestions{position:fixed;z-index:10;overflow:auto;padding:3px;background:var(--card);border:1px solid var(--line);border-radius:8px;box-shadow:0 4px 12px #0002;text-align:start}
.note-suggestions [role=option]{padding:5px 8px;overflow-wrap:anywhere;cursor:pointer;border-radius:4px}
.note-suggestions [role=option]:hover,.note-suggestions [aria-selected=true]{background:var(--acc2)}
.print-only,.pv{display:none}
/* شاشة صغيرة: كل سطر بيبقى كارت فيه اسم كل خانة فوقها */
@media screen and (max-width:880px){
  .scroll{max-height:none;overflow:visible;border:0;background:transparent;border-radius:0}
  .ledger,.ledger tbody,.ledger tfoot,.ledger tr,.ledger td{display:block}
  .ledger{table-layout:auto}
  .ledger colgroup,.ledger thead{display:none}
  .ledger tr{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:6px 8px;background:#fff;
    border:1px solid var(--line);border-radius:10px;padding:8px;margin-bottom:8px}
  .ledger tr.carry{background:#f4f8f7}
  .ledger tfoot tr{background:var(--acc2)}
  .ledger td{border:0;padding:0;min-width:0;background:transparent!important}
  .ledger td::before{content:attr(data-label);display:block;font-size:12px;color:var(--mut);margin-bottom:2px}
  .ledger td[data-label=""]::before{display:none}
  .ledger td:empty{display:none}
  .ledger td.cd,.ledger td.cn{grid-column:span 2}
  .ledger td.cs{grid-column:1/-1;font-weight:bold}
  .ledger td.act{display:flex;align-items:flex-end}
  .ledger input{font-size:15px;padding:6px 4px}
  .ledger td.n{text-align:center}
}
@media screen and (max-width:520px){
  .ledger tr{grid-template-columns:repeat(2,minmax(0,1fr))}
  main{padding:0 8px 30px}#tabs{padding:8px 8px 0}
}
/* ── الطباعة: كل حاجة تظهر في الصفحة، من غير أزرار ولا شريط تمرير ── */
@page{margin:10mm}
@media print{
  header,#tabs,button,.x,.add,.pk,.mp,#jmsg,#status,.note-suggestions{display:none!important}
  body{background:#fff;font-size:11.5px;-webkit-print-color-adjust:exact;print-color-adjust:exact}
  main{padding:0}#body{padding-top:0}
  .print-only{display:block}
  .scroll{max-height:none;overflow:visible;border:0;border-radius:0}
  .scroll thead th{position:static}
  .grid{display:block}
  .card{border:0;padding:0 0 8px;margin-bottom:10px;break-inside:avoid}
  .head{gap:8px 18px;margin-bottom:6px}
  table{width:100%}
  th,td{padding:3px 4px;white-space:normal;word-break:break-word}
  thead{display:table-header-group}tfoot{display:table-footer-group}tr{break-inside:avoid}
  /* الحقول بتتبدّل بنص عادي عشان القيمة تظهر كاملة وتلف في السطر */
  #body input:not([type=checkbox]){display:none!important}
  .pv{display:block;min-height:1em;text-align:right}
  td.n .pv,th.n,input.num+.pv,.ledger td .pv.n{text-align:center}
  .dt{display:block;direction:ltr}.dt .pv{text-align:center}
  .ledger{table-layout:fixed}
  .ledger tr>:last-child{display:none}
  .ledger.cust .c-date{width:13%}.ledger.cust .c-note{width:19%}.ledger.cust .c-q{width:8%}
  .ledger.cust .c-pr{width:10%}.ledger.cust .c-tot{width:14%}.ledger.cust .c-paid{width:12%}
  .ledger.dly .c-date{width:40%}.ledger.dly .c-ty{width:20%}
  [data-sign]{padding:0 6px}
  #body a.mlink{color:inherit;font-weight:inherit;text-decoration:none}   /* اسم الشهر في الطباعة يفضل نص عادي */
  #body .noprint{display:none!important}                                     /* إرشادات الضغط ملهاش لازمة على الورق */
}
</style>
</head>
<body>
<div id="tabNotice" role="status" hidden style="min-height:100vh;display:grid;place-items:center;text-align:center;font-size:1.25rem;padding:16px;box-sizing:border-box"></div>
<header hidden>
  <h1>📒 برنامج الحسابات</h1>
  <span id="status"></span>
  <span class="sp"></span>
  <button id="undo" class="ic" title="تراجع (Ctrl+Z)" disabled><svg viewBox="0 0 24 24"><path d="M12.5 8c-2.65 0-5.05.99-6.9 2.6L2 7v9h9l-3.62-3.62c1.39-1.16 3.16-1.88 5.12-1.88 3.54 0 6.55 2.31 7.6 5.5l2.37-.78C21.08 11.03 17.15 8 12.5 8z"/></svg></button>
  <label class="btn">⬆ استيراد Excel<input id="imp" type="file" accept=".xlsx" hidden></label>
  <button id="exp">⬇ تصدير Excel</button>
  <button id="bak">💾 نسخة احتياطية</button>
  <label class="btn">♻ استرجاع نسخة<input id="rest" type="file" accept=".json" hidden></label>
  <button onclick="window.print()">🖨 طباعة</button>
</header>
<div id="tabs" hidden></div>
<main hidden><div id="body"></div></main>

<script>
(async()=>{
const notice=document.getElementById('tabNotice');
function showTabNotice(message){
  notice.textContent=message;notice.hidden=false;document.body.replaceChildren(notice);
}
if(!navigator.locks){showTabNotice('المتصفح لا يدعم تشغيل البرنامج بأمان في تبويب واحد');return;}
try{
  await navigator.locks.request('hesabat-active-tab',{ifAvailable:true},async lock=>{
    if(!lock){showTabNotice('البرنامج مفتوح في تبويب تاني');return;}
    document.querySelectorAll('body > header, #tabs, body > main').forEach(el=>{el.hidden=false;});
    startApp();
    // Keep the lock for this document's lifetime; the browser releases it on close/navigation.
    await new Promise(()=>{});
  });
}catch(e){showTabNotice('تعذّر تشغيل البرنامج في تبويب واحد');}

function startApp(){
const TYPES=['sheep','goats','cows'];
const TL={sheep:'خراف 🐑',goats:'ماعز 🐐',cows:'أبقار 🐄'};
let S=null,tab='summary',seq=0,saveTimer=null;
const $=(s,e=document)=>e.querySelector(s);

function h(tag,attrs,...kids){
  const e=document.createElement(tag);
  for(const [k,v] of Object.entries(attrs||{})){
    if(k==='class')e.className=v;
    else if(k.startsWith('on'))e.addEventListener(k.slice(2),v);
    else if(v!==null&&v!==undefined&&v!==false)e.setAttribute(k,v===true?'':v);
  }
  for(const kid of kids.flat(Infinity)){
    if(kid===null||kid===undefined||kid===false)continue;
    e.append(kid.nodeType?kid:document.createTextNode(String(kid)));
  }
  return e;
}
const fmt=v=>(v===null||v===undefined||v==='')?'':Number(v).toLocaleString('en-US',{maximumFractionDigits:2});
const todayISO=()=>{const d=new Date();return new Date(d-d.getTimezoneOffset()*60000).toISOString().slice(0,10)};
const fmtD=iso=>{const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(iso||'');return m?m[3]+'/'+m[2]+'/'+m[1]:'';};   // يوم/شهر/سنة
function parseD(str){
  const t=String(str||'').replace(/[٠-٩]/g,c=>c.charCodeAt(0)-1632).trim();
  const m=t.match(/^(\d{1,2})\s*[\/\-.]\s*(\d{1,2})\s*[\/\-.]\s*(\d{2}|\d{4})$/);
  if(!m)return null;
  let d=+m[1],mo=+m[2],y=+m[3];if(y<100)y+=2000;
  const dt=new Date(Date.UTC(y,mo-1,d));
  if(dt.getUTCFullYear()!==y||dt.getUTCMonth()!==mo-1||dt.getUTCDate()!==d)return null;
  return dt.toISOString().slice(0,10);
}
function ensureToday(){            // لو مفيش سطر بتاريخ النهارده في الذبح اليومي يتضاف (سطر واحد بس)
  const t=todayISO();
  if(S.data.daily.some(r=>r.date===t))return false;
  S.data.daily.push({date:t,sheep:0,goats:0,cows:0});return true;
}
function nextDate(iso){ if(!iso)return todayISO(); const d=new Date(iso+'T00:00:00Z'); d.setUTCDate(d.getUTCDate()+1); return d.toISOString().slice(0,10); }

async function api(path,opts={}){
  const r=await fetch(path,opts);
  const ct=r.headers.get('content-type')||'';
  if(ct.includes('application/json')){const j=await r.json(); if(!r.ok)throw new Error(j.error||r.status); return j;}
  if(!r.ok)throw new Error('HTTP '+r.status);
  return r;
}
function setStatus(m,err){const s=$('#status');s.textContent=m;s.className=err?'err':'';}

/* ── الحفظ والتراجع ── */
let undoStack=[],lastSnap=null,hooks=[],pendingGlow=null,pendingMsg=null;
let ayear=null;                                  // السنة المعروضة في تبويب الذبح السنوي
function updUndo(){const b=$('#undo');if(b){b.disabled=!undoStack.length;b.title=undoHint();}}
function pushUndo(why){if(lastSnap===null)return;undoStack.push({s:lastSnap,w:why||null});if(undoStack.length>100)undoStack.shift();}
function commit(why){
  const cur=JSON.stringify(S.data);
  if(cur!==lastSnap){pushUndo(why);lastSnap=cur;updUndo();}
}
function replaceAll(ns,why){                     // استيراد / استرجاع (ممكن التراجع عنهم)
  pushUndo(why);S=ns;lastSnap=JSON.stringify(S.data);updUndo();tab='summary';render();
}
function queueSave(){commit();setStatus('… جارٍ الحفظ');clearTimeout(saveTimer);saveTimer=setTimeout(doSave,300);}
async function doSave(successMessage='✔ تم الحفظ'){
  saveTimer=null;
  const my=++seq;
  try{
    const r=await api('/api/save',{method:'POST',body:JSON.stringify(S.data)});
    if(my===seq){S.computed=r.computed;paintAll();setStatus(successMessage);}
  }catch(e){setStatus('⚠ فشل الحفظ: '+e.message,true);}
}
async function structural(successMessage,why){commit(why);clearTimeout(saveTimer);hooks=[];await doSave(successMessage);render();}   // hooks=[] : الهوكس القديمة بتشاور على أسطر اتمسحت
async function flush(){if(saveTimer){clearTimeout(saveTimer);await doSave();}}
// الحفظ المؤجل (٣٠٠ ملّي) بيتفلش قبل ما التاب يتقفل أو يتخفي، عشان آخر تعديل مايضيعش
function flushBeacon(){
  if(!saveTimer)return;
  clearTimeout(saveTimer);saveTimer=null;
  try{fetch('/api/save',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(S.data),keepalive:true});}catch(e){}
}
addEventListener('pagehide',flushBeacon);
document.addEventListener('visibilitychange',function(){if(document.visibilityState==='hidden')flushBeacon();});
async function undo(){
  if(!undoStack.length)return;
  clearTimeout(saveTimer);
  const it=undoStack.pop();
  S.data=JSON.parse(it.s);lastSnap=it.s;updUndo();
  if(tab.startsWith('c:')&&!S.data.customers.some(x=>x.id===tab.slice(2)))tab='summary';
  await structural('↶ تم التراجع');
}

/* ── نص تلميح زر التراجع: بيقول الضغطة الجاية هترجّع إيه ── */
const UMAX=3;                                    // أقصى عدد تغييرات تتوصف في التلميح
const UTL={sheep:'خراف',goats:'ماعز',cows:'أبقار'};
const UF={qty:'الكمية',cows:'الأبقار',goats:'الماعز',sheep:'الخراف',price:'السعر',paid:'المدفوع',
          total_override:'الإجمالي اليدوي',year:'السنة',month:'الشهر',name:'الاسم'};
const U_SET=[['cash_in_hand','النقدية في اليد'],['program_bank','بنك البرنامج'],['program_cash','نقدية البرنامج']];
const uSame=(a,b)=>(a??null)===(b??null);
const uNum=v=>(v==null)?'—':(fmt(r4(+v||0))||'0');
const uCut=(t,n)=>{t=String(t??'').trim();return t.length>n?t.slice(0,n)+'…':t;};
const uDay=iso=>{const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(iso||'');return m?(+m[3])+' '+MONTHS_AR[+m[2]-1]+' '+m[1]:'';};
function uFields(out,noun,P,C,fields,who){       // سطور: مقارنة سطر بسطر (نفس العدد) أو المحذوف/المضاف
  P=P||[];C=C||[];
  if(P.length===C.length){
    P.forEach((r,i)=>{
      const q=C[i]||{};
      fields.forEach(f=>{
        if(uSame(r[f],q[f]))return;
        if(f==='date'){out.push('هيرجّع تاريخ '+noun+' '+uDay(r.date)+' بدل '+(uDay(q.date)||'من غير تاريخ'));return;}
        if(f==='note'){out.push('هيرجّع الملاحظات في '+noun+' '+who(r)+' «'+uCut(r.note,20)+'»');return;}
        out.push('هيرجّع '+(UF[f]||f)+' في '+noun+' '+who(r)+' من '+uNum(q[f])+' لـ '+uNum(r[f]));
      });
    });
    return;
  }
  const cnt=A=>{const m=new Map();A.forEach(r=>{const k=(r&&r.date)||'';m.set(k,(m.get(k)||0)+1);});return m;};
  const mp=cnt(P),mc=cnt(C);let n=0;
  new Set([...mp.keys(),...mc.keys()]).forEach(k=>{
    const d=(mp.get(k)||0)-(mc.get(k)||0);
    if(d>0){out.push('هيرجّع '+noun+' '+(uDay(k)||'من غير تاريخ')+' اللي اتحذف');n++;}
    else if(d<0){out.push('هيشيل '+noun+' '+(uDay(k)||'من غير تاريخ')+' اللي اتضاف');n++;}
  });
  if(!n)out.push('هيرجّع '+noun+' زي ما كان');
}
function undoDiff(p,c){                          // الفرق بين الحالة الحالية واللي هترجع
  const out=[];
  U_SET.forEach(([k,l])=>{if(!uSame(p[k],c[k]))out.push('هيرجّع '+l+' من '+uNum(c[k])+' لـ '+uNum(p[k]));});
  const po=p.opening||{},co=c.opening||{};
  TYPES.forEach(t=>{if(!uSame(po[t],co[t]))out.push('هيرجّع الرصيد الافتتاحي ('+UTL[t]+') من '+uNum(co[t])+' لـ '+uNum(po[t]));});
  [['extras','بند إضافي'],['banks','بنك']].forEach(([k,l])=>{
    const P=p[k]||[],C=c[k]||[];
    if(P.length===C.length){
      P.forEach((r,i)=>{const q=C[i]||{};
        if(!uSame(r.name,q.name))out.push('هيرجّع اسم '+l+' «'+uCut(r.name,16)+'» بدل «'+uCut(q.name,16)+'»');
        if(!uSame(r.amount,q.amount))out.push('هيرجّع '+l+' «'+uCut(r.name||q.name,16)+'» من '+uNum(q.amount)+' لـ '+uNum(r.amount));
      });
    }else{
      const n=P.length-C.length;
      out.push(n>0?'هيرجّع '+n+' '+l+' اتحذف':'هيشيل '+(-n)+' '+l+' اتضاف');
    }
  });
  const P=p.customers||[],C=c.customers||[];
  const pc=new Map(P.map(x=>[x.id,x])),cc=new Map(C.map(x=>[x.id,x]));
  P.forEach(x=>{if(!cc.has(x.id))out.push('هيرجّع العميل «'+uCut(x.name,16)+'» وسطوره ('+(x.rows||[]).length+')');});
  C.forEach(x=>{if(!pc.has(x.id))out.push('هيشيل العميل «'+uCut(x.name,16)+'» اللي اتضاف');});
  P.forEach(x=>{
    const y=cc.get(x.id);if(!y)return;
    if(!uSame(x.name,y.name))out.push('هيرجّع اسم العميل «'+uCut(x.name,16)+'» بدل «'+uCut(y.name,16)+'»');
    if(!!x.in_summary!==!!y.in_summary)out.push('«'+uCut(y.name,16)+'» '+(x.in_summary?'هيرجع':'هيخرج')+' من الملخص العام');
    uFields(out,'سطر «'+uCut(y.name||x.name,14)+'»',x.rows,y.rows,
            ['date','qty','cows','goats','sheep','price','paid','total_override','note'],r=>uDay(r&&r.date));
  });
  uFields(out,'يوم',p.daily,c.daily,['date',...TYPES],r=>uDay(r&&r.date));
  const A=p.annual||[],B=c.annual||[];
  if(A.length===B.length){
    A.forEach((r,i)=>{const q=B[i]||{};
      const who='شهر '+r.month+(r.year?' سنة '+r.year:' من غير سنة');
      ['month','year',...TYPES].forEach(f=>{
        if(uSame(r[f],q[f]))return;
        out.push('هيرجّع '+(UF[f]||UTL[f])+' في سطر الذبح السنوي '+who+' من '+uNum(q[f])+' لـ '+uNum(r[f]));
      });
    });
  }else if(A.length!==B.length)out.push('هيرجّع جدول الذبح السنوي زي ما كان');
  return out;
}
function undoHint(){
  const base='تراجع (Ctrl+Z)';
  if(!undoStack.length)return base;
  const it=undoStack[undoStack.length-1];
  if(it.w)return base+' — '+it.w;
  if(!S||!S.data||!it.s||it.s.length>2000000)return base;
  let prev;try{prev=JSON.parse(it.s);}catch(e){return base;}
  if(!prev||typeof prev!=='object')return base;
  let parts=[];try{parts=undoDiff(prev,S.data);}catch(e){return base;}
  if(!parts.length)return base;
  const more=parts.length>UMAX?'، وكمان '+(parts.length-UMAX)+' تغيير':'';
  return base+' — '+parts.slice(0,UMAX).join('، ')+more;
}

/* ── القيم المحسوبة ── */
function getC(key){return key.split('.').reduce((o,k)=>o==null?o:o[k],S.computed);}
function paint(el){
  const v=getC(el.dataset.c);
  el.textContent=fmt(v);
  if(el.dataset.sign){el.classList.toggle('pos',v>0);el.classList.toggle('neg',v<0);}
}
function paintAll(){
  document.querySelectorAll('[data-c]').forEach(paint);
  const m=$('#netMsg'); if(m){const n=S.computed.summary.net; m.textContent=(n===0)?'✔ مطابق':'⚠ يوجد فرق';}
  hooks.forEach(f=>f());
}
function C(key,sign){const s=h('span',{'data-c':key,'data-sign':sign?'1':null});paint(s);return s;}

/* ── حقول الإدخال ── */
function txt(o,k,cb,type){
  type=type||'text';
  const i=h('input',{type,value:o[k]??''});
  i.addEventListener('change',()=>{o[k]=(type==='date'&&i.value==='')?null:i.value;queueSave();if(cb)cb();});
  return i;
}
let closeNoteSuggestions=null,noteListId=0;
window.addEventListener('scroll',e=>{
  if(closeNoteSuggestions&&!e.target.classList?.contains('note-suggestions'))closeNoteSuggestions();
},true);
window.addEventListener('resize',()=>closeNoteSuggestions?.());
function traderNote(r){
  const i=h('input',{type:'text',value:r.note??''}),id='note-suggestions-'+(++noteListId);
  const list=h('div',{id,class:'note-suggestions',role:'listbox','aria-label':'اقتراحات الملاحظات',hidden:true});
  const fold=s=>s.trim().normalize('NFC').toLowerCase();
  i.setAttribute('role','combobox');i.setAttribute('aria-label','ملاحظات');
  i.setAttribute('aria-autocomplete','list');i.setAttribute('aria-controls',id);
  i.setAttribute('aria-expanded','false');i.setAttribute('autocomplete','off');
  let active=-1;
  function close(){
    list.hidden=true;list.replaceChildren();active=-1;i.setAttribute('aria-expanded','false');
    i.removeAttribute('aria-activedescendant');if(closeNoteSuggestions===close)closeNoteSuggestions=null;
  }
  function save(){if(r.note!==i.value){r.note=i.value;queueSave();}}
  function choose(value){i.value=value;close();save();}
  function suggest(){
    close();const prefix=fold(i.value);if(!prefix)return;
    const seen=new Set();
    for(const c of S.data.customers){
      for(const row of c.rows){
        const value=(row.note||'').trim(),key=fold(value);
        if(row===r || !key.startsWith(prefix) || value===i.value || seen.has(key))continue;
        seen.add(key);
        const option=h('div',{role:'option',id:id+'-'+seen.size,'aria-selected':'false',
          onpointerdown:e=>e.preventDefault(),onclick:()=>choose(value)},value);
        list.append(option);
      }
    }
    if(!seen.size)return;
    closeNoteSuggestions?.();closeNoteSuggestions=close;
    const b=i.getBoundingClientRect(),w=Math.min(Math.max(b.width,200),window.innerWidth-16);
    const below=window.innerHeight-b.bottom-8,above=b.top-8,up=below<150&&above>below;
    list.style.width=w+'px';list.style.left=Math.max(8,Math.min(b.right-w,window.innerWidth-w-8))+'px';
    list.style.maxHeight=Math.max(0,Math.min(220,up?above:below))+'px';
    list.style.top=up?'auto':(b.bottom+3)+'px';list.style.bottom=up?(window.innerHeight-b.top+3)+'px':'auto';
    list.hidden=false;i.setAttribute('aria-expanded','true');
  }
  i.addEventListener('input',e=>{if(!e.isComposing)suggest();});
  i.addEventListener('compositionend',suggest);
  i.addEventListener('change',save);
  i.addEventListener('blur',close);
  i.addEventListener('keydown',e=>{
    if(e.isComposing||list.hidden)return;
    if(e.key==='Escape'){e.preventDefault();close();return;}
    if(e.key==='Enter'&&active>=0){e.preventDefault();list.children[active].click();return;}
    if(e.key!=='ArrowDown'&&e.key!=='ArrowUp')return;
    e.preventDefault();const n=list.children.length;
    active=e.key==='ArrowDown'?(active+1)%n:active<=0?n-1:active-1;
    [...list.children].forEach((option,j)=>option.setAttribute('aria-selected',String(j===active)));
    const option=list.children[active];i.setAttribute('aria-activedescendant',option.id);
    if(option.offsetTop<list.scrollTop)list.scrollTop=option.offsetTop;
    else if(option.offsetTop+option.offsetHeight>list.scrollTop+list.clientHeight)
      list.scrollTop=option.offsetTop+option.offsetHeight-list.clientHeight;
  });
  return [i,list];
}
function num(o,k,opt){
  opt=opt||{};
  const i=h('input',{type:'number',step:'any',class:'num',value:o[k]??'',placeholder:opt.ph||''});
  let editingZero=false;
  i.addEventListener('click',e=>{
    if(e.detail>0 && o[k]===0 && i.value==='0' && !editingZero){
      editingZero=true;i.dataset.editingZero='1';i.value='';
    }
  });
  i.addEventListener('change',()=>{
    const v=i.value,n=v===''?(opt.nullable?null:0):parseFloat(v);
    if(v==='' && n===0)i.value='0';
    if(o[k]!==n){o[k]=n;queueSave();}
  });
  i.addEventListener('blur',()=>{
    if(editingZero && i.value==='' && o[k]===0)i.value='0';
    editingZero=false;delete i.dataset.editingZero;
  });
  return i;
}
function chk(o,k){
  const i=h('input',{type:'checkbox'});i.checked=!!o[k];
  i.addEventListener('change',()=>{o[k]=i.checked;queueSave();renderTabs();});
  return i;
}
const xbtn=(fn,t)=>h('button',{class:'x',title:t||'حذف',onclick:fn},'✕');

/* ── التبويبات ── */
function renderTabs(){
  const t=$('#tabs');t.replaceChildren();
  const mk=(id,label,cls)=>h('button',{class:(tab===id?'on ':'')+(cls||''),onclick:async()=>{await flush();tab=id;if(id==='daily'){dmonth=curMonth();if(ensureToday()){commit();hooks=[];await doSave();}}render();}},label);
  t.append(mk('summary','📊 الملخص'));
  S.data.customers.forEach(c=>t.append(mk('c:'+c.id,c.name,c.in_summary?'':'off')));
  t.append(mk('daily','🔪 الذبح اليومي'),mk('annual','📅 الذبح السنوي'));
  t.append(h('button',{onclick:addCustomer},'＋ عميل جديد'));
}
/* بيحط اسم العمود على كل خانة عشان يظهر فوقها في شكل الكروت (الشاشات الصغيرة) */
function labelTable(t){
  const hs=[...t.querySelectorAll('thead th')].map(x=>x.textContent.trim());
  t.querySelectorAll('tbody tr,tfoot tr').forEach(tr=>{
    let i=0;
    [...tr.children].forEach(c=>{
      const span=+c.getAttribute('colspan')||1;
      if(span>1||(tr.parentNode.tagName==='TFOOT'&&i===0)){c.classList.add('cs');c.setAttribute('data-label','');}
      else c.setAttribute('data-label',hs[i]||'');
      i+=span;
    });
  });
}
function render(){
  closeNoteSuggestions?.();renderTabs();hooks=[];$('#body').replaceChildren(view());document.querySelectorAll('table.ledger').forEach(labelTable);hooks.forEach(f=>f());
  if(pendingMsg){const m=$('#jmsg');if(m)m.textContent=pendingMsg;pendingMsg=null;}
  if(pendingGlow!==null){
    const tr=document.querySelector(`tr[data-ri="${pendingGlow}"]`);pendingGlow=null;
    if(tr){tr.scrollIntoView({block:'center',behavior:'smooth'});tr.classList.add('glow');setTimeout(()=>tr.classList.remove('glow'),2800);}
  }
}
function view(){
  if(tab==='summary')return viewSummary();
  if(tab==='daily')return viewDaily();
  if(tab==='annual')return viewAnnual();
  if(tab.startsWith('c:')){const c=S.data.customers.find(x=>x.id===tab.slice(2));if(c)return viewCustomer(c);}
  tab='summary';return viewSummary();
}
async function addCustomer(){
  const name=prompt('اسم العميل الجديد؟');if(!name||!name.trim())return;
  const id='c'+Date.now().toString(36);
  S.data.customers.push({id,name:name.trim(),in_summary:true,rows:[]});
  tab='c:'+id;await structural();
}

/* ── الملخص ── */
function viewSummary(){
  const d=S.data,root=h('div',{class:'grid'});

  // المستحقات
  const tb=h('tbody');
  d.customers.filter(c=>c.in_summary).forEach(c=>tb.append(h('tr',{},
    h('td',{},h('a',{href:'#',onclick:e=>{e.preventDefault();tab='c:'+c.id;render();}},c.name)),
    h('td',{class:'n'},C(`customers.${c.id}.balance`,true)),
    h('td',{class:'n'},C(`customers.${c.id}.paid`)))));
  d.extras.forEach((x,i)=>tb.append(h('tr',{},
    h('td',{},txt(x,'name')),h('td',{},num(x,'amount')),
    h('td',{class:'n'},xbtn(async()=>{d.extras.splice(i,1);await structural();})))));
  root.append(h('div',{class:'card'},
    h('h2',{},'إجمالي المستحقات'),
    h('table',{},h('thead',{},h('tr',{},h('th',{},'البيان'),h('th',{class:'n'},'المديونية'),h('th',{class:'n'},'إجمالي مدفوع'))),
      tb,
      h('tfoot',{},h('tr',{},h('td',{},'اجمالي'),h('td',{class:'n'},C('summary.dues',true)),h('td',{class:'n'},C('summary.paid_total'))))),
    h('button',{class:'add',onclick:async()=>{d.extras.push({name:'بند جديد',amount:0});await structural();}},'＋ إضافة بند'),
    h('p',{class:'note'},'الرصيد = المدفوع − الإجمالي لكل عميل. البنود الإضافية بتدخل في إجمالي المستحقات.')));

  // رصيد الحيوانات
  const row=(label,fn,bold)=>h('tr',{},h('td',{},bold?h('b',{},label):label),TYPES.map(t=>h('td',{class:'n'},fn(t))));
  root.append(h('div',{class:'card'},
    h('h2',{},'رصيد الحيوانات'),
    h('table',{},h('thead',{},h('tr',{},h('th',{},''),TYPES.map(t=>h('th',{class:'n'},TL[t])))),
      h('tbody',{},
        row('الرصيد الافتتاحي',t=>num(d.opening,t)),
        row('＋ مستلم من العملاء',t=>C(`summary.received.${t}`)),
        row('− الذبح السنوي (المرحّل)',t=>C(`summary.annual_totals.${t}`)),
        row('− ذبح الشهر الحالي',t=>C(`summary.daily_totals.${t}`)),
        row('ذبح اليوم (داخل ذبح الشهر الحالي)',t=>C(`summary.today_totals.${t}`))),
      h('tfoot',{},row('الرصيد الحالي',t=>C(`summary.stock.${t}`,true),true)))));

  // المطابقة
  const bt=h('tbody');
  d.banks.forEach((b,i)=>bt.append(h('tr',{},h('td',{},txt(b,'name')),h('td',{},num(b,'amount')),
    h('td',{class:'n'},xbtn(async()=>{d.banks.splice(i,1);await structural();})))));
  const kv=(label,cell,bold)=>h('tr',{},h('td',{},bold?h('b',{},label):label),h('td',{class:'n'},cell),h('td',{}));
  root.append(h('div',{class:'card'},
    h('h2',{},'المطابقة'),
    h('table',{},h('thead',{},h('tr',{},h('th',{},'البنك الفعلي (تفصيل)'),h('th',{class:'n'},'المبلغ'),h('th',{}))),bt),
    h('button',{class:'add',onclick:async()=>{d.banks.push({name:'بنك جديد',amount:0});await structural();}},'＋ إضافة بنك'),
    h('table',{style:'margin-top:12px'},h('tbody',{},
      kv('البنك الفعلي',C('summary.bank_total')),
      kv('النقدية في اليد',num(d,'cash_in_hand')),
      kv('المستحقات',C('summary.dues',true)),
      kv('الإجمالي',C('summary.recon_total'),true),
      kv('بنك البرنامج',num(d,'program_bank')),
      kv('نقدية البرنامج',num(d,'program_cash')),
      kv('إجمالي البرنامج',C('summary.program_total'),true),
      kv('الصافي (لازم = 0)',h('span',{},C('summary.net',true),' ',h('span',{id:'netMsg'})),true)))));
  setTimeout(paintAll,0);
  return root;
}

/* ── أدوات الشهور والتواريخ ── */
const MONTHS_AR=['يناير','فبراير','مارس','أبريل','مايو','يونيو','يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر'];
const curMonth=()=>todayISO().slice(0,7);
const monthLabel=k=>MONTHS_AR[+k.slice(5,7)-1]+' '+k.slice(0,4);
const monthStart=k=>k+'-01';
const monthEnd=k=>k+'-'+String(new Date(Date.UTC(+k.slice(0,4),+k.slice(5,7),0)).getUTCDate()).padStart(2,'0');
const shiftMonth=(k,n)=>new Date(Date.UTC(+k.slice(0,4),+k.slice(5,7)-1+n,1)).toISOString().slice(0,7);
const rowTot=r=>r.total_override!=null?+r.total_override:(['qty','cows','goats','sheep'].reduce((s,k)=>s+(+r[k]||0),0))*(+r.price||0);
const r4=x=>Math.round(x*1e4)/1e4;
const ro=(v,type)=>h('input',{type:type||'text',class:'num',value:v??'',disabled:true});
const cmpIdx=(rows)=>(a,b)=>{const x=rows[a].date||'',y=rows[b].date||'';return x<y?-1:x>y?1:a-b;};

function monthPicker(cur,hint,onpick){
  const ys=hint.map(k=>+k.slice(0,4)).concat([+cur.slice(0,4),+curMonth().slice(0,4)]);
  const y0=Math.min(...ys)-1,y1=Math.max(...ys)+1;
  const ms=h('select',{class:'sel',title:'الشهر'}),yr=h('select',{class:'sel',title:'السنة'});
  MONTHS_AR.forEach((n,i)=>{const o=h('option',{value:i+1},n);if(i+1===+cur.slice(5,7))o.selected=true;ms.append(o);});
  for(let y=y0;y<=y1;y++){const o=h('option',{value:y},y);if(y===+cur.slice(0,4))o.selected=true;yr.append(o);}
  const go=()=>onpick(yr.value+'-'+String(ms.value).padStart(2,'0'));
  ms.addEventListener('change',go);yr.addEventListener('change',go);
  return h('span',{class:'mp'},
    h('button',{title:'الشهر السابق',onclick:()=>onpick(shiftMonth(cur,-1))},'›'),ms,yr,
    h('button',{title:'الشهر التالي',onclick:()=>onpick(shiftMonth(cur,1))},'‹'));
}
/* حقل تاريخ بصيغة يوم/شهر/سنة (اليوم يسار - الشهر وسط - السنة يمين) + زر تقويم */
function dateInput(value,onpick,opt){
  opt=opt||{};
  const t=h('input',{type:'text',class:'dt-t',dir:'ltr',inputmode:'numeric',placeholder:'dd/mm/yyyy',value:fmtD(value)});
  const p=h('input',{type:'date',class:'dt-p',tabindex:'-1','aria-hidden':'true',value:value||'',min:opt.min,max:opt.max});
  const accept=iso=>{
    if(!iso){t.value=fmtD(value);return;}
    if(opt.limit&&iso>opt.limit){t.value=fmtD(value);setStatus('⚠ التاريخ مينفعش يكون بعد النهارده ('+fmtD(opt.limit)+')',true);return;}
    onpick(iso);
  };
  t.addEventListener('change',()=>accept(parseD(t.value)));
  p.addEventListener('change',()=>{if(p.value)accept(p.value);});
  const b=h('button',{type:'button',class:'dt-b',title:'تقويم',onclick:()=>{try{p.showPicker();}catch(e){p.focus();p.click();}}},'📅');
  return h('span',{class:'dt'},t,b,p);
}
function dayPicker(onpick){
  return h('span',{class:'pk'},'📆 اذهب ليوم ',dateInput('',onpick));
}
function dateCell(r,mk,setMonth,limit){
  const mx=limit&&limit<monthEnd(mk)?limit:monthEnd(mk);
  return dateInput(r.date??'',async iso=>{r.date=iso;setMonth(r.date.slice(0,7));await structural();},
    {min:monthStart(mk),max:mx,limit});
}
/* تاريخ السطر الجديد = اليوم اللي بعد آخر سطر، ولحد آخر يوم في الشهر بس */
function nextRowDate(mk,dates,cap){
  const nx=dates.length?nextDate(dates.reduce((a,b)=>a>b?a:b)):(mk===curMonth()?todayISO():monthStart(mk));
  const lim=(cap&&cap<monthEnd(mk))?cap:monthEnd(mk);     // cap = اليوم: مينفعش يسبق التاريخ
  return nx<=lim?nx:null;
}
const roDate=iso=>h('input',{type:'text',class:'num rod',value:fmtD(iso),disabled:true});

/* ── دفتر العميل (كل شهر في صفحة) ── */
const cmonth={};
function viewCustomer(c){
  const id=c.id,mk=cmonth[id]||(cmonth[id]=curMonth());
  const known=c.rows.filter(r=>r.date).map(r=>r.date.slice(0,7)).sort();
  const fb=known.length?known[0]:curMonth();            // الأسطر اللي من غير تاريخ بتتحسب في أول شهر
  const mOf=r=>r.date?r.date.slice(0,7):fb;
  const prev={qty:0,cows:0,goats:0,sheep:0,total:0,paid:0},idx=[];
  c.rows.forEach((r,i)=>{
    const k=mOf(r);
    if(k===mk)idx.push(i);
    else if(k<mk){['qty','cows','goats','sheep'].forEach(q=>prev[q]+=+r[q]||0);prev.total+=rowTot(r);prev.paid+=+r.paid||0;}
  });
  idx.sort(cmpIdx(c.rows));

  const del=h('button',{class:'danger',hidden:true,title:'متاح بس لو الحساب 0 ومفيش ماشية مستلمة',onclick:async()=>{
    if(!confirm(`حذف العميل "${c.name}" وكل بياناته؟ (ممكن التراجع بزر ↶)`))return;
    S.data.customers=S.data.customers.filter(x=>x!==c);tab='summary';await structural();}},'🗑 حذف العميل');

  const head=h('div',{class:'card head'},
    h('h2',{class:'print-only',style:'width:100%;margin:0'},'دفتر العميل — '+monthLabel(mk)),
    h('label',{},'اسم العميل ',txt(c,'name',renderTabs)),
    dayPicker(iso=>{
      cmonth[id]=iso.slice(0,7);
      const i=c.rows.findIndex(r=>r.date===iso);
      pendingGlow=i<0?null:i;if(i<0)pendingMsg='مفيش سطر بتاريخ '+fmtD(iso);
      render();}),
    monthPicker(mk,c.rows.filter(r=>r.date).map(r=>r.date),k=>{cmonth[id]=k;render();}),
    h('span',{class:'note',id:'jmsg'}),
    h('label',{},chk(c,'in_summary'),'يدخل في الملخص العام'),
    h('div',{class:'big'},'الرصيد (مدفوع − إجمالي): ',C(`customers.${id}.balance`,true)),
    del);

  const heads=['تاريخ','ملاحظات','كمية','أبقار','ماعز','خراف','سعر','إجمالي','مدفوع',''];
  const cg=h('colgroup',{},h('col',{class:'c-date'}),h('col',{class:'c-note'}),
    [0,1,2,3].map(()=>h('col',{class:'c-q'})),h('col',{class:'c-pr'}),h('col',{class:'c-tot'}),h('col',{class:'c-paid'}),h('col',{class:'c-act'}));
  const tb=h('tbody');
  // أول سطر = ترحيل (تلقائي ومقفول)
  tb.append(h('tr',{class:'carry'},
    h('td',{class:'cd'},roDate(monthEnd(shiftMonth(mk,-1)))),h('td',{class:'cn'},ro('ترحيل')),
    ['qty','cows','goats','sheep'].map(k=>h('td',{},ro(fmt(r4(prev[k]))))),
    h('td',{},ro('')),
    h('td',{},ro(fmt(r4(prev.total)))),h('td',{},ro(fmt(r4(prev.paid)))),h('td',{class:'act'})));
  idx.forEach(i=>{
    const r=c.rows[i];
    tb.append(h('tr',{'data-ri':i},
      h('td',{class:'cd'},dateCell(r,mk,k=>{cmonth[id]=k;})),
      h('td',{class:'cn'},traderNote(r)),
      ['qty','cows','goats','sheep','price'].map(k=>h('td',{},num(r,k))),
      h('td',{class:'n'},C(`customers.${id}.rows.${i}`)),
      h('td',{},num(r,'paid')),
      h('td',{class:'act'},xbtn(async()=>{c.rows.splice(i,1);await structural();},'حذف السطر'))));
  });
  const F={};['qty','cows','goats','sheep','total','paid'].forEach(k=>F[k]=h('td',{class:'n'}));
  const tf=h('tfoot',{},h('tr',{},h('td',{colspan:2},'اجمالي (شامل الترحيل)'),F.qty,F.cows,F.goats,F.sheep,h('td',{}),F.total,F.paid,h('td',{})));
  hooks.push(()=>{
    const s={...prev};
    idx.forEach(i=>{const r=c.rows[i];['qty','cows','goats','sheep'].forEach(q=>s[q]+=+r[q]||0);s.total+=rowTot(r);s.paid+=+r.paid||0;});
    Object.keys(F).forEach(k=>F[k].textContent=fmt(r4(s[k])));
    // زر الحذف: الحساب 0 ومفيش ولا خروف/ماعز/بقرة اتستلموا
    let T=0,P=0;const cn={cows:0,goats:0,sheep:0};
    c.rows.forEach(r=>{T+=rowTot(r);P+=+r.paid||0;for(const k in cn)cn[k]+=+r[k]||0;});
    del.hidden=!(r4(P-T)===0&&r4(cn.cows)===0&&r4(cn.goats)===0&&r4(cn.sheep)===0);
  });

  return h('div',{},head,
    h('div',{class:'scroll'},h('table',{class:'ledger cust'},cg,h('thead',{},h('tr',{},heads.map(t=>h('th',{class:'n'},t)))),tb,tf)),
    h('button',{class:'add',onclick:async()=>{
      const date=todayISO();
      c.rows.push({date,note:'',qty:0,cows:0,goats:0,sheep:0,price:0,total_override:null,paid:0});
      cmonth[id]=date.slice(0,7);pendingGlow=c.rows.length-1;await structural();}},'＋ سطر جديد'),
    h('p',{class:'note'},`صفحة ${monthLabel(mk)}: السطر الجديد بياخد تاريخ النهارده، ولو فاتح شهر قديم هينقلك للشهر الحالي. `
      +'سطر "ترحيل" تاريخه آخر يوم في الشهر اللي قبله، وبيتحسب تلقائي من الشهور اللي قبله ومينفعش يتعدل. إجمالي السطر = (كمية + أبقار + ماعز + خراف) × السعر. المدفوع ممكن يكون بالسالب.'));
}

/* ── الذبح اليومي (صفحة لكل شهر) ── */
let dmonth=null;
function viewDaily(){
  const d=S.data,mk=dmonth||(dmonth=curMonth());
  const idx=[];
  d.daily.forEach((r,i)=>{if((r.date?r.date.slice(0,7):curMonth())===mk)idx.push(i);});
  idx.sort(cmpIdx(d.daily));
  const tb=h('tbody');
  idx.forEach(i=>{
    const r=d.daily[i];
    tb.append(h('tr',{'data-ri':i},
      h('td',{class:'cd'},dateCell(r,mk,k=>{dmonth=k;},todayISO())),
      TYPES.map(t=>h('td',{},num(r,t))),
      h('td',{class:'act'},xbtn(async()=>{d.daily.splice(i,1);await structural();}))));
  });
  if(!idx.length){
    const imp=d.annual.some(r=>r.year&&String(r.year)+'-'+String(r.month).padStart(2,'0')===mk);
    tb.append(h('tr',{},h('td',{class:'note',colspan:String(TYPES.length+2)},
      imp?'الشهر ده مسجّل في «الذبح السنوي» من استيراد Excel ومفيش له تفاصيل يومية. أي أيام تتضاف هنا هتتجمّع فوق الرقم المستورد.'
         :'مفيش سطور في الشهر ده.')));
  }
  const ft=TYPES.map(()=>h('td',{class:'n'}));
  const tf=h('tfoot',{},
    h('tr',{},h('td',{},'إجمالي الشهر'),ft,h('td',{})),
    h('tr',{},h('td',{},'المتبقي'),TYPES.map(t=>h('td',{class:'n'},C(`summary.stock.${t}`))),h('td',{})));
  hooks.push(()=>TYPES.forEach((t,j)=>{ft[j].textContent=fmt(r4(idx.reduce((s,i)=>s+(+d.daily[i][t]||0),0)));}));
  const nd=nextRowDate(mk,idx.map(i=>d.daily[i].date).filter(Boolean),todayISO());
  return h('div',{},h('div',{class:'card'},h('h2',{},'الذبح اليومي — '+monthLabel(mk)),
    h('div',{class:'head'},
      dayPicker(iso=>{
        dmonth=iso.slice(0,7);
        const i=d.daily.findIndex(r=>r.date===iso);
        pendingGlow=i<0?null:i;if(i<0)pendingMsg='مفيش سطر بتاريخ '+fmtD(iso);
        render();}),
      monthPicker(mk,d.daily.filter(r=>r.date).map(r=>r.date),k=>{dmonth=k;render();}),
      h('span',{class:'note',id:'jmsg'})),
    h('div',{class:'scroll'},h('table',{class:'ledger dly'},
      h('colgroup',{},h('col',{class:'c-date'}),TYPES.map(()=>h('col',{class:'c-ty'})),h('col',{class:'c-act'})),
      h('thead',{},h('tr',{},h('th',{},'التاريخ'),TYPES.map(t=>h('th',{class:'n'},TL[t])),h('th',{}))),tb,tf)),
    h('button',{class:'add',disabled:nd?null:true,title:nd?'':(mk>=curMonth()?'وصلت لتاريخ النهارده':'وصلت لآخر يوم في الشهر'),onclick:async()=>{
      d.daily.push({date:nd,sheep:0,goats:0,cows:0});pendingGlow=d.daily.length-1;await structural();}},'＋ يوم جديد'),
    h('p',{class:'note'},'آخر سطر مينفعش يسبق تاريخ النهارده. الصفحة بتضم شهر واحد. بعد ما الشهر يخلص أرقامه بتترحّل تلقائي لـ "الذبح السنوي" (للقراءة فقط هناك)، ولو عدّلت يوم هنا في شهر قديم الرقم السنوي بيتحدّث لوحده.')));
}

/* ── الذبح السنوي (تلقائي — للقراءة فقط) ── */
const ALL_YEARS='all';
const yearOf=r=>r.year?String(r.year):(typeof r.month==='string'?r.month.slice(0,4):'');
function annualYears(){
  const ys=new Set([curMonth().slice(0,4)]);
  (S.computed.summary.annual_auto||[]).forEach(a=>ys.add(String(a.month).slice(0,4)));
  (S.data.annual||[]).forEach(r=>{if(r.year)ys.add(String(r.year));});
  return [...ys].sort().reverse();
}
/* فتح شهر معيّن في «الذبح اليومي» من تبويب «الذبح السنوي» - عرض بس، مش بيضيف ولا بيغيّر أي سطر */
async function openMonth(mk){
  await flush();
  tab='daily';dmonth=mk;pendingGlow=null;pendingMsg=null;
  render();
}
const mlink=(label,mk)=>h('a',{class:'mlink',href:'#',title:'افتح «الذبح اليومي» على '+monthLabel(mk),onclick:e=>{e.preventDefault();openMonth(mk);}},label);
function viewAnnual(){
  const d=S.data,auto=S.computed.summary.annual_auto||[],years=annualYears(),curY=curMonth().slice(0,4);
  if(ayear!==ALL_YEARS&&years.indexOf(ayear)<0)ayear=years.indexOf(curY)>=0?curY:years[0];
  const all=ayear===ALL_YEARS,showCur=all||ayear===curY,keep=r=>all||yearOf(r)===ayear;
  const tb=h('tbody'),sum={};
  TYPES.forEach(t=>sum[t]=0);
  const put=(label,r,mk)=>{TYPES.forEach(t=>sum[t]+=(+r[t]||0));tb.append(h('tr',{class:'carry'},h('td',{},mk?mlink(label,mk):ro(label)),TYPES.map(t=>h('td',{},ro(fmt(r[t]))))));};
  const mkOf=r=>r.year?String(r.year)+'-'+String(r.month).padStart(2,'0'):null;   // من غير سنة مفيش وجهة
  const items=[];
  d.annual.slice().sort((a,b)=>((a.year||0)-(b.year||0))||(a.month-b.month)).filter(keep)
    .forEach(r=>items.push({m:r.month,label:'شهر '+r.month+(r.year?' — '+r.year:'')+' (مسجّل سابقًا)',r,mk:mkOf(r)}));
  auto.filter(keep).forEach(a=>items.push({m:+String(a.month).slice(5,7),label:monthLabel(a.month),r:a,mk:a.month}));
  if(!all)items.sort((x,y)=>x.m-y.m);          // في سنة واحدة: الشهور بترتيبها، والمستورد قبل المرحّل في نفس الشهر
  items.forEach(it=>put(it.label,it.r,it.mk));
  // سطر الشهر الحالي (من الذبح اليومي - بيتحدّث لوحده) - بيظهر في سنة الشهر الحالي بس
  const curIn={},curTd=TYPES.map(t=>{const i=ro('');curIn[t]=i;return h('td',{},i);});
  if(showCur)tb.append(h('tr',{class:'carry'},h('td',{},mlink(monthLabel(curMonth())+' (الشهر الحالي)',curMonth())),curTd));
  if(!tb.children.length)tb.append(h('tr',{},h('td',{class:'note',colspan:'4'},'مفيش بيانات للسنة دي')));
  const tot=TYPES.map(()=>h('td',{class:'n'}));
  const tf=h('tfoot',{},h('tr',{},h('td',{},all?'الإجمالي (كل السنوات)':'إجمالي '+ayear),tot));
  hooks.push(()=>TYPES.forEach((t,j)=>{
    const cv=showCur?(getC(`summary.daily_totals.${t}`)||0):0;
    if(showCur)curIn[t].value=fmt(cv);
    tot[j].textContent=fmt(r4(sum[t]+cv));
  }));
  const sel=h('select',{class:'sel',title:'السنة'},h('option',{value:ALL_YEARS},'كل السنوات'));
  years.forEach(y=>sel.append(h('option',{value:y},y)));
  sel.value=ayear;
  sel.addEventListener('change',()=>{ayear=sel.value;render();});
  const step=n=>{
    const i=ayear===ALL_YEARS?0:years.indexOf(ayear)+n;
    ayear=years[Math.min(Math.max(i,0),years.length-1)];render();
  };
  const yrs=h('span',{class:'mp yrs'},
    h('button',{title:'السنة السابقة',onclick:()=>step(1)},'›'),sel,
    h('button',{title:'السنة التالية',onclick:()=>step(-1)},'‹'));
  const noYear=d.annual.filter(r=>!r.year),fixYear=all?curY:ayear;
  const card=h('div',{class:'card'},
    h('h2',{},'إجمالي الذبح على مدار العام',yrs),
    h('table',{},h('thead',{},h('tr',{},h('th',{},'الشهر'),TYPES.map(t=>h('th',{class:'n'},TL[t])))),tb,tf),
    h('p',{class:'note'},'الأرقام هنا بتترحّل تلقائي من "الذبح اليومي" بعد نهاية كل شهر، ومش بتتعدل من هنا. آخر سطر هو الشهر الحالي (لسه شغال) وداخل في الإجمالي. ',
      h('span',{class:'noprint'},'دوس على اسم أي شهر عشان تفتحه في «الذبح اليومي» بنفس الشهر والسنة وتعدّله من هناك.')));
  if(noYear.length)card.append(
    h('p',{class:'note'},'فيه '+noYear.length+' صفوف قديمة محفوظة من غير سنة، ظاهرة في «كل السنوات» بس.'),
    h('button',{class:'add',onclick:async()=>{
      if(!confirm('هيتم تثبيت سنة '+fixYear+' على '+noYear.length+' صفوف قديمة من غير سنة. الأرقام مش هتتغير، وممكن ترجع بزر التراجع. متأكد؟'))return;
      noYear.forEach(r=>{r.year=+fixYear;});
      await structural('✔ اتثبتت سنة '+fixYear,'هيرجّع '+noYear.length+' صف ذبح سنوي من غير سنة (يلغي تثبيت '+fixYear+')');
    }},'ثبّتها سنة '+fixYear));
  return card;
}

/* ── أزرار الأعلى ── */
function download(blob,name){
  const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;
  document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),1500);
}
$('#exp').onclick=async()=>{try{await doSave();const r=await api('/api/export');download(await r.blob(),'hesabat.xlsx');}catch(e){alert('تعذّر التصدير: '+e.message);}};
$('#bak').onclick=async()=>{try{const j=await api('/api/backup');download(new Blob([JSON.stringify(j,null,1)],{type:'application/json'}),'hesabat_backup_'+todayISO()+'.json');}catch(e){alert(e.message);}};
$('#imp').onchange=async e=>{
  const f=e.target.files[0];e.target.value='';if(!f)return;
  if(!confirm('الاستيراد هيستبدل كل البيانات الحالية بمحتوى ملف Excel (وبيتعمل نسخة من الحالية الأول). متأكد؟'))return;
  try{replaceAll(await api('/api/import',{method:'POST',body:await f.arrayBuffer(),headers:{'Content-Type':'application/octet-stream'}}),'هيرجّع البيانات اللي قبل استيراد Excel');setStatus('✔ تم الاستيراد');}
  catch(err){alert('تعذّر الاستيراد: '+err.message);}
};
$('#rest').onchange=async e=>{
  const f=e.target.files[0];e.target.value='';if(!f)return;
  if(!confirm('الاسترجاع هيستبدل كل البيانات الحالية. متأكد؟'))return;
  try{replaceAll(await api('/api/restore',{method:'POST',body:await f.text()}),'هيرجّع البيانات اللي قبل استرجاع النسخة');setStatus('✔ تم الاسترجاع');}
  catch(err){alert('تعذّر الاسترجاع: '+err.message);}
};

/* الطباعة: نبدّل كل حقل بنص عادي قبل الطباعة ونرجّعه بعدها */
function prePrint(){
  postPrint();
  document.querySelectorAll('#body input').forEach(i=>{
    if(i.type==='checkbox'||i.classList.contains('dt-p'))return;
    let v=i.value;if(i.type==='number'){if(v===''&&i.dataset.editingZero)v='0';if(v!=='')v=fmt(v);}
    const s=h('span',{class:'pv'+(i.classList.contains('num')?' n':'')},v);
    i.after(s);
  });
}
function postPrint(){document.querySelectorAll('.pv').forEach(x=>x.remove());}
window.addEventListener('beforeprint',prePrint);
window.addEventListener('afterprint',postPrint);

$('#undo').onclick=undo;
document.addEventListener('keydown',e=>{
  if((e.ctrlKey||e.metaKey)&&!e.shiftKey&&e.code==='KeyZ'){
    const a=document.activeElement;
    if(a&&['INPUT','TEXTAREA','SELECT'].includes(a.tagName))return;   // داخل الحقل Ctrl+Z العادي يشتغل
    e.preventDefault();undo();
  }
});
/* عجلة الماوس متغيّرش قيمة حقل الرقم */
document.addEventListener('wheel',()=>{const a=document.activeElement;if(a&&a.type==='number')a.blur();},{passive:true});

(async()=>{try{S=await api('/api/state');const added=ensureToday();lastSnap=JSON.stringify(S.data);if(added)await doSave();render();setStatus('جاهز');}catch(e){setStatus('⚠ '+e.message,true);}})();
}
})();
</script>
</body>
</html>
"""

if __name__ == "__main__":
    main()

