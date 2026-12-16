import base64
import hashlib
import hmac
import io
import json
import math
import os
import re
from urllib.parse import quote
from datetime import date, datetime, time, timedelta
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="BSU Production Tracker", page_icon="🏭", layout="wide")

# রিপোজিটরিতে এই ফোল্ডারে বা data.xlsx নামে ফাইল রাখলে সাইট নিজে থেকেই পড়ে নেবে।
DATA_DIR = Path("data")
DEFAULT_FILE = Path("data.xlsx")

PROD_COLS = ["Stage", "Date", "Day", "Shift", "Shift Owner", "Line", "Code", "Batch No",
             "Product Name", "Batch Size", "Pack Size", "Run Start", "Run End", "Manpower",
             "Output", "Hours", "Std Capacity", "Actual Capacity", "Down Time", "Remarks"]
TARGET_COLS = ["Date", "Daily Target", "Daily Output"]
BATCH_COLS = ["Date", "Product Name", "Batch No", "Type"]

# মাসিক Target (মাস → সংখ্যা)। এখানে দেওয়া মান ডিফল্ট; সাইট থেকে বদলালে data/monthly_targets.json-এ সেভ হয়।
DEFAULT_MONTHLY_TARGETS = {"2026-11": 178300000}  # নভেম্বর'26 = 17,83,00,000 (সতেরো কোটি তিরাশি লাখ)
MT_FILE = DATA_DIR / "monthly_targets.json"

# লগবুক ফাইলের কলামের অবস্থান (০ থেকে গোনা)। নতুন কলাম লাগলে এখানে যোগ করুন।
SECONDARY_MAP = {0: "Date", 1: "Day", 2: "Shift", 3: "Shift Owner", 4: "Line", 5: "Code",
                 6: "Batch No", 7: "Product Name", 8: "Batch Size", 9: "Pack Size",
                 13: "Run Start", 14: "Run End", 17: "Manpower", 18: "Output", 25: "Hours",
                 27: "Std Capacity", 28: "Actual Capacity", 30: "Down Time", 31: "Remarks"}
PRIMARY_MAP = {0: "Date", 1: "Day", 2: "Shift", 3: "Shift Owner", 4: "Line", 5: "Code",
               6: "Batch No", 7: "Product Name", 8: "Batch Size", 9: "Pack Size",
               13: "Run Start", 14: "Run End", 17: "Output", 24: "Hours",
               26: "Std Capacity", 27: "Actual Capacity", 29: "Down Time", 30: "Remarks"}


# ---------- ছোট সহায়ক ফাংশন ----------
def to_date(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 40000 < v < 60000:
        return datetime(1899, 12, 30) + timedelta(days=float(v))
    return None


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def txt(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = re.sub(r"\s+", " ", str(v)).strip()
    return s or None


def hhmm(v):
    if hasattr(v, "strftime"):
        return v.strftime("%H:%M")
    return txt(v)


def scan_rows(ws, is_data, max_blank=150):
    """ডেটার সারিগুলো বের করে। ডেটা শেষ হয়ে অনেক ফাঁকা সারি এলে থেমে যায় (বড় ফাঁকা শিটে দ্রুত চলে)।"""
    rows, blank = [], 0
    for r in ws.iter_rows(values_only=True):
        if is_data(r):
            rows.append(r)
            blank = 0
        elif rows:
            blank += 1
            if blank > max_blank:
                break
    return rows


# ---------- ফাইল পড়া ----------
def parse_production(wb):
    ws = wb.worksheets[0]
    head = list(ws.iter_rows(min_row=1, max_row=6, values_only=True))
    flat = " ".join(str(c) for row in head for c in row if c is not None)
    stage = "Secondary" if "Manpower" in flat else "Primary"
    mp = SECONDARY_MAP if stage == "Secondary" else PRIMARY_MAP
    recs = []
    for r in scan_rows(ws, lambda r: len(r) > 0 and to_date(r[0]) is not None):
        r = tuple(r) + (None,) * (32 - len(r))
        rec = {name: r[i] for i, name in mp.items()}
        prod = txt(rec["Product Name"])
        code = txt(rec["Code"])
        if prod is None or prod.startswith("#"):
            # Excel-এর নামের lookup ব্যর্থ (#N/A) হলেও Code/Output থাকলে সারিটা রাখা হয়; একদম ফাঁকা সারি বাদ
            if code is None and not num(rec.get("Output")):
                continue
            prod = f"(নাম নেই) {code}" if code else "(নাম নেই)"
        rec["Stage"] = stage
        rec["Date"] = to_date(rec["Date"])
        rec["Product Name"] = prod
        line = txt(rec["Line"])
        rec["Line"] = re.sub(r"\s*-\s*", "-", line) if line else line
        for c in ("Shift", "Shift Owner", "Code", "Batch No", "Day", "Pack Size", "Remarks"):
            rec[c] = txt(rec[c])
        for c in ("Run Start", "Run End", "Down Time"):
            rec[c] = hhmm(rec[c])
        for c in ("Batch Size", "Manpower", "Output", "Hours", "Std Capacity", "Actual Capacity"):
            rec[c] = num(rec.get(c))
        recs.append(rec)
    return recs


def parse_targets(wb):
    recs = []
    for ws in wb.worksheets:
        first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), (None,))[0]
        if not (isinstance(first, str) and first.strip().lower().startswith("daily target")):
            continue
        for r in ws.iter_rows(values_only=True):
            r = tuple(r) + (None,) * 5
            d = to_date(r[0])
            if d is None:
                continue
            tgt = num(r[2])
            recs.append({"Date": d, "Daily Target": tgt if tgt else None, "Daily Output": num(r[3])})
    return recs


def clean_type(v):
    t = re.sub(r"\s+", "", str(v)).upper() if v is not None else ""
    if not t:
        return "OTHER"
    if "EXP" in t:
        return "EXPORT"
    if "PHY" in t:
        return "PHY"
    if t in ("COM+GS", "COM+G/S"):
        return "COM+G/S"
    if t in ("COM", "G/S", "P/S", "REPACK"):
        return t
    return "OTHER"


def find_batch_header(ws):
    for i, r in enumerate(ws.iter_rows(min_row=1, max_row=8, values_only=True)):
        names = [str(c).strip().upper() if c is not None else "" for c in r]
        if "PRODUCT NAME" in names and "BATCH NO" in names:
            return i, names
    return None, None


def parse_batches(wb, hdr, names):
    ws = wb.worksheets[0]
    i_date = names.index("DATE") if "DATE" in names else 0
    i_prod, i_batch = names.index("PRODUCT NAME"), names.index("BATCH NO")
    i_type = names.index("TYPE") if "TYPE" in names else None
    recs, cur = [], None
    for k, r in enumerate(ws.iter_rows(values_only=True)):
        if k <= hdr:
            continue
        r = tuple(r) + (None,) * 12
        d = to_date(r[i_date])
        if d:
            cur = d  # তারিখ শুধু দিনের প্রথম সারিতে থাকে
        prod, batch = txt(r[i_prod]), txt(r[i_batch])
        if cur is None or prod is None or batch is None:
            continue
        recs.append({"Date": cur, "Product Name": prod, "Batch No": batch,
                     "Type": clean_type(r[i_type]) if i_type is not None else "OTHER"})
    return recs


EXPORT_COLS = ["Source", "Sheet", "Country", "SAP Code", "Order No", "Machine", "Product Name", "Pack Size",
               "Pcs per Box", "Required Box", "Required Pcs", "Batch Size", "Batches Req", "Batch Number",
               "Status", "Order Date", "Completed Date", "Delivery Date", "PLSD", "RM Available",
               "PM Available", "Remarks", "SO Aging"]

COUNTRY_FIX = {"keneya": "Kenya", "sri-lanka": "Sri Lanka", "sri lanka": "Sri Lanka", "srilanka": "Sri Lanka"}


def clean_country(v):
    s = txt(v)
    return COUNTRY_FIX.get(s.lower(), s) if s else s


def to_ddmmyy(v):
    """'25.03.26' বা আসল তারিখ → datetime (না পারলে None)।"""
    d = to_date(v)
    if d:
        return d
    s = txt(v)
    if s:
        m = re.match(r"^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})$", s)
        if m:
            dd, mm, yy = int(m[1]), int(m[2]), int(m[3])
            yy += 2000 if yy < 100 else 0
            try:
                return datetime(yy, mm, dd)
            except ValueError:
                return None
    return None


def _dt(v):
    d = to_ddmmyy(v)
    return d if d and d.year >= 2000 else None


def _note(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%d.%m.%y")
    return txt(v)


def _rec(source, sheet, country, **kw):
    r = dict.fromkeys(EXPORT_COLS)
    r.update(Source=source, Sheet=sheet, Country=country)
    r.update(kw)
    return r


def _country(r):
    """দেশের নামের সারি কিনা (শুধু নাম আছে, অর্ডার নম্বর নেই)।"""
    return (len(r) > 2 and r[0] is None and isinstance(r[1], str) and r[1].strip()
            and r[2] is None and not r[1].strip().lower().startswith("total"))


def _demand_cols(hdr):
    m = {}
    for i, h in enumerate(hdr):
        if not h:
            continue
        if h.startswith("country"):
            m.setdefault("country", i)
        elif "sales document" in h or h.startswith("order no"):
            m.setdefault("so", i)
        elif "name of product" in h or "product name" in h:
            m.setdefault("prod", i)
        elif "product code" in h:
            m.setdefault("code", i)
        elif "qty" in h:
            m.setdefault("qty", i)
            m["unit"] = "Box" if "box" in h else "Pcs"
        elif "document date" in h or "receiving date" in h:
            m.setdefault("odate", i)
        elif "delivery date" in h:
            m.setdefault("ddate", i)
        elif "aging" in h:
            m.setdefault("aging", i)
        elif "pkg status" in h:
            m.setdefault("pkg", i)
        elif "mfg status" in h or h == "status":
            m.setdefault("status", i)
        elif "remark" in h:
            m.setdefault("rem", i)
    return m


def parse_export(wb):
    """Export Order Status ফাইল: Open order, চলতি মাসের Completed, আর সব মাসের Demand শিট।"""
    recs, done_sheet = [], False
    for ws in wb.worksheets:
        title = (ws.title or "").strip()
        low = title.lower()
        rows = list(ws.iter_rows(min_row=1, max_row=150, max_col=21, values_only=True))
        rows = [tuple(r) + (None,) * (21 - len(r)) for r in rows]
        if low.startswith("current export order"):          # চলমান অর্ডার
            ctry = None
            for r in rows:
                if _country(r):
                    ctry = clean_country(r[1])
                    continue
                if not isinstance(r[2], (int, float)) or txt(r[4]) is None or isinstance(r[4], (int, float)):
                    continue
                recs.append(_rec("Open", title, ctry, **{
                    "SAP Code": txt(r[1]), "Order No": txt(r[2]), "Machine": txt(r[3]),
                    "Product Name": txt(r[4]), "Pack Size": txt(r[5]), "Pcs per Box": num(r[6]),
                    "Required Box": num(r[7]), "Required Pcs": num(r[8]), "Batch Size": num(r[9]),
                    "Batches Req": num(r[10]), "Batch Number": txt(r[11]), "Status": txt(r[12]),
                    "Order Date": _dt(r[13]), "Delivery Date": _dt(r[14]), "PLSD": _note(r[15]),
                    "RM Available": _note(r[16]), "PM Available": _note(r[17]),
                    "Completed Date": _dt(r[18]), "Remarks": _note(r[19])}))
        elif low.startswith("completed (") and not done_sheet:   # শুধু সবচেয়ে নতুন Completed শিট
            done_sheet, ctry = True, None
            for r in rows:
                if _country(r):
                    ctry = clean_country(r[1])
                    continue
                if not isinstance(r[2], (int, float)) or not isinstance(r[3], str):
                    continue
                o = 0 if any(ch.isdigit() for ch in r[3]) else 1   # মেশিনের নাম থাকলে এক কলাম সরে যায়
                notes = " | ".join(n for n in (_note(x) for x in r[15 + o:21]) if n) or None
                recs.append(_rec("Completed", title, ctry, **{
                    "SAP Code": txt(r[1]), "Order No": txt(r[2]), "Machine": txt(r[3]) if o else None,
                    "Product Name": txt(r[3 + o]), "Pack Size": txt(r[4 + o]), "Pcs per Box": num(r[5 + o]),
                    "Required Box": num(r[6 + o]), "Required Pcs": num(r[7 + o]), "Batch Size": num(r[8 + o]),
                    "Batches Req": num(r[9 + o]), "Batch Number": txt(r[10 + o]), "Status": txt(r[11 + o]),
                    "Order Date": _dt(r[12 + o]), "Completed Date": _dt(r[13 + o]),
                    "Delivery Date": _dt(r[14 + o]), "Remarks": notes}))
        elif low.startswith("demand") or low.startswith("export order"):   # Demand শিট (সব মাস)
            hdr_i = next((j for j, r in enumerate(rows[:5])
                          if any(str(c or "").strip().lower().startswith("country") for c in r)), None)
            if hdr_i is None:
                continue
            m = _demand_cols([str(c).strip().lower() if c is not None else "" for c in rows[hdr_i]])
            if not all(k in m for k in ("country", "prod", "qty")):
                continue
            unit, ctry = m.get("unit", "Pcs"), None

            def cell(r, key):
                return r[m[key]] if key in m else None
            for r in rows[hdr_i + 1:]:
                if txt(r[m["country"]]):
                    ctry = clean_country(r[m["country"]])
                q = num(r[m["qty"]])
                if q is None or txt(r[m["prod"]]) is None:
                    continue
                rem = " | ".join(n for n in (("PKG: " + txt(cell(r, "pkg"))) if txt(cell(r, "pkg")) else None,
                                             _note(cell(r, "rem"))) if n) or None
                recs.append(_rec("Demand", title, ctry, **{
                    "SAP Code": _note(cell(r, "code")), "Order No": _note(cell(r, "so")), "Pack Size": unit,
                    "Product Name": txt(r[m["prod"]]),
                    "Required Box": q if unit == "Box" else None, "Required Pcs": q if unit == "Pcs" else None,
                    "Status": _note(cell(r, "status")), "Order Date": _dt(cell(r, "odate")),
                    "Delivery Date": _dt(cell(r, "ddate")), "SO Aging": _note(cell(r, "aging")),
                    "Remarks": rem}))
    return recs


def _cell_txt(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%d.%m.%Y")
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else f"{v:.4g}"
    return re.sub(r"\s+", " ", str(v)).strip()


def parse_export_raw(wb):
    """ফাইলের প্রতিটা শিট যেমন আছে তেমন (সব কলাম, সব সারি) — শুধু দেখার জন্য।"""
    from openpyxl.utils import get_column_letter
    out = {}
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(min_row=1, max_row=250, max_col=26, values_only=True))
        grid = [[_cell_txt(v) for v in r] for r in rows]
        grid = [r for r in grid if any(r)]
        if not grid:
            continue
        width = max(len(r) for r in grid)
        grid = [r + [""] * (width - len(r)) for r in grid]
        keep = [i for i in range(width) if any(r[i] for r in grid)]
        out[(ws.title or "").strip()] = pd.DataFrame([[r[i] for i in keep] for r in grid],
                                                     columns=[get_column_letter(i + 1) for i in keep])
    return out


def status_group(s):
    t = s.lower().strip() if isinstance(s, str) else ""
    for key, name in (("complete", "Completed"), ("hold", "Hold"), ("need to take", "Batch need to take"),
                      ("running", "Packing running"), ("blister", "Ready for Blister"),
                      ("bilister", "Ready for Blister"), ("compress", "Ready for Compression"),
                      ("granul", "Ready for Granulation"), ("coating", "Ready for Coating"),
                      ("packing", "Ready for Packing")):
        if key in t:
            return name
    return "Other" if t else "Unknown"


EXPORT_DONE_COLS = ["Sheet", "Order No", "Complete Date", "Country", "Batch No", "Product Name", "MFG", "EXP",
                    "Qty Pcs", "Remarks", "Date Note"]


DONE_COUNTRY_FIX = {"kenya": "Kenya", "azerbaizan": "Azerbaijan", "hoduras": "Honduras", "hongkong": "Hong Kong",
                    "laopdr": "Lao PDR", "srilanka": "Sri Lanka", "srilankatender": "Sri Lanka (Tender)",
                    "somalia": "Somalia"}


def clean_country_done(v):
    """একই দেশের নানা বানান (Hoduras, HongKong, SOMALIA…) এক নামে আনা।"""
    s = re.sub(r"\s+", " ", txt(v) or "").strip()
    if not s:
        return None
    key = re.sub(r"[\s()\-]", "", s.lower())
    if key in DONE_COUNTRY_FIX:
        return DONE_COUNTRY_FIX[key]
    return s.title() if s.isupper() else s


def _done_cols(hdr):
    """হেডার লেখা দেখে কোন কলামে কী আছে বের করে (শিটভেদে কলামের সংখ্যা আলাদা)।"""
    m = {}
    for i, h in enumerate(hdr):
        if not h:
            continue
        if "export country" in h or h == "country":
            m.setdefault("country", i)
        elif "batch" in h:
            m.setdefault("batch", i)
        elif "product" in h:
            m.setdefault("prod", i)
        elif "order" in h:
            m.setdefault("order", i)
        elif h.startswith("mfg"):
            m.setdefault("mfg", i)
        elif h.startswith("exp"):
            m.setdefault("exp", i)
        elif "quantity" in h or "qty" in h:
            m.setdefault("qty", i)
        elif "date" in h:
            m.setdefault("date", i)
        elif "remark" in h:
            m.setdefault("rem", i)
    return m


def is_export_done_wb(wb):
    """Export Complete Batch ফাইল কিনা: কোনো শিটের হেডারে 'Export Country' আর 'Batch Number' আছে।"""
    for ws in wb.worksheets:
        for r in ws.iter_rows(min_row=1, max_row=6, max_col=14, values_only=True):
            low = [str(c).strip().lower() for c in r if c is not None]
            if any("export country" in c for c in low) and any("batch" in c for c in low):
                return True
    return False


def parse_export_done(wb):
    """Export Complete Batch ফাইলের সব শিট: প্রতি সারি = একটা Complete ব্যাচ (Total সারি বাদ)।"""
    recs = []
    for ws in wb.worksheets:
        title = (ws.title or "").strip()
        rows = list(ws.iter_rows(min_row=1, max_row=1500, max_col=14, values_only=True))
        rows = [tuple(r) + (None,) * (14 - len(r)) for r in rows]
        hi = next((j for j, r in enumerate(rows[:8])
                   if any("export country" in str(c or "").lower() for c in r)
                   and any("batch" in str(c or "").lower() for c in r)), None)
        if hi is None:
            continue
        m = _done_cols([str(c).strip().lower() if c is not None else "" for c in rows[hi]])
        if not all(k in m for k in ("country", "batch", "qty")):
            continue
        for r in rows[hi + 1:]:
            batch, qty = txt(r[m["batch"]]), num(r[m["qty"]])
            if batch is None or qty is None:
                continue
            recs.append({
                "Sheet": title, "Order No": _note(r[m["order"]]) if "order" in m else None,
                "Complete Date": _dt(r[m["date"]]) if "date" in m else None,
                "Country": clean_country_done(r[m["country"]]), "Batch No": batch,
                "Product Name": txt(r[m["prod"]]) if "prod" in m else None,
                "MFG": _note(r[m["mfg"]]) if "mfg" in m else None,
                "EXP": _note(r[m["exp"]]) if "exp" in m else None,
                "Qty Pcs": qty, "Remarks": _note(r[m["rem"]]) if "rem" in m else None, "Date Note": None})
    # Excel-এ তারিখ টেনে নামানোর ভুলে বছর বদলে যায় (যেমন 2025 শিটে 2027-01-15): শিটের বেশিরভাগ বছরের সাথে মিলিয়ে ঠিক করা
    from collections import Counter
    for sh in {r["Sheet"] for r in recs}:
        yrs = Counter(r["Complete Date"].year for r in recs if r["Sheet"] == sh and r["Complete Date"])
        if not yrs:
            continue
        my = yrs.most_common(1)[0][0]
        for r in recs:
            if r["Sheet"] == sh and r["Complete Date"] and r["Complete Date"].year != my:
                old = r["Complete Date"]
                try:
                    r["Complete Date"] = old.replace(year=my)
                    r["Date Note"] = f"ফাইলে ছিল {old:%d.%m.%Y}, {my} ধরা হয়েছে"
                except ValueError:
                    pass
    return recs


def done_prepare(df):
    """Export Complete Batch ডেটা তৈরি: তারিখ/সংখ্যা ঠিক করা, মাস বের করা, দুই শিটে থাকা ডুপ্লিকেট চিহ্নিত করা।"""
    d = df.reindex(columns=EXPORT_DONE_COLS).copy()
    d["Complete Date"] = pd.to_datetime(d["Complete Date"], errors="coerce")
    d["Qty Pcs"] = pd.to_numeric(d["Qty Pcs"], errors="coerce")
    d["Country"] = d["Country"].fillna("-").astype(str)
    d["Month"] = d["Complete Date"].dt.strftime("%Y-%m").fillna("-")
    rank = {s: i for i, s in enumerate(dict.fromkeys(d["Sheet"]))}      # শিটের ক্রম: পরের শিট = নতুন
    d["_rank"] = d["Sheet"].map(rank)
    key = (d["Product Name"].fillna("").str.lower().str.replace(r"\s+", " ", regex=True) + "|"
           + d["Qty Pcs"].astype(str) + "|" + d["Complete Date"].astype(str))
    d["Duplicate"] = d["_rank"] < d.groupby(key)["_rank"].transform("max")   # একই সারি নতুন শিটেও আছে
    fut = d["Complete Date"] > pd.Timestamp(date.today())
    d.loc[fut & d["Date Note"].isna(), "Date Note"] = "আজকের পরের তারিখ, ঠিক আছে কিনা দেখুন"
    return d


# =====================================================================
# Below 45 Days Product Status: বাংলা Remarks ও ফাইল পড়া
# =====================================================================
B45_COLS = ["Product Code", "Product Name", "Primary Packing line", "Standard Batch Size", "Forecast Curr.Month",
            "Day Coverage", "Fact. Stock Quar", "Days with QRN", "Total SFG/WIP", "Production completion date",
            "Product Category", "Reason for Shortage", "Remarks", "As Of", "File Summary"]

BN_MONTHS = {"jan": "জানুয়ারি", "feb": "ফেব্রুয়ারি", "mar": "মার্চ", "apr": "এপ্রিল", "may": "মে", "jun": "জুন",
             "jul": "জুলাই", "aug": "আগস্ট", "sep": "সেপ্টেম্বর", "oct": "অক্টোবর", "nov": "নভেম্বর", "dec": "ডিসেম্বর"}
_DATE_RE = (r"(\d{1,2})\s*[-\s]\s*((?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec))[a-z]*\.?\s*[-'’\s]*\s*(\d{4}|\d{2})?(?!\d)")


def bn_date(m):
    """regex match (day, month, year?) → '10 ডিসেম্বর 2026' (বছর না থাকলে বাদ)।"""
    d, mo, y = m.group(1), m.group(2).lower(), m.group(3)
    mo_bn = BN_MONTHS.get(mo)
    if not mo_bn:
        return m.group(0)
    out = f"{int(d)} {mo_bn}"
    if y:
        out += f" {2000 + int(y) if len(y) == 2 else int(y)}"
    return out


def bn_dates_in(text):
    return re.sub(_DATE_RE, bn_date, text, flags=re.I)


_ENG_BN_REASON = {"priority": "অগ্রাধিকার পণ্য", "capacity constraint": "মেশিনের ক্ষমতা সীমিত",
                  "material shortage": "উপকরণের ঘাটতি", "pv": "PV Batch (Process Validation)", "other": "অন্যান্য"}


def bn_reason(r):
    r = (r or "").strip()
    return _ENG_BN_REASON.get(r.lower(), r)


def _machine_bn(name):
    name = re.sub(r"^(the|a)\s+", "", name.strip(), flags=re.I)
    name = re.sub(r"\s*machine\s*$", "", name, flags=re.I).strip()
    return f"{name} মেশিন" if name else "মেশিন"


def _split_lines(text):
    out = []
    for l in str(text or "").split("\n"):
        l = l.strip()
        if not l:
            continue
        numbered = re.match(r"^\d+\s*[.)]\s*", l)
        l = re.sub(r"^\d+\s*[.)]\s*", "", l).strip()
        if out and (re.search(r"(engaged with|engaged in)\s*$", out[-1], re.I)):
            out[-1] = out[-1] + " " + l      # আগের লাইন "engaged with" এ শেষ → এই লাইন তার বাকি অংশ
        elif out and not numbered and len(out) >= 1 and re.search(r"[,:]\s*$", out[-1]):
            out[-1] = out[-1] + " " + l
        else:
            out.append(l)
    return out


def _tr_line(l):
    """একটা ইংরেজি Remarks লাইন → (বাংলা লাইন, অবস্থা-কোড)। চেনা না গেলে (None, None)।"""
    s = l.strip()
    low = s.lower()
    D = _DATE_RE
    m = re.search(r"packing running\.?\s*document\s+will be submitted on\s+(" + D + ")", s, re.I)
    if m:
        return f"▶️ Packing চলছে। Document {bn_dates_in(m.group(1))} তারিখে জমা হবে।", "running"
    if re.search(r"packing at gnu has been completed", low):
        m = re.search(D, s, re.I)
        return ("✅ GNU তে Packing শেষ" + (f", document {bn_dates_in(m.group(0))} তারিখে জমা হয়েছে।" if m else "।")), "done"
    if low.startswith("packing completed") or low.startswith("packing complete"):
        m = re.search(r"submitted on\s+(" + D + ")", s, re.I)
        if m:
            past = re.search(r"have been|has been|was submitted", low)
            return (f"✅ Packing শেষ। Document {bn_dates_in(m.group(1))} তারিখে "
                    + ("জমা হয়েছে।" if past else "জমা হবে।")), "done"
        return "✅ Packing শেষ।", "done"
    if re.match(r"product (is|was) ready (for )?packing", low):
        m = re.search(r"from\s*(" + D + ")", s, re.I)
        b = re.search(r"\(([\d,\-\s]+)\)\s*\.?$", s)
        txt = "📦 Packing এর জন্য প্রস্তুত"
        if m:
            txt += f" ({bn_dates_in(m.group(1))} থেকে)"
        if b:
            txt += f", Batch {b.group(1).strip()}"
        return txt + "।", "ready"
    if re.match(r"need batch dispense", low):
        return "⏳ Batch Dispense করা দরকার।", "dispense"
    if re.search(r"top foil short", low):
        return "⚠️ পরের Batch থেকে Top foil এর ঘাটতি।", "short"
    if re.search(r"wip quantity kept for govt", low):
        m = re.search(r"\(([^)]*short[^)]*)\)", s, re.I)
        extra = f" ({m.group(1).replace('is short', 'এর ঘাটতি')})" if m else ""
        return f"🏛️ WIP পরিমাণ সরকারি সরবরাহের জন্য রাখা আছে{extra}।", "govt"
    if re.search(r"bulk .*transferred to sdu", low):
        return "🚚 Bulk পণ্য Packaging এর জন্য SDU তে পাঠানো হয়েছে।", "ready"
    if re.search(r"pv batch was dispensed at gnu", low):
        return ("🧪 PV Batch GNU তে Dispense হয়েছে। ধাপে ধাপে test result দেখে তারপর পরের ধাপে যাওয়ার কথা।"), "pv"
    if re.search(r"out of operation since", low):
        m = re.match(r"^(.*?)\s+(?:was|is|has been)\s+out of operation since", s, re.I)
        dates = [bn_dates_in(x.group(0)) for x in re.finditer(D, s, re.I)]
        due = re.search(r"due to\s+(.+?)(?:\.\s|\.?$)", s, re.I)
        inst = re.match(r"the installation of (?:the )?(?:new )?(.+?)\.?$", due.group(1).strip(), re.I) if due else None
        reason = ""
        if inst:
            reason = f" ({_machine_bn(inst.group(1))} বসানোর কারণে)"
        elif due:
            reason = f" (কারণ: {due.group(1).strip(' .')})"
        mc = re.sub(r"^(\d+)\s+", lambda x: x.group(1) + " নং ", m.group(1)) if m else "মেশিন"
        has_to = re.search(r"since\s*" + D + r"\s*to\s*" + D, s, re.I)
        if has_to and len(dates) >= 2:
            txt = f"🛠️ {mc} {dates[0]} থেকে {dates[1]} পর্যন্ত বন্ধ ছিল{reason}।"
        else:
            txt = f"🛠️ {mc} {dates[0] if dates else ''} থেকে বন্ধ আছে{reason}।"
            tent = re.search(r"tentative completion date[^.]*?is\s*(" + D + ")", s, re.I)
            if tent:
                txt += f" ইনস্টলেশন শেষ হওয়ার সম্ভাব্য তারিখ {bn_dates_in(tent.group(1))}।"
        return txt, "machine"
    if re.search(r"packing complet\w*", low):
        m = re.search(r"submitted on\s+(" + D + ")", s, re.I)
        if m:
            past = re.search(r"have been|has been|was submitted", low)
            return (f"✅ Packing শেষ। Document {bn_dates_in(m.group(1))} তারিখে " + ("জমা হয়েছে।" if past else "জমা হবে।")), "done"
    m = re.match(r"^document\s+(?:have|has) been submitted on\s+(" + D + ")", s, re.I)
    if m:
        return f"📄 Document {bn_dates_in(m.group(1))} তারিখে জমা হয়েছে।", "done"
    if re.search(r"new source of (.+?) has been received", s, re.I):
        src = re.search(r"new source of (.+?) has been received", s, re.I).group(1)
        t = f"🧪 নতুন source ({src}) পাওয়া গেছে"
        if re.search(r"existing stock is n[i]?ll", low):
            t += "; বর্তমান stock নেই"
        if "will commence soon" in low:
            t += "; PV Batch (Source Validation) শীঘ্রই শুরু হবে"
        return t + "।", "pv"
    if re.search(r"narcotic item", low):
        n = re.search(r"narcotic item\s+(.+?)\s+was short", s, re.I)
        av = re.search(r"available on:?\s*(" + D + ")", s, re.I)
        grn = re.search(r"grn date is\s*:?\s*(" + D + ")", s, re.I)
        rel = re.search(r"tentative release date:?\s*(" + D + ")", s, re.I)
        t = f"⚠️ Narcotic item {n.group(1) if n else ''} সরবরাহে ঘাটতি ছিল।"
        if av:
            t += f" {bn_dates_in(av.group(1))} তারিখে পাওয়া যাবে"
        if grn:
            t += f", GRN তারিখ {bn_dates_in(grn.group(1))}"
        if "narcotics authority" in low:
            t += " (Narcotics Authority এর অনুমতি লাগবে)"
        if rel:
            t += f"। সম্ভাব্য release: {bn_dates_in(rel.group(1))}"
        return t + "।", "short"
    if re.search(r"wip quantity kept for export", low):
        return "📤 WIP পরিমাণ Export order এর জন্য রাখা আছে।", "govt"
    if re.search(r"next batch will be source validation", low):
        return "🧪 পরের Batch হবে Source Validation।", "pv"
    if re.search(r"batch has been manufactured and packed at gnu", low):
        return "🏭 Batch GNU তে তৈরি ও Packing হয়েছে।", "done"
    if re.search(r"manufactured at gnu", low):
        m = re.search(r"received in bsu on\s+(" + D + ")", s, re.I)
        return "🏭 Product GNU তে তৈরি হয়েছে" + (f" এবং {bn_dates_in(m.group(1))} তারিখে BSU তে পৌঁছেছে।" if m else "।"), "ready"
    if re.search(r"pruning listed product", low):
        return "✂️ Pruning (তালিকা ছাঁটাই) এর পণ্য; মজুত কাঁচামাল ব্যবহারের জন্য মাসিক চাহিদা দেওয়া হয়েছে।", "govt"
    if re.search(r"pv batch as new", low):
        return "🧪 নতুন পণ্য হিসেবে PV Batch।", "pv"
    m = re.match(r"^(.+?)\s+is short\.?$", s, re.I)
    if m and "machine" not in low:
        return f"⚠️ {m.group(1)} এর ঘাটতি।", "short"
    m = re.match(r"^(?P<m>.+?)\s+(?:is|was)\s+(?:currently\s+)?engaged\s+(?:with|in)\s+(?P<r>.+)$", s, re.I | re.S)
    if m or re.search(r"machine\s+(?:is|was)\s+\w", low):
        if not m:
            m = re.match(r"^(?P<m>.+?machine)\s+(?:is|was)\s+(?P<r>.+)$", s, re.I | re.S)
        if m:
            rest = m.group("r").strip()
            occ = re.search(r"\(?\s*occupancy of this machine is\s*(\d+)\s*%\s*against monthly demand of\s*([A-Za-z]{3})[A-Za-z]*[^\d)]{0,3}(\d{2})?\s*\)?\.?", rest, re.I)
            occ_txt = ""
            if occ:
                rest = rest.replace(occ.group(0), "").strip()
                mo = BN_MONTHS.get(occ.group(2).lower(), occ.group(2))
                n = int(occ.group(1))
                occ_txt = f" মেশিনের চাপ {n}% ({mo} মাসের চাহিদা অনুযায়ী" + (", ক্ষমতার চেয়ে বেশি" if n > 100 else "") + ")।"
            rest = re.sub(r"^(?:the compression of|other shortlisted products:?|export products:?|urgent export products:?)\s*", "",
                          rest, flags=re.I).strip(" .")
            return f"🔧 {_machine_bn(m.group('m'))} অন্য পণ্যে ব্যস্ত: {rest}।{occ_txt}", "machine"
    return None, None


_STATUS = {  # অগ্রাধিকার: বড় সংখ্যা = প্রক্রিয়ায় বেশি এগিয়ে
    "done": (6, "✅ Packing শেষ"), "running": (5, "▶️ Packing চলছে"), "ready": (4, "📦 Packing এর জন্য প্রস্তুত"),
    "dispense": (3, "⏳ Batch Dispense দরকার"), "pv": (3, "🧪 PV Batch"), "machine": (2, "🔧 মেশিন ব্যস্ত"),
    "short": (2, "⚠️ উপকরণের ঘাটতি"), "govt": (2, "🏛️ সরকারি সরবরাহের জন্য WIP")}


def bn_remarks(text):
    """ইংরেজি Remarks → (অবস্থা, বাংলা Remarks)। লাইন ধরে ধরে অনুবাদ; না চিনলে ইংরেজি লাইন ➜ 📝 চিহ্নসহ রাখা হয়।"""
    lines = _split_lines(text)
    if not lines:
        return "—", "—"
    out, codes = [], []
    for i, l in enumerate(lines, 1):
        bn, code = _tr_line(l)
        if bn is None:
            bn = "📝 " + l
        else:
            codes.append(code)
        out.append(f"{i}. {bn}" if len(lines) > 1 else bn)
    best = max(codes, key=lambda c: _STATUS[c][0]) if codes else None
    return (_STATUS[best][1] if best else "ℹ️ বিস্তারিত দেখুন"), "\n".join(out)


def _b45_header_key(value):
    """Excel header তুলনার জন্য case/space/punctuation বাদ দিয়ে একই key বানায়।"""
    return re.sub(r"[^a-z0-9]+", "", str(value or "").strip().lower())


def _b45_header_aliases():
    return {
        "productcode": ("productcode", "itemcode", "materialcode", "code"),
        "productname": ("productname", "itemname", "materialdescription", "description"),
        "daycoverage": ("daycoverage", "daycoveragedays", "daycoverageinDays".lower(),
                        "coverage", "coverageindays", "dayscoverage"),
    }


def is_b45_wb(wb):
    """Below 45 Days ফাইল: প্রথম ৪০ সারিতে Product Code ও Day Coverage-এর কাছাকাছি হেডার খোঁজে।"""
    aliases = _b45_header_aliases()
    for ws in wb.worksheets:
        for r in ws.iter_rows(min_row=1, max_row=40, values_only=True):
            cells = {_b45_header_key(c) for c in r if c is not None}
            if (cells.intersection(aliases["productcode"])
                    and cells.intersection(aliases["daycoverage"])):
                return True
    return False


def parse_b45(wb):
    """Below 45 days ফাইল → B45_COLS ডেটাফ্রেম; header-এর বানান/স্পেসের ছোট পার্থক্যও গ্রহণ করে।"""
    aliases = _b45_header_aliases()
    for ws in wb.worksheets:
        rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
        hdr = next((i for i, r in enumerate(rows[:40])
                    if ({_b45_header_key(c) for c in r if c is not None}.intersection(aliases["productcode"])
                        and {_b45_header_key(c) for c in r if c is not None}.intersection(aliases["daycoverage"]))), None)
        if hdr is None:
            continue
        head_txt = " ".join(str(c) for r in rows[:hdr] for c in r if c is not None)
        m = re.search(_DATE_RE, head_txt, re.I)
        asof = ""
        if m:
            y = m.group(3)
            asof = f"{int(m.group(1)):02d} {m.group(2).title()} " + (str(2000 + int(y)) if y and len(y) == 2 else (y or ""))
        summ = []
        for r in rows[:hdr]:
            cells = [c for c in r if c is not None and str(c).strip()]
            for i, c in enumerate(cells[:-1]):
                if str(c).strip().lower().startswith("below") and str(c).strip().endswith(":"):
                    summ.append(f"{str(c).strip()} {str(cells[i + 1]).strip()}")
        names = {_b45_header_key(c): i for i, c in enumerate(rows[hdr]) if c is not None}
        out = []
        for r in rows[hdr + 1:]:
            def g(col):
                key = _b45_header_key(col)
                candidates = aliases.get(key, (key,))
                i = next((names[k] for k in candidates if k in names), None)
                return r[i] if i is not None and i < len(r) else None
            code, nm = g("Product Code"), g("Product Name")
            if code is None and nm is None:
                continue
            rec = {c: g(c) for c in B45_COLS[:-2]}
            rec["Product Code"] = txt(code)
            rec["Product Name"] = txt(nm)
            rec["As Of"], rec["File Summary"] = asof, " | ".join(summ)
            out.append(rec)
        return pd.DataFrame(out, columns=B45_COLS)
    return pd.DataFrame(columns=B45_COLS)


@st.cache_data(show_spinner="ফাইল পড়া হচ্ছে...")
def load_files(files):
    prod, tgt, bat, exp, expraw, expdone, b45, errors = [], [], [], [], [], [], [], []
    for name, data in files:
        try:
            wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
            if "Production" in wb.sheetnames:  # এই সাইট থেকে ডাউনলোড করা ফাইল
                x = pd.ExcelFile(io.BytesIO(data))
                prod.append(x.parse("Production").reindex(columns=PROD_COLS))
                if "Daily Target" in x.sheet_names:
                    tgt.append(x.parse("Daily Target").reindex(columns=TARGET_COLS))
                if "Batch Release" in x.sheet_names:
                    bat.append(x.parse("Batch Release").reindex(columns=BATCH_COLS))
                if "Export Orders" in x.sheet_names:
                    exp.append(x.parse("Export Orders").reindex(columns=EXPORT_COLS))
                if "Export Complete" in x.sheet_names:
                    expdone.append(x.parse("Export Complete").reindex(columns=EXPORT_DONE_COLS))
                if "Below 45" in x.sheet_names:
                    b45.append(x.parse("Below 45").reindex(columns=B45_COLS))
                continue
            if any(n.strip().lower().startswith("current export order") for n in wb.sheetnames):
                exp.append(pd.DataFrame(parse_export(wb), columns=EXPORT_COLS))  # Export Order Status ফাইল
                expraw.append(parse_export_raw(wb))
                continue
            if is_b45_wb(wb):  # Below 45 Days Product Status ফাইল
                b45.append(parse_b45(wb))
                continue
            if is_export_done_wb(wb):  # Export Complete Batch ফাইল (Export Order থেকে আলাদা)
                expdone.append(pd.DataFrame(parse_export_done(wb), columns=EXPORT_DONE_COLS))
                continue
            t = parse_targets(wb)
            if t:
                tgt.append(pd.DataFrame(t, columns=TARGET_COLS))
                continue
            hdr, names = find_batch_header(wb.worksheets[0])
            if hdr is not None:
                bat.append(pd.DataFrame(parse_batches(wb, hdr, names), columns=BATCH_COLS))
            else:
                prod.append(pd.DataFrame(parse_production(wb), columns=PROD_COLS))
        except Exception as e:  # noqa: BLE001
            errors.append(f"{name}: {e}")

    def cat(frames, cols):
        frames = [f for f in frames if len(f)]
        return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=cols)

    P, T, B = cat(prod, PROD_COLS).drop_duplicates(), cat(tgt, TARGET_COLS), cat(bat, BATCH_COLS)
    if len(P):  # নাম না পাওয়া Code-এর নাম অন্য সারি থেকে পাওয়া গেলে বসিয়ে দেওয়া
        known = P[~P["Product Name"].fillna("").str.startswith("(নাম নেই)")].dropna(subset=["Code"])
        name_of = known.groupby("Code")["Product Name"].agg(lambda s: s.value_counts().index[0]).to_dict()
        miss = P["Product Name"].fillna("").str.startswith("(নাম নেই)")
        P.loc[miss, "Product Name"] = [name_of.get(c, n) for c, n in zip(P.loc[miss, "Code"], P.loc[miss, "Product Name"])]
    T = T.drop_duplicates("Date", keep="last") if len(T) else T
    B = B.drop_duplicates(["Date", "Batch No", "Product Name"]) if len(B) else B
    # একাধিক Export ফাইল থাকলে সবচেয়ে শেষেরটা (নতুন আপলোড) নেওয়া হয়, যাতে পুরনো/নতুন ভার্সন দ্বিগুণ না হয়
    X = exp[-1] if exp else pd.DataFrame(columns=EXPORT_COLS)
    XD = expdone[-1] if expdone else pd.DataFrame(columns=EXPORT_DONE_COLS)
    B45 = b45[-1] if b45 else pd.DataFrame(columns=B45_COLS)
    return {"prod": P, "tgt": T, "bat": B, "exp": X, "expraw": (expraw[-1] if expraw else {}), "expdone": XD,
            "b45": B45}, errors


# ---------- হিসাব ----------
def prep_prod(df):
    df = df.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df[df["Date"].notna()]
    for c in ("Output", "Hours", "Std Capacity", "Actual Capacity", "Manpower", "Batch Size"):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df["Output"] = df["Output"].fillna(0)
    df["Hours"] = df["Hours"].fillna(0)
    for c in ("Stage", "Line", "Shift", "Product Name", "Batch No", "Run Start", "Run End"):
        df[c] = df[c].fillna("-").astype(str)
    df["Month"] = df["Date"].dt.strftime("%Y-%m")
    df["Week"] = df["Date"].dt.strftime("%G-W%V")
    return df


def prep_tgt(df):
    df = df.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df[df["Date"].notna()]
    for c in ("Daily Target", "Daily Output"):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df["Daily Target"] = df["Daily Target"].where(df["Daily Target"] > 0)
    df["Month"] = df["Date"].dt.strftime("%Y-%m")
    return df.sort_values("Date")


def prep_bat(df):
    df = df.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df[df["Date"].notna()]
    df["Month"] = df["Date"].dt.strftime("%Y-%m")
    return df


def achievement(df):
    m = df["Actual Capacity"] > 0
    if not m.any():
        return None
    return df.loc[m, "Output"].sum() / df.loc[m, "Actual Capacity"].sum() * 100


SHIFT_HOURS = 12  # একটা শিফটের Planned সময় (ঘণ্টা): A = 06:00–18:00, D = 18:00–06:00


def build_ref_speed(full):
    """প্রতি (Stage, Line, Product)-এর সেরা বাস্তব গতি (ঘণ্টায় Output) — ডেটার ৯০তম পার্সেন্টাইল।
    শুধু ২+ ঘণ্টার run ধরা হয় (ছোট run বাদ)। কোনো Line+Product-এ ৩টার কম run থাকলে Product-ভিত্তিক গতি।"""
    d = full[(full["Hours"] >= 2) & (full["Output"] > 0)].copy()
    d["rate"] = d["Output"] / d["Hours"]
    q90 = lambda x: x.quantile(0.9)
    g1 = d.groupby(["Stage", "Line", "Product Name"])["rate"].agg(n="count", r=q90).reset_index()
    g2 = d.groupby(["Stage", "Product Name"])["rate"].agg(n="count", r=q90).reset_index()
    lp = {(r.Stage, r.Line, r._3): r.r for r in g1.rename(columns={"Product Name": "_3"}).itertuples() if r.n >= 3}
    pp = {(r.Stage, r._2): r.r for r in g2.rename(columns={"Product Name": "_2"}).itertuples() if r.n >= 3}
    return lp, pp


def ideal_rate(df, ref):
    lp, pp = ref
    return pd.Series([lp.get((a, b, c), pp.get((a, c), float("nan")))
                      for a, b, c in zip(df["Stage"], df["Line"], df["Product Name"])], index=df.index)


def oee_calc(df, ref, mode="best"):
    """OEE (Quality ছাড়া) = Availability × Performance।
    Availability = মোট চলার ঘণ্টা ÷ (Line×দিন×শিফট × 12 ঘণ্টা)
    Performance  = mode "best": Output ÷ (সেরা বাস্তব গতি × Hours)
                   mode "std" : Output ÷ (Actual Capacity, না থাকলে Std Capacity × Hours) — Excel-এর মান ঠিক হলে
    ফেরত: (oee, availability, performance) — হিসাব সম্ভব না হলে None।"""
    if df is None or len(df) == 0:
        return None, None, None
    shifts = df[["Date", "Line", "Shift"]].drop_duplicates().shape[0]
    planned = shifts * SHIFT_HOURS
    hrs = df["Hours"].sum()
    avail = min(hrs / planned, 1.0) * 100 if planned > 0 and hrs > 0 else None
    if mode == "std":
        exp = df["Actual Capacity"].where(df["Actual Capacity"] > 0, df["Std Capacity"] * df["Hours"])
    else:
        exp = ideal_rate(df, ref) * df["Hours"]
    m = exp > 0
    perf = df.loc[m, "Output"].sum() / exp[m].sum() * 100 if m.any() else None
    oee = avail * perf / 100 if avail is not None and perf is not None else None
    return oee, avail, perf


def summarize(df, by):
    d = df.assign(_oc=df["Output"].where(df["Actual Capacity"] > 0),
                  _cap=df["Actual Capacity"].where(df["Actual Capacity"] > 0))
    out = d.groupby(by).agg(Output=("Output", "sum"), Hours=("Hours", "sum"),
                            oc=("_oc", "sum"), cap=("_cap", "sum"), Entries=("Output", "size"))
    out["Achievement %"] = (out["oc"] / out["cap"] * 100).where(out["cap"] > 0).round(1)
    out["Output/Hr"] = (out["Output"] / out["Hours"]).where(out["Hours"] > 0).round(0)
    out["Output"] = out["Output"].round(0).astype("int64")
    return out.drop(columns=["oc", "cap"]).round({"Hours": 1})



RUN_COLS = ["Date", "Stage", "Line", "Shift", "Product Name", "Batch No", "Run Start", "Run End", "Hours", "Output"]


def nb(series):
    """আলাদা Batch No কয়টা (ফাঁকা '-' বাদ)।"""
    return series[series != "-"].nunique()


def join_set(series):
    return ", ".join(sorted({str(x) for x in series if str(x) != "-"})) or "-"


def fmt_day(d):
    return d if isinstance(d, str) else d.strftime("%d %b %Y, %a")


def run_table(df):
    t = df.sort_values(["Date", "Stage", "Line", "Run Start"])[RUN_COLS].copy()
    t["Date"] = t["Date"].dt.strftime("%d %b %Y")
    t["Output"] = t["Output"].round(0).astype("int64")
    t["Hours"] = t["Hours"].round(2)
    return t


def csv_bytes(df):
    return df.to_csv(index=False).encode("utf-8-sig")


# =====================================================================
# স্টাইল
# =====================================================================
PALETTE = ["#3B82F6", "#FFB020", "#22D3EE", "#A78BFA", "#34D399", "#F472B6", "#FB7185", "#60A5FA"]
STAGE_COL = {"Primary": "#3B82F6", "Secondary": "#FFB020"}
ACCENTS = ["#3B82F6", "#FFB020", "#22D3EE", "#A78BFA"]
ACH_CFG = {"Achievement %": st.column_config.ProgressColumn(
    "Achievement %", format="%.1f%%", min_value=0, max_value=100)}

# ---------- সব টেবিল: কলাম অনুযায়ী রঙিন ব্যাকগ্রাউন্ড, গাঢ় পরিষ্কার লেখা, বোল্ড হেডার ----------
BODY_BG = ["#e0f2fe", "#fef9c3", "#dcfce7", "#fce7f3", "#ede9fe", "#ffedd5", "#cffafe", "#f1f5f9"]
HEAD_BG = ["#7dd3fc", "#fde047", "#86efac", "#f9a8d4", "#c4b5fd", "#fdba74", "#67e8f9", "#cbd5e1"]
SOFT_BG = [("#bfdbfe", "#1e3a8a"), ("#fde68a", "#78350f"), ("#bbf7d0", "#14532d"), ("#fbcfe8", "#831843"),
           ("#ddd6fe", "#4c1d95"), ("#a5f3fc", "#155e75")]
LAKH_COLS = {"Output", "Daily Output", "Total Output", "Daily Target", "Target", "Monthly Target",
             "Daily Target Sum", "Output/Hr", "Output / Hr"}
HASH_COLS = ["Country", "Line", "Machine", "Shift", "Type", "Month", "Week", "Day"]
TBL_CSS = (
    "<style>"
    ".tbl-wrap{overflow:auto;border:1px solid #94a3b8;border-radius:10px;background:#fff}"
    ".tbl-wrap table{border-collapse:collapse;width:100%;font-size:.84rem;color:#0f172a}"
    ".tbl-wrap thead th{position:sticky;top:0;z-index:2;text-align:left;padding:.5rem .7rem;font-weight:800;"
    "font-size:.88rem;border-bottom:2px solid #475569;white-space:nowrap;color:#0f172a}"
    ".tbl-wrap tbody th{padding:.4rem .7rem;font-weight:800;background:#e2e8f0;color:#0f172a;text-align:left}"
    ".tbl-wrap td{padding:.38rem .7rem;border-bottom:1px solid rgba(15,23,42,.12);white-space:nowrap;"
    "color:#0f172a;font-weight:500}"
    ".tbl-wrap tbody tr:nth-child(even) td{filter:brightness(.96)}"
    "</style>")


def _smap(sty, fn, cols=None):
    f = getattr(sty, "map", None) or sty.applymap
    return f(fn, subset=cols) if cols else f(fn)


def _hash_i(v):
    return sum(ord(ch) for ch in str(v))


def _soft_css(v):
    if str(v) in ("", "-", "nan", "None"):
        return ""
    bg, fg = SOFT_BG[_hash_i(v) % len(SOFT_BG)]
    return f"background-color:{bg};color:{fg};font-weight:700"


def _stage_css(v):
    return ("background-color:#93c5fd;color:#1e3a8a;font-weight:800" if v == "Primary" else
            "background-color:#fcd34d;color:#78350f;font-weight:800" if v == "Secondary" else "")


def _ach_css(v):
    if pd.isna(v):
        return ""
    p = min(max(float(v), 0), 100)
    return f"background:linear-gradient(90deg,#4ade80 {p}%,#f1f5f9 {p}%);color:#0f172a;font-weight:800"


def html_table(df, extra=None, hide_index=True, height=560):
    """রঙিন HTML টেবিল: কলাম অনুযায়ী ব্যাকগ্রাউন্ড, বোল্ড হেডার, গাঢ় লেখা।"""
    sty = df.style
    if hide_index:
        try:
            sty = sty.hide(axis="index")
        except Exception:  # noqa: BLE001
            sty = sty.hide_index()
    from html import escape as _esc

    def f_txt(v):
        return "-" if (v is None or pd.isna(v)) else _esc(str(v))

    def f_pct(v):
        return "-" if pd.isna(v) else f"{v:.1f}%"

    def f_hrs(v):
        return "-" if pd.isna(v) else f"{v:.2f}"
    fm = {}
    for c in df.columns:
        num_ = pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_bool_dtype(df[c])
        fm[c] = (fmt_full if num_ and c in LAKH_COLS else f_pct if num_ and c == "Achievement %"
                 else f_hrs if num_ and c == "Hours" else f_txt)
    sty = sty.format(fm)
    head = []
    for i, c in enumerate(df.columns):
        sty = sty.set_properties(subset=[c], **{"background-color": BODY_BG[i % 8], "color": "#0f172a"})
        head.append({"selector": f"th.col_heading.col{i}",
                     "props": [("background-color", HEAD_BG[i % 8]), ("font-weight", "800")]})
    sty = sty.set_table_styles(head, overwrite=False)
    hc = [c for c in HASH_COLS if c in df.columns]
    if hc:
        sty = _smap(sty, _soft_css, hc)
    if "Stage" in df:
        sty = _smap(sty, _stage_css, ["Stage"])
    if "Achievement %" in df:
        sty = _smap(sty, _ach_css, ["Achievement %"])
    if {"Daily Output", "Daily Target"} <= set(df.columns):
        def met(col):
            return ["background-color:#86efac;color:#14532d;font-weight:800" if pd.notna(t) and pd.notna(o) and o >= t
                    else "background-color:#fcd34d;color:#78350f;font-weight:800" if pd.notna(t) and pd.notna(o)
                    else "" for o, t in zip(col, df["Daily Target"])]
        sty = sty.apply(met, subset=["Daily Output"])
    for kind, fn, cols in (extra or []):
        if kind == "map":
            sty = _smap(sty, fn, [c for c in cols if c in df.columns]) if any(c in df.columns for c in cols) else sty
        elif kind == "rows":
            sty = sty.apply(fn, axis=1)
    html = "".join(line.strip() for line in sty.to_html().splitlines())
    return f'{TBL_CSS}<div class="tbl-wrap" style="max-height:{int(height)}px">{html}</div>'


def cdf(data, extra=None, **kw):
    """st.dataframe-এর বদলে: রঙিন টেবিল (বন্ধ করলে বা বড় টেবিল হলে সাধারণ ইন্টারঅ্যাকটিভ টেবিল)।"""
    if (isinstance(data, pd.DataFrame) and not data.empty and data.size <= 5000
            and st.session_state.get("color_tbl", True)):
        try:
            st.markdown(html_table(data, extra=extra, hide_index=kw.get("hide_index", False),
                                   height=kw.get("height") or 560), unsafe_allow_html=True)
            return
        except Exception:  # noqa: BLE001
            pass
    st.dataframe(data, **kw)


st.markdown("""
<style>
.stApp {background: radial-gradient(1200px 600px at 10% -10%, #17356B 0%, #0B1730 55%, #081226 100%);
        color:#E6EEFB;}
header[data-testid="stHeader"] {background: transparent;}
.stApp, .stApp p, .stApp label, .stApp span, .stApp li, .stApp h1, .stApp h2, .stApp h3, .stApp h4 {color:#E6EEFB;}
/* ইনপুট ঘর: সব সময় হালকা ব্যাকগ্রাউন্ড ও গাঢ় লেখা (যে থিমেই হোক পড়া যায়) */
.stApp div[data-baseweb="select"] > div, .stApp div[data-baseweb="input"], .stApp div[data-baseweb="base-input"],
.stApp input, .stApp textarea {background:#EAF1FF !important;}
.stApp [data-baseweb="select"] *, .stApp input, .stApp textarea {color:#10224A !important;}
div[data-baseweb="popover"] ul, div[data-baseweb="popover"] li {background:#EAF1FF !important;}
div[data-baseweb="popover"] li, div[data-baseweb="popover"] li * {color:#10224A !important;}
div[data-baseweb="popover"] li:hover {background:#CFE0FF !important;}
[data-testid="stFileUploaderDropzone"] {background: #16305F !important; border: 2px dashed #60A5FA !important; border-radius: 14px;}
[data-testid="stFileUploaderDropzone"] button {background:#FFB020 !important; color:#0B1730 !important; font-weight:800 !important;
      border:0 !important; border-radius:10px !important; opacity:1 !important;}
[data-testid="stFileUploaderDropzone"] button *, [data-testid="stFileUploaderDropzone"] button p {color:#0B1730 !important; opacity:1 !important;}
[data-testid="stFileUploaderDropzone"] small, [data-testid="stFileUploaderDropzone"] span,
[data-testid="stFileUploaderDropzone"] div {color:#DCE7FA !important; opacity:1 !important;}
[data-testid="stFileUploaderDropzone"] svg {fill:#DCE7FA !important; color:#DCE7FA !important;}
[data-testid="stFileUploaderDropzone"] button svg {fill:#0B1730 !important; color:#0B1730 !important;}
[data-testid="stFileUploaderFile"] {background: rgba(255,255,255,.08); border-radius: 10px;}
[data-testid="stFileUploaderFileName"], [data-testid="stFileUploaderFile"] small {color:#EAF2FF !important;}
[data-testid="stAlert"] {background:#16305F !important; border:1px solid #60A5FA !important; border-radius:12px;}
[data-testid="stAlert"] *, [data-testid="stAlert"] p {color:#EAF2FF !important; opacity:1 !important;}
section[data-testid="stSidebar"] {background: #0F2145;}
.block-container {padding-top: 1rem; max-width: 1250px;}
footer {visibility: hidden;}
/* ব্যানার */
.hero {position: relative; overflow: hidden; padding: 26px 28px; border-radius: 20px; margin-bottom: 18px;
       background: linear-gradient(120deg,#12306A 0%,#0E2250 60%,#0B1B3F 100%);
       border: 1px solid rgba(90,140,230,.35); box-shadow: 0 10px 28px rgba(0,0,0,.35);}
.hero:before {content:""; position:absolute; inset:0; background-image: url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='900' height='220' viewBox='0 0 900 220'><path d='M0 170 C150 60 300 210 450 120 S720 40 900 120' stroke='%233B82F6' stroke-width='2' fill='none' opacity='.55'/><path d='M0 190 C170 90 320 220 470 150 S740 70 900 150' stroke='%23FFB020' stroke-width='1.6' fill='none' opacity='.45'/><path d='M0 150 C140 40 310 190 460 100 S700 20 900 90' stroke='%2322D3EE' stroke-width='1.2' fill='none' opacity='.35'/></svg>");
       background-repeat:no-repeat; background-position: right bottom; background-size: cover; opacity:.9;}
.hero-t {position:relative; font-size: 1.9rem; font-weight: 800; letter-spacing:.3px; color:#fff !important;}
.hero-t:after {content:""; display:block; width:64px; height:4px; border-radius:4px; background:#FFB020; margin-top:8px;}
.hero-s {position:relative; color:#FFFFFF !important; font-size:1.02rem; font-weight:600; margin-top:10px;}
.chips {position:relative; margin-top:14px;}
.chip {display:inline-block; padding: 6px 14px; border-radius: 999px; font-size:.92rem; margin: 0 8px 8px 0;
       font-weight:700; letter-spacing:.2px; background:#06122E; border:1.5px solid #FFB020; color:#FFFFFF !important;}
/* KPI কার্ড */
.kpi {position:relative; overflow:hidden; padding: 16px 18px; border-radius: 16px; margin-bottom: 12px; min-height: 112px;
      background: linear-gradient(160deg,#14305F,#0F2447); border: 1px solid rgba(90,140,230,.28);
      border-left: 5px solid var(--ac); box-shadow: 0 6px 18px rgba(0,0,0,.30);}
.kpi:after {content:""; position:absolute; right:-24px; top:-24px; width:96px; height:96px; border-radius:50%;
      background: var(--ac); opacity:.14;}
.kpi-l {font-size:.74rem; font-weight:700; text-transform:uppercase; letter-spacing:.8px; color: var(--ac) !important;}
.kpi-v {font-size: 1.8rem; font-weight: 800; margin-top: 4px; line-height: 1.15; color:#fff !important;}
.kpi-s {font-size:.8rem; margin-top:3px; color:#9FB4DD !important;}
/* সেকশন হেডার */
.sec {font-size: 1.02rem; font-weight: 700; margin: 24px 0 10px 0; padding: 8px 14px; letter-spacing:.4px;
      border-left: 5px solid #FFB020; border-radius: 8px; color:#fff !important;
      background: linear-gradient(90deg, rgba(59,130,246,.25), rgba(59,130,246,0));}
/* চার্ট ও টেবিল কার্ড */
div[data-testid="stPlotlyChart"] {background: linear-gradient(160deg,#122A55,#0E2147); border-radius:16px;
      padding:8px 6px; border: 1px solid rgba(90,140,230,.28); box-shadow: 0 6px 18px rgba(0,0,0,.30); margin-bottom: 10px;}
div[data-testid="stDataFrame"] {border-radius: 12px; border: 1px solid rgba(90,140,230,.28); overflow:hidden;
      box-shadow: 0 4px 14px rgba(0,0,0,.30);}
/* ট্যাব: আইকন ওপরে + নাম নিচে, কাচের মতো কার্ড; বাছাই করা ট্যাব নীল-সবুজ আভায় জ্বলজ্বলে */
html body [role="tablist"] {display:grid; grid-template-columns: repeat(auto-fit, minmax(128px, 1fr)); gap: 12px; padding: 8px 2px 14px; overflow: visible; height:auto;}
html body div[data-baseweb="tab-highlight"], html body div[data-baseweb="tab-border"] {display:none !important;}
html body button[role="tab"] {position:relative; display:flex; flex-direction:column; align-items:center; justify-content:center;
      gap: 9px; height:auto; min-height: 96px; padding: 14px 8px; border-radius: 18px; margin:0;
      background: linear-gradient(160deg, rgba(255,255,255,.10), rgba(255,255,255,.03));
      border: 1px solid rgba(160,190,255,.28); box-shadow: 0 6px 16px rgba(0,0,0,.35), inset 0 1px 0 rgba(255,255,255,.10);
      transition: transform .15s, box-shadow .15s, background .15s;}
html body button[role="tab"]:hover {transform: translateY(-2px); border-color: rgba(160,210,255,.7);
      background: linear-gradient(160deg, rgba(255,255,255,.18), rgba(255,255,255,.06));}
html body button[role="tab"] p, html body button[role="tab"] div {margin:0; text-align:center; font-size: 1.02rem; font-weight: 800;
      color:#DCE7FA; letter-spacing:.2px; line-height:1.2;}
html body button[role="tab"][aria-selected="true"] {background: linear-gradient(150deg, #2563EB 0%, #06B6D4 100%);
      border-color: #7DE3FF; box-shadow: 0 0 24px rgba(34,211,238,.55), 0 8px 20px rgba(0,0,0,.4), inset 0 1px 0 rgba(255,255,255,.35);}
html body button[role="tab"][aria-selected="true"] p, html body button[role="tab"][aria-selected="true"] div {color:#FFFFFF;}
html body button[role="tab"][aria-selected="true"]::after {content:""; position:absolute; top:6px; left:50%; width:30px; height:4px;
      margin-left:-15px; border-radius:4px; background:#CFFAFE; box-shadow:0 0 10px #67E8F9;}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]::before {content:""; display:block; width:36px; height:36px;
      background-repeat:no-repeat; background-position:center; background-size:contain;}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(1)::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%2338BDF8'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M3%203v18h18'/%3E%3Cpath%20d='M18%2017V9'/%3E%3Cpath%20d='M13%2017V5'/%3E%3Cpath%20d='M8%2017v-3'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(1)[aria-selected="true"]::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FFFFFF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M3%203v18h18'/%3E%3Cpath%20d='M18%2017V9'/%3E%3Cpath%20d='M13%2017V5'/%3E%3Cpath%20d='M8%2017v-3'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(2)::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23F87171'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Crect%20x='8'%20y='2'%20width='8'%20height='4'%20rx='1'/%3E%3Cpath%20d='M16%204h2a2%202%200%200%201%202%202v14a2%202%200%200%201-2%202H6a2%202%200%200%201-2-2V6a2%202%200%200%201%202-2h2'/%3E%3Cpath%20d='M12%2011h4M12%2016h4M8%2011h.01M8%2016h.01'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(2)[aria-selected="true"]::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FFFFFF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Crect%20x='8'%20y='2'%20width='8'%20height='4'%20rx='1'/%3E%3Cpath%20d='M16%204h2a2%202%200%200%201%202%202v14a2%202%200%200%201-2%202H6a2%202%200%200%201-2-2V6a2%202%200%200%201%202-2h2'/%3E%3Cpath%20d='M12%2011h4M12%2016h4M8%2011h.01M8%2016h.01'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(3)::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FB7185'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Ccircle%20cx='12'%20cy='12'%20r='10'/%3E%3Ccircle%20cx='12'%20cy='12'%20r='6'/%3E%3Ccircle%20cx='12'%20cy='12'%20r='2'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(3)[aria-selected="true"]::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FFFFFF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Ccircle%20cx='12'%20cy='12'%20r='10'/%3E%3Ccircle%20cx='12'%20cy='12'%20r='6'/%3E%3Ccircle%20cx='12'%20cy='12'%20r='2'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(4)::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FBBF24'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='m7.5%204.27%209%205.15'/%3E%3Cpath%20d='M21%208a2%202%200%200%200-1-1.73l-7-4a2%202%200%200%200-2%200l-7%204A2%202%200%200%200%203%208v8a2%202%200%200%200%201%201.73l7%204a2%202%200%200%200%202%200l7-4A2%202%200%200%200%2021%2016Z'/%3E%3Cpath%20d='m3.3%207%208.7%205%208.7-5'/%3E%3Cpath%20d='M12%2022V12'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(4)[aria-selected="true"]::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FFFFFF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='m7.5%204.27%209%205.15'/%3E%3Cpath%20d='M21%208a2%202%200%200%200-1-1.73l-7-4a2%202%200%200%200-2%200l-7%204A2%202%200%200%200%203%208v8a2%202%200%200%200%201%201.73l7%204a2%202%200%200%200%202%200l7-4A2%202%200%200%200%2021%2016Z'/%3E%3Cpath%20d='m3.3%207%208.7%205%208.7-5'/%3E%3Cpath%20d='M12%2022V12'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(5)::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%232DD4BF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M2%2021c.6.5%201.2%201%202.5%201%202.5%200%202.5-2%205-2%201.3%200%201.9.5%202.5%201%20.6.5%201.2%201%202.5%201%202.5%200%202.5-2%205-2%201.3%200%201.9.5%202.5%201'/%3E%3Cpath%20d='M19.38%2020A11.6%2011.6%200%200%200%2021%2014l-9-4-9%204c0%202.9.94%205.34%202.81%207.76'/%3E%3Cpath%20d='M19%2013V7a2%202%200%200%200-2-2H7a2%202%200%200%200-2%202v6'/%3E%3Cpath%20d='M12%2010v4M12%202v3'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(5)[aria-selected="true"]::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FFFFFF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M2%2021c.6.5%201.2%201%202.5%201%202.5%200%202.5-2%205-2%201.3%200%201.9.5%202.5%201%20.6.5%201.2%201%202.5%201%202.5%200%202.5-2%205-2%201.3%200%201.9.5%202.5%201'/%3E%3Cpath%20d='M19.38%2020A11.6%2011.6%200%200%200%2021%2014l-9-4-9%204c0%202.9.94%205.34%202.81%207.76'/%3E%3Cpath%20d='M19%2013V7a2%202%200%200%200-2-2H7a2%202%200%200%200-2%202v6'/%3E%3Cpath%20d='M12%2010v4M12%202v3'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(6)::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23A78BFA'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M5%2022h14'/%3E%3Cpath%20d='M5%202h14'/%3E%3Cpath%20d='M17%2022v-4.172a2%202%200%200%200-.586-1.414L12%2012l-4.414%204.414A2%202%200%200%200%207%2017.828V22'/%3E%3Cpath%20d='M7%202v4.172a2%202%200%200%200%20.586%201.414L12%2012l4.414-4.414A2%202%200%200%200%2017%206.172V2'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(6)[aria-selected="true"]::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FFFFFF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M5%2022h14'/%3E%3Cpath%20d='M5%202h14'/%3E%3Cpath%20d='M17%2022v-4.172a2%202%200%200%200-.586-1.414L12%2012l-4.414%204.414A2%202%200%200%200%207%2017.828V22'/%3E%3Cpath%20d='M7%202v4.172a2%202%200%200%200%20.586%201.414L12%2012l4.414-4.414A2%202%200%200%200%2017%206.172V2'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(7)::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%234ADE80'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M5%2012h14M12%205v14'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(7)[aria-selected="true"]::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FFFFFF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M5%2012h14M12%205v14'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(8)::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FBBF24'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cellipse%20cx='12'%20cy='5'%20rx='9'%20ry='3'/%3E%3Cpath%20d='M3%205V19A9%203%200%200%200%2021%2019V5'/%3E%3Cpath%20d='M3%2012A9%203%200%200%200%2021%2012'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(8)[aria-selected="true"]::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FFFFFF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cellipse%20cx='12'%20cy='5'%20rx='9'%20ry='3'/%3E%3Cpath%20d='M3%205V19A9%203%200%200%200%2021%2019V5'/%3E%3Cpath%20d='M3%2012A9%203%200%200%200%2021%2012'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(9)::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23A5B4FC'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M16%2021v-2a4%204%200%200%200-4-4H6a4%204%200%200%200-4%204v2'/%3E%3Ccircle%20cx='9'%20cy='7'%20r='4'/%3E%3Cpath%20d='M22%2021v-2a4%204%200%200%200-3-3.87'/%3E%3Cpath%20d='M16%203.13a4%204%200%200%201%200%207.75'/%3E%3C/svg%3E");}
html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]:nth-of-type(9)[aria-selected="true"]::before {background-image:url("data:image/svg+xml;utf8,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%20viewBox='0%200%2024%2024'%20fill='none'%20stroke='%23FFFFFF'%20stroke-width='2'%20stroke-linecap='round'%20stroke-linejoin='round'%3E%3Cpath%20d='M16%2021v-2a4%204%200%200%200-4-4H6a4%204%200%200%200-4%204v2'/%3E%3Ccircle%20cx='9'%20cy='7'%20r='4'/%3E%3Cpath%20d='M22%2021v-2a4%204%200%200%200-3-3.87'/%3E%3Cpath%20d='M16%203.13a4%204%200%200%201%200%207.75'/%3E%3C/svg%3E");}
@media (max-width: 640px) {
  html body [role="tablist"] {grid-template-columns: repeat(3, 1fr); gap: 8px;}
  html body button[role="tab"] {min-height: 84px; padding: 10px 4px; gap: 6px; border-radius: 14px;}
  html body button[role="tab"] p, html body button[role="tab"] div {font-size: .82rem;}
  html body [role="tablist"]:has(button[role="tab"]:nth-of-type(6)) button[role="tab"]::before {width:28px; height:28px;}
}
/* বাটন */
.stButton > button, .stDownloadButton > button, div[data-testid="stFormSubmitButton"] > button {
      border-radius: 12px; font-weight: 800; border: 0; background:#FFB020;}
.stButton > button p, .stDownloadButton > button p, div[data-testid="stFormSubmitButton"] > button p {color:#0B1730 !important;}
div[data-testid="stForm"] {border: 1px solid rgba(90,140,230,.30); border-radius: 16px; background: rgba(15,36,71,.6);}

/* Final native navigation card styling: no iframe or hidden wrapper dependency */
div[data-testid="stTabs"] {display:block !important; visibility:visible !important; opacity:1 !important;}
div[data-testid="stTabs"] [role="tablist"] {
  display:grid !important; grid-template-columns:repeat(3,minmax(0,1fr)) !important;
  gap:10px !important; width:100% !important; height:auto !important; min-height:0 !important;
  overflow:visible !important; padding:8px 2px 14px !important; border:0 !important;
}
div[data-testid="stTabs"] [role="tablist"] > button[role="tab"] {
  display:flex !important; flex-direction:column !important; align-items:center !important;
  justify-content:center !important; gap:8px !important; min-width:0 !important;
  min-height:92px !important; height:auto !important; margin:0 !important; padding:12px 6px !important;
  white-space:normal !important; border:1px solid rgba(160,190,255,.38) !important;
  border-radius:16px !important;
  background:linear-gradient(160deg,rgba(255,255,255,.13),rgba(255,255,255,.045)) !important;
  box-shadow:0 6px 16px rgba(0,0,0,.32),inset 0 1px 0 rgba(255,255,255,.08) !important;
  color:#EAF2FF !important; opacity:1 !important; visibility:visible !important;
}
div[data-testid="stTabs"] [role="tablist"] > button[role="tab"] p,
div[data-testid="stTabs"] [role="tablist"] > button[role="tab"] div {
  color:#EAF2FF !important; opacity:1 !important; text-align:center !important;
  font-size:.88rem !important; font-weight:800 !important; line-height:1.25 !important;
}
div[data-testid="stTabs"] [role="tablist"] > button[role="tab"][aria-selected="true"] {
  background:linear-gradient(145deg,#2563EB 0%,#06B6D4 100%) !important;
  border:1px solid #7DE3FF !important;
  box-shadow:0 0 22px rgba(34,211,238,.48),0 7px 18px rgba(0,0,0,.35) !important;
}
div[data-testid="stTabs"] [role="tablist"] > button[role="tab"][aria-selected="true"] p,
div[data-testid="stTabs"] [role="tablist"] > button[role="tab"][aria-selected="true"] div {color:#FFFFFF !important;}
div[data-testid="stTabs"] [data-baseweb="tab-panel"] {visibility:visible !important; opacity:1 !important;}
@media (max-width:640px) {
  div[data-testid="stTabs"] [role="tablist"] {grid-template-columns:repeat(3,minmax(0,1fr)) !important; gap:8px !important;}
  div[data-testid="stTabs"] [role="tablist"] > button[role="tab"] {min-height:82px !important; padding:9px 3px !important;}
  div[data-testid="stTabs"] [role="tablist"] > button[role="tab"] p {font-size:.76rem !important;}
}
/* Below 45 light table cells must always use dark readable text */
.b45w table, .b45w th, .b45w td, .b45w th *, .b45w td * {
  color:#0F172A !important; opacity:1 !important; visibility:visible !important;
}
.b45w .sm {color:#334155 !important; opacity:1 !important;}
</style>
""", unsafe_allow_html=True)


def _full_number_axes(fig):
    """বড় সংখ্যার অক্ষে 80M/6M-এর বদলে পূর্ণ সংখ্যা (15,00,000), আর হোভারেও পূর্ণ সংখ্যা।"""
    try:
        vals, stacked = [], fig.layout.barmode == "stack"
        horiz = False
        for tr in fig.data:
            if tr.type not in ("bar", "scatter"):
                return
            v = tr.x if getattr(tr, "orientation", None) == "h" else tr.y
            horiz = horiz or getattr(tr, "orientation", None) == "h"
            if v is None or len(v) == 0 or isinstance(v[0], str):
                return
            vals.append([float(a) if a is not None and not pd.isna(a) else 0.0 for a in v])
        if not vals:
            return
        if stacked:
            mx = max(sum(c) for c in zip(*vals)) if len({len(v) for v in vals}) == 1 else max(max(v) for v in vals)
        else:
            mx = max(max(v) for v in vals)
        if mx < 10000:  # ঘণ্টা, শতাংশ ইত্যাদি ছোট সংখ্যায় হাত দেওয়া হবে না
            return
        raw = mx / 4
        mag = 10 ** math.floor(math.log10(raw))
        step = next(m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw)
        ticks = [step * i for i in range(int(mx // step) + 2)]
        upd = fig.update_xaxes if horiz else fig.update_yaxes
        upd(tickvals=ticks, ticktext=[fmt_full(t) for t in ticks])
        for tr in fig.data:
            if getattr(tr, "customdata", None) is None:
                v = tr.x if getattr(tr, "orientation", None) == "h" else tr.y
                tr.customdata = [fmt_full(a) for a in v]
                lab = "%{y}" if horiz else "%{x}"
                tr.hovertemplate = lab + "<br>%{fullData.name}: %{customdata}<extra></extra>"
    except Exception:  # noqa: BLE001
        return


def style(fig, h=370):
    fig.update_layout(height=h, margin=dict(l=10, r=10, t=48, b=10), paper_bgcolor="rgba(0,0,0,0)",
                      plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#D6E2F7", size=12), colorway=PALETTE,
                      legend=dict(orientation="h", y=-0.2, x=0), title_font=dict(size=16, color="#FFFFFF"))
    fig.update_xaxes(gridcolor="rgba(120,160,230,.16)", zeroline=False, linecolor="rgba(120,160,230,.35)",
                     automargin=True)
    fig.update_yaxes(gridcolor="rgba(120,160,230,.16)", zeroline=False, linecolor="rgba(120,160,230,.35)",
                     automargin=True)
    fig.update_layout(bargap=0.3)
    _full_number_axes(fig)
    for tr in fig.data:  # "2026-11" বা "2026-W45" লেখাকে তারিখ ভেবে ভুল করা ঠেকায়
        x = getattr(tr, "x", None)
        if x is not None and len(x) and isinstance(x[0], str) and re.match(r"^\d{4}-(W?\d{2})$", x[0]):
            fig.update_xaxes(type="category")
            break
    return fig


def show(fig, h=370):
    edit = st.session_state.get("chart_edit", False)
    if edit:  # জুম/মুভ/ডাউনলোড চালু
        cfg = {"displayModeBar": True, "scrollZoom": False, "displaylogo": False, "doubleClick": "reset"}
    else:  # লক: স্ক্রল করলে চার্ট নড়বে না
        cfg = {"staticPlot": True}
    st.plotly_chart(style(fig, h), theme=None, config=cfg)


def fmt(n):
    if n is None or pd.isna(n):
        return "-"
    n = float(n)
    if abs(n) >= 1e6:
        return f"{n / 1e6:.2f}M"
    if abs(n) >= 1e4:
        return f"{n / 1e3:.1f}K"
    return f"{n:,.0f}"


def fmt_full(n):
    """পুরো সংখ্যা, বাংলাদেশি/ভারতীয় কমা-সহ: 1520000 → 15,20,000; 15200000 → 1,52,00,000।"""
    if n is None or pd.isna(n):
        return "-"
    n = int(round(float(n)))
    s = str(abs(n))
    if len(s) > 3:
        s = re.sub(r"(\d)(?=(\d\d)+$)", r"\1,", s[:-3]) + "," + s[-3:]
    return ("-" if n < 0 else "") + s


def kpi(col, label, value, sub="", g=0):
    col.markdown(f'<div class="kpi" style="--ac:{ACCENTS[g % 4]}"><div class="kpi-l">{label}</div>'
                 f'<div class="kpi-v">{value}</div><div class="kpi-s">{sub}</div></div>',
                 unsafe_allow_html=True)


def sec_title(t):
    st.markdown(f'<div class="sec">{t}</div>', unsafe_allow_html=True)


def hero(sub, chips=()):
    ch = "".join(f'<span class="chip">{c}</span>' for c in chips)
    st.markdown(f'<div class="hero"><div class="hero-t">🏭 BSU Production Tracker</div>'
                f'<div class="hero-s">{sub}</div><div class="chips">{ch}</div></div>',
                unsafe_allow_html=True)


# =====================================================================
# GitHub helper (লগইনের ইউজার তালিকাও এখানে সেভ হয়)
# =====================================================================
def gh_ready():
    return bool(GH and GH.get("token") and GH.get("repo"))


def gh_put(path, data, message):
    url = f"https://api.github.com/repos/{GH['repo']}/contents/{quote(path)}"
    branch = GH.get("branch", "main")
    hdr = {"Authorization": f"Bearer {GH['token']}", "Accept": "application/vnd.github+json"}
    old = requests.get(url, headers=hdr, params={"ref": branch}, timeout=30)
    body = {"message": message, "content": base64.b64encode(data).decode(), "branch": branch}
    if old.status_code == 200:
        body["sha"] = old.json()["sha"]
    r = requests.put(url, headers=hdr, json=body, timeout=90)
    if r.status_code >= 300:
        raise RuntimeError(f"GitHub {r.status_code}: {r.json().get('message', '')}")
    return r.json().get("commit", {})



def gh_get(path):
    """GitHub থেকে ফাইলের আসল কনটেন্ট (ডিপ্লয়ের অপেক্ষা ছাড়াই)। ফাইল না থাকলে None।"""
    url = f"https://api.github.com/repos/{GH['repo']}/contents/{quote(path)}"
    hdr = {"Authorization": f"Bearer {GH['token']}", "Accept": "application/vnd.github+json"}
    r = requests.get(url, headers=hdr, params={"ref": GH.get("branch", "main")}, timeout=30)
    if r.status_code == 404:
        return None
    if r.status_code >= 300:
        raise RuntimeError(f"GitHub {r.status_code}: {r.json().get('message', '')}")
    return base64.b64decode(r.json()["content"])


# =====================================================================
# Login: Secrets-এর admin/viewer + নিজে খোলা অ্যাকাউন্ট (Admin অনুমোদন দিলে চালু)
# =====================================================================
def get_secret(section):
    try:
        return dict(st.secrets[section])
    except Exception:  # noqa: BLE001
        return None


ADMIN, VIEWER, GH = get_secret("admin"), get_secret("viewer"), get_secret("github")
LOGIN_ON = bool(ADMIN or VIEWER)
USERS_FILE = "data/users.json"
USER_RE = re.compile(r"^[a-z0-9_.\-]{3,30}$")
MIN_PW = 6


def same(a, b):
    return hmac.compare_digest(str(a).encode(), str(b).encode())


def try_login(u, p):
    for role, acc in (("admin", ADMIN), ("viewer", VIEWER)):
        if acc and acc.get("password") and same(u.strip(), acc.get("username", "")) and same(p, acc["password"]):
            return role
    return None


def hash_pw(pw, salt=None):
    salt = salt or os.urandom(16).hex()
    dk = hashlib.pbkdf2_hmac("sha256", pw.encode(), bytes.fromhex(salt), 200_000).hex()
    return f"{salt}${dk}"


def check_pw(pw, stored):
    try:
        salt, dk = stored.split("$")
    except ValueError:
        return False
    return same(hash_pw(pw, salt).split("$")[1], dk)


def load_users():
    raw = gh_get(USERS_FILE)
    return json.loads(raw.decode("utf-8")) if raw else {}


@st.cache_data(ttl=15, show_spinner=False)
def load_users_cached():
    return load_users()


def save_users(users, msg="Update users"):
    gh_put(USERS_FILE, json.dumps(users, ensure_ascii=False, indent=1).encode("utf-8"), msg)
    load_users_cached.clear()


def reserved_names():
    return {str(a.get("username", "")).strip().lower() for a in (ADMIN, VIEWER) if a}


def do_login(u, p):
    """(role, username, error) ফেরত দেয়।"""
    r = try_login(u, p)
    if r:
        return r, u.strip(), None
    bad = "Username বা Password ভুল।"
    if not gh_ready():
        return None, None, bad
    try:
        rec = load_users().get(u.strip().lower())
    except Exception as e:  # noqa: BLE001
        return None, None, f"এখন ইউজার তালিকা পড়া যাচ্ছে না: {e}"
    if not rec or not check_pw(p, rec.get("pw", "")):
        return None, None, bad
    if rec.get("status") == "pending":
        return None, None, "⏳ আপনার অ্যাকাউন্ট এখনো Admin-এর অনুমোদনের অপেক্ষায় আছে।"
    if rec.get("status") != "approved":
        return None, None, "❌ এই অ্যাকাউন্ট এখন বন্ধ আছে। Admin-এর সাথে যোগাযোগ করুন।"
    return "viewer", u.strip().lower(), "reg"


def do_signup(name, u, p, p2):
    u = u.strip().lower()
    if not name.strip():
        return "আপনার নাম/পদবি লিখুন, যাতে Admin চিনতে পারেন।"
    if not USER_RE.match(u):
        return "Username ৩-৩০ অক্ষরের হতে হবে: শুধু ইংরেজি ছোট অক্ষর, সংখ্যা, _ . -"
    if len(p) < MIN_PW:
        return f"Password কমপক্ষে {MIN_PW} অক্ষরের দিন।"
    if p != p2:
        return "দুইবার দেওয়া Password মিলছে না।"
    if u in reserved_names():
        return "এই Username নেওয়া যাবে না, অন্যটা দিন।"
    try:
        users = load_users()
        if u in users:
            return "এই Username আগে থেকেই আছে, অন্যটা দিন।"
        users[u] = {"name": name.strip(), "pw": hash_pw(p), "status": "pending",
                    "role": "viewer",
                    "created": datetime.now().isoformat(timespec="seconds")}
        save_users(users, f"Signup request: {u}")
    except Exception as e:  # noqa: BLE001
        return f"সেভ করা যায়নি: {e}"
    return None


if not LOGIN_ON:
    st.session_state.role = "admin"  # Secrets না দেওয়া পর্যন্ত সবার জন্য খোলা
if "role" not in st.session_state:
    hero("Primary &amp; Secondary Packaging · Daily Target · Batch Release")
    mid = st.columns([1, 2, 1])[1]
    with mid:
        tl, ts = st.tabs(["🔐 Login", "📝 নতুন অ্যাকাউন্ট খুলুন"])
        with tl:
            if st.session_state.get("fails", 0) >= 5:
                st.error("অনেকবার ভুল হয়েছে। পেজ রিফ্রেশ করে আবার চেষ্টা করুন।")
            else:
                with st.form("login"):
                    u = st.text_input("Username")
                    p = st.text_input("Password", type="password")
                    if st.form_submit_button("Login"):
                        r, who, kind = do_login(u, p)
                        if r:
                            st.session_state.role = r
                            st.session_state.username = who
                            st.session_state.owner = kind != "reg" and r == "admin"
                            if kind == "reg":
                                st.session_state.reg_user = who
                            st.session_state.fails = 0
                            st.rerun()
                        else:
                            if kind and "ভুল" in kind:
                                st.session_state.fails = st.session_state.get("fails", 0) + 1
                            st.error(kind)
        with ts:
            if not gh_ready():
                st.info("নতুন অ্যাকাউন্ট খোলার সুবিধা এখনো চালু নেই। Admin-এর সাথে যোগাযোগ করুন।")
            else:
                st.caption("ফর্ম পাঠালে Admin অনুমোদন দেওয়ার পর আপনি Login করতে পারবেন।")
                with st.form("signup", clear_on_submit=True):
                    nm = st.text_input("আপনার নাম ও পদবি")
                    ru = st.text_input("Username (ইংরেজি ছোট অক্ষর/সংখ্যা)")
                    rp = st.text_input(f"Password (কমপক্ষে {MIN_PW} অক্ষর)", type="password")
                    rp2 = st.text_input("Password আবার দিন", type="password")
                    st.caption("এই অ্যাকাউন্টে শুধু চার্ট ও ডেটা দেখা যাবে (Viewer)।")
                    if st.form_submit_button("অনুমোদনের জন্য পাঠান"):
                        err = do_signup(nm, ru, rp, rp2)
                        if err:
                            st.error(err)
                        else:
                            st.success("✅ আবেদন গেছে। Admin অনুমোদন দিলে এই Username-Password দিয়ে Login করুন।")
    st.stop()

is_admin = st.session_state.role == "admin"
is_owner = bool(st.session_state.get("owner")) or not LOGIN_ON

# নিজে খোলা অ্যাকাউন্ট মুছে দিলে বা বাতিল হলে চলতি সেশনও বন্ধ
if st.session_state.get("reg_user") and gh_ready():
    try:
        _rec = load_users_cached().get(st.session_state.reg_user)
    except Exception:  # noqa: BLE001
        _rec = {"status": "approved", "role": st.session_state.role}
    if not _rec or _rec.get("status") != "approved":
        for k_ in ("role", "username", "reg_user", "owner"):
            st.session_state.pop(k_, None)
        st.rerun()


# =====================================================================
# GitHub-এ স্থায়ীভাবে সেভ
# =====================================================================
def file_family(name):
    """একই ধরনের ফাইলের চাবি: নামের তারিখ (22_11_26), (1), copy বাদ দিয়ে বাকি অক্ষর।"""
    s = re.sub(r"\.[^.]+$", "", name).lower()
    if "export" in s and "order" in s:  # Export Order ফাইলের নাম তারিখ সহ বদলালেও একই ধরন
        return "exportorderstatus"
    if "below" in s and "45" in s:  # Below 45 Days ফাইলের নামের তারিখ (10-Dec-26) বদলালেও একই ধরন
        return "below45days"
    s = re.sub(r"\(\d+\)|[-_ ]copy", "", s)
    s = re.sub(r"\d{1,2}[_.\-/ ]\d{1,2}[_.\-/ ]\d{2,4}", "", s)
    return re.sub(r"[^a-z0-9\u0980-\u09ff]+", "", s)


def name_date(name):
    """ফাইলের নামের শেষ তারিখ (dd_mm_yy) — না থাকলে None।"""
    mn = re.findall(r"(\d{1,2})[_.\-\s]*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[_.\-'\s]*(\d{2,4})", name, re.I)
    if mn:  # 10-Dec-26 ধরনের তারিখ
        dd, mo, yy = mn[-1]
        try:
            return date(int(yy) + 2000 if int(yy) < 100 else int(yy),
                        ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"].index(mo.lower()) + 1,
                        int(dd))
        except ValueError:
            pass
    m = re.findall(r"(\d{1,2})[_.\-](\d{1,2})[_.\-](\d{2,4})", name)
    if not m:
        return None
    dd, mm, yy = (int(x) for x in m[-1])
    try:
        return date(yy + 2000 if yy < 100 else yy, mm, dd)
    except ValueError:
        return None


def pick_latest(repo_entries, upload_entries):
    """একই ধরনের একাধিক ফাইল থাকলে শুধু নতুনটা: সাইডবারের আপলোড > নামের তারিখ বেশি > নামের ক্রম।"""
    chosen = {}
    for n, d in sorted(repo_entries, key=lambda e: (name_date(e[0]) or date.min, e[0])):
        chosen[file_family(n)] = (n, d)
    for n, d in upload_entries:
        chosen[file_family(n)] = (n, d)
    return tuple(chosen.values())


def gh_replace_old(new_name):
    """নতুন ফাইল সেভের পর GitHub data ফোল্ডার থেকে একই ধরনের পুরনো ফাইল মুছে দেয়। মোছা ফাইলের নাম ফেরত দেয়।"""
    branch = GH.get("branch", "main")
    hdr = {"Authorization": f"Bearer {GH['token']}", "Accept": "application/vnd.github+json"}
    base = f"https://api.github.com/repos/{GH['repo']}/contents"
    r = requests.get(f"{base}/data", headers=hdr, params={"ref": branch}, timeout=30)
    if r.status_code != 200:
        return []
    fam, removed = file_family(new_name), []
    for it in r.json():
        n = it.get("name", "")
        if (it.get("type") != "file" or n == new_name or not n.lower().endswith(".xlsx")
                or n == MANUAL_FILE.name or file_family(n) != fam):
            continue
        d = requests.delete(f"{base}/{quote(it['path'])}", headers=hdr, timeout=60,
                            json={"message": f"Replace {n} with {new_name}", "sha": it["sha"], "branch": branch})
        if d.status_code < 300:
            removed.append(n)
    return removed


def gh_save_upload(name, data):
    """ফাইল GitHub-এ সেভ করে, সত্যিই সেখানে আছে কিনা যাচাই করে, তারপর একই ধরনের পুরনো ফাইল সরায়।"""
    commit = gh_put(f"data/{name}", data, f"Add {name}")
    if gh_get(f"data/{name}") is None:  # সেভ হয়েছে বলেছে অথচ ফাইল নেই — ভুল repo/branch হলে এখানে ধরা পড়বে
        raise RuntimeError(f"GitHub-এ ({GH['repo']} · {GH.get('branch', 'main')}) ফাইলটা খুঁজে পাওয়া গেল না")
    st.session_state.setdefault("commit_links", {})[name] = (commit.get("html_url", ""), (commit.get("sha") or "")[:7])
    try:
        return gh_replace_old(name)
    except Exception:  # noqa: BLE001
        return []


# =====================================================================
# সাইডবার ও ডেটা লোড
# =====================================================================
MANUAL_FILE = DATA_DIR / "manual_entries.xlsx"


def autosave_on():
    return gh_ready() and st.session_state.get("autosave", True)


def manual_bytes(df):
    mb, mx = io.BytesIO(), df.copy()
    mx["Date"] = pd.to_datetime(mx["Date"], errors="coerce").dt.date
    mx.to_excel(mb, sheet_name="Production", index=False)
    return mb.getvalue()


def save_manual_now():
    """হাতে দেওয়া এন্ট্রি বদলালেই নিজে থেকে GitHub-এ সেভ (অটো-সেভ চালু থাকলে)।"""
    if autosave_on():
        try:
            gh_put(f"data/{MANUAL_FILE.name}", manual_bytes(st.session_state.manual), "Update manual entries")
            st.session_state.flash = ("ok", "✅ এন্ট্রি নিজে থেকে সেভ হয়েছে। ১-২ মিনিটে সাইট আপডেট হবে।")
        except Exception as e:  # noqa: BLE001
            st.session_state.flash = ("err", f"সেভ হয়নি: {e}")


def save_mt():
    """মাসিক Target সেভ: GitHub থাকলে সেখানে, না থাকলে ডাউনলোডের ব্যবস্থা।"""
    data = json.dumps(st.session_state.mt_raw, ensure_ascii=False, indent=1).encode("utf-8")
    if autosave_on():
        try:
            gh_put(f"data/{MT_FILE.name}", data, "Update monthly targets")
            st.session_state.flash = ("ok", "✅ Target সেভ হয়েছে।")
        except Exception as e:  # noqa: BLE001
            st.session_state.flash = ("err", f"Target সেভ হয়নি: {e}")
    else:
        st.session_state.flash = ("ok", "Target বসানো হয়েছে (এই সেশনে)। স্থায়ী করতে 'Data' ট্যাব থেকে monthly_targets.json "
                                        "নামিয়ে GitHub-এর data ফোল্ডারে দিন।")
uploads = []
with st.sidebar:
    st.markdown("### 🏭 BSU Tracker")
    if LOGIN_ON:
        st.caption(f"👤 {st.session_state.get('username', '')} · " + ("Admin" if is_admin else "Viewer"))
        if st.button("Logout"):
            for k_ in ("role", "username", "reg_user", "owner"):
                st.session_state.pop(k_, None)
            st.rerun()
        if st.session_state.get("reg_user"):
            with st.expander("🔑 Password বদলান"):
                with st.form("chpw", clear_on_submit=True):
                    op = st.text_input("এখনকার Password", type="password")
                    np1 = st.text_input("নতুন Password", type="password")
                    np2 = st.text_input("নতুন Password আবার", type="password")
                    if st.form_submit_button("বদলান"):
                        try:
                            us = load_users()
                            me = us.get(st.session_state.reg_user)
                            if not me or not check_pw(op, me["pw"]):
                                st.error("এখনকার Password ভুল।")
                            elif len(np1) < MIN_PW or np1 != np2:
                                st.error(f"নতুন Password কমপক্ষে {MIN_PW} অক্ষর ও দুইবার একই হতে হবে।")
                            else:
                                me["pw"] = hash_pw(np1)
                                save_users(us, f"Password change: {st.session_state.reg_user}")
                                st.success("Password বদলে গেছে।")
                        except Exception as e:  # noqa: BLE001
                            st.error(str(e))
    else:
        st.warning("Login চালু নেই। Streamlit Secrets-এ admin/viewer দিলে চালু হবে।")
    if is_admin:
        st.markdown("#### 📁 ডেটা ফাইল")
        if gh_ready():
            st.checkbox("🔄 নিজে থেকে সেভ (GitHub)", value=True, key="autosave")
        uploads = st.file_uploader("Excel ফাইল (একাধিক দেওয়া যায়)", type=["xlsx"],
                                   accept_multiple_files=True)
        if uploads and autosave_on():
            saved = st.session_state.setdefault("saved_uploads", {})
            for up in uploads:
                if (up.name, up.size) not in saved:
                    try:
                        with st.spinner(f"{up.name} সেভ হচ্ছে..."):
                            saved[(up.name, up.size)] = gh_save_upload(up.name, up.getvalue())
                    except Exception as e:  # noqa: BLE001
                        st.error(f"{up.name}: {e}")
            if saved:
                st.caption("✅ সেভ হয়েছে: " + ", ".join(n for n, _ in saved))
                st.caption(f"📍 GitHub: {GH['repo']} · {GH.get('branch', 'main')} · data ফোল্ডার")
                for n_, (u_, h_) in st.session_state.get("commit_links", {}).items():
                    if u_:
                        st.markdown(f"[🔗 {n_} — commit {h_}]({u_})")
                for (n_, _), rem in saved.items():
                    if rem:
                        st.caption(f"♻️ {n_}: পুরনো ফাইলের জায়গায় বসেছে → " + ", ".join(rem))
        elif uploads:
            if gh_ready():
                if st.button("💾 স্থায়ীভাবে সেভ করুন"):
                    done, bad = [], []
                    for up in uploads:
                        try:
                            gh_save_upload(up.name, up.getvalue())
                            done.append(up.name)
                        except Exception as e:  # noqa: BLE001
                            bad.append(f"{up.name}: {e}")
                    if done:
                        st.success("সেভ হয়েছে। ১-২ মিনিটে সাইট নিজে আপডেট হবে।")
                    for b in bad:
                        st.error(b)
            else:
                st.caption("স্থায়ী করতে ফাইলগুলো GitHub-এর data ফোল্ডারে আপলোড করুন "
                           "(বা Secrets-এ github token দিন)।")

repo_paths = [p for p in sorted(DATA_DIR.iterdir())  # .xlsx আর .XLSX দুটোই পড়বে
              if p.suffix.lower() == ".xlsx" and not p.name.startswith("~$")
              and p.name != MANUAL_FILE.name] if DATA_DIR.exists() else []
if DEFAULT_FILE.exists():
    repo_paths.append(DEFAULT_FILE)

# GitHub main/data থেকে সরাসরি ফাইল পড়ে: Streamlit deployment পুরোনো local
# checkout-এ থাকলেও নতুন upload সঙ্গে সঙ্গে dashboard-এ পাওয়া যাবে।
github_data_entries = []
if gh_ready():
    try:
        _gh_url = f"https://api.github.com/repos/{GH['repo']}/contents/data"
        _gh_headers = {"Authorization": f"Bearer {GH['token']}",
                       "Accept": "application/vnd.github+json"}
        _gh_resp = requests.get(_gh_url, headers=_gh_headers,
                                params={"ref": GH.get("branch", "main")}, timeout=30)
        if _gh_resp.status_code >= 300:
            raise RuntimeError(f"GitHub data list error {_gh_resp.status_code}: {_gh_resp.text[:250]}")
        for _item in _gh_resp.json():
            _name = _item.get("name", "")
            if (_item.get("type") != "file" or not _name.lower().endswith(".xlsx")
                    or _name.startswith("~$") or _name == MANUAL_FILE.name):
                continue
            _download_url = _item.get("download_url")
            if _download_url:
                _file_resp = requests.get(_download_url, headers=_gh_headers, timeout=60)
                _file_resp.raise_for_status()
                github_data_entries.append((_name, _file_resp.content))
            else:
                _content = gh_get(f"data/{_name}")
                if _content:
                    github_data_entries.append((_name, _content))
    except Exception as _gh_data_error:  # noqa: BLE001
        st.sidebar.warning(f"GitHub data ফোল্ডার থেকে ফাইল পড়া যায়নি: {_gh_data_error}")

files = pick_latest(
    [(p.name, p.read_bytes()) for p in repo_paths] + github_data_entries,
    [(u.name, u.getvalue()) for u in uploads]
)

key = tuple((n, len(d)) for n, d in files)
if st.session_state.get("files_key") != key:
    st.session_state.data, st.session_state.errs = load_files(files)
    st.session_state.files_key = key
for e in st.session_state.get("errs", []):
    st.sidebar.warning(e)

if "manual" not in st.session_state:
    m = pd.DataFrame(columns=PROD_COLS)
    if MANUAL_FILE.exists():
        try:
            m = pd.read_excel(MANUAL_FILE, sheet_name="Production").reindex(columns=PROD_COLS)
        except Exception:  # noqa: BLE001
            pass
    st.session_state.manual = m

D = st.session_state.data


def sess_cache(name, key, fn):
    """ভারী হিসাব একবারই করে (ফাইল/ডেটা না বদলালে) — প্রতিটি ক্লিকে আবার নয়, তাই সাইট দ্রুত থাকে।"""
    store = st.session_state.setdefault("_sc", {})
    if name not in store or store[name][0] != key:
        store[name] = (key, fn())
    return store[name][1]


_man = st.session_state.manual
_prep_key = (st.session_state.files_key, len(_man), hash(_man.to_csv(index=False)) if len(_man) else 0)


def _prep_all():
    frames = [f for f in (D["prod"], _man) if len(f)]
    return (prep_prod(pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=PROD_COLS)),
            prep_tgt(D["tgt"]), prep_bat(D["bat"]))


_p, _t, _b = sess_cache("prep", _prep_key, _prep_all)
prod, tgt, bat = _p.copy(), _t.copy(), _b.copy()

if "mt_raw" not in st.session_state:
    raw = dict(DEFAULT_MONTHLY_TARGETS)
    try:
        if MT_FILE.exists():
            raw.update({str(k): int(v) for k, v in json.loads(MT_FILE.read_text("utf-8")).items()})
    except Exception:  # noqa: BLE001
        pass
    st.session_state.mt_raw = raw
MT = {k: v for k, v in st.session_state.mt_raw.items() if v and v > 0}  # মাস → মাসিক Target

def _span(df, label):
    if df.empty:
        return None
    return f"{label}: {df['Date'].min():%d %b %Y} – {df['Date'].max():%d %b %Y}"


hero("Primary &amp; Secondary Packaging · Daily Target vs Output · Batch Release",
     [c for c in (_span(prod, "📊 Production"), _span(tgt, "🎯 Target"), _span(bat, "📦 Batch"),
                  (f"⏳ Below 45: {D['b45']['As Of'].dropna().iloc[0]}"
                   if len(D.get("b45", [])) and D["b45"]["As Of"].notna().any() else None)) if c])
fl = st.session_state.pop("flash", None)
if fl:
    (st.success if fl[0] == "ok" else st.error)(fl[1])
st.toggle("🖱️ চার্ট জুম/মুভ চালু করুন (স্ক্রল করার সময় বন্ধ রাখুন)", key="chart_edit")
st.toggle("🎨 রঙিন টেবিল (বোল্ড হেডার)", value=True, key="color_tbl")
# ---------- নেভিগেশন বার (আইকন-কার্ড) ----------
NAV_HTML = r'''<style>
html,body{margin:0;padding:0;background:transparent;font-family:"Noto Sans Bengali","Segoe UI",system-ui,-apple-system,sans-serif;overflow:hidden}
#nav{display:none;grid-template-columns:repeat(auto-fit,minmax(128px,1fr));gap:12px;padding:8px 2px 12px}
.card{position:relative;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:9px;min-height:96px;padding:14px 8px;
  border-radius:18px;border:1px solid rgba(160,190,255,.28);cursor:pointer;color:#DCE7FA;font:inherit;font-weight:800;font-size:15.5px;line-height:1.2;
  background:linear-gradient(160deg,rgba(255,255,255,.10),rgba(255,255,255,.03));
  box-shadow:0 6px 16px rgba(0,0,0,.35),inset 0 1px 0 rgba(255,255,255,.10);transition:transform .15s,box-shadow .15s,background .15s}
.card:hover{transform:translateY(-2px);border-color:rgba(160,210,255,.75);background:linear-gradient(160deg,rgba(255,255,255,.18),rgba(255,255,255,.06))}
.card .ic{width:36px;height:36px;display:block}.card .ic svg{width:100%;height:100%;display:block}
.card .tx{text-align:center}
.card.on{color:#fff;border-color:#7DE3FF;background:linear-gradient(150deg,#2563EB 0%,#06B6D4 100%);
  box-shadow:0 0 24px rgba(34,211,238,.55),0 8px 20px rgba(0,0,0,.4),inset 0 1px 0 rgba(255,255,255,.35)}
.card.on::after{content:"";position:absolute;top:6px;left:50%;width:30px;height:4px;margin-left:-15px;border-radius:4px;background:#CFFAFE;box-shadow:0 0 10px #67E8F9}
@media (max-width:640px){#nav{grid-template-columns:repeat(3,1fr);gap:8px}.card{min-height:84px;padding:10px 4px;gap:6px;border-radius:14px;font-size:12.5px}
  .card .ic{width:28px;height:28px}}
</style>
<div id="nav"></div>
<script>
(function(){
  var LABELS=__LABELS__, BODIES=["<path d=\"M3 3v18h18\"/><path d=\"M18 17V9\"/><path d=\"M13 17V5\"/><path d=\"M8 17v-3\"/>", "<rect x=\"8\" y=\"2\" width=\"8\" height=\"4\" rx=\"1\"/><path d=\"M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2\"/><path d=\"M12 11h4M12 16h4M8 11h.01M8 16h.01\"/>", "<circle cx=\"12\" cy=\"12\" r=\"10\"/><circle cx=\"12\" cy=\"12\" r=\"6\"/><circle cx=\"12\" cy=\"12\" r=\"2\"/>", "<path d=\"m7.5 4.27 9 5.15\"/><path d=\"M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z\"/><path d=\"m3.3 7 8.7 5 8.7-5\"/><path d=\"M12 22V12\"/>", "<path d=\"M2 21c.6.5 1.2 1 2.5 1 2.5 0 2.5-2 5-2 1.3 0 1.9.5 2.5 1 .6.5 1.2 1 2.5 1 2.5 0 2.5-2 5-2 1.3 0 1.9.5 2.5 1\"/><path d=\"M19.38 20A11.6 11.6 0 0 0 21 14l-9-4-9 4c0 2.9.94 5.34 2.81 7.76\"/><path d=\"M19 13V7a2 2 0 0 0-2-2H7a2 2 0 0 0-2 2v6\"/><path d=\"M12 10v4M12 2v3\"/>", "<path d=\"M5 22h14\"/><path d=\"M5 2h14\"/><path d=\"M17 22v-4.172a2 2 0 0 0-.586-1.414L12 12l-4.414 4.414A2 2 0 0 0 7 17.828V22\"/><path d=\"M7 2v4.172a2 2 0 0 0 .586 1.414L12 12l4.414-4.414A2 2 0 0 0 17 6.172V2\"/>", "<path d=\"M5 12h14M12 5v14\"/>", "<ellipse cx=\"12\" cy=\"5\" rx=\"9\" ry=\"3\"/><path d=\"M3 5V19A9 3 0 0 0 21 19V5\"/><path d=\"M3 12A9 3 0 0 0 21 12\"/>", "<path d=\"M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2\"/><circle cx=\"9\" cy=\"7\" r=\"4\"/><path d=\"M22 21v-2a4 4 0 0 0-3-3.87\"/><path d=\"M16 3.13a4 4 0 0 1 0 7.75\"/>"], COLORS=["#38BDF8", "#F87171", "#FB7185", "#FBBF24", "#2DD4BF", "#A78BFA", "#4ADE80", "#FBBF24", "#A5B4FC"];
  var pdoc; try{ pdoc=window.parent.document; void pdoc.body; }catch(e){ return; }
  var nav=document.getElementById('nav'), cards=[], built=false, last=-1, lastH=0;
  function findList(){
    var lists=pdoc.querySelectorAll('[role="tablist"]');
    for(var i=0;i<lists.length;i++){
      var b=lists[i].querySelectorAll('button[role="tab"]');
      if(b.length===LABELS.length && (b[0].textContent||'').trim().indexOf(LABELS[0])===0) return lists[i];
    }
    return null;
  }
  function svg(i,sel){
    var col=sel?'#FFFFFF':COLORS[i%COLORS.length];
    return '<svg viewBox="0 0 24 24" fill="none" stroke="'+col+'" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'+BODIES[i%BODIES.length]+'</svg>';
  }
  function setActive(a){ cards.forEach(function(c,i){ var on=(i===a); c.classList.toggle('on',on); c.querySelector('.ic').innerHTML=svg(i,on); }); }
  function build(){
    LABELS.forEach(function(l,i){
      var c=document.createElement('button'); c.type='button'; c.className='card';
      c.innerHTML='<span class="ic"></span><span class="tx"></span>';
      c.querySelector('.tx').textContent=l; c.querySelector('.ic').innerHTML=svg(i,false);
      c.addEventListener('click',function(){
        var list=findList(); if(!list) return;
        var bs=list.querySelectorAll('button[role="tab"]'); if(bs[i]) bs[i].click(); last=i; setActive(i);
      });
      nav.appendChild(c); cards.push(c);
    });
    nav.style.display='grid';
  }
  function hideNative(list){
    if(!pdoc.getElementById('bsu-nav-style')){
      var st=pdoc.createElement('style'); st.id='bsu-nav-style';
      st.textContent='[data-bsu-nav="1"]{position:absolute!important;width:1px!important;height:1px!important;overflow:hidden!important;opacity:0!important;pointer-events:none!important;margin:0!important;padding:0!important;border:0!important}';
      pdoc.head.appendChild(st);
    }
    list.setAttribute('data-bsu-nav','1');
  }
  function tick(){
    var list=findList(); if(!list) return;
    hideNative(list);
    if(!built){ build(); built=true; }
    var bs=list.querySelectorAll('button[role="tab"]'), a=-1;
    for(var i=0;i<bs.length;i++){ if(bs[i].getAttribute('aria-selected')==='true'){ a=i; break; } }
    if(a>=0 && a!==last){ last=a; setActive(a); }
    var h=nav.offsetHeight+4;
    if(h!==lastH){ lastH=h; try{ window.frameElement.style.height=h+'px'; }catch(e){} }
  }
  setInterval(tick,400); tick();
})();
</script>'''


def nav_bar(labels):
    """ট্যাবের ওপরে আইকন-কার্ড বার। কার্ডে চাপলে আসল ট্যাব নিজে চাপা হয়। কিছু ব্যর্থ হলে আসল ট্যাবই (CSS-সাজানো) থাকে।"""
    try:
        import streamlit.components.v1 as components
        components.html(NAV_HTML.replace("__LABELS__", json.dumps(labels, ensure_ascii=False)), height=1)
    except Exception:  # noqa: BLE001
        pass


labels = ["Production", "Daily Report", "Target vs Output", "Batch Release", "Export Order", "Below 45 Days"]
_pend_n = 0
if is_admin:
    if gh_ready():
        try:
            _pend_n = sum(1 for v in load_users_cached().values() if v.get("status") == "pending")
        except Exception:  # noqa: BLE001
            _pend_n = 0
    labels += ["নতুন এন্ট্রি", "ডেটা", "ইউজার" + (f" 🔴{_pend_n}" if _pend_n else "")]
tabs = st.tabs(labels)
t1, t_dr, t2, t3, t_ex, t_b45 = tabs[0], tabs[1], tabs[2], tabs[3], tabs[4], tabs[5]

# =====================================================================
# Production
# =====================================================================
with t1:
    if prod.empty:
        st.info("এখনো কোনো ডেটা নেই। Admin হিসেবে Primary/Secondary Excel ফাইল আপলোড করুন।")
    else:
        sel = st.radio("ধাপ", ["সব", "Primary", "Secondary"], horizontal=True)
        base = prod if sel == "সব" else prod[prod["Stage"] == sel]
        if sel == "সব":
            st.caption("⚠️ 'সব' দিলে Primary + Secondary Output যোগ হয়: একই প্রোডাক্ট দুই ধাপে গোনা হয়ে মোট অনেক "
                       "বেশি দেখাতে পারে। কারখানার প্রকৃত মোট Output দেখতে একটা ধাপ বেছে নিন।")
        months = sorted(base["Month"].unique())
        pick = st.selectbox("মাস", ["সব মাস"] + months, index=len(months))
        view = base if pick == "সব মাস" else base[base["Month"] == pick]

        ach = achievement(view)
        hrs = view["Hours"].sum()
        k = st.columns(4)
        kpi(k[0], "মোট Output", fmt_full(view["Output"].sum()), f"{len(view)} এন্ট্রি", 0)
        kpi(k[1], "চলার সময়", f"{hrs:,.0f} ঘণ্টা", f"{view['Date'].nunique()} দিন", 1)
        kpi(k[2], "Achievement", f"{ach:.1f}%" if ach is not None else "-", f"{sel} · {pick}", 2)
        kpi(k[3], "Output / ঘণ্টা", fmt_full(view["Output"].sum() / hrs) if hrs > 0 else "-", "গড়", 3)

        sec_title("মাসিক Output ও চলার সময়")
        mo = base.groupby(["Month", "Stage"], as_index=False).agg(Output=("Output", "sum"), Hours=("Hours", "sum"))
        c1, c2 = st.columns(2)
        with c1:
            show(px.bar(mo, x="Month", y="Output", color="Stage", barmode="group",
                        color_discrete_map=STAGE_COL, title="মাসিক Output"))
        with c2:
            show(px.bar(mo, x="Month", y="Hours", color="Stage", barmode="group",
                        color_discrete_map=STAGE_COL, title="মাসিক চলার সময় (ঘণ্টা)"))

        sec_title("দৈনিক Output")
        dly = view.groupby(["Date", "Stage"], as_index=False)["Output"].sum()
        show(px.line(dly, x="Date", y="Output", color="Stage", markers=True,
                     color_discrete_map=STAGE_COL, title="দৈনিক Output"))

        sec_title("সাপ্তাহিক Achievement")
        wk = summarize(view, ["Week", "Stage"]).reset_index()
        c1, c2 = st.columns(2)
        with c1:
            show(px.bar(wk, x="Week", y="Output", color="Stage", barmode="group",
                        color_discrete_map=STAGE_COL, title="সাপ্তাহিক Output"))
        with c2:
            show(px.line(wk, x="Week", y="Achievement %", color="Stage", markers=True,
                         color_discrete_map=STAGE_COL, title="সাপ্তাহিক Achievement %"))
        cdf(wk, column_config=ACH_CFG, hide_index=True)

        sec_title("Line / Machine ও Shift")
        ln = summarize(view, ["Stage", "Line"]).reset_index().sort_values("Output")
        c1, c2 = st.columns([3, 2])
        with c1:
            show(px.bar(ln, x="Output", y="Line", color="Stage", orientation="h",
                        color_discrete_map=STAGE_COL, title="Line অনুযায়ী Output"), 420)
        with c2:
            sh = view.groupby("Shift", as_index=False)["Output"].sum()
            show(px.pie(sh, names="Shift", values="Output", hole=0.55,
                        color_discrete_sequence=PALETTE, title="Shift অনুযায়ী Output"), 420)
        cdf(ln.sort_values("Output", ascending=False), column_config=ACH_CFG, hide_index=True)

        sec_title("Product অনুযায়ী")
        pr = summarize(view, "Product Name").sort_values("Output", ascending=False)
        top = pr.head(10).reset_index().sort_values("Output")
        fig = px.bar(top, x="Output", y="Product Name", orientation="h", title="Top 10 Product",
                     color="Output", color_continuous_scale=["#9CCBF5", "#3B82F6", "#0B3C6F"])
        fig.update_coloraxes(showscale=False)
        show(fig, 420)
        cdf(pr, column_config=ACH_CFG)

# =====================================================================
# Daily Report: Batch, Start/End, Product-Batch, Line ফিল্টার
# =====================================================================
with t_dr:
    if prod.empty:
        st.info("এখনো কোনো Production ডেটা নেই।")
    else:
        c1, c2 = st.columns(2)
        f_stage = c1.radio("ধাপ", ["সব", "Primary", "Secondary"], horizontal=True, key="dr_stage")
        pb = prod if f_stage == "সব" else prod[prod["Stage"] == f_stage]
        mlist = sorted(pb["Month"].unique())
        f_month = c2.selectbox("মাস", ["সব মাস"] + mlist, index=len(mlist), key="dr_month")
        pm = pb if f_month == "সব মাস" else pb[pb["Month"] == f_month]
        c3, c4 = st.columns(2)
        f_day = c3.selectbox("দিন", ["সব দিন"] + sorted(pm["Date"].dt.date.unique()), key="dr_day", format_func=fmt_day)
        f_line = c4.selectbox("Line / Machine", ["সব Line"] + sorted(pm["Line"].unique()), key="dr_line")
        q = st.text_input("🔍 Product বা Batch No খুঁজুন", key="dr_q")

        v = pm
        if f_day != "সব দিন":
            v = v[v["Date"].dt.date == f_day]
        if q.strip():
            ql = q.strip().lower()
            v = v[v["Product Name"].str.lower().str.contains(ql, regex=False)
                  | v["Batch No"].str.lower().str.contains(ql, regex=False)]
        v_all_lines = v  # সব Line মিলিয়ে (Line ফিল্টারের আগে) — % হিসাবের জন্য
        if f_line != "সব Line":
            v = v[v["Line"] == f_line]

        if v.empty:
            st.warning("এই ফিল্টারে কিছু পাওয়া যায়নি।")
        else:
            _line_sel = f_line != "সব Line"
            k = st.columns(4)
            kpi(k[0], "রান / এন্ট্রি", f"{len(v):,}", f"{v['Date'].nunique()} দিন", 0)
            kpi(k[1], "Batch সংখ্যা", f"{nb(v['Batch No'])}", "আলাদা Batch No", 1)
            kpi(k[2], "Product", f"{v['Product Name'].nunique()}", "আলাদা Product", 2)
            kpi(k[3], "মোট Output", fmt_full(v["Output"].sum()), f"{v['Hours'].sum():,.1f} ঘণ্টা", 3)
            if _line_sel:
                # Primary ও Secondary — প্রতিটির নিজের মোট Output-এর মধ্যে এই Line-এর %
                _stages = [s_ for s_ in ("Primary", "Secondary") if s_ in set(v["Stage"])]
                _stages += [s_ for s_ in sorted(set(v["Stage"])) if s_ not in _stages]
                kp = st.columns(max(len(_stages), 2))
                for _i, _stg in enumerate(_stages):
                    _out = v.loc[v["Stage"] == _stg, "Output"].sum()
                    _tot = v_all_lines.loc[v_all_lines["Stage"] == _stg, "Output"].sum()
                    _pct = (_out / _tot * 100) if _tot > 0 else 0
                    kpi(kp[_i], f"{_stg} · Line {f_line}", f"{_pct:.1f}%",
                        f"{_stg} মোট {fmt_full(_tot)}-এর মধ্যে {fmt_full(_out)}", 1 if _stg == "Primary" else 2)

            # OEE (Quality ছাড়া) — Stage অনুযায়ী; Line/দিন বাছলে সেই Line/দিনেরটা
            _ref = sess_cache("ref", _prep_key, lambda: build_ref_speed(prod))
            _mode_lbl = st.radio("OEE-র Performance যেভাবে হিসাব হবে",
                                 ["সেরা বাস্তব গতি (ডেটা থেকে)", "Excel-এর Std Capacity"],
                                 horizontal=True, key="oee_mode")
            _mode = "std" if _mode_lbl.startswith("Excel") else "best"
            _os = [s_ for s_ in ("Primary", "Secondary") if s_ in set(v["Stage"])]
            _os += [s_ for s_ in sorted(set(v["Stage"])) if s_ not in _os]
            if _os:
                ko = st.columns(max(len(_os), 2))
                for _i, _stg in enumerate(_os):
                    _oee, _av, _pf = oee_calc(v[v["Stage"] == _stg], _ref, _mode)
                    _lab = f"OEE · {_stg}" + (f" · Line {f_line}" if _line_sel else "")
                    if _oee is None:
                        kpi(ko[_i], _lab, "-", "গতি/সময়ের তথ্য যথেষ্ট নেই", 3)
                    else:
                        kpi(ko[_i], _lab, f"{_oee:.1f}%",
                            f"Availability {_av:.1f}% × Performance {_pf:.1f}%", 0 if _stg == "Primary" else 3)
                st.caption("OEE = Availability × Performance (Quality/reject বাদ)। Planned সময় = প্রতি শিফট ১২ ঘণ্টা। "
                           + ("Performance = Output ÷ (ওই Product-এর সেরা বাস্তব গতি × Hours)।" if _mode == "best"
                            else "Performance = Output ÷ Expected (Excel-এর Actual Capacity, না থাকলে Std Capacity × Hours)।"))
                with st.expander("🔍 OEE হিসাব যাচাই করুন (Performance কম কেন)"):
                    _d = v[["Date", "Stage", "Line", "Shift", "Product Name", "Hours", "Output",
                            "Std Capacity", "Actual Capacity"]].copy()
                    if _mode == "std":
                        _d["Expected"] = _d["Actual Capacity"].where(_d["Actual Capacity"] > 0,
                                                                      _d["Std Capacity"] * _d["Hours"]).round(0)
                        st.caption("Expected = Actual Capacity (না থাকলে Std Capacity × Hours)। Perf % = Output ÷ Expected।")
                    else:
                        _d["সেরা গতি/ঘণ্টা"] = ideal_rate(_d, _ref).round(0)
                        _d["Expected"] = (_d["সেরা গতি/ঘণ্টা"] * _d["Hours"]).round(0)
                        st.caption("সেরা গতি = ওই Line+Product-এর ২+ ঘণ্টার run গুলোর ঘণ্টাপ্রতি Output-এর ৯০তম পার্সেন্টাইল "
                                   "(কমপক্ষে ৩টা run লাগে, না থাকলে Product-ভিত্তিক)। Perf % = Output ÷ Expected।")
                    _d["Perf %"] = (_d["Output"] / _d["Expected"] * 100).where(_d["Expected"] > 0).round(1)
                    _d["Date"] = _d["Date"].dt.strftime("%d %b %Y")
                    st.dataframe(_d.sort_values("Perf %", na_position="last"), use_container_width=True,
                                 hide_index=True, height=320)

            sec_title("দৈনিক রিপোর্ট (Batch, Start ও End সময়সহ)")
            rt = run_table(v)
            cdf(rt, hide_index=True)
            st.download_button("⬇️ এই রিপোর্ট CSV", csv_bytes(rt), "daily_report.csv", mime="text/csv")

            sec_title("Product অনুযায়ী: কয়টা Batch, কোন কোন Batch No")
            ps = v.groupby("Product Name").agg(
                Batches=("Batch No", nb), Runs=("Batch No", "size"), Output=("Output", "sum"),
                Hours=("Hours", "sum"), Lines=("Line", join_set), Batch_Numbers=("Batch No", join_set)
            ).reset_index().rename(columns={"Batch_Numbers": "Batch Numbers"})
            ps["Output"] = ps["Output"].round(0).astype("int64")
            ps["Hours"] = ps["Hours"].round(1)
            cdf(ps.sort_values("Output", ascending=False), hide_index=True)

            sec_title("একটা Product বেছে বিস্তারিত দেখুন")
            psel = st.selectbox("Product", ["—"] + sorted(v["Product Name"].unique()), key="dr_prod")
            if psel != "—":
                pv = v[v["Product Name"] == psel]
                bt = pv.groupby("Batch No").agg(
                    Dates=("Date", lambda s: ", ".join(sorted({d.strftime("%d %b") for d in s}))),
                    Lines=("Line", join_set), Runs=("Output", "size"),
                    Output=("Output", "sum"), Hours=("Hours", "sum")).reset_index()
                bt["Output"] = bt["Output"].round(0).astype("int64")
                bt["Hours"] = bt["Hours"].round(1)
                st.caption(f"{psel}: মোট {nb(pv['Batch No'])}টা Batch")
                cdf(bt, hide_index=True)

            sec_title("Line অনুযায়ী কোন কোন Product হয়েছে")
            lp = v.groupby(["Stage", "Line", "Product Name"]).agg(
                Batches=("Batch No", nb), Output=("Output", "sum"), Hours=("Hours", "sum")).reset_index()
            lp["Output"] = lp["Output"].round(0).astype("int64")
            lp["Hours"] = lp["Hours"].round(1)
            cdf(lp.sort_values(["Stage", "Line", "Output"], ascending=[True, True, False]), hide_index=True)

# =====================================================================
# Target vs Output
# =====================================================================
with t2:
    if tgt.empty:
        st.info("Daily output reporting ফাইলটা (Daily Target Output Achievement শিটসহ) আপলোড করুন।")
    else:
        valid = tgt[tgt["Daily Target"].notna() & tgt["Daily Output"].notna()]

        # ---------- মাস বেছে নিন: নিচের সব KPI এই মাসের ----------
        all_m = sorted(set(tgt["Month"]) | set(MT))
        last_m = sorted(tgt["Month"].unique())[-1]
        tm = st.selectbox("মাস", all_m, index=all_m.index(last_m), key="tm")
        dd = tgt[tgt["Month"] == tm]
        mv = valid[valid["Month"] == tm]
        out_m = float(dd["Daily Output"].sum())          # এই মাসের মোট Output (সব দিন, Target না থাকা দিনসহ)
        mt_val = MT.get(tm)                              # মাসিক Target (সেট করা)
        day_t = float(mv["Daily Target"].sum())          # দৈনিক Target-এর যোগফল (বিকল্প)
        used_t = mt_val or day_t or None
        ach_m = out_m / used_t * 100 if used_t else None

        sec_title(f"{tm} · মাসিক Target বনাম Output")
        k = st.columns(4)
        kpi(k[0], "মোট Output", fmt_full(out_m), f"{dd['Daily Output'].gt(0).sum()} দিনে", 0)
        if mt_val:
            kpi(k[1], "মাসিক Target", fmt_full(mt_val), "সেট করা Target", 1)
        else:
            kpi(k[1], "Target", fmt_full(day_t) if day_t else "-",
                "দৈনিক Target-এর যোগফল (মাসিক Target সেট নেই)" if day_t else "নিচে থেকে Target সেট করুন", 1)
        kpi(k[2], "Achievement", f"{ach_m:.1f}%" if ach_m is not None else "-", "Output ÷ Target", 2)
        if used_t:
            kpi(k[3], "বাকি" if out_m < used_t else "Target ছাড়িয়েছে",
                fmt_full(abs(used_t - out_m)), "Target পূরণে লাগবে" if out_m < used_t else "অতিরিক্ত Output", 3)
        else:
            kpi(k[3], "বাকি", "-", "", 3)
        if ach_m is not None:
            st.progress(min(max(ach_m / 100, 0.0), 1.0))

        worked = dd[dd["Daily Output"].fillna(0) > 0]
        if used_t and len(worked):
            n_work = len(worked)
            avg_d = out_m / n_work
            last_d = worked["Date"].max()
            m_end = pd.Period(tm, freq="M").end_time.normalize()
            rem_days = sum(1 for d in pd.date_range(last_d + pd.Timedelta(days=1), m_end) if d.weekday() != 4)
            need = max(used_t - out_m, 0)
            proj = out_m + avg_d * rem_days
            k2 = st.columns(4)
            kpi(k2[0], "দিনপ্রতি গড় Output", fmt_full(avg_d), f"{n_work} কর্মদিবসের গড়", 0)
            kpi(k2[1], "বাকি কর্মদিবস", f"{rem_days}", f"{last_d:%d %b}-এর পর, শুক্রবার বাদ", 1)
            kpi(k2[2], "দিনে লাগবে", fmt_full(need / rem_days) if rem_days and need > 0 else "-",
                "Target ধরতে বাকি দিনগুলোতে" if need > 0 else "Target পূরণ হয়েছে", 2)
            kpi(k2[3], "এই গতিতে মাস শেষে", fmt_full(proj), f"Target-এর {proj / used_t * 100:.1f}%", 3)

        if is_admin:
            with st.expander("🎯 মাসিক Target সেট / পরিবর্তন"):
                c1, c2 = st.columns(2)
                m_in = c1.text_input("মাস (YYYY-MM)", value=tm, key=f"mt_month_{tm}")
                v_in = c2.text_input("Target (কমা দিয়ে লিখলেও চলবে, যেমন 1,78,30,000)",
                                     value=fmt_full(mt_val) if mt_val else "", key=f"mt_val_{tm}")
                if st.button("💾 Target সেভ করুন"):
                    if not re.match(r"^\d{4}-(0[1-9]|1[0-2])$", m_in.strip()):
                        st.error("মাস লিখুন এভাবে: 2026-11")
                    else:
                        digits = re.sub(r"\D", "", v_in)
                        st.session_state.mt_raw[m_in.strip()] = int(digits) if digits else 0  # ফাঁকা = Target মুছে ফেলা
                        save_mt()
                        st.rerun()

        # ---------- সব মাসের তুলনা ----------
        mon = tgt.groupby("Month").agg(**{"Total Output": ("Daily Output", "sum")})
        vm = valid.groupby("Month").agg(**{"Daily Target Sum": ("Daily Target", "sum"),
                                           "Output on Target Days": ("Daily Output", "sum")})
        mon = mon.join(vm, how="left").reset_index()
        mon["Monthly Target"] = mon["Month"].map(MT)
        has_mt = mon["Monthly Target"].notna()
        mon["Target"] = mon["Monthly Target"].where(has_mt, mon["Daily Target Sum"])
        mon["Output"] = mon["Total Output"].where(has_mt, mon["Output on Target Days"])
        mon["Achievement %"] = (mon["Output"] / mon["Target"] * 100).where(mon["Target"] > 0).round(1)
        mon["Basis"] = has_mt.map({True: "মাসিক Target", False: "দৈনিক Target-এর যোগফল"})

        sec_title("মাসিক Target বনাম Output (সব মাস)")
        c1, c2 = st.columns(2)
        with c1:
            f1 = go.Figure()
            f1.add_bar(x=mon["Month"], y=mon["Target"], name="Target", marker_color="#6B7FA3")
            f1.add_bar(x=mon["Month"], y=mon["Output"], name="Output", marker_color="#3B82F6")
            f1.update_layout(barmode="group", title="Target vs Output")
            show(f1)
        with c2:
            f2 = px.bar(mon, x="Month", y="Achievement %", text="Achievement %", title="মাসিক Achievement %",
                        color="Achievement %", color_continuous_scale=["#FB7185", "#FFB020", "#34D399"],
                        range_color=[0, 100])
            f2.update_coloraxes(showscale=False)
            show(f2)
        mshow = mon[["Month", "Total Output", "Monthly Target", "Daily Target Sum", "Achievement %", "Basis"]].copy()
        for c_ in ("Total Output", "Monthly Target", "Daily Target Sum"):
            mshow[c_] = mshow[c_].map(fmt_full)
        cdf(mshow, column_config=ACH_CFG, hide_index=True)
        st.caption("মাসিক Target সেট থাকলে Achievement = মাসের মোট Output ÷ মাসিক Target (শুক্রবারের Output-সহ)। "
                   "সেট না থাকলে শুধু Target দেওয়া দিনগুলোর Output ÷ দৈনিক Target-এর যোগফল।")

        # ---------- দৈনিক বিশ্লেষণ ----------
        sec_title("দৈনিক বিশ্লেষণ")
        c1, c2 = st.columns([3, 2])
        with c1:
            f3 = go.Figure()
            f3.add_bar(x=dd["Date"], y=dd["Daily Output"], name="Output", marker_color="#3B82F6")
            f3.add_scatter(x=dd["Date"], y=dd["Daily Target"], name="Target", mode="lines",
                           connectgaps=True, line=dict(color="#FFB020", width=3, dash="dash"))
            f3.update_layout(title=f"{tm} · দৈনিক Output বনাম Target")
            show(f3, 400)
        with c2:
            a_g = ach_m or 0
            f4 = go.Figure(go.Indicator(
                mode="gauge+number", value=a_g, number={"suffix": "%", "valueformat": ".1f"},
                title={"text": f"{tm} Achievement"},
                gauge={"axis": {"range": [0, max(100, a_g)]}, "bar": {"color": "#3B82F6"},
                       "steps": [{"range": [0, 50], "color": "rgba(251,113,133,.28)"},
                                 {"range": [50, 80], "color": "rgba(255,176,32,.28)"},
                                 {"range": [80, 100], "color": "rgba(52,211,153,.28)"}]}))
            show(f4, 400)
        d2 = dd[["Date", "Daily Target", "Daily Output"]].copy()
        d2["Achievement %"] = (d2["Daily Output"] / d2["Daily Target"] * 100).round(1)
        cdf(d2, column_config=ACH_CFG, hide_index=True)

        sec_title("দিনের Batch ও সময় (Start / End)")
        tdays = sorted(dd["Date"].dt.date.unique())
        if tdays:
            tsel = st.selectbox("দিন বেছে নিন", tdays, index=len(tdays) - 1, key="tday", format_func=fmt_day)
            rd = prod[prod["Date"].dt.date == tsel]
            if rd.empty:
                st.info("এই দিনের Production লগ পাওয়া যায়নি।")
            else:
                cdf(run_table(rd), hide_index=True)
        else:
            st.info("এই মাসে এখনো কোনো Output ডেটা নেই।")

# =====================================================================
# Batch Release
# =====================================================================
with t3:
    if bat.empty:
        st.info("Batch Release List ফাইলটা আপলোড করুন।")
    else:
        c1, c2 = st.columns(2)
        bm = sorted(bat["Month"].unique())
        bpick = c1.selectbox("মাস", ["সব মাস"] + bm, index=len(bm), key="bm")
        bview = bat if bpick == "সব মাস" else bat[bat["Month"] == bpick]
        bday = c2.selectbox("দিন", ["সব দিন"] + sorted(bview["Date"].dt.date.unique()), key="bday", format_func=fmt_day)
        btype = st.multiselect("Type (ফাঁকা থাকলে সব)", sorted(bview["Type"].unique()), key="btype")
        bq = st.text_input("🔍 Product বা Batch No খুঁজুন (কবে Release হয়েছে দেখুন)", key="bq")

        r = bview
        if bday != "সব দিন":
            r = r[r["Date"].dt.date == bday]
        if btype:
            r = r[r["Type"].isin(btype)]
        if bq.strip():
            ql = bq.strip().lower()
            r = r[r["Product Name"].str.lower().str.contains(ql, regex=False)
                  | r["Batch No"].str.lower().str.contains(ql, regex=False)]

        k = st.columns(3)
        kpi(k[0], "মোট Batch Release", f"{len(r):,}", "ফিল্টার অনুযায়ী", 0)
        kpi(k[1], "আলাদা Product", f"{r['Product Name'].nunique()}", "", 1)
        kpi(k[2], "দিন", f"{r['Date'].nunique()}", f"গড় {len(r) / max(r['Date'].nunique(), 1):.1f} batch/দিন", 2)

        if r.empty:
            st.warning("কিছু পাওয়া যায়নি।")
        else:
            sec_title("Batch Release তালিকা (কবে Release হয়েছে)")
            tb = r.sort_values(["Date", "Product Name"], ascending=[False, True])[["Date", "Product Name", "Batch No", "Type"]].copy()
            tb["Date"] = tb["Date"].dt.strftime("%d %b %Y")
            cdf(tb, hide_index=True)
            st.download_button("⬇️ এই তালিকা CSV", csv_bytes(tb), "batch_release.csv", mime="text/csv")

            sec_title("Product অনুযায়ী: কয়টা Batch, কোন কোন Batch No")
            pr = r.groupby("Product Name").agg(
                Batches=("Batch No", nb), First=("Date", "min"), Last=("Date", "max"),
                Batch_Numbers=("Batch No", join_set)).reset_index().rename(columns={"Batch_Numbers": "Batch Numbers"})
            pr["First"] = pr["First"].dt.strftime("%d %b %Y")
            pr["Last"] = pr["Last"].dt.strftime("%d %b %Y")
            cdf(pr.sort_values("Batches", ascending=False), hide_index=True)

            if bq.strip():
                prodrun = prod[prod["Batch No"].isin(set(r["Batch No"]))]
                if not prodrun.empty:
                    sec_title("এই Batch-এর Production (Start / End সময়সহ)")
                    cdf(run_table(prodrun), hide_index=True)

        with st.expander("📈 চার্ট দেখুন"):
            mt = bat.groupby(["Month", "Type"], as_index=False).size().rename(columns={"size": "Batches"})
            show(px.bar(mt, x="Month", y="Batches", color="Type", title="Type অনুযায়ী মাসিক Batch",
                        color_discrete_sequence=PALETTE))
            if not r.empty:
                c1, c2 = st.columns([3, 2])
                with c1:
                    dl = r.groupby("Date", as_index=False).size().rename(columns={"size": "Batches"})
                    show(px.bar(dl, x="Date", y="Batches", title="দৈনিক Batch Release",
                                color_discrete_sequence=["#22D3EE"]))
                with c2:
                    ty = r.groupby("Type", as_index=False).size().rename(columns={"size": "Batches"})
                    show(px.pie(ty, names="Type", values="Batches", hole=0.55, title="Type অনুযায়ী",
                                color_discrete_sequence=PALETTE))

# =====================================================================
# Export Order
# =====================================================================
STATUS_CSS = {
    "Completed": ("#bbf7d0", "#14532d"), "Packing running": ("#bfdbfe", "#1e3a8a"),
    "Ready for Blister": ("#fde68a", "#78350f"), "Ready for Compression": ("#fed7aa", "#7c2d12"),
    "Ready for Granulation": ("#ddd6fe", "#4c1d95"), "Ready for Coating": ("#fbcfe8", "#831843"),
    "Ready for Packing": ("#a5f3fc", "#164e63"), "Batch need to take": ("#fecaca", "#7f1d1d"),
    "Hold": ("#e5e7eb", "#374151"), "Other": ("#e0e7ff", "#3730a3"), "Unknown": ("#f3f4f6", "#6b7280"),
}
COUNTRY_COLORS = ["#1d4ed8", "#b45309", "#047857", "#be123c", "#6d28d9", "#0e7490", "#a16207", "#c2410c",
                  "#4d7c0f", "#9d174d", "#0f766e", "#7c3aed"]


def _status_css(v):
    bg, fg = STATUS_CSS.get(status_group(v if isinstance(v, str) and v != "-" else None), STATUS_CSS["Other"])
    return f"background-color:{bg};color:{fg};font-weight:600"


def _mat_css(v):
    s = str(v).lower()
    if s in ("-", "", "nan", "none"):
        return ""
    if "unavail" in s or "short" in s or "not " in s:
        return "background-color:#fecaca;color:#7f1d1d;font-weight:600"
    if "avail" in s:
        return "background-color:#bbf7d0;color:#14532d;font-weight:600"
    return "background-color:#fef3c7;color:#92400e;font-weight:600"


def _days_css(v):
    if pd.isna(v):
        return ""
    if v < 0:
        return "background-color:#fecaca;color:#b91c1c;font-weight:700"
    if v <= 7:
        return "background-color:#fde68a;color:#92400e;font-weight:700"
    return "background-color:#bbf7d0;color:#166534;font-weight:700"


def _late_css(v):
    if pd.isna(v):
        return ""
    return ("background-color:#fecaca;color:#b91c1c;font-weight:700" if v > 0
            else "background-color:#bbf7d0;color:#166534;font-weight:700")


def style_ex(df, cmap):
    """Export টেবিলের বাড়তি রং (ওভারলে): দেশ, Status, Delivery বাকি দিন, RM/PM ইত্যাদি।"""
    ov = [("map", lambda v: "font-weight:700", ["Product Name", "Required Pcs", "Required Box"]),
          ("map", _status_css, ["Status"]),
          ("map", _mat_css, ["RM Available", "PM Available", "PLSD"]),
          ("map", _days_css, ["Days to Delivery"]),
          ("map", _late_css, ["Late (দিন)"])]
    return ov


def raw_style(df):
    """মূল শিট দেখানোর রং: দেশের সারি, Total সারি, হেডার সারি, Status-এর শব্দ।"""
    def row_css(row):
        vals = [v for v in row if v != ""]
        low = " ".join(vals).lower()
        if len(vals) == 1 and not vals[0].replace(".", "").isdigit():
            css = "background-color:#fcd34d;color:#78350f;font-weight:800"
        elif "total" in low:
            css = "background-color:#86efac;color:#14532d;font-weight:800"
        elif ("product" in low or "country" in low) and ("qty" in low or "order" in low or "date" in low):
            css = "background-color:#93c5fd;color:#1e3a8a;font-weight:800"
        else:
            css = ""
        return [css] * len(row)

    def cell_css(v):
        s = str(v).lower()
        if "need to take" in s or "unavail" in s or "short" in s:
            return "background-color:#fecaca;color:#7f1d1d;font-weight:700"
        if "complete" in s:
            return "background-color:#bbf7d0;color:#14532d;font-weight:700"
        if "running" in s:
            return "background-color:#bfdbfe;color:#1e3a8a;font-weight:700"
        if "ready" in s:
            return "background-color:#fde68a;color:#78350f;font-weight:700"
        return ""
    return [("map", cell_css, list(df.columns)), ("rows", row_css, None)]


def render_export_done(XD):
    """📦 Export Complete Batch ভিউ: Export Order ফাইল থেকে সম্পূর্ণ আলাদা, ডেটা মেশে না।"""
    d = done_prepare(XD)
    st.caption("📦 Export Complete Batch ফাইল — Export Order ফাইল থেকে আলাদা; এই ভিউর ডেটা ওই ডেটার সাথে মেশে না।")
    c1, c2, c3 = st.columns(3)
    f_sheet = c1.multiselect("শিট (ফাঁকা = সব)", list(dict.fromkeys(d["Sheet"])), key="xd_sheet")
    f_month = c2.multiselect("মাস (ফাঁকা = সব)", sorted(m for m in d["Month"].unique() if m != "-"), key="xd_month")
    f_ctry = c3.multiselect("দেশ (ফাঁকা = সব)", sorted(d["Country"].unique()), key="xd_ctry")
    f_prod = st.multiselect("Product (ফাঁকা = সব)", sorted(d["Product Name"].dropna().unique()), key="xd_prod")
    q = st.text_input("🔍 Batch / Order / Product খুঁজুন", key="xd_q")
    drop_dup = st.checkbox("একই ব্যাচ দুই শিটে থাকলে একবার গোনা (ডুপ্লিকেট বাদ)", value=True, key="xd_dedupe")
    r = d
    if f_sheet:
        r = r[r["Sheet"].isin(f_sheet)]
    if f_month:
        r = r[r["Month"].isin(f_month)]
    if f_ctry:
        r = r[r["Country"].isin(f_ctry)]
    if f_prod:
        r = r[r["Product Name"].isin(f_prod)]
    if q.strip():
        ql = q.strip().lower()
        r = r[r["Batch No"].fillna("").str.lower().str.contains(ql, regex=False)
              | r["Order No"].fillna("").str.lower().str.contains(ql, regex=False)
              | r["Product Name"].fillna("").str.lower().str.contains(ql, regex=False)]
    dup_n = int(r["Duplicate"].sum())
    dup_pcs = r.loc[r["Duplicate"], "Qty Pcs"].sum()
    if drop_dup:
        r = r[~r["Duplicate"]]
    k = st.columns(4)
    kpi(k[0], "Complete ব্যাচ", f"{len(r):,}", f"{dup_n}টা ডুপ্লিকেট বাদ" if drop_dup else f"{dup_n}টা ডুপ্লিকেট সহ", 0)
    kpi(k[1], "মোট (Pcs)", fmt_full(r["Qty Pcs"].sum()), f"ডুপ্লিকেট {fmt_full(dup_pcs)} Pcs" if dup_n else "", 1)
    kpi(k[2], "দেশ", f"{r['Country'].nunique()}", "", 2)
    kpi(k[3], "Product", f"{r['Product Name'].nunique()}", "", 3)
    if r.empty:
        st.info("এই ফিল্টারে কোনো ডেটা নেই।")
        return
    cmap_d = {c_: COUNTRY_COLORS[i % len(COUNTRY_COLORS)] for i, c_ in enumerate(sorted(d["Country"].unique()))}
    sec_title("মাস, দেশ ও Product অনুযায়ী")
    mo = r[r["Month"] != "-"].groupby("Month", as_index=False)["Qty Pcs"].sum()
    if len(mo):
        show(px.bar(mo, x="Month", y="Qty Pcs", title="মাস অনুযায়ী Complete (Pcs)",
                    color_discrete_sequence=["#3B82F6"]), 360)
    c1, c2 = st.columns(2)
    with c1:
        cy = r.groupby("Country", as_index=False)["Qty Pcs"].sum().sort_values("Qty Pcs")
        show(px.bar(cy, x="Qty Pcs", y="Country", orientation="h", title="দেশ অনুযায়ী (Pcs)",
                    color="Country", color_discrete_map=cmap_d), 460)
    with c2:
        tp = (r.groupby("Product Name", as_index=False)["Qty Pcs"].sum().sort_values("Qty Pcs").tail(10))
        show(px.bar(tp, x="Qty Pcs", y="Product Name", orientation="h", title="সবচেয়ে বেশি ১০টা Product (Pcs)",
                    color_discrete_sequence=["#34D399"]), 460)
    sec_title("Complete ব্যাচের তালিকা (ফাইলের সব কলাম)")
    cols = ["Complete Date", "Country", "Product Name", "Batch No", "Order No", "Qty Pcs", "MFG", "EXP",
            "Remarks", "Sheet", "Date Note"] + ([] if drop_dup else ["Duplicate"])
    t = r.sort_values(["Complete Date", "Batch No"], ascending=False)[cols].copy()
    t["Complete Date"] = t["Complete Date"].dt.strftime("%d %b %Y").fillna("-")
    t["Qty Pcs"] = t["Qty Pcs"].map(fmt_full)
    if "Duplicate" in t:
        t["Duplicate"] = t["Duplicate"].map({True: "ডুপ্লিকেট", False: "-"})
    t = t.fillna("-").astype(str)
    ov = [("map", lambda v: "background-color:#fde68a;color:#78350f;font-weight:700" if v != "-" else "", ["Date Note"]),
          ("map", lambda v: "background-color:#fecaca;color:#7f1d1d;font-weight:700" if v == "ডুপ্লিকেট" else "", ["Duplicate"]),
          ("map", lambda v: "font-weight:700", ["Product Name", "Qty Pcs"])]
    show_all = st.checkbox("সব সারি দেখান (রং ছাড়া সাধারণ টেবিল, সর্ট করা যাবে)", key="xd_all")
    if show_all or len(t) <= 400:
        cdf(t, extra=ov, hide_index=True)
    else:
        cdf(t.head(400), extra=ov, hide_index=True)
        st.caption(f"সবচেয়ে নতুন ৪০০টা সারি দেখানো হচ্ছে (মোট {len(t):,}টা)। ফিল্টার দিন, অথবা 'সব সারি দেখান' টিক দিন, অথবা CSV নামান।")
    st.caption("Date Note: ফাইলে তারিখের বছর ভুল থাকলে (Excel-এ টেনে নামানোর কারণে) শিটের বছর অনুযায়ী ঠিক করা হয়েছে; "
               "আজকের পরের তারিখও এখানে চিহ্নিত। ডুপ্লিকেট = একই Product, পরিমাণ ও তারিখ নতুন শিটেও আছে।")
    st.download_button("⬇️ এই তালিকা CSV", csv_bytes(t), "export_complete_batch.csv", mime="text/csv")


# ---------- Below 45 Days Product Status ----------
B45_BANDS = [  # (উপরের সীমা, ইমোজি, নাম, ব্যাকগ্রাউন্ড, লেখা)
    (10, "🔴", "খুবই জরুরি (১০ দিনের কম)", "#fecaca", "#7f1d1d"),
    (20, "🟠", "ঝুঁকিতে (১০–২০ দিন)", "#fed7aa", "#7c2d12"),
    (30, "🟡", "সতর্ক (২০–৩০ দিন)", "#fef08a", "#713f12"),
    (999, "🟢", "নজরে রাখুন (৩০–৪৫ দিন)", "#bbf7d0", "#14532d")]
B45_BAND_COLOR = {"🔴 ১০ দিনের কম": "#ef4444", "🟠 ১০–২০ দিন": "#f97316", "🟡 ২০–৩০ দিন": "#eab308", "🟢 ৩০–৪৫ দিন": "#22c55e"}
B45_BAND_SHORT = ["🔴 ১০ দিনের কম", "🟠 ১০–২০ দিন", "🟡 ২০–৩০ দিন", "🟢 ৩০–৪৫ দিন"]


def b45_band(v):
    if pd.isna(v):
        return 3
    for i, (lim, *_r) in enumerate(B45_BANDS):
        if v < lim:
            return i
    return 3


def b45_prepare(B):
    d = B.reindex(columns=B45_COLS).copy()
    for c in ("Standard Batch Size", "Forecast Curr.Month", "Day Coverage", "Fact. Stock Quar", "Days with QRN", "Total SFG/WIP"):
        d[c] = pd.to_numeric(d[c], errors="coerce")
    d["Product Code"] = d["Product Code"].fillna("-").astype(str)
    d["Product Name"] = d["Product Name"].fillna("-").astype(str)
    d["Primary Packing line"] = d["Primary Packing line"].fillna("-").astype(str).str.strip().replace("", "-")
    d["Product Category"] = d["Product Category"].map(lambda x: "-" if (pd.isna(x) or str(x).strip() in ("", "0")) else str(x).strip())
    d["Reason for Shortage"] = d["Reason for Shortage"].map(lambda x: "-" if pd.isna(x) or not str(x).strip() else str(x).strip())
    d["Production completion date"] = d["Production completion date"].map(
        lambda x: "-" if pd.isna(x) or not str(x).strip() else re.sub(r"\s*\n\s*", " ; ", str(x).strip()))
    d["Remarks"] = d["Remarks"].map(lambda x: "" if pd.isna(x) else str(x))
    d["Band"] = d["Day Coverage"].map(b45_band)
    tr = d["Remarks"].map(bn_remarks)
    d["অবস্থা"] = tr.map(lambda t: t[0])
    d["বাংলা Remarks"] = tr.map(lambda t: t[1])
    d["কারণ (বাংলা)"] = d["Reason for Shortage"].map(bn_reason)
    return d.sort_values(["Day Coverage", "Product Name"], na_position="last").reset_index(drop=True)


def b45_table_html(d, height=680):
    from html import escape as esc
    heads = [("Product", "#7dd3fc"), ("Day Coverage", "#fca5a5"), ("Line · Category", "#fde047"),
             ("মজুত ও পরিকল্পনা", "#f9a8d4"), ("Production শেষ", "#cbd5e1"), ("Shortage এর কারণ", "#fdba74"),
             ("অবস্থা", "#86efac"), ("বাংলা Remarks", "#6ee7b7"), ("Remarks (English)", "#cbd5e1")]
    css = ("<style>.b45w{overflow:auto;border:1px solid #94a3b8;border-radius:10px;background:#fff;max-height:%dpx}"
           ".b45w table{border-collapse:separate;border-spacing:0;font-size:.84rem;color:#0f172a;min-width:100%%}"
           ".b45w th{position:sticky;top:0;z-index:3;text-align:left;padding:.5rem .7rem;font-weight:800;white-space:nowrap;"
           "border-bottom:2px solid #475569;color:#0f172a}"
           ".b45w td{padding:.5rem .7rem;border-bottom:1px solid rgba(15,23,42,.16);vertical-align:top;color:#0f172a}"
           ".b45w td.w{white-space:nowrap}"
           ".b45w td.rm{min-width:360px;max-width:480px;white-space:normal;line-height:1.5}"
           ".b45w td.mid{min-width:200px;line-height:1.55}"
           ".b45w th.s,.b45w td.s{position:sticky;left:0;z-index:2;min-width:170px;max-width:210px;white-space:normal;"
           "box-shadow:2px 0 0 rgba(15,23,42,.2)}.b45w th.s{z-index:4}"
           ".b45w .pill{display:inline-block;padding:3px 11px;border-radius:999px;font-weight:800;white-space:nowrap;font-size:.92rem}"
           ".b45w .bd{display:inline-block;padding:3px 9px;border-radius:8px;font-weight:700;background:#e0e7ff;color:#1e1b4b;white-space:nowrap}"
           ".b45w .sm{font-size:.76rem;opacity:.85}"
           "</style>") % height
    th = "".join(f'<th class="{"s" if i == 0 else ""}" style="background:{c}">{esc(h)}</th>' for i, (h, c) in enumerate(heads))
    rows = []
    num = lambda v: "-" if pd.isna(v) else fmt_full(v)
    for r in d.to_dict("records"):
        b = B45_BANDS[int(r["Band"])]
        bg, fg = b[3], b[4]
        dcv, qrn = r["Day Coverage"], r["Days with QRN"]
        dc = "-" if pd.isna(dcv) else f"{dcv:.1f}"
        qd = "-" if pd.isna(qrn) else f"{qrn:.1f}"
        eng = esc(r["Remarks"]).replace("\n", "<br>") if r["Remarks"] else "-"
        bn = esc(r["বাংলা Remarks"]).replace("\n", "<br>")
        rows.append(
            "<tr>"
            f'<td class="s" style="background:#fff;border-left:7px solid {fg}"><b>{esc(r["Product Name"])}</b>'
            f'<br><span class="sm">{esc(r["Product Code"])}</span></td>'
            f'<td class="w" style="background:#fff"><span class="pill" style="background:{bg};color:{fg}">{b[1]} {dc} দিন</span>'
            f'<br><span class="sm">QRN সহ {qd} দিন</span></td>'
            f'<td class="w" style="background:#fef9c3"><b>{esc(r["Primary Packing line"])}</b>'
            f'<br><span class="sm">Category: {esc(r["Product Category"])}</span></td>'
            f'<td class="mid w" style="background:#fdf2f8"><span class="sm">Std Batch:</span> <b>{num(r["Standard Batch Size"])}</b>'
            f'<br><span class="sm">Forecast (মাস):</span> <b>{num(r["Forecast Curr.Month"])}</b>'
            f'<br><span class="sm">Fact. Stock Quar:</span> <b>{num(r["Fact. Stock Quar"])}</b>'
            f'<br><span class="sm">SFG / WIP:</span> <b>{num(r["Total SFG/WIP"])}</b></td>'
            f'<td class="w" style="background:#f1f5f9">{esc(r["Production completion date"])}</td>'
            f'<td style="background:#ffedd5;min-width:130px">{esc(r["Reason for Shortage"])}'
            f'<br><span class="sm">{esc(r["কারণ (বাংলা)"])}</span></td>'
            f'<td style="background:#dcfce7"><span class="bd">{esc(r["অবস্থা"])}</span></td>'
            f'<td class="rm" style="background:#ecfdf5">{bn}</td>'
            f'<td class="rm" style="background:#f8fafc">{eng}</td>'
            "</tr>")
    return f'{css}<div class="b45w"><table><thead><tr>{th}</tr></thead><tbody>{"".join(rows)}</tbody></table></div>'


def render_b45(B):
    if B is None or B.empty:
        st.markdown(
            '<div style="background:#16305F;border:2px dashed #FFB020;border-radius:14px;padding:18px 20px;color:#FFFFFF;line-height:1.7">'
            '<div style="font-size:1.15rem;font-weight:800;color:#FFB020">⏳ এখনো Below 45 Days এর ফাইল দেওয়া হয়নি</div>'
            '<div>বাঁ পাশের <b>📁 ডেটা ফাইল</b> বক্সে হলুদ <b>Upload</b> বোতাম চেপে '
            '<b>Below 45 days Product status</b> Excel ফাইলটা দিন। সেভ হলেই এখানে তালিকা চলে আসবে।</div>'
            '<div style="opacity:.9;margin-top:6px">পরে ফাইলের নামের তারিখ বদলে নতুন ফাইল দিলে সেটা আগেরটার জায়গায় বসে যাবে।</div>'
            '</div>', unsafe_allow_html=True)
        return
    asof = str(B["As Of"].dropna().iloc[0]) if B["As Of"].notna().any() else ""
    summ = str(B["File Summary"].dropna().iloc[0]) if B["File Summary"].notna().any() else ""
    d = sess_cache("b45", st.session_state.files_key, lambda: b45_prepare(B))
    st.markdown(f'<div class="sec">⏳ Below 45 Days — Product এর মজুত ক’দিন চলবে'
                + (f' · <span style="color:#FFB020">{asof} এর অবস্থা</span>' if asof else "") + "</div>", unsafe_allow_html=True)

    n = lambda lim: int((d["Day Coverage"] < lim).sum())
    k = st.columns(4)
    kpi(k[0], "🔴 Below 10 দিন", f"{n(10)}", "খুবই জরুরি Product", 0)
    kpi(k[1], "🟠 Below 20 দিন", f"{n(20)}", "১০ দিনের কমসহ", 1)
    kpi(k[2], "🟡 Below 30 দিন", f"{n(30)}", "২০ দিনের কমসহ", 2)
    kpi(k[3], "🟢 Below 45 দিন", f"{n(46)}", "ফাইলের মোট তালিকা", 3)
    if summ:
        st.caption(f"📄 ফাইলের উপরের সারাংশে লেখা আছে: {summ}। এই পেজের সংখ্যাগুলো নিচের তালিকার সারি গুনে বের করা, "
                   "তাই ফাইলের সারাংশের সাথে না মিললে সেটা ফাইলের নিজের হিসাবের পার্থক্য।")

    with st.expander("ℹ️ কীভাবে পড়বেন"):
        st.markdown(
            "- **Day Coverage:** ওই Product এর বর্তমান মজুত আর Forecast অনুযায়ী আর কত দিন চলবে। যত কম, তত জরুরি।\n"
            "- **রঙ:** 🔴 ১০ দিনের কম · 🟠 ১০–২০ দিন · 🟡 ২০–৩০ দিন · 🟢 ৩০–৪৫ দিন।\n"
            "- **Fact. Stock Quar / QRN সহ Days:** Quarantine এ থাকা stock এবং সেটা যোগ করলে কত দিন চলবে।\n"
            "- **অবস্থা:** Remarks পড়ে বের করা মূল পরিস্থিতি (Packing শেষ / Packing এর জন্য প্রস্তুত / Batch Dispense দরকার / মেশিন ব্যস্ত)।\n"
            "- **বাংলা Remarks:** ইংরেজি Remarks এর বাংলা রূপ। যে লাইন চেনা যায়নি সেটা ইংরেজিতেই 📝 চিহ্নসহ রাখা হয়েছে।")

    f1, f2 = st.columns(2)
    band_pick = f1.radio("Day Coverage", ["সব"] + B45_BAND_SHORT, horizontal=True, key="b45_band")
    lines = ["সব"] + sorted(d["Primary Packing line"].unique())
    line_pick = f2.selectbox("Packing Line", lines, key="b45_line")
    g1, g2, g3 = st.columns(3)
    cats = ["সব"] + sorted(d["Product Category"].unique())
    cat_pick = g1.selectbox("Category", cats, key="b45_cat")
    rsn = ["সব"] + sorted(d["Reason for Shortage"].unique())
    rsn_pick = g2.selectbox("Shortage এর কারণ", rsn, key="b45_rsn",
                            format_func=lambda x: x if x == "সব" else f"{x} · {bn_reason(x)}")
    sts = ["সব"] + sorted(d["অবস্থা"].unique())
    st_pick = g3.selectbox("অবস্থা", sts, key="b45_st")
    q = st.text_input("🔍 Product নাম বা Code খুঁজুন", key="b45_q")

    v = d
    if band_pick != "সব":
        v = v[v["Band"] == B45_BAND_SHORT.index(band_pick)]
    if line_pick != "সব":
        v = v[v["Primary Packing line"] == line_pick]
    if cat_pick != "সব":
        v = v[v["Product Category"] == cat_pick]
    if rsn_pick != "সব":
        v = v[v["Reason for Shortage"] == rsn_pick]
    if st_pick != "সব":
        v = v[v["অবস্থা"] == st_pick]
    if q.strip():
        ql = q.strip().lower()
        v = v[v["Product Name"].str.lower().str.contains(ql, regex=False) | v["Product Code"].str.lower().str.contains(ql, regex=False)]

    cc = v.assign(Bn=v["Band"].map(lambda i: B45_BAND_SHORT[int(i)])).groupby(["Primary Packing line", "Bn"]).size().reset_index(name="Product")
    if len(cc):
        order = cc.groupby("Primary Packing line")["Product"].sum().sort_values().index.tolist()
        fig = px.bar(cc, x="Product", y="Primary Packing line", color="Bn", orientation="h", color_discrete_map=B45_BAND_COLOR,
                     category_orders={"Primary Packing line": order, "Bn": B45_BAND_SHORT},
                     title="Packing Line অনুযায়ী Product সংখ্যা (রঙ = Day Coverage)", labels={"Bn": "Day Coverage"})
        show(fig, 60 + 46 * len(order) + 60)

    sec_title(f"Product তালিকা ({len(v)}টা) — কম Day Coverage আগে")
    if v.empty:
        st.warning("এই ফিল্টারে কোনো Product নেই।")
    else:
        st.markdown(b45_table_html(v), unsafe_allow_html=True)
        out = v[["Product Code", "Product Name", "Primary Packing line", "Standard Batch Size", "Forecast Curr.Month",
                 "Day Coverage", "Fact. Stock Quar", "Days with QRN", "Total SFG/WIP", "Production completion date",
                 "Product Category", "Reason for Shortage", "কারণ (বাংলা)", "অবস্থা", "Remarks", "বাংলা Remarks"]].copy()
        st.download_button("⬇️ এই তালিকা CSV", csv_bytes(out), "below_45_days.csv", mime="text/csv")


with t_ex:
    E = D.get("exp")
    XD = D.get("expdone")
    XD = XD if XD is not None else pd.DataFrame(columns=EXPORT_DONE_COLS)
    RAW = D.get("expraw") or {}
    if E is None or E.empty:
        st.info("Export Order Status ফাইলটা (Current Export Order Status শিটসহ) আপলোড করুন।")
        if len(XD):
            sec_title("📦 Export Complete Batch")
            render_export_done(XD)
    else:
        E = E.reindex(columns=EXPORT_COLS).copy()
        for c_ in ("Order Date", "Completed Date", "Delivery Date"):
            E[c_] = pd.to_datetime(E[c_], errors="coerce")
        for c_ in ("Pcs per Box", "Required Box", "Required Pcs", "Batch Size", "Batches Req"):
            E[c_] = pd.to_numeric(E[c_], errors="coerce")
        E["Country"] = E["Country"].fillna("-").astype(str)
        E["Group"] = E["Status"].map(status_group)
        today = pd.Timestamp(date.today())
        cmap = {c_: COUNTRY_COLORS[i % len(COUNTRY_COLORS)] for i, c_ in enumerate(sorted(E["Country"].unique()))}

        def dfmt(s):
            return s.dt.strftime("%d %b %Y").fillna("-")

        def prep_ex(d, cols):
            t = d[cols].copy()
            for c in ("Order Date", "Completed Date", "Delivery Date"):
                if c in t:
                    t[c] = dfmt(t[c])
            for c in ("Required Pcs", "Required Box", "Batch Size", "Pcs per Box"):
                if c in t:
                    t[c] = t[c].map(fmt_full)
            if "Batches Req" in t:
                t["Batches Req"] = t["Batches Req"].round(2)
            for c in t.columns:
                if not pd.api.types.is_numeric_dtype(t[c]):
                    t[c] = t[c].fillna("-").astype(str)
            return t

        view_ex = st.radio("দেখুন", ["Open Orders", "Completed", "Demand (আসছে অর্ডার)", "সব শিট (মূল ফাইল)",
                                    "📦 Export Complete Batch"], horizontal=True, key="ex_view")

        if view_ex == "Open Orders":
            o_all = E[E["Source"] == "Open"].copy()
            o_all["Days to Delivery"] = (o_all["Delivery Date"] - today).dt.days
            o = o_all[o_all["Group"] != "Completed"]
            late = o[o["Days to Delivery"] < 0]
            k = st.columns(4)
            kpi(k[0], "Open Order লাইন", f"{len(o)}", f"{o['Country'].nunique()}টা দেশ", 0)
            kpi(k[1], "মোট Required (Pcs)", fmt_full(o["Required Pcs"].sum()), "Open অর্ডারের", 1)
            kpi(k[2], "Batch নিতে বাকি", f"{(o['Group'] == 'Batch need to take').sum()}", "Batch need to take", 2)
            kpi(k[3], "Delivery Date পার", f"{len(late)}", f"{fmt_full(late['Required Pcs'].sum())} Pcs", 3)

            sec_title("দেশ ও Status অনুযায়ী")
            c1, c2 = st.columns([3, 2])
            with c1:
                cy = o.groupby("Country", as_index=False)["Required Pcs"].sum().sort_values("Required Pcs")
                show(px.bar(cy, x="Required Pcs", y="Country", orientation="h", title="দেশ অনুযায়ী Required (Pcs)",
                            color="Country", color_discrete_map=cmap), 420)
            with c2:
                sg = o.groupby("Group", as_index=False).size().rename(columns={"size": "Lines"})
                show(px.pie(sg, names="Group", values="Lines", hole=0.55, title="Status অনুযায়ী লাইন",
                            color="Group", color_discrete_map={g: v[0] for g, v in STATUS_CSS.items()}), 420)

            sec_title("Open Order তালিকা (ফাইলের সব কলাম)")
            c1, c2 = st.columns(2)
            fc = c1.multiselect("দেশ (ফাঁকা = সব)", sorted(o_all["Country"].unique()), key="ex_c")
            fs = c2.multiselect("Status (ফাঁকা = সব)", sorted(o_all["Group"].unique()), key="ex_s")
            fq = st.text_input("🔍 Product / Order No / Batch No খুঁজুন", key="ex_q")
            show_done = st.checkbox("Completed স্ট্যাটাসের লাইনও দেখান", key="ex_done")
            r = o_all if show_done else o
            if fc:
                r = r[r["Country"].isin(fc)]
            if fs:
                r = r[r["Group"].isin(fs)]
            if fq.strip():
                ql = fq.strip().lower()
                r = r[r["Product Name"].fillna("").str.lower().str.contains(ql, regex=False)
                      | r["Order No"].fillna("").str.lower().str.contains(ql, regex=False)
                      | r["Batch Number"].fillna("").str.lower().str.contains(ql, regex=False)]
            cols = ["Country", "Product Name", "SAP Code", "Order No", "Machine", "Pack Size", "Pcs per Box",
                    "Required Box", "Required Pcs", "Batch Size", "Batches Req", "Batch Number", "Status",
                    "Order Date", "Delivery Date", "Days to Delivery", "PLSD", "RM Available", "PM Available",
                    "Completed Date", "Remarks"]
            t = prep_ex(r.sort_values("Delivery Date"), cols)
            cdf(t, extra=style_ex(t, cmap), hide_index=True)
            st.caption("Days to Delivery: আজ থেকে Delivery Date পর্যন্ত; মাইনাস/লাল মানে Delivery Date পার হয়ে গেছে। "
                       "Remarks = ফাইলের 'Status from Production', Completed Date = 'Packaging Completed Date'।")
            st.download_button("⬇️ এই তালিকা CSV", csv_bytes(t), "open_export_orders.csv", mime="text/csv")

        elif view_ex == "Completed":
            c = E[E["Source"] == "Completed"].copy()
            c["Late (দিন)"] = (c["Completed Date"] - c["Delivery Date"]).dt.days
            # ---- ফিল্টার (কিছু বাছাই না করলে সব দেখায়) ----
            c["Month"] = c["Completed Date"].dt.strftime("%Y-%m").fillna("-")
            f1, f2, f3 = st.columns(3)
            fc_ = f1.multiselect("দেশ (ফাঁকা = সব)", sorted(c["Country"].unique()), key="exc_c")
            fs_ = f2.multiselect("Status (ফাঁকা = সব)", sorted(c["Group"].unique()), key="exc_s")
            fm_ = f3.multiselect("Completed মাস (ফাঁকা = সব)", sorted(m for m in c["Month"].unique() if m != "-"), key="exc_m")
            fq_ = st.text_input("🔍 Product / Order No / Batch No খুঁজুন", key="exc_q")
            ft_ = st.radio("সময়", ["সব", "সময়মতো", "দেরি হয়েছে"], horizontal=True, key="exc_t")
            if fc_:
                c = c[c["Country"].isin(fc_)]
            if fs_:
                c = c[c["Group"].isin(fs_)]
            if fm_:
                c = c[c["Month"].isin(fm_)]
            if fq_.strip():
                ql_ = fq_.strip().lower()
                c = c[c["Product Name"].fillna("").str.lower().str.contains(ql_, regex=False)
                      | c["Order No"].fillna("").str.lower().str.contains(ql_, regex=False)
                      | c["Batch Number"].fillna("").str.lower().str.contains(ql_, regex=False)]
            if ft_ == "সময়মতো":
                c = c[c["Late (দিন)"] <= 0]
            elif ft_ == "দেরি হয়েছে":
                c = c[c["Late (দিন)"] > 0]
            ok = c[c["Group"] == "Completed"]
            both = ok[ok["Completed Date"].notna() & ok["Delivery Date"].notna()]
            on_time = int((both["Completed Date"] <= both["Delivery Date"]).sum())
            k = st.columns(4)
            kpi(k[0], "Completed লাইন", f"{len(ok)}", c["Sheet"].iloc[0] if len(c) else "", 0)
            kpi(k[1], "মোট Completed (Pcs)", fmt_full(ok["Required Pcs"].sum()), "অর্ডার করা পরিমাণ", 1)
            kpi(k[2], "সময়মতো", f"{on_time}/{len(both)}", "Completed Date ≤ Delivery Date", 2)
            kpi(k[3], "দেশ", f"{ok['Country'].nunique()}", "", 3)
            if len(ok):
                cy = ok.groupby("Country", as_index=False)["Required Pcs"].sum().sort_values("Required Pcs")
                show(px.bar(cy, x="Required Pcs", y="Country", orientation="h", title="দেশ অনুযায়ী Completed (Pcs)",
                            color="Country", color_discrete_map=cmap), 420)
            sec_title("Completed তালিকা (ফাইলের সব কলাম)")
            cols = ["Country", "Product Name", "SAP Code", "Order No", "Machine", "Pack Size", "Pcs per Box",
                    "Required Box", "Required Pcs", "Batch Size", "Batches Req", "Batch Number", "Status",
                    "Order Date", "Completed Date", "Delivery Date", "Late (দিন)", "Remarks"]
            t = prep_ex(c.sort_values("Completed Date"), cols)
            cdf(t, extra=style_ex(t, cmap), hide_index=True)
            st.caption("Late (দিন): মাইনাস বা ০ = সময়মতো/আগে, প্লাস/লাল = Delivery Date-এর পরে হয়েছে। "
                       "Remarks-এ ফাইলের শেষের নোট/Available কলামগুলো আছে।")
            st.download_button("⬇️ এই তালিকা CSV", csv_bytes(t), "completed_export_orders.csv", mime="text/csv")

        elif view_ex.startswith("Demand"):
            dm = E[E["Source"] == "Demand"].copy()
            sheets = list(dict.fromkeys(dm["Sheet"]))
            if not sheets:
                st.info("Demand শিট পাওয়া যায়নি।")
            else:
                sh_pick = st.selectbox("Demand শিট", sheets, key="ex_dm")
                m_ = dm[dm["Sheet"] == sh_pick].copy()
                unit = m_["Pack Size"].iloc[0]
                col = "Required Pcs" if unit == "Pcs" else "Required Box"
                k = st.columns(3)
                kpi(k[0], "অর্ডার লাইন", f"{len(m_)}", f"{m_['Country'].nunique()}টা দেশ", 0)
                kpi(k[1], f"মোট ({unit})", fmt_full(m_[col].sum()), sh_pick, 1)
                kpi(k[2], "Batch নিতে বাকি", f"{(m_['Group'] == 'Batch need to take').sum()}", "", 2)
                cy = m_.groupby("Country", as_index=False)[col].sum().sort_values(col)
                show(px.bar(cy, x=col, y="Country", orientation="h", title=f"দেশ অনুযায়ী Demand ({unit})",
                            color="Country", color_discrete_map=cmap), 400)
                sec_title("Demand তালিকা (ফাইলের সব কলাম)")
                cols = ["Country", "Product Name", "SAP Code", "Order No", col, "Status", "Order Date",
                        "Delivery Date", "SO Aging", "Remarks"]
                t = prep_ex(m_.sort_values("Delivery Date"), cols)
                cdf(t, extra=style_ex(t, cmap), hide_index=True)

        elif view_ex.startswith("📦"):
            if XD.empty:
                st.info("Export Complete Batch ফাইলটা (Export Packing শিটসহ) সাইডবার থেকে আপলোড করুন।")
            else:
                render_export_done(XD)

        else:
            if not RAW:
                st.info("মূল শিটের ডেটা পাওয়া যায়নি। Export ফাইলটা আবার আপলোড করুন।")
            else:
                sh = st.selectbox("শিট বেছে নিন", list(RAW), key="ex_raw")
                g = RAW[sh]
                st.caption(f"{sh}: {len(g)} সারি · {len(g.columns)} কলাম — ফাইলে যেমন আছে তেমন (A, B, C… = Excel কলাম)। "
                           "হলুদ = দেশ, সবুজ = Total, নীল = হেডার।")
                cdf(g, extra=raw_style(g), hide_index=True, height=560)
                st.download_button("⬇️ এই শিট CSV", csv_bytes(g), f"{sh}.csv", mime="text/csv")

with t_b45:
    render_b45(D.get("b45"))

# =====================================================================
# শুধু Admin: নতুন এন্ট্রি ও ডেটা
# =====================================================================
if is_admin:
    with tabs[6]:
        with st.form("entry", clear_on_submit=True):
            a, b, c = st.columns(3)
            stage = a.selectbox("Stage", ["Secondary", "Primary"])
            d = b.date_input("Date")
            shift = c.text_input("Shift (A/D)")
            owner = a.text_input("Shift Owner")
            line = b.text_input("Line / Machine")
            code = c.text_input("Code")
            batch = a.text_input("Batch No")
            product = b.text_input("Product Name")
            bsize = c.number_input("Batch Size", min_value=0, step=1000)
            psize = a.text_input("Pack Size")
            t_a = b.time_input("Run Start", value=time(6, 0))
            t_b = c.time_input("Run End", value=time(14, 0))
            manp = a.number_input("Manpower (Secondary-র জন্য)", min_value=0, step=1)
            qty = b.number_input("Output (No.)", min_value=0, step=100)
            std = c.number_input("Standard Capacity (প্রতি ঘণ্টা)", min_value=0, step=1000)
            down = a.text_input("Down Time")
            remarks = st.text_input("Remarks")
            if st.form_submit_button("➕ যোগ করুন"):
                mins = (t_b.hour * 60 + t_b.minute) - (t_a.hour * 60 + t_a.minute)
                if mins < 0:
                    mins += 24 * 60  # রাতের শিফট
                h_ = round(mins / 60, 2)
                actual = std * h_ * manp if (stage == "Secondary" and manp) else None
                row = {"Stage": stage, "Date": pd.Timestamp(d), "Day": pd.Timestamp(d).strftime("%a"),
                       "Shift": shift, "Shift Owner": owner, "Line": line, "Code": code,
                       "Batch No": batch, "Product Name": product, "Batch Size": bsize,
                       "Pack Size": psize, "Run Start": t_a.strftime("%H:%M"),
                       "Run End": t_b.strftime("%H:%M"), "Manpower": manp, "Output": qty,
                       "Hours": h_, "Std Capacity": std, "Actual Capacity": actual,
                       "Down Time": down, "Remarks": remarks}
                st.session_state.manual = pd.concat(
                    [st.session_state.manual, pd.DataFrame([row])], ignore_index=True) \
                    if len(st.session_state.manual) else pd.DataFrame([row]).reindex(columns=PROD_COLS)
                save_manual_now()
                st.rerun()

        sec_title("হাতে দেওয়া এন্ট্রি")
        man = st.session_state.manual
        cdf(man, hide_index=True)
        mb = io.BytesIO()
        mx = man.copy()
        mx["Date"] = pd.to_datetime(mx["Date"], errors="coerce").dt.date
        mx.to_excel(mb, sheet_name="Production", index=False)
        c1, c2, c3 = st.columns(3)
        if c1.button("↩️ শেষ এন্ট্রি মুছুন") and len(man):
            st.session_state.manual = man.iloc[:-1].reset_index(drop=True)
            save_manual_now()
            st.rerun()
        if gh_ready():
            if c2.button("💾 এন্ট্রিগুলো স্থায়ীভাবে সেভ"):
                try:
                    gh_put(f"data/{MANUAL_FILE.name}", mb.getvalue(), "Update manual entries")
                    st.success("সেভ হয়েছে। ১-২ মিনিটে সাইট নিজে আপডেট হবে।")
                except Exception as e:  # noqa: BLE001
                    st.error(str(e))
        else:
            c2.download_button("⬇️ manual_entries.xlsx", mb.getvalue(), MANUAL_FILE.name,
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            st.caption("স্থায়ী করতে এই ফাইলটা GitHub-এর data ফোল্ডারে আপলোড করুন।")

    with tabs[7]:
        sec_title("লোড হওয়া ফাইল")
        st.write(", ".join(n for n, _ in files) or "কোনো ফাইল নেই")
        k = st.columns(4)
        kpi(k[0], "Production সারি", f"{len(prod):,}", "Primary + Secondary", 0)
        kpi(k[1], "Target দিন", f"{len(tgt):,}", "", 1)
        kpi(k[2], "Batch সারি", f"{len(bat):,}", "", 2)
        kpi(k[3], "Export Order সারি", f"{len(D.get('exp', [])):,}", "", 3)
        miss_n = prod["Product Name"].astype(str).str.startswith("(নাম নেই)")
        if miss_n.any():
            st.warning(f"⚠️ {int(miss_n.sum())}টা সারিতে প্রোডাক্টের নাম নেই (Excel-এর Product List-এ ওই Code নেই), "
                       f"মোট {fmt_full(prod.loc[miss_n, 'Output'].sum())} Output। সারিগুলো হিসাবে ধরা আছে। "
                       "Excel-এ Code-টা যোগ করে ফাইল আবার দিলে নাম চলে আসবে।")
        st.caption("মাসিক Target: " + (", ".join(f"{m} = {fmt_full(v)}" for m, v in sorted(MT.items())) or "কিছু সেট করা নেই"))
        st.download_button("⬇️ monthly_targets.json", json.dumps(st.session_state.mt_raw, ensure_ascii=False, indent=1).encode("utf-8"),
                           MT_FILE.name, mime="application/json")
        with st.expander("Production ডেটা"):
            cdf(prod[PROD_COLS], hide_index=True)
        with st.expander("Daily Target ডেটা"):
            cdf(tgt[TARGET_COLS], hide_index=True)
        with st.expander("Batch Release ডেটা"):
            cdf(bat[BATCH_COLS], hide_index=True)
        with st.expander("Export Order ডেটা"):
            cdf(D.get("exp", pd.DataFrame(columns=EXPORT_COLS)), hide_index=True)
        with st.expander("Below 45 Days ডেটা"):
            cdf(D.get("b45", pd.DataFrame(columns=B45_COLS)).drop(columns=["As Of", "File Summary"], errors="ignore"),
                hide_index=True)
        with st.expander("Export Complete Batch ডেটা"):
            cdf(D.get("expdone", pd.DataFrame(columns=EXPORT_DONE_COLS)), hide_index=True)
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as xw:
            for name, frame, cols in (("Production", prod, PROD_COLS), ("Daily Target", tgt, TARGET_COLS),
                                      ("Batch Release", bat, BATCH_COLS)):
                f = frame[cols].copy()
                f["Date"] = pd.to_datetime(f["Date"], errors="coerce").dt.date
                f.to_excel(xw, sheet_name=name, index=False)
            ex_ = D.get("exp", pd.DataFrame(columns=EXPORT_COLS)).reindex(columns=EXPORT_COLS)
            ex_.to_excel(xw, sheet_name="Export Orders", index=False)
            b45_ = D.get("b45", pd.DataFrame(columns=B45_COLS))
            if len(b45_):
                b45_.reindex(columns=B45_COLS).to_excel(xw, sheet_name="Below 45", index=False)
            xd_ = D.get("expdone", pd.DataFrame(columns=EXPORT_DONE_COLS)).reindex(columns=EXPORT_DONE_COLS)
            xd_.to_excel(xw, sheet_name="Export Complete", index=False)
        st.download_button("⬇️ সব ডেটা Excel (ব্যাকআপ)", buf.getvalue(), "all_data.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    # -----------------------------------------------------------------
    # ইউজার অনুমোদন ও ব্যবস্থাপনা
    # -----------------------------------------------------------------
    with tabs[8]:
        sec_title("ইউজার ও অনুমতি")
        if not gh_ready():
            st.warning("ইউজার তালিকা রাখতে Streamlit Secrets-এ [github] token ও repo লাগবে।")
        else:
            try:
                users = load_users_cached()  # ১৫ সেকেন্ড মনে রাখে: প্রতি ক্লিকে GitHub ডাকা লাগে না
            except Exception as e:  # noqa: BLE001
                users = None
                st.error(f"ইউজার তালিকা পড়া যায়নি: {e}")
            if users is not None:
                def _save(msg, note):
                    try:
                        save_users(users, msg)
                        st.session_state.flash = ("ok", note)
                    except Exception as e:  # noqa: BLE001
                        st.session_state.flash = ("err", f"সেভ হয়নি: {e}")
                    st.rerun()

                if st.button("🔄 তালিকা রিফ্রেশ"):
                    load_users_cached.clear()
                    st.rerun()
                pend = {k: v for k, v in users.items() if v.get("status") == "pending"}
                st.markdown(f"#### ⏳ অনুমোদনের অপেক্ষায় ({len(pend)})")
                if not pend:
                    st.caption("এখন কোনো নতুন আবেদন নেই।")
                for k, v in pend.items():
                    with st.container(border=True):
                        st.markdown(f"**{v.get('name') or k}** · `{k}` · {str(v.get('created', ''))[:10]}")
                        c2, c3 = st.columns(2)
                        if c2.button("✅ Approve (Viewer)", key=f"ok_{k}"):
                            users[k].update(status="approved", role="viewer")
                            _save(f"Approve {k}", f"✅ {k} অনুমোদিত। এখন Login করতে পারবে।")
                        if c3.button("❌ Reject", key=f"no_{k}"):
                            users[k]["status"] = "rejected"
                            _save(f"Reject {k}", f"{k}-এর আবেদন বাতিল করা হয়েছে।")

                others = {k: v for k, v in users.items() if v.get("status") != "pending"}
                st.markdown(f"#### 👥 অন্যান্য ইউজার ({len(others)})")
                if others:
                    tbl = pd.DataFrame([{"Username": k, "নাম": v.get("name", ""),
                                         "অবস্থা": "চালু" if v.get("status") == "approved" else "বন্ধ/বাতিল",
                                         "তারিখ": str(v.get("created", ""))[:10]} for k, v in others.items()])
                    st.dataframe(tbl, hide_index=True, use_container_width=True)
                    sel = st.selectbox("ইউজার বেছে নিন", list(others), key="usr_sel")
                    on = users[sel].get("status") == "approved"
                    a1, a2 = st.columns(2)
                    new_pw = a1.text_input("নতুন Password দিন (ভুলে গেলে)", type="password", key="usr_pw")
                    if a1.button("🔑 Password বদলান", disabled=len(new_pw) < MIN_PW):
                        users[sel]["pw"] = hash_pw(new_pw)
                        _save(f"Reset password {sel}", f"{sel}-এর Password বদলানো হয়েছে।")
                    if a2.button("⏸️ বন্ধ (Disable) করুন" if on else "▶️ আবার চালু করুন"):
                        users[sel]["status"] = "rejected" if on else "approved"
                        _save(f"Toggle {sel}", f"{sel} এখন {'বন্ধ' if on else 'চালু'}।")
                    if a2.button("🗑️ অ্যাকাউন্ট মুছুন"):
                        users.pop(sel)
                        _save(f"Delete {sel}", f"{sel} মুছে ফেলা হয়েছে।")
                st.caption("Secrets-এর মূল admin/viewer অ্যাকাউন্ট আগের মতোই চলবে, সেগুলো এখানে দেখাবে না।")
