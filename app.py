import base64
import html
import io
import json
import os
import re
import shutil
from datetime import datetime

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pypdf import PdfReader

st.set_page_config(page_title="منصة إدارة أرباح المحطات", layout="wide")

st.markdown("""
<style>
    .stApp { direction: rtl; text-align: right; }
    h1, h2, h3, p, label, .stMarkdown { text-align: right !important; }
</style>
""", unsafe_allow_html=True)

VAT = 1.15
AR_TO_EN = str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬٪", "0123456789.,%")
REPORTS_DIR = "reports"
COMPANY_NAME = "شركة ويل للخدمات البترولية"

# لوجو الشركة: حط الصورة جنب app.py باسم logo.jpg
LOGO_CANDIDATES = ["logo.jpg", "logo.png", "1000934927.jpg"]

# ألوان لوجو ويل
PURPLE = "5E2A5C"
ORANGE = "E8A317"
GREEN = "8DC63F"
PURPLE_LIGHT = "F5EEF5"
ORANGE_LIGHT = "FDF3DC"

MODEL_LABELS = {
    "margin_per_liter": "نسبة من هامش الربح لكل لتر مباع",
    "net_profit": "نسبة من صافي ربح الوقود بعد المصاريف",
    "gross_sales": "نسبة من مجمل المبيعات قبل المصاريف",
    "gross_margin_share": "نسبة من مجمل ربح الوقود (مبيعات − مشتريات) قبل المصاريف",
}

VERIFIED_CONTRACTS = {
    "20967993020": {  # استراحة الوسام
        "name": "استراحة الوسام",
        "model": "margin_per_liter",
        "well_gas_pct": 13.334,
        "well_diesel_pct": 10.0,
        "well_profit_pct": 0.0,
        "well_gross_pct": 0.0,
        "well_margin_share_pct": 0.0,
        "well_rent_pct": 0.0,
        "finishing_rent_pct": 0.0,
        "finishing_from_fuel": False,
        "well_exp_pct": 0.0,
    },
    "20155413096": {  # المويه الجديد: 20% من هامش كل لتر (زي الإكسيل)
        "name": "المويه الجديد",
        "model": "margin_per_liter",
        "well_gas_pct": 20.0,
        "well_diesel_pct": 20.0,
        "well_profit_pct": 0.0,
        "well_gross_pct": 0.0,
        "well_margin_share_pct": 0.0,
        "well_rent_pct": 0.0,
        "finishing_rent_pct": 0.0,
        "finishing_from_fuel": False,
        "well_exp_pct": 0.0,
    },
}

PRODUCTS = ["بنزين 91", "بنزين 95", "بنزين 98", "ديزل"]
PRODUCT_KEYS = {"بنزين91": "بنزين 91", "بنزين95": "بنزين 95", "بنزين98": "بنزين 98", "ديزل": "ديزل"}
GAS_PRODUCTS = ["بنزين 91", "بنزين 95", "بنزين 98"]

# أسعار البيع الافتراضية (شامل الضريبة)
DEFAULT_SELL = {"بنزين 91": 2.18, "بنزين 95": 2.33, "بنزين 98": 0.0, "ديزل": 1.79}
# سعر المرجع لهامش ويل (شامل الضريبة)، افتراضياً نفس سعر البيع
DEFAULT_REF_SELL = {"بنزين 91": 2.18, "بنزين 95": 2.33, "بنزين 98": 0.0, "ديزل": 1.79}
DEFAULT_BUY = {"بنزين 91": 2.0075, "بنزين 95": 2.1575, "بنزين 98": 2.30, "ديزل": 1.7325}
DEFAULT_UNSUB_PRICE = {"بنزين 91": 2.0766, "بنزين 95": 2.2265, "بنزين 98": 0.0, "ديزل": 1.7497}

DEFAULT_EXPENSES = [
    ("الرواتب وأعباء العمالة", 0.0),
    ("الكهرباء والمياه", 0.0),
    ("أجور النقل", 0.0),
    ("الصيانة والرخص", 0.0),
    ("العمولات والرسوم البنكية", 0.0),
]

UNSUB_KEY = {"بنزين 91": "91", "بنزين 95": "95", "بنزين 98": "98", "ديزل": "d"}
# أعمدة إلزامية في نموذج المبيعات (للمخزون والتكلفة)
SALES_COLUMNS = ["المنتج", "رصيد أول المدة", "الوارد", "رصيد آخر المدة", "التبخر"]

MONEY = "#,##0.00"
PRICE = "0.0000"
PRICE4 = "0.0000"
PCT = "0.0%"
EXP_FMT = '#,##0.00;-#,##0.00;""'
THIN = Side(style="thin", color="BBBBBB")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_DARK = PatternFill("solid", start_color=PURPLE)
HDR_LIGHT = PatternFill("solid", start_color=PURPLE_LIGHT)
TOT_FILL = PatternFill("solid", start_color=ORANGE_LIGHT)
INP_FILL = PatternFill("solid", start_color="FFF8E1")
COLS = "ABCDEFGHIJ"


# ---------- دوال مساعدة ----------

def find_logo_path():
    for p in LOGO_CANDIDATES:
        if os.path.isfile(p):
            return p
    return None


def logo_data_uri():
    p = find_logo_path()
    if not p:
        return ""
    with open(p, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    mime = "image/png" if p.lower().endswith(".png") else "image/jpeg"
    return f"data:{mime};base64,{b64}"


def num(x):
    v = pd.to_numeric(x, errors="coerce")
    return 0.0 if pd.isna(v) else float(v)


def fm(x, d=2):
    return f"{x:,.{d}f}"


def normalize(text):
    text = text.translate(AR_TO_EN)
    text = re.sub(r"%\s*(\d+(?:\.\d+)?)", r"\1%", text)
    text = re.sub(r"(\d)\s+%", r"\1%", text)
    return re.sub(r"[ \t]+", " ", text)


def safe_name(s):
    return re.sub(r'[\\/:*?"<>|]', "_", str(s)).strip() or "غير محدد"


def name_from_file(filename):
    """اسم الملف من غير الامتداد"""
    return os.path.splitext(os.path.basename(filename))[0].strip()


def has_total(row):
    return row.astype(str).str.contains("اجمالي|إجمالي|المجموع|Total", case=False, regex=True).any()


def find_col_by(df, keys):
    for c in df.columns:
        if any(k in str(c).lower() for k in keys):
            return c
    return None


def date_candidates(df):
    scored = []
    for c in df.columns:
        if pd.api.types.is_numeric_dtype(df[c]):
            continue
        n = pd.to_datetime(df[c], errors="coerce").notna().sum()
        if n > 0:
            scored.append((n, c))
    scored.sort(reverse=True)
    return [c for _, c in scored]


def buy_price_info(inflow, buy_inc, unsub_liters, unsub_price_inc):
    issue = None
    sub_ex = buy_inc / VAT
    unsub_ex = unsub_price_inc / VAT

    if unsub_liters > inflow:
        issue = "الكمية غير المدعومة أكبر من إجمالي الوارد"
        unsub_liters = inflow
    if unsub_liters > 0 and unsub_price_inc <= 0:
        issue = "في كمية غير مدعومة بس سعرها صفر، اتحسبت بسعر المدعوم"
        unsub_ex = sub_ex

    sub_liters = max(0.0, inflow - unsub_liters)
    if inflow <= 0:
        avg_ex = sub_ex
    else:
        avg_ex = (sub_liters * sub_ex + unsub_liters * unsub_ex) / inflow

    return {
        "inflow": inflow, "sub_liters": sub_liters, "unsub_liters": unsub_liters,
        "sub_ex": sub_ex, "unsub_ex": unsub_ex, "avg_ex": avg_ex, "issue": issue,
    }


# ---------- قراءة العقد ----------

def read_contract(file):
    file.seek(0)
    raw = "".join(p.extract_text() or "" for p in PdfReader(file).pages)
    text = normalize(raw)
    terms = {}
    found, missing = [], []

    m = re.search(r"1-0\s*/\s*(\d{11})", text) or re.search(r"(?<!\d)(20\d{9})(?!\d)", text)
    terms["contract_no"] = m.group(1) if m else None

    if re.search(r"من هامش الربح\)?\s*عن كل لتر", text):
        terms["model"] = "margin_per_liter"
    elif re.search(r"من\s*مجمل\s*الارباح", text):
        terms["model"] = "gross_margin_share"
    elif "صافي الربح" in text:
        terms["model"] = "net_profit"
    elif re.search(r"من\s*(إجمالي|مجمل)?\s*(قيمة)?\s*المبيعات", text):
        terms["model"] = "gross_sales"

    verified = VERIFIED_CONTRACTS.get(terms["contract_no"])
    if verified:
        for key, value in verified.items():
            if key != "name":
                terms[key] = value
        found.append(f"عقد موثق: {verified['name']} (رقم {terms['contract_no']})")
    else:
        def grab(key, label, pattern):
            m = re.search(pattern, text)
            if m:
                terms[key] = float(m.group(1))
                found.append(f"{label}: {m.group(1)}")
            else:
                missing.append(label)

        grab("well_gas_pct", "نسبة البنزين من الهامش",
             r"(\d+(?:\.\d+)?)%\s*\)?\s*من هامش الربح\)?\s*عن كل لتر\s*بنزين")
        grab("well_diesel_pct", "نسبة الديزل من الهامش",
             r"(\d+(?:\.\d+)?)%\s*\)?\s*من هامش الربح\)?\s*عن كل لتر\s*ديزل")
        grab("well_profit_pct", "نسبة ويل من صافي الربح",
             r"(\d+(?:\.\d+)?)%\s*من إجمالي صافي الربح")
        grab("well_margin_share_pct", "نسبة ويل من مجمل ربح الوقود",
             r"(\d+(?:\.\d+)?)\s*%?\s*(?:\(.*?\))?\s*من مجمل الارباح")
        grab("well_gross_pct", "نسبة ويل من مجمل المبيعات",
             r"(\d+(?:\.\d+)?)\s*(?:%|في المية)\s*من\s*(?:إجمالي|مجمل)?\s*(?:قيمة)?\s*المبيعات")
        grab("well_rent_pct", "نسبة ويل من الإيجارات",
             r"نسبة\s*\(?\s*(\d+(?:\.\d+)?)%\)?\s*من قيمة ايرادات ايجارات المرافق")
        grab("finishing_rent_pct", "نسبة استقطاع الإيجارات للتشطيبات",
             r"(\d+(?:\.\d+)?)%\s*من قيمة ايرادات ايجارات مرافق المحطة")
        if re.search(r"خصم قيمة الاعمال من نسبة ارباح", text):
            terms["finishing_from_fuel"] = True

    if "model" in terms:
        found.append(f"طريقة الحساب في العقد: {MODEL_LABELS[terms['model']]}")
    else:
        missing.append("طريقة الحساب")
    return terms, found, missing


# ---------- قراءة نموذج المحطة ----------

def read_sales(file, sheet):
    file.seek(0)
    df = pd.read_excel(file, sheet_name=sheet)
    df.columns = [str(c).strip() for c in df.columns]
    missing_cols = [c for c in SALES_COLUMNS if c not in df.columns]
    if missing_cols:
        return None, missing_cols

    # عمود اللترات المباعة شامل التقييس (اختياري: لو مش موجود بيتحسب من الخزان)
    sold_col = next((c for c in df.columns if "اللترات المباعة" in c), None)
    has_cal = "التقييس" in df.columns

    result = {}
    for _, r in df.iterrows():
        if pd.isna(r["المنتج"]):
            continue
        key = str(r["المنتج"]).replace(" ", "").strip()
        if key not in PRODUCT_KEYS:
            continue
        opening = num(r["رصيد أول المدة"])
        inflow = num(r["الوارد"])
        closing = num(r["رصيد آخر المدة"])
        evap = num(r["التبخر"])
        cal = num(r["التقييس"]) if has_cal else 0.0

        out_of_tank = opening + inflow - closing                 # للتكلفة
        if sold_col is not None and not pd.isna(r[sold_col]):
            sold_before_cal = num(r[sold_col])                   # المكتوب في الشيت (شامل التقييس)
        else:
            sold_before_cal = out_of_tank - evap                 # لو مش مكتوب، بنحسبه من الخزان
        sold_net = sold_before_cal - cal                         # صافي اللترات اللي اتباعت فعلاً

        result[PRODUCT_KEYS[key]] = {
            "opening": opening, "inflow": inflow, "closing": closing,
            "out_of_tank": out_of_tank, "evap": evap, "cal": cal,
            "sold_before_cal": sold_before_cal, "sold_net": sold_net,
        }
    return result, []


def product_calc(d, sell_inc, ref_sell_inc, buy):
    sell_ex = sell_inc / VAT
    ref_ex = ref_sell_inc / VAT
    actual_incl = d["sold_net"] * sell_inc
    sales_ex = d["sold_net"] * sell_ex
    cogs = d["out_of_tank"] * buy["avg_ex"]
    return {
        "sell_ex": sell_ex,
        "avg_ex": buy["avg_ex"],
        "margin_l": ref_ex - buy["avg_ex"],
        "actual_incl": actual_incl,
        "sales": sales_ex,
        "cogs": cogs,
        "gross": sales_ex - cogs,
    }


# ---------- تنسيق التقرير (HTML) ----------

def table_html(headers, rows, bold_rows=(), total_row=False):
    head = "".join(f"<th>{h}</th>" for h in headers)
    body = ""
    for i, r in enumerate(rows):
        cls = " class='tot'" if (total_row and i == len(rows) - 1) or i in bold_rows else ""
        cells = "".join(f"<td>{c}</td>" for c in r)
        body += f"<tr{cls}>{cells}</tr>"
    return f"<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>"


def kpi_html(cards):
    out = ""
    for label, value, extra in cards:
        out += (f"<div class='kpi'><div class='kl'>{label}</div>"
                f"<div class='kv'>{value}</div><div class='ks'>{extra}</div></div>")
    return f"<div class='kpis'>{out}</div>"


def list_html(items):
    if not items:
        return "<p class='muted'>مفيش نصايح لهذه الفترة</p>"
    return "<ul class='tips'>" + "".join(f"<li>{t}</li>" for t in items) + "</ul>"


def build_report_html(station, period, contract_no, model_label, kpis, sections):
    report_date = datetime.now().strftime("%Y-%m-%d")
    logo = logo_data_uri()
    logo_top = f"<img class='logo' src='{logo}'>" if logo else ""
    watermark = f"<div class='wm'><img src='{logo}'></div>" if logo else ""
    body = ""
    for title, content in sections:
        body += f"<h2>{title}</h2>{content}"
    return f"""<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head>
<meta charset="utf-8">
<title>{html.escape(station)} - {html.escape(period)}</title>
<style>
  @page {{ size: A4; margin: 12mm; }}
  * {{ -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  body {{ font-family: Tahoma, Arial, sans-serif; color: #2b2b2b; direction: rtl;
         font-size: 12px; margin: 0; padding: 16px; background: #fff; position: relative; }}
  .wm {{ position: fixed; top: 50%; left: 50%; transform: translate(-50%, -50%);
        width: 65%; opacity: 0.07; z-index: 0; pointer-events: none; }}
  .wm img {{ width: 100%; }}
  .content {{ position: relative; z-index: 1; }}
  .header {{ text-align: center; border-bottom: 3px solid #{PURPLE};
            padding-bottom: 8px; margin-bottom: 10px; }}
  .header .logo {{ height: 56px; margin-bottom: 4px; }}
  .header .station {{ font-size: 24px; font-weight: bold; color: #{PURPLE}; margin-top: 2px; }}
  .header .co {{ font-size: 12px; color: #{ORANGE}; font-weight: bold; margin-top: 3px; }}
  .meta {{ font-size: 11px; color: #444; margin-bottom: 10px; text-align: center;
          background: #{PURPLE_LIGHT}; border-radius: 4px; padding: 6px; }}
  .meta b {{ color: #{PURPLE}; }}
  .kpis {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; margin-bottom: 6px; }}
  .kpi {{ border: 1px solid #e6dbe6; border-top: 4px solid #{ORANGE}; border-radius: 6px;
         padding: 8px; background: #fff; text-align: center; }}
  .kl {{ font-size: 10px; color: #666; }}
  .kv {{ font-size: 15px; font-weight: bold; color: #{PURPLE}; margin: 2px 0; }}
  .ks {{ font-size: 10px; color: #888; }}
  h2 {{ font-size: 12px; background: #{PURPLE}; color: #fff; padding: 4px 10px;
       margin: 12px 0 5px; page-break-after: avoid; border-radius: 3px;
       border-right: 6px solid #{ORANGE}; }}
  table {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; page-break-inside: avoid; background: #fff; }}
  th, td {{ border: 1px solid #ddd; padding: 4px 6px; text-align: center; font-size: 11px; }}
  th {{ background: #{PURPLE_LIGHT}; color: #{PURPLE}; }}
  tr.tot td {{ font-weight: bold; background: #{ORANGE_LIGHT}; }}
  .up {{ color: #2e7d32; font-weight: bold; }}
  .down {{ color: #b71c1c; font-weight: bold; }}
  .tips li {{ margin: 4px 0; line-height: 1.6; }}
  .note {{ font-size: 10px; color: #777; margin-top: 8px; text-align: center; }}
  .sign {{ display: flex; justify-content: space-between; margin-top: 30px; }}
  .sign div {{ width: 28%; text-align: center; border-top: 2px solid #{ORANGE}; padding-top: 5px; color: #{PURPLE}; }}
  .muted {{ color: #888; }}
  @media print {{ body {{ padding: 0; }} }}
</style>
</head>
<body>
  {watermark}
  <div class="content">
    <div class="header">
      {logo_top}
      <div class="station">{html.escape(station)}</div>
      <div class="co">{html.escape(COMPANY_NAME)} &nbsp;|&nbsp; تقرير أرباح المحطة</div>
    </div>
    <div class="meta">
      <b>الفترة:</b> {html.escape(period)} &nbsp;|&nbsp;
      <b>رقم العقد:</b> {html.escape(contract_no)} &nbsp;|&nbsp;
      <b>تاريخ التقرير:</b> {report_date}<br>
      <b>طريقة توزيع الشريك:</b> {html.escape(model_label)}
    </div>

    {kpi_html(kpis)}

    {body}

    <div class="sign"><div>إعداد</div><div>مراجعة</div><div>اعتماد</div></div>
    <p class="note">المبالغ بالريال السعودي. الضريبة (15%) بتتطرح من المبيعات قبل حساب الربح لأنها مش ربح.</p>
  </div>
</body>
</html>"""


# ---------- تصدير Excel بمعادلات ----------

def add_logo_excel(ws):
    p = find_logo_path()
    if not p:
        return
    try:
        from openpyxl.drawing.image import Image as XLImage
        img = XLImage(p)
        img.width, img.height = 150, 70
        ws.add_image(img, "A1")
    except Exception:
        pass


def build_excel(station, period, contract_no, model, inp, prev_tot, prev_period, tips):
    wb = Workbook()
    ws = wb.active
    ws.title = "التقرير"
    wi = wb.create_sheet("المدخلات")
    for sh in (ws, wi):
        sh.sheet_view.rightToLeft = True

    def put(sh, ref, value, fmt=None, bold=False, fill=None, color="000000", size=10,
            align="center", wrap=True, border=True):
        c = sh[ref]
        c.value = value
        if fmt:
            c.number_format = fmt
        c.font = Font(bold=bold, color=color, size=size)
        if fill is not None:
            c.fill = fill
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
        if border:
            c.border = BOX
        return c

    # ===== شيت المدخلات =====
    I = {}
    put(wi, "A1", "المدخلات: عدّل الخانات الصفراء والتقرير بيتحدث لوحده", bold=True, size=12,
        align="right", border=False)
    put(wi, "A3", "البند", bold=True, fill=HDR_DARK, color="FFFFFF")
    for j, p in enumerate(PRODUCTS):
        put(wi, f"{COLS[j + 1]}3", p, bold=True, fill=HDR_DARK, color="FFFFFF")

    prod_rows = [
        ("opening", "رصيد أول المدة (لتر)", MONEY),
        ("inflow", "الوارد (لتر)", MONEY),
        ("closing", "رصيد آخر المدة (لتر)", MONEY),
        ("evap", "التبخر (لتر)", MONEY),
        ("sold_bc", "اللترات المباعة شامل التقييس (لتر)", MONEY),
        ("cal", "التقييس (لتر)", MONEY),
        ("sell", "سعر البيع (شامل)", PRICE),
        ("ref", "سعر المرجع لهامش ويل (شامل)", PRICE),
        ("buy", "سعر الشراء المدعوم (شامل)", PRICE),
        ("unsub_l", "كمية غير مدعومة (لتر)", MONEY),
        ("unsub_p", "سعر الشراء غير المدعوم (شامل)", PRICE),
    ]
    for i, (key, label, fmt) in enumerate(prod_rows):
        r = 4 + i
        put(wi, f"A{r}", label, align="right")
        for j, p in enumerate(PRODUCTS):
            col = COLS[j + 1]
            put(wi, f"{col}{r}", inp[key][p], fmt=fmt, fill=INP_FILL)
            I[(key, p)] = f"'المدخلات'!${col}${r}"

    srow = 4 + len(prod_rows) + 1
    put(wi, f"A{srow}", "الإعدادات", bold=True, fill=HDR_LIGHT, align="right")
    settings = [
        ("model_label", "طريقة حساب نصيب ويل", MODEL_LABELS[model], None),
        ("gas_pct", "نسبة ويل من هامش البنزين (%)", inp["gas_pct"], "0.000"),
        ("dz_pct", "نسبة ويل من هامش الديزل (%)", inp["dz_pct"], "0.000"),
        ("margin_share_pct", "نسبة ويل من مجمل ربح الوقود (%)", inp["margin_share_pct"], "0.000"),
        ("gross_sales_pct", "نسبة ويل من مجمل المبيعات (%)", inp["gross_sales_pct"], "0.000"),
        ("net_pct", "نسبة ويل من صافي الربح (%)", inp["net_pct"], "0.000"),
        ("well_exp_pct", "نسبة ويل من المصاريف (%)", inp["well_exp_pct"], "0.00"),
        ("rent", "إيرادات إيجارات المرافق", inp["rent"], MONEY),
        ("rent_pct", "نسبة ويل من الإيجارات (%)", inp["rent_pct"], "0.00"),
        ("fin", "رصيد التشطيبات المتبقي لويل", inp["fin"], MONEY),
        ("fin_rent_pct", "نسبة استقطاع الإيجارات للتشطيبات (%)", inp["fin_rent_pct"], "0.00"),
        ("fin_from_fuel", "خصم التشطيبات من حصة المالك من الوقود (1 نعم / 0 لا)",
         inp["fin_from_fuel"], "0"),
    ]
    for i, (key, label, val, fmt) in enumerate(settings):
        r = srow + 1 + i
        put(wi, f"A{r}", label, align="right")
        put(wi, f"B{r}", val, fmt=fmt, fill=INP_FILL)
        I[key] = f"'المدخلات'!$B${r}"

    er = srow + 1 + len(settings) + 1
    put(wi, f"A{er}", "المصاريف التشغيلية (اكتب مصروف جديد في الصفوف الفاضية)",
        bold=True, fill=HDR_LIGHT, align="right")
    er += 1
    file_row = er
    put(wi, f"A{er}", "مصاريف من ملف المصاريف المرفوع", align="right")
    put(wi, f"B{er}", inp["file_exp"], fmt=MONEY, fill=INP_FILL)
    I["file_exp"] = f"'المدخلات'!$B${file_row}"
    er += 1
    manual_rows_inputs = list(inp["manual"]) + [("", None)] * 10
    exp_input_rows = []
    for nm, amt in manual_rows_inputs:
        put(wi, f"A{er}", nm, align="right", fill=INP_FILL)
        put(wi, f"B{er}", amt, fmt=MONEY, fill=INP_FILL)
        exp_input_rows.append(er)
        er += 1
    first_m, last_m = exp_input_rows[0], exp_input_rows[-1]
    put(wi, f"A{er}", "إجمالي المصاريف التشغيلية", bold=True, align="right")
    put(wi, f"B{er}", f"=B{file_row}+SUM(B{first_m}:B{last_m})", fmt=MONEY, bold=True)
    I["opex"] = f"'المدخلات'!$B${er}"

    wi.column_dimensions["A"].width = 52
    for col in "BCDE":
        wi.column_dimensions[col].width = 18

    # ===== شيت التقرير =====
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 46
    for col in "BCDEFGH":
        ws.column_dimensions[col].width = 17

    add_logo_excel(ws)

    st_row = {"r": 4}
    V = {}

    def merge_line(text, fill=None, color="000000", bold=False, size=10, height=None, align="right"):
        r = st_row["r"]
        ws.merge_cells(f"A{r}:H{r}")
        put(ws, f"A{r}", text, bold=bold, fill=fill, color=color, size=size, align=align, border=False)
        if height:
            ws.row_dimensions[r].height = height
        st_row["r"] += 1
        return r

    def section(title):
        st_row["r"] += 1
        merge_line(title, fill=HDR_DARK, color="FFFFFF", bold=True, size=11, height=20, align="right")

    def header(cols):
        r = st_row["r"]
        for j, h in enumerate(cols):
            put(ws, f"{COLS[j]}{r}", h, bold=True, fill=HDR_LIGHT, color=PURPLE)
        ws.row_dimensions[r].height = 36
        st_row["r"] += 1

    def row(cells, fmts=None, bold=False, total=False):
        r = st_row["r"]
        for j, v in enumerate(cells):
            fmt = fmts[j] if fmts and j < len(fmts) else None
            put(ws, f"{COLS[j]}{r}", v, fmt=fmt, bold=bold or total,
                fill=TOT_FILL if total else None, align="right" if j == 0 else "center")
        st_row["r"] += 1
        return r

    # عنوان التقرير: اسم المحطة في النص
    merge_line(station, color=PURPLE, bold=True, size=20, height=34, align="center")
    merge_line(f"{COMPANY_NAME}  |  تقرير أرباح المحطة", color=ORANGE, bold=True, size=10, align="center")
    merge_line(f"الفترة: {period}   |   رقم العقد: {contract_no}   |   "
               f"تاريخ التقرير: {datetime.now().strftime('%Y-%m-%d')}", color="444444", align="center")
    merge_line(f"طريقة توزيع الشريك: {MODEL_LABELS[model]}", color="444444", align="center")
    st_row["r"] += 1

    kpi_r = st_row["r"]
    kpi_pairs = [("A", "B"), ("C", "D"), ("E", "F"), ("G", "H")]
    kpi_defs = [("مبلغ المبيعات الفعلي (شامل)", "actual_tot"), ("إجمالي الربح", "gross"),
                ("صافي ويل", "well_total"), ("صافي الشريك", "lessor_total")]
    for (c1, c2), (label, _) in zip(kpi_pairs, kpi_defs):
        ws.merge_cells(f"{c1}{kpi_r}:{c2}{kpi_r}")
        ws.merge_cells(f"{c1}{kpi_r + 1}:{c2}{kpi_r + 1}")
        put(ws, f"{c1}{kpi_r}", label, fill=HDR_LIGHT, size=9, color=PURPLE)
    ws.row_dimensions[kpi_r + 1].height = 26
    st_row["r"] = kpi_r + 3

    # 1) الوقود
    section("1) الوقود لكل منتج")
    header(["المنتج", "اللترات المباعة (شامل التقييس)", "التقييس", "صافي اللترات المباعة",
            "سعر البيع (شامل)", "مبلغ المبيعات الفعلي (شامل)"])
    fuel_row = {}
    for p in PRODUCTS:
        r = st_row["r"]
        fuel_row[p] = r
        row([p,
             f"={I[('sold_bc', p)]}",
             f"={I[('cal', p)]}",
             f"=B{r}-C{r}",
             f"={I[('sell', p)]}",
             f"=D{r}*E{r}"],
            [None, MONEY, MONEY, MONEY, PRICE, MONEY])
    f1, f4 = fuel_row[PRODUCTS[0]], fuel_row[PRODUCTS[-1]]
    tr = row(["الإجمالي", f"=SUM(B{f1}:B{f4})", f"=SUM(C{f1}:C{f4})", f"=SUM(D{f1}:D{f4})", "",
              f"=SUM(F{f1}:F{f4})"], [None, MONEY, MONEY, MONEY, None, MONEY], total=True)
    V["actual_tot"] = f"F{tr}"

    # 2) المخزون
    section("2) المخزون وتكلفة البضاعة المباعة")
    header(["المنتج", "رصيد أول", "الوارد", "التبخر", "رصيد آخر",
            "الصافي للتكلفة (أول + وارد − آخر)", "سعر الشراء قبل الضريبة", "إجمالي تكلفة البضاعة"])
    stock_row, avg_cell = {}, {}
    for p in PRODUCTS:
        r = st_row["r"]
        stock_row[p] = r
        inflow = I[("inflow", p)]
        buy = I[("buy", p)]
        unl = I[("unsub_l", p)]
        unp = I[("unsub_p", p)]
        sub = f"({buy}/1.15)"
        unsub_ex = f"({unp}/1.15)"
        ul = f"MIN({unl},{inflow})"
        avg = f"=IF({inflow}<=0,{sub},(({inflow}-{ul})*{sub}+{ul}*IF({unp}<=0,{sub},{unsub_ex}))/{inflow})"
        row([p,
             f"={I[('opening', p)]}",
             f"={inflow}",
             f"={I[('evap', p)]}",
             f"={I[('closing', p)]}",
             f"=B{r}+C{r}-E{r}",
             avg,
             f"=F{r}*G{r}"],
            [None, MONEY, MONEY, MONEY, MONEY, MONEY, PRICE, MONEY])
        avg_cell[p] = f"G{r}"
    s1, s4 = stock_row[PRODUCTS[0]], stock_row[PRODUCTS[-1]]
    tr2 = row(["الإجمالي", f"=SUM(B{s1}:B{s4})", f"=SUM(C{s1}:C{s4})", f"=SUM(D{s1}:D{s4})",
               f"=SUM(E{s1}:E{s4})", f"=SUM(F{s1}:F{s4})", "", f"=SUM(H{s1}:H{s4})"],
              [None, MONEY, MONEY, MONEY, MONEY, MONEY, None, MONEY], total=True)
    cogs_tot_cell = f"H{tr2}"

    # 3) الربح والتوزيع
    section("3) الربح والتوزيع")
    header(["البند", "المبلغ (ريال)"])

    def val(key, label, formula, bold=False):
        r = st_row["r"]
        row([label, formula], [None, MONEY], bold=bold)
        V[key] = f"B{r}"
        return r

    gas_terms = "+".join(f"D{fuel_row[p]}*({I[('ref', p)]}/1.15-{avg_cell[p]})" for p in GAS_PRODUCTS)
    dz_term = f"D{fuel_row['ديزل']}*({I[('ref', 'ديزل')]}/1.15-{avg_cell['ديزل']})"

    val("actual", "مبلغ المبيعات الفعلي (شامل الضريبة)", f"={V['actual_tot']}")
    val("sales", "المبيعات قبل الضريبة", f"={V['actual']}/1.15")
    val("vat", "ضريبة القيمة المضافة (مش ربح)", f"={V['actual']}-{V['sales']}")
    val("cogs", "تكلفة البضاعة المباعة", f"={cogs_tot_cell}")
    val("gross", "إجمالي الربح", f"={V['sales']}-{V['cogs']}", bold=True)
    val("opex", "المصاريف التشغيلية", f"={I['opex']}")
    val("net", "صافي ربح المحطة", f"={V['gross']}-{V['opex']}", bold=True)

    if model == "margin_per_liter":
        wb_formula = f"=({gas_terms})*{I['gas_pct']}/100+({dz_term})*{I['dz_pct']}/100"
    elif model == "gross_margin_share":
        wb_formula = f"={V['gross']}*{I['margin_share_pct']}/100"
    elif model == "net_profit":
        wb_formula = f"={V['net']}*{I['net_pct']}/100"
    else:
        wb_formula = f"={V['sales']}*{I['gross_sales_pct']}/100"
    val("well_before", "نسبة ويل قبل مصاريفه", wb_formula)
    val("owner_before", "نسبة الشريك قبل المصاريف", f"={V['gross']}-{V['well_before']}")

    if model in ("margin_per_liter", "gross_margin_share"):
        we_formula = f"={V['opex']}*{I['well_exp_pct']}/100"
    else:
        we_formula = "=0"
    val("well_exp", "نصيب ويل من المصاريف", we_formula)
    val("owner_exp", "نصيب الشريك من المصاريف", f"={V['opex']}-{V['well_exp']}")
    val("well_fuel", "صافي نسبة ويل بعد المصاريف", f"={V['well_before']}-{V['well_exp']}", bold=True)
    val("lessor_fuel", "صافي نسبة الشريك بعد المصاريف",
        f"={V['owner_before']}-{V['owner_exp']}", bold=True)

    val("well_rent", "حصة ويل من الإيجارات", f"={I['rent']}*{I['rent_pct']}/100")
    val("lessor_rent", "حصة الشريك من الإيجارات", f"={I['rent']}-{V['well_rent']}")
    val("fuel_ded", "استقطاع التشطيبات من الوقود (لصالح ويل)",
        f"=IF({I['fin_from_fuel']}=1,MIN(MAX(0,{I['fin']}),MAX(0,{V['lessor_fuel']})),0)")
    val("rent_ded", "استقطاع التشطيبات من الإيجارات (لصالح ويل)",
        f"=MIN(MAX(0,{I['fin']})-{V['fuel_ded']},MAX(0,{I['rent']}*{I['fin_rent_pct']}/100))")
    val("well_total", "إجمالي ويل النهائي",
        f"={V['well_fuel']}+{V['well_rent']}+{V['fuel_ded']}+{V['rent_ded']}", bold=True)
    val("lessor_total", "إجمالي الشريك النهائي",
        f"=({V['lessor_fuel']}-{V['fuel_ded']})+({V['lessor_rent']}-{V['rent_ded']})", bold=True)
    val("check", "فرق التحقق (لازم يبقى صفر)",
        f"=ROUND({V['well_total']}+{V['lessor_total']}-({V['net']}+{I['rent']}),2)")

    # 4) تفاصيل المصاريف
    section("4) تفاصيل المصاريف")
    header(["البند", "المبلغ (ريال)"])
    row(["المصاريف من ملف المصاريف المرفوع", f"={I['file_exp']}"], [None, MONEY])
    for ir in exp_input_rows:
        ref = f"'المدخلات'!$A${ir}"
        amt_ref = f"'المدخلات'!$B${ir}"
        row([f'=IF({ref}="","",{ref})', f"={amt_ref}"], [None, EXP_FMT])
    row(["إجمالي المصاريف التشغيلية", f"={I['opex']}"], [None, MONEY], total=True)

    # 5) ربح كل منتج
    section("5) ربح كل منتج")
    header(["المنتج", "إجمالي الربح (ريال)", "ربح اللتر (قبل الضريبة)", "نسبته من الإجمالي"])
    for p in PRODUCTS:
        r = st_row["r"]
        fr = fuel_row[p]
        sr = stock_row[p]
        row([p,
             f"=(F{fr}/1.15)-H{sr}",
             f"=IF(D{fr}>0,B{r}/D{fr},0)",
             f"=IF({V['gross']}=0,0,B{r}/{V['gross']})"],
            [None, MONEY, PRICE4, PCT])

    # 6) مقارنة
    cmp_title = (f"6) مقارنة بـ {prev_period}" if prev_period
                 else "6) مقارنة بالفترة السابقة (مفيش تقرير محفوظ قبله لسه)")
    section(cmp_title)
    header(["البند", "الفترة الحالية", "الفترة السابقة", "الفرق"])
    cmp_items = [
        ("المبيعات قبل الضريبة", "sales", "sales"),
        ("تكلفة البضاعة", "cogs", "cogs"),
        ("إجمالي الربح", "gross", "gross"),
        ("حصة ويل النهائية", "well_total", "well_total"),
        ("حصة الشريك النهائية", "lessor_total", "lessor_total"),
    ]
    for label, key, pk in cmp_items:
        r = st_row["r"]
        pv = prev_tot.get(pk)
        row([label, f"={V[key]}", pv if pv is not None else "—",
             f'=IF(ISNUMBER(C{r}),B{r}-C{r},"—")'],
            [None, MONEY, MONEY, MONEY])

    # 7) نصايح
    section("7) نصايح تحسين")
    for t in tips:
        merge_line("• " + t, height=30)

    # ---- قيم الـ KPI ----
    for (c1, c2), (_, key) in zip(kpi_pairs, kpi_defs):
        put(ws, f"{c1}{kpi_r + 1}", f"={V[key]}", fmt=MONEY, bold=True, size=14, color=PURPLE,
            fill=HDR_LIGHT, border=False)

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "portrait"
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def try_pdf(html_str):
    try:
        from weasyprint import HTML
        return HTML(string=html_str).write_pdf()
    except Exception:
        return None


def save_to_history(station, period, contract_no, model_label, cards,
                    report_html, xlsx_bytes, pdf_bytes, extra_files, meta_totals):
    now = datetime.now()
    folder_name = f"{safe_name(period)}_{now:%Y%m%d_%H%M%S}"
    folder = os.path.join(REPORTS_DIR, safe_name(station), folder_name)
    os.makedirs(folder, exist_ok=True)

    with open(os.path.join(folder, "report.html"), "wb") as f:
        f.write(report_html.encode("utf-8"))
    with open(os.path.join(folder, "report.xlsx"), "wb") as f:
        f.write(xlsx_bytes)
    if pdf_bytes:
        with open(os.path.join(folder, "report.pdf"), "wb") as f:
            f.write(pdf_bytes)
    for fname, data in extra_files.items():
        if data:
            with open(os.path.join(folder, fname), "wb") as f:
                f.write(data)

    meta = {
        "station": station,
        "period": period,
        "contract_no": contract_no,
        "model_label": model_label,
        "saved_at": now.isoformat(timespec="seconds"),
        "folder": folder_name,
        "has_pdf": bool(pdf_bytes),
        "files": [fn for fn, d in extra_files.items() if d],
        "totals": meta_totals,
    }
    with open(os.path.join(folder, "meta.json"), "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)
    return folder


def load_history():
    history = {}
    if not os.path.isdir(REPORTS_DIR):
        return history
    for station_dir in os.listdir(REPORTS_DIR):
        spath = os.path.join(REPORTS_DIR, station_dir)
        if not os.path.isdir(spath):
            continue
        items = []
        for fdir in os.listdir(spath):
            meta_path = os.path.join(spath, fdir, "meta.json")
            if os.path.isfile(meta_path):
                with open(meta_path, encoding="utf-8") as f:
                    meta = json.load(f)
                meta["_path"] = os.path.join(spath, fdir)
                items.append(meta)
        items.sort(key=lambda m: m.get("saved_at", ""), reverse=True)
        if items:
            history[station_dir] = items
    return history


def find_prev_report(station_name, current_period):
    items = load_history().get(safe_name(station_name), [])
    for m in items:
        if m.get("period") != current_period:
            return m
    return None


# ---------- الشريط الجانبي ----------

with st.sidebar:
    logo_file = find_logo_path()
    if logo_file:
        st.image(logo_file, use_container_width=True)
    st.header("1️⃣ رفع الملفات")
    contract_file = st.file_uploader("ارفع ملف العقد (PDF)", type=["pdf"])
    sales_file = st.file_uploader("ارفع نموذج مبيعات المحطة (XLSX)", type=["xlsx"])
    st.caption("اسم التقرير هيكون نفس اسم ملف المبيعات اللي بترفعه.")
    expenses_file = st.file_uploader("ارفع ملف المصاريف (XLSX) - اختياري", type=["xlsx"])

    st.header("2️⃣ سعر البيع الفعلي (شامل الضريبة)")
    SELL = {}
    for p in PRODUCTS:
        SELL[p] = st.number_input(f"سعر بيع {p}", value=DEFAULT_SELL[p], step=0.01, format="%.4f",
                                  key=f"sell_{UNSUB_KEY[p]}")

    st.header("3️⃣ سعر المرجع لهامش ويل (شامل الضريبة)")
    REF = {}
    for p in PRODUCTS:
        REF[p] = st.number_input(f"سعر المرجع لهامش {p}", value=DEFAULT_REF_SELL[p], step=0.01,
                                 format="%.4f", key=f"ref_{UNSUB_KEY[p]}")

    st.header("4️⃣ سعر الشراء المدعوم (شامل الضريبة)")
    BUYIN = {}
    for p in PRODUCTS:
        BUYIN[p] = st.number_input(f"سعر شراء {p} المدعوم", value=DEFAULT_BUY[p], step=0.0001,
                                   format="%.4f", key=f"buy_{UNSUB_KEY[p]}")

    st.header("5️⃣ مشتريات بسعر غير مدعوم")
    st.caption("اكتب الكمية غير المدعومة. سعرها متحط تلقائي، وتقدر تعدّله.")
    unsub = {}
    for p in PRODUCTS:
        st.markdown(f"**{p}**")
        u_l = st.number_input(f"كمية غير مدعومة - {p} (لتر)", value=0.0, step=100.0,
                              min_value=0.0, format="%.2f", key=f"ul_{UNSUB_KEY[p]}")
        u_p = st.number_input(f"سعر شراء غير مدعوم - {p} (شامل)", value=DEFAULT_UNSUB_PRICE[p],
                              step=0.01, min_value=0.0, format="%.4f", key=f"up_{UNSUB_KEY[p]}")
        unsub[p] = (u_l, u_p)

st.title("⛽ منصة حساب أرباح محطات الوقود وتوزيع العقود")

tab_report, tab_history = st.tabs(["📄 التقرير الحالي", "🗂️ السجل المحفوظ"])

with tab_report:
    # ---------- العقد ----------

    terms, found, missing = {}, [], []
    if contract_file is not None:
        try:
            terms, found, missing = read_contract(contract_file)
        except Exception as e:
            st.error(f"تعذر قراءة ملف العقد: {e}")

    cid = terms.get("contract_no") or "manual"

    def tv(key, default):
        v = terms.get(key)
        return default if v is None else v

    if contract_file is not None:
        if terms.get("contract_no"):
            st.success(f"✅ تم قراءة العقد رقم {terms['contract_no']}")
        else:
            st.warning("⚠️ مالقيتش رقم العقد. اختار الطريقة يدوياً تحت")
        with st.expander("📑 اللي قرأه البرنامج من العقد", expanded=False):
            for f in found:
                st.write("✅ " + f)
            for m_ in missing:
                st.write("❌ ما لقيتش: " + m_ + " (أدخله يدوياً)")

    # ---------- نموذج المبيعات ----------

    sales = {}
    st.divider()
    st.subheader("⛽ حركة الخزانات (من نموذج المحطة)")

    if sales_file is not None:
        try:
            sales_file.seek(0)
            sheet = st.selectbox("اختر الشيت:", pd.ExcelFile(sales_file).sheet_names)
            sales, miss_cols = read_sales(sales_file, sheet)
            if sales is None:
                st.error(f"أسماء الأعمدة دي مش موجودة في الشيت: {', '.join(miss_cols)}")
                sales = {}
            else:
                st.success("✅ تم قراءة النموذج")
        except Exception as e:
            st.error(f"تعذر قراءة نموذج المبيعات: {e}")
    else:
        st.info("ارفع نموذج المبيعات من الشريط الجانبي")

    ZERO = {k: 0.0 for k in ["opening", "inflow", "closing", "out_of_tank", "evap", "cal",
                             "sold_before_cal", "sold_net"]}
    D = {p: sales.get(p, ZERO) for p in PRODUCTS}

    # ---------- أسعار الشراء ----------

    BUY = {}
    for p in PRODUCTS:
        u_l, u_p = unsub[p]
        BUY[p] = buy_price_info(D[p]["inflow"], BUYIN[p], u_l, u_p)

    if sales:
        st.subheader("🧮 أسعار الشراء والتوزيع بين المدعوم وغير المدعوم")
        buy_rows = []
        for p in PRODUCTS:
            b = BUY[p]
            buy_rows.append({
                "المنتج": p,
                "إجمالي الوارد (لتر)": b["inflow"],
                "مدعوم (لتر)": b["sub_liters"],
                "غير مدعوم (لتر)": b["unsub_liters"],
                "سعر المدعوم قبل الضريبة": b["sub_ex"],
                "سعر غير المدعوم قبل الضريبة": b["unsub_ex"],
                "متوسط سعر الشراء قبل الضريبة": b["avg_ex"],
            })
        st.dataframe(
            pd.DataFrame(buy_rows).style.format({
                "إجمالي الوارد (لتر)": "{:,.2f}", "مدعوم (لتر)": "{:,.2f}",
                "غير مدعوم (لتر)": "{:,.2f}", "سعر المدعوم قبل الضريبة": "{:,.4f}",
                "سعر غير المدعوم قبل الضريبة": "{:,.4f}", "متوسط سعر الشراء قبل الضريبة": "{:,.4f}",
            }),
            hide_index=True, use_container_width=True,
        )
        for p in PRODUCTS:
            if BUY[p]["issue"]:
                st.warning(f"⚠️ {p}: {BUY[p]['issue']}. راجع الأرقام")

    # ---------- المصاريف والإعدادات ----------

    chosen_month = "كل الشهور"
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("📋 بيانات المحطة والعقد")
        default_name = name_from_file(sales_file.name) if sales_file else "محطة"
        name_key = f"name_{cid}_{sales_file.name if sales_file else 'none'}"
        station_name = st.text_input("اسم التقرير (بيتحدد من اسم ملف المبيعات)",
                                     value=default_name, key=name_key)

        model_keys = list(MODEL_LABELS.keys())
        detected = terms.get("model", "net_profit")
        model = st.radio(
            "طريقة حساب نصيب شركة ويل (الخيارات المتاحة):",
            model_keys,
            index=model_keys.index(detected),
            format_func=lambda k: MODEL_LABELS[k],
            key=f"model_{cid}",
        )
        if model != detected:
            st.caption("⚠️ الطريقة دي مش هي اللي البرنامج لقاها في العقد. اتأكد إنها الصح.")

        well_gas_pct = well_diesel_pct = well_profit_pct = well_gross_pct = well_margin_share_pct = 0.0
        if model == "margin_per_liter":
            well_gas_pct = st.number_input(
                "نسبة ويل من هامش البنزين (91 و95 و98) (%)", value=float(tv("well_gas_pct", 0.0)),
                step=0.001, format="%.3f", key=f"wg_{cid}",
            )
            well_diesel_pct = st.number_input(
                "نسبة ويل من هامش الديزل (%)", value=float(tv("well_diesel_pct", 0.0)),
                step=0.001, format="%.3f", key=f"wd_{cid}",
            )
        elif model == "gross_margin_share":
            well_margin_share_pct = st.number_input(
                "نسبة ويل من مجمل ربح الوقود (%)", value=float(tv("well_margin_share_pct", 20.0)),
                step=0.5, format="%.3f", key=f"wms_{cid}",
            )
        elif model == "net_profit":
            well_profit_pct = st.number_input(
                "نسبة ويل من صافي ربح الوقود (%)", value=float(tv("well_profit_pct", 25.0)),
                step=0.5, format="%.3f", key=f"wp_{cid}",
            )
        else:
            well_gross_pct = st.number_input(
                "نسبة ويل من مجمل المبيعات قبل المصاريف (%)", value=float(tv("well_gross_pct", 0.0)),
                step=0.001, format="%.3f", key=f"wgr_{cid}",
            )

        rent_income = st.number_input(
            "إجمالي إيرادات إيجارات المرافق (ريال)", value=0.0, step=100.0, key=f"rent_{cid}",
        )
        well_rent_pct = st.number_input(
            "نسبة ويل من إيجارات المرافق (%)", value=float(tv("well_rent_pct", 0.0)),
            step=0.5, format="%.2f", key=f"wr_{cid}",
        )

    with col2:
        st.subheader("💸 المصروفات التشغيلية")
        file_exp_total = 0.0

        if expenses_file is not None:
            try:
                expenses_file.seek(0)
                exp_sheet = st.selectbox("اختر شيت المصاريف:", pd.ExcelFile(expenses_file).sheet_names)
                expenses_file.seek(0)
                exp_df = pd.read_excel(expenses_file, sheet_name=exp_sheet)
                exp_df = exp_df.dropna(how="all").dropna(axis=1, how="all")
                exp_df.columns = [str(c).strip() for c in exp_df.columns]
                exp_df = exp_df[~exp_df.apply(has_total, axis=1)].copy()

                dcands = date_candidates(exp_df)
                if not dcands:
                    st.error("مالقيتش عمود تاريخ في ملف المصاريف")
                else:
                    date_col = st.selectbox("عمود التاريخ:", dcands, index=0, key=f"dcol_{cid}")
                    exp_df["_month"] = pd.to_datetime(exp_df[date_col], errors="coerce").dt.strftime("%Y-%m")
                    exp_df = exp_df[exp_df["_month"].notna()].copy()

                    debit_col = find_col_by(exp_df, ["debit", "مدين"])
                    credit_col = find_col_by(exp_df, ["credit", "دائن"])
                    if debit_col is not None and credit_col is not None:
                        exp_df["_amt"] = exp_df[debit_col].map(num) - exp_df[credit_col].map(num)
                        st.caption("المبلغ = مدين − دائن")
                    else:
                        amount_cols = [
                            c for c in exp_df.columns
                            if c not in (date_col, "_month") and pd.to_numeric(exp_df[c], errors="coerce").notna().any()
                        ]
                        if not amount_cols:
                            st.warning("مفيش أعمدة أرقام في شيت المصاريف")
                        else:
                            amount_col = st.selectbox("عمود المبلغ:", amount_cols, key=f"acol_{cid}")
                            exp_df["_amt"] = exp_df[amount_col].map(num)

                    if "_amt" in exp_df.columns:
                        acc_col = find_col_by(exp_df, ["account", "الحساب"])
                        if acc_col is not None:
                            accounts = sorted(exp_df[acc_col].dropna().astype(str).unique())
                            chosen_acc = st.multiselect(
                                "الحسابات اللي تتحسب كمصاريف:", accounts, default=accounts, key=f"acc_{cid}",
                            )
                            exp_df = exp_df[exp_df[acc_col].astype(str).isin(chosen_acc)]

                        months = sorted(exp_df["_month"].unique())
                        month_options = ["كل الشهور"] + months
                        chosen_month = st.selectbox(
                            "الشهر اللي هيتحسب في التقرير:", month_options,
                            index=len(month_options) - 1, key=f"month_{cid}",
                        )
                        view = exp_df if chosen_month == "كل الشهور" else exp_df[exp_df["_month"] == chosen_month]
                        file_exp_total = float(view["_amt"].sum())
                        st.success(f"✅ مصاريف {chosen_month}: {file_exp_total:,.2f} ريال")
            except Exception as e:
                st.error(f"تعذر قراءة ملف المصاريف: {e}")

        st.markdown("**المصاريف اليدوية** (اكتب الاسم والمبلغ، وزوّد صفوف براحتك من زرار + تحت الجدول)")
        default_exp = pd.DataFrame({
            "البند": [n for n, _ in DEFAULT_EXPENSES],
            "المبلغ (ريال)": [a for _, a in DEFAULT_EXPENSES],
        })
        exp_edit = st.data_editor(
            default_exp,
            num_rows="dynamic",
            hide_index=True,
            use_container_width=True,
            key=f"exp_editor_{cid}",
            column_config={
                "البند": st.column_config.TextColumn("اسم المصروف"),
                "المبلغ (ريال)": st.column_config.NumberColumn("المبلغ (ريال)", min_value=0.0,
                                                               format="%.2f", step=100.0),
            },
        )
        manual_items = []
        for _, r in exp_edit.iterrows():
            nm = "" if pd.isna(r["البند"]) else str(r["البند"]).strip()
            amt = num(r["المبلغ (ريال)"])
            if nm:
                manual_items.append((nm, amt))
        exp_manual = sum(a for _, a in manual_items)

        opex_total = file_exp_total + exp_manual
        st.caption(f"إجمالي المصاريف التشغيلية: {opex_total:,.2f} ريال")

        well_exp_pct = 0.0
        st.markdown("**تحمّل المصاريف**")
        if model in ("margin_per_liter", "gross_margin_share"):
            default_mode = 0 if float(tv("well_exp_pct", 0.0)) == 0 else 1
            expense_mode = st.radio(
                "مين يتحمل المصاريف؟",
                ["المالك يتحمل كل المصاريف", "مشتركة مع ويل بنسبة"],
                index=default_mode,
                key=f"emode_{cid}",
            )
            if expense_mode == "مشتركة مع ويل بنسبة":
                well_exp_pct = st.number_input(
                    "نسبة ويل من المصاريف (%)",
                    value=float(tv("well_exp_pct", 50.0)),
                    step=5.0, format="%.2f", key=f"wex_{cid}",
                )
        elif model == "net_profit":
            st.info("في الطريقة دي المصاريف بتتخصم قبل التقسيم، وكل طرف بياخد نسبته من الصافي.")
        else:
            st.info("في الطريقة دي النسبة بتتحسب على المبيعات قبل المصاريف، والمصاريف بتتخصم من حصة المالك.")

    with st.expander("🏗️ تسوية مستحقات التشطيبات", expanded=bool(terms.get("finishing_rent_pct"))):
        finishing_balance = st.number_input(
            "رصيد التشطيبات المتبقي لشركة ويل (ريال)", value=0.0, step=500.0, key=f"fin_{cid}",
        )
        finishing_rent_pct = st.number_input(
            "نسبة استقطاع الإيجارات لسداد التشطيبات (%)",
            value=float(tv("finishing_rent_pct", 0.0)), step=1.0, format="%.2f", key=f"fr_{cid}",
        )
        finishing_from_fuel = st.checkbox(
            "خصم التشطيبات من حصة الطرف الأول من الوقود",
            value=bool(terms.get("finishing_from_fuel", False)), key=f"ff_{cid}",
        )

    # ---------- الحسابات ----------

    calc = {p: product_calc(D[p], SELL[p], REF[p], BUY[p]) for p in PRODUCTS}

    tot_actual = sum(calc[p]["actual_incl"] for p in PRODUCTS)
    tot_sales = sum(calc[p]["sales"] for p in PRODUCTS)
    tot_cogs = sum(calc[p]["cogs"] for p in PRODUCTS)
    tot_vat = tot_actual - tot_sales
    gross_profit = tot_sales - tot_cogs
    station_net = gross_profit - opex_total

    margin_gas_share = sum(D[p]["sold_net"] * calc[p]["margin_l"] for p in GAS_PRODUCTS)
    margin_dz_share = D["ديزل"]["sold_net"] * calc["ديزل"]["margin_l"]

    if model == "margin_per_liter":
        well_before = margin_gas_share * well_gas_pct / 100 + margin_dz_share * well_diesel_pct / 100
    elif model == "gross_margin_share":
        well_before = gross_profit * well_margin_share_pct / 100
    elif model == "net_profit":
        well_before = station_net * well_profit_pct / 100
    else:
        well_before = tot_sales * well_gross_pct / 100

    if model in ("margin_per_liter", "gross_margin_share"):
        well_exp_part = opex_total * well_exp_pct / 100
    else:
        well_exp_part = 0.0
    owner_exp_part = opex_total - well_exp_part

    well_fuel = well_before - well_exp_part
    owner_before = gross_profit - well_before
    lessor_fuel = owner_before - owner_exp_part

    well_rent = rent_income * well_rent_pct / 100
    lessor_rent = rent_income - well_rent

    fin_left = max(0.0, finishing_balance)
    fuel_ded = min(fin_left, max(0.0, lessor_fuel)) if finishing_from_fuel else 0.0
    rent_ded = min(fin_left - fuel_ded, max(0.0, rent_income * finishing_rent_pct / 100))

    well_total = well_fuel + well_rent + fuel_ded + rent_ded
    lessor_total = (lessor_fuel - fuel_ded) + (lessor_rent - rent_ded)
    distributable = station_net + rent_income

    # ---------- التقرير ----------

    st.divider()
    st.header(f"📊 {station_name}")

    if sales:
        fuel_rows = []
        for p in PRODUCTS:
            d, c = D[p], calc[p]
            fuel_rows.append([
                p, fm(d["sold_before_cal"]), fm(d["cal"]), fm(d["sold_net"]),
                fm(SELL[p], 4), fm(c["actual_incl"]),
            ])
        fuel_rows.append([
            "الإجمالي",
            fm(sum(D[p]["sold_before_cal"] for p in PRODUCTS)),
            fm(sum(D[p]["cal"] for p in PRODUCTS)),
            fm(sum(D[p]["sold_net"] for p in PRODUCTS)),
            "", fm(tot_actual),
        ])
        fuel_headers = ["المنتج", "اللترات المباعة (شامل التقييس)", "التقييس",
                        "صافي اللترات المباعة", "سعر البيع (شامل)", "مبلغ المبيعات الفعلي (شامل)"]
        sec_fuel = table_html(fuel_headers, fuel_rows, total_row=True)

        stock_rows = []
        for p in PRODUCTS:
            d, c = D[p], calc[p]
            stock_rows.append([
                p, fm(d["opening"]), fm(d["inflow"]), fm(d["evap"]), fm(d["closing"]),
                fm(d["out_of_tank"]), fm(c["avg_ex"], 4), fm(c["cogs"]),
            ])
        stock_rows.append([
            "الإجمالي",
            fm(sum(D[p]["opening"] for p in PRODUCTS)),
            fm(sum(D[p]["inflow"] for p in PRODUCTS)),
            fm(sum(D[p]["evap"] for p in PRODUCTS)),
            fm(sum(D[p]["closing"] for p in PRODUCTS)),
            fm(sum(D[p]["out_of_tank"] for p in PRODUCTS)),
            "", fm(tot_cogs),
        ])
        stock_headers = ["المنتج", "رصيد أول", "الوارد", "التبخر", "رصيد آخر",
                         "الصافي للتكلفة (أول + وارد − آخر)", "سعر الشراء قبل الضريبة",
                         "إجمالي تكلفة البضاعة"]
        sec_stock = table_html(stock_headers, stock_rows, total_row=True)

        sum_rows = [
            ["مبلغ المبيعات الفعلي (شامل الضريبة)", fm(tot_actual)],
            ["ضريبة القيمة المضافة (مش ربح)", fm(tot_vat)],
            ["المبيعات قبل الضريبة", fm(tot_sales)],
            ["تكلفة البضاعة المباعة", fm(tot_cogs)],
            ["إجمالي الربح", fm(gross_profit)],
            ["المصاريف التشغيلية", fm(opex_total)],
            ["صافي ربح المحطة", fm(station_net)],
            ["نسبة ويل قبل مصاريفه", fm(well_before)],
            ["نسبة الشريك قبل المصاريف", fm(owner_before)],
            ["نصيب ويل من المصاريف", fm(well_exp_part)],
            ["نصيب الشريك من المصاريف", fm(owner_exp_part)],
            ["صافي نسبة ويل بعد المصاريف", fm(well_fuel)],
            ["صافي نسبة الشريك بعد المصاريف", fm(lessor_fuel)],
            ["حصة ويل من الإيجارات", fm(well_rent)],
            ["حصة الشريك من الإيجارات", fm(lessor_rent)],
            ["استقطاع التشطيبات من الوقود (لصالح ويل)", fm(fuel_ded)],
            ["استقطاع التشطيبات من الإيجارات (لصالح ويل)", fm(rent_ded)],
            ["إجمالي ويل النهائي", fm(well_total)],
            ["إجمالي الشريك النهائي", fm(lessor_total)],
        ]
        bold_idx = {4, 6, 11, 12, 17, 18}
        sec_sum = table_html(["البند", "المبلغ (ريال)"], sum_rows, bold_rows=bold_idx)

        exp_rows = [["المصاريف من ملف المصاريف المرفوع", fm(file_exp_total)]]
        exp_rows += [[nm, fm(a)] for nm, a in manual_items]
        exp_rows.append(["إجمالي المصاريف التشغيلية", fm(opex_total)])
        sec_exp = table_html(["البند", "المبلغ (ريال)"], exp_rows, total_row=True)

        prof_rows = []
        for p in PRODUCTS:
            c, d = calc[p], D[p]
            per_l = c["gross"] / d["sold_net"] if d["sold_net"] > 0 else 0.0
            share = c["gross"] / gross_profit * 100 if gross_profit else 0.0
            prof_rows.append([p, fm(c["gross"]), fm(per_l, 4), fm(share, 1) + "%"])
        prof_headers = ["المنتج", "إجمالي الربح (ريال)", "ربح اللتر (قبل الضريبة)", "نسبته من الإجمالي"]
        sec_prof = table_html(prof_headers, prof_rows)

        prev = find_prev_report(station_name, chosen_month)
        prev_tot = (prev or {}).get("totals", {})
        prev_period = prev.get("period") if prev else None
        cur_vals = {"sales": tot_sales, "cogs": tot_cogs, "gross": gross_profit,
                    "well_total": well_total, "lessor_total": lessor_total}
        cmp_items = [
            ("المبيعات قبل الضريبة", "sales"),
            ("تكلفة البضاعة", "cogs"),
            ("إجمالي الربح", "gross"),
            ("حصة ويل النهائية", "well_total"),
            ("حصة الشريك النهائية", "lessor_total"),
        ]
        cmp_rows = []
        for label, key in cmp_items:
            cur = cur_vals[key]
            pv = prev_tot.get(key)
            if pv is None:
                cmp_rows.append([label, fm(cur), "—", "—"])
            else:
                diff = cur - pv
                pct = diff / pv * 100 if pv else 0.0
                if diff > 0:
                    txt = f"<span class='up'>▲ {fm(diff)} ({pct:+.1f}%)</span>"
                elif diff < 0:
                    txt = f"<span class='down'>▼ {fm(diff)} ({pct:+.1f}%)</span>"
                else:
                    txt = "="
                cmp_rows.append([label, fm(cur), fm(pv), txt])
        cmp_title = (f"6) مقارنة بـ {html.escape(str(prev_period))}" if prev
                     else "6) مقارنة بالفترة السابقة (مفيش تقرير محفوظ قبله لسه)")
        sec_cmp = table_html(["البند", "الفترة الحالية", "الفترة السابقة", "الفرق"], cmp_rows)

        tips = []
        active = [p for p in PRODUCTS if D[p]["sold_net"] > 0]
        if active:
            per_liter = {p: (calc[p]["gross"] / D[p]["sold_net"]) for p in active}
            best = max(per_liter, key=per_liter.get)
            worst = min(per_liter, key=per_liter.get)
            tips.append(f"أعلى منتج في ربح اللتر: <b>{best}</b> ({per_liter[best]:.4f} ريال). "
                        f"ركّز على زيادة مبيعاته لأن كل لتر منه بيكسب أكتر.")
            if worst != best and per_liter[worst] < 0.05:
                tips.append(f"<b>{worst}</b> ربح اللتر فيه ضعيف ({per_liter[worst]:.4f} ريال). "
                            f"راجع سعر البيع أو سعر الشراء له.")
        if gross_profit > 0 and opex_total / gross_profit > 0.4:
            tips.append(f"المصاريف بتاخد <b>{opex_total / gross_profit * 100:.0f}%</b> من إجمالي الربح. "
                        f"راجع أكبر بند فيها وحاول تقلله.")
        total_out = sum(D[p]["out_of_tank"] for p in PRODUCTS)
        total_evap = sum(D[p]["evap"] for p in PRODUCTS)
        if total_out > 0 and total_evap / total_out > 0.002:
            tips.append(f"التبخر {fm(total_evap)} لتر، نسبته {total_evap / total_out * 100:.2f}% من المسحوب. "
                        f"راجع الخزانات والعدادات.")
        if sum(BUY[p]["unsub_liters"] for p in PRODUCTS) > 0:
            tips.append("فيه كميات اشتريتها بسعر غير مدعوم، ده بيقلل هامشك. "
                        "قارن الكمية دي بالمبيعات قبل ما تشتري تاني.")
        if station_net < 0:
            tips.append("صافي المحطة سالب، يعني المصاريف أكبر من الربح. راجع المصاريف فوراً.")
        if prev and prev_tot.get("gross") is not None and gross_profit < prev_tot["gross"]:
            tips.append(f"إجمالي الربح نزل عن {prev_period} بمقدار "
                        f"{fm(prev_tot['gross'] - gross_profit)} ريال. ركّز على رفع المبيعات أو تقليل التكلفة.")
        if not tips:
            tips.append("الأرقام مستقرة. استمر على نفس الأسلوب وقارن الشهر الجاي.")
        sec_tips = list_html(tips)

        kpis = [
            ("مبلغ المبيعات الفعلي", fm(tot_actual), "شامل الضريبة"),
            ("إجمالي الربح", fm(gross_profit), "قبل المصاريف"),
            ("صافي ويل", fm(well_total), "بعد المصاريف والتشطيبات"),
            ("صافي الشريك", fm(lessor_total), "بعد المصاريف"),
        ]

        report_html = build_report_html(
            station=station_name,
            period=chosen_month,
            contract_no=terms.get("contract_no") or "غير محدد",
            model_label=MODEL_LABELS[model],
            kpis=kpis,
            sections=[
                ("1) الوقود لكل منتج", sec_fuel),
                ("2) المخزون وتكلفة البضاعة", sec_stock),
                ("3) الربح والتوزيع", sec_sum),
                ("4) تفاصيل المصاريف", sec_exp),
                ("5) ربح كل منتج", sec_prof),
                (cmp_title, sec_cmp),
                ("7) نصايح تحسين", sec_tips),
            ],
        )
        components.html(report_html, height=1800, scrolling=True)

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("مبلغ المبيعات الفعلي", f"{fm(tot_actual)} ريال")
        c2.metric("إجمالي الربح", f"{fm(gross_profit)} ريال")
        c3.metric("صافي ويل", f"{fm(well_total)} ريال")
        c4.metric("صافي الشريك", f"{fm(lessor_total)} ريال")

        check = well_total + lessor_total - distributable
        if abs(check) > 0.01:
            st.error(f"⚠️ التوزيع مش متوازن. الفرق: {check:,.2f} ريال")
        else:
            st.success("✅ التوزيع متوازن")

        st.subheader("💡 نصايح")
        for t in tips:
            st.markdown("• " + re.sub(r"</?b>", "**", t))

        # ---------- تصدير Excel بمعادلات ----------

        inp = {
            "opening": {p: D[p]["opening"] for p in PRODUCTS},
            "inflow": {p: D[p]["inflow"] for p in PRODUCTS},
            "closing": {p: D[p]["closing"] for p in PRODUCTS},
            "evap": {p: D[p]["evap"] for p in PRODUCTS},
            "sold_bc": {p: D[p]["sold_before_cal"] for p in PRODUCTS},
            "cal": {p: D[p]["cal"] for p in PRODUCTS},
            "sell": SELL,
            "ref": REF,
            "buy": BUYIN,
            "unsub_l": {p: unsub[p][0] for p in PRODUCTS},
            "unsub_p": {p: unsub[p][1] for p in PRODUCTS},
            "gas_pct": well_gas_pct,
            "dz_pct": well_diesel_pct,
            "margin_share_pct": well_margin_share_pct,
            "gross_sales_pct": well_gross_pct,
            "net_pct": well_profit_pct,
            "well_exp_pct": well_exp_pct,
            "rent": rent_income,
            "rent_pct": well_rent_pct,
            "fin": finishing_balance,
            "fin_rent_pct": finishing_rent_pct,
            "fin_from_fuel": 1 if finishing_from_fuel else 0,
            "file_exp": file_exp_total,
            "manual": manual_items,
        }
        prev_for_excel = {
            "sales": prev_tot.get("sales"),
            "cogs": prev_tot.get("cogs"),
            "gross": prev_tot.get("gross"),
            "well_total": prev_tot.get("well_total"),
            "lessor_total": prev_tot.get("lessor_total"),
        }
        tips_plain = [re.sub(r"<[^>]+>", "", t) for t in tips]
        xlsx_bytes = build_excel(
            station_name, chosen_month, terms.get("contract_no") or "غير محدد",
            model, inp, prev_for_excel, prev_period, tips_plain,
        )

        base = f"{safe_name(station_name)} - {safe_name(chosen_month)}"
        st.subheader("💾 حفظ التقرير")
        d1, d2, d3 = st.columns(3)
        with d1:
            st.download_button(
                "📥 تحميل Excel (نفس شكل الـ PDF، بمعادلات)", data=xlsx_bytes,
                file_name=f"{base}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with d2:
            st.download_button(
                "📥 تحميل HTML (Ctrl+P ← Save as PDF)",
                data=report_html.encode("utf-8"), file_name=f"{base}.html", mime="text/html",
            )
        with d3:
            if st.button("🗂️ احفظ في السجل"):
                pdf_bytes = try_pdf(report_html)
                extra = {
                    "contract.pdf": contract_file.getvalue() if contract_file else None,
                    "sales.xlsx": sales_file.getvalue() if sales_file else None,
                    "expenses.xlsx": expenses_file.getvalue() if expenses_file else None,
                }
                totals = {
                    "sales": tot_sales, "cogs": tot_cogs, "gross": gross_profit,
                    "opex": opex_total, "net": station_net,
                    "well_total": well_total, "lessor_total": lessor_total,
                }
                folder = save_to_history(
                    station_name, chosen_month, terms.get("contract_no") or "غير محدد",
                    MODEL_LABELS[model], kpis, report_html, xlsx_bytes, pdf_bytes,
                    extra, totals,
                )
                st.success(f"✅ اتحفظ في السجل باسم «{station_name}»: {os.path.abspath(folder)}")
                if not pdf_bytes:
                    st.info("ملف PDF ما اتعملش تلقائي (مكتبة weasyprint مش متثبتة). حمّل HTML واطبعه PDF من المتصفح.")
    else:
        st.info("ارفع نموذج المبيعات عشان التقرير يظهر")

# ---------- السجل ----------

with tab_history:
    st.subheader("🗂️ التقارير المحفوظة")
    history = load_history()

    if not history:
        st.info("مفيش تقارير محفوظة لسه. اعمل تقرير واضغط 'احفظ في السجل'.")
    else:
        station_pick = st.selectbox("اختار المحطة:", sorted(history.keys()), key="hist_station")
        items = history[station_pick]

        def item_label(m):
            when = m.get("saved_at", "").replace("T", " ")
            net = m.get("totals", {}).get("net", 0.0)
            return f"{m.get('period', '')}  |  اتحفظ: {when}  |  صافي: {net:,.2f} ريال"

        options = {m["_path"]: item_label(m) for m in items}
        chosen_path = st.selectbox("اختار التقرير:", list(options.keys()),
                                   format_func=lambda p: options[p], key="hist_report")
        meta = next(m for m in items if m["_path"] == chosen_path)

        t = meta.get("totals", {})
        h1, h2, h3, h4 = st.columns(4)
        h1.metric("إجمالي المبيعات قبل الضريبة", f"{t.get('sales', 0):,.2f} ريال")
        h2.metric("إجمالي الربح", f"{t.get('gross', 0):,.2f} ريال")
        h3.metric("صافي المحطة", f"{t.get('net', 0):,.2f} ريال")
        h4.metric("صافي ويل", f"{t.get('well_total', 0):,.2f} ريال")

        p_html = os.path.join(chosen_path, "report.html")
        p_xlsx = os.path.join(chosen_path, "report.xlsx")
        p_pdf = os.path.join(chosen_path, "report.pdf")

        if os.path.isfile(p_html):
            with open(p_html, encoding="utf-8") as f:
                components.html(f.read(), height=1800, scrolling=True)

        st.subheader("📥 التحميل")
        cols = st.columns(4)
        with cols[0]:
            if os.path.isfile(p_xlsx):
                with open(p_xlsx, "rb") as f:
                    st.download_button("Excel", f.read(), file_name="report.xlsx", key="dl_x")
        with cols[1]:
            if os.path.isfile(p_pdf):
                with open(p_pdf, "rb") as f:
                    st.download_button("PDF", f.read(), file_name="report.pdf", key="dl_p")
            elif os.path.isfile(p_html):
                with open(p_html, "rb") as f:
                    st.download_button("HTML (اطبعه PDF)", f.read(), file_name="report.html",
                                       mime="text/html", key="dl_h")
        with cols[2]:
            cp = os.path.join(chosen_path, "contract.pdf")
            if os.path.isfile(cp):
                with open(cp, "rb") as f:
                    st.download_button("العقد PDF", f.read(), file_name="contract.pdf", key="dl_c")
        with cols[3]:
            sp = os.path.join(chosen_path, "sales.xlsx")
            if os.path.isfile(sp):
                with open(sp, "rb") as f:
                    st.download_button("نموذج المبيعات", f.read(), file_name="sales.xlsx", key="dl_s")

        with st.expander("🗑️ مسح التقرير من السجل"):
            confirm = st.checkbox("أنا متأكد إني عايز أمسح التقرير ده نهائياً", key="confirm_del")
            if st.button("امسح", disabled=not confirm, key="del_btn"):
                shutil.rmtree(chosen_path)
                st.success("اتمسح. حدّث الصفحة")

with st.expander("ℹ️ شرح الحسبة"):
    st.write("اسم التقرير = اسم ملف نموذج المبيعات (من غير الامتداد)، وتقدر تغيّره من الخانة في الشريط الجانبي.")
    st.write("اللترات المباعة شامل التقييس = العمود اللي في نموذج المبيعات. لو مش موجود بيتحسب = رصيد أول + وارد − رصيد آخر − تبخر.")
    st.write("صافي اللترات المباعة = اللترات المباعة شامل التقييس − التقييس. ده اللي اتباع فعلاً وعليه المبيعات.")
    st.write("مبلغ المبيعات الفعلي = صافي اللترات المباعة × سعر البيع شامل. الضريبة بتتطرح منه قبل حساب الربح.")
    st.write("تكلفة البضاعة = (رصيد أول + وارد − رصيد آخر) × متوسط سعر الشراء قبل الضريبة.")
    st.write("سعر البيع قبل الضريبة = سعر البيع شامل ÷ 1.15.")
    st.write("سعر المرجع قبل الضريبة = سعر المرجع شامل ÷ 1.15. ده بيتستخدم بس لحساب هامش ويل.")
    st.write("متوسط سعر الشراء = (مدعوم × سعره + غير مدعوم × سعره) ÷ إجمالي الوارد.")
    st.write("إجمالي الربح = المبيعات قبل الضريبة − تكلفة البضاعة.")
    st.write("نسبة ويل قبل المصاريف: عقد الهامش = اللترات × هامش ويل × نسبة العقد. عقد مجمل الربح = إجمالي الربح × نسبة العقد.")
    st.write("المصاريف بتتقسم حسب اختيارك، والباقي بيتخصم من كل طرف.")
