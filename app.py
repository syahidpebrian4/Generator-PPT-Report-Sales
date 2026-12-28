import streamlit as st
import openpyxl
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
import io
import gc
import datetime
import os

FONT_NAME = "The Jamsil 3 Regular"

st.set_page_config(page_title="Generator PPT Sales Report", layout="centered")

if "last_ppt" not in st.session_state:
    st.session_state["last_ppt"] = None

st.markdown("""
    <style>
    .main { background-color: #f7f9fa; }
    .block-container { padding-top: 2rem; padding-bottom: 2rem; max-width: 850px; }
    .card-container {
        background-color: #ffffff; padding: 30px; border-radius: 10px;
        box-shadow: 0px 4px 12px rgba(0, 0, 0, 0.05); border: 1px solid #e1e4e8; margin-bottom: 20px;
    }
    .main-title { color: #d9251d; font-weight: 700; text-align: center; margin-bottom: 25px; font-size: 26px; }
    .section-header {
        background-color: #d9251d; color: white; padding: 8px 15px; font-weight: bold;
        border-radius: 4px; margin-top: 15px; margin-bottom: 15px; font-size: 14px; letter-spacing: 0.5px;
    }
    </style>
""", unsafe_allow_html=True)

st.markdown('<div class="card-container">', unsafe_allow_html=True)
st.markdown('<div class="main-title">Generator PPT Sales Report</div>', unsafe_allow_html=True)

st.markdown('<div class="section-header">1. PERIODE REPORT</div>', unsafe_allow_html=True)
col_date1, col_date2 = st.columns(2)
with col_date1:
    date_last_week = st.date_input("Tanggal Last Week *", datetime.date.today() - datetime.timedelta(days=7))
with col_date2:
    date_this_week = st.date_input("Tanggal This Week *", datetime.date.today())

str_date_lw = date_last_week.strftime("%b %d")
str_date_tw = date_this_week.strftime("%b %d")
str_cover_date = date_this_week.strftime("%d %B %Y")

def get_day_with_suffix(d):
    day = d.day
    if 11 <= day <= 13:
        return f"{day}th"
    suffixes = {1: "st", 2: "nd", 3: "rd"}
    return f"{day}{suffixes.get(day % 10, 'th')}"

str_mtd_header = f"Performance by Customer y26 {date_this_week.strftime('%b')} MTD {get_day_with_suffix(date_this_week)}"

st.markdown('<div class="section-header">2. UPLOAD FILE SOURCE EXCEL (4 FILE)</div>', unsafe_allow_html=True)
col_up1, col_up2 = st.columns(2)
with col_up1:
    excel_file_sales_lw = st.file_uploader("Sales LAST WEEK (.xlsx)", type=["xlsx", "xls"])
with col_up2:
    excel_file_sales_tw = st.file_uploader("Sales THIS WEEK (.xlsx)", type=["xlsx", "xls"])

col_up3, col_up4 = st.columns(2)
with col_up3:
    excel_file_enduser = st.file_uploader("Mentah End User (.xlsx)", type=["xlsx", "xls"])
with col_up4:
    excel_file_top5 = st.file_uploader("TOP 50 GAP By Prod (.xlsx)", type=["xlsx", "xls"])

target_choice = st.selectbox(
    "Target Output (generate per region menghemat RAM di Streamlit Cloud)",
    ["Region 1", "Region 2", "Region 3", "ALL Region (Gabungan)"]
)
st.markdown('</div>', unsafe_allow_html=True)

TEMPLATE_PPT_PATH = "TEMPLATE.pptx"

REGION_MAP = {
    "Region 1": [
        {"code": "06001", "name": "Pasar Rebo"}, {"code": "06003", "name": "Kelapa Gading"},
        {"code": "06006", "name": "Ciputat"}, {"code": "06007", "name": "Alam Sutera"},
        {"code": "06010", "name": "Medan"}, {"code": "06014", "name": "Palembang"},
        {"code": "06015", "name": "Pekanbaru"}, {"code": "06021", "name": "Jatake"},
        {"code": "06022", "name": "Serang"}, {"code": "06029", "name": "Batam"},
        {"code": "06031", "name": "Lampung"}, {"code": "06039", "name": "Serpong"}
    ],
    "Region 2": [
        {"code": "06004", "name": "Meruya"}, {"code": "06005", "name": "Bandung"},
        {"code": "06008", "name": "Cibitung"}, {"code": "06018", "name": "Bekasi"},
        {"code": "06023", "name": "Cikarang"}, {"code": "06024", "name": "Cirebon"},
        {"code": "06026", "name": "Bogor"}, {"code": "06027", "name": "Tasikmalaya"},
        {"code": "06030", "name": "Pakansari"}, {"code": "06034", "name": "Kerawang"},
        {"code": "06036", "name": "Cimahi"}, {"code": "06038", "name": "Tegal"}
    ],
    "Region 3": [
        {"code": "06002", "name": "Sidoarjo"}, {"code": "06009", "name": "Denpasar"},
        {"code": "06011", "name": "Semarang"}, {"code": "06013", "name": "Makasar"},
        {"code": "06016", "name": "Yogyakarta"}, {"code": "06017", "name": "Banjarmasin"},
        {"code": "06019", "name": "Solo"}, {"code": "06020", "name": "Balikpapan"},
        {"code": "06028", "name": "Mastrip"}, {"code": "06032", "name": "Samarinda"},
        {"code": "06033", "name": "Manado"}, {"code": "06037", "name": "Mataram"}
    ]
}

CAT_TO_DIV = {}
for div_name, cat_list in {
    "Fresh Food": ["31", "32", "33", "34", "35"],
    "Meal Solution": ["80", "82"],
    "Dry Food": ["17", "21", "11", "26", "27", "14", "19"],
    "Non Food Int": ["86", "87", "88", "76", "77", "64", "68", "51", "57", "58", "85", "13", "62", "71", "60", "61", "63", "67"]
}.items():
    for c in cat_list:
        CAT_TO_DIV[c.zfill(2)] = div_name

DIV_ORDER = ["Fresh Food", "Meal Solution", "Dry Food", "Non Food Int"]
SMB_LABELS = ["small", "medium", "big"]
SALES_LABELS = ["retailer", "horeka", "services", "professional", "end user", "trader", "total all"]
ALL_GRP_LABELS = SMB_LABELS + SALES_LABELS

def _to_float(val):
    if val is None or str(val).strip() == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).replace(",", "").replace("▲", "-").strip())
    except Exception:
        return 0.0

def _norm_code(val):
    s = str(val or "").strip().replace(".0", "")
    return s.zfill(5) if s.isdigit() else s

def _norm_month(val):
    s = str(val or "").strip().replace(".0", "")
    return s.zfill(2) if s.isdigit() else s

def _safe_growth(val_2026, val_2025):
    if val_2025 == 0:
        return 0.0
    return (val_2026 / val_2025) * 100.0 - 100.0

def format_cell_value(val, is_sales=False):
    if val is None or str(val).strip() == "":
        return ""
    if isinstance(val, (int, float)):
        is_negative = val < 0
        abs_val = abs(val)
        if is_sales:
            formatted_num = f"{round(abs_val):,}"
        else:
            if abs_val < 100 and "." in str(val):
                formatted_num = f"{abs_val:.1f}"
            else:
                formatted_num = f"{abs_val:,.1f}"
                if formatted_num.endswith(".0"):
                    formatted_num = formatted_num[:-2]
        return f"▲{formatted_num}" if is_negative else formatted_num
    val_str = str(val).strip()
    return "▲" + val_str[1:] if val_str.startswith("-") else val_str

def format_integer_value(val):
    if val is None or str(val).strip() == "":
        return ""
    try:
        return f"{round(float(val)):,}"
    except Exception:
        return str(val).strip()

def _apply_font_tf(tf, font_size=None, bold=None, align=None):
    for p in tf.paragraphs:
        if align is not None:
            p.alignment = align
        p.font.name = FONT_NAME
        if font_size is not None:
            p.font.size = Pt(font_size)
        if bold is not None:
            p.font.bold = bold
        for r in p.runs:
            r.font.name = FONT_NAME
            if font_size is not None:
                r.font.size = Pt(font_size)
            if bold is not None:
                r.font.bold = bold

def _apply_font_cell(cell, font_size=None, bold=None, align=None):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    _apply_font_tf(cell.text_frame, font_size=font_size, bold=bold, align=align)

def normalize_slide_fonts(slide):
    for shape in slide.shapes:
        if shape.has_text_frame:
            _apply_font_tf(shape.text_frame)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    _apply_font_cell(cell)

def index_ppt_sheet(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    sheet_lookup = {s.strip().lower(): s for s in wb.sheetnames}
    sheet_name = sheet_lookup.get("ppt", wb.sheetnames[0])
    ws = wb[sheet_name]

    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    all_codes = {s["code"] for reg_stores in REGION_MAP.values() for s in reg_stores}
    code_to_num = {c: str(int(c)) for c in all_codes}
    result = {}

    i = 0
    n = len(rows)
    while i < n:
        row = rows[i]
        b_val = str(row[1] if len(row) > 1 and row[1] is not None else "")
        matched_code = None
        for code, num_str in code_to_num.items():
            if num_str in b_val:
                matched_code = code
                break
        if matched_code and i + 10 < n:
            block = rows[i + 4 : i + 11]
            if len(block) == 7:
                result[matched_code] = block
                i += 11
                continue
        i += 1
    return result

def parse_sales_block(block):
    cols_2026 = [3, 4, 5, 6, 8, 11, 14, 20, 23, 26, 29]
    cols_gr = [3, 4, 5, 6, 9, 12, 15, 21, 24, 27, 30]

    fmt_26, num_26, fmt_gr = [], [], []
    for r in block:
        r_vals = list(r) if r else []
        row_fmt_26, row_num_26, row_fmt_gr = [], [], []
        for idx, c in enumerate(cols_2026):
            val = r_vals[c] if c < len(r_vals) else None
            row_fmt_26.append(format_cell_value(val, is_sales=(idx in [0, 4, 5, 6, 7, 8, 9, 10])))
            row_num_26.append(_to_float(val))
        for idx, c in enumerate(cols_gr):
            val_gr = r_vals[c] if c < len(r_vals) else None
            row_fmt_gr.append(format_cell_value(val_gr, is_sales=(idx == 0)))
        fmt_26.append(row_fmt_26)
        num_26.append(row_num_26)
        fmt_gr.append(row_fmt_gr)

    prof_row = list(block[3]) if len(block) > 3 and block[3] else []
    prof_div_cols = [(8, 7, 9), (11, 10, 12), (14, 13, 15), (20, 19, 21)]
    prof_rows, sum_act, sum_ly = [], 0.0, 0.0
    for ca, cl, cg in prof_div_cols:
        act_num = _to_float(prof_row[ca] if ca < len(prof_row) else 0)
        ly_num = _to_float(prof_row[cl] if cl < len(prof_row) else 0)
        gr_val = prof_row[cg] if cg < len(prof_row) else None
        sum_act += act_num
        sum_ly += ly_num
        prof_rows.append([
            format_integer_value(act_num),
            format_integer_value(ly_num),
            format_cell_value(gr_val),
            format_cell_value(act_num - ly_num)
        ])
    tot_gap = sum_act - sum_ly
    tot_gr = ((sum_act - sum_ly) / sum_ly * 100.0) if sum_ly != 0 else 0.0
    prof_rows.append([format_integer_value(sum_act), format_integer_value(sum_ly), format_cell_value(tot_gr), format_cell_value(tot_gap)])
    return fmt_26, num_26, fmt_gr, prof_rows

def aggregate_rd_pnl_rcust(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    sheet_lookup = {s.strip().lower(): s for s in wb.sheetnames}

    rd_agg = {}
    rd_div_agg = {}
    pnl_agg = {}
    rc_agg = {}

    if "rd" in sheet_lookup:
        ws = wb[sheet_lookup["rd"]]
        first = True
        for row in ws.iter_rows(values_only=True):
            if first:
                first = False
                continue
            if not row or len(row) < 7:
                continue
            yr = str(row[0] or "").strip()
            mo = _norm_month(row[1])
            if yr not in ("2025", "2026") or mo != "12":
                continue
            store = _norm_code(row[2])
            grp = str(row[5] or "").strip().upper()
            net = _to_float(row[6]) / 1_000_000.0
            rema = str(row[8] if len(row) > 8 else "").strip().upper()

            k = (store, yr, grp)
            rd_agg[k] = rd_agg.get(k, 0.0) + net
            if rema:
                kd = (store, yr, grp, rema)
                rd_div_agg[kd] = rd_div_agg.get(kd, 0.0) + net

    if "pnl" in sheet_lookup:
        ws = wb[sheet_lookup["pnl"]]
        first = True
        for row in ws.iter_rows(values_only=True):
            if first:
                first = False
                continue
            if not row or len(row) < 10:
                continue
            yr = str(row[7] or "").strip()
            per = str(row[9] or "").strip().lower()
            if yr == "2026" and per == "mtd":
                store = _norm_code(row[0])
                pnl_agg[store] = pnl_agg.get(store, 0.0) + _to_float(row[5]) / 1_000_000.0

    if "rcustex" in sheet_lookup:
        ws = wb[sheet_lookup["rcustex"]]
        first = True
        for row in ws.iter_rows(values_only=True):
            if first:
                first = False
                continue
            if not row or len(row) < 12:
                continue
            yr = str(row[0] or "").strip()
            rem = str(row[11] or "").strip().upper()
            if yr not in ("2025", "2026") or rem != "MTD":
                continue
            store = _norm_code(row[2])
            grp = str(row[5] or "").strip().upper()
            noi = _to_float(row[9])
            noc = _to_float(row[10])
            k = (store, yr, grp)
            cur = rc_agg.get(k, [0.0, 0.0])
            cur[0] += noi
            cur[1] += noc
            rc_agg[k] = cur

    wb.close()
    return rd_agg, rd_div_agg, pnl_agg, rc_agg

def build_smb_cache(store_codes, rd_agg, rd_div_agg, pnl_agg, rc_agg):
    cache = {}
    b_codes = ["FF", "MS", "DF", "ELC", "NF"]
    for code in store_codes:
        pnl_26 = pnl_agg.get(code, 0.0)
        rows_cmp_actual = []
        rows_gr = []
        rows_num = []

        for label in ["Small", "Medium", "Big"]:
            rd_key = label.upper()
            rc_key = "SWK" if label == "Small" else label.upper()

            s26 = rd_agg.get((code, "2026", rd_key), 0.0)
            s25 = rd_agg.get((code, "2025", rd_key), 0.0)
            gap = s26 - s25
            gr_sales = _safe_growth(s26, s25)
            cr = (s26 / pnl_26 * 100.0) if pnl_26 != 0 else 0.0

            div_26 = []
            div_gr = []
            for d in ["FF", "MS", "DF", "NF"]:
                v26 = rd_div_agg.get((code, "2026", rd_key, d), 0.0)
                v25 = rd_div_agg.get((code, "2025", rd_key, d), 0.0)
                div_26.append(v26)
                div_gr.append(_safe_growth(v26, v25))

            # Basket = IFERROR(SUM(FF, MS, DF, ELC, NF) / NOC, 0) * 1000
            b26 = sum(rd_div_agg.get((code, "2026", rd_key, d), 0.0) for d in b_codes)
            b25 = sum(rd_div_agg.get((code, "2025", rd_key, d), 0.0) for d in b_codes)

            noi26, noc26 = rc_agg.get((code, "2026", rc_key), [0.0, 0.0])
            noi25, noc25 = rc_agg.get((code, "2025", rc_key), [0.0, 0.0])
            gr_noi = _safe_growth(noi26, noi25)
            gr_noc = _safe_growth(noc26, noc25)

            basket26 = (b26 / noc26 * 1000.0) if noc26 != 0 else 0.0
            basket25 = (b25 / noc25 * 1000.0) if noc25 != 0 else 0.0
            gr_basket = _safe_growth(basket26, basket25)

            num_cmp = [s26, cr, gap, gr_sales, *div_26, noi26, noc26, basket26]
            rows_num.append(num_cmp)

            rows_cmp_actual.append([
                format_cell_value(s26, is_sales=True),
                format_cell_value(cr),
                format_cell_value(gap),
                format_cell_value(gr_sales),
                *[format_cell_value(v, is_sales=True) for v in div_26],
                format_cell_value(noi26, is_sales=True),
                format_cell_value(noc26, is_sales=True),
                format_cell_value(basket26, is_sales=True),
            ])

            rows_gr.append([
                format_cell_value(s26, is_sales=True),
                format_cell_value(cr),
                format_cell_value(gap),
                format_cell_value(gr_sales),
                *[format_cell_value(x) for x in div_gr],
                format_cell_value(gr_noi),
                format_cell_value(gr_noc),
                format_cell_value(gr_basket),
            ])

        cache[code] = (rows_cmp_actual, rows_gr, rows_num)
    return cache

def aggregate_enduser(enduser_file):
    wb = openpyxl.load_workbook(io.BytesIO(enduser_file.getvalue()), read_only=True, data_only=True)
    sheet_lookup = {s.strip().lower(): s for s in wb.sheetnames}
    ws = wb[sheet_lookup.get("rowdata", wb.sheetnames[0])]

    agg = {}
    first = True
    for row in ws.iter_rows(values_only=True):
        if first:
            first = False
            continue
        if not row or len(row) < 50:
            continue
        store = _norm_code(row[0])
        cat = str(row[1] or "").strip().split(".")[0].zfill(2)
        div = CAT_TO_DIV.get(cat)
        if not div:
            continue
        act = _to_float(row[48]) / 1_000_000.0
        ly = _to_float(row[49]) / 1_000_000.0
        cur = agg.get((store, div), [0.0, 0.0])
        cur[0] += act
        cur[1] += ly
        agg[(store, div)] = cur
    wb.close()

    result = {}
    all_stores = {k[0] for k in agg.keys()}
    for store in all_stores:
        rows, tot_act, tot_ly = [], 0.0, 0.0
        for div in DIV_ORDER:
            act, ly = agg.get((store, div), [0.0, 0.0])
            tot_act += act
            tot_ly += ly
            gr = ((act - ly) / ly * 100.0) if ly != 0 else 0.0
            rows.append([format_integer_value(act), format_integer_value(ly), format_cell_value(gr), format_cell_value(act - ly)])
        tot_gr = ((tot_act - tot_ly) / tot_ly * 100.0) if tot_ly != 0 else 0.0
        rows.append([format_integer_value(tot_act), format_integer_value(tot_ly), format_cell_value(tot_gr), format_cell_value(tot_act - tot_ly)])
        result[store] = rows
    return result

def index_top5(top5_file):
    wb = openpyxl.load_workbook(io.BytesIO(top5_file.getvalue()), read_only=True, data_only=True)
    sheet_lookup = {s.strip().lower(): s for s in wb.sheetnames}
    ws = wb[sheet_lookup.get("by_prod", wb.sheetnames[0])]

    grouped = {}
    first = True
    for row in ws.iter_rows(values_only=True):
        if first:
            first = False
            continue
        if not row or len(row) < 17:
            continue
        store = _norm_code(row[0])
        grp_code = str(row[6] or "").strip().split(".")[0]
        key = (store, grp_code)
        lst = grouped.setdefault(key, [])
        if len(lst) >= 5:
            continue
        p_clean = str(row[2] or "").strip()
        g_val = row[16]
        if g_val is None or str(g_val).strip() == "":
            lst.append(p_clean)
        else:
            try:
                num = float(str(g_val).replace(",", "").replace("▲", "-"))
                num_mio = num / 1_000_000.0 if abs(num) >= 100000 else num
                sign = "▲" if num < 0 else ""
                lst.append(f"{p_clean} {sign}{abs(num_mio):,.0f} Mio")
            except Exception:
                lst.append(f"{p_clean} {g_val} Mio")
    wb.close()
    return grouped

def set_cell_text_center(cell, text, font_size=9.5, bold=False):
    cell.text = str(text)
    _apply_font_cell(cell, font_size=font_size, bold=bold, align=PP_ALIGN.CENTER)

def set_header_text_formatted(shape, text_content, font_size=12):
    shape.text_frame.text = text_content
    _apply_font_tf(shape.text_frame, font_size=font_size, bold=True)

def set_store_name_text(shape, store_name):
    tf = shape.text_frame
    tf.text = f"■ Store {store_name}"
    _apply_font_tf(tf, font_size=18, bold=True)

def set_region_slide_title(shape, text_content):
    tf = shape.text_frame
    tf.text = text_content
    _apply_font_tf(tf, font_size=36, bold=True, align=PP_ALIGN.CENTER)

def update_cover_date(prs, date_str):
    for shape in prs.slides[0].shapes:
        if shape.has_text_frame:
            text = shape.text_frame.text.strip()
            if any(m in text for m in ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December", "202"]) or text.isdigit():
                shape.text_frame.text = date_str
                _apply_font_tf(shape.text_frame, font_size=20, align=PP_ALIGN.CENTER)
    normalize_slide_fonts(prs.slides[0])

def add_analysis_block(tf, header_title, gap_val, gr_val, top5_list):
    p_head = tf.paragraphs[0] if (len(tf.paragraphs) > 0 and len(tf.paragraphs[0].text.strip()) == 0) else tf.add_paragraph()
    p_head.text = f"• {header_title} {gap_val} Mio vs LY, G/R {gr_val}%"
    p_head.line_spacing = 0.95
    p_head.space_before = Pt(1)
    p_head.space_after = Pt(0.5)
    p_head.font.name = FONT_NAME
    p_head.font.size = Pt(8.5)
    p_head.font.bold = True
    p_head.font.color.rgb = RGBColor(0, 0, 0)
    for item in top5_list:
        p_item = tf.add_paragraph()
        p_item.text = item
        p_item.line_spacing = 0.95
        p_item.space_before = Pt(0)
        p_item.space_after = Pt(0.5)
        p_item.font.name = FONT_NAME
        p_item.font.size = Pt(8.5)
        p_item.font.bold = False
        p_item.font.color.rgb = RGBColor(0, 0, 0)
    if top5_list and len(tf.paragraphs) > 0:
        tf.paragraphs[-1].space_after = Pt(2)

def _build_cmp_group_row_map(table):
    mapping = {}
    for r_i, row in enumerate(table.rows):
        txt = (row.cells[0].text or "").strip().lower()
        if txt == "service":
            txt = "services"
        if txt in ALL_GRP_LABELS and txt not in mapping:
            mapping[txt] = r_i
    return mapping

def _build_detail_row_map(table):
    mapping = {}
    for r_i, row in enumerate(table.rows):
        for c_i in range(min(3, len(row.cells))):
            txt = (row.cells[c_i].text or "").strip().lower()
            if txt == "service":
                txt = "services"
            if txt in ALL_GRP_LABELS and txt not in mapping:
                mapping[txt] = r_i
    return mapping

def populate_detail_slide(slide_dtl, store, smb_gr_tw, sales_fmt_gr_tw, prof_rows, enduser_data, top5_map):
    code = store["code"]
    for shape in slide_dtl.shapes:
        if shape.has_text_frame:
            text_content = shape.text_frame.text
            if "Store" in text_content or "PASAR REBO" in text_content:
                set_store_name_text(shape, store["name"])
            elif "Performance by Customer" in text_content or "MTD" in text_content:
                set_header_text_formatted(shape, f"■ {str_mtd_header}", font_size=12)

    for shape in slide_dtl.shapes:
        if shape.has_table:
            table = shape.table
            if len(table.columns) >= 10:
                row_map = _build_detail_row_map(table)
                col_start = 3 if len(table.columns) >= 14 else 2

                for idx, lbl in enumerate(SMB_LABELS):
                    if idx >= len(smb_gr_tw):
                        break
                    r_target = row_map.get(lbl, idx + 2)
                    if r_target < len(table.rows):
                        for c_idx, val in enumerate(smb_gr_tw[idx]):
                            c_target = col_start + c_idx
                            if c_target < len(table.columns):
                                set_cell_text_center(table.cell(r_target, c_target), str(val), font_size=9.5)

                for idx, lbl in enumerate(SALES_LABELS):
                    if idx >= len(sales_fmt_gr_tw):
                        break
                    r_target = row_map.get(lbl, idx + 5)
                    if r_target < len(table.rows):
                        for c_idx, val in enumerate(sales_fmt_gr_tw[idx]):
                            c_target = col_start + c_idx
                            if c_target < len(table.columns):
                                set_cell_text_center(table.cell(r_target, c_target), str(val), font_size=9.5)
            else:
                first_row_txt = " ".join([str(c.text or "").strip().lower() for c in table.rows[0].cells]) if len(table.rows) > 0 else ""
                second_row_txt = " ".join([str(c.text or "").strip().lower() for c in table.rows[1].cells]) if len(table.rows) > 1 else ""
                is_prof_table = ("profesional" in first_row_txt) or ("profesional" in second_row_txt) or (shape.left < 3500000)
                target_rows = prof_rows if (is_prof_table and prof_rows) else (enduser_data if not is_prof_table else None)
                if target_rows:
                    for r_idx, row_data in enumerate(target_rows):
                        for c_idx, val in enumerate(row_data):
                            row_target = r_idx + 2
                            col_target = c_idx + 1
                            if row_target < len(table.rows) and col_target < len(table.columns):
                                set_cell_text_center(table.cell(row_target, col_target), str(val), font_size=8)

    for shape in slide_dtl.shapes:
        if shape.has_text_frame:
            tf = shape.text_frame
            text_full = tf.text
            if "GAP Retail" in text_full or "GAP Horeka" in text_full or "GAP Service" in text_full:
                tf.clear()
                add_analysis_block(tf, "GAP Retail", sales_fmt_gr_tw[0][2], sales_fmt_gr_tw[0][3], top5_map.get((code, "20"), []))
                add_analysis_block(tf, "GAP Horeka", sales_fmt_gr_tw[1][2], sales_fmt_gr_tw[1][3], top5_map.get((code, "30"), []))
                add_analysis_block(tf, "GAP Service", sales_fmt_gr_tw[2][2], sales_fmt_gr_tw[2][3], top5_map.get((code, "40"), []))
            elif "Sales" in text_full or (len(text_full.strip()) == 0 and shape.top > 4000000):
                tf.clear()
                add_analysis_block(tf, "Sales", sales_fmt_gr_tw[4][2], sales_fmt_gr_tw[4][3], top5_map.get((code, "50"), []))

    normalize_slide_fonts(slide_dtl)

if st.button("Generate File PPT", type="primary", use_container_width=True):
    if not excel_file_sales_lw or not excel_file_sales_tw or not excel_file_enduser or not excel_file_top5:
        st.error("Harap upload KEEMPAT file Excel terlebih dahulu!")
    elif not os.path.exists(TEMPLATE_PPT_PATH):
        st.error(f"File template '{TEMPLATE_PPT_PATH}' tidak ditemukan di folder project!")
    else:
        progress = st.progress(0, text="Membaca template & file Excel...")
        with open(TEMPLATE_PPT_PATH, "rb") as f:
            template_bytes = f.read()

        lw_bytes = excel_file_sales_lw.getvalue()
        tw_bytes = excel_file_sales_tw.getvalue()

        ppt_lw = index_ppt_sheet(lw_bytes)
        ppt_tw = index_ppt_sheet(tw_bytes)

        progress.progress(25, text="Mengagregasi sheet RD, Pnl, RcustEx (LW & TW)...")
        rd_lw, rd_div_lw, pnl_lw, rc_lw = aggregate_rd_pnl_rcust(lw_bytes)
        del lw_bytes
        gc.collect()

        rd_tw, rd_div_tw, pnl_tw, rc_tw = aggregate_rd_pnl_rcust(tw_bytes)
        del tw_bytes
        gc.collect()

        all_codes = [s["code"] for reg_stores in REGION_MAP.values() for s in reg_stores]
        smb_cache_lw = build_smb_cache(all_codes, rd_lw, rd_div_lw, pnl_lw, rc_lw)
        smb_cache_tw = build_smb_cache(all_codes, rd_tw, rd_div_tw, pnl_tw, rc_tw)
        del rd_lw, rd_div_lw, pnl_lw, rc_lw, rd_tw, rd_div_tw, pnl_tw, rc_tw
        gc.collect()

        progress.progress(45, text="Mengagregasi Mentah End User & TOP 50...")
        enduser_map = aggregate_enduser(excel_file_enduser)
        top5_map = index_top5(excel_file_top5)
        gc.collect()

        blank_layout = Presentation(io.BytesIO(template_bytes)).slide_layouts[6]

        def append_store_slides(target_prs, store):
            code = store["code"]
            if code not in ppt_lw or code not in ppt_tw:
                return
            sales_fmt_lw, sales_num_lw, _, _ = parse_sales_block(ppt_lw[code])
            sales_fmt_tw, sales_num_tw, sales_fmt_gr_tw, prof_rows_tw = parse_sales_block(ppt_tw[code])
            smb_cmp_lw, _, smb_num_lw = smb_cache_lw.get(code, ([[]]*3, [[]]*3, [[0.0]*11]*3))
            smb_cmp_tw, smb_gr_tw, smb_num_tw = smb_cache_tw.get(code, ([[]]*3, [[]]*3, [[0.0]*11]*3))
            enduser_data = enduser_map.get(code)

            # --- SLIDE 3 ---
            temp_prs_cmp = Presentation(io.BytesIO(template_bytes))
            slide_cmp = temp_prs_cmp.slides[2]
            for shape in slide_cmp.shapes:
                if shape.has_text_frame:
                    text_content = shape.text_frame.text
                    if "Store" in text_content or "PASAR REBO" in text_content:
                        set_store_name_text(shape, store["name"])
                    elif "Performance by Customer" in text_content or "MTD" in text_content:
                        set_header_text_formatted(shape, f"■ {str_mtd_header} (This Week vs Last Week)", font_size=12)

            for shape in slide_cmp.shapes:
                if shape.has_table and len(shape.table.columns) >= 13:
                    table = shape.table
                    grp_map = _build_cmp_group_row_map(table)
                    date_col = 3 if len(table.columns) >= 14 else 1
                    data_col_start = date_col + 1

                    # SMB: LW (base_row), TW (base_row + 1), Gap (base_row + 2)
                    for s_idx, lbl in enumerate(SMB_LABELS):
                        if s_idx >= len(smb_cmp_tw):
                            break
                        base_row = grp_map.get(lbl, (s_idx * 3) + 2)
                        if base_row < len(table.rows):
                            set_cell_text_center(table.cell(base_row, date_col), str_date_lw, font_size=9.5)
                            for c_idx, val in enumerate(smb_cmp_lw[s_idx]):
                                if data_col_start + c_idx < len(table.columns):
                                    set_cell_text_center(table.cell(base_row, data_col_start + c_idx), str(val), font_size=9.5)
                        if base_row + 1 < len(table.rows):
                            set_cell_text_center(table.cell(base_row + 1, date_col), str_date_tw, font_size=9.5)
                            for c_idx, val in enumerate(smb_cmp_tw[s_idx]):
                                if data_col_start + c_idx < len(table.columns):
                                    set_cell_text_center(table.cell(base_row + 1, data_col_start + c_idx), str(val), font_size=9.5)
                        if base_row + 2 < len(table.rows):
                            for c_idx in range(11):
                                gap_calc = smb_num_tw[s_idx][c_idx] - smb_num_lw[s_idx][c_idx]
                                if data_col_start + c_idx < len(table.columns):
                                    set_cell_text_center(
                                        table.cell(base_row + 2, data_col_start + c_idx),
                                        format_cell_value(gap_calc, is_sales=(c_idx in [0, 4, 5, 6, 7, 8, 9, 10])),
                                        font_size=9.5
                                    )

                    # Retailer .. Total All: LW (base_row), TW (base_row + 1), Gap (base_row + 2)
                    for grp_idx, lbl in enumerate(SALES_LABELS):
                        if grp_idx >= len(sales_fmt_tw):
                            break
                        base_row = grp_map.get(lbl, ((grp_idx + 3) * 3) + 2)
                        if base_row < len(table.rows):
                            set_cell_text_center(table.cell(base_row, date_col), str_date_lw, font_size=9.5)
                            for c_idx, val in enumerate(sales_fmt_lw[grp_idx]):
                                if data_col_start + c_idx < len(table.columns):
                                    set_cell_text_center(table.cell(base_row, data_col_start + c_idx), str(val), font_size=9.5)
                        if base_row + 1 < len(table.rows):
                            set_cell_text_center(table.cell(base_row + 1, date_col), str_date_tw, font_size=9.5)
                            for c_idx, val in enumerate(sales_fmt_tw[grp_idx]):
                                if data_col_start + c_idx < len(table.columns):
                                    set_cell_text_center(table.cell(base_row + 1, data_col_start + c_idx), str(val), font_size=9.5)
                        if base_row + 2 < len(table.rows):
                            for c_idx in range(11):
                                gap_calc = sales_num_tw[grp_idx][c_idx] - sales_num_lw[grp_idx][c_idx]
                                if data_col_start + c_idx < len(table.columns):
                                    set_cell_text_center(
                                        table.cell(base_row + 2, data_col_start + c_idx),
                                        format_cell_value(gap_calc, is_sales=(c_idx in [0, 4, 5, 6, 7, 8, 9, 10])),
                                        font_size=9.5
                                    )

            normalize_slide_fonts(slide_cmp)
            new_slide_cmp = target_prs.slides.add_slide(blank_layout)
            for shape in slide_cmp.shapes:
                new_slide_cmp.shapes._spTree.append(shape.element)

            # --- SLIDE 4 ---
            temp_prs_dtl = Presentation(io.BytesIO(template_bytes))
            slide_dtl = temp_prs_dtl.slides[3]
            populate_detail_slide(slide_dtl, store, smb_gr_tw, sales_fmt_gr_tw, prof_rows_tw, enduser_data, top5_map)
            new_slide_dtl = target_prs.slides.add_slide(blank_layout)
            for shape in slide_dtl.shapes:
                new_slide_dtl.shapes._spTree.append(shape.element)

        progress.progress(70, text="Menyusun slide PPTX...")
        if target_choice == "ALL Region (Gabungan)":
            prs = Presentation(io.BytesIO(template_bytes))
            update_cover_date(prs, str_cover_date)
            for reg in ["Region 1", "Region 2", "Region 3"]:
                temp_prs_reg = Presentation(io.BytesIO(template_bytes))
                slide_reg = temp_prs_reg.slides[1]
                for shape in slide_reg.shapes:
                    if shape.has_text_frame and "Region" in shape.text:
                        set_region_slide_title(shape, reg)
                normalize_slide_fonts(slide_reg)
                new_slide_reg = prs.slides.add_slide(blank_layout)
                for shape in slide_reg.shapes:
                    new_slide_reg.shapes._spTree.append(shape.element)
                for store in REGION_MAP[reg]:
                    append_store_slides(prs, store)
            for _ in range(3):
                rId = prs.slides._sldIdLst[1].rId
                prs.part.drop_rel(rId)
                del prs.slides._sldIdLst[1]
            filename = f"Report_ALL_REGIONS_{datetime.date.today().strftime('%Y%m%d')}.pptx"
        else:
            prs = Presentation(io.BytesIO(template_bytes))
            update_cover_date(prs, str_cover_date)
            if len(prs.slides) >= 2:
                for shape in prs.slides[1].shapes:
                    if shape.has_text_frame and "Region" in shape.text:
                        set_region_slide_title(shape, target_choice)
                normalize_slide_fonts(prs.slides[1])
            for store in REGION_MAP[target_choice]:
                append_store_slides(prs, store)
            for _ in range(2):
                rId = prs.slides._sldIdLst[2].rId
                prs.part.drop_rel(rId)
                del prs.slides._sldIdLst[2]
            filename = f"Report_{target_choice.replace(' ', '_')}_{datetime.date.today().strftime('%Y%m%d')}.pptx"

        out = io.BytesIO()
        prs.save(out)
        st.session_state["last_ppt"] = {"name": filename, "bytes": out.getvalue()}
        del prs, out, enduser_map, top5_map, smb_cache_lw, smb_cache_tw
        gc.collect()
        progress.progress(100, text="Selesai!")

if st.session_state["last_ppt"]:
    st.success("✅ Generate Berhasil! Silakan unduh file:")
    st.download_button(
        label=f"📥 Download {st.session_state['last_ppt']['name']}",
        data=st.session_state["last_ppt"]["bytes"],
        file_name=st.session_state["last_ppt"]["name"],
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        use_container_width=True
    )
