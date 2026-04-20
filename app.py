import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import io
import datetime
import base64
import os
import threading
import smtplib
import schedule
import json
import pathlib
import requests
import time as _time
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from fpdf import FPDF
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── Logo ────────────────────────────────────────────────────────────────────
def get_logo_b64():
    if os.path.exists("daco.png"):
        with open("daco.png", "rb") as f:
            return base64.b64encode(f.read()).decode()
    return None
LOGO_B64 = get_logo_b64()

# ─── Page Config ─────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Daco Engineering | Packaging MIS",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─── CSS ─────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
  .stApp { background-color: #0b0e1a; }
  .main .block-container { padding: 1rem 1.8rem; }

  .top-header {
    background: linear-gradient(90deg, #0d1526 0%, #1a1f3a 50%, #0d1526 100%);
    border-bottom: 3px solid #cc0000;
    border-radius: 12px; padding: 14px 24px;
    display: flex; align-items: center; gap: 20px;
    margin-bottom: 1.2rem;
    box-shadow: 0 6px 24px rgba(0,0,0,0.6);
  }
  .top-header img { height: 54px; }
  .th-text { flex: 1; }
  .th-title { color: #fff; font-size: 1.45rem; font-weight: 700; }
  .th-sub   { color: #8b9abf; font-size: 0.78rem; margin-top: 3px; }
  .th-date  { color: #cc0000; font-size: 0.72rem; font-weight: 700;
              background: rgba(204,0,0,0.1); border: 1px solid #cc0000;
              border-radius: 6px; padding: 4px 10px; white-space: nowrap; }

  /* Lot selector tabs */
  .lot-selector {
    display: flex; gap: 8px; margin-bottom: 8px;
  }
  .lot-btn {
    flex: 1; padding: 10px 6px; border-radius: 8px; border: none;
    font-weight: 700; font-size: 0.85rem; cursor: pointer;
    text-align: center; transition: all 0.2s;
  }
  .lot-btn-active {
    background: linear-gradient(135deg,#cc0000,#e63333);
    color: white; box-shadow: 0 4px 12px rgba(204,0,0,0.4);
  }
  .lot-btn-inactive {
    background: #1e2240; color: #8b9abf;
    border: 1px solid #2a3060;
  }

  .kpi-card {
    background: linear-gradient(145deg, #141828, #1c2240);
    border: 1px solid #2a3060; border-radius: 12px;
    padding: 14px 10px; text-align: center;
    box-shadow: 0 4px 14px rgba(0,0,0,0.4);
    position: relative; overflow: hidden;
  }
  .kpi-card::before { content:""; position:absolute; top:0; left:0; right:0; height:3px; }
  .kpi-total::before    { background:#5b8af5; }
  .kpi-required::before { background:#3b5bdb; }
  .kpi-received::before { background:#12b886; }
  .kpi-primary::before  { background:#f59f00; }
  .kpi-esr::before      { background:#cc0000; }
  .kpi-balance::before  { background:#e64980; }
  .kpi-pp::before       { background:#7950f2; }
  .kpi-sp::before       { background:#fd7e14; }

  .kpi-label {
    color:#7a85aa; font-size:0.63rem; font-weight:700;
    text-transform:uppercase; letter-spacing:1.2px;
    margin-bottom:7px; white-space:nowrap;
  }
  .kpi-value { color:#fff; font-size:2rem; font-weight:800; line-height:1; white-space:nowrap; }
  .kpi-sub   { font-size:0.68rem; margin-top:5px; white-space:nowrap; }
  .sub-blue   { color:#5b8af5; } .sub-green { color:#12b886; }
  .sub-yellow { color:#f59f00; } .sub-red   { color:#cc0000; }
  .sub-pink   { color:#e64980; } .sub-orange{ color:#fd7e14; }
  .sub-purple { color:#7950f2; }

  .sec-hdr {
    color:#c8d0f0; font-size:0.95rem; font-weight:700;
    border-left:3px solid #cc0000;
    padding:4px 0 4px 10px; margin:1rem 0 0.6rem 0;
  }

  .sum-table { width:100%; border-collapse:collapse; font-size:0.8rem; }
  .sum-table th {
    background:#1a3c8a; color:#fff; padding:7px 10px;
    text-align:center; font-size:0.7rem; font-weight:700;
    letter-spacing:0.5px; border:1px solid #243060;
  }
  .sum-table td { padding:6px 10px; text-align:center; border:1px solid #1e2440; color:#dde3f5; }
  .sum-table tr:nth-child(even) td { background:#131728; }
  .sum-table tr:nth-child(odd)  td { background:#0f1320; }
  .sum-table tr.grand-total td  { background:#1a3c8a !important; color:#fff !important; font-weight:800; font-size:0.85rem; }
  .sum-table tr:hover td        { background:#1c2545 !important; }
  .td-station { font-weight:700; color:#5b8af5 !important; text-align:left !important; }
  .td-ok   { color:#12b886 !important; font-weight:600; }
  .td-warn { color:#f59f00 !important; font-weight:600; }
  .td-bad  { color:#e64980 !important; font-weight:600; }
  .badge { display:inline-block; border-radius:4px; padding:1px 7px; font-size:0.68rem; font-weight:700; }
  .badge-green  { background:rgba(18,184,134,0.18); color:#12b886; }

  .sidebar-logo {
    background:linear-gradient(135deg,#0d1526,#161c35);
    border:1px solid #2e3560; border-radius:10px;
    padding:12px; text-align:center; margin-bottom:8px;
  }
  .sidebar-logo img { max-width:145px; }
  .sidebar-company { color:#cc0000; font-size:0.65rem; font-weight:700;
    letter-spacing:2px; margin-top:6px; text-transform:uppercase; }

  .stDownloadButton > button {
    background:linear-gradient(135deg,#cc0000,#e63333);
    color:white; border:none; border-radius:8px;
    padding:8px 16px; font-weight:600; width:100%;
  }
  .stDownloadButton > button:hover { background:linear-gradient(135deg,#e63333,#ff5555); }

  /* Lot badge */
  .lot-badge-11 {
    display:inline-block; background:linear-gradient(135deg,#cc0000,#e63333);
    color:white; font-size:0.7rem; font-weight:800; border-radius:20px;
    padding:3px 12px; letter-spacing:1px; margin-left:8px;
  }
  .lot-badge-10 {
    display:inline-block; background:linear-gradient(135deg,#3b5bdb,#4c6ef5);
    color:white; font-size:0.7rem; font-weight:800; border-radius:20px;
    padding:3px 12px; letter-spacing:1px; margin-left:8px;
  }

  /* Progress bar */
  .prog-wrap { background:#1e2440; border-radius:20px; height:18px;
               overflow:hidden; margin:4px 0; }
  .prog-fill  { height:100%; border-radius:20px; display:flex;
                align-items:center; justify-content:flex-end;
                padding-right:6px; font-size:0.65rem; font-weight:700; color:#fff; }

  /* Aging badge */
  .age-ok   { background:rgba(18,184,134,0.18); color:#12b886;
              border-radius:4px; padding:2px 8px; font-size:0.7rem; font-weight:700; }
  .age-warn { background:rgba(245,159,0,0.18); color:#f59f00;
              border-radius:4px; padding:2px 8px; font-size:0.7rem; font-weight:700; }
  .age-bad  { background:rgba(230,73,128,0.18); color:#e64980;
              border-radius:4px; padding:2px 8px; font-size:0.7rem; font-weight:700; }
  .age-crit { background:rgba(204,0,0,0.25); color:#ff4444;
              border-radius:4px; padding:2px 8px; font-size:0.7rem; font-weight:700; }

  /* Watch list star */
  .watch-star { cursor:pointer; font-size:1.1rem; }

  /* Light mode overrides */
  .light-mode .stApp { background-color:#f4f6fb !important; }
  .light-mode .kpi-card { background:linear-gradient(145deg,#fff,#f0f4ff) !important;
                           border-color:#d0d8f0 !important; }
  .light-mode .kpi-label { color:#4a5280 !important; }
  .light-mode .kpi-value { color:#1a1f3a !important; }
  .light-mode .sum-table td { color:#2a2f50 !important; }
  .light-mode .sum-table tr:nth-child(even) td { background:#eef2ff !important; }
  .light-mode .sum-table tr:nth-child(odd)  td { background:#f8f9ff !important; }
  .light-mode .sec-hdr { color:#1a1f3a !important; }
  .light-mode .top-header { background:linear-gradient(90deg,#1a3c8a,#2a4fa0,#1a3c8a) !important; }
</style>
""", unsafe_allow_html=True)

# ─── Config & URL Management ─────────────────────────────────────────────────
XLSX_MAGIC = b"PK"

LOT_CONFIG = {
    "11": {
        "config_file": "config_lot11.json",
        "default_url": (
            "https://www.dropbox.com/scl/fi/iiau7mljua61ubhpy4gff/"
            "11th-Lot-Working-File.xlsx"
            "?rlkey=j6fxy9fbvggm4dffemkh35kf4&st=bp0wrf9p&dl=1"
        ),
        "label": "LOT 11",
        "color": "#cc0000",
        "badge": "lot-badge-11",
    },
    "10": {
        "config_file": "config_lot10.json",
        "default_url": (
            "https://www.dropbox.com/scl/fi/mzjc5d18cqewafw8iu62h/"
            "10th-Lot-Working-File.xlsx"
            "?rlkey=q6ui5xo8erhe9wbghk16xggi7&st=bgk3k1nk&dl=1"
        ),
        "label": "LOT 10",
        "color": "#3b5bdb",
        "badge": "lot-badge-10",
    },
}

def load_config(lot):
    cfg_file = LOT_CONFIG[lot]["config_file"]
    if pathlib.Path(cfg_file).exists():
        try:
            return json.loads(pathlib.Path(cfg_file).read_text())
        except Exception:
            pass
    return {"dropbox_url": LOT_CONFIG[lot]["default_url"]}

def save_config(lot, cfg):
    pathlib.Path(LOT_CONFIG[lot]["config_file"]).write_text(json.dumps(cfg, indent=2))

def get_dropbox_url(lot):
    url = load_config(lot).get("dropbox_url", LOT_CONFIG[lot]["default_url"]).strip()
    url = url.replace("dl=0", "dl=1")
    if "dl=" not in url:
        url += ("&" if "?" in url else "?") + "dl=1"
    return url

def download_with_retry(url, retries=6, delay=4):
    clean_url = url.replace("dl=0", "dl=1")
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            resp = requests.get(clean_url, headers=headers, timeout=90, stream=True)
            resp.raise_for_status()
            ct = resp.headers.get("Content-Type", "")
            if "html" in ct.lower():
                raise ValueError(f"Dropbox returned HTML (link may have expired).")
            data = b""
            for chunk in resp.iter_content(chunk_size=65536):
                if chunk:
                    data += chunk
            if not data[:2] == XLSX_MAGIC:
                raise ValueError("Downloaded file is not valid Excel.")
            return io.BytesIO(data)
        except Exception as e:
            last_error = e
            if attempt < retries:
                _time.sleep(delay * attempt)
    raise last_error

def _find_header_row(file_bytes, sheet_name, search_col, max_scan=12):
    """
    Scan first max_scan rows of a sheet to find the row that contains
    search_col text — this is the true header row index for pandas.
    Returns 0 as safe fallback.
    """
    try:
        wb = openpyxl.load_workbook(file_bytes, read_only=True, data_only=True)
        ws = wb[sheet_name]
        for i, row in enumerate(ws.iter_rows(max_row=max_scan, values_only=True)):
            for cell in row:
                if cell is not None and search_col.lower() in str(cell).lower():
                    wb.close()
                    return i
        wb.close()
    except Exception:
        pass
    return 0

@st.cache_data(ttl=300)
def load_data(lot):
    try:
        file_bytes = download_with_retry(get_dropbox_url(lot))

        # ── Auto-detect real header rows (immune to extra title/logo rows) ────
        wf_hdr = _find_header_row(file_bytes, "Working File", "Sr.No",     max_scan=12)
        file_bytes.seek(0)
        sm_hdr = _find_header_row(file_bytes, "Summary",      "Row Labels", max_scan=12)
        file_bytes.seek(0)

        wf = pd.read_excel(file_bytes, sheet_name="Working File",
                           header=wf_hdr, engine="openpyxl")
        file_bytes.seek(0)
        sm = pd.read_excel(file_bytes, sheet_name="Summary",
                           header=sm_hdr, engine="openpyxl")

    except ValueError as e:
        st.error(f"Dropbox file error: {e}")
        st.info("Check that the Dropbox link is valid and publicly shared.")
        st.stop()
    except Exception as e:
        st.error(f"Cannot load data: {e}")
        st.info("Check your internet connection and refresh.")
        st.stop()

    # ── Clean column names ────────────────────────────────────────────────────
    wf.columns = wf.columns.astype(str).str.strip()
    sm.columns = sm.columns.astype(str).str.strip()

    # Drop any rows with no Sr.No (blank rows, merged title leftovers)
    if "Sr.No" in wf.columns:
        wf = wf[pd.to_numeric(wf["Sr.No"], errors="coerce").notna()].reset_index(drop=True)

    # ── Force Working File numeric columns ────────────────────────────────────
    for c in ["Required Qty 10veh.", "Received Qty", "Primary Qty", "ESR Qty",
              "Qty/veh", "Weight/qty  in kgs", "Weight for 10 Vehicle qty in kgs"]:
        if c in wf.columns:
            wf[c] = pd.to_numeric(wf[c], errors="coerce")

    # ── Force Summary numeric columns (everything except Row Labels) ──────────
    for c in sm.columns:
        if c != "Row Labels":
            sm[c] = pd.to_numeric(sm[c], errors="coerce").fillna(0)

    # ── Force date columns ────────────────────────────────────────────────────
    for c in ["Received Date", "Primary Date", "ESR Date"]:
        if c in wf.columns:
            wf[c] = pd.to_datetime(wf[c], errors="coerce")

    # ── Force text columns → string (prevents ArrowInvalid mixed-type error) ──
    str_cols = ["Part No.", "Part No", "Part No.1", "Part description",
                "Kit", "Kit name ", "Buyer", "Vendor Name", "Station",
                "Origin", "Category", "Box No", "ESR No", "Container No",
                "Remarks", "Box No.1", "ESR No.1"]
    for c in str_cols:
        if c in wf.columns:
            wf[c] = wf[c].astype(str).str.strip().replace("nan", "")

    wf["Sr.No"] = pd.to_numeric(wf["Sr.No"], errors="coerce")
    return wf, sm

def load_email_config(lot="11"):
    cfg = load_config(lot)
    return cfg.get("email_cfg", {
        "sender_email":    "suraj.ishwar@dacoengg.com",
        "sender_password": "Surajsuraj@1405",
        "recipients":      "suraj.ishwar@dacoengg.com;parthiban@dacoengg.com",
        "send_time":       "18:50",
        "enabled":         False,
        "last_sent":       "",
    })

def save_email_config(lot, ecfg):
    cfg = load_config(lot)
    cfg["email_cfg"] = ecfg
    save_config(lot, cfg)

def build_dashboard_pdf_for_email(df_data, summary_data, lot="11"):
    """Build a combined daily MIS summary PDF for email attachment."""
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    # Header
    BH = 40
    pdf.set_fill_color(13, 21, 38); pdf.rect(0, 0, 210, BH, "F")
    pdf.set_fill_color(204, 0, 0);  pdf.rect(0, BH-2, 210, 2, "F")
    LOGO_W = 44
    if os.path.exists("daco.png"):
        pdf.image("daco.png", x=6, y=5, w=LOGO_W)
    pdf.set_draw_color(204, 0, 0); pdf.set_line_width(0.5)
    pdf.line(LOGO_W+12, 7, LOGO_W+12, BH-5)
    TX = LOGO_W + 17
    pdf.set_font("Helvetica", "B", 15); pdf.set_text_color(255, 255, 255)
    pdf.set_xy(TX, 10); pdf.cell(0, 8, f"LOT {lot} - DAILY MIS REPORT")
    pdf.set_font("Helvetica", "", 8); pdf.set_text_color(180, 195, 230)
    pdf.set_xy(TX, 20); pdf.cell(0, 5, "Supply Chain & Packaging Operations  |  Daco Engineering")
    pdf.set_font("Helvetica", "I", 8); pdf.set_text_color(150, 165, 200)
    pdf.set_xy(TX, 28)
    pdf.cell(0, 5, f"Generated: {datetime.datetime.now().strftime('%d-%b-%Y %H:%M')}  |  Auto Daily Report")
    pdf.ln(BH)

    # Grand total KPI banner
    gt = summary_data[summary_data.iloc[:,0].astype(str).str.contains("Grand", na=False)].iloc[0]
    total_req  = int(gt["Count of Required Qty 10veh."])
    total_recv = int(gt["Count of Received Qty"])
    total_prim = int(gt["Count of Primary Qty"])
    total_esr  = int(gt["Count of ESR Qty"])
    total_bal  = int(gt["Balance From Required"])
    total_sp   = int(gt["Secondary Pending"])

    pdf.set_fill_color(26, 60, 138)
    pdf.set_font("Helvetica", "B", 9); pdf.set_text_color(255, 255, 255)
    cw = 190 / 6
    for lbl, val in [("Required", total_req), ("Received", total_recv),
                     ("Primary",  total_prim), ("ESR Done", total_esr),
                     ("Balance",  total_bal),  ("Sec.Pend", total_sp)]:
        pct_str = f" ({val/total_req*100:.0f}%)" if total_req and lbl not in ["Required","Balance","Sec.Pend"] else ""
        pdf.cell(cw, 10, f"{lbl}: {val}{pct_str}", border=1, align="C", fill=True)
    pdf.ln(14)

    # Station-wise table
    pdf.set_font("Helvetica", "B", 10); pdf.set_text_color(26, 60, 138)
    pdf.cell(0, 7, "Station-wise Summary", ln=True)
    pdf.ln(1)

    col_w = [28, 22, 28, 22, 22, 22, 24, 24]
    headers = ["Station", "Required", "Received", "Primary", "ESR", "Balance", "Prim.Pend.", "Sec.Pend."]
    pdf.set_fill_color(26, 60, 138); pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9)
    for h, w in zip(headers, col_w):
        pdf.cell(w, 8, h, border=1, align="C", fill=True)
    pdf.ln()

    stn_data = summary_data[~summary_data.iloc[:,0].astype(str).str.contains("Grand", na=False)]
    alt = False
    for _, r in stn_data.iterrows():
        alt = not alt
        pdf.set_fill_color(235, 240, 255) if alt else pdf.set_fill_color(255, 255, 255)
        stn  = str(r["Row Labels"])
        req  = int(r["Count of Required Qty 10veh."])
        recv = int(r["Count of Received Qty"])
        prim = int(r["Count of Primary Qty"])
        esr  = int(r["Count of ESR Qty"])
        bal  = int(r["Balance From Required"])
        pp   = int(r["Primary Pending"])
        sp   = int(r["Secondary Pending"])
        recv_p = f"{recv/req*100:.0f}%" if req else "-"

        pdf.set_font("Helvetica", "B", 8); pdf.set_text_color(26, 60, 138)
        pdf.cell(col_w[0], 7, stn, border=1, fill=True)
        pdf.set_font("Helvetica", "", 8); pdf.set_text_color(30, 30, 30)
        pdf.cell(col_w[1], 7, str(req),  border=1, align="C", fill=True)
        pdf.set_text_color(18, 184, 134); pdf.set_font("Helvetica", "B", 8)
        pdf.cell(col_w[2], 7, f"{recv}({recv_p})", border=1, align="C", fill=True)
        pdf.set_font("Helvetica", "", 8); pdf.set_text_color(30, 30, 30)
        pdf.cell(col_w[3], 7, str(prim), border=1, align="C", fill=True)
        pdf.cell(col_w[4], 7, str(esr),  border=1, align="C", fill=True)
        if bal > 10: pdf.set_text_color(230, 73, 128); pdf.set_font("Helvetica","B",8)
        elif bal > 0: pdf.set_text_color(245,159,0); pdf.set_font("Helvetica","B",8)
        else: pdf.set_text_color(18,184,134); pdf.set_font("Helvetica","",8)
        pdf.cell(col_w[5], 7, str(bal), border=1, align="C", fill=True)
        pdf.set_font("Helvetica","",8); pdf.set_text_color(30,30,30)
        pdf.cell(col_w[6], 7, str(pp), border=1, align="C", fill=True)
        if sp > 0: pdf.set_text_color(230,73,128); pdf.set_font("Helvetica","B",8)
        pdf.cell(col_w[7], 7, str(sp), border=1, align="C", fill=True)
        pdf.ln()

    # Grand total row
    pdf.set_fill_color(26,60,138); pdf.set_text_color(255,255,255); pdf.set_font("Helvetica","B",9)
    for val, w in zip(["Grand Total",str(total_req),str(total_recv),str(total_prim),
                        str(total_esr),str(total_bal),"-",str(total_sp)], col_w):
        pdf.cell(w, 8, val, border=1, align="C", fill=True)
    pdf.ln(10)

    # Pending parts list
    pending = df_data[df_data["Received Qty"].isna() | (df_data["Received Qty"] == 0)]
    if len(pending) > 0:
        pdf.set_font("Helvetica","B",10); pdf.set_text_color(204,0,0)
        pdf.cell(0, 7, f"Pending Parts - Not Yet Received ({len(pending)} parts)", ln=True)
        pdf.ln(1)
        ph = ["Part No.", "Description", "Station", "Required Qty", "Buyer"]
        pw = [30, 75, 18, 30, 37]
        pdf.set_fill_color(204,0,0); pdf.set_text_color(255,255,255); pdf.set_font("Helvetica","B",8)
        for h, w in zip(ph, pw): pdf.cell(w, 7, h, border=1, align="C", fill=True)
        pdf.ln()
        alt2 = False
        for _, row in pending.head(30).iterrows():
            alt2 = not alt2
            pdf.set_fill_color(255,240,240) if alt2 else pdf.set_fill_color(255,255,255)
            pdf.set_font("Helvetica","",7); pdf.set_text_color(30,30,30)
            vals = [
                str(row.get("Part No.",""))[:18],
                str(row.get("Part description",""))[:45],
                str(row.get("Station","")),
                str(row.get("Required Qty 10veh.","")),
                str(row.get("Buyer",""))[:20],
            ]
            for v, w in zip(vals, pw): pdf.cell(w, 6, v, border=1, fill=True)
            pdf.ln()
        if len(pending) > 30:
            pdf.set_font("Helvetica","I",8); pdf.set_text_color(130,130,130)
            pdf.cell(0, 6, f"  ... and {len(pending)-30} more pending parts", ln=True)

    # Footer
    pdf.set_y(-14); pdf.set_font("Helvetica","I",8); pdf.set_text_color(130,130,130)
    pdf.cell(0, 6,
        f"Lot 11  |  Daco Engineering  |  Auto Daily Report  |  {datetime.date.today().strftime('%d-%b-%Y')}",
        align="C")
    return bytes(pdf.output())


def send_daily_email(df_data, summary_data, ecfg, lot="11"):
    """Send daily report email with PDF attachments via Outlook SMTP."""
    try:
        sender      = ecfg["sender_email"].strip()
        password    = ecfg["sender_password"].strip()
        recipients  = [r.strip() for r in ecfg["recipients"].replace(",",";").split(";") if r.strip()]
        today_str   = datetime.date.today().strftime("%d %B %Y")
        today_file  = datetime.date.today().strftime("%d%b%Y")

        # Build PDF
        pdf_bytes = build_dashboard_pdf_for_email(df_data, summary_data, lot)

        # Grand totals for email body
        gt       = summary_data[summary_data.iloc[:,0].astype(str).str.contains("Grand",na=False)].iloc[0]
        t_req    = int(gt["Count of Required Qty 10veh."])
        t_recv   = int(gt["Count of Received Qty"])
        t_prim   = int(gt["Count of Primary Qty"])
        t_esr    = int(gt["Count of ESR Qty"])
        t_bal    = int(gt["Balance From Required"])
        t_sp     = int(gt["Secondary Pending"])
        pending  = df_data[df_data["Received Qty"].isna()|(df_data["Received Qty"]==0)]

        # Email body HTML
        html_body = f"""
<html><body style="font-family:Arial,sans-serif;background:#f4f6fb;padding:20px;">
<div style="max-width:650px;margin:auto;background:#fff;border-radius:12px;
            box-shadow:0 4px 20px rgba(0,0,0,0.1);overflow:hidden;">

  <!-- Header -->
  <div style="background:linear-gradient(90deg,#0d1526,#1a1f3a);padding:22px 28px;
              border-bottom:3px solid #cc0000;">
    <h2 style="color:#fff;margin:0;font-size:1.3rem;">
      LOT {lot} &mdash; Daily Packaging MIS Report
    </h2>
    <p style="color:#8b9abf;margin:6px 0 0;font-size:0.85rem;">
      {today_str} &nbsp;|&nbsp; Daco Engineering Operations
    </p>
  </div>

  <!-- KPI cards -->
  <div style="padding:20px 28px;">
    <table width="100%" cellspacing="6" cellpadding="0">
      <tr>
        <td align="center" style="background:#e8f0fe;border-radius:8px;padding:12px;">
          <div style="color:#666;font-size:0.65rem;font-weight:700;
                      text-transform:uppercase;letter-spacing:1px;">Required</div>
          <div style="color:#1a3c8a;font-size:1.6rem;font-weight:800;">{t_req:,}</div>
        </td>
        <td align="center" style="background:#e6faf3;border-radius:8px;padding:12px;">
          <div style="color:#666;font-size:0.65rem;font-weight:700;
                      text-transform:uppercase;letter-spacing:1px;">Received</div>
          <div style="color:#12b886;font-size:1.6rem;font-weight:800;">{t_recv:,}</div>
          <div style="color:#12b886;font-size:0.75rem;">{t_recv/t_req*100:.1f}%</div>
        </td>
        <td align="center" style="background:#fff8e1;border-radius:8px;padding:12px;">
          <div style="color:#666;font-size:0.65rem;font-weight:700;
                      text-transform:uppercase;letter-spacing:1px;">Primary Done</div>
          <div style="color:#f59f00;font-size:1.6rem;font-weight:800;">{t_prim:,}</div>
          <div style="color:#f59f00;font-size:0.75rem;">{t_prim/t_recv*100:.1f}% of Recv</div>
        </td>
        <td align="center" style="background:#fdecea;border-radius:8px;padding:12px;">
          <div style="color:#666;font-size:0.65rem;font-weight:700;
                      text-transform:uppercase;letter-spacing:1px;">ESR Done</div>
          <div style="color:#cc0000;font-size:1.6rem;font-weight:800;">{t_esr:,}</div>
          <div style="color:#cc0000;font-size:0.75rem;">{t_esr/t_prim*100:.1f}% of Prim</div>
        </td>
      </tr>
      <tr>
        <td align="center" style="background:#fce4ec;border-radius:8px;padding:12px;">
          <div style="color:#666;font-size:0.65rem;font-weight:700;
                      text-transform:uppercase;letter-spacing:1px;">Balance Pending</div>
          <div style="color:#e64980;font-size:1.6rem;font-weight:800;">{t_bal:,}</div>
        </td>
        <td align="center" style="background:#fce4ec;border-radius:8px;padding:12px;">
          <div style="color:#666;font-size:0.65rem;font-weight:700;
                      text-transform:uppercase;letter-spacing:1px;">Sec. Pending</div>
          <div style="color:#e64980;font-size:1.6rem;font-weight:800;">{t_sp:,}</div>
        </td>
        <td align="center" style="background:#fce4ec;border-radius:8px;padding:12px;">
          <div style="color:#666;font-size:0.65rem;font-weight:700;
                      text-transform:uppercase;letter-spacing:1px;">Not Received</div>
          <div style="color:#e64980;font-size:1.6rem;font-weight:800;">{len(pending):,}</div>
        </td>
        <td align="center" style="background:#e8f0fe;border-radius:8px;padding:12px;">
          <div style="color:#666;font-size:0.65rem;font-weight:700;
                      text-transform:uppercase;letter-spacing:1px;">Total Parts</div>
          <div style="color:#1a3c8a;font-size:1.6rem;font-weight:800;">{len(df_data):,}</div>
        </td>
      </tr>
    </table>
  </div>

  <!-- Note -->
  <div style="padding:0 28px 20px;">
    <p style="color:#555;font-size:0.85rem;background:#f8f9fc;
              border-left:3px solid #cc0000;padding:10px 14px;border-radius:4px;">
      Please find the detailed <b>Station-wise Summary PDF</b> attached.<br>
      This is an automated daily report generated at 6:50 PM.
    </p>
  </div>

  <!-- Footer -->
  <div style="background:#0d1526;padding:14px 28px;text-align:center;">
    <p style="color:#8b9abf;font-size:0.75rem;margin:0;">
      Daco Engineering Operations &nbsp;|&nbsp; Lot 11 MIS Dashboard &nbsp;|&nbsp;
      Auto Report &mdash; {today_str}
    </p>
  </div>
</div>
</body></html>
"""

        # Build email
        msg = MIMEMultipart("alternative")
        msg["From"]    = sender
        msg["To"]      = ", ".join(recipients)
        msg["Subject"] = f"Lot {lot} Daily MIS Report - {today_str} | Daco Engineering"
        msg.attach(MIMEText(html_body, "html"))

        # Attach PDF
        part = MIMEBase("application", "octet-stream")
        part.set_payload(pdf_bytes)
        encoders.encode_base64(part)
        part.add_header("Content-Disposition",
                        f'attachment; filename="Lot{lot}_Daily_MIS_{today_file}.pdf"')
        msg.attach(part)

        # ── Try multiple SMTP configs (corporate O365 may need different settings) ─
        smtp_configs = [
            ("smtp.office365.com", 587, "starttls"),
            ("smtp.office365.com", 25,  "starttls"),
            ("smtp-mail.outlook.com", 587, "starttls"),
        ]
        sent = False
        last_smtp_err = None
        for smtp_host, smtp_port, mode in smtp_configs:
            try:
                with smtplib.SMTP(smtp_host, smtp_port, timeout=20) as server:
                    server.ehlo()
                    if mode == "starttls":
                        server.starttls()
                        server.ehlo()
                    server.login(sender, password)
                    server.sendmail(sender, recipients, msg.as_string())
                sent = True
                break
            except smtplib.SMTPAuthenticationError as ae:
                last_smtp_err = ae
                break   # Auth error — no point retrying other ports
            except Exception as e:
                last_smtp_err = e
                continue

        if not sent:
            raise last_smtp_err

        # Save last sent timestamp
        ecfg["last_sent"] = datetime.datetime.now().strftime("%d-%b-%Y %H:%M")
        save_email_config(ecfg)
        return True, "Email sent successfully!"

    except smtplib.SMTPAuthenticationError:
        return False, (
            "Authentication failed for suraj.ishwar@dacoengg.com. "
            "Your IT admin needs to enable SMTP AUTH for your account in "
            "Microsoft 365 Admin Center → Users → Active Users → "
            "suraj.ishwar → Mail → Manage email apps → turn ON 'Authenticated SMTP'. "
            "Once enabled, try Send Now again with the same password."
        )
    except smtplib.SMTPException as e:
        return False, f"SMTP error: {e}"
    except Exception as e:
        return False, f"Error: {e}"


def run_scheduler(df_data, summary_data, ecfg, lot="11"):
    """Run schedule in background thread."""
    send_time = ecfg.get("send_time", "18:50")

    def job():
        cfg = load_email_config(lot)
        if cfg.get("enabled", False):
            df_fresh, sm_fresh = load_data(lot)
            send_daily_email(df_fresh, sm_fresh, cfg, lot)

    schedule.clear()
    schedule.every().day.at(send_time).do(job)

    while True:
        schedule.run_pending()
        import time as _t
        _t.sleep(30)



# ─── Start scheduler threads for both lots ───────────────────────────────────
for _lot_id in ["11", "10"]:
    _key = f"scheduler_{_lot_id}"
    if _key not in st.session_state:
        st.session_state[_key] = True
        _ecfg = load_email_config(_lot_id)
        if _ecfg.get("enabled", False):
            _t = threading.Thread(
                target=run_scheduler,
                args=(None, None, _ecfg, _lot_id),
                daemon=True
            )
            _t.start()




def pct(n, d): return f"{n/d*100:.1f}%" if d else "-"
def sec(icon, title, lot_color="#cc0000"):
    st.markdown(f'<div class="sec-hdr" style="border-left-color:{lot_color}">{icon} {title}</div>',
                unsafe_allow_html=True)
def kpi_html(label, value, sub, sub_cls, card_cls):
    return f"""<div class="kpi-card {card_cls}">
        <div class="kpi-label">{label}</div>
        <div class="kpi-value">{value}</div>
        <div class="kpi-sub {sub_cls}">{sub}</div>
    </div>"""

def show_pages(df, summary, fdf, page, lot, lot_label, lot_color):
    L = lot_label  # e.g. "LOT 11"
    N = lot        # "11" or "10"
    # Logo — rebuild fresh each call to ensure it loads
    _fresh_logo = get_logo_b64()
    logo_tag = f'<img src="data:image/png;base64,{_fresh_logo}">' if _fresh_logo else ""
    badge_cls = "lot-badge-11" if N == "11" else "lot-badge-10"
    now_str = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')

    if page == "🏠 Dashboard Overview":
        now_str  = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">{L} — Daily Packaging MIS Report</div>
                <div class="th-sub">Supply Chain &amp; Packaging Operations · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)
    
        # ── KPIs — pulled directly from Summary sheet Grand Total row ──────────
        gt = summary[summary.iloc[:, 0].astype(str).str.contains("Grand", na=False)].iloc[0]
        total_required  = int(gt["Count of Required Qty 10veh."])
        total_received  = int(gt["Count of Received Qty"])
        total_primary   = int(gt["Count of Primary Qty"])
        total_esr       = int(gt["Count of ESR Qty"])
        total_balance   = int(gt["Balance From Required"])
        total_prim_pend = int(gt["Primary Pending"])
        total_sec_pend  = int(gt["Secondary Pending"])
        total_parts     = len(fdf)
    
        # Row 1
        k1, k2, k3, k4 = st.columns(4)
        k1.markdown(kpi_html("Total Parts",  f"{total_parts:,}",    "unique part lines",                          "sub-blue",   "kpi-total"),    unsafe_allow_html=True)
        k2.markdown(kpi_html("Required",     f"{total_required:,}", "parts for 10 vehicles",                      "sub-blue",   "kpi-required"), unsafe_allow_html=True)
        k3.markdown(kpi_html("Received",     f"{total_received:,}", pct(total_received, total_required),          "sub-green",  "kpi-received"), unsafe_allow_html=True)
        k4.markdown(kpi_html("Primary Done", f"{total_primary:,}",  pct(total_primary,  total_received),          "sub-yellow", "kpi-primary"),  unsafe_allow_html=True)
    
        st.markdown("<div style='margin:8px 0'></div>", unsafe_allow_html=True)
    
        # Row 2
        k5, k6, k7, k8 = st.columns(4)
        k5.markdown(kpi_html("ESR Done",          f"{total_esr:,}",       pct(total_esr,       total_primary),   "sub-red",    "kpi-esr"),    unsafe_allow_html=True)
        k6.markdown(kpi_html("Balance Pending",   f"{total_balance:,}",   "parts not yet received",              "sub-pink",   "kpi-balance"), unsafe_allow_html=True)
        k7.markdown(kpi_html("Primary Pending",   f"{total_prim_pend:,}", "awaiting primary",                    "sub-purple", "kpi-pp"),     unsafe_allow_html=True)
        k8.markdown(kpi_html("Secondary Pending", f"{total_sec_pend:,}",  "ESR pending",                         "sub-orange", "kpi-sp"),     unsafe_allow_html=True)
    
        st.markdown("---")
        col_l, col_r = st.columns([1.6, 1])
    
        # ── Station Summary Table ──────────────────────────────────────────────
        with col_l:
            sec("📋", f"Station-wise Summary - {L}", lot_color)
            stn_data = summary[~summary.iloc[:, 0].astype(str).str.contains("Grand", na=False)].copy()
            rows_html = ""
            for _, r in stn_data.iterrows():
                stn  = r["Row Labels"]
                req  = int(r["Count of Required Qty 10veh."])
                recv = int(r["Count of Received Qty"])
                prim = int(r["Count of Primary Qty"])
                esr  = int(r["Count of ESR Qty"])
                bal  = int(r["Balance From Required"])
                pp   = int(r["Primary Pending"])
                sp   = int(r["Secondary Pending"])
                rp   = f"{recv/req*100:.0f}%" if req else "—"
                bc   = "td-bad" if bal > 10 else ("td-warn" if bal > 0 else "td-ok")
                sc   = "td-bad" if sp  > 2  else ("td-warn" if sp  > 0 else "td-ok")
                badge = f'<span class="badge badge-green">{rp}</span>'
                rows_html += f"""<tr>
                  <td class="td-station">{stn}</td>
                  <td>{req}</td><td>{recv} {badge}</td>
                  <td>{prim}</td><td>{esr}</td>
                  <td class="{bc}">{bal}</td>
                  <td>{pp}</td><td class="{sc}">{sp}</td>
                </tr>"""
            rows_html += f"""<tr class="grand-total">
              <td>Grand Total</td>
              <td>{total_required}</td><td>{total_received}</td>
              <td>{total_primary}</td><td>{total_esr}</td>
              <td>{total_balance}</td><td>{total_prim_pend}</td><td>{total_sec_pend}</td>
            </tr>"""
            st.markdown(f"""<table class="sum-table"><thead><tr>
              <th>Station</th><th>Required</th><th>Received</th>
              <th>Primary</th><th>ESR</th><th>Balance</th>
              <th>Prim.Pend.</th><th>Sec.Pend.</th>
            </tr></thead><tbody>{rows_html}</tbody></table>""", unsafe_allow_html=True)
    
            st.markdown("<div style='margin:10px 0'></div>", unsafe_allow_html=True)
    
            # ── Summary PDF Builder ───────────────────────────────────────────
            def build_summary_pdf():
                pdf = FPDF(orientation="P", unit="mm", format="A4")
                pdf.add_page()
                pdf.set_auto_page_break(auto=True, margin=15)
    
                # ── Header: full-width dark banner, taller to fit logo + text ──
                BANNER_H = 42
                pdf.set_fill_color(13, 21, 38)
                pdf.rect(0, 0, 210, BANNER_H, "F")
                # Red accent strip at bottom of banner
                pdf.set_fill_color(204, 0, 0)
                pdf.rect(0, BANNER_H - 2, 210, 2, "F")
    
                # Logo — left side, vertically centred in banner
                LOGO_W = 48
                if os.path.exists("daco.png"):
                    pdf.image("daco.png", x=6, y=6, w=LOGO_W)
    
                # Vertical divider line between logo and text
                pdf.set_draw_color(204, 0, 0)
                pdf.set_line_width(0.6)
                pdf.line(LOGO_W + 10, 7, LOGO_W + 10, BANNER_H - 5)
    
                # Title text — right of logo
                TEXT_X = LOGO_W + 15
                pdf.set_font("Helvetica", "B", 17)
                pdf.set_text_color(255, 255, 255)
                pdf.set_xy(TEXT_X, 10)
                pdf.cell(0, 9, f"{L} - STATION-WISE SUMMARY REPORT")
    
                pdf.set_font("Helvetica", "", 9)
                pdf.set_text_color(180, 195, 230)
                pdf.set_xy(TEXT_X, 21)
                pdf.cell(0, 6, "Supply Chain & Packaging Operations  |  Daco Engineering")
    
                pdf.set_font("Helvetica", "I", 8)
                pdf.set_text_color(150, 165, 200)
                pdf.set_xy(TEXT_X, 29)
                pdf.cell(0, 5, f"Generated: {datetime.datetime.now().strftime('%d-%b-%Y %H:%M')}")
    
                pdf.ln(BANNER_H - 5)
    
                # KPI summary banner
                pdf.set_fill_color(26, 60, 138)
                pdf.set_font("Helvetica", "B", 9)
                pdf.set_text_color(255, 255, 255)
                kpis = [
                    ("Required", total_required),
                    ("Received", total_received),
                    ("Primary",  total_primary),
                    ("ESR Done", total_esr),
                    ("Balance",  total_balance),
                    ("Sec.Pend", total_sec_pend),
                ]
                cell_w = 190 / len(kpis)
                for lbl, val in kpis:
                    pdf.cell(cell_w, 10, f"{lbl}: {val}", border=1, align="C", fill=True)
                pdf.ln(14)
    
                # Table header
                col_w = [28, 22, 28, 22, 22, 22, 24, 24]
                headers = ["Station", "Required", "Received", "Primary", "ESR", "Balance", "Prim.Pend.", "Sec.Pend."]
                pdf.set_fill_color(26, 60, 138)
                pdf.set_text_color(255, 255, 255)
                pdf.set_font("Helvetica", "B", 9)
                for h, w in zip(headers, col_w):
                    pdf.cell(w, 9, h, border=1, align="C", fill=True)
                pdf.ln()
    
                # Data rows
                alt = False
                for _, r in stn_data.iterrows():
                    alt = not alt
                    stn  = str(r["Row Labels"])
                    req  = int(r["Count of Required Qty 10veh."])
                    recv = int(r["Count of Received Qty"])
                    prim = int(r["Count of Primary Qty"])
                    esr  = int(r["Count of ESR Qty"])
                    bal  = int(r["Balance From Required"])
                    pp   = int(r["Primary Pending"])
                    sp   = int(r["Secondary Pending"])
                    recv_p = f"{recv/req*100:.0f}%" if req else "-"
    
                    pdf.set_fill_color(235, 240, 255) if alt else pdf.set_fill_color(255, 255, 255)
                    pdf.set_font("Helvetica", "B", 9)
                    pdf.set_text_color(26, 60, 138)
                    pdf.cell(col_w[0], 8, stn, border=1, fill=True)
    
                    pdf.set_font("Helvetica", "", 9)
                    pdf.set_text_color(30, 30, 30)
                    pdf.cell(col_w[1], 8, str(req),  border=1, align="C", fill=True)
    
                    # Received with % badge
                    pdf.set_text_color(18, 184, 134)
                    pdf.set_font("Helvetica", "B", 9)
                    pdf.cell(col_w[2], 8, f"{recv} ({recv_p})", border=1, align="C", fill=True)
    
                    pdf.set_font("Helvetica", "", 9)
                    pdf.set_text_color(30, 30, 30)
                    pdf.cell(col_w[3], 8, str(prim), border=1, align="C", fill=True)
                    pdf.cell(col_w[4], 8, str(esr),  border=1, align="C", fill=True)
    
                    # Balance — colour coded
                    if bal > 10:
                        pdf.set_text_color(230, 73, 128)
                    elif bal > 0:
                        pdf.set_text_color(245, 159, 0)
                    else:
                        pdf.set_text_color(18, 184, 134)
                    pdf.set_font("Helvetica", "B", 9)
                    pdf.cell(col_w[5], 8, str(bal), border=1, align="C", fill=True)
    
                    # Prim Pending
                    pdf.set_font("Helvetica", "", 9)
                    pdf.set_text_color(30, 30, 30)
                    pdf.cell(col_w[6], 8, str(pp), border=1, align="C", fill=True)
    
                    # Sec Pending — colour coded
                    if sp > 2:
                        pdf.set_text_color(230, 73, 128)
                        pdf.set_font("Helvetica", "B", 9)
                    elif sp > 0:
                        pdf.set_text_color(245, 159, 0)
                        pdf.set_font("Helvetica", "B", 9)
                    else:
                        pdf.set_text_color(18, 184, 134)
                        pdf.set_font("Helvetica", "", 9)
                    pdf.cell(col_w[7], 8, str(sp), border=1, align="C", fill=True)
                    pdf.ln()
    
                # Grand Total row
                pdf.set_fill_color(26, 60, 138)
                pdf.set_text_color(255, 255, 255)
                pdf.set_font("Helvetica", "B", 9)
                gt_vals = ["Grand Total", str(total_required), str(total_received),
                           str(total_primary), str(total_esr), str(total_balance),
                           str(total_prim_pend), str(total_sec_pend)]
                for val, w in zip(gt_vals, col_w):
                    pdf.cell(w, 9, val, border=1, align="C", fill=True)
                pdf.ln(14)
    
                # Colour legend
                pdf.set_font("Helvetica", "B", 8)
                pdf.set_text_color(60, 60, 60)
                pdf.cell(0, 6, "Colour Legend:", ln=True)
                pdf.set_font("Helvetica", "", 8)
                for color, label in [
                    ((18, 184, 134),  "Green  = On Track (Balance = 0 / Sec.Pend = 0)"),
                    ((245, 159, 0),   "Yellow = Moderate Pending (Balance 1-10 / Sec.Pend 1-2)"),
                    ((230, 73, 128),  "Red    = High Pending (Balance > 10 / Sec.Pend > 2)"),
                ]:
                    pdf.set_fill_color(*color)
                    pdf.rect(pdf.get_x(), pdf.get_y() + 1, 6, 4, "F")
                    pdf.set_x(pdf.get_x() + 9)
                    pdf.set_text_color(60, 60, 60)
                    pdf.cell(0, 6, label, ln=True)
    
                # Footer
                pdf.set_y(-14)
                pdf.set_font("Helvetica", "I", 8)
                pdf.set_text_color(130, 130, 130)
                pdf.cell(0, 6, f"{L}  |  Daco Engineering Operations  |  Confidential  |  {datetime.date.today().strftime('%d-%b-%Y')}", align="C")
    
                return bytes(pdf.output())
    
            if st.button("📄 Download Summary as PDF"):
                with st.spinner("Building Summary PDF..."):
                    summary_pdf = build_summary_pdf()
                st.download_button(
                    label="⬇️ Download Station-wise Summary PDF",
                    data=summary_pdf,
                    file_name=f"Lot{N}_Station_Summary_{datetime.date.today().strftime('%d%b%Y')}.pdf",
                    mime="application/pdf",
                )
    
        # ── Progress chart ─────────────────────────────────────────────────────
        with col_r:
            sec("📊", "Station Completion %", lot_color)
            cd = stn_data.copy()
            cd["Recv%"] = (cd["Count of Received Qty"] / cd["Count of Required Qty 10veh."] * 100).round(1)
            cd["ESR%"]  = (cd["Count of ESR Qty"]      / cd["Count of Required Qty 10veh."] * 100).round(1)
            cd = cd.sort_values("Recv%", ascending=True)
            fig = go.Figure()
            fig.add_bar(name="Received %", y=cd["Row Labels"], x=cd["Recv%"],
                        orientation="h", marker_color="#12b886", opacity=0.85)
            fig.add_bar(name="ESR %",      y=cd["Row Labels"], x=cd["ESR%"],
                        orientation="h", marker_color="#cc0000", opacity=0.7)
            fig.update_layout(
                barmode="overlay", height=500,
                paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                xaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440",
                           ticksuffix="%", range=[0, 115]),
                yaxis=dict(tickfont=dict(color="#c8d0f0", size=10)),
                legend=dict(orientation="h", y=1.04, font=dict(color="#c8d0f0", size=10)),
                font=dict(color="#c8d0f0"), margin=dict(l=5, r=5, t=30, b=5),
            )
            st.plotly_chart(fig, use_container_width=True)
    
        st.markdown("---")
        c1, c2, c3 = st.columns(3)
    
        with c1:
            sec("🌍", "Origin Split", lot_color)
            orig = fdf.groupby("Origin").size().reset_index(name="Parts")
            fig2 = px.pie(orig, names="Origin", values="Parts", hole=0.45,
                          color_discrete_sequence=["#3b5bdb","#cc0000","#12b886","#f59f00"])
            fig2.update_traces(textinfo="percent+label", textfont_size=11)
            fig2.update_layout(height=260, paper_bgcolor="rgba(0,0,0,0)",
                               font=dict(color="#c8d0f0"), margin=dict(l=5,r=5,t=5,b=5),
                               showlegend=False)
            st.plotly_chart(fig2, use_container_width=True)
    
        with c2:
            sec("📅", "Daily Receiving Timeline", lot_color)
            rt = fdf.dropna(subset=["Received Date"]).copy()
            rt["Date"] = rt["Received Date"].dt.date
            daily = rt.groupby("Date").size().reset_index(name="Parts")
            fig3 = px.area(daily, x="Date", y="Parts", color_discrete_sequence=["#12b886"])
            fig3.update_layout(height=260, paper_bgcolor="rgba(0,0,0,0)",
                               plot_bgcolor="rgba(0,0,0,0)",
                               xaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440"),
                               yaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440"),
                               font=dict(color="#c8d0f0"), margin=dict(l=5,r=5,t=5,b=5))
            st.plotly_chart(fig3, use_container_width=True)
    
        with c3:
            sec("⚠️", "Pending Breakdown", lot_color)
            fig4 = go.Figure(go.Bar(
                x=["Balance\n(Not Recv)", "Prim.\nPending", "Sec.\nPending"],
                y=[total_balance, total_prim_pend, total_sec_pend],
                marker_color=["#e64980","#7950f2","#fd7e14"],
                text=[total_balance, total_prim_pend, total_sec_pend],
                textposition="outside", textfont=dict(color="#e0e0e0"),
            ))
            fig4.update_layout(height=260, paper_bgcolor="rgba(0,0,0,0)",
                               plot_bgcolor="rgba(0,0,0,0)", showlegend=False,
                               xaxis=dict(tickfont=dict(color="#c8d0f0")),
                               yaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440"),
                               font=dict(color="#c8d0f0"), margin=dict(l=5,r=5,t=30,b=5))
            st.plotly_chart(fig4, use_container_width=True)
    
        sec("🔴", "Parts Not Yet Received", lot_color)
        pending_df = fdf[fdf["Received Qty"].isna() | (fdf["Received Qty"] == 0)][
            ["Sr.No","Part No.","Part description","Station","Kit",
             "Required Qty 10veh.","Buyer","Vendor Name","Origin"]
        ].dropna(subset=["Part No."]).reset_index(drop=True)
        st.dataframe(pending_df, use_container_width=True, hide_index=True, height=240)

    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE — DAILY PROGRESS DASHBOARD
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "📅 Daily Progress Dashboard":
        now_str = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        today   = datetime.date.today()

        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">{L} — Daily Progress Dashboard</div>
                <div class="th-sub">Received · Primary Done · ESR Done — Day-wise tracking · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)

        # ── Date picker for viewing a specific day ────────────────────────────
        col_d1, col_d2, col_d3 = st.columns([1, 1, 2])
        with col_d1:
            sel_date = st.date_input("📆 Select Date", value=today, key=f"dp_date_{N}")
        with col_d2:
            view_mode = st.radio("View", ["Selected Day", "All Days Trend"],
                                 horizontal=True, key=f"dp_mode_{N}")

        sel_dt = pd.Timestamp(sel_date)

        # ── Helper: parts received/primary/esr on a specific date ────────────
        def parts_on_date(df_in, date_col, qty_col, target_date):
            if date_col not in df_in.columns or qty_col not in df_in.columns:
                return pd.DataFrame()
            mask = df_in[date_col].dt.normalize() == pd.Timestamp(target_date)
            return df_in[mask & df_in[qty_col].notna() & (df_in[qty_col] > 0)].copy()

        recv_today  = parts_on_date(fdf, "Received Date", "Received Qty",  sel_date)
        prim_today  = parts_on_date(fdf, "Primary Date",  "Primary Qty",   sel_date)
        esr_today   = parts_on_date(fdf, "ESR Date",      "ESR Qty",       sel_date)

        # ── TODAY KPI cards ───────────────────────────────────────────────────
        st.markdown(f"""
        <div style="background:linear-gradient(135deg,#101525,#1a2240);
                    border:1px solid #2a3060; border-radius:12px;
                    padding:14px 20px; margin-bottom:16px;">
          <div style="color:#8b9abf;font-size:0.72rem;font-weight:700;
                      letter-spacing:1.5px;text-transform:uppercase;margin-bottom:12px;">
            📅 Progress for {sel_date.strftime('%d %B %Y')}
          </div>
          <div style="display:flex;gap:16px;flex-wrap:wrap;">
            <div style="flex:1;min-width:140px;background:#0d1a35;border-radius:10px;
                        padding:14px;text-align:center;border-top:3px solid #12b886;">
              <div style="color:#7a85aa;font-size:0.63rem;font-weight:700;
                          text-transform:uppercase;letter-spacing:1px;">Received Today</div>
              <div style="color:#12b886;font-size:2.2rem;font-weight:800;
                          line-height:1.1;">{len(recv_today)}</div>
              <div style="color:#12b886;font-size:0.7rem;">parts</div>
            </div>
            <div style="flex:1;min-width:140px;background:#0d1a35;border-radius:10px;
                        padding:14px;text-align:center;border-top:3px solid #f59f00;">
              <div style="color:#7a85aa;font-size:0.63rem;font-weight:700;
                          text-transform:uppercase;letter-spacing:1px;">Primary Done Today</div>
              <div style="color:#f59f00;font-size:2.2rem;font-weight:800;
                          line-height:1.1;">{len(prim_today)}</div>
              <div style="color:#f59f00;font-size:0.7rem;">parts</div>
            </div>
            <div style="flex:1;min-width:140px;background:#0d1a35;border-radius:10px;
                        padding:14px;text-align:center;border-top:3px solid #cc0000;">
              <div style="color:#7a85aa;font-size:0.63rem;font-weight:700;
                          text-transform:uppercase;letter-spacing:1px;">ESR Done Today</div>
              <div style="color:#cc0000;font-size:2.2rem;font-weight:800;
                          line-height:1.1;">{len(esr_today)}</div>
              <div style="color:#cc0000;font-size:0.7rem;">parts</div>
            </div>
            <div style="flex:1;min-width:140px;background:#0d1a35;border-radius:10px;
                        padding:14px;text-align:center;border-top:3px solid #5b8af5;">
              <div style="color:#7a85aa;font-size:0.63rem;font-weight:700;
                          text-transform:uppercase;letter-spacing:1px;">Total Received (All)</div>
              <div style="color:#5b8af5;font-size:2.2rem;font-weight:800;
                          line-height:1.1;">{int(fdf['Received Qty'].notna().sum() if 'Received Qty' in fdf.columns else 0)}</div>
              <div style="color:#5b8af5;font-size:0.7rem;">parts</div>
            </div>
          </div>
        </div>
        """, unsafe_allow_html=True)

        if view_mode == "Selected Day":
            # ── Three tabs: Received / Primary / ESR ─────────────────────────
            tab1, tab2, tab3 = st.tabs([
                f"📦 Received  ({len(recv_today)})",
                f"🔧 Primary Done  ({len(prim_today)})",
                f"✅ ESR Done  ({len(esr_today)})",
            ])

            disp_cols_recv = ["Sr.No","Part No.","Part description","Station","Kit",
                              "Received Qty","Received Date","Vendor Name","Origin","Box No"]
            disp_cols_prim = ["Sr.No","Part No.","Part description","Station","Kit",
                              "Received Qty","Primary Qty","Primary Date","Vendor Name"]
            disp_cols_esr  = ["Sr.No","Part No.","Part description","Station","Kit",
                              "Primary Qty","ESR Qty","ESR Date","ESR No","Vendor Name"]

            def safe_disp(df_in, cols):
                return df_in[[c for c in cols if c in df_in.columns]].reset_index(drop=True)

            with tab1:
                if len(recv_today):
                    st.markdown(f"**{len(recv_today)} parts received on {sel_date.strftime('%d %b %Y')}**")
                    st.dataframe(safe_disp(recv_today, disp_cols_recv),
                                 use_container_width=True, hide_index=True, height=400)
                    # Station-wise count
                    if "Station" in recv_today.columns:
                        stn_cnt = recv_today.groupby("Station").size().reset_index(name="Parts Received")
                        fig_r = px.bar(stn_cnt, x="Station", y="Parts Received",
                                       color_discrete_sequence=["#12b886"],
                                       title=f"Received by Station — {sel_date.strftime('%d %b %Y')}")
                        fig_r.update_layout(paper_bgcolor="rgba(0,0,0,0)",
                                            plot_bgcolor="rgba(0,0,0,0)",
                                            font=dict(color="#c8d0f0"),
                                            xaxis=dict(tickfont=dict(color="#c8d0f0")),
                                            yaxis=dict(tickfont=dict(color="#c8d0f0"),
                                                       gridcolor="#1e2440"),
                                            title_font=dict(color="#c8d0f0"),
                                            margin=dict(l=5,r=5,t=40,b=5))
                        st.plotly_chart(fig_r, use_container_width=True)
                else:
                    st.info(f"No parts received on {sel_date.strftime('%d %b %Y')}.")

            with tab2:
                if len(prim_today):
                    st.markdown(f"**{len(prim_today)} parts with Primary done on {sel_date.strftime('%d %b %Y')}**")
                    st.dataframe(safe_disp(prim_today, disp_cols_prim),
                                 use_container_width=True, hide_index=True, height=400)
                    if "Station" in prim_today.columns:
                        stn_cnt = prim_today.groupby("Station").size().reset_index(name="Primary Done")
                        fig_p = px.bar(stn_cnt, x="Station", y="Primary Done",
                                       color_discrete_sequence=["#f59f00"],
                                       title=f"Primary Done by Station — {sel_date.strftime('%d %b %Y')}")
                        fig_p.update_layout(paper_bgcolor="rgba(0,0,0,0)",
                                            plot_bgcolor="rgba(0,0,0,0)",
                                            font=dict(color="#c8d0f0"),
                                            xaxis=dict(tickfont=dict(color="#c8d0f0")),
                                            yaxis=dict(tickfont=dict(color="#c8d0f0"),
                                                       gridcolor="#1e2440"),
                                            title_font=dict(color="#c8d0f0"),
                                            margin=dict(l=5,r=5,t=40,b=5))
                        st.plotly_chart(fig_p, use_container_width=True)
                else:
                    st.info(f"No Primary done on {sel_date.strftime('%d %b %Y')}.")

            with tab3:
                if len(esr_today):
                    st.markdown(f"**{len(esr_today)} parts with ESR done on {sel_date.strftime('%d %b %Y')}**")
                    st.dataframe(safe_disp(esr_today, disp_cols_esr),
                                 use_container_width=True, hide_index=True, height=400)
                    if "Station" in esr_today.columns:
                        stn_cnt = esr_today.groupby("Station").size().reset_index(name="ESR Done")
                        fig_e = px.bar(stn_cnt, x="Station", y="ESR Done",
                                       color_discrete_sequence=["#cc0000"],
                                       title=f"ESR Done by Station — {sel_date.strftime('%d %b %Y')}")
                        fig_e.update_layout(paper_bgcolor="rgba(0,0,0,0)",
                                            plot_bgcolor="rgba(0,0,0,0)",
                                            font=dict(color="#c8d0f0"),
                                            xaxis=dict(tickfont=dict(color="#c8d0f0")),
                                            yaxis=dict(tickfont=dict(color="#c8d0f0"),
                                                       gridcolor="#1e2440"),
                                            title_font=dict(color="#c8d0f0"),
                                            margin=dict(l=5,r=5,t=40,b=5))
                        st.plotly_chart(fig_e, use_container_width=True)
                else:
                    st.info(f"No ESR done on {sel_date.strftime('%d %b %Y')}.")

        else:  # All Days Trend
            # ── Build daily trend across all dates ────────────────────────────
            def daily_counts(df_in, date_col, qty_col, label):
                if date_col not in df_in.columns or qty_col not in df_in.columns:
                    return pd.DataFrame(columns=["Date", label])
                tmp = df_in[df_in[qty_col].notna() & (df_in[qty_col] > 0)].copy()
                tmp["_date"] = tmp[date_col].dt.normalize()
                grp = tmp.groupby("_date").size().reset_index(name=label)
                grp.rename(columns={"_date": "Date"}, inplace=True)
                return grp

            recv_trend = daily_counts(fdf, "Received Date", "Received Qty",  "Received")
            prim_trend = daily_counts(fdf, "Primary Date",  "Primary Qty",   "Primary Done")
            esr_trend  = daily_counts(fdf, "ESR Date",      "ESR Qty",       "ESR Done")

            # Merge all trends
            from functools import reduce
            dfs = [d for d in [recv_trend, prim_trend, esr_trend] if len(d)]
            if dfs:
                trend = reduce(lambda a, b: pd.merge(a, b, on="Date", how="outer"), dfs)
                trend = trend.sort_values("Date").fillna(0)
                trend["Date"] = trend["Date"].dt.strftime("%d %b")

                fig_trend = go.Figure()
                if "Received" in trend.columns:
                    fig_trend.add_trace(go.Bar(name="Received", x=trend["Date"],
                        y=trend["Received"], marker_color="#12b886",
                        text=trend["Received"].astype(int), textposition="outside",
                        textfont=dict(color="#12b886", size=9)))
                if "Primary Done" in trend.columns:
                    fig_trend.add_trace(go.Bar(name="Primary Done", x=trend["Date"],
                        y=trend["Primary Done"], marker_color="#f59f00",
                        text=trend["Primary Done"].astype(int), textposition="outside",
                        textfont=dict(color="#f59f00", size=9)))
                if "ESR Done" in trend.columns:
                    fig_trend.add_trace(go.Bar(name="ESR Done", x=trend["Date"],
                        y=trend["ESR Done"], marker_color="#cc0000",
                        text=trend["ESR Done"].astype(int), textposition="outside",
                        textfont=dict(color="#cc0000", size=9)))

                fig_trend.update_layout(
                    title=f"{L} — Daily Progress Trend (All Days)",
                    barmode="group", height=420,
                    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                    font=dict(color="#c8d0f0"),
                    legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color="#c8d0f0")),
                    xaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440"),
                    yaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440"),
                    title_font=dict(color="#fff", size=14),
                    margin=dict(l=5,r=5,t=50,b=5)
                )
                st.plotly_chart(fig_trend, use_container_width=True)

                # Line chart for cumulative progress
                trend_cum = trend.copy()
                for col in ["Received","Primary Done","ESR Done"]:
                    if col in trend_cum.columns:
                        trend_cum[f"{col} (Cumulative)"] = trend_cum[col].cumsum()

                fig_cum = go.Figure()
                colors = {"Received":"#12b886","Primary Done":"#f59f00","ESR Done":"#cc0000"}
                for col, clr in colors.items():
                    cum_col = f"{col} (Cumulative)"
                    if cum_col in trend_cum.columns:
                        fig_cum.add_trace(go.Scatter(
                            name=f"{col} (Cumul.)", x=trend_cum["Date"],
                            y=trend_cum[cum_col], mode="lines+markers",
                            line=dict(color=clr, width=2),
                            marker=dict(size=6, color=clr),
                        ))
                fig_cum.update_layout(
                    title=f"{L} — Cumulative Progress Over Time",
                    height=380,
                    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                    font=dict(color="#c8d0f0"),
                    legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color="#c8d0f0")),
                    xaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440"),
                    yaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440"),
                    title_font=dict(color="#fff", size=14),
                    margin=dict(l=5,r=5,t=50,b=5)
                )
                st.plotly_chart(fig_cum, use_container_width=True)

                # Summary table
                sec("📊", f"Daily Summary Table — {L}", lot_color)
                display_cols = ["Date"] + [c for c in ["Received","Primary Done","ESR Done"] if c in trend.columns]
                trend_show = trend[display_cols].copy()
                for c in display_cols[1:]:
                    trend_show[c] = trend_show[c].astype(int)
                st.dataframe(trend_show, use_container_width=True, hide_index=True, height=300)
            else:
                st.info("No date data found in Working File. Make sure 'Received Date', 'Primary Date', and 'ESR Date' columns are filled.")

    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE — VENDOR PERFORMANCE TRACKER  (Feature 1)
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "🏭 Vendor Performance":
        now_str = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">{L} — Vendor Performance Tracker</div>
                <div class="th-sub">On-time delivery · Pending analysis · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)

        if "Vendor Name" not in fdf.columns:
            st.warning("No Vendor Name column found.")
        else:
            vdf = fdf.copy()
            vdf["is_received"]  = vdf["Received Qty"].notna() & (vdf["Received Qty"] > 0)
            vdf["is_primary"]   = vdf["Primary Qty"].notna()  & (vdf["Primary Qty"]  > 0)
            vdf["is_esr"]       = vdf["ESR Qty"].notna()      & (vdf["ESR Qty"]      > 0)
            vdf["is_pending"]   = ~vdf["is_received"]

            vg = vdf.groupby("Vendor Name").agg(
                Total_Parts   = ("Sr.No",        "count"),
                Received      = ("is_received",   "sum"),
                Primary_Done  = ("is_primary",    "sum"),
                ESR_Done      = ("is_esr",        "sum"),
                Pending       = ("is_pending",    "sum"),
            ).reset_index()
            vg["Receipt_%"]  = (vg["Received"]     / vg["Total_Parts"] * 100).round(1)
            vg["Primary_%"]  = (vg["Primary_Done"]  / vg["Received"].replace(0,1) * 100).round(1)
            vg["ESR_%"]      = (vg["ESR_Done"]      / vg["Primary_Done"].replace(0,1) * 100).round(1)
            vg = vg.sort_values("Pending", ascending=False)

            # Top KPIs
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Total Vendors",    len(vg))
            k2.metric("Perfect Vendors",  int((vg["Pending"] == 0).sum()), help="All parts received")
            k3.metric("High Risk",        int((vg["Pending"] > 5).sum()),  help="5+ parts pending")
            k4.metric("Avg Receipt %",    f"{vg['Receipt_%'].mean():.1f}%")

            sec("🏭", "Vendor-wise Performance", lot_color)

            # Color-coded table
            rows_html = ""
            for _, r in vg.iterrows():
                rp  = r["Receipt_%"]
                pp  = r["Pending"]
                rc  = "td-ok" if rp >= 90 else ("td-warn" if rp >= 60 else "td-bad")
                pc  = "td-bad" if pp > 5 else ("td-warn" if pp > 0 else "td-ok")
                rows_html += f"""<tr>
                  <td class="td-station">{str(r['Vendor Name'])[:30]}</td>
                  <td>{int(r['Total_Parts'])}</td>
                  <td class="{rc}">{int(r['Received'])} ({rp}%)</td>
                  <td>{int(r['Primary_Done'])} ({r['Primary_%']}%)</td>
                  <td>{int(r['ESR_Done'])} ({r['ESR_%']}%)</td>
                  <td class="{pc}">{int(pp)}</td>
                </tr>"""
            st.markdown(f"""<table class="sum-table"><thead><tr>
              <th>Vendor</th><th>Total</th><th>Received (%)</th>
              <th>Primary (%)</th><th>ESR (%)</th><th>Pending</th>
            </tr></thead><tbody>{rows_html}</tbody></table>""", unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)
            col_a, col_b = st.columns(2)
            with col_a:
                sec("📊", "Top 10 Vendors by Pending Parts", lot_color)
                top_pend = vg.nlargest(10, "Pending")[["Vendor Name","Pending","Total_Parts","Receipt_%"]]
                fig_vp = px.bar(top_pend, x="Pending", y="Vendor Name", orientation="h",
                                color="Receipt_%", color_continuous_scale=["#e64980","#f59f00","#12b886"],
                                text="Pending", title="Pending Parts by Vendor")
                fig_vp.update_layout(height=350, paper_bgcolor="rgba(0,0,0,0)",
                                     plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#c8d0f0"),
                                     yaxis=dict(tickfont=dict(color="#c8d0f0")),
                                     xaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440"),
                                     margin=dict(l=5,r=5,t=40,b=5))
                st.plotly_chart(fig_vp, use_container_width=True)
            with col_b:
                sec("🥧", "Receipt % Distribution", lot_color)
                bins = ["0–30%","30–60%","60–90%","90–100%"]
                cnts = [
                    int((vg["Receipt_%"] < 30).sum()),
                    int(((vg["Receipt_%"] >= 30) & (vg["Receipt_%"] < 60)).sum()),
                    int(((vg["Receipt_%"] >= 60) & (vg["Receipt_%"] < 90)).sum()),
                    int((vg["Receipt_%"] >= 90).sum()),
                ]
                fig_pie = go.Figure(go.Pie(labels=bins, values=cnts,
                                           hole=0.5,
                                           marker=dict(colors=["#e64980","#f59f00","#5b8af5","#12b886"])))
                fig_pie.update_layout(height=320, paper_bgcolor="rgba(0,0,0,0)",
                                      font=dict(color="#c8d0f0"),
                                      legend=dict(font=dict(color="#c8d0f0")),
                                      margin=dict(l=5,r=5,t=10,b=5))
                st.plotly_chart(fig_pie, use_container_width=True)

    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE — STATION PROGRESS BARS  (Feature 2)
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "📊 Station Progress Bars":
        now_str = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">{L} — Station Completion Progress</div>
                <div class="th-sub">Visual completion bars: Received → Primary → ESR · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)

        if "Station" not in fdf.columns:
            st.warning("No Station column found.")
        else:
            sdf = fdf.copy()
            sdf["is_received"] = sdf["Received Qty"].notna() & (sdf["Received Qty"] > 0)
            sdf["is_primary"]  = sdf["Primary Qty"].notna()  & (sdf["Primary Qty"]  > 0)
            sdf["is_esr"]      = sdf["ESR Qty"].notna()      & (sdf["ESR Qty"]      > 0)

            sg = sdf.groupby("Station").agg(
                Total    = ("Sr.No",        "count"),
                Received = ("is_received",   "sum"),
                Primary  = ("is_primary",    "sum"),
                ESR      = ("is_esr",        "sum"),
            ).reset_index()

            def prog_bar(val, total, color, label):
                pct = val / total * 100 if total else 0
                w   = max(pct, 2)
                return (f'<div style="margin-bottom:2px;font-size:0.65rem;color:#8b9abf">{label}</div>'
                        f'<div class="prog-wrap"><div class="prog-fill" '
                        f'style="width:{w}%;background:{color};">{pct:.0f}%</div></div>')

            sec("📊", f"Station-wise Completion — {L}", lot_color)
            for _, r in sg.iterrows():
                stn  = r["Station"]
                tot  = int(r["Total"])
                recv = int(r["Received"])
                prim = int(r["Primary"])
                esr  = int(r["ESR"])
                overall_pct = recv / tot * 100 if tot else 0
                status_color = "#12b886" if overall_pct >= 90 else ("#f59f00" if overall_pct >= 60 else "#e64980")

                st.markdown(f"""
                <div style="background:linear-gradient(135deg,#101525,#1a2240);
                            border:1px solid #2a3060;border-radius:12px;
                            padding:16px 20px;margin-bottom:12px;">
                  <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
                    <div style="color:#fff;font-size:1rem;font-weight:700;">{stn}</div>
                    <div style="display:flex;gap:12px;">
                      <span style="color:#8b9abf;font-size:0.72rem;">Total: <b style="color:#fff">{tot}</b></span>
                      <span style="color:#8b9abf;font-size:0.72rem;">Recv: <b style="color:#12b886">{recv}</b></span>
                      <span style="color:#8b9abf;font-size:0.72rem;">Prim: <b style="color:#f59f00">{prim}</b></span>
                      <span style="color:#8b9abf;font-size:0.72rem;">ESR: <b style="color:#cc0000">{esr}</b></span>
                      <span style="background:{status_color};color:#fff;border-radius:12px;
                                   padding:2px 10px;font-size:0.7rem;font-weight:700;">{overall_pct:.0f}%</span>
                    </div>
                  </div>
                  {prog_bar(recv, tot, "#12b886", "Received")}
                  {prog_bar(prim, recv if recv else 1, "#f59f00", "Primary Done (of Received)")}
                  {prog_bar(esr,  prim if prim else 1, "#cc0000", "ESR Done (of Primary)")}
                </div>
                """, unsafe_allow_html=True)

            # Radar chart
            sec("🕸️", "Station Completion Radar", lot_color)
            categories = list(sg["Station"])
            fig_radar = go.Figure()
            for metric, color, name in [
                ("Received", "#12b886", "Received %"),
                ("Primary",  "#f59f00", "Primary %"),
                ("ESR",      "#cc0000", "ESR %"),
            ]:
                vals = [r[metric]/r["Total"]*100 if r["Total"] else 0 for _, r in sg.iterrows()]
                vals += [vals[0]]  # close polygon
                fig_radar.add_trace(go.Scatterpolar(
                    r=vals, theta=categories + [categories[0]],
                    name=name, line=dict(color=color), fill="toself",
                    fillcolor=color.replace("#","rgba(").rstrip(")") + ",0.1)" if "#" in color else color,
                ))
            fig_radar.update_layout(
                polar=dict(bgcolor="rgba(0,0,0,0)",
                           radialaxis=dict(visible=True, range=[0,100],
                                           tickfont=dict(color="#8b9abf"), gridcolor="#1e2440"),
                           angularaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440")),
                paper_bgcolor="rgba(0,0,0,0)", font=dict(color="#c8d0f0"),
                legend=dict(font=dict(color="#c8d0f0"), bgcolor="rgba(0,0,0,0)"),
                height=400, margin=dict(l=30,r=30,t=30,b=30)
            )
            st.plotly_chart(fig_radar, use_container_width=True)

    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE — AGING REPORT  (Feature 5)
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "⏰ Aging Report":
        now_str = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">{L} — Aging Report</div>
                <div class="th-sub">Parts pending by age — escalation tracker · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)

        today_ts = pd.Timestamp(datetime.date.today())
        adf = fdf.copy()

        # Pending = not received
        pending_ag = adf[adf["Received Qty"].isna() | (adf["Received Qty"] == 0)].copy()

        if "Received Date" not in pending_ag.columns or len(pending_ag) == 0:
            st.info("No pending parts or no date data to show aging.")
        else:
            # Use today as reference — all pending parts have unknown age, bucket by Sr.No order
            # Since we don't have a "due date" column, we use a "days since last update" proxy
            # using the most recent date in any date column per row
            def last_known_date(row):
                for col in ["ESR Date","Primary Date","Received Date"]:
                    if col in row.index and pd.notna(row[col]):
                        return pd.Timestamp(row[col])
                return None

            pending_ag["Last Activity"] = pending_ag.apply(last_known_date, axis=1)
            pending_ag["Days Pending"]  = pending_ag["Last Activity"].apply(
                lambda d: (today_ts - d).days if pd.notna(d) else None)

            def age_label(d):
                if d is None:   return "🔵 Unknown"
                if d <= 3:      return "🟢 1–3 Days"
                if d <= 7:      return "🟡 4–7 Days"
                if d <= 14:     return "🟠 8–14 Days"
                return          "🔴 14+ Days (Critical)"

            def age_cls(d):
                if d is None:   return "age-ok"
                if d <= 3:      return "age-ok"
                if d <= 7:      return "age-warn"
                return          "age-crit"

            pending_ag["Age Bucket"] = pending_ag["Days Pending"].apply(age_label)

            # KPI cards
            buckets = pending_ag["Age Bucket"].value_counts()
            b1,b2,b3,b4 = st.columns(4)
            b1.metric("🟢 1–3 Days",       int(buckets.get("🟢 1–3 Days",   0)))
            b2.metric("🟡 4–7 Days",       int(buckets.get("🟡 4–7 Days",   0)))
            b3.metric("🟠 8–14 Days",      int(buckets.get("🟠 8–14 Days",  0)))
            b4.metric("🔴 14+ (Critical)", int(buckets.get("🔴 14+ Days (Critical)", 0)))

            col_ag1, col_ag2 = st.columns([1,1])
            with col_ag1:
                sec("📊", "Aging Distribution", lot_color)
                age_counts = pending_ag["Age Bucket"].value_counts().reset_index()
                age_counts.columns = ["Bucket","Count"]
                fig_age = px.bar(age_counts, x="Bucket", y="Count",
                                 color="Bucket",
                                 color_discrete_map={
                                     "🟢 1–3 Days":"#12b886","🟡 4–7 Days":"#f59f00",
                                     "🟠 8–14 Days":"#fd7e14","🔴 14+ Days (Critical)":"#e64980",
                                     "🔵 Unknown":"#5b8af5"},
                                 text="Count")
                fig_age.update_layout(height=320, paper_bgcolor="rgba(0,0,0,0)",
                                      plot_bgcolor="rgba(0,0,0,0)", showlegend=False,
                                      font=dict(color="#c8d0f0"),
                                      xaxis=dict(tickfont=dict(color="#c8d0f0")),
                                      yaxis=dict(tickfont=dict(color="#c8d0f0"),gridcolor="#1e2440"),
                                      margin=dict(l=5,r=5,t=10,b=5))
                st.plotly_chart(fig_age, use_container_width=True)
            with col_ag2:
                sec("🏭", "Pending by Station", lot_color)
                if "Station" in pending_ag.columns:
                    stn_age = pending_ag.groupby("Station").size().reset_index(name="Pending")
                    fig_sa = px.pie(stn_age, names="Station", values="Pending",
                                    color_discrete_sequence=px.colors.qualitative.Set2, hole=0.4)
                    fig_sa.update_layout(height=320, paper_bgcolor="rgba(0,0,0,0)",
                                         font=dict(color="#c8d0f0"),
                                         legend=dict(font=dict(color="#c8d0f0")),
                                         margin=dict(l=5,r=5,t=10,b=5))
                    st.plotly_chart(fig_sa, use_container_width=True)

            sec("📋", "Detailed Aging Table", lot_color)
            ag_disp = ["Sr.No","Part No.","Part description","Station","Vendor Name",
                       "Buyer","Required Qty 10veh.","Age Bucket","Days Pending","Last Activity"]
            ag_disp = [c for c in ag_disp if c in pending_ag.columns]
            st.dataframe(pending_ag[ag_disp].sort_values("Days Pending", ascending=False, na_position="last"),
                         use_container_width=True, hide_index=True, height=400)

    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE — WEIGHT SUMMARY  (Feature 6)
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "⚖️ Weight Summary":
        now_str = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">{L} — Weight Summary Dashboard</div>
                <div class="th-sub">Total weight received · pending · by station · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)

        wt_col = next((c for c in ["Weight for 10 Vehicle qty in kgs",
                                    "Weight/qty  in kgs"] if c in fdf.columns), None)
        recv_col = "Received Qty"

        if not wt_col:
            st.warning("No weight column found in the Excel file.")
        else:
            wdf = fdf.copy()
            wdf["Weight_Num"]     = pd.to_numeric(wdf[wt_col], errors="coerce").fillna(0)
            wdf["is_received"]    = wdf[recv_col].notna() & (wdf[recv_col] > 0) if recv_col in wdf.columns else False
            wdf["Weight_Recv"]    = wdf["Weight_Num"] * wdf["is_received"].astype(int)
            wdf["Weight_Pending"] = wdf["Weight_Num"] * (~wdf["is_received"]).astype(int)

            total_wt   = wdf["Weight_Num"].sum()
            recv_wt    = wdf["Weight_Recv"].sum()
            pend_wt    = wdf["Weight_Pending"].sum()
            recv_wt_pct = recv_wt / total_wt * 100 if total_wt else 0

            w1,w2,w3,w4 = st.columns(4)
            w1.metric("Total Weight (kg)",    f"{total_wt:,.1f}")
            w2.metric("Received Weight (kg)", f"{recv_wt:,.1f}",  f"{recv_wt_pct:.1f}%")
            w3.metric("Pending Weight (kg)",  f"{pend_wt:,.1f}")
            w4.metric("Weight Column Used",   wt_col[:20]+"…" if len(wt_col) > 20 else wt_col)

            col_w1, col_w2 = st.columns(2)
            with col_w1:
                sec("⚖️", "Weight by Station", lot_color)
                if "Station" in wdf.columns:
                    stn_wt = wdf.groupby("Station").agg(
                        Total=("Weight_Num","sum"), Received=("Weight_Recv","sum")).reset_index()
                    stn_wt["Pending"] = stn_wt["Total"] - stn_wt["Received"]
                    fig_wt = go.Figure()
                    fig_wt.add_trace(go.Bar(name="Received", x=stn_wt["Station"],
                                            y=stn_wt["Received"].round(1),
                                            marker_color="#12b886"))
                    fig_wt.add_trace(go.Bar(name="Pending", x=stn_wt["Station"],
                                            y=stn_wt["Pending"].round(1),
                                            marker_color="#e64980"))
                    fig_wt.update_layout(barmode="stack", height=350,
                                         paper_bgcolor="rgba(0,0,0,0)",
                                         plot_bgcolor="rgba(0,0,0,0)",
                                         font=dict(color="#c8d0f0"),
                                         xaxis=dict(tickfont=dict(color="#c8d0f0")),
                                         yaxis=dict(tickfont=dict(color="#c8d0f0"),gridcolor="#1e2440"),
                                         legend=dict(font=dict(color="#c8d0f0"),bgcolor="rgba(0,0,0,0)"),
                                         margin=dict(l=5,r=5,t=10,b=5))
                    st.plotly_chart(fig_wt, use_container_width=True)
            with col_w2:
                sec("⚖️", "Weight by Origin", lot_color)
                if "Origin" in wdf.columns:
                    org_wt = wdf.groupby("Origin").agg(
                        Total=("Weight_Num","sum"),Received=("Weight_Recv","sum")).reset_index()
                    fig_wt2 = px.pie(org_wt, names="Origin", values="Total",
                                     color_discrete_sequence=["#5b8af5","#12b886","#f59f00","#cc0000"],
                                     hole=0.45, title="Total Weight by Origin")
                    fig_wt2.update_layout(height=350, paper_bgcolor="rgba(0,0,0,0)",
                                          font=dict(color="#c8d0f0"),
                                          legend=dict(font=dict(color="#c8d0f0")),
                                          margin=dict(l=5,r=5,t=30,b=5))
                    st.plotly_chart(fig_wt2, use_container_width=True)

            sec("📋", "Weight Detail by Part", lot_color)
            wd_disp = ["Sr.No","Part No.","Part description","Station","Origin",
                       wt_col, "Received Qty","is_received"]
            wd_disp = [c for c in wd_disp if c in wdf.columns]
            st.dataframe(wdf[wd_disp].sort_values("Weight_Num" if "Weight_Num" in wdf.columns else wt_col,
                                                    ascending=False),
                         use_container_width=True, hide_index=True, height=350)

    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE — LOT COMPARISON  (Feature 7)
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "🆚 Lot Comparison":
        now_str = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">LOT 10 vs LOT 11 — Comparison Dashboard</div>
                <div class="th-sub">Side-by-side comparison of both lots · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)

        with st.spinner("Loading both lots for comparison…"):
            df11, sm11 = load_data("11")
            df10, sm10 = load_data("10")

        def lot_summary(df_in, sm_in, label):
            total = len(df_in)
            recv  = int((df_in["Received Qty"].notna() & (df_in["Received Qty"] > 0)).sum()) if "Received Qty" in df_in.columns else 0
            prim  = int((df_in["Primary Qty"].notna()  & (df_in["Primary Qty"]  > 0)).sum()) if "Primary Qty"  in df_in.columns else 0
            esr   = int((df_in["ESR Qty"].notna()      & (df_in["ESR Qty"]      > 0)).sum()) if "ESR Qty"      in df_in.columns else 0
            # Initialize req safely before try block
            req = total
            try:
                gt_row = sm_in[sm_in.iloc[:,0].astype(str).str.contains("Grand", na=False)].iloc[0]
                req = int(gt_row["Count of Required Qty 10veh."])
            except Exception:
                try:
                    req = int(pd.to_numeric(df_in["Required Qty 10veh."], errors="coerce").sum()) if "Required Qty 10veh." in df_in.columns else total
                except Exception:
                    req = total
            pend = max(0, req - recv)
            return {"Lot": label, "Total Parts": total, "Required": req,
                    "Received": recv, "Primary": prim, "ESR": esr, "Pending": pend,
                    "Recv %":  round(recv/req*100,  1) if req  else 0,
                    "Prim %":  round(prim/recv*100,  1) if recv else 0,
                    "ESR %":   round(esr/prim*100,   1) if prim else 0,
                    "Pend %":  round(pend/req*100,   1) if req  else 0}

        s11 = lot_summary(df11, sm11, "LOT 11")
        s10 = lot_summary(df10, sm10, "LOT 10")

        # Side-by-side KPI comparison
        sec("🆚", "Head-to-Head Comparison", lot_color)
        metrics = ["Total Parts", "Required", "Received", "Primary", "ESR", "Pending"]
        col_m1, col_mid, col_m2 = st.columns([5,1,5])

        def metric_color(m):
            return {"Required":"#5b8af5","Received":"#12b886","Primary":"#f59f00",
                    "ESR":"#cc0000","Pending":"#e64980"}.get(m, "#8b9abf")

        def metric_extra(s, m):
            mapping = {"Received":"Recv %","Primary":"Prim %","ESR":"ESR %","Pending":"Pend %"}
            k = mapping.get(m)
            suffix = " of Req" if m == "Pending" else ""
            return f" ({s[k]}%{suffix})" if k and k in s else ""

        with col_m1:
            st.markdown("<div style='text-align:center;font-size:1.2rem;font-weight:800;"
                        "color:#cc0000;padding:8px;'>🔴 LOT 11</div>", unsafe_allow_html=True)
            for m in metrics:
                v     = s11[m]
                extra = metric_extra(s11, m)
                color = metric_color(m)
                winner = "▲" if s11[m] > s10[m] else ("▼" if s11[m] < s10[m] else "═")
                win_clr = "#12b886" if winner == "▲" else ("#e64980" if winner == "▼" else "#8b9abf")
                # For Pending, lower is better
                if m == "Pending":
                    win_clr = "#12b886" if s11[m] < s10[m] else ("#e64980" if s11[m] > s10[m] else "#8b9abf")
                st.markdown(f"""<div style="background:#101525;border-radius:8px;padding:10px 14px;
                                margin-bottom:6px;border-left:3px solid {color};">
                  <div style="display:flex;justify-content:space-between;align-items:center;">
                    <div style="color:#8b9abf;font-size:0.65rem;font-weight:700;
                                text-transform:uppercase;">{m}</div>
                    <div style="color:{win_clr};font-size:0.75rem;font-weight:800;">{winner}</div>
                  </div>
                  <div style="color:{color};font-size:1.5rem;font-weight:800;">{v:,}{extra}</div>
                </div>""", unsafe_allow_html=True)

        with col_mid:
            st.markdown("<br>"*10, unsafe_allow_html=True)
            st.markdown("<div style='text-align:center;font-size:1.5rem;'>⚡</div>",
                        unsafe_allow_html=True)

        with col_m2:
            st.markdown("<div style='text-align:center;font-size:1.2rem;font-weight:800;"
                        "color:#3b5bdb;padding:8px;'>🔵 LOT 10</div>", unsafe_allow_html=True)
            for m in metrics:
                v     = s10[m]
                extra = metric_extra(s10, m)
                color = metric_color(m)
                winner = "▲" if s10[m] > s11[m] else ("▼" if s10[m] < s11[m] else "═")
                win_clr = "#12b886" if winner == "▲" else ("#e64980" if winner == "▼" else "#8b9abf")
                if m == "Pending":
                    win_clr = "#12b886" if s10[m] < s11[m] else ("#e64980" if s10[m] > s11[m] else "#8b9abf")
                st.markdown(f"""<div style="background:#101525;border-radius:8px;padding:10px 14px;
                                margin-bottom:6px;border-left:3px solid {color};">
                  <div style="display:flex;justify-content:space-between;align-items:center;">
                    <div style="color:#8b9abf;font-size:0.65rem;font-weight:700;
                                text-transform:uppercase;">{m}</div>
                    <div style="color:{win_clr};font-size:0.75rem;font-weight:800;">{winner}</div>
                  </div>
                  <div style="color:{color};font-size:1.5rem;font-weight:800;">{v:,}{extra}</div>
                </div>""", unsafe_allow_html=True)

        # Comparison bar chart — Required, Received, Primary, ESR, Pending(=Req-Recv)
        sec("📊", "Side-by-Side Chart  (Pending = Required − Received)", lot_color)
        comp_df = pd.DataFrame([s11, s10])
        metrics_chart  = ["Required", "Received", "Primary", "ESR", "Pending"]
        colors_comp    = ["#5b8af5",  "#12b886",  "#f59f00", "#cc0000", "#e64980"]
        fig_comp = go.Figure()
        for metric, color in zip(metrics_chart, colors_comp):
            fig_comp.add_trace(go.Bar(
                name=metric, x=comp_df["Lot"], y=comp_df[metric],
                marker_color=color,
                text=comp_df[metric], textposition="outside",
                textfont=dict(color=color, size=11)
            ))
        fig_comp.update_layout(
            barmode="group", height=430,
            paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
            font=dict(color="#c8d0f0"),
            legend=dict(font=dict(color="#c8d0f0"), bgcolor="rgba(0,0,0,0)",
                        orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            xaxis=dict(tickfont=dict(color="#fff", size=14)),
            yaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440"),
            margin=dict(l=5, r=5, t=40, b=5)
        )
        st.plotly_chart(fig_comp, use_container_width=True)

        # % completion radar — now includes Recv %, Prim %, ESR %
        sec("🕸️", "Completion % Radar", lot_color)
        cats = ["Recv %", "Prim %", "ESR %"]
        fig_rad = go.Figure()
        for s, color, name in [(s11,"#cc0000","LOT 11"),(s10,"#3b5bdb","LOT 10")]:
            vals = [s[c] for c in cats] + [s[cats[0]]]
            fig_rad.add_trace(go.Scatterpolar(
                r=vals, theta=cats + [cats[0]], name=name,
                line=dict(color=color, width=2), fill="toself",
                fillcolor=f"rgba({int(color[1:3],16)},{int(color[3:5],16)},{int(color[5:7],16)},0.12)"
            ))
        fig_rad.update_layout(
            polar=dict(
                bgcolor="rgba(0,0,0,0)",
                radialaxis=dict(range=[0,110], tickfont=dict(color="#8b9abf"),
                                gridcolor="#1e2440", ticksuffix="%"),
                angularaxis=dict(tickfont=dict(color="#c8d0f0"), gridcolor="#1e2440")
            ),
            paper_bgcolor="rgba(0,0,0,0)", font=dict(color="#c8d0f0"),
            legend=dict(font=dict(color="#c8d0f0"), bgcolor="rgba(0,0,0,0)"),
            height=400, margin=dict(l=40,r=40,t=30,b=30)
        )
        st.plotly_chart(fig_rad, use_container_width=True)

    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE — WATCH LIST  (Feature 12)
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "⭐ Watch List":
        now_str = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">{L} — Critical Parts Watch List</div>
                <div class="th-sub">Bookmark and monitor important parts · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)

        wl_key = f"watchlist_{N}"
        if wl_key not in st.session_state:
            st.session_state[wl_key] = []

        col_wl1, col_wl2 = st.columns([2, 1])
        with col_wl1:
            all_parts = sorted(fdf["Part No."].dropna().astype(str).unique()) if "Part No." in fdf.columns else []
            sel_watch = st.multiselect("➕ Add Parts to Watch List", all_parts,
                                       key=f"wl_add_{N}")
        with col_wl2:
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("⭐ Add Selected", use_container_width=True, key=f"wl_btn_{N}"):
                for p in sel_watch:
                    if p not in st.session_state[wl_key]:
                        st.session_state[wl_key].append(p)
                st.rerun()
            if st.button("🗑️ Clear All", use_container_width=True, key=f"wl_clear_{N}"):
                st.session_state[wl_key] = []
                st.rerun()

        watched = st.session_state[wl_key]
        if not watched:
            st.info("⭐ No parts in watch list yet. Add critical parts above to monitor them here.")
        else:
            st.markdown(f"**{len(watched)} parts being watched**")
            wl_df = fdf[fdf["Part No."].astype(str).isin(watched)].copy() if "Part No." in fdf.columns else pd.DataFrame()

            # Status summary
            if len(wl_df):
                for _, r in wl_df.iterrows():
                    recv_ok = pd.notna(r.get("Received Qty")) and r.get("Received Qty",0) > 0
                    prim_ok = pd.notna(r.get("Primary Qty"))  and r.get("Primary Qty",0)  > 0
                    esr_ok  = pd.notna(r.get("ESR Qty"))      and r.get("ESR Qty",0)      > 0
                    if esr_ok:     status_icon, status_txt, status_clr = "✅","ESR Done","#12b886"
                    elif prim_ok:  status_icon, status_txt, status_clr = "🔧","Primary Done","#f59f00"
                    elif recv_ok:  status_icon, status_txt, status_clr = "📦","Received","#5b8af5"
                    else:          status_icon, status_txt, status_clr = "❌","Not Received","#e64980"

                    remove_key = f"rm_{N}_{r.get('Part No.','')}"
                    col_s1, col_s2, col_s3 = st.columns([4, 2, 1])
                    with col_s1:
                        st.markdown(f"""<div style="background:#101525;border-radius:8px;
                                        padding:10px 14px;border-left:3px solid {status_clr};">
                          <div style="color:#fff;font-weight:700;">{r.get('Part No.','N/A')} &nbsp;
                            <span style="color:#8b9abf;font-size:0.75rem;font-weight:400;">
                              {str(r.get('Part description',''))[:50]}</span></div>
                          <div style="color:#8b9abf;font-size:0.7rem;margin-top:3px;">
                            Station: <b style="color:#5b8af5">{r.get('Station','')}</b> &nbsp;|&nbsp;
                            Vendor: {str(r.get('Vendor Name',''))[:25]} &nbsp;|&nbsp;
                            Req: {r.get('Required Qty 10veh.','')}</div>
                        </div>""", unsafe_allow_html=True)
                    with col_s2:
                        st.markdown(f"<div style='padding:12px 0;text-align:center;"
                                    f"color:{status_clr};font-weight:700;font-size:1rem;'>"
                                    f"{status_icon} {status_txt}</div>",
                                    unsafe_allow_html=True)
                    with col_s3:
                        if st.button("❌", key=remove_key, help="Remove from watch list"):
                            st.session_state[wl_key].remove(str(r.get("Part No.","")))
                            st.rerun()
            else:
                st.warning("Watched parts not found in current filtered data.")

    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE 2 — INTERACTIVE DATA EXPLORER
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "📊 Interactive Data Explorer":
        now_str  = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">Interactive Data Explorer — {L}</div>
                <div class="th-sub">Search, filter and analyse all parts · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)
    
        c1, c2, c3, c4 = st.columns(4)
        with c1: sel_kit   = st.multiselect("Kit",      sorted(fdf["Kit"].dropna().unique()))
        with c2: sel_cat   = st.multiselect("Category", sorted(fdf["Category"].dropna().unique()))
        with c3: sel_buyer = st.multiselect("Buyer",    sorted(fdf["Buyer"].dropna().unique()))
        with c4:
            status_f = st.selectbox("Status Filter", [
                "All","✅ Received","✅ Primary Done","✅ ESR Done",
                "❌ Not Received","⏳ Primary Pending","⏳ ESR Pending",
            ])
    
        xdf = fdf.copy()
        if sel_kit:   xdf = xdf[xdf["Kit"].isin(sel_kit)]
        if sel_cat:   xdf = xdf[xdf["Category"].isin(sel_cat)]
        if sel_buyer: xdf = xdf[xdf["Buyer"].isin(sel_buyer)]
        if status_f == "✅ Received":       xdf = xdf[xdf["Received Qty"].notna() & (xdf["Received Qty"] > 0)]
        elif status_f == "✅ Primary Done": xdf = xdf[xdf["Primary Qty"].notna()  & (xdf["Primary Qty"]  > 0)]
        elif status_f == "✅ ESR Done":     xdf = xdf[xdf["ESR Qty"].notna()      & (xdf["ESR Qty"]      > 0)]
        elif status_f == "❌ Not Received": xdf = xdf[xdf["Received Qty"].isna()  | (xdf["Received Qty"] == 0)]
        elif status_f == "⏳ Primary Pending":
            xdf = xdf[(xdf["Received Qty"] > 0) & (xdf["Primary Qty"].isna() | (xdf["Primary Qty"] == 0))]
        elif status_f == "⏳ ESR Pending":
            xdf = xdf[(xdf["Primary Qty"] > 0) & (xdf["ESR Qty"].isna() | (xdf["ESR Qty"] == 0))]
    
        search = st.text_input("🔍 Search Part No / Description / Vendor", "")
        if search:
            m = (xdf["Part No."].astype(str).str.contains(search, case=False, na=False) |
                 xdf["Part description"].astype(str).str.contains(search, case=False, na=False) |
                 xdf["Vendor Name"].astype(str).str.contains(search, case=False, na=False))
            xdf = xdf[m]
    
        st.markdown(f"**{len(xdf):,} records** found")
        disp = ["Sr.No","Part No.","Part description","Station","Kit","Kit name ",
                "Buyer","Vendor Name","Origin","Category",
                "Required Qty 10veh.","Received Qty","Received Date",
                "Primary Qty","Primary Date","ESR Qty","ESR Date",
                "Box No","ESR No","Container No","Remarks"]
        disp = [c for c in disp if c in xdf.columns]
        st.dataframe(xdf[disp], use_container_width=True, height=500, hide_index=True)
    
    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE 3 — DOWNLOAD PACKAGING LIST
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "📥 Download Packaging List":
        now_str  = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">Download Packaging List — {L}</div>
                <div class="th-sub">Export formatted Excel by Container No or ESR No</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)
    
        mode    = st.radio("Filter by", ["Container No", "ESR No"], horizontal=True)
        options = sorted(fdf[mode].dropna().unique())
        options = [o for o in options if str(o) not in ["nan","NaN",""]]
        sel_val = st.selectbox(f"Select {mode}", options)
        filtered = fdf[fdf[mode].astype(str) == str(sel_val)]
        st.markdown(f"**{len(filtered):,} parts** in selection")
        preview = ["Sr.No","Part No.","Part description","Station","Kit","Kit name ",
                   "Required Qty 10veh.","Received Qty","Primary Qty","ESR Qty",
                   "Box No","ESR No","Container No","Received Date","ESR Date"]
        preview = [c for c in preview if c in filtered.columns]
        st.dataframe(filtered[preview], use_container_width=True, hide_index=True, height=300)
    
        def build_excel(df_in, label):
            wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Packaging List"
            hf   = Font(bold=True, color="FFFFFF", size=10)
            hfill= PatternFill("solid", fgColor="1A3C8A")
            thin = Side(style="thin", color="AAAAAA")
            bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
            ctr  = Alignment(horizontal="center", vertical="center")
            wrap = Alignment(wrap_text=True, vertical="center")
            alt  = PatternFill("solid", fgColor="EEF2FF")
    
            ws.merge_cells("A1:P1")
            ws["A1"] = f"{L} — PACKAGING LIST  |  {mode}: {label}"
            ws["A1"].font = Font(bold=True, size=13, color="1A3C8A")
            ws["A1"].alignment = ctr; ws.row_dimensions[1].height = 28
    
            ws.merge_cells("A2:P2")
            ws["A2"] = f"Generated: {datetime.datetime.now().strftime('%d-%b-%Y %H:%M')}   |   Total Parts: {len(df_in)}"
            ws["A2"].font = Font(italic=True, size=9, color="555555")
            ws["A2"].alignment = ctr; ws.row_dimensions[2].height = 15
    
            cols_lbl = ["Sr.No","Part No.","Description","Station","Kit","Kit Name",
                        "Req. Qty","Recv. Qty","Recv. Date","Prim. Qty","Prim. Date",
                        "ESR Qty","ESR Date","Box No","ESR No","Container"]
            cols_src = ["Sr.No","Part No.","Part description","Station","Kit","Kit name ",
                        "Required Qty 10veh.","Received Qty","Received Date",
                        "Primary Qty","Primary Date","ESR Qty","ESR Date",
                        "Box No","ESR No","Container No"]
            cols_src = [c for c in cols_src if c in df_in.columns]
            cols_lbl = cols_lbl[:len(cols_src)]
    
            for ci, lbl in enumerate(cols_lbl, 1):
                cell = ws.cell(row=3, column=ci, value=lbl)
                cell.font = hf; cell.fill = hfill
                cell.alignment = ctr; cell.border = bdr
            ws.row_dimensions[3].height = 20
    
            for ri, (_, row) in enumerate(df_in[cols_src].iterrows(), 4):
                fill = alt if ri % 2 == 0 else None
                for ci, val in enumerate(row.values, 1):
                    if pd.isnull(val): val = ""
                    if isinstance(val, datetime.datetime): val = val.strftime("%d-%b-%Y")
                    cell = ws.cell(row=ri, column=ci, value=val)
                    cell.alignment = wrap; cell.border = bdr
                    if fill: cell.fill = fill
                ws.row_dimensions[ri].height = 15
    
            widths = [6,16,36,8,10,18,12,12,14,12,14,10,14,12,10,14]
            for ci, w in enumerate(widths[:len(cols_lbl)], 1):
                ws.column_dimensions[get_column_letter(ci)].width = w
            ws.freeze_panes = "A4"
            buf = io.BytesIO(); wb.save(buf); buf.seek(0)
            return buf
    
        if st.button("⚙️ Generate Excel"):
            buf = build_excel(filtered, str(sel_val))
            st.download_button("📥 Download Excel Packaging List", data=buf,
                file_name=f"Lot{N}_{mode.replace(' ','_')}_{sel_val}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    
    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE 4 — PDF PART WISE
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "📄 PDF Report — Part Wise":
        now_str  = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">Part Traceability Report — {L}</div>
                <div class="th-sub">Full details: Primary → Receipt → ESR · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)
    
        sel_part = st.selectbox("Select Part No.", sorted(fdf["Part No."].dropna().astype(str).unique()))
        part_row = fdf[fdf["Part No."].astype(str) == sel_part]
    
        if len(part_row):
            r = part_row.iloc[0]
            c1, c2 = st.columns(2)
            with c1:
                st.markdown("**Part Identity**")
                for k, v in [("Part No.", r.get("Part No.","")),("Description", r.get("Part description","")),
                             ("Station", r.get("Station","")),("Kit", r.get("Kit","")),
                             ("Kit Name", r.get("Kit name ","")),("Buyer", r.get("Buyer","")),
                             ("Vendor", r.get("Vendor Name","")),("Origin", r.get("Origin","")),
                             ("Category", r.get("Category",""))]:
                    st.markdown(f"**{k}:** {v}")
            with c2:
                st.markdown("**Quantity Tracking**")
                for k, v in [("Required Qty (10 veh)", r.get("Required Qty 10veh.","")),
                             ("Received Qty", r.get("Received Qty","")),
                             ("Received Date", str(r.get("Received Date",""))[:10]),
                             ("Primary Qty", r.get("Primary Qty","")),
                             ("Primary Date", str(r.get("Primary Date",""))[:10]),
                             ("ESR Qty", r.get("ESR Qty","")),
                             ("ESR Date", str(r.get("ESR Date",""))[:10]),
                             ("Box No", r.get("Box No","")),("ESR No", r.get("ESR No","")),
                             ("Container No", r.get("Container No",""))]:
                    st.markdown(f"**{k}:** {v}")
    
        def build_part_pdf(part_no):
            rows = fdf[fdf["Part No."].astype(str) == part_no]
            if not len(rows): return None
            r = rows.iloc[0]
            pdf = FPDF(); pdf.add_page()
            pdf.set_auto_page_break(auto=True, margin=15)
            # Header banner
            BH = 40
            pdf.set_fill_color(13,21,38); pdf.rect(0,0,210,BH,"F")
            pdf.set_fill_color(204,0,0);  pdf.rect(0,BH-2,210,2,"F")
            # Logo left
            LOGO_W = 44
            if os.path.exists("daco.png"): pdf.image("daco.png", x=6, y=5, w=LOGO_W)
            # Red divider
            pdf.set_draw_color(204,0,0); pdf.set_line_width(0.5)
            pdf.line(LOGO_W+12, 7, LOGO_W+12, BH-5)
            # Title right of logo
            TX = LOGO_W+17
            pdf.set_font("Helvetica","B",15); pdf.set_text_color(255,255,255)
            pdf.set_xy(TX, 10); pdf.cell(0,8,f"{L} - PART TRACEABILITY REPORT")
            pdf.set_font("Helvetica","",8); pdf.set_text_color(180,195,230)
            pdf.set_xy(TX, 20); pdf.cell(0,5,"Supply Chain & Packaging Operations  |  Daco Engineering")
            pdf.set_font("Helvetica","I",8); pdf.set_text_color(150,165,200)
            pdf.set_xy(TX, 28); pdf.cell(0,5,f"Generated: {datetime.datetime.now().strftime('%d-%b-%Y %H:%M')}")
            pdf.ln(BH)
    
            def stitle(t):
                pdf.set_fill_color(235,240,255); pdf.set_font("Helvetica","B",10)
                pdf.set_text_color(26,60,138)
                pdf.cell(0,8,f"  {t}",ln=True,fill=True)
                pdf.set_text_color(40,40,40); pdf.ln(1)
    
            def frow(lbl, val, fill=False):
                pdf.set_font("Helvetica","B",9)
                pdf.set_fill_color(245,247,255) if fill else pdf.set_fill_color(255,255,255)
                pdf.cell(65,7,lbl,border=1,fill=fill)
                pdf.set_font("Helvetica","",9)
                raw = str(val) if not pd.isnull(val) else "-"
                v = "".join(c if ord(c) < 128 else "?" for c in raw)[:80]
                pdf.cell(0,7,v,border=1,ln=True,fill=fill)
    
            def fdt(d):
                try: return pd.to_datetime(d).strftime("%d-%b-%Y")
                except: return "-"
    
            def sv(v):
                if pd.isnull(v) or str(v) in ["nan","NaT","None",""]: return "-"
                return str(v)
    
            stitle("PART IDENTITY")
            frow("Part No.",      sv(r.get("Part No.")),        True)
            frow("Description",   sv(r.get("Part description")))
            frow("Station",       sv(r.get("Station")),          True)
            frow("Kit No.",       sv(r.get("Kit")))
            frow("Kit Name",      sv(r.get("Kit name ")),        True)
            frow("Origin",        sv(r.get("Origin")))
            frow("Category",      sv(r.get("Category")),         True); pdf.ln(3)
    
            stitle("VENDOR & BUYER")
            frow("Buyer",         sv(r.get("Buyer")))
            frow("Vendor Name",   sv(r.get("Vendor Name")),      True)
            frow("Qty / Vehicle", sv(r.get("Qty/veh")))
            frow("Required Qty (10 veh)", sv(r.get("Required Qty 10veh.")), True)
            frow("Weight/qty (kg)", sv(r.get("Weight/qty  in kgs"))); pdf.ln(3)
    
            stitle("PRIMARY RECEIPT")
            frow("Received Date", fdt(r.get("Received Date")))
            frow("Received Qty",  sv(r.get("Received Qty")),     True)
            frow("Primary Qty",   sv(r.get("Primary Qty")))
            frow("Primary Date",  fdt(r.get("Primary Date")),    True); pdf.ln(3)
    
            stitle("ESR DETAILS")
            frow("ESR Date",      fdt(r.get("ESR Date")))
            frow("ESR Qty",       sv(r.get("ESR Qty")),           True)
            frow("ESR No",        sv(r.get("ESR No")))
            frow("Box No",        sv(r.get("Box No")),            True)
            frow("Container No",  sv(r.get("Container No"))); pdf.ln(3)
    
            stitle("STATUS FLAGS")
            frow("R to P",  sv(r.get("R to P")))
            frow("Re To P", sv(r.get("Re To P")), True)
            frow("R To ESR",sv(r.get("R To ESR")))
            frow("Remarks", sv(r.get("Remarks")), True)
    
            pdf.set_y(-15); pdf.set_font("Helvetica","I",8); pdf.set_text_color(130,130,130)
            pdf.cell(0,6,f"{L}  |  Daco Engineering  |  Part: {part_no}",align="C")
            return bytes(pdf.output())
    
        if st.button("⚙️ Generate Part PDF"):
            pdf_b = build_part_pdf(sel_part)
            if pdf_b:
                st.download_button("📄 Download Part PDF", data=pdf_b,
                    file_name=f"Lot{N}_Part_{sel_part}.pdf", mime="application/pdf")
    
    # ═══════════════════════════════════════════════════════════════════════════
    # PAGE 5 — PDF LOT WISE
    # ═══════════════════════════════════════════════════════════════════════════
    elif page == "📋 PDF Report — Lot Wise":
        now_str  = datetime.datetime.now().strftime('%d %B %Y, %I:%M %p')
        st.markdown(f"""<div class="top-header">
            {logo_tag}
            <div class="th-text">
                <div class="th-title">Lot Wise PDF Report — {L}</div>
                <div class="th-sub">Station-wise or full lot part listing · Daco Engineering</div>
            </div>
            <div class="th-date">📅 {now_str}</div>
        </div>""", unsafe_allow_html=True)
    
        scope = st.radio("Report Scope", ["Single Station","Full Lot 11"], horizontal=True)
        if scope == "Single Station":
            sel_stn   = st.selectbox("Select Station", sorted(fdf["Station"].dropna().unique()))
            report_df = fdf[fdf["Station"] == sel_stn].copy(); rtitle = f"Station: {sel_stn}"
        else:
            report_df = fdf.copy(); rtitle = "Full Lot 11 - All Stations"
    
        st.markdown(f"**{len(report_df):,} parts** will be included")
    
        # Count of parts (not qty sums) — matches Summary sheet logic
        stn_sum = report_df.groupby("Station").agg(
            Required  = ("Part No.",    "count"),
            Received  = ("Received Qty", lambda x: x.notna().sum()),
            Primary   = ("Primary Qty",  lambda x: x.notna().sum()),
            ESR       = ("ESR Qty",      lambda x: x.notna().sum()),
        ).reset_index()
        stn_sum["Balance"]          = stn_sum["Required"] - stn_sum["Received"]
        stn_sum["Primary Pending"]  = stn_sum["Received"] - stn_sum["Primary"]
        stn_sum["Sec. Pending"]     = stn_sum["Primary"]  - stn_sum["ESR"]
        stn_sum.insert(1, "Parts", stn_sum["Required"])   # alias for clarity
    
        # Grand total row
        totals = stn_sum[["Required","Received","Primary","ESR","Balance","Primary Pending","Sec. Pending"]].sum()
        total_row = pd.DataFrame([["Grand Total", int(totals["Required"])] +
                                   [int(totals[c]) for c in ["Required","Received","Primary","ESR","Balance","Primary Pending","Sec. Pending"]]],
                                  columns=["Station","Parts","Required","Received","Primary","ESR","Balance","Primary Pending","Sec. Pending"])
        display_sum = pd.concat([stn_sum[["Station","Parts","Required","Received","Primary","ESR","Balance","Primary Pending","Sec. Pending"]], total_row], ignore_index=True)
        st.dataframe(display_sum, use_container_width=True, hide_index=True, height=300)
    
        def build_lot_pdf(df_in, title):
            pdf = FPDF(orientation="L", unit="mm", format="A4")
            pdf.set_auto_page_break(auto=True, margin=12); pdf.add_page()
            # Header banner (landscape = 297mm wide)
            BH = 36
            pdf.set_fill_color(13,21,38); pdf.rect(0,0,297,BH,"F")
            pdf.set_fill_color(204,0,0);  pdf.rect(0,BH-2,297,2,"F")
            # Logo left
            LOGO_W = 42
            if os.path.exists("daco.png"): pdf.image("daco.png", x=5, y=5, w=LOGO_W)
            # Red divider
            pdf.set_draw_color(204,0,0); pdf.set_line_width(0.5)
            pdf.line(LOGO_W+10, 6, LOGO_W+10, BH-4)
            # Title right of logo
            TX = LOGO_W+15
            pdf.set_font("Helvetica","B",14); pdf.set_text_color(255,255,255)
            pdf.set_xy(TX, 8); pdf.cell(0,7,f"{L} - PACKAGING REPORT  |  {title}")
            pdf.set_font("Helvetica","",8); pdf.set_text_color(180,195,230)
            pdf.set_xy(TX, 17); pdf.cell(0,5,"Supply Chain & Packaging Operations  |  Daco Engineering")
            pdf.set_font("Helvetica","I",8); pdf.set_text_color(150,165,200)
            pdf.set_xy(TX, 24); pdf.cell(0,5,f"Generated: {datetime.datetime.now().strftime('%d-%b-%Y %H:%M')}   |   Parts: {len(df_in)}")
            pdf.ln(BH)
    
            # Part counts (not qty sums)
            req  = len(df_in)
            recv = int(df_in["Received Qty"].notna().sum())
            prim = int(df_in["Primary Qty"].notna().sum())
            esr  = int(df_in["ESR Qty"].notna().sum())
            pdf.set_fill_color(26,60,138); pdf.set_font("Helvetica","B",9); pdf.set_text_color(255,255,255)
            for lbl, val in [("Required",req),("Received",recv),("Primary",prim),("ESR",esr),("Balance",req-recv)]:
                pdf.cell(40,8,f"{lbl}: {val:,}",border=1,align="C",fill=True)
            pdf.ln(10)
    
            hdrs = ["Sr.No","Part No.","Description","Station","Kit","Req.Qty","Recv.Qty","Recv Date","Prim.Qty","Prim Date","ESR Qty","ESR Date","Box No","ESR No","Cont.No","Vendor"]
            wdts = [9,22,50,10,12,16,16,18,16,18,12,18,16,12,14,32]
            srcs = ["Sr.No","Part No.","Part description","Station","Kit",
                    "Required Qty 10veh.","Received Qty","Received Date",
                    "Primary Qty","Primary Date","ESR Qty","ESR Date",
                    "Box No","ESR No","Container No","Vendor Name"]
    
            pdf.set_fill_color(26,60,138); pdf.set_text_color(255,255,255); pdf.set_font("Helvetica","B",7)
            for h, w in zip(hdrs, wdts): pdf.cell(w,7,h,border=1,align="C",fill=True)
            pdf.ln()
    
            def fmt(v):
                if pd.isnull(v) or str(v) in ["nan","NaT","None",""]: return ""
                if isinstance(v, datetime.datetime): return v.strftime("%d-%b-%y")
                # Strip non-latin characters to avoid FPDFUnicodeEncodingException
                cleaned = "".join(c if ord(c) < 128 else "?" for c in str(v))
                return cleaned[:28]
    
            alt = False
            for _, row in df_in.iterrows():
                alt = not alt
                pdf.set_fill_color(238,243,255) if alt else pdf.set_fill_color(255,255,255)
                pdf.set_text_color(30,30,30); pdf.set_font("Helvetica","",6.5)
                for k, w in zip(srcs, wdts): pdf.cell(w,6,fmt(row.get(k,"")),border=1,fill=True)
                pdf.ln()
    
            pdf.set_y(-12); pdf.set_font("Helvetica","I",7); pdf.set_text_color(130,130,130)
            pdf.cell(0,6,f"{L}  |  Daco Engineering  |  {title}  |  Confidential",align="C")
            return bytes(pdf.output())
    
        if st.button("⚙️ Generate Lot PDF"):
            with st.spinner("Building PDF…"):
                pdf_b = build_lot_pdf(report_df, rtitle)
            st.download_button("📋 Download Lot PDF", data=pdf_b,
                file_name=f"Lot{N}_{rtitle.replace(' ','_').replace(':','')}.pdf",
                mime="application/pdf")
    
    
    # ═══════════════════════════════════════════════════════════════════════════
    # EMAIL AUTOMATION — Daily Report at 6:50 PM
    # ═══════════════════════════════════════════════════════════════════════════
    
    EMAIL_CONFIG_KEY = "email_config"
    

# ─── Sidebar ─────────────────────────────────────────────────────────────────
with st.sidebar:
    # Logo
    _sb_logo = get_logo_b64()
    if _sb_logo:
        st.markdown(f"""<div class="sidebar-logo">
            <img src="data:image/png;base64,{_sb_logo}">
            <div class="sidebar-company">Operations MIS</div>
        </div>""", unsafe_allow_html=True)
    else:
        st.markdown("### DACO ENGINEERING")

    st.markdown("---")

    # ── Lot Selector ──────────────────────────────────────────────────────────
    st.markdown("### Select Lot")
    if "active_lot" not in st.session_state:
        st.session_state["active_lot"] = "11"

    col_l11, col_l10 = st.columns(2)
    with col_l11:
        if st.button("📦 LOT 11",
                     use_container_width=True,
                     type="primary" if st.session_state["active_lot"] == "11" else "secondary",
                     key="btn_lot11"):
            st.session_state["active_lot"] = "11"
            st.rerun()
    with col_l10:
        if st.button("📦 LOT 10",
                     use_container_width=True,
                     type="primary" if st.session_state["active_lot"] == "10" else "secondary",
                     key="btn_lot10"):
            st.session_state["active_lot"] = "10"
            st.rerun()

    active_lot = st.session_state["active_lot"]
    lot_info   = LOT_CONFIG[active_lot]
    lot_label  = lot_info["label"]
    lot_color  = lot_info["color"]

    # Lot indicator
    badge_style = (
        "background:#cc0000;" if active_lot == "11"
        else "background:#3b5bdb;"
    )
    st.markdown(
        f'<div style="text-align:center;padding:4px 0;margin:4px 0;">' +
        f'<span style="{badge_style}color:white;padding:4px 16px;border-radius:20px;' +
        f'font-size:0.75rem;font-weight:800;letter-spacing:1px;">' +
        f'{lot_label} ACTIVE</span></div>',
        unsafe_allow_html=True
    )

    st.markdown("---")

    # ── Page Navigation ───────────────────────────────────────────────────────
    page = st.radio("Navigate", [
        "🏠 Dashboard Overview",
        "📅 Daily Progress Dashboard",
        "📊 Station Progress Bars",
        "🆚 Lot Comparison",
        "📊 Interactive Data Explorer",
        "📥 Download Packaging List",
        "📄 PDF Report — Part Wise",
        "📋 PDF Report — Lot Wise",
    ], key=f"nav_{active_lot}")

    st.markdown("---")
    st.markdown("### 🔍 Global Filters")

    # Load data for active lot
    df, summary = load_data(active_lot)

    all_stations = sorted(df["Station"].dropna().unique())
    sel_stations = st.multiselect("Station", all_stations,
                                  default=all_stations, key=f"stn_{active_lot}")
    all_origins  = sorted(df["Origin"].dropna().unique())
    sel_origins  = st.multiselect("Origin", all_origins,
                                  default=all_origins, key=f"orig_{active_lot}")

    # ── Feature 11: Global Vendor/Buyer Search ────────────────────────────────
    st.markdown("---")
    st.markdown("### 🔎 Quick Search")
    global_search = st.text_input("Search Vendor / Part / Buyer",
                                  placeholder="type to filter all pages...",
                                  key=f"gsearch_{active_lot}")

    # ── Feature 8: Dark / Light Mode ─────────────────────────────────────────
    st.markdown("---")
    theme_mode = st.toggle("☀️ Light Mode", value=False, key="theme_toggle")
    if theme_mode:
        st.markdown('<script>document.body.classList.add("light-mode")</script>',
                    unsafe_allow_html=True)
        st.markdown("""<style>
          .stApp { background-color:#f0f4fb !important; }
          .stApp * { color:#1a1f3a !important; }
          section[data-testid="stSidebar"] { background:#e8edf8 !important; }
          .kpi-card { background:linear-gradient(145deg,#fff,#eef2ff) !important; border-color:#c8d0f0 !important; }
          .kpi-value { color:#1a1f3a !important; }
          .top-header { background:linear-gradient(90deg,#1a3c8a,#2855b0,#1a3c8a) !important; }
          .top-header * { color:#fff !important; }
          .sum-table td { background:#fff !important; color:#222 !important; }
          .sum-table tr:nth-child(even) td { background:#eef2ff !important; }
          .sec-hdr { color:#1a1f3a !important; }
          div[data-testid="stDataFrame"] { filter: invert(0) !important; }
        </style>""", unsafe_allow_html=True)

    # ── Feature 8: Auto-refresh countdown ────────────────────────────────────
    st.markdown("---")
    _refresh_interval = 300  # 5 minutes
    _last_load_key = f"last_load_{active_lot}"
    if _last_load_key not in st.session_state:
        st.session_state[_last_load_key] = _time.time()
    _elapsed = int(_time.time() - st.session_state[_last_load_key])
    _remaining = max(0, _refresh_interval - _elapsed)
    _mins, _secs = divmod(_remaining, 60)
    _pct = int((_elapsed / _refresh_interval) * 100)
    st.markdown(
        f"<div style='font-size:0.7rem;color:#8b9abf;margin-bottom:4px;'>🔄 Next data refresh</div>"
        f"<div style='background:#1e2440;border-radius:10px;height:8px;overflow:hidden;'>"
        f"<div style='background:#5b8af5;width:{min(_pct,100)}%;height:100%;border-radius:10px;'></div></div>"
        f"<div style='font-size:0.68rem;color:#5b8af5;margin-top:3px;text-align:right;'>{_mins:02d}:{_secs:02d} remaining</div>",
        unsafe_allow_html=True
    )
    if st.button("🔄 Refresh Now", use_container_width=True, key=f"refresh_{active_lot}"):
        st.cache_data.clear()
        st.session_state[_last_load_key] = _time.time()
        st.rerun()

    st.markdown("---")
    st.caption(f"Date: {datetime.date.today().strftime('%d %b %Y')}")
    st.caption(f"Lot: **{active_lot}**  ·  Daco Engineering")

    # ── Dropbox URL Settings ──────────────────────────────────────────────────
    st.markdown("---")
    with st.expander("⚙️ Update Dropbox Link", expanded=False):
        st.markdown(
            f'<small style="color:{lot_color};font-weight:700">' +
            f'Update {lot_label} Dropbox link when it changes</small>',
            unsafe_allow_html=True,
        )
        current_url = load_config(active_lot).get("dropbox_url",
                                                    lot_info["default_url"])
        new_url_input = st.text_area(
            "Paste new Dropbox link:", value=current_url,
            height=90, key=f"url_inp_{active_lot}")
        col_sv, col_rs = st.columns(2)
        with col_sv:
            if st.button("💾 Save", use_container_width=True,
                         key=f"url_save_{active_lot}"):
                stripped = new_url_input.strip()
                if "dropbox.com" in stripped:
                    cfg = load_config(active_lot)
                    cfg["dropbox_url"] = stripped
                    save_config(active_lot, cfg)
                    st.cache_data.clear()
                    st.success("Saved!")
                    st.rerun()
                else:
                    st.error("Must be a Dropbox link")
        with col_rs:
            if st.button("Reset", use_container_width=True,
                         key=f"url_reset_{active_lot}"):
                cfg = load_config(active_lot)
                cfg["dropbox_url"] = lot_info["default_url"]
                save_config(active_lot, cfg)
                st.cache_data.clear()
                st.rerun()

    # ── Email Settings ────────────────────────────────────────────────────────
    st.markdown("---")
    with st.expander("📧 Email Report Settings", expanded=False):
        ecfg = load_email_config(active_lot)
        st.markdown(
            f'<small style="color:#12b886;font-weight:700">' +
            f'Daily Auto Report - {lot_label} - 6:50 PM</small>',
            unsafe_allow_html=True)
        sender_email = st.text_input("Outlook Email (Sender)",
            value=ecfg.get("sender_email",""),
            placeholder="yourname@dacoengg.com",
            key=f"em_sender_{active_lot}")
        sender_pass = st.text_input("App Password (not your login password)",
            value=ecfg.get("sender_password",""),
            type="password", key=f"em_pass_{active_lot}")
        st.markdown(
            "<small style='color:#f59f00'>⚠️ Use an <b>App Password</b>, not your email login password.<br>"
            "Outlook: Admin must enable SMTP AUTH → then use your account password or App Password.<br>"
            "Gmail: Google Account → Security → App Passwords → generate one.</small>",
            unsafe_allow_html=True)
        recipients = st.text_area("Recipients (semicolon separated)",
            value=ecfg.get("recipients",
                "suraj.ishwar@dacoengg.com;parthiban@dacoengg.com"),
            height=70, key=f"em_recip_{active_lot}")
        send_time = st.text_input("Send Time (HH:MM)",
            value=ecfg.get("send_time","18:50"),
            key=f"em_time_{active_lot}")
        enabled = st.toggle("Enable Daily Auto Email",
            value=ecfg.get("enabled", False),
            key=f"em_on_{active_lot}")
        st.caption(f"Last sent: **{ecfg.get('last_sent','Never')}**")
        c1e, c2e = st.columns(2)
        with c1e:
            if st.button("💾 Save", use_container_width=True,
                         key=f"em_save_{active_lot}"):
                new_ecfg = {
                    "sender_email": sender_email.strip(),
                    "sender_password": sender_pass,
                    "recipients": recipients.strip(),
                    "send_time": send_time.strip(),
                    "enabled": enabled,
                    "last_sent": ecfg.get("last_sent","Never"),
                }
                save_email_config(active_lot, new_ecfg)
                st.success("Saved!")
                st.rerun()
        with c2e:
            if st.button("📤 Send Now", use_container_width=True,
                         key=f"em_test_{active_lot}"):
                test_cfg = {
                    "sender_email": sender_email.strip(),
                    "sender_password": sender_pass,
                    "recipients": recipients.strip(),
                    "send_time": send_time.strip(),
                    "enabled": enabled,
                    "last_sent": ecfg.get("last_sent","Never"),
                }
                with st.spinner("Sending..."):
                    ok, msg = send_daily_email(df, summary, test_cfg, active_lot)
                if ok:
                    st.success(f"✅ {msg}")
                else:
                    st.error(f"❌ {msg}")

# ─── Apply filters & show pages ──────────────────────────────────────────────
fdf = df[
    df["Station"].isin(sel_stations) &
    df["Origin"].isin(sel_origins)
].copy()

# Apply global search filter if set
if global_search:
    _gs = global_search.lower()
    _mask = (
        fdf.get("Part No.", pd.Series(dtype=str)).astype(str).str.lower().str.contains(_gs, na=False) |
        fdf.get("Part description", pd.Series(dtype=str)).astype(str).str.lower().str.contains(_gs, na=False) |
        fdf.get("Vendor Name", pd.Series(dtype=str)).astype(str).str.lower().str.contains(_gs, na=False) |
        fdf.get("Buyer", pd.Series(dtype=str)).astype(str).str.lower().str.contains(_gs, na=False)
    )
    fdf = fdf[_mask]
    st.info(f"🔎 Global search active: **'{global_search}'** — {len(fdf)} parts found")

show_pages(df, summary, fdf, page, active_lot, lot_label, lot_color)
