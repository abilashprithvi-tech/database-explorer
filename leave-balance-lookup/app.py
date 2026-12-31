from pathlib import Path
from html import escape
from io import BytesIO
from threading import Lock
from datetime import datetime
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook

st.set_page_config(
    page_title="Employee Leave Balance | Prithvi Inner Wears",
    page_icon="📋",
    layout="centered",
    initial_sidebar_state="collapsed",
)

BASE_DIR = Path(__file__).parent
DATA_FILE = BASE_DIR / "leave_balance.xlsx"
RESPONSE_FILE = BASE_DIR / "leave_responses.xlsx"
ADMIN_EMPLOYEE_ID = "5481"
COLUMNS = ["Employee Code", "Employee Name", "Division / Unit", "Department", "Designation", "Current Balance"]
RESPONSE_HEADERS = ["Employee ID", "Employee Name", "Status", "Comments", "Submitted At"]
FILE_LOCK = Lock()

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
* { box-sizing: border-box; }
html, body { margin:0; padding:0; width:100%; overflow-x:hidden; }
html, body, [class*="css"] { font-family:Inter, sans-serif; }
.stApp { background:linear-gradient(180deg,#eef3f9 0%,#f7f9fc 46%,#fff 100%); }
[data-testid="stHeader"] { background:transparent; }
[data-testid="stMainBlockContainer"] { width:100%; max-width:760px; padding:2rem 1.15rem 2.5rem; margin:0 auto; }
.brand-header { position:relative; display:flex; align-items:center; gap:17px; overflow:hidden; background:linear-gradient(120deg,#102747 0%,#174879 58%,#21679a 100%); border:1px solid rgba(255,255,255,.12); border-radius:22px; padding:20px 23px; box-shadow:0 14px 34px rgba(18,48,82,.18); margin-bottom:27px; }
.brand-header:after { content:""; position:absolute; width:190px; height:190px; border:1px solid rgba(255,255,255,.10); border-radius:50%; right:-55px; top:-100px; box-shadow:0 0 0 25px rgba(255,255,255,.035),0 0 0 52px rgba(255,255,255,.025); }
.brand-logo { position:relative; z-index:1; width:70px; height:70px; object-fit:contain; background:#fff; border-radius:15px; padding:5px; flex:0 0 auto; }
.brand-name { position:relative; z-index:1; color:#fff; font-size:19px; line-height:1.35; font-weight:800; letter-spacing:-.35px; min-width:0; overflow-wrap:anywhere; }
.page-heading { color:#142747; font-size:29px; line-height:1.2; font-weight:800; letter-spacing:-.8px; margin:0 0 7px; }
.page-description { color:#64748b; font-size:14px; line-height:1.55; margin-bottom:21px; }
div[data-testid="stForm"] { width:100%; background:#fff; border:1px solid #e2e9f2; border-radius:18px; padding:21px 22px 18px; box-shadow:0 10px 28px rgba(20,39,71,.065); }
div[data-testid="stTextInput"] label, div[data-testid="stTextArea"] label { color:#26364d; font-weight:700; font-size:13px; }
div[data-testid="stTextInput"] input { min-height:49px; border-radius:11px; border:1px solid #d8e1ed; background:#fbfcfe; font-size:16px; }
div[data-testid="stTextInput"] input:focus { border-color:#2b6497; box-shadow:0 0 0 3px rgba(43,100,151,.12); }
div[data-testid="stFormSubmitButton"], div[data-testid="stFormSubmitButton"] button { width:100%; }
div[data-testid="stFormSubmitButton"] button { min-height:49px; border-radius:11px; background:linear-gradient(110deg,#173b6c,#205b91); border:0; color:#fff; font-weight:700; font-size:15px; box-shadow:0 5px 12px rgba(23,59,108,.16); }
div[data-testid="stFormSubmitButton"] button:hover { background:linear-gradient(110deg,#102e57,#174879); border:0; }
.result-label { color:#64748b; font-size:11px; font-weight:800; letter-spacing:1.25px; text-transform:uppercase; margin:23px 0 9px; }
.employee-card { width:100%; background:#fff; border:1px solid #e2e9f2; border-radius:20px; padding:23px; box-shadow:0 12px 32px rgba(20,39,71,.07); }
.employee-name { color:#142747; font-size:23px; line-height:1.3; font-weight:800; letter-spacing:-.4px; margin-bottom:17px; overflow-wrap:anywhere; }
.balance-panel { position:relative; overflow:hidden; background:linear-gradient(120deg,#173b6c 0%,#205b91 100%); border-radius:15px; padding:18px 20px; color:#fff; margin-bottom:17px; }
.balance-panel:after { content:""; position:absolute; width:120px; height:120px; border:1px solid rgba(255,255,255,.12); border-radius:50%; right:-30px; top:-55px; box-shadow:0 0 0 18px rgba(255,255,255,.035); }
.balance-caption { position:relative; z-index:1; font-size:11px; opacity:.85; font-weight:700; letter-spacing:1px; text-transform:uppercase; }
.balance-value { position:relative; z-index:1; font-size:36px; font-weight:800; line-height:1.2; margin-top:5px; }
.detail-grid { display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:10px; }
.detail-item { background:#f7f9fc; border:1px solid #edf1f6; border-radius:12px; padding:12px 13px; min-width:0; }
.detail-label { color:#718096; font-size:10px; font-weight:800; letter-spacing:.8px; text-transform:uppercase; margin-bottom:5px; }
.detail-value { color:#1e293b; font-size:13px; line-height:1.4; font-weight:600; overflow-wrap:anywhere; word-break:break-word; }
div[data-testid="stButton"] button, div[data-testid="stDownloadButton"] button { min-height:43px; border-radius:10px; font-weight:700; }
.footer-note { color:#94a3b8; text-align:center; font-size:11px; margin-top:30px; padding-bottom:8px; }
@media screen and (max-width:600px) {
 [data-testid="stMainBlockContainer"] { width:100%; max-width:100%; padding:10px 10px 17px; }
 [data-testid="stVerticalBlock"] { gap:.55rem; }
 .brand-header { gap:10px; padding:10px 12px; border-radius:14px; margin-bottom:13px; }
 .brand-logo { width:43px; height:43px; border-radius:10px; padding:3px; }
 .brand-name { font-size:14px; line-height:1.25; }
 .page-heading { font-size:22px; margin-bottom:4px; }
 .page-description { font-size:11px; line-height:1.4; margin-bottom:11px; }
 div[data-testid="stForm"] { padding:12px 12px 10px; border-radius:13px; }
 div[data-testid="stTextInput"] label, div[data-testid="stTextArea"] label { font-size:12px; margin-bottom:3px; }
 div[data-testid="stTextInput"] input { min-height:41px; font-size:15px; }
 div[data-testid="stFormSubmitButton"] button { min-height:41px; font-size:13px; }
 .result-label { font-size:10px; margin:12px 0 5px; }
 .employee-card { padding:12px; border-radius:14px; }
 .employee-name { font-size:18px; margin-bottom:10px; }
 .balance-panel { padding:11px 13px; border-radius:11px; margin-bottom:10px; }
 .balance-caption { font-size:9px; }
 .balance-value { font-size:26px; margin-top:2px; }
 .detail-grid { grid-template-columns:repeat(2,minmax(0,1fr)); gap:6px; }
 .detail-item { padding:8px; border-radius:9px; }
 .detail-label { font-size:9px; margin-bottom:2px; letter-spacing:.4px; }
 .detail-value { font-size:11px; line-height:1.3; }
 .footer-note { margin-top:13px; padding-bottom:3px; }
 div[data-testid="stButton"] button, div[data-testid="stDownloadButton"] button { min-height:39px; font-size:12px; }
}
</style>
""", unsafe_allow_html=True)

LOGO_URL = "https://encrypted-tbn0.gstatic.com/images?q=tbn:ANd9GcRd-wnFuUSQfBuryGm4tN_cSJzHqM2oSlMAUVxvSB8RDA&s=10"
st.markdown(f"""
<div class="brand-header">
  <img class="brand-logo" src="{LOGO_URL}" alt="Prithvi Inner Wears logo">
  <div class="brand-name">Prithvi Inner Wears Private Limited</div>
</div>
<div class="page-heading">Leave Balance</div>
<div class="page-description">Enter your Employee ID to view your current leave balance.</div>
""", unsafe_allow_html=True)


@st.cache_data
def load_data():
    df = pd.read_excel(DATA_FILE, dtype={"Employee Code": "string"})
    missing = [col for col in COLUMNS if col not in df.columns]
    if missing:
        raise ValueError("Missing required columns: " + ", ".join(missing))
    df = df[COLUMNS].copy()
    df["Employee Code"] = df["Employee Code"].astype("string").str.strip()
    return df.dropna(subset=["Employee Code"])


def ensure_response_file():
    if not RESPONSE_FILE.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Responses"
        ws.append(RESPONSE_HEADERS)
        wb.save(RESPONSE_FILE)


def read_responses():
    ensure_response_file()
    with FILE_LOCK:
        wb = load_workbook(RESPONSE_FILE, read_only=True, data_only=True)
        ws = wb["Responses"]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
    if len(rows) <= 1:
        return pd.DataFrame(columns=RESPONSE_HEADERS)
    return pd.DataFrame(rows[1:], columns=rows[0]).fillna("")


def save_response(employee_id, employee_name, status, comments=""):
    ensure_response_file()
    submitted_at = datetime.now(ZoneInfo("Asia/Kolkata")).strftime("%Y-%m-%d %H:%M:%S")
    with FILE_LOCK:
        wb = load_workbook(RESPONSE_FILE)
        ws = wb["Responses"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if str(row[0]).strip() == employee_id:
                wb.close()
                return False
        ws.append([employee_id, employee_name, status, comments, submitted_at])
        ws.column_dimensions["A"].width = 16
        ws.column_dimensions["B"].width = 28
        ws.column_dimensions["C"].width = 16
        ws.column_dimensions["D"].width = 55
        ws.column_dimensions["E"].width = 22
        wb.save(RESPONSE_FILE)
        wb.close()
    return True


def response_excel_bytes():
    ensure_response_file()
    with FILE_LOCK:
        wb = load_workbook(RESPONSE_FILE)
        output = BytesIO()
        wb.save(output)
        wb.close()
    output.seek(0)
    return output.getvalue()


try:
    data = load_data()
except Exception as exc:
    st.error(f"Unable to load the leave-balance file: {exc}")
    st.stop()

with st.form("employee_lookup"):
    employee_code = st.text_input("Employee ID", placeholder="Enter your Employee ID").strip()
    submitted = st.form_submit_button("View Leave Balance", type="primary", use_container_width=True)

if submitted:
    st.session_state["employee_code"] = employee_code
    st.session_state.pop("deny_mode", None)

employee_code = st.session_state.get("employee_code", "")

if employee_code:
    matched = data.loc[data["Employee Code"] == employee_code]
    if matched.empty:
        st.warning("No employee found for this ID. Please check and try again.")
    elif len(matched) > 1:
        st.error("Duplicate employee IDs found. Please contact HR.")
    else:
        record = matched.iloc[0]
        name_raw = str(record["Employee Name"])
        name = escape(name_raw)
        code = escape(str(record["Employee Code"]))
        division = escape(str(record["Division / Unit"]))
        department = escape(str(record["Department"]))
        designation = escape(str(record["Designation"]))
        balance = pd.to_numeric(record["Current Balance"], errors="coerce")
        balance_display = "N/A" if pd.isna(balance) else f"{float(balance):g}"

        st.markdown('<div class="result-label">Employee leave details</div>', unsafe_allow_html=True)
        st.markdown(f"""
        <div class="employee-card">
          <div class="employee-name">{name}</div>
          <div class="balance-panel">
            <div class="balance-caption">Current Leave Balance</div>
            <div class="balance-value">{balance_display}</div>
          </div>
          <div class="detail-grid">
            <div class="detail-item"><div class="detail-label">Employee ID</div><div class="detail-value">{code}</div></div>
            <div class="detail-item"><div class="detail-label">Division / Unit</div><div class="detail-value">{division}</div></div>
            <div class="detail-item"><div class="detail-label">Department</div><div class="detail-value">{department}</div></div>
            <div class="detail-item"><div class="detail-label">Designation</div><div class="detail-value">{designation}</div></div>
          </div>
        </div>
        """, unsafe_allow_html=True)

        responses = read_responses()
        previous = responses.loc[responses["Employee ID"].astype(str).str.strip() == employee_code]
        if not previous.empty:
            saved = previous.iloc[-1]
            st.success(f"Your response has already been recorded: {saved['Status']}.")
            if saved["Status"] == "Denied" and str(saved["Comments"]).strip():
                st.info(f"Your submitted comment: {saved['Comments']}")
        else:
            st.markdown("### Please confirm your leave balance")
            left, right = st.columns(2)
            with left:
                if st.button("Confirm", type="primary", use_container_width=True):
                    if save_response(employee_code, name_raw, "Confirmed"):
                        st.session_state["response_saved"] = f"Confirmed for Employee ID {employee_code}."
                        st.rerun()
                    else:
                        st.warning("A response is already recorded for this Employee ID.")
            with right:
                if st.button("Deny", use_container_width=True):
                    st.session_state["deny_mode"] = True

            if st.session_state.get("deny_mode"):
                with st.form("deny_response_form"):
                    comment = st.text_area("Please explain why you deny this leave balance", placeholder="Enter your comments...", max_chars=2000)
                    send = st.form_submit_button("Send Message", type="primary", use_container_width=True)
                if send:
                    if not comment.strip():
                        st.warning("Please enter your comments before sending.")
                    elif save_response(employee_code, name_raw, "Denied", comment.strip()):
                        st.session_state["response_saved"] = f"Your message for Employee ID {employee_code} has been saved."
                        st.session_state.pop("deny_mode", None)
                        st.rerun()
                    else:
                        st.warning("A response is already recorded for this Employee ID.")

if st.session_state.get("response_saved"):
    st.success(st.session_state.pop("response_saved"))

if employee_code == ADMIN_EMPLOYEE_ID:
    st.divider()
    st.subheader("Admin — Employee Responses")
    admin_data = read_responses()
    st.metric("Total responses", len(admin_data))
    if not admin_data.empty:
        st.dataframe(admin_data, use_container_width=True, hide_index=True)
    st.download_button(
        "Download All Responses (Excel)",
        data=response_excel_bytes(),
        file_name="leave_responses.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

st.markdown('<div class="footer-note">© Prithvi Inner Wears Private Limited</div>', unsafe_allow_html=True)
