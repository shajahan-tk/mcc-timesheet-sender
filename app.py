import os
import re
import smtplib
import hmac
import pandas as pd
import streamlit as st

from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email.mime.application import MIMEApplication
from datetime import datetime


# MUST BE FIRST STREAMLIT COMMAND
st.set_page_config(
    page_title="MCC Mailer",
    layout="wide",
    initial_sidebar_state="expanded",
)

# -----------------------------
# LOGIN (ONLY NEW)
# -----------------------------
def _check_login(username: str, password: str) -> bool:
    users = st.secrets.get("USERS", {})
    if not username or not password:
        return False
    expected = users.get(username)
    if expected is None:
        return False
    return hmac.compare_digest(str(expected), str(password))


def require_login():
    if st.session_state.get("logged_in"):
        return

    st.title("🔐 MCC Mailer Login")
    username = st.text_input("Username")
    password = st.text_input("Password", type="password")

    if st.button("Login", type="primary"):
        if _check_login(username, password):
            st.session_state.logged_in = True
            st.session_state.user = username
            st.success("✅ Login successful")
            st.rerun()
        else:
            st.error("❌ Invalid username or password")

    st.stop()


# -----------------------------
# CONFIG (auto assets)
# -----------------------------
BASE_DIR = os.getcwd()

LOGO_PATH = os.path.join(BASE_DIR, "logo.png")
CALL_PATH = os.path.join(BASE_DIR, "call.png")

BACKGROUND_CANDIDATES = [
    os.path.join(BASE_DIR, "background.png"),
    os.path.join(BASE_DIR, "background.jpg"),
    os.path.join(BASE_DIR, "background.jpeg"),
]

SMTP_HOST = "smtp.office365.com"
SMTP_PORT = 587

CODE_REGEX = re.compile(r'^[A-Za-z]\d{3,}')  # S00055, A0123, etc.


def get_background_path():
    for p in BACKGROUND_CANDIDATES:
        if os.path.exists(p):
            return p
    return None


def extract_start_code(text: str):
    if not text:
        return None
    m = CODE_REGEX.search(str(text).strip())
    return m.group(0).upper() if m else None


def find_file_by_start_code(start_code: str, search_dirs):
    """Find a file whose base name starts with the given start_code."""
    if not start_code:
        return None

    start_code = start_code.strip().lower()
    hits = []

    for d in search_dirs:
        if not d or not os.path.isdir(d):
            continue
        try:
            for f in os.listdir(d):
                full = os.path.join(d, f)
                if not os.path.isfile(full):
                    continue
                base, ext = os.path.splitext(f)
                if base.lower().startswith(start_code):
                    hits.append((full, ext.lower()))
        except Exception:
            continue

    if not hits:
        return None

    # Prefer PDF first, then Excel types, then most-recent modified
    ext_weight = {".pdf": 0, ".xlsx": 1, ".xls": 2, ".xlsm": 3}
    hits.sort(key=lambda item: (ext_weight.get(item[1], 9), -os.path.getmtime(item[0])))
    return hits[0][0]


def find_file_loose(requested_name: str, search_dirs):
    """Fallback search by exact/loose filename."""
    if not requested_name or str(requested_name).strip() == "":
        return None

    name = str(requested_name).strip()
    root, ext = os.path.splitext(name)

    candidates = [name]
    if ext == "":
        candidates.extend([f"{name}.pdf", f"{name}.xlsx", f"{name}.xls", f"{name}.xlsm"])

    # exact path match first
    for d in search_dirs:
        if not d or not os.path.isdir(d):
            continue
        for nm in candidates:
            p = os.path.join(d, nm)
            if os.path.exists(p):
                return p

    # case-insensitive search
    lcands = [c.lower() for c in candidates]
    for d in search_dirs:
        if not d or not os.path.isdir(d):
            continue
        try:
            for f in os.listdir(d):
                full = os.path.join(d, f)
                if not os.path.isfile(full):
                    continue
                if f.lower() in lcands:
                    return full
                if ext == "" and os.path.splitext(f)[0].lower() == root.lower():
                    return full
        except Exception:
            continue

    return None


def attach_inline_image(msg, path: str, content_id: str):
    with open(path, "rb") as f:
        part = MIMEImage(f.read())
    part.add_header("Content-ID", f"<{content_id}>")
    part.add_header("Content-Disposition", "inline", filename=os.path.basename(path))
    msg.attach(part)


def attach_pdf(msg, pdf_path: str):
    with open(pdf_path, "rb") as f:
        part = MIMEApplication(f.read(), _subtype="pdf")
    filename = os.path.basename(pdf_path)
    part.add_header("Content-ID", f"<{filename}>")
    part.add_header("Content-Disposition", f'inline; filename="{filename}"')
    msg.attach(part)


def mcc_footer_html():
    return """
    <hr style="border:none; border-top:1px solid #e6e6e6; margin:24px 0;">
    <div style="font-size:13px; color:#444; text-align:center;">
        <div style="font-weight:700; margin-bottom:6px;">MCC ON DEMAND LABORS SUPPLY L.L.C</div>
        OFFICE #452, 4TH FLOOR, AL FAHAD BUILDING 4, AL QUSAIS INDUSTRIAL AREA 2, DUBAI, UAE.<br>
        Phone: +97165307879 &nbsp;|&nbsp; Email: info@mccgroupuae.ae<br>
        P.O Box: 25301 &nbsp;|&nbsp; TRN: 104032010100003
    </div>
    <div style="margin-top:10px; color:#666; text-align:center;">
        <p style="margin-top:20px;">Regards,<br><b>MCC ON DEMAND LABORS SUPPLY L.L.C</b></p>
        <hr style="border:none; border-top:1px solid #e6e6e6; margin:15px 0;">
        <p style="text-align:center;">© 2024 MCC ON DEMAND LABORS SUPPLY L.L.C.
        Developed by <b>Mr. Shajahan Tk</b></p>
    </div>
    """


# -----------------------------
# TIMESHEET EMAIL HTML
# -----------------------------
def build_timesheet_html(clean_name: str, first_slot_deadline: str, invoice_date: str, include_bg: bool):
    greeting_html = f"""
    <p>Dear {clean_name},</p>
    <p><b>PLEASE FIND THE ATTACHED TIMESHEET.</b></p>
    """

    important_notice_html = """
<div style="margin:20px 10px; padding:16px 20px; background:#f3ecd2; 
            border:1px solid #e0c97f; border-radius:4px; 
            font-family:Arial, sans-serif; color:#222;">
    
    <div style="font-weight:700; color:#c21c1c; margin-bottom:8px; font-size:16px;">
        Important Notice:
    </div>

    <div style="line-height:1.7; font-size:14px; text-align:justify;">
        Please note that rates for certain trades have been revised due to the ongoing war situation and material shortages.
        As our major clients have adjusted their rates, we are required to implement corresponding revisions.
        We appreciate your understanding and assure you that we will review and improve rates once conditions stabilize.
        <br><br>
        For any rate revision queries, please contact your concerned executive.
    </div>
</div>
"""

    terms_html = f"""
    <hr style="border:none; border-top:1px solid #e6e6e6; margin:24px 0;">
    <div style="border-radius:6px; padding:15px; margin-top:10px;">
      <p style="margin-top:15px; font-weight:bold; font-family:Arial, sans-serif;">Terms &amp; Conditions:</p>
      <ol style="margin:0; padding-left:20px; line-height:1.6; color:#222; font-family:Arial, sans-serif;">
        <li><b>The invoice date should be {invoice_date}.</b></li>
        <li><b>Mention both companies' Tax Registration No. (TRN) if it's a TAX Invoice, and please ensure that our company's TRN and name, exactly as provided below, must be included on your invoice.</b></li>
        <li><b>Attach the Timesheet and signed LPO, otherwise the Invoice will not be accepted.</b></li>
        <li><b>Total amount in words must be mentioned in the Invoice, otherwise the Invoice will not be accepted.</b></li>
        <li><b>If any worker hours are missing from your timesheet, you must inform us within two (2) working days.</b></li>
        <li><b>Must attach a NOC letter without a VAT invoice &amp; TRN certificate with a VAT invoice, otherwise your invoice will not be accepted.</b></li>
        <li><b>Note: Invoice submission via email or WhatsApp will not be acknowledged, and payment will not be processed.</b></li>
      </ol>
    </div>
    """

    announcement_html = f"""
    <div style="margin:0; padding:0;">
        <div style="background:#0c7db8; color:#fff; text-align:center; font-weight:700;
                    padding:8px 10px; font-family:Arial, sans-serif; font-size:18px;">
            Welcome to MCC Group
        </div>
        <div style="background:#fdeaea; border:1px solid #e3a5a5; margin:12px 10px; padding:14px 18px;">
            <div style="text-align:center; color:#c21c1c; font-weight:700; margin-bottom:10px;">
                Important: First Slot Invoice <span style="background:yellow;">Submission</span>
            </div>
            <div style="color:#c21c1c; line-height:1.6;">
             <b>• All invoices for <span style="text-decoration:underline;">first slot payment</span> must be submitted by <b>{first_slot_deadline}</b>.<br>
                • Invoices after this deadline will not be accepted for the first slot.<br>
                • Email <span style="font-weight:700;">submissions</span> are not allowed by mail. If urgent, send a <span style="text-decoration:underline;">single PDF with invoice + timesheet</span>.<br><br>
                • Kindly bring your stamp and voucher reciept.<br>
                • Payments will be issued <span style="text-decoration:underline;">by cheque</span></b>
            </div>
        </div>
    </div>
    """

    bg_html = """
    <div style="margin:0; padding:0; line-height:0;">
        <img src="cid:bg_mcc" alt="MCC GROUP" style="width:100%; max-width:680px; height:auto; display:block;"/>
    </div>
    """ if include_bg else ""

    html = f"""
    <html>
    <body style="font-family: Arial, sans-serif; line-height:1.6; color:#222; margin:0; padding:0;">
        {greeting_html}
        <div style="max-width:680px; margin:0 auto; padding:0;">
            {bg_html}
            {announcement_html}
            {important_notice_html}
            {terms_html}
            <div style="text-align:center; margin:16px 0;">
                <img src="cid:logo_mcc" alt="MCC GROUP" style="max-width:220px; height:auto;" />
                <div style="margin-top:12px;">
                    <img src="cid:call_img" alt="Call" style="max-width:180px; height:auto;" />
                </div>
            </div>
            <div style="padding:0 24px 24px 24px;">
                {mcc_footer_html()}
            </div>
        </div>
    </body>
    </html>
    """
    return html


def send_timesheet_email(sender_email, app_password, to_email, subject, file_path,
                         first_slot_deadline, invoice_date):
    try:
        msg = MIMEMultipart("related")
        msg["From"] = sender_email
        msg["To"] = to_email
        msg["Subject"] = subject

        alt = MIMEMultipart("alternative")
        msg.attach(alt)

        raw_name = to_email.split("@")[0]
        clean_name = re.sub(r"\d+", "", raw_name).strip().title() or "Sir/Madam"

        bg_path = get_background_path()
        include_bg = bg_path is not None

        html = build_timesheet_html(clean_name, first_slot_deadline, invoice_date, include_bg)
        alt.attach(MIMEText(html, "html"))

        attach_inline_image(msg, LOGO_PATH, "logo_mcc")
        attach_inline_image(msg, CALL_PATH, "call_img")
        if include_bg:
            attach_inline_image(msg, bg_path, "bg_mcc")

        if not file_path or not os.path.exists(file_path):
            return "❌ File not found"

        attach_pdf(msg, file_path)

        with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
            server.starttls()
            server.login(sender_email, app_password)
            server.send_message(msg)

        return "✅ Sent"
    except Exception as e:
        return f"❌ Error: {e}"


# -----------------------------
# BULK EMAIL
# -----------------------------
def html_escape(s: str) -> str:
    return (
        s.replace("&", "&amp;")
         .replace("<", "&lt;")
         .replace(">", "&gt;")
         .replace('"', "&quot;")
         .replace("'", "&#39;")
    )


def build_bulk_html(name: str, message: str, include_signature: bool):
    safe_msg = html_escape(message).replace("\n", "<br>")
    greeting = f"<p>Dear {html_escape(name)},</p>" if name else "<p>Dear Sir/Madam,</p>"
    signature = mcc_footer_html() if include_signature else ""

    return f"""
    <html>
    <body style="font-family: Arial, sans-serif; line-height:1.6; color:#222;">
        {greeting}
        <p>{safe_msg}</p>
    </body>
    </html>
    """


def detect_column(df: pd.DataFrame, possible_names):
    cols = {c.strip().lower(): c for c in df.columns}
    for n in possible_names:
        if n.lower() in cols:
            return cols[n.lower()]
    return None


def send_bulk_email(sender_email, app_password, to_email, subject, message,
                    name="", include_signature=True):
    try:
        msg = MIMEMultipart("alternative")
        msg["From"] = sender_email
        msg["To"] = to_email
        msg["Subject"] = subject

        html = build_bulk_html(name=name, message=message, include_signature=include_signature)
        msg.attach(MIMEText(html, "html"))

        with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
            server.starttls()
            server.login(sender_email, app_password)
            server.send_message(msg)

        return "✅ Sent"
    except Exception as e:
        return f"❌ Error: {e}"


# -----------------------------
# STREAMLIT UI (ONLY ADD LOGIN GATE)

CUSTOM_CSS = """
<style>

/* HIDE STREAMLIT DEFAULT UI */
#MainMenu,
footer,
header,
[data-testid="stToolbar"],
[data-testid="stDecoration"],
[data-testid="stStatusWidget"],
button[kind="header"],
[data-testid="collapsedControl"],
[data-testid="stSidebarCollapseButton"] {
    display: none !important;
    visibility: hidden !important;
}

/* APP */
html, body, .stApp {
    background-color: #F3F6FA !important;
    color: #111827 !important;
}

/* MAIN CONTAINER */
.main .block-container {
    max-width: 1250px;
    padding-top: 2rem;
    padding-left: 2rem;
    padding-right: 2rem;
    padding-bottom: 80px;
}

/* SIDEBAR */
[data-testid="stSidebar"] {
    background: #FFFFFF !important;
    border-right: 1px solid #E2E8F0 !important;
}

[data-testid="stSidebar"] * {
    color: #111827 !important;
}

/* TITLES */
.main-title {
    font-size: 38px;
    font-weight: 800;
    color: #003B73 !important;
}

.sub-title {
    font-size: 16px;
    color: #475569 !important;
}

/* TEXT */
h1,h2,h3,h4,h5,h6,p,label,span,div {
    color: #111827 !important;
}

/* INPUTS */
.stTextInput input,
.stTextArea textarea,
.stDateInput input {
    background: #FFFFFF !important;
    color: #111827 !important;

    border: 1px solid #D6DEE8 !important;
    border-radius: 10px !important;

    box-shadow: none !important;
}

/* INPUT FOCUS */
.stTextInput input:focus,
.stTextArea textarea:focus,
.stDateInput input:focus {
    border: 1px solid #9DB4CC !important;
    box-shadow: none !important;
}

/* PASSWORD EYE BUTTON */
[data-testid="stTextInput"] button {
    background: transparent !important;
    border: none !important;
}

/* SELECTBOX */
[data-baseweb="select"] > div {
    background: #FFFFFF !important;
    border: 1px solid #D6DEE8 !important;

    border-radius: 10px !important;
    min-height: 44px !important;

    box-shadow: none !important;
}

/* SELECT TEXT */
[data-baseweb="select"] span {
    color: #111827 !important;
    font-weight: 500 !important;
}

/* SELECT INPUT */
[data-baseweb="select"] input {
    color: #111827 !important;
    -webkit-text-fill-color: #111827 !important;
}

/* SELECT ICON */
[data-baseweb="select"] svg {
    fill: #111827 !important;
    color: #111827 !important;
}

/* DROPDOWN */
div[role="listbox"] {
    background: #FFFFFF !important;

    border: 1px solid #D6DEE8 !important;
    border-radius: 10px !important;

    box-shadow: 0 4px 14px rgba(0,0,0,0.08) !important;

    padding: 5px !important;
}

/* OPTIONS */
div[role="option"] {
    background: #FFFFFF !important;
    color: #111827 !important;

    border-radius: 8px !important;
    padding: 10px 12px !important;
}

/* OPTION HOVER */
div[role="option"]:hover {
    background: #EEF4FF !important;
    color: #003B73 !important;
}

/* FILE UPLOADER */
[data-testid="stFileUploader"] section {
    background: #FFFFFF !important;

    border: 1px dashed #CBD5E1 !important;
    border-radius: 16px !important;

    padding: 1rem !important;
}

/* FILE TEXT */
[data-testid="stFileUploader"] * {
    color: #111827 !important;
}

/* FILE BUTTON */
[data-testid="stFileUploader"] button {
    background: #003B73 !important;
    color: #FFFFFF !important;

    border: none !important;
    border-radius: 10px !important;
}

[data-testid="stFileUploader"] button * {
    color: #FFFFFF !important;
}

/* ALERT */
div[data-testid="stAlert"] {
    border-radius: 12px !important;
}

/* METRIC */
[data-testid="stMetric"] {
    background: #FFFFFF !important;

    border: 1px solid #E2E8F0 !important;
    border-radius: 16px !important;

    padding: 16px !important;
}

/* DATAFRAME */
[data-testid="stDataFrame"] {
    background: #FFFFFF !important;

    border: 1px solid #DDE3EA !important;
    border-radius: 12px !important;

    overflow: hidden !important;
}

/* DATAFRAME HEADER */
[data-testid="stDataFrame"] thead tr th {
    background: #F8FAFC !important;
    color: #111827 !important;

    font-weight: 700 !important;

    border-bottom: 1px solid #E2E8F0 !important;
}

/* DATAFRAME CELLS */
[data-testid="stDataFrame"] td {
    background: #FFFFFF !important;
    color: #111827 !important;

    border-bottom: 1px solid #F1F5F9 !important;
}

/* DATAFRAME ROW HOVER */
[data-testid="stDataFrame"] tbody tr:hover td {
    background: #F8FBFF !important;
}

/* BUTTONS */
.stButton button,
.stDownloadButton button {
    width: 100% !important;

    background: #003B73 !important;
    color: #FFFFFF !important;

    border: none !important;
    border-radius: 10px !important;

    padding: 12px 18px !important;

    font-size: 15px !important;
    font-weight: 700 !important;

    box-shadow: none !important;
}

/* BUTTON TEXT */
.stButton button *,
.stDownloadButton button * {
    color: #FFFFFF !important;
}

/* BUTTON HOVER */
.stButton button:hover,
.stDownloadButton button:hover,
.stButton button:focus,
.stDownloadButton button:focus,
.stButton button:active,
.stDownloadButton button:active {
    background: #003B73 !important;
    color: #FFFFFF !important;

    border: none !important;
    box-shadow: none !important;
    transform: none !important;
}

/* WARNING BOX */
.warning-box {
    background: #FFF7E6 !important;

    border-left: 5px solid #F59E0B !important;

    padding: 14px 18px !important;

    border-radius: 10px !important;

    color: #663C00 !important;

    font-weight: 600 !important;
}

/* FOOTER */
.custom-footer {
    position: fixed;

    bottom: 0;
    left: 0;

    width: 100%;

    background: #FFFFFF;

    border-top: 1px solid #E2E8F0;

    padding: 10px 20px;

    text-align: center;

    z-index: 999999;

    font-size: 14px;

    color: #475569 !important;
}

.custom-footer strong {
    color: #003B73 !important;
}

/* HR */
hr {
    border-color: #E2E8F0 !important;
}

</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)
# -----------------------------
require_login()  # <-- ONLY NEW (login gate)

st.set_page_config(page_title="MCC Mailer", layout="wide")
st.title("MCC Mailer (Timesheet + Bulk Mail)")

with st.sidebar:
    # ONLY NEW: show user + logout (everything else unchanged)
    st.markdown(f"**Logged in as:** {st.session_state.get('user','')}")
    if st.button("Logout"):
        st.session_state.logged_in = False
        st.session_state.user = ""
        st.rerun()

    st.header("Mode")
    mode = st.selectbox("Select Mode", ["Timesheet Sender", "Bulk Mail Sender"])

    st.header("Email Login")
    sender_email = st.text_input("Sender Email", value="info@mccgroupuae.ae")
    app_password = st.text_input("App Password", type="password")

    if mode == "Timesheet Sender":
        st.header("Timesheets Folder")
        default_ts = os.path.join(BASE_DIR, "ALL TIMESHEETS")
        timesheets_dir = st.text_input("Timesheets Folder Path", value=default_ts)

        st.header("Monthly Date Settings")
        first_slot_deadline = st.text_input("First Slot Deadline", value="Friday, January 23, 2026, 6:00 PM")
        invoice_date = st.text_input("Invoice Date", value="31 December 2025")

        st.header("Email Settings")
        subject = st.text_input("Subject", value="Monthly Timesheet")

        st.header("Upload")
        clients_file = st.file_uploader("Upload clients.xlsx", type=["xlsx"])

    else:
        st.header("Bulk Mail")
        bulk_subject = st.text_input("Subject", value="")
        bulk_message = st.text_area("Message (type your manager message here)", height=180)
        include_signature = st.checkbox("Include MCC Signature/Footer", value=True)

        st.header("Upload")
        bulk_file = st.file_uploader("Upload Excel (Email only)", type=["xlsx"])


# Common asset status (Timesheet mode uses images)
if mode == "Timesheet Sender":
    st.subheader("Auto Assets Status (No Upload Needed)")
    bg_path = get_background_path()
    c1, c2, c3 = st.columns(3)
    c1.write(f"logo.png: {'✅ Found' if os.path.exists(LOGO_PATH) else '❌ Missing'}")
    c2.write(f"call.png: {'✅ Found' if os.path.exists(CALL_PATH) else '❌ Missing'}")
    c3.write(f"background: {'✅ Found' if bg_path else '⚪ Optional (not set)'}")
    st.divider()


# -----------------------------
# TIMESHEET MODE
# -----------------------------
if mode == "Timesheet Sender":
    search_dirs = [timesheets_dir]

    st.subheader("Send Controls")

    reasons = []
    if not sender_email.strip():
        reasons.append("Sender email is empty.")
    if not app_password.strip():
        reasons.append("App password is empty.")
    if not os.path.exists(LOGO_PATH):
        reasons.append("logo.png missing in app folder.")
    if not os.path.exists(CALL_PATH):
        reasons.append("call.png missing in app folder.")
    if clients_file is None:
        reasons.append("clients.xlsx not uploaded.")
    if not timesheets_dir.strip() or not os.path.isdir(timesheets_dir):
        reasons.append("Timesheets folder path is invalid or not found.")
    if not invoice_date.strip():
        reasons.append("Invoice Date is empty.")
    if not first_slot_deadline.strip():
        reasons.append("First Slot Deadline is empty.")

    is_ready = (len(reasons) == 0)

    col_send1, col_send2 = st.columns([1, 3])
    with col_send1:
        do_send = st.button("🚀 Send Timesheets", type="primary", disabled=not is_ready)
    with col_send2:
        if not is_ready:
            st.warning("Fix these to send:\n- " + "\n- ".join(reasons))
        else:
            st.info("Ready. Preview is shown below.")

    if clients_file is None:
        st.stop()

    df = pd.read_excel(clients_file)
    st.subheader("Client List (from Excel)")
    st.dataframe(df, use_container_width=True)

    preview_rows = []
    for _, row in df.iterrows():
        client_name = str(row.get("Client Name", "")).strip()
        email = str(row.get("Email", "")).strip()
        filename = str(row.get("File Name", "")).strip()

        start_code = extract_start_code(filename)
        resolved = find_file_by_start_code(start_code, search_dirs) if start_code else None
        if not resolved:
            resolved = find_file_loose(filename, search_dirs)

        preview_rows.append({
            "Client Name": client_name,
            "Email": email,
            "File Name (sheet)": filename,
            "Start Code": start_code or "",
            "Resolved Path": resolved or "",
            "Found": "✅" if resolved else "❌"
        })

    preview_df = pd.DataFrame(preview_rows)
    st.subheader("Attachment Resolution Preview")
    st.dataframe(preview_df, use_container_width=True)

    missing = preview_df[preview_df["Found"] == "❌"]
    if len(missing) > 0:
        st.warning(f"{len(missing)} attachment(s) not found in the selected folder. Those emails will fail.")

    if do_send:
        progress = st.progress(0)
        status_box = st.empty()

        log_data = []
        total = len(preview_df)

        for i, row in preview_df.iterrows():
            status = send_timesheet_email(
                sender_email=sender_email,
                app_password=app_password,
                to_email=row["Email"],
                subject=subject,
                file_path=row["Resolved Path"],
                first_slot_deadline=first_slot_deadline,
                invoice_date=invoice_date
            )

            log_data.append([
                row["Client Name"],
                row["Email"],
                row["File Name (sheet)"],
                row["Resolved Path"],
                status
            ])

            progress.progress(int(((i + 1) / total) * 100))
            status_box.write(f"{row['Client Name']} → {row['Email']} → {status}")

        log_df = pd.DataFrame(
            log_data,
            columns=["Client Name", "Email", "File Name (from sheet)", "Resolved Path", "Status"]
        )

        st.subheader("Send Log")
        st.dataframe(log_df, use_container_width=True)

        out_name = f"send_log_timesheet_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        log_df.to_excel(out_name, index=False)

        with open(out_name, "rb") as f:
            st.download_button(
                "⬇️ Download Log Excel",
                data=f.read(),
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        st.success("✅ All timesheet mails processed.")


# -----------------------------
# BULK MODE
# -----------------------------
else:
    st.subheader("Send Controls (Bulk Mail)")

    reasons = []
    if not sender_email.strip():
        reasons.append("Sender email is empty.")
    if not app_password.strip():
        reasons.append("App password is empty.")
    if bulk_file is None:
        reasons.append("Bulk Excel not uploaded.")
    if not bulk_subject.strip():
        reasons.append("Subject is empty.")
    if not bulk_message.strip():
        reasons.append("Message is empty.")

    is_ready = (len(reasons) == 0)

    col_send1, col_send2 = st.columns([1, 3])
    with col_send1:
        do_bulk_send = st.button("🚀 Send Bulk Mail", type="primary", disabled=not is_ready)
    with col_send2:
        if not is_ready:
            st.warning("Fix these to send:\n- " + "\n- ".join(reasons))
        else:
            st.info("Ready. Upload Excel with emails, type subject + message, then send.")

    if bulk_file is None:
        st.stop()

    bulk_df = pd.read_excel(bulk_file)

    email_col = detect_column(bulk_df, ["email", "mail", "email id", "emailid"])
    name_col = detect_column(bulk_df, ["name", "client name", "supplier name"])

    if email_col is None:
        st.error("❌ Your bulk Excel must have a column named like: Email / email / Email ID.")
        st.stop()

    preview = bulk_df.copy()
    preview = preview[[c for c in [name_col, email_col] if c is not None]].head(50)
    st.subheader("Bulk List Preview (first 50)")
    st.dataframe(preview, use_container_width=True)

    if do_bulk_send:
        progress = st.progress(0)
        status_box = st.empty()

        log_data = []
        total = len(bulk_df)

        for i, row in bulk_df.iterrows():
            to_email = str(row.get(email_col, "")).strip()
            name = str(row.get(name_col, "")).strip() if name_col else ""

            if not to_email:
                status = "❌ Skipped (empty email)"
            else:
                status = send_bulk_email(
                    sender_email=sender_email,
                    app_password=app_password,
                    to_email=to_email,
                    subject=bulk_subject,
                    message=bulk_message,
                    name=name,
                    include_signature=include_signature
                )

            log_data.append([name, to_email, bulk_subject, status])

            progress.progress(int(((i + 1) / total) * 100))
            status_box.write(f"{to_email} → {status}")

        log_df = pd.DataFrame(log_data, columns=["Name", "Email", "Subject", "Status"])

        st.subheader("Bulk Send Log")
        st.dataframe(log_df, use_container_width=True)

        out_name = f"send_log_bulk_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        log_df.to_excel(out_name, index=False)

        with open(out_name, "rb") as f:
            st.download_button(
                "⬇️ Download Bulk Log Excel",
                data=f.read(),
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        st.success("✅ Bulk mails processed.")
