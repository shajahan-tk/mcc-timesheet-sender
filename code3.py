import os
import smtplib
import re
import pandas as pd
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email.mime.application import MIMEApplication
from email import encoders
from datetime import datetime

# === Microsoft 365 login ===
SENDER_EMAIL = "info@mccgroupuae.ae"
APP_PASSWORD = "mrgdcmnfrxgfgzzz"   # Outlook/M365 password or app password

# === Paths ===
BASE_DIR = os.getcwd()
SEARCH_DIRS = [BASE_DIR, os.path.join(BASE_DIR, "timesheets")]
LOGO_PATH = os.path.join(BASE_DIR, "logo.png")

# === Background image (banner) ===
BACKGROUND_CANDIDATES = [
    os.path.join(BASE_DIR, "background.png"),
    os.path.join(BASE_DIR, "background.jpg"),
    os.path.join(BASE_DIR, "background.jpeg"),
]
def get_background_path():
    for p in BACKGROUND_CANDIDATES:
        if os.path.exists(p):
            return p
    return None

# === Load client details ===
df = pd.read_excel("clients.xlsx")
log_data = []

# ---------------------------------------------------------------------
# ADDED: helpers to extract the starting code and find by prefix only
CODE_REGEX = re.compile(r'^[A-Za-z]\d{3,}')  # Matches codes like S00055, A0123, etc.

def extract_start_code(text: str):
    """
    Get the leading code like 'S00055' from a filename/string.
    Returns None if not found.
    """
    if not text:
        return None
    m = CODE_REGEX.search(str(text).strip())
    return m.group(0).upper() if m else None

def find_file_by_start_code(start_code: str):
    """
    Find a file whose base name STARTS WITH the given start_code (case-insensitive).
    Searches all SEARCH_DIRS. Prefers PDF, then Excel formats, then others.
    Returns full path or None.
    """
    if not start_code:
        return None
    start_code = start_code.strip().lower()

    hits = []
    for d in SEARCH_DIRS:
        try:
            for f in os.listdir(d):
                full = os.path.join(d, f)
                if not os.path.isfile(full):
                    continue
                base, ext = os.path.splitext(f)
                if base.lower().startswith(start_code):
                    hits.append((full, ext.lower()))
        except FileNotFoundError:
            continue

    if not hits:
        return None

    # Prefer PDF first, then Excel types, then by most-recent modified
    ext_weight = {".pdf": 0, ".xlsx": 1, ".xls": 2, ".xlsm": 3}
    def key_fn(item):
        path, ext = item
        return (ext_weight.get(ext, 9), -os.path.getmtime(path))

    hits.sort(key=key_fn)
    return hits[0][0]
# ---------------------------------------------------------------------

def find_file(requested_name: str):
    if not requested_name or str(requested_name).strip() == "":
        return None
    name = str(requested_name).strip()
    root, ext = os.path.splitext(name)
    candidates = [name]
    if ext == "":
        candidates.extend([f"{name}.pdf", f"{name}.xlsx", f"{name}.xls", f"{name}.xlsm"])
    for d in SEARCH_DIRS:
        for nm in candidates:
            p = os.path.join(d, nm)
            if os.path.exists(p):
                return p
    lcands = [c.lower() for c in candidates]
    for d in SEARCH_DIRS:
        try:
            for f in os.listdir(d):
                full = os.path.join(d, f)
                if not os.path.isfile(full):
                    continue
                if f.lower() in lcands:
                    return full
                if ext == "" and os.path.splitext(f)[0].lower() == root.lower():
                    return full
        except FileNotFoundError:
            continue
    return None

def attach_logo_inline(msg):
    if os.path.exists(LOGO_PATH):
        with open(LOGO_PATH, "rb") as f:
            logo_part = MIMEImage(f.read())
        logo_part.add_header("Content-ID", "<logo_mcc>")
        logo_part.add_header("Content-Disposition", "inline", filename=os.path.basename(LOGO_PATH))
        msg.attach(logo_part)

# === NEW: attach call.png inline (placed under the logo) ===
def attach_call_inline(msg):
    call_path = os.path.join(BASE_DIR, "call.png")
    if os.path.exists(call_path):
        with open(call_path, "rb") as f:
            call_part = MIMEImage(f.read())
        call_part.add_header("Content-ID", "<call_img>")
        call_part.add_header("Content-Disposition", "inline", filename=os.path.basename(call_path))
        msg.attach(call_part)

def attach_background_inline(msg, bg_path):
    if bg_path and os.path.exists(bg_path):
        with open(bg_path, "rb") as f:
            bg_part = MIMEImage(f.read())
        bg_part.add_header("Content-ID", "<bg_mcc>")
        bg_part.add_header("Content-Disposition", "inline", filename=os.path.basename(bg_path))
        msg.attach(bg_part)

def attach_pdf(msg, pdf_path):
    with open(pdf_path, "rb") as f:
        part = MIMEApplication(f.read(), _subtype="pdf")
    filename = os.path.basename(pdf_path)
    part.add_header("Content-ID", f"<{filename}>")
    part.add_header("Content-Disposition", f'inline; filename="{filename}"')
    msg.attach(part)
    return filename

def send_email(to_email, subject, file_path):
    try:
        msg = MIMEMultipart("related")
        msg["From"] = SENDER_EMAIL
        msg["To"] = to_email
        msg["Subject"] = subject

        alt = MIMEMultipart("alternative")
        msg.attach(alt)

        raw_name = to_email.split('@')[0]
        clean_name = re.sub(r'\d+', '', raw_name).strip().title()

        pdf_filename = os.path.basename(file_path) if file_path else "Timesheet.pdf"

        FIRST_SLOT_DEADLINE = "Friday, January 23, 2026, 6:00 PM"

        greeting_html = f"""
        <p>Dear {clean_name},</p>
        <p><b>PLEASE FIND THE ATTACHED TIMESHEET.</b></p>
        """
        regards_html = """
        <hr style="border:none; border-top:1px solid #e6e6e6; margin:24px 0;">
        <div style="font-size:13px; color:#444; text-align:center;">
            <div style="font-weight:700; margin-bottom:6px;">MCC ON DEMAND LABORS SUPPLY L.L.C</div>
            OFFICE #452, 4TH FLOOR, AL FAHAD BUILDING 4, AL QUSAIS INDUSTRIAL AREA 2, DUBAI, UAE.<br>
            Phone: +97165307879 &nbsp;|&nbsp; Email: info@mccgroupuae.ae<br>
            P.O Box: 25301 &nbsp;|&nbsp; TRN: 104032010100003
        </div>
        """
        terms_html = """
         <hr style="border:none; border-top:1px solid #e6e6e6; margin:24px 0;">
        <div style=" #ddd; border-radius:6px; padding:15px; margin-top:10px;">
          <ol style="margin:0; padding-left:20px; line-height:1.6; color:#222; font-family:Arial, sans-serif;">
            <p style="margin-top:15px; font-weight:bold;">Terms &amp; Conditions:</p>
            
         <b><li>The invoice date should be 31 December 2025.</li>
            <li>Mention both companies' Tax Registration No. (TRN) if it's a TAX Invoice, and please ensure that our company's TRN and name, exactly as provided below, must be included on your invoice.</li>
            <li>Attach the Timesheet and signed LPO, otherwise the Invoice will not be accepted.</li>
            <li>Total amount in words must be mentioned in the Invoice, otherwise the Invoice will not be accepted.</li>
            <li>If any worker hours are missing from your timesheet, you must inform us within two (2) working days.</li>
            <li>Must attach a NOC letter without a VAT invoice &amp; TRN certificate with a VAT invoice, otherwise your invoice will not be accepted.</li>
            <li>Note: Invoice submission via email or WhatsApp will not be acknowledged, and payment will not be processed.</li></b>
          </ol>
        </div>
        """
        footer_html ="""
         <div style="margin-top:10px; color:#666;">
        <p style="margin-top:20px;">Regards,<br><b>MCC ON DEMAND LABORS SUPPLY L.L.C</b></p>
                 <hr style="border:none; border-top:1px solid #e6e6e6; margin:15px 0;">
                <p style="text-align:center;">© 2024 MCC ON DEMAND LABORS SUPPLY L.L.C.
                Developed by <b>Mr. Shajahan Tk</b></p>
            </div>
        """

        bg_path = get_background_path()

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
                 <b>• All invoices for <span style="text-decoration:underline;">first slot payment</span> must be submitted by <b>{FIRST_SLOT_DEADLINE}</b>.<br>
                    • Invoices after this deadline will not be accepted for the first slot.<br>
                    • Email <span style="font-weight:700;">submissions</span> are not allowed by mail. If urgent, send a <span style="text-decoration:underline;">single PDF with invoice + timesheet</span>.<br><br>
                    • Kindly bring your stamp and voucher reciept.<br>
                    • Payments will be issued <span style="text-decoration:underline;">by cheque</span></b>
                </div>  
            </div>
        </div>
        """

        html = f"""
        <html>
        <body style="font-family: Arial, sans-serif; line-height:1.6; color:#222; margin:0; padding:0;">
            {greeting_html}
            <div style="max-width:680px; margin:0 auto; padding:0;">
                {f'''
                <div style="margin:0; padding:0; line-height:0;">
                    <img src="cid:bg_mcc" alt="MCC GROUP" style="width:100%; max-width:680px; height:auto; display:block;"/>
                </div>
                ''' if bg_path else ''}
                {announcement_html}
                {terms_html}
                <div style="text-align:center; margin:16px 0;">
                    <img src="cid:logo_mcc" alt="MCC GROUP" style="max-width:220px; height:auto;" />
                    <!-- NEW: small gap then call.png under the logo -->
                    <div style="margin-top:12px;">
                        <img src="cid:call_img" alt="Call" style="max-width:180px; height:auto;" />
                    </div>
                </div>
                <div style="padding:0 24px 24px 24px;">
                    {regards_html}
                    {footer_html}
                </div>
            </div>
        </body>
        </html>
        """
        alt.attach(MIMEText(html, "html"))

        attach_logo_inline(msg)
        attach_background_inline(msg, bg_path)
        # NEW: attach call.png
        attach_call_inline(msg)

        if not file_path or not os.path.exists(file_path):
            return "❌ File not found"
        attach_pdf(msg, file_path)

        # === SEND VIA MICROSOFT 365 (host changed only) ===
        with smtplib.SMTP("smtp.office365.com", 587) as server:
            server.starttls()
            server.login(SENDER_EMAIL, APP_PASSWORD)
            server.send_message(msg)

        return "✅ Sent"
    except Exception as e:
        return f"❌ Error: {e}"

# === Main loop ===
for _, row in df.iterrows():
    client_name = str(row.get("Client Name", "")).strip()
    email = str(row.get("Email", "")).strip()
    filename = str(row.get("File Name", "")).strip()

    # ----------------------- CHANGED BLOCK START -----------------------
    # Try to resolve by starting code (e.g., S00055...) first.
    start_code = extract_start_code(filename)
    resolved_path = None
    if start_code:
        resolved_path = find_file_by_start_code(start_code)

    # Fallback to original exact/loose name resolution
    if not resolved_path:
        resolved_path = find_file(filename)
    # ----------------------- CHANGED BLOCK END -------------------------

    status = send_email(
        to_email=email,
        subject="Monthly Timesheet",
        file_path=resolved_path
    )

    note = status if status.startswith("❌") else f"{status} (attached: {os.path.basename(resolved_path)})"
    print(f"{client_name} -> {email} -> {note}")
    log_data.append([client_name, email, filename, resolved_path or "", status])

log_df = pd.DataFrame(log_data, columns=["Client Name", "Email", "File Name (from sheet)", "Resolved Path", "Status"])
log_filename = f"send_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
log_df.to_excel(log_filename, index=False)

print(f"✅ All mails processed. Log saved as {log_filename}")
