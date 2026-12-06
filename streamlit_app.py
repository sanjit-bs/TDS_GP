import base64
from datetime import date, datetime
from io import BytesIO
import fitz  # PyMuPDF (for rendering PDF cheque scans inside the generated invoice)
import gspread
from google.oauth2.service_account import Credentials
from num2words import num2words
import pandas as pd
from PIL import Image
import requests
import streamlit as st
from weasyprint import HTML

# ======================================================
# Page & Google Configuration
# ======================================================
st.set_page_config(page_title="GIRRAJ PACKAGING", layout="wide")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

# Paste the Web App URL from your standalone TDS Google Apps Script deployment
WEB_APP_URL = "https://script.google.com/macros/s/AKfycbyOhnkbEa7JHQk49LAH1xg4PXMzeMVwPDfesMbOxeOvsDjcOjL7dEXYBGRymn-Sx6MKkQ/exec"
SPREADSHEET_ID = "1PCJ3BWAj6Wz1N-55XpuWltvfvYd7KD1q194D3N7MzIg"
WORKSHEET_NAME = "Tds_file"

COLUMNS = [
    "Financial Year",
    "Month",
    "Payment Date",
    "Cheque No",
    "Bill Amount",
    "TDS",
    "Net Amount",
    "Payee",
    "Category",
    "Remark",
    "Invoice No",
    "Cheque Image",
    "Invoice PDF",
    "Signed Paid Invoice"
]

# ======================================================
# Payee Master Details & Bill To
# ======================================================
PAYEE_DETAILS = {
    "PILU MRIDHA": {
        "address_header": "Pillu Mridha<br>Girraj Packaging, Moina Godi<br>Kolkata -700125",
        "pan": "ALUPS2276D",
        "bank_acc": "06210110134337",
        "ifsc_branch": "UCBA0000621 & Rishra",
        "theme_color": "#B3E5FC"
    },
    "TOTAN SARKAR": {
        "address_header": "Totan Sarkar<br>Dharmpur, Ballavpur, Gaighata,<br>North 24 Parganas, West Bengal 743245",
        "pan": "BPPPS1234E",
        "bank_acc": "06210110199999",
        "ifsc_branch": "UCBA0000621 & Rishra",
        "theme_color": "#C8E6C9"
    },
    "DEBABRATA BISWAS": {
        "address_header": "Debabrata Biswas<br>Girraj Packaging, Moina Godi<br>Kolkata -700125",
        "pan": "CQWPB5678F",
        "bank_acc": "06210110188888",
        "ifsc_branch": "UCBA0000621 & Rishra",
        "theme_color": "#D6A2AD"
    }
}

BILL_TO = """
Girraj Packaging<br>
MAYNAGODI NOAPARA BARASAT<br>
KOLKATA-700125<br>
WEST BENGAL
"""

# ======================================================
# Google Sheets Connector
# ======================================================
@st.cache_resource
def connect_sheet():
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"],
        scopes=SCOPES
    )
    client = gspread.authorize(creds)
    return client.open_by_key(SPREADSHEET_ID).worksheet(WORKSHEET_NAME)

sheet = connect_sheet()

# ======================================================
# Helper Functions
# ======================================================
def get_financial_year(payment_date):
    year = payment_date.year
    if payment_date.month >= 4:
        return f"{year}-{year + 1}"
    return f"{year - 1}-{year}"

def get_initials(name):
    return "".join([w[0] for w in name.split() if w]).upper()

def format_fy(fy_string):
    parts = str(fy_string).split('-')
    return f"{parts[0][-2:]}-{parts[1][-2:]}" if len(parts) == 2 else fy_string

def get_next_invoice_sequence(df_existing, payee_upper):
    if df_existing.empty or "Payee" not in df_existing.columns:
        return "01"
    payee_rows = df_existing[df_existing["Payee"].astype(str).str.strip().str.upper() == payee_upper]
    next_seq = len(payee_rows) + 1
    return f"{next_seq:02d}"

def convert_amount_to_words(amount):
    words = num2words(int(round(amount)), lang='en_IN').title().replace(',', '')
    return f"{words} Only"

def compress_file_for_upload(file_bytes, mime_type, max_dim=1400, quality=80):
    """Compresses image uploads to lightweight JPEG; leaves PDFs intact."""
    if "pdf" in mime_type.lower():
        return file_bytes, "application/pdf", ".pdf"
    try:
        img = Image.open(BytesIO(file_bytes))
        if img.mode in ("RGBA", "P"):
            img = img.convert("RGB")
        img.thumbnail((max_dim, max_dim))
        out = BytesIO()
        img.save(out, format="JPEG", quality=quality, optimize=True)
        return out.getvalue(), "image/jpeg", ".jpg"
    except Exception:
        return file_bytes, mime_type, ".png"

def get_cheque_preview_base64(file_bytes, mime_type):
    """Converts either an image or the first page of a PDF into a JPEG Base64 data URI for the invoice."""
    try:
        if "pdf" in mime_type.lower():
            doc = fitz.open(stream=file_bytes, filetype="pdf")
            if len(doc) > 0:
                pix = doc[0].get_pixmap(dpi=150)
                img = Image.open(BytesIO(pix.tobytes("png"))).convert("RGB")
                img.thumbnail((1200, 1200))
                out = BytesIO()
                img.save(out, format="JPEG", quality=80)
                b64 = base64.b64encode(out.getvalue()).decode("utf-8")
                return f"data:image/jpeg;base64,{b64}"
        else:
            b64 = base64.b64encode(file_bytes).decode("utf-8")
            return f"data:{mime_type};base64,{b64}"
    except Exception:
        pass
    return ""

def generate_tds_invoice_pdf_from_row(row_dict, cheque_bytes, cheque_mime):
    """Generates the Landscape A4 PDF invoice from an existing sheet row + uploaded cheque file."""
    payee_upper = str(row_dict["Payee"]).strip().upper()
    inv_number = str(row_dict["Invoice No"]).strip()
    
    pay_dt = row_dict["Payment Date"]
    if isinstance(pay_dt, str):
        try:
            pay_dt = datetime.strptime(pay_dt.strip(), "%d/%m/%Y")
        except ValueError:
            pay_dt = datetime.today()
    elif pd.isna(pay_dt):
        pay_dt = datetime.today()

    inv_date_str = pay_dt.strftime('%d.%m.%Y')
    year_str = pay_dt.strftime('%Y')
    month_str = str(row_dict["Month"]).strip().capitalize()
    seq_part = inv_number.split("/")[2] if len(inv_number.split("/")) >= 3 else "01"

    cheque_data_uri = get_cheque_preview_base64(cheque_bytes, cheque_mime)
    if cheque_data_uri:
        cheque_html = f'<img src="{cheque_data_uri}" class="cheque-img" alt="Cheque Copy"/>'
    else:
        cheque_html = '<div class="no-cheque-box">No Cheque Image Preview Available</div>'

    amount = float(row_dict["Bill Amount"])
    amount_str = f"{amount:,.2f}"
    amount_words = convert_amount_to_words(amount)
    category = str(row_dict["Category"]).strip().capitalize()
    description = f"{category} fees"

    tds = float(row_dict["TDS"])
    tds_str = f"{tds:,.2f}"

    net_amount = float(row_dict["Net Amount"])
    net_amount_str = f"{net_amount:,.2f}"
    net_amount_words = convert_amount_to_words(net_amount)

    cheque_no_str = str(row_dict["Cheque No"]).strip()
    details = PAYEE_DETAILS.get(payee_upper, PAYEE_DETAILS["PILU MRIDHA"])
    theme_color = details.get("theme_color", "#B3E5FC")

    html_content = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="utf-8">
        <style>
            @page {{
                size: A4 landscape;
                margin: 8mm;
            }}
            body {{ font-family: 'Georgia', serif; margin: 0; padding: 0; color: #000; }}
            .left-column {{ width: 49%; float: left; padding-right: 1%; border-right: 1px dashed #888; box-sizing: border-box; }}
            .right-column {{ width: 49%; float: right; padding-left: 1%; box-sizing: border-box; text-align: center; }}
            .header-box {{ background-color: {theme_color}; color: black; padding: 10px 14px; display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px; }}
            .header-box h1 {{ font-size: 26px; font-family: 'Times New Roman', Times, serif; margin: 0; }}
            .header-box .payee-address {{ text-align: right; font-size: 14px; line-height: 1.3; font-family: Arial, sans-serif; }}
            table {{ width: 100%; border-collapse: collapse; margin-bottom: 6px; font-family: Arial, sans-serif; font-size: 10px; }}
            td, th {{ border: 1px solid #000; padding: 4px 5px; }}
            .info-table td {{ width: 50%; vertical-align: top; padding: 0; }}
            .inner-left {{ padding: 5px; line-height: 1.3; }}
            .inner-right table {{ width: 100%; height: 100%; margin: 0; border: none; }}
            .inner-right td {{ border-top: none; border-right: none; border-left: none; padding: 4px 8px; }}
            .inner-right tr:last-child td {{ border-bottom: none; }}
            .label-bold {{ font-weight: bold; width: 40%; }}
            .items-table th {{ border-top: 2px solid #000; border-bottom: 2px solid #000; text-align: center; }}
            .items-table td {{ text-align: center; border-left: none; border-right: none; padding: 8px 6px; }}
            .items-table .desc-col {{ text-align: left; }}
            .totals-row {{ display: flex; justify-content: flex-end; font-weight: bold; font-size: 11px; font-family: Arial, sans-serif; padding: 6px 0; border-top: 2px solid #000; margin-bottom: 2px; }}
            .pre-tds-text {{ font-family: Arial, sans-serif; font-size: 10px; font-weight: bold; line-height: 1.3; margin-bottom: 4px; }}
            .footer-text {{ font-family: Arial, sans-serif; font-size: 10px; font-weight: bold; line-height: 1.3; margin-bottom: 8px; }}
            .divider {{ border-top: 1px solid #000; margin: 4px 0 5px 0; }}
            .bottom-banner {{ background-color: {theme_color}; color: black; padding: 6px 10px; margin-top: 10px; position: relative; height: 30px; }}
            .sig-box {{ background-color: white; width: 200px; height: 35px; position: absolute; right: 15px; bottom: 20px; border: 1px solid #000; }}
            .sig-text {{ position: absolute; right: 10px; bottom: 2px; font-family: Arial, sans-serif; font-size: 9px; }}
            .comp-gen {{ text-align: center; font-family: Arial, sans-serif; font-size: 9px; margin-top: 8px; }}
            .cheque-title {{ font-family: Arial, sans-serif; font-size: 14px; font-weight: bold; margin: 10px 0 15px 0; text-decoration: underline; }}
            .cheque-img {{ max-width: 95%; max-height: 460px; border: 1px solid #333; padding: 4px; background-color: #fff; box-shadow: 2px 2px 5px rgba(0,0,0,0.2); }}
            .no-cheque-box {{ margin-top: 100px; padding: 50px; border: 2px dashed #aaa; color: #777; font-family: Arial, sans-serif; font-size: 14px; }}
        </style>
    </head>
    <body>
        <div class="left-column">
            <div class="header-box">
                <h1>Invoice</h1>
                <div class="payee-address">{details['address_header']}</div>
            </div>
            <table class="info-table">
                <tr>
                    <td>
                        <div class="inner-left">
                            <strong>Bill To</strong><br>{BILL_TO}
                        </div>
                    </td>
                    <td style="border-left: 1px solid #000;">
                        <table class="inner-right">
                            <tr>
                                <td class="label-bold">Invoice No.:</td>
                                <td style="font-weight: bold;">{inv_number}</td>
                            </tr>
                            <tr>
                                <td class="label-bold">Invoice Date:</td>
                                <td style="font-weight: bold;">{inv_date_str}</td>
                            </tr>
                            <tr><td colspan="2" style="height: 100%;"></td></tr>
                        </table>
                    </td>
                </tr>
            </table>
            <table class="items-table">
                <tr>
                    <th style="width: 15%;">SL No.</th>
                    <th class="desc-col" style="width: 60%;">Description</th>
                    <th style="width: 25%; text-align: left; padding-left: 15px;">Amount</th>
                </tr>
                <tr style="background-color: #f2f2f2;">
                    <td>1</td>
                    <td class="desc-col">{description}</td>
                    <td style="text-align: left; padding-left: 10px;">₹ &nbsp;&nbsp; {amount_str}</td>
                </tr>
            </table>
            <div class="totals-row" style="border-top: none;">
                Invoice Amount &nbsp;&nbsp;&nbsp;&nbsp; ₹ <span style="margin-left: 15px;">{amount_str}</span>
            </div>
            <div class="pre-tds-text">
                Amount In Words: {amount_words}<br>
                <div class="divider"></div>
                <span style="font-weight: normal;">After 1% one percent TDS deduction</span>
            </div>
            <table class="items-table">
                <tr>
                    <th style="width: 25%;">Cheque No</th>
                    <th style="width: 25%;">Bill Amount</th>
                    <th style="width: 25%;">TDS</th>
                    <th style="width: 25%;">Net Amount</th>
                </tr>
                <tr style="background-color: #f2f2f2;">
                    <td>{cheque_no_str}</td>
                    <td>₹ {amount_str}</td>
                    <td>₹ {tds_str}</td>
                    <td>₹ {net_amount_str}</td>
                </tr>
            </table>
            <div class="totals-row">
                Amount after TDS deduction &nbsp;&nbsp;&nbsp;&nbsp; ₹ <span style="margin-left: 15px;">{net_amount_str}</span>
            </div>
            <div class="footer-text">
                Amount In Words: {net_amount_words}<br>
                <div class="divider"></div>
                Pan No: {details['pan']}<br>
                <span style="text-decoration: underline;">Bank Details:</span><br>
                Account No. {details['bank_acc']}<br>
                IFSC Code & Branch: {details['ifsc_branch']}
            </div>
            <div class="bottom-banner">
                <div class="sig-box"></div>
                <div class="sig-text">Authorised Signatory</div>
            </div>
            <div class="comp-gen">This is a Computer Generated Invoice</div>
        </div>
        <div class="right-column">
            <div class="cheque-title">Attached Cheque Copy</div>
            {cheque_html}
        </div>
    </body>
    </html>
    """

    pdf_bytes = HTML(string=html_content).write_pdf()
    pdf_filename = f"{payee_upper}_{month_str}_{year_str}_{seq_part}.pdf"
    return pdf_filename, pdf_bytes


def upload_tds_files_to_drive(comp_cheque_bytes, cheque_filename, comp_cheque_mime, pdf_bytes, pdf_filename, payee_name, invoice_no):
    payload = {
        "action": "upload_tds_cheque_and_invoice",
        "payee": payee_name.strip(),
        "invoiceNo": invoice_no.strip(),
        "chequeFileName": cheque_filename,
        "chequeMimeType": comp_cheque_mime,
        "chequeFileData": base64.b64encode(comp_cheque_bytes).decode("utf-8"),
        "pdfFileName": pdf_filename,
        "pdfFileData": base64.b64encode(pdf_bytes).decode("utf-8")
    }
    try:
        response = requests.post(WEB_APP_URL, json=payload, timeout=60)
        if response.status_code != 200:
            st.error(f"HTTP Error {response.status_code}: {response.text[:300]}")
            return None, None
        try:
            res_json = response.json()
        except Exception:
            st.error(
                "Apps Script returned HTML instead of JSON. Ensure 'Who has access' is set to 'Anyone' "
                "and WEB_APP_URL matches your latest deployment."
            )
            return None, None

        if res_json.get("status") == "success":
            return res_json.get("chequeLink", ""), res_json.get("pdfLink", "")
        st.error(f"Apps Script Error: {res_json.get('message', 'Unknown error')}")
    except Exception as e:
        st.error(f"Upload failed: {e}")
    return None, None


def upload_signed_invoice_to_drive(file_bytes, file_name, mime_type, payee_name, invoice_no):
    comp_bytes, comp_mime, new_ext = compress_file_for_upload(file_bytes, mime_type)
    clean_base = file_name.rsplit(".", 1)[0]
    final_name = f"{clean_base}{new_ext}"

    payload = {
        "action": "upload_tds_signed_invoice",
        "payee": payee_name.strip(),
        "invoiceNo": invoice_no.strip(),
        "fileName": final_name,
        "mimeType": comp_mime,
        "fileData": base64.b64encode(comp_bytes).decode("utf-8")
    }
    try:
        response = requests.post(WEB_APP_URL, json=payload, timeout=60)
        if response.status_code != 200:
            st.error(f"HTTP Error {response.status_code}: {response.text[:300]}")
            return None
        try:
            res_json = response.json()
        except Exception:
            st.error(
                "Apps Script returned HTML instead of JSON. Ensure 'Who has access' is set to 'Anyone' "
                "and WEB_APP_URL matches your latest deployment."
            )
            return None

        if res_json.get("status") == "success":
            return res_json.get("signedLink", "")
        st.error(f"Apps Script Error: {res_json.get('message', 'Unknown error')}")
    except Exception as e:
        st.error(f"Upload failed: {e}")
    return None


def load_data():
    records = sheet.get_all_records()

    if not records:
        return pd.DataFrame(columns=COLUMNS)

    df = pd.DataFrame(records)
    df.columns = df.columns.str.strip()

    for col in COLUMNS:
        if col not in df.columns:
            df[col] = ""

    df = df[COLUMNS]

    df["Payment Date"] = pd.to_datetime(
        df["Payment Date"],
        format="%d/%m/%Y",
        errors="coerce"
    )

    df["Bill Amount"] = pd.to_numeric(df["Bill Amount"], errors="coerce").fillna(0)
    df["TDS"] = pd.to_numeric(df["TDS"], errors="coerce").fillna(0)
    df["Net Amount"] = pd.to_numeric(df["Net Amount"], errors="coerce").fillna(0)

    text_cols = [
        "Financial Year", "Month", "Payee", "Category", "Remark",
        "Cheque No", "Invoice No", "Cheque Image", "Invoice PDF", "Signed Paid Invoice"
    ]
    for col in text_cols:
        df[col] = df[col].astype(str).str.strip()

    return df


df = load_data()

# ======================================================
# Session State Initialization
# ======================================================
if "status_banner" not in st.session_state:
    st.session_state.status_banner = None
if "last_generated_pdf" not in st.session_state:
    st.session_state.last_generated_pdf = None
if "form_key" not in st.session_state:
    st.session_state.form_key = 0
if "active_cheque_row" not in st.session_state:
    st.session_state.active_cheque_row = None
if "active_signed_row" not in st.session_state:
    st.session_state.active_signed_row = None


st.title("GIRRAJ PACKAGING")
st.subheader("Database and Dashboard")

if st.session_state.status_banner:
    st.success(st.session_state.status_banner)
    st.session_state.status_banner = None

if st.session_state.last_generated_pdf is not None:
    pdf_info = st.session_state.last_generated_pdf
    st.download_button(
        label=f"⬇️ Download Generated Invoice ({pdf_info['filename']})",
        data=pdf_info["bytes"],
        file_name=pdf_info["filename"],
        mime="application/pdf",
        type="primary"
    )
    st.session_state.last_generated_pdf = None


payee_list = [
    "PILU MRIDHA",
    "TOTAN SARKAR",
    "DEBABRATA BISWAS"
]

category_list = [
    "LABOURE",
    "CARRIAGE"
]

# ======================================================
# STAGE 1: SIMPLE NEW PAYMENT ENTRY
# ======================================================
st.subheader("1️⃣ New Payment Entry (TDS)")

key_suffix = st.session_state.form_key

col_date, col_month, col_fy = st.columns(3)

with col_date:
    payment_date = st.date_input(
        "Payment Date *",
        value=date.today(),
        format="DD/MM/YYYY",
        key=f"payment_date_{key_suffix}"
    )

month = payment_date.strftime("%B")
financial_year = get_financial_year(payment_date)

with col_month:
    st.text_input("Month", value=month, disabled=True)

with col_fy:
    st.text_input("Financial Year", value=financial_year, disabled=True)

col_bill, col_tds, col_net = st.columns(3)

with col_bill:
    bill_amount = st.number_input(
        "Bill Amount *",
        min_value=0.0,
        value=0.0,
        step=100.0,
        format="%.2f",
        key=f"bill_{key_suffix}"
    )

tds_amount = round(bill_amount * 0.01, 2)
net_amount = round(bill_amount - tds_amount, 2)

with col_tds:
    st.number_input("TDS Amount (1%)", value=tds_amount, disabled=True, format="%.2f")

with col_net:
    st.number_input("Net Amount", value=net_amount, disabled=True, format="%.2f")

col1, col2, col3 = st.columns(3)

with col1:
    payee = st.selectbox("Select Payee *", [""] + payee_list, key=f"payee_{key_suffix}")

with col2:
    cheque_no = st.text_input("Cheque No. *", key=f"cheque_{key_suffix}")

with col3:
    category = st.selectbox("Category *", [""] + category_list, key=f"category_{key_suffix}")

remark = st.text_area("Remark", key=f"remark_{key_suffix}")

if st.button("Submit Payment", type="primary"):
    if payee == "":
        st.warning("Please select a payee.")
    elif cheque_no.strip() == "":
        st.warning("Please enter cheque number.")
    elif bill_amount <= 0:
        st.warning("Please enter bill amount greater than 0.")
    elif category == "":
        st.warning("Please select category.")
    else:
        payee_upper = payee.strip().upper()
        initials = get_initials(payee_upper)
        fy_short = format_fy(financial_year)
        seq_num = get_next_invoice_sequence(df, payee_upper)
        inv_number = f"{initials}/{fy_short}/{seq_num}/{month.capitalize()}{payment_date.strftime('%Y')}"

        sheet.append_row([
            financial_year,
            month,
            payment_date.strftime("%d/%m/%Y"),
            cheque_no.strip(),
            float(bill_amount),
            float(tds_amount),
            float(net_amount),
            payee,
            category,
            remark.strip(),
            inv_number,
            "",  # Cheque Image (Pending Stage 2)
            "",  # Invoice PDF (Pending Stage 2)
            ""   # Signed Paid Invoice (Pending Stage 3)
        ])

        st.session_state.status_banner = f"✅ Entry saved ({inv_number})! Moved to 'Cheque Image Entry' section below."
        st.session_state.form_key += 1
        st.rerun()

st.divider()

# ======================================================
# STAGE 2: CHEQUE IMAGE ENTRY QUEUE -> GENERATES INVOICE
# ======================================================
pending_cheque_df = df[
    (df["Invoice No"].astype(str).str.strip() != "") &
    (df["Cheque Image"].astype(str).str.strip() == "")
].copy()

st.subheader(f"2️⃣ Cheque Image Entry ({len(pending_cheque_df)} Pending)")

if pending_cheque_df.empty:
    st.info("No entries waiting for Cheque Image upload.")
else:
    for idx, row in pending_cheque_df.iloc[::-1].iterrows():
        dt_str = row["Payment Date"].strftime("%d/%m/%Y") if pd.notna(row["Payment Date"]) else ""
        with st.container(border=True):
            c_info, c_btn = st.columns([4, 1.3])
            with c_info:
                st.markdown(
                    f"**{row['Invoice No']}** — **{row['Payee']}** | "
                    f"Cheque No: `{row['Cheque No']}` | Net: `₹{row['Net Amount']:,.2f}` | Date: `{dt_str}`"
                )
            with c_btn:
                if st.button("📸 Cheque Image Entry", key=f"open_chq_{row['Invoice No']}_{idx}", type="primary", use_container_width=True):
                    st.session_state.active_cheque_row = row.to_dict()
                    st.session_state.active_signed_row = None
                    st.rerun()

# Dialog for Stage 2: Upload Cheque Image/PDF & Generate Invoice PDF
if st.session_state.active_cheque_row is not None:
    chq_row = st.session_state.active_cheque_row

    @st.dialog("📸 Cheque Image Entry & Invoice Generation")
    def cheque_entry_dialog():
        st.info(
            f"**Invoice No:** `{chq_row['Invoice No']}` | **Payee:** `{chq_row['Payee']}` | "
            f"**Cheque No:** `{chq_row['Cheque No']}` | **Net:** `₹{chq_row['Net Amount']:,.2f}`"
        )

        src_choice = st.radio(
            "Select Source",
            ["📁 Upload Cheque (Image or PDF)", "📷 Capture with Camera"],
            horizontal=True
        )

        uploaded_chq = None
        if src_choice == "📷 Capture with Camera":
            uploaded_chq = st.camera_input("Capture Cheque Photo")
        else:
            uploaded_chq = st.file_uploader(
                "Upload Cheque Image or PDF",
                type=["png", "jpg", "jpeg", "pdf"]
            )

        b1, b2 = st.columns(2)
        with b1:
            if st.button("✅ Upload & Generate Invoice", type="primary", use_container_width=True):
                if uploaded_chq is None:
                    st.warning("Please upload or capture the cheque image/PDF first.")
                else:
                    with st.spinner("Uploading Cheque, Generating Landscape PDF & Moving to Signed Invoice Entry..."):
                        raw_bytes = uploaded_chq.getvalue()
                        raw_mime = getattr(uploaded_chq, "type", "image/png") or "image/png"

                        comp_bytes, comp_mime, chq_ext = compress_file_for_upload(raw_bytes, raw_mime)
                        clean_chq = str(chq_row["Cheque No"]).replace("/", "_")
                        chq_filename = f"Cheque_{clean_chq}_{chq_row['Payee'].replace(' ', '_')}{chq_ext}"

                        pdf_filename, pdf_bytes = generate_tds_invoice_pdf_from_row(
                            chq_row,
                            comp_bytes,
                            comp_mime
                        )

                        cheque_link, pdf_link = upload_tds_files_to_drive(
                            comp_bytes,
                            chq_filename,
                            comp_mime,
                            pdf_bytes,
                            pdf_filename,
                            chq_row["Payee"],
                            chq_row["Invoice No"]
                        )

                        if cheque_link and pdf_link:
                            st.session_state.last_generated_pdf = {
                                "filename": pdf_filename,
                                "bytes": pdf_bytes
                            }
                            st.session_state.status_banner = (
                                f"✅ Cheque uploaded & Invoice PDF generated for {chq_row['Invoice No']}! "
                                "Moved to 'Signed Invoice Entry' section."
                            )
                            st.session_state.active_cheque_row = None
                            st.rerun()

        with b2:
            if st.button("❌ Cancel", use_container_width=True):
                st.session_state.active_cheque_row = None
                st.rerun()

    cheque_entry_dialog()

st.divider()

# ======================================================
# STAGE 3: SIGNED PAID INVOICE ENTRY QUEUE (VANISHES ON UPLOAD)
# ======================================================
pending_signed_df = df[
    (df["Invoice No"].astype(str).str.strip() != "") &
    (df["Invoice PDF"].astype(str).str.strip() != "") &
    (df["Signed Paid Invoice"].astype(str).str.strip() == "")
].copy()

st.subheader(f"3️⃣ Signed Invoice Entry ({len(pending_signed_df)} Pending)")

if pending_signed_df.empty:
    st.info("No invoices waiting for Signed Paid Invoice upload.")
else:
    for idx, row in pending_signed_df.iloc[::-1].iterrows():
        dt_str = row["Payment Date"].strftime("%d/%m/%Y") if pd.notna(row["Payment Date"]) else ""
        with st.container(border=True):
            c_info, c_pdf, c_btn = st.columns([3.5, 1, 1.3])
            with c_info:
                st.markdown(
                    f"**{row['Invoice No']}** — **{row['Payee']}** | "
                    f"Cheque No: `{row['Cheque No']}` | Net: `₹{row['Net Amount']:,.2f}` | Date: `{dt_str}`"
                )
            with c_pdf:
                st.link_button("📄 Print PDF", row["Invoice PDF"], use_container_width=True)
            with c_btn:
                if st.button("✍️ Sign Invoice Entry", key=f"open_sign_{row['Invoice No']}_{idx}", type="primary", use_container_width=True):
                    st.session_state.active_signed_row = row.to_dict()
                    st.session_state.active_cheque_row = None
                    st.rerun()

# Dialog for Stage 3: Upload Signed Paid Invoice Image/PDF -> Vanishes from List
if st.session_state.active_signed_row is not None:
    sign_row = st.session_state.active_signed_row

    @st.dialog("✍️ Sign Invoice Entry (Upload Signed Copy)")
    def sign_invoice_dialog():
        st.info(
            f"**Invoice No:** `{sign_row['Invoice No']}` | **Payee:** `{sign_row['Payee']}` | "
            f"**Cheque No:** `{sign_row['Cheque No']}` | **Net:** `₹{sign_row['Net Amount']:,.2f}`"
        )

        src_choice = st.radio(
            "Select Source",
            ["📁 Upload Signed Scan (Image or PDF)", "📷 Capture with Camera"],
            horizontal=True
        )

        uploaded_sign = None
        if src_choice == "📷 Capture with Camera":
            uploaded_sign = st.camera_input("Capture Signed Paid Invoice")
        else:
            uploaded_sign = st.file_uploader(
                "Upload Signed Paid Invoice (PNG, JPG, JPEG, PDF)",
                type=["png", "jpg", "jpeg", "pdf"]
            )

        b1, b2 = st.columns(2)
        with b1:
            if st.button("✅ Upload Signed Copy", type="primary", use_container_width=True):
                if uploaded_sign is None:
                    st.warning("Please upload or capture the signed invoice image/PDF first.")
                else:
                    with st.spinner("Uploading Signed Paid Invoice & Completing Record..."):
                        file_bytes = uploaded_sign.getvalue()
                        clean_inv = str(sign_row["Invoice No"]).replace("/", "_")
                        ext = (
                            uploaded_sign.name.split(".")[-1]
                            if hasattr(uploaded_sign, "name") and "." in uploaded_sign.name
                            else "png"
                        )
                        signed_filename = f"Signed_{clean_inv}_{sign_row['Payee'].replace(' ', '_')}.{ext}"
                        mime_type = getattr(uploaded_sign, "type", "application/pdf") or "application/pdf"

                        signed_link = upload_signed_invoice_to_drive(
                            file_bytes,
                            signed_filename,
                            mime_type,
                            sign_row["Payee"],
                            sign_row["Invoice No"]
                        )

                        if signed_link:
                            st.session_state.status_banner = (
                                f"✅ Signed Paid Invoice uploaded for {sign_row['Invoice No']} and removed from pending list!"
                            )
                            st.session_state.active_signed_row = None
                            st.rerun()

        with b2:
            if st.button("❌ Cancel", use_container_width=True):
                st.session_state.active_signed_row = None
                st.rerun()

    sign_invoice_dialog()

st.divider()

# ======================================================
# 4. FILTER & DASHBOARD SUMMARY
# ======================================================
st.subheader("Filter Payments")

available_years = ["All"] + sorted(
    df["Financial Year"].dropna().astype(str).str.strip().unique().tolist()
)

available_months = ["All"] + sorted(
    df["Month"].dropna().astype(str).str.strip().unique().tolist()
)

available_payees = ["All"] + sorted(
    df["Payee"].dropna().astype(str).str.strip().unique().tolist()
)

available_categories = ["All"] + sorted(
    df["Category"].dropna().astype(str).str.strip().unique().tolist()
)

col9, col10, col11, col12 = st.columns(4)

with col9:
    selected_year = st.selectbox("Financial Year", available_years)

with col10:
    selected_month = st.selectbox("Month", available_months)

with col11:
    selected_payee = st.selectbox("Payee", available_payees)

with col12:
    selected_category = st.selectbox("Category", available_categories)


filtered_df = df.copy()

if selected_year != "All":
    filtered_df = filtered_df[filtered_df["Financial Year"] == selected_year]

if selected_month != "All":
    filtered_df = filtered_df[filtered_df["Month"] == selected_month]

if selected_payee != "All":
    filtered_df = filtered_df[filtered_df["Payee"] == selected_payee]

if selected_category != "All":
    filtered_df = filtered_df[filtered_df["Category"] == selected_category]


st.subheader("Summary")

total_bill_amount = filtered_df["Bill Amount"].sum()
total_tds = filtered_df["TDS"].sum()
total_net_amount = filtered_df["Net Amount"].sum()
total_transactions = len(filtered_df)

col13, col14, col15, col16 = st.columns(4)

with col13:
    st.metric("Total Bill Amount", f"₹{total_bill_amount:,.2f}")

with col14:
    st.metric("Total TDS", f"₹{total_tds:,.2f}")

with col15:
    st.metric("Total Net Amount", f"₹{total_net_amount:,.2f}")

with col16:
    st.metric("Total Transactions", total_transactions)


st.subheader("Payee-wise Total")

if not filtered_df.empty:
    payee_summary = (
        filtered_df.groupby("Payee", as_index=False)[
            ["Bill Amount", "TDS", "Net Amount"]
        ]
        .sum()
        .sort_values("Net Amount", ascending=False)
    )
    st.dataframe(payee_summary, use_container_width=True)
else:
    st.info("No data found for selected filter.")


st.subheader("Category-wise Total")

if not filtered_df.empty:
    category_summary = (
        filtered_df.groupby("Category", as_index=False)[
            ["Bill Amount", "TDS", "Net Amount"]
        ]
        .sum()
        .sort_values("Net Amount", ascending=False)
    )
    st.dataframe(category_summary, use_container_width=True)


st.subheader("Transaction Records")

display_df = filtered_df.copy()

if not display_df.empty:
    display_df["Payment Date"] = display_df["Payment Date"].dt.strftime("%d/%m/%Y")

st.dataframe(
    display_df,
    column_config={
        "Cheque Image": st.column_config.LinkColumn(
            "Cheque Image",
            display_text="🖼️ View Cheque"
        ),
        "Invoice PDF": st.column_config.LinkColumn(
            "Invoice PDF",
            display_text="📄 View Invoice PDF"
        ),
        "Signed Paid Invoice": st.column_config.LinkColumn(
            "Signed Paid Invoice",
            display_text="✍️ View Signed Invoice"
        )
    },
    use_container_width=True
)


def convert_to_excel(dataframe):
    output = BytesIO()
    excel_df = dataframe.copy()

    if not excel_df.empty:
        excel_df["Payment Date"] = excel_df["Payment Date"].dt.strftime("%d/%m/%Y")

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        excel_df.to_excel(writer, index=False, sheet_name="Payments")

    return output.getvalue()


excel_file = convert_to_excel(filtered_df)

st.download_button(
    label="Download Filtered Excel",
    data=excel_file,
    file_name="Payment_Report.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
