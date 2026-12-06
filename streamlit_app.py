import base64
from datetime import date
from io import BytesIO
import re
import gspread
from google.oauth2.service_account import Credentials
from num2words import num2words
import pandas as pd
import requests
import streamlit as st
from weasyprint import HTML

st.set_page_config(page_title="GIRRAJ PACKAGING", layout="wide")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

# Paste your deployed TDS Apps Script Web App URL here
WEB_APP_URL = "https://script.google.com/macros/s/AKfycbzLt-UvqQ6h3ObO_OkXzob92lWfZ4VnkjN5zhcbl6zxGKCgzy_8i8HI23gCGz_IXadZjA/exec"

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
    "Cheque Copy Link",
    "Invoice No",
    "Invoice PDF Link",
    "Signed Invoice Link"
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
# Invoice Numbering & Landscape A4 PDF Builder
# ======================================================
def get_financial_year(payment_date):
    year = payment_date.year
    if payment_date.month >= 4:
        return f"{year}-{year + 1}"
    return f"{year - 1}-{year}"

def get_initials(name):
    return "".join([w[0] for w in name.split() if w]).upper()

def format_fy(fy_string):
    parts = str(fy_string).split("-")
    return f"{parts[0][-2:]}-{parts[1][-2:]}" if len(parts) == 2 else fy_string

def convert_amount_to_words(amount):
    words = num2words(int(round(amount)), lang="en_IN").title().replace(",", "")
    return f"{words} Only"

def get_next_sequence_for_payee(df_records, payee_upper):
    if df_records.empty or "Invoice No" not in df_records.columns:
        return "01"
    existing = df_records[
        (df_records["Payee"].astype(str).str.strip().str.upper() == payee_upper)
        & (df_records["Invoice No"].astype(str).str.strip() != "")
        & (df_records["Invoice No"].astype(str).str.strip().str.lower() != "nan")
    ]
    return f"{len(existing) + 1:02d}"

def build_landscape_invoice_pdf(
    payee_upper,
    inv_number,
    inv_date_str,
    cheque_no_str,
    bill_amount,
    tds_amount,
    net_amount,
    category_str,
    cheque_bytes,
    cheque_mime="image/png"
):
    """Generates the Landscape A4 split Invoice + Cheque Copy PDF bytes in memory."""
    amount_str = f"{bill_amount:,.2f}"
    amount_words = convert_amount_to_words(bill_amount)
    tds_str = f"{tds_amount:,.2f}"
    net_amount_str = f"{net_amount:,.2f}"
    net_amount_words = convert_amount_to_words(net_amount)
    description = f"{category_str.strip().capitalize()} fees"

    details = PAYEE_DETAILS.get(payee_upper, PAYEE_DETAILS["PILU MRIDHA"])
    theme_color = details.get("theme_color", "#B3E5FC")

    if cheque_bytes:
        b64_img = base64.b64encode(cheque_bytes).decode("utf-8")
        cheque_html = f'<img src="data:{cheque_mime};base64,{b64_img}" class="cheque-img" alt="Cheque Copy"/>'
    else:
        cheque_html = '<div class="no-cheque-box">No Cheque Image Attached</div>'

    html_content = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="utf-8">
        <style>
            @page {{ size: A4 landscape; margin: 4mm; }}
            body {{ font-family: 'Georgia', serif; margin: 0; padding: 10px; color: #000; }}
            .left-column {{ width: 49%; float: left; padding-right: 1%; border-right: 1px dashed #888; box-sizing: border-box; }}
            .right-column {{ width: 49%; float: right; padding-left: 1%; box-sizing: border-box; text-align: center; }}
            .header-box {{ background-color: {theme_color}; color: black; padding: 12px 15px; display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px; }}
            .header-box h1 {{ font-size: 28px; font-family: 'Times New Roman', Times, serif; margin: 0; }}
            .header-box .payee-address {{ text-align: right; font-size: 15px; line-height: 1.3; font-family: Arial, sans-serif; }}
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
            .cheque-img {{ max-width: 95%; max-height: 460px; border: 1px solid #333; padding: 4px; background-color: #fff; }}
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
                            <tr>
                                <td colspan="2" style="height: 100%;"></td>
                            </tr>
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
    return HTML(string=html_content).write_pdf()

def fetch_cheque_bytes_from_drive_link(drive_link):
    match = re.search(r"(?:/d/|id=)([a-zA-Z0-9_-]{20,})", str(drive_link))
    if not match:
        return None
    file_id = match.group(1)
    try:
        dl_url = f"https://drive.google.com/uc?export=download&id={file_id}"
        resp = requests.get(dl_url, timeout=20)
        if resp.status_code == 200 and len(resp.content) > 500 and not resp.content.lstrip().startswith(b"<!DOCTYPE"):
            return resp.content
    except Exception:
        pass
    return None

# ======================================================
# Load Sheet Data (Handles Comma-Formatted Numbers)
# ======================================================
def load_data():
    raw_rows = sheet.get_all_values()
    if len(raw_rows) <= 1:
        return pd.DataFrame(columns=COLUMNS)

    headers = [h.strip() for h in raw_rows[0]]
    padded = [r + [""] * (len(headers) - len(r)) for r in raw_rows[1:]]
    df = pd.DataFrame(padded, columns=headers)

    for col in COLUMNS:
        if col not in df.columns:
            df[col] = ""

    df = df[COLUMNS]

    df["Payment Date"] = pd.to_datetime(
        df["Payment Date"],
        format="%d/%m/%Y",
        errors="coerce"
    )

    # Strip commas and currency symbols before converting to numeric
    for num_col in ["Bill Amount", "TDS", "Net Amount"]:
        clean_series = (
            df[num_col]
            .astype(str)
            .str.replace(",", "", regex=False)
            .str.replace("₹", "", regex=False)
            .str.strip()
        )
        df[num_col] = pd.to_numeric(clean_series, errors="coerce").fillna(0)

    text_cols = [
        "Financial Year", "Month", "Payee", "Category",
        "Remark", "Cheque No", "Cheque Copy Link",
        "Invoice No", "Invoice PDF Link", "Signed Invoice Link"
    ]
    for col in text_cols:
        df[col] = df[col].astype(str).str.strip()

    return df

df = load_data()

# ======================================================
# Session State Initialization
# ======================================================
if "submit_success" not in st.session_state:
    st.session_state.submit_success = False
if "signed_upload_success" not in st.session_state:
    st.session_state.signed_upload_success = ""
if "last_generated_pdf" not in st.session_state:
    st.session_state.last_generated_pdf = None
if "selected_signed_invoice_no" not in st.session_state:
    st.session_state.selected_signed_invoice_no = None
if "form_key" not in st.session_state:
    st.session_state.form_key = 0

st.title("GIRRAJ PACKAGING")
st.subheader("TDS Database, Invoice PDF Generator & Dashboard")

if st.session_state.submit_success:
    st.success("✅ Record, Cheque Image & Invoice PDF saved! Entry added to the Signed Invoice Entry List below.")
    st.session_state.submit_success = False

if st.session_state.signed_upload_success:
    st.success(f"✅ Signed invoice uploaded for **{st.session_state.signed_upload_success}** and removed from pending list!")
    st.session_state.signed_upload_success = ""

# Instant Download Banner for the Most Recently Generated Invoice PDF
if st.session_state.last_generated_pdf is not None:
    pdf_info = st.session_state.last_generated_pdf
    with st.container(border=True):
        c_dl1, c_dl2 = st.columns([3, 1])
        c_dl1.markdown(f"**📄 Ready to Print:** `{pdf_info['file_name']}` (Invoice No: **`{pdf_info['inv_number']}`**)")
        c_dl2.download_button(
            label="⬇️ Download Invoice PDF",
            data=pdf_info["bytes"],
            file_name=pdf_info["file_name"],
            mime="application/pdf",
            type="primary",
            use_container_width=True
        )

payee_list = ["PILU MRIDHA", "TOTAN SARKAR", "DEBABRATA BISWAS"]
category_list = ["LABOURE", "CARRIAGE"]

# ======================================================
# 1. New Payment Entry + Auto Invoice PDF Generation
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

with st.container(border=True):
    st.markdown("**Attach Cheque Image ***")
    cheque_src = st.radio(
        "Select Image Source",
        ["📁 Upload Cheque Image", "📷 Capture Cheque Photo"],
        horizontal=True,
        key=f"cheque_src_{key_suffix}"
    )

    if cheque_src == "📷 Capture Cheque Photo":
        cheque_file = st.camera_input("Take Photo of Cheque", key=f"cheque_cam_{key_suffix}")
    else:
        cheque_file = st.file_uploader(
            "Upload Cheque Image (PNG, JPG, JPEG)",
            type=["png", "jpg", "jpeg"],
            key=f"cheque_upl_{key_suffix}"
        )

    if cheque_file is not None:
        st.image(cheque_file, caption="Cheque Preview", width=320)

if st.button("Submit Payment & Generate Invoice PDF", type="primary"):
    if not WEB_APP_URL or WEB_APP_URL == "PASTE_YOUR_TDS_WEB_APP_URL_HERE":
        st.error("⚠️ Please paste your deployed Apps Script Web App URL into `WEB_APP_URL` first.")
    elif payee == "":
        st.warning("⚠️ Please select a payee.")
    elif cheque_no.strip() == "":
        st.warning("⚠️ Please enter cheque number.")
    elif bill_amount <= 0:
        st.warning("⚠️ Please enter bill amount greater than 0.")
    elif category == "":
        st.warning("⚠️ Please select category.")
    elif cheque_file is None:
        st.warning("⚠️ Please upload or capture the cheque image before submitting.")
    else:
        with st.spinner("Generating Landscape Invoice PDF, uploading files & saving entry..."):
            payee_upper = payee.strip().upper()
            initials = get_initials(payee_upper)
            fy_short = format_fy(financial_year)
            seq_num = get_next_sequence_for_payee(df, payee_upper)
            year_str = payment_date.strftime("%Y")
            month_str = month.capitalize()
            inv_date_str = payment_date.strftime("%d.%m.%Y")

            inv_number = f"{initials}/{fy_short}/{seq_num}/{month_str}{year_str}"
            pdf_file_name = f"{payee_upper}_{month_str}_{year_str}_{seq_num}.pdf"

            cheque_bytes = cheque_file.getvalue()
            raw_name = getattr(cheque_file, "name", "cheque.png")
            ext = raw_name.split(".")[-1] if "." in raw_name else "png"
            cheque_mime = getattr(cheque_file, "type", "image/png") or "image/png"
            clean_cheque_no = cheque_no.strip().replace("/", "_")
            cheque_file_name = f"Cheque_{clean_cheque_no}_{payment_date.strftime('%d-%m-%Y')}.{ext}"

            pdf_bytes = build_landscape_invoice_pdf(
                payee_upper=payee_upper,
                inv_number=inv_number,
                inv_date_str=inv_date_str,
                cheque_no_str=cheque_no.strip(),
                bill_amount=float(bill_amount),
                tds_amount=float(tds_amount),
                net_amount=float(net_amount),
                category_str=category,
                cheque_bytes=cheque_bytes,
                cheque_mime=cheque_mime
            )

            row_values = [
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
                "",          # Column K: Cheque Copy Link (filled by Apps Script)
                inv_number,  # Column L: Invoice No
                "",          # Column M: Invoice PDF Link (filled by Apps Script)
                ""           # Column N: Signed Invoice Link (pending)
            ]

            payload = {
                "action": "upload_tds_full",
                "payee": payee_upper,
                "chequeFileName": cheque_file_name,
                "chequeMimeType": cheque_mime,
                "chequeData": base64.b64encode(cheque_bytes).decode("utf-8"),
                "pdfFileName": pdf_file_name,
                "pdfData": base64.b64encode(pdf_bytes).decode("utf-8"),
                "rowData": row_values
            }

            try:
                res = requests.post(WEB_APP_URL, json=payload, timeout=45)
                res_json = res.json()
                if res.status_code == 200 and res_json.get("status") == "success":
                    st.session_state.last_generated_pdf = {
                        "bytes": pdf_bytes,
                        "file_name": pdf_file_name,
                        "inv_number": inv_number
                    }
                    st.session_state.submit_success = True
                    st.session_state.form_key += 1
                    st.rerun()
                else:
                    st.error(f"Apps Script Error: {res_json.get('message', 'Unknown error')}")
            except Exception as e:
                st.error(f"Failed to connect to Apps Script: {e}")

# ======================================================
# Batch Generate Any Pending Old Rows Without Invoice No
# ======================================================
pending_inv_rows = df[df["Invoice No"].astype(str).str.strip() == ""] if not df.empty else pd.DataFrame()
if not pending_inv_rows.empty:
    with st.expander(f"⚡ Generate PDFs for {len(pending_inv_rows)} Old Row(s) Without Invoice No"):
        if st.button("Generate All Missing Invoice PDFs Now"):
            with st.spinner("Generating pending invoice PDFs..."):
                raw_all = sheet.get_all_values()
                headers_live = [h.strip() for h in raw_all[0]]
                inv_no_col = headers_live.index("Invoice No") + 1
                pdf_link_col = headers_live.index("Invoice PDF Link") + 1

                for idx, r in pending_inv_rows.iterrows():
                    sheet_row_num = idx + 2
                    p_upper = str(r["Payee"]).strip().upper()
                    if not p_upper or pd.isna(r["Payment Date"]):
                        continue

                    seq = get_next_sequence_for_payee(df, p_upper)
                    p_dt = r["Payment Date"]
                    inv_no = f"{get_initials(p_upper)}/{format_fy(r['Financial Year'])}/{seq}/{p_dt.strftime('%B')}{p_dt.strftime('%Y')}"
                    pdf_name = f"{p_upper}_{p_dt.strftime('%B')}_{p_dt.strftime('%Y')}_{seq}.pdf"

                    chq_bytes = fetch_cheque_bytes_from_drive_link(r.get("Cheque Copy Link", ""))
                    p_bytes = build_landscape_invoice_pdf(
                        payee_upper=p_upper,
                        inv_number=inv_no,
                        inv_date_str=p_dt.strftime("%d.%m.%Y"),
                        cheque_no_str=str(r["Cheque No"]),
                        bill_amount=float(r["Bill Amount"]),
                        tds_amount=float(r["TDS"]),
                        net_amount=float(r["Net Amount"]),
                        category_str=str(r["Category"]),
                        cheque_bytes=chq_bytes
                    )

                    up_res = requests.post(
                        WEB_APP_URL,
                        json={
                            "action": "upload_tds_pdf_only",
                            "payee": p_upper,
                            "pdfFileName": pdf_name,
                            "pdfData": base64.b64encode(p_bytes).decode("utf-8"),
                        },
                        timeout=30
                    ).json()

                    if up_res.get("status") == "success":
                        sheet.update_cell(sheet_row_num, inv_no_col, inv_no)
                        sheet.update_cell(sheet_row_num, pdf_link_col, up_res.get("pdfLink", ""))
                        df.at[idx, "Invoice No"] = inv_no

                st.success("✅ Generated all missing invoices!")
                st.rerun()

st.divider()

# ======================================================
# 2. SIGNED INVOICE ENTRY LIST (PENDING UPLOAD QUEUE)
# ======================================================
st.subheader("2️⃣ Signed Invoice Entry List (Pending Upload)")

pending_signed_df = df[
    (df["Invoice No"].astype(str).str.strip() != "")
    & (df["Invoice No"].astype(str).str.strip().str.lower() != "nan")
    & (
        (df["Signed Invoice Link"].astype(str).str.strip() == "")
        | (df["Signed Invoice Link"].astype(str).str.strip().str.lower() == "nan")
    )
].copy() if not df.empty else pd.DataFrame()

if pending_signed_df.empty:
    st.info("✅ All generated invoices have their signed copies uploaded!")
else:
    st.caption(f"**{len(pending_signed_df)}** generated invoice(s) waiting for signed copy upload. Click any entry below to upload:")

    for idx, s_row in pending_signed_df.iterrows():
        inv_no_val = str(s_row["Invoice No"]).strip()
        payee_val = str(s_row["Payee"]).strip()
        dt_val = s_row["Payment Date"].strftime("%d/%m/%Y") if pd.notna(s_row["Payment Date"]) else ""
        net_val = float(s_row["Net Amount"])
        is_active = (st.session_state.selected_signed_invoice_no == inv_no_val)

        with st.container(border=True):
            row_c1, row_c2, row_c3, row_c4 = st.columns([2.2, 2, 1.5, 1.5])
            row_c1.markdown(f"**🧾 {inv_no_val}**")
            row_c2.markdown(f"👤 **{payee_val}** ({dt_val})")
            row_c3.markdown(f"Net: **₹{net_val:,.2f}**")
            with row_c4:
                btn_text = "📂 Uploading..." if is_active else "✍️ Upload Signed Copy"
                btn_style = "primary" if is_active else "secondary"
                if st.button(btn_text, key=f"sel_signed_{inv_no_val}_{idx}", type=btn_style, use_container_width=True):
                    st.session_state.selected_signed_invoice_no = inv_no_val
                    st.rerun()

            if is_active:
                st.markdown("---")
                st.markdown(f"**Upload Signed Invoice Copy for `{inv_no_val}` ({payee_val}):**")

                signed_src = st.radio(
                    "Choose Upload Method",
                    ["📁 Upload Signed File (PDF/Image)", "📷 Capture Signed Invoice Photo"],
                    horizontal=True,
                    key=f"signed_src_{inv_no_val}"
                )

                if signed_src == "📷 Capture Signed Invoice Photo":
                    signed_file = st.camera_input(
                        "Capture Signed Invoice",
                        key=f"signed_cam_{inv_no_val}"
                    )
                else:
                    signed_file = st.file_uploader(
                        "Select Signed Invoice (PDF, PNG, JPG, JPEG)",
                        type=["pdf", "png", "jpg", "jpeg"],
                        key=f"signed_upl_{inv_no_val}"
                    )

                up_c1, up_c2 = st.columns([2, 1])
                with up_c1:
                    if st.button("✅ Save Signed Invoice & Remove from List", key=f"save_signed_{inv_no_val}", type="primary", use_container_width=True):
                        if signed_file is None:
                            st.warning("⚠️ Please select or capture the signed invoice file first.")
                        else:
                            with st.spinner(f"Uploading signed invoice for {inv_no_val}..."):
                                s_bytes = signed_file.getvalue()
                                s_raw_name = getattr(signed_file, "name", "signed_invoice.pdf")
                                s_ext = s_raw_name.split(".")[-1] if "." in s_raw_name else "pdf"
                                s_mime = getattr(signed_file, "type", "application/pdf") or "application/pdf"
                                clean_inv_str = inv_no_val.replace("/", "_")
                                upload_name = f"Signed_{clean_inv_str}.{s_ext}"

                                signed_payload = {
                                    "action": "upload_tds_signed_invoice",
                                    "payee": payee_val.upper(),
                                    "invoiceNo": inv_no_val,
                                    "fileName": upload_name,
                                    "mimeType": s_mime,
                                    "fileData": base64.b64encode(s_bytes).decode("utf-8")
                                }

                                try:
                                    s_res = requests.post(WEB_APP_URL, json=signed_payload, timeout=30).json()
                                    if s_res.get("status") == "success":
                                        st.session_state.selected_signed_invoice_no = None
                                        st.session_state.signed_upload_success = inv_no_val
                                        st.rerun()
                                    else:
                                        st.error(f"Apps Script Error: {s_res.get('message', 'Unknown error')}")
                                except Exception as e:
                                    st.error(f"Failed to upload signed invoice: {e}")

                with up_c2:
                    if st.button("❌ Cancel", key=f"cancel_signed_{inv_no_val}", use_container_width=True):
                        st.session_state.selected_signed_invoice_no = None
                        st.rerun()

st.divider()

# ======================================================
# 3. Filter & Dashboard Section
# ======================================================
st.subheader("3️⃣ Filter Payments & Reports")

available_years = ["All"] + sorted(df["Financial Year"].dropna().astype(str).str.strip().unique().tolist())
available_months = ["All"] + sorted(df["Month"].dropna().astype(str).str.strip().unique().tolist())
available_payees = ["All"] + sorted(df["Payee"].dropna().astype(str).str.strip().unique().tolist())
available_categories = ["All"] + sorted(df["Category"].dropna().astype(str).str.strip().unique().tolist())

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
col13.metric("Total Bill Amount", f"₹{total_bill_amount:,.2f}")
col14.metric("Total TDS", f"₹{total_tds:,.2f}")
col15.metric("Total Net Amount", f"₹{total_net_amount:,.2f}")
col16.metric("Total Transactions", total_transactions)

st.subheader("Payee-wise Total")
if not filtered_df.empty:
    payee_summary = (
        filtered_df.groupby("Payee", as_index=False)[["Bill Amount", "TDS", "Net Amount"]]
        .sum()
        .sort_values("Net Amount", ascending=False)
    )
    st.dataframe(payee_summary, use_container_width=True)
else:
    st.info("No data found for selected filter.")

st.subheader("Category-wise Total")
if not filtered_df.empty:
    category_summary = (
        filtered_df.groupby("Category", as_index=False)[["Bill Amount", "TDS", "Net Amount"]]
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
        "Cheque Copy Link": st.column_config.LinkColumn("Cheque Copy", display_text="🖼️ View Cheque"),
        "Invoice PDF Link": st.column_config.LinkColumn("Generated Invoice", display_text="📄 View Invoice"),
        "Signed Invoice Link": st.column_config.LinkColumn("Signed Invoice", display_text="✍️ View Signed Copy")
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

st.download_button(
    label="Download Filtered Excel",
    data=convert_to_excel(filtered_df),
    file_name="Payment_Report.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
