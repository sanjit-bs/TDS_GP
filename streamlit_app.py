import base64
from datetime import date
from io import BytesIO
import gspread
from google.oauth2.service_account import Credentials
from num2words import num2words
import pandas as pd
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
    "Invoice No",
    "Cheque Image",
    "Invoice PDF"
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
        "theme_color": "#B3E5FC"  # Light Blue
    },
    "TOTAN SARKAR": {
        "address_header": "Totan Sarkar<br>Dharmpur, Ballavpur, Gaighata,<br>North 24 Parganas, West Bengal 743245",
        "pan": "BPPPS1234E",
        "bank_acc": "06210110199999",
        "ifsc_branch": "UCBA0000621 & Rishra",
        "theme_color": "#C8E6C9"  # Light Green
    },
    "DEBABRATA BISWAS": {
        "address_header": "Debabrata Biswas<br>Girraj Packaging, Moina Godi<br>Kolkata -700125",
        "pan": "CQWPB5678F",
        "bank_acc": "06210110188888",
        "ifsc_branch": "UCBA0000621 & Rishra",
        "theme_color": "#D6A2AD"  # Light Maroon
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
# Helper Functions (Formatting, Sequence & PDF Generation)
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
    """Counts existing records for this payee in the Google Sheet to determine next sequence."""
    if df_existing.empty or "Payee" not in df_existing.columns:
        return "01"
    payee_rows = df_existing[df_existing["Payee"].astype(str).str.strip().str.upper() == payee_upper]
    next_seq = len(payee_rows) + 1
    return f"{next_seq:02d}"

def convert_amount_to_words(amount):
    words = num2words(int(round(amount)), lang='en_IN').title().replace(',', '')
    return f"{words} Only"

def generate_tds_invoice_pdf(entry_data, cheque_bytes, cheque_mime, seq_num):
    """Builds the Landscape A4 split HTML invoice + cheque image and renders PDF bytes."""
    payee_upper = entry_data["payee"].strip().upper()
    initials = get_initials(payee_upper)
    fy_short = format_fy(entry_data["financial_year"])
    
    pay_dt_obj = entry_data["payment_date_obj"]
    inv_date_str = pay_dt_obj.strftime('%d.%m.%Y')
    year_str = pay_dt_obj.strftime('%Y')
    month_str = entry_data["month"].strip().capitalize()
    
    inv_number = f"{initials}/{fy_short}/{seq_num}/{month_str}{year_str}"
    
    # Convert uploaded cheque bytes to Base64 data URI
    if cheque_bytes and "image" in cheque_mime.lower():
        b64_img = base64.b64encode(cheque_bytes).decode("utf-8")
        cheque_html = f'<img src="data:{cheque_mime};base64,{b64_img}" class="cheque-img" alt="Cheque Copy"/>'
    elif cheque_bytes and "pdf" in cheque_mime.lower():
        cheque_html = '<div class="no-cheque-box">Cheque Attached as Separate PDF File</div>'
    else:
        cheque_html = '<div class="no-cheque-box">No Cheque Image Attached</div>'
    
    amount = float(entry_data["bill_amount"])
    amount_str = f"{amount:,.2f}"
    amount_words = convert_amount_to_words(amount)
    category = str(entry_data["category"]).strip().capitalize()
    description = f"{category} fees"
    
    tds = float(entry_data["tds_amount"])
    tds_str = f"{tds:,.2f}"
    
    net_amount = float(entry_data["net_amount"])
    net_amount_str = f"{net_amount:,.2f}"
    net_amount_words = convert_amount_to_words(net_amount)
    
    cheque_no_str = entry_data["cheque_no"]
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
            
            /* Two Column Horizontal Layout */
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
            
            /* Right Column Cheque Image Styling */
            .cheque-title {{ font-family: Arial, sans-serif; font-size: 14px; font-weight: bold; margin: 10px 0 15px 0; text-decoration: underline; }}
            .cheque-img {{ max-width: 95%; max-height: 460px; border: 1px solid #333; padding: 4px; background-color: #fff; box-shadow: 2px 2px 5px rgba(0,0,0,0.2); }}
            .no-cheque-box {{ margin-top: 100px; padding: 50px; border: 2px dashed #aaa; color: #777; font-family: Arial, sans-serif; font-size: 14px; }}
        </style>
    </head>
    <body>
        <!-- LEFT HALF: INVOICE -->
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

            <!-- Main Items Table -->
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

            <!-- Invoice Amount Layout -->
            <div class="totals-row" style="border-top: none;">
                Invoice Amount &nbsp;&nbsp;&nbsp;&nbsp; ₹ <span style="margin-left: 15px;">{amount_str}</span>
            </div>

            <!-- Text close to TDS table -->
            <div class="pre-tds-text">
                Amount In Words: {amount_words}<br>
                <div class="divider"></div>
                <span style="font-weight: normal;">After 1% one percent TDS deduction</span>
            </div>

            <!-- TDS and Net Amount Table -->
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

            <!-- Net Amount Total -->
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

        <!-- RIGHT HALF: CHEQUE IMAGE -->
        <div class="right-column">
            <div class="cheque-title">Attached Cheque Copy</div>
            {cheque_html}
        </div>
    </body>
    </html>
    """

    pdf_bytes = HTML(string=html_content).write_pdf()
    pdf_filename = f"{payee_upper}_{month_str}_{year_str}_{seq_num}.pdf"
    return inv_number, pdf_filename, pdf_bytes


def upload_tds_files_to_drive(cheque_bytes, cheque_filename, cheque_mime, pdf_bytes, pdf_filename, payee_name):
    """Uploads both Cheque Image and Generated Invoice PDF to Drive via Apps Script."""
    payload = {
        "action": "upload_tds_cheque_and_invoice",
        "payee": payee_name.strip(),
        "chequeFileName": cheque_filename,
        "chequeMimeType": cheque_mime,
        "chequeFileData": base64.b64encode(cheque_bytes).decode("utf-8"),
        "pdfFileName": pdf_filename,
        "pdfFileData": base64.b64encode(pdf_bytes).decode("utf-8")
    }
    try:
        response = requests.post(WEB_APP_URL, json=payload, timeout=45)
        if response.status_code == 200:
            res_json = response.json()
            if res_json.get("status") == "success":
                return res_json.get("chequeLink", ""), res_json.get("pdfLink", "")
            st.error(f"Apps Script Error: {res_json.get('message', 'Unknown error')}")
        else:
            st.error(f"HTTP Error {response.status_code}: Could not reach Apps Script.")
    except Exception as e:
        st.error(f"Upload failed: {e}")
    return None, None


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

    text_cols = ["Financial Year", "Month", "Payee", "Category", "Remark", "Cheque No", "Invoice No", "Cheque Image", "Invoice PDF"]
    for col in text_cols:
        df[col] = df[col].astype(str).str.strip()

    return df


df = load_data()

if "submit_success" not in st.session_state:
    st.session_state.submit_success = False

if "last_generated_pdf" not in st.session_state:
    st.session_state.last_generated_pdf = None

if "form_key" not in st.session_state:
    st.session_state.form_key = 0

if "pending_tds_entry" not in st.session_state:
    st.session_state.pending_tds_entry = None


st.title("GIRRAJ PACKAGING")
st.subheader("Database and Dashboard")

if st.session_state.submit_success:
    st.success("✅ Record, Cheque Image & Landscape Invoice PDF generated and saved successfully!")
    if st.session_state.last_generated_pdf is not None:
        pdf_info = st.session_state.last_generated_pdf
        st.download_button(
            label=f"⬇️ Download Generated Invoice ({pdf_info['filename']})",
            data=pdf_info["bytes"],
            file_name=pdf_info["filename"],
            mime="application/pdf",
            type="primary"
        )
    st.session_state.submit_success = False


payee_list = [
    "PILU MRIDHA",
    "TOTAN SARKAR",
    "DEBABRATA BISWAS"
]

category_list = [
    "LABOURE",
    "CARRIAGE"
]

# -----------------------------
# New Payment Entry
# -----------------------------
st.subheader("New Payment Entry (TDS)")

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

# -----------------------------
# Submit Button -> Opens Cheque Upload + Auto PDF Modal
# -----------------------------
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
        st.session_state.pending_tds_entry = {
            "financial_year": financial_year,
            "month": month,
            "payment_date": payment_date.strftime("%d/%m/%Y"),
            "payment_date_obj": payment_date,
            "cheque_no": cheque_no.strip(),
            "bill_amount": float(bill_amount),
            "tds_amount": float(tds_amount),
            "net_amount": float(net_amount),
            "payee": payee,
            "category": category,
            "remark": remark.strip()
        }
        st.rerun()


# -----------------------------
# Cheque Image Upload & Auto PDF Generation Modal
# -----------------------------
if st.session_state.pending_tds_entry is not None:
    entry = st.session_state.pending_tds_entry

    @st.dialog("📸 Upload Cheque Image & Generate Invoice PDF")
    def cheque_upload_dialog():
        st.info(
            f"**Payee:** `{entry['payee']}` | **Cheque No:** `{entry['cheque_no']}` | "
            f"**Net Amount:** `₹{entry['net_amount']:,.2f}`"
        )

        upload_source = st.radio(
            "Select Cheque Source",
            ["📁 Upload Cheque Image", "📷 Capture with Camera"],
            horizontal=True
        )

        cheque_file = None
        if upload_source == "📷 Capture with Camera":
            cheque_file = st.camera_input("Take a photo of the cheque")
        else:
            cheque_file = st.file_uploader(
                "Choose Cheque Image (PNG, JPG, JPEG)",
                type=["png", "jpg", "jpeg"]
            )

        btn_c1, btn_c2 = st.columns(2)
        with btn_c1:
            if st.button("✅ Upload, Generate PDF & Save", type="primary", use_container_width=True):
                if cheque_file is None:
                    st.warning("Please upload or capture the cheque image first.")
                else:
                    with st.spinner("Generating Landscape Invoice PDF & Uploading to Google Drive..."):
                        cheque_bytes = cheque_file.getvalue()
                        clean_chq = entry["cheque_no"].replace("/", "_")
                        ext = (
                            cheque_file.name.split(".")[-1]
                            if hasattr(cheque_file, "name") and "." in cheque_file.name
                            else "png"
                        )
                        cheque_filename = f"Cheque_{clean_chq}_{entry['payee'].replace(' ', '_')}.{ext}"
                        cheque_mime = getattr(cheque_file, "type", "image/png") or "image/png"

                        # 1. Calculate next invoice sequence number for this payee
                        seq_num = get_next_invoice_sequence(df, entry["payee"].strip().upper())

                        # 2. Generate the Landscape A4 Invoice PDF with embedded cheque copy
                        inv_number, pdf_filename, pdf_bytes = generate_tds_invoice_pdf(
                            entry,
                            cheque_bytes,
                            cheque_mime,
                            seq_num
                        )

                        # 3. Upload both Cheque Image and Invoice PDF to Drive
                        cheque_link, pdf_link = upload_tds_files_to_drive(
                            cheque_bytes,
                            cheque_filename,
                            cheque_mime,
                            pdf_bytes,
                            pdf_filename,
                            entry["payee"]
                        )

                        if cheque_link and pdf_link:
                            sheet.append_row([
                                entry["financial_year"],
                                entry["month"],
                                entry["payment_date"],
                                entry["cheque_no"],
                                entry["bill_amount"],
                                entry["tds_amount"],
                                entry["net_amount"],
                                entry["payee"],
                                entry["category"],
                                entry["remark"],
                                inv_number,
                                cheque_link,
                                pdf_link
                            ])

                            st.session_state.last_generated_pdf = {
                                "filename": pdf_filename,
                                "bytes": pdf_bytes
                            }
                            st.session_state.pending_tds_entry = None
                            st.session_state.submit_success = True
                            st.session_state.form_key += 1
                            st.rerun()

        with btn_c2:
            if st.button("❌ Cancel", use_container_width=True):
                st.session_state.pending_tds_entry = None
                st.rerun()

    cheque_upload_dialog()

st.divider()


# -----------------------------
# Filter Section
# -----------------------------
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


# -----------------------------
# Summary
# -----------------------------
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
