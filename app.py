import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import datetime
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import gspread
from google.oauth2.service_account import Credentials

# ===== Google Sheets Setup =====
SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/drive'
]

SERVICE_ACCOUNT_FILE = 'fall2025internship-f3e927c64a87.json'  # <-- Update this path!

creds = Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=SCOPES)
gc = gspread.authorize(creds)

SPREADSHEET_NAME = 'InvoiceCounter'  # <-- Your Google Sheet name here
sheet = gc.open(SPREADSHEET_NAME).sheet1  # Using the first worksheet

# ===== Invoice Counter via Google Sheets =====
def get_invoice_count():
    val = sheet.acell('A1').value
    return int(val) if val and val.isdigit() else 0

def increment_invoice_count():
    count = get_invoice_count() + 1
    sheet.update('A1', [[str(count)]])  # FIXED: 2D list to update cell value properly
    return count

def get_next_invoice_number():
    year_suffix = datetime.now().strftime("%y")
    count = increment_invoice_count()
    return f"{year_suffix}{count:02d}"

# ===== Utility Functions =====
def set_landscape(section):
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Inches(11)
    section.page_height = Inches(8.5)

def set_no_border(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for border in ['top', 'left', 'bottom', 'right']:
        element = OxmlElement(f'w:{border}')
        element.set(qn('w:val'), 'nil')
        tcBorders.append(element)
    tcPr.append(tcBorders)

def get_majority_month(df):
    try:
        valid_dates = pd.to_datetime(df['Date of Visit'], errors='coerce').dropna()
        if valid_dates.empty:
            return "[Date Not Found]"
        month_counts = valid_dates.dt.to_period('M').value_counts()
        majority_month = month_counts.idxmax()
        return majority_month.strftime("%B_%Y")
    except Exception:
        return "[Date Error]"

def get_doctor_name(df):
    try:
        doctors = df['Doctor'].dropna().unique()
        if len(doctors) > 0:
            return str(doctors[0]).replace(" ", "_")
        return "UnknownDoctor"
    except Exception:
        return "UnknownDoctor"

# ===== Main Invoice Creation =====
def create_invoice(df, output_path, service_month, invoice_number):
    doc = Document()

    section = doc.sections[0]
    set_landscape(section)
    section.left_margin = section.right_margin = Inches(0.75)
    section.top_margin = section.bottom_margin = Inches(0.5)

    df['Date of Visit'] = pd.to_datetime(df['Date of Visit'], errors='coerce').dt.strftime('%m/%d/%Y').fillna('Invalid Date')

    if 'Date Ins Paid' in df.columns:
        df['Date Ins Paid'] = pd.to_datetime(df['Date Ins Paid'], errors='coerce').dt.strftime('%m/%d/%Y').fillna('')
    else:
        df['Date Ins Paid'] = ''

    header_table = doc.add_table(rows=1, cols=2)
    header_table.width = Inches(10)

    logo_cell = header_table.cell(0, 0)
    logo_para = logo_cell.paragraphs[0]
    logo_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    logo_run = logo_para.add_run()
    try:
        logo_run.add_picture("C&P Logo.jpg", width=Inches(2.5))
    except FileNotFoundError:
        logo_run.add_text("[Company Logo]")

    title_cell = header_table.cell(0, 1)
    title_para = title_cell.paragraphs[0]
    title_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    title_run = title_para.add_run("INVOICE")
    title_run.font.size = Pt(22)
    title_run.font.name = 'Times New Roman'
    title_run.bold = True
    title_run.font.color.rgb = RGBColor(15, 82, 186)

    info_table = doc.add_table(rows=1, cols=3)
    col_widths = [Inches(3.33)] * 3
    for i, width in enumerate(col_widths):
        info_table.columns[i].width = width

    contact_cell = info_table.cell(0, 0)
    contact_run = contact_cell.paragraphs[0].add_run(
        "Coalition for Quality End-of-Life Care\n"
        "dba Care & Prepare\n"
        "Fort Worth, TX 76110\n"
        "Phone: 817-247-1776\n"
        "Email: info@careandprepare.org\n"
        "Website: www.careandprepare.org"
    )
    contact_run.font.name = 'Calibri'
    contact_run.font.size = Pt(10)
    contact_run.bold = True
    contact_run.font.color.rgb = RGBColor(64, 64, 64)

    billing_cell = info_table.cell(0, 1)
    billing_para = billing_cell.paragraphs[0]
    billing_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    billing_run = billing_para.add_run(
        "BILL TO:\n"
        "Kelly Gutowski, RT(R)(T)\n"
        "Radiation Services Director\n"
        "TCS & USSM\n"
        "6801 Oakmont Blvd #101\n"
        "Fort Worth, TX 76132\n"
        "kgutowski@txcsfw.com"
    )
    billing_run.font.name = 'Calibri'
    billing_run.font.size = Pt(10)
    billing_run.bold = True
    billing_run.font.color.rgb = RGBColor(64, 64, 64)

    details_cell = info_table.cell(0, 2)
    details_para = details_cell.paragraphs[0]
    details_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    details_run = details_para.add_run(
        f"Invoice Number: {invoice_number}\n"
        f"Date Issued: {datetime.now().strftime('%m/%d/%Y')}\n"
        f"Service Period: {service_month.replace('_', ' ')}\n"
        "ACP Consults Rebills\n"
        "Billed per Contract, per Unit"
    )
    details_run.font.name = 'Calibri'
    details_run.font.size = Pt(10)
    details_run.bold = True
    details_run.font.color.rgb = RGBColor(64, 64, 64)

    for row in info_table.rows:
        for cell in row.cells:
            set_no_border(cell)

    doc.add_paragraph().add_run().add_break()
    headers = [
        "PT ID", "Consult ID", "Last Name", "First Name",
        "Date of Visit", "Minutes Allocated", "CPT 99497",
        "CPT 99498(1)", "CPT 99498(2)", "CPT 99498(3)",
        "Ins Paid", "Date Ins Paid", "FU Next?"
    ]
    data_table = doc.add_table(rows=1, cols=len(headers))
    data_table.style = 'Table Grid'

    for i, header in enumerate(headers):
        cell = data_table.cell(0, i)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = cell.paragraphs[0].add_run(header)
        run.font.name = 'Calibri'
        run.font.size = Pt(9)
        run.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255)
        shading = OxmlElement('w:shd')
        shading.set(qn('w:fill'), "5B9BD5")
        cell._tc.get_or_add_tcPr().append(shading)

    for _, row in df.iterrows():
        data_row = data_table.add_row().cells
        for i, col in enumerate(headers):
            p = data_row[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            val = row.get(col, "")
            if pd.isna(val):
                val = ""
            p.add_run(str(val)).font.color.rgb = RGBColor(64, 64, 64)
            p.runs[0].font.name = 'Calibri'
            p.runs[0].font.size = Pt(8.5)

    total_row = data_table.add_row().cells
    total_remuneration = pd.to_numeric(df['Ins Paid'], errors='coerce').sum()
    total_row[0].merge(total_row[10])

    total_label = total_row[0].paragraphs[0]
    total_label.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run_label = total_label.add_run("Total Due:")
    run_label.font.name = 'Calibri'
    run_label.font.size = Pt(9)
    run_label.bold = True

    total_amt = total_row[11].paragraphs[0]
    total_amt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_amt = total_amt.add_run(f"${total_remuneration:,.2f}")
    run_amt.font.name = 'Calibri'
    run_amt.font.size = Pt(10)
    run_amt.bold = True
    run_amt.font.color.rgb = RGBColor(15, 82, 186)

    doc.save(output_path)

# ===== Streamlit App =====
def main():
    st.title("Invoice Generator")

    uploaded_file = st.file_uploader("Upload your Excel file (.xlsx)", type=["xlsx"])

    if uploaded_file is not None:
        try:
            df = pd.read_excel(uploaded_file, sheet_name="Sheet1").fillna('')

            service_month = get_majority_month(df)
            doctor_name = get_doctor_name(df)
            invoice_number = get_next_invoice_number()

            invoice_name = f"Dr.{doctor_name}_{service_month}_Invoice_{invoice_number}.docx"

            docx_buffer = BytesIO()
            create_invoice(df, docx_buffer, service_month, invoice_number)
            docx_buffer.seek(0)

            st.success("Invoice created successfully!")

            st.download_button(
                label="Download Invoice",
                data=docx_buffer,
                file_name=invoice_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        except Exception as e:
            st.error(f"Error: {e}")

if __name__ == "__main__":
    main()
