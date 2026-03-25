import streamlit as st
import pandas as pd
from datetime import datetime
from io import BytesIO
import sqlite3
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage

# ------------------------------------------------------------
# PAGE CONFIG
# ------------------------------------------------------------
st.set_page_config(page_title="Semiloge VAT Form", layout="wide")

st.title("🧾 SEMILOGE TEXTILES — VAT Form (FIRS Format)")

# ------------------------------------------------------------
# DATABASE SETUP (SQLite)
# ------------------------------------------------------------
conn = sqlite3.connect("semiloge_vat.db", check_same_thread=False)
cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS vat_records (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    month TEXT,
    year TEXT,
    beneficiary_name TEXT,
    beneficiary_tin TEXT,
    item TEXT,
    item_cost REAL,
    item_description TEXT,
    vat_status INTEGER
)
""")
conn.commit()

# ------------------------------------------------------------
# INPUT FORM
# ------------------------------------------------------------
st.subheader("Enter VAT Record")

col1, col2, col3 = st.columns(3)

# Month & Year (COMPULSORY)
with col1:
    month = st.selectbox("Month", [
        "January","February","March","April","May","June",
        "July","August","September","October","November","December"
    ])

with col2:
    year = st.selectbox("Year", [str(y) for y in range(2023, 2031)])

with col3:
    vat_status = 0
    st.text_input("VAT Status (Default = 0)", value="0", disabled=True)

col4, col5 = st.columns(2)

with col4:
    beneficiary_name = st.text_input("Beneficiary Name")
    beneficiary_tin = st.text_input("Beneficiary TIN")
    item = st.text_input("Item")

with col5:
    item_cost = st.number_input("Item Cost (₦)", min_value=0.0, step=0.01)
    item_description = st.text_input("Item Description")

# ------------------------------------------------------------
# ADD RECORD
# ------------------------------------------------------------
if st.button("➕ Add Row"):

    if not beneficiary_name or not beneficiary_tin or not item or not item_description:
        st.error("All fields must be filled.")
    elif item_cost <= 0:
        st.error("Item Cost must be greater than 0.")
    else:
        cursor.execute("""
        INSERT INTO vat_records (
            month, year, beneficiary_name, beneficiary_tin,
            item, item_cost, item_description, vat_status
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            month, year, beneficiary_name, beneficiary_tin,
            item, item_cost, item_description, vat_status
        ))
        conn.commit()
        st.success("Record saved successfully!")

# ------------------------------------------------------------
# LOAD DATA FROM DB
# ------------------------------------------------------------
df = pd.read_sql_query("SELECT * FROM vat_records", conn)

st.subheader("📊 Stored VAT Records")

if not df.empty:
    st.dataframe(df.drop(columns=["id"]))
else:
    st.info("No records yet.")

# ------------------------------------------------------------
# GENERATE EXCEL (FIRS FORMAT ONLY)
# ------------------------------------------------------------
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def generate_excel(data):

    wb = Workbook()
    ws = wb.active
    ws.title = "VAT Sales"

    # ------------------------------------------------------------
    # STYLES
    # ------------------------------------------------------------
    bold_font = Font(bold=True)
    red_font = Font(color="FF0000", bold=True)
    italic_font = Font(italic=True)
    center_align = Alignment(horizontal="center")
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # ------------------------------------------------------------
    # LOGO
    # ------------------------------------------------------------
    try:
        logo = XLImage("firs_logo.png")
        logo.width = 100
        logo.height = 50
        ws.add_image(logo, "C2")
    except:
        pass

    # ------------------------------------------------------------
    # RED NOTE
    # ------------------------------------------------------------
    ws.merge_cells("A5:F5")
    ws["A5"] = "NOTE: FOR VAT STATUS COLUMN 0->VATABLE, 1-> ZERO RATED, 2->VAT EXEMPT"
    ws["A5"].font = red_font
    ws["A5"].alignment = center_align

    # ------------------------------------------------------------
    # SLOGAN
    # ------------------------------------------------------------
    ws.merge_cells("A6:F6")
    ws["A6"] = "...It pays to pay your tax"
    ws["A6"].font = italic_font
    ws["A6"].alignment = center_align

    # ------------------------------------------------------------
    # TITLE
    # ------------------------------------------------------------
    ws.merge_cells("A7:F7")
    ws["A7"] = "FIRS VAT SALE SCHEDULE"
    ws["A7"].font = Font(bold=True, size=16)
    ws["A7"].alignment = center_align

    # Add border around title
    for col in range(1, 7):
        ws.cell(row=7, column=col).border = thin_border

    # ------------------------------------------------------------
    # TABLE HEADERS
    # ------------------------------------------------------------
    start_row = 8

    headers = [
        "beneficiary_name",
        "beneficiary_tin",
        "item",
        "item_cost",
        "item_description",
        "vat_status"
    ]

    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col)
        cell.value = header
        cell.font = bold_font
        cell.border = thin_border
        cell.alignment = center_align

    # ------------------------------------------------------------
    # DATA ROWS
    # ------------------------------------------------------------
    for i, row_data in enumerate(data, start=start_row + 1):
        for j, key in enumerate(headers, start=1):
            cell = ws.cell(row=i, column=j)
            cell.value = row_data[key]
            cell.border = thin_border

    # ------------------------------------------------------------
    # AUTO COLUMN WIDTH
    # ------------------------------------------------------------
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)

        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass

        ws.column_dimensions[col_letter].width = max_length + 2

    # ------------------------------------------------------------
    # SAVE FILE
    # ------------------------------------------------------------
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer
# ------------------------------------------------------------
# DOWNLOAD BUTTON
# ------------------------------------------------------------
if st.button("📥 Download VAT Excel"):

    if df.empty:
        st.error("No data to export.")
    else:
        excel_file = generate_excel(df.to_dict(orient="records"))

        st.download_button(
            label="Download Excel File",
            data=excel_file,
            file_name=f"semiloge_vat_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# ------------------------------------------------------------
# OPTIONAL: CLEAR DATABASE
# ------------------------------------------------------------
if st.button("🗑 Clear All Records"):
    cursor.execute("DELETE FROM vat_records")
    conn.commit()
    st.success("All records cleared!")