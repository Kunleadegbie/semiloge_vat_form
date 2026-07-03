import streamlit as st
import pandas as pd
from datetime import datetime
from io import BytesIO
import sqlite3
from pathlib import Path
from openpyxl import load_workbook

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
# GENERATE EXCEL (NEW FIRS TEMPLATE FORMAT)
# ------------------------------------------------------------
def generate_excel(data):
    """Generate the official FIRS VAT Payment Template using the new Excel format."""

    template_path = Path(__file__).parent / "VAT Payment Template - New.xlsx"
    wb = load_workbook(template_path)

    ws = wb["A - Sales"]

    # ------------------------------------------------------------
    # CLEAR EXISTING SALES INPUT AREA IN THE TEMPLATE
    # ------------------------------------------------------------
    # New FIRS Schedule A uses B:I from row 6 as the sales table:
    # B = Customer name, C = Customer tax ID, D = Product name,
    # E = Product category/status, F = Product description,
    # G/H = Place of consumption/sale codes, I = Sales amount excl. VAT.
    start_row = 6
    max_template_row = 9978

    for row in range(start_row, max_template_row + 1):
        for col in range(2, 10):
            ws.cell(row=row, column=col).value = None

    # ------------------------------------------------------------
    # WRITE VAT RECORDS INTO NEW FIRS SCHEDULE A FORMAT
    # ------------------------------------------------------------
    for row_index, row_data in enumerate(data, start=start_row):
        ws.cell(row=row_index, column=2).value = row_data.get("beneficiary_name", "")
        ws.cell(row=row_index, column=3).value = row_data.get("beneficiary_tin", "")
        ws.cell(row=row_index, column=4).value = row_data.get("item", "")
        ws.cell(row=row_index, column=5).value = row_data.get("vat_status", 0)
        ws.cell(row=row_index, column=6).value = row_data.get("item_description", "")
        ws.cell(row=row_index, column=7).value = ""
        ws.cell(row=row_index, column=8).value = ""
        ws.cell(row=row_index, column=9).value = row_data.get("item_cost", 0)

    # Force Excel to recalculate the workbook formulas when opened.
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True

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