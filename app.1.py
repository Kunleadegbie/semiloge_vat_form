import streamlit as st
import pandas as pd
from datetime import datetime
from io import BytesIO
import sqlite3
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ------------------------------------------------------------
# PAGE CONFIG
# ------------------------------------------------------------
st.set_page_config(page_title="Chumcred TaxIQ", layout="wide")
st.title("🧾 SEMILOGE TEXTILES — TaxIQ VAT System")

# ------------------------------------------------------------
# DATABASE
# ------------------------------------------------------------
conn = sqlite3.connect("semiloge_vat.db", check_same_thread=False)
cursor = conn.cursor()

# CLIENT TABLE
cursor.execute("""
CREATE TABLE IF NOT EXISTS clients (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    client_name TEXT
)
""")

# VAT TABLE (UPDATED)
cursor.execute("""
CREATE TABLE IF NOT EXISTS vat_records (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    client_id INTEGER,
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
# SIDEBAR CLIENT MANAGEMENT
# ------------------------------------------------------------
st.sidebar.header("🏢 Client Management")

clients_df = pd.read_sql_query("SELECT * FROM clients", conn)

new_client = st.sidebar.text_input("Add New Client")

if st.sidebar.button("Add Client"):
    if new_client:
        cursor.execute("INSERT INTO clients (client_name) VALUES (?)", (new_client,))
        conn.commit()
        st.sidebar.success("Client added")
        st.rerun()

if not clients_df.empty:
    selected_client = st.sidebar.selectbox(
        "Select Client",
        clients_df["client_name"]
    )
    client_id = clients_df[clients_df["client_name"] == selected_client]["id"].values[0]
else:
    st.warning("Please add a client first.")
    st.stop()

# ------------------------------------------------------------
# LOAD DATA PER CLIENT
# ------------------------------------------------------------
df = pd.read_sql_query(
    f"SELECT * FROM vat_records WHERE client_id={client_id}", conn
)

# ------------------------------------------------------------
# DASHBOARD
# ------------------------------------------------------------
st.subheader(f"📊 Dashboard — {selected_client}")

if not df.empty:
    total_revenue = df["item_cost"].sum()
    vat_payable = total_revenue * 0.075
    total_transactions = len(df)

    col1, col2, col3 = st.columns(3)

    col1.metric("Transactions", total_transactions)
    col2.metric("Revenue (₦)", f"{total_revenue:,.2f}")
    col3.metric("VAT Payable (₦)", f"{vat_payable:,.2f}")
else:
    st.info("No records yet.")

# ------------------------------------------------------------
# INPUT FORM
# ------------------------------------------------------------
st.subheader("➕ Add VAT Record")

col1, col2, col3 = st.columns(3)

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
            client_id, month, year, beneficiary_name,
            beneficiary_tin, item, item_cost,
            item_description, vat_status
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            client_id, month, year, beneficiary_name,
            beneficiary_tin, item, item_cost,
            item_description, vat_status
        ))
        conn.commit()
        st.success("Record saved successfully!")
        st.rerun()

# ------------------------------------------------------------
# TABLE VIEW
# ------------------------------------------------------------
st.subheader("📋 VAT Records")

if not df.empty:
    st.dataframe(df.drop(columns=["id","client_id"]))
else:
    st.info("No records yet.")

# ------------------------------------------------------------
# EXCEL GENERATION (NEW FIRS TEMPLATE FORMAT)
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
# DOWNLOAD
# ------------------------------------------------------------
if st.button("📥 Download VAT Excel"):

    if df.empty:
        st.error("No data to export.")
    else:
        excel_file = generate_excel(df.to_dict(orient="records"))

        st.download_button(
            label="Download Excel File",
            data=excel_file,
            file_name=f"{selected_client}_VAT_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# ------------------------------------------------------------
# CLEAR DATA
# ------------------------------------------------------------
if st.button("🗑 Clear All Records (This Client Only)"):
    cursor.execute("DELETE FROM vat_records WHERE client_id=?", (client_id,))
    conn.commit()
    st.success("Client data cleared")
    st.rerun()