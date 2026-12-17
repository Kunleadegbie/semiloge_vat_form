import streamlit as st
import pandas as pd
from datetime import datetime, date
from io import BytesIO
import sqlite3
from pathlib import Path
from openpyxl import load_workbook

# ------------------------------------------------------------
# PAGE CONFIG
# ------------------------------------------------------------
st.set_page_config(page_title="Semiloge VAT Form", layout="wide")
st.title("🧾 SEMILOGE TEXTILES — VAT Form")

# ------------------------------------------------------------
# DATABASE SETUP
# Uses the existing database file. All schema changes are additive.
# Existing records and original columns are preserved.
# ------------------------------------------------------------
DB_PATH = Path(__file__).parent / "semiloge_vat.db"
TEMPLATE_PATH = Path(__file__).parent / "Rev360_VAT.xlsx"

conn = sqlite3.connect(str(DB_PATH), check_same_thread=False)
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

# Add only the new fields. No existing field or record is removed.
new_columns = {
    "transaction_type": "TEXT NOT NULL DEFAULT 'Sales'",
    "invoice_reference": "TEXT",
    "transaction_date": "TEXT",
    "consumption_state": "TEXT",
    "consumption_lga": "TEXT",
    "supplier_name": "TEXT",
    "supplier_tin": "TEXT",
    "purchase_vat": "REAL",
    "taxable_use_share": "REAL DEFAULT 1",
    "hs_code_description": "TEXT",
    "vessel_ref": "TEXT",
    "country_origin": "TEXT",
    "form_m_number": "TEXT",
    "bill_of_lading": "TEXT",
    "currency": "TEXT",
    "foreign_value": "REAL",
    "exchange_rate": "REAL",
    "customs_duty_charges": "REAL",
    "import_vat_paid": "REAL"
}
existing_columns = {
    row[1] for row in cursor.execute("PRAGMA table_info(vat_records)").fetchall()
}
for column, definition in new_columns.items():
    if column not in existing_columns:
        cursor.execute(f"ALTER TABLE vat_records ADD COLUMN {column} {definition}")
conn.commit()

# ------------------------------------------------------------
# REFERENCE DATA FROM THE REV360 TEMPLATE
# ------------------------------------------------------------
config_wb = load_workbook(TEMPLATE_PATH, read_only=True, data_only=True)
config_ws = config_wb["CONFIG"]

states = [
    str(config_ws.cell(row, 3).value)
    for row in range(35, 72)
    if config_ws.cell(row, 3).value
]
lgas_by_state = {}
for row in range(75, config_ws.max_row + 1):
    lga = config_ws.cell(row, 3).value
    state_name = config_ws.cell(row, 4).value
    if lga and state_name:
        lgas_by_state.setdefault(str(state_name), []).append(str(lga))
config_wb.close()

# ------------------------------------------------------------
# INPUT FORM
# Original fields and their existing labels are retained.
# ------------------------------------------------------------
st.subheader("Enter VAT Record")

col1, col2, col3 = st.columns(3)

with col1:
    month = st.selectbox("Month", [
        "January", "February", "March", "April", "May", "June",
        "July", "August", "September", "October", "November", "December"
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

# New transaction classification; original fields above remain unchanged.
st.markdown("---")
transaction_type = st.radio(
    "Transaction Type",
    ["Sales", "Purchase", "Import"],
    horizontal=True
)

invoice_reference = ""
transaction_date = date.today()
consumption_state = ""
consumption_lga = ""
supplier_name = ""
supplier_tin = ""
purchase_vat = 0.0
taxable_use_share = 100.0
hs_code_description = ""
vessel_ref = ""
country_origin = ""
form_m_number = ""
bill_of_lading = ""
currency = "USD"
foreign_value = 0.0
exchange_rate = 0.0
customs_duty_charges = 0.0
import_vat_paid = 0.0

if transaction_type == "Sales":
    st.markdown("**Sales invoice and place of consumption**")
    s1, s2, s3 = st.columns(3)
    with s1:
        invoice_reference = st.text_input("Invoice Reference / e-invoice ID")
    with s2:
        transaction_date = st.date_input("Transaction / Invoice Date", value=date.today())
    with s3:
        consumption_state = st.selectbox("Consumption State / FCT", [""] + states)
    consumption_lga_options = lgas_by_state.get(consumption_state, [])
    consumption_lga = st.selectbox(
        "Consumption LGA",
        [""] + consumption_lga_options,
        disabled=not bool(consumption_state)
    )

elif transaction_type == "Purchase":
    st.markdown("**Domestic purchase invoice details**")
    p1, p2, p3 = st.columns(3)
    with p1:
        supplier_name = st.text_input("Supplier Corporate Name")
    with p2:
        supplier_tin = st.text_input("Supplier TIN")
    with p3:
        invoice_reference = st.text_input("Purchase Invoice Reference / e-invoice ID")
    p4, p5, p6 = st.columns(3)
    with p4:
        transaction_date = st.date_input("Purchase Invoice Date", value=date.today())
    with p5:
        purchase_vat = st.number_input("VAT on Purchase Invoice (₦)", min_value=0.0, step=0.01)
    with p6:
        taxable_use_share = st.number_input(
            "Taxable-use share (%)", min_value=0.0, max_value=100.0,
            value=100.0, step=1.0
        )

else:
    st.markdown("**Commercial goods import and customs details**")
    i1, i2, i3 = st.columns(3)
    with i1:
        supplier_name = st.text_input("Importer Entity Name")
        hs_code_description = st.text_input("HS Code & Product Description")
        country_origin = st.text_input("Country of Origin")
    with i2:
        vessel_ref = st.text_input("Vessel / Aircraft Reference")
        form_m_number = st.text_input("Form M Number")
        bill_of_lading = st.text_input("Bill of Lading / AWB")
    with i3:
        currency = st.selectbox("Invoice Currency", ["USD", "EUR", "GBP", "CNY", "INR", "Other"])
        foreign_value = st.number_input("Invoiced Foreign Value", min_value=0.0, step=0.01)
        exchange_rate = st.number_input("Exchange Rate to NGN", min_value=0.0, step=0.01)
    i4, i5 = st.columns(2)
    with i4:
        customs_duty_charges = st.number_input("Customs Duty & Charges (₦)", min_value=0.0, step=0.01)
    with i5:
        import_vat_paid = st.number_input("Import VAT Actually Paid (₦)", min_value=0.0, step=0.01)
    taxable_use_share = st.number_input(
        "Taxable-use share (%)", min_value=0.0, max_value=100.0,
        value=100.0, step=1.0
    )

# ------------------------------------------------------------
# ADD RECORD
# Existing mandatory fields remain compulsory, as before.
# ------------------------------------------------------------
if st.button("➕ Add Row"):
    valid = False

    if not beneficiary_name or not beneficiary_tin or not item or not item_description:
        st.error("All fields must be filled.")
    elif item_cost <= 0:
        st.error("Item Cost must be greater than 0.")
    elif transaction_type == "Sales":
        if not invoice_reference:
            st.error("Enter the sales invoice reference.")
        elif not consumption_state or not consumption_lga:
            st.error("Select the State and LGA of consumption.")
        else:
            valid = True
    elif transaction_type == "Purchase":
        if not supplier_name or not invoice_reference:
            st.error("Enter the supplier name and purchase invoice reference.")
        else:
            valid = True
    elif transaction_type == "Import":
        if not supplier_name or not hs_code_description or not country_origin:
            st.error("Enter importer name, HS code/product description and country of origin.")
        elif foreign_value <= 0 or exchange_rate <= 0:
            st.error("Enter the foreign invoice value and exchange rate.")
        else:
            valid = True

    if valid:
        cursor.execute("""
            INSERT INTO vat_records (
                month, year, beneficiary_name, beneficiary_tin, item,
                item_cost, item_description, vat_status,
                transaction_type, invoice_reference, transaction_date,
                consumption_state, consumption_lga, supplier_name, supplier_tin,
                purchase_vat, taxable_use_share, hs_code_description, vessel_ref,
                country_origin, form_m_number, bill_of_lading, currency,
                foreign_value, exchange_rate, customs_duty_charges, import_vat_paid
            ) VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
            )
        """, (
            month, year, beneficiary_name, beneficiary_tin, item,
            item_cost, item_description, vat_status,
            transaction_type, invoice_reference,
            transaction_date.strftime("%d-%m-%Y"),
            consumption_state, consumption_lga, supplier_name, supplier_tin,
            purchase_vat, taxable_use_share / 100.0, hs_code_description, vessel_ref,
            country_origin, form_m_number, bill_of_lading, currency,
            foreign_value, exchange_rate, customs_duty_charges, import_vat_paid
        ))
        conn.commit()
        st.success("Record saved successfully!")

# ------------------------------------------------------------
# LOAD DATA FROM DB
# ------------------------------------------------------------
df = pd.read_sql_query("SELECT * FROM vat_records", conn)
st.subheader("📊 Stored VAT Records")
if not df.empty:
    st.dataframe(df.drop(columns=["id"]), use_container_width=True)
else:
    st.info("No records yet.")

# ------------------------------------------------------------
# GENERATE REV360 VAT WORKBOOK
# ------------------------------------------------------------
def generate_excel(data):
    """Populate Rev360 schedules without overwriting the template's formula cells."""
    wb = load_workbook(TEMPLATE_PATH)

    # Schedule A: Sales, rows 6-1005; columns B:K are S/N through Amount.
    ws = wb["A_SALES"]
    for row in range(6, 1006):
        for col in range(2, 12):
            if col != 2:
                ws.cell(row, col).value = None

    sales = [r for r in data if (r.get("transaction_type") or "Sales") == "Sales"]
    for row, rec in enumerate(sales, start=6):
        if row > 1005:
            raise ValueError("Schedule A allows up to 1,000 sales records per workbook.")
        status = int(rec.get("vat_status") or 0)
        status_text = {
            0: "Standard Rated (7.5%)",
            1: "Zero-Rated (0%)",
            2: "Statutory Exempt"
        }.get(status, "Standard Rated (7.5%)")
        values = {
            2: row - 5,
            3: rec.get("beneficiary_name") or "",
            4: rec.get("beneficiary_tin") or "",
            5: rec.get("invoice_reference") or "",
            6: rec.get("item") or "",
            7: status_text,
            8: rec.get("item_description") or "",
            9: rec.get("consumption_state") or "",
            10: rec.get("consumption_lga") or "",
            11: rec.get("item_cost") or 0
        }
        for col, value in values.items():
            ws.cell(row, col).value = value

    # Schedule C: domestic purchases. Rows 14-1013 are detail rows;
    # row 1014 contains template totals and must not be overwritten.
    ws = wb["C_PURCHASES"]
    for row in range(14, 1014):
        for col in range(2, 11):
            ws.cell(row, col).value = None
        # Preserve formula in column K (Allowable input VAT).
    purchases = [r for r in data if r.get("transaction_type") == "Purchase"]
    for row, rec in enumerate(purchases, start=14):
        if row > 1013:
            raise ValueError("Schedule C allows up to 1,000 purchase records per workbook.")
        values = {
            2: row - 13,
            3: rec.get("supplier_name") or "",
            4: rec.get("supplier_tin") or "",
            5: rec.get("item_description") or rec.get("item") or "",
            6: rec.get("item_cost") or 0,
            7: rec.get("purchase_vat") or 0,
            8: rec.get("invoice_reference") or "",
            9: rec.get("transaction_date") or "",
            10: rec.get("taxable_use_share") if rec.get("taxable_use_share") is not None else 1
        }
        for col, value in values.items():
            ws.cell(row, col).value = value

    # Schedule D: commercial goods imports. Formula columns L, N and Q
    # are intentionally retained from the template.
    ws = wb["D_IMPORTS"]
    for row in range(6, 1006):
        for col in list(range(2, 12)) + [13, 15, 16]:
            ws.cell(row, col).value = None
    imports = [r for r in data if r.get("transaction_type") == "Import"]
    for row, rec in enumerate(imports, start=6):
        if row > 1005:
            raise ValueError("Schedule D allows up to 1,000 import records per workbook.")
        values = {
            2: row - 5,
            3: rec.get("supplier_name") or "",
            4: rec.get("hs_code_description") or rec.get("item_description") or rec.get("item") or "",
            5: rec.get("vessel_ref") or "",
            6: rec.get("country_origin") or "",
            7: rec.get("form_m_number") or "",
            8: rec.get("bill_of_lading") or "",
            9: rec.get("currency") or "",
            10: rec.get("foreign_value") or 0,
            11: rec.get("exchange_rate") or 0,
            13: rec.get("customs_duty_charges") or 0,
            15: rec.get("import_vat_paid") or 0,
            16: rec.get("taxable_use_share") if rec.get("taxable_use_share") is not None else 1
        }
        for col, value in values.items():
            ws.cell(row, col).value = value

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
        try:
            excel_file = generate_excel(df.to_dict(orient="records"))
            st.download_button(
                label="Download Rev360 VAT Filing Workbook",
                data=excel_file,
                file_name=f"semiloge_rev360_vat_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception as exc:
            st.error(f"Unable to generate VAT workbook: {exc}")

# ------------------------------------------------------------
# OPTIONAL: CLEAR DATABASE (original function retained)
# ------------------------------------------------------------
if st.button("🗑 Clear All Records"):
    cursor.execute("DELETE FROM vat_records")
    conn.commit()
    st.success("All records cleared!")
