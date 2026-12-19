import sqlite3
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

# ------------------------------------------------------------
# PAGE CONFIG
# ------------------------------------------------------------
st.set_page_config(page_title="Semiloge VAT Form", layout="wide")
DB_PATH = Path(__file__).parent / "semiloge_vat.db"
TEMPLATE_PATH = Path(__file__).parent / "Rev360_VAT.xlsx"

st.title("🧾 SEMILOGE TEXTILES — VAT Form")

# ------------------------------------------------------------
# CACHED DATABASE CONNECTION + ONE-TIME, ADDITIVE MIGRATION
# Streamlit reruns this script after widget interactions. Cache the
# connection so it is not reopened and remigrated on every rerun.
# ------------------------------------------------------------
@st.cache_resource
def get_database(db_path: str):
    connection = sqlite3.connect(
        db_path,
        check_same_thread=False,
        timeout=30
    )
    connection.execute("PRAGMA busy_timeout = 30000")
    connection.execute("PRAGMA journal_mode = WAL")
    connection.execute("""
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
    connection.commit()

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
    existing = {
        row[1] for row in connection.execute("PRAGMA table_info(vat_records)").fetchall()
    }
    for column, definition in new_columns.items():
        if column not in existing:
            connection.execute(f"ALTER TABLE vat_records ADD COLUMN {column} {definition}")
    connection.commit()
    return connection


conn = get_database(str(DB_PATH))

# ------------------------------------------------------------
# CACHED REV360 REFERENCE DATA
# The CONFIG worksheet is read once per template version, not on
# every Streamlit rerun caused by typing/selecting a widget.
# ------------------------------------------------------------
@st.cache_data(show_spinner=False)
def load_location_reference(template_path: str, modified_time: float):
    workbook = load_workbook(template_path, read_only=True, data_only=True)
    try:
        sheet = workbook["CONFIG"]
        # IMPORTANT: in read-only mode, repeated worksheet.cell() calls
        # restart row iteration and can make the app appear to hang.
        # Stream through the required ranges once instead.
        states_list = []
        for (state_value,) in sheet.iter_rows(
            min_row=35, max_row=71, min_col=3, max_col=3, values_only=True
        ):
            if state_value:
                states_list.append(str(state_value))

        lgas_map = {}
        for lga, state_name in sheet.iter_rows(
            min_row=75, min_col=3, max_col=4, values_only=True
        ):
            if lga and state_name:
                lgas_map.setdefault(str(state_name), []).append(str(lga))
        return states_list, lgas_map
    finally:
        workbook.close()


if not TEMPLATE_PATH.exists():
    st.error("The Rev360_VAT.xlsx template is missing. Please restore it in the GitHub repository root.")
    st.stop()

states, lgas_by_state = load_location_reference(
    str(TEMPLATE_PATH), TEMPLATE_PATH.stat().st_mtime
)

# ------------------------------------------------------------
# TRANSACTION TYPE: OUTSIDE FORM SO THE RELEVANT FIELDS REFRESH
# Only this selector triggers a rerun while choosing the schedule.
# All data-entry widgets are inside one form below.
# ------------------------------------------------------------
st.subheader("Enter VAT Record")
transaction_type = st.radio(
    "Transaction Type",
    ["Sales", "Purchase", "Import"],
    horizontal=True,
    key="transaction_type_choice"
)

# For sales, State is outside the form so changing it refreshes the
# dependent LGA list. The remaining fields are submitted together.
consumption_state = ""
if transaction_type == "Sales":
    consumption_state = st.selectbox(
        "Consumption State / FCT",
        [""] + states,
        key="sales_consumption_state"
    )

with st.form("semiloge_vat_entry_form", clear_on_submit=False):
    col1, col2, col3 = st.columns(3)
    with col1:
        month = st.selectbox("Month", [
            "January", "February", "March", "April", "May", "June",
            "July", "August", "September", "October", "November", "December"
        ], key="vat_month")
    with col2:
        year = st.selectbox("Year", [str(y) for y in range(2023, 2031)], key="vat_year")
    with col3:
        vat_status = 0
        st.text_input("VAT Status (Default = 0)", value="0", disabled=True)

    col4, col5 = st.columns(2)
    with col4:
        beneficiary_name = st.text_input("Beneficiary Name", key="beneficiary_name")
        beneficiary_tin = st.text_input("Beneficiary TIN", key="beneficiary_tin")
        item = st.text_input("Item", key="vat_item")
    with col5:
        item_cost = st.number_input("Item Cost (₦)", min_value=0.0, step=0.01, key="item_cost")
        item_description = st.text_input("Item Description", key="item_description")

    invoice_reference = ""
    transaction_date = date.today()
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
        s1, s2 = st.columns(2)
        with s1:
            invoice_reference = st.text_input("Invoice Reference / e-invoice ID", key="sales_invoice_ref")
        with s2:
            transaction_date = st.date_input("Transaction / Invoice Date", value=date.today(), key="sales_invoice_date")
        lga_options = lgas_by_state.get(consumption_state, [])
        consumption_lga = st.selectbox(
            "Consumption LGA",
            [""] + lga_options,
            disabled=not bool(consumption_state),
            key=f"sales_consumption_lga_{consumption_state or 'none'}"
        )

    elif transaction_type == "Purchase":
        st.markdown("**Domestic purchase invoice details**")
        p1, p2, p3 = st.columns(3)
        with p1:
            supplier_name = st.text_input("Supplier Corporate Name", key="purchase_supplier")
        with p2:
            supplier_tin = st.text_input("Supplier TIN", key="purchase_supplier_tin")
        with p3:
            invoice_reference = st.text_input("Purchase Invoice Reference / e-invoice ID", key="purchase_invoice_ref")
        p4, p5, p6 = st.columns(3)
        with p4:
            transaction_date = st.date_input("Purchase Invoice Date", value=date.today(), key="purchase_invoice_date")
        with p5:
            purchase_vat = st.number_input("VAT on Purchase Invoice (₦)", min_value=0.0, step=0.01, key="purchase_vat")
        with p6:
            taxable_use_share = st.number_input(
                "Taxable-use share (%)", min_value=0.0, max_value=100.0,
                value=100.0, step=1.0, key="purchase_taxable_share"
            )

    else:
        st.markdown("**Commercial goods import and customs details**")
        i1, i2, i3 = st.columns(3)
        with i1:
            supplier_name = st.text_input("Importer Entity Name", key="importer_name")
            hs_code_description = st.text_input("HS Code & Product Description", key="import_hs_code")
            country_origin = st.text_input("Country of Origin", key="import_country_origin")
        with i2:
            vessel_ref = st.text_input("Vessel / Aircraft Reference", key="import_vessel_ref")
            form_m_number = st.text_input("Form M Number", key="import_form_m")
            bill_of_lading = st.text_input("Bill of Lading / AWB", key="import_bill_lading")
        with i3:
            currency = st.selectbox("Invoice Currency", ["USD", "EUR", "GBP", "CNY", "INR", "Other"], key="import_currency")
            foreign_value = st.number_input("Invoiced Foreign Value", min_value=0.0, step=0.01, key="import_foreign_value")
            exchange_rate = st.number_input("Exchange Rate to NGN", min_value=0.0, step=0.01, key="import_exchange_rate")
        i4, i5 = st.columns(2)
        with i4:
            customs_duty_charges = st.number_input("Customs Duty & Charges (₦)", min_value=0.0, step=0.01, key="import_customs_duty")
        with i5:
            import_vat_paid = st.number_input("Import VAT Actually Paid (₦)", min_value=0.0, step=0.01, key="import_vat_paid")
        taxable_use_share = st.number_input(
            "Taxable-use share (%)", min_value=0.0, max_value=100.0,
            value=100.0, step=1.0, key="import_taxable_share"
        )

    submitted = st.form_submit_button("➕ Add Row", use_container_width=False)

if submitted:
    valid = False
    if not beneficiary_name.strip() or not beneficiary_tin.strip() or not item.strip() or not item_description.strip():
        st.error("Please complete all the original mandatory fields.")
    elif item_cost <= 0:
        st.error("Item Cost must be greater than 0.")
    elif transaction_type == "Sales":
        if not invoice_reference.strip():
            st.error("Enter the sales invoice reference.")
        elif not consumption_state or not consumption_lga:
            st.error("Select the State and LGA of consumption.")
        else:
            valid = True
    elif transaction_type == "Purchase":
        if not supplier_name.strip() or not invoice_reference.strip():
            st.error("Enter the supplier name and purchase invoice reference.")
        else:
            valid = True
    elif transaction_type == "Import":
        if not supplier_name.strip() or not hs_code_description.strip() or not country_origin.strip():
            st.error("Enter importer name, HS code/product description and country of origin.")
        elif foreign_value <= 0 or exchange_rate <= 0:
            st.error("Enter the foreign invoice value and exchange rate.")
        else:
            valid = True

    if valid:
        try:
            conn.execute("""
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
                month, year, beneficiary_name.strip(), beneficiary_tin.strip(), item.strip(),
                item_cost, item_description.strip(), vat_status,
                transaction_type, invoice_reference.strip(),
                transaction_date.strftime("%d-%m-%Y"),
                consumption_state, consumption_lga, supplier_name.strip(), supplier_tin.strip(),
                purchase_vat, taxable_use_share / 100.0, hs_code_description, vessel_ref,
                country_origin, form_m_number, bill_of_lading, currency,
                foreign_value, exchange_rate, customs_duty_charges, import_vat_paid
            ))
            conn.commit()
            st.success("Record saved successfully!")
        except sqlite3.Error as error:
            st.error(f"The record could not be saved. Database error: {error}")

# ------------------------------------------------------------
# STORED RECORDS
# ------------------------------------------------------------
st.subheader("📊 Stored VAT Records")
try:
    df = pd.read_sql_query("SELECT * FROM vat_records ORDER BY id DESC", conn)
    if not df.empty:
        display_columns = [
            "month", "year", "transaction_type", "beneficiary_name", "beneficiary_tin",
            "item", "item_cost", "item_description", "vat_status", "invoice_reference",
            "transaction_date", "consumption_state", "consumption_lga", "supplier_name",
            "supplier_tin"
        ]
        st.dataframe(df[[c for c in display_columns if c in df.columns]], use_container_width=True)
    else:
        st.info("No records yet.")
except Exception as error:
    st.error(f"Unable to load stored VAT records: {error}")

# ------------------------------------------------------------
# REV360 WORKBOOK GENERATION — ONLY RUN WHEN EXPORT IS REQUESTED
# ------------------------------------------------------------
def generate_excel(data):
    workbook = load_workbook(TEMPLATE_PATH)

    # Schedule A — Sales
    ws = workbook["A_SALES"]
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

    # Schedule C — Domestic purchases; formula column K is preserved.
    ws = workbook["C_PURCHASES"]
    for row in range(14, 1014):
        for col in range(2, 11):
            ws.cell(row, col).value = None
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

    # Schedule D — Imports; formula columns L, N and Q are preserved.
    ws = workbook["D_IMPORTS"]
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

    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    workbook.close()
    return output.getvalue()


st.subheader("📥 Export")
if st.button("Prepare Rev360 VAT Excel"):
    if df.empty:
        st.warning("There are no VAT records to export.")
    else:
        try:
            with st.spinner("Preparing your Rev360 workbook. This may take a few seconds..."):
                excel_bytes = generate_excel(df.to_dict(orient="records"))
            st.download_button(
                label="Download Rev360 VAT Filing Workbook",
                data=excel_bytes,
                file_name=f"semiloge_rev360_vat_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception as error:
            st.error(f"Unable to generate the VAT workbook: {error}")

# ------------------------------------------------------------
# CLEAR RECORDS — RETAINED, WITH CONFIRMATION
# ------------------------------------------------------------
with st.expander("Danger zone — clear all VAT records"):
    st.warning("This permanently deletes every VAT record. Use only if you are certain.")
    confirm_clear = st.checkbox("I understand that this will delete all records.", key="confirm_clear_records")
    if st.button("Clear All Records", disabled=not confirm_clear):
        try:
            conn.execute("DELETE FROM vat_records")
            conn.commit()
            st.success("All VAT records have been cleared.")
            st.rerun()
        except sqlite3.Error as error:
            st.error(f"Unable to clear records: {error}")
