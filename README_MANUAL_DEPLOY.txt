SEMILOGE REV360 MANUAL DEPLOYMENT
=================================

UPLOAD/REPLACE ONLY THESE TWO FILES IN THE ROOT OF THE EXISTING GITHUB REPOSITORY:
1. app.py
2. Rev360_VAT.xlsx

DO NOT upload/replace semiloge_vat.db.
DO NOT delete or replace requirements.txt.
DO NOT delete app.1.py or any other existing repository files.

The updated app.py uses the existing semiloge_vat.db in place and performs an additive
SQLite migration on startup. Existing columns and records are preserved. Old records
receive transaction_type='Sales' by the new column default; new invoice/state/LGA fields
remain blank for those historical records.

MANUAL GITHUB STEPS:
1. Open https://github.com/Kunleadegbie/semiloge_vat_form
2. Confirm branch is main.
3. Download a backup copy of semiloge_vat.db from the repository before editing.
4. Upload app.py and Rev360_VAT.xlsx to the repository root, replacing app.py if prompted.
5. Commit directly to main with message: "Upgrade VAT filing export to Rev360 template".
6. Open Streamlit Community Cloud, select the Semiloge app, and wait for the reboot/rebuild.
7. Open https://semiloge.chumcred.com and test one sample Sales record and one sample export.
8. Do not use Clear All Records during testing.

IMPORTANT:
- This package does not contain a replacement production database.
- The new app expects Rev360_VAT.xlsx in the same directory as app.py.
- requirements.txt remains unchanged (streamlit, pandas, openpyxl).
- This upgrade exports Sales to A_SALES, domestic Purchase records to C_PURCHASES,
  and Import records to D_IMPORTS. Other schedules remain as provided by Rev360 and
  are not populated by Semiloge's current data model.
