# GWT Nepal – Transport Booking & Management System

Excel 365 workbook with a management dashboard (KPI cards, bar/column charts, **pie charts and line graph of driver & vehicle use by number of days**, Completed-vs-Approved status split) (Excel Desktop + Excel Online) with Office Scripts and a Power Automate approval flow.

- `workbook/` – ready-to-use `.xlsx` (form, records, driver & vehicle summaries, dashboard, setup)
- `office_scripts/` – paste into Excel ▸ Automate ▸ New script
- `docs/SETUP_AND_POWER_AUTOMATE.md` – setup, business rules, flow design, verification
- `tools/` – Python generator for the workbook (`python tools/build.py out.xlsx`)
- `tests/` – independent pandas cross-checks (run from `tools/` folder: `cp ../tests/*.py . && python test.py`)

Requires: Python 3.10+, `openpyxl`, `pandas`, LibreOffice (tests only).

> Default sheet password is `GWT@2026` – change it before real use. Sample data is fictional; keep the repo **private** if you add real records.
