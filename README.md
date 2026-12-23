# BRS & Cashflow Dashboard

Streamlit dashboard for the supplied BSNL BRS / Cashflow workbook.

## Files
- `app.py` — Streamlit application.
- `requirements.txt` — Python dependencies.
- `GOOGLESHEET BRS _ CASHFLOW 2026-27 NOVEMBER2026 19-12-2026 430PM.xlsx` — bundled default workbook.

## Run locally
```bash
python -m venv .venv
# Windows:
.venv\\Scripts\\activate
# macOS/Linux:
source .venv/bin/activate

pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud
1. Create a GitHub repository.
2. Upload all files in this folder to the repository root.
3. In Streamlit Community Cloud, choose **New app**, select the repository and branch, and set the main file to `app.py`.
4. Deploy.

You can also upload a later `.xlsx` workbook from the sidebar. The app reads saved formula results (Excel's calculation cache), so recalculate and save the workbook in Excel before uploading after editing figures.

## Workbook mapping
- BA sheets: `CIRCLE OFFICE`, `AHMEDNAGAR`, `AMRAVATI`, `AURANAGABAD`, `CHANDRAPUR`, `JALGAON`, `KALYAN`, `KOLHAPUR`, `NAGPUR`, `NANDED`, `NASHIK`, `GOA`, `PUNE`, `SATARA`, `SOLAPUR`, `WZBCCS PUNE`, `TELECOM FACTORY`, `MTNL`.
- BA cashflow format: heading at row 2; data through the detected `Total` row.
- BA ageing format: heading at row 59; data through the detected `Total` row.
- Consolidated cashflow format: headings at `CASHFLOW!A6:W6`; BA values are sourced from each BA sheet's cashflow `Total` row.
- Consolidated ageing format: headings at `CASHFLOW!A48:U48`; BA values are sourced from each BA sheet's ageing `Total` row.
- The consolidated view retains BA serial number, BA code and BA name from the existing CASHFLOW sheet and recomputes the displayed grand total from BA totals.

This iteration is a read-only dashboard: it does not write consolidated values back to the original workbook or alter the workbook's Excel layout/formulas.
