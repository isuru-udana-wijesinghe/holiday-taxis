# 🚖 Holiday Taxis Invoice Extractor

A Streamlit web app that extracts data from Holiday Taxis PDF invoices (in a ZIP) and produces a formatted Excel file.

## Features
- Upload a ZIP of PDF invoices
- Supports both the legacy invoice layout and the new VAT tax invoice layout
- Handles spaced-out PDF text rendering automatically
- Downloads a formatted, colour-coded Excel file with totals
- Flags invoices with missing data (e.g. "Tax Invoice (Open)" with no invoice number)

## Excel Columns

| Column | Old invoices (`I/…` numbers) | New VAT invoices (`…_JWTI_…` numbers) |
|---|---|---|
| # | Row number | Row number |
| Tour No | Tour Number | Tour No |
| Invoice No | Invoice No | Tax Invoice No. |
| Invoice Date | Date | Date of Invoice |
| Transfer On | From Date | Date in the description (e.g. "… ON 21ST NOV 2026" → `21/11/2026`); **blank** if the description has no date |
| Description | Description | Description of Goods or Services |
| Guest / Group Name | Guest/Group Name | Guest/Group Name (including names that wrap onto a second line) |
| Agent Ref | Agent Ref | Agent Reference |
| Amount | Invoice Total (incl. VAT) | Total Amount including VAT |
| Curr. | `USD` | `USD` |
| Source File | PDF file name | PDF file name |

A **TOTAL** row at the bottom sums the Amount column.

Notes on new-invoice dates:
- Transfer On is always `dd/mm/yyyy`. When the description gives a day and
  month but no year ("ON 10TH NOV"), the year is taken from the invoice date.
- New invoices print dates month-first, so a numeric date in the description
  ("ON 11/05/2026") is read as 5 Nov 2026, and Invoice Date is shown exactly
  as printed on the invoice (`mm/dd/yyyy`).

## Files
```
app.py            ← Main Streamlit application
requirements.txt  ← Python dependencies
```

PDF text extraction uses `pdftotext` (poppler) when that binary is available,
and falls back to the pure-Python `pdfminer.six` otherwise — so no system
packages are needed to deploy. Fields whose position on the page matters
(Description, old-invoice Amount, Guest Name) are always read with
`pdfminer.six` layout analysis, so both setups produce the same Excel.

## Deploy to Streamlit Community Cloud (Free)

1. **Push to GitHub**
   - Create a new GitHub repository (public or private)
   - Upload these 2 files: `app.py`, `requirements.txt`

2. **Deploy on Streamlit Cloud**
   - Go to [share.streamlit.io](https://share.streamlit.io)
   - Sign in with GitHub
   - Click **"New app"**
   - Select your repository and set **Main file path** to `app.py`
   - Click **Deploy** — done! You'll get a public URL like `https://yourapp.streamlit.app`

## Run Locally
```bash
pip install -r requirements.txt

# Optional — sharper extraction if poppler is installed:
# sudo apt install poppler-utils   # Linux / WSL
# brew install poppler             # macOS

streamlit run app.py
```
