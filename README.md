# 🚖 Holiday Taxis Invoice Extractor

A Streamlit web app that extracts data from Holiday Taxis PDF invoices (in a ZIP) and produces a formatted Excel file.

## Features
- Upload a ZIP of PDF invoices
- Supports both the legacy invoice layout and the new VAT tax invoice layout
- Handles spaced-out PDF text rendering automatically
- Downloads a formatted, colour-coded Excel file with totals
- Highlights rows that need review in yellow, with the reason in an **Issues** column

## Excel Columns

| Column | Old invoices (`I/…` numbers) | New VAT invoices (`…_JWTI_…` numbers) |
|---|---|---|
| # | Row number | Row number |
| Tour No | Tour Number | Tour No |
| Invoice No | Invoice No | Tax Invoice No. |
| Invoice Date | Date | Date of Invoice (converted from the invoice's month-first `mm/dd/yyyy`) |
| Transfer On | From Date | Date in the description (e.g. "… ON 21ST NOV 2026" → `21/11/2026`); **blank** if the description has no date |
| Description | Description | Description of Goods or Services |
| Guest / Group Name | Guest/Group Name | Guest/Group Name (including names that wrap onto a second line) |
| Agent Ref | Agent Ref | Agent Reference |
| Amount | Invoice Total (incl. VAT) | Total Amount including VAT |
| Curr. | `USD` | `USD` |
| Source File | PDF file name | PDF file name |
| Issues | Why the row is highlighted (blank if none) | Why the row is highlighted (blank if none) |

### Yellow rows

The whole row is filled yellow when the invoice needs checking, and the
**Issues** column says why. A row can have several issues, separated by `;`.

| Check | Issues text |
|---|---|
| A field is blank (Tour No, Invoice No, Invoice Date, Transfer On, Description, Guest Name, Agent Ref), e.g. a "Tax Invoice (Open)" with no invoice number, or a new invoice whose description has no date | `Missing Transfer On`, `Missing Invoice No`, … |
| The amount is 0 | `Amount is 0` |
| The same Invoice No appears in more than one PDF in the upload | `Duplicate Invoice No (also in NOV 262.pdf)` |
| Transfer On is after the Invoice Date | `Transfer On is after Invoice Date` |
| Transfer On is more than 60 days before the Invoice Date (usually a wrong month or year on the invoice) | `Transfer On is 151 days before Invoice Date` |

Rows with no issues keep the normal alternating blue/white shading.

On the app page:
- each invoice in the progress log shows ✓, or ⚠ if it has an issue;
- **Complete** counts the invoices with no issues;
- a yellow box lists every flagged invoice with its reasons. Clicking
  **Download Excel File** reloads the page and clears this list, but the
  same reasons are in the Excel's Issues column.

A **TOTAL** row at the bottom sums the Amount column. All dates are
`dd/mm/yyyy`.

Notes on new-invoice dates:
- New invoices print dates month-first, so "Date of Invoice" `11/27/2026`
  becomes `27/11/2026`, and a numeric date in the description
  ("ON 11/05/2026") is read as 5 Nov 2026.
- When the description gives a day and month but no year ("ON 10TH NOV"),
  Transfer On takes the year from the invoice date.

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
