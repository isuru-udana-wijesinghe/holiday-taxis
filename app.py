import streamlit as st
import zipfile
import io
import os
import re
import shutil
import subprocess
import tempfile
import glob
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Page config ────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Holiday Taxis · Invoice Extractor",
    page_icon="🚖",
    layout="centered",
)

# ── Custom CSS ─────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Serif+Display:ital@0;1&family=DM+Sans:wght@300;400;500;600&display=swap');

html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}

/* Dark navy background */
.stApp {
    background: #0a0f1e;
    color: #e8eaf0;
}

/* Hide default streamlit chrome */
#MainMenu, footer, header { visibility: hidden; }

/* Hero section */
.hero {
    text-align: center;
    padding: 3rem 1rem 2rem;
}
.hero-badge {
    display: inline-block;
    background: rgba(255,180,50,0.12);
    border: 1px solid rgba(255,180,50,0.3);
    color: #ffb432;
    font-size: 0.72rem;
    font-weight: 600;
    letter-spacing: 0.15em;
    text-transform: uppercase;
    padding: 0.3rem 1rem;
    border-radius: 100px;
    margin-bottom: 1.2rem;
}
.hero h1 {
    font-family: 'DM Serif Display', serif;
    font-size: 2.8rem;
    font-weight: 400;
    color: #ffffff;
    line-height: 1.15;
    margin: 0 0 0.8rem;
}
.hero h1 em {
    font-style: italic;
    color: #ffb432;
}
.hero p {
    color: #8892a4;
    font-size: 1rem;
    font-weight: 300;
    max-width: 480px;
    margin: 0 auto;
    line-height: 1.6;
}

/* Upload card */
.upload-card {
    background: #111827;
    border: 1px solid #1e293b;
    border-radius: 16px;
    padding: 2rem;
    margin: 1.5rem 0;
}

/* Streamlit uploader override */
[data-testid="stFileUploader"] {
    background: #0d1526;
    border: 2px dashed #1e3a5f;
    border-radius: 12px;
    transition: border-color 0.2s;
}
[data-testid="stFileUploader"]:hover {
    border-color: #ffb432;
}
[data-testid="stFileUploader"] label {
    color: #8892a4 !important;
}

/* Stat cards */
.stats-row {
    display: flex;
    gap: 1rem;
    margin: 1.5rem 0;
}
.stat-card {
    flex: 1;
    background: #111827;
    border: 1px solid #1e293b;
    border-radius: 12px;
    padding: 1.2rem 1rem;
    text-align: center;
}
.stat-value {
    font-family: 'DM Serif Display', serif;
    font-size: 2rem;
    color: #ffb432;
    line-height: 1;
    margin-bottom: 0.3rem;
}
.stat-label {
    font-size: 0.78rem;
    color: #8892a4;
    font-weight: 500;
    letter-spacing: 0.05em;
    text-transform: uppercase;
}

/* Progress area */
.log-box {
    background: #060c18;
    border: 1px solid #1e293b;
    border-radius: 10px;
    padding: 1rem 1.2rem;
    font-family: 'DM Sans', monospace;
    font-size: 0.82rem;
    color: #4ade80;
    max-height: 220px;
    overflow-y: auto;
    line-height: 1.7;
}

/* Buttons */
.stButton > button {
    background: linear-gradient(135deg, #ffb432, #ff8c00);
    color: #0a0f1e;
    font-weight: 600;
    font-family: 'DM Sans', sans-serif;
    border: none;
    border-radius: 10px;
    padding: 0.65rem 2rem;
    font-size: 0.95rem;
    width: 100%;
    cursor: pointer;
    transition: opacity 0.2s, transform 0.1s;
}
.stButton > button:hover {
    opacity: 0.9;
    transform: translateY(-1px);
}

/* Download button */
[data-testid="stDownloadButton"] > button {
    background: linear-gradient(135deg, #22c55e, #16a34a);
    color: white;
    font-weight: 600;
    font-family: 'DM Sans', sans-serif;
    border: none;
    border-radius: 10px;
    padding: 0.65rem 2rem;
    font-size: 0.95rem;
    width: 100%;
}

/* Alert boxes */
.success-box {
    background: rgba(34,197,94,0.08);
    border: 1px solid rgba(34,197,94,0.25);
    border-radius: 10px;
    padding: 1rem 1.2rem;
    color: #4ade80;
    font-size: 0.9rem;
    margin: 1rem 0;
}
.warning-box {
    background: rgba(251,191,36,0.08);
    border: 1px solid rgba(251,191,36,0.25);
    border-radius: 10px;
    padding: 1rem 1.2rem;
    color: #fbbf24;
    font-size: 0.9rem;
    margin: 0.5rem 0;
}
.divider {
    border: none;
    border-top: 1px solid #1e293b;
    margin: 1.5rem 0;
}
.section-title {
    font-size: 0.78rem;
    font-weight: 600;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    color: #8892a4;
    margin-bottom: 0.8rem;
}
</style>
""", unsafe_allow_html=True)

# ── Extraction logic ────────────────────────────────────────────────────────────

_HAS_PDFTOTEXT = shutil.which('pdftotext') is not None

def extract_text(pdf_bytes):
    # Prefer poppler's pdftotext when the binary is around (best fidelity for
    # these invoices), else fall back to pure-Python pdfminer.six so the app
    # needs no system packages on hosts like Streamlit Cloud.
    if _HAS_PDFTOTEXT:
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
            f.write(pdf_bytes)
            tmp = f.name
        try:
            result = subprocess.run(['pdftotext', tmp, '-'],
                                    capture_output=True, text=True)
            return result.stdout
        finally:
            os.unlink(tmp)

    from pdfminer.high_level import extract_text as pdfminer_extract_text
    return pdfminer_extract_text(io.BytesIO(pdf_bytes))

def _text_lines(obj):
    from pdfminer.layout import LTTextLine
    if isinstance(obj, LTTextLine):
        yield obj
    elif hasattr(obj, '__iter__'):
        for child in obj:
            yield from _text_lines(child)

def _invoice_total(lines, hdr):
    # Old layout: the gross total sits on the same row as the "Invoice" /
    # "Invoice Total: USD" label, at the right-hand edge. Reading it by
    # position avoids pdftotext's reordering of the totals block, which made
    # the net (pre-VAT) value look like the total.
    label = next((l for l, t in lines
                  if re.match(r'Invoice(\s+Total)?\b', t) and l.y1 < hdr.y0), None)
    if label is None:
        return 0.0
    row = [l for l, t in lines
           if re.fullmatch(_MONEY_RE, t) and l.x0 > label.x0
           and l.y0 < label.y1 - 2 and l.y1 > label.y0 + 2]
    if not row:
        return 0.0
    return float(max(row, key=lambda l: l.x1).get_text().strip().replace(',', ''))

def _despace(s):
    # Old invoices draw the name letter by letter: pdfminer yields
    # "M r s   h e i d i   g a l l a g h e r" (1 space inside a word, 3+
    # between words). Rebuild words from that spacing instead of guessing
    # word breaks from capital letters, which fails for all-caps/lowercase.
    s = s.strip()
    if is_spaced(s):
        s = ' '.join(w.replace(' ', '') for w in re.split(r'\s{2,}', s))
    s = re.sub(r'\s+', ' ', s)
    return re.sub(r'(?<=\w)- (?=\w)', '-', s)   # "Adina- Cristina" -> "Adina-Cristina"

def _guest_name(lines):
    # Old layout: label "Guest/Group" with "Name" underneath on the left; the
    # value (": ...") sits to the right, vertically between the two.
    label = next((l for l, t in lines if re.sub(r'\s', '', t).startswith('Guest/Group')), None)
    if label is None:
        return ''
    if re.sub(r'\s', '', label.get_text()) == 'Guest/GroupName':
        # New layout: ": Herr Sivabalan Balasubramaniam" on the label's row,
        # long names wrap onto indented lines below it ("Pecnik"), above the
        # next label ("Agent Code").
        first = next((l for l, t in lines if t.startswith(':') and l.x0 > label.x1
                      and abs(l.y0 - label.y0) < 3), None)
        if first is None:
            return ''
        below = [l.y1 for l, t in lines if abs(l.x0 - label.x0) < 3 and l.y1 < label.y0]
        stop = max(below) if below else first.y0 - 30
        parts = [first.get_text().strip()[1:]] + [
            t for l, t in sorted(lines, key=lambda lt: -lt[0].y1)
            if l.x0 > first.x0 and stop < l.y0 and l.y1 < first.y0 + 1]
        return re.sub(r'\s+', ' ', ' '.join(parts)).strip().rstrip(' /')
    name_lbl = next((l for l, t in lines if re.sub(r'\s', '', t) == 'Name'
                     and abs(l.x0 - label.x0) < 3 and 0 < label.y0 - l.y0 < 20), None)
    mid = (label.y1 + (name_lbl.y0 if name_lbl else label.y0)) / 2
    values = [l for l, t in lines if t.startswith(':') and l.x0 > label.x1
              and abs((l.y0 + l.y1) / 2 - mid) < 10]
    if not values:
        return ''
    best = min(values, key=lambda l: abs((l.y0 + l.y1) / 2 - mid))
    return _despace(best.get_text().strip()[1:])

def extract_layout_fields(pdf_bytes):
    """Fields that need on-page positions: 'description' and, for old
    invoices, 'invoice_total' and 'guest_name'."""
    # The description cell shares text lines with neighbouring columns (From/To
    # dates, Units) and wraps unpredictably, so plain text extraction mangles
    # it. Instead, keep only the characters that sit inside the Description
    # column, between its header row and the "Total..." block below.
    from pdfminer.high_level import extract_pages
    from pdfminer.layout import LTChar
    out = {'description': '', 'invoice_total': 0.0, 'guest_name': ''}
    try:
        for page in extract_pages(io.BytesIO(pdf_bytes)):
            lines = [(l, l.get_text().strip()) for l in _text_lines(page)]
            hdr = next((l for l, t in lines if t.startswith('Description')), None)
            if hdr is None:
                continue
            out['invoice_total'] = _invoice_total(lines, hdr)
            out['guest_name'] = _guest_name(lines)
            same_row = lambda l: abs(l.y0 - hdr.y0) < 3
            right_hdr = next((l for l, t in lines
                              if re.match(r'(Units|Quantity)\b', t) and same_row(l)), None)
            right = right_hdr.x0 - 1 if right_hdr else hdr.x1 + 100
            if 'Goods' in hdr.get_text():
                # New layout: text starts left of its centred header, right
                # after the "Reference" column.
                ref_hdr = next((l for l, t in lines
                                if t == 'Reference' and same_row(l)), None)
                left = ref_hdr.x1 + 1 if ref_hdr else hdr.x0 - 60
            else:
                left = hdr.x0 - 2
            totals = [l.y1 for l, t in lines if t.startswith('Total') and l.y1 < hdr.y0]
            bottom = max(totals) if totals else 0

            rows = []
            for l, _ in lines:
                if not (bottom < l.y0 < hdr.y0 - 1):
                    continue
                chars, keep = [], False
                for ch in l:
                    if isinstance(ch, LTChar):
                        keep = ch.x0 >= left and ch.x1 <= right
                    if keep:
                        chars.append(ch.get_text())
                s = re.sub(r'\s+', ' ', ''.join(chars)).strip()
                if s:
                    rows.append((-l.y1, l.x0, s))
            out['description'] = ' '.join(s for _, _, s in sorted(rows))
            return out
    except Exception:
        pass
    return out

_MONTHS = {m: i for i, m in enumerate(
    ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN',
     'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'], 1)}

def date_from_description(desc, invoice_date=''):
    """Service date written in a new-format description, as dd/mm/yyyy, or ''
    when the description has no usable date.

    "... ON 21ST NOV 2026" / "TRANSFER ON 23RD NOV 2026 BY CAR" -> 21/11/2026.
    "ON 12TH NOV" (no year) takes the year from invoice_date (mm/dd/yyyy on
    new invoices), stepping back a year for e.g. a Dec transfer invoiced in Jan.
    Numeric dates ("ON 11/05/2026") follow the new invoices' month-first
    convention.
    """
    m = re.search(r'\b(\d{1,2})\s*(?:ST|ND|RD|TH)?\s+([A-Z]{3})[A-Z]*\.?,?(?:\s+(\d{4}))?\b',
                  desc, re.I)
    if m and m.group(2).upper() in _MONTHS:
        day, month, year = int(m.group(1)), _MONTHS[m.group(2).upper()], m.group(3)
        if not year:
            inv = re.fullmatch(r'(\d{2})/\d{2}/(\d{4})', invoice_date or '')
            if not inv:
                return ''
            year = int(inv.group(2)) - (1 if month - int(inv.group(1)) > 6 else 0)
        return f"{day:02d}/{month:02d}/{year}"
    m = re.search(r'\b(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})\b', desc)
    if m:
        return f"{int(m.group(2)):02d}/{int(m.group(1)):02d}/{m.group(3)}"
    return ''

def is_spaced(s):
    tokens = s.split()
    return len(tokens) >= 3 and sum(1 for t in tokens if len(t) <= 2) / len(tokens) > 0.5

def collapse_spaced(s):
    collapsed = s.replace(' ', '')
    result = re.sub(r'(?<=[a-z])(?=[A-Z])', ' ', collapsed)
    result = re.sub(r'\.\s*', '. ', result)
    return result.strip()

_DATE_RE = r'\d{2}/\d{2}/\d{4}'
_MONEY_RE = r'\d[\d,]*\.\d{2}'

def is_new_format(text):
    # VAT-era layout (2026+): "Tax Invoice No. : 26NOV_JWTI_49787",
    # "Date of Supply", VAT breakdown. Older invoices use "I/..." numbers.
    return bool(re.search(r'_JWTI_\d+', text) or
                re.search(r'Tax\s+Invoice\s+No\.?\s*:', text, re.I))

def _first(patterns, text, flags=0):
    for p in patterns:
        m = re.search(p, text, flags)
        if m:
            return m.group(1).strip()
    return ''

def parse_new_invoice(text):
    # Labels and values are not always adjacent: pdfminer emits
    # "Guest/Group Name\n\n: Ms X", while pdftotext puts every right-hand
    # value on one line (": JWZTP.. : Ms X : JWDILH.. : HYE-..."). Each field
    # therefore tries the label form first, then the value-sequence form.
    inv_no = _first([r'\b([A-Z0-9]+_JWTI_\d+)\b',
                     r'Tax\s+Invoice\s+No\.?\s*:\s*(\S+)'], text)
    date = _first([r'Date\s+of\s+Invoice\s*:\s*(' + _DATE_RE + ')'], text)

    tour_no = _first([r'\b(JWZTP\d+)\b'], text)
    if not tour_no:
        tm = re.search(r'J\s*W\s*Z\s*T\s*P\s*[\d\s]+', text)
        tour_no = re.sub(r'\s', '', tm.group(0)) if tm else ''

    guest_name = _first([r'Guest\s*/\s*Group\s+Name\s*:[ \t]*([^\n:]*\S)',
                         r'JWZTP\d+\s*:\s*([^:\n]+?)\s*:\s*JWDILH'], text)
    if guest_name and is_spaced(guest_name):
        guest_name = collapse_spaced(guest_name)

    # pdfminer may separate the ":" from its value ("JWDILH014\n\nINTEC-297..."),
    # so the colon is optional in the fallback; the hyphen keeps it specific.
    agent_ref = _first([r'Agent\s+Reference\s*:[ \t]*([A-Z0-9][\w\-/]*)',
                        r'JWDILH\w*\s*:?\s*([A-Z0-9]+-[\w\-/]+)'], text)

    # The totals block lists: value of supply, VAT, total incl. VAT. Find the
    # first three amounts after it that add up, so layout order can't fool us.
    amount = 0.0
    tv = re.search(r'Total\s+Value\s+of\s+Supply', text, re.I)
    if tv:
        nums = [float(n.replace(',', ''))
                for n in re.findall(_MONEY_RE, text[tv.end():])]
        for i in range(len(nums) - 2):
            a, b, c = nums[i:i + 3]
            if abs(a + b - c) < 0.015:
                amount = c
                break
        if not amount and nums:
            amount = max(nums[:3])

    return {
        'inv_no': inv_no, 'date': date, 'tour_no': tour_no,
        'agent_ref': agent_ref, 'guest_name': guest_name,
        'amount': amount,
    }

def parse_invoice(text, filename, pdf_bytes=None):
    legacy = parse_legacy_invoice(text, filename)
    layout = extract_layout_fields(pdf_bytes) if pdf_bytes else {}
    legacy['description'] = layout.get('description', '')
    if not is_new_format(text):
        # Old layout: Transfer On = "From Date", Invoice Date = "Date".
        if layout.get('invoice_total'):
            legacy['amount'] = layout['invoice_total']
        if layout.get('guest_name'):
            legacy['guest_name'] = layout['guest_name']
        return legacy
    rec = parse_new_invoice(text)
    # Any field the new parser couldn't find falls back to the legacy guess.
    for k, v in rec.items():
        if v:
            legacy[k] = v
    # New layout: Invoice Date = "Date of Invoice"; Transfer On is only the
    # service date written in the description (e.g. "... ON 21ST NOV 2026"),
    # left blank when the description has none.
    legacy['transfer_on'] = date_from_description(legacy['description'], rec['date'])
    # New invoices print "Date of Invoice" month-first (11/27/2026); show it
    # day-first like the old invoices and Transfer On.
    dm = re.fullmatch(r'(\d{2})/(\d{2})/(\d{4})', rec['date'] or '')
    if dm:
        legacy['date'] = f"{dm.group(2)}/{dm.group(1)}/{dm.group(3)}"
    if layout.get('guest_name'):
        legacy['guest_name'] = layout['guest_name']
    return legacy

def parse_legacy_invoice(text, filename):
    lines = text.split('\n')
    # pdftotext may put several values on one line (": I/65772/46981 : 05/08/2026"),
    # so split them apart.
    vals = [v.strip() for line in lines if line.strip().startswith(': ')
            for v in re.split(r'(?:^|\s+):\s+', line.strip()[2:]) if v.strip()]

    # pdfminer keeps "Label : value" on a single line where pdftotext splits it.
    # Append those after the primary candidates so they only fill fields that
    # would otherwise stay blank.
    for line in lines:
        s = line.strip()
        if s.startswith(': '):
            continue
        m = re.match(r'^[^:]{0,40}:\s*(\S.*)$', s)
        if m:
            vals.append(m.group(1).strip())

    inv_no = date = tour_no = agent_ref = guest_name = ''
    transfer_on = ''

    for v in vals:
        # Collapse all whitespace for code-like fields (handles spaced-out rendering)
        cv = re.sub(r'\s+', '', v)
        if not inv_no and re.match(r'I/[\d/]+', cv):
            inv_no = cv
        elif not date and re.match(r'\d{2}/\d{2}/\d{4}$', cv):
            date = cv
        elif not tour_no and re.match(r'JWZTP\d+', cv, re.I):
            tour_no = cv
        elif not agent_ref and re.match(r'[A-Z0-9]+-\d+', cv) and 'JWDILH' not in cv:
            agent_ref = cv
        elif not guest_name:
            if re.match(r'(?:Mr|Mrs|Ms|Miss|Herr|Frau|Dhr|M\b|DR|MR|MRS|MS)\b', v, re.I):
                guest_name = collapse_spaced(v) if is_spaced(v) else v
            elif is_spaced(v) and re.match(r'[A-Z][a-z\s\.]+', collapse_spaced(v)):
                candidate = collapse_spaced(v)
                if re.match(r'(?:Herr|Frau|Dhr|Mr|Mrs)', candidate):
                    guest_name = candidate

    if not tour_no:
        tm2 = re.search(r'J\s*W\s*Z\s*T\s*P\s*[\d\s]+', text)
        if tm2:
            tour_no = re.sub(r'\s', '', tm2.group(0))

    tm = re.search(r'(\d{2}/\d{2}/\d{4})\s+\d{2}/\d{2}/\d{4}', text)
    transfer_on = tm.group(1) if tm else date

    amount = 0.0
    am = re.search(r'(?:Total\s+Amount|Invoice\s*Total)[:\s]*USD\s*([\d,]+\.?\d*)', text)
    if not am: am = re.search(r'\bUSD\b\s*\n\s*([\d,]+\.?\d*)', text)
    if not am: am = re.search(r'USD\s+([\d,]+\.\d{2})\s', text)
    if am:
        try: amount = float(am.group(1).replace(',', ''))
        except: pass

    return {
        'inv_no': inv_no, 'date': date, 'tour_no': tour_no,
        'agent_ref': agent_ref, 'guest_name': guest_name,
        'transfer_on': transfer_on, 'amount': amount,
        'currency': 'USD', 'filename': filename,
    }

_REQUIRED = [('tour_no', 'Tour No'), ('inv_no', 'Invoice No'),
             ('date', 'Invoice Date'), ('transfer_on', 'Transfer On'),
             ('description', 'Description'), ('guest_name', 'Guest Name'),
             ('agent_ref', 'Agent Ref')]
_MAX_TRANSFER_GAP_DAYS = 60   # sample invoices are billed 0-35 days after the transfer

def record_issues(rec):
    """Problems visible from a single invoice."""
    from datetime import datetime
    issues = [f"Missing {label}" for key, label in _REQUIRED if not rec.get(key)]
    if not rec.get('amount'):
        issues.append("Amount is 0")
    try:
        inv = datetime.strptime(rec['date'], '%d/%m/%Y')
        tr = datetime.strptime(rec['transfer_on'], '%d/%m/%Y')
    except (KeyError, TypeError, ValueError):
        return issues
    gap = (inv - tr).days
    if gap < 0:
        issues.append("Transfer On is after Invoice Date")
    elif gap > _MAX_TRANSFER_GAP_DAYS:
        issues.append(f"Transfer On is {gap} days before Invoice Date")
    return issues

def add_issues(results):
    """Set rec['issues'] on every record, including duplicates across the batch."""
    from collections import defaultdict
    by_inv = defaultdict(list)
    for rec in results:
        if rec.get('inv_no'):
            by_inv[rec['inv_no']].append(rec['filename'])
    for rec in results:
        rec['issues'] = record_issues(rec)
        others = [f for f in by_inv.get(rec.get('inv_no'), []) if f != rec['filename']]
        if others:
            rec['issues'].append(f"Duplicate Invoice No (also in {', '.join(others)})")
    return results

def build_excel(results, month_label=""):
    if any('issues' not in r for r in results):
        add_issues(results)
    wb = Workbook()
    ws = wb.active
    ws.title = "Invoices"

    hdr_fill = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    alt_fill = PatternFill("solid", start_color="EBF3FB", end_color="EBF3FB")
    tot_fill = PatternFill("solid", start_color="BDD7EE", end_color="BDD7EE")
    issue_fill = PatternFill("solid", start_color="FFFF00", end_color="FFFF00")
    thin = Side(style='thin', color="9DC3E6")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    title = f"Holiday Taxis – Invoices{' · ' + month_label if month_label else ''}"
    headers = ['#', 'Tour No', 'Invoice No', 'Invoice Date', 'Transfer On',
               'Description', 'Guest / Group Name', 'Agent Ref',
               'Amount', 'Curr.', 'Source File', 'Issues']
    widths = [5, 15, 20, 13, 13, 45, 32, 20, 12, 8, 30, 45]
    ncols = len(headers)
    amt_col = headers.index('Amount') + 1
    amt_letter = get_column_letter(amt_col)

    ws.merge_cells(f'A1:{get_column_letter(ncols)}1')
    c = ws['A1']
    c.value = title
    c.font = Font(bold=True, size=13, color='FFFFFF', name='Calibri')
    c.fill = PatternFill("solid", start_color="0D3B66", end_color="0D3B66")
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col, value=h)
        cell.font = Font(bold=True, color='FFFFFF', name='Calibri', size=10)
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = bdr
    ws.row_dimensions[2].height = 22

    for i, rec in enumerate(results, 1):
        row = i + 2
        vals = [i, rec['tour_no'], rec['inv_no'], rec['date'],
                rec['transfer_on'], rec.get('description', ''),
                rec['guest_name'], rec['agent_ref'],
                rec['amount'], rec['currency'], rec['filename'],
                '; '.join(rec['issues'])]
        for col, val in enumerate(vals, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = Font(name='Calibri', size=10)
            cell.border = bdr
            if rec['issues']: cell.fill = issue_fill
            elif i % 2 == 0: cell.fill = alt_fill
            if col == 1: cell.alignment = Alignment(horizontal='center')
            elif col == amt_col:
                cell.alignment = Alignment(horizontal='right')
                cell.number_format = '#,##0.00'
            else: cell.alignment = Alignment(horizontal='left')

    tr = len(results) + 3
    for col in range(1, ncols + 1):
        c2 = ws.cell(row=tr, column=col)
        c2.fill = tot_fill; c2.border = bdr
        c2.font = Font(bold=True, name='Calibri', size=10)
    ws.cell(row=tr, column=amt_col - 1).value = 'TOTAL'
    ws.cell(row=tr, column=amt_col - 1).alignment = Alignment(horizontal='right')
    ws.cell(row=tr, column=amt_col).value = f'=SUM({amt_letter}3:{amt_letter}{tr-1})'
    ws.cell(row=tr, column=amt_col).number_format = '#,##0.00'
    ws.cell(row=tr, column=amt_col).alignment = Alignment(horizontal='right')
    ws.cell(row=tr, column=amt_col + 1).value = 'USD'

    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A3'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ── UI ─────────────────────────────────────────────────────────────────────────

st.markdown("""
<div class="hero">
    <div class="hero-badge">🚖 Jetwing Travels · Automation</div>
    <h1>Invoice <em>Extractor</em></h1>
    <p>Upload a ZIP of Holiday Taxis PDF invoices and get a clean, formatted Excel file in seconds.</p>
</div>
""", unsafe_allow_html=True)

st.markdown('<div class="upload-card">', unsafe_allow_html=True)
st.markdown('<div class="section-title">📁 Upload Invoice ZIP</div>', unsafe_allow_html=True)

uploaded = st.file_uploader(
    "Drop your ZIP file here",
    type=["zip"],
    label_visibility="collapsed"
)

month_label = st.text_input(
    "Month label for Excel title (optional)",
    placeholder="e.g. March 2026",
    label_visibility="visible"
)

st.markdown('</div>', unsafe_allow_html=True)

if uploaded:
    st.markdown('<hr class="divider">', unsafe_allow_html=True)

    if st.button("⚡  Extract & Build Excel"):
        results = []
        log_lines = []

        with zipfile.ZipFile(io.BytesIO(uploaded.read())) as zf:
            pdf_names = sorted([n for n in zf.namelist() if n.lower().endswith('.pdf')])

        if not pdf_names:
            st.error("No PDF files found in the ZIP.")
        else:
            progress = st.progress(0, text="Starting extraction…")
            log_placeholder = st.empty()

            uploaded.seek(0)
            with zipfile.ZipFile(io.BytesIO(uploaded.read())) as zf:
                for idx, name in enumerate(pdf_names):
                    pdf_bytes = zf.read(name)
                    text = extract_text(pdf_bytes)
                    rec = parse_invoice(text, os.path.basename(name), pdf_bytes)
                    results.append(rec)

                    status = "⚠" if record_issues(rec) else "✓"

                    log_lines.append(
                        f"{status} {os.path.basename(name):<35} {rec['inv_no']:<22} USD {rec['amount']:>8.2f}"
                    )
                    log_placeholder.markdown(
                        f'<div class="log-box">' + '<br>'.join(log_lines[-12:]) + '</div>',
                        unsafe_allow_html=True
                    )
                    progress.progress((idx + 1) / len(pdf_names),
                                      text=f"Processing {idx+1} of {len(pdf_names)}…")

            progress.progress(1.0, text="Done!")

            # Stats
            add_issues(results)
            flagged = [r for r in results if r['issues']]
            total_amt = sum(r['amount'] for r in results)
            missing = len(flagged)

            st.markdown(f"""
            <div class="stats-row">
                <div class="stat-card">
                    <div class="stat-value">{len(results)}</div>
                    <div class="stat-label">Invoices</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value">${total_amt:,.2f}</div>
                    <div class="stat-label">Total USD</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value">{len(results) - missing}</div>
                    <div class="stat-label">Complete</div>
                </div>
            </div>
            """, unsafe_allow_html=True)

            if flagged:
                from html import escape
                items = ''.join(
                    f'<li><b>{escape(r["filename"])}</b>: {escape("; ".join(r["issues"]))}</li>'
                    for r in flagged)
                st.markdown(
                    f'<div class="warning-box">⚠️ {len(flagged)} invoice(s) need review — '
                    f'highlighted in yellow in the Excel file:<ul style="margin:0.5rem 0 0">'
                    f'{items}</ul></div>',
                    unsafe_allow_html=True
                )
            else:
                st.markdown(
                    '<div class="success-box">✅ All invoices extracted successfully — no issues found.</div>',
                    unsafe_allow_html=True
                )

            # Build & offer Excel download
            excel_buf = build_excel(results, month_label)
            fname = f"Holiday_Taxis_{month_label.replace(' ', '_') if month_label else 'Invoices'}.xlsx"

            st.markdown('<hr class="divider">', unsafe_allow_html=True)
            st.download_button(
                label="⬇️  Download Excel File",
                data=excel_buf,
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

# ── Footer ─────────────────────────────────────────────────────────────────────
st.markdown("""
<div style="text-align:center; padding: 3rem 0 1rem; color: #2d3748; font-size: 0.78rem;">
    Holiday Taxis Invoice Extractor · Powered by Streamlit
</div>
""", unsafe_allow_html=True)
