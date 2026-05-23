"""
OT Form Converter
Extracts OT data from one or more OT forms (.xlsx, .xls, .pdf)
and writes a single combined "OT report converted.xlsx" in the target format.

Usage:
    python convert_ot.py <file1> [file2] [file3] ...

The script auto-detects format from the file extension.
For .xls files it requires LibreOffice to be installed (for conversion to .xlsx).
For .pdf files it requires pdftotext (poppler-utils).
"""

import sys
import os
import re
import datetime
import subprocess
import tempfile
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────
# TARGET FORMAT COLUMNS
# ─────────────────────────────────────────────────────────────────
HEADERS = [
    'Work Date', 'User', 'User Code', 'Start', 'End',
    'OT Workday Effort', 'Holiday Effort', 'OT Holiday Effort', 'Effort',
    'Name - Surname', 'Shift Employee', 'Project Code',
    'Memo', 'Job Task', 'Status (Sup, PM)', 'Created At',
    'Project PM', 'Approver', 'Approve Reason', 'SR', 'File',
    'HR Approve Status', 'HR Approver', 'HR Approve Date', 'HR Approve Reason',
    'Edited By', 'Edited At', 'Edit Reason',
]

# ─────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────
def time_to_str(t):
    if pd.isna(t):
        return ''
    if isinstance(t, (datetime.time, datetime.datetime)):
        return t.strftime('%H:%M')
    return str(t)

def smart_round(v):
    """Round to nearest 0.5 to preserve half-hour OT values."""
    return round(float(v) * 2) / 2

def _make_record(work_date, user, user_code, start, end,
                 ot_wd, holiday, ot_hol, effort, name, proj, sr):
    base = {h: '' for h in HEADERS}
    base.update({
        'Work Date': work_date,
        'User': user,
        'User Code': user_code,
        'Start': start,
        'End': end,
        'OT Workday Effort': ot_wd,
        'Holiday Effort': holiday,
        'OT Holiday Effort': ot_hol,
        'Effort': effort,
        'Name - Surname': name,
        'Shift Employee': 0,
        'Project Code': proj,
        'SR': sr,
    })
    return base

def derive_username(filepath, emp_name_thai):
    """
    Try to derive a system username from the filename.
    e.g. OT_Form_02607_Rungwit.xlsx  →  rungwit
         OT Form(rattapol).pdf       →  rattapol
    Falls back to the first word of the romanised name if nothing found.
    """
    basename = os.path.splitext(os.path.basename(filepath))[0]
    # Look for a word that is purely ASCII letters (likely the English name)
    words = re.findall(r'[A-Za-z]+', basename)
    candidates = [w.lower() for w in words if len(w) > 2
                  and w.lower() not in ('ot', 'form', 'report', 'file', 'dec', 'jan',
                                        'feb', 'mar', 'apr', 'may', 'jun',
                                        'jul', 'aug', 'sep', 'oct', 'nov')]
    return candidates[-1] if candidates else 'unknown'

# ─────────────────────────────────────────────────────────────────
# XLSX / XLS EXTRACTOR
# ─────────────────────────────────────────────────────────────────
def extract_xlsx_records(path):
    # Convert .xls → .xlsx on the fly if needed
    work_path = path
    tmp_file = None
    if path.lower().endswith('.xls'):
        tmp_dir = tempfile.mkdtemp()
        result = subprocess.run(
            ['soffice', '--headless', '--convert-to', 'xlsx', path, '--outdir', tmp_dir],
            capture_output=True, text=True
        )
        base = os.path.splitext(os.path.basename(path))[0]
        work_path = os.path.join(tmp_dir, base + '.xlsx')
        if not os.path.exists(work_path):
            raise RuntimeError(f"LibreOffice conversion failed for {path}:\n{result.stderr}")

    sheets = pd.read_excel(work_path, sheet_name=None, header=None)
    fs = sheets['1.แบบยินยอมและขอเบิก']

    emp_name = str(fs.iloc[2, 2]).strip()
    emp_code = str(int(fs.iloc[2, 21])).zfill(5)
    username = derive_username(path, emp_name)

    records = []
    for i in range(6, len(fs)):
        r = fs.iloc[i]
        dv = r[2]
        if pd.notna(dv) and isinstance(dv, (datetime.datetime, datetime.date)):
            dt = dv if isinstance(dv, datetime.datetime) else datetime.datetime.combine(dv, datetime.time())
            fhr = smart_round(r[11]) if pd.notna(r[11]) else 0
            records.append(_make_record(
                work_date=dt.strftime('%a %d-%b-%Y'),
                user=username,
                user_code=emp_code,
                start=time_to_str(r[3]),
                end=time_to_str(r[4]),
                ot_wd=fhr if pd.notna(r[8]) else 0,
                holiday=fhr if pd.notna(r[9]) else 0,
                ot_hol=fhr if pd.notna(r[10]) else 0,
                effort=fhr,
                name=emp_name,
                proj=str(r[6]).strip() if pd.notna(r[6]) else '',
                sr=str(r[5]).strip() if pd.notna(r[5]) else '',
            ))
    return records

# ─────────────────────────────────────────────────────────────────
# PDF EXTRACTOR
# ─────────────────────────────────────────────────────────────────
def extract_pdf_records(path):
    result = subprocess.run(['pdftotext', path, '-'], capture_output=True, text=True)
    text = result.stdout

    name_m = re.search(r'พนักงำนชื่ อ\s+(.+?)\s+ตำแหน่', text, re.DOTALL)
    emp_name = name_m.group(1).strip() if name_m else ''
    code_m = re.search(r'รหัสพนักงำน\s*(\d+)', text)
    emp_code = code_m.group(1).strip().zfill(5) if code_m else ''
    username = derive_username(path, emp_name)

    # For HR values appear after "Level" keyword
    fhr_m = re.search(r'Level\s+([\d\.\s]+?)วันใน', text, re.DOTALL)
    fhr_vals = [float(v) for v in re.findall(r'\d+(?:\.\d+)?', fhr_m.group(1))] if fhr_m else []

    day_map = {
        'จันทร์': 'Mon', 'อังคาร': 'Tue', 'พุธ': 'Wed', 'พฤหัส': 'Thu',
        'ศุกร์': 'Fri', 'เสาร์': 'Sat', 'อาทิตย์': 'Sun',
    }
    row_re = re.compile(
        r'(\d+)\s+(จันทร์|อังคาร|พุธ|พฤหัส|ศุกร์|เสาร์|อาทิตย์)'
        r'\s+(\d{2}/\d{2}/\d{4})\s+(\d+:\d+)\s+(\d+:\d+)'
        r'\s+(\S+)\s+(\S+)\s+(\d+:\d+)\s+(\d+:\d+)'
    )

    records = []
    for m in row_re.finditer(text):
        idx = int(m.group(1)) - 1
        thai_day = m.group(2)
        dt = datetime.datetime.strptime(m.group(3), '%d/%m/%Y')
        fhr = fhr_vals[idx] if idx < len(fhr_vals) else 0
        is_hol = thai_day in ('เสาร์', 'อาทิตย์')
        records.append(_make_record(
            work_date=f"{day_map.get(thai_day, thai_day)} {dt.strftime('%d-%b-%Y')}",
            user=username,
            user_code=emp_code,
            start=m.group(4),
            end=m.group(5),
            ot_wd=0 if is_hol else fhr,
            holiday=0,
            ot_hol=fhr if is_hol else 0,
            effort=fhr,
            name=emp_name,
            proj=m.group(7),
            sr=m.group(6),
        ))
    return records

# ─────────────────────────────────────────────────────────────────
# WRITE OUTPUT EXCEL
# ─────────────────────────────────────────────────────────────────
EMP_COLORS = [
    'EBF3FB',  # light blue
    'EBF8F1',  # light green
    'FDF5E6',  # light orange
    'F9EBF8',  # light purple
    'FFF3E0',  # light yellow
]
CENTER_COLS = {
    'Work Date', 'User', 'User Code', 'Start', 'End',
    'OT Workday Effort', 'Holiday Effort', 'OT Holiday Effort',
    'Effort', 'Shift Employee', 'Project Code', 'SR',
}
COL_WIDTHS = {
    'Work Date': 18, 'User': 12, 'User Code': 11, 'Start': 8, 'End': 8,
    'OT Workday Effort': 17, 'Holiday Effort': 15, 'OT Holiday Effort': 17,
    'Effort': 8, 'Name - Surname': 26, 'Shift Employee': 15,
    'Project Code': 14, 'Memo': 28, 'Job Task': 20, 'Status (Sup, PM)': 16,
    'Created At': 14, 'Project PM': 14, 'Approver': 14, 'Approve Reason': 16,
    'SR': 12, 'File': 10, 'HR Approve Status': 17, 'HR Approver': 13,
    'HR Approve Date': 16, 'HR Approve Reason': 16, 'Edited By': 11,
    'Edited At': 11, 'Edit Reason': 13,
}

def write_output(all_records, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = 'OT Report'

    thin = Side(style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    hdr_font  = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    hdr_fill  = PatternFill('solid', start_color='1F4E79')
    hdr_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    data_font = Font(name='Arial', size=10)
    c_align   = Alignment(horizontal='center', vertical='center')
    l_align   = Alignment(horizontal='left',   vertical='center')

    for ci, h in enumerate(HEADERS, 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font      = hdr_font
        cell.fill      = hdr_fill
        cell.alignment = hdr_align
        cell.border    = border

    # Assign a color per unique employee
    seen_users = []
    user_fill = {}
    for rec in all_records:
        u = rec['User']
        if u not in user_fill:
            color = EMP_COLORS[len(seen_users) % len(EMP_COLORS)]
            user_fill[u] = PatternFill('solid', start_color=color)
            seen_users.append(u)

    for ri, rec in enumerate(all_records, 2):
        row_fill = user_fill.get(rec['User'])
        for ci, h in enumerate(HEADERS, 1):
            v = rec.get(h, '')
            cell = ws.cell(row=ri, column=ci, value=v)
            cell.font      = data_font
            cell.border    = border
            cell.fill      = row_fill
            cell.alignment = c_align if h in CENTER_COLS else l_align
            # Keep User Code as text to preserve leading zeros
            if h == 'User Code':
                cell.number_format = '@'

    for ci, h in enumerate(HEADERS, 1):
        ws.column_dimensions[get_column_letter(ci)].width = COL_WIDTHS.get(h, 12)

    ws.row_dimensions[1].height = 32
    ws.freeze_panes = 'A2'

    wb.save(output_path)

# ─────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────
def main(input_files, output_path='OT report converted.xlsx'):
    all_records = []
    for f in input_files:
        ext = os.path.splitext(f)[1].lower()
        print(f"Processing: {os.path.basename(f)}")
        if ext in ('.xlsx', '.xls'):
            recs = extract_xlsx_records(f)
        elif ext == '.pdf':
            recs = extract_pdf_records(f)
        else:
            print(f"  Skipped — unsupported format: {ext}")
            continue
        print(f"  → {len(recs)} records extracted")
        all_records.extend(recs)

    if not all_records:
        print("No records found. Nothing written.")
        return

    write_output(all_records, output_path)
    print(f"\nDone. {len(all_records)} total records written to: {output_path}")


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1:])
