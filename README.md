# OT Form Converter

Converts one or more MFEC OT forms (`.xlsx`, `.xls`, `.pdf`) into a single
consolidated Excel report in the standard target format.

---

## What it extracts

| Field | Source column in OT form |
|---|---|
| Work Date | ว/ด/ป |
| User | Derived from filename (e.g. `OT_Form_02607_Rungwit.xlsx` → `rungwit`) |
| User Code | รหัสพนักงาน (zero-padded to 5 digits) |
| Start / End | จากเวลา / ถึงเวลา |
| OT Workday Effort | ล่วงเวลาวันทำงาน (For HR column) |
| Holiday Effort | ทำงานวันหยุด (For HR column) |
| OT Holiday Effort | ล่วงเวลาวันหยุด (For HR column) |
| Effort | Total For HR hours |
| Project Code | Project Code |
| SR | SR No. |

Effort classification logic:
- **Weekday OT** (Mon–Fri) → OT Workday Effort
- **Weekend/holiday work** (Sat–Sun) without OT markup → Holiday Effort
- **Weekend/holiday OT** (Sat–Sun) with OT markup → OT Holiday Effort

---

## Option A — Let Claude do it (recommended)

1. Open Claude (Cowork or claude.ai)
2. Attach your OT form files (`.xlsx`, `.xls`, or `.pdf`) — as many as you want
3. Paste this prompt:

```
I have attached one or more MFEC OT forms. Please run the convert_ot.py script
(located in the same folder as this README) on all the attached files and produce
a single "OT report converted.xlsx" output in the target format.

Steps:
1. Copy each attached file to the working directory.
2. Run: python convert_ot.py <file1> [file2] ...
3. Save the output "OT report converted.xlsx" to my folder.
```

---

## Option B — Run the script directly

### Requirements

| Tool | Install |
|---|---|
| Python 3.8+ | https://python.org |
| pandas | `pip install pandas openpyxl` |
| LibreOffice | Required only for `.xls` files — https://libreoffice.org |
| pdftotext | Required only for `.pdf` files — `brew install poppler` (Mac) or `apt install poppler-utils` (Linux) |

### Run

```bash
# Single file
python convert_ot.py "OT_Form_02607_Rungwit.xlsx"

# Multiple files (any mix of formats)
python convert_ot.py "OT_Form_02607_Rungwit.xlsx" "OT Form_noraseth_20251230.xls" "OT Form(rattapol).pdf"

# Custom output path
python convert_ot.py file1.xlsx file2.pdf --output "Sep2025_OT_report.xlsx"
```

Output file is saved as `OT report converted.xlsx` in the current directory
(or the path you specify).

---

## File naming tip

The script derives the **User** (system login) from the filename.
Name your files so the English login name appears in the filename, e.g.:

```
OT_Form_02607_Rungwit.xlsx     →  user = rungwit
OT Form(rattapol).pdf          →  user = rattapol
OT_Form_noraseth_20251230.xls  →  user = noraseth
```

If the username cannot be determined automatically, the script will use `unknown`
and you can edit it in the output file manually.

---

## Output format

The output Excel file matches the system import format with columns:

`Work Date | User | User Code | Start | End | OT Workday Effort | Holiday Effort | OT Holiday Effort | Effort | Name - Surname | Shift Employee | Project Code | Memo | Job Task | Status (Sup, PM) | Created At | Project PM | Approver | Approve Reason | SR | File | HR Approve Status | HR Approver | HR Approve Date | HR Approve Reason | Edited By | Edited At | Edit Reason`

Rows are color-coded by employee for easy review.
Fields not present in the source form (Memo, Approver, HR columns, etc.) are left blank for HR to fill in.

---

## Supported form versions

The script reads the sheet named **`1.แบบยินยอมและขอเบิก`** inside the Excel workbook,
which is the standard MFEC OT form layout. If the sheet is renamed or the form
structure changes significantly, adjustments to `convert_ot.py` may be needed.
