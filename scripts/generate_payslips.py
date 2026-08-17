"""
Pokhrama Foundation Academy — Payslip Generator
================================================
Generates one .docx payslip per employee from your monthly salary Excel sheet.

REQUIREMENTS
------------
    pip install pandas openpyxl

That is ALL. No other libraries or tools needed.

HOW TO USE (every month)
------------------------
1. Put this script in the same folder as your template .docx and salary .xlsx.
2. Run:

    python generate_payslips.py

   OR, to override any default:

    python generate_payslips.py \
        --excel    "PF_Salary_for_FY_26-27.xlsx" \
        --sheet    "Jun-26" \
        --template "any_existing_payslip.docx" \
        --month    "June 2026" \
        --ptax_col "prof_tax_26_27" \
        --outdir   "payslips_jun26"

HOW IT WORKS
------------
A .docx file is really just a zip archive. This script:
  1. Reads the template .docx (to inherit the logo, styles, fonts, relationships)
  2. Builds a fresh word/document.xml for each employee
  3. Zips everything back up into a new .docx per employee

EXCEL LAYOUT (columns must be in this order, starting from row 3)
-----------------------------------------------------------------
Row 1: ignored (merged title)
Row 2: column headers
Row 3+: one employee per row

Column order:
  sl_no, emp_code, name, doj, designation, bank_name, bank_account, ifsc,
  epf_uan, esi_no, td, pd, ctc, monthly_gross, basic, special_allow,
  telephone_allow, prof_pursuit, statutory_bonus,
  pf_employer_gross, esi_employer_gross, gross_salary, gross_wages_esi,
  pf_employer_pct, pf_employee_pct, esi_employer_pct, esi_employee_pct,
  maintenance, prof_tax_26_27, prof_tax_25_26, total_deductions,
  net_salary, prev_month, check, pf_admin, remarks

CUSTOMISATION
-------------
- Change --month each month (e.g. "June 2026")
- Change --sheet to the new sheet tab name (e.g. "Jun-26")
- Change --ptax_col each FY (e.g. "prof_tax_27_28") to pick the right column
- ESI employees are auto-detected: if esi_employee > 0 the ESI rows appear
"""

import argparse
import os
import sys
import zipfile

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

import pandas as pd

# ── DEFAULTS (edit these so you don't have to pass flags every time) ──────────
DEFAULT_EXCEL    = "PF Salary for FY 26-27.xlsx"
DEFAULT_SHEET    = "May-26"
DEFAULT_TEMPLATE = "Arjun Singh Jaisingh Rajput.docx"
DEFAULT_MONTH    = "May 2026"
DEFAULT_PTAX_COL = "prof_tax_26_27"   # ← update each financial year
DEFAULT_OUTDIR   = "payslips"

# Column names expected in the Excel sheet (in order, starting from row 3)
COLUMNS = [
    "sl_no", "emp_code", "name", "doj", "designation",
    "bank_name", "bank_account", "ifsc", "epf_uan", "esi_no",
    "td", "pd", "ctc", "monthly_gross",
    "basic", "special_allow", "telephone_allow", "prof_pursuit", "statutory_bonus",
    "pf_employer_gross", "esi_employer_gross",
    "gross_salary", "gross_wages_esi",
    "pf_employer_pct", "pf_employee_pct",
    "esi_employer_pct", "esi_employee_pct",
    "maintenance", "prof_tax_26_27", "prof_tax_25_26",
    "total_deductions", "net_salary",
    "prev_month", "check", "pf_admin", "remarks",
]


# ─────────────────────────────────────────────────────────────────────────────
# STEP 1: Load employees from Excel
# ─────────────────────────────────────────────────────────────────────────────

def load_employees(excel_path: str, sheet_name: str) -> pd.DataFrame:
    """
    Load the salary sheet.
      Row 1 = merged title    → skipped  (header=1 skips it)
      Row 2 = column headers  → becomes DataFrame header
      Rows 3-26 = employees   → iloc[1:25]
    """
    df = pd.read_excel(excel_path, sheet_name=sheet_name, header=1)
    employees = df.iloc[1:25].copy()
    employees.columns = COLUMNS
    employees = employees.reset_index(drop=True)
    return employees


# ─────────────────────────────────────────────────────────────────────────────
# STEP 2: Format helper
# ─────────────────────────────────────────────────────────────────────────────

def fmt(n):
    """Format a number as comma-separated integer. Returns empty string for 0."""
    try:
        v = int(round(float(n)))
        return f"{v:,}" if v else ""
    except Exception:
        return ""


# ─────────────────────────────────────────────────────────────────────────────
# STEP 3: Build word/document.xml for one employee
# ─────────────────────────────────────────────────────────────────────────────

def build_xml(emp, month_label='May 2026', ptax_column='prof_tax_26_27'):
    PTAX_COLUMN = ptax_column
    doj = emp['doj']
    doj_str = doj.strftime('%d/%m/%Y') if hasattr(doj,'strftime') else str(doj)
    
    name = str(emp['name']).strip()
    desig = str(emp['designation']).strip()
    bank = str(emp['bank_name']).strip()
    acct = str(emp['bank_account']).strip()
    ifsc = str(emp['ifsc']).strip()
    td = int(emp['td']); pd_ = int(emp['pd'])
    
    basic = int(round(float(emp['basic'])))
    special = int(round(float(emp['special_allow'])))
    tel = int(round(float(emp['telephone_allow'])))
    pp = int(round(float(emp['prof_pursuit'])))
    pf_er_gross = int(round(float(emp['pf_employer_gross'])))
    gross = int(round(float(emp['gross_salary'])))
    
    pf_ee = int(round(float(emp['pf_employee_pct'])))
    pf_er = int(round(float(emp['pf_employer_pct'])))
    esi_ee = int(round(float(emp['esi_employee_pct'])))
    esi_er = int(round(float(emp['esi_employer_pct'])))
    maint = int(round(float(emp['maintenance'])))
    ptax = int(round(float(emp[PTAX_COLUMN])))
    total_ded = int(round(float(emp['total_deductions'])))
    net = int(round(float(emp['net_salary'])))
    
    total_contrib = pf_ee + pf_er + esi_ee + esi_er
    has_esi = esi_ee > 0 or esi_er > 0
    
    NS = 'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"'
    
    def ep(sz=20): # empty para
        return f'<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="{sz}"/></w:rPr></w:pPr></w:p>'
    
    def lpara(text, left=110, bold=False, line=None, sb=None):
        sp = ''
        if sb: sp += f' w:before="{sb}"'
        if line: sp += f' w:line="{line}" w:lineRule="exact"'
        sptag = f'<w:spacing{sp}/>' if sp else ''
        rprb = '<w:b/><w:bCs/>' if bold else ''
        return f'<w:p><w:pPr><w:pStyle w:val="TableParagraph"/>{sptag}<w:ind w:left="{left}"/><w:rPr>{rprb}</w:rPr></w:pPr><w:r><w:rPr>{rprb}<w:spacing w:val="-2"/></w:rPr><w:t>{text}</w:t></w:r></w:p>'
    
    def rpara(text, right=90, bold=False, line=None, sb=None):
        sp = ''
        if sb: sp += f' w:before="{sb}"'
        if line: sp += f' w:line="{line}" w:lineRule="exact"'
        sptag = f'<w:spacing{sp}/>' if sp else ''
        rprb = '<w:b/><w:bCs/>' if bold else ''
        return f'<w:p><w:pPr><w:pStyle w:val="TableParagraph"/>{sptag}<w:ind w:right="{right}"/><w:jc w:val="right"/><w:rPr>{rprb}</w:rPr></w:pPr><w:r><w:rPr>{rprb}<w:spacing w:val="-2"/></w:rPr><w:t>{text}</w:t></w:r></w:p>'
    
    def vmcell(w):
        return f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/><w:vMerge/><w:tcBorders><w:top w:val="nil"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p></w:tc>'
    
    def earn_row(el, ev, cl, cv, h=295):
        evt = fmt(ev) if ev else ''
        cvt = fmt(cv) if cv else ''
        return f'''<w:tr><w:trPr><w:trHeight w:val="{h}"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara(el, line=266)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{rpara(evt, line=266)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara(cl, left=109, line=266)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{rpara(cvt, right=65, line=266)}</w:tc>
{vmcell(373)}</w:tr>'''

    rows = []

    # Row 1: Payslip header
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="635"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep(24)}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="1"/><w:ind w:left="110"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/><w:sz w:val="24"/><w:u w:val="single"/></w:rPr><w:t>Payslip</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep(24)}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="1"/><w:ind w:left="396"/><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/><w:sz w:val="24"/></w:rPr><w:t>{month_label}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
</w:tr>''')

    # Row 2: POKHARAMA FOUNDATION
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="295"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara("POKHARAMA FOUNDATION", line=263)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
</w:tr>''')

    # Row 3: Pokhrama, Bihar
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="432"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara("Pokhrama, Bihar", line=261)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
</w:tr>''')

    # Row 4: Name | value | Designation label (spans 2)
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="425"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="131"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-4"/></w:rPr><w:t>Name</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="3998" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="131"/><w:ind w:left="463"/></w:pPr><w:r><w:t>{name}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2580" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="131"/><w:ind w:left="-10"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>Designation</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
</w:tr>''')

    # Row 5: Date Joined | value | designation value
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="261"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Date Joined</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="463"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>{doj_str}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="14"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>{desig}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep(18)}</w:tc>
</w:tr>''')

    # Row 6: Payment Mode header
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="607"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Payment Mode</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="996"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-4"/></w:rPr><w:t>Bank</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2695" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="925"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Bank Account</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="924"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-4"/></w:rPr><w:t>IFSC</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
</w:tr>''')

    # Row 7: Bank Transfer | bank | acct | ifsc
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="256"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara("Bank Transfer", line=237)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="237" w:lineRule="exact"/><w:ind w:left="364"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:spacing w:val="-5"/></w:rPr><w:t>{bank}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2695" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="237" w:lineRule="exact"/><w:ind w:left="939"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>{acct}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="237" w:lineRule="exact"/><w:ind w:right="70"/><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>{ifsc}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep(18)}</w:tc>
</w:tr>''')

    # Row 8: SALARY DETAILS
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="581"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="9834" w:type="dxa"/><w:gridSpan w:val="6"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="256" w:lineRule="exact"/><w:ind w:left="110"/><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>SALARY DETAILS</w:t></w:r></w:p>
</w:tc></w:tr>''')

    # Row 9: Working Days header
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="611"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep()}{lpara("Total Working Days", bold=True)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="463"/><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>Days Payable</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
</w:tr>''')

    # Row 10: TD | PD values
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="261"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="110"/></w:pPr><w:r><w:rPr><w:spacing w:val="-5"/></w:rPr><w:t>{td}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="463"/></w:pPr><w:r><w:rPr><w:spacing w:val="-5"/></w:rPr><w:t>{pd_}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep(18)}</w:tc>
</w:tr>''')

    # Row 11: EARNINGS | CONTRIBUTIONS headers
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="326"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="20"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>EARNINGS</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="20"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>CONTRIBUTIONS</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:vMerge w:val="restart"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
</w:tr>''')

    # Basic | PF Employee
    rows.append(earn_row('Basic', basic, 'PF Employee', pf_ee))
    # Special Allowance | PF Employer
    rows.append(earn_row('Special Allowance', special, 'PF Employer', pf_er))
    
    if has_esi:
        # Telephone | ESI Employee
        rows.append(earn_row('Telephone Allowance', tel, 'ESI Employee', esi_ee))
        # Professional Pursuit | ESI Employer  [no need for total contributions row here - merge below]
        # We put Total Contributions on right side of Prof Pursuit row with double bottom
        evt = fmt(pp) if pp else ''
        rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="258"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara("Professional Pursuit", line=238)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{rpara(evt, line=238)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2695" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="238" w:lineRule="exact"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>Total Contributions (B)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="238" w:lineRule="exact"/><w:ind w:right="65"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>{fmt(total_contrib)}</w:t></w:r></w:p></w:tc>
{vmcell(373)}</w:tr>''')
        # Taxes & Deduction section header (right side only, left side empty with earnings row height)
        rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="344"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="39"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Taxes &amp; Deduction</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
{vmcell(373)}</w:tr>''')
    else:
        # Telephone | Total Contributions (B) with double-bottom
        evt = fmt(tel) if tel else ''
        rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="258"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara("Telephone Allowance", line=238)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{rpara(evt, line=238)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2695" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="238" w:lineRule="exact"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>Total Contributions (B)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="238" w:lineRule="exact"/><w:ind w:right="65"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>{fmt(total_contrib)}</w:t></w:r></w:p></w:tc>
{vmcell(373)}</w:tr>''')

        # Professional Pursuit | Taxes & Deduction header
        evt2 = fmt(pp) if pp else ''
        rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="344"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="39"/><w:ind w:left="110"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>Professional Pursuit</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="39"/><w:ind w:right="90"/><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>{evt2}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="39"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Taxes &amp; Deduction</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
{vmcell(373)}</w:tr>''')

        # PF Employer Contribution (earnings) | Professional Tax
        evtpf = fmt(pf_er_gross) if pf_er_gross else ''
        ptaxt = fmt(ptax) if ptax else ''
        rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="295"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara("PF Employer Contribution", line=265)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{rpara(evtpf, line=265)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara("Professional Tax", left=109, line=265)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{rpara(ptaxt, right=65, line=265)}</w:tc>
{vmcell(373)}</w:tr>''')

    # Others row (maintenance)
    mt = fmt(maint) if maint else ''
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="427"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="258" w:lineRule="exact"/></w:pPr></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="258" w:lineRule="exact"/><w:ind w:right="90"/><w:jc w:val="right"/></w:pPr></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{lpara("Others", left=109, line=258)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="258" w:lineRule="exact"/><w:ind w:right="76"/><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:spacing w:val="-5"/></w:rPr><w:t>{mt}</w:t></w:r></w:p></w:tc>
{vmcell(373)}</w:tr>''')

    # Total Earnings (A) | Total Deductions (C)
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="404"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="129" w:line="256" w:lineRule="exact"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Total Earnings (A)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="129" w:line="256" w:lineRule="exact"/><w:ind w:right="89"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>{fmt(gross)}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="129" w:line="256" w:lineRule="exact"/><w:ind w:left="109" w:right="-29"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>Total Deductions (C)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="129" w:line="256" w:lineRule="exact"/><w:ind w:right="76"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-5"/></w:rPr><w:t>{fmt(total_ded)}</w:t></w:r></w:p></w:tc>
{vmcell(373)}</w:tr>''')

    # Separator row
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="301"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="4971" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="4490" w:type="dxa"/><w:gridSpan w:val="3"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
{vmcell(373)}</w:tr>''')

    # Net Salary Payable
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="287"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="11" w:line="256" w:lineRule="exact"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Net Salary Payable (A-B-C)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="11" w:line="256" w:lineRule="exact"/><w:ind w:right="94"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>{fmt(net)}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>{ep()}</w:tc>
{vmcell(373)}</w:tr>''')

    # Note row
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="633"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="9834" w:type="dxa"/><w:gridSpan w:val="6"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
{ep(16)}{ep(16)}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="110"/><w:rPr><w:sz w:val="16"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>Note: All amounts displayed in this payslip are in INR</w:t></w:r></w:p>
</w:tc></w:tr>''')

    # Disclaimer row
    rows.append(f'''<w:tr><w:trPr><w:trHeight w:val="528"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="9834" w:type="dxa"/><w:gridSpan w:val="6"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="21"/><w:ind w:left="110"/><w:rPr><w:sz w:val="18"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>*This is a system generated salary slip and does not require signature.</w:t></w:r></w:p>
</w:tc></w:tr>''')

    tbl_grid = '<w:tblGrid><w:gridCol w:w="2883"/><w:gridCol w:w="2088"/><w:gridCol w:w="1910"/><w:gridCol w:w="785"/><w:gridCol w:w="1795"/><w:gridCol w:w="373"/></w:tblGrid>'
    tbl_pr = '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="44" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
    
    doc_xml = f'''<?xml version="1.0" encoding="UTF-8"?><w:document {NS}><w:body>
<w:p><w:pPr><w:pStyle w:val="BodyText"/><w:spacing w:before="125"/></w:pPr></w:p>
<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr>
<w:r><w:rPr><w:noProof/></w:rPr><w:drawing>
<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="15728640" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
<wp:positionH relativeFrom="page"><wp:posOffset>764540</wp:posOffset></wp:positionH>
<wp:positionV relativeFrom="paragraph"><wp:posOffset>-251445</wp:posOffset></wp:positionV>
<wp:extent cx="863942" cy="799465"/><wp:effectExtent l="0" t="0" r="0" b="0"/>
<wp:wrapNone/><wp:docPr id="1" name="Image 1"/>
<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/></wp:cNvGraphicFramePr>
<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
<pic:nvPicPr><pic:cNvPr id="1" name="Image 1"/><pic:cNvPicPr/></pic:nvPicPr>
<pic:blipFill><a:blip r:embed="rId4" cstate="print"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="863942" cy="799465"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>
<w:r><w:rPr><w:color w:val="092D41"/></w:rPr><w:t xml:space="preserve">Pokhrama Foundation Academy</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="BodyText"/><w:spacing w:line="275" w:lineRule="exact"/><w:ind w:left="773" w:right="440"/><w:jc w:val="center"/></w:pPr>
<w:r><w:rPr><w:color w:val="092D41"/></w:rPr><w:t>Village Pokhrama, P.O. Kajra, District Lakhisarai, 811311, Bihar</w:t></w:r></w:p>
<w:p><w:pPr><w:pStyle w:val="BodyText"/><w:rPr><w:sz w:val="20"/></w:rPr></w:pPr></w:p>
<w:p><w:pPr><w:pStyle w:val="BodyText"/><w:rPr><w:sz w:val="20"/></w:rPr></w:pPr></w:p>
<w:p><w:pPr><w:pStyle w:val="BodyText"/><w:rPr><w:sz w:val="20"/></w:rPr></w:pPr></w:p>
<w:p><w:pPr><w:pStyle w:val="BodyText"/><w:rPr><w:sz w:val="20"/></w:rPr></w:pPr></w:p>
<w:p><w:pPr><w:pStyle w:val="BodyText"/><w:spacing w:before="185"/><w:rPr><w:sz w:val="20"/></w:rPr></w:pPr></w:p>
<w:tbl>{tbl_pr}{tbl_grid}{"".join(rows)}</w:tbl>
<w:p/>
<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="680" w:right="1080" w:bottom="280" w:left="1080" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/></w:sectPr>
</w:body></w:document>'''
    return doc_xml


# ─────────────────────────────────────────────────────────────────────────────
# STEP 4: Pack into .docx using Python's built-in zipfile
# ─────────────────────────────────────────────────────────────────────────────

def make_docx(template_path: str, new_document_xml: str, output_path: str):
    """
    Copies every file from the template .docx, but replaces word/document.xml
    with new_document_xml. Saves the result to output_path.

    A .docx is just a zip — no special tools needed, only Python stdlib.
    """
    # Read all files from the template zip
    with zipfile.ZipFile(template_path, "r") as zin:
        template_files = {name: zin.read(name) for name in zin.namelist()}

    # Swap in the new document XML
    template_files["word/document.xml"] = new_document_xml.encode("utf-8")

    # Write the new zip
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in template_files.items():
            zout.writestr(name, data)


# ─────────────────────────────────────────────────────────────────────────────
# STEP 5: Main loop — generate all payslips
# ─────────────────────────────────────────────────────────────────────────────

def generate_all(excel_path, sheet_name, template_path, month_label,
                 ptax_column, out_dir):

    if not os.path.exists(template_path):
        sys.exit(f"ERROR: Template not found: {template_path}")
    if not os.path.exists(excel_path):
        sys.exit(f"ERROR: Excel file not found: {excel_path}")

    os.makedirs(out_dir, exist_ok=True)

    employees = load_employees(excel_path, sheet_name)
    print(f"Loaded {len(employees)} employees from sheet '{sheet_name}'")

    generated, failed = [], []

    for _, row in employees.iterrows():
        emp_name  = str(row["name"]).strip()
        safe_name = emp_name.replace(" ", "_").replace("/", "_")
        out_path  = os.path.join(out_dir, f"{safe_name}.docx")

        try:
            xml = build_xml(row, month_label=month_label, ptax_column=ptax_column)
            make_docx(template_path, xml, out_path)
            print(f"  [OK]  {emp_name}")
            generated.append(out_path)
        except Exception as exc:
            print(f"  [ERR] {emp_name}: {exc}")
            failed.append(emp_name)

    print(f"\nDone — {len(generated)} generated, {len(failed)} failed.")
    if failed:
        print("Failed:", ", ".join(failed))


# ─────────────────────────────────────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────────────────────────────────────

def main():
    p = argparse.ArgumentParser(description="Generate Pokhrama Foundation payslips.")
    p.add_argument("--excel",    default=DEFAULT_EXCEL,    help="Salary .xlsx file")
    p.add_argument("--sheet",    default=DEFAULT_SHEET,    help="Sheet name, e.g. Jun-26")
    p.add_argument("--template", default=DEFAULT_TEMPLATE, help="Template .docx file")
    p.add_argument("--month",    default=DEFAULT_MONTH,    help='Month label, e.g. "June 2026"')
    p.add_argument("--ptax_col", default=DEFAULT_PTAX_COL, help="Prof-tax column name in Excel")
    p.add_argument("--outdir",   default=DEFAULT_OUTDIR,   help="Output folder")
    args = p.parse_args()

    print(f"Generating payslips — {args.month}")
    print(f"  Excel   : {args.excel}  [{args.sheet}]")
    print(f"  Template: {args.template}")
    print(f"  Output  : {args.outdir}/\n")

    generate_all(
        excel_path    = args.excel,
        sheet_name    = args.sheet,
        template_path = args.template,
        month_label   = args.month,
        ptax_column   = args.ptax_col,
        out_dir       = args.outdir,
    )


if __name__ == "__main__":
    main()