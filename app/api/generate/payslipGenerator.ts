import * as XLSX from "xlsx";
import JSZip from "jszip";

const COLUMNS = [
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
];

export interface EmployeeData {
  sl_no: any;
  emp_code: any;
  name: string;
  doj: any;
  designation: string;
  bank_name: string;
  bank_account: string;
  ifsc: string;
  epf_uan: any;
  esi_no: any;
  td: number;
  pd: number;
  ctc: number;
  monthly_gross: number;
  basic: number;
  special_allow: number;
  telephone_allow: number;
  prof_pursuit: number;
  statutory_bonus: number;
  pf_employer_gross: number;
  esi_employer_gross: number;
  gross_salary: number;
  gross_wages_esi: number;
  pf_employer_pct: number;
  pf_employee_pct: number;
  esi_employer_pct: number;
  esi_employee_pct: number;
  maintenance: number;
  total_deductions: number;
  net_salary: number;
  [key: string]: any;
}

export function parseExcelEmployees(excelBuffer: Buffer, sheetName: string): EmployeeData[] {
  const workbook = XLSX.read(excelBuffer, { type: "buffer", cellDates: true });
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) {
    throw new Error(`Sheet '${sheetName}' not found in the uploaded Excel workbook.`);
  }

  // Convert to 2D matrix (header: 1 gives raw row arrays)
  const rows: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1 });
  
  // Row 1 (index 0) = merged title
  // Row 2 (index 1) = column headers
  // Rows 3-26 (indexes 2..25) = employee rows
  const employeeRows = rows.slice(2, 26);
  
  const employees: EmployeeData[] = [];

  for (const row of employeeRows) {
    if (!row || row.length === 0 || !row[2]) continue; // Skip if no name

    const empObj: any = {};
    COLUMNS.forEach((colName, colIdx) => {
      empObj[colName] = row[colIdx] !== undefined && row[colIdx] !== null ? row[colIdx] : "";
    });

    // Ensure string fields are trimmed strings
    empObj.name = String(empObj.name || "").trim();
    empObj.designation = String(empObj.designation || "").trim();
    empObj.bank_name = String(empObj.bank_name || "").trim();
    empObj.bank_account = String(empObj.bank_account || "").trim();
    empObj.ifsc = String(empObj.ifsc || "").trim();

    // Ensure numbers
    const numFields = [
      "td", "pd", "ctc", "monthly_gross", "basic", "special_allow", "telephone_allow",
      "prof_pursuit", "statutory_bonus", "pf_employer_gross", "esi_employer_gross",
      "gross_salary", "gross_wages_esi", "pf_employer_pct", "pf_employee_pct",
      "esi_employer_pct", "esi_employee_pct", "maintenance", "total_deductions", "net_salary"
    ];

    for (const f of numFields) {
      const val = parseFloat(empObj[f]);
      empObj[f] = isNaN(val) ? 0 : val;
    }

    employees.push(empObj as EmployeeData);
  }

  return employees;
}

function fmt(n: number): string {
  try {
    const v = Math.round(Number(n));
    return v ? v.toLocaleString("en-IN") : "";
  } catch {
    return "";
  }
}

function formatDate(doj: any): string {
  if (!doj) return "";
  if (doj instanceof Date) {
    const day = String(doj.getDate()).padStart(2, "0");
    const month = String(doj.getMonth() + 1).padStart(2, "0");
    const year = doj.getFullYear();
    return `${day}/${month}/${year}`;
  }
  return String(doj);
}

export function buildDocumentXml(emp: EmployeeData, monthLabel: string, ptaxColumn: string): string {
  const dojStr = formatDate(emp.doj);

  const name = emp.name;
  const desig = emp.designation;
  const bank = emp.bank_name;
  const acct = emp.bank_account;
  const ifsc = emp.ifsc;
  const td = Math.round(emp.td);
  const pd = Math.round(emp.pd);

  const basic = Math.round(emp.basic);
  const special = Math.round(emp.special_allow);
  const tel = Math.round(emp.telephone_allow);
  const pp = Math.round(emp.prof_pursuit);
  const pfErGross = Math.round(emp.pf_employer_gross);
  const gross = Math.round(emp.gross_salary);

  const pfEe = Math.round(emp.pf_employee_pct);
  const pfEr = Math.round(emp.pf_employer_pct);
  const esiEe = Math.round(emp.esi_employee_pct);
  const esiEr = Math.round(emp.esi_employer_pct);
  const maint = Math.round(emp.maintenance);

  const rawPtax = parseFloat(emp[ptaxColumn]);
  const ptax = isNaN(rawPtax) ? 0 : Math.round(rawPtax);

  const totalDed = Math.round(emp.total_deductions);
  const net = Math.round(emp.net_salary);

  const totalContrib = pfEe + pfEr + esiEe + esiEr;
  const hasEsi = esiEe > 0 || esiEr > 0;

  const NS = 'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"';

  const ep = (sz = 20) =>
    `<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="${sz}"/></w:rPr></w:pPr></w:p>`;

  const lpara = (text: string, left = 110, bold = false, line?: number, sb?: number) => {
    let sp = "";
    if (sb) sp += ` w:before="${sb}"`;
    if (line) sp += ` w:line="${line}" w:lineRule="exact"`;
    const sptag = sp ? `<w:spacing${sp}/>` : "";
    const rprb = bold ? "<w:b/><w:bCs/>" : "";
    return `<w:p><w:pPr><w:pStyle w:val="TableParagraph"/>${sptag}<w:ind w:left="${left}"/><w:rPr>${rprb}</w:rPr></w:pPr><w:r><w:rPr>${rprb}<w:spacing w:val="-2"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  };

  const rpara = (text: string, right = 90, bold = false, line?: number, sb?: number) => {
    let sp = "";
    if (sb) sp += ` w:before="${sb}"`;
    if (line) sp += ` w:line="${line}" w:lineRule="exact"`;
    const sptag = sp ? `<w:spacing${sp}/>` : "";
    const rprb = bold ? "<w:b/><w:bCs/>" : "";
    return `<w:p><w:pPr><w:pStyle w:val="TableParagraph"/>${sptag}<w:ind w:right="${right}"/><w:jc w:val="right"/><w:rPr>${rprb}</w:rPr></w:pPr><w:r><w:rPr>${rprb}<w:spacing w:val="-2"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  };

  const vmcell = (w: number) =>
    `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/><w:vMerge/><w:tcBorders><w:top w:val="nil"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p></w:tc>`;

  const earnRow = (el: string, ev: number, cl: string, cv: number, h = 295) => {
    const evt = ev ? fmt(ev) : "";
    const cvt = cv ? fmt(cv) : "";
    return `<w:tr><w:trPr><w:trHeight w:val="${h}"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara(el, 110, false, 266)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${rpara(evt, 90, false, 266)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara(cl, 109, false, 266)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${rpara(cvt, 65, false, 266)}</w:tc>
${vmcell(373)}</w:tr>`;
  };

  const rows: string[] = [];

  // Row 1: Payslip header
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="635"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep(24)}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="1"/><w:ind w:left="110"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/><w:sz w:val="24"/><w:u w:val="single"/></w:rPr><w:t>Payslip</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep(24)}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="1"/><w:ind w:left="396"/><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/><w:sz w:val="24"/></w:rPr><w:t>${monthLabel}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
</w:tr>`);

  // Row 2: POKHARAMA FOUNDATION
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="295"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara("POKHARAMA FOUNDATION", 110, false, 263)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
</w:tr>`);

  // Row 3: Pokhrama, Bihar
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="432"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara("Pokhrama, Bihar", 110, false, 261)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
</w:tr>`);

  // Row 4: Name
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="425"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="131"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-4"/></w:rPr><w:t>Name</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="3998" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="131"/><w:ind w:left="463"/></w:pPr><w:r><w:t>${name}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2580" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="131"/><w:ind w:left="-10"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>Designation</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
</w:tr>`);

  // Row 5: Date Joined
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="261"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Date Joined</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="463"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>${dojStr}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="14"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>${desig}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep(18)}</w:tc>
</w:tr>`);

  // Row 6: Payment Mode header
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="607"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Payment Mode</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="996"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-4"/></w:rPr><w:t>Bank</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2695" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="925"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Bank Account</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="924"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-4"/></w:rPr><w:t>IFSC</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
</w:tr>`);

  // Row 7: Bank Transfer
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="256"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara("Bank Transfer", 110, false, 237)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="237" w:lineRule="exact"/><w:ind w:left="364"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:spacing w:val="-5"/></w:rPr><w:t>${bank}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2695" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="237" w:lineRule="exact"/><w:ind w:left="939"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>${acct}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="237" w:lineRule="exact"/><w:ind w:right="70"/><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>${ifsc}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep(18)}</w:tc>
</w:tr>`);

  // Row 8: SALARY DETAILS
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="581"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="9834" w:type="dxa"/><w:gridSpan w:val="6"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="256" w:lineRule="exact"/><w:ind w:left="110"/><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>SALARY DETAILS</w:t></w:r></w:p>
</w:tc></w:tr>`);

  // Row 9: Working Days header
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="611"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep()}${lpara("Total Working Days", 110, true)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep()}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="463"/><w:rPr><w:b/><w:bCs/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>Days Payable</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
</w:tr>`);

  // Row 10: TD | PD values
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="261"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="110"/></w:pPr><w:r><w:rPr><w:spacing w:val="-5"/></w:rPr><w:t>${td}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="241" w:lineRule="exact"/><w:ind w:left="463"/></w:pPr><w:r><w:rPr><w:spacing w:val="-5"/></w:rPr><w:t>${pd}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep(18)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep(18)}</w:tc>
</w:tr>`);

  // Row 11: EARNINGS | CONTRIBUTIONS headers
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="326"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="20"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>EARNINGS</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="20"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>CONTRIBUTIONS</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="373" w:type="dxa"/><w:vMerge w:val="restart"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
</w:tr>`);

  // Basic | PF Employee
  rows.push(earnRow("Basic", basic, "PF Employee", pfEe));
  // Special Allowance | PF Employer
  rows.push(earnRow("Special Allowance", special, "PF Employer", pfEr));

  if (hasEsi) {
    // Telephone | ESI Employee
    rows.push(earnRow("Telephone Allowance", tel, "ESI Employee", esiEe));

    // Professional Pursuit | ESI Employer
    const evt = pp ? fmt(pp) : "";
    rows.push(`<w:tr><w:trPr><w:trHeight w:val="258"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara("Professional Pursuit", 110, false, 238)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${rpara(evt, 90, false, 238)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2695" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="238" w:lineRule="exact"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>Total Contributions (B)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="238" w:lineRule="exact"/><w:ind w:right="65"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>${fmt(totalContrib)}</w:t></w:r></w:p></w:tc>
${vmcell(373)}</w:tr>`);

    // Taxes & Deduction section header
    rows.push(`<w:tr><w:trPr><w:trHeight w:val="344"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="39"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Taxes &amp; Deduction</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
${vmcell(373)}</w:tr>`);
  } else {
    // Telephone | Total Contributions (B)
    const evt = tel ? fmt(tel) : "";
    rows.push(`<w:tr><w:trPr><w:trHeight w:val="258"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara("Telephone Allowance", 110, false, 238)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${rpara(evt, 90, false, 238)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2695" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="238" w:lineRule="exact"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>Total Contributions (B)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="238" w:lineRule="exact"/><w:ind w:right="65"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>${fmt(totalContrib)}</w:t></w:r></w:p></w:tc>
${vmcell(373)}</w:tr>`);

    // Professional Pursuit | Taxes & Deduction header
    const evt2 = pp ? fmt(pp) : "";
    rows.push(`<w:tr><w:trPr><w:trHeight w:val="344"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="39"/><w:ind w:left="110"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>Professional Pursuit</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="39"/><w:ind w:right="90"/><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:spacing w:val="-2"/></w:rPr><w:t>${evt2}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="39"/><w:ind w:left="109"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Taxes &amp; Deduction</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
${vmcell(373)}</w:tr>`);

    // PF Employer Contribution (earnings) | Professional Tax
    const evtpf = pfErGross ? fmt(pfErGross) : "";
    const ptaxt = ptax ? fmt(ptax) : "";
    rows.push(`<w:tr><w:trPr><w:trHeight w:val="295"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara("PF Employer Contribution", 110, false, 265)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${rpara(evtpf, 90, false, 265)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara("Professional Tax", 109, false, 265)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${rpara(ptaxt, 65, false, 265)}</w:tc>
${vmcell(373)}</w:tr>`);
  }

  // Others row (maintenance)
  const mt = maint ? fmt(maint) : "";
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="427"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="258" w:lineRule="exact"/></w:pPr></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="258" w:lineRule="exact"/><w:ind w:right="90"/><w:jc w:val="right"/></w:pPr></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${lpara("Others", 109, false, 258)}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:line="258" w:lineRule="exact"/><w:ind w:right="76"/><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:spacing w:val="-5"/></w:rPr><w:t>${mt}</w:t></w:r></w:p></w:tc>
${vmcell(373)}</w:tr>`);

  // Total Earnings (A) | Total Deductions (C)
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="404"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="129" w:line="256" w:lineRule="exact"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Total Earnings (A)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="129" w:line="256" w:lineRule="exact"/><w:ind w:right="89"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>${fmt(gross)}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="129" w:line="256" w:lineRule="exact"/><w:ind w:left="109" w:right="-29"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>Total Deductions (C)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="129" w:line="256" w:lineRule="exact"/><w:ind w:right="76"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-5"/></w:rPr><w:t>${fmt(totalDed)}</w:t></w:r></w:p></w:tc>
${vmcell(373)}</w:tr>`);

  // Separator row
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="301"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="4971" w:type="dxa"/><w:gridSpan w:val="2"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="4490" w:type="dxa"/><w:gridSpan w:val="3"/><w:tcBorders><w:top w:val="double" w:sz="6" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
${vmcell(373)}</w:tr>`);

  // Net Salary Payable
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="287"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="2883" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="11" w:line="256" w:lineRule="exact"/><w:ind w:left="110"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Net Salary Payable (A-B-C)</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="2088" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="11" w:line="256" w:lineRule="exact"/><w:ind w:right="94"/><w:jc w:val="right"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:spacing w:val="-2"/></w:rPr><w:t>${fmt(net)}</w:t></w:r></w:p></w:tc>
<w:tc><w:tcPr><w:tcW w:w="1910" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="785" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
<w:tc><w:tcPr><w:tcW w:w="1795" w:type="dxa"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>${ep()}</w:tc>
${vmcell(373)}</w:tr>`);

  // Note row
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="633"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="9834" w:type="dxa"/><w:gridSpan w:val="6"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
${ep(16)}${ep(16)}<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:ind w:left="110"/><w:rPr><w:sz w:val="16"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>Note: All amounts displayed in this payslip are in INR</w:t></w:r></w:p>
</w:tc></w:tr>`);

  // Disclaimer row
  rows.push(`<w:tr><w:trPr><w:trHeight w:val="528"/></w:trPr>
<w:tc><w:tcPr><w:tcW w:w="9834" w:type="dxa"/><w:gridSpan w:val="6"/><w:tcBorders><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders></w:tcPr>
<w:p><w:pPr><w:pStyle w:val="TableParagraph"/><w:spacing w:before="21"/><w:ind w:left="110"/><w:rPr><w:sz w:val="18"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>*This is a system generated salary slip and does not require signature.</w:t></w:r></w:p>
</w:tc></w:tr>`);

  const tblGrid =
    '<w:tblGrid><w:gridCol w:w="2883"/><w:gridCol w:w="2088"/><w:gridCol w:w="1910"/><w:gridCol w:w="785"/><w:gridCol w:w="1795"/><w:gridCol w:w="373"/></w:tblGrid>';
  const tblPr =
    '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="44" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>';

  return `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>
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
<w:tbl>${tblPr}${tblGrid}${rows.join("")}</w:tbl>
<w:p/>
<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="680" w:right="1080" w:bottom="280" w:left="1080" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/></w:sectPr>
</w:body></w:document>`;
}

export async function createDocxFromTemplateBuffer(
  templateBuffer: Buffer,
  newDocumentXml: string
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(templateBuffer);
  zip.file("word/document.xml", newDocumentXml);
  return await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
