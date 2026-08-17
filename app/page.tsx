"use client";

import { useState, useRef } from "react";
import * as XLSX from "xlsx";

type Status = "idle" | "reading" | "ready" | "generating" | "done" | "error";

const MONTH_NAMES: Record<string, string> = {
  jan: "January",
  feb: "February",
  mar: "March",
  apr: "April",
  may: "May",
  jun: "June",
  jul: "July",
  aug: "August",
  sep: "September",
  oct: "October",
  nov: "November",
  dec: "December",
};

// Turns a sheet name like "May-26" into a friendly label like "May 2026"
function sheetToMonthLabel(sheetName: string): string {
  const match = sheetName.match(/^([A-Za-z]{3})-(\d{2})$/);
  if (!match) return sheetName;
  const monthKey = match[1].toLowerCase();
  const year = 2000 + parseInt(match[2], 10);
  const monthFull = MONTH_NAMES[monthKey] || match[1];
  return `${monthFull} ${year}`;
}

export default function Home() {
  const [status, setStatus] = useState<Status>("idle");
  const [errorMsg, setErrorMsg] = useState<string>("");

  const [excelFile, setExcelFile] = useState<File | null>(null);
  const [sheetNames, setSheetNames] = useState<string[]>([]);
  const [selectedSheet, setSelectedSheet] = useState<string>("");
  const [monthLabel, setMonthLabel] = useState<string>("");

  const [showAdvanced, setShowAdvanced] = useState(false);
  const [templateFile, setTemplateFile] = useState<File | null>(null);
  const [ptaxColumn, setPtaxColumn] = useState<string>("prof_tax_26_27");

  const [employeeCount, setEmployeeCount] = useState<number | null>(null);
  const [generatedCount, setGeneratedCount] = useState<number | null>(null);

  const excelInputRef = useRef<HTMLInputElement>(null);
  const templateInputRef = useRef<HTMLInputElement>(null);

  async function handleExcelChosen(file: File) {
    setErrorMsg("");
    setExcelFile(file);
    setStatus("reading");
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const names = wb.SheetNames;
      setSheetNames(names);
      if (names.length > 0) {
        setSelectedSheet(names[0]);
        setMonthLabel(sheetToMonthLabel(names[0]));

        // Try to count employees for a friendly preview (rows 3-26, column C = name)
        const ws = wb.Sheets[names[0]];
        const rows: any[] = XLSX.utils.sheet_to_json(ws, { header: 1, range: 2 });
        const filled = rows.filter((r) => r && r[2] && String(r[2]).trim() !== "");
        setEmployeeCount(filled.length);
      }
      setStatus("ready");
    } catch (e) {
      console.error(e);
      setErrorMsg(
        "That file could not be opened. Please make sure it is the correct Excel salary sheet (.xlsx)."
      );
      setStatus("error");
    }
  }

  function handleSheetChange(name: string) {
    setSelectedSheet(name);
    setMonthLabel(sheetToMonthLabel(name));
  }

  async function handleGenerate() {
    if (!excelFile || !selectedSheet || !monthLabel.trim()) {
      setErrorMsg("Please choose the Excel file and the month before continuing.");
      setStatus("error");
      return;
    }
    setErrorMsg("");
    setStatus("generating");
    setGeneratedCount(null);

    try {
      const formData = new FormData();
      formData.append("excel", excelFile);
      formData.append("sheet", selectedSheet);
      formData.append("month", monthLabel.trim());
      formData.append("ptaxColumn", ptaxColumn.trim() || "prof_tax_26_27");
      if (templateFile) {
        formData.append("template", templateFile);
      }

      const res = await fetch("/api/generate", {
        method: "POST",
        body: formData,
      });

      if (!res.ok) {
        let message = "Something went wrong while creating the payslips.";
        try {
          const data = await res.json();
          if (data?.error) message = data.error;
        } catch {
          // response was not JSON, keep the default message
        }
        throw new Error(message);
      }

      const countHeader = res.headers.get("X-Generated-Count");
      if (countHeader) setGeneratedCount(parseInt(countHeader, 10));

      const blob = await res.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      const fileSafeMonth = monthLabel.trim().replace(/\s+/g, "_");
      a.href = url;
      a.download = `Payslips_${fileSafeMonth}.zip`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.URL.revokeObjectURL(url);

      setStatus("done");
    } catch (e: any) {
      console.error(e);
      setErrorMsg(
        e?.message ||
          "Something went wrong while creating the payslips. Please check the file and try again."
      );
      setStatus("error");
    }
  }

  function startOver() {
    setStatus("idle");
    setErrorMsg("");
    setExcelFile(null);
    setSheetNames([]);
    setSelectedSheet("");
    setMonthLabel("");
    setEmployeeCount(null);
    setGeneratedCount(null);
    setTemplateFile(null);
    if (excelInputRef.current) excelInputRef.current.value = "";
    if (templateInputRef.current) templateInputRef.current.value = "";
  }

  return (
    <main className="max-w-3xl mx-auto px-4 py-10">
      {/* Header */}
      <div className="text-center mb-10">
        <h1 className="text-3xl sm:text-4xl font-bold text-brand-700 mb-2">
          Payslip Maker
        </h1>
        <p className="text-lg text-slate-600">
          Pokhrama Foundation Academy — create every employee&apos;s payslip in one click
        </p>
      </div>

      {/* Instructions panel */}
      <div className="bg-white border border-slate-200 rounded-2xl shadow-sm p-6 mb-8">
        <h2 className="text-xl font-semibold text-slate-800 mb-4">
          How to use this page
        </h2>
        <ol className="space-y-3 text-base leading-relaxed text-slate-700 list-decimal list-inside">
          <li>
            Click <span className="font-semibold">&quot;Choose Salary File&quot;</span> below
            and select this month&apos;s salary Excel file from your computer.
          </li>
          <li>
            Check that the correct month is selected. It is picked automatically, but
            you can change it if needed.
          </li>
          <li>
            Click the big <span className="font-semibold">&quot;Generate Payslips&quot;</span>{" "}
            button and wait a few seconds.
          </li>
          <li>
            A file called <span className="font-semibold">Payslips_....zip</span> will
            download to your computer. Open it to find one payslip for every employee.
          </li>
        </ol>
        <p className="mt-4 text-sm text-slate-500">
          Tip: A .zip file is like a folder that holds many files together. On most
          computers, you can simply double-click it to open and see every payslip inside.
        </p>
      </div>

      {/* Step 1: Upload Excel */}
      <div className="bg-white border border-slate-200 rounded-2xl shadow-sm p-6 mb-6">
        <h2 className="text-xl font-semibold text-slate-800 mb-1">
          Step 1: Choose this month&apos;s salary file
        </h2>
        <p className="text-slate-500 mb-4">
          This is the Excel file that has everyone&apos;s salary details, for example
          &quot;PF Salary for FY 26-27.xlsx&quot;.
        </p>

        <input
          ref={excelInputRef}
          type="file"
          accept=".xlsx,.xls"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) handleExcelChosen(f);
          }}
        />
        <button
          onClick={() => excelInputRef.current?.click()}
          className="w-full sm:w-auto px-6 py-4 text-lg font-semibold rounded-xl bg-brand-500 text-white hover:bg-brand-600 transition"
        >
          Choose Salary File
        </button>

        {excelFile && (
          <div className="mt-4 text-slate-700">
            <p>
              Selected file: <span className="font-medium">{excelFile.name}</span>
            </p>
          </div>
        )}
      </div>

      {/* Step 2: Confirm the month */}
      {sheetNames.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-2xl shadow-sm p-6 mb-6">
          <h2 className="text-xl font-semibold text-slate-800 mb-1">
            Step 2: Confirm the month
          </h2>
          <p className="text-slate-500 mb-4">
            Pick which month&apos;s sheet (tab) from the Excel file to use.
          </p>

          <label className="block text-sm font-medium text-slate-600 mb-1">
            Month sheet in the Excel file
          </label>
          <select
            value={selectedSheet}
            onChange={(e) => handleSheetChange(e.target.value)}
            className="w-full sm:w-80 px-4 py-3 text-lg border border-slate-300 rounded-lg mb-4 bg-white"
          >
            {sheetNames.map((name) => (
              <option key={name} value={name}>
                {name}
              </option>
            ))}
          </select>

          <label className="block text-sm font-medium text-slate-600 mb-1">
            Month name that will be printed on the payslip
          </label>
          <input
            type="text"
            value={monthLabel}
            onChange={(e) => setMonthLabel(e.target.value)}
            className="w-full sm:w-80 px-4 py-3 text-lg border border-slate-300 rounded-lg"
            placeholder="e.g. May 2026"
          />

          {employeeCount !== null && (
            <p className="mt-4 text-slate-600">
              Found <span className="font-semibold">{employeeCount}</span> employee
              {employeeCount === 1 ? "" : "s"} in this sheet.
            </p>
          )}
        </div>
      )}

      {/* Advanced options, hidden by default so the page stays simple */}
      {sheetNames.length > 0 && (
        <div className="mb-6">
          <button
            onClick={() => setShowAdvanced((v) => !v)}
            className="text-brand-600 hover:text-brand-700 underline text-sm"
          >
            {showAdvanced ? "Hide advanced options" : "Show advanced options (optional)"}
          </button>

          {showAdvanced && (
            <div className="bg-white border border-slate-200 rounded-2xl shadow-sm p-6 mt-3">
              <p className="text-slate-500 mb-4">
                You do not normally need to change anything here. The payslip
                template only needs to be updated if the Academy changes its
                logo or letterhead design.
              </p>

              <label className="block text-sm font-medium text-slate-600 mb-1">
                Payslip template (.docx), optional
              </label>
              <input
                ref={templateInputRef}
                type="file"
                accept=".docx"
                onChange={(e) => setTemplateFile(e.target.files?.[0] || null)}
                className="block mb-4 text-sm"
              />

              <label className="block text-sm font-medium text-slate-600 mb-1">
                Professional Tax column name for this financial year
              </label>
              <input
                type="text"
                value={ptaxColumn}
                onChange={(e) => setPtaxColumn(e.target.value)}
                className="w-full sm:w-80 px-4 py-3 border border-slate-300 rounded-lg"
              />
              <p className="text-xs text-slate-400 mt-1">
                This normally only changes once a year, for example from
                prof_tax_25_26 to prof_tax_26_27.
              </p>
            </div>
          )}
        </div>
      )}

      {/* Step 3: Generate */}
      {sheetNames.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-2xl shadow-sm p-6 mb-6">
          <h2 className="text-xl font-semibold text-slate-800 mb-1">
            Step 3: Create the payslips
          </h2>
          <p className="text-slate-500 mb-4">
            This will create one payslip for every employee and download them
            all together in a single .zip file.
          </p>

          <button
            onClick={handleGenerate}
            disabled={status === "generating"}
            className="w-full sm:w-auto px-8 py-5 text-xl font-bold rounded-xl bg-green-600 text-white hover:bg-green-700 disabled:opacity-60 disabled:cursor-not-allowed transition"
          >
            {status === "generating" ? "Creating payslips..." : "Generate Payslips"}
          </button>
        </div>
      )}

      {/* Status messages */}
      {status === "error" && errorMsg && (
        <div className="bg-red-50 border border-red-200 text-red-700 rounded-xl p-4 mb-6">
          <p className="font-medium">There was a problem</p>
          <p>{errorMsg}</p>
        </div>
      )}

      {status === "done" && (
        <div className="bg-green-50 border border-green-200 text-green-800 rounded-xl p-6 mb-6">
          <p className="font-semibold text-lg mb-1">All done!</p>
          <p>
            {generatedCount !== null
              ? `${generatedCount} payslip${generatedCount === 1 ? "" : "s"} were created and downloaded.`
              : "Your payslips were created and downloaded."}{" "}
            Look for the file in your computer&apos;s Downloads folder.
          </p>
          <button
            onClick={startOver}
            className="mt-4 px-5 py-2 rounded-lg border border-green-400 text-green-800 hover:bg-green-100"
          >
            Create payslips for another month
          </button>
        </div>
      )}

      <p className="text-center text-xs text-slate-400 mt-10">
        If a payslip looks wrong, double check the Excel file has the right
        columns and try again. Nothing is changed or deleted from your
        original Excel file.
      </p>
    </main>
  );
}
