import { NextRequest, NextResponse } from "next/server";
import { promises as fs } from "fs";
import path from "path";
import JSZip from "jszip";
import {
  parseExcelEmployees,
  buildDocumentXml,
  createDocxFromTemplateBuffer,
} from "./payslipGenerator";

export const runtime = "nodejs";

export async function POST(req: NextRequest) {
  try {
    const formData = await req.formData();

    const excel = formData.get("excel") as File | null;
    const template = formData.get("template") as File | null;
    const sheet = (formData.get("sheet") as string) || "";
    const month = (formData.get("month") as string) || "";
    const ptaxColumn = (formData.get("ptaxColumn") as string) || "prof_tax_26_27";

    if (!excel || !sheet || !month) {
      return NextResponse.json(
        { error: "Missing the salary file, sheet name, or month." },
        { status: 400 }
      );
    }

    const excelBuffer = Buffer.from(await excel.arrayBuffer());

    let templateBuffer: Buffer;
    if (template) {
      templateBuffer = Buffer.from(await template.arrayBuffer());
    } else {
      const templatePath = path.join(process.cwd(), "scripts", "default_template.docx");
      templateBuffer = await fs.readFile(templatePath);
    }

    const employees = parseExcelEmployees(excelBuffer, sheet);

    if (employees.length === 0) {
      return NextResponse.json(
        {
          error:
            "No employees were found in the specified sheet. Please check the sheet name.",
        },
        { status: 422 }
      );
    }

    const outputZip = new JSZip();

    for (const emp of employees) {
      const empName = emp.name.trim();
      const safeName = empName.replace(/ /g, "_").replace(/\//g, "_");
      const xml = buildDocumentXml(emp, month, ptaxColumn);
      const docxBuffer = await createDocxFromTemplateBuffer(templateBuffer, xml);
      outputZip.file(`${safeName}.docx`, docxBuffer);
    }

    const zipBuffer = await outputZip.generateAsync({
      type: "nodebuffer",
      compression: "DEFLATE",
    });

    return new NextResponse(new Uint8Array(zipBuffer), {
      status: 200,
      headers: {
        "Content-Type": "application/zip",
        "Content-Disposition": `attachment; filename="Payslips.zip"`,
        "X-Generated-Count": String(employees.length),
      },
    });
  } catch (err: any) {
    console.error("Payslip Generation Error:", err);
    return NextResponse.json(
      { error: err?.message || "Something went wrong while creating the payslips." },
      { status: 500 }
    );
  }
}

