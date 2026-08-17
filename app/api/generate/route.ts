import { NextRequest, NextResponse } from "next/server";
import { spawn } from "child_process";
import { promises as fs } from "fs";
import os from "os";
import path from "path";
import archiver from "archiver";

export const runtime = "nodejs";

// Which python command to use. On Windows, "python" is standard; "python3" can trigger MS Store alias.
const PYTHON_CMD =
  process.env.PYTHON_CMD || (process.platform === "win32" ? "python" : "python3");

async function runPython(args: string[], cwd: string): Promise<string> {
  return new Promise((resolve, reject) => {
    const proc = spawn(PYTHON_CMD, args, {
      cwd,
      env: { ...process.env, PYTHONIOENCODING: "utf-8" },
    });
    let stdout = "";
    let stderr = "";
    proc.stdout.on("data", (d) => (stdout += d.toString()));
    proc.stderr.on("data", (d) => (stderr += d.toString()));
    proc.on("error", (err) => {
      reject(
        new Error(
          `Could not start Python (${PYTHON_CMD}). Please make sure Python is installed on this computer. Details: ${err.message}`
        )
      );
    });
    proc.on("close", (code) => {
      if (code !== 0) {
        reject(new Error(stderr || stdout || `Python exited with code ${code}`));
      } else {
        resolve(stdout);
      }
    });
  });
}

function zipDirectory(sourceDir: string, outPath: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const output = require("fs").createWriteStream(outPath);
    const archive = archiver("zip", { zlib: { level: 9 } });

    output.on("close", () => resolve());
    archive.on("error", (err: Error) => reject(err));

    archive.pipe(output);
    archive.directory(sourceDir, false);
    archive.finalize();
  });
}

export async function POST(req: NextRequest) {
  let workDir = "";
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

    // Create a private, temporary working folder for this request.
    workDir = await fs.mkdtemp(path.join(os.tmpdir(), "payslips-"));
    const outDir = path.join(workDir, "payslips");
    await fs.mkdir(outDir, { recursive: true });

    const excelPath = path.join(workDir, "salary.xlsx");
    await fs.writeFile(excelPath, new Uint8Array(await excel.arrayBuffer()));

    let templatePath: string;
    if (template) {
      templatePath = path.join(workDir, "template.docx");
      await fs.writeFile(templatePath, new Uint8Array(await template.arrayBuffer()));
    } else {
      // Fall back to the default template bundled with this app.
      templatePath = path.join(process.cwd(), "scripts", "default_template.docx");
    }

    const scriptPath = path.join(process.cwd(), "scripts", "generate_payslips.py");

    const stdout = await runPython(
      [
        scriptPath,
        "--excel",
        excelPath,
        "--sheet",
        sheet,
        "--template",
        templatePath,
        "--month",
        month,
        "--ptax_col",
        ptaxColumn,
        "--outdir",
        outDir,
      ],
      workDir
    );

    const files = await fs.readdir(outDir);
    const docxFiles = files.filter((f) => f.endsWith(".docx"));

    if (docxFiles.length === 0) {
      return NextResponse.json(
        {
          error:
            "No payslips were created. Please check that the sheet name and salary file are correct.",
        },
        { status: 422 }
      );
    }

    const zipPath = path.join(workDir, "payslips.zip");
    await zipDirectory(outDir, zipPath);

    const zipBuffer = await fs.readFile(zipPath);

    return new NextResponse(new Uint8Array(zipBuffer), {
      status: 200,
      headers: {
        "Content-Type": "application/zip",
        "Content-Disposition": `attachment; filename="Payslips.zip"`,
        "X-Generated-Count": String(docxFiles.length),
      },
    });
  } catch (err: any) {
    console.error(err);
    return NextResponse.json(
      { error: err?.message || "Something went wrong while creating the payslips." },
      { status: 500 }
    );
  } finally {
    if (workDir) {
      fs.rm(workDir, { recursive: true, force: true }).catch(() => {});
    }
  }
}
