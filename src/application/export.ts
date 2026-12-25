import { execFile } from "node:child_process";
import fs from "node:fs/promises";
import path from "node:path";
import { promisify } from "node:util";
import type { PluginRuntimeDependencyStatus } from "@dashbear/plugin-sdk";

const execFileAsync = promisify(execFile);

async function probePath(cmd: string, args: string[], timeout = 4000): Promise<string | null> {
  try {
    const { stdout } = await execFileAsync(cmd, args, { windowsHide: true, timeout });
    const out = stdout.trim();
    return out || null;
  } catch {
    return null;
  }
}

export async function detectOfficeEngines() {
  let wordPath: string | null = null;
  let wpsPath: string | null = null;
  if (process.platform === "win32") {
    wordPath = await probePath("powershell.exe", [
      "-NoProfile",
      "-Command",
      "(Get-ItemProperty -Path 'HKLM:\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\WINWORD.EXE' -ErrorAction SilentlyContinue).'(default)'",
    ]);
    wpsPath = await probePath("powershell.exe", [
      "-NoProfile",
      "-Command",
      "(Get-ItemProperty -Path 'HKCU:\\SOFTWARE\\Kingsoft\\Office\\6.0\\Common' -ErrorAction SilentlyContinue).InstallRoot",
    ]);
  }
  const soffice = await probePath(process.platform === "win32" ? "where.exe" : "which", ["soffice"]);
  return { wordPath, wpsPath, soffice };
}

export async function checkWritingRuntime(): Promise<PluginRuntimeDependencyStatus[]> {
  const { wordPath, wpsPath, soffice } = await detectOfficeEngines();
  return [
    {
      id: "word-desktop",
      label: "Microsoft Word（原生精排与高保真 PDF 导出）",
      available: Boolean(wordPath),
      optional: true,
      detail: wordPath ? `已检测：${wordPath}` : "未检测到 Microsoft Word（不影响内置编辑，导出 PDF 将尝试回退）",
    },
    {
      id: "wps-office",
      label: "WPS Office（本机精排联动）",
      available: Boolean(wpsPath),
      optional: true,
      detail: wpsPath ? `已检测：${wpsPath}` : "未检测到 WPS Office（可选）",
    },
    {
      id: "libreoffice",
      label: "LibreOffice（跨平台无头 PDF 导出回退）",
      available: Boolean(soffice),
      optional: true,
      detail: soffice ? `已检测：${soffice.split(/\r?\n/)[0]}` : "未安装 LibreOffice（Windows 下已装 Word 时无需安装）",
    },
  ];
}

export async function exportDocxToPdf(inputDocx: string, outputPdf: string): Promise<{ engine: string; bytes: number }> {
  await fs.mkdir(path.dirname(outputPdf), { recursive: true });
  const { wordPath, soffice } = await detectOfficeEngines();

  if (process.platform === "win32" && wordPath) {
    const script = `
$ErrorActionPreference = 'Stop'
$docx = [System.IO.Path]::GetFullPath($env:DB_EXPORT_DOCX)
$pdf = [System.IO.Path]::GetFullPath($env:DB_EXPORT_PDF)
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Open($docx)
  $doc.ExportAsFixedFormat($pdf, 17)
  $doc.Close(0)
} finally {
  $word.Quit()
  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}`;
    await execFileAsync("powershell.exe", ["-NoProfile", "-Command", script], {
      windowsHide: true,
      timeout: 45_000,
      env: { ...process.env, DB_EXPORT_DOCX: inputDocx, DB_EXPORT_PDF: outputPdf },
    });
    const st = await fs.stat(outputPdf);
    return { engine: "microsoft-word-com", bytes: st.size };
  }

  if (soffice) {
    const outDir = path.dirname(outputPdf);
    await execFileAsync(soffice.split(/\r?\n/)[0]!, ["--headless", "--convert-to", "pdf", "--outdir", outDir, inputDocx], {
      windowsHide: true,
      timeout: 45_000,
    });
    const generated = path.join(outDir, path.basename(inputDocx, path.extname(inputDocx)) + ".pdf");
    if (path.resolve(generated) !== path.resolve(outputPdf)) {
      await fs.rename(generated, outputPdf);
    }
    const st = await fs.stat(outputPdf);
    return { engine: "libreoffice", bytes: st.size };
  }

  throw Error("未检测到 Microsoft Word 或 LibreOffice，无法在后台静默导出 PDF；可点击「本地打开」使用 Word/WPS 另存为 PDF。");
}

export async function convertDocToDocx(inputDoc: string, outputDocx: string): Promise<{ engine: string; bytes: number }> {
  await fs.mkdir(path.dirname(outputDocx), { recursive: true });
  const { wordPath, soffice } = await detectOfficeEngines();

  if (process.platform === "win32" && wordPath) {
    const script = `
$ErrorActionPreference = 'Stop'
$src = [System.IO.Path]::GetFullPath($env:DB_CONV_SRC)
$dst = [System.IO.Path]::GetFullPath($env:DB_CONV_DST)
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Open($src)
  $doc.SaveAs([ref]$dst, [ref]16)
  $doc.Close(0)
} finally {
  $word.Quit()
  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}`;
    await execFileAsync("powershell.exe", ["-NoProfile", "-Command", script], {
      windowsHide: true,
      timeout: 45_000,
      env: { ...process.env, DB_CONV_SRC: inputDoc, DB_CONV_DST: outputDocx },
    });
    const st = await fs.stat(outputDocx);
    return { engine: "microsoft-word-com", bytes: st.size };
  }

  if (soffice) {
    const outDir = path.dirname(outputDocx);
    await execFileAsync(soffice.split(/\r?\n/)[0]!, ["--headless", "--convert-to", "docx", "--outdir", outDir, inputDoc], {
      windowsHide: true,
      timeout: 45_000,
    });
    const generated = path.join(outDir, path.basename(inputDoc, path.extname(inputDoc)) + ".docx");
    if (path.resolve(generated) !== path.resolve(outputDocx)) {
      await fs.rename(generated, outputDocx);
    }
    const st = await fs.stat(outputDocx);
    return { engine: "libreoffice", bytes: st.size };
  }

  throw Error("未检测到 Microsoft Word 或 LibreOffice，无法自动将旧版 .doc 转换为 .docx，请先手工另存为 .docx 后重试。");
}
