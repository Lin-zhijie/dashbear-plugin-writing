import { execFile } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

function helperScriptPath(): string {
  return fileURLToPath(new URL("../../scripts/audit_pagination.py", import.meta.url));
}

export interface PaginationAuditResult {
  ok: boolean;
  pdf: string;
  pageCount: number;
  issueCount: number;
  gate: "pass" | "warn" | "fail";
  issues: Array<{
    page: number;
    level: "error" | "warn" | "info";
    code: string;
    message: string;
    suggestion?: string;
  }>;
}

export async function auditPdfPagination(pdfPath: string): Promise<PaginationAuditResult> {
  const script = helperScriptPath();
  const absPdf = path.resolve(pdfPath);
  const candidates = process.platform === "win32" ? ["python", "py"] : ["python3", "python"];
  let lastErr: Error | null = null;
  for (const bin of candidates) {
    const argv = bin === "py" ? ["-3", "-B", "-X", "utf8", script, "--pdf", absPdf] : ["-B", "-X", "utf8", script, "--pdf", absPdf];
    try {
      const stdout = await new Promise<string>((resolve, reject) => {
        execFile(bin, argv, { windowsHide: true, maxBuffer: 16 * 1024 * 1024 }, (err, out, errOut) => {
          if (err) {
            try {
              const parsed = JSON.parse(out.trim());
              if (parsed?.error) return reject(new Error(String(parsed.error)));
            } catch {}
            return reject(new Error((out || errOut || err.message || "").trim()));
          }
          resolve(out);
        });
      });
      const parsed = JSON.parse(stdout.trim()) as PaginationAuditResult & { error?: string };
      if (parsed.ok === false) throw new Error(parsed.error || "PDF 分页审计失败");
      return parsed;
    } catch (e) {
      lastErr = e as Error;
      if ((e as NodeJS.ErrnoException)?.code === "ENOENT") continue;
      break;
    }
  }
  throw lastErr ?? new Error("未找到可用的 Python 运行环境执行 PDF 分页审计");
}
