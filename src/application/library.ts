import fs from "node:fs/promises";
import path from "node:path";
import { z } from "zod";
import {
  atomic,
  atomicOverwrite,
  existsDir,
  existsFile,
  hashBytes,
  hashText,
  json,
  locked,
  readBytes,
  readText,
  segment,
  within,
} from "../core/storage.js";
import {
  addCommentToDocx,
  addTrackedReplaceToDocx,
  createStarterDocx,
  deleteCommentInDocx,
  exportCleanDocx,
  hotReplaceLinkedImageInDocx,
  insertLinkedCitationToDocx,
  insertLinkedImageToDocx,
  inspectDocx,
  resolveRevisionInDocx,
  type DocType,
} from "../core/ooxml.js";
import { exportDocxToPdf, convertDocToDocx } from "./export.js";
import {
  assertNoDocLineageCycle,
  computeDocLineageGraph,
  detectSuggestedDocLineages,
} from "../core/lineage.js";
import { diffTemplateDocx, inspectTemplateDocx } from "../core/template-analyzer.js";
import { assembleTemplateFaithfulDocx, assemblySpecSchema } from "../core/assembler.js";
import { runCheckV2 } from "../core/check-v2.js";
import { auditPdfPagination } from "./pagination-audit.js";
import { tempDir } from "@dashbear/user-data";

export const docTypeSchema = z.enum(["proposal", "thesis", "paper", "report"]);

export const WORKSPACE_SUBDIRS = [
  { name: "sources", purpose: "申报指南原文、往年函评意见、提纲草稿与预算明细" },
  { name: "reviews", purpose: "持久化逻辑与格式体检报告（check-latest.json）与模拟函评报告" },
  { name: "variants", purpose: "候选分支稿与自动备份快照（backup-*.docx）" },
  { name: "exports", purpose: "投稿级导出件（submission.pdf / clean.docx）" },
  { name: "tmp", purpose: "临时解析缓存与渲染中间产物（可安全清理）" },
] as const;

export const assetLinkSchema = z.object({
  uri: z.string().min(1),
  pluginId: z.string().min(1),
  kind: z.string().min(1),
  key: z.string().min(1),
  title: z.string(),
  role: z.enum(["figure", "citation", "reference"]),
  embeddedSha256: z.string().optional(),
  sourceRevisionSha256: z.string().optional(),
  label: z.string().optional(),
  caption: z.string().optional(),
  workspaceDir: z.string().optional(),
  formattedGb7714: z.string().optional(),
  syncMode: z.enum(["auto", "manual"]).default("auto"),
  syncedAt: z.string(),
});

export type AssetLink = z.infer<typeof assetLinkSchema>;

const recordSchema = z
  .object({
    key: z.string(),
    title: z.string(),
    docType: docTypeSchema.default("proposal"),
    fundingType: z.string().optional(),
    fundingProfile: z.enum(["nsfc", "most-key-rd", "provincial", "thesis", "general"]).optional(),
    role: z.enum(["draft", "template"]).default("draft"),
    readOnly: z.boolean().default(false),
    sourceTemplateKey: z.string().optional(),
    supersedes: z.string().optional(),
    archived: z.boolean().optional(),
    archivedAt: z.string().optional(),
    targetChars: z.number().int().positive().optional(),
    note: z.string().default(""),
    editedBy: z.enum(["human", "ai"]).default("human"),
    contentSha256: z.string(),
    pdfPageCount: z.number().int().positive().optional(),
    pdfExportedAt: z.string().optional(),
    assetLinks: z.array(assetLinkSchema).default([]),
    linkedRuns: z
      .array(
        z.object({
          runId: z.string(),
          note: z.string().optional(),
          linkedAt: z.string().optional(),
        }),
      )
      .optional(),
    history: z.array(z.record(z.string(), z.unknown())).default([]),
    lastCheckAt: z.string().optional(),
    updatedAt: z.string(),
  })
  .passthrough();

export type WritingRecord = z.infer<typeof recordSchema>;

function initialReadme(rec: WritingRecord): string {
  const kindLabel =
    rec.docType === "proposal"
      ? `基金申请书${rec.fundingType ? `（${rec.fundingType}）` : ""}`
      : rec.docType === "thesis"
        ? "学位论文"
        : rec.docType === "paper"
          ? "中文学术论文"
          : "研究报告";
  const lines = [
    `# ${rec.title}`,
    "",
    `- **文稿标识**：\`${rec.key}\``,
    `- **文稿类型**：${kindLabel}`,
    ...(rec.targetChars ? [`- **目标字数**：约 ${rec.targetChars} 字`] : []),
    ...(rec.note ? [`- **核心定位**：${rec.note}`] : []),
    "",
    "## 产物工作区目录约定",
    "- `document.docx`：主源稿（原生 OOXML，保护人类手写与官方模板样式）",
    "- `sources/`：申报指南原文、往年函评意见、提纲与预算资料（按需存放）",
    "- `reviews/`：逻辑/格式体检报告（`check-latest.json`）与模拟函评报告（`mock-review-*.md`）",
    "- `variants/`：候选分支稿与自动备份（`backup-*.docx`）",
    "- `exports/`：投稿导出 PDF 与去修订干净版 `.docx`",
    "",
    "## 立项主线与五维逻辑对齐",
    "- **核心科学问题**：待补充",
    "- **主要研究内容**：待补充",
    "- **核心创新点**：待补充",
    "",
    "## 演进与审校记录",
    `- ${rec.updatedAt}：初始化文稿产物工作区。`,
    "",
  ];
  return lines.join("\n");
}

async function appendReadmeEntry(docDir: string, rec: WritingRecord, entryLine: string) {
  const readmeFile = path.join(docDir, "README.md");
  let existing = await readText(readmeFile);
  if (existing === null) {
    existing = initialReadme(rec);
  }
  const heading = "## 演进与审校记录";
  const stamp = new Date().toISOString().slice(0, 19).replace("T", " ");
  const bullet = `- ${stamp}：${entryLine}`;
  const updated = existing.includes(heading)
    ? existing.trimEnd() + "\n" + bullet + "\n"
    : existing.trimEnd() + `\n\n${heading}\n${bullet}\n`;
  await atomicOverwrite(readmeFile, updated);
}

async function listDirNames(dir: string): Promise<string[]> {
  try {
    const entries = await fs.readdir(dir, { withFileTypes: true });
    return entries
      .filter((e) => e.isFile() && !e.isSymbolicLink() && !e.name.endsWith(".tmp"))
      .map((e) => e.name)
      .sort();
  } catch {
    return [];
  }
}

export function keyFromWorkspacePath(rawPath?: string): string | undefined {
  if (!rawPath) return undefined;
  const clean = rawPath.replaceAll("\\", "/").replace(/^\/+/, "");
  const m = /^writing\/docs\/([^/]+)(?:\/|$)/.exec(clean);
  return m ? segment(m[1]!) : undefined;
}

async function docState(workspaceRoot: string, key: string) {
  const safeKey = segment(key);
  const baseDir = await within(workspaceRoot, "writing", "docs", safeKey);
  const docxFile = await within(baseDir, "document.docx");
  const recordFile = await within(baseDir, "record.json");
  const readmeFile = path.join(baseDir, "README.md");
  const [rawRecord, rawDocx] = await Promise.all([readText(recordFile), readBytes(docxFile)]);
  const record = rawRecord ? recordSchema.parse(JSON.parse(rawRecord)) : null;
  const actualSha256 = rawDocx ? hashBytes(rawDocx) : null;
  const externalChanged = Boolean(record && actualSha256 && record.contentSha256 !== actualSha256);
  return {
    key: safeKey,
    relativeDir: `writing/docs/${safeKey}`,
    baseDir,
    docxFile,
    recordFile,
    readmeFile,
    rawRecord,
    record,
    rawDocx,
    actualSha256,
    externalChanged,
  };
}

async function backupDocx(baseDir: string, rawDocx: Buffer, label = "backup"): Promise<string> {
  const stamp = new Date().toISOString().replaceAll(":", "-").replaceAll(".", "-");
  const name = `${label}-${stamp}.docx`;
  const target = await within(baseDir, "variants", name);
  await atomicOverwrite(target, rawDocx);
  return name;
}

async function listAllKeys(workspaceRoot: string): Promise<string[]> {
  const docsDir = await within(workspaceRoot, "writing", "docs");
  try {
    const entries = await fs.readdir(docsDir, { withFileTypes: true });
    return entries
      .filter((e) => e.isDirectory() && !e.isSymbolicLink())
      .map((e) => e.name)
      .sort();
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== "ENOENT") throw err;
    return [];
  }
}

function indexRow(k: string, rec: WritingRecord) {
  return `- **${rec.title}**（\`${k}\`，${rec.docType}）— [档案 README](docs/${k}/README.md) · [Word 主稿](docs/${k}/document.docx) · 更新于 ${rec.updatedAt}`;
}

function renderIndex(rows: string[]) {
  return ["# 中文写作文稿索引", "", rows.length ? rows.join("\n") : "_尚未创建任何文稿产物工作区。_", ""].join("\n");
}

async function rebuildRootIndex(workspaceRoot: string) {
  const keys = await listAllKeys(workspaceRoot);
  const rows: string[] = [];
  for (const k of keys) {
    try {
      const s = await docState(workspaceRoot, k);
      if (!s.record) continue;
      rows.push(indexRow(k, s.record));
    } catch {}
  }
  const indexFile = await within(workspaceRoot, "writing", "README.md");
  await atomicOverwrite(indexFile, renderIndex(rows));
}

function issue(root: string, name: string, code: string, summary: string, revision = "", mode = "observe") {
  const key = hashText(JSON.stringify([path.resolve(root), name, code]));
  return { key, id: hashText(key + revision + mode), code, summary, mode };
}

type DocState = Awaited<ReturnType<typeof docState>>;

// Reuse the list pass. Keep at most one manuscript in memory and never return the index text.
async function scanWriting(
  root: string,
  visit?: (s: DocState & { record: WritingRecord }) => Promise<void>,
  inspect = true,
) {
  const backgroundIssues = [];
  const rows: string[] = [];
  let writable = false;
  for (const k of await listAllKeys(root)) {
    const s = await docState(root, k).catch(() => null);
    if (s?.record) await visit?.({ ...s, record: s.record });
    if (!inspect) continue;
    if (!s?.record || s.record.key !== k) {
      backgroundIssues.push(issue(root, k, "writing.record", "文稿记录缺失、不可读或与目录不符。保留全部原件，不自动改写。"));
      continue;
    }
    if (!s.rawDocx?.length) {
      backgroundIssues.push(issue(root, k, "writing.source", "Word 主稿缺失或为空。保留记录与备份，不自动选择替代稿。"));
    } else if (s.externalChanged) {
      backgroundIssues.push(issue(root, k, "writing.external", "Word 主稿在外部发生变化。保留原件与版本记录，不覆盖或自动确认。", s.actualSha256!));
    }
    rows.push(indexRow(k, s.record));
    writable ||= !s.record.readOnly && !s.record.archived;
  }
  let repair: { id: string; file: string; content: string } | undefined;
  if (rows.length) {
    const file = path.join(await within(root, "writing"), "README.md");
    const st = await fs.lstat(file).catch((err) => {
      if (err.code !== "ENOENT") throw err;
    });
    if (st && !st.isFile()) {
      backgroundIssues.push(issue(root, "", "writing.index-unsafe", "文稿总索引不是普通文件，不读取或替换该路径。"));
    } else if (!st && (!writable || backgroundIssues.length)) {
      backgroundIssues.push(issue(root, "", "writing.index-missing", "文稿总索引缺失。文稿受保护或记录有待核对，保留现场。"));
    } else if (!st) {
      const content = renderIndex(rows);
      const entry = issue(root, "", "writing.index-missing", "文稿总索引缺失。按已核实的文稿记录排他补建，不更改 Word 主稿、档案或已有索引。", hashText(content), "auto");
      backgroundIssues.push(entry);
      repair = { id: entry.id, file, content };
    }
  }
  return { backgroundIssues, repair };
}

export async function writingBackground(root: string, action: string, payload: unknown) {
  if (action === "background.inspect") {
    z.strictObject({}).parse(payload);
  } else if (action === "background.repair") {
    const { ids } = z.strictObject({ ids: z.array(z.string().min(1).max(128)) }).parse(payload);
    const candidate = (await scanWriting(root)).repair;
    if (candidate && ids.includes(candidate.id)) {
      await locked(await within(root, "writing", ".writing.lock"), async () => {
        const { repair } = await scanWriting(root);
        if (repair?.id !== candidate.id) return;
        await atomic(repair.file, repair.content, null).catch((err) => {
          if (err.code !== "EEXIST") throw err;
        });
      });
    }
  } else throw Error("未知后台操作");
  return { backgroundIssues: (await scanWriting(root)).backgroundIssues };
}

function assertWritable(rec: WritingRecord) {
  if (rec.readOnly) {
    throw Error(
      `文稿「${rec.title}」（${rec.key}）已锁定为只读官方模板，禁止直接修改。请先通过 dashbear-writing create --key <新标识> --from-doc ${rec.key} 派生新草稿。`,
    );
  }
}

async function readDocOrDocxBytes(filePath: string): Promise<Buffer> {
  const abs = path.resolve(filePath);
  if (abs.toLowerCase().endsWith(".doc") && !abs.toLowerCase().endsWith(".docx")) {
    const tmpDir = await fs.mkdtemp(path.join(tempDir(), "dashbear-doc-conv-"));
    const outDocx = path.join(tmpDir, "converted.docx");
    try {
      await convertDocToDocx(abs, outDocx);
      return await fs.readFile(outDocx);
    } finally {
      await fs.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
    }
  }
  return fs.readFile(abs);
}

/**
 * 申请书专项体检（兼容入口，已全面升级至 runCheckV2）。
 */
function runProposalCheck(rec: WritingRecord, inspection: Awaited<ReturnType<typeof inspectDocx>>) {
  const issues: Array<{ level: "warn" | "info"; code: string; message: string; paragraphId?: string }> = [];

  if (rec.docType === "proposal") {
    const headingBlob = inspection.outline.map((o) => o.title).join(" ");
    const requiredDimensions: Array<{ name: string; pattern: RegExp }> = [
      { name: "立项依据", pattern: /立项|背景|意义/ },
      { name: "研究内容与科学问题", pattern: /研究内容|科学问题|研究目标/ },
      { name: "研究方案与可行性", pattern: /研究方案|技术路线|可行性/ },
      { name: "特色与创新", pattern: /特色|创新/ },
      { name: "研究基础与计划", pattern: /研究基础|工作条件|年度|计划/ },
    ];
    for (const dim of requiredDimensions) {
      if (!dim.pattern.test(headingBlob)) {
        issues.push({
          level: "warn",
          code: "missing-section",
          message: `目录中未检测到「${dim.name}」对应章节标题，请核对申请书五维结构完整性。`,
        });
      }
    }
  }

  if (rec.targetChars && inspection.stats.totalChars > rec.targetChars * 1.15) {
    issues.push({
      level: "warn",
      code: "over-word-limit",
      message: `当前总字数 ${inspection.stats.totalChars} 超出目标字数（${rec.targetChars}）15% 以上，建议精简。`,
    });
  }

  const clichePattern = /综上所述不难看出|赋能|抓手|极具前景|前所未有的重大突破|填补国内外空白/;
  for (const p of inspection.paragraphs) {
    const m = clichePattern.exec(p.text);
    if (m) {
      issues.push({
        level: "info",
        code: "academic-cliche",
        paragraphId: p.id,
        message: `段落 ${p.id} 含常见空泛套话「${m[0]}」，建议改为具体机理或定量对比证据。`,
      });
    }
  }

  if (inspection.stats.revisionCount > 0) {
    issues.push({
      level: "info",
      code: "pending-revisions",
      message: `正文尚有 ${inspection.stats.revisionCount} 处未决修订（Track Changes），投稿导出前请逐条接受或拒绝。`,
    });
  }
  if (inspection.stats.commentCount > 0) {
    issues.push({
      level: "info",
      code: "open-comments",
      message: `正文尚有 ${inspection.stats.commentCount} 条未解决批注。`,
    });
  }

  return {
    checkedAt: new Date().toISOString(),
    key: rec.key,
    docType: rec.docType,
    stats: inspection.stats,
    assetLinkCount: rec.assetLinks.length,
    embeddedFigureAnchorCount: inspection.embeddedAssets.length,
    issues,
  };
}

export async function writingLibrary(
  workspaceRoot: string,
  action: string,
  input: Record<string, unknown> = {},
  inspect = false,
): Promise<unknown> {
  const lockFile = await within(workspaceRoot, "writing", ".writing.lock");

  // ── 只读动作（不加写锁，首屏零阻塞）──
  if (action === "stat") {
    const key = String(input.key || "");
    const s = await docState(workspaceRoot, key);
    if (!s.record || !s.rawDocx) throw Error("未找到文稿：" + key);
    const docxStat = await fs.stat(s.docxFile).catch(() => null);
    return {
      key: s.key,
      actualSha256: s.actualSha256,
      recordSha256: s.record.contentSha256,
      updatedAt: s.record.updatedAt,
      docxMtimeMs: docxStat?.mtimeMs ?? 0,
      docxBytes: s.rawDocx.length,
    };
  }

  if (action === "template inspect") {
    let bytes: Buffer;
    let sourceLabel = "";
    if (typeof input.file === "string" && input.file.trim()) {
      bytes = await readDocOrDocxBytes(input.file.trim());
      sourceLabel = path.resolve(input.file.trim());
    } else if (typeof input.key === "string" && input.key.trim()) {
      const s = await docState(workspaceRoot, input.key.trim());
      if (!s.record || !s.rawDocx) throw Error("未找到文稿：" + input.key);
      bytes = s.rawDocx;
      sourceLabel = `${s.relativeDir}/document.docx`;
    } else {
      throw Error("template inspect 需要提供 --file <模板路径> 或 --key <文稿标识>");
    }
    const analysis = await inspectTemplateDocx(bytes);
    return { source: sourceLabel, ...analysis };
  }

  if (action === "template diff") {
    const fromArg = typeof input.from === "string" ? input.from.trim() : "";
    const toArg = typeof input.to === "string" ? input.to.trim() : "";
    if (!fromArg || !toArg) throw Error("template diff 需要提供 --from <旧模板> 与 --to <新模板>");
    const [fromBytes, toBytes] = await Promise.all([
      readDocOrDocxBytes(fromArg),
      readDocOrDocxBytes(toArg),
    ]);
    return diffTemplateDocx(fromBytes, toBytes);
  }

  if (action === "list") {
    const items: Awaited<ReturnType<typeof summary>>[] = [];
    async function summary(s: DocState & { record: WritingRecord }) {
      const [readmeExists, hasPdf, hasCleanDocx, checkRaw, docxStat] = await Promise.all([
        existsFile(s.readmeFile),
        existsFile(path.join(s.baseDir, "exports", "submission.pdf")),
        existsFile(path.join(s.baseDir, "exports", "clean.docx")),
        readText(path.join(s.baseDir, "reviews", "check-latest.json")),
        fs.stat(s.docxFile).catch(() => null),
      ]);
      let cachedStats: {
        totalChars?: number;
        chineseChars?: number;
        figureCount?: number;
        revisionCount?: number;
        commentCount?: number;
      } | undefined;
      if (checkRaw) {
        try {
          const parsed = JSON.parse(checkRaw) as { stats?: typeof cachedStats };
          if (parsed?.stats && typeof parsed.stats === "object") cachedStats = parsed.stats;
        } catch {}
      }
      const effectiveUpdatedAt =
        docxStat && docxStat.mtimeMs > Date.parse(s.record.updatedAt || "")
          ? new Date(docxStat.mtimeMs).toISOString()
          : s.record.updatedAt;
      return {
        key: s.key,
        title: s.record.title,
        docType: s.record.docType,
        fundingType: s.record.fundingType,
        fundingProfile: s.record.fundingProfile,
        role: s.record.role ?? "draft",
        readOnly: Boolean(s.record.readOnly),
        sourceTemplateKey: s.record.sourceTemplateKey,
        supersedes: s.record.supersedes,
        archived: Boolean(s.record.archived),
        archivedAt: s.record.archivedAt,
        targetChars: s.record.targetChars,
        note: s.record.note,
        editedBy: s.record.editedBy,
        contentSha256: s.actualSha256 ?? s.record.contentSha256,
        externalChanged: s.externalChanged,
        assetLinkCount: s.record.assetLinks.length,
        updatedAt: effectiveUpdatedAt,
        relativeDir: s.relativeDir,
        docxPath: `${s.relativeDir}/document.docx`,
        docxBytes: s.rawDocx?.length ?? 0,
        hasCleanDocx,
        cleanDocxPath: hasCleanDocx ? `${s.relativeDir}/exports/clean.docx` : undefined,
        hasPdf,
        pdfPath: hasPdf ? `${s.relativeDir}/exports/submission.pdf` : undefined,
        pdfPageCount: s.record.pdfPageCount,
        pdfExportedAt: s.record.pdfExportedAt,
        readmePath: `${s.relativeDir}/README.md`,
        readmeExists,
        stats: cachedStats,
      };
    }
    const { backgroundIssues } = await scanWriting(workspaceRoot, async (s) => {
      items.push(await summary(s));
    }, inspect);
    items.sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
    const lineageMap = computeDocLineageGraph(items);
    const enriched = items.map((it) => ({
      ...it,
      ...(lineageMap.get(it.key) ?? {
        supersededBy: [],
        lineage: [it.key],
        lineageRoot: it.key,
        versionIndex: 1,
        versionTotal: 1,
        isLatest: true,
      }),
    }));
    const suggestedLineages = detectSuggestedDocLineages(items);
    return { items: enriched, suggestedLineages, ...(inspect && { backgroundIssues }) };
  }

  if (action === "overview.summary") {
    const res = (await writingLibrary(workspaceRoot, "list")) as { items: Array<Record<string, unknown>> };
    return {
      title: "中文写作",
      count: res.items.length,
      recent: res.items.slice(0, 4).map((it) => ({
        key: it.key,
        title: it.title,
        subtitle: `${it.docType === "proposal" ? "申请书" : it.docType} · 关联资产 ${it.assetLinkCount}`,
        updatedAt: it.updatedAt,
      })),
    };
  }

  if (action === "object.workspaces") {
    const query = typeof input.query === "string" ? input.query.trim().toLowerCase() : "";
    const limit = typeof input.limit === "number" && input.limit > 0 ? Math.min(500, Math.floor(input.limit)) : 50;
    const { items } = (await writingLibrary(workspaceRoot, "list")) as { items: Array<Record<string, any>> };
    const filtered = items
      .filter((it) => {
        if (!query) return true;
        return (
          String(it.key).toLowerCase().includes(query) ||
          String(it.title).toLowerCase().includes(query) ||
          String(it.note || "").toLowerCase().includes(query)
        );
      })
      .slice(0, limit)
      .map((it) => ({
        pluginId: "writing",
        kind: "document",
        key: it.key,
        title: it.title,
        relativeDir: it.relativeDir,
        readmePath: it.readmePath,
        readmeExists: it.readmeExists,
        updatedAt: it.updatedAt,
        recentSummary: it.note || (it.fundingType ? `${it.fundingType}` : undefined),
      }));
    return { items: filtered };
  }

  if (action === "object.workspace") {
    const key = (typeof input.key === "string" && input.key.trim()) || keyFromWorkspacePath(input.path as string);
    if (!key) throw Error("缺少文稿 key 或 path");
    const s = await docState(workspaceRoot, key);
    if (!s.record) throw Error("未找到文稿：" + key);
    const readmeExists = await existsFile(s.readmeFile);
    const subdirs = await Promise.all(
      WORKSPACE_SUBDIRS.map(async (sub) => ({
        name: sub.name,
        purpose: sub.purpose,
        exists: await existsDir(path.join(s.baseDir, sub.name)),
      })),
    );
    return {
      pluginId: "writing",
      kind: "document",
      key: s.key,
      title: s.record.title,
      relativeDir: s.relativeDir,
      absoluteDir: s.baseDir,
      readmePath: `${s.relativeDir}/README.md`,
      readmeExists,
      recordPath: `${s.relativeDir}/record.json`,
      subdirs,
      linkedRunIds: (s.record.linkedRuns || []).map((r) => r.runId),
      recentSummary: s.record.note || s.record.fundingType || undefined,
      updatedAt: s.record.updatedAt,
    };
  }

  if (action === "object.preview") {
    const key = (typeof input.key === "string" && input.key.trim()) || keyFromWorkspacePath(input.path as string);
    if (!key) throw Error("缺少文稿 key 或 path");
    const s = await docState(workspaceRoot, key);
    if (!s.record || !s.rawDocx) throw Error("未找到文稿：" + key);
    const inspection = await inspectDocx(s.rawDocx);
    const mdLines = [
      `# ${s.record.title}`,
      "",
      `- **字数统计**：${inspection.stats.totalChars} 字（中文 ${inspection.stats.chineseChars} 字）`,
      `- **审校状态**：待审修订 ${inspection.stats.revisionCount} 处 · 批注 ${inspection.stats.commentCount} 条 · 活态关联资产 ${s.record.assetLinks.length} 项`,
      "",
      "## 章节大纲",
      ...(inspection.outline.length
        ? inspection.outline.map((o) => `${"  ".repeat(Math.max(0, o.level - 1))}- **${o.title}**（${o.charCount} 字）`)
        : ["- _暂无识别到的章节标题_"]),
      "",
      "## 正文节选",
      ...inspection.paragraphs
        .filter((p) => p.text.trim())
        .slice(0, 12)
        .map((p) => (p.headingLevel ? `### ${p.text.trim()}` : p.text.trim())),
    ];
    return {
      kind: "markdown",
      title: s.record.title,
      subtitle: `中文写作 · ${s.record.fundingType || s.record.docType} · ${inspection.stats.totalChars} 字`,
      path: `${s.relativeDir}/README.md`,
      markdown: mdLines.join("\n"),
    };
  }

  if (action === "object.asset") {
    const key = (typeof input.key === "string" && input.key.trim()) || keyFromWorkspacePath(input.path as string);
    if (!key) throw Error("缺少文稿 key 或 path");
    const s = await docState(workspaceRoot, key);
    if (!s.record) throw Error("未找到文稿：" + key);
    return {
      uri: `dashbear://plugin/writing/document/${s.key}`,
      pluginId: "writing",
      kind: "document",
      key: s.key,
      title: s.record.title,
      revisionSha256: s.actualSha256 ?? s.record.contentSha256,
      updatedAt: s.record.updatedAt,
      workspaceDir: s.relativeDir,
      readmePath: `${s.relativeDir}/README.md`,
    };
  }

  if (action === "object.references") {
    const targetPluginId = typeof input.targetPluginId === "string" ? input.targetPluginId.trim() : "";
    const targetKind = typeof input.targetKind === "string" ? input.targetKind.trim() : "";
    const targetKey = typeof input.targetKey === "string" ? input.targetKey.trim() : "";
    const keys = await listAllKeys(workspaceRoot);
    const loadedStates: Array<Awaited<ReturnType<typeof docState>>> = [];
    for (const k of keys) {
      try {
        const s = await docState(workspaceRoot, k);
        if (s.record) loadedStates.push(s);
      } catch {}
    }
    const lineageMap = computeDocLineageGraph(
      loadedStates.map((s) => ({
        key: s.key,
        title: s.record!.title,
        updatedAt: s.record!.updatedAt,
        supersedes: s.record!.supersedes,
        archived: Boolean(s.record!.archived),
        role: s.record!.role ?? "draft",
      })),
    );
    const items: Array<{
      sourcePluginId: string;
      sourceKind: string;
      sourceKey: string;
      sourceTitle: string;
      sourceUri: string;
      sourceIsLatest: boolean;
      sourceArchived: boolean;
      sourceLineageRoot: string;
      sourceVersionIndex: number;
      sourceVersionTotal: number;
      targetPluginId: string;
      targetKind: string;
      targetKey: string;
      targetUri: string;
      role?: string;
      label?: string;
      updatedAt?: string;
    }> = [];
    for (const s of loadedStates) {
      if (!s.record || !Array.isArray(s.record.assetLinks)) continue;
      const lin = lineageMap.get(s.key);
      const isTemplate = s.record.role === "template";
      const sourceArchived = Boolean(s.record.archived) || isTemplate;
      const sourceIsLatest = !sourceArchived && (lin?.isLatest ?? true);
      const sourceUri = `dashbear://plugin/writing/document/${encodeURIComponent(s.key)}`;
      for (const link of s.record.assetLinks) {
        if (targetPluginId && link.pluginId !== targetPluginId) continue;
        if (targetKind && link.kind !== targetKind) continue;
        if (targetKey && link.key !== targetKey) continue;
        items.push({
          sourcePluginId: "writing",
          sourceKind: "document",
          sourceKey: s.key,
          sourceTitle: s.record.title,
          sourceUri,
          sourceIsLatest,
          sourceArchived,
          sourceLineageRoot: lin?.lineageRoot ?? s.key,
          sourceVersionIndex: lin?.versionIndex ?? 1,
          sourceVersionTotal: lin?.versionTotal ?? 1,
          targetPluginId: link.pluginId,
          targetKind: link.kind,
          targetKey: link.key,
          targetUri: link.uri,
          role: link.role,
          ...(link.label ? { label: link.label } : {}),
          updatedAt: link.syncedAt || s.record.updatedAt,
        });
      }
    }
    return { items };
  }

  if (action === "show" || action === "load") {
    const key = String(input.key || "");
    const s = await docState(workspaceRoot, key);
    if (!s.record || !s.rawDocx) throw Error("未找到文稿：" + key);
    const inspection = await inspectDocx(s.rawDocx);
    const [readmeExists, sources, reviews, variants, exportsList] = await Promise.all([
      existsFile(s.readmeFile),
      listDirNames(path.join(s.baseDir, "sources")),
      listDirNames(path.join(s.baseDir, "reviews")),
      listDirNames(path.join(s.baseDir, "variants")),
      listDirNames(path.join(s.baseDir, "exports")),
    ]);
    return {
      record: s.record,
      actualSha256: s.actualSha256,
      externalChanged: s.externalChanged,
      workspaceDir: s.relativeDir,
      docxPath: `${s.relativeDir}/document.docx`,
      readmePath: `${s.relativeDir}/README.md`,
      readmeExists,
      files: { sources, reviews, variants, exports: exportsList },
      inspection,
      ...(action === "load" ? { docxBase64: s.rawDocx.toString("base64") } : {}),
    };
  }

  if (action === "outline") {
    const s = await docState(workspaceRoot, String(input.key || ""));
    if (!s.record || !s.rawDocx) throw Error("未找到文稿：" + input.key);
    const inspection = await inspectDocx(s.rawDocx);
    return {
      key: s.key,
      title: s.record.title,
      actualSha256: s.actualSha256,
      stats: inspection.stats,
      outline: inspection.outline,
      revisions: inspection.revisions,
      comments: inspection.comments,
      assetLinks: s.record.assetLinks,
    };
  }

  if (action === "read") {
    const s = await docState(workspaceRoot, String(input.key || ""));
    if (!s.record || !s.rawDocx) throw Error("未找到文稿：" + input.key);
    const inspection = await inspectDocx(s.rawDocx);
    let slice = inspection.paragraphs;
    const section = typeof input.section === "string" ? input.section.trim() : "";
    if (section) {
      const startIdx = inspection.outline.findIndex(
        (o) => o.paragraphId === section || o.title.includes(section),
      );
      if (startIdx < 0) throw Error("未找到章节：" + section);
      const start = inspection.outline[startIdx]!;
      const nextSameOrHigher = inspection.outline
        .slice(startIdx + 1)
        .find((o) => o.level <= start.level);
      const endParaIndex = nextSameOrHigher ? nextSameOrHigher.index : inspection.paragraphs.length;
      slice = inspection.paragraphs.slice(start.index, endParaIndex);
    } else if (typeof input.para === "string" && input.para.trim()) {
      const target = input.para.trim();
      const range = /^p_(\d+)-p_(\d+)$/i.exec(target);
      if (range) {
        slice = inspection.paragraphs.slice(Number(range[1]) - 1, Number(range[2]));
      } else {
        slice = inspection.paragraphs.filter((p) => p.id === target);
      }
    }
    return {
      key: s.key,
      actualSha256: s.actualSha256,
      paragraphs: slice,
      revisions: inspection.revisions.filter((r) => slice.some((p) => p.id === r.paragraphId)),
      comments: inspection.comments.filter((c) => !c.paragraphId || slice.some((p) => p.id === c.paragraphId)),
    };
  }

  if (action === "variant list") {
    const s = await docState(workspaceRoot, String(input.key || ""));
    if (!s.record) throw Error("未找到文稿：" + input.key);
    const variants = await listDirNames(path.join(s.baseDir, "variants"));
    return { key: s.key, variants };
  }

  // ── 写操作（统一加写锁 + 原子写 + 自动备份 + README 演进留痕）──
  return locked(lockFile, async () => {
    if (action === "create" || action === "import") {
      const key = segment(String(input.key || ""));
      const title = String(input.title || key).trim() || key;
      const docType = docTypeSchema.parse(input.docType ?? "proposal");
      const fundingType = typeof input.fundingType === "string" ? input.fundingType.trim() || undefined : undefined;
      const fundingProfile =
        typeof input.fundingProfile === "string" &&
        ["nsfc", "most-key-rd", "provincial", "thesis", "general"].includes(input.fundingProfile)
          ? (input.fundingProfile as WritingRecord["fundingProfile"])
          : undefined;
      const role = input.role === "template" ? "template" : "draft";
      const readOnly = input.readOnly === true || role === "template";
      const fromDocKey =
        typeof input.fromDoc === "string" && input.fromDoc.trim()
          ? segment(input.fromDoc.trim())
          : undefined;
      const supersedesKey =
        typeof input.supersedes === "string" && input.supersedes.trim()
          ? segment(input.supersedes.trim())
          : undefined;
      const targetChars = typeof input.targetChars === "number" && input.targetChars > 0 ? Math.floor(input.targetChars) : undefined;
      const note = typeof input.note === "string" ? input.note.trim() : "";

      const s = await docState(workspaceRoot, key);
      if (s.record) throw Error("文稿已存在：" + key);
      if (supersedesKey) {
        const parent = await docState(workspaceRoot, supersedesKey);
        if (!parent.record) throw Error("前置版本文稿不存在：" + supersedesKey);
        const allKeys = await listAllKeys(workspaceRoot);
        const map = new Map<string, string | undefined>();
        for (const k of allKeys) {
          const st = await docState(workspaceRoot, k).catch(() => null);
          if (st?.record) map.set(st.key, st.record.supersedes);
        }
        assertNoDocLineageCycle(key, supersedesKey, map);
      }

      let docxBytes: Buffer;
      let inheritedFunding = fundingType;
      if (fromDocKey) {
        const src = await docState(workspaceRoot, fromDocKey);
        if (!src.record || !src.rawDocx) throw Error("来源模板/文稿不存在：" + fromDocKey);
        docxBytes = src.rawDocx;
        if (!inheritedFunding) inheritedFunding = src.record.fundingType;
      } else if (typeof input.docxBase64 === "string" && input.docxBase64.length > 0) {
        docxBytes = Buffer.from(input.docxBase64, "base64");
      } else if (typeof input.file === "string" && input.file.trim()) {
        docxBytes = await readDocOrDocxBytes(input.file.trim());
      } else {
        docxBytes = await createStarterDocx({ title, docType, fundingType });
      }
      // 校验有效 OOXML
      await inspectDocx(docxBytes);

      const now = new Date().toISOString();
      const rec: WritingRecord = {
        key,
        title,
        docType,
        ...(inheritedFunding ? { fundingType: inheritedFunding } : {}),
        ...(fundingProfile ? { fundingProfile } : {}),
        role: fromDocKey ? "draft" : role,
        readOnly: fromDocKey ? false : readOnly,
        ...(fromDocKey ? { sourceTemplateKey: fromDocKey } : {}),
        ...(supersedesKey ? { supersedes: supersedesKey } : {}),
        ...(targetChars ? { targetChars } : {}),
        note,
        editedBy: "human",
        contentSha256: hashBytes(docxBytes),
        assetLinks: [],
        history: [
          {
            at: now,
            action: fromDocKey ? "create-from-doc" : action,
            ...(fromDocKey ? { fromDoc: fromDocKey } : {}),
            contentSha256: hashBytes(docxBytes),
          },
        ],
        updatedAt: now,
      };
      await atomic(s.docxFile, docxBytes, null);
      await atomic(s.recordFile, json(rec), null);
      await atomic(s.readmeFile, initialReadme(rec), null);
      await rebuildRootIndex(workspaceRoot);
      return {
        key,
        title,
        role: rec.role,
        readOnly: rec.readOnly,
        ...(fromDocKey ? { sourceTemplateKey: fromDocKey } : {}),
        workspaceDir: s.relativeDir,
        docxPath: `${s.relativeDir}/document.docx`,
        readmePath: `${s.relativeDir}/README.md`,
        contentSha256: rec.contentSha256,
      };
    }

    if (action === "archive" || action === "unarchive") {
      const key = String(input.key || "");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawRecord) throw Error("未找到文稿：" + key);
      const now = new Date().toISOString();
      const { archived: _a, archivedAt: _at, ...rest } = s.record;
      const updated: WritingRecord =
        action === "archive"
          ? { ...rest, archived: true, archivedAt: now, updatedAt: now }
          : { ...rest, updatedAt: now };
      await atomic(s.recordFile, json(updated), s.rawRecord);
      await appendReadmeEntry(
        s.baseDir,
        updated,
        action === "archive" ? "归档移出在写列表（保留全部文件）" : "从归档恢复至在写列表",
      );
      return { key: s.key, archived: action === "archive" };
    }

    if (action === "setLineage") {
      const key = segment(String(input.key || ""));
      const rawSup = typeof input.supersedes === "string" ? input.supersedes.trim() : "";
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawRecord) throw Error("未找到文稿：" + key);
      const allKeys = await listAllKeys(workspaceRoot);
      const map = new Map<string, string | undefined>();
      for (const k of allKeys) {
        const st = await docState(workspaceRoot, k).catch(() => null);
        if (st?.record) map.set(st.key, st.record.supersedes);
      }
      let nextSup: string | undefined;
      if (rawSup) {
        const supKey = segment(rawSup);
        if (!map.has(supKey)) throw Error("前置版本文稿不存在：" + supKey);
        assertNoDocLineageCycle(key, supKey, map);
        nextSup = supKey;
      }
      const now = new Date().toISOString();
      const { supersedes: _old, ...rest } = s.record;
      const updated: WritingRecord = {
        ...rest,
        ...(nextSup ? { supersedes: nextSup } : {}),
        updatedAt: now,
      };
      await atomic(s.recordFile, json(updated), s.rawRecord);
      return { key: s.key, supersedes: nextSup ?? null };
    }

    if (action === "applyLineages") {
      const chains = Array.isArray(input.chains) ? (input.chains as unknown[]) : [];
      const allKeys = await listAllKeys(workspaceRoot);
      const map = new Map<string, string | undefined>();
      for (const k of allKeys) {
        const st = await docState(workspaceRoot, k).catch(() => null);
        if (st?.record) map.set(st.key, st.record.supersedes);
      }
      const now = new Date().toISOString();
      const updatedKeys: string[] = [];
      for (const rawChain of chains) {
        if (!Array.isArray(rawChain) || rawChain.length < 2) continue;
        const safeChain = rawChain.map((k) => segment(String(k)));
        for (let i = 1; i < safeChain.length; i++) {
          const childKey = safeChain[i]!;
          const parentKey = safeChain[i - 1]!;
          if (!map.has(childKey) || !map.has(parentKey)) continue;
          assertNoDocLineageCycle(childKey, parentKey, map);
          const s = await docState(workspaceRoot, childKey);
          if (!s.record || !s.rawRecord || s.record.supersedes === parentKey) continue;
          const updated: WritingRecord = {
            ...s.record,
            supersedes: parentKey,
            updatedAt: now,
          };
          await atomic(s.recordFile, json(updated), s.rawRecord);
          map.set(childKey, parentKey);
          updatedKeys.push(childKey);
        }
      }
      return { updatedKeys, count: updatedKeys.length };
    }

    if (action === "lock" || action === "unlock") {
      const key = String(input.key || "");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawRecord) throw Error("未找到文稿：" + key);
      const nextReadOnly = action === "lock";
      const now = new Date().toISOString();
      const updated: WritingRecord = {
        ...s.record,
        readOnly: nextReadOnly,
        ...(nextReadOnly && input.role === "template" ? { role: "template" } : {}),
        updatedAt: now,
      };
      await atomic(s.recordFile, json(updated), s.rawRecord);
      return { key, readOnly: updated.readOnly, role: updated.role };
    }

    if (action === "assemble") {
      const key = String(input.key || "");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      assertWritable(s.record);
      if (typeof input.baseSha256 === "string" && input.baseSha256 !== s.actualSha256) {
        throw Error("主稿版本已变化，请先 show 核对最新 actualSha256");
      }
      let rawSpec: unknown = input.spec;
      let specDir = workspaceRoot;
      if (typeof rawSpec === "string") {
        const trimmed = rawSpec.trim();
        if (trimmed.startsWith("{")) {
          rawSpec = JSON.parse(trimmed);
        } else {
          const specAbs = path.resolve(trimmed);
          specDir = path.dirname(specAbs);
          rawSpec = JSON.parse(await fs.readFile(specAbs, "utf8"));
        }
      }
      const spec = assemblySpecSchema.parse(rawSpec);
      let baseBytes = s.rawDocx;
      if (spec.baseTemplate) {
        const tplAbs = path.isAbsolute(spec.baseTemplate)
          ? spec.baseTemplate
          : path.resolve(specDir, spec.baseTemplate);
        baseBytes = await readDocOrDocxBytes(tplAbs);
      }
      const backup = await backupDocx(s.baseDir, s.rawDocx, "backup-assemble");
      const assembled = await assembleTemplateFaithfulDocx({
        workspaceRoot,
        baseDocxBytes: baseBytes,
        spec,
        specDir,
      });
      const nextSha = hashBytes(assembled.bytes);
      const now = new Date().toISOString();
      // 合并新挂载的「绘图」活态血缘（同 URI 覆盖为最新快照，保留既有文献引文血缘）
      const newUris = new Set(assembled.assetLinks.map((a) => a.uri));
      const mergedLinks: AssetLink[] = [
        ...s.record.assetLinks.filter((a) => !newUris.has(a.uri)),
        ...assembled.assetLinks,
      ];
      const updated: WritingRecord = {
        ...s.record,
        editedBy: "ai",
        contentSha256: nextSha,
        assetLinks: mergedLinks,
        updatedAt: now,
        history: [
          ...s.record.history.slice(-30),
          {
            at: now,
            action: "assemble",
            backup,
            sectionsInserted: assembled.summary.sectionsInserted,
            embeddedFigures: assembled.summary.embeddedFigures,
            contentSha256: nextSha,
          },
        ],
      };
      await atomic(s.docxFile, assembled.bytes, s.rawDocx);
      await atomic(s.recordFile, json(updated), s.rawRecord);
      await appendReadmeEntry(
        s.baseDir,
        updated,
        `原模板保真合稿（合入 ${assembled.summary.sectionsInserted} 节、嵌入 ${assembled.summary.embeddedFigures} 张活态图、清理 ${assembled.summary.removedPromptParagraphs} 条模板提示语、修复 ${assembled.summary.fixedExactRowHeights} 处固定行高，备份 \`${backup}\`）`,
      );
      await rebuildRootIndex(workspaceRoot);
      return {
        key,
        contentSha256: nextSha,
        backup,
        summary: assembled.summary,
        assetLinks: assembled.assetLinks,
      };
    }

    if (action === "save") {
      const key = String(input.key || "");
      const autosave = input.autosave === true;
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      assertWritable(s.record);
      const expectSha256 = typeof input.expectSha256 === "string" ? input.expectSha256 : undefined;
      if (expectSha256 && expectSha256 !== s.actualSha256) {
        throw Error("磁盘主稿已在外部更新，请刷新后再保存");
      }
      const nextBytes = Buffer.from(String(input.docxBase64 || ""), "base64");
      if (nextBytes.length < 100) throw Error("无效的 Word 文档内容");
      const inspection = await inspectDocx(nextBytes);
      const nextSha = hashBytes(nextBytes);
      if (nextSha === s.actualSha256) {
        return { key, saved: false, contentSha256: nextSha, inspection };
      }
      const now = new Date().toISOString();
      const lastBackupEntry = [...s.record.history].reverse().find((h) => typeof h.backup === "string" && h.backup);
      const lastBackupAt = typeof lastBackupEntry?.at === "string" ? Date.parse(lastBackupEntry.at) : 0;
      const needBackup = !autosave || !Number.isFinite(lastBackupAt) || Date.now() - lastBackupAt > 5 * 60 * 1000;
      const backup = needBackup ? await backupDocx(s.baseDir, s.rawDocx, "backup") : undefined;
      const updated: WritingRecord = {
        ...s.record,
        editedBy: "human",
        contentSha256: nextSha,
        updatedAt: now,
        history: backup
          ? [...s.record.history.slice(-30), { at: now, action: autosave ? "auto-save" : "human-save", backup, contentSha256: nextSha }]
          : s.record.history,
      };
      await atomic(s.docxFile, nextBytes, s.rawDocx);
      await atomic(s.recordFile, json(updated), s.rawRecord);
      if (!autosave) await rebuildRootIndex(workspaceRoot);
      return { key, saved: true, contentSha256: nextSha, backup, inspection };
    }

    if (action === "comment add") {
      const key = String(input.key || "");
      const paraId = String(input.para || input.paraId || "");
      const text = String(input.text || "").trim();
      if (!paraId || !text) throw Error("缺少段落 ID 或批注内容");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      assertWritable(s.record);
      if (typeof input.baseSha256 === "string" && input.baseSha256 !== s.actualSha256) {
        throw Error("主稿版本已变化，请先 show 核对最新 actualSha256");
      }
      const backup = await backupDocx(s.baseDir, s.rawDocx, "backup");
      const { bytes: nextBytes, commentId } = await addCommentToDocx(s.rawDocx, {
        paraId,
        text,
        author: typeof input.author === "string" ? input.author : undefined,
      });
      const nextSha = hashBytes(nextBytes);
      const now = new Date().toISOString();
      const updated: WritingRecord = {
        ...s.record,
        contentSha256: nextSha,
        updatedAt: now,
        history: [...s.record.history.slice(-30), { at: now, action: "comment-add", paraId, commentId, backup }],
      };
      await atomic(s.docxFile, nextBytes, s.rawDocx);
      await atomic(s.recordFile, json(updated), s.rawRecord);
      await appendReadmeEntry(s.baseDir, updated, `批注段落 ${paraId}（#${commentId}）：${text.slice(0, 80)}`);
      return { key, commentId, paraId, contentSha256: nextSha };
    }

    if (action === "comment delete") {
      const key = String(input.key || "");
      const commentId = String(input.commentId || "");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      const backup = await backupDocx(s.baseDir, s.rawDocx, "backup");
      const { bytes: nextBytes, removed } = await deleteCommentInDocx(s.rawDocx, commentId);
      const nextSha = hashBytes(nextBytes);
      const now = new Date().toISOString();
      const updated: WritingRecord = {
        ...s.record,
        contentSha256: nextSha,
        updatedAt: now,
        history: [...s.record.history.slice(-30), { at: now, action: "comment-delete", commentId, backup }],
      };
      await atomic(s.docxFile, nextBytes, s.rawDocx);
      await atomic(s.recordFile, json(updated), s.rawRecord);
      return { key, commentId, removed, contentSha256: nextSha };
    }

    if (action === "suggest replace") {
      const key = String(input.key || "");
      const paraId = String(input.para || input.paraId || "");
      const oldText = String(input.old || input.oldText || "");
      const newText = String(input.new || input.newText || "");
      const rationale = typeof input.rationale === "string" ? input.rationale.trim() : "";
      if (!paraId || !oldText) throw Error("缺少段落 ID 或待替换原文");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      assertWritable(s.record);
      if (typeof input.baseSha256 === "string" && input.baseSha256 !== s.actualSha256) {
        throw Error("主稿版本已变化（可能刚被人工编辑），请先 show 核对最新 actualSha256");
      }
      const backup = await backupDocx(s.baseDir, s.rawDocx, "backup");
      const { bytes: nextBytes, delId, insId } = await addTrackedReplaceToDocx(s.rawDocx, {
        paraId,
        oldText,
        newText,
        author: typeof input.author === "string" ? input.author : undefined,
      });
      const nextSha = hashBytes(nextBytes);
      const now = new Date().toISOString();
      const updated: WritingRecord = {
        ...s.record,
        contentSha256: nextSha,
        updatedAt: now,
        history: [
          ...s.record.history.slice(-30),
          { at: now, action: "suggest-replace", paraId, delId, insId, rationale, backup },
        ],
      };
      await atomic(s.docxFile, nextBytes, s.rawDocx);
      await atomic(s.recordFile, json(updated), s.rawRecord);
      await appendReadmeEntry(
        s.baseDir,
        updated,
        `向段落 ${paraId} 提交原生修订（del#${delId}/ins#${insId}）${rationale ? `：${rationale}` : ""}`,
      );
      return { key, paraId, delId, insId, contentSha256: nextSha, backup };
    }

    if (action === "revision resolve") {
      const key = String(input.key || "");
      const revisionId = String(input.revisionId || "all");
      const decision = input.decision === "reject" ? "reject" : "accept";
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      assertWritable(s.record);
      const backup = await backupDocx(s.baseDir, s.rawDocx, "backup");
      const { bytes: nextBytes, resolvedCount } = await resolveRevisionInDocx(s.rawDocx, {
        revisionId,
        action: decision,
      });
      const nextSha = hashBytes(nextBytes);
      const now = new Date().toISOString();
      const updated: WritingRecord = {
        ...s.record,
        editedBy: "human",
        contentSha256: nextSha,
        updatedAt: now,
        history: [...s.record.history.slice(-30), { at: now, action: `revision-${decision}`, revisionId, resolvedCount, backup }],
      };
      await atomic(s.docxFile, nextBytes, s.rawDocx);
      await atomic(s.recordFile, json(updated), s.rawRecord);
      return { key, revisionId, decision, resolvedCount, contentSha256: nextSha };
    }

    if (action === "variant add") {
      const key = String(input.key || "");
      const name = segment(String(input.name || ""));
      if (/^backup-/i.test(name)) throw Error("backup- 为系统保留前缀");
      const rationale = typeof input.rationale === "string" ? input.rationale.trim() : "";
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      if (typeof input.baseSha256 === "string" && input.baseSha256 !== s.actualSha256) {
        throw Error("主稿版本已变化，请基于最新 actualSha256 重建候选稿");
      }
      const bytes =
        typeof input.docxBase64 === "string" && input.docxBase64
          ? Buffer.from(input.docxBase64, "base64")
          : typeof input.file === "string" && input.file.trim()
            ? await fs.readFile(path.resolve(input.file.trim()))
            : s.rawDocx;
      await inspectDocx(bytes);
      const target = await within(s.baseDir, "variants", `${name}.docx`);
      await atomicOverwrite(target, bytes);
      const variantSha256 = hashBytes(bytes);
      const now = new Date().toISOString();
      const updated: WritingRecord = {
        ...s.record,
        updatedAt: now,
        history: [
          ...s.record.history.slice(-30),
          { at: now, action: "variant-add", variant: name, variantSha256, baseSha256: s.actualSha256, rationale },
        ],
      };
      await atomic(s.recordFile, json(updated), s.rawRecord);
      await appendReadmeEntry(s.baseDir, updated, `新增候选分支稿 \`variants/${name}.docx\`${rationale ? `：${rationale}` : ""}`);
      return { key, variant: name, variantSha256, path: `${s.relativeDir}/variants/${name}.docx` };
    }

    if (action === "asset insertFigure") {
      const key = String(input.key || "");
      const uri = String(input.uri || "").trim();
      const title = String(input.title || "课题图示").trim();
      const caption = typeof input.caption === "string" ? input.caption.trim() : `图：${title}`;
      const imageBytes = Buffer.from(String(input.imageBase64 || ""), "base64");
      if (!uri.startsWith("dashbear://plugin/") || imageBytes.length < 16) {
        throw Error("缺少有效的资产 URI 或图像数据");
      }
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      const backup = await backupDocx(s.baseDir, s.rawDocx, "backup");
      const { bytes: nextBytes, mediaTarget, mediaSha256 } = await insertLinkedImageToDocx(s.rawDocx, {
        uri,
        title,
        caption,
        imageBytes,
        mime: typeof input.mime === "string" ? input.mime : "image/png",
        widthPx: typeof input.widthPx === "number" ? input.widthPx : undefined,
        heightPx: typeof input.heightPx === "number" ? input.heightPx : undefined,
        afterParaId: typeof input.afterParaId === "string" ? input.afterParaId : undefined,
      });
      const parsed = new URL(uri);
      const segs = parsed.pathname.replace(/^\/+/, "").split("/").map((x) => decodeURIComponent(x));
      const now = new Date().toISOString();
      const nextLink: AssetLink = {
        uri,
        pluginId: segs[0] || "diagram",
        kind: segs[1] || "diagram",
        key: segs.slice(2).join("/"),
        title,
        role: "figure",
        embeddedSha256: mediaSha256,
        sourceRevisionSha256: typeof input.revisionSha256 === "string" ? input.revisionSha256 : mediaSha256,
        caption,
        workspaceDir: typeof input.workspaceDir === "string" ? input.workspaceDir : undefined,
        syncMode: "auto",
        syncedAt: now,
      };
      const filtered = s.record.assetLinks.filter((a) => a.uri !== uri);
      const nextSha = hashBytes(nextBytes);
      const updated: WritingRecord = {
        ...s.record,
        contentSha256: nextSha,
        assetLinks: [...filtered, nextLink],
        updatedAt: now,
        history: [...s.record.history.slice(-30), { at: now, action: "asset-insert-figure", uri, mediaTarget, backup }],
      };
      await atomic(s.docxFile, nextBytes, s.rawDocx);
      await atomic(s.recordFile, json(updated), s.rawRecord);
      await appendReadmeEntry(s.baseDir, updated, `插入活态图示「${title}」（\`${uri}\`）`);
      return { key, uri, mediaTarget, mediaSha256, contentSha256: nextSha, assetLink: nextLink };
    }

    if (action === "asset hotSyncFigure") {
      const key = String(input.key || "");
      const uri = String(input.uri || "").trim();
      const imageBytes = Buffer.from(String(input.imageBase64 || ""), "base64");
      if (!uri.startsWith("dashbear://plugin/") || imageBytes.length < 16) {
        throw Error("缺少有效的资产 URI 或新图像数据");
      }
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      const backup = await backupDocx(s.baseDir, s.rawDocx, "backup");
      const { bytes: nextBytes, replacedCount, mediaSha256 } = await hotReplaceLinkedImageInDocx(s.rawDocx, {
        uri,
        imageBytes,
        widthPx: typeof input.widthPx === "number" ? input.widthPx : undefined,
        heightPx: typeof input.heightPx === "number" ? input.heightPx : undefined,
      });
      if (replacedCount === 0) {
        return { key, uri, replacedCount: 0, contentSha256: s.actualSha256 };
      }
      const now = new Date().toISOString();
      const nextSha = hashBytes(nextBytes);
      const nextLinks = s.record.assetLinks.map((a) =>
        a.uri === uri
          ? {
              ...a,
              title: typeof input.title === "string" && input.title.trim() ? input.title.trim() : a.title,
              embeddedSha256: mediaSha256,
              sourceRevisionSha256: typeof input.revisionSha256 === "string" ? input.revisionSha256 : mediaSha256,
              syncedAt: now,
            }
          : a,
      );
      const updated: WritingRecord = {
        ...s.record,
        contentSha256: nextSha,
        assetLinks: nextLinks,
        updatedAt: now,
        history: [...s.record.history.slice(-30), { at: now, action: "asset-hot-sync", uri, replacedCount, mediaSha256, backup }],
      };
      await atomic(s.docxFile, nextBytes, s.rawDocx);
      await atomic(s.recordFile, json(updated), s.rawRecord);
      const title = nextLinks.find((a) => a.uri === uri)?.title || uri;
      await appendReadmeEntry(s.baseDir, updated, `活态同步更新图示「${title}」（原地替换 ${replacedCount} 处，备份 \`${backup}\`）`);
      return { key, uri, replacedCount, mediaSha256, contentSha256: nextSha, backup };
    }

    if (action === "asset insertCitation") {
      const key = String(input.key || "");
      const uri = String(input.uri || "").trim();
      const title = String(input.title || "").trim();
      const formattedGb7714 = String(input.formattedGb7714 || title).trim();
      if (!uri.startsWith("dashbear://plugin/") || !formattedGb7714) {
        throw Error("缺少文献 URI 或格式化引文");
      }
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      const existingCitations = s.record.assetLinks.filter((a) => a.role === "citation");
      const existing = existingCitations.find((a) => a.uri === uri);
      const label = existing?.label || `[${existingCitations.length + 1}]`;
      const backup = await backupDocx(s.baseDir, s.rawDocx, "backup");
      const { bytes: nextBytes } = await insertLinkedCitationToDocx(s.rawDocx, {
        label,
        formattedGb7714,
        paraId: typeof input.paraId === "string" ? input.paraId : undefined,
        appendBibliography: input.appendBibliography !== false,
      });
      const parsed = new URL(uri);
      const segs = parsed.pathname.replace(/^\/+/, "").split("/").map((x) => decodeURIComponent(x));
      const now = new Date().toISOString();
      const nextLink: AssetLink = {
        uri,
        pluginId: segs[0] || "literature",
        kind: segs[1] || "paper",
        key: segs.slice(2).join("/"),
        title: title || segs.slice(2).join("/"),
        role: "citation",
        label,
        formattedGb7714,
        sourceRevisionSha256:
          typeof input.revisionSha256 === "string" ? input.revisionSha256 : hashText(formattedGb7714),
        workspaceDir: typeof input.workspaceDir === "string" ? input.workspaceDir : undefined,
        syncMode: "manual",
        syncedAt: now,
      };
      const filtered = s.record.assetLinks.filter((a) => a.uri !== uri);
      const nextSha = hashBytes(nextBytes);
      const updated: WritingRecord = {
        ...s.record,
        contentSha256: nextSha,
        assetLinks: [...filtered, nextLink],
        updatedAt: now,
        history: [...s.record.history.slice(-30), { at: now, action: "asset-insert-citation", uri, label, backup }],
      };
      await atomic(s.docxFile, nextBytes, s.rawDocx);
      await atomic(s.recordFile, json(updated), s.rawRecord);
      await appendReadmeEntry(s.baseDir, updated, `关联参考文献 ${label}「${nextLink.title}」（\`${uri}\`）`);
      return { key, uri, label, contentSha256: nextSha, assetLink: nextLink };
    }

    if (action === "check") {
      const key = String(input.key || "");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      const inspection = await inspectDocx(s.rawDocx);
      const report = await runCheckV2({
        workspaceRoot,
        key: s.record.key,
        docType: s.record.docType,
        fundingType: s.record.fundingType,
        fundingProfile:
          typeof input.fundingProfile === "string"
            ? input.fundingProfile
            : s.record.fundingProfile,
        targetChars: s.record.targetChars,
        assetLinkCount: s.record.assetLinks.length,
        docxBytes: s.rawDocx,
        inspection,
        enforcePureBw: input.enforcePureBw === true,
        enforceZeroTableShading: input.enforceZeroTableShading === true,
      });
      const reportFile = await within(s.baseDir, "reviews", "check-latest.json");
      await atomicOverwrite(reportFile, json(report));
      const updated: WritingRecord = {
        ...s.record,
        lastCheckAt: report.checkedAt,
        updatedAt: report.checkedAt,
      };
      await atomic(s.recordFile, json(updated), s.rawRecord);
      return { ...report, reportPath: `${s.relativeDir}/reviews/check-latest.json` };
    }

    if (action === "audit-pagination") {
      const key = String(input.key || "");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawRecord) throw Error("未找到文稿：" + key);
      const pdfFile =
        typeof input.pdf === "string" && input.pdf.trim()
          ? path.resolve(input.pdf.trim())
          : await within(s.baseDir, "exports", "submission.pdf");
      const audit = await auditPdfPagination(pdfFile);
      const reportFile = await within(s.baseDir, "reviews", "pagination-audit.json");
      await atomicOverwrite(reportFile, json(audit));
      const updated: WritingRecord = {
        ...s.record,
        pdfPageCount: audit.pageCount,
        updatedAt: new Date().toISOString(),
      };
      await atomic(s.recordFile, json(updated), s.rawRecord);
      return { ...audit, reportPath: `${s.relativeDir}/reviews/pagination-audit.json` };
    }

    if (action === "export clean") {
      const key = String(input.key || "");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx) throw Error("未找到文稿：" + key);
      const cleanBytes = await exportCleanDocx(s.rawDocx);
      const outPath = await within(s.baseDir, "exports", "clean.docx");
      await atomicOverwrite(outPath, cleanBytes);
      return { key, path: `${s.relativeDir}/exports/clean.docx`, bytes: cleanBytes.length };
    }

    if (action === "export pdf") {
      const key = String(input.key || "");
      const s = await docState(workspaceRoot, key);
      if (!s.record || !s.rawDocx || !s.rawRecord) throw Error("未找到文稿：" + key);
      const outPath = await within(s.baseDir, "exports", "submission.pdf");
      const res = await exportDocxToPdf(s.docxFile, outPath);
      const now = new Date().toISOString();
      let pdfPageCount: number | undefined;
      try {
        const audit = await auditPdfPagination(outPath);
        pdfPageCount = audit.pageCount;
      } catch {}
      // 同步落盘最终主稿哈希与 PDF 页数/导出时间，确保 Word COM 终版哈希唯一真源
      const latestDocx = await readBytes(s.docxFile);
      const syncedSha = latestDocx ? hashBytes(latestDocx) : s.record.contentSha256;
      const updated: WritingRecord = {
        ...s.record,
        contentSha256: syncedSha,
        ...(pdfPageCount ? { pdfPageCount } : {}),
        pdfExportedAt: now,
        updatedAt: now,
      };
      await atomic(s.recordFile, json(updated), s.rawRecord);
      return {
        key,
        path: `${s.relativeDir}/exports/submission.pdf`,
        contentSha256: syncedSha,
        ...(pdfPageCount ? { pdfPageCount } : {}),
        pdfExportedAt: now,
        ...res,
      };
    }

    if (action === "sync") {
      await rebuildRootIndex(workspaceRoot);
      const { items } = (await writingLibrary(workspaceRoot, "list")) as { items: unknown[] };
      return { synced: true, count: items.length };
    }

    throw Error("未知中文写作操作：" + action);
  });
}
