import fs from "node:fs/promises";
import path from "node:path";
import JSZip from "jszip";
import {
  DOMParser,
  XMLSerializer,
  type Document as XmlDocument,
  type Element as XmlElement,
  type Node as XmlNode,
} from "@xmldom/xmldom";
import { z } from "zod";
import { readPngDimensions } from "./ooxml.js";
import { inspectTemplateDocx, TEMPLATE_PROMPT_RULES } from "./template-analyzer.js";
import { hashBytes, segment } from "./storage.js";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const PKG_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

export const assemblySectionSchema = z.object({
  targetHeading: z.string().optional(),
  replaceUntilHeading: z.string().optional(),
  markdownFile: z.string().optional(),
  markdown: z.string().optional(),
});

export const assemblySpecSchema = z.object({
  baseTemplate: z.string().optional(),
  sections: z.array(assemblySectionSchema).min(1),
  freezeAfterText: z.string().optional(),
  removePromptParagraphs: z.boolean().default(true),
  extraRemovePatterns: z.array(z.string()).default([]),
  fixExactRowHeight: z.boolean().default(true),
  enforcePureBw: z.boolean().optional(),
  enforceZeroTableShading: z.boolean().optional(),
  lineSpacingTwips: z.number().int().positive().optional(),
  figureWidthCm: z.number().positive().default(15.2),
});

export type AssemblySpec = z.infer<typeof assemblySpecSchema>;

export interface AssembledAssetLink {
  uri: string;
  pluginId: string;
  kind: string;
  key: string;
  title: string;
  role: "figure";
  embeddedSha256: string;
  sourceRevisionSha256: string;
  caption: string;
  workspaceDir: string;
  syncMode: "auto";
  syncedAt: string;
}

function escapeXml(text: string): string {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");
}

function localName(node: XmlNode | null | undefined): string {
  if (!node) return "";
  const el = node as XmlElement;
  if (el.localName) return el.localName;
  const name = el.nodeName || "";
  const idx = name.indexOf(":");
  return idx >= 0 ? name.slice(idx + 1) : name;
}

function childElements(parent: XmlNode | null | undefined, name?: string): XmlElement[] {
  if (!parent || !parent.childNodes) return [];
  const out: XmlElement[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child && child.nodeType === 1) {
      if (!name || localName(child) === name) out.push(child as XmlElement);
    }
  }
  return out;
}

function allElements(root: XmlNode, name: string): XmlElement[] {
  const out: XmlElement[] = [];
  const walk = (node: XmlNode) => {
    for (let i = 0; i < node.childNodes.length; i++) {
      const child = node.childNodes[i];
      if (!child || child.nodeType !== 1) continue;
      if (localName(child) === name) out.push(child as XmlElement);
      walk(child);
    }
  };
  walk(root);
  return out;
}

function getAttr(el: XmlElement, local: string): string {
  if (!el.attributes) return "";
  for (let i = 0; i < el.attributes.length; i++) {
    const attr = el.attributes[i];
    if (!attr) continue;
    const n = attr.localName || attr.name.split(":").pop() || "";
    if (n === local) return attr.value || "";
  }
  return "";
}

function getParagraphText(p: XmlElement): string {
  return allElements(p, "t")
    .map((t) => t.textContent || "")
    .join("")
    .trim();
}

function hasSectPr(el: XmlElement): boolean {
  if (localName(el) === "sectPr") return true;
  if (localName(el) !== "p") return false;
  const pPr = childElements(el, "pPr")[0];
  return Boolean(pPr && childElements(pPr, "sectPr").length > 0);
}

/** 将行内 Markdown（**加粗**、`行内代码`、简单 $公式$）无损拆为原生 OOXML runs，零残留原始标记 */
function buildInlineRunsXml(
  rawText: string,
  opts: {
    eastAsiaFont: string;
    asciiFont: string;
    sizeHalfPt: number;
    boldDefault?: boolean;
  },
): string {
  // 清理简单行内反引号与 $...$ 边界，避免源码标记泄露到 Word 正文
  const cleaned = rawText
    .replace(/`([^`\n]+)`/g, "$1")
    .replace(/\$([^$\n]+)\$/g, "$1");
  const segments: Array<{ text: string; bold: boolean }> = [];
  const re = /\*\*([^*\n]+)\*\*/g;
  let last = 0;
  let m: RegExpExecArray | null;
  while ((m = re.exec(cleaned)) !== null) {
    if (m.index > last) {
      segments.push({ text: cleaned.slice(last, m.index), bold: Boolean(opts.boldDefault) });
    }
    segments.push({ text: m[1]!, bold: true });
    last = m.index + m[0].length;
  }
  if (last < cleaned.length) {
    segments.push({ text: cleaned.slice(last), bold: Boolean(opts.boldDefault) });
  }
  if (!segments.length) return "";
  return segments
    .map(
      (seg) =>
        `<w:r><w:rPr><w:rFonts w:ascii="${escapeXml(opts.asciiFont)}" w:hAnsi="${escapeXml(opts.asciiFont)}" w:eastAsia="${escapeXml(opts.eastAsiaFont)}" w:cs="${escapeXml(opts.asciiFont)}"/>${seg.bold ? "<w:b/>" : ""}<w:color w:val="000000"/><w:sz w:val="${opts.sizeHalfPt}"/><w:szCs w:val="${opts.sizeHalfPt}"/></w:rPr><w:t xml:space="preserve">${escapeXml(seg.text)}</w:t></w:r>`,
    )
    .join("");
}

function makeHeadingXml(
  level: number,
  text: string,
  style: { asciiFont: string; lineSpacing: number },
): string {
  const clamped = Math.max(1, Math.min(4, level));
  const size = clamped === 1 ? 30 : clamped === 2 ? 26 : 24;
  const styleId = clamped <= 2 ? `Heading${clamped}` : undefined;
  const runs = buildInlineRunsXml(text, {
    eastAsiaFont: "黑体",
    asciiFont: style.asciiFont,
    sizeHalfPt: size,
    boldDefault: true,
  });
  return `<w:p><w:pPr>${styleId ? `<w:pStyle w:val="${styleId}"/>` : ""}<w:keepNext/><w:keepLines/><w:spacing w:before="200" w:after="100" w:line="${style.lineSpacing}" w:lineRule="auto"/></w:pPr>${runs}</w:p>`;
}

function makeBodyParagraphXml(
  text: string,
  style: { eastAsiaFont: string; asciiFont: string; sizeHalfPt: number; lineSpacing: number },
  opts: { indent?: boolean; center?: boolean; keepNext?: boolean; bold?: boolean } = {},
): string {
  const runs = buildInlineRunsXml(text, {
    eastAsiaFont: style.eastAsiaFont,
    asciiFont: style.asciiFont,
    sizeHalfPt: style.sizeHalfPt,
    boldDefault: opts.bold,
  });
  return `<w:p><w:pPr>${opts.keepNext ? "<w:keepNext/>" : ""}${opts.center ? '<w:jc w:val="center"/>' : ""}<w:spacing w:before="40" w:after="80" w:line="${style.lineSpacing}" w:lineRule="auto"/>${opts.indent !== false && !opts.center ? '<w:ind w:firstLineChars="200" w:firstLine="480"/>' : ""}</w:pPr>${runs}</w:p>`;
}

function makeTableXml(
  rows: string[][],
  style: { eastAsiaFont: string; asciiFont: string; sizeHalfPt: number },
  zeroShading: boolean,
): string {
  if (!rows.length) return "";
  const colCount = Math.max(...rows.map((r) => r.length));
  const colW = Math.max(1200, Math.floor(9000 / Math.max(1, colCount)));
  const tblBorders = `<w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>`;
  const trXml = rows
    .map((cells, ri) => {
      const isHeader = ri === 0;
      const trPr = `<w:trPr>${isHeader ? "<w:tblHeader/>" : ""}<w:cantSplit/><w:trHeight w:val="340" w:hRule="atLeast"/></w:trPr>`;
      const tcXml = Array.from({ length: colCount }, (_, ci) => {
        const text = (cells[ci] ?? "").trim();
        const shd = isHeader && !zeroShading ? '<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>' : "";
        const runs = buildInlineRunsXml(text, {
          eastAsiaFont: style.eastAsiaFont,
          asciiFont: style.asciiFont,
          sizeHalfPt: Math.max(18, style.sizeHalfPt - 3),
          boldDefault: isHeader,
        });
        return `<w:tc><w:tcPr><w:tcW w:w="${colW}" w:type="dxa"/>${shd}<w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="40" w:after="40" w:line="280" w:lineRule="auto"/>${isHeader ? '<w:jc w:val="center"/>' : ""}</w:pPr>${runs}</w:p></w:tc>`;
      }).join("");
      return `<w:tr>${trPr}${tcXml}</w:tr>`;
    })
    .join("");
  return `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:jc w:val="center"/>${tblBorders}</w:tblPr>${trXml}</w:tbl>`;
}

interface MediaRegistrationContext {
  zip: JSZip;
  relsDoc: XmlDocument;
  ctDoc: XmlDocument;
  nextRid: number;
  nextMediaIdx: number;
  nextDocPrId: number;
  figureCounter: number;
  workspaceRoot: string;
  figureWidthCm: number;
  assetLinks: AssembledAssetLink[];
}

async function resolveDiagramAsset(
  workspaceRoot: string,
  diagramKey: string,
): Promise<{
  key: string;
  title: string;
  uri: string;
  workspaceDir: string;
  pngBytes: Buffer;
  widthPx: number;
  heightPx: number;
  sha256: string;
} | null> {
  const safeKey = segment(diagramKey);
  const itemDir = path.join(workspaceRoot, "diagrams", "items", safeKey);
  let title = safeKey;
  try {
    const recRaw = await fs.readFile(path.join(itemDir, "record.json"), "utf8");
    const rec = JSON.parse(recRaw) as { title?: string };
    if (rec.title) title = rec.title;
  } catch {}

  for (const fname of ["thumb.png", "preview.png"]) {
    try {
      const buf = await fs.readFile(path.join(itemDir, fname));
      const dims = readPngDimensions(buf);
      if (buf.length > 24 && dims) {
        return {
          key: safeKey,
          title,
          uri: `dashbear://plugin/diagram/diagram/${safeKey}`,
          workspaceDir: `diagrams/items/${safeKey}`,
          pngBytes: buf,
          widthPx: dims.widthPx,
          heightPx: dims.heightPx,
          sha256: hashBytes(buf),
        };
      }
    } catch {}
  }
  return null;
}

function ensurePngContentType(ctDoc: XmlDocument) {
  const defaults = allElements(ctDoc, "Default");
  if (defaults.some((d) => getAttr(d, "Extension").toLowerCase() === "png")) return;
  const el = ctDoc.createElementNS(CT_NS, "Default");
  el.setAttribute("Extension", "png");
  el.setAttribute("ContentType", "image/png");
  ctDoc.documentElement?.appendChild(el);
}

async function buildFigureAnchorXml(
  diagramKey: string,
  customCaption: string | undefined,
  ctx: MediaRegistrationContext,
  style: { eastAsiaFont: string; asciiFont: string; sizeHalfPt: number; lineSpacing: number },
): Promise<string[]> {
  ctx.figureCounter++;
  const resolved = await resolveDiagramAsset(ctx.workspaceRoot, diagramKey);
  if (!resolved) {
    const fallbackCap = customCaption || `图 ${ctx.figureCounter} ${diagramKey}（待「绘图」渲染 thumb.png）`;
    return [makeBodyParagraphXml(`【图示占位：${fallbackCap}】`, style, { center: true, bold: true })];
  }

  ensurePngContentType(ctx.ctDoc);
  const rId = `rId${ctx.nextRid++}`;
  const mediaName = `dashbear_assembled_${ctx.nextMediaIdx++}.png`;
  ctx.zip.file(`word/media/${mediaName}`, resolved.pngBytes);

  const relEl = ctx.relsDoc.createElementNS(PKG_RELS_NS, "Relationship");
  relEl.setAttribute("Id", rId);
  relEl.setAttribute("Type", IMAGE_REL_TYPE);
  relEl.setAttribute("Target", `media/${mediaName}`);
  ctx.relsDoc.documentElement?.appendChild(relEl);

  const cx = Math.round(ctx.figureWidthCm * 360000);
  const cy = Math.round(cx * (resolved.heightPx / Math.max(1, resolved.widthPx)));
  const docPrId = ctx.nextDocPrId++;
  const caption = customCaption?.trim() || `图 ${ctx.figureCounter} ${resolved.title}`;

  const drawingPara =
    `<w:p><w:pPr><w:keepNext/><w:jc w:val="center"/><w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/></w:pPr>` +
    `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:docPr id="${docPrId}" name="${escapeXml(resolved.title)}" descr="${escapeXml(resolved.uri)}"/>` +
    `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="${PIC_NS}">` +
    `<pic:pic xmlns:pic="${PIC_NS}">` +
    `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${escapeXml(mediaName)}" descr="${escapeXml(resolved.uri)}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

  const captionPara = makeBodyParagraphXml(caption, {
    ...style,
    sizeHalfPt: Math.max(18, style.sizeHalfPt - 3),
  }, { center: true, indent: false });

  const now = new Date().toISOString();
  ctx.assetLinks.push({
    uri: resolved.uri,
    pluginId: "diagram",
    kind: "diagram",
    key: resolved.key,
    title: resolved.title,
    role: "figure",
    embeddedSha256: resolved.sha256,
    sourceRevisionSha256: resolved.sha256,
    caption,
    workspaceDir: resolved.workspaceDir,
    syncMode: "auto",
    syncedAt: now,
  });

  return [drawingPara, captionPara];
}

async function markdownToOoxmlFragments(
  md: string,
  ctx: MediaRegistrationContext,
  style: {
    eastAsiaFont: string;
    asciiFont: string;
    sizeHalfPt: number;
    lineSpacing: number;
    zeroShading: boolean;
  },
): Promise<string[]> {
  const lines = md.replace(/\r\n/g, "\n").split("\n");
  const fragments: string[] = [];
  let i = 0;

  while (i < lines.length) {
    const raw = lines[i]!;
    const trimmed = raw.trim();
    if (!trimmed) {
      i++;
      continue;
    }

    // 跳过 Markdown 代码围栏标记（防止源码围栏泄露进申报书）
    if (trimmed.startsWith("```")) {
      i++;
      while (i < lines.length && !lines[i]!.trim().startsWith("```")) {
        const codeLine = lines[i]!.trim();
        if (codeLine) {
          fragments.push(makeBodyParagraphXml(codeLine, style, { indent: false }));
        }
        i++;
      }
      i++;
      continue;
    }

    // 活态「绘图」血缘锚点：[FIGURE:diagram-key] 或 [FIGURE:diagram-key | 自定义图题]
    const figMatch = /^\[FIGURE:\s*([^\]|]+?)(?:\s*\|\s*([^\]]+))?\]$/i.exec(trimmed);
    if (figMatch) {
      const figFrags = await buildFigureAnchorXml(figMatch[1]!.trim(), figMatch[2]?.trim(), ctx, style);
      fragments.push(...figFrags);
      i++;
      continue;
    }

    // Markdown 标题
    const hMatch = /^(#{1,4})\s+(.+)$/.exec(trimmed);
    if (hMatch) {
      fragments.push(makeHeadingXml(hMatch[1]!.length, hMatch[2]!.trim(), style));
      i++;
      continue;
    }

    // Markdown 表格块
    if (trimmed.startsWith("|") && trimmed.endsWith("|")) {
      const tableRows: string[][] = [];
      while (i < lines.length) {
        const t = lines[i]!.trim();
        if (!t.startsWith("|") || !t.endsWith("|")) break;
        const cells = t
          .slice(1, -1)
          .split("|")
          .map((c) => c.trim());
        // 跳过 |---|---| 分隔行
        if (!cells.every((c) => /^:?-{2,}:?$/.test(c))) {
          tableRows.push(cells);
        }
        i++;
      }
      if (tableRows.length) {
        fragments.push(makeTableXml(tableRows, style, style.zeroShading));
      }
      continue;
    }

    // 列表项（转为带编号/圆点的自然段，保持整洁无冗余 list numbering 依赖）
    const listMatch = /^[-*]\s+(.+)$/.exec(trimmed);
    if (listMatch) {
      fragments.push(makeBodyParagraphXml(`• ${listMatch[1]!.trim()}`, style, { indent: true }));
      i++;
      continue;
    }

    // 普通段落（合并紧邻非特殊行）
    const paraBuf = [trimmed];
    i++;
    while (i < lines.length) {
      const nxt = lines[i]!.trim();
      if (
        !nxt ||
        nxt.startsWith("#") ||
        nxt.startsWith("|") ||
        nxt.startsWith("```") ||
        /^\[FIGURE:/i.test(nxt) ||
        /^[-*]\s+/.test(nxt)
      ) {
        break;
      }
      paraBuf.push(nxt);
      i++;
    }
    fragments.push(makeBodyParagraphXml(paraBuf.join(""), style, { indent: true }));
  }

  return fragments;
}

function parseXmlFragment(doc: XmlDocument, xmlStr: string): XmlElement {
  const wrapped = `<w:root xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}">${xmlStr}</w:root>`;
  const parsed = new DOMParser().parseFromString(wrapped, "text/xml");
  const firstEl = childElements(parsed.documentElement)[0];
  if (!firstEl) throw Error("生成的 OOXML 片段为空");
  return doc.importNode(firstEl, true) as XmlElement;
}

export async function assembleTemplateFaithfulDocx(params: {
  workspaceRoot: string;
  baseDocxBytes: Buffer;
  spec: AssemblySpec;
  specDir?: string;
}): Promise<{
  bytes: Buffer;
  assetLinks: AssembledAssetLink[];
  summary: {
    sectionsInserted: number;
    removedPromptParagraphs: number;
    fixedExactRowHeights: number;
    embeddedFigures: number;
    pureBwMode: boolean;
    zeroTableShading: boolean;
  };
}> {
  const { workspaceRoot, baseDocxBytes, spec, specDir } = params;
  const tplInfo = await inspectTemplateDocx(baseDocxBytes);
  const pureBwMode = spec.enforcePureBw ?? tplInfo.styleContract.colorPolicy === "pure-bw";
  const zeroShading = spec.enforceZeroTableShading ?? tplInfo.styleContract.tableShadingPolicy === "no-shading";
  const style = {
    eastAsiaFont: tplInfo.styleContract.dominantEastAsiaFont || "仿宋",
    asciiFont: tplInfo.styleContract.dominantAsciiFont || "Times New Roman",
    sizeHalfPt: tplInfo.styleContract.dominantFontSizeHalfPt || 24,
    lineSpacing: spec.lineSpacingTwips ?? tplInfo.styleContract.dominantLineSpacingTwips ?? 360,
    zeroShading,
  };

  const zip = await JSZip.loadAsync(baseDocxBytes);
  const docXmlStr = await zip.file("word/document.xml")!.async("string");
  const relsXmlStr =
    (await zip.file("word/_rels/document.xml.rels")?.async("string")) ??
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_RELS_NS}"/>`;
  const ctXmlStr =
    (await zip.file("[Content_Types].xml")?.async("string")) ??
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${CT_NS}"/>`;

  const doc = new DOMParser().parseFromString(docXmlStr, "text/xml");
  const relsDoc = new DOMParser().parseFromString(relsXmlStr, "text/xml");
  const ctDoc = new DOMParser().parseFromString(ctXmlStr, "text/xml");
  const body = allElements(doc, "body")[0];
  if (!body) throw Error("模板缺少 w:body");

  // 计算不冲突的 rId / docPr id 起始编号
  let maxRid = 10;
  for (const rel of allElements(relsDoc, "Relationship")) {
    const m = /^rId(\d+)$/.exec(getAttr(rel, "Id"));
    if (m) maxRid = Math.max(maxRid, Number(m[1]));
  }
  let maxDocPr = 100;
  for (const dp of allElements(doc, "docPr")) {
    const n = Number(getAttr(dp, "id"));
    if (Number.isFinite(n)) maxDocPr = Math.max(maxDocPr, n);
  }

  const ctx: MediaRegistrationContext = {
    zip,
    relsDoc,
    ctDoc,
    nextRid: maxRid + 1,
    nextMediaIdx: 1,
    nextDocPrId: maxDocPr + 1,
    figureCounter: 0,
    workspaceRoot,
    figureWidthCm: spec.figureWidthCm,
    assetLinks: [],
  };

  // 1. 识别冻结区起点（freezeAfterText 之后的节点保持原样绝不改动）
  const findFreezeNode = (): XmlElement | null => {
    if (!spec.freezeAfterText?.trim()) return null;
    const needle = spec.freezeAfterText.trim();
    for (const el of childElements(body)) {
      if (localName(el) === "p" && getParagraphText(el).includes(needle)) {
        return el;
      }
    }
    return null;
  };
  const freezeNode = findFreezeNode();

  // 2. 修复封面/基本信息表 trHeight exact -> atLeast（防止长项目名被截切）
  let fixedExactRowHeights = 0;
  if (spec.fixExactRowHeight !== false) {
    for (const trHeight of allElements(body, "trHeight")) {
      if (getAttr(trHeight, "hRule").toLowerCase() === "exact") {
        trHeight.setAttribute("w:hRule", "atLeast");
        fixedExactRowHeights++;
      }
    }
  }

  // 3. 按声明式 sections 原位挂载各章 Markdown 内容
  let sectionsInserted = 0;
  for (const sec of spec.sections) {
    let mdText = sec.markdown ?? "";
    if (!mdText && sec.markdownFile) {
      const mdPath = path.isAbsolute(sec.markdownFile)
        ? sec.markdownFile
        : path.resolve(specDir ?? workspaceRoot, sec.markdownFile);
      mdText = await fs.readFile(mdPath, "utf8");
    }
    if (!mdText.trim()) continue;
    const xmlFrags = await markdownToOoxmlFragments(mdText, ctx, style);
    if (!xmlFrags.length) continue;

    const topChildren = childElements(body);
    let insertBeforeNode: XmlElement | null = freezeNode ?? childElements(body, "sectPr")[0] ?? null;

    if (sec.targetHeading?.trim()) {
      const needle = sec.targetHeading.trim();
      const hitIdx = topChildren.findIndex(
        (el) => localName(el) === "p" && getParagraphText(el).includes(needle),
      );
      if (hitIdx >= 0) {
        // 若指定 replaceUntilHeading，删除两标题间旧正文（严格跳过含 sectPr 的段落与冻结区）
        if (sec.replaceUntilHeading?.trim()) {
          const stopNeedle = sec.replaceUntilHeading.trim();
          let cursor = hitIdx + 1;
          while (cursor < topChildren.length) {
            const cur = topChildren[cursor]!;
            if (cur === freezeNode || localName(cur) === "sectPr") break;
            if (localName(cur) === "p" && getParagraphText(cur).includes(stopNeedle)) {
              insertBeforeNode = cur;
              break;
            }
            if (!hasSectPr(cur)) {
              body.removeChild(cur);
            }
            cursor++;
          }
          if (!insertBeforeNode && hitIdx + 1 < topChildren.length) {
            insertBeforeNode = topChildren[hitIdx + 1] ?? null;
          }
        } else {
          insertBeforeNode = topChildren[hitIdx + 1] ?? insertBeforeNode;
        }
      }
    }

    for (const frag of xmlFrags) {
      const node = parseXmlFragment(doc, frag);
      if (insertBeforeNode && insertBeforeNode.parentNode === body) {
        body.insertBefore(node, insertBeforeNode);
      } else {
        const finalSectPr = childElements(body, "sectPr")[0];
        if (finalSectPr) body.insertBefore(node, finalSectPr);
        else body.appendChild(node);
      }
    }
    sectionsInserted++;
  }

  // 4. 清理模板残留官方提示语（绝不触碰含 sectPr 的分节段落与冻结区之后的内容）
  let removedPromptParagraphs = 0;
  if (spec.removePromptParagraphs !== false) {
    const extraRes = spec.extraRemovePatterns.map((p) => new RegExp(p));
    let inFrozen = false;
    for (const el of [...childElements(body)]) {
      if (freezeNode && el === freezeNode) inFrozen = true;
      if (inFrozen) break;
      if (localName(el) !== "p" || hasSectPr(el)) continue;
      const text = getParagraphText(el);
      if (!text) continue;
      const hit =
        TEMPLATE_PROMPT_RULES.some((r) => r.pattern.test(text)) ||
        extraRes.some((r) => r.test(text));
      if (hit) {
        body.removeChild(el);
        removedPromptParagraphs++;
      }
    }
  }

  zip.file("word/document.xml", new XMLSerializer().serializeToString(doc));
  zip.file("word/_rels/document.xml.rels", new XMLSerializer().serializeToString(relsDoc));
  zip.file("[Content_Types].xml", new XMLSerializer().serializeToString(ctDoc));
  const bytes = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });

  return {
    bytes,
    assetLinks: ctx.assetLinks,
    summary: {
      sectionsInserted,
      removedPromptParagraphs,
      fixedExactRowHeights,
      embeddedFigures: ctx.assetLinks.length,
      pureBwMode,
      zeroTableShading: zeroShading,
    },
  };
}
