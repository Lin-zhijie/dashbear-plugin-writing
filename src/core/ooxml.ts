import JSZip from "jszip";
import {
  DOMParser,
  XMLSerializer,
  type Document as XmlDocument,
  type Element as XmlElement,
  type Node as XmlNode,
} from "@xmldom/xmldom";
import { hashBytes } from "./storage.js";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const PKG_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";

export type DocType = "proposal" | "thesis" | "paper" | "report";

export interface ParagraphItem {
  id: string;
  index: number;
  style?: string;
  headingLevel?: number;
  text: string;
  charCount: number;
}

export interface OutlineNode {
  paragraphId: string;
  index: number;
  level: number;
  title: string;
  charCount: number;
  paragraphCount: number;
}

export interface RevisionItem {
  id: string;
  kind: "ins" | "del";
  author: string;
  date: string;
  text: string;
  paragraphId: string;
}

export interface CommentItem {
  id: string;
  author: string;
  date: string;
  text: string;
  paragraphId?: string;
}

export interface EmbeddedAssetAnchor {
  uri: string;
  docPrId: string;
  name: string;
  rId: string;
  mediaTarget?: string;
  mediaSha256?: string;
  paragraphId?: string;
}

export interface DocxInspection {
  paragraphs: ParagraphItem[];
  outline: OutlineNode[];
  revisions: RevisionItem[];
  comments: CommentItem[];
  embeddedAssets: EmbeddedAssetAnchor[];
  stats: {
    totalChars: number;
    chineseChars: number;
    paragraphCount: number;
    headingCount: number;
    revisionCount: number;
    commentCount: number;
    figureCount: number;
  };
}

function escapeXml(text: string): string {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");
}

function parseXml(xml: string): XmlDocument {
  return new DOMParser().parseFromString(xml, "text/xml");
}

function serializeXml(doc: XmlDocument): string {
  return new XMLSerializer().serializeToString(doc);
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

function extractParagraphText(p: XmlElement, includeDeleted = false): string {
  let out = "";
  const walk = (node: XmlNode) => {
    for (let i = 0; i < node.childNodes.length; i++) {
      const child = node.childNodes[i];
      if (!child || child.nodeType !== 1) continue;
      const ln = localName(child);
      if (ln === "del") {
        if (includeDeleted) walk(child);
        continue;
      }
      if (ln === "t" || (includeDeleted && ln === "delText")) {
        out += child.textContent || "";
      } else if (ln === "tab") {
        out += "\t";
      } else if (ln === "br") {
        out += "\n";
      } else if (ln !== "rPr" && ln !== "pPr") {
        walk(child);
      }
    }
  };
  walk(p);
  return out;
}

function detectHeadingLevel(style: string, text: string): number | undefined {
  const m = /^(?:Heading|标题|heading)\s*([1-6])$/i.exec(style.trim());
  if (m) return Number(m[1]);
  const t = text.trim();
  if (!t || t.length > 60) return undefined;
  if (/^[一二三四五六七八九十]+、/.test(t) || /^（[一二三四五六七八九十]+）/.test(t)) return 1;
  if (/^参考文献$/.test(t) || /^摘要$/.test(t)) return 1;
  if (/^\d+\.\s*\S/.test(t) && !/[。！？；]$/.test(t)) return 2;
  return undefined;
}

function formatParaId(index: number): string {
  return "p_" + String(index + 1).padStart(4, "0");
}

function countNonSpace(text: string): number {
  return text.replace(/\s+/g, "").length;
}

function countChinese(text: string): number {
  const matches = text.match(/[\u4e00-\u9fff]/g);
  return matches ? matches.length : 0;
}

export function readPngDimensions(buf: Buffer | Uint8Array): { widthPx: number; heightPx: number } | undefined {
  if (buf.length < 24) return undefined;
  if (buf[0] !== 0x89 || buf[1] !== 0x50 || buf[2] !== 0x4e || buf[3] !== 0x47) return undefined;
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  const widthPx = view.getUint32(16, false);
  const heightPx = view.getUint32(20, false);
  if (widthPx > 0 && heightPx > 0) return { widthPx, heightPx };
  return undefined;
}

/**
 * 构建一份高保真、Word / WPS / @docx-editor.dev 全兼容的中文基金申请书初始 `.docx`。
 * 使用国自然常见 A4 排版、黑体标题 + 仿宋/宋体小四正文 + 1.5 倍行距。
 */
export async function createStarterDocx(options: {
  title: string;
  docType?: DocType;
  fundingType?: string;
}): Promise<Buffer> {
  const title = options.title.trim() || "未命名中文科研文稿";
  const docType = options.docType ?? "proposal";
  const fundingLabel = options.fundingType?.trim() || "国家自然科学基金申请书";

  const makeHeading = (level: 1 | 2, text: string) => {
    const styleId = level === 1 ? "Heading1" : "Heading2";
    const size = level === 1 ? "28" : "24";
    return `<w:p><w:pPr><w:pStyle w:val="${styleId}"/><w:spacing w:before="200" w:after="100" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/><w:b/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr><w:t>${escapeXml(text)}</w:t></w:r></w:p>`;
  };

  const makeBody = (text: string, indent = true) =>
    `<w:p><w:pPr><w:spacing w:before="0" w:after="80" w:line="360" w:lineRule="auto"/>${indent ? '<w:ind w:firstLineChars="200" w:firstLine="480"/>' : ""}</w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="仿宋"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;

  const makeTitle = (text: string) =>
    `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="200" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/><w:b/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr><w:t>${escapeXml(text)}</w:t></w:r></w:p>`;

  const bodyBlocks =
    docType === "proposal"
      ? [
          makeTitle(title),
          makeBody(`申报类别：${fundingLabel}（可在顶部「导入模板」替换为官方空白 .docx 模板）`, false),
          makeHeading(1, "一、项目的立项依据"),
          makeBody("在此阐述本项目的科学背景、国内外研究进展与核心卡脖子瓶颈，并结合「文献」真实论文引出关键科学问题。"),
          makeHeading(1, "二、项目的研究内容、研究目标，以及拟解决的关键科学问题"),
          makeHeading(2, "1. 研究内容"),
          makeBody("围绕核心科学问题拆解 3–4 个递进子课题，明确各子课题之间的逻辑依赖。"),
          makeHeading(2, "2. 研究目标"),
          makeBody("给出可验证、可量化的总体研究目标与阶段指标。"),
          makeHeading(2, "3. 拟解决的关键科学问题"),
          makeBody("凝练 2–3 条具体、可证伪的科学问题，与前文立项依据和后文创新点严格一一对应。"),
          makeHeading(1, "三、拟采取的研究方案及可行性分析"),
          makeBody("说明研究方法、技术路线（建议从左侧「插入课题图示」关联「绘图」技术路线图）、实验验证与风险对策。"),
          makeHeading(1, "四、本项目的特色与创新之处"),
          makeBody("凝练 2–3 条特色与创新点，写清相比前人代表工作的具体机制突破。"),
          makeHeading(1, "五、年度研究计划及预期研究结果"),
          makeBody("按年度分解研发里程碑、预期高水平论文、开源工具或原型验证指标。"),
          makeHeading(1, "六、研究基础与工作条件"),
          makeBody("梳理团队前期预实验结果、代表性论著与软硬件实验平台支撑。"),
          makeHeading(1, "参考文献"),
          makeBody("通过顶部或左侧「插入文献引文」自动按 GB/T 7714 格式追加真论文引文。", false),
        ]
      : [
          makeTitle(title),
          makeHeading(1, "一、引言"),
          makeBody("在此开始撰写正文，右侧「写作专家 Bot」可随时结合当前选区与课题资料协助审校。"),
          makeHeading(1, "二、核心方法与讨论"),
          makeBody("支持通过上方工具栏关联「绘图」活态图示与「文献」真实参考文献。"),
          makeHeading(1, "参考文献"),
          makeBody("通过「插入文献引文」自动维护参考文献表。", false),
        ];

  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}">` +
    `<w:body>${bodyBlocks.join("")}` +
    `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>` +
    `</w:body></w:document>`;

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:w="${W_NS}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="仿宋" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="28"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="24"/></w:rPr></w:style>` +
    `</w:styles>`;

  const contentTypes =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="${CT_NS}">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Default Extension="png" ContentType="image/png"/>` +
    `<Default Extension="jpg" ContentType="image/jpeg"/>` +
    `<Default Extension="jpeg" ContentType="image/jpeg"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
    `</Types>`;

  const rootRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="${PKG_RELS_NS}">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `</Relationships>`;

  const docRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="${PKG_RELS_NS}">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `</Relationships>`;

  const zip = new JSZip();
  zip.file("[Content_Types].xml", contentTypes);
  zip.file("_rels/.rels", rootRels);
  zip.file("word/_rels/document.xml.rels", docRels);
  zip.file("word/styles.xml", stylesXml);
  zip.file("word/document.xml", documentXml);
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

async function loadDocRelsMap(zip: JSZip): Promise<Map<string, { target: string; type: string }>> {
  const map = new Map<string, { target: string; type: string }>();
  const relsFile = zip.file("word/_rels/document.xml.rels");
  if (!relsFile) return map;
  const relDoc = parseXml(await relsFile.async("string"));
  for (const el of allElements(relDoc, "Relationship")) {
    const id = getAttr(el, "Id");
    const target = getAttr(el, "Target");
    const type = getAttr(el, "Type");
    if (id && target) map.set(id, { target, type });
  }
  return map;
}

export async function inspectDocx(bytes: Buffer | Uint8Array): Promise<DocxInspection> {
  const zip = await JSZip.loadAsync(bytes);
  const docEntry = zip.file("word/document.xml");
  if (!docEntry) throw Error("无效的 .docx 文件：缺少 word/document.xml");
  const xml = await docEntry.async("string");
  const doc = parseXml(xml);
  const body = allElements(doc, "body")[0];
  if (!body) throw Error("无效的 .docx 文件：缺少 w:body");

  const relsMap = await loadDocRelsMap(zip);
  const paragraphs: ParagraphItem[] = [];
  const outline: OutlineNode[] = [];
  const revisions: RevisionItem[] = [];
  const commentParaMap = new Map<string, string>();
  const embeddedAssets: EmbeddedAssetAnchor[] = [];

  const bodyParagraphs = childElements(body, "p");
  let totalChars = 0;
  let chineseChars = 0;
  let figureCount = 0;

  for (let i = 0; i < bodyParagraphs.length; i++) {
    const p = bodyParagraphs[i]!;
    const pId = formatParaId(i);
    const pPr = childElements(p, "pPr")[0];
    const pStyle = pPr ? childElements(pPr, "pStyle")[0] : undefined;
    const style = pStyle ? getAttr(pStyle, "val") : "";
    const text = extractParagraphText(p, false);
    const headingLevel = detectHeadingLevel(style, text);
    const chars = countNonSpace(text);
    totalChars += chars;
    chineseChars += countChinese(text);

    paragraphs.push({
      id: pId,
      index: i,
      ...(style ? { style } : {}),
      ...(headingLevel ? { headingLevel } : {}),
      text,
      charCount: chars,
    });

    if (headingLevel) {
      outline.push({
        paragraphId: pId,
        index: i,
        level: headingLevel,
        title: text.trim(),
        charCount: 0,
        paragraphCount: 0,
      });
    } else if (outline.length > 0 && chars > 0) {
      const cur = outline[outline.length - 1]!;
      cur.charCount += chars;
      cur.paragraphCount += 1;
    }

    for (const kind of ["ins", "del"] as const) {
      for (const rev of allElements(p, kind)) {
        const id = getAttr(rev, "id") || `${kind}-${i}`;
        const author = getAttr(rev, "author") || "未知作者";
        const date = getAttr(rev, "date") || "";
        const revText = extractParagraphText(rev, true);
        revisions.push({ id, kind, author, date, text: revText, paragraphId: pId });
      }
    }

    for (const cRef of allElements(p, "commentRangeStart")) {
      const cid = getAttr(cRef, "id");
      if (cid && !commentParaMap.has(cid)) commentParaMap.set(cid, pId);
    }
    for (const cRef of allElements(p, "commentReference")) {
      const cid = getAttr(cRef, "id");
      if (cid && !commentParaMap.has(cid)) commentParaMap.set(cid, pId);
    }

    for (const drawing of allElements(p, "drawing")) {
      figureCount++;
      const docPr = allElements(drawing, "docPr")[0];
      const blip = allElements(drawing, "blip")[0];
      const descr = docPr ? getAttr(docPr, "descr") : "";
      const rId = blip ? getAttr(blip, "embed") : "";
      if (descr.startsWith("dashbear://plugin/")) {
        const rel = rId ? relsMap.get(rId) : undefined;
        const target = rel?.target
          ? rel.target.startsWith("word/")
            ? rel.target
            : "word/" + rel.target.replace(/^\/+/, "")
          : undefined;
        let mediaSha256: string | undefined;
        if (target) {
          const mediaFile = zip.file(target);
          if (mediaFile) {
            mediaSha256 = hashBytes(await mediaFile.async("nodebuffer"));
          }
        }
        embeddedAssets.push({
          uri: descr,
          docPrId: docPr ? getAttr(docPr, "id") : "",
          name: docPr ? getAttr(docPr, "name") : "",
          rId,
          ...(target ? { mediaTarget: target } : {}),
          ...(mediaSha256 ? { mediaSha256 } : {}),
          paragraphId: pId,
        });
      }
    }
  }

  const comments: CommentItem[] = [];
  const commentsFile = zip.file("word/comments.xml");
  if (commentsFile) {
    const cDoc = parseXml(await commentsFile.async("string"));
    for (const cEl of allElements(cDoc, "comment")) {
      const id = getAttr(cEl, "id");
      const author = getAttr(cEl, "author") || "审校者";
      const date = getAttr(cEl, "date") || "";
      const text = allElements(cEl, "p")
        .map((cp) => extractParagraphText(cp, false))
        .join("\n")
        .trim();
      comments.push({
        id,
        author,
        date,
        text,
        ...(commentParaMap.has(id) ? { paragraphId: commentParaMap.get(id) } : {}),
      });
    }
  }

  return {
    paragraphs,
    outline,
    revisions,
    comments,
    embeddedAssets,
    stats: {
      totalChars,
      chineseChars,
      paragraphCount: paragraphs.length,
      headingCount: outline.length,
      revisionCount: revisions.length,
      commentCount: comments.length,
      figureCount,
    },
  };
}

function nextNumericId(doc: XmlDocument, tagNames: string[]): number {
  let max = 0;
  for (const tag of tagNames) {
    for (const el of allElements(doc, tag)) {
      const num = Number(getAttr(el, "id"));
      if (Number.isFinite(num) && num > max) max = num;
    }
  }
  return max + 1;
}

function ensureContentType(_zip: JSZip, partName: string, contentType: string, ctDoc: XmlDocument) {
  const overrides = allElements(ctDoc, "Override");
  if (overrides.some((el) => getAttr(el, "PartName") === partName)) return;
  const ov = ctDoc.createElementNS(CT_NS, "Override");
  ov.setAttribute("PartName", partName);
  ov.setAttribute("ContentType", contentType);
  ctDoc.documentElement!.appendChild(ov);
}

function ensureDefaultExt(ctDoc: XmlDocument, ext: string, contentType: string) {
  const defaults = allElements(ctDoc, "Default");
  if (defaults.some((el) => getAttr(el, "Extension").toLowerCase() === ext.toLowerCase())) return;
  const def = ctDoc.createElementNS(CT_NS, "Default");
  def.setAttribute("Extension", ext);
  def.setAttribute("ContentType", contentType);
  ctDoc.documentElement!.appendChild(def);
}

function ensureDocRelationship(relDoc: XmlDocument, type: string, target: string): string {
  const rels = allElements(relDoc, "Relationship");
  const existing = rels.find((el) => getAttr(el, "Type") === type && getAttr(el, "Target") === target);
  if (existing) return getAttr(existing, "Id");
  let maxNum = 0;
  for (const el of rels) {
    const m = /^rId(\d+)$/.exec(getAttr(el, "Id"));
    if (m) maxNum = Math.max(maxNum, Number(m[1]));
  }
  const id = `rId${maxNum + 1}`;
  const rel = relDoc.createElementNS(PKG_RELS_NS, "Relationship");
  rel.setAttribute("Id", id);
  rel.setAttribute("Type", type);
  rel.setAttribute("Target", target);
  relDoc.documentElement!.appendChild(rel);
  return id;
}

function resolveTargetParagraph(body: XmlElement, paraId: string): XmlElement {
  const list = childElements(body, "p");
  const m = /^p_(\d+)$/i.exec(paraId.trim());
  const idx = m ? Number(m[1]) - 1 : Number(paraId);
  if (!Number.isInteger(idx) || idx < 0 || idx >= list.length) {
    throw Error(`段落不存在：${paraId}（全文共 ${list.length} 段）`);
  }
  return list[idx]!;
}

/**
 * L1 零正文侵入：给指定段落写入原生 Word 批注（w:comment）。
 */
export async function addCommentToDocx(
  bytes: Buffer | Uint8Array,
  input: { paraId: string; text: string; author?: string },
): Promise<{ bytes: Buffer; commentId: string }> {
  const zip = await JSZip.loadAsync(bytes);
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw Error("缺少 word/document.xml");
  const doc = parseXml(await docFile.async("string"));
  const body = allElements(doc, "body")[0];
  if (!body) throw Error("缺少 w:body");
  const targetP = resolveTargetParagraph(body, input.paraId);

  const commentsFile = zip.file("word/comments.xml");
  const cDoc = commentsFile
    ? parseXml(await commentsFile.async("string"))
    : parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W_NS}"/>`);

  const id = String(Math.max(nextNumericId(cDoc, ["comment"]), nextNumericId(doc, ["commentRangeStart", "commentReference"])));
  const now = new Date().toISOString();
  const author = input.author?.trim() || "DashBear 写作专家";

  const commentEl = cDoc.createElementNS(W_NS, "w:comment");
  commentEl.setAttribute("w:id", id);
  commentEl.setAttribute("w:author", author);
  commentEl.setAttribute("w:date", now);
  commentEl.setAttribute("w:initials", "AI");
  for (const line of input.text.split(/\r?\n/)) {
    const cp = cDoc.createElementNS(W_NS, "w:p");
    const cr = cDoc.createElementNS(W_NS, "w:r");
    const ct = cDoc.createElementNS(W_NS, "w:t");
    ct.setAttribute("xml:space", "preserve");
    ct.appendChild(cDoc.createTextNode(line));
    cr.appendChild(ct);
    cp.appendChild(cr);
    commentEl.appendChild(cp);
  }
  cDoc.documentElement!.appendChild(commentEl);

  const rangeStart = doc.createElementNS(W_NS, "w:commentRangeStart");
  rangeStart.setAttribute("w:id", id);
  const rangeEnd = doc.createElementNS(W_NS, "w:commentRangeEnd");
  rangeEnd.setAttribute("w:id", id);
  const refRun = doc.createElementNS(W_NS, "w:r");
  const refEl = doc.createElementNS(W_NS, "w:commentReference");
  refEl.setAttribute("w:id", id);
  refRun.appendChild(refEl);

  const pPr = childElements(targetP, "pPr")[0];
  if (pPr && pPr.nextSibling) {
    targetP.insertBefore(rangeStart, pPr.nextSibling);
  } else if (pPr) {
    targetP.appendChild(rangeStart);
  } else if (targetP.firstChild) {
    targetP.insertBefore(rangeStart, targetP.firstChild);
  } else {
    targetP.appendChild(rangeStart);
  }
  targetP.appendChild(rangeEnd);
  targetP.appendChild(refRun);

  zip.file("word/document.xml", serializeXml(doc));
  zip.file("word/comments.xml", serializeXml(cDoc));

  const ctFile = zip.file("[Content_Types].xml");
  if (ctFile) {
    const ctDoc = parseXml(await ctFile.async("string"));
    ensureContentType(zip, "/word/comments.xml", COMMENTS_CONTENT_TYPE, ctDoc);
    zip.file("[Content_Types].xml", serializeXml(ctDoc));
  }
  const relFile = zip.file("word/_rels/document.xml.rels");
  if (relFile) {
    const relDoc = parseXml(await relFile.async("string"));
    ensureDocRelationship(relDoc, COMMENTS_REL_TYPE, "comments.xml");
    zip.file("word/_rels/document.xml.rels", serializeXml(relDoc));
  }

  return {
    bytes: await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }),
    commentId: id,
  };
}

/**
 * L2 样式零破坏：在指定段落内用 Word 原生修订（w:del + w:ins）替换指定片段。
 * 克隆原段落首个 w:rPr 保留字体、字号与 EastAsia 样式。
 */
export async function addTrackedReplaceToDocx(
  bytes: Buffer | Uint8Array,
  input: { paraId: string; oldText: string; newText: string; author?: string },
): Promise<{ bytes: Buffer; delId: string; insId: string }> {
  const zip = await JSZip.loadAsync(bytes);
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw Error("缺少 word/document.xml");
  const doc = parseXml(await docFile.async("string"));
  const body = allElements(doc, "body")[0];
  if (!body) throw Error("缺少 w:body");
  const targetP = resolveTargetParagraph(body, input.paraId);

  const plain = extractParagraphText(targetP, false);
  const idx = plain.indexOf(input.oldText);
  if (idx < 0) {
    throw Error(`段落 ${input.paraId} 中未找到待替换原文片段`);
  }

  const beforeText = plain.slice(0, idx);
  const afterText = plain.slice(idx + input.oldText.length);
  const firstRun = childElements(targetP, "r")[0];
  const sampleRPr = firstRun ? childElements(firstRun, "rPr")[0] : undefined;

  const cloneRPr = () => (sampleRPr ? sampleRPr.cloneNode(true) : null);
  const makeRun = (text: string, tag: "w:t" | "w:delText" = "w:t") => {
    const r = doc.createElementNS(W_NS, "w:r");
    const rPr = cloneRPr();
    if (rPr) r.appendChild(rPr);
    const t = doc.createElementNS(W_NS, tag);
    t.setAttribute("xml:space", "preserve");
    t.appendChild(doc.createTextNode(text));
    r.appendChild(t);
    return r;
  };

  // Preserve pPr & comment anchors; replace text runs cleanly with before + w:del + w:ins + after
  const preserved: XmlNode[] = [];
  for (let i = 0; i < targetP.childNodes.length; i++) {
    const child = targetP.childNodes[i]!;
    const ln = localName(child);
    if (ln === "pPr" || ln === "commentRangeStart" || ln === "commentRangeEnd" || ln === "bookmarkStart" || ln === "bookmarkEnd") {
      preserved.push(child);
    }
  }
  while (targetP.firstChild) targetP.removeChild(targetP.firstChild);

  const pPr = preserved.find((n) => localName(n) === "pPr");
  if (pPr) targetP.appendChild(pPr);
  for (const n of preserved.filter((n) => localName(n) === "commentRangeStart" || localName(n) === "bookmarkStart")) {
    targetP.appendChild(n);
  }

  const nextId = nextNumericId(doc, ["ins", "del"]);
  const delId = String(nextId);
  const insId = String(nextId + 1);
  const now = new Date().toISOString();
  const author = input.author?.trim() || "DashBear 写作专家";

  if (beforeText) targetP.appendChild(makeRun(beforeText, "w:t"));

  if (input.oldText) {
    const delEl = doc.createElementNS(W_NS, "w:del");
    delEl.setAttribute("w:id", delId);
    delEl.setAttribute("w:author", author);
    delEl.setAttribute("w:date", now);
    delEl.appendChild(makeRun(input.oldText, "w:delText"));
    targetP.appendChild(delEl);
  }

  if (input.newText) {
    const insEl = doc.createElementNS(W_NS, "w:ins");
    insEl.setAttribute("w:id", insId);
    insEl.setAttribute("w:author", author);
    insEl.setAttribute("w:date", now);
    insEl.appendChild(makeRun(input.newText, "w:t"));
    targetP.appendChild(insEl);
  }

  if (afterText) targetP.appendChild(makeRun(afterText, "w:t"));

  for (const n of preserved.filter((n) => localName(n) === "commentRangeEnd" || localName(n) === "bookmarkEnd")) {
    targetP.appendChild(n);
  }

  zip.file("word/document.xml", serializeXml(doc));
  return {
    bytes: await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }),
    delId,
    insId,
  };
}

/**
 * 接受或拒绝单条（或全部）Word 原生修订。
 */
export async function resolveRevisionInDocx(
  bytes: Buffer | Uint8Array,
  input: { revisionId: string; action: "accept" | "reject" },
): Promise<{ bytes: Buffer; resolvedCount: number }> {
  const zip = await JSZip.loadAsync(bytes);
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw Error("缺少 word/document.xml");
  const doc = parseXml(await docFile.async("string"));
  let resolvedCount = 0;

  const processTag = (tag: "ins" | "del") => {
    for (const el of allElements(doc, tag)) {
      const id = getAttr(el, "id");
      if (input.revisionId !== "all" && id !== input.revisionId) continue;
      const parent = el.parentNode;
      if (!parent) continue;
      const keepContent = (tag === "ins" && input.action === "accept") || (tag === "del" && input.action === "reject");
      if (keepContent) {
        for (const delText of allElements(el, "delText")) {
          const t = doc.createElementNS(W_NS, "w:t");
          t.setAttribute("xml:space", "preserve");
          t.appendChild(doc.createTextNode(delText.textContent || ""));
          delText.parentNode?.replaceChild(t, delText);
        }
        while (el.firstChild) {
          parent.insertBefore(el.firstChild, el);
        }
      }
      parent.removeChild(el);
      resolvedCount++;
    }
  };

  processTag("ins");
  processTag("del");

  zip.file("word/document.xml", serializeXml(doc));
  return {
    bytes: await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }),
    resolvedCount,
  };
}

/**
 * 删除单条已解决的批注。
 */
export async function deleteCommentInDocx(
  bytes: Buffer | Uint8Array,
  commentId: string,
): Promise<{ bytes: Buffer; removed: boolean }> {
  const zip = await JSZip.loadAsync(bytes);
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw Error("缺少 word/document.xml");
  const doc = parseXml(await docFile.async("string"));
  let removed = false;

  for (const tag of ["commentRangeStart", "commentRangeEnd", "commentReference"]) {
    for (const el of allElements(doc, tag)) {
      if (commentId === "all" || getAttr(el, "id") === commentId) {
        const parent = el.parentNode;
        if (tag === "commentReference" && parent && localName(parent) === "r" && parent.parentNode) {
          parent.parentNode.removeChild(parent);
        } else {
          parent?.removeChild(el);
        }
        removed = true;
      }
    }
  }
  zip.file("word/document.xml", serializeXml(doc));

  const cFile = zip.file("word/comments.xml");
  if (cFile) {
    const cDoc = parseXml(await cFile.async("string"));
    for (const cEl of allElements(cDoc, "comment")) {
      if (commentId === "all" || getAttr(cEl, "id") === commentId) {
        cEl.parentNode?.removeChild(cEl);
        removed = true;
      }
    }
    zip.file("word/comments.xml", serializeXml(cDoc));
  }
  return {
    bytes: await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }),
    removed,
  };
}

/**
 * 插入一张带跨插件血缘锚点（<wp:docPr descr="dashbear://plugin/...">）的高清图片。
 */
export async function insertLinkedImageToDocx(
  bytes: Buffer | Uint8Array,
  input: {
    uri: string;
    title: string;
    caption?: string;
    imageBytes: Buffer | Uint8Array;
    mime?: string;
    widthPx?: number;
    heightPx?: number;
    afterParaId?: string;
  },
): Promise<{ bytes: Buffer; mediaTarget: string; mediaSha256: string }> {
  const zip = await JSZip.loadAsync(bytes);
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw Error("缺少 word/document.xml");
  const doc = parseXml(await docFile.async("string"));
  const body = allElements(doc, "body")[0];
  if (!body) throw Error("缺少 w:body");

  const ext = input.mime === "image/jpeg" ? "jpg" : "png";
  const slug = input.uri.replace(/[^a-zA-Z0-9_-]+/g, "_").slice(-36);
  const mediaName = `dashbear_${slug}_${Date.now()}.${ext}`;
  const mediaTarget = `word/media/${mediaName}`;
  const mediaBuf = Buffer.from(input.imageBytes);
  zip.file(mediaTarget, mediaBuf);

  const ctFile = zip.file("[Content_Types].xml");
  if (ctFile) {
    const ctDoc = parseXml(await ctFile.async("string"));
    ensureDefaultExt(ctDoc, ext, ext === "jpg" ? "image/jpeg" : "image/png");
    zip.file("[Content_Types].xml", serializeXml(ctDoc));
  }

  const relFile = zip.file("word/_rels/document.xml.rels");
  const relDoc = relFile
    ? parseXml(await relFile.async("string"))
    : parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_RELS_NS}"/>`);
  const rId = ensureDocRelationship(relDoc, IMAGE_REL_TYPE, `media/${mediaName}`);
  zip.file("word/_rels/document.xml.rels", serializeXml(relDoc));

  // Scale to max 14.5 cm width (~5220000 EMU) preserving aspect ratio
  const dims =
    input.widthPx && input.heightPx
      ? { widthPx: input.widthPx, heightPx: input.heightPx }
      : readPngDimensions(mediaBuf) ?? { widthPx: 1200, heightPx: 700 };
  const maxWidthEmu = 5220000;
  const naturalWidthEmu = dims.widthPx * 9525;
  const cx = Math.min(maxWidthEmu, naturalWidthEmu);
  const cy = Math.max(450000, Math.round((cx * dims.heightPx) / Math.max(1, dims.widthPx)));
  const docPrId = nextNumericId(doc, ["docPr"]);

  const imgParaXml =
    `<w:p xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}">` +
    `<w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="60"/></w:pPr>` +
    `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:docPr id="${docPrId}" name="${escapeXml(input.title)}" descr="${escapeXml(input.uri)}"/>` +
    `<a:graphic><a:graphicData uri="${PIC_NS}">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${escapeXml(mediaName)}" descr="${escapeXml(input.uri)}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

  const imgNode = doc.importNode(parseXml(imgParaXml).documentElement!, true);
  const captionNode = input.caption
    ? doc.importNode(
        parseXml(
          `<w:p xmlns:w="${W_NS}"><w:pPr><w:jc w:val="center"/><w:spacing w:before="40" w:after="140"/></w:pPr>` +
            `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>` +
            `<w:t>${escapeXml(input.caption)}</w:t></w:r></w:p>`,
        ).documentElement!,
        true,
      )
    : null;

  const sectPr = childElements(body, "sectPr")[0];
  let anchorAfter: XmlNode | null = sectPr || null;
  if (input.afterParaId) {
    const p = resolveTargetParagraph(body, input.afterParaId);
    anchorAfter = p.nextSibling;
  }
  if (anchorAfter) {
    body.insertBefore(imgNode, anchorAfter);
    if (captionNode) body.insertBefore(captionNode, anchorAfter);
  } else {
    body.appendChild(imgNode);
    if (captionNode) body.appendChild(captionNode);
  }

  zip.file("word/document.xml", serializeXml(doc));
  return {
    bytes: await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }),
    mediaTarget,
    mediaSha256: hashBytes(mediaBuf),
  };
}

/**
 * 活态热回流引擎：原地无损替换 `.docx` 中绑定了指定 `dashbear://plugin/...` URI 的图片字节，
 * 100% 保留原有 Word 宽度、环绕排版与下方图注，并按新图片比例自动微调高度。
 */
export async function hotReplaceLinkedImageInDocx(
  bytes: Buffer | Uint8Array,
  input: {
    uri: string;
    imageBytes: Buffer | Uint8Array;
    widthPx?: number;
    heightPx?: number;
  },
): Promise<{ bytes: Buffer; replacedCount: number; mediaSha256: string }> {
  const zip = await JSZip.loadAsync(bytes);
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw Error("缺少 word/document.xml");
  const doc = parseXml(await docFile.async("string"));
  const relsMap = await loadDocRelsMap(zip);

  const mediaBuf = Buffer.from(input.imageBytes);
  const mediaSha256 = hashBytes(mediaBuf);
  const dims =
    input.widthPx && input.heightPx
      ? { widthPx: input.widthPx, heightPx: input.heightPx }
      : readPngDimensions(mediaBuf);

  let replacedCount = 0;
  const touchedTargets = new Set<string>();

  for (const drawing of allElements(doc, "drawing")) {
    const docPr = allElements(drawing, "docPr")[0];
    if (!docPr || getAttr(docPr, "descr") !== input.uri) continue;
    const blip = allElements(drawing, "blip")[0];
    const rId = blip ? getAttr(blip, "embed") : "";
    const rel = rId ? relsMap.get(rId) : undefined;
    if (!rel?.target) continue;
    const target = rel.target.startsWith("word/")
      ? rel.target
      : "word/" + rel.target.replace(/^\/+/, "");
    if (!touchedTargets.has(target)) {
      zip.file(target, mediaBuf);
      touchedTargets.add(target);
    }
    if (dims) {
      for (const extEl of [...allElements(drawing, "extent"), ...allElements(drawing, "ext")]) {
        const cx = Number(getAttr(extEl, "cx"));
        if (Number.isFinite(cx) && cx > 0) {
          const cy = Math.max(300000, Math.round((cx * dims.heightPx) / Math.max(1, dims.widthPx)));
          extEl.setAttribute("cy", String(cy));
        }
      }
    }
    replacedCount++;
  }

  if (replacedCount > 0) {
    zip.file("word/document.xml", serializeXml(doc));
  }
  return {
    bytes: await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }),
    replacedCount,
    mediaSha256,
  };
}

/**
 * 插入「文献」引用标号（如 [1]）并自动在文末「参考文献」章节追加 GB/T 7714 条目。
 */
export async function insertLinkedCitationToDocx(
  bytes: Buffer | Uint8Array,
  input: {
    label: string;
    formattedGb7714: string;
    paraId?: string;
    appendBibliography?: boolean;
  },
): Promise<{ bytes: Buffer }> {
  const zip = await JSZip.loadAsync(bytes);
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw Error("缺少 word/document.xml");
  const doc = parseXml(await docFile.async("string"));
  const body = allElements(doc, "body")[0];
  if (!body) throw Error("缺少 w:body");

  if (input.paraId) {
    const targetP = resolveTargetParagraph(body, input.paraId);
    const r = doc.createElementNS(W_NS, "w:r");
    const rPr = doc.createElementNS(W_NS, "w:rPr");
    const vert = doc.createElementNS(W_NS, "w:vertAlign");
    vert.setAttribute("w:val", "superscript");
    rPr.appendChild(vert);
    r.appendChild(rPr);
    const t = doc.createElementNS(W_NS, "w:t");
    t.appendChild(doc.createTextNode(input.label));
    r.appendChild(t);
    targetP.appendChild(r);
  }

  if (input.appendBibliography !== false) {
    const entryText = `${input.label} ${input.formattedGb7714}`;
    const existing = childElements(body, "p").some((p) =>
      extractParagraphText(p, false).includes(input.formattedGb7714.slice(0, 32)),
    );
    if (!existing) {
      const refParaXml =
        `<w:p xmlns:w="${W_NS}"><w:pPr><w:spacing w:before="20" w:after="40" w:line="300" w:lineRule="auto"/><w:ind w:hanging="420" w:left="420"/></w:pPr>` +
        `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>` +
        `<w:t xml:space="preserve">${escapeXml(entryText)}</w:t></w:r></w:p>`;
      const refNode = doc.importNode(parseXml(refParaXml).documentElement!, true);
      const sectPr = childElements(body, "sectPr")[0];
      if (sectPr) body.insertBefore(refNode, sectPr);
      else body.appendChild(refNode);
    }
  }

  zip.file("word/document.xml", serializeXml(doc));
  return { bytes: await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }) };
}

/**
 * 导出干净投稿版 .docx：接受全部修订、清除批注并剥离内部 dashbear://plugin/ 血缘标记。
 */
export async function exportCleanDocx(bytes: Buffer | Uint8Array): Promise<Buffer> {
  const step1 = await resolveRevisionInDocx(bytes, { revisionId: "all", action: "accept" });
  const step2 = await deleteCommentInDocx(step1.bytes, "all");
  const zip = await JSZip.loadAsync(step2.bytes);
  const docFile = zip.file("word/document.xml");
  if (docFile) {
    const doc = parseXml(await docFile.async("string"));
    for (const el of [...allElements(doc, "docPr"), ...allElements(doc, "cNvPr")]) {
      if (getAttr(el, "descr").startsWith("dashbear://plugin/")) {
        el.setAttribute("descr", "");
      }
    }
    zip.file("word/document.xml", serializeXml(doc));
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
