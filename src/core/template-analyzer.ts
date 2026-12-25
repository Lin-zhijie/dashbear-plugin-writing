import JSZip from "jszip";
import {
  DOMParser,
  type Document as XmlDocument,
  type Element as XmlElement,
  type Node as XmlNode,
} from "@xmldom/xmldom";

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

function paragraphText(p: XmlElement): string {
  let out = "";
  const walk = (node: XmlNode) => {
    for (let i = 0; i < node.childNodes.length; i++) {
      const child = node.childNodes[i];
      if (!child || child.nodeType !== 1) continue;
      const ln = localName(child);
      if (ln === "del") continue;
      if (ln === "t") out += child.textContent || "";
      else if (ln === "tab") out += "\t";
      else if (ln === "br") out += "\n";
      else if (ln !== "rPr" && ln !== "pPr") walk(child);
    }
  };
  walk(p);
  return out;
}

export const TEMPLATE_PROMPT_RULES: Array<{ id: string; pattern: RegExp }> = [
  { id: "word-limit-hint", pattern: /限\s*\d+\s*字以内|不超过\s*\d+\s*[字页]|字数控制在/ },
  { id: "fill-table-hint", pattern: /并填写下表|请填写下表|按以下格式填写|请按以下提纲/ },
  { id: "remark-instruction", pattern: /^\s*(?:备注|填报说明|编写说明|注)\s*[:：]\s*[1-9一二三]/ },
  { id: "placeholder-xxx", pattern: /xxxxx|XXXXX|（此处填写|\[在此填写|【请填写/ },
  { id: "bracket-instruction", pattern: /（(?:不超过\d+字|请简述|请结合|含.*等，限).*?）/ },
];

export interface SectionBoundaryInfo {
  index: number;
  paragraphIndex: number | null;
  orientation: "portrait" | "landscape";
  widthTwips: number;
  heightTwips: number;
  marginsTwips?: { top?: number; right?: number; bottom?: number; left?: number };
}

export interface ExactHeightRowRisk {
  tableIndex: number;
  rowIndex: number;
  heightTwips: number;
  heightPt: number;
  previewText: string;
}

export interface PromptResidualItem {
  paragraphId: string;
  index: number;
  ruleId: string;
  text: string;
}

export interface TemplateInspection {
  styleContract: {
    dominantEastAsiaFont: string;
    dominantAsciiFont: string;
    dominantFontSizeHalfPt: number;
    dominantLineSpacingTwips: number;
    dominantLineRule: string;
    colorPolicy: "pure-bw" | "accented";
    nonBlackRunCount: number;
    nonBlackColors: string[];
    tableShadingPolicy: "no-shading" | "shaded";
    shadedCellCount: number;
    shadedColors: string[];
  };
  structure: {
    paragraphCount: number;
    tableCount: number;
    sectionCount: number;
    sections: SectionBoundaryInfo[];
    headings: Array<{ paragraphId: string; index: number; text: string }>;
  };
  risks: {
    exactRowHeights: ExactHeightRowRisk[];
    promptResiduals: PromptResidualItem[];
  };
}

function topKey<T extends string | number>(counts: Map<T, number>, fallback: T): T {
  let best = fallback;
  let bestCount = -1;
  for (const [k, c] of counts) {
    if (c > bestCount) {
      best = k;
      bestCount = c;
    }
  }
  return best;
}

function parseSectPr(sectPr: XmlElement, idx: number, paragraphIndex: number | null): SectionBoundaryInfo {
  const pgSz = childElements(sectPr, "pgSz")[0];
  const pgMar = childElements(sectPr, "pgMar")[0];
  const w = Number(pgSz ? getAttr(pgSz, "w") : 11906) || 11906;
  const h = Number(pgSz ? getAttr(pgSz, "h") : 16838) || 16838;
  const orient = pgSz ? getAttr(pgSz, "orient") : "";
  const orientation = orient === "landscape" || w > h ? "landscape" : "portrait";
  return {
    index: idx,
    paragraphIndex,
    orientation,
    widthTwips: w,
    heightTwips: h,
    ...(pgMar
      ? {
          marginsTwips: {
            top: Number(getAttr(pgMar, "top")) || undefined,
            right: Number(getAttr(pgMar, "right")) || undefined,
            bottom: Number(getAttr(pgMar, "bottom")) || undefined,
            left: Number(getAttr(pgMar, "left")) || undefined,
          },
        }
      : {}),
  };
}

export async function inspectTemplateDocx(docxBytes: Buffer): Promise<TemplateInspection> {
  const zip = await JSZip.loadAsync(docxBytes);
  const docEntry = zip.file("word/document.xml");
  if (!docEntry) throw Error("无效的 .docx 文件：缺少 word/document.xml");
  const docXml = await docEntry.async("string");
  const doc: XmlDocument = new DOMParser().parseFromString(docXml, "text/xml");
  const body = allElements(doc, "body")[0];
  if (!body) throw Error("无效的 .docx 文件：缺少 w:body");

  const eastAsiaCounts = new Map<string, number>();
  const asciiCounts = new Map<string, number>();
  const sizeCounts = new Map<number, number>();
  const lineSpacingCounts = new Map<string, number>();
  const nonBlackColors = new Set<string>();
  let nonBlackRunCount = 0;

  // 先读 styles.xml 默认字体/行距
  const stylesEntry = zip.file("word/styles.xml");
  if (stylesEntry) {
    const stylesXml = await stylesEntry.async("string");
    const sdoc = new DOMParser().parseFromString(stylesXml, "text/xml");
    for (const rFonts of allElements(sdoc, "rFonts")) {
      const ea = getAttr(rFonts, "eastAsia");
      const asc = getAttr(rFonts, "ascii");
      if (ea) eastAsiaCounts.set(ea, (eastAsiaCounts.get(ea) ?? 0) + 1);
      if (asc) asciiCounts.set(asc, (asciiCounts.get(asc) ?? 0) + 1);
    }
    for (const sp of allElements(sdoc, "spacing")) {
      const line = getAttr(sp, "line");
      const rule = getAttr(sp, "lineRule") || "auto";
      if (line && Number(line) > 0) {
        const key = `${line}|${rule}`;
        lineSpacingCounts.set(key, (lineSpacingCounts.get(key) ?? 0) + 1);
      }
    }
  }

  const sections: SectionBoundaryInfo[] = [];
  const headings: Array<{ paragraphId: string; index: number; text: string }> = [];
  const promptResiduals: PromptResidualItem[] = [];
  const exactRowHeights: ExactHeightRowRisk[] = [];
  const shadedColors = new Set<string>();
  let shadedCellCount = 0;

  const topParagraphs = childElements(body, "p");
  for (let i = 0; i < topParagraphs.length; i++) {
    const p = topParagraphs[i]!;
    const paraId = "p_" + String(i + 1).padStart(4, "0");
    const text = paragraphText(p).trim();
    const pPr = childElements(p, "pPr")[0];
    if (pPr) {
      const sectPr = childElements(pPr, "sectPr")[0];
      if (sectPr) sections.push(parseSectPr(sectPr, sections.length, i));
      const sp = childElements(pPr, "spacing")[0];
      if (sp) {
        const line = getAttr(sp, "line");
        const rule = getAttr(sp, "lineRule") || "auto";
        if (line && Number(line) > 0) {
          const key = `${line}|${rule}`;
          lineSpacingCounts.set(key, (lineSpacingCounts.get(key) ?? 0) + 2);
        }
      }
      const pStyle = childElements(pPr, "pStyle")[0];
      const styleVal = pStyle ? getAttr(pStyle, "val") : "";
      if (
        text &&
        text.length <= 70 &&
        (/^(?:Heading|标题|heading)\s*[1-6]$/i.test(styleVal) ||
          /^[一二三四五六七八九十]+、|^（[一二三四五六七八九十]+）|^\d+\.\d*\s+\S/.test(text))
      ) {
        headings.push({ paragraphId: paraId, index: i, text });
      }
    }

    if (text) {
      for (const rule of TEMPLATE_PROMPT_RULES) {
        if (rule.pattern.test(text)) {
          promptResiduals.push({
            paragraphId: paraId,
            index: i,
            ruleId: rule.id,
            text: text.slice(0, 120),
          });
          break;
        }
      }
    }

    // 统计正文非超链接 run 字体/字号/颜色
    for (const r of childElements(p, "r")) {
      const rPr = childElements(r, "rPr")[0];
      if (!rPr) continue;
      const rFonts = childElements(rPr, "rFonts")[0];
      if (rFonts) {
        const ea = getAttr(rFonts, "eastAsia");
        const asc = getAttr(rFonts, "ascii");
        if (ea) eastAsiaCounts.set(ea, (eastAsiaCounts.get(ea) ?? 0) + 2);
        if (asc) asciiCounts.set(asc, (asciiCounts.get(asc) ?? 0) + 2);
      }
      const sz = childElements(rPr, "sz")[0];
      const szVal = sz ? Number(getAttr(sz, "val")) : 0;
      if (szVal > 0) sizeCounts.set(szVal, (sizeCounts.get(szVal) ?? 0) + 1);
      const colorEl = childElements(rPr, "color")[0];
      if (colorEl) {
        const c = getAttr(colorEl, "val").trim().toUpperCase();
        if (c && c !== "AUTO" && c !== "000000") {
          nonBlackRunCount++;
          nonBlackColors.add("#" + c);
        }
      }
    }
  }

  const bodySectPr = childElements(body, "sectPr")[0];
  if (bodySectPr) {
    sections.push(parseSectPr(bodySectPr, sections.length, null));
  }

  const tables = allElements(body, "tbl");
  for (let ti = 0; ti < tables.length; ti++) {
    const tbl = tables[ti]!;
    const rows = childElements(tbl, "tr");
    for (let ri = 0; ri < rows.length; ri++) {
      const tr = rows[ri]!;
      const trPr = childElements(tr, "trPr")[0];
      if (trPr) {
        const trHeight = childElements(trPr, "trHeight")[0];
        if (trHeight && getAttr(trHeight, "hRule").toLowerCase() === "exact") {
          const val = Number(getAttr(trHeight, "val")) || 0;
          const preview = allElements(tr, "t")
            .map((t) => t.textContent || "")
            .join("")
            .trim()
            .slice(0, 60);
          exactRowHeights.push({
            tableIndex: ti,
            rowIndex: ri,
            heightTwips: val,
            heightPt: Math.round((val / 20) * 10) / 10,
            previewText: preview,
          });
        }
      }
      for (const tc of childElements(tr, "tc")) {
        const tcPr = childElements(tc, "tcPr")[0];
        const shd = tcPr ? childElements(tcPr, "shd")[0] : undefined;
        if (shd) {
          const fill = getAttr(shd, "fill").trim().toUpperCase();
          if (fill && fill !== "AUTO" && fill !== "FFFFFF" && fill !== "NONE") {
            shadedCellCount++;
            shadedColors.add("#" + fill);
          }
        }
      }
    }
  }

  const topSpacing = topKey(lineSpacingCounts, "360|auto");
  const [lineStr, ruleStr] = topSpacing.split("|");

  return {
    styleContract: {
      dominantEastAsiaFont: topKey(eastAsiaCounts, "仿宋"),
      dominantAsciiFont: topKey(asciiCounts, "Times New Roman"),
      dominantFontSizeHalfPt: topKey(sizeCounts, 24),
      dominantLineSpacingTwips: Number(lineStr) || 360,
      dominantLineRule: ruleStr || "auto",
      colorPolicy: nonBlackRunCount === 0 ? "pure-bw" : "accented",
      nonBlackRunCount,
      nonBlackColors: [...nonBlackColors],
      tableShadingPolicy: shadedCellCount === 0 ? "no-shading" : "shaded",
      shadedCellCount,
      shadedColors: [...shadedColors],
    },
    structure: {
      paragraphCount: topParagraphs.length,
      tableCount: tables.length,
      sectionCount: sections.length,
      sections,
      headings,
    },
    risks: {
      exactRowHeights,
      promptResiduals,
    },
  };
}

export async function diffTemplateDocx(fromBytes: Buffer, toBytes: Buffer) {
  const [fromInfo, toInfo] = await Promise.all([
    inspectTemplateDocx(fromBytes),
    inspectTemplateDocx(toBytes),
  ]);
  const fromHeadings = new Set(fromInfo.structure.headings.map((h) => h.text));
  const toHeadings = new Set(toInfo.structure.headings.map((h) => h.text));
  const addedHeadings = [...toHeadings].filter((h) => !fromHeadings.has(h));
  const removedHeadings = [...fromHeadings].filter((h) => !toHeadings.has(h));

  return {
    paragraphDelta: toInfo.structure.paragraphCount - fromInfo.structure.paragraphCount,
    tableDelta: toInfo.structure.tableCount - fromInfo.structure.tableCount,
    sectionDelta: toInfo.structure.sectionCount - fromInfo.structure.sectionCount,
    addedHeadings,
    removedHeadings,
    styleContractChanged:
      JSON.stringify(fromInfo.styleContract) !== JSON.stringify(toInfo.styleContract),
    from: fromInfo,
    to: toInfo,
  };
}
