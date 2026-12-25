import fs from "node:fs/promises";
import path from "node:path";
import type { DocxInspection } from "./ooxml.js";
import { inspectTemplateDocx, type TemplateInspection } from "./template-analyzer.js";

export type FundingProfile =
  | "nsfc"
  | "most-key-rd"
  | "provincial"
  | "thesis"
  | "general";

export interface CheckIssueV2 {
  level: "error" | "warn" | "info";
  code: string;
  message: string;
  paragraphId?: string;
  suggestion?: string;
}

export interface TopicFacts {
  canonicalTerms?: Record<string, string>;
  forbiddenTerms?: string[];
  numericAnchors?: Record<string, string | number>;
  placeholders?: string[];
}

export function inferFundingProfile(
  docType: string,
  fundingType?: string,
  explicit?: string,
): FundingProfile {
  if (
    explicit &&
    ["nsfc", "most-key-rd", "provincial", "thesis", "general"].includes(explicit)
  ) {
    return explicit as FundingProfile;
  }
  if (docType === "thesis") return "thesis";
  if (docType !== "proposal") return "general";
  const f = (fundingType || "").trim();
  if (/重点研发|重点专项|重大专项|科技部|工信部|国家重点/.test(f)) {
    return "most-key-rd";
  }
  if (/省|市|厅|揭榜挂帅|地方/.test(f)) {
    return "provincial";
  }
  return "nsfc";
}

async function readTopicFacts(workspaceRoot?: string): Promise<TopicFacts | null> {
  if (!workspaceRoot) return null;
  try {
    const raw = await fs.readFile(path.join(workspaceRoot, ".dashbear", "facts.json"), "utf8");
    return JSON.parse(raw) as TopicFacts;
  } catch {
    return null;
  }
}

export async function runCheckV2(params: {
  workspaceRoot?: string;
  key: string;
  docType: string;
  fundingType?: string;
  fundingProfile?: string;
  targetChars?: number;
  assetLinkCount: number;
  docxBytes: Buffer;
  inspection: DocxInspection;
  enforcePureBw?: boolean;
  enforceZeroTableShading?: boolean;
}) {
  const { inspection, docxBytes } = params;
  const profile = inferFundingProfile(params.docType, params.fundingType, params.fundingProfile);
  const templateAudit: TemplateInspection = await inspectTemplateDocx(docxBytes);
  const issues: CheckIssueV2[] = [];

  // 1. 分赛道章节结构完整性检查（彻底消除重点研发被 NSFC 规则误报 missing-section）
  const headingBlob = [
    ...inspection.outline.map((o) => o.title),
    ...templateAudit.structure.headings.map((h) => h.text),
  ].join(" ");

  if (profile === "nsfc") {
    const required: Array<{ name: string; pattern: RegExp }> = [
      { name: "立项依据", pattern: /立项|背景|意义/ },
      { name: "研究内容与科学问题", pattern: /研究内容|科学问题|研究目标/ },
      { name: "研究方案与可行性", pattern: /研究方案|技术路线|可行性/ },
      { name: "特色与创新", pattern: /特色|创新/ },
      { name: "研究基础与计划", pattern: /研究基础|工作条件|年度|计划/ },
    ];
    for (const dim of required) {
      if (!dim.pattern.test(headingBlob)) {
        issues.push({
          level: "warn",
          code: "missing-section",
          message: `[国自然赛道] 目录中未检测到「${dim.name}」对应章节标题，请核对五维结构完整性。`,
        });
      }
    }
  } else if (profile === "most-key-rd") {
    const required: Array<{ name: string; pattern: RegExp }> = [
      { name: "立项背景与国内外现状", pattern: /立项|背景|意义|国内外|现状|趋势/ },
      { name: "研究目标与考核指标", pattern: /研究目标|考核指标|总体目标|预期成果/ },
      { name: "研究内容与技术路线", pattern: /研究内容|关键技术|技术路线|实施方案/ },
      { name: "课题分解与进度计划", pattern: /课题设置|课题分解|任务分解|进度|年度计划|里程碑/ },
      { name: "研发团队与组织保障", pattern: /研发团队|工作基础|组织实施|保障措施|风险/ },
    ];
    for (const dim of required) {
      if (!dim.pattern.test(headingBlob)) {
        issues.push({
          level: "warn",
          code: "missing-section",
          message: `[重点研发赛道] 未检测到「${dim.name}」对应章节，请核对申报书模板要求。`,
        });
      }
    }
  }

  // 2. 字数上限检查
  if (params.targetChars && inspection.stats.totalChars > params.targetChars * 1.15) {
    issues.push({
      level: "warn",
      code: "over-word-limit",
      message: `当前总字数 ${inspection.stats.totalChars} 超出目标字数（${params.targetChars}）15% 以上，建议精简。`,
    });
  }

  // 3. OOXML 工程级体检：纯黑白字体、零底纹表格、封面 trHeight exact 截切、残留模板提示语
  if (params.enforcePureBw && templateAudit.styleContract.nonBlackRunCount > 0) {
    issues.push({
      level: "warn",
      code: "forbidden-color-run",
      message: `检测到 ${templateAudit.styleContract.nonBlackRunCount} 处非黑色字体运行（${templateAudit.styleContract.nonBlackColors.join(", ")}），与纯黑白官方模板风格不符。`,
      suggestion: "通过 assemble 引擎纯黑白模式重新合稿，或将正文/标题颜色统一为自动/纯黑。",
    });
  }

  if (params.enforceZeroTableShading && templateAudit.styleContract.shadedCellCount > 0) {
    issues.push({
      level: "warn",
      code: "forbidden-table-shading",
      message: `检测到 ${templateAudit.styleContract.shadedCellCount} 个表格单元格含彩色/灰底纹（${templateAudit.styleContract.shadedColors.join(", ")}），与无底纹官方模板不符。`,
      suggestion: "清除表格单元格 w:shd 底纹，保持官方模板素白三线/黑框表风格。",
    });
  }

  for (const risk of templateAudit.risks.exactRowHeights) {
    issues.push({
      level: "warn",
      code: "cover-exact-height-clip",
      message: `表 ${risk.tableIndex + 1} 第 ${risk.rowIndex + 1} 行使用固定行高 exact=${risk.heightPt}pt（「${risk.previewText || "空行"}」），多行内容易被垂直截切。`,
      suggestion: "将 w:trHeight 的 hRule 由 exact 改为 atLeast（assemble 默认自动修复）。",
    });
  }

  for (const residual of templateAudit.risks.promptResiduals.slice(0, 20)) {
    issues.push({
      level: "warn",
      code: "template-prompt-residual",
      paragraphId: residual.paragraphId,
      message: `段落 ${residual.paragraphId} 疑似残留官方模板填报提示语：「${residual.text.slice(0, 60)}」`,
      suggestion: "投稿前彻底删除官方填报说明/字数提示占位段。",
    });
  }

  // 4. 正文逐段扫描：套话、内部元语言泄露、残留 Markdown/LaTeX 源码、跨台真值事实账本
  const clichePattern = /综上所述不难看出|赋能|抓手|极具前景|前所未有的重大突破|填补国内外空白/;
  const internalLeakPattern = /\brun_[0-9a-f-]{8,}\b|diagrams\/items\/|dashbear:\/\/|见上轮对话|\bTODO\b|\bFIXME\b|\[待补充\]|【待补充】/;
  const rawMarkupPattern = /\*\*[^*\n]{2,}\*\*|^#{1,6}\s+\S|```|\$\\[a-zA-Z]+/;
  const facts = await readTopicFacts(params.workspaceRoot);

  for (const p of inspection.paragraphs) {
    const text = p.text;
    if (!text.trim()) continue;
    const cm = clichePattern.exec(text);
    if (cm) {
      issues.push({
        level: "info",
        code: "academic-cliche",
        paragraphId: p.id,
        message: `段落 ${p.id} 含常见空泛套话「${cm[0]}」，建议改为具体机理或定量对比证据。`,
      });
    }
    const ilm = internalLeakPattern.exec(text);
    if (ilm) {
      issues.push({
        level: "error",
        code: "internal-trace-leak",
        paragraphId: p.id,
        message: `段落 ${p.id} 泄露内部系统/工作流痕迹「${ilm[0]}」，严禁带入投稿终稿。`,
        suggestion: "删除内部 Run/路径/待办占位文本。",
      });
    }
    const rmm = rawMarkupPattern.exec(text);
    if (rmm) {
      issues.push({
        level: "error",
        code: "raw-markup-residual",
        paragraphId: p.id,
        message: `段落 ${p.id} 残留原始 Markdown/LaTeX 标记「${rmm[0].slice(0, 32)}」。`,
        suggestion: "转换为原生 Word 样式/公式或使用 assemble 引擎自动渲染。",
      });
    }
    if (facts?.forbiddenTerms?.length) {
      for (const term of facts.forbiddenTerms) {
        if (term && text.includes(term)) {
          issues.push({
            level: "error",
            code: "fact-forbidden-term",
            paragraphId: p.id,
            message: `段落 ${p.id} 命中课题事实账本（.dashbear/facts.json）禁词「${term}」。`,
            suggestion: "按 .dashbear/facts.json 中的 canonicalTerms 统一口径。",
          });
        }
      }
    }
    if (facts?.placeholders?.length) {
      for (const ph of facts.placeholders) {
        if (ph && text.includes(ph)) {
          issues.push({
            level: "warn",
            code: "fact-unresolved-placeholder",
            paragraphId: p.id,
            message: `段落 ${p.id} 含未替换占位符「${ph}」。`,
          });
        }
      }
    }
  }

  // 5. 行距一致性检查
  if (
    templateAudit.styleContract.dominantLineSpacingTwips > 0 &&
    templateAudit.styleContract.dominantLineSpacingTwips < 260 &&
    (profile === "most-key-rd" || profile === "nsfc")
  ) {
    issues.push({
      level: "info",
      code: "line-spacing-mismatch",
      message: `文档主导行距偏紧（${templateAudit.styleContract.dominantLineSpacingTwips} twips），国家级申报书通常采用 1.5 倍行距（360 twips / auto）。`,
    });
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

  const errorCount = issues.filter((i) => i.level === "error").length;
  const warnCount = issues.filter((i) => i.level === "warn").length;
  const gate: "pass" | "warn" | "fail" =
    errorCount > 0 ? "fail" : warnCount > 0 ? "warn" : "pass";

  return {
    checkedAt: new Date().toISOString(),
    key: params.key,
    docType: params.docType,
    fundingProfile: profile,
    gate,
    stats: inspection.stats,
    styleContract: templateAudit.styleContract,
    assetLinkCount: params.assetLinkCount,
    embeddedFigureAnchorCount: inspection.embeddedAssets.length,
    issues,
  };
}
