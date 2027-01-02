import fs from "node:fs/promises";
import { guidancePath } from "@dashbear/user-data";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { fileURLToPath } from "node:url";
import { z } from "zod";
import type { PluginGuidanceSnapshot, PluginMode } from "@dashbear/plugin-sdk";
import { atomicOverwrite, json, locked, readText } from "../core/storage.js";
import { hostPrefix, hostCommands } from "../cli/prefix.js";
import { catalog } from "../cli/catalog.js";

const method = [
  "中文写作提供申请书写作原则与专题，全部文稿结构切片、原生批注、原生修订（Track Changes）、候选分支稿、跨插件活态血缘同步、体检与 PDF 导出均走 dashbear-writing CLI（首次使用先运行 cli.help 核对配套命令入口与参数）。",
  "产物工作区原则（双轴产物 Run）：每份申请书或长文稿拥有独立自包含工作区 writing/docs/<key>/——动手前必先读 README.md 与 record.json，申报指南/往年函评放 sources/，体检报告与模拟函评放 reviews/，候选与备份放 variants/，投稿件放 exports/；收口前把改动与审校理由写回 README.md，单稿审改无需另开通用 Run。",
  "安全改稿与版本演进链：先用 template inspect 解析官方模板基因，官方空白模板用 --role template 只读锁定，再用 create --from-doc <模板key> 派生草稿；同一份文稿做大轮次改版而保留旧快照时，新建 key 必传 --supersedes <旧key> 串联版本演进链（首页自动折叠旧代、「绘图」精准识别最新稿在用配图），废弃探索稿用 archive 无损归档；多章节长文稿合稿直接走 dashbear-writing assemble --key <k> --spec assembly.json；局部审校走 L1 批注（comment add）、L2 原生修订（suggest replace / revision accept|reject）、L3 候选分支（variant add）。",
  "分赛道体检与投稿闭环：用 check --funding-profile <nsfc|most-key-rd|thesis|general> 执行章节结构、OOXML 纯黑白/底纹/内部痕迹与课题事实账本（.dashbear/facts.json）体检；投稿前 export clean + export pdf 并运行 audit-pagination 检查孤图注、孤表题与孤尾页。",
  "跨插件活态血缘：关联「绘图」图示与「文献」真实论文均记录在 record.json 的 assetLinks[] 中；审稿时顺着 workspaceDir 核对源图 README.md 与论文 report-ai.md，杜绝图文脱节与编造引文。",
].join("\n\n");

export const guideSchema = z.object({
  category: z.string().optional().default("bootstrap"),
  entryId: z.string().optional(),
});

export const guideOutputSchema = z.record(z.string(), z.unknown());

const builtinSpecs = [
  {
    id: "proposal-nsfc-alignment",
    categoryId: "proposal",
    slug: "proposal-nsfc-alignment",
    title: "基金申请书五维逻辑咬合自检法",
    summary: "立项依据、研究内容、关键科学问题、技术路线与创新点的闭环对齐标准。",
    fileName: "proposal-nsfc-alignment.md",
  },
  {
    id: "chinese-academic-craft",
    categoryId: "craft",
    slug: "chinese-academic-craft",
    title: "中文基金申请书行文工艺",
    summary: "去 AI 翻译腔与套话、句首视觉锚点与审稿人 5 分钟速读友好写法。",
    fileName: "chinese-academic-craft.md",
  },
  {
    id: "mock-review-playbook",
    categoryId: "review",
    slug: "mock-review-playbook",
    title: "模拟函评专家背靠背评审剧本",
    summary: "按资助导向、真伪科学问题、可证伪性、创新边界与研究基础冷峻挑刺并落盘批注。",
    fileName: "mock-review-playbook.md",
  },
  {
    id: "ooxml-safe-editing",
    categoryId: "ooxml",
    slug: "ooxml-safe-editing",
    title: "OOXML 安全协同与模板格式保护规范",
    summary: "乐观锁、三档改稿梯度（批注/原生修订/候选稿）与样式零破坏守则。",
    fileName: "ooxml-safe-editing.md",
  },
  {
    id: "cross-plugin-grounding",
    categoryId: "lineage",
    slug: "cross-plugin-grounding",
    title: "跨插件活态血缘协同剧本（「绘图」 + 「文献」）",
    summary: "图示血缘热回流核查与「文献」 GB/T 7714 真引文防幻觉核验流程。",
    fileName: "cross-plugin-grounding.md",
  },
] as const;

const categories = [
  { id: "proposal", slug: "proposal", title: "申请书逻辑", description: "五维逻辑咬合与结构设计", useWhen: "起草或通盘审校申请书结构时", taskTypes: ["writing"] },
  { id: "craft", slug: "craft", title: "中文行文", description: "中文学术表达与去套话润色", useWhen: "逐段打磨文字表达与句首锚点时", taskTypes: ["writing"] },
  { id: "review", slug: "review", title: "模拟函评", description: "背靠背专家评审与批注交付", useWhen: "通篇挑刺或模拟基金评审时", taskTypes: ["writing"] },
  { id: "ooxml", slug: "ooxml", title: "Word 安全编辑", description: "OOXML 批注、原生修订与模板保护", useWhen: "向 .docx 写入批注或修订前", taskTypes: ["writing"] },
  { id: "lineage", slug: "lineage", title: "跨插件血缘", description: "「绘图」源图与「文献」真引文联动", useWhen: "插图、同步改图或核对参考文献时", taskTypes: ["writing"] },
] as const;

const packageRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");

type OverrideStore = {
  customPhilosophy?: string;
  overrides: Record<string, { title?: string; summary?: string; content?: string; categoryId?: string }>;
};

export class WritingGuidance {
  constructor(
    private readonly mode: PluginMode = "embedded",
    private readonly overridePath?: string,
    private readonly expert = false,
  ) {}

  private file(): string {
    return this.overridePath || guidancePath("writing", { flat: true });
  }

  private decode(raw: string | null): OverrideStore {
    if (!raw) return { overrides: {} };
    try {
      const parsed = JSON.parse(raw);
      return {
        customPhilosophy: typeof parsed.customPhilosophy === "string" ? parsed.customPhilosophy : undefined,
        overrides: parsed.overrides && typeof parsed.overrides === "object" ? parsed.overrides : {},
      };
    } catch {
      return { overrides: {} };
    }
  }

  async snapshot(store?: OverrideStore): Promise<PluginGuidanceSnapshot> {
    const data = store ?? this.decode(await readText(this.file()));
    const render = this.mode === "embedded" ? hostCommands : (text: string) => text;
    const entries = await Promise.all(
      builtinSpecs.map(async (spec) => {
        const builtinContent = await fs.readFile(path.join(packageRoot, "guidance", spec.fileName), "utf8");
        const ov = data.overrides[spec.id];
        return {
          id: spec.id,
          categoryId: ov?.categoryId ?? spec.categoryId,
          slug: spec.slug,
          title: ov?.title ?? spec.title,
          summary: ov?.summary ?? spec.summary,
          taskTypes: ["writing"] as const,
          stages: ["draft", "review"] as const,
          artifactTypes: ["document"] as const,
          triggers: [spec.slug] as const,
          prerequisites: [] as const,
          acceptanceChecks: [] as const,
          fileName: spec.fileName,
          content: ov?.content ?? render(builtinContent),
        };
      }),
    );
    return {
      pluginId: "writing",
      pluginTitle: "中文写作",
      bootstrapTool: this.mode === "embedded" ? 'writing_get_guidance(category="bootstrap")' : "dashbear-writing guide --json",
      philosophy: data.customPhilosophy ?? render(method),
      instructions: [
        ...(this.mode === "embedded" ? [
          '引用文稿用 research_get_topic(topicId, link={type:"plugin", pluginId:"writing", kind:"document", key})，原样引用 link.href。可附主稿路径 writing/docs/<key>/document.docx。预览展示已保存的文稿节选，全文在中文写作台打开。页码和批注段号仅作当前阅读位置。档案或导出件用 file 指向实际文件。',
        ] : []),
        "动手修改前必读 writing/docs/<key>/README.md 与 record.json，并用 show 核对 actualSha256。",
        "严禁静默覆写人类手写主稿或破坏官方 Word 模板样式；优先批注（comment add）与原生修订（suggest replace）。",
        "严禁编造假文献或未经核实的实验指标；引文与配图必须对齐「文献」/「绘图」真源。",
      ],
      categories,
      entries,
    };
  }

  async query(input: { category?: string; entryId?: string }) {
    const snap = await this.snapshot();
    const category = input.category ?? "bootstrap";
    if (category === "bootstrap" && !input.entryId) {
      const executable = this.mode === "embedded" ? hostPrefix : "dashbear-writing";
      return {
        mode: "bootstrap",
        philosophy: snap.philosophy,
        instructions: snap.instructions,
        entryIndex: snap.entries.map((e) => ({ id: e.id, categoryId: e.categoryId, title: e.title, summary: e.summary })),
        cli: {
          executable,
          help: executable + " --help --json",
          hint: (this.mode === "embedded" ? '用 dashbear tool writing_get_guidance - 读专题，标准输入传入 {"entryId":"<ID>"}。' : "") +
            "首次使用或版本变化时用 cli.help 核对命令目录，按需查 " + executable + " schema suggest replace --json 等参数与示例。",
          commands: catalog.commands.map((c) => c.command),
          expert: this.expert,
          mode: this.mode,
        },
      };
    }
    if (!input.entryId && (category === "all" || categories.some((c) => c.id === category))) {
      return {
        mode: "category",
        entries: snap.entries.filter((e) => category === "all" || e.categoryId === category),
      };
    }
    const targetId = input.entryId ?? category;
    const entry = snap.entries.find((e) => e.id === targetId || e.slug === targetId);
    if (!entry) throw Error("指导条目不存在：" + targetId);
    return { mode: "entry", entry };
  }

  async edit(payload: unknown, reset = false): Promise<PluginGuidanceSnapshot> {
    const input = z
      .object({
        entryId: z.string().optional(),
        isBootstrapPhilosophy: z.boolean().optional(),
        title: z.string().optional(),
        summary: z.string().optional(),
        content: z.string().optional(),
        categoryId: z.string().optional(),
      })
      .parse(payload ?? {});
    const target = this.file();
    return locked(target + ".lock", async () => {
      const store = this.decode(await readText(target));
      if (input.isBootstrapPhilosophy || input.entryId === "__philosophy__") {
        if (reset) delete store.customPhilosophy;
        else if (input.content?.trim()) store.customPhilosophy = input.content;
      } else {
        const id = input.entryId || "personal-" + randomUUID();
        if (reset) delete store.overrides[id];
        else store.overrides[id] = { ...store.overrides[id], ...input };
      }
      await atomicOverwrite(target, json(store));
      return this.snapshot(store);
    });
  }
}
