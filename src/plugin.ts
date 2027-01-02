import { readFileSync } from "node:fs";
import type { DashBearPlugin, PluginMode, PluginRegistrationManifest } from "@dashbear/plugin-sdk";
import { WritingGuidance, guideOutputSchema, guideSchema } from "./application/guidance.js";
import { writingBackground, writingLibrary } from "./application/library.js";
import { checkWritingRuntime } from "./application/export.js";

const registration = JSON.parse(
  readFileSync(new URL("../dashbear-plugin.json", import.meta.url), "utf8"),
) as PluginRegistrationManifest;

const manifest = {
  ...registration,
  standaloneCommand: "node dist/standalone/cli.js --root <工作区>",
};

export function createDashBearPlugin(
  options: { overridePath?: string; mode?: PluginMode } = {},
): DashBearPlugin {
  const guide = (mode = options.mode ?? "embedded") =>
    new WritingGuidance(mode, options.overridePath, false);
  const expert = () => new WritingGuidance("embedded", options.overridePath, true);

  function register(server: Parameters<DashBearPlugin["registerMcpTools"]>[0], provider: WritingGuidance) {
    server.registerTool(
      "writing_get_guidance",
      {
        title: "中文写作指导",
        description:
          "撰写或审校中文基金申请书与科研长文稿前，先用 category=bootstrap 读取写作原则、产物工作区规范与 cli.commands 所列命令，首次使用或版本变化时按 cli.help 查参数与示例；按 entryId 选读五维对齐、中文行文、模拟函评、OOXML 安全修订与跨插件血缘专题。",
        inputSchema: guideSchema,
        outputSchema: guideOutputSchema,
        annotations: { readOnlyHint: true, openWorldHint: false },
      },
      async (input) => {
        const data = await provider.query(input);
        return {
          content: [{ type: "text", text: JSON.stringify(data) }],
          structuredContent: data,
        };
      },
    );
  }

  return {
    manifest,
    checkRuntime: checkWritingRuntime,
    registerMcpTools(server, context) {
      register(server, guide(context.mode));
    },
    registerExpertTools(server) {
      register(server, expert());
    },
    getGuidanceSnapshot(mode) {
      return guide(mode).snapshot();
    },
    getExpertGuidanceSnapshot() {
      return expert().snapshot();
    },
    async handleBridgeAction(scope, action, payload) {
      const embedded = (options.mode ?? "embedded") === "embedded";
      if (embedded && action.startsWith("background."))
        return writingBackground(scope.workspaceRoot, action, payload);
      const data = (payload && typeof payload === "object" ? payload : {}) as Record<string, unknown>;
      const g = () => (data.expert === true ? expert() : guide());
      switch (action) {
        case "guidance.snapshot":
        case "guidance.getSnapshot":
          return g().snapshot();
        case "guidance.saveEntry":
        case "guidance.resetEntry":
          return g().edit(data, action === "guidance.resetEntry");
        case "runtime.check":
          return checkWritingRuntime();
        case "overview.summary":
        case "object.workspace":
        case "object.workspaces":
        case "object.preview":
        case "object.asset":
        case "object.references":
          return writingLibrary(scope.workspaceRoot, action, data);
        case "writing.list":
          return writingLibrary(scope.workspaceRoot, "list", data, embedded);
        case "writing.create":
          return writingLibrary(scope.workspaceRoot, "create", data);
        case "writing.show":
          return writingLibrary(scope.workspaceRoot, "show", data);
        case "writing.load":
          return writingLibrary(scope.workspaceRoot, "load", data);
        case "writing.stat":
          return writingLibrary(scope.workspaceRoot, "stat", data);
        case "writing.save":
          return writingLibrary(scope.workspaceRoot, "save", data);
        case "writing.outline":
          return writingLibrary(scope.workspaceRoot, "outline", data);
        case "writing.read":
          return writingLibrary(scope.workspaceRoot, "read", data);
        case "writing.commentAdd":
          return writingLibrary(scope.workspaceRoot, "comment add", data);
        case "writing.commentDelete":
          return writingLibrary(scope.workspaceRoot, "comment delete", data);
        case "writing.suggestReplace":
          return writingLibrary(scope.workspaceRoot, "suggest replace", data);
        case "writing.revisionResolve":
          return writingLibrary(scope.workspaceRoot, "revision resolve", data);
        case "writing.variantAdd":
          return writingLibrary(scope.workspaceRoot, "variant add", data);
        case "writing.variantList":
          return writingLibrary(scope.workspaceRoot, "variant list", data);
        case "writing.assetInsertFigure":
          return writingLibrary(scope.workspaceRoot, "asset insertFigure", data);
        case "writing.assetHotSyncFigure":
          return writingLibrary(scope.workspaceRoot, "asset hotSyncFigure", data);
        case "writing.assetInsertCitation":
          return writingLibrary(scope.workspaceRoot, "asset insertCitation", data);
        case "writing.check": {
          const result = await writingLibrary(scope.workspaceRoot, "check", data);
          if (!embedded) return result;
          const report = await writingBackground(scope.workspaceRoot, "background.inspect", {}).catch(() => null);
          return { ...(result as object), ...report };
        }
        case "writing.templateInspect":
          return writingLibrary(scope.workspaceRoot, "template inspect", data);
        case "writing.templateDiff":
          return writingLibrary(scope.workspaceRoot, "template diff", data);
        case "writing.assemble":
          return writingLibrary(scope.workspaceRoot, "assemble", data);
        case "writing.auditPagination":
          return writingLibrary(scope.workspaceRoot, "audit-pagination", data);
        case "writing.lock":
          return writingLibrary(scope.workspaceRoot, "lock", data);
        case "writing.unlock":
          return writingLibrary(scope.workspaceRoot, "unlock", data);
        case "writing.exportClean":
          return writingLibrary(scope.workspaceRoot, "export clean", data);
        case "writing.exportPdf":
          return writingLibrary(scope.workspaceRoot, "export pdf", data);
        case "writing.sync":
          return writingLibrary(scope.workspaceRoot, "sync", data);
        case "writing.archive":
          return writingLibrary(scope.workspaceRoot, "archive", data);
        case "writing.unarchive":
          return writingLibrary(scope.workspaceRoot, "unarchive", data);
        case "writing.setLineage":
          return writingLibrary(scope.workspaceRoot, "setLineage", data);
        case "writing.applyLineages":
          return writingLibrary(scope.workspaceRoot, "applyLineages", data);
        default:
          throw Error("未知中文写作桥接动作：" + action);
      }
    },
  };
}

export default createDashBearPlugin;
