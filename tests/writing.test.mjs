import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import { createDashBearPlugin } from "../dist/plugin.js";
import { inspectDocx } from "../dist/core/ooxml.js";
import { documentKey } from "../dist/core/document-link.js";

function makeTinyPng(r, g, b) {
  const W = 4, H = 4;
  const raw = Buffer.alloc((W * 4 + 1) * H);
  for (let y = 0; y < H; y++) {
    raw[y * (W * 4 + 1)] = 0;
    for (let x = 0; x < W; x++) {
      const p = y * (W * 4 + 1) + 1 + x * 4;
      raw[p] = r; raw[p + 1] = g; raw[p + 2] = b; raw[p + 3] = 255;
    }
  }
  const crc32 = (buf) => {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) {
      c ^= buf[i];
      for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
    return (c ^ 0xffffffff) >>> 0;
  };
  const chunk = (type, data) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length, 0);
    const t = Buffer.from(type);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(crc32(Buffer.concat([t, data])), 0);
    return Buffer.concat([len, t, data, crc]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(W, 0);
  ihdr.writeUInt32BE(H, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", ihdr),
    chunk("IDAT", zlib.deflateSync(raw)),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

test("中文写作：产物工作区、OOXML 原生批注/修订、跨插件热回流与五维体检闭环", async () => {
  const tmp = await fs.mkdtemp(path.join(os.tmpdir(), "dashbear-writing-test-"));
  const scope = { scopeId: "top_test", workspaceRoot: tmp, displayName: "测试课题" };
  const plugin = createDashBearPlugin({ mode: "embedded" });

  try {
    // 1. Manifest 契约完整
    assert.equal(plugin.manifest.id, "writing");
    assert.equal(plugin.manifest.displayName, "中文写作");
    assert.equal(plugin.manifest.standaloneName, plugin.manifest.displayName);
    assert.equal(plugin.manifest.workspaceDir, "writing");
    assert.equal(plugin.manifest.artifactWorkspace?.action, "object.workspace");
    assert.equal(plugin.manifest.artifactWorkspace?.listAction, "object.workspaces");
    assert.equal(plugin.manifest.artifactWorkspace?.assetAction, "object.asset");

    // 2. 新建基金申请书产物工作区
    const created = await plugin.handleBridgeAction(scope, "writing.create", {
      key: "nsfc-2026",
      title: "面向复杂系统的多尺度智能调控机理研究",
      docType: "proposal",
      fundingType: "国家自然科学基金面上项目",
    });
    assert.equal(created.key, "nsfc-2026");
    assert.equal(created.workspaceDir, "writing/docs/nsfc-2026");

    const readme = await fs.readFile(path.join(tmp, "writing/docs/nsfc-2026/README.md"), "utf8");
    assert.match(readme, /面向复杂系统的多尺度智能调控机理研究/);

    // 3. 大纲与按章节读取
    const outline = await plugin.handleBridgeAction(scope, "writing.outline", { key: "nsfc-2026" });
    assert.ok(outline.outline.length >= 6);
    const introSlice = await plugin.handleBridgeAction(scope, "writing.read", {
      key: "nsfc-2026",
      section: "立项依据",
    });
    assert.ok(introSlice.paragraphs.length >= 2);
    const bodyPara = introSlice.paragraphs[1];

    // 4. L1 原生 Word 批注
    const commented = await plugin.handleBridgeAction(scope, "writing.commentAdd", {
      key: "nsfc-2026",
      para: bodyPara.id,
      text: "建议补充与近三年代表基线的定量对比。",
      baseSha256: introSlice.actualSha256,
    });
    assert.ok(commented.commentId);

    // 5. L2 原生 Word 修订（Track Changes）+ 乐观锁校验
    await assert.rejects(
      () =>
        plugin.handleBridgeAction(scope, "writing.suggestReplace", {
          key: "nsfc-2026",
          para: bodyPara.id,
          old: "核心卡脖子瓶颈",
          new: "多尺度耦合发散瓶颈",
          baseSha256: "stale-hash",
        }),
      /主稿版本已变化/,
    );
    const suggested = await plugin.handleBridgeAction(scope, "writing.suggestReplace", {
      key: "nsfc-2026",
      para: bodyPara.id,
      old: "核心卡脖子瓶颈",
      new: "多尺度耦合发散瓶颈",
      baseSha256: commented.contentSha256,
      rationale: "替换为具体物理瓶颈表述",
    });
    assert.ok(suggested.delId && suggested.insId);

    const afterSuggest = await inspectDocx(await fs.readFile(path.join(tmp, "writing/docs/nsfc-2026/document.docx")));
    assert.equal(afterSuggest.revisions.length, 2);
    assert.equal(afterSuggest.comments.length, 1);

    // 接受全部修订
    const resolved = await plugin.handleBridgeAction(scope, "writing.revisionResolve", {
      key: "nsfc-2026",
      revisionId: "all",
      decision: "accept",
    });
    assert.equal(resolved.resolvedCount, 2);

    // 6. 跨插件活态图示插入 + 改图热回流替换
    const pngV1 = makeTinyPng(30, 100, 220);
    const pngV2 = makeTinyPng(16, 185, 129);
    const figUri = "dashbear://plugin/diagram/diagram/tech-roadmap";
    const inserted = await plugin.handleBridgeAction(scope, "writing.assetInsertFigure", {
      key: "nsfc-2026",
      uri: figUri,
      title: "总体技术路线图",
      caption: "图 1 总体技术路线图",
      imageBase64: pngV1.toString("base64"),
      revisionSha256: "rev-v1",
      workspaceDir: "diagrams/items/tech-roadmap",
    });
    assert.equal(inserted.uri, figUri);

    const hotSynced = await plugin.handleBridgeAction(scope, "writing.assetHotSyncFigure", {
      key: "nsfc-2026",
      uri: figUri,
      title: "总体技术路线图",
      imageBase64: pngV2.toString("base64"),
      revisionSha256: "rev-v2",
    });
    assert.equal(hotSynced.replacedCount, 1);
    assert.notEqual(hotSynced.mediaSha256, inserted.mediaSha256);

    // 7. 跨插件「文献」 GB/T 7714 引文插入
    const cited = await plugin.handleBridgeAction(scope, "writing.assetInsertCitation", {
      key: "nsfc-2026",
      uri: "dashbear://plugin/literature/paper/vaswani2017",
      title: "Attention Is All You Need",
      formattedGb7714: "Vaswani A, Shazeer N, Parmar N, et al. Attention Is All You Need[C]. NeurIPS, 2017.",
      paraId: bodyPara.id,
      workspaceDir: "literature/papers/vaswani2017",
    });
    assert.equal(cited.label, "[1]");

    // 8. 五维体检 + 落盘 reviews/check-latest.json + 干净版导出
    const checked = await plugin.handleBridgeAction(scope, "writing.check", { key: "nsfc-2026" });
    assert.equal(checked.reportPath, "writing/docs/nsfc-2026/reviews/check-latest.json");
    assert.equal(checked.assetLinkCount, 2);

    const cleaned = await plugin.handleBridgeAction(scope, "writing.exportClean", { key: "nsfc-2026" });
    const cleanInspection = await inspectDocx(await fs.readFile(path.join(tmp, cleaned.path)));
    assert.equal(cleanInspection.revisions.length, 0);
    assert.equal(cleanInspection.comments.length, 0);
    assert.equal(cleanInspection.embeddedAssets.length, 0);

    // 9. 标准产物工作区桥接动作
    const ws = await plugin.handleBridgeAction(scope, "object.workspace", { key: "nsfc-2026" });
    assert.equal(ws.pluginId, "writing");
    assert.equal(ws.readmeExists, true);
    const listWs = await plugin.handleBridgeAction(scope, "object.workspaces", { query: "多尺度" });
    assert.equal(listWs.items.length, 1);
    const preview = await plugin.handleBridgeAction(scope, "object.preview", { key: "nsfc-2026" });
    assert.equal(preview.kind, "markdown");
    assert.match(preview.markdown, /一、项目的立项依据/);
    assert.equal(preview.path, "writing/docs/nsfc-2026/document.docx");
    assert.match(preview.subtitle, /节选/);
    assert.match(preview.markdown, /已保存.*前 12 个非空段落/);
    const request = { kind: "document", key: "nsfc-2026", path: preview.path };
    assert.equal(documentKey({ ...request, path: preview.path.replaceAll("/", "\\") }), request.key);
    assert.equal(documentKey({ path: preview.path }), request.key);
    assert.equal((await plugin.handleBridgeAction(scope, "object.preview", { path: preview.path })).markdown, preview.markdown);
    assert.equal((await plugin.handleBridgeAction(scope, "object.asset", request)).uri, "dashbear://plugin/writing/document/nsfc-2026");
    assert.equal((await plugin.handleBridgeAction(scope, "object.workspace", { path: ws.readmePath })).key, request.key);
    for (const patch of [
      { kind: "paper" }, { page: 7 }, { anchor: "p_0003" }, { path: "writing/docs/b/document.docx" },
      { path: "writing/docs/nsfc-2026/../b/document.docx" }, { path: "elsewhere/document.docx" },
    ]) {
      const bad = { ...request, ...patch };
      assert.throws(() => documentKey(bad));
      for (const action of ["object.preview", "object.workspace", "object.asset"]) {
        await assert.rejects(() => plugin.handleBridgeAction(scope, action, bad));
      }
    }
    await assert.rejects(() => plugin.handleBridgeAction(scope, "object.preview", {
      ...request, path: "writing/docs/nsfc-2026/variants/older.docx",
    }));
    const guidance = await plugin.getGuidanceSnapshot("embedded");
    assert.match(guidance.instructions.join("\n"), /pluginId:"writing".*kind:"document".*link.href.*节选/);
    assert.doesNotMatch((await plugin.getGuidanceSnapshot("standalone")).instructions.join("\n"), /research_get_topic/);
  } finally {
    await fs.rm(tmp, { recursive: true, force: true });
  }
});
