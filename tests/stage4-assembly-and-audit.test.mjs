import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { execFileSync } from "node:child_process";
import JSZip from "jszip";
import { writingLibrary } from "../dist/application/library.js";
import { inspectDocx } from "../dist/core/ooxml.js";
import { inspectTemplateDocx } from "../dist/core/template-analyzer.js";

function makeTinyPng(width = 800, height = 400) {
  const sig = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdrLen = Buffer.from([0x00, 0x00, 0x00, 0x0d]);
  const ihdrType = Buffer.from("IHDR", "ascii");
  const ihdrData = Buffer.alloc(13);
  ihdrData.writeUInt32BE(width, 0);
  ihdrData.writeUInt32BE(height, 4);
  ihdrData[8] = 8;
  ihdrData[9] = 2;
  const crc = Buffer.alloc(4);
  const iend = Buffer.from([0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82]);
  return Buffer.concat([sig, ihdrLen, ihdrType, ihdrData, crc, iend]);
}

async function buildMockOfficialProposalTemplate() {
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
  const PKG_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
  const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}">
  <w:body>
    <w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="仿宋"/><w:sz w:val="24"/></w:rPr><w:t>国家重点研发计划项目申报书（官方模板）</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr>
        <w:tc><w:p><w:r><w:t>项目名称：800G高速RDMA互连项目</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:t>一、立项依据与国内外研究现状</w:t></w:r></w:p>
    <w:p><w:r><w:t>（请简述国内外研究现状及发展趋势，限2000字以内，并填写下表）</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:t>二、研究目标、研究内容与课题设置</w:t></w:r></w:p>
    <w:p><w:r><w:t>备注：1. 此处填写研究目标与考核指标。</w:t></w:r></w:p>
    <w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>三、预算与单位签章（冻结区）</w:t></w:r></w:p>
    <w:p><w:r><w:t>冻结区原样保留内容：请勿改动此段，限500字以内原样不动。</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>
  </w:body>
</w:document>`;

  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_RELS_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_RELS_NS}"/>`,
  );
  zip.file("word/document.xml", docXml);
  return zip.generateAsync({ type: "nodebuffer" });
}

test("Stage 4：template inspect/diff、只读模板锁、原模板保真合稿（含活态图与冻结区保护）与分赛道 check v2", async (t) => {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), "dashbear-writing-stage4-"));
  t.after(() => fs.rm(root, { recursive: true, force: true }));

  // 1. 准备官方模板与绘图台产物
  const tplBytes = await buildMockOfficialProposalTemplate();
  const tplPath = path.join(root, "official-template.docx");
  await fs.writeFile(tplPath, tplBytes);

  const diagDir = path.join(root, "diagrams", "items", "fig-arch-1");
  await fs.mkdir(diagDir, { recursive: true });
  await fs.writeFile(path.join(diagDir, "record.json"), JSON.stringify({ key: "fig-arch-1", title: "800G 总体架构全景图" }));
  await fs.writeFile(path.join(diagDir, "thumb.png"), makeTinyPng(1000, 500));

  // 2. template inspect 识别纯黑白、零底纹、2个分节（含横向）、exact 行高与 3 处提示语
  const inspected = await writingLibrary(root, "template inspect", { file: tplPath });
  assert.equal(inspected.styleContract.colorPolicy, "pure-bw");
  assert.equal(inspected.styleContract.tableShadingPolicy, "no-shading");
  assert.equal(inspected.structure.sectionCount, 2);
  assert.equal(inspected.structure.sections[1].orientation, "landscape");
  assert.equal(inspected.risks.exactRowHeights.length, 1);
  assert.ok(inspected.risks.promptResiduals.length >= 2);

  // 3. 导入为只读官方模板，验证禁止直接写入，再用 --from-doc 派生可写草稿
  await writingLibrary(root, "create", {
    key: "tpl-keyrd",
    title: "重点研发官方空白模板",
    docType: "proposal",
    fundingType: "国家重点研发计划重点专项",
    file: tplPath,
    role: "template",
  });
  await assert.rejects(
    writingLibrary(root, "comment add", { key: "tpl-keyrd", para: "p_0001", text: "尝试改模板" }),
    /只读官方模板/,
  );

  const derived = await writingLibrary(root, "create", {
    key: "proposal-800g",
    title: "800G 高速 RDMA 互连申报书",
    docType: "proposal",
    fundingType: "国家重点研发计划重点专项",
    fromDoc: "tpl-keyrd",
  });
  assert.equal(derived.readOnly, false);
  assert.equal(derived.sourceTemplateKey, "tpl-keyrd");

  // 4. 准备分章 Markdown 并调用原生 assemble 引擎原位合稿
  const sec1Md = [
    "## 1.1 国内外研究现状与核心瓶颈",
    "",
    "围绕 **800G 高速互连** 开展端到端硬件卸载，突破长尾延迟与拥塞扩散瓶颈。",
    "",
    "[FIGURE:fig-arch-1 | 图1-1 800G 总体架构全景图]",
    "",
    "| 指标项 | 国际现状 | 本项目目标 |",
    "| --- | --- | --- |",
    "| 单口速率 | 400G | **800G** |",
    "| 端到端延迟 | 1.2us | 0.45us |",
  ].join("\n");

  const sec2Md = [
    "## 2.1 研究目标、考核指标与课题分解",
    "",
    "设置五个递进课题，明确 36 个月年度计划与研发团队保障措施。",
    "",
    "### 2.2 研发团队与组织实施保障",
    "",
    "由牵头单位联合国内优势高校与企业协同攻关。",
  ].join("\n");

  const assembled = await writingLibrary(root, "assemble", {
    key: "proposal-800g",
    spec: {
      sections: [
        { targetHeading: "一、立项依据与国内外研究现状", replaceUntilHeading: "二、研究目标", markdown: sec1Md },
        { targetHeading: "二、研究目标、研究内容与课题设置", markdown: sec2Md },
      ],
      freezeAfterText: "三、预算与单位签章",
      removePromptParagraphs: true,
      fixExactRowHeight: true,
    },
  });

  assert.equal(assembled.summary.sectionsInserted, 2);
  assert.equal(assembled.summary.embeddedFigures, 1);
  assert.equal(assembled.summary.fixedExactRowHeights, 1);
  assert.ok(assembled.summary.removedPromptParagraphs >= 1);
  assert.equal(assembled.assetLinks.length, 1);
  assert.equal(assembled.assetLinks[0].uri, "dashbear://plugin/diagram/diagram/fig-arch-1");

  // 校验合稿后文档：纯黑白、零底纹、无 exact 行高、无 Markdown 源码残留、冻结区原样保留、横向分节保留
  const outDocx = await fs.readFile(path.join(root, "writing", "docs", "proposal-800g", "document.docx"));
  const afterTpl = await inspectTemplateDocx(outDocx);
  assert.equal(afterTpl.styleContract.colorPolicy, "pure-bw");
  assert.equal(afterTpl.styleContract.tableShadingPolicy, "no-shading");
  assert.equal(afterTpl.risks.exactRowHeights.length, 0);
  assert.equal(afterTpl.structure.sectionCount, 2);
  assert.equal(afterTpl.structure.sections[1].orientation, "landscape");

  const afterInspect = await inspectDocx(outDocx);
  const fullText = afterInspect.paragraphs.map((p) => p.text).join("\n");
  assert.match(fullText, /冻结区原样保留内容：请勿改动此段/);
  assert.ok(!fullText.includes("**800G"));
  assert.ok(!fullText.includes("请简述国内外研究现状"));
  assert.equal(afterInspect.embeddedAssets.length, 1);

  // 5. 分赛道 check v2 + .dashbear/facts.json 联合检验
  await fs.mkdir(path.join(root, ".dashbear"), { recursive: true });
  await fs.writeFile(
    path.join(root, ".dashbear", "facts.json"),
    JSON.stringify({ forbiddenTerms: ["虚假旧口径词"] }),
  );
  const chk = await writingLibrary(root, "check", {
    key: "proposal-800g",
    enforcePureBw: true,
    enforceZeroTableShading: true,
  });
  assert.equal(chk.fundingProfile, "most-key-rd");
  assert.ok(!chk.issues.some((i) => i.code === "forbidden-color-run"));
  assert.ok(!chk.issues.some((i) => i.code === "forbidden-table-shading"));
  assert.ok(!chk.issues.some((i) => i.code === "cover-exact-height-clip"));
  assert.ok(!chk.issues.some((i) => i.code === "raw-markup-residual"));
  assert.ok(!chk.issues.some((i) => i.code === "missing-section"), `重点研发赛道不应误报缺失章节：${JSON.stringify(chk.issues)}`);

  // 6. template diff 验证
  const diff = await writingLibrary(root, "template diff", {
    from: tplPath,
    to: path.join(root, "writing", "docs", "proposal-800g", "document.docx"),
  });
  assert.equal(diff.tableDelta, 1);
  assert.equal(diff.sectionDelta, 0);

  // 7. CLI revision accept / reject 端到端冒烟
  const showBefore = await writingLibrary(root, "show", { key: "proposal-800g" });
  const targetPara = showBefore.inspection.paragraphs.find((p) => p.text.includes("围绕 800G 高速互连"));
  assert.ok(targetPara);
  await writingLibrary(root, "suggest replace", {
    key: "proposal-800g",
    para: targetPara.id,
    old: "800G 高速互连",
    new: "800G 超高速互连",
    baseSha256: showBefore.actualSha256,
  });
  const cliRes = JSON.parse(
    execFileSync(
      process.execPath,
      ["dist/cli/main.js", "revision", "accept", "--key", "proposal-800g", "--revision-id", "all", "--root", root],
      { encoding: "utf8" },
    ),
  );
  assert.equal(cliRes.decision, "accept");
  assert.ok(cliRes.resolvedCount >= 1);
});
