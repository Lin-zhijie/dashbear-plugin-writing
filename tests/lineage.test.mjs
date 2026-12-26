import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { writingLibrary } from "../dist/application/library.js";
import {
  assertNoDocLineageCycle,
  computeDocLineageGraph,
  detectSuggestedDocLineages,
} from "../dist/core/lineage.js";

test("写作台文稿版本演进链、存量多版本检测、归档与 object.references 最新代标记", async () => {
  const detected = detectSuggestedDocLineages([
    { key: "proposal-2026", title: "申报书（第一轮）", updatedAt: "2026-12-25T01:00:00Z", role: "draft" },
    { key: "proposal-2026-v2", title: "申报书（第二轮精修）", updatedAt: "2026-12-25T02:00:00Z", role: "draft" },
    { key: "proposal-2026-v3", title: "申报书（第三轮精修）", updatedAt: "2026-12-25T03:00:00Z", role: "draft" },
    { key: "tpl-ref-2026", title: "官方参考模板", updatedAt: "2026-12-25T00:00:00Z", role: "template" },
  ]);
  assert.equal(detected.length, 1);
  assert.deepEqual(detected[0].keys, ["proposal-2026", "proposal-2026-v2", "proposal-2026-v3"]);

  const cycMap = new Map([
    ["a", undefined],
    ["b", "a"],
  ]);
  assert.throws(() => assertNoDocLineageCycle("a", "b", cycMap));
  const graph = computeDocLineageGraph([
    { key: "a", title: "A", updatedAt: "2026-12-25T01:00:00Z" },
    { key: "b", title: "B", updatedAt: "2026-12-25T02:00:00Z", supersedes: "a" },
  ]);
  assert.equal(graph.get("a")?.isLatest, false);
  assert.equal(graph.get("b")?.isLatest, true);
  assert.equal(graph.get("b")?.lineageRoot, "a");

  const root = await fs.mkdtemp(path.join(os.tmpdir(), "dashbear-writing-lin-"));
  try {
    await writingLibrary(root, "create", { key: "prop-2026", title: "申报书第一轮" });
    await writingLibrary(root, "create", { key: "prop-2026-v2", title: "申报书第二轮" });
    await writingLibrary(root, "create", { key: "tpl-2026", title: "官方模板", role: "template" });

    // 给两份文稿写入不同的 assetLinks 模拟旧版/新版引图
    for (const [k, figKey] of [["prop-2026", "old-fig"], ["prop-2026-v2", "new-fig"]]) {
      const rf = path.join(root, "writing", "docs", k, "record.json");
      const rec = JSON.parse(await fs.readFile(rf, "utf8"));
      rec.assetLinks = [{
        uri: `dashbear://plugin/diagram/diagram/${figKey}`,
        pluginId: "diagram",
        kind: "diagram",
        key: figKey,
        title: figKey,
        role: "figure",
        syncMode: "auto",
        syncedAt: "2026-12-25T05:00:00Z",
      }];
      await fs.writeFile(rf, JSON.stringify(rec, null, 2));
    }

    const list1 = await writingLibrary(root, "list");
    assert.equal(list1.suggestedLineages.length, 1);

    await writingLibrary(root, "applyLineages", {
      chains: list1.suggestedLineages.map((c) => c.keys),
    });

    const list2 = await writingLibrary(root, "list");
    assert.equal(list2.suggestedLineages.length, 0);
    assert.equal(list2.items.find((d) => d.key === "prop-2026")?.isLatest, false);
    assert.equal(list2.items.find((d) => d.key === "prop-2026-v2")?.isLatest, true);
    assert.equal(list2.items.find((d) => d.key === "prop-2026-v2")?.versionTotal, 2);

    const refs = await writingLibrary(root, "object.references", { targetPluginId: "diagram" });
    const oldRef = refs.items.find((r) => r.targetKey === "old-fig");
    const newRef = refs.items.find((r) => r.targetKey === "new-fig");
    assert.equal(oldRef?.sourceIsLatest, false);
    assert.equal(newRef?.sourceIsLatest, true);
    assert.equal(newRef?.sourceLineageRoot, "prop-2026");

    // 归档后 sourceIsLatest 变为 false，取消归档恢复为 true
    await writingLibrary(root, "archive", { key: "prop-2026-v2" });
    const refsArch = await writingLibrary(root, "object.references", { targetPluginId: "diagram" });
    assert.equal(refsArch.items.find((r) => r.targetKey === "new-fig")?.sourceArchived, true);
    assert.equal(refsArch.items.find((r) => r.targetKey === "new-fig")?.sourceIsLatest, false);

    await writingLibrary(root, "unarchive", { key: "prop-2026-v2" });
    const refsUnarch = await writingLibrary(root, "object.references", { targetPluginId: "diagram" });
    assert.equal(refsUnarch.items.find((r) => r.targetKey === "new-fig")?.sourceIsLatest, true);
  } finally {
    await fs.rm(root, { recursive: true, force: true });
  }
});
