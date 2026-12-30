import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import os from "node:os";
import { createDashBearPlugin } from "../dist/plugin.js";
import { startStandaloneServer } from "../dist/standalone/server.js";

async function fixture(t) {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), "writing-inspect-"));
  t.after(() => fs.rm(root, { recursive: true, force: true }));
  const scope = { workspaceRoot: root, scopeId: "test" };
  const call = (action, args = {}, mode = "embedded") =>
    createDashBearPlugin({ mode }).handleBridgeAction(scope, action, args);
  const key = "hidden-draft";
  await call("writing.create", { key, title: "PrivateTitle" });
  const dir = path.join(root, "writing", "docs", key);
  const index = path.join(root, "writing", "README.md");
  const content = await fs.readFile(index);
  await fs.unlink(index);
  return { root, dir, index, content, key, call };
}

test("missing generated index is repaired exclusively, without changing a single manuscript", async (t) => {
  const { root, dir, call, index, content } = await fixture(t);
  const { backgroundIssues } = await call("writing.list");
  assert.deepEqual(await call("background.inspect"), { backgroundIssues });
  assert.equal(backgroundIssues.length, 1);
  const [issue] = backgroundIssues;
  assert.equal(issue.code, "writing.index-missing");
  assert.equal(issue.mode, "auto");
  assert.doesNotMatch(JSON.stringify(issue), /PrivateTitle|hidden-draft|writing-inspect-/);
  const ids = [issue.id];
  await assert.rejects(call("background.repair", { ids }, "standalone"));
  await assert.rejects(call("background.repair", { ids, file: index }));
  assert.equal((await call("writing.list", {}, "standalone")).backgroundIssues, undefined);
  const { server } = await startStandaloneServer({ root, port: 0 });
  try {
    const response = await fetch(`http://127.0.0.1:${server.address().port}/api/bridge`, {
      method: "POST",
      body: JSON.stringify({ action: "background.repair", payload: { ids } }),
    });
    assert.equal((await response.json()).ok, false);
    await assert.rejects(fs.stat(index), { code: "ENOENT" });
  } finally {
    server.close();
  }
  const other = await fixture(t);
  await fs.cp(path.join(root, "writing"), path.join(other.root, "writing"), { recursive: true });
  assert.equal((await other.call("background.repair", { ids })).backgroundIssues.length, 1);
  const snapshot = () => Promise.all(["README.md", "record.json", "document.docx"].map((f) => fs.readFile(path.join(dir, f))));
  const before = await snapshot();
  const repair = () => call("background.repair", { ids });
  assert.deepEqual(await Promise.all([repair(), repair()]), [{ backgroundIssues: [] }, { backgroundIssues: [] }]);
  assert.deepEqual(await call("background.inspect"), { backgroundIssues: [] });
  assert.deepEqual(await snapshot(), before);
  assert.deepEqual(await fs.readFile(index), content);
});

test("check reassesses all documents, old selections and externally changed files are protected", async (t) => {
  const { call, dir, key, index } = await fixture(t);
  const [first] = (await call("background.inspect")).backgroundIssues;
  const record = path.join(dir, "record.json");
  const meta = JSON.parse(await fs.readFile(record, "utf8"));
  await fs.writeFile(record, JSON.stringify({ ...meta, title: "Revised" }));
  const [current] = (await call("background.repair", { ids: [first.id] })).backgroundIssues;
  assert.equal(current.key, first.key);
  assert.notEqual(current.id, first.id);
  await fs.writeFile(record, JSON.stringify({ ...meta, title: "Revised", readOnly: true }));
  const [protectedIssue] = (await call("background.repair", { ids: [current.id] })).backgroundIssues;
  assert.equal(protectedIssue.mode, "observe");
  await assert.rejects(fs.stat(index), { code: "ENOENT" });
  await fs.writeFile(index, "Handmade");
  await call("background.repair", { ids: [first.id, current.id, protectedIssue.id] });
  assert.equal(await fs.readFile(index, "utf8"), "Handmade");
  await call("writing.create", { key: "second", title: "PrivateTitle" });
  const doc = path.join(dir, "document.docx");
  await fs.writeFile(doc, "Edited externally");
  const { backgroundIssues } = await call("writing.check", { key: "second" });
  assert.equal(backgroundIssues[0].code, "writing.external");
  assert.deepEqual(await call("background.repair", { ids: [backgroundIssues[0].id] }), { backgroundIssues });
  assert.equal(await fs.readFile(doc, "utf8"), "Edited externally");
  await fs.unlink(doc);
  assert.equal((await call("background.inspect")).backgroundIssues[0].code, "writing.source");
});

test("index repair refuses a junction introduced after inspection", async (t) => {
  const { call, dir, index } = await fixture(t);
  const [candidate] = (await call("background.inspect")).backgroundIssues;
  await fs.symlink(dir, index, process.platform === "win32" ? "junction" : "dir");
  const result = await call("background.repair", { ids: [candidate.id] });
  assert.equal(result.backgroundIssues[0].code, "writing.index-unsafe");
  assert.ok((await fs.lstat(index)).isSymbolicLink());
});
