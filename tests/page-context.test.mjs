import test from "node:test";
import assert from "node:assert/strict";
import { writingLocation } from "../src/ui/bridge.ts";

test("Word reports the active view, page or comment paragraph, never draft or asset content", () => {
  const doc = {
    record: { key: "p1", title: "讲稿", assetLinks: [{ uri: "https://private" }] },
    docxPath: "writing/docs/p1/document.docx", docxBase64: "private",
  };
  const base = { doc, home: "templates", rail: "assets", page: 7, modal: null, dirty: true };
  assert.deepEqual(writingLocation(base), {
    key: "p1", title: "讲稿", path: doc.docxPath, location: "第 7 页 · 图文来源", dirty: true,
  });
  assert.equal(writingLocation({ ...base, page: 8, rail: null }).location, "第 8 页");
  assert.equal(writingLocation({ ...base, modal: "comment", commentPara: "p_0003" }).location, "第 3 段 · 添加批注");
  assert.equal(writingLocation({ ...base, doc: null }).title, "模板列表");
  assert.equal(writingLocation({ ...base, modal: "create", title: "private" }).title, "新建文稿");
  assert.equal(writingLocation({ ...base, doc: { ...doc, docxPath: "C:/private" } }).path, undefined);
});

test("the first visible location survives the host ready reset and rejects foreign frames", async t => {
  const messages = [];
  const parent = { postMessage(msg) { messages.push(msg); } };
  let receive;
  globalThis.window = {
    parent, location: { search: "?mode=embedded&instanceId=test" },
    addEventListener(_, fn) { receive = fn; },
  };
  t.after(() => { delete globalThis.window; });
  const { getBridge } = await import("../src/ui/bridge.ts");
  const widths = [];
  let publish;
  const bridge = getBridge((width, send) => {
    widths.push(width);
    if (send) publish = send;
  });
  bridge.reportPageContext({ key: "drafts", title: "文稿列表" });
  bridge.reportPageContext({ key: "templates", title: "模板列表" });
  await new Promise(resolve => setTimeout(resolve, 5));
  assert.equal(messages.length, 1);
  const data = { ...messages[0], type: "init", payload: { sideRailWidth: 360 } };
  receive({ data, source: {} });
  assert.equal(messages.length, 1);
  receive({ data, source: parent });
  assert.equal(messages[1].payload.title, "模板列表");
  bridge.reportPageContext({ key: "doc", title: "讲稿", location: "第 7 页" });
  assert.equal(messages[2].payload.location, "第 7 页");
  const resize = { ...data, type: "event", event: "side-rail-width", payload: { width: 380 } };
  receive({ data: resize, source: {} });
  receive({ data: resize, source: parent });
  assert.deepEqual(widths, [360, 380]);
  publish(400);
  assert.equal(messages[3].event, "side-rail-width");
  assert.deepEqual(messages[3].payload, { width: 400 });
});
