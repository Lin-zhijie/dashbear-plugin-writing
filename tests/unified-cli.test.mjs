import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { createDashBearPlugin } from "../dist/plugin.js";

test("统一入口只切换本插件命令的展示，独立帮助和参数仍可直接使用", async (t) => {
  const home = await mkdtemp(path.join(tmpdir(), "writing-cli-"));
  t.after(() => rm(home, { recursive: true, force: true }));
  const prefix = "dashbear plugin writing";
  const run = (value, ...args) => JSON.parse(execFileSync(
    process.execPath, ["dist/cli/main.js", ...args, "--json"],
    {
      encoding: "utf8", windowsHide: true,
      env: {
        ...process.env, DASHBEAR_HOME: home, DASHBEAR_CLI_PREFIX: value,
        DASHBEAR_WRITING_GUIDANCE_OVERRIDES_PATH: path.join(home, "overrides.json"),
      },
    },
  ));
  const hosted = run(prefix, "--help").commands;
  const original = run(undefined, "--help").commands;
  const forged = run(prefix + " && extra", "--help").commands;
  assert.deepEqual(forged, original);
  assert.deepEqual(hosted, original.map((row) => ({
    ...row, examples: row.examples.map((s) => s.replace(/^dashbear-writing /, prefix + " ")),
  })));
  const guide = run(prefix, "guide");
  assert.equal(guide.cli.help, prefix + " --help --json");
  assert.deepEqual(guide.cli.commands, hosted.map((row) => row.command));
  assert.doesNotMatch(JSON.stringify(guide), /dashbear-writing\s|DASHBEAR_EXPERT_CLI/);
  const topic = run(prefix, "guide", "--entry", "ooxml-safe-editing");
  assert.ok(topic.entry.content.includes(prefix + " "));
  assert.doesNotMatch(topic.entry.content, /dashbear-writing\s/);
  const schema = run(prefix, "schema", "suggest", "replace");
  assert.ok(schema.commands[0].examples[0].startsWith(prefix + " suggest replace "));
  const plugin = createDashBearPlugin({ overridePath: path.join(home, "overrides.json") });
  for (const expert of [false, true]) {
    let execute;
    const server = { registerTool(name, spec, handler) {
      assert.equal(name, "writing_get_guidance");
      execute = handler;
    } };
    if (expert) plugin.registerExpertTools(server, { workspaceRoot: home });
    else plugin.registerMcpTools(server, { mode: "embedded" }, {});
    const { structuredContent: boot } = await execute({ category: "bootstrap" });
    assert.equal(boot.cli.expert, expert);
    assert.equal(boot.cli.help, guide.cli.help);
    assert.match(boot.cli.hint, /dashbear tool writing_get_guidance -.*标准输入/);
    assert.deepEqual(boot.cli.commands, guide.cli.commands);
  }
  const standalone = run(undefined, "guide");
  assert.equal(standalone.cli.help, "dashbear-writing --help --json");
  assert.doesNotMatch(JSON.stringify(standalone), /writing_get_guidance|research_get_topic|dashbear tool/);
});
