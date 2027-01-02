#!/usr/bin/env node
import path from "node:path";
import { writingLibrary } from "../application/library.js";
import { WritingGuidance } from "../application/guidance.js";
import { checkWritingRuntime } from "../application/export.js";
import { cliPrefix, hostCommands, hostPrefix } from "./prefix.js";
import { catalog } from "./catalog.js";

function parseArgs(argv: string[]) {
  const positionals: string[] = [];
  const flags: Record<string, string | boolean> = {};
  for (let i = 0; i < argv.length; i++) {
    const tok = argv[i]!;
    if (tok.startsWith("--")) {
      const key = tok.slice(2);
      const next = argv[i + 1];
      if (!next || next.startsWith("--")) {
        flags[key] = true;
      } else {
        flags[key] = next;
        i++;
      }
    } else {
      positionals.push(tok);
    }
  }
  return { positionals, flags };
}

function resolveRoot(flags: Record<string, string | boolean>): string {
  if (typeof flags.root === "string" && flags.root.trim()) return path.resolve(flags.root.trim());
  if (process.env.DASHBEAR_EXPERT_TOPIC_ROOT) return path.resolve(process.env.DASHBEAR_EXPERT_TOPIC_ROOT);
  if (process.env.DASHBEAR_EXPERT_RESIDENT_ROOT) return path.dirname(path.resolve(process.env.DASHBEAR_EXPERT_RESIDENT_ROOT));
  return process.cwd();
}

async function main() {
  const { positionals, flags } = parseArgs(process.argv.slice(2));
  const cmd1 = positionals[0] || "";
  const cmd2 = positionals[1] || "";

  const hosted = cliPrefix === hostPrefix;
  if (flags.help || !cmd1 || cmd1 === "schema") {
    const target = !flags.help && cmd1 === "schema" ? positionals.slice(1).join(" ").trim() : "";
    const matches = target ? catalog.commands.filter((c) => c.command.startsWith(target)) : catalog.commands;
    const commands = hosted ? matches.map((row) => ({ ...row, examples: row.examples.map(hostCommands) })) : matches;
    const result = !flags.help && cmd1 === "schema" ? { commands } : { executable: cliPrefix, commands };
    console.log(JSON.stringify(result, null, 2));
    return;
  }

  if (cmd1 === "doctor") {
    console.log(JSON.stringify({ runtime: await checkWritingRuntime() }, null, 2));
    return;
  }

  if (cmd1 === "guide") {
    const g = new WritingGuidance(hosted ? "embedded" : "standalone", undefined, Boolean(process.env.DASHBEAR_EXPERT_PLUGIN));
    const res = await g.query({
      category: typeof flags.category === "string" ? flags.category : "bootstrap",
      entryId: typeof flags.entry === "string" ? flags.entry : positionals[1],
    });
    console.log(JSON.stringify(res, null, 2));
    return;
  }

  const root = resolveRoot(flags);
  const twoWord = `${cmd1} ${cmd2}`.trim();
  const multiWordCommands = [
    "comment add",
    "comment delete",
    "suggest replace",
    "revision resolve",
    "revision accept",
    "revision reject",
    "template inspect",
    "template diff",
    "variant add",
    "variant list",
    "export clean",
    "export pdf",
  ];
  let action = multiWordCommands.includes(twoWord) ? twoWord : cmd1;
  let decision = flags.decision;
  if (action === "revision accept") {
    action = "revision resolve";
    decision = "accept";
  } else if (action === "revision reject") {
    action = "revision resolve";
    decision = "reject";
  }

  const payload: Record<string, unknown> = {
    key: typeof flags.key === "string" ? flags.key : positionals[multiWordCommands.includes(twoWord) ? 2 : 1],
    title: flags.title,
    docType: flags.type,
    fundingType: flags.funding,
    fundingProfile: flags["funding-profile"],
    fromDoc: flags["from-doc"],
    supersedes: flags.supersedes,
    role: flags.role,
    readOnly: flags["read-only"] === true,
    targetChars: typeof flags["target-chars"] === "string" ? Number(flags["target-chars"]) : undefined,
    note: flags.note,
    file: flags.file,
    from: flags.from,
    to: flags.to,
    spec: flags.spec,
    pdf: flags.pdf,
    enforcePureBw: flags["enforce-pure-bw"] === true,
    enforceZeroTableShading: flags["enforce-zero-table-shading"] === true,
    section: flags.section,
    para: flags.para,
    text: flags.text,
    old: flags.old,
    new: flags.new,
    name: flags.name,
    rationale: flags.rationale,
    baseSha256: flags["base-sha256"],
    author: flags.author,
    revisionId: flags["revision-id"],
    decision,
    commentId: flags["comment-id"],
  };

  const result = await writingLibrary(root, action, payload);
  console.log(JSON.stringify(result, null, 2));
}

main().catch((err) => {
  console.error(JSON.stringify({ error: err instanceof Error ? err.message : String(err) }));
  process.exit(1);
});
