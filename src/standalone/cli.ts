#!/usr/bin/env node
import { startStandaloneServer } from "./server.js";

const args = process.argv.slice(2);
let root = process.cwd();
let port = 46230;
for (let i = 0; i < args.length; i++) {
  if (args[i] === "--root" && args[i + 1]) root = args[++i]!;
  else if (args[i] === "--port" && args[i + 1]) port = Number(args[++i]!) || 46230;
}

const { url } = await startStandaloneServer({ root, port });
console.log(`DashBear 中文写作独立版已启动：${url}（工作区：${root}）`);
