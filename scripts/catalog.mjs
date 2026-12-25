import fs from "node:fs/promises";
import path from "node:path";
import { pathToFileURL } from "node:url";

const mod = await import(pathToFileURL(path.resolve("dist/cli/catalog.js")).href);
const out = path.resolve("dist/cli/catalog.json");
await fs.mkdir(path.dirname(out), { recursive: true });
await fs.writeFile(out, JSON.stringify(mod.catalog, null, 2) + "\n", "utf8");
console.log("catalog.json generated:", mod.catalog.commands.length, "commands");
