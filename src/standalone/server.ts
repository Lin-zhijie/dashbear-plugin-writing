import http from "node:http";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createDashBearPlugin } from "../plugin.js";
import { within } from "../core/storage.js";

const distUi = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../dist-ui");

const MIME: Record<string, string> = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".wasm": "application/wasm",
  ".json": "application/json; charset=utf-8",
};

async function readBody(req: http.IncomingMessage): Promise<string> {
  const chunks: Buffer[] = [];
  let total = 0;
  for await (const chunk of req) {
    const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
    total += buf.length;
    if (total > 24 * 1024 * 1024) throw Error("请求体超出 24 MiB 限制");
    chunks.push(buf);
  }
  return Buffer.concat(chunks).toString("utf8");
}

export function startStandaloneServer(options: { root: string; port?: number }) {
  let workspaceRoot = path.resolve(options.root);
  const plugin = createDashBearPlugin({ mode: "standalone" });

  const server = http.createServer(async (req, res) => {
    try {
      const url = new URL(req.url || "/", "http://127.0.0.1");
      if (url.pathname === "/health") {
        res.writeHead(200, { "content-type": "application/json; charset=utf-8" });
        res.end(JSON.stringify({ ok: true, plugin: "writing", workspaceRoot }));
        return;
      }
      if (url.pathname === "/api/workspace" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)) || "{}");
        if (typeof body.workspaceRoot === "string" && body.workspaceRoot.trim()) {
          workspaceRoot = path.resolve(body.workspaceRoot.trim());
        }
        res.writeHead(200, { "content-type": "application/json; charset=utf-8" });
        res.end(JSON.stringify({ ok: true, workspaceRoot }));
        return;
      }
      if (url.pathname === "/api/bridge" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)) || "{}");
        const scope = { scopeId: "standalone", workspaceRoot, displayName: path.basename(workspaceRoot) };
        const result = await plugin.handleBridgeAction(scope, String(body.action || ""), body.payload);
        res.writeHead(200, { "content-type": "application/json; charset=utf-8" });
        res.end(JSON.stringify({ ok: true, result }));
        return;
      }
      if (url.pathname === "/api/fs/read" && req.method === "POST") {
        const body = JSON.parse((await readBody(req)) || "{}");
        const parts = String(body.relativePath || "").replaceAll("\\", "/").split("/").filter(Boolean);
        const target = await within(workspaceRoot, ...parts);
        try {
          const content = await fs.readFile(target, "utf8");
          res.writeHead(200, { "content-type": "application/json; charset=utf-8" });
          res.end(JSON.stringify({ exists: true, content, relativePath: body.relativePath }));
        } catch {
          res.writeHead(200, { "content-type": "application/json; charset=utf-8" });
          res.end(JSON.stringify({ exists: false, content: "", relativePath: body.relativePath }));
        }
        return;
      }
      const rel = url.pathname === "/" ? "index.html" : url.pathname.replace(/^\/+/, "");
      const filePath = path.resolve(distUi, rel);
      if (!filePath.startsWith(distUi)) {
        res.writeHead(403);
        res.end("Forbidden");
        return;
      }
      const buf = await fs.readFile(filePath);
      const ext = path.extname(filePath).toLowerCase();
      res.writeHead(200, { "content-type": MIME[ext] || "application/octet-stream" });
      res.end(buf);
    } catch (err) {
      res.writeHead(500, { "content-type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ ok: false, error: err instanceof Error ? err.message : String(err) }));
    }
  });

  const port = options.port ?? 46230;
  return new Promise<{ server: http.Server; url: string }>((resolve, reject) => {
    server.once("error", reject);
    server.listen(port, "127.0.0.1", () => {
      resolve({ server, url: `http://127.0.0.1:${port}/` });
    });
  });
}
