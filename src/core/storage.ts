import fs from "node:fs/promises";
import path from "node:path";
import { createHash, randomUUID } from "node:crypto";
import { setTimeout as delay } from "node:timers/promises";

export const hashText = (value: string) =>
  createHash("sha256").update(value, "utf8").digest("hex");

export const hashBytes = (value: Uint8Array | Buffer) =>
  createHash("sha256").update(value).digest("hex");

export const json = (value: unknown) => JSON.stringify(value, null, 2) + "\n";

const missing = (e: unknown) => (e as NodeJS.ErrnoException)?.code === "ENOENT";

export function segment(s: string) {
  if (
    !/^[\p{L}\p{N}_-][\p{L}\p{N}_.-]{0,119}$/u.test(s) ||
    /[.]$/.test(s) ||
    /^(?:con|prn|aux|nul|com\d|lpt\d)(?:\.|$)/i.test(s)
  ) {
    throw Error("无效目录或文件名 " + s);
  }
  return s;
}

export async function within(root: string, ...parts: string[]) {
  let cur = path.resolve(root);
  for (const name of parts) {
    if (!name || name === "." || name === ".." || /[\\/:]/.test(name)) {
      throw Error("路径越界");
    }
    cur = path.join(cur, name);
    const st = await fs.lstat(cur).catch((e) => {
      if (!missing(e)) throw e;
    });
    if (st?.isSymbolicLink()) throw Error("拒绝符号链接 " + cur);
  }
  return cur;
}

export async function readText(file: string): Promise<string | null> {
  try {
    return await fs.readFile(file, "utf8");
  } catch (e) {
    if (missing(e)) return null;
    throw e;
  }
}

export async function readBytes(file: string): Promise<Buffer | null> {
  try {
    return await fs.readFile(file);
  } catch (e) {
    if (missing(e)) return null;
    throw e;
  }
}

export async function existsFile(file: string): Promise<boolean> {
  const st = await fs.lstat(file).catch(() => null);
  return Boolean(st && st.isFile() && !st.isSymbolicLink());
}

export async function existsDir(dir: string): Promise<boolean> {
  const st = await fs.lstat(dir).catch(() => null);
  return Boolean(st && st.isDirectory() && !st.isSymbolicLink());
}

export async function atomic(
  file: string,
  content: string | Buffer | Uint8Array,
  before: string | Buffer | null,
) {
  const tmp = file + "." + randomUUID() + ".tmp";
  await fs.mkdir(path.dirname(file), { recursive: true });
  const handle = await fs.open(tmp, "wx");
  try {
    try {
      await handle.writeFile(content);
    } finally {
      await handle.close();
    }
    if (before === null) {
      await fs.link(tmp, file);
    } else {
      if (typeof before === "string") {
        if ((await readText(file)) !== before) throw Error("文件已变化，请刷新 " + file);
      } else {
        const cur = await readBytes(file);
        if (!cur || !cur.equals(before)) throw Error("文件已变化，请刷新 " + file);
      }
      await fs.rename(tmp, file);
    }
  } finally {
    await fs.rm(tmp, { force: true });
  }
}

export async function atomicOverwrite(file: string, content: string | Buffer | Uint8Array) {
  const tmp = file + "." + randomUUID() + ".tmp";
  await fs.mkdir(path.dirname(file), { recursive: true });
  const handle = await fs.open(tmp, "wx");
  try {
    try {
      await handle.writeFile(content);
    } finally {
      await handle.close();
    }
    await fs.rename(tmp, file);
  } finally {
    await fs.rm(tmp, { force: true });
  }
}

export async function locked<T>(file: string, fn: () => Promise<T>): Promise<T> {
  await fs.mkdir(path.dirname(file), { recursive: true });
  for (let i = 0; i < 150; i++) {
    try {
      await fs.writeFile(file, json({ pid: process.pid, time: Date.now() }), { flag: "wx" });
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code !== "EEXIST") throw e;
      await delay(60);
      continue;
    }
    try {
      return await fn();
    } finally {
      await fs.unlink(file).catch(() => {});
    }
  }
  throw Error("写锁繁忙，请核对进程与残留锁 " + file);
}
