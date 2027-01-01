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

export function keyFromWorkspacePath(rawPath?: string, workspace = true): string | undefined {
  if (!rawPath) return undefined;
  const path = rawPath.replaceAll("\\", "/").replace(/\/$/, "");
  const parts = path.split("/");
  if (parts[0] !== "writing" || parts[1] !== "docs" || !parts[2] ||
    parts.some(part => !part || part === "." || part === ".." || /[:\x00-\x1f]/.test(part))) return undefined;
  if (!workspace && parts.length > 3 && (parts.length !== 4 || parts[3] !== "document.docx")) return undefined;
  return segment(parts[2]);
}

// The host may supply a key, a relative path, or both. Always verify both when present.
export function documentKey(input: Record<string, unknown>, { workspace = false } = {}): string {
  if (input.kind !== undefined && input.kind !== "document") throw Error("无法识别文稿类型");
  if (input.page !== undefined || input.anchor !== undefined) throw Error("文稿链接仅支持定位到整份文稿");
  if (input.key !== undefined && typeof input.key !== "string") throw Error("文稿标识无效");
  const key = typeof input.key === "string" ? input.key.trim() : "";
  const fromPath = typeof input.path === "string" ? keyFromWorkspacePath(input.path, workspace) : undefined;
  if (input.path !== undefined && (!fromPath || (key && key !== fromPath))) throw Error("文稿路径无效或与标识不一致");
  if (!key && !fromPath) throw Error("缺少文稿 key 或 path");
  return segment(key || fromPath!);
}
