/**
 * 写作台文稿版本演进链（supersedes）计算与存量多版本聚类检测。
 * 与绘图台保持同一套跨插件版本链模型，零副作用纯函数。
 */

export interface DocLineageInput {
  key: string;
  title: string;
  updatedAt: string;
  supersedes?: string;
  archived?: boolean;
  role?: "draft" | "template";
}

export interface DocLineageInfo {
  supersededBy: string[];
  lineage: string[];
  lineageRoot: string;
  versionIndex: number;
  versionTotal: number;
  isLatest: boolean;
}

export interface SuggestedDocLineage {
  baseKey: string;
  label: string;
  keys: string[];
  titles: string[];
}

export function assertNoDocLineageCycle(
  key: string,
  target: string | undefined,
  supersedesMap: Map<string, string | undefined>,
): void {
  if (!target) return;
  if (target === key) {
    throw Error("文稿不能将自己设为前置版本：" + key);
  }
  const visited = new Set<string>([key]);
  let cursor: string | undefined = target;
  while (cursor) {
    if (visited.has(cursor)) {
      throw Error("文稿版本演进链不能形成循环引用：" + key + " → " + target);
    }
    visited.add(cursor);
    cursor = supersedesMap.get(cursor);
  }
}

export function computeDocLineageGraph(
  items: readonly DocLineageInput[],
): Map<string, DocLineageInfo> {
  const byKey = new Map(items.map((it) => [it.key, it]));
  const children = new Map<string, string[]>();

  for (const it of items) {
    if (it.supersedes && it.supersedes !== it.key && byKey.has(it.supersedes)) {
      const list = children.get(it.supersedes) ?? [];
      list.push(it.key);
      children.set(it.supersedes, list);
    }
  }
  for (const [, list] of children) {
    list.sort((a, b) =>
      (byKey.get(b)?.updatedAt ?? "").localeCompare(byKey.get(a)?.updatedAt ?? ""),
    );
  }

  const result = new Map<string, DocLineageInfo>();
  for (const it of items) {
    const ancestors: string[] = [];
    const seenBack = new Set<string>([it.key]);
    let cur = it.supersedes;
    while (cur && byKey.has(cur) && !seenBack.has(cur)) {
      seenBack.add(cur);
      ancestors.unshift(cur);
      cur = byKey.get(cur)?.supersedes;
    }

    const descendants: string[] = [];
    const seenFwd = new Set<string>([...ancestors, it.key]);
    let fwd = it.key;
    while (true) {
      const nexts = (children.get(fwd) ?? []).filter((k) => !seenFwd.has(k));
      if (!nexts.length) break;
      const pick = nexts[0]!;
      seenFwd.add(pick);
      descendants.push(pick);
      fwd = pick;
    }

    const lineage = [...ancestors, it.key, ...descendants];
    const directChildren = children.get(it.key) ?? [];
    result.set(it.key, {
      supersededBy: directChildren,
      lineage,
      lineageRoot: lineage[0] ?? it.key,
      versionIndex: ancestors.length + 1,
      versionTotal: lineage.length,
      isLatest: directChildren.length === 0,
    });
  }

  return result;
}

function parseDocVersionSuffix(key: string): { baseKey: string; rank: number } {
  const m = /^(.+?)[-_](?:v|r|round|rev|draft)(\d+)$/i.exec(key);
  if (m) {
    return { baseKey: m[1]!, rank: Number(m[2]) };
  }
  return { baseKey: key, rank: 1 };
}

function cleanBaseTitle(title: string): string {
  return title
    .replace(/[（(][^（）()]*?(?:第[一二三四五六七八九十\d]+轮|v\d+|精修|实物图版|新模板|前两部分)[^（）()]*?[）)]\s*$/i, "")
    .trim() || title;
}

/**
 * 自动识别尚未串联 `supersedes` 的同源多版本在写文稿（如 proposal-2026 / -v2 / -v3 / -v4），
 * 排除参考模板与已归档文稿，供写作台主页「一键整理版本链」。
 */
export function detectSuggestedDocLineages(
  items: readonly DocLineageInput[],
): SuggestedDocLineage[] {
  const candidates = items.filter((it) => !it.archived && it.role !== "template");
  const buckets = new Map<string, DocLineageInput[]>();

  for (const it of candidates) {
    const { baseKey } = parseDocVersionSuffix(it.key);
    const list = buckets.get(baseKey) ?? [];
    list.push(it);
    buckets.set(baseKey, list);
  }

  const clusters: SuggestedDocLineage[] = [];
  for (const [baseKey, members] of buckets) {
    if (members.length < 2) continue;
    const sorted = [...members].sort((a, b) => {
      const ra = parseDocVersionSuffix(a.key).rank;
      const rb = parseDocVersionSuffix(b.key).rank;
      if (ra !== rb) return ra - rb;
      return a.updatedAt.localeCompare(b.updatedAt);
    });
    let alreadyLinked = true;
    for (let i = 1; i < sorted.length; i++) {
      if (sorted[i]!.supersedes !== sorted[i - 1]!.key) {
        alreadyLinked = false;
        break;
      }
    }
    if (alreadyLinked) continue;
    const latest = sorted[sorted.length - 1]!;
    clusters.push({
      baseKey,
      label: cleanBaseTitle(latest.title),
      keys: sorted.map((m) => m.key),
      titles: sorted.map((m) => m.title),
    });
  }

  clusters.sort((a, b) => a.baseKey.localeCompare(b.baseKey, "zh-CN", { numeric: true }));
  return clusters;
}
