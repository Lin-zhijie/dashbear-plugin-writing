type ConnectSideRail = (width: unknown, send?: (width: number) => void) => void;
const PROTOCOL = "dashbear-plugin-bridge/v1";

export interface ArtifactAssetSnapshot {
  uri: string;
  pluginId: string;
  pluginName?: string;
  kind: string;
  key: string;
  title: string;
  revisionSha256: string;
  updatedAt?: string;
  workspaceDir?: string;
  readmePath?: string;
  embed?: {
    mime: string;
    relativePath: string;
    widthPx?: number;
    heightPx?: number;
    stale?: boolean;
    bytesBase64?: string;
    bytesSha256?: string;
  };
  citation?: {
    formattedGb7714?: string;
    authors?: string[];
    year?: string | number;
    venue?: string;
    doi?: string;
    pdfPath?: string;
    summary?: string;
  };
}

export interface PluginObjectSummary {
  id?: string;
  pluginId: string;
  pluginName?: string;
  kind: string;
  key: string;
  title: string;
  relativeDir: string;
  readmePath: string;
  readmeExists: boolean;
  updatedAt?: string;
  recentSummary?: string;
}

export interface WritingBridge {
  mode: "embedded" | "standalone";
  invoke<T = unknown>(action: string, payload?: unknown): Promise<T>;
  readText(relativePath: string): Promise<{ exists: boolean; content: string }>;
  openInOs(relativePath: string): Promise<void>;
  toast(message: string, level?: "info" | "success" | "error"): void;
  reportPageContext(payload: Record<string, unknown> | null): void;
  reportDocumentSelection(payload: { x: number; y: number; top?: number; right?: number } | null): void;
  ackOpenObject(payload: { requestId: string; ok: boolean; key?: string; error?: string }): void;
  onEvent(listener: (event: string, payload: unknown) => void): () => void;
  host?: {
    openFile(relativePath: string): Promise<void>;
    openPluginLink(uri: string, options?: { returnTo?: { label: string; uri: string } }): Promise<void>;
    resolvePluginObject(uri: string, options?: { includeEmbedBytes?: boolean }): Promise<ArtifactAssetSnapshot | null>;
    listPluginObjects(options?: { pluginId?: string; query?: string; limit?: number }): Promise<PluginObjectSummary[]>;
  };
}

function createEmbeddedBridge(instanceId: string, connectSideRail: ConnectSideRail): WritingBridge {
  let seq = 0;
  let initialized = false;
  let lastPosition: Record<string, unknown> | null = null;
  const pending = new Map<string, { resolve: (v: unknown) => void; reject: (e: Error) => void }>();
  const listeners = new Set<(event: string, payload: unknown) => void>();

  const post = (msg: Record<string, unknown>) => {
    window.parent.postMessage({ protocol: PROTOCOL, instanceId, ...msg }, "*");
  };

  window.addEventListener("message", (ev) => {
    const data = ev.data;
    if (ev.source !== window.parent || !data || data.protocol !== PROTOCOL || data.instanceId !== instanceId) return;
    // The host resets its position at ready. Replay only the latest view after the handshake.
    if (data.type === "init") {
      initialized = true;
      connectSideRail(data.payload?.sideRailWidth, (width) =>
        post({ type: "event", event: "side-rail-width", payload: { width } }),
      );
      if (lastPosition) post({ type: "event", event: "page-context", payload: lastPosition });
      listeners.forEach((fn) => fn("init", data.payload));
      return;
    }
    if (data.type === "res" && typeof data.reqId === "string") {
      const task = pending.get(data.reqId);
      pending.delete(data.reqId);
      if (!task) return;
      if (data.ok) task.resolve(data.result);
      else task.reject(new Error(data.error?.message || "宿主调用失败"));
      return;
    }
    if (data.type === "event" && typeof data.event === "string") {
      if (initialized && data.event === "side-rail-width") connectSideRail(data.payload?.width);
      listeners.forEach((fn) => fn(data.event, data.payload));
    }
  });

  const request = <T,>(method: string, params?: unknown): Promise<T> =>
    new Promise<T>((resolve, reject) => {
      const reqId = `w-${++seq}`;
      pending.set(reqId, { resolve: resolve as (v: unknown) => void, reject });
      post({ type: "req", reqId, method, params });
    });

  // Notify host that iframe is ready
  setTimeout(() => post({ type: "ready" }), 0);

  return {
    mode: "embedded",
    invoke: <T = unknown,>(action: string, payload?: unknown) => request<T>("invoke", { action, payload }),
    readText: (relativePath) => request("fs.readText", { relativePath }),
    openInOs: (relativePath) => request("fs.openInOs", { relativePath }).then(() => undefined),
    toast: (message, level = "info") => {
      void request("ui.toast", { message, level }).catch(() => {});
    },
    reportPageContext(payload) {
      lastPosition = payload;
      if (initialized) post({ type: "event", event: "page-context", payload });
    },
    reportDocumentSelection: (payload) => post({ type: "event", event: "document-selection", payload }),
    ackOpenObject: (payload) => post({ type: "event", event: "open-object-result", payload }),
    onEvent: (listener) => {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    host: {
      openFile: (relativePath) => request("host.openFile", { relativePath }).then(() => undefined),
      openPluginLink: (uri, options) =>
        request("host.openPluginLink", { uri, ...(options?.returnTo ? { returnTo: options.returnTo } : {}) }).then(
          () => undefined,
        ),
      resolvePluginObject: (uri, options) =>
        request<ArtifactAssetSnapshot | null>("host.resolvePluginObject", {
          uri,
          includeEmbedBytes: Boolean(options?.includeEmbedBytes),
        }),
      listPluginObjects: (options) => request<PluginObjectSummary[]>("host.listPluginObjects", options || {}),
    },
  };
}

function createStandaloneBridge(): WritingBridge {
  const listeners = new Set<(event: string, payload: unknown) => void>();
  return {
    mode: "standalone",
    async invoke<T = unknown>(action: string, payload?: unknown): Promise<T> {
      const res = await fetch("/api/bridge", {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ action, payload }),
      });
      const data = await res.json();
      if (!res.ok || !data.ok) throw new Error(data.error || "请求失败");
      return data.result as T;
    },
    async readText(relativePath: string) {
      const res = await fetch("/api/fs/read", {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ relativePath }),
      });
      return res.json();
    },
    async openInOs() {
      // Standalone web mode cannot invoke Electron shell directly
    },
    toast() {},
    reportPageContext() {},
    reportDocumentSelection() {},
    ackOpenObject() {},
    onEvent(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
  };
}

let cached: WritingBridge | null = null;
export function getBridge(connectSideRail: ConnectSideRail): WritingBridge {
  if (cached) return cached;
  const params = new URLSearchParams(window.location.search);
  const mode = params.get("mode");
  const instanceId = params.get("instanceId");
  cached = mode === "embedded" && instanceId ? createEmbeddedBridge(instanceId, connectSideRail) : createStandaloneBridge();
  return cached;
}

export function writingLocation(input: {
  doc: { record: { key: string; title: string }; docxPath: string } | null;
  home: "drafts" | "templates" | "archived";
  rail: "outline" | "assets" | "review" | "dossier" | null;
  modal: "create" | "diagram" | "literature" | "comment" | null;
  page?: number;
  commentPara?: string;
  dirty: boolean;
}) {
  const { doc, home, rail, modal, page, dirty } = input;
  if (modal === "create") return { key: "writing:view:create", title: "新建文稿" };
  if (!doc) return {
    key: `writing:view:${home}`,
    title: { drafts: "文稿列表", templates: "模板列表", archived: "已归档文稿" }[home],
  };
  const { key, title } = doc.record;
  const path = doc.docxPath;
  const paragraph = /^p_(\d+)$/.exec(input.commentPara ?? "");
  const anchor = modal === "comment" && paragraph && Number(paragraph[1]) > 0
    ? `第 ${Number(paragraph[1])} 段`
    : page && page > 0 && Number.isSafeInteger(page) ? `第 ${page} 页` : "";
  const panel = modal ? { comment: "添加批注", diagram: "插入图示", literature: "插入文献" }[modal]
    : rail ? { outline: "大纲", assets: "图文来源", review: "审校", dossier: "文稿档案" }[rail] : "";
  return {
    key, title: /(:\/\/|www\.|@|\\|[\x00-\x1f])/i.test(title) ? "文稿" : title.slice(0, 160),
    ...(path === `writing/docs/${key}/document.docx` && !/[\\/:]|^\.\.?$/.test(key) ? { path } : {}),
    dirty, location: [anchor, panel].filter(Boolean).join(" · ") || "文稿编辑",
  };
}
