import { SideRailHandle, connectSideRail } from "@dashbear/ui-tokens/side-rail";
import { documentKey } from "../core/document-link.js";
import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { DocxEditor } from "@docx-editor.dev/react";
import "@docx-editor.dev/react/styles.css";
import type { DocumentChange, Editor } from "@docx-editor.dev/core/contracts/editor";
import zhCN from "@docx-editor.dev/i18n/zh-CN";
import {
  Archive,
  ArchiveRestore,
  ArrowLeft,
  BookOpen,
  Check,
  ChevronDown,
  ChevronUp,
  Copy,
  ExternalLink,
  FilePlus2,
  FileText,
  FolderOpen,
  History,
  Image as ImageIcon,
  Layers,
  Lock,
  MessageSquare,
  Minus,
  PanelRight,
  PenLine,
  Plus,
  RefreshCw,
  Save,
  Search,
  ShieldCheck,
  Sparkles,
  Upload,
  X,
} from "lucide-react";
import {
  getBridge,
  writingLocation,
  type ArtifactAssetSnapshot,
  type PluginObjectSummary,
} from "./bridge.js";

const EMPTY_FONTS = [] as const;

type SuggestedDocLineage = {
  baseKey: string;
  label: string;
  keys: string[];
  titles: string[];
};

type DocSummary = {
  key: string;
  title: string;
  docType: "proposal" | "thesis" | "paper" | "report";
  fundingType?: string;
  fundingProfile?: string;
  role?: "draft" | "template";
  readOnly?: boolean;
  sourceTemplateKey?: string;
  supersedes?: string;
  archived?: boolean;
  archivedAt?: string;
  supersededBy?: string[];
  lineage?: string[];
  lineageRoot?: string;
  versionIndex?: number;
  versionTotal?: number;
  isLatest?: boolean;
  targetChars?: number;
  note?: string;
  editedBy?: "human" | "ai";
  contentSha256: string;
  externalChanged?: boolean;
  assetLinkCount: number;
  updatedAt: string;
  relativeDir: string;
  docxPath?: string;
  docxBytes?: number;
  hasCleanDocx?: boolean;
  cleanDocxPath?: string;
  hasPdf?: boolean;
  pdfPath?: string;
  pdfPageCount?: number;
  pdfExportedAt?: string;
  readmePath: string;
  readmeExists: boolean;
  stats?: {
    totalChars?: number;
    chineseChars?: number;
    figureCount?: number;
    revisionCount?: number;
    commentCount?: number;
  };
};

const DOC_TYPE_LABELS: Record<DocSummary["docType"], string> = {
  proposal: "基金申请书",
  paper: "期刊论文",
  thesis: "学位论文",
  report: "研究报告",
};

function formatBytesShort(n?: number): string {
  if (!n || n <= 0) return "";
  if (n >= 1024 * 1024) return `${(n / (1024 * 1024)).toFixed(1)} MB`;
  if (n >= 1024) return `${Math.round(n / 1024)} KB`;
  return `${n} B`;
}

function formatShortTime(iso: string): string {
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return "";
  return d.toLocaleString("zh-CN", { month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit" });
}

type AssetLink = {
  uri: string;
  pluginId: string;
  kind: string;
  key: string;
  title: string;
  role: "figure" | "citation" | "reference";
  embeddedSha256?: string;
  sourceRevisionSha256?: string;
  label?: string;
  caption?: string;
  workspaceDir?: string;
  formattedGb7714?: string;
  syncMode: "auto" | "manual";
  syncedAt: string;
};

type LoadedDoc = {
  record: {
    key: string;
    title: string;
    docType: "proposal" | "thesis" | "paper" | "report";
    fundingType?: string;
    fundingProfile?: string;
    role?: "draft" | "template";
    readOnly?: boolean;
    sourceTemplateKey?: string;
    targetChars?: number;
    note?: string;
    contentSha256: string;
    pdfPageCount?: number;
    pdfExportedAt?: string;
    assetLinks: AssetLink[];
    updatedAt: string;
  };
  actualSha256: string;
  externalChanged: boolean;
  workspaceDir: string;
  docxPath: string;
  readmePath: string;
  readmeExists: boolean;
  files: { sources: string[]; reviews: string[]; variants: string[]; exports: string[] };
  inspection: {
    paragraphs: Array<{ id: string; index: number; headingLevel?: number; text: string; charCount: number }>;
    outline: Array<{ paragraphId: string; index: number; level: number; title: string; charCount: number }>;
    revisions: Array<{ id: string; kind: "ins" | "del"; author: string; date: string; text: string; paragraphId: string }>;
    comments: Array<{ id: string; author: string; date: string; text: string; paragraphId?: string }>;
    stats: {
      totalChars: number;
      chineseChars: number;
      paragraphCount: number;
      headingCount: number;
      revisionCount: number;
      commentCount: number;
      figureCount: number;
    };
  };
  docxBase64: string;
};

function base64ToBytes(b64: string): Uint8Array {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function bytesToBase64(bytes: Uint8Array): string {
  let bin = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

export function App() {
  const bridge = useMemo(() => getBridge(connectSideRail), []);
  const [theme, setTheme] = useState<"light" | "dark">(() => {
    const t = new URLSearchParams(window.location.search).get("theme");
    return t === "dark" ? "dark" : "light";
  });
  const [accent, setAccent] = useState<string>(() => {
    return new URLSearchParams(window.location.search).get("accent") || "graphite";
  });
  const [docs, setDocs] = useState<DocSummary[]>([]);
  const [suggestedLineages, setSuggestedLineages] = useState<SuggestedDocLineage[]>([]);
  const [homeScope, setHomeScope] = useState<"drafts" | "templates" | "archived">("drafts");
  const [collapseOld, setCollapseOld] = useState(true);
  const [expandedVersionCard, setExpandedVersionCard] = useState<string | null>(null);
  const [cleanupDismissed, setCleanupDismissed] = useState(false);
  const [view, setView] = useState<"home" | "editor">("home");
  const [homeQuery, setHomeQuery] = useState("");
  const [activeKey, setActiveKey] = useState<string>("");
  const [loaded, setLoaded] = useState<LoadedDoc | null>(null);
  const [docVersion, setDocVersion] = useState(0);
  const [dirty, setDirty] = useState(false);
  const [saving, setSaving] = useState(false);
  const [refreshing, setRefreshing] = useState(false);
  const [diskUpdateAvailable, setDiskUpdateAvailable] = useState(false);
  const [zoomPct, setZoomPct] = useState(100);
  const [activeOutlineId, setActiveOutlineId] = useState<string>("");
  const railMedia = useMemo(() => window.matchMedia("(max-width: 960px)"), []);
  const [railOverlay, setRailOverlay] = useState(railMedia.matches);
  const [dockedOpen, setDockedOpen] = useState(true);
  const [overlayOpen, setOverlayOpen] = useState(false);
  const railOpen = railOverlay ? overlayOpen : dockedOpen;
  const setRailOpen = railOverlay ? setOverlayOpen : setDockedOpen;
  useEffect(() => {
    const onResize = () => {
      setRailOverlay(railMedia.matches);
      setOverlayOpen(false);
    };
    railMedia.addEventListener("change", onResize);
    return () => railMedia.removeEventListener("change", onResize);
  }, [railMedia]);
  const [railTab, setRailTab] = useState<"outline" | "assets" | "review" | "dossier">("outline");
  const [readmePreview, setReadmePreview] = useState<string>("");
  const [checkReport, setCheckReport] = useState<{
    checkedAt: string;
    issues: Array<{ level: string; code: string; message: string; paragraphId?: string }>;
  } | null>(null);
  const [toast, setToast] = useState<{ text: string; error?: boolean } | null>(null);

  // Cross-plugin live asset status map: uri -> latest AssetSnapshot
  const [liveAssets, setLiveAssets] = useState<Record<string, ArtifactAssetSnapshot | null>>({});
  const pendingJumpReturnUriRef = useRef<string | null>(null);

  // Modals: create new doc / pick diagram / pick literature
  const [modal, setModal] = useState<null | "create" | "diagram" | "literature" | "comment">(null);
  const [newKey, setNewKey] = useState("nsfc-2026");
  const [newTitle, setNewTitle] = useState("");
  const [newFunding, setNewFunding] = useState("国家自然科学基金面上项目");
  const [newType, setNewType] = useState<"proposal" | "thesis" | "paper" | "report">("proposal");
  const [newFromDoc, setNewFromDoc] = useState("");
  const [newSupersedes, setNewSupersedes] = useState("");
  const [pickerItems, setPickerItems] = useState<PluginObjectSummary[]>([]);
  const [pickerQuery, setPickerQuery] = useState("");
  const [pickerLoading, setPickerLoading] = useState(false);
  const [commentPara, setCommentPara] = useState("p_0003");
  const [commentText, setCommentText] = useState("");

  const editorRef = useRef<Editor | null>(null);
  const editorHostRef = useRef<HTMLDivElement | null>(null);
  const importInputRef = useRef<HTMLInputElement | null>(null);
  const toastTimerRef = useRef<number | null>(null);
  const autoSaveTimerRef = useRef<number | null>(null);
  const readyAtRef = useRef<number>(0);
  const userInteractedRef = useRef<boolean>(false);
  const savedRevisionRef = useRef<number>(0);
  const savingRef = useRef<boolean>(false);
  const navigation = useRef(0);
  const loadingDocRef = useRef<boolean>(false);
  const dirtyRef = useRef<boolean>(false);
  dirtyRef.current = dirty;
  const modalRef = useRef(modal);
  modalRef.current = modal;
  const loadedRef = useRef<LoadedDoc | null>(null);
  loadedRef.current = loaded;
  const viewRef = useRef<"home" | "editor">(view);
  viewRef.current = view;

  const notify = useCallback(
    (text: string, error = false) => {
      setToast({ text, error });
      if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
      toastTimerRef.current = window.setTimeout(() => setToast(null), 3200);
      bridge.toast(text, error ? "error" : "success");
    },
    [bridge],
  );

  useEffect(() => {
    document.documentElement.dataset.theme = theme;
  }, [theme]);

  useEffect(() => {
    if (accent && accent !== "graphite") {
      document.documentElement.dataset.accent = accent;
    } else {
      delete document.documentElement.dataset.accent;
    }
  }, [accent]);

  const docxBytes = useMemo(() => {
    if (!loaded?.docxBase64) return undefined;
    return base64ToBytes(loaded.docxBase64);
  }, [loaded?.docxBase64, docVersion]);

  const refreshList = useCallback(async () => {
    const res = await bridge.invoke<{ items: DocSummary[]; suggestedLineages?: SuggestedDocLineage[] }>("writing.list");
    const items = res?.items || [];
    setDocs(items);
    setSuggestedLineages(res?.suggestedLineages || []);
    return items;
  }, [bridge]);

  const loadDoc = useCallback(
    async (key: string, fromLink = false) => {
      const checkEditable = () => {
        if (fromLink && (dirtyRef.current || savingRef.current || modalRef.current)) {
          throw Error("请先保存文稿并关闭编辑对话框，再打开文稿链接");
        }
      };
      checkEditable();
      const seq = ++navigation.current;
      loadingDocRef.current = true;
      setRefreshing(true);
      try {
        const data = await bridge.invoke<LoadedDoc>("writing.load", { key });
        if (seq !== navigation.current) throw Error("已切换文稿");
        checkEditable();
        if (data.record.key !== key || data.docxPath !== `writing/docs/${key}/document.docx`) {
          throw Error("文稿记录与目标路径不一致");
        }
        userInteractedRef.current = false;
        setActiveOutlineId("");
        setPage(undefined);
        setPageEditor(null);
        setLoaded(data);
        setActiveKey(key);
        setView("editor");
        setDirty(false);
        setDiskUpdateAvailable(false);
        setDocVersion((v) => v + 1);
        if (data.readmeExists) {
          const rd = await bridge.readText(data.readmePath).catch(() => ({ exists: false, content: "" }));
          if (seq !== navigation.current) throw Error("已切换文稿");
          setReadmePreview(rd.exists ? rd.content : "");
        } else {
          setReadmePreview("");
        }
        return data;
      } finally {
        if (seq === navigation.current) {
          loadingDocRef.current = false;
          setRefreshing(false);
        }
      }
    },
    [bridge],
  );

  // 检测当前打开文稿在磁盘上是否已被 AI 或外部 Word 更新；未编辑时自动无感重载，编辑中则高亮提示
  const checkDiskUpdate = useCallback(
    async (options: { force?: boolean; silent?: boolean } = {}) => {
      const current = loadedRef.current;
      if (!current || viewRef.current !== "editor" || savingRef.current || loadingDocRef.current) return false;
      try {
        if (options.force) {
          const next = await loadDoc(current.record.key);
          void refreshList();
          if (!options.silent) {
            notify(`已重新载入最新文稿（${next.inspection.stats.totalChars.toLocaleString()} 字）`);
          }
          return true;
        }
        const stat = await bridge.invoke<{ actualSha256: string; docxBytes?: number }>("writing.stat", {
          key: current.record.key,
        });
        if (stat?.actualSha256 && stat.actualSha256 !== current.actualSha256) {
          if (!dirtyRef.current || !userInteractedRef.current) {
            const next = await loadDoc(current.record.key);
            void refreshList();
            notify(`检测到文稿已在磁盘更新（${next.inspection.stats.totalChars.toLocaleString()} 字），已自动同步`);
            return true;
          }
          setDiskUpdateAvailable(true);
        }
      } catch {}
      return false;
    },
    [bridge, loadDoc, notify, refreshList],
  );

  // Sync live status of all linked cross-plugin assets; auto hot-apply if returning from editing a diagram!
  const syncLinkedAssets = useCallback(
    async (doc: LoadedDoc, autoHotApply = false) => {
      if (!bridge.host?.resolvePluginObject || !doc.record.assetLinks.length) {
        setLiveAssets({});
        return;
      }
      const nextMap: Record<string, ArtifactAssetSnapshot | null> = {};
      let hotAppliedAny = false;
      const jumpUri = pendingJumpReturnUriRef.current;

      for (const link of doc.record.assetLinks) {
        try {
          const isReturningFigure =
            link.role === "figure" &&
            (autoHotApply || (jumpUri && jumpUri === link.uri)) &&
            link.syncMode !== "manual";
          const snap = await bridge.host.resolvePluginObject(link.uri, {
            includeEmbedBytes: Boolean(isReturningFigure),
          });
          nextMap[link.uri] = snap;

          if (
            snap &&
            isReturningFigure &&
            snap.embed?.bytesBase64 &&
            snap.revisionSha256 &&
            snap.revisionSha256 !== link.embeddedSha256 &&
            !dirty
          ) {
            const synced = await bridge.invoke<{ replacedCount: number }>("writing.assetHotSyncFigure", {
              key: doc.record.key,
              uri: link.uri,
              title: snap.title,
              imageBase64: snap.embed.bytesBase64,
              widthPx: snap.embed.widthPx,
              heightPx: snap.embed.heightPx,
              revisionSha256: snap.revisionSha256,
            });
            if (synced.replacedCount > 0) {
              hotAppliedAny = true;
              notify(`「${snap.title}」源图已更新，已自动无损同步回正文`);
            }
          }
        } catch {
          nextMap[link.uri] = null;
        }
      }

      if (jumpUri) pendingJumpReturnUriRef.current = null;
      setLiveAssets(nextMap);
      if (hotAppliedAny) {
        await loadDoc(doc.record.key);
      }
    },
    [bridge, dirty, loadDoc, notify],
  );

  // Initial load: 默认展示中文写作文稿库主页（除非由外部链接 open-object 精准直达某篇文稿）
  useEffect(() => {
    void refreshList();
  }, [refreshList]);

  // 定期轻量心跳 + 切回标签页自动检测磁盘更新，彻底解决 AI 写完后仍停留在旧模板的问题
  useEffect(() => {
    const onVisibleOrFocus = () => {
      if (document.visibilityState === "hidden") return;
      void refreshList();
      if (viewRef.current === "editor") {
        void checkDiskUpdate({ silent: false });
      }
    };
    window.addEventListener("focus", onVisibleOrFocus);
    document.addEventListener("visibilitychange", onVisibleOrFocus);
    const timer = window.setInterval(() => {
      if (document.visibilityState === "visible" && viewRef.current === "editor") {
        void checkDiskUpdate({ silent: false });
      }
    }, 3000);
    return () => {
      window.removeEventListener("focus", onVisibleOrFocus);
      document.removeEventListener("visibilitychange", onVisibleOrFocus);
      window.clearInterval(timer);
    };
  }, [checkDiskUpdate, refreshList]);

  // Host events: theme, open-object, refresh (同时检测正文磁盘更新 + 跨插件源图热回流)
  useEffect(() => {
    return bridge.onEvent((event, payload) => {
      const p = (payload && typeof payload === "object" ? payload : {}) as Record<string, unknown>;
      if (event === "theme" || event === "init") {
        if (p.theme === "dark" || p.theme === "light") setTheme(p.theme);
        if (typeof p.accent === "string" && p.accent.trim()) setAccent(p.accent.trim());
      } else if (event === "refresh") {
        void refreshList();
        const cur = loadedRef.current;
        if (cur && viewRef.current === "editor") {
          void checkDiskUpdate({ silent: false }).then((reloaded) => {
            const latestDoc = loadedRef.current;
            if (latestDoc) {
              void syncLinkedAssets(latestDoc, Boolean(pendingJumpReturnUriRef.current));
            } else if (!reloaded) {
              void syncLinkedAssets(cur, Boolean(pendingJumpReturnUriRef.current));
            }
          });
        }
      } else if (event === "open-object") {
        const reqId = typeof p.requestId === "string" ? p.requestId : "";
        void (async () => {
          const key = documentKey(p);
          const doc = await loadDoc(key, true);
          if (reqId) bridge.ackOpenObject({ requestId: reqId, ok: true, key });
          void syncLinkedAssets(doc, Boolean(pendingJumpReturnUriRef.current));
        })().catch((e) => {
          const error = e instanceof Error ? e.message : String(e);
          if (reqId) bridge.ackOpenObject({ requestId: reqId, ok: false, error });
          else notify(error, true);
        });
      }
    });
  }, [bridge, checkDiskUpdate, loadDoc, refreshList, syncLinkedAssets, notify]);

  const [page, setPage] = useState<number>();
  const [pageEditor, setPageEditor] = useState<Editor | null>(null);
  useEffect(() => {
    const host = editorHostRef.current;
    if (!host || !pageEditor || view !== "editor") return;
    let frame = 0;
    const update = () => {
      if (frame) return;
      frame = requestAnimationFrame(() => {
        frame = 0;
        if (editorRef.current !== pageEditor) return;
        setZoomPct(Math.round(pageEditor.getZoom() * 100));
        if (bridge.mode === "embedded") setPage(pageEditor.getCurrentPage("viewport"));
      });
    };
    const unsubscribe = pageEditor.on("selectionChange", update);
    const observer = new ResizeObserver(update);
    observer.observe(host);
    if (bridge.mode === "embedded") host.addEventListener("scroll", update, true);
    update();
    return () => {
      cancelAnimationFrame(frame);
      observer.disconnect();
      unsubscribe();
      host.removeEventListener("scroll", update, true);
    };
  }, [bridge, pageEditor, view]);

  useEffect(() => {
    if (bridge.mode !== "embedded") return;
    bridge.reportPageContext(writingLocation({
      doc: view === "editor" ? loaded : null, home: homeScope, rail: railOpen ? railTab : null,
      modal, page, commentPara, dirty,
    }));
  }, [bridge, view, homeScope, loaded, railOpen, railTab, modal, page, commentPara, dirty]);

  const performSave = useCallback(
    async (options: { autosave?: boolean; silent?: boolean } = {}) => {
      const current = loadedRef.current;
      const editor = editorRef.current;
      if (!current || !editor || savingRef.current) return;
      if (current.record.readOnly) {
        setDirty(false);
        if (!options.silent) notify("当前为只读官方模板，请先派生新草稿后再编辑", true);
        return;
      }
      if (options.autosave && !userInteractedRef.current) {
        setDirty(false);
        return;
      }
      if (autoSaveTimerRef.current) {
        window.clearTimeout(autoSaveTimerRef.current);
        autoSaveTimerRef.current = null;
      }
      savingRef.current = true;
      setSaving(true);
      try {
        const savedBytes = await editor.save();
        const res = await bridge.invoke<{
          saved: boolean;
          contentSha256: string;
          inspection?: LoadedDoc["inspection"];
        }>("writing.save", {
          key: current.record.key,
          docxBase64: bytesToBase64(new Uint8Array(savedBytes)),
          expectSha256: current.actualSha256,
          autosave: options.autosave === true,
        });
        savedRevisionRef.current = editor.getDocumentHandle().revision;
        setDirty(false);
        // 原地更新元数据与字数大纲，绝不重挂载编辑器，光标与撤销栈零打断
        setLoaded((prev) =>
          prev && prev.record.key === current.record.key
            ? {
                ...prev,
                actualSha256: res.contentSha256,
                record: { ...prev.record, contentSha256: res.contentSha256 },
                inspection: res.inspection ?? prev.inspection,
              }
            : prev,
        );
        if (!options.silent) {
          notify(res.saved ? "已保存主稿快照" : "内容已是最新");
        }
      } catch (e) {
        const msg = e instanceof Error ? e.message : String(e);
        if (msg.includes("已在外部更新")) {
          setDiskUpdateAvailable(true);
          if (!userInteractedRef.current) {
            setDirty(false);
            void checkDiskUpdate({ force: true, silent: false });
            return;
          }
        }
        notify(msg, true);
      } finally {
        savingRef.current = false;
        setSaving(false);
      }
    },
    [bridge, notify],
  );

  const handleSave = useCallback(() => performSave({ autosave: false, silent: false }), [performSave]);

  const scheduleAutoSave = useCallback(() => {
    if (autoSaveTimerRef.current) window.clearTimeout(autoSaveTimerRef.current);
    autoSaveTimerRef.current = window.setTimeout(() => {
      autoSaveTimerRef.current = null;
      void performSave({ autosave: true, silent: true });
    }, 1200);
  }, [performSave]);

  useEffect(() => {
    return () => {
      if (autoSaveTimerRef.current) window.clearTimeout(autoSaveTimerRef.current);
    };
  }, []);

  // 缩放控制：支持 Ctrl + 滑轮、Ctrl +/-/0 与右下角缩放条
  const applyZoom = useCallback((nextScale: number | "auto") => {
    const editor = editorRef.current;
    if (!editor) return;
    if (nextScale === "auto") {
      editor.setZoomMode("auto");
      window.setTimeout(() => {
        if (editorRef.current) setZoomPct(Math.round(editorRef.current.getZoom() * 100));
      }, 30);
      return;
    }
    const clamped = Math.min(2.0, Math.max(0.5, Math.round(nextScale * 100) / 100));
    editor.setZoom(clamped);
    setZoomPct(Math.round(clamped * 100));
  }, []);

  useEffect(() => {
    const host = editorHostRef.current;
    if (!host) return;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      e.stopPropagation();
      const editor = editorRef.current;
      if (!editor) return;
      const cur = editor.getZoom() || 1;
      const delta = e.deltaY < 0 ? 0.1 : -0.1;
      applyZoom(cur + delta);
    };
    const markUserInput = () => {
      if (Date.now() - readyAtRef.current >= 200) {
        userInteractedRef.current = true;
      }
    };
    host.addEventListener("wheel", onWheel, { passive: false, capture: true });
    host.addEventListener("keydown", markUserInput, { capture: true });
    host.addEventListener("beforeinput", markUserInput, { capture: true });
    host.addEventListener("paste", markUserInput, { capture: true });
    host.addEventListener("drop", markUserInput, { capture: true });
    return () => {
      host.removeEventListener("wheel", onWheel, { capture: true });
      host.removeEventListener("keydown", markUserInput, { capture: true });
      host.removeEventListener("beforeinput", markUserInput, { capture: true });
      host.removeEventListener("paste", markUserInput, { capture: true });
      host.removeEventListener("drop", markUserInput, { capture: true });
    };
  }, [applyZoom, loaded?.record.key, docVersion]);

  // Ctrl+S / Ctrl+= / Ctrl+- / Ctrl+0 快捷键
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape" && !modal && !e.defaultPrevented) setOverlayOpen(false);
      if (!e.ctrlKey && !e.metaKey) return;
      const k = e.key.toLowerCase();
      if (k === "s") {
        e.preventDefault();
        void handleSave();
      } else if (k === "=" || k === "+") {
        e.preventDefault();
        const cur = editorRef.current?.getZoom() || 1;
        applyZoom(cur + 0.1);
      } else if (k === "-") {
        e.preventDefault();
        const cur = editorRef.current?.getZoom() || 1;
        applyZoom(cur - 0.1);
      } else if (k === "0") {
        e.preventDefault();
        applyZoom("auto");
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [handleSave, applyZoom, modal]);

  // 大纲跳转：优先匹配引擎原生 Heading blockId，中文非标准标题段落回退到精确文本检索定位
  const handleJumpToHeading = useCallback(
    (node: { paragraphId: string; title: string }, outlineIndex: number) => {
      setActiveOutlineId(node.paragraphId);
      const editor = editorRef.current;
      if (!editor) return;
      const cleanTitle = node.title.replace(/\s+/g, " ").trim();
      const norm = (s: string) => s.replace(/\s+/g, "").trim();
      const targetNorm = norm(cleanTitle);

      // 1. 尝试引擎原生 Outline（标准 Heading 样式）
      try {
        const nativeOutline = editor.getOutline();
        const byIndex = nativeOutline[outlineIndex];
        const hit =
          (byIndex && norm(byIndex.text) === targetNorm ? byIndex : null) ||
          nativeOutline.find((o) => norm(o.text) === targetNorm) ||
          nativeOutline.find((o) => targetNorm.length >= 3 && norm(o.text).includes(targetNorm));
        if (hit && editor.scrollToBlock(hit.blockId, { block: "start", behavior: "smooth", offsetPx: 24 })) {
          return;
        }
      } catch {}

      // 2. 回退到全文精确匹配（兼容国自然模板中「一、」「（一）」加粗正文样式标题）
      try {
        const query = cleanTitle.length > 24 ? cleanTitle.slice(0, 24) : cleanTitle;
        const matches = editor.findMatches(query);
        const match = matches[0] || (cleanTitle.length > 10 ? editor.findMatches(cleanTitle.slice(0, 10))[0] : undefined);
        if (match) {
          const scrolled = editor.scrollToBlock(match.blockId, { block: "start", behavior: "smooth", offsetPx: 24 });
          if (!scrolled) {
            editor.selectMatch(match);
          }
          return;
        }
      } catch {}

      // 3. 最后尝试直接按 paraId 滚动
      try {
        editor.scrollToAnchor({ paraId: node.paragraphId }, { block: "start", behavior: "smooth", offsetPx: 24 });
      } catch {}
    },
    [],
  );

  const handleCreateDoc = async () => {
    const cleanKey = newKey.trim().replace(/[^a-zA-Z0-9_-]+/g, "-");
    if (!cleanKey || !newTitle.trim()) {
      notify("请填写文稿标识和标题", true);
      return;
    }
    try {
      await bridge.invoke("writing.create", {
        key: cleanKey,
        title: newTitle.trim(),
        docType: newType,
        fundingType: newType === "proposal" ? newFunding.trim() : undefined,
        ...(newFromDoc ? { fromDoc: newFromDoc } : {}),
        ...(newSupersedes ? { supersedes: newSupersedes } : {}),
      });
      setModal(null);
      setNewTitle("");
      setNewFromDoc("");
      setNewSupersedes("");
      await refreshList();
      const d = await loadDoc(cleanKey);
      void syncLinkedAssets(d, false);
      notify(`已新建文稿产物工作区：${cleanKey}`);
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleImportTemplate = async (file: File) => {
    const buf = new Uint8Array(await file.arrayBuffer());
    const baseName = file.name.replace(/\.docx$/i, "");
    const key =
      baseName
        .replace(/[^\p{L}\p{N}_-]+/gu, "-")
        .replace(/^-+|-+$/g, "")
        .slice(0, 48) || `doc-${Date.now()}`;
    try {
      await bridge.invoke("writing.create", {
        key,
        title: baseName,
        docType: "proposal",
        docxBase64: bytesToBase64(buf),
      });
      await refreshList();
      const d = await loadDoc(key);
      void syncLinkedAssets(d, false);
      notify(`已导入模板「${file.name}」并建立产物工作区`);
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const openAssetPicker = async (targetPlugin: "diagram" | "literature") => {
    if (!bridge.host?.listPluginObjects) {
      notify("跨插件资产联动仅在 DashBear 课题工作台内可用", true);
      return;
    }
    setModal(targetPlugin);
    setPickerQuery("");
    setPickerLoading(true);
    try {
      const items = await bridge.host.listPluginObjects({ pluginId: targetPlugin, limit: 50 });
      setPickerItems(Array.isArray(items) ? items : []);
    } catch (e) {
      notify(String(e), true);
      setPickerItems([]);
    } finally {
      setPickerLoading(false);
    }
  };

  const handleInsertDiagram = async (item: PluginObjectSummary) => {
    if (!loaded || !bridge.host?.resolvePluginObject) return;
    if (dirty) await handleSave();
    const uri = `dashbear://plugin/${item.pluginId}/${item.kind}/${encodeURIComponent(item.key)}`;
    try {
      const snap = await bridge.host.resolvePluginObject(uri, { includeEmbedBytes: true });
      if (!snap?.embed?.bytesBase64) {
        notify("该图示尚未生成 PNG 预览/导出图，请先在「绘图」保存或渲染一次", true);
        return;
      }
      await bridge.invoke("writing.assetInsertFigure", {
        key: loaded.record.key,
        uri,
        title: snap.title,
        caption: `图：${snap.title}`,
        imageBase64: snap.embed.bytesBase64,
        mime: snap.embed.mime,
        widthPx: snap.embed.widthPx,
        heightPx: snap.embed.heightPx,
        revisionSha256: snap.revisionSha256,
        workspaceDir: snap.workspaceDir,
      });
      setModal(null);
      const next = await loadDoc(loaded.record.key);
      void syncLinkedAssets(next, false);
      setRailTab("assets");
      notify(`已插入活态图示「${snap.title}」（改图后可一键热同步）`);
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleInsertLiterature = async (item: PluginObjectSummary) => {
    if (!loaded || !bridge.host?.resolvePluginObject) return;
    if (dirty) await handleSave();
    const uri = `dashbear://plugin/${item.pluginId}/${item.kind}/${encodeURIComponent(item.key)}`;
    try {
      const snap = await bridge.host.resolvePluginObject(uri);
      if (!snap) throw new Error("未能解析该论文书目信息");
      const gb = snap.citation?.formattedGb7714 || snap.title;
      const res = await bridge.invoke<{ label: string }>("writing.assetInsertCitation", {
        key: loaded.record.key,
        uri,
        title: snap.title,
        formattedGb7714: gb,
        revisionSha256: snap.revisionSha256,
        workspaceDir: snap.workspaceDir,
      });
      setModal(null);
      const next = await loadDoc(loaded.record.key);
      void syncLinkedAssets(next, false);
      setRailTab("assets");
      notify(`已插入参考文献 ${res.label}「${snap.title}」`);
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleJumpToAsset = async (link: AssetLink) => {
    if (!loaded || !bridge.host?.openPluginLink) {
      notify("跨插件跳转仅在 DashBear 课题工作台内可用", true);
      return;
    }
    if (dirty) await handleSave();
    if (link.role === "figure") {
      pendingJumpReturnUriRef.current = link.uri;
    }
    await bridge.host.openPluginLink(link.uri, {
      returnTo: {
        label: loaded.record.title,
        uri: `dashbear://plugin/writing/document/${encodeURIComponent(loaded.record.key)}`,
      },
    });
  };

  const handleManualHotSync = async (link: AssetLink) => {
    if (!loaded || !bridge.host?.resolvePluginObject) return;
    if (dirty) await handleSave();
    try {
      const snap = await bridge.host.resolvePluginObject(link.uri, { includeEmbedBytes: true });
      if (!snap?.embed?.bytesBase64) {
        notify("目标源图暂无最新 PNG 导出件，请先在「绘图」保存/导出", true);
        return;
      }
      const res = await bridge.invoke<{ replacedCount: number }>("writing.assetHotSyncFigure", {
        key: loaded.record.key,
        uri: link.uri,
        title: snap.title,
        imageBase64: snap.embed.bytesBase64,
        widthPx: snap.embed.widthPx,
        heightPx: snap.embed.heightPx,
        revisionSha256: snap.revisionSha256,
      });
      const next = await loadDoc(loaded.record.key);
      void syncLinkedAssets(next, false);
      notify(res.replacedCount > 0 ? `已原地热替换「${snap.title}」（共 ${res.replacedCount} 处）` : "正文中未找到该图锚点");
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleRunCheck = async () => {
    if (!loaded) return;
    if (dirty) await handleSave();
    try {
      const res = await bridge.invoke<{
        checkedAt: string;
        issues: Array<{ level: string; code: string; message: string; paragraphId?: string }>;
      }>("writing.check", { key: loaded.record.key });
      setCheckReport(res);
      setRailOpen(true);
      setRailTab("review");
      notify(res.issues.length ? `体检完成：发现 ${res.issues.length} 条建议` : "体检通过，未发现结构或套话问题");
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleExportClean = async () => {
    if (!loaded) return;
    if (dirty && !loaded.record.readOnly) await handleSave();
    try {
      const res = await bridge.invoke<{ path: string }>("writing.exportClean", {
        key: loaded.record.key,
      });
      await loadDoc(loaded.record.key);
      void refreshList();
      notify(`干净投稿版已导出：${res.path}`);
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleDeriveDraftFromTemplate = async () => {
    if (!loaded) return;
    const baseKey = loaded.record.key.replace(/-template$/i, "");
    const nextKey = `${baseKey}-draft-${new Date().toISOString().slice(5, 10).replace("-", "")}`;
    try {
      const created = await bridge.invoke<{ key: string }>("writing.create", {
        key: nextKey,
        title: `${loaded.record.title}（草稿）`,
        docType: loaded.record.docType,
        fundingType: loaded.record.fundingType,
        fromDoc: loaded.record.key,
      });
      await refreshList();
      await loadDoc(created.key);
      notify(`已基于官方模板派生新草稿：${created.key}`);
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleExportPdf = async () => {
    if (!loaded) return;
    if (dirty) await handleSave();
    notify("正在调用本机 Word 引擎导出高保真 PDF…");
    try {
      const res = await bridge.invoke<{ path: string; engine: string }>("writing.exportPdf", {
        key: loaded.record.key,
      });
      await loadDoc(loaded.record.key);
      notify(`PDF 已导出：${res.path}（${res.engine}）`);
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleResolveRevision = async (revisionId: string, decision: "accept" | "reject") => {
    if (!loaded) return;
    if (dirty) await handleSave();
    try {
      await bridge.invoke("writing.revisionResolve", { key: loaded.record.key, revisionId, decision });
      await loadDoc(loaded.record.key);
      notify(decision === "accept" ? "已接受修订" : "已拒绝修订");
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleDeleteComment = async (commentId: string) => {
    if (!loaded) return;
    if (dirty) await handleSave();
    try {
      await bridge.invoke("writing.commentDelete", { key: loaded.record.key, commentId });
      await loadDoc(loaded.record.key);
      notify("已标记批注为已解决");
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleAddComment = async () => {
    if (!loaded || !commentText.trim()) return;
    if (dirty) await handleSave();
    try {
      await bridge.invoke("writing.commentAdd", {
        key: loaded.record.key,
        para: commentPara,
        text: commentText.trim(),
        baseSha256: loaded.actualSha256,
        author: "研究者",
      });
      setModal(null);
      setCommentText("");
      await loadDoc(loaded.record.key);
      notify("已写入 Word 原生批注");
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const staleAssetCount = useMemo(() => {
    if (!loaded) return 0;
    return loaded.record.assetLinks.filter((link) => {
      if (link.role !== "figure") return false;
      const snap = liveAssets[link.uri];
      return Boolean(snap?.revisionSha256 && link.embeddedSha256 && snap.revisionSha256 !== link.embeddedSha256);
    }).length;
  }, [loaded, liveAssets]);

  const handleReturnHome = useCallback(async () => {
    if (dirtyRef.current && loadedRef.current) {
      await performSave({ autosave: true, silent: true });
    }
    navigation.current++;
    loadingDocRef.current = false;
    setRefreshing(false);
    setPageEditor(null);
    setView("home");
    setLoaded(null);
    setActiveKey("");
    setDirty(false);
    setDiskUpdateAvailable(false);
    setCheckReport(null);
    void refreshList();
  }, [performSave, refreshList]);

  const handleOpenDoc = useCallback(
    async (key: string) => {
      try {
        const d = await loadDoc(key);
        void syncLinkedAssets(d, false);
      } catch (e) {
        notify(e instanceof Error ? e.message : String(e), true);
      }
    },
    [loadDoc, notify, syncLinkedAssets],
  );

  const docByKey = useMemo(() => new Map(docs.map((d) => [d.key, d])), [docs]);
  const draftDocs = useMemo(() => docs.filter((d) => !d.archived && d.role !== "template"), [docs]);
  const templateDocs = useMemo(() => docs.filter((d) => !d.archived && d.role === "template"), [docs]);
  const archivedDocs = useMemo(() => docs.filter((d) => !!d.archived), [docs]);
  const hasDocLineages = useMemo(() => draftDocs.some((d) => (d.versionTotal ?? 1) > 1), [draftDocs]);
  const hiddenOldDocCount = useMemo(() => draftDocs.filter((d) => d.isLatest === false).length, [draftDocs]);

  const filteredHomeDocs = useMemo(() => {
    const q = homeQuery.trim().toLowerCase();
    const pool =
      homeScope === "templates"
        ? templateDocs
        : homeScope === "archived"
          ? archivedDocs
          : collapseOld && !q
            ? draftDocs.filter((d) => d.isLatest !== false)
            : draftDocs;
    if (!q) return pool;
    return pool.filter(
      (d) =>
        d.title.toLowerCase().includes(q) ||
        d.key.toLowerCase().includes(q) ||
        (d.fundingType || "").toLowerCase().includes(q) ||
        (d.note || "").toLowerCase().includes(q),
    );
  }, [homeScope, draftDocs, templateDocs, archivedDocs, collapseOld, homeQuery]);

  const handleApplySuggestedLineages = async () => {
    if (!suggestedLineages.length) return;
    try {
      const chains = suggestedLineages.map((c) => c.keys);
      await bridge.invoke("writing.applyLineages", { chains });
      await refreshList();
      notify(`已整理 ${chains.length} 组文稿版本链，旧版已自动折叠`);
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const handleToggleArchive = async (docKey: string, archived: boolean) => {
    try {
      await bridge.invoke(archived ? "writing.unarchive" : "writing.archive", { key: docKey });
      await refreshList();
      if (loaded?.record.key === docKey) {
        await loadDoc(docKey);
      }
      notify(archived ? "已恢复至在写文稿" : "已无损归档（不删文件）");
    } catch (e) {
      notify(e instanceof Error ? e.message : String(e), true);
    }
  };

  const openCreateFromTemplate = (tpl: DocSummary) => {
    setNewKey(`${tpl.key.replace(/-template.*|-reference.*/i, "") || "proposal"}-draft-${Date.now().toString(36).slice(-4)}`);
    setNewTitle(tpl.title.replace(/[（(].*模板.*[）)]/g, "").trim() + "（草稿）");
    setNewType(tpl.docType);
    if (tpl.fundingType) setNewFunding(tpl.fundingType);
    setNewFromDoc(tpl.key);
    setNewSupersedes("");
    setModal("create");
  };

  const filteredPickerItems = useMemo(() => {
    const q = pickerQuery.trim().toLowerCase();
    if (!q) return pickerItems;
    return pickerItems.filter(
      (i) => i.title.toLowerCase().includes(q) || i.key.toLowerCase().includes(q),
    );
  }, [pickerItems, pickerQuery]);

  const fileInputNode = (
    <input
      ref={importInputRef}
      type="file"
      accept=".docx"
      hidden
      onChange={(e) => {
        const f = e.target.files?.[0];
        if (f) void handleImportTemplate(f);
        e.target.value = "";
      }}
    />
  );

  return (
    <div className="w-shell">
      {fileInputNode}

      {/* 顶部栏：主页模式 vs 编辑器模式 */}
      {view === "home" ? (
        <>
          <header className="w-topbar">
            <div className="w-topbar-left">
              <span className="w-home-title">
                <PenLine size={16} />
                中文写作
              </span>
              {docs.length > 0 && (
                <div className="w-scope-tabs" role="tablist" aria-label="文稿分类">
                  <button
                    type="button"
                    role="tab"
                    aria-selected={homeScope === "drafts"}
                    className={homeScope === "drafts" ? "is-active" : ""}
                    onClick={() => setHomeScope("drafts")}
                  >
                    在写文稿
                    <span>{collapseOld ? draftDocs.length - hiddenOldDocCount : draftDocs.length}</span>
                  </button>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={homeScope === "templates"}
                    className={homeScope === "templates" ? "is-active" : ""}
                    onClick={() => setHomeScope("templates")}
                  >
                    参考模板
                    <span>{templateDocs.length}</span>
                  </button>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={homeScope === "archived"}
                    className={homeScope === "archived" ? "is-active" : ""}
                    onClick={() => setHomeScope("archived")}
                  >
                    已归档
                    <span>{archivedDocs.length}</span>
                  </button>
                </div>
              )}
              {docs.length > 0 && (
                <div className="w-home-search">
                  <Search size={13} />
                  <input
                    type="search"
                    placeholder="搜索标题、申报类别或备注…"
                    value={homeQuery}
                    onChange={(e) => setHomeQuery(e.target.value)}
                  />
                </div>
              )}
            </div>
            <div className="w-topbar-right">
              {homeScope === "drafts" && hasDocLineages && (
                <button
                  type="button"
                  className={`w-btn ${collapseOld ? "is-toggle-on" : ""}`}
                  title={
                    collapseOld
                      ? `已折叠 ${hiddenOldDocCount} 份历史旧版，仅展示最新主稿（点击展开全部版本）`
                      : "当前展开全部历史版本（点击折叠旧版）"
                  }
                  onClick={() => setCollapseOld((v) => !v)}
                >
                  <History size={13} />
                  {collapseOld ? `仅最新代 (-${hiddenOldDocCount})` : "全部版本"}
                </button>
              )}
              <button
                type="button"
                className="w-btn"
                title="从磁盘重新扫描全部文稿"
                onClick={() => {
                  setRefreshing(true);
                  void refreshList()
                    .then((items) => notify(`已刷新文稿库（共 ${items.length} 篇）`))
                    .finally(() => setRefreshing(false));
                }}
              >
                <RefreshCw size={13} className={refreshing ? "w-spin" : ""} />刷新
              </button>
              <button type="button" className="w-btn" onClick={() => importInputRef.current?.click()}>
                <Upload size={13} />导入模板
              </button>
              <button
                type="button"
                className="w-btn w-btn-primary"
                onClick={() => {
                  setNewFromDoc("");
                  setNewSupersedes("");
                  setModal("create");
                }}
              >
                <FilePlus2 size={13} />新建本子
              </button>
            </div>
          </header>

          <main className="w-home-body">
            {homeScope === "drafts" && suggestedLineages.length > 0 && !cleanupDismissed && (
              <div className="w-cleanup-banner" role="region" aria-label="多版本文稿整理建议">
                <Sparkles size={15} />
                <div className="w-cleanup-text">
                  <strong>
                    发现 {suggestedLineages.length} 组多版本同源文稿（共{" "}
                    {suggestedLineages.reduce((acc, c) => acc + c.keys.length - 1, 0)} 份历史旧版）
                  </strong>
                  <span>
                    串联版本演进链后，主页自动折叠为单张主卡（随时切换旧版），且「绘图」将精准识别最新稿「当前在用」配图
                  </span>
                </div>
                <button type="button" className="w-btn w-btn-primary w-btn-sm" onClick={() => void handleApplySuggestedLineages()}>
                  一键整理版本链
                </button>
                <button
                  type="button"
                  className="w-btn w-btn-icon"
                  title="暂时隐藏"
                  aria-label="暂时隐藏"
                  onClick={() => setCleanupDismissed(true)}
                >
                  <X size={13} />
                </button>
              </div>
            )}

            {docs.length === 0 ? (
              <div className="w-empty" style={{ marginTop: "8vh" }}>
                <div className="w-empty-badge">
                  <PenLine size={22} strokeWidth={1.75} />
                </div>
                <h2>开始撰写你的基金申请书</h2>
                <p>
                  新建文稿或导入 Word 模板，在这里编辑正文、插入图表和文献。每份文稿都单独保存主稿、批注和修改记录。
                </p>
                <div className="w-empty-actions">
                  <button type="button" className="w-btn w-btn-primary" onClick={() => setModal("create")}>
                    <FilePlus2 size={14} />新建国自然申请书
                  </button>
                  <button type="button" className="w-btn" onClick={() => importInputRef.current?.click()}>
                    <Upload size={14} />导入官方 .docx 模板
                  </button>
                </div>
              </div>
            ) : filteredHomeDocs.length === 0 ? (
              <div className="w-empty" style={{ marginTop: "8vh" }}>
                <h2>
                  {homeScope === "templates"
                    ? "暂无只读参考模板"
                    : homeScope === "archived"
                      ? "暂无已归档文稿"
                      : "未找到匹配的文稿"}
                </h2>
                <p>
                  {homeQuery
                    ? "换个关键词试试，或清空搜索。"
                    : homeScope === "templates"
                      ? "导入官方空白 .docx 模板并锁定后将集中存放在这里。"
                      : homeScope === "archived"
                        ? "归档后的旧草稿会收纳在这里，不删文件、随时可恢复。"
                        : "点击右上角「新建本子」开始写作。"}
                </p>
                {homeQuery && (
                  <button type="button" className="w-btn" onClick={() => setHomeQuery("")}>
                    清空搜索
                  </button>
                )}
              </div>
            ) : (
              <div className="w-home-grid">
                {filteredHomeDocs.map((doc) => {
                  const lineageKeys = doc.lineage && doc.lineage.length > 1 ? doc.lineage : [];
                  const verExpanded = expandedVersionCard === doc.key;
                  const isTpl = doc.role === "template";
                  return (
                    <article
                      key={doc.key}
                      className={`w-home-card${isTpl ? " is-template" : ""}${doc.archived ? " is-archived" : ""}`}
                      onClick={() => void handleOpenDoc(doc.key)}
                    >
                      <div className="w-home-card-top">
                        <div className="w-home-card-badges">
                          {isTpl ? (
                            <span className="w-pill is-warn">
                              <Lock size={11} />只读参考模板
                            </span>
                          ) : (
                            <span className="w-pill is-accent">{DOC_TYPE_LABELS[doc.docType] || doc.docType}</span>
                          )}
                          {lineageKeys.length > 1 && (
                            <button
                              type="button"
                              className={`w-pill w-ver-pill${verExpanded ? " is-open" : ""}`}
                              title="点击展开或收起全部历史版本"
                              onClick={(e) => {
                                e.stopPropagation();
                                setExpandedVersionCard(verExpanded ? null : doc.key);
                              }}
                            >
                              <History size={11} />
                              v{doc.versionIndex ?? lineageKeys.length} · 共 {lineageKeys.length} 版
                              {verExpanded ? <ChevronUp size={11} /> : <ChevronDown size={11} />}
                            </button>
                          )}
                          {doc.hasPdf && <span className="w-pill is-ok">PDF</span>}
                          {doc.editedBy === "ai" && !isTpl && <span className="w-pill">AI 更新</span>}
                        </div>
                        <span className="w-home-card-time">{formatShortTime(doc.updatedAt)}</span>
                      </div>
                      <h3 className="w-home-card-title" title={doc.title}>
                        {doc.title}
                      </h3>
                      {doc.fundingType && (
                        <div className="w-home-card-sub" title={doc.fundingType}>
                          {doc.fundingType}
                        </div>
                      )}
                      {doc.note && (
                        <div className="w-home-card-note" title={doc.note}>
                          {doc.note}
                        </div>
                      )}
                      <div className="w-home-card-metrics">
                        {doc.stats?.totalChars ? <span>{doc.stats.totalChars.toLocaleString()} 字</span> : null}
                        {doc.docxBytes ? <span>{formatBytesShort(doc.docxBytes)}</span> : null}
                        <span>关联资产 {doc.assetLinkCount} 项</span>
                        {doc.stats?.figureCount ? <span>配图 {doc.stats.figureCount} 幅</span> : null}
                      </div>

                      {verExpanded && lineageKeys.length > 1 && (
                        <div className="w-card-versions" onClick={(e) => e.stopPropagation()}>
                          {[...lineageKeys].reverse().map((vk) => {
                            const item = docByKey.get(vk);
                            const vNum = lineageKeys.indexOf(vk) + 1;
                            const isSelf = vk === doc.key;
                            return (
                              <button
                                key={vk}
                                type="button"
                                className={`w-card-ver-row${isSelf ? " is-current" : ""}`}
                                onClick={() => void handleOpenDoc(vk)}
                              >
                                <span className="w-card-ver-tag">v{vNum}</span>
                                <span className="w-card-ver-title" title={item?.title || vk}>
                                  {item?.title || vk}
                                </span>
                                <span className="w-card-ver-time">
                                  {item ? formatShortTime(item.updatedAt) : ""}
                                </span>
                              </button>
                            );
                          })}
                        </div>
                      )}

                      <div className="w-home-card-foot" onClick={(e) => e.stopPropagation()}>
                        {isTpl ? (
                          <button
                            type="button"
                            className="w-btn w-btn-primary w-btn-sm"
                            onClick={() => openCreateFromTemplate(doc)}
                          >
                            <Copy size={12} />基于模板新建
                          </button>
                        ) : (
                          <button
                            type="button"
                            className="w-btn w-btn-primary w-btn-sm"
                            onClick={() => void handleOpenDoc(doc.key)}
                          >
                            <PenLine size={12} />打开编辑
                          </button>
                        )}
                        <div className="w-home-card-foot-right">
                          {isTpl && (
                            <button
                              type="button"
                              className="w-btn w-btn-sm"
                              title="只读查看模板内容"
                              onClick={() => void handleOpenDoc(doc.key)}
                            >
                              <BookOpen size={12} />查看
                            </button>
                          )}
                          {bridge.mode === "embedded" && doc.docxPath && (
                            <button
                              type="button"
                              className="w-btn w-btn-sm"
                              title="用本机 Microsoft Word / WPS 打开主稿 .docx"
                              onClick={() => void bridge.openInOs(doc.docxPath!)}
                            >
                              <ExternalLink size={12} />Word
                            </button>
                          )}
                          {bridge.mode === "embedded" && doc.cleanDocxPath && (
                            <button
                              type="button"
                              className="w-btn w-btn-sm"
                              title="打开去修订干净投稿版 exports/clean.docx"
                              onClick={() => void bridge.openInOs(doc.cleanDocxPath!)}
                            >
                              <FileText size={12} />clean
                            </button>
                          )}
                          {bridge.mode === "embedded" && doc.pdfPath && (
                            <button
                              type="button"
                              className="w-btn w-btn-sm"
                              title={`打开投稿级 PDF${doc.pdfPageCount ? `（共 ${doc.pdfPageCount} 页）` : ""}`}
                              onClick={() => void bridge.openInOs(doc.pdfPath!)}
                            >
                              <FileText size={12} />PDF{doc.pdfPageCount ? `·${doc.pdfPageCount}p` : ""}
                            </button>
                          )}
                          {bridge.host?.openFile && doc.readmeExists && (
                            <button
                              type="button"
                              className="w-btn w-btn-sm"
                              title="打开文稿产物档案 README.md"
                              onClick={() => void bridge.host!.openFile(doc.readmePath)}
                            >
                              <FolderOpen size={12} />档案
                            </button>
                          )}
                          {!isTpl && (
                            <button
                              type="button"
                              className="w-btn w-btn-sm"
                              title={doc.archived ? "恢复至在写文稿" : "无损归档移出在写列表"}
                              onClick={() => void handleToggleArchive(doc.key, Boolean(doc.archived))}
                            >
                              {doc.archived ? <ArchiveRestore size={12} /> : <Archive size={12} />}
                            </button>
                          )}
                        </div>
                      </div>
                    </article>
                  );
                })}
              </div>
            )}
          </main>
        </>
      ) : (
        <>
          <header className="w-topbar w-editor-bar">
            <div className="w-topbar-left">
              <button
                type="button"
                className="w-btn"
                title="关闭当前文稿并返回中文写作主页"
                onClick={() => void handleReturnHome()}
              >
                <ArrowLeft size={13} />主页
              </button>
              <button
                type="button"
                className="w-btn w-btn-icon"
                title={railOpen ? "收起右侧栏" : "展开右侧栏"}
                aria-expanded={railOpen && !!loaded}
                aria-label={railOpen ? "收起右侧栏" : "展开右侧栏"}
                disabled={!loaded}
                onClick={() => setRailOpen((v) => !v)}
              >
                <PanelRight size={15} />
              </button>
              <select
                className="w-doc-select"
                aria-label="切换文稿"
                value={activeKey}
                onChange={(e) => {
                  const k = e.target.value;
                  if (k) void handleOpenDoc(k);
                }}
              >
                {docs.map((d) => (
                  <option key={d.key} value={d.key}>
                    {d.title}
                  </option>
                ))}
              </select>
              {loaded && (
                <span className={`w-pill ${loaded.record.readOnly ? "is-warn" : saving ? "is-accent" : dirty ? "is-accent" : "is-ok"}`}>
                  {loaded.record.readOnly
                    ? "官方模板（只读锁定）"
                    : saving
                      ? "保存中…"
                      : dirty
                        ? "自动同步中…"
                        : `${loaded.inspection.stats.totalChars.toLocaleString()} 字 · 已保存`}
                </span>
              )}
              {loaded?.record.readOnly && (
                <button
                  type="button"
                  className="w-btn w-btn-sm w-btn-primary"
                  onClick={() => void handleDeriveDraftFromTemplate()}
                >
                  基于此模板派生草稿
                </button>
              )}
              {diskUpdateAvailable && (
                <button
                  type="button"
                  className="w-pill is-warn"
                  style={{ border: 0, cursor: "pointer" }}
                  onClick={() => void checkDiskUpdate({ force: true })}
                >
                  <RefreshCw size={11} />磁盘已更新 · 点此载入最新
                </button>
              )}
              {staleAssetCount > 0 && (
                <button
                  type="button"
                  className="w-pill is-warn"
                  style={{ border: 0, cursor: "pointer" }}
                  onClick={() => {
                    setRailOpen(true);
                    setRailTab("assets");
                  }}
                >
                  <RefreshCw size={11} />
                  {staleAssetCount} 张源图已更新
                </button>
              )}
            </div>

            <div className="w-topbar-right">
              {loaded && (
                <>
                  <button
                    type="button"
                    className="w-btn w-btn-icon"
                    title="从磁盘强制重新加载最新 .docx（同步 AI 或本机 Word 改动）"
                    disabled={refreshing}
                    onClick={() => void checkDiskUpdate({ force: true })}
                  >
                    <RefreshCw size={14} className={refreshing ? "w-spin" : ""} />
                  </button>
                  <button type="button" className="w-btn" onClick={() => void openAssetPicker("diagram")}>
                    <ImageIcon size={13} />插图
                  </button>
                  <button type="button" className="w-btn" onClick={() => void openAssetPicker("literature")}>
                    <BookOpen size={13} />引文
                  </button>
                  <button type="button" className="w-btn" onClick={() => void handleRunCheck()}>
                    <ShieldCheck size={13} />体检
                  </button>
                  <button
                    type="button"
                    className="w-btn"
                    title="导出无修订无批注的干净投稿版 exports/clean.docx"
                    onClick={() => void handleExportClean()}
                  >
                    <FileText size={13} />
                    {loaded.files.exports.includes("clean.docx") ? "更新 clean.docx" : "导出干净版"}
                  </button>
                  <button
                    type="button"
                    className="w-btn"
                    title={
                      loaded.record.pdfExportedAt
                        ? `上次导出：${formatShortTime(loaded.record.pdfExportedAt)}${loaded.record.pdfPageCount ? ` · 共 ${loaded.record.pdfPageCount} 页` : ""}`
                        : "导出投稿级 submission.pdf"
                    }
                    onClick={() => void handleExportPdf()}
                  >
                    <FileText size={13} />
                    导出 PDF{loaded.record.pdfPageCount ? ` (${loaded.record.pdfPageCount}p)` : ""}
                  </button>
                  {bridge.mode === "embedded" && (
                    <button
                      type="button"
                      className="w-btn"
                      title="在本机 Microsoft Word 或 WPS 中打开主稿 .docx"
                      onClick={() => void bridge.openInOs(loaded.docxPath)}
                    >
                      <ExternalLink size={13} />主稿 Word
                    </button>
                  )}
                  {bridge.mode === "embedded" && loaded.files.exports.includes("clean.docx") && (
                    <button
                      type="button"
                      className="w-btn"
                      title="打开 exports/clean.docx"
                      onClick={() => void bridge.openInOs(`${loaded.workspaceDir}/exports/clean.docx`)}
                    >
                      <ExternalLink size={13} />clean.docx
                    </button>
                  )}
                  {bridge.mode === "embedded" && loaded.files.exports.includes("submission.pdf") && (
                    <button
                      type="button"
                      className="w-btn"
                      title="打开投稿级 exports/submission.pdf"
                      onClick={() => void bridge.openInOs(`${loaded.workspaceDir}/exports/submission.pdf`)}
                    >
                      <ExternalLink size={13} />打开 PDF
                    </button>
                  )}
                  <button
                    type="button"
                    className="w-btn w-btn-primary"
                    disabled={saving || !dirty || Boolean(loaded.record.readOnly)}
                    onClick={() => void handleSave()}
                  >
                    <Save size={13} />
                    {saving ? "保存中…" : "保存"}
                  </button>
                </>
              )}
            </div>
          </header>

          <div className="w-body">
        <main
          className="w-canvas-wrap"
          onPointerDownCapture={overlayOpen ? () => setOverlayOpen(false) : undefined}
        >
          {loaded && docxBytes ? (
            <>
              <div className="w-editor-host" ref={editorHostRef}>
                <DocxEditor
                  key={`${loaded.record.key}:${docVersion}`}
                  document={docxBytes}
                  title={loaded.record.title}
                  fonts={EMPTY_FONTS}
                  localFonts="detect"
                  locale="zh-CN"
                  i18n={zhCN}
                  menu={false}
                  navigation={false}
                  author="作者"
                  colorMode={theme}
                  fontNotice={false}
                  onReady={(editor) => {
                    editorRef.current = editor;
                    setPageEditor(editor);
                    readyAtRef.current = Date.now();
                    savedRevisionRef.current = editor.getDocumentHandle().revision;
                    setDirty(false);
                    setZoomPct(Math.round((editor.getZoom() || 1) * 100));
                  }}
                  onChange={(change: DocumentChange) => {
                    if (change.source) return;
                    if (loadedRef.current?.record.readOnly) {
                      savedRevisionRef.current = change.revision;
                      return;
                    }
                    // 忽略编辑器初始化或大文档字体/分页重排触发的伪脏态，避免阻断 AI 磁盘热重载
                    if (!userInteractedRef.current || Date.now() - readyAtRef.current < 800) {
                      savedRevisionRef.current = change.revision;
                      return;
                    }
                    if (change.revision === savedRevisionRef.current) return;
                    setDirty(true);
                    scheduleAutoSave();
                  }}
                />
              </div>
              <div className="w-zoom-bar" aria-label="页面缩放">
                <button
                  type="button"
                  title="缩小 (Ctrl + -)"
                  onClick={() => applyZoom((editorRef.current?.getZoom() || 1) - 0.1)}
                >
                  <Minus size={12} />
                </button>
                <button
                  type="button"
                  className="w-zoom-pct"
                  title="点击恢复自适应页宽 (Ctrl + 0)"
                  onClick={() => applyZoom("auto")}
                >
                  {zoomPct}%
                </button>
                <button
                  type="button"
                  title="放大 (Ctrl + +)"
                  onClick={() => applyZoom((editorRef.current?.getZoom() || 1) + 0.1)}
                >
                  <Plus size={12} />
                </button>
              </div>
            </>
          ) : (
            <div className="w-empty">
              <div className="w-empty-badge">
                <RefreshCw size={20} className="w-spin" />
              </div>
              <h2>正在载入文稿…</h2>
              <p>正在解析 Word 主稿与章节大纲，请稍候。</p>
            </div>
          )}
        </main>
        {railOpen && loaded && (
          <aside className={railOverlay ? "w-rail is-overlay" : "w-rail"} aria-label="文稿工具">
            <SideRailHandle />
            <div className="w-rail-tabs-wrap">
              <div className="w-rail-tabs" role="tablist">
                <button
                  type="button"
                  className={railTab === "outline" ? "is-active" : ""}
                  onClick={() => setRailTab("outline")}
                >
                  大纲
                </button>
                <button
                  type="button"
                  className={railTab === "assets" ? "is-active" : ""}
                  onClick={() => setRailTab("assets")}
                >
                  资产{loaded.record.assetLinks.length ? `·${loaded.record.assetLinks.length}` : ""}
                </button>
                <button
                  type="button"
                  className={railTab === "review" ? "is-active" : ""}
                  onClick={() => setRailTab("review")}
                >
                  审校
                  {loaded.inspection.stats.revisionCount + loaded.inspection.stats.commentCount > 0
                    ? `·${loaded.inspection.stats.revisionCount + loaded.inspection.stats.commentCount}`
                    : ""}
                </button>
                <button
                  type="button"
                  className={railTab === "dossier" ? "is-active" : ""}
                  onClick={() => setRailTab("dossier")}
                >
                  档案
                </button>
              </div>
            </div>

            <div className="w-rail-scroll">
              {railTab === "outline" && (
                <>
                  <div className="w-card">
                    <div className="w-card-head">
                      <span>{loaded.record.fundingType || "中文科研文稿"}</span>
                      <span className="w-pill is-accent">{loaded.inspection.stats.chineseChars} 中文</span>
                    </div>
                    <div className="w-card-meta">
                      段落 {loaded.inspection.stats.paragraphCount} · 章节 {loaded.inspection.stats.headingCount} ·
                      配图 {loaded.inspection.stats.figureCount}
                    </div>
                  </div>
                  {loaded.inspection.outline.length === 0 ? (
                    <div className="w-card-meta" style={{ padding: 8 }}>
                      暂未识别到标题层级（使用 Heading 1/2 或「一、」「1.」开头的标题将自动汇总）。
                    </div>
                  ) : (
                    loaded.inspection.outline.map((node, idx) => (
                      <button
                        key={node.paragraphId}
                        type="button"
                        className={`w-outline-item ${activeOutlineId === node.paragraphId ? "is-active" : ""}`}
                        style={{ paddingLeft: 8 + (node.level - 1) * 12 }}
                        title={`跳转到：${node.title}`}
                        onClick={() => {
                          handleJumpToHeading(node, idx);
                          setOverlayOpen(false);
                        }}
                      >
                        <span>{node.title}</span>
                        <small>{node.charCount}字</small>
                      </button>
                    ))
                  )}
                </>
              )}

              {railTab === "assets" && (
                <>
                  <div className="w-card-actions">
                    <button type="button" className="w-btn" onClick={() => void openAssetPicker("diagram")}>
                      <ImageIcon size={12} />＋ 插入课题图示
                    </button>
                    <button type="button" className="w-btn" onClick={() => void openAssetPicker("literature")}>
                      <BookOpen size={12} />＋ 插入文献引文
                    </button>
                    <button
                      type="button"
                      className="w-btn"
                      onClick={() => void syncLinkedAssets(loaded, false).then(() => notify("已检测全部关联资产最新状态"))}
                    >
                      <RefreshCw size={12} />检测更新
                    </button>
                  </div>
                  {loaded.record.assetLinks.length === 0 ? (
                    <div className="w-card">
                      <div className="w-card-head">暂无跨插件活态血缘资产</div>
                      <div className="w-card-meta">
                        插入图示或引文后，可在这里打开源图或论文。修改源图并保存后，返回文稿即可同步更新。
                      </div>
                    </div>
                  ) : (
                    loaded.record.assetLinks.map((link) => {
                      const snap = liveAssets[link.uri];
                      const isStale = Boolean(
                        link.role === "figure" &&
                          snap?.revisionSha256 &&
                          link.embeddedSha256 &&
                          snap.revisionSha256 !== link.embeddedSha256,
                      );
                      return (
                        <div key={link.uri} className="w-card">
                          <div className="w-card-head">
                            <span className="w-card-title">
                              {link.role === "figure" ? <ImageIcon size={13} /> : <BookOpen size={13} />}
                              <span>
                                {link.label ? `${link.label} ` : ""}
                                {link.title}
                              </span>
                            </span>
                            {link.role === "figure" ? (
                              <span className={`w-pill ${isStale ? "is-warn" : "is-ok"}`}>
                                {isStale ? "源图已更新" : "已同步"}
                              </span>
                            ) : (
                              <span className="w-pill is-cite">文献</span>
                            )}
                          </div>
                          {link.formattedGb7714 && <div className="w-card-meta">{link.formattedGb7714}</div>}
                          <div className="w-card-meta">{link.uri}</div>
                          <div className="w-card-actions">
                            <button type="button" className="w-btn" onClick={() => void handleJumpToAsset(link)}>
                              <ExternalLink size={11} />
                              {link.role === "figure" ? "去「绘图」修改 ↗" : "去「文献」查看 ↗"}
                            </button>
                            {link.role === "figure" && isStale && (
                              <button
                                type="button"
                                className="w-btn w-btn-primary"
                                onClick={() => void handleManualHotSync(link)}
                              >
                                <RefreshCw size={11} />立即热同步
                              </button>
                            )}
                          </div>
                        </div>
                      );
                    })
                  )}
                </>
              )}

              {railTab === "review" && (
                <>
                  <div className="w-card-actions">
                    <button type="button" className="w-btn" onClick={() => setModal("comment")}>
                      <MessageSquare size={12} />＋ 添加批注
                    </button>
                    {loaded.inspection.revisions.length > 0 && (
                      <button
                        type="button"
                        className="w-btn w-btn-primary"
                        onClick={() => void handleResolveRevision("all", "accept")}
                      >
                        <Check size={12} />全部接受修订
                      </button>
                    )}
                  </div>

                  {checkReport && (
                    <div className="w-card">
                      <div className="w-card-head">
                        <span>五维体检报告</span>
                        <span className="w-pill">{checkReport.issues.length} 项</span>
                      </div>
                      {checkReport.issues.length === 0 ? (
                        <div className="w-card-meta">未发现结构缺失或套话问题。</div>
                      ) : (
                        checkReport.issues.map((iss, idx) => (
                          <div key={idx} className="w-card-meta">
                            [{iss.level === "warn" ? "注意" : "提示"}] {iss.message}
                          </div>
                        ))
                      )}
                    </div>
                  )}

                  {loaded.inspection.revisions.map((rev) => (
                    <div key={`${rev.kind}-${rev.id}`} className="w-card">
                      <div className="w-card-head">
                        <span>
                          {rev.kind === "ins" ? "＋ 插入" : "− 删除"} · {rev.paragraphId}
                        </span>
                        <span className="w-pill">{rev.author}</span>
                      </div>
                      <div className="w-card-meta" style={{ color: "var(--fg)" }}>
                        {rev.text}
                      </div>
                      <div className="w-card-actions">
                        <button
                          type="button"
                          className="w-btn w-btn-primary"
                          onClick={() => void handleResolveRevision(rev.id, "accept")}
                        >
                          <Check size={11} />接受
                        </button>
                        <button
                          type="button"
                          className="w-btn"
                          onClick={() => void handleResolveRevision(rev.id, "reject")}
                        >
                          <X size={11} />拒绝
                        </button>
                      </div>
                    </div>
                  ))}

                  {loaded.inspection.comments.map((c) => (
                    <div key={c.id} className="w-card">
                      <div className="w-card-head">
                        <span className="w-card-title">
                          <MessageSquare size={13} />
                          <span>{c.author}</span>
                        </span>
                        <span className="w-pill">{c.paragraphId || `#${c.id}`}</span>
                      </div>
                      <div className="w-card-meta" style={{ color: "var(--fg)" }}>
                        {c.text}
                      </div>
                      <div className="w-card-actions">
                        <button type="button" className="w-btn" onClick={() => void handleDeleteComment(c.id)}>
                          <Check size={11} />已解决
                        </button>
                      </div>
                    </div>
                  ))}

                  {loaded.inspection.revisions.length === 0 &&
                    loaded.inspection.comments.length === 0 &&
                    !checkReport && (
                      <div className="w-card-meta" style={{ padding: 8 }}>
                        暂无待处理的修订或批注。{bridge.mode === "embedded" && "可以在当前会话中请助手模拟函评或润色段落。"}
                      </div>
                    )}
                </>
              )}

              {railTab === "dossier" && (
                <>
                  {(() => {
                    const summary = docByKey.get(loaded.record.key);
                    const lin = summary?.lineage ?? [loaded.record.key];
                    if (lin.length <= 1) return null;
                    return (
                      <div className="w-card">
                        <div className="w-card-head">
                          <span className="w-card-title">
                            <History size={13} />
                            <span>版本演进链</span>
                          </span>
                          <span className="w-pill is-accent">
                            v{summary?.versionIndex ?? 1} / {lin.length}
                          </span>
                        </div>
                        <div className="w-card-versions">
                          {[...lin].reverse().map((vk) => {
                            const item = docByKey.get(vk);
                            const vNum = lin.indexOf(vk) + 1;
                            const isSelf = vk === loaded.record.key;
                            return (
                              <button
                                key={vk}
                                type="button"
                                className={`w-card-ver-row${isSelf ? " is-current" : ""}`}
                                disabled={isSelf}
                                onClick={() => void handleOpenDoc(vk)}
                              >
                                <span className="w-card-ver-tag">v{vNum}</span>
                                <span className="w-card-ver-title" title={item?.title || vk}>
                                  {item?.title || vk}
                                </span>
                                {isSelf && <span className="w-pill is-accent">当前</span>}
                              </button>
                            );
                          })}
                        </div>
                      </div>
                    );
                  })()}
                  <div className="w-card">
                    <div className="w-card-head">
                      <span>产物 Run 档案袋</span>
                      <span className="w-pill is-ok">{loaded.readmeExists ? "已建档" : "待建档"}</span>
                    </div>
                    <div className="w-card-meta">{loaded.workspaceDir}/</div>
                    <div className="w-card-actions">
                      {bridge.host?.openFile && (
                        <button
                          type="button"
                          className="w-btn"
                          onClick={() => void bridge.host!.openFile(loaded.readmePath)}
                        >
                          <FolderOpen size={12} />编辑 README.md
                        </button>
                      )}
                      {loaded.record.role !== "template" && (
                        <button
                          type="button"
                          className="w-btn"
                          onClick={() =>
                            void handleToggleArchive(
                              loaded.record.key,
                              Boolean(docByKey.get(loaded.record.key)?.archived),
                            )
                          }
                        >
                          {docByKey.get(loaded.record.key)?.archived ? (
                            <>
                              <ArchiveRestore size={12} />恢复至在写
                            </>
                          ) : (
                            <>
                              <Archive size={12} />归档此稿
                            </>
                          )}
                        </button>
                      )}
                    </div>
                  </div>
                  <div className="w-card">
                    <div className="w-card-head">
                      <span>子目录资产</span>
                      <Layers size={13} />
                    </div>
                    <div className="w-card-meta">
                      sources（指南/意见）：{loaded.files.sources.length} 项<br />
                      reviews（体检/函评）：{loaded.files.reviews.length} 项<br />
                      variants（备份/候选）：{loaded.files.variants.length} 项<br />
                      exports（PDF/投稿件）：{loaded.files.exports.length} 项
                    </div>
                    {bridge.host?.openFile &&
                      [...loaded.files.reviews.map((f) => `reviews/${f}`), ...loaded.files.sources.map((f) => `sources/${f}`)].map(
                        (rel) => (
                          <button
                            key={rel}
                            type="button"
                            className="w-outline-item"
                            onClick={() => void bridge.host!.openFile(`${loaded.workspaceDir}/${rel}`)}
                          >
                            <span>{rel}</span>
                            <small>打开</small>
                          </button>
                        ),
                      )}
                  </div>
                  {readmePreview && (
                    <div className="w-card">
                      <div className="w-card-head">README.md 摘录</div>
                      <pre
                        style={{
                          margin: 0,
                          whiteSpace: "pre-wrap",
                          fontSize: 11.5,
                          color: "var(--muted)",
                          maxHeight: 260,
                          overflow: "auto",
                        }}
                      >
                        {readmePreview.slice(0, 1400)}
                      </pre>
                    </div>
                  )}
                </>
              )}
            </div>
          </aside>
        )}
      </div>
        </>
      )}

      {/* 弹窗：新建文稿 */}
      {modal === "create" && (
        <div className="w-modal-backdrop" onClick={() => setModal(null)}>
          <div className="w-modal" onClick={(e) => e.stopPropagation()}>
            <h3>新建中文科研文稿（产物工作区）</h3>
            <label className="w-field">
              文稿标识（目录名，如 nsfc-2026-general）
              <input value={newKey} onChange={(e) => setNewKey(e.target.value)} />
            </label>
            <label className="w-field">
              文稿标题
              <input
                placeholder="例如：面向多尺度复杂系统的智能调控机理研究"
                value={newTitle}
                onChange={(e) => setNewTitle(e.target.value)}
                autoFocus
              />
            </label>
            <label className="w-field">
              文稿类型
              <select value={newType} onChange={(e) => setNewType(e.target.value as typeof newType)}>
                <option value="proposal">基金申请书（国自然 / 重点研发 / 省基金）</option>
                <option value="paper">中文期刊论文</option>
                <option value="thesis">学位论文</option>
                <option value="report">结题 / 研究报告</option>
              </select>
            </label>
            {newType === "proposal" && (
              <label className="w-field">
                申报类别
                <input value={newFunding} onChange={(e) => setNewFunding(e.target.value)} />
              </label>
            )}
            {templateDocs.length > 0 && (
              <label className="w-field">
                基于参考模板派生（可选）
                <select value={newFromDoc} onChange={(e) => setNewFromDoc(e.target.value)}>
                  <option value="">空白起步</option>
                  {templateDocs.map((t) => (
                    <option key={t.key} value={t.key}>
                      {t.title} ({t.key})
                    </option>
                  ))}
                </select>
              </label>
            )}
            {draftDocs.length > 0 && (
              <label className="w-field">
                升级自旧版文稿（可选，自动纳入版本演进链）
                <select value={newSupersedes} onChange={(e) => setNewSupersedes(e.target.value)}>
                  <option value="">独立新文稿</option>
                  {draftDocs.map((d) => (
                    <option key={d.key} value={d.key}>
                      {d.title} ({d.key})
                    </option>
                  ))}
                </select>
              </label>
            )}
            <div className="w-card-actions" style={{ justifyContent: "flex-end" }}>
              <button type="button" className="w-btn" onClick={() => setModal(null)}>
                取消
              </button>
              <button type="button" className="w-btn w-btn-primary" onClick={() => void handleCreateDoc()}>
                创建并打开
              </button>
            </div>
          </div>
        </div>
      )}

      {/* 弹窗：插入「绘图」活态图示 / 「文献」真引文 */}
      {(modal === "diagram" || modal === "literature") && (
        <div className="w-modal-backdrop" onClick={() => setModal(null)}>
          <div className="w-modal" onClick={(e) => e.stopPropagation()}>
            <h3>{modal === "diagram" ? "从「绘图」插入图示（支持同步更新）" : "从「文献」插入参考文献（GB/T 7714）"}</h3>
            <div className="w-field">
              <input
                type="search"
                placeholder={modal === "diagram" ? "搜索课题图示…" : "搜索课题论文…"}
                value={pickerQuery}
                onChange={(e) => setPickerQuery(e.target.value)}
                autoFocus
              />
            </div>
            {pickerLoading ? (
              <div className="w-card-meta">正在读取课题资产…</div>
            ) : filteredPickerItems.length === 0 ? (
              <div className="w-card-meta">
                {modal === "diagram" ? "暂无图示，可先去「绘图」创建。" : "暂无论文，可先去「文献」入库。"}
              </div>
            ) : (
              <div style={{ display: "flex", flexDirection: "column", gap: 6, maxHeight: 340, overflow: "auto" }}>
                {filteredPickerItems.map((item) => (
                  <div key={`${item.pluginId}:${item.key}`} className="w-card">
                    <div className="w-card-head">
                      <span>{item.title}</span>
                      <button
                        type="button"
                        className="w-btn w-btn-primary"
                        onClick={() =>
                          void (modal === "diagram" ? handleInsertDiagram(item) : handleInsertLiterature(item))
                        }
                      >
                        插入
                      </button>
                    </div>
                    <div className="w-card-meta">{item.relativeDir}</div>
                  </div>
                ))}
              </div>
            )}
            <div className="w-card-actions" style={{ justifyContent: "flex-end" }}>
              <button type="button" className="w-btn" onClick={() => setModal(null)}>
                关闭
              </button>
            </div>
          </div>
        </div>
      )}

      {/* 弹窗：添加原生 Word 批注 */}
      {modal === "comment" && loaded && (
        <div className="w-modal-backdrop" onClick={() => setModal(null)}>
          <div className="w-modal" onClick={(e) => e.stopPropagation()}>
            <h3>写入 Word 原生批注（不修改正文）</h3>
            <label className="w-field">
              目标段落
              <select value={commentPara} onChange={(e) => setCommentPara(e.target.value)}>
                {loaded.inspection.paragraphs
                  .filter((p) => p.text.trim())
                  .slice(0, 80)
                  .map((p) => (
                    <option key={p.id} value={p.id}>
                      {p.id} · {p.text.trim().slice(0, 34)}
                    </option>
                  ))}
              </select>
            </label>
            <label className="w-field">
              批注意见
              <textarea
                rows={3}
                placeholder="输入修改建议或待核对问题…"
                value={commentText}
                onChange={(e) => setCommentText(e.target.value)}
                autoFocus
              />
            </label>
            <div className="w-card-actions" style={{ justifyContent: "flex-end" }}>
              <button type="button" className="w-btn" onClick={() => setModal(null)}>
                取消
              </button>
              <button type="button" className="w-btn w-btn-primary" onClick={() => void handleAddComment()}>
                写入批注
              </button>
            </div>
          </div>
        </div>
      )}

      {toast && <div className={`w-toast ${toast.error ? "is-error" : ""}`}>{toast.text}</div>}
    </div>
  );
}
