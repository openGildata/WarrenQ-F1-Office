import "./style.css";
import "./selection.js";
import { setupAbout } from "./about";
import {
  FILE_TYPE,
  ONLYOFFICE_CONTAINER_CONFIG,
  ONLYOFFICE_EVENT_KEYS,
  initializeOnlyOffice,
  onlyOfficeManagerFactory,
  onlyofficeEventbus,
  type FileType,
  type OnlyOfficeManager,
} from "WarrenQ.Office.Web";

type DocKind = "word" | "excel" | "ppt";

type TabItem = {
  id: string;
  label: string;
  containerId: string;
  fileName: string;
  readOnly: boolean;
  docKind: DocKind;
  isNew: boolean;
};

type HostMessage =
  | { type: "ready" }
  | { type: "status"; text: string }
  | { type: "opened"; tabId: string; request: number; elapsedMs: number }
  | { type: "committed"; tabId: string; request: number }
  | { type: "readonly"; tabId: string; readOnly: boolean }
  | { type: "tab-changed"; tabId: string; fileName: string; readOnly: boolean }
  | { type: "tab-closed"; tabId: string }
  | { type: "dirty"; tabId: string; dirty: boolean }
  | { type: "save-request"; tabId: string }
  | { type: "user"; user: string }
  | { type: "error"; tabId?: string; request?: number; operation: string };

type HostCommand = {
  request?: number;
  type: string;
  url?: string;
  fileName?: string;
  tabId?: string;
  user?: string;
  readOnly?: boolean;
  background?: boolean;
};

const DOC_PRESETS: Record<
  DocKind,
  { label: string; badge: string; fileType: FileType; defaultFileName: string }
> = {
  word: {
    label: "Word",
    badge: "W",
    fileType: FILE_TYPE.DOCX,
    defaultFileName: "新建文档.docx",
  },
  excel: {
    label: "Excel",
    badge: "E",
    fileType: FILE_TYPE.XLSX,
    defaultFileName: "新建表格.xlsx",
  },
  ppt: {
    label: "PPT",
    badge: "P",
    fileType: FILE_TYPE.PPTX,
    defaultFileName: "新建演示.pptx",
  },
};

const statusEl = document.querySelector("#status") as HTMLElement;
const loadingEl = document.querySelector("#loading") as HTMLElement;
const tabBarEl = document.querySelector("#tab-bar") as HTMLElement;
const tabsEl = document.querySelector("#tabs") as HTMLElement;
const editorsEl = document.querySelector("#editors") as HTMLElement;
const emptyEl = document.querySelector("#empty") as HTMLElement;

tabsEl.addEventListener(
  "wheel",
  (event) => {
    if (Math.abs(event.deltaY) <= Math.abs(event.deltaX)) {
      return;
    }
    tabsEl.scrollLeft += event.deltaY;
    event.preventDefault();
  },
  { passive: false },
);

const tabs: TabItem[] = [];
const initialized = new Set<string>();
const opening = new Set<string>();
const dirtyUnsubs = new Map<string, () => void>();
let activeId = "";
let tabSeq = 0;
let initPromise: Promise<void> | null = null;
let currentUser = "用户";
let lastDirtyPosted: { tabId: string; dirty: boolean } | null = null;
let dirtyTimer: number | null = null;

let lastHostSaveAt = 0;

const onLoadingChange = ({ loading }: { loading: boolean }) => {
  setLoading(loading);
};

function readActiveDirty() {
  const tab = getTab();
  if (!tab) {
    return { tabId: "", dirty: false };
  }
  return {
    tabId: tab.id,
    dirty: !!onlyOfficeManagerFactory.get(tab.containerId)?.getEditor()?.isDirty(),
  };
}

function pushDirty(force = false) {
  const next = readActiveDirty();
  if (
    !force &&
    lastDirtyPosted &&
    lastDirtyPosted.tabId === next.tabId &&
    lastDirtyPosted.dirty === next.dirty
  ) {
    return;
  }
  lastDirtyPosted = next;
  postToHost({ type: "dirty", tabId: next.tabId, dirty: next.dirty });
}

function startDirtyWatch() {
  if (dirtyTimer !== null) {
    return;
  }
  dirtyTimer = window.setInterval(() => pushDirty(), 400);
}

function stopDirtyWatch() {
  if (dirtyTimer !== null) {
    window.clearInterval(dirtyTimer);
    dirtyTimer = null;
  }
}

async function watchTabDirty(tab: TabItem) {
  unwatchTabDirty(tab.id);
  const editor = onlyOfficeManagerFactory.get(tab.containerId)?.getEditor();
  if (!editor) {
    return;
  }

  try {
    const unsubscribe = await editor.subscribe({
      type: "asc_onDocumentModifiedChanged",
      fn: () => {
        pushDirty();
      },
    });
    if (typeof unsubscribe === "function") {
      dirtyUnsubs.set(tab.id, unsubscribe);
    }
  } catch (error) {
    console.warn("subscribe document modified failed", error);
  }
  pushDirty();
}

function unwatchTabDirty(tabId: string) {
  const unsubscribe = dirtyUnsubs.get(tabId);
  if (!unsubscribe) {
    return;
  }
  try {
    unsubscribe();
  } catch {
    // ignored
  }
  dirtyUnsubs.delete(tabId);
}

function isSaveShortcut(event: KeyboardEvent) {
  return (
    (event.ctrlKey || event.metaKey) &&
    !event.altKey &&
    event.key.toLowerCase() === "s"
  );
}

function requestHostSave() {
  const now = Date.now();
  if (now - lastHostSaveAt < 400) {
    return;
  }
  lastHostSaveAt = now;
  if (activeId && activeId === foreground && !getTab()?.readOnly) postToHost({ type: "save-request", tabId: activeId });
}

const sessionKey = location.hash.slice(1);
history.replaceState(null, "", location.pathname);
function api(path: string, init: RequestInit = {}) {
  const target = new URL(path, location.origin);
  if (target.origin !== location.origin || !target.pathname.startsWith("/api/")) {
    throw new Error("文档服务地址无效");
  }
  const headers = new Headers(init.headers);
  headers.set("X-Office-Session", sessionKey);
  return fetch(target, { ...init, headers, cache: "no-store", redirect: "error", credentials: "omit" });
}

// 事件顺序要与界面操作一致，避免历史保存状态覆盖当前状态。
let eventTail = Promise.resolve();
function postToHost(message: HostMessage) {
  if (["status", "loading", "user", "tab-closed", "tab-changed"].includes(message.type)) return;
  eventTail = eventTail.then(async () => {
    const response = await api("/api/event", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(message),
    });
    if (!response.ok) throw new Error("服务已断开");
  }).catch(() => {
    statusEl.textContent = "文档服务已断开";
  });
}

function sleep(ms: number) {
  return new Promise((resolve) => window.setTimeout(resolve, ms));
}

function createId() {
  return crypto.randomUUID().replace(/-/g, "").slice(0, 8);
}

function getPreset(docKind: DocKind) {
  return DOC_PRESETS[docKind];
}

function extensionOf(fileName: string) {
  return fileName.split(".").pop()?.toLowerCase() || "docx";
}

function fileTypeOf(fileName: string): FileType {
  const ext = extensionOf(fileName);
  if (["xlsx", "xls", "xlsm", "csv", "ods"].includes(ext)) {
    return FILE_TYPE.XLSX;
  }
  if (["pptx", "ppt", "pptm", "odp"].includes(ext)) {
    return FILE_TYPE.PPTX;
  }
  return FILE_TYPE.DOCX;
}

function docKindOf(fileName: string): DocKind {
  const fileType = fileTypeOf(fileName);
  if (fileType === FILE_TYPE.XLSX) return "excel";
  if (fileType === FILE_TYPE.PPTX) return "ppt";
  return "word";
}

function getTab(tabId?: string | null) {
  if (tabId) {
    return tabs.find((tab) => tab.id === tabId);
  }
  return tabs.find((tab) => tab.id === activeId);
}

function getActiveManager(): OnlyOfficeManager | undefined {
  const tab = getTab();
  return tab ? onlyOfficeManagerFactory.get(tab.containerId) : undefined;
}

function officeUser(name = currentUser) {
  const user = name.trim();
  return { id: user, name: user };
}

// 只在页面中调度编辑器。预开串行执行，已就绪文档切换无需等待转换器。
const pending = new Map<string, HostCommand>();
const desiredReadOnly = new Map<string, boolean>();
const closeDuringOpen = new Map<string, () => void>();
let foreground = "";
let importing = "";
let backgroundTimer: number | undefined;
const tabActions = new Map<string, Promise<void>>();

function reportFailure(command: HostCommand) {
  if (command.tabId && !desiredReadOnly.has(command.tabId)) return;
  setLoading(false);
  setStatus("文档操作失败");
  postToHost({ type: "error", tabId: command.tabId, request: command.request, operation: command.type });
}

function serial(tabId: string, command: HostCommand, action: () => Promise<void>) {
  const task = (tabActions.get(tabId) ?? Promise.resolve()).then(async () => {
    if (desiredReadOnly.has(tabId)) await action();
  }).catch(() => reportFailure(command)).finally(() => {
    if (tabActions.get(tabId) === task) tabActions.delete(tabId);
  });
  tabActions.set(tabId, task);
}

async function syncMode(id: string) {
  const tab = getTab(id);
  const desired = desiredReadOnly.get(id);
  if (tab && initialized.has(id) && desired !== undefined && tab.readOnly !== desired) {
    await applyReadOnly(id, desired);
  }
}

function onAvailable(command: HostCommand, elapsedMs: number) {
  const id = command.tabId!;
  serial(id, command, async () => {
    if (foreground === id) await activateTab(id, false);
    await syncMode(id);
    if (!desiredReadOnly.has(id)) return;
    postToHost({ type: "opened", tabId: id, request: command.request, elapsedMs });
    if (foreground === id) pushDirty(true);
  });
}

function pump() {
  window.clearTimeout(backgroundTimer);
  if (importing) return;
  const current = pending.get(foreground);
  if (current) {
    void importDocument(current);
  } else if (pending.size) {
    backgroundTimer = window.setTimeout(() => {
      const job = pending.values().next().value;
      if (job && !importing) void importDocument(job);
    }, 800);
  }
}

async function importDocument(command: HostCommand) {
  const id = command.tabId!;
  importing = id;
  const start = performance.now();
  try {
    await openFromUrl(command.url!, command.fileName!, id, desiredReadOnly.get(id), foreground !== id);
    const latest = pending.get(id);
    if (latest) onAvailable(latest, Math.round(performance.now() - start));
  } catch {
    const latest = pending.get(id);
    if (latest) reportFailure(latest);
    closeTab(id);
    desiredReadOnly.delete(id);
  } finally {
    pending.delete(id);
    importing = "";
    pump();
  }
}

function editorFrame(tab: TabItem) {
  const pane = document.querySelector('.tab-pane[data-tab-id="' + tab.id + '"]');
  return pane?.querySelector<HTMLIFrameElement>('iframe[name="frameEditor"]');
}

function commitCell(tabId: string) {
  const tab = getTab(tabId);
  if (!tab || !initialized.has(tab.id)) throw new Error("文档尚未就绪");
  if (tab.docKind !== "excel") return;
  const frame = editorFrame(tab);
  const editor = (frame?.contentWindow as any)?.Asc?.editor;
  if (!editor || editor.asc_closeCellEditor() === false) throw new Error("单元格无法提交");
  if (editor.asc_isDocumentModified()) postToHost({ type: "dirty", tabId, dirty: true });
}

function dispatch(command: HostCommand) {
  if (command.type === "setUser") {
    setUser(command.user);
    return;
  }
  const id = command.tabId;
  if (!id || !/^[A-Za-z0-9_-]{1,64}$/.test(id)) throw new Error("无效文档编号");
  switch (command.type) {
    case "open":
      if (!command.url || !command.fileName) throw new Error("文档信息不完整");
      if (!command.background) foreground = id;
      desiredReadOnly.set(id, command.readOnly ?? true);
      if (initialized.has(id)) onAvailable(command, 0);
      else pending.set(id, command);
      pump();
      break;
    case "close":
      if (foreground === id) foreground = "";
      pending.delete(id);
      desiredReadOnly.delete(id);
      closeDuringOpen.get(id)?.();
      closeTab(id);
      pump();
      break;
    case "readonly":
      if (!desiredReadOnly.has(id)) break;
      desiredReadOnly.set(id, command.readOnly ?? true);
      if (initialized.has(id)) serial(id, command, () => syncMode(id));
      break;
    case "commit":
      serial(id, command, async () => {
        commitCell(id);
        postToHost({ type: "committed", tabId: id, request: command.request });
      });
      break;
    case "save":
      serial(id, command, async () => {
        commitCell(id);
        await saveDocumentCore(id, command.request!);
      });
      break;
    default:
      throw new Error("不支持的文档操作");
  }
}

async function listenCommands() {
  while (true) {
    try {
      const response = await api("/api/command");
      if (response.status === 204) continue;
      if (!response.ok) throw new Error("文档服务未就绪");
      const command = await response.json() as HostCommand;
      try { dispatch(command); } catch { reportFailure(command); }
    } catch {
      await sleep(1000);
    }
  }
}

function setStatus(text: string) {
  statusEl.textContent = text;
  postToHost({ type: "status", text });
}

function setLoading(loading: boolean, text = "正在打开文档…") {
  loadingEl.textContent = text;
  loadingEl.classList.toggle("hidden", !loading);
}

function notifyTabChanged(tab: TabItem) {
  postToHost({
    type: "tab-changed",
    tabId: tab.id,
    fileName: tab.fileName,
    readOnly: tab.readOnly,
  });
  pushDirty(true);
}

function renderTabBar() {
  tabBarEl.classList.toggle("hidden", tabs.length === 0);
  emptyEl.classList.toggle("hidden", tabs.length > 0);
  tabsEl.replaceChildren();
  for (const tab of tabs) {
    const preset = getPreset(tab.docKind);
    const item = document.createElement("div");
    item.className = `tab${tab.id === activeId ? " active" : ""}`;
    item.dataset.tabId = tab.id;

    const button = document.createElement("button");
    button.type = "button";
    button.className = "tab-button";
    button.title = tab.fileName;
    button.innerHTML = `<span class="tab-badge">${preset.badge}</span><span class="tab-label"></span>`;
    button.querySelector(".tab-label")!.textContent = tab.label;
    button.addEventListener("click", () => {
      void activateTab(tab.id, true);
    });
    item.append(button);

    const close = document.createElement("button");
    close.type = "button";
    close.className = "tab-close";
    close.setAttribute("aria-label", `关闭 ${tab.label}`);
    close.textContent = "×";
    close.addEventListener("click", (event) => {
      event.stopPropagation();
      closeTab(tab.id);
    });
    item.append(close);

    tabsEl.append(item);
  }
}

function updatePaneVisibility() {
  for (const pane of editorsEl.querySelectorAll<HTMLElement>(".tab-pane")) {
    pane.classList.toggle("active", pane.dataset.tabId === activeId);
  }
}

async function waitForContainer(containerId: string) {
  for (let i = 0; i < 60; i += 1) {
    if (document.getElementById(containerId)) {
      return;
    }
    await new Promise<void>((resolve) => {
      window.requestAnimationFrame(() => resolve());
    });
  }
  throw new Error(`编辑器容器未就绪：${containerId}`);
}

function ensureTabHost(tab: TabItem) {
  if (document.getElementById(tab.containerId)) {
    return;
  }

  const pane = document.createElement("div");
  pane.className = "tab-pane";
  pane.dataset.tabId = tab.id;

  const host = document.createElement("div");
  host.className = ONLYOFFICE_CONTAINER_CONFIG.PARENT_CLASS_NAME;
  host.dataset.onlyofficeContainerId = tab.containerId;

  const editor = document.createElement("div");
  editor.id = tab.containerId;
  host.append(editor);
  pane.append(host);
  editorsEl.append(pane);
}

function addTab(
  docKind: DocKind,
  options?: { id?: string; fileName?: string; label?: string; isNew?: boolean },
) {
  const existing = options?.id ? tabs.find((tab) => tab.id === options.id) : undefined;
  if (existing) {
    if (options.fileName) {
      existing.fileName = options.fileName;
      existing.label = options.label ?? options.fileName;
      existing.isNew = options.isNew ?? existing.isNew;
      existing.docKind = docKind;
    }
    ensureTabHost(existing);
    renderTabBar();
    return existing;
  }

  tabSeq += 1;
  const preset = getPreset(docKind);
  const id = options?.id ?? createId();
  const fileName = options?.fileName ?? preset.defaultFileName;
  const tab: TabItem = {
    id,
    label: options?.label ?? (options?.fileName ? options.fileName : `${preset.label} ${tabSeq}`),
    containerId: `tab-editor-${id}`,
    fileName,
    readOnly: false,
    docKind,
    isNew: options?.isNew ?? !options?.fileName,
  };
  tabs.push(tab);
  ensureTabHost(tab);
  renderTabBar();
  return tab;
}

async function activateTab(tabId: string, notify: boolean) {
  const tab = tabs.find((item) => item.id === tabId);
  if (!tab) {
    return;
  }

  activeId = tabId;
  renderTabBar();
  updatePaneVisibility();

  if (!initialized.has(tab.id) && !opening.has(tab.id)) {
    await openTabEditor(tab);
  }

  if (notify) {
    notifyTabChanged(tab);
  }
}

async function openTabEditor(
  tab: TabItem,
  document?: { fileName: string; file?: File; isNew?: boolean },
) {
  opening.add(tab.id);
  // 创建实例早于文档就绪。只接收本页签的事件，避免后台预开抢先触发。
  let resolveReady: () => void;
  const ready = new Promise<void>((resolve) => { resolveReady = resolve; });
  const onReady = ({ instanceId }: { instanceId?: string }) => {
    if (instanceId === tab.containerId) resolveReady();
  };
  let timeout: number | undefined;
  onlyofficeEventbus.on(ONLYOFFICE_EVENT_KEYS.DOCUMENT_READY, onReady);
  try {
    closeDuringOpen.set(tab.id, resolveReady);
    await waitForContainer(tab.containerId);
    if (!getTab(tab.id)) return;
    const preset = getPreset(tab.docKind);
    await onlyOfficeManagerFactory.open(
      {
        containerId: tab.containerId,
        fileType: preset.fileType,
        defaultFileName: preset.defaultFileName,
        readOnly: tab.readOnly,
        lang: "zh",
        user: officeUser(),
      },
      {
        fileName: document?.fileName ?? tab.fileName,
        file: document?.file,
        isNew: document?.isNew ?? (document?.file ? false : tab.isNew),
        readOnly: tab.readOnly,
      },
    );
    await Promise.race([ready, new Promise<never>((_, reject) => {
      timeout = window.setTimeout(() => reject(new Error("等待文档就绪超时")), 90000);
    })]);
    if (!getTab(tab.id)) return;
    setupAbout(editorFrame(tab)?.contentDocument);
    initialized.add(tab.id);
    await watchTabDirty(tab);
  } finally {
    closeDuringOpen.delete(tab.id);
    window.clearTimeout(timeout);
    onlyofficeEventbus.off(ONLYOFFICE_EVENT_KEYS.DOCUMENT_READY, onReady);
    opening.delete(tab.id);
  }
}

function closeTab(tabId: string) {
  const index = tabs.findIndex((tab) => tab.id === tabId);
  if (index < 0) {
    return;
  }

  const [tab] = tabs.splice(index, 1);
  unwatchTabDirty(tab.id);
  // 关闭由外部宿主确认，避免已处理的文档重复弹出浏览器卸载提示。
  const release = (win: Window) => {
    try {
      win.onbeforeunload = null;
      win.document.querySelectorAll("iframe").forEach(f => { if (f.contentWindow) release(f.contentWindow); });
    } catch { /* 只处理同源编辑器。 */ }
  };
  window.onbeforeunload = null;
  document.querySelector('.tab-pane[data-tab-id="' + tab.id + '"]')?.querySelectorAll("iframe")
    .forEach(f => { if (f.contentWindow) release(f.contentWindow); });
  onlyOfficeManagerFactory.destroy(tab.containerId);
  initialized.delete(tab.id);
  opening.delete(tab.id);
  document.querySelector(`.tab-pane[data-tab-id="${tab.id}"]`)?.remove();
  postToHost({ type: "tab-closed", tabId: tab.id });

  if (activeId === tabId) activeId = "";
  renderTabBar();
  updatePaneVisibility();
  pushDirty(true);
}

async function initialize() {
  if (initPromise) {
    return initPromise;
  }

  initPromise = (async () => {
    setStatus("正在加载编辑器界面…");
    setLoading(true, "正在加载编辑器界面…");

    onlyofficeEventbus.on(ONLYOFFICE_EVENT_KEYS.LOADING_CHANGE, onLoadingChange);
    await initializeOnlyOffice();
    startDirtyWatch();
    setLoading(false);
    renderTabBar();
    setStatus("编辑器已就绪，请用顶部「打开」选择本地文件。");
    postToHost({ type: "ready" });
  })();

  return initPromise;
}

async function ensureX2tReady() {
  setStatus("正在准备本地文档转换引擎…");
  setLoading(true, "正在准备本地文档转换引擎…");
  const response = await api("/api/x2t-ready");
  if (!response.ok) {
    throw new Error("找不到本地文档转换引擎，请检查 Office 组件是否完整");
  }
}

async function openFromUrl(
  url: string,
  fileName: string,
  tabId?: string,
  readOnly?: boolean,
  background = false,
) {
  await initialize();
  const started = performance.now();
  const tab = addTab(docKindOf(fileName), {
    id: tabId,
    fileName,
    label: fileName,
    isNew: false,
  });
  if (typeof readOnly === "boolean") {
    tab.readOnly = readOnly;
  }
  opening.add(tab.id);
  try {
    if (!background) await activateTab(tab.id, false);
    await ensureX2tReady();
    setStatus(`正在转换并打开 ${fileName}`);
    setLoading(true, `正在转换 ${fileName}…`);
    const response = await api(url);
    if (!response.ok) {
      const detail = (await response.text()).trim();
      throw new Error(
        detail
          ? `读取本地文件失败：HTTP ${response.status} ${detail}`
          : `读取本地文件失败：HTTP ${response.status}`,
      );
    }

    const blob = await response.blob();
    const file = new File([blob], fileName, {
      type: blob.type || "application/octet-stream",
    });
    if (!getTab(tab.id)) return;
    await openTabEditor(tab, { fileName, file, isNew: false });
    const elapsedMs = Math.round(performance.now() - started);
    setLoading(false);
    setStatus(`已打开 ${fileName}（${elapsedMs} ms）`);
    if (activeId === tab.id) notifyTabChanged(tab);
    pushDirty(true);
  } finally {
    opening.delete(tab.id);
  }
}

async function saveDocumentCore(tabId: string, request: number) {
  const tab = getTab(tabId);
  if (!tab) {
    throw new Error("没有可保存的页签");
  }
  if (!initialized.has(tab.id)) {
    await openTabEditor(tab);
  }
  const manager = onlyOfficeManagerFactory.get(tab.containerId);
  if (!manager) {
    throw new Error("编辑器尚未就绪");
  }

  setLoading(true, "正在保存到本地文件…");
  try {
    const result = await manager.exportAsBlob(document.querySelector('meta[name="allow-xlsx-copy"]') !== null);
    if (result.isOriginalFileFallback) throw new Error("文档超出转换限制，已保留原件");
    const response = await api(`/api/save?tabId=${encodeURIComponent(tab.id)}&request=${request}`, {
      method: "POST",
      headers: {
        "Content-Type": result.blob.type || "application/octet-stream",
      },
      body: result.blob,
    });
    if (!response.ok) {
      throw new Error((await response.text()) || `保存失败：HTTP ${response.status}`);
    }
    setStatus("已保存到本地文件");
    pushDirty(true);
  } finally {
    setLoading(false);
  }
}

async function applyReadOnly(tabId: string | undefined, readOnly: boolean) {
  const tab = getTab(tabId);
  if (!tab) {
    throw new Error("没有可切换的页签");
  }
  if (!initialized.has(tab.id)) {
    await openTabEditor(tab);
  }
  const manager = onlyOfficeManagerFactory.get(tab.containerId);
  if (!manager) {
    throw new Error("编辑器尚未就绪");
  }

  await manager.setReadOnly(readOnly);
  tab.readOnly = manager.getReadOnly();
  renderTabBar();
  setStatus(tab.readOnly ? "当前为只读模式" : "当前为编辑模式");
  postToHost({ type: "readonly", tabId: tab.id, readOnly: tab.readOnly });
  return tab.readOnly;
}

function setUser(name?: string) {
  const user = (name ?? "").trim();
  if (!user) {
    throw new Error("用户名不能为空");
  }

  currentUser = user;
  const office = officeUser(user);
  for (const tab of tabs) {
    onlyOfficeManagerFactory.get(tab.containerId)?.setUser(office);
  }
  setStatus(`已设置用户：${user}`);
  postToHost({ type: "user", user });
}

window.__officeHost = {
  isReady: () => !!getActiveManager()?.isReady(),
  isDirty: () => readActiveDirty().dirty,
};

window.addEventListener("office-host-save", () => {
  requestHostSave();
});

window.addEventListener(
  "keydown",
  (event) => {
    if (!isSaveShortcut(event)) {
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    requestHostSave();
  },
  true,
);

window.addEventListener("beforeunload", () => {
  stopDirtyWatch();
  onlyofficeEventbus.off(ONLYOFFICE_EVENT_KEYS.LOADING_CHANGE, onLoadingChange);
  onlyOfficeManagerFactory.destroyAll();
});

initialize().then(listenCommands).catch((error) => {
  const message = error instanceof Error ? error.message : String(error);
  setLoading(false);
  setStatus(`初始化失败：${message}`);
  postToHost({ type: "error", operation: "initialize" });
  console.error(error);
});
