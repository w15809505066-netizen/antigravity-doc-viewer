import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import * as pdfjsWorker from 'pdfjs-dist/legacy/build/pdf.worker.mjs';
import { renderAsync } from 'docx-preview';

// Run PDF.js worker in-thread (no Web Worker / no fetch) so it works under strict MCP App CSP.
(globalThis as Record<string, unknown>).pdfjsWorker = pdfjsWorker;

interface SidecarBridge {
  conversationId?: string;
  fetch: (url: string, options?: RequestInit) => Promise<Response>;
  getWorkspaceUris?: () => Promise<string[]>;
  onWorkspaceChange?: (listener: (uris: string[]) => void) => () => void;
  agent?: {
    sendMessage: (message: string, convId?: string) => Promise<unknown>;
  };
}

declare global {
  interface Window {
    sidecar?: SidecarBridge;
    __sidecarReady?: boolean;
    __ANTIGRAVITY_SIDECAR_SEARCH__?: string;
    __ANTIGRAVITY_SIDECAR_CONFIG__?: Record<string, unknown>;
  }
}

interface DirEntry {
  name: string;
  path: string;
  isDir: boolean;
  ext?: string;
  size?: number;
  mtime?: number;
}

interface RecentFile {
  path: string;
  name: string;
  ext: string;
  openedAt: number;
}

interface QuickDir {
  label: string;
  path: string;
}

interface CurrentDoc {
  name: string;
  ext: 'pdf' | 'docx';
  path?: string;
  size: number;
  bytes: Uint8Array;
}

interface ConversationDoc {
  path: string;
  name: string;
  ext: string;
  size: number;
  mtime: number;
  source: 'uploaded' | 'artifact' | 'mentioned';
}

interface OpenWithApp {
  id: string;
  name: string;
  icon: string;
  path?: string;
}

const MIN_ZOOM = 0.35;
const MAX_ZOOM = 3.5;

const app = new App({ name: 'Doc Viewer', version: '1.1.0' }, {});
const isSidecarMode = typeof window.sidecar === 'object' && window.sidecar !== null;

// State
let currentDoc: CurrentDoc | null = null;
let pdfDoc: pdfjsLib.PDFDocumentProxy | null = null;
let pdfPageCount = 0;
let pdfCurrentPage = 1;
let pdfRenderedScale = 1.0;
let zoomScale = 1.0;
let fitWidth = true;
let wheelZoomMode = false;
let browserOpen = true;
let currentDir = '';
let parentDir: string | null = null;
let dirEntries: DirEntry[] = [];
let convFiles: ConversationDoc[] = [];
let recentFiles: RecentFile[] = [];
let quickDirs: QuickDir[] = [];
let workspaceDirs: QuickDir[] = [];
let canSendMessage = false;
let backendReady = false;
let activeObserver: IntersectionObserver | null = null;
let docxBaseWidth = 794;
let docxBaseHeight = 1123;
let pdfZoomCommitTimer: number | undefined;

// --- Reliable Theme Luminance Detection (prevents white-on-white or black-on-black) ---
function detectThemeFromBg(rawBg?: string): 'light' | 'dark' {
  const probe = document.createElement('div');
  probe.style.display = 'none';
  probe.style.color = rawBg || 'var(--color-background-primary, var(--background, #ffffff))';
  document.body.appendChild(probe);
  const computed = getComputedStyle(probe).color;
  probe.remove();

  const m = computed.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/);
  if (m) {
    const r = Number(m[1]) / 255;
    const g = Number(m[2]) / 255;
    const b = Number(m[3]) / 255;
    const luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b;
    return luminance < 0.45 ? 'dark' : 'light';
  }
  return 'light';
}

function syncEffectiveTheme(explicitTheme?: string) {
  const mode =
    explicitTheme === 'dark' || explicitTheme === 'light'
      ? explicitTheme
      : detectThemeFromBg();
  document.documentElement.dataset.theme = mode;
  // Override preload.js inline body color/background so inherited text always matches our surface
  document.body.style.background = 'var(--bg-primary)';
  document.body.style.color = 'var(--text-primary)';
}

syncEffectiveTheme();
window.addEventListener('message', (event) => {
  if (event.data?.type === 'theme-change') {
    // Wait one microtask so preload.js finishes applying CSS variables
    queueMicrotask(() => syncEffectiveTheme());
  }
});

// Build DOM skeleton
const root = document.getElementById('root')!;
root.innerHTML = `
  <div class="header-wrap">
    <div class="toolbar">
      <button id="btn-toggle-browser" class="btn btn-icon btn-active" title="展开/收起文件列表">📁</button>
      <div class="doc-title-wrap">
        <span id="doc-badge" class="badge" style="display:none"></span>
        <span id="doc-title" class="doc-title">文档预览 (PDF / Word)</span>
      </div>
      <div class="toolbar-group">
        <button id="btn-pick-file" class="btn" title="从本地选择 PDF 或 Word 文件">打开文件</button>
        <button id="btn-reveal-loc" class="btn" style="display:none" title="在访达 / 文件资源管理器中查看文件所在位置">📍 所在位置</button>
        <div id="open-ext-wrap" class="dropdown-wrap" style="display:none">
          <button id="btn-open-ext" class="btn" title="选择本机软件打开此文档">在其他应用中打开 ▾</button>
          <div id="open-ext-menu" class="dropdown-menu"></div>
        </div>
        <button id="btn-ask-ai" class="btn btn-primary" style="display:none" title="发送此文档给 AI 总结或分析">发给 AI</button>
      </div>
      <input id="file-input" type="file" accept=".pdf,.docx" style="display:none" />
    </div>

    <div id="controls-bar" class="toolbar toolbar-controls" style="display:none">
      <div id="pdf-controls" class="toolbar-group" style="display:none">
        <button id="btn-prev" class="btn btn-icon" title="上一页">‹</button>
        <input id="page-input" class="page-input" type="number" min="1" value="1" />
        <span id="page-total" class="page-total">/ 0</span>
        <button id="btn-next" class="btn btn-icon" title="下一页">›</button>
      </div>

      <div id="zoom-controls" class="toolbar-group" style="display:none">
        <button id="btn-zoom-out" class="btn btn-icon" title="缩小 (⌘/Ctrl + 滚轮向下)">−</button>
        <input id="zoom-slider" class="zoom-slider" type="range" min="35" max="350" step="5" value="100" title="拖动缩放" />
        <span id="zoom-label" class="zoom-label">100%</span>
        <button id="btn-zoom-in" class="btn btn-icon" title="放大 (⌘/Ctrl + 滚轮向上)">+</button>
        <button id="btn-fit" class="btn btn-active" title="适应宽度">适宽</button>
        <button id="btn-wheel-zoom" class="btn" title="开启后直接滚动鼠标滚轮即可缩放（不按 Ctrl/⌘ 也能缩放）">🖱️ 滚轮缩放</button>
      </div>
    </div>
  </div>

  <div class="main">
    <aside id="browser-pane" class="browser-pane">
      <form id="path-form" class="path-bar">
        <input id="path-input" class="path-input" type="text" placeholder="输入文件或文件夹路径 (如 ~/Desktop/report.pdf 或 C:\Users\...\doc.docx)..." />
        <button type="submit" class="btn">打开</button>
      </form>
      <div id="quick-dirs" class="quick-dirs"></div>
      <div class="browser-scroll">
        <div id="dropzone" class="dropzone">
          <div class="dropzone-title">拖拽 PDF 或 Word (.docx) 到此处预览</div>
          <div class="dropzone-sub">或点击选择本地文件 · 支持鼠标滚轮 / 触控板捏合缩放与拖拽平移</div>
        </div>
        <div id="conv-section" style="display:none">
          <div class="section-title">
            <span>📌 当前对话中的文档</span>
            <button id="btn-refresh-conv" class="btn" style="height:20px;font-size:11px;padding:0 6px">刷新</button>
          </div>
          <div id="conv-list" class="file-list"></div>
        </div>
        <div id="recent-section" style="display:none">
          <div class="section-title">最近打开</div>
          <div id="recent-list" class="file-list"></div>
        </div>
        <div class="section-title">
          <span id="dir-label">文件列表</span>
          <button id="btn-dir-up" class="btn" style="height:20px;font-size:11px;padding:0 6px;display:none">↑ 上一级</button>
        </div>
        <div id="dir-list" class="file-list"></div>
      </div>
    </aside>

    <section id="viewer-pane" class="viewer-pane hidden">
      <div id="viewer-content" class="viewer-content"></div>
    </section>
  </div>

  <footer id="status-bar" class="status-bar" style="display:none">
    <span id="zoom-hint" class="status-bar-text">⌘/Ctrl + 滚轮缩放 · 触控板捏合 · 双击放大 · 拖拽平移</span>
    <button id="btn-hide-hint" class="status-bar-close" title="隐藏操作提示">✕</button>
  </footer>

  <div id="drag-overlay" class="drag-overlay">
    <div class="drag-overlay-card">释放鼠标立即预览 PDF / Word 文档</div>
  </div>
`;

// DOM refs
const btnToggleBrowser = document.getElementById('btn-toggle-browser') as HTMLButtonElement;
const docBadge = document.getElementById('doc-badge') as HTMLSpanElement;
const docTitle = document.getElementById('doc-title') as HTMLSpanElement;
const controlsBar = document.getElementById('controls-bar') as HTMLDivElement;
const pdfControls = document.getElementById('pdf-controls') as HTMLDivElement;
const btnPrev = document.getElementById('btn-prev') as HTMLButtonElement;
const btnNext = document.getElementById('btn-next') as HTMLButtonElement;
const pageInput = document.getElementById('page-input') as HTMLInputElement;
const pageTotal = document.getElementById('page-total') as HTMLSpanElement;
const zoomControls = document.getElementById('zoom-controls') as HTMLDivElement;
const btnZoomOut = document.getElementById('btn-zoom-out') as HTMLButtonElement;
const btnZoomIn = document.getElementById('btn-zoom-in') as HTMLButtonElement;
const zoomSlider = document.getElementById('zoom-slider') as HTMLInputElement;
const btnFit = document.getElementById('btn-fit') as HTMLButtonElement;
const btnWheelZoom = document.getElementById('btn-wheel-zoom') as HTMLButtonElement;
const zoomLabel = document.getElementById('zoom-label') as HTMLSpanElement;
const btnPickFile = document.getElementById('btn-pick-file') as HTMLButtonElement;
const btnRevealLoc = document.getElementById('btn-reveal-loc') as HTMLButtonElement;
const openExtWrap = document.getElementById('open-ext-wrap') as HTMLDivElement;
const btnOpenExt = document.getElementById('btn-open-ext') as HTMLButtonElement;
const openExtMenu = document.getElementById('open-ext-menu') as HTMLDivElement;
const btnAskAi = document.getElementById('btn-ask-ai') as HTMLButtonElement;
const fileInput = document.getElementById('file-input') as HTMLInputElement;
const browserPane = document.getElementById('browser-pane') as HTMLElement;
const pathForm = document.getElementById('path-form') as HTMLFormElement;
const pathInput = document.getElementById('path-input') as HTMLInputElement;
const quickDirsEl = document.getElementById('quick-dirs') as HTMLDivElement;
const dropzone = document.getElementById('dropzone') as HTMLDivElement;
const convSection = document.getElementById('conv-section') as HTMLDivElement;
const convListEl = document.getElementById('conv-list') as HTMLDivElement;
const btnRefreshConv = document.getElementById('btn-refresh-conv') as HTMLButtonElement;
const recentSection = document.getElementById('recent-section') as HTMLDivElement;
const recentListEl = document.getElementById('recent-list') as HTMLDivElement;
const dirLabel = document.getElementById('dir-label') as HTMLSpanElement;
const btnDirUp = document.getElementById('btn-dir-up') as HTMLButtonElement;
const dirListEl = document.getElementById('dir-list') as HTMLDivElement;
const viewerPane = document.getElementById('viewer-pane') as HTMLElement;
const viewerContent = document.getElementById('viewer-content') as HTMLDivElement;
const statusBar = document.getElementById('status-bar') as HTMLElement;
const zoomHint = document.getElementById('zoom-hint') as HTMLSpanElement;
const btnHideHint = document.getElementById('btn-hide-hint') as HTMLButtonElement;
let hintDismissed = false;
const dragOverlay = document.getElementById('drag-overlay') as HTMLDivElement;

function getPathBasename(p: string): string {
  const parts = p.split(/[\\/]/).filter(Boolean);
  return parts.pop() || p || 'document';
}

function getPathParent(p: string): string | undefined {
  const idx = Math.max(p.lastIndexOf('/'), p.lastIndexOf('\\'));
  if (idx < 0) return undefined;
  if (idx === 0) return '/';
  const parent = p.slice(0, idx);
  // Keep trailing slash for Windows drive root like C:
  return /^[A-Za-z]:$/.test(parent) ? `${parent}\\` : parent;
}

function fileUriToLocalPath(uri: string): string {
  let p = decodeURIComponent(uri.replace(/^file:\/\//i, ''));
  if (/^\/[A-Za-z]:[\\/]/.test(p)) {
    p = p.slice(1);
  }
  return p;
}

function formatSize(bytes?: number): string {
  if (!bytes || bytes < 0) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function base64ToUint8Array(base64: string): Uint8Array {
  const bin = atob(base64);
  const len = bin.length;
  const out = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function clampZoom(v: number): number {
  return Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, Math.round(v * 1000) / 1000));
}

function updatePanCursor() {
  const canPan =
    Boolean(currentDoc) &&
    (viewerPane.scrollWidth > viewerPane.clientWidth + 4 ||
      viewerPane.scrollHeight > viewerPane.clientHeight + 4);
  viewerPane.classList.toggle('can-pan', canPan);
}

function updateZoomControls() {
  const pct = Math.round(zoomScale * 100);
  zoomLabel.textContent = `${pct}%`;
  zoomSlider.value = String(Math.max(35, Math.min(350, pct)));
  btnFit.classList.toggle('btn-active', fitWidth);
  btnWheelZoom.classList.toggle('btn-active', wheelZoomMode);
  zoomHint.textContent = wheelZoomMode
    ? '滚轮缩放已开启 · 直接滚轮缩放 · 双击复原 · 拖拽平移'
    : '⌘/Ctrl + 滚轮缩放 · 触控板捏合 · 双击放大 · 拖拽平移';
  updatePanCursor();
}

function updateLayout() {
  if (!currentDoc) {
    browserPane.classList.remove('sidebar-mode', 'hidden');
    viewerPane.classList.add('hidden');
    btnToggleBrowser.classList.add('btn-active');
    controlsBar.style.display = 'none';
    pdfControls.style.display = 'none';
    zoomControls.style.display = 'none';
    statusBar.style.display = 'none';
    btnRevealLoc.style.display = 'none';
    openExtWrap.style.display = 'none';
    closeOpenExtMenu();
    btnAskAi.style.display = 'none';
    docBadge.style.display = 'none';
    docTitle.textContent = '文档预览 (PDF / Word)';
    return;
  }

  viewerPane.classList.remove('hidden');
  statusBar.style.display = hintDismissed ? 'none' : 'flex';
  if (browserOpen) {
    browserPane.classList.remove('hidden');
    browserPane.classList.add('sidebar-mode');
    btnToggleBrowser.classList.add('btn-active');
  } else {
    browserPane.classList.add('hidden');
    browserPane.classList.remove('sidebar-mode');
    btnToggleBrowser.classList.remove('btn-active');
  }

  docTitle.textContent = currentDoc.name;
  docTitle.title = currentDoc.path || currentDoc.name;
  docBadge.style.display = 'inline-flex';
  docBadge.textContent = currentDoc.ext.toUpperCase();
  docBadge.className = `badge ${currentDoc.ext === 'pdf' ? 'badge-pdf' : 'badge-docx'}`;

  controlsBar.style.display = 'flex';
  pdfControls.style.display = pdfPageCount > 0 ? 'flex' : 'none';
  zoomControls.style.display = 'flex';
  btnRevealLoc.style.display = currentDoc.path && backendReady ? 'inline-flex' : 'none';
  openExtWrap.style.display = currentDoc.path && backendReady ? 'inline-flex' : 'none';
  btnAskAi.style.display = currentDoc.path && canSendMessage ? 'inline-flex' : 'none';
  updateZoomControls();
}

function showStatus(message: string, isError = false, progressPct?: number) {
  viewerPane.classList.remove('hidden');
  viewerContent.style.transform = '';
  viewerContent.innerHTML = '';
  const banner = document.createElement('div');
  banner.className = `status-banner${isError ? ' error' : ''}`;
  const text = document.createElement('div');
  text.textContent = message;
  banner.appendChild(text);

  if (typeof progressPct === 'number') {
    const wrap = document.createElement('div');
    wrap.className = 'progress-bar-wrap';
    const fill = document.createElement('div');
    fill.className = 'progress-bar-fill';
    fill.style.width = `${Math.max(0, Math.min(100, progressPct))}%`;
    wrap.appendChild(fill);
    banner.appendChild(wrap);
  }
  viewerContent.appendChild(banner);
}

function renderQuickDirs() {
  quickDirsEl.innerHTML = '';
  const combined = [...workspaceDirs, ...quickDirs];
  const seen = new Set<string>();
  for (const q of combined) {
    if (seen.has(q.path)) continue;
    seen.add(q.path);
    const chip = document.createElement('button');
    chip.type = 'button';
    chip.className = 'chip';
    chip.textContent = q.label;
    chip.title = q.path;
    chip.onclick = () => loadDirectory(q.path);
    quickDirsEl.appendChild(chip);
  }
}

async function revealFileLocation(filePath: string) {
  if (!backendReady || !filePath) return;
  try {
    await callBackend('app_reveal_in_finder', { path: filePath });
  } catch (err) {
    alert(`无法定位文件位置：${err instanceof Error ? err.message : String(err)}`);
  }
}

function createRevealButton(filePath: string): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = 'file-reveal-btn';
  btn.textContent = '📍';
  btn.title = '在访达 / 文件管理器中查看所在位置';
  btn.onclick = (e) => {
    e.stopPropagation();
    void revealFileLocation(filePath);
  };
  return btn;
}

function renderConvFiles() {
  if (!convFiles.length) {
    convSection.style.display = 'none';
    return;
  }
  convSection.style.display = 'block';
  convListEl.innerHTML = '';
  const sourceLabel = (s: ConversationDoc['source']) =>
    s === 'uploaded' ? '对话上传' : s === 'artifact' ? '对话产物' : '对话提及';
  for (const item of convFiles) {
    const el = document.createElement('div');
    el.className = `file-item${currentDoc?.path === item.path ? ' active' : ''}`;
    el.innerHTML = `
      <span class="file-icon">${item.ext === 'pdf' ? '📕' : '📘'}</span>
      <div class="file-meta">
        <div class="file-name"></div>
        <div class="file-sub"></div>
      </div>
    `;
    (el.querySelector('.file-name') as HTMLElement).textContent = item.name;
    (el.querySelector('.file-sub') as HTMLElement).textContent = `${sourceLabel(item.source)} · ${formatSize(item.size)}`;
    el.appendChild(createRevealButton(item.path));
    el.title = item.path;
    el.onclick = () => loadFileFromServer(item.path);
    convListEl.appendChild(el);
  }
}

async function refreshConvFiles() {
  if (!isSidecarMode || !backendReady) return;
  try {
    const convId = window.sidecar?.conversationId || '';
    const data = await callBackend<{ files: ConversationDoc[] }>('app_conversation_files', {
      conversationId: convId,
    });
    convFiles = data.files || [];
    renderConvFiles();
  } catch {
    // non-fatal
  }
}

function renderRecentFiles() {
  if (!recentFiles.length) {
    recentSection.style.display = 'none';
    return;
  }
  recentSection.style.display = 'block';
  recentListEl.innerHTML = '';
  for (const item of recentFiles) {
    const el = document.createElement('div');
    el.className = `file-item${currentDoc?.path === item.path ? ' active' : ''}`;
    el.innerHTML = `
      <span class="file-icon">${item.ext === 'pdf' ? '📕' : '📘'}</span>
      <div class="file-meta">
        <div class="file-name"></div>
        <div class="file-sub"></div>
      </div>
    `;
    (el.querySelector('.file-name') as HTMLElement).textContent = item.name;
    (el.querySelector('.file-sub') as HTMLElement).textContent = item.path;
    el.appendChild(createRevealButton(item.path));
    el.onclick = () => loadFileFromServer(item.path);
    recentListEl.appendChild(el);
  }
}

function renderDirEntries() {
  dirLabel.textContent = currentDir ? currentDir : '文件列表';
  btnDirUp.style.display = parentDir ? 'inline-flex' : 'none';
  dirListEl.innerHTML = '';

  if (!dirEntries.length) {
    const empty = document.createElement('div');
    empty.className = 'empty-hint';
    empty.textContent = '此目录下没有子文件夹或 PDF / Word (.docx) 文件';
    dirListEl.appendChild(empty);
    return;
  }

  for (const entry of dirEntries) {
    const el = document.createElement('div');
    el.className = `file-item${currentDoc?.path === entry.path ? ' active' : ''}`;
    const icon = entry.isDir ? '📁' : entry.ext === 'pdf' ? '📕' : '📘';
    el.innerHTML = `
      <span class="file-icon">${icon}</span>
      <div class="file-meta">
        <div class="file-name"></div>
        <div class="file-sub"></div>
      </div>
    `;
    (el.querySelector('.file-name') as HTMLElement).textContent = entry.name;
    (el.querySelector('.file-sub') as HTMLElement).textContent = entry.isDir
      ? '文件夹'
      : `${(entry.ext || '').toUpperCase()} · ${formatSize(entry.size)}`;
    el.appendChild(createRevealButton(entry.path));
    el.onclick = () => {
      if (entry.isDir) {
        loadDirectory(entry.path);
      } else {
        loadFileFromServer(entry.path);
      }
    };
    dirListEl.appendChild(el);
  }
}

async function callBackend<T = Record<string, unknown>>(
  name: string,
  args: Record<string, unknown>,
): Promise<T> {
  if (isSidecarMode && window.sidecar) {
    const res = await window.sidecar.fetch(`/api/${name}`, {
      method: 'POST',
      body: JSON.stringify(args),
    });
    const data = await res.json();
    if (!res.ok || data?.error) {
      throw new Error(data?.error || `HTTP ${res.status}`);
    }
    return data as T;
  }

  const res = await app.callServerTool({ name, arguments: args });
  if (res.isError) {
    const msg =
      res.content
        ?.map((c) => ('text' in c ? c.text : ''))
        .filter(Boolean)
        .join('\n') || '工具调用失败';
    throw new Error(msg);
  }
  return (res.structuredContent ?? {}) as T;
}

async function loadDirectory(dir?: string) {
  if (!backendReady) return;
  try {
    const data = await callBackend<{
      cwd: string;
      parent: string | null;
      entries: DirEntry[];
      quickDirs?: QuickDir[];
    }>('app_list_dir', dir ? { dir } : {});
    currentDir = data.cwd || '';
    parentDir = data.parent ?? null;
    dirEntries = data.entries || [];
    if (data.quickDirs) {
      quickDirs = data.quickDirs;
      renderQuickDirs();
    }
    pathInput.value = currentDir;
    renderDirEntries();
  } catch (err) {
    dirListEl.innerHTML = `<div class="empty-hint" style="color:var(--danger)">${
      err instanceof Error ? err.message : String(err)
    }</div>`;
  }
}

async function refreshRecent() {
  if (!backendReady) return;
  try {
    const data = await callBackend<{
      recentFiles: RecentFile[];
      quickDirs?: QuickDir[];
    }>('app_get_recent', {});
    recentFiles = data.recentFiles || [];
    if (data.quickDirs) {
      quickDirs = data.quickDirs;
      renderQuickDirs();
    }
    renderRecentFiles();
  } catch {
    // non-fatal
  }
}

async function loadFileFromServer(filePath: string) {
  if (!backendReady) return;
  const lower = filePath.toLowerCase();
  if (lower.endsWith('.doc')) {
    browserOpen = false;
    currentDoc = null;
    updateLayout();
    showStatus(
      '暂不支持旧版二进制 .doc 格式直接渲染。请先另存为 .docx，或用系统 Word/Pages 打开。',
      true,
    );
    return;
  }

  browserOpen = false;
  viewerPane.classList.remove('hidden');
  showStatus('正在加载文档...', false, 5);

  try {
    const chunks: Uint8Array[] = [];
    let offset = 0;
    let totalSize = 0;
    let fileName = getPathBasename(filePath);
    let ext: 'pdf' | 'docx' = lower.endsWith('.docx') ? 'docx' : 'pdf';
    let resolvedPath = filePath;

    while (true) {
      const res = await callBackend<{
        dataBase64: string;
        offset: number;
        length: number;
        totalSize: number;
        hasMore: boolean;
        nextOffset: number;
        name: string;
        ext: string;
        path: string;
      }>('app_read_file_chunk', { path: filePath, offset });

      fileName = res.name || fileName;
      ext = res.ext === 'docx' ? 'docx' : 'pdf';
      resolvedPath = res.path || resolvedPath;
      totalSize = res.totalSize;

      const bytes = base64ToUint8Array(res.dataBase64);
      chunks.push(bytes);

      const loaded = res.nextOffset;
      const pct = totalSize > 0 ? Math.round((loaded / totalSize) * 100) : 100;
      showStatus(`正在加载 ${fileName} (${pct}%)...`, false, pct);

      if (!res.hasMore) break;
      offset = res.nextOffset;
    }

    const totalLen = chunks.reduce((acc, c) => acc + c.byteLength, 0);
    const merged = new Uint8Array(totalLen);
    let pos = 0;
    for (const c of chunks) {
      merged.set(c, pos);
      pos += c.byteLength;
    }

    await openDocumentBytes({
      name: fileName,
      ext,
      path: resolvedPath,
      size: merged.byteLength,
      bytes: merged,
    });
    void refreshRecent();
  } catch (err) {
    showStatus(
      `加载失败：${err instanceof Error ? err.message : String(err)}`,
      true,
    );
  }
}

async function openLocalFile(file: File) {
  const lower = file.name.toLowerCase();
  if (lower.endsWith('.doc')) {
    browserOpen = false;
    showStatus('旧版 .doc 格式暂不支持直接渲染，请另存为 .docx 后再预览。', true);
    return;
  }
  if (!lower.endsWith('.pdf') && !lower.endsWith('.docx')) {
    showStatus('仅支持预览 .pdf 和 .docx 文件。', true);
    return;
  }
  browserOpen = false;
  showStatus(`正在读取 ${file.name}...`, false, 30);
  const buf = await file.arrayBuffer();
  await openDocumentBytes({
    name: file.name,
    ext: lower.endsWith('.docx') ? 'docx' : 'pdf',
    size: buf.byteLength,
    bytes: new Uint8Array(buf),
  });
}

async function openDocumentBytes(doc: CurrentDoc) {
  cleanupViewer();
  currentDoc = doc;
  fitWidth = true;
  zoomScale = 1.0;
  updateLayout();
  renderConvFiles();
  renderRecentFiles();
  renderDirEntries();

  if (doc.ext === 'pdf') {
    await renderPdf(doc.bytes);
  } else {
    await renderDocx(doc.bytes);
  }
}

function cleanupViewer() {
  window.clearTimeout(pdfZoomCommitTimer);
  viewerContent.style.transform = '';
  if (activeObserver) {
    activeObserver.disconnect();
    activeObserver = null;
  }
  if (pdfDoc) {
    void pdfDoc.destroy();
    pdfDoc = null;
  }
  pdfPageCount = 0;
  pdfCurrentPage = 1;
}

// --- Smooth Cursor-Anchored Zoom Controller ---
function applyZoomInteractive(
  nextScale: number,
  anchor?: { clientX: number; clientY: number },
) {
  if (!currentDoc) return;
  const clamped = clampZoom(nextScale);
  const prevScale = zoomScale;
  if (Math.abs(clamped - prevScale) < 0.001) return;

  fitWidth = false;

  // Record relative scroll position around mouse cursor before zoom
  const rect = viewerPane.getBoundingClientRect();
  const anchorX = anchor ? anchor.clientX - rect.left : viewerPane.clientWidth / 2;
  const anchorY = anchor ? anchor.clientY - rect.top : viewerPane.clientHeight / 2;
  const contentX = viewerPane.scrollLeft + anchorX;
  const contentY = viewerPane.scrollTop + anchorY;
  const ratio = clamped / prevScale;

  zoomScale = clamped;
  updateZoomControls();

  if (currentDoc.ext === 'docx') {
    applyDocxZoom();
    viewerPane.scrollLeft = Math.max(0, contentX * ratio - anchorX);
    viewerPane.scrollTop = Math.max(0, contentY * ratio - anchorY);
    updatePanCursor();
    return;
  }

  // For PDF: apply immediate CSS visual zoom for 60fps mouse wheel smoothness,
  // then debounce crisp HiDPI canvas re-render once scrolling stops!
  const visualRatio = zoomScale / pdfRenderedScale;
  viewerContent.style.transform = `scale(${visualRatio})`;
  viewerPane.scrollLeft = Math.max(0, contentX * ratio - anchorX);
  viewerPane.scrollTop = Math.max(0, contentY * ratio - anchorY);

  window.clearTimeout(pdfZoomCommitTimer);
  pdfZoomCommitTimer = window.setTimeout(() => {
    void commitPdfZoomPreservingScroll();
  }, 150);
}

async function commitPdfZoomPreservingScroll() {
  if (!pdfDoc || currentDoc?.ext !== 'pdf') return;
  const prevScrollRatioX =
    viewerPane.scrollWidth > 0 ? viewerPane.scrollLeft / viewerPane.scrollWidth : 0;
  const prevScrollRatioY =
    viewerPane.scrollHeight > 0 ? viewerPane.scrollTop / viewerPane.scrollHeight : 0;

  viewerContent.style.transform = '';
  await layoutPdfPages();

  viewerPane.scrollLeft = Math.round(prevScrollRatioX * viewerPane.scrollWidth);
  viewerPane.scrollTop = Math.round(prevScrollRatioY * viewerPane.scrollHeight);
  updatePanCursor();
}

// --- PDF Renderer ---
async function renderPdf(bytes: Uint8Array) {
  showStatus('正在解析 PDF...', false, 60);
  try {
    const copy = bytes.slice();
    const loadingTask = pdfjsLib.getDocument({
      data: copy,
      useSystemFonts: true,
      isEvalSupported: false,
    });
    pdfDoc = await loadingTask.promise;
    pdfPageCount = pdfDoc.numPages;
    pdfCurrentPage = 1;
    pageTotal.textContent = `/ ${pdfPageCount}`;
    pageInput.max = String(pdfPageCount);
    pageInput.value = '1';
    await layoutPdfPages();
  } catch (err) {
    showStatus(
      `PDF 渲染失败：${err instanceof Error ? err.message : String(err)}`,
      true,
    );
  }
}

async function layoutPdfPages() {
  if (!pdfDoc) return;
  if (activeObserver) {
    activeObserver.disconnect();
    activeObserver = null;
  }

  viewerContent.style.transform = '';
  viewerContent.innerHTML = '';
  const firstPage = await pdfDoc.getPage(1);
  const baseViewport = firstPage.getViewport({ scale: 1 });
  const availableWidth = Math.max(260, viewerPane.clientWidth - 40);
  const effectiveScale = fitWidth
    ? clampZoom(availableWidth / baseViewport.width)
    : zoomScale;

  if (fitWidth) {
    zoomScale = effectiveScale;
  }
  pdfRenderedScale = effectiveScale;
  updateZoomControls();

  const renderedPages = new Set<number>();
  const renderingPages = new Set<number>();

  const renderPageInto = async (pageNum: number, wrap: HTMLElement) => {
    if (!pdfDoc || renderedPages.has(pageNum) || renderingPages.has(pageNum)) return;
    renderingPages.add(pageNum);
    try {
      const page = await pdfDoc.getPage(pageNum);
      const vp = page.getViewport({ scale: effectiveScale });
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      const canvas = document.createElement('canvas');
      canvas.width = Math.floor(vp.width * dpr);
      canvas.height = Math.floor(vp.height * dpr);
      canvas.style.width = `${Math.floor(vp.width)}px`;
      canvas.style.height = `${Math.floor(vp.height)}px`;

      wrap.style.width = `${Math.floor(vp.width)}px`;
      wrap.style.height = `${Math.floor(vp.height)}px`;

      const ctx = canvas.getContext('2d');
      if (!ctx) return;
      ctx.scale(dpr, dpr);

      await page.render({ canvasContext: ctx, viewport: vp }).promise;
      const old = wrap.querySelector('canvas');
      if (old) old.remove();
      wrap.prepend(canvas);
      renderedPages.add(pageNum);
    } finally {
      renderingPages.delete(pageNum);
    }
  };

  activeObserver = new IntersectionObserver(
    (entries) => {
      let topVisiblePage: number | null = null;
      for (const entry of entries) {
        const pageNum = Number((entry.target as HTMLElement).dataset.page);
        if (entry.isIntersecting) {
          void renderPageInto(pageNum, entry.target as HTMLElement);
          if (topVisiblePage === null || pageNum < topVisiblePage) {
            topVisiblePage = pageNum;
          }
        }
      }
      if (topVisiblePage !== null) {
        pdfCurrentPage = topVisiblePage;
        pageInput.value = String(pdfCurrentPage);
      }
    },
    { root: viewerPane, rootMargin: '400px 0px' },
  );

  const estW = Math.floor(baseViewport.width * effectiveScale);
  const estH = Math.floor(baseViewport.height * effectiveScale);

  for (let i = 1; i <= pdfPageCount; i++) {
    const block = document.createElement('div');
    block.className = 'pdf-page-block';

    const wrap = document.createElement('div');
    wrap.className = 'pdf-page-wrap';
    wrap.dataset.page = String(i);
    wrap.style.width = `${estW}px`;
    wrap.style.height = `${estH}px`;

    const num = document.createElement('div');
    num.className = 'pdf-page-num';
    num.textContent = `${i} / ${pdfPageCount}`;

    block.appendChild(wrap);
    block.appendChild(num);
    viewerContent.appendChild(block);
    activeObserver.observe(wrap);
  }
  updatePanCursor();
}

function scrollToPdfPage(pageNum: number) {
  if (pdfPageCount <= 0) return;
  const clamped = Math.max(1, Math.min(pdfPageCount, pageNum));
  pdfCurrentPage = clamped;
  pageInput.value = String(clamped);
  const el = viewerContent.querySelector(`[data-page="${clamped}"]`);
  if (el) {
    el.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
}

function cloneDocxSectionShell(origSection: HTMLElement, origArticle: HTMLElement | null): {
  section: HTMLElement;
  container: HTMLElement;
} {
  const section = origSection.cloneNode(false) as HTMLElement;
  const header = origSection.querySelector(':scope > header');
  const footer = origSection.querySelector(':scope > footer');
  if (header) section.appendChild(header.cloneNode(true));

  let container: HTMLElement = section;
  if (origArticle) {
    const article = origArticle.cloneNode(false) as HTMLElement;
    section.appendChild(article);
    container = article;
  }

  if (footer) section.appendChild(footer.cloneNode(true));
  return { section, container };
}

function splitLargeTableIntoPages(
  table: HTMLTableElement,
  origSection: HTMLElement,
  origArticle: HTMLElement | null,
  currentPage: { section: HTMLElement; container: HTMLElement },
  pages: Array<{ section: HTMLElement; container: HTMLElement }>,
  pageHeight: number,
  wrapper: HTMLElement,
): { section: HTMLElement; container: HTMLElement } {
  const thead = table.querySelector(':scope > thead');
  const tbody = table.querySelector(':scope > tbody') || table;
  const rows = Array.from(tbody.querySelectorAll(':scope > tr'));
  if (rows.length <= 1) {
    currentPage.container.appendChild(table);
    return currentPage;
  }

  const colgroup = table.querySelector(':scope > colgroup');
  const makeTableShell = () => {
    const t = table.cloneNode(false) as HTMLTableElement;
    if (colgroup) t.appendChild(colgroup.cloneNode(true));
    if (thead) t.appendChild(thead.cloneNode(true));
    const tb = document.createElement('tbody');
    t.appendChild(tb);
    return { t, tb };
  };

  let { t: curTable, tb: curTbody } = makeTableShell();
  currentPage.container.appendChild(curTable);

  for (const row of rows) {
    curTbody.appendChild(row);
    if (currentPage.section.scrollHeight > pageHeight + 10 && curTbody.children.length > 1) {
      curTbody.removeChild(row);
      const next = cloneDocxSectionShell(origSection, origArticle);
      pages.push(next);
      wrapper.appendChild(next.section);
      currentPage = next;
      const shell = makeTableShell();
      curTable = shell.t;
      curTbody = shell.tb;
      currentPage.container.appendChild(curTable);
      curTbody.appendChild(row);
    }
  }
  return currentPage;
}

function paginateDocxWrapper(docHost: HTMLElement): number {
  const wrapper = docHost.querySelector('.docx-wrapper') as HTMLElement | null;
  if (!wrapper) return 0;

  const originalSections = Array.from(wrapper.querySelectorAll(':scope > section.docx')) as HTMLElement[];
  if (!originalSections.length) return 0;

  const finalSections: HTMLElement[] = [];

  for (const origSection of originalSections) {
    const cs = getComputedStyle(origSection);
    const parsedMinH = parseFloat(cs.minHeight);
    const pageHeight = !Number.isNaN(parsedMinH) && parsedMinH > 300 ? parsedMinH : 1122.5;

    // If section already fits comfortably on one page, keep it intact
    if (origSection.scrollHeight <= pageHeight + 24) {
      finalSections.push(origSection);
      continue;
    }

    const origArticle = origSection.querySelector(':scope > article') as HTMLElement | null;
    const sourceContainer = origArticle || origSection;
    const children = Array.from(sourceContainer.children) as HTMLElement[];
    if (children.length <= 1) {
      finalSections.push(origSection);
      continue;
    }

    const tempHolder = document.createElement('div');
    tempHolder.style.width = origSection.style.width || cs.width || '794px';
    wrapper.insertBefore(tempHolder, origSection);

    const pages: Array<{ section: HTMLElement; container: HTMLElement }> = [];
    let current = cloneDocxSectionShell(origSection, origArticle);
    pages.push(current);
    tempHolder.appendChild(current.section);

    for (const child of children) {
      if (child.tagName === 'HEADER' || child.tagName === 'FOOTER') continue;

      if (child.tagName === 'TABLE' && child.offsetHeight > pageHeight * 0.75) {
        current = splitLargeTableIntoPages(
          child as HTMLTableElement,
          origSection,
          origArticle,
          current,
          pages,
          pageHeight,
          tempHolder,
        );
        continue;
      }

      current.container.appendChild(child);
      if (current.section.scrollHeight > pageHeight + 10 && current.container.children.length > 1) {
        current.container.removeChild(child);
        const next = cloneDocxSectionShell(origSection, origArticle);
        pages.push(next);
        tempHolder.appendChild(next.section);
        current = next;
        current.container.appendChild(child);
      }
    }

    for (const p of pages) {
      finalSections.push(p.section);
    }
    tempHolder.remove();
    origSection.remove();
  }

  // Re-mount all paginated sections inside clean page blocks with non-overlapping page labels
  wrapper.innerHTML = '';
  const total = finalSections.length;
  finalSections.forEach((sec, idx) => {
    const pageNum = idx + 1;
    const block = document.createElement('div');
    block.className = 'docx-page-block';
    sec.dataset.page = String(pageNum);

    const num = document.createElement('div');
    num.className = 'pdf-page-num';
    num.textContent = `${pageNum} / ${total}`;

    block.appendChild(sec);
    block.appendChild(num);
    wrapper.appendChild(block);
  });

  // Track visible page while scrolling
  if (activeObserver) {
    activeObserver.disconnect();
    activeObserver = null;
  }
  activeObserver = new IntersectionObserver(
    (entries) => {
      let topVisible: number | null = null;
      for (const entry of entries) {
        if (entry.isIntersecting) {
          const p = Number((entry.target as HTMLElement).dataset.page);
          if (topVisible === null || p < topVisible) topVisible = p;
        }
      }
      if (topVisible !== null) {
        pdfCurrentPage = topVisible;
        pageInput.value = String(topVisible);
      }
    },
    { root: viewerPane, threshold: 0.15 },
  );
  finalSections.forEach((sec) => activeObserver?.observe(sec));

  return total;
}

// --- Word (DOCX) Renderer ---
async function renderDocx(bytes: Uint8Array) {
  showStatus('正在渲染 Word 文档...', false, 70);
  try {
    viewerContent.innerHTML = '';
    const styleHost = document.createElement('div');
    const scaleBox = document.createElement('div');
    scaleBox.className = 'docx-scale-box';
    const docHost = document.createElement('div');
    docHost.className = 'docx-host';
    scaleBox.appendChild(docHost);
    viewerContent.appendChild(styleHost);
    viewerContent.appendChild(scaleBox);

    const buf = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    await renderAsync(buf, docHost, styleHost, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      ignoreLastRenderedPageBreak: false,
      useBase64URL: true,
    });

    const totalPages = paginateDocxWrapper(docHost);
    pdfPageCount = totalPages;
    pdfCurrentPage = 1;
    pageTotal.textContent = `/ ${totalPages}`;
    pageInput.max = String(Math.max(1, totalPages));
    pageInput.value = '1';
    pdfControls.style.display = totalPages > 0 ? 'flex' : 'none';

    const firstSection = docHost.querySelector('section.docx') as HTMLElement | null;
    docxBaseWidth =
      firstSection && firstSection.offsetWidth > 100
        ? firstSection.offsetWidth
        : Math.max(docHost.scrollWidth, 794);
    docxBaseHeight = Math.max(docHost.scrollHeight, 600);
    applyDocxZoom();
  } catch (err) {
    showStatus(
      `Word 文档渲染失败：${err instanceof Error ? err.message : String(err)}`,
      true,
    );
  }
}

function applyDocxZoom() {
  const scaleBox = viewerContent.querySelector('.docx-scale-box') as HTMLElement | null;
  const docHost = viewerContent.querySelector('.docx-host') as HTMLElement | null;
  if (!scaleBox || !docHost) return;

  const availableWidth = Math.max(260, viewerPane.clientWidth - 40);
  const scale = fitWidth
    ? clampZoom(Math.min(1.6, availableWidth / docxBaseWidth))
    : zoomScale;

  if (fitWidth) {
    zoomScale = scale;
  }

  docHost.style.transform = `scale(${scale})`;
  scaleBox.style.width = `${Math.ceil(docxBaseWidth * scale)}px`;
  scaleBox.style.height = `${Math.ceil(docxBaseHeight * scale)}px`;
  updateZoomControls();
}

// --- Mouse Wheel / Trackpad Pinch Zoom ---
viewerPane.addEventListener(
  'wheel',
  (e) => {
    if (!currentDoc) return;
    // Ctrl/Meta + wheel OR macOS trackpad pinch (sets ctrlKey=true) OR wheelZoomMode enabled
    if (e.ctrlKey || e.metaKey || wheelZoomMode) {
      e.preventDefault();
      // Normalize trackpad pinch vs mouse wheel deltas
      const delta = e.deltaMode === 1 ? e.deltaY * 18 : e.deltaY;
      const sensitivity = e.ctrlKey ? 0.0045 : 0.0022;
      const factor = Math.exp(-delta * sensitivity);
      applyZoomInteractive(zoomScale * factor, {
        clientX: e.clientX,
        clientY: e.clientY,
      });
    }
  },
  { passive: false },
);

// --- Double-click to toggle quick zoom ---
viewerPane.addEventListener('dblclick', (e) => {
  if (!currentDoc) return;
  const target = e.target as HTMLElement | null;
  if (target?.closest('button, input, a')) return;
  if (fitWidth || zoomScale < 1.35) {
    applyZoomInteractive(1.5, { clientX: e.clientX, clientY: e.clientY });
  } else {
    fitWidth = true;
    if (currentDoc.ext === 'pdf') void layoutPdfPages();
    else applyDocxZoom();
  }
});

// --- Mouse Drag-to-Pan ---
let isPanning = false;
let panStartX = 0;
let panStartY = 0;
let panStartScrollLeft = 0;
let panStartScrollTop = 0;

viewerPane.addEventListener('mousedown', (e) => {
  if (!currentDoc) return;
  // Left button when scrollable or middle button anytime
  const isMiddle = e.button === 1;
  const canScrollX = viewerPane.scrollWidth > viewerPane.clientWidth + 4;
  const canScrollY = viewerPane.scrollHeight > viewerPane.clientHeight + 4;
  if (!isMiddle && !(e.button === 0 && (canScrollX || canScrollY))) return;
  if ((e.target as HTMLElement | null)?.closest('button, input, a')) return;

  isPanning = true;
  panStartX = e.clientX;
  panStartY = e.clientY;
  panStartScrollLeft = viewerPane.scrollLeft;
  panStartScrollTop = viewerPane.scrollTop;
  viewerPane.classList.add('panning');
  if (isMiddle) e.preventDefault();
});

window.addEventListener('mousemove', (e) => {
  if (!isPanning) return;
  const dx = e.clientX - panStartX;
  const dy = e.clientY - panStartY;
  viewerPane.scrollLeft = panStartScrollLeft - dx;
  viewerPane.scrollTop = panStartScrollTop - dy;
});

window.addEventListener('mouseup', () => {
  if (!isPanning) return;
  isPanning = false;
  viewerPane.classList.remove('panning');
});

// --- Toolbar & Input Event Listeners ---
btnToggleBrowser.onclick = () => {
  if (!currentDoc) return;
  browserOpen = !browserOpen;
  updateLayout();
  if (fitWidth) {
    if (currentDoc.ext === 'pdf') void layoutPdfPages();
    else applyDocxZoom();
  }
};

btnPrev.onclick = () => scrollToPdfPage(pdfCurrentPage - 1);
btnNext.onclick = () => scrollToPdfPage(pdfCurrentPage + 1);
pageInput.onchange = () => {
  const val = parseInt(pageInput.value, 10);
  if (!Number.isNaN(val)) scrollToPdfPage(val);
};

btnZoomOut.onclick = () => applyZoomInteractive(zoomScale - 0.15);
btnZoomIn.onclick = () => applyZoomInteractive(zoomScale + 0.15);

zoomSlider.oninput = () => {
  const val = parseInt(zoomSlider.value, 10) / 100;
  if (!Number.isNaN(val)) {
    applyZoomInteractive(val);
  }
};

btnFit.onclick = () => {
  fitWidth = true;
  if (currentDoc?.ext === 'pdf') void layoutPdfPages();
  else applyDocxZoom();
};

btnWheelZoom.onclick = () => {
  wheelZoomMode = !wheelZoomMode;
  updateZoomControls();
};

btnHideHint.onclick = () => {
  hintDismissed = true;
  statusBar.style.display = 'none';
};

btnPickFile.onclick = () => fileInput.click();
dropzone.onclick = () => fileInput.click();
fileInput.onchange = () => {
  const f = fileInput.files?.[0];
  if (f) void openLocalFile(f);
  fileInput.value = '';
};

btnRefreshConv.onclick = () => {
  void refreshConvFiles();
};

btnDirUp.onclick = () => {
  if (parentDir) void loadDirectory(parentDir);
};

pathForm.onsubmit = (e) => {
  e.preventDefault();
  const raw = pathInput.value.trim();
  if (!raw) return;
  const lower = raw.toLowerCase();
  if (lower.endsWith('.pdf') || lower.endsWith('.docx') || lower.endsWith('.doc')) {
    void loadFileFromServer(raw);
  } else {
    void loadDirectory(raw);
  }
};

btnRevealLoc.onclick = () => {
  if (currentDoc?.path) void revealFileLocation(currentDoc.path);
};

function closeOpenExtMenu() {
  openExtMenu.classList.remove('open');
}

btnOpenExt.onclick = async (e) => {
  e.stopPropagation();
  if (!currentDoc?.path || !backendReady) return;
  if (openExtMenu.classList.contains('open')) {
    closeOpenExtMenu();
    return;
  }

  openExtMenu.innerHTML = '<div class="dropdown-loading">正在查找已安装软件...</div>';
  openExtMenu.classList.add('open');

  try {
    const targetPath = currentDoc.path;
    const data = await callBackend<{ apps: OpenWithApp[] }>('app_list_open_apps', {
      path: targetPath,
    });
    const apps = data.apps || [{ id: '__default__', name: '系统默认应用', icon: '⚡' }];
    openExtMenu.innerHTML = '';

    apps.forEach((item, idx) => {
      const isPicker = item.id === '__browse_app__' || item.id === '__win_openwith__';
      if (isPicker && idx > 0) {
        const sep = document.createElement('div');
        sep.className = 'dropdown-sep';
        openExtMenu.appendChild(sep);
      }
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'dropdown-item';
      btn.innerHTML = `<span>${item.icon || '📄'}</span><span></span>`;
      (btn.querySelector('span:last-child') as HTMLElement).textContent = item.name;
      btn.title = item.path || item.name;
      btn.onclick = async (ev) => {
        ev.stopPropagation();
        closeOpenExtMenu();
        try {
          await callBackend('app_open_external', { path: targetPath, appId: item.id });
        } catch (err) {
          const msg = err instanceof Error ? err.message : String(err);
          // Ignore user cancelling macOS AppleScript picker (-128)
          if (!msg.includes('-128') && !msg.includes('User canceled')) {
            alert(`无法使用所选软件打开：${msg}`);
          }
        }
      };
      openExtMenu.appendChild(btn);
    });
  } catch (err) {
    openExtMenu.innerHTML = `<div class="dropdown-loading" style="color:var(--danger)">${
      err instanceof Error ? err.message : String(err)
    }</div>`;
  }
};

document.addEventListener('click', (e) => {
  if (!openExtWrap.contains(e.target as Node)) {
    closeOpenExtMenu();
  }
});

btnAskAi.onclick = async () => {
  if (!currentDoc?.path || !canSendMessage) return;
  const prompt = `请帮我阅读并总结这个文档的核心内容：${currentDoc.path}`;
  try {
    if (isSidecarMode && window.sidecar?.agent) {
      await window.sidecar.agent.sendMessage(prompt);
    } else {
      await app.sendMessage({
        role: 'user',
        content: [{ type: 'text', text: prompt }],
      });
    }
  } catch {
    // ignore if unsupported
  }
};

// Drag & Drop anywhere in iframe
let dragDepth = 0;
window.addEventListener('dragenter', (e) => {
  e.preventDefault();
  dragDepth++;
  dragOverlay.classList.add('visible');
});
window.addEventListener('dragover', (e) => {
  e.preventDefault();
});
window.addEventListener('dragleave', (e) => {
  e.preventDefault();
  dragDepth = Math.max(0, dragDepth - 1);
  if (dragDepth === 0) dragOverlay.classList.remove('visible');
});
window.addEventListener('drop', (e) => {
  e.preventDefault();
  dragDepth = 0;
  dragOverlay.classList.remove('visible');
  const f = e.dataTransfer?.files?.[0];
  if (f) void openLocalFile(f);
});

// Resize handling for fit-width mode
let resizeTimer: number | undefined;
window.addEventListener('resize', () => {
  if (!currentDoc || !fitWidth) return;
  window.clearTimeout(resizeTimer);
  resizeTimer = window.setTimeout(() => {
    if (currentDoc?.ext === 'pdf') void layoutPdfPages();
    else if (currentDoc?.ext === 'docx') applyDocxZoom();
  }, 180);
});

// Keyboard shortcuts
window.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') {
    closeOpenExtMenu();
    return;
  }
  if (document.activeElement === pathInput || document.activeElement === pageInput) return;
  if (pdfPageCount > 0) {
    if (e.key === 'ArrowLeft' || e.key === 'PageUp') scrollToPdfPage(pdfCurrentPage - 1);
    else if (e.key === 'ArrowRight' || e.key === 'PageDown') scrollToPdfPage(pdfCurrentPage + 1);
  }
  if ((e.metaKey || e.ctrlKey) && (e.key === '=' || e.key === '+')) {
    e.preventDefault();
    applyZoomInteractive(zoomScale + 0.15);
  } else if ((e.metaKey || e.ctrlKey) && e.key === '-') {
    e.preventDefault();
    applyZoomInteractive(zoomScale - 0.15);
  } else if ((e.metaKey || e.ctrlKey) && e.key === '0') {
    e.preventDefault();
    btnFit.click();
  }
});

function applyInlineSizing(ctx?: { containerDimensions?: { maxHeight?: number } }) {
  const maxH = ctx?.containerDimensions?.maxHeight;
  if (typeof maxH === 'number' && maxH > 0) {
    document.body.classList.add('inline-mode');
    root.style.height = `${Math.min(760, Math.max(480, Math.floor(maxH)))}px`;
  } else {
    document.body.classList.remove('inline-mode');
    root.style.height = '';
  }
}

// --- Bootstrap: Sidecar mode vs MCP App mode ---
function extractRequestedFileFromUrl(): string | null {
  const candidates: string[] = [];
  if (typeof window.__ANTIGRAVITY_SIDECAR_SEARCH__ === 'string' && window.__ANTIGRAVITY_SIDECAR_SEARCH__) {
    candidates.push(window.__ANTIGRAVITY_SIDECAR_SEARCH__);
  }
  if (window.location.search) {
    candidates.push(window.location.search);
  }
  if (window.location.hash && window.location.hash.length > 1) {
    candidates.push(window.location.hash.slice(1));
  }
  for (const raw of candidates) {
    const query = raw.startsWith('?') ? raw.slice(1) : raw;
    const params = new URLSearchParams(query);
    const f = params.get('file') || params.get('path');
    if (f && f.trim()) {
      return f.trim();
    }
  }
  return null;
}

if (isSidecarMode && window.sidecar) {
  window.__sidecarReady = true;
  backendReady = true;
  canSendMessage = Boolean(window.sidecar.agent?.sendMessage);

  const applyWorkspaceUris = (uris: string[]) => {
    workspaceDirs = uris
      .filter((u) => typeof u === 'string' && /^file:\/\//i.test(u))
      .map((u) => {
        const p = fileUriToLocalPath(u);
        const name = getPathBasename(p) || '当前项目';
        return { label: `📂 ${name}`, path: p };
      });
    renderQuickDirs();
  };

  if (window.sidecar.onWorkspaceChange) {
    window.sidecar.onWorkspaceChange(applyWorkspaceUris);
  }

  window.addEventListener('hashchange', () => {
    const requested = extractRequestedFileFromUrl();
    if (requested) void loadFileFromServer(requested);
  });

  (async () => {
    try {
      const requestedFile = extractRequestedFileFromUrl();
      const uris = window.sidecar?.getWorkspaceUris
        ? await window.sidecar.getWorkspaceUris()
        : [];
      applyWorkspaceUris(uris);
      await Promise.all([refreshConvFiles(), refreshRecent()]);

      if (requestedFile) {
        const parentFolder = getPathParent(requestedFile);
        if (parentFolder) void loadDirectory(parentFolder);
        await loadFileFromServer(requestedFile);
      } else {
        await loadDirectory(workspaceDirs[0]?.path);
        updateLayout();
      }
    } catch {
      updateLayout();
    }
  })();
} else {
  // MCP App Protocol Handlers (registered BEFORE connect())
  app.ontoolinput = ({ arguments: args }) => {
    const target = typeof args?.path === 'string' ? args.path.trim() : '';
    if (target) {
      showStatus(`正在准备预览 ${getPathBasename(target)}...`, false, 10);
    }
  };

  app.ontoolresult = (result) => {
    const sc = (result.structuredContent ?? {}) as {
      mode?: 'file' | 'browser';
      file?: { path: string; name: string; ext: string; size: number };
      cwd?: string;
      parent?: string | null;
      entries?: DirEntry[];
      recentFiles?: RecentFile[];
      quickDirs?: QuickDir[];
      error?: string;
    };

    if (sc.quickDirs) {
      quickDirs = sc.quickDirs;
      renderQuickDirs();
    }
    if (sc.recentFiles) {
      recentFiles = sc.recentFiles;
      renderRecentFiles();
    }
    if (sc.cwd) {
      currentDir = sc.cwd;
      parentDir = sc.parent ?? null;
      dirEntries = sc.entries || [];
      pathInput.value = currentDir;
      renderDirEntries();
    }

    if (sc.error) {
      showStatus(sc.error, true);
      return;
    }

    if (sc.mode === 'file' && sc.file?.path) {
      void loadFileFromServer(sc.file.path);
    } else {
      browserOpen = true;
      updateLayout();
    }
  };

  app.ontoolcancelled = () => {
    showStatus('预览已取消');
  };

  app.onhostcontextchanged = (ctx) => {
    if (ctx.theme) applyDocumentTheme(ctx.theme);
    if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
    syncEffectiveTheme(ctx.theme);
    applyInlineSizing(ctx as { containerDimensions?: { maxHeight?: number } });
  };

  (async () => {
    try {
      await app.connect();
      backendReady = true;
      const ctx = app.getHostContext();
      if (ctx?.theme) applyDocumentTheme(ctx.theme);
      if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
      syncEffectiveTheme(ctx?.theme);
      applyInlineSizing(ctx as { containerDimensions?: { maxHeight?: number } });
      const caps = app.getHostCapabilities();
      canSendMessage = Boolean(caps?.message);
      updateLayout();
    } catch (err) {
      console.warn('MCP App host connect skipped:', err);
    }
  })();
}
