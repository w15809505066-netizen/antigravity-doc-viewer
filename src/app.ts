import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import * as pdfjsWorker from 'pdfjs-dist/legacy/build/pdf.worker.mjs';
import { renderAsync } from 'docx-preview';
import { renderPptx } from './pptx-renderer.js';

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
  ext: 'pdf' | 'docx' | 'pptx' | 'doc' | 'ppt';
  path?: string;
  size: number;
  bytes: Uint8Array;
  renderedAsPdf?: boolean;
}

interface LibreOfficePromptInfo {
  platform: string;
  installHint: string;
  downloadUrl: string;
  targetFilePath?: string;
  reasonLegacy?: boolean;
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

interface AnnotationItem {
  id: number;
  page: number;
  quote: string;
  context?: string;
  comment: string;
  snapshotPath?: string;
  rectNorm?: { x: number; y: number; w: number; h: number };
  emuRect?: { x: number; y: number; cx: number; cy: number; slideCx: number; slideCy: number };
  regionKind?: 'blank' | 'shapes';
  targetEl?: HTMLElement | null;
  boxEl?: HTMLElement | null;
}

interface PendingAnnotationDraft {
  page: number;
  quote: string;
  context?: string;
  snapshotDataUrl?: string;
  snapshotPath?: string;
  rectNorm?: { x: number; y: number; w: number; h: number };
  emuRect?: { x: number; y: number; cx: number; cy: number; slideCx: number; slideCy: number };
  regionKind?: 'blank' | 'shapes';
  targetEl?: HTMLElement | null;
  pageWrapEl?: HTMLElement | null;
}

const MIN_ZOOM = 0.35;
const MAX_ZOOM = 3.5;

const app = new App({ name: 'Doc Viewer', version: '1.8.0' }, {});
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
let highFidelityMode = false;
let pendingLoInfo: LibreOfficePromptInfo | null = null;
let annotateMode = false;
let annotations: AnnotationItem[] = [];
let nextAnnoId = 1;
let pendingDraft: PendingAnnotationDraft | null = null;
let lastKnownMtime = 0;
let fileWatchTimer: number | undefined;
let isAutoReloading = false;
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
let pptxSlideWidthPx = 960;
let pptxSlideHeightPx = 540;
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
        <span id="doc-title" class="doc-title">文档预览 (PDF / Word / PPT)</span>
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
      <input id="file-input" type="file" accept=".pdf,.docx,.pptx" style="display:none" />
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
        <button id="btn-hifi" class="btn" style="display:none" title="使用 LibreOffice 高保真渲染（完美还原复杂图表/SmartArt/公式，支持旧版 .doc/.ppt）">✨ 高保真</button>
        <button id="btn-annotate" class="btn" title="开启后可在 Word 中划词/点段落，或在 PDF/PPT 上拉框标注修改要求，一键发给 AI 直接改文档">✏️ 标注修改</button>
        <button id="btn-reload" class="btn" style="display:none" title="从磁盘重新加载当前文档">🔄 刷新</button>
      </div>
    </div>

    <div id="anno-bar" class="anno-bar" style="display:none">
      <div class="anno-bar-top">
        <span id="anno-bar-guide" class="anno-bar-guide"></span>
        <div id="anno-bar-actions" class="toolbar-group" style="display:none">
          <button id="btn-anno-clear" class="btn" style="height:22px;font-size:11px">清空</button>
          <button id="btn-anno-send-all" class="btn btn-primary" style="height:22px;font-size:11px">🚀 一键发给 AI 修改</button>
        </div>
      </div>
      <div id="anno-list" class="anno-list" style="display:none"></div>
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
          <div class="dropzone-title">拖拽 PDF、Word (.docx) 或 PPT (.pptx) 到此处预览</div>
          <div class="dropzone-sub">或点击选择本地文件 · 支持鼠标滚轮缩放、拖拽平移与侧边栏直接标注修改</div>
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

  <div id="anno-modal-backdrop" class="anno-modal-backdrop">
    <div class="anno-modal" role="dialog" aria-modal="true">
      <div class="anno-modal-header">
        <span id="anno-modal-title">✏️ 标注修改</span>
        <button id="btn-anno-cancel-x" class="status-bar-close" title="关闭">✕</button>
      </div>
      <div id="anno-modal-quote" class="anno-modal-quote"></div>
      <img id="anno-modal-thumb" class="anno-modal-thumb" style="display:none" alt="选中区域截图" />
      <textarea id="anno-modal-input" class="anno-modal-input" placeholder="输入你希望 AI 如何修改这里（如：精简表述 / 修正错别字 / 补充数据 / 改为分点列出）...&#10;按 ⌘/Ctrl + Enter 立即发送"></textarea>
      <div class="anno-modal-actions">
        <button id="btn-anno-cancel" class="btn">取消</button>
        <button id="btn-anno-queue" class="btn">+ 加入待改列表</button>
        <button id="btn-anno-send-now" class="btn btn-primary">🚀 立即让 AI 修改</button>
      </div>
    </div>
  </div>

  <div id="lo-modal-backdrop" class="anno-modal-backdrop">
    <div class="anno-modal" role="dialog" aria-modal="true">
      <div class="anno-modal-header">
        <span id="lo-modal-title">✨ 未检测到 LibreOffice</span>
        <button id="btn-lo-cancel-x" class="status-bar-close" title="关闭">✕</button>
      </div>
      <div id="lo-modal-desc" class="lo-modal-desc">
        开启「高保真模式」或预览旧版 .doc / .ppt 需要本机安装免费开源的 <strong>LibreOffice</strong>。是否需要我帮你自动下载安装？
      </div>
      <div id="lo-modal-cmd" class="lo-modal-cmd"></div>
      <div class="anno-modal-actions">
        <button id="btn-lo-cancel" class="btn">暂不安装</button>
        <button id="btn-lo-download" class="btn">🌐 打开官网手动下载</button>
        <button id="btn-lo-ai-install" class="btn btn-primary">🤖 让 AI 帮我下载安装</button>
      </div>
    </div>
  </div>

  <div id="drag-overlay" class="drag-overlay">
    <div class="drag-overlay-card">释放鼠标立即预览 PDF / Word / PPT 文档</div>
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
const btnHifi = document.getElementById('btn-hifi') as HTMLButtonElement;
const btnAnnotate = document.getElementById('btn-annotate') as HTMLButtonElement;
const btnReload = document.getElementById('btn-reload') as HTMLButtonElement;
const loModalBackdrop = document.getElementById('lo-modal-backdrop') as HTMLDivElement;
const loModalDesc = document.getElementById('lo-modal-desc') as HTMLDivElement;
const loModalCmd = document.getElementById('lo-modal-cmd') as HTMLDivElement;
const btnLoCancelX = document.getElementById('btn-lo-cancel-x') as HTMLButtonElement;
const btnLoCancel = document.getElementById('btn-lo-cancel') as HTMLButtonElement;
const btnLoDownload = document.getElementById('btn-lo-download') as HTMLButtonElement;
const btnLoAiInstall = document.getElementById('btn-lo-ai-install') as HTMLButtonElement;
const annoBar = document.getElementById('anno-bar') as HTMLDivElement;
const annoBarGuide = document.getElementById('anno-bar-guide') as HTMLSpanElement;
const annoBarActions = document.getElementById('anno-bar-actions') as HTMLDivElement;
const annoListEl = document.getElementById('anno-list') as HTMLDivElement;
const btnAnnoClear = document.getElementById('btn-anno-clear') as HTMLButtonElement;
const btnAnnoSendAll = document.getElementById('btn-anno-send-all') as HTMLButtonElement;
const annoModalBackdrop = document.getElementById('anno-modal-backdrop') as HTMLDivElement;
const annoModalTitle = document.getElementById('anno-modal-title') as HTMLSpanElement;
const annoModalQuote = document.getElementById('anno-modal-quote') as HTMLDivElement;
const annoModalThumb = document.getElementById('anno-modal-thumb') as HTMLImageElement;
const annoModalInput = document.getElementById('anno-modal-input') as HTMLTextAreaElement;
const btnAnnoCancelX = document.getElementById('btn-anno-cancel-x') as HTMLButtonElement;
const btnAnnoCancel = document.getElementById('btn-anno-cancel') as HTMLButtonElement;
const btnAnnoQueue = document.getElementById('btn-anno-queue') as HTMLButtonElement;
const btnAnnoSendNow = document.getElementById('btn-anno-send-now') as HTMLButtonElement;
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

function docIcon(ext?: string): string {
  const e = (ext || '').toLowerCase();
  if (e === 'pdf') return '📕';
  if (e === 'pptx' || e === 'ppt') return '📙';
  return '📘';
}

function isPdfViewActive(): boolean {
  return Boolean(currentDoc && (currentDoc.ext === 'pdf' || currentDoc.renderedAsPdf));
}

function updatePanCursor() {
  const canPan =
    Boolean(currentDoc) &&
    !annotateMode &&
    (viewerPane.scrollWidth > viewerPane.clientWidth + 4 ||
      viewerPane.scrollHeight > viewerPane.clientHeight + 4);
  viewerPane.classList.toggle('can-pan', canPan);
  const pdfActive = isPdfViewActive();
  viewerPane.classList.toggle('annotate-docx', Boolean(!pdfActive && currentDoc?.ext === 'docx' && annotateMode));
  viewerPane.classList.toggle('annotate-pptx', Boolean(!pdfActive && currentDoc?.ext === 'pptx' && annotateMode));
  viewerPane.classList.toggle('annotate-pdf', Boolean(pdfActive && annotateMode));
}

function updateAnnotationBar() {
  btnAnnotate.classList.toggle('btn-active', annotateMode);
  const show = Boolean(currentDoc && (annotateMode || annotations.length > 0));
  annoBar.style.display = show ? 'flex' : 'none';
  if (!show) return;

  if (annotations.length > 0) {
    annoBarGuide.textContent = `已标注 ${annotations.length} 处修改${annotateMode ? '（可继续点选/框选，或直接发送给 AI）' : ''}`;
    annoBarActions.style.display = 'flex';
    btnAnnoSendAll.textContent = `🚀 一键发给 AI 修改 (${annotations.length}处)`;
    btnAnnoSendAll.disabled = !canSendMessage || !currentDoc?.path;
    annoListEl.style.display = 'flex';
    annoListEl.innerHTML = '';

    for (const item of annotations) {
      const row = document.createElement('div');
      row.className = 'anno-item';
      row.innerHTML = `
        <span class="anno-num">${item.id}</span>
        <div class="anno-item-body">
          <div class="anno-item-quote"></div>
          <div class="anno-item-comment"></div>
        </div>
        <button type="button" class="anno-item-del" title="删除此标注">✕</button>
      `;
      const qPreview = item.quote ? `第 ${item.page} 页 · "${item.quote.slice(0, 50)}${item.quote.length > 50 ? '…' : ''}"` : `第 ${item.page} 页 · [框选区域]`;
      (row.querySelector('.anno-item-quote') as HTMLElement).textContent = qPreview;
      (row.querySelector('.anno-item-comment') as HTMLElement).textContent = item.comment;
      row.onclick = () => {
        scrollToPdfPage(item.page);
        if (item.targetEl) {
          item.targetEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }
      };
      (row.querySelector('.anno-item-del') as HTMLButtonElement).onclick = (ev) => {
        ev.stopPropagation();
        removeAnnotation(item.id);
      };
      annoListEl.appendChild(row);
    }
  } else {
    annoBarActions.style.display = 'none';
    annoListEl.style.display = 'none';
    annoBarGuide.textContent =
      isPdfViewActive()
        ? '✏️ 标注模式已开启：在页面上按住鼠标左键拉框圈出要改的位置，松手输入修改要求即可让 AI 修改原文档'
        : currentDoc?.ext === 'pptx'
          ? '✏️ 标注模式已开启：按住鼠标左键拉框圈选任意区域（含空白处，方便美化排版或新增内容），或直接单击文本框修改文字'
          : '✏️ 标注模式已开启：划词选中文字 或 直接点击任意段落 / 表格单元格，输入修改要求即可让 AI 直接修改文档';
  }
}

function removeAnnotation(id: number) {
  const idx = annotations.findIndex((a) => a.id === id);
  if (idx < 0) return;
  const [removed] = annotations.splice(idx, 1);
  if (removed.targetEl) {
    const stillUsed = annotations.some((a) => a.targetEl === removed.targetEl);
    if (!stillUsed) removed.targetEl.classList.remove('docx-annotated-mark');
  }
  if (removed.boxEl) removed.boxEl.remove();
  updateAnnotationBar();
}

function clearAnnotations() {
  for (const a of annotations) {
    if (a.targetEl) a.targetEl.classList.remove('docx-annotated-mark');
    if (a.boxEl) a.boxEl.remove();
  }
  annotations = [];
  nextAnnoId = 1;
  updateAnnotationBar();
}

function showStatusNotice(text: string) {
  const prev = zoomHint.textContent || '';
  zoomHint.textContent = text;
  if (!hintDismissed) statusBar.style.display = 'flex';
  window.setTimeout(() => {
    if (zoomHint.textContent === text) {
      updateZoomControls();
      if (!zoomHint.textContent) zoomHint.textContent = prev;
    }
  }, 4000);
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
    btnHifi.style.display = 'none';
    annoBar.style.display = 'none';
    btnReload.style.display = 'none';
    statusBar.style.display = 'none';
    btnRevealLoc.style.display = 'none';
    openExtWrap.style.display = 'none';
    closeOpenExtMenu();
    btnAskAi.style.display = 'none';
    docBadge.style.display = 'none';
    docTitle.textContent = '文档预览 (PDF / Word / PPT)';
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
  docBadge.textContent = currentDoc.renderedAsPdf
    ? `${currentDoc.ext.toUpperCase()} · 高保真`
    : currentDoc.ext.toUpperCase();
  docBadge.className = `badge ${
    currentDoc.ext === 'pdf'
      ? 'badge-pdf'
      : currentDoc.ext === 'pptx' || currentDoc.ext === 'ppt'
        ? 'badge-pptx'
        : 'badge-docx'
  }`;

  controlsBar.style.display = 'flex';
  pdfControls.style.display = pdfPageCount > 0 ? 'flex' : 'none';
  zoomControls.style.display = 'flex';
  const isOfficeDoc = currentDoc.ext !== 'pdf';
  btnHifi.style.display = isOfficeDoc && currentDoc.path && backendReady ? 'inline-flex' : 'none';
  btnHifi.classList.toggle('btn-active', Boolean(currentDoc.renderedAsPdf));
  btnHifi.textContent = currentDoc.renderedAsPdf ? '✨ 高保真 (已开)' : '✨ 高保真';
  btnReload.style.display = currentDoc.path && backendReady ? 'inline-flex' : 'none';
  btnAnnotate.style.display = currentDoc.path && canSendMessage ? 'inline-flex' : 'none';
  btnRevealLoc.style.display = currentDoc.path && backendReady ? 'inline-flex' : 'none';
  openExtWrap.style.display = currentDoc.path && backendReady ? 'inline-flex' : 'none';
  btnAskAi.style.display = currentDoc.path && canSendMessage ? 'inline-flex' : 'none';
  updateZoomControls();
  updateAnnotationBar();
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
      <span class="file-icon">${docIcon(item.ext)}</span>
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
      <span class="file-icon">${docIcon(item.ext)}</span>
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
    empty.textContent = '此目录下没有子文件夹或 PDF / Word (.docx) / PPT (.pptx) 文件';
    dirListEl.appendChild(empty);
    return;
  }

  for (const entry of dirEntries) {
    const el = document.createElement('div');
    el.className = `file-item${currentDoc?.path === entry.path ? ' active' : ''}`;
    const icon = entry.isDir ? '📁' : docIcon(entry.ext);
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

function openLoInstallModal(info: LibreOfficePromptInfo) {
  pendingLoInfo = info;
  loModalDesc.innerHTML = info.reasonLegacy
    ? '旧版 <strong>.doc / .ppt</strong> 格式需要本机安装免费开源的 <strong>LibreOffice</strong> 才能直接预览。是否需要我帮你下载安装？'
    : '<strong>高保真模式</strong>会通过免费开源的 <strong>LibreOffice</strong> 精准还原复杂图表、SmartArt 与公式排版（约 200–350 MB）。未检测到本机已安装，是否需要帮你下载安装？';
  const osLabel = info.platform === 'darwin' ? 'macOS' : info.platform === 'win32' ? 'Windows' : 'Linux';
  loModalCmd.textContent = `${osLabel} 推荐安装命令：${info.installHint}`;
  btnLoAiInstall.style.display = canSendMessage ? 'inline-flex' : 'none';
  loModalBackdrop.classList.add('open');
}

function closeLoInstallModal() {
  pendingLoInfo = null;
  loModalBackdrop.classList.remove('open');
}

async function readServerFileBytes(
  filePath: string,
  silent = false,
  displayName?: string,
): Promise<{ bytes: Uint8Array; name: string; ext: string; resolvedPath: string }> {
  const chunks: Uint8Array[] = [];
  let offset = 0;
  let totalSize = 0;
  let fileName = displayName || getPathBasename(filePath);
  let ext = filePath.split('.').pop()?.toLowerCase() || 'pdf';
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

    fileName = displayName || res.name || fileName;
    ext = res.ext || ext;
    resolvedPath = res.path || resolvedPath;
    totalSize = res.totalSize;

    chunks.push(base64ToUint8Array(res.dataBase64));

    const pct = totalSize > 0 ? Math.round((res.nextOffset / totalSize) * 100) : 100;
    if (!silent) {
      showStatus(`正在加载 ${fileName} (${pct}%)...`, false, pct);
    }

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
  return { bytes: merged, name: fileName, ext, resolvedPath };
}

async function loadFileHighFidelity(
  filePath: string,
  options?: { preserveScroll?: boolean; silent?: boolean; reasonLegacy?: boolean },
): Promise<boolean> {
  if (!backendReady) return false;
  const savedScrollLeft = options?.preserveScroll ? viewerPane.scrollLeft : 0;
  const savedScrollTop = options?.preserveScroll ? viewerPane.scrollTop : 0;
  const savedFitWidth = options?.preserveScroll ? fitWidth : true;
  const savedZoomScale = options?.preserveScroll ? zoomScale : 1.0;

  if (!options?.silent) {
    browserOpen = false;
    viewerPane.classList.remove('hidden');
    showStatus('✨ 正在使用 LibreOffice 进行高保真渲染（首次需 1–3 秒）...', false, 35);
  }

  try {
    const conv = await callBackend<{
      installed: boolean;
      pdfPath?: string;
      cached?: boolean;
      size?: number;
      platform: string;
      installHint: string;
      downloadUrl: string;
    }>('app_convert_with_libreoffice', { path: filePath });

    if (!conv.installed || !conv.pdfPath) {
      if (options?.reasonLegacy) {
        browserOpen = true;
        updateLayout();
      } else if (currentDoc) {
        // Restore existing view if user clicked High-Fidelity on an already-open docx/pptx
        await openDocumentBytes(currentDoc, {
          fitWidth: savedFitWidth,
          zoomScale: savedZoomScale,
          scrollLeft: savedScrollLeft,
          scrollTop: savedScrollTop,
        });
      }
      openLoInstallModal({
        platform: conv.platform,
        installHint: conv.installHint,
        downloadUrl: conv.downloadUrl,
        targetFilePath: filePath,
        reasonLegacy: options?.reasonLegacy,
      });
      return false;
    }

    const origName = getPathBasename(filePath);
    const origExtRaw = origName.split('.').pop()?.toLowerCase() || 'docx';
    const origExt = (
      ['pdf', 'docx', 'pptx', 'doc', 'ppt'].includes(origExtRaw) ? origExtRaw : 'docx'
    ) as CurrentDoc['ext'];

    const { bytes } = await readServerFileBytes(conv.pdfPath, options?.silent, origName);
    highFidelityMode = true;
    await openDocumentBytes(
      {
        name: origName,
        ext: origExt,
        path: filePath,
        size: bytes.byteLength,
        bytes,
        renderedAsPdf: true,
      },
      options?.preserveScroll
        ? {
            fitWidth: savedFitWidth,
            zoomScale: savedZoomScale,
            scrollLeft: savedScrollLeft,
            scrollTop: savedScrollTop,
          }
        : undefined,
    );
    await syncCurrentFileMtime();
    startFileWatch();
    void refreshRecent();
    if (!options?.silent) {
      showStatusNotice(
        conv.cached
          ? '✨ 已开启 LibreOffice 高保真预览（命中缓存）'
          : '✨ 已开启 LibreOffice 高保真预览',
      );
    }
    return true;
  } catch (err) {
    showStatus(
      `LibreOffice 高保真渲染失败：${err instanceof Error ? err.message : String(err)}`,
      true,
    );
    return false;
  }
}

async function loadFileFromServer(
  filePath: string,
  options?: { preserveScroll?: boolean; silent?: boolean; forceFast?: boolean },
) {
  if (!backendReady) return;
  const lower = filePath.toLowerCase();
  const isLegacy = lower.endsWith('.doc') || lower.endsWith('.ppt');
  if (isLegacy) {
    await loadFileHighFidelity(filePath, {
      preserveScroll: options?.preserveScroll,
      silent: options?.silent,
      reasonLegacy: true,
    });
    return;
  }

  if (highFidelityMode && !options?.forceFast && !lower.endsWith('.pdf')) {
    const ok = await loadFileHighFidelity(filePath, options);
    if (ok) return;
    highFidelityMode = false;
  }

  const savedScrollLeft = options?.preserveScroll ? viewerPane.scrollLeft : 0;
  const savedScrollTop = options?.preserveScroll ? viewerPane.scrollTop : 0;
  const savedFitWidth = options?.preserveScroll ? fitWidth : true;
  const savedZoomScale = options?.preserveScroll ? zoomScale : 1.0;

  browserOpen = false;
  viewerPane.classList.remove('hidden');
  if (!options?.silent) {
    showStatus('正在加载文档...', false, 5);
  }

  try {
    const { bytes, name, ext: rawExt, resolvedPath } = await readServerFileBytes(
      filePath,
      options?.silent,
    );
    const ext: CurrentDoc['ext'] =
      rawExt === 'docx' ? 'docx' : rawExt === 'pptx' ? 'pptx' : 'pdf';

    await openDocumentBytes(
      {
        name,
        ext,
        path: resolvedPath,
        size: bytes.byteLength,
        bytes,
        renderedAsPdf: false,
      },
      options?.preserveScroll
        ? { fitWidth: savedFitWidth, zoomScale: savedZoomScale, scrollLeft: savedScrollLeft, scrollTop: savedScrollTop }
        : undefined,
    );
    await syncCurrentFileMtime();
    startFileWatch();
    void refreshRecent();
  } catch (err) {
    if (!options?.silent) {
      showStatus(
        `加载失败：${err instanceof Error ? err.message : String(err)}`,
        true,
      );
    }
  }
}

async function openLocalFile(file: File) {
  const lower = file.name.toLowerCase();
  if (lower.endsWith('.doc') || lower.endsWith('.ppt')) {
    browserOpen = false;
    showStatus(
      `旧版 ${lower.endsWith('.ppt') ? '.ppt' : '.doc'} 格式暂不支持直接渲染，请另存为 ${lower.endsWith('.ppt') ? '.pptx' : '.docx'} 后再预览。`,
      true,
    );
    return;
  }
  if (!lower.endsWith('.pdf') && !lower.endsWith('.docx') && !lower.endsWith('.pptx')) {
    showStatus('仅支持预览 .pdf、.docx 和 .pptx 文件。', true);
    return;
  }
  browserOpen = false;
  showStatus(`正在读取 ${file.name}...`, false, 30);
  const buf = await file.arrayBuffer();
  await openDocumentBytes({
    name: file.name,
    ext: lower.endsWith('.docx') ? 'docx' : lower.endsWith('.pptx') ? 'pptx' : 'pdf',
    size: buf.byteLength,
    bytes: new Uint8Array(buf),
  });
}

async function syncCurrentFileMtime() {
  if (!currentDoc?.path || !backendReady) {
    lastKnownMtime = 0;
    return;
  }
  try {
    const st = await callBackend<{ mtime: number }>('app_file_stat', { path: currentDoc.path });
    if (typeof st.mtime === 'number') {
      lastKnownMtime = st.mtime;
    }
  } catch {
    // ignore
  }
}

function stopFileWatch() {
  if (fileWatchTimer !== undefined) {
    window.clearInterval(fileWatchTimer);
    fileWatchTimer = undefined;
  }
}

function startFileWatch() {
  stopFileWatch();
  if (!currentDoc?.path || !backendReady) return;
  fileWatchTimer = window.setInterval(async () => {
    if (
      !currentDoc?.path ||
      !backendReady ||
      isAutoReloading ||
      document.visibilityState === 'hidden'
    ) {
      return;
    }
    try {
      const st = await callBackend<{ mtime: number }>('app_file_stat', { path: currentDoc.path });
      if (typeof st.mtime === 'number' && lastKnownMtime > 0 && st.mtime > lastKnownMtime + 50) {
        isAutoReloading = true;
        try {
          await loadFileFromServer(currentDoc.path, { preserveScroll: true, silent: true });
          showStatusNotice('✅ 检测到文档已更新，已自动刷新预览');
        } finally {
          isAutoReloading = false;
        }
      }
    } catch {
      // non-fatal
    }
  }, 2500);
}

async function openDocumentBytes(
  doc: CurrentDoc,
  restore?: { fitWidth: boolean; zoomScale: number; scrollLeft: number; scrollTop: number },
) {
  cleanupViewer();
  currentDoc = doc;
  fitWidth = restore ? restore.fitWidth : true;
  zoomScale = restore ? restore.zoomScale : 1.0;
  updateLayout();
  renderConvFiles();
  renderRecentFiles();
  renderDirEntries();

  if (doc.ext === 'pdf' || doc.renderedAsPdf) {
    await renderPdf(doc.bytes);
  } else if (doc.ext === 'pptx') {
    await renderPptxDocument(doc.bytes);
  } else {
    await renderDocx(doc.bytes);
  }

  if (restore) {
    viewerPane.scrollLeft = restore.scrollLeft;
    viewerPane.scrollTop = restore.scrollTop;
  }
}

function cleanupViewer() {
  stopFileWatch();
  clearAnnotations();
  closeAnnoModal();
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

  if (!isPdfViewActive()) {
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
  if (!pdfDoc || !isPdfViewActive()) return;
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
      disableFontFace: true,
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

// --- PowerPoint (PPTX) Renderer ---
async function renderPptxDocument(bytes: Uint8Array) {
  showStatus('正在渲染 PPT 幻灯片...', false, 70);
  try {
    viewerContent.innerHTML = '';
    const scaleBox = document.createElement('div');
    scaleBox.className = 'docx-scale-box';
    const docHost = document.createElement('div');
    docHost.className = 'docx-host';
    scaleBox.appendChild(docHost);
    viewerContent.appendChild(scaleBox);

    const { pageCount, slideWidth, slideHeight } = await renderPptx(bytes, docHost);
    pptxSlideWidthPx = slideWidth;
    pptxSlideHeightPx = slideHeight;
    pdfPageCount = pageCount;
    pdfCurrentPage = 1;
    pageTotal.textContent = `/ ${pageCount}`;
    pageInput.max = String(Math.max(1, pageCount));
    pageInput.value = '1';
    pdfControls.style.display = pageCount > 0 ? 'flex' : 'none';

    const slides = Array.from(docHost.querySelectorAll('section.pptx-slide')) as HTMLElement[];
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
    slides.forEach((s) => activeObserver?.observe(s));

    docxBaseWidth = Math.max(slideWidth, 640);
    docxBaseHeight = Math.max(docHost.scrollHeight, 480);
    applyDocxZoom();
  } catch (err) {
    showStatus(
      `PPT 渲染失败：${err instanceof Error ? err.message : String(err)}`,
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
  if (!currentDoc || annotateMode) return;
  const target = e.target as HTMLElement | null;
  if (target?.closest('button, input, a')) return;
  if (fitWidth || zoomScale < 1.35) {
    applyZoomInteractive(1.5, { clientX: e.clientX, clientY: e.clientY });
  } else {
    fitWidth = true;
    if (isPdfViewActive()) void layoutPdfPages();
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
  const isMiddle = e.button === 1;
  // Disable left-button panning while in annotation mode so text selection / box drawing works cleanly
  if (annotateMode && !isMiddle) return;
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

// --- Interactive Sidebar Annotation (Word text/paragraph & PDF region box) ---
function openAnnoModal(draft: PendingAnnotationDraft) {
  pendingDraft = draft;
  const tagLabel =
    draft.regionKind === 'blank'
      ? ' · 空白区域（新增内容/排版）'
      : draft.regionKind === 'shapes'
        ? ' · 框选区域（美化/改排版）'
        : '';
  annoModalTitle.textContent = `✏️ 标注修改 · 第 ${draft.page} 页${tagLabel}`;
  if (draft.quote) {
    annoModalQuote.textContent = `「${draft.quote}」`;
  } else if (draft.regionKind === 'blank' && draft.rectNorm) {
    const r = draft.rectNorm;
    annoModalQuote.textContent = `空白区域（位置 x=${(r.x * 100).toFixed(0)}%, y=${(r.y * 100).toFixed(0)}%, 宽=${(r.w * 100).toFixed(0)}%, 高=${(r.h * 100).toFixed(0)}%），可直接要求 AI 在此新增文本框、卡片、表格或美化元素`;
  } else {
    annoModalQuote.textContent = '（框选了页面区域，已记录精确位置供 AI 处理）';
  }
  if (draft.snapshotDataUrl) {
    annoModalThumb.src = draft.snapshotDataUrl;
    annoModalThumb.style.display = 'block';
  } else {
    annoModalThumb.style.display = 'none';
    annoModalThumb.src = '';
  }
  annoModalInput.placeholder =
    draft.regionKind === 'blank'
      ? '输入你想在这个空白区域添加的内容或视觉元素（如：在这里添加一个3列核心数据卡片 / 插入总结对比表）...\n按 ⌘/Ctrl + Enter 立即发送'
      : draft.regionKind === 'shapes'
        ? '输入你想如何美化/调整这个区域（如：重新美化排版、改为双栏卡片、统一配色与对齐）...\n按 ⌘/Ctrl + Enter 立即发送'
        : '输入你希望 AI 如何修改这里（如：精简表述 / 修正错别字 / 补充数据 / 改为分点列出）...\n按 ⌘/Ctrl + Enter 立即发送';
  annoModalInput.value = '';
  annoModalBackdrop.classList.add('open');
  window.setTimeout(() => annoModalInput.focus(), 30);
}

function closeAnnoModal() {
  pendingDraft = null;
  annoModalBackdrop.classList.remove('open');
}

function commitDraftToItem(comment: string): AnnotationItem | null {
  if (!pendingDraft) return null;
  const id = nextAnnoId++;
  let boxEl: HTMLElement | null = null;
  if (pendingDraft.pageWrapEl && pendingDraft.rectNorm) {
    boxEl = document.createElement('div');
    boxEl.className = 'pdf-anno-box';
    boxEl.style.left = `${pendingDraft.rectNorm.x * 100}%`;
    boxEl.style.top = `${pendingDraft.rectNorm.y * 100}%`;
    boxEl.style.width = `${pendingDraft.rectNorm.w * 100}%`;
    boxEl.style.height = `${pendingDraft.rectNorm.h * 100}%`;
    const badge = document.createElement('span');
    badge.className = 'pdf-anno-badge';
    badge.textContent = `#${id}`;
    boxEl.appendChild(badge);
    pendingDraft.pageWrapEl.appendChild(boxEl);
  }
  if (pendingDraft.targetEl) {
    pendingDraft.targetEl.classList.add('docx-annotated-mark');
  }
  const item: AnnotationItem = {
    id,
    page: pendingDraft.page,
    quote: pendingDraft.quote,
    context: pendingDraft.context,
    comment,
    snapshotPath: pendingDraft.snapshotPath,
    rectNorm: pendingDraft.rectNorm,
    emuRect: pendingDraft.emuRect,
    regionKind: pendingDraft.regionKind,
    targetEl: pendingDraft.targetEl,
    boxEl,
  };
  return item;
}

async function sendAnnotationsToAi(items: AnnotationItem[]) {
  if (!currentDoc?.path || !canSendMessage || !items.length) return;
  const lines: string[] = [
    '[Doc Viewer 修改指令]',
    `目标文件：${currentDoc.path}`,
    `文件类型：.${currentDoc.ext}`,
    '',
    '请直接按以下在侧边栏标注的位置和要求修改该本地文件（保留原有排版样式），修改完成后回复修改摘要：',
    '',
  ];

  items.forEach((item, idx) => {
    lines.push(`### 修改 ${idx + 1}（第 ${item.page} 页）`);
    if (item.regionKind === 'blank') {
      lines.push('- **区域类型**：幻灯片空白区域（请在此区域坐标内新增内容/视觉卡片/元素）');
    } else if (item.regionKind === 'shapes') {
      lines.push('- **区域类型**：幻灯片框选区域（请美化排版或调整框内元素）');
    }
    if (item.quote) {
      lines.push(`- **定位原文**：${item.quote}`);
    }
    if (item.context && item.context !== item.quote) {
      lines.push(`- **所在段落/框内元素上下文**：${item.context}`);
    }
    if (item.snapshotPath) {
      lines.push(`- **框选区域截图**：${item.snapshotPath}`);
    }
    if (item.rectNorm) {
      const r = item.rectNorm;
      lines.push(
        `- **页面归一化坐标**：x=${(r.x * 100).toFixed(1)}%, y=${(r.y * 100).toFixed(1)}%, w=${(r.w * 100).toFixed(1)}%, h=${(r.h * 100).toFixed(1)}%`,
      );
    }
    if (item.emuRect) {
      const e = item.emuRect;
      lines.push(
        `- **PPT 精确 EMU 坐标**：x=${e.x}, y=${e.y}, cx=${e.cx}, cy=${e.cy}（画布总尺寸：${e.slideCx} × ${e.slideCy} EMU）`,
      );
    }
    lines.push(`- **修改要求**：${item.comment}`);
    lines.push('');
  });

  const prompt = lines.join('\n');
  try {
    if (isSidecarMode && window.sidecar?.agent) {
      await window.sidecar.agent.sendMessage(prompt);
    } else {
      await app.sendMessage({
        role: 'user',
        content: [{ type: 'text', text: prompt }],
      });
    }
    showStatusNotice(`🚀 已发送 ${items.length} 处修改指令给 AI，文档保存后将自动刷新`);
  } catch (err) {
    alert(`发送修改指令失败：${err instanceof Error ? err.message : String(err)}`);
  }
}

// Word (.docx) click or drag-select annotation handler
viewerContent.addEventListener('mouseup', (e) => {
  if (!annotateMode || isPdfViewActive() || currentDoc?.ext !== 'docx') return;
  if ((e.target as HTMLElement | null)?.closest('button, input, a, summary')) return;

  const target = e.target as HTMLElement | null;
  const section = target?.closest('section.docx') as HTMLElement | null;
  if (!section) return;
  const page = Number(section.dataset.page || '1');

  const sel = window.getSelection();
  const selectedText = sel ? sel.toString().trim() : '';
  const block = (target?.closest('p, td, th, li, h1, h2, h3, h4, h5, h6') ||
    (sel?.anchorNode instanceof Element
      ? sel.anchorNode.closest('p, td, th, li')
      : sel?.anchorNode?.parentElement?.closest('p, td, th, li'))) as HTMLElement | null;

  const blockText = block?.innerText?.trim() || '';
  const quote = selectedText || blockText;
  if (!quote) return;

  const clippedQuote = quote.length > 500 ? `${quote.slice(0, 500)}...` : quote;
  const clippedContext =
    blockText && blockText !== quote
      ? blockText.length > 600
        ? `${blockText.slice(0, 600)}...`
        : blockText
      : undefined;

  if (sel) sel.removeAllRanges();
  openAnnoModal({
    page,
    quote: clippedQuote,
    context: clippedContext,
    targetEl: block,
  });
});

// PPTX region-box drag selection (blank area OR multi-shape beautify) + click-to-edit text box
let pptxDragState: {
  slideEl: HTMLElement;
  pageNum: number;
  startClientX: number;
  startClientY: number;
  startNormX: number;
  startNormY: number;
  drawEl: HTMLDivElement;
  downTarget: HTMLElement | null;
} | null = null;

viewerContent.addEventListener('mousedown', (e) => {
  if (!annotateMode || isPdfViewActive() || currentDoc?.ext !== 'pptx' || e.button !== 0) return;
  if ((e.target as HTMLElement | null)?.closest('button, input, a, summary, .pptx-notes')) return;
  const slideEl = (e.target as HTMLElement | null)?.closest('section.pptx-slide') as HTMLElement | null;
  if (!slideEl) return;
  e.preventDefault();

  const rect = slideEl.getBoundingClientRect();
  const startNormX = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
  const startNormY = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
  const drawEl = document.createElement('div');
  drawEl.className = 'pdf-draw-rect';
  drawEl.style.left = `${startNormX * 100}%`;
  drawEl.style.top = `${startNormY * 100}%`;
  drawEl.style.width = '0%';
  drawEl.style.height = '0%';
  slideEl.appendChild(drawEl);

  pptxDragState = {
    slideEl,
    pageNum: Number(slideEl.dataset.page || '1'),
    startClientX: e.clientX,
    startClientY: e.clientY,
    startNormX,
    startNormY,
    drawEl,
    downTarget: e.target as HTMLElement | null,
  };
});

window.addEventListener('mousemove', (e) => {
  if (!pptxDragState) return;
  const rect = pptxDragState.slideEl.getBoundingClientRect();
  if (rect.width <= 0 || rect.height <= 0) return;
  const curNormX = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
  const curNormY = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
  const left = Math.min(pptxDragState.startNormX, curNormX);
  const top = Math.min(pptxDragState.startNormY, curNormY);
  const w = Math.abs(curNormX - pptxDragState.startNormX);
  const h = Math.abs(curNormY - pptxDragState.startNormY);
  pptxDragState.drawEl.style.left = `${left * 100}%`;
  pptxDragState.drawEl.style.top = `${top * 100}%`;
  pptxDragState.drawEl.style.width = `${w * 100}%`;
  pptxDragState.drawEl.style.height = `${h * 100}%`;
});

window.addEventListener('mouseup', (e) => {
  if (!pptxDragState) return;
  const state = pptxDragState;
  pptxDragState = null;
  state.drawEl.remove();

  const dx = Math.abs(e.clientX - state.startClientX);
  const dy = Math.abs(e.clientY - state.startClientY);

  // Small click (< 10px drag) -> select clicked text box / table cell directly
  if (dx < 10 && dy < 10) {
    const block = state.downTarget?.closest('p, td, th, .pptx-shape') as HTMLElement | null;
    const text = block?.innerText?.trim() || '';
    if (!text) return;
    const shapeName =
      block?.dataset?.shape || state.downTarget?.closest<HTMLElement>('[data-shape]')?.dataset?.shape;
    openAnnoModal({
      page: state.pageNum,
      quote: text.length > 500 ? `${text.slice(0, 500)}...` : text,
      context: shapeName ? `[形状/区域: ${shapeName}]` : undefined,
      targetEl: block,
    });
    return;
  }

  // Region box drag selection on PPTX slide (works on blank areas AND across multiple shapes!)
  const slideRect = state.slideEl.getBoundingClientRect();
  if (slideRect.width <= 0 || slideRect.height <= 0) return;

  const endNormX = Math.max(0, Math.min(1, (e.clientX - slideRect.left) / slideRect.width));
  const endNormY = Math.max(0, Math.min(1, (e.clientY - slideRect.top) / slideRect.height));
  const x = Math.min(state.startNormX, endNormX);
  const y = Math.min(state.startNormY, endNormY);
  const w = Math.abs(endNormX - state.startNormX);
  const h = Math.abs(endNormY - state.startNormY);
  if (w < 0.015 || h < 0.015) return;

  const selLeft = slideRect.left + x * slideRect.width;
  const selTop = slideRect.top + y * slideRect.height;
  const selRight = selLeft + w * slideRect.width;
  const selBottom = selTop + h * slideRect.height;

  const shapes = Array.from(state.slideEl.querySelectorAll('.pptx-shape')) as HTMLElement[];
  const hitDescriptions: string[] = [];
  const hitTexts: string[] = [];
  for (const sh of shapes) {
    const sr = sh.getBoundingClientRect();
    const intersects = sr.right >= selLeft && sr.left <= selRight && sr.bottom >= selTop && sr.top <= selBottom;
    if (!intersects) continue;
    const name = sh.dataset.shape || '元素';
    const txt = sh.innerText?.replace(/\s+/g, ' ').trim() || '';
    hitDescriptions.push(txt ? `[${name}] ${txt.slice(0, 120)}` : `[${name}] (无文字图形)`);
    if (txt) hitTexts.push(txt);
  }

  const EMU_PER_PX = 9525;
  const slideCx = Math.round(pptxSlideWidthPx * EMU_PER_PX);
  const slideCy = Math.round(pptxSlideHeightPx * EMU_PER_PX);
  const emuRect = {
    x: Math.round(x * slideCx),
    y: Math.round(y * slideCy),
    cx: Math.round(w * slideCx),
    cy: Math.round(h * slideCy),
    slideCx,
    slideCy,
  };

  const regionKind: 'blank' | 'shapes' = hitDescriptions.length > 0 ? 'shapes' : 'blank';
  const combinedQuote = hitTexts.join(' / ').slice(0, 450);

  openAnnoModal({
    page: state.pageNum,
    quote: combinedQuote,
    context: hitDescriptions.length ? hitDescriptions.join(' ; ').slice(0, 700) : undefined,
    rectNorm: { x, y, w, h },
    emuRect,
    regionKind,
    pageWrapEl: state.slideEl,
  });
});

// PDF region-box drag selection + text extraction + snapshot crop
let pdfDragState: {
  pageWrap: HTMLElement;
  pageNum: number;
  startX: number;
  startY: number;
  drawEl: HTMLDivElement;
} | null = null;

viewerContent.addEventListener('mousedown', (e) => {
  if (!annotateMode || !isPdfViewActive() || e.button !== 0) return;
  const pageWrap = (e.target as HTMLElement | null)?.closest('.pdf-page-wrap') as HTMLElement | null;
  if (!pageWrap) return;
  e.preventDefault();
  const rect = pageWrap.getBoundingClientRect();
  const startX = Math.max(0, Math.min(rect.width, e.clientX - rect.left));
  const startY = Math.max(0, Math.min(rect.height, e.clientY - rect.top));
  const drawEl = document.createElement('div');
  drawEl.className = 'pdf-draw-rect';
  drawEl.style.left = `${startX}px`;
  drawEl.style.top = `${startY}px`;
  drawEl.style.width = '0px';
  drawEl.style.height = '0px';
  pageWrap.appendChild(drawEl);
  pdfDragState = {
    pageWrap,
    pageNum: Number(pageWrap.dataset.page || '1'),
    startX,
    startY,
    drawEl,
  };
});

window.addEventListener('mousemove', (e) => {
  if (!pdfDragState) return;
  const rect = pdfDragState.pageWrap.getBoundingClientRect();
  const curX = Math.max(0, Math.min(rect.width, e.clientX - rect.left));
  const curY = Math.max(0, Math.min(rect.height, e.clientY - rect.top));
  const left = Math.min(pdfDragState.startX, curX);
  const top = Math.min(pdfDragState.startY, curY);
  const w = Math.abs(curX - pdfDragState.startX);
  const h = Math.abs(curY - pdfDragState.startY);
  pdfDragState.drawEl.style.left = `${left}px`;
  pdfDragState.drawEl.style.top = `${top}px`;
  pdfDragState.drawEl.style.width = `${w}px`;
  pdfDragState.drawEl.style.height = `${h}px`;
});

window.addEventListener('mouseup', async (e) => {
  if (!pdfDragState) return;
  const state = pdfDragState;
  pdfDragState = null;

  const rect = state.pageWrap.getBoundingClientRect();
  const endX = Math.max(0, Math.min(rect.width, e.clientX - rect.left));
  const endY = Math.max(0, Math.min(rect.height, e.clientY - rect.top));
  const left = Math.min(state.startX, endX);
  const top = Math.min(state.startY, endY);
  const w = Math.abs(endX - state.startX);
  const h = Math.abs(endY - state.startY);
  state.drawEl.remove();

  if (w < 12 || h < 12 || rect.width <= 0 || rect.height <= 0) return;

  const rectNorm = {
    x: left / rect.width,
    y: top / rect.height,
    w: w / rect.width,
    h: h / rect.height,
  };

  // 1. Extract text inside the drawn rectangle using PDF.js textContent
  let extractedText = '';
  if (pdfDoc) {
    try {
      const page = await pdfDoc.getPage(state.pageNum);
      const vp = page.getViewport({ scale: 1 });
      const tc = await page.getTextContent();
      const selLeft = rectNorm.x * vp.width;
      const selTop = rectNorm.y * vp.height;
      const selRight = (rectNorm.x + rectNorm.w) * vp.width;
      const selBottom = (rectNorm.y + rectNorm.h) * vp.height;

      const parts: string[] = [];
      for (const rawItem of tc.items) {
        const item = rawItem as { str?: string; transform?: number[]; width?: number; height?: number };
        if (!item.str || !item.transform) continue;
        const [vx, vy] = vp.convertToViewportPoint(item.transform[4], item.transform[5]);
        const iw = item.width || 8;
        const ih = Math.abs(item.height || item.transform[3] || 10);
        const ix1 = vx;
        const iy1 = vy - ih;
        const ix2 = vx + iw;
        const iy2 = vy + 2;
        const intersects = ix2 >= selLeft && ix1 <= selRight && iy2 >= selTop && iy1 <= selBottom;
        if (intersects) parts.push(item.str);
      }
      extractedText = parts.join(' ').replace(/\s+/g, ' ').trim();
    } catch {
      // fallback to visual snapshot only
    }
  }

  // 2. Crop exact canvas region to PNG snapshot so AI can also see visual/scanned content
  let snapshotDataUrl: string | undefined;
  let snapshotPath: string | undefined;
  const srcCanvas = state.pageWrap.querySelector('canvas');
  if (srcCanvas && srcCanvas.width > 0 && srcCanvas.height > 0) {
    try {
      const sx = Math.max(0, Math.floor(rectNorm.x * srcCanvas.width));
      const sy = Math.max(0, Math.floor(rectNorm.y * srcCanvas.height));
      const sw = Math.max(1, Math.min(srcCanvas.width - sx, Math.ceil(rectNorm.w * srcCanvas.width)));
      const sh = Math.max(1, Math.min(srcCanvas.height - sy, Math.ceil(rectNorm.h * srcCanvas.height)));
      const crop = document.createElement('canvas');
      crop.width = sw;
      crop.height = sh;
      const cctx = crop.getContext('2d');
      if (cctx) {
        cctx.fillStyle = '#ffffff';
        cctx.fillRect(0, 0, sw, sh);
        cctx.drawImage(srcCanvas, sx, sy, sw, sh, 0, 0, sw, sh);
        snapshotDataUrl = crop.toDataURL('image/png');
        if (backendReady) {
          const saved = await callBackend<{ path: string }>('app_save_snapshot', {
            pngDataUrl: snapshotDataUrl,
          });
          snapshotPath = saved.path;
        }
      }
    } catch {
      // non-fatal
    }
  }

  openAnnoModal({
    page: state.pageNum,
    quote: extractedText.slice(0, 500),
    snapshotDataUrl,
    snapshotPath,
    rectNorm,
    pageWrapEl: state.pageWrap,
  });
});

btnAnnoCancelX.onclick = closeAnnoModal;
btnAnnoCancel.onclick = closeAnnoModal;
annoModalBackdrop.onclick = (e) => {
  if (e.target === annoModalBackdrop) closeAnnoModal();
};

btnAnnoQueue.onclick = () => {
  const comment = annoModalInput.value.trim();
  if (!comment) {
    annoModalInput.focus();
    return;
  }
  const item = commitDraftToItem(comment);
  if (item) {
    annotations.push(item);
    updateAnnotationBar();
  }
  closeAnnoModal();
};

btnAnnoSendNow.onclick = async () => {
  const comment = annoModalInput.value.trim();
  if (!comment) {
    annoModalInput.focus();
    return;
  }
  const item = commitDraftToItem(comment);
  closeAnnoModal();
  if (item) {
    const batch = [...annotations, item];
    clearAnnotations();
    await sendAnnotationsToAi(batch);
  }
};

annoModalInput.addEventListener('keydown', (e) => {
  if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
    e.preventDefault();
    btnAnnoSendNow.click();
  }
});

btnAnnoClear.onclick = clearAnnotations;
btnAnnoSendAll.onclick = async () => {
  if (!annotations.length) return;
  const batch = [...annotations];
  clearAnnotations();
  await sendAnnotationsToAi(batch);
};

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
    if (isPdfViewActive()) void layoutPdfPages();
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
  if (isPdfViewActive()) void layoutPdfPages();
  else applyDocxZoom();
};

btnWheelZoom.onclick = () => {
  wheelZoomMode = !wheelZoomMode;
  updateZoomControls();
};

btnHifi.onclick = async () => {
  if (!currentDoc?.path || !backendReady) return;
  if (currentDoc.renderedAsPdf) {
    if (currentDoc.ext === 'doc' || currentDoc.ext === 'ppt') {
      showStatusNotice('旧版 .doc / .ppt 格式需要高保真模式才能预览');
      return;
    }
    highFidelityMode = false;
    await loadFileFromServer(currentDoc.path, { preserveScroll: true, forceFast: true });
    showStatusNotice('已切回离线快速预览模式');
  } else {
    await loadFileHighFidelity(currentDoc.path, { preserveScroll: true });
  }
};

btnLoCancelX.onclick = closeLoInstallModal;
btnLoCancel.onclick = closeLoInstallModal;
loModalBackdrop.onclick = (e) => {
  if (e.target === loModalBackdrop) closeLoInstallModal();
};

btnLoDownload.onclick = async () => {
  const url = pendingLoInfo?.downloadUrl || 'https://www.libreoffice.org/download/download-libreoffice/';
  closeLoInstallModal();
  try {
    await callBackend('app_open_download_url', { url });
    showStatusNotice('🌐 已在浏览器打开 LibreOffice 官网下载页');
  } catch (err) {
    alert(`无法打开浏览器：${err instanceof Error ? err.message : String(err)}`);
  }
};

btnLoAiInstall.onclick = async () => {
  const info = pendingLoInfo;
  closeLoInstallModal();
  if (!canSendMessage || !info) return;
  const lines = [
    '[Doc Viewer 安装请求]',
    '我在文档预览侧边栏中尝试开启 LibreOffice 高保真模式，但本机尚未安装 LibreOffice，请帮我下载并安装 LibreOffice。',
    `- 当前系统：${info.platform}`,
    `- 推荐安装方式：${info.installHint}`,
    `- 官方下载页：${info.downloadUrl}`,
  ];
  if (info.targetFilePath) {
    lines.push(`- 待预览文件：${info.targetFilePath}`);
  }
  const prompt = lines.join('\n');
  try {
    if (isSidecarMode && window.sidecar?.agent) {
      await window.sidecar.agent.sendMessage(prompt);
    } else {
      await app.sendMessage({
        role: 'user',
        content: [{ type: 'text', text: prompt }],
      });
    }
    showStatusNotice('🤖 已请 AI 协助下载安装 LibreOffice');
  } catch (err) {
    alert(`发送安装请求失败：${err instanceof Error ? err.message : String(err)}`);
  }
};

btnAnnotate.onclick = () => {
  if (!currentDoc) return;
  annotateMode = !annotateMode;
  updatePanCursor();
  updateAnnotationBar();
};

btnReload.onclick = async () => {
  if (!currentDoc?.path) return;
  await loadFileFromServer(currentDoc.path, { preserveScroll: true });
  showStatusNotice('✅ 已重新加载文档');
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
  if (
    lower.endsWith('.pdf') ||
    lower.endsWith('.docx') ||
    lower.endsWith('.doc') ||
    lower.endsWith('.pptx') ||
    lower.endsWith('.ppt')
  ) {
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
    if (isPdfViewActive()) void layoutPdfPages();
    else if (currentDoc?.ext === 'docx' || currentDoc?.ext === 'pptx') applyDocxZoom();
  }, 180);
});

// Keyboard shortcuts
window.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') {
    closeOpenExtMenu();
    closeAnnoModal();
    closeLoInstallModal();
    return;
  }
  if (
    document.activeElement === pathInput ||
    document.activeElement === pageInput ||
    document.activeElement === annoModalInput
  ) {
    return;
  }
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
