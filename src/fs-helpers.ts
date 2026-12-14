import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import crypto from 'node:crypto';
import { execFile } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';

export const DEFAULT_CHUNK_SIZE = 1536 * 1024;
export const MAX_CHUNK_SIZE = 3 * 1024 * 1024;
export const SUPPORTED_EXTS = new Set(['.pdf', '.docx', '.pptx']);
export const LEGACY_OFFICE_EXTS = new Set(['.doc', '.ppt']);
export const BROWSABLE_EXTS = new Set(['.pdf', '.docx', '.pptx', '.doc', '.ppt']);
const OPEN_ALLOWED_EXTS = new Set(['.pdf', '.docx', '.doc', '.pptx', '.ppt']);
const LIBREOFFICE_CONVERTIBLE_EXTS = new Set(['.docx', '.doc', '.pptx', '.ppt']);
export const LIBREOFFICE_DOWNLOAD_URL = 'https://www.libreoffice.org/download/download-libreoffice/';

export interface RecentFile {
  path: string;
  name: string;
  ext: string;
  openedAt: number;
}

export interface OpenWithApp {
  id: string;
  name: string;
  icon: string;
  path?: string;
}

/**
 * Normalizes a local path or file:// URI on macOS, Linux, and Windows.
 */
export function normalizeInputPath(raw: string, platform: NodeJS.Platform = process.platform): string {
  let trimmed = raw.trim();
  if (/^file:\/\//i.test(trimmed)) {
    try {
      // Handle file:///C:/... on Windows and file:///Users/... on POSIX
      if (platform === 'win32' || /^file:\/\/\/[A-Za-z]:/i.test(trimmed)) {
        trimmed = decodeURIComponent(trimmed.replace(/^file:\/\/\//i, ''));
      } else {
        trimmed = fileURLToPath(trimmed);
      }
    } catch {
      trimmed = trimmed.replace(/^file:\/\//i, '');
      try {
        trimmed = decodeURIComponent(trimmed);
      } catch {
        // keep as-is
      }
    }
  }

  // Strip stray leading slash before Windows drive letter (e.g. /C:/Users/...)
  if (/^\/[A-Za-z]:[\\/]/.test(trimmed)) {
    trimmed = trimmed.slice(1);
  }

  if (trimmed === '~') return os.homedir();
  if (trimmed.startsWith('~/') || trimmed.startsWith('~\\')) {
    return path.join(os.homedir(), trimmed.slice(2));
  }
  return trimmed;
}

export function expandPath(raw: string): string {
  const normalized = normalizeInputPath(raw);
  return path.resolve(normalized);
}

export async function readRecentFiles(recentJsonPath: string): Promise<RecentFile[]> {
  try {
    const raw = await fs.readFile(recentJsonPath, 'utf8');
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    const existing: RecentFile[] = [];
    for (const item of parsed) {
      if (item && typeof item.path === 'string') {
        try {
          await fs.access(item.path);
          existing.push(item as RecentFile);
        } catch {
          // skip deleted files
        }
      }
    }
    return existing.slice(0, 15);
  } catch {
    return [];
  }
}

export async function recordRecentFile(
  dataDir: string,
  recentJsonPath: string,
  filePath: string,
): Promise<void> {
  try {
    await fs.mkdir(dataDir, { recursive: true });
    const list = await readRecentFiles(recentJsonPath);
    const ext = path.extname(filePath).toLowerCase().replace(/^\./, '');
    const next: RecentFile[] = [
      {
        path: filePath,
        name: path.basename(filePath),
        ext,
        openedAt: Date.now(),
      },
      ...list.filter((r) => r.path !== filePath),
    ].slice(0, 15);
    await fs.writeFile(recentJsonPath, JSON.stringify(next, null, 2), 'utf8');
  } catch {
    // non-fatal
  }
}

export async function getQuickDirs(): Promise<Array<{ label: string; path: string }>> {
  const home = os.homedir();
  const candidates = [
    { label: '桌面', path: path.join(home, 'Desktop') },
    { label: '文稿', path: path.join(home, 'Documents') },
    { label: '下载', path: path.join(home, 'Downloads') },
    ...(process.platform === 'win32'
      ? [
          { label: '桌面 (OneDrive)', path: path.join(home, 'OneDrive', 'Desktop') },
          { label: '文稿 (OneDrive)', path: path.join(home, 'OneDrive', 'Documents') },
        ]
      : []),
    { label: '主目录', path: home },
  ];
  const out: Array<{ label: string; path: string }> = [];
  for (const c of candidates) {
    try {
      const st = await fs.stat(c.path);
      if (st.isDirectory()) out.push(c);
    } catch {
      // ignore missing dirs
    }
  }
  return out;
}

export async function listDirectory(dirPath: string) {
  const resolved = expandPath(dirPath);
  const st = await fs.stat(resolved);
  if (!st.isDirectory()) {
    throw new Error(`路径不是文件夹: ${resolved}`);
  }
  const dirents = await fs.readdir(resolved, { withFileTypes: true });
  const folders: Array<{ name: string; path: string; isDir: boolean }> = [];
  const files: Array<{
    name: string;
    path: string;
    isDir: boolean;
    ext: string;
    size: number;
    mtime: number;
  }> = [];

  for (const d of dirents) {
    if (d.name.startsWith('.') || d.name.startsWith('~$')) continue;
    const full = path.join(resolved, d.name);
    if (d.isDirectory()) {
      folders.push({ name: d.name, path: full, isDir: true });
    } else if (d.isFile()) {
      const ext = path.extname(d.name).toLowerCase();
      if (BROWSABLE_EXTS.has(ext)) {
        try {
          const fst = await fs.stat(full);
          files.push({
            name: d.name,
            path: full,
            isDir: false,
            ext: ext.slice(1),
            size: fst.size,
            mtime: fst.mtimeMs,
          });
        } catch {
          // ignore unreadable
        }
      }
    }
  }

  folders.sort((a, b) => a.name.localeCompare(b.name, 'zh-CN'));
  files.sort((a, b) => b.mtime - a.mtime);

  const parent = path.dirname(resolved);
  return {
    cwd: resolved,
    parent: parent !== resolved ? parent : null,
    entries: [...folders, ...files],
  };
}

export async function readFileChunk(
  dataDir: string,
  recentJsonPath: string,
  rawPath: string,
  offset = 0,
  length = DEFAULT_CHUNK_SIZE,
) {
  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!BROWSABLE_EXTS.has(ext)) {
    throw new Error(`不支持的文件格式: ${ext}（支持 .pdf / .docx / .pptx / .doc / .ppt）`);
  }

  const st = await fs.stat(resolved);
  if (!st.isFile()) {
    throw new Error(`目标不是文件: ${resolved}`);
  }

  const safeLen = Math.min(MAX_CHUNK_SIZE, Math.max(1, length));
  const readLen = Math.min(safeLen, Math.max(0, st.size - offset));
  const buf = Buffer.alloc(readLen);
  if (readLen > 0) {
    const fh = await fs.open(resolved, 'r');
    try {
      await fh.read(buf, 0, readLen, offset);
    } finally {
      await fh.close();
    }
  }

  if (offset === 0) {
    await recordRecentFile(dataDir, recentJsonPath, resolved);
  }

  const nextOffset = offset + readLen;
  return {
    path: resolved,
    name: path.basename(resolved),
    ext: ext.slice(1),
    offset,
    length: readLen,
    totalSize: st.size,
    nextOffset,
    hasMore: nextOffset < st.size,
    dataBase64: buf.toString('base64'),
  };
}

async function exists(p: string): Promise<boolean> {
  try {
    await fs.access(p);
    return true;
  } catch {
    return false;
  }
}

export async function listOpenWithApps(rawPath: string): Promise<OpenWithApp[]> {
  const ext = path.extname(normalizeInputPath(rawPath)).toLowerCase();
  const isPdf = ext === '.pdf';
  const isPpt = ext === '.pptx' || ext === '.ppt';
  const apps: OpenWithApp[] = [
    { id: '__default__', name: '系统默认应用', icon: '⚡' },
  ];

  if (process.platform === 'darwin') {
    const appRoots = [
      '/System/Applications',
      '/Applications',
      path.join(os.homedir(), 'Applications'),
    ];
    const candidates: Array<{ bundle: string; label: string; icon: string }> = isPdf
      ? [
          { bundle: 'Preview.app', label: '预览 (Preview)', icon: '🔍' },
          { bundle: 'Adobe Acrobat.app', label: 'Adobe Acrobat', icon: '📕' },
          { bundle: 'Adobe Acrobat Reader.app', label: 'Adobe Acrobat Reader', icon: '📕' },
          { bundle: 'PDF Expert.app', label: 'PDF Expert', icon: '📄' },
          { bundle: 'WPS Office.app', label: 'WPS Office', icon: '📝' },
          { bundle: 'wpsoffice.app', label: 'WPS Office', icon: '📝' },
          { bundle: 'Google Chrome.app', label: 'Google Chrome', icon: '🌐' },
          { bundle: 'Microsoft Edge.app', label: 'Microsoft Edge', icon: '🌐' },
          { bundle: 'Safari.app', label: 'Safari 浏览器', icon: '🧭' },
          { bundle: 'Arc.app', label: 'Arc 浏览器', icon: '🌐' },
          { bundle: 'Firefox.app', label: 'Firefox', icon: '🦊' },
          { bundle: 'Skim.app', label: 'Skim', icon: '📖' },
          { bundle: 'Books.app', label: '图书 (Books)', icon: '📚' },
        ]
      : isPpt
        ? [
            { bundle: 'Keynote.app', label: 'Keynote 讲演', icon: '🎬' },
            { bundle: 'Microsoft PowerPoint.app', label: 'Microsoft PowerPoint', icon: '📙' },
            { bundle: 'WPS Office.app', label: 'WPS Office', icon: '📝' },
            { bundle: 'wpsoffice.app', label: 'WPS Office', icon: '📝' },
            { bundle: 'LibreOffice.app', label: 'LibreOffice', icon: '📃' },
            { bundle: 'ONLYOFFICE.app', label: 'ONLYOFFICE', icon: '📄' },
          ]
        : [
            { bundle: 'Microsoft Word.app', label: 'Microsoft Word', icon: '📘' },
            { bundle: 'Pages.app', label: 'Pages 文稿', icon: '📄' },
            { bundle: 'WPS Office.app', label: 'WPS Office', icon: '📝' },
            { bundle: 'wpsoffice.app', label: 'WPS Office', icon: '📝' },
            { bundle: 'LibreOffice.app', label: 'LibreOffice', icon: '📃' },
            { bundle: 'ONLYOFFICE.app', label: 'ONLYOFFICE', icon: '📄' },
            { bundle: 'TextEdit.app', label: '文本编辑 (TextEdit)', icon: '✏️' },
          ];

    const seenLabels = new Set<string>();
    for (const c of candidates) {
      if (seenLabels.has(c.label)) continue;
      for (const rootDir of appRoots) {
        const full = path.join(rootDir, c.bundle);
        if (await exists(full)) {
          seenLabels.add(c.label);
          apps.push({ id: full, name: c.label, icon: c.icon, path: full });
          break;
        }
      }
    }

    apps.push({ id: '__browse_app__', name: '选择其他应用程序...', icon: '🧩' });
    return apps;
  }

  if (process.platform === 'win32') {
    const pf = process.env.ProgramFiles || 'C:\\Program Files';
    const pf86 = process.env['ProgramFiles(x86)'] || 'C:\\Program Files (x86)';
    const localApp = process.env.LOCALAPPDATA || path.join(os.homedir(), 'AppData', 'Local');

    const winCandidates: Array<{ label: string; icon: string; paths: string[] }> = isPdf
      ? [
          {
            label: 'Microsoft Edge',
            icon: '🌐',
            paths: [
              path.join(pf86, 'Microsoft', 'Edge', 'Application', 'msedge.exe'),
              path.join(pf, 'Microsoft', 'Edge', 'Application', 'msedge.exe'),
            ],
          },
          {
            label: 'Google Chrome',
            icon: '🌐',
            paths: [
              path.join(pf, 'Google', 'Chrome', 'Application', 'chrome.exe'),
              path.join(pf86, 'Google', 'Chrome', 'Application', 'chrome.exe'),
              path.join(localApp, 'Google', 'Chrome', 'Application', 'chrome.exe'),
            ],
          },
          {
            label: 'Adobe Acrobat',
            icon: '📕',
            paths: [
              path.join(pf, 'Adobe', 'Acrobat DC', 'Acrobat', 'Acrobat.exe'),
              path.join(pf86, 'Adobe', 'Acrobat Reader DC', 'Reader', 'AcroRd32.exe'),
            ],
          },
          {
            label: 'WPS Office',
            icon: '📝',
            paths: [
              path.join(localApp, 'Kingsoft', 'WPS Office', 'ksolaunch.exe'),
              path.join(pf86, 'Kingsoft', 'WPS Office', 'ksolaunch.exe'),
            ],
          },
          {
            label: 'Foxit PDF Reader',
            icon: '📄',
            paths: [
              path.join(pf86, 'Foxit Software', 'Foxit PDF Reader', 'FoxitPDFReader.exe'),
              path.join(pf, 'Foxit Software', 'Foxit PDF Reader', 'FoxitPDFReader.exe'),
            ],
          },
          {
            label: 'Firefox',
            icon: '🦊',
            paths: [
              path.join(pf, 'Mozilla Firefox', 'firefox.exe'),
              path.join(pf86, 'Mozilla Firefox', 'firefox.exe'),
            ],
          },
          {
            label: 'SumatraPDF',
            icon: '📖',
            paths: [
              path.join(localApp, 'SumatraPDF', 'SumatraPDF.exe'),
              path.join(pf, 'SumatraPDF', 'SumatraPDF.exe'),
            ],
          },
        ]
      : isPpt
        ? [
            {
              label: 'Microsoft PowerPoint',
              icon: '📙',
              paths: [
                path.join(pf, 'Microsoft Office', 'root', 'Office16', 'POWERPNT.EXE'),
                path.join(pf86, 'Microsoft Office', 'root', 'Office16', 'POWERPNT.EXE'),
              ],
            },
            {
              label: 'WPS Office',
              icon: '📝',
              paths: [
                path.join(localApp, 'Kingsoft', 'WPS Office', 'ksolaunch.exe'),
                path.join(pf86, 'Kingsoft', 'WPS Office', 'ksolaunch.exe'),
              ],
            },
            {
              label: 'LibreOffice Impress',
              icon: '📃',
              paths: [
                path.join(pf, 'LibreOffice', 'program', 'simpress.exe'),
                path.join(pf86, 'LibreOffice', 'program', 'simpress.exe'),
                path.join(localApp, 'Programs', 'LibreOffice', 'program', 'simpress.exe'),
              ],
            },
            {
              label: 'ONLYOFFICE',
              icon: '📄',
              paths: [
                path.join(pf, 'ONLYOFFICE', 'DesktopEditors', 'DesktopEditors.exe'),
                path.join(pf86, 'ONLYOFFICE', 'DesktopEditors', 'DesktopEditors.exe'),
              ],
            },
          ]
        : [
            {
              label: 'Microsoft Word',
              icon: '📘',
              paths: [
                path.join(pf, 'Microsoft Office', 'root', 'Office16', 'WINWORD.EXE'),
                path.join(pf86, 'Microsoft Office', 'root', 'Office16', 'WINWORD.EXE'),
                path.join(pf, 'Microsoft Office', 'Office15', 'WINWORD.EXE'),
              ],
            },
            {
              label: 'WPS Office',
              icon: '📝',
              paths: [
                path.join(localApp, 'Kingsoft', 'WPS Office', 'ksolaunch.exe'),
                path.join(pf86, 'Kingsoft', 'WPS Office', 'ksolaunch.exe'),
              ],
            },
            {
              label: 'LibreOffice Writer',
              icon: '📃',
              paths: [
                path.join(pf, 'LibreOffice', 'program', 'swriter.exe'),
                path.join(pf86, 'LibreOffice', 'program', 'swriter.exe'),
                path.join(localApp, 'Programs', 'LibreOffice', 'program', 'swriter.exe'),
              ],
            },
            {
              label: 'ONLYOFFICE',
              icon: '📄',
              paths: [
                path.join(pf, 'ONLYOFFICE', 'DesktopEditors', 'DesktopEditors.exe'),
                path.join(pf86, 'ONLYOFFICE', 'DesktopEditors', 'DesktopEditors.exe'),
              ],
            },
          ];

    for (const c of winCandidates) {
      for (const p of c.paths) {
        if (await exists(p)) {
          apps.push({ id: p, name: c.label, icon: c.icon, path: p });
          break;
        }
      }
    }

    apps.push({ id: '__win_openwith__', name: '打开 Windows “打开方式”窗口...', icon: '🧩' });
    return apps;
  }

  // Linux fallback
  const linuxBins = isPdf
    ? [
        { id: 'evince', name: 'Document Viewer (Evince)', icon: '📄' },
        { id: 'okular', name: 'Okular', icon: '📄' },
        { id: 'google-chrome', name: 'Google Chrome', icon: '🌐' },
        { id: 'firefox', name: 'Firefox', icon: '🦊' },
      ]
    : [
        { id: 'libreoffice', name: 'LibreOffice', icon: '📃' },
        { id: 'wps', name: 'WPS Office', icon: '📝' },
      ];
  for (const b of linuxBins) {
    if (await exists(`/usr/bin/${b.id}`)) {
      apps.push({ id: `/usr/bin/${b.id}`, name: b.name, icon: b.icon });
    }
  }
  return apps;
}

export async function openExternalFile(rawPath: string, appId?: string): Promise<string> {
  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!OPEN_ALLOWED_EXTS.has(ext)) {
    throw new Error('仅允许打开 .pdf / .docx / .doc / .pptx / .ppt 文件');
  }
  await fs.access(resolved);

  const targetApp = appId?.trim() || '__default__';

  if (process.platform === 'darwin') {
    if (targetApp === '__default__') {
      await new Promise<void>((resolve, reject) => {
        execFile('open', [resolved], (err) => (err ? reject(err) : resolve()));
      });
    } else if (targetApp === '__browse_app__') {
      const chosenApp = await new Promise<string>((resolve, reject) => {
        execFile(
          'osascript',
          [
            '-e',
            'POSIX path of (choose file of type {"com.apple.application-bundle"} with prompt "选择用于打开此文档的软件" default location (POSIX file "/Applications"))',
          ],
          (err, stdout) => {
            if (err) reject(err);
            else resolve(stdout.trim());
          },
        );
      });
      if (!chosenApp) {
        return path.basename(resolved);
      }
      await new Promise<void>((resolve, reject) => {
        execFile('open', ['-a', chosenApp, resolved], (err) => (err ? reject(err) : resolve()));
      });
    } else {
      if (!targetApp.endsWith('.app') || !(await exists(targetApp))) {
        throw new Error(`找不到所选应用: ${targetApp}`);
      }
      await new Promise<void>((resolve, reject) => {
        execFile('open', ['-a', targetApp, resolved], (err) => (err ? reject(err) : resolve()));
      });
    }
    return path.basename(resolved);
  }

  if (process.platform === 'win32') {
    if (targetApp === '__default__') {
      await new Promise<void>((resolve, reject) => {
        execFile('explorer.exe', [resolved], { windowsHide: true }, (err) => {
          // explorer.exe may exit with code 1 even on success on Windows
          if (err && (err as NodeJS.ErrnoException).code === 'ENOENT') reject(err);
          else resolve();
        });
      });
    } else if (targetApp === '__win_openwith__') {
      await new Promise<void>((resolve, reject) => {
        execFile('rundll32.exe', ['shell32.dll,OpenAs_RunDLL', resolved], { windowsHide: true }, (err) =>
          err ? reject(err) : resolve(),
        );
      });
    } else {
      if (!targetApp.toLowerCase().endsWith('.exe') || !(await exists(targetApp))) {
        throw new Error(`找不到所选软件: ${targetApp}`);
      }
      await new Promise<void>((resolve, reject) => {
        execFile(targetApp, [resolved], { windowsHide: true }, (err) => (err ? reject(err) : resolve()));
      });
    }
    return path.basename(resolved);
  }

  // Linux
  const bin = targetApp === '__default__' ? 'xdg-open' : targetApp;
  await new Promise<void>((resolve, reject) => {
    execFile(bin, [resolved], (err) => (err ? reject(err) : resolve()));
  });
  return path.basename(resolved);
}

export async function revealInFileManager(rawPath: string): Promise<string> {
  const resolved = expandPath(rawPath);
  await fs.access(resolved);
  const st = await fs.stat(resolved);
  if (st.isFile()) {
    const ext = path.extname(resolved).toLowerCase();
    if (!OPEN_ALLOWED_EXTS.has(ext)) {
      throw new Error('仅允许定位 .pdf / .docx / .doc / .pptx / .ppt 文件');
    }
  }
  if (process.platform === 'darwin') {
    await new Promise<void>((resolve, reject) => {
      execFile('open', ['-R', resolved], (err) => (err ? reject(err) : resolve()));
    });
  } else if (process.platform === 'win32') {
    await new Promise<void>((resolve, reject) => {
      execFile('explorer.exe', [`/select,${resolved}`], { windowsHide: true }, (err) => {
        if (err && (err as NodeJS.ErrnoException).code === 'ENOENT') reject(err);
        else resolve();
      });
    });
  } else {
    const targetDir = st.isDirectory() ? resolved : path.dirname(resolved);
    await new Promise<void>((resolve, reject) => {
      execFile('xdg-open', [targetDir], (err) => (err ? reject(err) : resolve()));
    });
  }
  return resolved;
}

export async function getFileStat(rawPath: string): Promise<{
  path: string;
  size: number;
  mtime: number;
}> {
  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!BROWSABLE_EXTS.has(ext)) {
    throw new Error('仅支持监听 .pdf / .docx / .pptx / .doc / .ppt 文件');
  }
  const st = await fs.stat(resolved);
  if (!st.isFile()) {
    throw new Error(`目标不是文件: ${resolved}`);
  }
  return {
    path: resolved,
    size: st.size,
    mtime: st.mtimeMs,
  };
}

export async function saveAnnotationSnapshot(
  dataDir: string,
  pngDataUrl: string,
): Promise<{ path: string }> {
  const prefix = 'data:image/png;base64,';
  if (!pngDataUrl || !pngDataUrl.startsWith(prefix)) {
    throw new Error('无效的 PNG 截图数据');
  }
  const b64 = pngDataUrl.slice(prefix.length);
  const buf = Buffer.from(b64, 'base64');
  if (buf.byteLength === 0 || buf.byteLength > 8 * 1024 * 1024) {
    throw new Error('截图大小超出限制');
  }
  const snapDir = path.join(dataDir, 'snapshots');
  await fs.mkdir(snapDir, { recursive: true });
  const fileName = `anno_${Date.now()}_${Math.random().toString(36).slice(2, 7)}.png`;
  const outPath = path.join(snapDir, fileName);
  await fs.writeFile(outPath, buf);
  return { path: outPath };
}

export interface LibreOfficeStatus {
  installed: boolean;
  path?: string;
  platform: NodeJS.Platform;
  installHint: string;
  downloadUrl: string;
}

function getLibreOfficeInstallHint(): string {
  if (process.platform === 'darwin') return 'brew install --cask libreoffice';
  if (process.platform === 'win32') {
    return 'winget install --id TheDocumentFoundation.LibreOffice -e --accept-package-agreements --accept-source-agreements';
  }
  return 'sudo apt install -y libreoffice';
}

function findCommandOnPath(cmd: string): Promise<string | null> {
  const finder = process.platform === 'win32' ? 'where' : 'which';
  return new Promise((resolve) => {
    execFile(finder, [cmd], { timeout: 3000, windowsHide: true }, (err, stdout) => {
      if (err || !stdout) {
        resolve(null);
        return;
      }
      const firstLine = stdout.split(/\r?\n/).map((s) => s.trim()).find(Boolean);
      resolve(firstLine || null);
    });
  });
}

// Serialize LibreOffice headless invocations so concurrent requests never collide on lo_profile/.lock (especially on Windows)
let libreOfficeQueue: Promise<unknown> = Promise.resolve();
function runSerializedLibreOffice<T>(task: () => Promise<T>): Promise<T> {
  const next = libreOfficeQueue.then(task, task);
  libreOfficeQueue = next.catch(() => {});
  return next;
}

async function moveFileSafe(src: string, dst: string): Promise<void> {
  await fs.rm(dst, { force: true }).catch(() => {});
  try {
    await fs.rename(src, dst);
  } catch {
    await fs.copyFile(src, dst);
    await fs.rm(src, { force: true }).catch(() => {});
  }
}

export async function detectLibreOffice(): Promise<LibreOfficeStatus> {
  const candidates: string[] = [];
  if (process.platform === 'darwin') {
    candidates.push(
      '/Applications/LibreOffice.app/Contents/MacOS/soffice',
      path.join(os.homedir(), 'Applications', 'LibreOffice.app', 'Contents', 'MacOS', 'soffice'),
      '/opt/homebrew/bin/soffice',
      '/usr/local/bin/soffice',
    );
  } else if (process.platform === 'win32') {
    const pf = process.env.ProgramFiles || 'C:\\Program Files';
    const pf86 = process.env['ProgramFiles(x86)'] || 'C:\\Program Files (x86)';
    const localApp = process.env.LOCALAPPDATA || path.join(os.homedir(), 'AppData', 'Local');
    const scoopRoot = path.join(os.homedir(), 'scoop', 'apps', 'libreoffice', 'current', 'LibreOffice', 'program');
    // Prefer soffice.com (console wrapper) over soffice.exe so headless conversion waits synchronously and flushes stderr
    for (const dir of [
      path.join(pf, 'LibreOffice', 'program'),
      path.join(pf86, 'LibreOffice', 'program'),
      path.join(localApp, 'Programs', 'LibreOffice', 'program'),
      scoopRoot,
    ]) {
      candidates.push(path.join(dir, 'soffice.com'), path.join(dir, 'soffice.exe'));
    }
  } else {
    candidates.push('/usr/bin/soffice', '/usr/bin/libreoffice', '/usr/local/bin/soffice');
  }

  for (const c of candidates) {
    if (await exists(c)) {
      return {
        installed: true,
        path: c,
        platform: process.platform,
        installHint: getLibreOfficeInstallHint(),
        downloadUrl: LIBREOFFICE_DOWNLOAD_URL,
      };
    }
  }

  const onPath =
    process.platform === 'win32'
      ? (await findCommandOnPath('soffice.com')) || (await findCommandOnPath('soffice.exe'))
      : (await findCommandOnPath('soffice')) || (await findCommandOnPath('libreoffice'));
  if (onPath && (await exists(onPath))) {
    return {
      installed: true,
      path: onPath,
      platform: process.platform,
      installHint: getLibreOfficeInstallHint(),
      downloadUrl: LIBREOFFICE_DOWNLOAD_URL,
    };
  }

  return {
    installed: false,
    platform: process.platform,
    installHint: getLibreOfficeInstallHint(),
    downloadUrl: LIBREOFFICE_DOWNLOAD_URL,
  };
}

export async function convertWithLibreOffice(
  dataDir: string,
  rawPath: string,
): Promise<{
  installed: boolean;
  pdfPath?: string;
  cached?: boolean;
  size?: number;
  platform: NodeJS.Platform;
  installHint: string;
  downloadUrl: string;
}> {
  const status = await detectLibreOffice();
  if (!status.installed || !status.path) {
    return {
      installed: false,
      platform: status.platform,
      installHint: status.installHint,
      downloadUrl: status.downloadUrl,
    };
  }

  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!LIBREOFFICE_CONVERTIBLE_EXTS.has(ext)) {
    throw new Error(`该文件类型 (${ext}) 无需或不支持 LibreOffice 转换`);
  }
  const st = await fs.stat(resolved);
  if (!st.isFile()) {
    throw new Error(`目标不是文件: ${resolved}`);
  }

  const cacheDir = path.join(dataDir, 'lo_cache');
  const profileDir = path.join(dataDir, 'lo_profile');
  await fs.mkdir(cacheDir, { recursive: true });
  await fs.mkdir(profileDir, { recursive: true });

  const hash = crypto
    .createHash('sha256')
    .update(`lo_v3|${resolved}|${st.size}|${Math.floor(st.mtimeMs)}`)
    .digest('hex')
    .slice(0, 16);
  const cachedPdfPath = path.join(cacheDir, `${hash}.pdf`);

  if (await exists(cachedPdfPath)) {
    const cst = await fs.stat(cachedPdfPath);
    if (cst.size > 0) {
      return {
        installed: true,
        pdfPath: cachedPdfPath,
        cached: true,
        size: cst.size,
        platform: status.platform,
        installHint: status.installHint,
        downloadUrl: status.downloadUrl,
      };
    }
  }

  // Build exec environment (on macOS, ensure LibreOffice headless Fontconfig sees all macOS CJK & MobileAsset fonts!)
  const loEnv: NodeJS.ProcessEnv = { ...process.env };
  if (process.platform === 'darwin') {
    const fcDir = path.join(dataDir, 'lo_fontconfig');
    const fcCacheDir = path.join(fcDir, 'cache');
    const fcConfPath = path.join(fcDir, 'fonts.conf');
    await fs.mkdir(fcCacheDir, { recursive: true });
    const loBundledFonts = path.resolve(path.dirname(status.path), '..', 'Resources', 'fonts', 'truetype');
    const userFonts = path.join(os.homedir(), 'Library', 'Fonts');
    const escXml = (s: string) =>
      s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

    // Dynamically discover all macOS MobileAsset font directories (Font7 on Sonoma/Sequoia, Font8 on Tahoe, etc.)
    const fontDirs: string[] = [
      '/System/Library/Fonts',
      '/System/Library/Fonts/Supplemental',
      '/Library/Fonts',
      userFonts,
      loBundledFonts,
    ];
    try {
      const assetsBase = '/System/Library/AssetsV2';
      const assetDirs = await fs.readdir(assetsBase);
      for (const name of assetDirs) {
        if (/^com_apple_MobileAsset_Font/i.test(name)) {
          fontDirs.push(path.join(assetsBase, name));
        }
      }
    } catch {
      // ignore if AssetsV2 unavailable
    }

    const dirLines = fontDirs.map((d) => `  <dir>${escXml(d)}</dir>`).join('\n');
    const fcXml = `<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">
<fontconfig>
${dirLines}
  <cachedir>${escXml(fcCacheDir)}</cachedir>
  <alias>
    <family>PingFang SC</family>
    <prefer><family>PingFang SC</family><family>Hiragino Sans GB</family><family>STHeiti</family></prefer>
  </alias>
  <alias>
    <family>Microsoft YaHei</family>
    <prefer><family>PingFang SC</family><family>Hiragino Sans GB</family><family>STHeiti</family></prefer>
  </alias>
  <alias>
    <family>SimHei</family>
    <prefer><family>STHeiti</family><family>PingFang SC</family><family>Hiragino Sans GB</family></prefer>
  </alias>
  <alias>
    <family>SimSun</family>
    <prefer><family>Songti SC</family><family>STSong</family><family>PingFang SC</family></prefer>
  </alias>
  <alias>
    <family>sans-serif</family>
    <prefer><family>PingFang SC</family><family>Hiragino Sans GB</family><family>STHeiti</family></prefer>
  </alias>
</fontconfig>
`;
    await fs.writeFile(fcConfPath, fcXml, 'utf8');
    loEnv.FONTCONFIG_FILE = fcConfPath;
    if (!loEnv.LANG || loEnv.LANG === 'C' || loEnv.LANG === 'C.UTF-8') {
      loEnv.LANG = 'zh_CN.UTF-8';
    }
  }

  return runSerializedLibreOffice(async () => {
    // Re-check cache inside queue in case a parallel call just finished converting the same file
    if (await exists(cachedPdfPath)) {
      const cst = await fs.stat(cachedPdfPath);
      if (cst.size > 0) {
        return {
          installed: true,
          pdfPath: cachedPdfPath,
          cached: true,
          size: cst.size,
          platform: status.platform,
          installHint: status.installHint,
          downloadUrl: status.downloadUrl,
        };
      }
    }

    const workDir = path.join(cacheDir, `tmp_${hash}_${Date.now()}`);
    await fs.mkdir(workDir, { recursive: true });
    try {
      const profileUri = pathToFileURL(profileDir).href;
      await new Promise<void>((resolve, reject) => {
        execFile(
          status.path!,
          [
            '--headless',
            '--nologo',
            '--nofirststartwizard',
            `-env:UserInstallation=${profileUri}`,
            '--convert-to',
            'pdf',
            '--outdir',
            workDir,
            resolved,
          ],
          { timeout: 90000, env: loEnv, windowsHide: true },
          (err, _stdout, stderr) => {
            if (err) {
              reject(new Error(`LibreOffice 转换失败: ${stderr?.trim() || err.message}`));
            } else {
              resolve();
            }
          },
        );
      });

      const outFiles = await fs.readdir(workDir);
      const pdfName = outFiles.find((f) => f.toLowerCase().endsWith('.pdf'));
      if (!pdfName) {
        throw new Error('LibreOffice 转换完成但未生成 PDF 文件');
      }
      const generatedPdf = path.join(workDir, pdfName);
      await moveFileSafe(generatedPdf, cachedPdfPath);
      const pst = await fs.stat(cachedPdfPath);

      return {
        installed: true,
        pdfPath: cachedPdfPath,
        cached: false,
        size: pst.size,
        platform: status.platform,
        installHint: status.installHint,
        downloadUrl: status.downloadUrl,
      };
    } finally {
      await fs.rm(workDir, { recursive: true, force: true }).catch(() => {});
    }
  });
}

export async function openSafeExternalUrl(url: string): Promise<void> {
  const allowed = url.startsWith('https://www.libreoffice.org/');
  if (!allowed) {
    throw new Error('仅允许打开 LibreOffice 官方下载链接');
  }
  if (process.platform === 'darwin') {
    await new Promise<void>((resolve, reject) => {
      execFile('open', [url], (err) => (err ? reject(err) : resolve()));
    });
  } else if (process.platform === 'win32') {
    await new Promise<void>((resolve, reject) => {
      execFile('explorer.exe', [url], { windowsHide: true }, (err) => {
        if (err && (err as NodeJS.ErrnoException).code === 'ENOENT') reject(err);
        else resolve();
      });
    });
  } else {
    await new Promise<void>((resolve, reject) => {
      execFile('xdg-open', [url], (err) => (err ? reject(err) : resolve()));
    });
  }
}

export interface ConversationDoc {
  path: string;
  name: string;
  ext: string;
  size: number;
  mtime: number;
  source: 'uploaded' | 'artifact' | 'mentioned';
}

async function scanDirForDocs(
  dir: string,
  source: 'uploaded' | 'artifact',
  out: Map<string, ConversationDoc>,
  depth = 0,
): Promise<void> {
  if (depth > 3) return;
  try {
    const entries = await fs.readdir(dir, { withFileTypes: true });
    for (const d of entries) {
      if (d.name === '.system_generated' || d.name === 'node_modules' || d.name.startsWith('~$')) continue;
      const full = path.join(dir, d.name);
      if (d.isDirectory()) {
        await scanDirForDocs(full, source, out, depth + 1);
      } else if (d.isFile()) {
        const ext = path.extname(d.name).toLowerCase();
        if (BROWSABLE_EXTS.has(ext) && !out.has(full)) {
          try {
            const st = await fs.stat(full);
            out.set(full, {
              path: full,
              name: d.name,
              ext: ext.slice(1),
              size: st.size,
              mtime: st.mtimeMs,
              source,
            });
          } catch {
            // ignore
          }
        }
      }
    }
  } catch {
    // dir may not exist
  }
}

/**
 * Extracts candidate local .pdf / .docx paths from transcript text on POSIX and Windows.
 */
export function extractDocPathsFromText(text: string): string[] {
  const candidates = new Set<string>();

  // 1. POSIX absolute paths & file:// URLs
  const posixRe = /(?:file:\/\/)?(\/[^\s"'<>|\\\r\n\)\]]+?\.(?:pdf|docx|pptx|doc|ppt))/gi;
  for (const m of text.matchAll(posixRe)) {
    if (m[1]) candidates.add(m[1]);
  }

  // 2. Windows drive paths (forward slash, single backslash, or JSON-escaped double backslash)
  const winRe = /(?:file:\/\/\/)?([A-Za-z]:(?:\\\\|\\|\/)[^\s"'<>|\r\n\)\]]+?\.(?:pdf|docx|pptx|doc|ppt))/gi;
  for (const m of text.matchAll(winRe)) {
    if (m[1]) candidates.add(m[1].replace(/\\\\/g, '\\'));
  }

  // 3. URL-encoded POSIX or Windows paths (%2F... or C%3A%5C... or C%3A%2F...)
  const encRe = /((?:%2F|[A-Za-z]%3A(?:%5C|%2F))[^\s"'<>|\\&?#\r\n\)\]]+?\.(?:pdf|docx|pptx|doc|ppt))/gi;
  for (const m of text.matchAll(encRe)) {
    if (m[1]) candidates.add(m[1]);
  }

  const out: string[] = [];
  for (const raw of candidates) {
    let decoded = raw;
    try {
      decoded = decodeURIComponent(raw);
    } catch {
      // keep raw
    }
    decoded = decoded.replace(/[.,;:]+$/, '');
    if (/^\/[A-Za-z]:[\\/]/.test(decoded)) {
      decoded = decoded.slice(1);
    }
    out.push(decoded);
  }
  return out;
}

export async function findConversationDocs(
  conversationId: string,
  appDataDir?: string,
): Promise<ConversationDoc[]> {
  if (!conversationId || !/^[a-zA-Z0-9_-]{8,128}$/.test(conversationId)) {
    return [];
  }
  const baseAppDir =
    appDataDir?.trim() ||
    process.env.ANTIGRAVITY_APP_DATA_DIR?.trim() ||
    path.join(os.homedir(), '.gemini', 'antigravity');
  const brainDir = path.join(baseAppDir, 'brain', conversationId);
  const found = new Map<string, ConversationDoc>();

  await scanDirForDocs(path.join(brainDir, '.user_uploaded'), 'uploaded', found);
  await scanDirForDocs(path.join(brainDir, 'scratch'), 'artifact', found);
  await scanDirForDocs(brainDir, 'artifact', found, 2);

  const transcriptPath = path.join(brainDir, '.system_generated', 'logs', 'transcript.jsonl');
  try {
    const tst = await fs.stat(transcriptPath);
    if (tst.isFile() && tst.size <= 25 * 1024 * 1024) {
      const text = await fs.readFile(transcriptPath, 'utf8');
      for (const decoded of extractDocPathsFromText(text)) {
        const isValidAbs = decoded.startsWith('/') || /^[A-Za-z]:[\\/]/.test(decoded);
        if (!isValidAbs || found.has(decoded)) continue;
        const ext = path.extname(decoded).toLowerCase();
        if (!BROWSABLE_EXTS.has(ext)) continue;
        try {
          const st = await fs.stat(decoded);
          if (st.isFile()) {
            found.set(decoded, {
              path: decoded,
              name: path.basename(decoded),
              ext: ext.slice(1),
              size: st.size,
              mtime: st.mtimeMs,
              source: 'mentioned',
            });
          }
        } catch {
          // file no longer exists
        }
      }
    }
  } catch {
    // transcript may not exist
  }

  return Array.from(found.values())
    .sort((a, b) => b.mtime - a.mtime)
    .slice(0, 40);
}
