import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { execFile } from 'node:child_process';

export const DEFAULT_CHUNK_SIZE = 1536 * 1024;
export const MAX_CHUNK_SIZE = 3 * 1024 * 1024;
export const SUPPORTED_EXTS = new Set(['.pdf', '.docx']);

export interface RecentFile {
  path: string;
  name: string;
  ext: string;
  openedAt: number;
}

export function expandPath(raw: string): string {
  const trimmed = raw.trim().replace(/^file:\/\//, '');
  const decoded = trimmed.startsWith('/') ? decodeURIComponent(trimmed) : trimmed;
  if (decoded === '~') return os.homedir();
  if (decoded.startsWith('~/')) return path.join(os.homedir(), decoded.slice(2));
  return path.resolve(decoded);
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
    if (d.name.startsWith('.')) continue;
    const full = path.join(resolved, d.name);
    if (d.isDirectory()) {
      folders.push({ name: d.name, path: full, isDir: true });
    } else if (d.isFile()) {
      const ext = path.extname(d.name).toLowerCase();
      if (SUPPORTED_EXTS.has(ext)) {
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
  if (!SUPPORTED_EXTS.has(ext)) {
    throw new Error(`不支持的文件格式: ${ext}（仅支持 .pdf / .docx）`);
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

export async function openExternalFile(rawPath: string): Promise<string> {
  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!SUPPORTED_EXTS.has(ext) && ext !== '.doc') {
    throw new Error('仅允许打开 .pdf / .docx / .doc 文件');
  }
  await fs.access(resolved);
  const cmd = process.platform === 'darwin' ? 'open' : 'xdg-open';
  await new Promise<void>((resolve, reject) => {
    execFile(cmd, [resolved], (err) => (err ? reject(err) : resolve()));
  });
  return path.basename(resolved);
}

export async function revealInFileManager(rawPath: string): Promise<string> {
  const resolved = expandPath(rawPath);
  await fs.access(resolved);
  const st = await fs.stat(resolved);
  if (st.isFile()) {
    const ext = path.extname(resolved).toLowerCase();
    if (!SUPPORTED_EXTS.has(ext) && ext !== '.doc') {
      throw new Error('仅允许定位 .pdf / .docx / .doc 文件');
    }
  }
  if (process.platform === 'darwin') {
    await new Promise<void>((resolve, reject) => {
      execFile('open', ['-R', resolved], (err) => (err ? reject(err) : resolve()));
    });
  } else if (process.platform === 'win32') {
    await new Promise<void>((resolve, reject) => {
      execFile('explorer.exe', [`/select,${resolved}`], (err) => (err ? reject(err) : resolve()));
    });
  } else {
    const targetDir = st.isDirectory() ? resolved : path.dirname(resolved);
    await new Promise<void>((resolve, reject) => {
      execFile('xdg-open', [targetDir], (err) => (err ? reject(err) : resolve()));
    });
  }
  return resolved;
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
      if (d.name === '.system_generated' || d.name === 'node_modules') continue;
      const full = path.join(dir, d.name);
      if (d.isDirectory()) {
        await scanDirForDocs(full, source, out, depth + 1);
      } else if (d.isFile()) {
        const ext = path.extname(d.name).toLowerCase();
        if (SUPPORTED_EXTS.has(ext) && !out.has(full)) {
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

  // 1. Uploaded & brain/scratch files
  await scanDirForDocs(path.join(brainDir, '.user_uploaded'), 'uploaded', found);
  await scanDirForDocs(path.join(brainDir, 'scratch'), 'artifact', found);
  await scanDirForDocs(brainDir, 'artifact', found, 2);

  // 2. Paths mentioned in conversation transcript
  const transcriptPath = path.join(brainDir, '.system_generated', 'logs', 'transcript.jsonl');
  try {
    const tst = await fs.stat(transcriptPath);
    if (tst.isFile() && tst.size <= 25 * 1024 * 1024) {
      const text = await fs.readFile(transcriptPath, 'utf8');
      const candidates = new Set<string>();
      // Match raw absolute paths and file:// URLs ending in .pdf or .docx
      const rawRe = /(?:file:\/\/)?(\/[^\s"'<>|\\\r\n\)\]]+?\.(?:pdf|docx))/gi;
      for (const m of text.matchAll(rawRe)) {
        if (m[1]) candidates.add(m[1]);
      }
      // Also match URL-encoded paths (e.g. %2FUsers%2F...pdf)
      const encRe = /(%2F[^\s"'<>|\\&?#\r\n\)\]]+?\.(?:pdf|docx))/gi;
      for (const m of text.matchAll(encRe)) {
        if (m[1]) candidates.add(m[1]);
      }

      for (const raw of candidates) {
        let decoded = raw;
        try {
          decoded = decodeURIComponent(raw);
        } catch {
          // keep raw
        }
        // Strip trailing punctuation if accidentally captured
        decoded = decoded.replace(/[.,;:]+$/, '');
        if (!decoded.startsWith('/') || found.has(decoded)) continue;
        const ext = path.extname(decoded).toLowerCase();
        if (!SUPPORTED_EXTS.has(ext)) continue;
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
