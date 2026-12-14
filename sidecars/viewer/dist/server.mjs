// src/sidecar-server.ts
import fs2 from "node:fs/promises";
import path2 from "node:path";
import os2 from "node:os";
import { fileURLToPath, pathToFileURL } from "node:url";

// src/fs-helpers.ts
import fs from "node:fs/promises";
import path from "node:path";
import os from "node:os";
import { execFile } from "node:child_process";
var DEFAULT_CHUNK_SIZE = 1536 * 1024;
var MAX_CHUNK_SIZE = 3 * 1024 * 1024;
var SUPPORTED_EXTS = /* @__PURE__ */ new Set([".pdf", ".docx"]);
function expandPath(raw) {
  const trimmed = raw.trim().replace(/^file:\/\//, "");
  const decoded = trimmed.startsWith("/") ? decodeURIComponent(trimmed) : trimmed;
  if (decoded === "~") return os.homedir();
  if (decoded.startsWith("~/")) return path.join(os.homedir(), decoded.slice(2));
  return path.resolve(decoded);
}
async function readRecentFiles(recentJsonPath2) {
  try {
    const raw = await fs.readFile(recentJsonPath2, "utf8");
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    const existing = [];
    for (const item of parsed) {
      if (item && typeof item.path === "string") {
        try {
          await fs.access(item.path);
          existing.push(item);
        } catch {
        }
      }
    }
    return existing.slice(0, 15);
  } catch {
    return [];
  }
}
async function recordRecentFile(dataDir2, recentJsonPath2, filePath) {
  try {
    await fs.mkdir(dataDir2, { recursive: true });
    const list = await readRecentFiles(recentJsonPath2);
    const ext = path.extname(filePath).toLowerCase().replace(/^\./, "");
    const next = [
      {
        path: filePath,
        name: path.basename(filePath),
        ext,
        openedAt: Date.now()
      },
      ...list.filter((r) => r.path !== filePath)
    ].slice(0, 15);
    await fs.writeFile(recentJsonPath2, JSON.stringify(next, null, 2), "utf8");
  } catch {
  }
}
async function getQuickDirs() {
  const home = os.homedir();
  const candidates = [
    { label: "\u684C\u9762", path: path.join(home, "Desktop") },
    { label: "\u6587\u7A3F", path: path.join(home, "Documents") },
    { label: "\u4E0B\u8F7D", path: path.join(home, "Downloads") },
    { label: "\u4E3B\u76EE\u5F55", path: home }
  ];
  const out = [];
  for (const c of candidates) {
    try {
      const st = await fs.stat(c.path);
      if (st.isDirectory()) out.push(c);
    } catch {
    }
  }
  return out;
}
async function listDirectory(dirPath) {
  const resolved = expandPath(dirPath);
  const st = await fs.stat(resolved);
  if (!st.isDirectory()) {
    throw new Error(`\u8DEF\u5F84\u4E0D\u662F\u6587\u4EF6\u5939: ${resolved}`);
  }
  const dirents = await fs.readdir(resolved, { withFileTypes: true });
  const folders = [];
  const files = [];
  for (const d of dirents) {
    if (d.name.startsWith(".")) continue;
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
            mtime: fst.mtimeMs
          });
        } catch {
        }
      }
    }
  }
  folders.sort((a, b) => a.name.localeCompare(b.name, "zh-CN"));
  files.sort((a, b) => b.mtime - a.mtime);
  const parent = path.dirname(resolved);
  return {
    cwd: resolved,
    parent: parent !== resolved ? parent : null,
    entries: [...folders, ...files]
  };
}
async function readFileChunk(dataDir2, recentJsonPath2, rawPath, offset = 0, length = DEFAULT_CHUNK_SIZE) {
  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!SUPPORTED_EXTS.has(ext)) {
    throw new Error(`\u4E0D\u652F\u6301\u7684\u6587\u4EF6\u683C\u5F0F: ${ext}\uFF08\u4EC5\u652F\u6301 .pdf / .docx\uFF09`);
  }
  const st = await fs.stat(resolved);
  if (!st.isFile()) {
    throw new Error(`\u76EE\u6807\u4E0D\u662F\u6587\u4EF6: ${resolved}`);
  }
  const safeLen = Math.min(MAX_CHUNK_SIZE, Math.max(1, length));
  const readLen = Math.min(safeLen, Math.max(0, st.size - offset));
  const buf = Buffer.alloc(readLen);
  if (readLen > 0) {
    const fh = await fs.open(resolved, "r");
    try {
      await fh.read(buf, 0, readLen, offset);
    } finally {
      await fh.close();
    }
  }
  if (offset === 0) {
    await recordRecentFile(dataDir2, recentJsonPath2, resolved);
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
    dataBase64: buf.toString("base64")
  };
}
async function openExternalFile(rawPath) {
  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!SUPPORTED_EXTS.has(ext) && ext !== ".doc") {
    throw new Error("\u4EC5\u5141\u8BB8\u6253\u5F00 .pdf / .docx / .doc \u6587\u4EF6");
  }
  await fs.access(resolved);
  const cmd = process.platform === "darwin" ? "open" : "xdg-open";
  await new Promise((resolve, reject) => {
    execFile(cmd, [resolved], (err) => err ? reject(err) : resolve());
  });
  return path.basename(resolved);
}
async function revealInFileManager(rawPath) {
  const resolved = expandPath(rawPath);
  await fs.access(resolved);
  const st = await fs.stat(resolved);
  if (st.isFile()) {
    const ext = path.extname(resolved).toLowerCase();
    if (!SUPPORTED_EXTS.has(ext) && ext !== ".doc") {
      throw new Error("\u4EC5\u5141\u8BB8\u5B9A\u4F4D .pdf / .docx / .doc \u6587\u4EF6");
    }
  }
  if (process.platform === "darwin") {
    await new Promise((resolve, reject) => {
      execFile("open", ["-R", resolved], (err) => err ? reject(err) : resolve());
    });
  } else if (process.platform === "win32") {
    await new Promise((resolve, reject) => {
      execFile("explorer.exe", [`/select,${resolved}`], (err) => err ? reject(err) : resolve());
    });
  } else {
    const targetDir = st.isDirectory() ? resolved : path.dirname(resolved);
    await new Promise((resolve, reject) => {
      execFile("xdg-open", [targetDir], (err) => err ? reject(err) : resolve());
    });
  }
  return resolved;
}
async function scanDirForDocs(dir, source, out, depth = 0) {
  if (depth > 3) return;
  try {
    const entries = await fs.readdir(dir, { withFileTypes: true });
    for (const d of entries) {
      if (d.name === ".system_generated" || d.name === "node_modules") continue;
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
              source
            });
          } catch {
          }
        }
      }
    }
  } catch {
  }
}
async function findConversationDocs(conversationId, appDataDir) {
  if (!conversationId || !/^[a-zA-Z0-9_-]{8,128}$/.test(conversationId)) {
    return [];
  }
  const baseAppDir = appDataDir?.trim() || process.env.ANTIGRAVITY_APP_DATA_DIR?.trim() || path.join(os.homedir(), ".gemini", "antigravity");
  const brainDir = path.join(baseAppDir, "brain", conversationId);
  const found = /* @__PURE__ */ new Map();
  await scanDirForDocs(path.join(brainDir, ".user_uploaded"), "uploaded", found);
  await scanDirForDocs(path.join(brainDir, "scratch"), "artifact", found);
  await scanDirForDocs(brainDir, "artifact", found, 2);
  const transcriptPath = path.join(brainDir, ".system_generated", "logs", "transcript.jsonl");
  try {
    const tst = await fs.stat(transcriptPath);
    if (tst.isFile() && tst.size <= 25 * 1024 * 1024) {
      const text = await fs.readFile(transcriptPath, "utf8");
      const candidates = /* @__PURE__ */ new Set();
      const rawRe = /(?:file:\/\/)?(\/[^\s"'<>|\\\r\n\)\]]+?\.(?:pdf|docx))/gi;
      for (const m of text.matchAll(rawRe)) {
        if (m[1]) candidates.add(m[1]);
      }
      const encRe = /(%2F[^\s"'<>|\\&?#\r\n\)\]]+?\.(?:pdf|docx))/gi;
      for (const m of text.matchAll(encRe)) {
        if (m[1]) candidates.add(m[1]);
      }
      for (const raw of candidates) {
        let decoded = raw;
        try {
          decoded = decodeURIComponent(raw);
        } catch {
        }
        decoded = decoded.replace(/[.,;:]+$/, "");
        if (!decoded.startsWith("/") || found.has(decoded)) continue;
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
              source: "mentioned"
            });
          }
        } catch {
        }
      }
    }
  } catch {
  }
  return Array.from(found.values()).sort((a, b) => b.mtime - a.mtime).slice(0, 40);
}

// src/sidecar-server.ts
var __filename = fileURLToPath(import.meta.url);
var __dirname = path2.dirname(__filename);
var dataDir = process.env.PLUGIN_DATA || path2.join(os2.homedir(), ".gemini", "config", "plugins", "doc-viewer", ".data");
var recentJsonPath = path2.join(dataDir, "recent.json");
var uiHtmlPath = path2.resolve(__dirname, "..", "..", "..", "ui", "dist", "index.html");
async function loadSidecarSdk() {
  const appDataDir = process.env.ANTIGRAVITY_APP_DATA_DIR?.trim() || path2.join(os2.homedir(), ".gemini", "antigravity");
  const sdkPath = path2.join(appDataDir, "lib", "node_modules", "sidecar_sdk", "index.mjs");
  return import(pathToFileURL(sdkPath).href);
}
async function main() {
  const { SidecarApp, Response } = await loadSidecarSdk();
  const app = new SidecarApp();
  const serveUi = async () => {
    const html = await fs2.readFile(uiHtmlPath, "utf8");
    const body = html.replace("<script>", '<script src="/preload.js"></script>\n<script>');
    return new Response(body, {
      contentType: "text/html; charset=utf-8",
      status: 200,
      headers: {
        "Cache-Control": "no-store, no-cache, must-revalidate"
      }
    });
  };
  app.page("/ui.html", serveUi);
  app.page("/", serveUi);
  app.api("/api/app_list_dir", async (data) => {
    const quickDirs = await getQuickDirs();
    const target = data?.dir && data.dir.trim() ? data.dir : quickDirs[0]?.path || os2.homedir();
    const listing = await listDirectory(target);
    return { ...listing, quickDirs };
  });
  app.api(
    "/api/app_read_file_chunk",
    async (data) => {
      return readFileChunk(
        dataDir,
        recentJsonPath,
        data.path,
        data.offset ?? 0,
        data.length ?? DEFAULT_CHUNK_SIZE
      );
    }
  );
  app.api("/api/app_get_recent", async () => {
    const [recentFiles, quickDirs] = await Promise.all([
      readRecentFiles(recentJsonPath),
      getQuickDirs()
    ]);
    return { recentFiles, quickDirs };
  });
  app.api("/api/app_open_external", async (data) => {
    await openExternalFile(data.path);
    return { ok: true };
  });
  app.api("/api/app_reveal_in_finder", async (data) => {
    const resolved = await revealInFileManager(data.path);
    return { ok: true, path: resolved };
  });
  app.api("/api/app_conversation_files", async (data) => {
    const convId = data?.conversationId || process.env.ANTIGRAVITY_CONVERSATION_ID || "";
    const files = await findConversationDocs(convId);
    return { conversationId: convId, files };
  });
  await app.run();
}
main().catch((err) => {
  console.error("doc-viewer sidecar error:", err);
  process.exit(1);
});
