// src/sidecar-server.ts
import fs2 from "node:fs/promises";
import path2 from "node:path";
import os2 from "node:os";
import { fileURLToPath as fileURLToPath2, pathToFileURL as pathToFileURL2 } from "node:url";

// src/fs-helpers.ts
import fs from "node:fs/promises";
import path from "node:path";
import os from "node:os";
import crypto from "node:crypto";
import { execFile } from "node:child_process";
import { fileURLToPath, pathToFileURL } from "node:url";
var DEFAULT_CHUNK_SIZE = 1536 * 1024;
var MAX_CHUNK_SIZE = 3 * 1024 * 1024;
var BROWSABLE_EXTS = /* @__PURE__ */ new Set([".pdf", ".docx", ".pptx", ".doc", ".ppt"]);
var OPEN_ALLOWED_EXTS = /* @__PURE__ */ new Set([".pdf", ".docx", ".doc", ".pptx", ".ppt"]);
var LIBREOFFICE_CONVERTIBLE_EXTS = /* @__PURE__ */ new Set([".docx", ".doc", ".pptx", ".ppt"]);
var LIBREOFFICE_DOWNLOAD_URL = "https://www.libreoffice.org/download/download-libreoffice/";
function normalizeInputPath(raw, platform = process.platform) {
  let trimmed = raw.trim();
  if (/^file:\/\//i.test(trimmed)) {
    try {
      if (platform === "win32" || /^file:\/\/\/[A-Za-z]:/i.test(trimmed)) {
        trimmed = decodeURIComponent(trimmed.replace(/^file:\/\/\//i, ""));
      } else {
        trimmed = fileURLToPath(trimmed);
      }
    } catch {
      trimmed = trimmed.replace(/^file:\/\//i, "");
      try {
        trimmed = decodeURIComponent(trimmed);
      } catch {
      }
    }
  }
  if (/^\/[A-Za-z]:[\\/]/.test(trimmed)) {
    trimmed = trimmed.slice(1);
  }
  if (trimmed === "~") return os.homedir();
  if (trimmed.startsWith("~/") || trimmed.startsWith("~\\")) {
    return path.join(os.homedir(), trimmed.slice(2));
  }
  return trimmed;
}
function expandPath(raw) {
  const normalized = normalizeInputPath(raw);
  return path.resolve(normalized);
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
    ...process.platform === "win32" ? [
      { label: "\u684C\u9762 (OneDrive)", path: path.join(home, "OneDrive", "Desktop") },
      { label: "\u6587\u7A3F (OneDrive)", path: path.join(home, "OneDrive", "Documents") }
    ] : [],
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
    if (d.name.startsWith(".") || d.name.startsWith("~$")) continue;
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
  if (!BROWSABLE_EXTS.has(ext)) {
    throw new Error(`\u4E0D\u652F\u6301\u7684\u6587\u4EF6\u683C\u5F0F: ${ext}\uFF08\u652F\u6301 .pdf / .docx / .pptx / .doc / .ppt\uFF09`);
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
async function exists(p) {
  try {
    await fs.access(p);
    return true;
  } catch {
    return false;
  }
}
async function listOpenWithApps(rawPath) {
  const ext = path.extname(normalizeInputPath(rawPath)).toLowerCase();
  const isPdf = ext === ".pdf";
  const isPpt = ext === ".pptx" || ext === ".ppt";
  const apps = [
    { id: "__default__", name: "\u7CFB\u7EDF\u9ED8\u8BA4\u5E94\u7528", icon: "\u26A1" }
  ];
  if (process.platform === "darwin") {
    const appRoots = [
      "/System/Applications",
      "/Applications",
      path.join(os.homedir(), "Applications")
    ];
    const candidates = isPdf ? [
      { bundle: "Preview.app", label: "\u9884\u89C8 (Preview)", icon: "\u{1F50D}" },
      { bundle: "Adobe Acrobat.app", label: "Adobe Acrobat", icon: "\u{1F4D5}" },
      { bundle: "Adobe Acrobat Reader.app", label: "Adobe Acrobat Reader", icon: "\u{1F4D5}" },
      { bundle: "PDF Expert.app", label: "PDF Expert", icon: "\u{1F4C4}" },
      { bundle: "WPS Office.app", label: "WPS Office", icon: "\u{1F4DD}" },
      { bundle: "wpsoffice.app", label: "WPS Office", icon: "\u{1F4DD}" },
      { bundle: "Google Chrome.app", label: "Google Chrome", icon: "\u{1F310}" },
      { bundle: "Microsoft Edge.app", label: "Microsoft Edge", icon: "\u{1F310}" },
      { bundle: "Safari.app", label: "Safari \u6D4F\u89C8\u5668", icon: "\u{1F9ED}" },
      { bundle: "Arc.app", label: "Arc \u6D4F\u89C8\u5668", icon: "\u{1F310}" },
      { bundle: "Firefox.app", label: "Firefox", icon: "\u{1F98A}" },
      { bundle: "Skim.app", label: "Skim", icon: "\u{1F4D6}" },
      { bundle: "Books.app", label: "\u56FE\u4E66 (Books)", icon: "\u{1F4DA}" }
    ] : isPpt ? [
      { bundle: "Keynote.app", label: "Keynote \u8BB2\u6F14", icon: "\u{1F3AC}" },
      { bundle: "Microsoft PowerPoint.app", label: "Microsoft PowerPoint", icon: "\u{1F4D9}" },
      { bundle: "WPS Office.app", label: "WPS Office", icon: "\u{1F4DD}" },
      { bundle: "wpsoffice.app", label: "WPS Office", icon: "\u{1F4DD}" },
      { bundle: "LibreOffice.app", label: "LibreOffice", icon: "\u{1F4C3}" },
      { bundle: "ONLYOFFICE.app", label: "ONLYOFFICE", icon: "\u{1F4C4}" }
    ] : [
      { bundle: "Microsoft Word.app", label: "Microsoft Word", icon: "\u{1F4D8}" },
      { bundle: "Pages.app", label: "Pages \u6587\u7A3F", icon: "\u{1F4C4}" },
      { bundle: "WPS Office.app", label: "WPS Office", icon: "\u{1F4DD}" },
      { bundle: "wpsoffice.app", label: "WPS Office", icon: "\u{1F4DD}" },
      { bundle: "LibreOffice.app", label: "LibreOffice", icon: "\u{1F4C3}" },
      { bundle: "ONLYOFFICE.app", label: "ONLYOFFICE", icon: "\u{1F4C4}" },
      { bundle: "TextEdit.app", label: "\u6587\u672C\u7F16\u8F91 (TextEdit)", icon: "\u270F\uFE0F" }
    ];
    const seenLabels = /* @__PURE__ */ new Set();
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
    apps.push({ id: "__browse_app__", name: "\u9009\u62E9\u5176\u4ED6\u5E94\u7528\u7A0B\u5E8F...", icon: "\u{1F9E9}" });
    return apps;
  }
  if (process.platform === "win32") {
    const pf = process.env.ProgramFiles || "C:\\Program Files";
    const pf86 = process.env["ProgramFiles(x86)"] || "C:\\Program Files (x86)";
    const localApp = process.env.LOCALAPPDATA || path.join(os.homedir(), "AppData", "Local");
    const winCandidates = isPdf ? [
      {
        label: "Microsoft Edge",
        icon: "\u{1F310}",
        paths: [
          path.join(pf86, "Microsoft", "Edge", "Application", "msedge.exe"),
          path.join(pf, "Microsoft", "Edge", "Application", "msedge.exe")
        ]
      },
      {
        label: "Google Chrome",
        icon: "\u{1F310}",
        paths: [
          path.join(pf, "Google", "Chrome", "Application", "chrome.exe"),
          path.join(pf86, "Google", "Chrome", "Application", "chrome.exe"),
          path.join(localApp, "Google", "Chrome", "Application", "chrome.exe")
        ]
      },
      {
        label: "Adobe Acrobat",
        icon: "\u{1F4D5}",
        paths: [
          path.join(pf, "Adobe", "Acrobat DC", "Acrobat", "Acrobat.exe"),
          path.join(pf86, "Adobe", "Acrobat Reader DC", "Reader", "AcroRd32.exe")
        ]
      },
      {
        label: "WPS Office",
        icon: "\u{1F4DD}",
        paths: [
          path.join(localApp, "Kingsoft", "WPS Office", "ksolaunch.exe"),
          path.join(pf86, "Kingsoft", "WPS Office", "ksolaunch.exe")
        ]
      },
      {
        label: "Foxit PDF Reader",
        icon: "\u{1F4C4}",
        paths: [
          path.join(pf86, "Foxit Software", "Foxit PDF Reader", "FoxitPDFReader.exe"),
          path.join(pf, "Foxit Software", "Foxit PDF Reader", "FoxitPDFReader.exe")
        ]
      },
      {
        label: "Firefox",
        icon: "\u{1F98A}",
        paths: [
          path.join(pf, "Mozilla Firefox", "firefox.exe"),
          path.join(pf86, "Mozilla Firefox", "firefox.exe")
        ]
      },
      {
        label: "SumatraPDF",
        icon: "\u{1F4D6}",
        paths: [
          path.join(localApp, "SumatraPDF", "SumatraPDF.exe"),
          path.join(pf, "SumatraPDF", "SumatraPDF.exe")
        ]
      }
    ] : isPpt ? [
      {
        label: "Microsoft PowerPoint",
        icon: "\u{1F4D9}",
        paths: [
          path.join(pf, "Microsoft Office", "root", "Office16", "POWERPNT.EXE"),
          path.join(pf86, "Microsoft Office", "root", "Office16", "POWERPNT.EXE")
        ]
      },
      {
        label: "WPS Office",
        icon: "\u{1F4DD}",
        paths: [
          path.join(localApp, "Kingsoft", "WPS Office", "ksolaunch.exe"),
          path.join(pf86, "Kingsoft", "WPS Office", "ksolaunch.exe")
        ]
      },
      {
        label: "LibreOffice Impress",
        icon: "\u{1F4C3}",
        paths: [
          path.join(pf, "LibreOffice", "program", "simpress.exe"),
          path.join(pf86, "LibreOffice", "program", "simpress.exe"),
          path.join(localApp, "Programs", "LibreOffice", "program", "simpress.exe")
        ]
      },
      {
        label: "ONLYOFFICE",
        icon: "\u{1F4C4}",
        paths: [
          path.join(pf, "ONLYOFFICE", "DesktopEditors", "DesktopEditors.exe"),
          path.join(pf86, "ONLYOFFICE", "DesktopEditors", "DesktopEditors.exe")
        ]
      }
    ] : [
      {
        label: "Microsoft Word",
        icon: "\u{1F4D8}",
        paths: [
          path.join(pf, "Microsoft Office", "root", "Office16", "WINWORD.EXE"),
          path.join(pf86, "Microsoft Office", "root", "Office16", "WINWORD.EXE"),
          path.join(pf, "Microsoft Office", "Office15", "WINWORD.EXE")
        ]
      },
      {
        label: "WPS Office",
        icon: "\u{1F4DD}",
        paths: [
          path.join(localApp, "Kingsoft", "WPS Office", "ksolaunch.exe"),
          path.join(pf86, "Kingsoft", "WPS Office", "ksolaunch.exe")
        ]
      },
      {
        label: "LibreOffice Writer",
        icon: "\u{1F4C3}",
        paths: [
          path.join(pf, "LibreOffice", "program", "swriter.exe"),
          path.join(pf86, "LibreOffice", "program", "swriter.exe"),
          path.join(localApp, "Programs", "LibreOffice", "program", "swriter.exe")
        ]
      },
      {
        label: "ONLYOFFICE",
        icon: "\u{1F4C4}",
        paths: [
          path.join(pf, "ONLYOFFICE", "DesktopEditors", "DesktopEditors.exe"),
          path.join(pf86, "ONLYOFFICE", "DesktopEditors", "DesktopEditors.exe")
        ]
      }
    ];
    for (const c of winCandidates) {
      for (const p of c.paths) {
        if (await exists(p)) {
          apps.push({ id: p, name: c.label, icon: c.icon, path: p });
          break;
        }
      }
    }
    apps.push({ id: "__win_openwith__", name: "\u6253\u5F00 Windows \u201C\u6253\u5F00\u65B9\u5F0F\u201D\u7A97\u53E3...", icon: "\u{1F9E9}" });
    return apps;
  }
  const linuxBins = isPdf ? [
    { id: "evince", name: "Document Viewer (Evince)", icon: "\u{1F4C4}" },
    { id: "okular", name: "Okular", icon: "\u{1F4C4}" },
    { id: "google-chrome", name: "Google Chrome", icon: "\u{1F310}" },
    { id: "firefox", name: "Firefox", icon: "\u{1F98A}" }
  ] : [
    { id: "libreoffice", name: "LibreOffice", icon: "\u{1F4C3}" },
    { id: "wps", name: "WPS Office", icon: "\u{1F4DD}" }
  ];
  for (const b of linuxBins) {
    if (await exists(`/usr/bin/${b.id}`)) {
      apps.push({ id: `/usr/bin/${b.id}`, name: b.name, icon: b.icon });
    }
  }
  return apps;
}
async function openExternalFile(rawPath, appId) {
  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!OPEN_ALLOWED_EXTS.has(ext)) {
    throw new Error("\u4EC5\u5141\u8BB8\u6253\u5F00 .pdf / .docx / .doc / .pptx / .ppt \u6587\u4EF6");
  }
  await fs.access(resolved);
  const targetApp = appId?.trim() || "__default__";
  if (process.platform === "darwin") {
    if (targetApp === "__default__") {
      await new Promise((resolve, reject) => {
        execFile("open", [resolved], (err) => err ? reject(err) : resolve());
      });
    } else if (targetApp === "__browse_app__") {
      const chosenApp = await new Promise((resolve, reject) => {
        execFile(
          "osascript",
          [
            "-e",
            'POSIX path of (choose file of type {"com.apple.application-bundle"} with prompt "\u9009\u62E9\u7528\u4E8E\u6253\u5F00\u6B64\u6587\u6863\u7684\u8F6F\u4EF6" default location (POSIX file "/Applications"))'
          ],
          (err, stdout) => {
            if (err) reject(err);
            else resolve(stdout.trim());
          }
        );
      });
      if (!chosenApp) {
        return path.basename(resolved);
      }
      await new Promise((resolve, reject) => {
        execFile("open", ["-a", chosenApp, resolved], (err) => err ? reject(err) : resolve());
      });
    } else {
      if (!targetApp.endsWith(".app") || !await exists(targetApp)) {
        throw new Error(`\u627E\u4E0D\u5230\u6240\u9009\u5E94\u7528: ${targetApp}`);
      }
      await new Promise((resolve, reject) => {
        execFile("open", ["-a", targetApp, resolved], (err) => err ? reject(err) : resolve());
      });
    }
    return path.basename(resolved);
  }
  if (process.platform === "win32") {
    if (targetApp === "__default__") {
      await new Promise((resolve, reject) => {
        execFile("explorer.exe", [resolved], { windowsHide: true }, (err) => {
          if (err && err.code === "ENOENT") reject(err);
          else resolve();
        });
      });
    } else if (targetApp === "__win_openwith__") {
      await new Promise((resolve, reject) => {
        execFile(
          "rundll32.exe",
          ["shell32.dll,OpenAs_RunDLL", resolved],
          { windowsHide: true },
          (err) => err ? reject(err) : resolve()
        );
      });
    } else {
      if (!targetApp.toLowerCase().endsWith(".exe") || !await exists(targetApp)) {
        throw new Error(`\u627E\u4E0D\u5230\u6240\u9009\u8F6F\u4EF6: ${targetApp}`);
      }
      await new Promise((resolve, reject) => {
        execFile(targetApp, [resolved], { windowsHide: true }, (err) => err ? reject(err) : resolve());
      });
    }
    return path.basename(resolved);
  }
  const bin = targetApp === "__default__" ? "xdg-open" : targetApp;
  await new Promise((resolve, reject) => {
    execFile(bin, [resolved], (err) => err ? reject(err) : resolve());
  });
  return path.basename(resolved);
}
async function revealInFileManager(rawPath) {
  const resolved = expandPath(rawPath);
  await fs.access(resolved);
  const st = await fs.stat(resolved);
  if (st.isFile()) {
    const ext = path.extname(resolved).toLowerCase();
    if (!OPEN_ALLOWED_EXTS.has(ext)) {
      throw new Error("\u4EC5\u5141\u8BB8\u5B9A\u4F4D .pdf / .docx / .doc / .pptx / .ppt \u6587\u4EF6");
    }
  }
  if (process.platform === "darwin") {
    await new Promise((resolve, reject) => {
      execFile("open", ["-R", resolved], (err) => err ? reject(err) : resolve());
    });
  } else if (process.platform === "win32") {
    await new Promise((resolve, reject) => {
      execFile("explorer.exe", [`/select,${resolved}`], { windowsHide: true }, (err) => {
        if (err && err.code === "ENOENT") reject(err);
        else resolve();
      });
    });
  } else {
    const targetDir = st.isDirectory() ? resolved : path.dirname(resolved);
    await new Promise((resolve, reject) => {
      execFile("xdg-open", [targetDir], (err) => err ? reject(err) : resolve());
    });
  }
  return resolved;
}
async function getFileStat(rawPath) {
  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!BROWSABLE_EXTS.has(ext)) {
    throw new Error("\u4EC5\u652F\u6301\u76D1\u542C .pdf / .docx / .pptx / .doc / .ppt \u6587\u4EF6");
  }
  const st = await fs.stat(resolved);
  if (!st.isFile()) {
    throw new Error(`\u76EE\u6807\u4E0D\u662F\u6587\u4EF6: ${resolved}`);
  }
  return {
    path: resolved,
    size: st.size,
    mtime: st.mtimeMs
  };
}
async function saveAnnotationSnapshot(dataDir2, pngDataUrl) {
  const prefix = "data:image/png;base64,";
  if (!pngDataUrl || !pngDataUrl.startsWith(prefix)) {
    throw new Error("\u65E0\u6548\u7684 PNG \u622A\u56FE\u6570\u636E");
  }
  const b64 = pngDataUrl.slice(prefix.length);
  const buf = Buffer.from(b64, "base64");
  if (buf.byteLength === 0 || buf.byteLength > 8 * 1024 * 1024) {
    throw new Error("\u622A\u56FE\u5927\u5C0F\u8D85\u51FA\u9650\u5236");
  }
  const snapDir = path.join(dataDir2, "snapshots");
  await fs.mkdir(snapDir, { recursive: true });
  const fileName = `anno_${Date.now()}_${Math.random().toString(36).slice(2, 7)}.png`;
  const outPath = path.join(snapDir, fileName);
  await fs.writeFile(outPath, buf);
  return { path: outPath };
}
function getLibreOfficeInstallHint() {
  if (process.platform === "darwin") return "brew install --cask libreoffice";
  if (process.platform === "win32") {
    return "winget install --id TheDocumentFoundation.LibreOffice -e --accept-package-agreements --accept-source-agreements";
  }
  return "sudo apt install -y libreoffice";
}
function findCommandOnPath(cmd) {
  const finder = process.platform === "win32" ? "where" : "which";
  return new Promise((resolve) => {
    execFile(finder, [cmd], { timeout: 3e3, windowsHide: true }, (err, stdout) => {
      if (err || !stdout) {
        resolve(null);
        return;
      }
      const firstLine = stdout.split(/\r?\n/).map((s) => s.trim()).find(Boolean);
      resolve(firstLine || null);
    });
  });
}
var libreOfficeQueue = Promise.resolve();
function runSerializedLibreOffice(task) {
  const next = libreOfficeQueue.then(task, task);
  libreOfficeQueue = next.catch(() => {
  });
  return next;
}
async function moveFileSafe(src, dst) {
  await fs.rm(dst, { force: true }).catch(() => {
  });
  try {
    await fs.rename(src, dst);
  } catch {
    await fs.copyFile(src, dst);
    await fs.rm(src, { force: true }).catch(() => {
    });
  }
}
async function detectLibreOffice() {
  const candidates = [];
  if (process.platform === "darwin") {
    candidates.push(
      "/Applications/LibreOffice.app/Contents/MacOS/soffice",
      path.join(os.homedir(), "Applications", "LibreOffice.app", "Contents", "MacOS", "soffice"),
      "/opt/homebrew/bin/soffice",
      "/usr/local/bin/soffice"
    );
  } else if (process.platform === "win32") {
    const pf = process.env.ProgramFiles || "C:\\Program Files";
    const pf86 = process.env["ProgramFiles(x86)"] || "C:\\Program Files (x86)";
    const localApp = process.env.LOCALAPPDATA || path.join(os.homedir(), "AppData", "Local");
    const scoopRoot = path.join(os.homedir(), "scoop", "apps", "libreoffice", "current", "LibreOffice", "program");
    for (const dir of [
      path.join(pf, "LibreOffice", "program"),
      path.join(pf86, "LibreOffice", "program"),
      path.join(localApp, "Programs", "LibreOffice", "program"),
      scoopRoot
    ]) {
      candidates.push(path.join(dir, "soffice.com"), path.join(dir, "soffice.exe"));
    }
  } else {
    candidates.push("/usr/bin/soffice", "/usr/bin/libreoffice", "/usr/local/bin/soffice");
  }
  for (const c of candidates) {
    if (await exists(c)) {
      return {
        installed: true,
        path: c,
        platform: process.platform,
        installHint: getLibreOfficeInstallHint(),
        downloadUrl: LIBREOFFICE_DOWNLOAD_URL
      };
    }
  }
  const onPath = process.platform === "win32" ? await findCommandOnPath("soffice.com") || await findCommandOnPath("soffice.exe") : await findCommandOnPath("soffice") || await findCommandOnPath("libreoffice");
  if (onPath && await exists(onPath)) {
    return {
      installed: true,
      path: onPath,
      platform: process.platform,
      installHint: getLibreOfficeInstallHint(),
      downloadUrl: LIBREOFFICE_DOWNLOAD_URL
    };
  }
  return {
    installed: false,
    platform: process.platform,
    installHint: getLibreOfficeInstallHint(),
    downloadUrl: LIBREOFFICE_DOWNLOAD_URL
  };
}
async function convertWithLibreOffice(dataDir2, rawPath) {
  const status = await detectLibreOffice();
  if (!status.installed || !status.path) {
    return {
      installed: false,
      platform: status.platform,
      installHint: status.installHint,
      downloadUrl: status.downloadUrl
    };
  }
  const resolved = expandPath(rawPath);
  const ext = path.extname(resolved).toLowerCase();
  if (!LIBREOFFICE_CONVERTIBLE_EXTS.has(ext)) {
    throw new Error(`\u8BE5\u6587\u4EF6\u7C7B\u578B (${ext}) \u65E0\u9700\u6216\u4E0D\u652F\u6301 LibreOffice \u8F6C\u6362`);
  }
  const st = await fs.stat(resolved);
  if (!st.isFile()) {
    throw new Error(`\u76EE\u6807\u4E0D\u662F\u6587\u4EF6: ${resolved}`);
  }
  const cacheDir = path.join(dataDir2, "lo_cache");
  const profileDir = path.join(dataDir2, "lo_profile");
  await fs.mkdir(cacheDir, { recursive: true });
  await fs.mkdir(profileDir, { recursive: true });
  const hash = crypto.createHash("sha256").update(`lo_v3|${resolved}|${st.size}|${Math.floor(st.mtimeMs)}`).digest("hex").slice(0, 16);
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
        downloadUrl: status.downloadUrl
      };
    }
  }
  const loEnv = { ...process.env };
  if (process.platform === "darwin") {
    const fcDir = path.join(dataDir2, "lo_fontconfig");
    const fcCacheDir = path.join(fcDir, "cache");
    const fcConfPath = path.join(fcDir, "fonts.conf");
    await fs.mkdir(fcCacheDir, { recursive: true });
    const loBundledFonts = path.resolve(path.dirname(status.path), "..", "Resources", "fonts", "truetype");
    const userFonts = path.join(os.homedir(), "Library", "Fonts");
    const escXml = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const fontDirs = [
      "/System/Library/Fonts",
      "/System/Library/Fonts/Supplemental",
      "/Library/Fonts",
      userFonts,
      loBundledFonts
    ];
    try {
      const assetsBase = "/System/Library/AssetsV2";
      const assetDirs = await fs.readdir(assetsBase);
      for (const name of assetDirs) {
        if (/^com_apple_MobileAsset_Font/i.test(name)) {
          fontDirs.push(path.join(assetsBase, name));
        }
      }
    } catch {
    }
    const dirLines = fontDirs.map((d) => `  <dir>${escXml(d)}</dir>`).join("\n");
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
    await fs.writeFile(fcConfPath, fcXml, "utf8");
    loEnv.FONTCONFIG_FILE = fcConfPath;
    if (!loEnv.LANG || loEnv.LANG === "C" || loEnv.LANG === "C.UTF-8") {
      loEnv.LANG = "zh_CN.UTF-8";
    }
  }
  return runSerializedLibreOffice(async () => {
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
          downloadUrl: status.downloadUrl
        };
      }
    }
    const workDir = path.join(cacheDir, `tmp_${hash}_${Date.now()}`);
    await fs.mkdir(workDir, { recursive: true });
    try {
      const profileUri = pathToFileURL(profileDir).href;
      await new Promise((resolve, reject) => {
        execFile(
          status.path,
          [
            "--headless",
            "--nologo",
            "--nofirststartwizard",
            `-env:UserInstallation=${profileUri}`,
            "--convert-to",
            "pdf",
            "--outdir",
            workDir,
            resolved
          ],
          { timeout: 9e4, env: loEnv, windowsHide: true },
          (err, _stdout, stderr) => {
            if (err) {
              reject(new Error(`LibreOffice \u8F6C\u6362\u5931\u8D25: ${stderr?.trim() || err.message}`));
            } else {
              resolve();
            }
          }
        );
      });
      const outFiles = await fs.readdir(workDir);
      const pdfName = outFiles.find((f) => f.toLowerCase().endsWith(".pdf"));
      if (!pdfName) {
        throw new Error("LibreOffice \u8F6C\u6362\u5B8C\u6210\u4F46\u672A\u751F\u6210 PDF \u6587\u4EF6");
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
        downloadUrl: status.downloadUrl
      };
    } finally {
      await fs.rm(workDir, { recursive: true, force: true }).catch(() => {
      });
    }
  });
}
async function openSafeExternalUrl(url) {
  const allowed = url.startsWith("https://www.libreoffice.org/");
  if (!allowed) {
    throw new Error("\u4EC5\u5141\u8BB8\u6253\u5F00 LibreOffice \u5B98\u65B9\u4E0B\u8F7D\u94FE\u63A5");
  }
  if (process.platform === "darwin") {
    await new Promise((resolve, reject) => {
      execFile("open", [url], (err) => err ? reject(err) : resolve());
    });
  } else if (process.platform === "win32") {
    await new Promise((resolve, reject) => {
      execFile("explorer.exe", [url], { windowsHide: true }, (err) => {
        if (err && err.code === "ENOENT") reject(err);
        else resolve();
      });
    });
  } else {
    await new Promise((resolve, reject) => {
      execFile("xdg-open", [url], (err) => err ? reject(err) : resolve());
    });
  }
}
async function scanDirForDocs(dir, source, out, depth = 0) {
  if (depth > 3) return;
  try {
    const entries = await fs.readdir(dir, { withFileTypes: true });
    for (const d of entries) {
      if (d.name === ".system_generated" || d.name === "node_modules" || d.name.startsWith("~$")) continue;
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
function extractDocPathsFromText(text) {
  const candidates = /* @__PURE__ */ new Set();
  const posixRe = /(?:file:\/\/)?(\/[^\s"'<>|\\\r\n\)\]]+?\.(?:pdf|docx|pptx|doc|ppt))/gi;
  for (const m of text.matchAll(posixRe)) {
    if (m[1]) candidates.add(m[1]);
  }
  const winRe = /(?:file:\/\/\/)?([A-Za-z]:(?:\\\\|\\|\/)[^\s"'<>|\r\n\)\]]+?\.(?:pdf|docx|pptx|doc|ppt))/gi;
  for (const m of text.matchAll(winRe)) {
    if (m[1]) candidates.add(m[1].replace(/\\\\/g, "\\"));
  }
  const encRe = /((?:%2F|[A-Za-z]%3A(?:%5C|%2F))[^\s"'<>|\\&?#\r\n\)\]]+?\.(?:pdf|docx|pptx|doc|ppt))/gi;
  for (const m of text.matchAll(encRe)) {
    if (m[1]) candidates.add(m[1]);
  }
  const out = [];
  for (const raw of candidates) {
    let decoded = raw;
    try {
      decoded = decodeURIComponent(raw);
    } catch {
    }
    decoded = decoded.replace(/[.,;:]+$/, "");
    if (/^\/[A-Za-z]:[\\/]/.test(decoded)) {
      decoded = decoded.slice(1);
    }
    out.push(decoded);
  }
  return out;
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
      for (const decoded of extractDocPathsFromText(text)) {
        const isValidAbs = decoded.startsWith("/") || /^[A-Za-z]:[\\/]/.test(decoded);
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
var __filename = fileURLToPath2(import.meta.url);
var __dirname = path2.dirname(__filename);
var dataDir = process.env.PLUGIN_DATA || path2.join(os2.homedir(), ".gemini", "config", "plugins", "doc-viewer", ".data");
var recentJsonPath = path2.join(dataDir, "recent.json");
var uiHtmlPath = path2.resolve(__dirname, "..", "..", "..", "ui", "dist", "index.html");
async function loadSidecarSdk() {
  const appDataDir = process.env.ANTIGRAVITY_APP_DATA_DIR?.trim() || path2.join(os2.homedir(), ".gemini", "antigravity");
  const sdkPath = path2.join(appDataDir, "lib", "node_modules", "sidecar_sdk", "index.mjs");
  return import(pathToFileURL2(sdkPath).href);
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
    await openExternalFile(data.path, data.appId);
    return { ok: true };
  });
  app.api("/api/app_list_open_apps", async (data) => {
    const apps = await listOpenWithApps(data.path);
    return { apps };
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
  app.api("/api/app_file_stat", async (data) => {
    return getFileStat(data.path);
  });
  app.api("/api/app_save_snapshot", async (data) => {
    return saveAnnotationSnapshot(dataDir, data.pngDataUrl);
  });
  app.api("/api/app_check_libreoffice", async () => {
    return detectLibreOffice();
  });
  app.api("/api/app_convert_with_libreoffice", async (data) => {
    return convertWithLibreOffice(dataDir, data.path);
  });
  app.api("/api/app_open_download_url", async (data) => {
    await openSafeExternalUrl(data.url);
    return { ok: true };
  });
  await app.run();
}
main().catch((err) => {
  console.error("doc-viewer sidecar error:", err);
  process.exit(1);
});
