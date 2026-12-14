# Antigravity Doc Viewer (`doc-viewer`)

A lightweight, offline-first **Google Antigravity 2.0** plugin (MCP App + Sidecar) that adds native-feeling **PDF (`.pdf`)**, **Word (`.docx`)**, and **PowerPoint (`.pptx`)** document preview and inline edit annotations directly inside Antigravity's side pane and conversation thread.

解决 **Google Antigravity 2.0 桌面端**侧边栏和对话区无法直接预览与修改本地 **PDF (`.pdf`)**、**Word (`.docx`)** 与 **PowerPoint (`.pptx`)** 文档的问题。

---

## Features / 核心特性

- **Offline PDF & Word Rendering / 全离线高清渲染与自动分页**
  - Built-in **PDF.js** (in-thread worker, zero external network requests, CJK system font support, HiDPI rendering, lazy page loading).
  - Built-in **docx-preview** with **automatic A4 pagination** (respects Word's `<w:lastRenderedPageBreak/>`, automatically paginates script/AI-generated `.docx` files and splits tall tables across pages while preserving `<thead>`, plus page navigation `1 / N`).
  - Built-in **offline PPTX renderer** (renders 16:9 / 4:3 slides in presentation order with theme colors, backgrounds, text styles, tables, embedded images, grouped shapes, and collapsible speaker notes).
  - Optional **✨ High-Fidelity Mode (LibreOffice)**: one-click switch to LibreOffice headless PDF rendering with smart caching for complex SmartArt/charts/equations and legacy `.doc` / `.ppt` support. If LibreOffice is not installed, prompts the user with one-click AI-assisted installation or official download page.
  - Zero floating overlays on the document canvas (clean non-overlapping bottom status bar + page numbers placed cleanly below each page).
- **Smooth Mouse Zoom & Pan / 丝滑鼠标缩放与拖拽平移**
  - `⌘ / Ctrl + Mouse Wheel` and macOS trackpad pinch-to-zoom (cursor-anchored, 60fps CSS preview + crisp HiDPI re-render).
  - One-click **🖱️ 滚轮缩放** toggle for one-handed mouse-wheel zooming.
  - Toolbar zoom slider (`35%` – `350%`), double-click quick zoom, and click-and-drag panning.
- **Interactive Sidebar Edit Annotations & Auto-Reload / 侧边栏直接标注修改与自动刷新**
  - Toggle **✏️ 标注修改** in the toolbar:
    - **Word (`.docx`)**: Highlight text or click any paragraph / table cell to send direct in-place edit instructions (preserving original formatting).
    - **PowerPoint (`.pptx`)**: Drag a region box anywhere on a slide (blank area to insert new cards/images/tables at exact EMU coordinates, or across shapes to beautify layout), or click any text box to edit text.
    - **PDF (`.pdf`)**: Drag a selection box to auto-extract text + save a cropped PNG snapshot for AI visual inspection.
  - Queue multiple annotations across pages or click **🚀 立即让 AI 修改** to apply edits directly on disk; automatic file watcher (`mtime`) reloads the preview seamlessly within 2 seconds.
- **Click-to-Open Directly from Chat / 点击对话文件直接打开**
  - Includes an always-on plugin rule (`rules/AGENTS.md`) so Antigravity formats `.pdf` and `.docx` references as clickable `sidecar://doc-viewer/viewer/ui.html?file=...` links.
  - Includes both side-pane (`preview_document`) and inline conversation (`preview_document_inline`) MCP App tools.
- **Current-Conversation Document Discovery / 自动发现当前对话文档**
  - Automatically scans the active conversation's uploaded files, artifacts, and transcript for `.pdf` / `.docx` paths and pins them at the top of the panel.
- **Drag-and-Drop, File Browser & Theme Sync / 拖拽打开、目录浏览与自动深浅色适配**
  - Drag and drop local `.pdf` / `.docx` files straight into the viewer.
  - Automatic light/dark theme luminance detection for crisp readability across all Antigravity themes.
  - Chunked file streaming for large PDFs, recent files history, one-click **Reveal in Finder / Explorer (📍 所在位置)**, **Open With App Picker (在其他应用中打开 ▾)** supporting installed apps + OS picker dialogs, and one-click "发给 AI" (Send to AI).
- **Cross-Platform / 跨平台支持**
  - Fully adapted for **macOS**, **Windows**, and **Linux** (handles POSIX & Windows drive paths `C:\...` / `file:///C:/...` for `.pdf` / `.docx` / `.pptx` / `.doc` / `.ppt`, OneDrive Desktop/Documents detection, `~$` temp lock file filtering, Finder & Explorer reveal, macOS App Picker & Windows native "Open With" dialog, plus Windows `soffice.com` silent headless LibreOffice detection/conversion and macOS MobileAsset CJK Fontconfig auto-discovery).

---

## Quick Install / 一键安装（免构建）

This repository ships pre-built standalone bundles (`ui/dist/index.html`, `server/index.mjs`, `sidecars/viewer/dist/server.mjs`), so you do **not** need `npm install` to use it!

### macOS / Linux

```bash
# Option 1: Direct git clone (Recommended)
git clone https://github.com/w15809505066-netizen/antigravity-doc-viewer.git ~/.gemini/config/plugins/doc-viewer

# Option 2: Clone anywhere and run install.sh
git clone https://github.com/w15809505066-netizen/antigravity-doc-viewer.git
cd antigravity-doc-viewer
bash install.sh
```

### Windows (PowerShell)

```powershell
# Option 1: Direct git clone (Recommended)
git clone https://github.com/w15809505066-netizen/antigravity-doc-viewer.git "$env:USERPROFILE\.gemini\config\plugins\doc-viewer"

# Option 2: Clone anywhere and run install.ps1
git clone https://github.com/w15809505066-netizen/antigravity-doc-viewer.git
cd antigravity-doc-viewer
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

Antigravity automatically discovers plugins in `~/.gemini/config/plugins/doc-viewer`. If Antigravity is already running, toggle the plugin once in **Customizations** or restart Antigravity to load the MCP server and Sidecar.

---

## Usage / 使用方式

1. **Click files directly in chat**: In new replies, any `.pdf` or `.docx` file mentioned or generated by Antigravity renders as a clickable preview link.
2. **Open from side pane or sidebar**: Click **`+` → 文档预览** in the right side pane, or open **文档预览** from the left sidebar / chat pill `[文档预览](sidecar://doc-viewer/viewer/ui.html)`.
3. **Drag & drop / browse**: Drag any `.pdf` or `.docx` into the panel, pick from **📌 当前对话中的文档**, **最近打开**, or browse folders.

### Mouse & Keyboard Controls / 鼠标与快捷键

| Action | Control |
| --- | --- |
| Zoom (cursor-anchored) | `⌘ / Ctrl + Mouse Wheel` or Trackpad Pinch |
| One-handed wheel zoom | Toggle `🖱️ 滚轮缩放` in toolbar, then scroll wheel |
| Quick zoom / reset | Double-click document, or `⌘/Ctrl + 0` |
| Pan when zoomed in | Click and drag (or middle-mouse drag) |
| Previous / Next PDF page | `←` / `→` or `PageUp` / `PageDown` |

---

## Development / 从源码构建与测试

Requires Node.js >= 20:

```bash
npm install
npm run build
npm test
npm run install:local
```

### Repository Layout / 目录结构

```text
├── plugin.json                  # Antigravity plugin manifest
├── mcp_config.json              # MCP server launch config
├── assets/logo.svg              # Plugin icon
├── rules/AGENTS.md              # Always-on rule for clickable PDF/Word links
├── skills/doc-viewer/SKILL.md   # Agent skill instructions
├── sidecars/viewer/             # Native Antigravity Sidecar panel
│   ├── sidecar.json
│   └── dist/server.mjs
├── server/index.mjs             # Bundled standalone MCP server
├── ui/dist/index.html           # Single-file HTML viewer (PDF.js + docx-preview)
├── src/                         # TypeScript & CSS source code
├── scripts/                     # Build and E2E test scripts
├── install.sh                   # Local installer script (macOS / Linux)
└── install.ps1                  # Local installer script (Windows PowerShell)
```

## License

[MIT](LICENSE)
