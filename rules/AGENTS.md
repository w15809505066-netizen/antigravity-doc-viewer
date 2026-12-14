# Doc Viewer: Clickable PDF, Word & PPT Previews & Direct Sidebar Edits

Antigravity's built-in `file://` viewer cannot render `.pdf`, `.docx`, or `.pptx` files.
Whenever you mention, create, locate, or reference any local `.pdf`, `.docx`, or `.pptx` file in a reply to the user:

1. Format the clickable file link using the **Doc Viewer** sidecar URL with the URL-encoded absolute file path so clicking the file directly opens the PDF/Word/PPT preview in the side pane (with mouse zoom, pagination, and edit annotations):
   `[filename.pptx](sidecar://doc-viewer/viewer/ui.html?file=<URL_ENCODED_ABSOLUTE_PATH>)`
   Example: `[slides.pptx](sidecar://doc-viewer/viewer/ui.html?file=%2Fpath%2Fto%2Fslides.pptx)`
2. Avoid using `file:///...` links for `.pdf`, `.docx`, or `.pptx` files, because clicking `file://` opens Antigravity's unsupported raw text tab instead of the Doc Viewer.
3. If the user explicitly asks to preview a `.pdf`, `.docx`, or `.pptx` file right away, also call `preview_document` (or `preview_document_inline` for inline chat preview) on `doc-viewer_doc-viewer` in addition to providing the clickable `sidecar://doc-viewer/viewer/ui.html?file=...` link.

## Handling `[Doc Viewer 修改指令]` From the Sidebar

When you receive a message starting with `[Doc Viewer 修改指令]`:

1. **Edit the target file directly on disk** — do NOT only reply with suggested text unless editing is impossible.
2. **For Word (`.docx`) files**:
   - Locate the exact matching paragraph / table cell / text run using the quoted text (`定位原文`) and surrounding context (`所在段落上下文`).
   - Modify `word/document.xml` in place (via Python `zipfile` + `xml.etree.ElementTree` / `lxml` or `python-docx`), **preserving all original formatting, styles, fonts, colors, tables, and `<w:rPr>` run properties**.
   - Verify the saved `.docx` opens cleanly as a valid ZIP + XML archive.
3. **For PowerPoint (`.pptx`) files**:
   - Locate the exact slide (`ppt/slides/slideN.xml`, resolving slide order from `ppt/presentation.xml` + `ppt/_rels/presentation.xml.rels`).
   - If the annotation specifies a **blank region (`幻灯片空白区域`)** with `PPT 精确 EMU 坐标` (`x, y, cx, cy`), insert clean, visually styled `<p:sp>` / `<p:graphicFrame>` elements directly at those exact EMU coordinates inside `<p:spTree>` (matching the slide's theme colors, typography, padding, and rounded cards/tables as requested).
   - If the annotation specifies a **region box covering shapes (`幻灯片框选区域`)** or a clicked text box (`定位原文`), beautify/re-layout/edit the matching `<p:sp>` / table elements within that bounding box while preserving valid OOXML structure and `<a:rPr>` formatting.
   - Verify the saved `.pptx` opens cleanly as a valid ZIP + XML archive.
4. **For PDF (`.pdf`) files**:
   - If a `框选区域截图` PNG path is included, inspect it with `read_file` first so you see the exact visual region.
   - Check whether an editable source file (`.docx`, `.pptx`, `.tex`, `.md`, `.html`) exists alongside the PDF; if editing the PDF directly is requested, apply the edit cleanly (e.g. via Python `pymupdf`/`fitz` or `pypdf`/`reportlab` if available) or inform the user clearly if no PDF editor library is installed.
5. **Confirm concisely**: summarize what was modified and mention that the open Doc Viewer sidebar will auto-refresh automatically, along with the clickable `[filename](sidecar://doc-viewer/viewer/ui.html?file=...)` link.

## Handling `[Doc Viewer 安装请求]` (LibreOffice High-Fidelity Mode)

When you receive a message starting with `[Doc Viewer 安装请求]`:

1. Check the user's OS and package manager (`brew` on macOS, `winget` on Windows, `apt`/`dnf` on Linux).
2. Install LibreOffice using the official package manager:
   - **macOS**: `brew install --cask libreoffice` (or official signed `.dmg` from The Document Foundation mirror if Homebrew fails).
   - **Windows**: `winget install --id TheDocumentFoundation.LibreOffice -e --accept-package-agreements --accept-source-agreements` (or `choco install libreoffice-fresh -y` / `scoop install extras/libreoffice` if `winget` is unavailable).
   - **Linux**: `sudo apt install -y libreoffice` (or `dnf install -y libreoffice`).
   - If automated installation fails or requires manual elevation, provide the official download URL `https://www.libreoffice.org/download/download-libreoffice/`.
3. Verify installation (`soffice --version` on macOS/Linux, or `"C:\Program Files\LibreOffice\program\soffice.com" --version` on Windows since `winget` does not add `soffice` to `PATH`), then tell the user LibreOffice is ready and include the clickable `[filename](sidecar://doc-viewer/viewer/ui.html?file=...)` link for their pending document so they can immediately click **✨ 高保真**.
