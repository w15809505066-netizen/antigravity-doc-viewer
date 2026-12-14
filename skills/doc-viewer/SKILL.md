---
name: doc-viewer
description: Preview local PDF (.pdf), Word (.docx), and PowerPoint (.pptx) documents directly inside the Antigravity conversation thread or side pane, with mouse zoom, auto Word pagination, slide rendering, and interactive click/box edit annotations. Use whenever the user asks to preview, view, open, or directly edit a PDF, Word, or PPT document from the sidebar.
---

# Doc Viewer (PDF, Word & PPT Preview + Direct Sidebar Editing)

When referencing, opening, or editing local `.pdf`, `.docx`, or `.pptx` files in Antigravity:

1. **Direct click-to-open link in conversation**:
   - Format `.pdf`, `.docx`, and `.pptx` links as:
     `[filename.pptx](sidecar://doc-viewer/viewer/ui.html?file=<URL_ENCODED_ABSOLUTE_PATH>)`
   - Clicking the link opens the **文档预览** side pane directly on that file.
2. **Open empty file browser / dropzone**:
   - Emit `[文档预览](sidecar://doc-viewer/viewer/ui.html)` or call `preview_document({})` on `doc-viewer_doc-viewer`.
3. **Direct tool-driven preview**:
   - Call `preview_document(path)` (side pane) or `preview_document_inline(path)` (inline in chat) on `doc-viewer_doc-viewer`.
4. **Direct sidebar edit annotations (`[Doc Viewer 修改指令]`)**:
   - When the user highlights text / clicks a paragraph or slide element in Word/PPT or draws a box on PDF in the sidebar and sends `[Doc Viewer 修改指令]`, directly modify the target file on disk (preserving original `.docx` / `.pptx` XML styles and formatting).
   - If a PDF region snapshot PNG path is provided, read it with `read_file` first to see the exact visual context.
   - Once saved on disk, the sidebar detects the updated `mtime` and auto-reloads the preview automatically.
5. For legacy `.doc` / `.ppt` binary files or complex Office layouts (SmartArt, charts, equations), the viewer automatically uses **✨ 高保真 (LibreOffice)** mode when LibreOffice is installed, or prompts the user with a one-click AI-assisted installation flow (`[Doc Viewer 安装请求]`).
