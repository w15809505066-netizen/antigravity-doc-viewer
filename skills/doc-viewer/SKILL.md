---
name: doc-viewer
description: Preview local PDF (.pdf) and Word (.docx) documents directly inside the Antigravity conversation thread or side pane, with mouse zoom and drag-to-pan. Use whenever the user asks to preview, view, or open a PDF or Word document in Antigravity.
---

# Doc Viewer (PDF & Word Preview)

When referencing or opening local `.pdf` or `.docx` files in Antigravity:

1. **Direct click-to-open link in conversation**:
   - Format `.pdf` and `.docx` links as:
     `[filename.pdf](sidecar://doc-viewer/viewer/ui.html?file=<URL_ENCODED_ABSOLUTE_PATH>)`
   - Clicking the link in the conversation opens the **文档预览** side pane directly on that file, with mouse wheel / trackpad zoom and drag-to-pan.
2. **Open empty file browser / dropzone**:
   - Emit `[文档预览](sidecar://doc-viewer/viewer/ui.html)` or call `preview_document({})` on `doc-viewer_doc-viewer`.
3. **Direct tool-driven preview**:
   - Call `preview_document(path)` (side pane) or `preview_document_inline(path)` (inline in chat) on `doc-viewer_doc-viewer`.
4. For legacy `.doc` (Word 97-2003 binary) files, inform the user that `.docx` is required for in-app rendering (or they can click 系统打开).
