# Doc Viewer: Clickable PDF & Word Previews in Chat

Antigravity's built-in `file://` viewer cannot render `.pdf` or `.docx` files.
Whenever you mention, create, locate, or reference any local `.pdf` or `.docx` file in a reply to the user:

1. Format the clickable file link using the **Doc Viewer** sidecar URL with the URL-encoded absolute file path so clicking the file directly opens the PDF/Word preview in the side pane (with mouse zoom & drag-to-pan):
   `[filename.pdf](sidecar://doc-viewer/viewer/ui.html?file=<URL_ENCODED_ABSOLUTE_PATH>)`
   Example: `[report.pdf](sidecar://doc-viewer/viewer/ui.html?file=%2Fpath%2Fto%2Freport.pdf)`
2. Avoid using `file:///...` links for `.pdf` or `.docx` files, because clicking `file://` opens Antigravity's unsupported raw text tab instead of the Doc Viewer.
3. If the user explicitly asks to preview a `.pdf` or `.docx` file right away, also call `preview_document` (or `preview_document_inline` for inline chat preview) on `doc-viewer_doc-viewer` in addition to providing the clickable `sidecar://doc-viewer/viewer/ui.html?file=...` link.
