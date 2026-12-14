import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath } from 'node:url';
import { z } from 'zod';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  registerAppTool,
  registerAppResource,
  RESOURCE_MIME_TYPE,
} from '@modelcontextprotocol/ext-apps/server';
import {
  BROWSABLE_EXTS,
  DEFAULT_CHUNK_SIZE,
  MAX_CHUNK_SIZE,
  convertWithLibreOffice,
  detectLibreOffice,
  expandPath,
  getFileStat,
  getQuickDirs,
  listDirectory,
  listOpenWithApps,
  openExternalFile,
  openSafeExternalUrl,
  readFileChunk,
  readRecentFiles,
  recordRecentFile,
  revealInFileManager,
  saveAnnotationSnapshot,
} from './fs-helpers.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const APP_URI = 'ui://doc-viewer/app.html';

function parseArgs(): { dataDir: string } {
  let dataDir = path.join(os.homedir(), '.gemini', 'config', 'plugins', 'doc-viewer', '.data');
  for (const arg of process.argv.slice(2)) {
    if (arg.startsWith('--data-dir=')) {
      const v = arg.slice('--data-dir='.length).trim();
      if (v) dataDir = v;
    } else if (arg.startsWith('--data_dir=')) {
      const v = arg.slice('--data_dir='.length).trim();
      if (v) dataDir = v;
    }
  }
  return { dataDir };
}

const { dataDir } = parseArgs();
const recentJsonPath = path.join(dataDir, 'recent.json');

async function loadAppHtml(): Promise<string> {
  const htmlPath =
    process.env.DOC_VIEWER_HTML ||
    path.resolve(__dirname, '..', 'ui', 'dist', 'index.html');
  return fs.readFile(htmlPath, 'utf8');
}

async function handlePreviewDocument(rawPath?: string, locationLabel = '侧边栏') {
  const [recentFiles, quickDirs] = await Promise.all([
    readRecentFiles(recentJsonPath),
    getQuickDirs(),
  ]);

  const defaultDir = quickDirs[0]?.path || os.homedir();

  if (!rawPath || !rawPath.trim()) {
    const listing = await listDirectory(defaultDir);
    return {
      content: [
        {
          type: 'text' as const,
          text: `已在${locationLabel}打开文档预览器（默认目录：${listing.cwd}）。支持直接拖拽、选择或浏览本地 PDF、Word (.docx) 与 PowerPoint (.pptx) 文件，并支持鼠标滚轮缩放、标注修改与自动刷新。`,
        },
      ],
      structuredContent: {
        mode: 'browser',
        ...listing,
        recentFiles,
        quickDirs,
      },
    };
  }

  const resolved = expandPath(rawPath);
  try {
    const st = await fs.stat(resolved);
    if (st.isDirectory()) {
      const listing = await listDirectory(resolved);
      return {
        content: [
          {
            type: 'text' as const,
            text: `已在${locationLabel}文档预览器中打开目录：${resolved}`,
          },
        ],
        structuredContent: {
          mode: 'browser',
          ...listing,
          recentFiles,
          quickDirs,
        },
      };
    }

    const ext = path.extname(resolved).toLowerCase();
    if (!BROWSABLE_EXTS.has(ext)) {
      const listing = await listDirectory(path.dirname(resolved));
      return {
        content: [
          {
            type: 'text' as const,
            text: `暂不支持直接预览 ${ext || '该类型'} 文件（目前支持 .pdf、.docx、.pptx、.doc 和 .ppt）：${resolved}`,
          },
        ],
        structuredContent: {
          mode: 'browser',
          ...listing,
          recentFiles,
          quickDirs,
          error: `暂不支持直接预览 ${ext || '该类型'} 文件，目前支持 .pdf、.docx、.pptx、.doc 和 .ppt。`,
        },
      };
    }

    const listing = await listDirectory(path.dirname(resolved));
    await recordRecentFile(dataDir, recentJsonPath, resolved);
    const updatedRecent = await readRecentFiles(recentJsonPath);

    return {
      content: [
        {
          type: 'text' as const,
          text: `已在${locationLabel}打开文档预览：${path.basename(resolved)} (${resolved})`,
        },
      ],
      structuredContent: {
        mode: 'file',
        file: {
          path: resolved,
          name: path.basename(resolved),
          ext: ext.slice(1),
          size: st.size,
          mtime: st.mtimeMs,
        },
        ...listing,
        recentFiles: updatedRecent,
        quickDirs,
      },
    };
  } catch (err) {
    const listing = await listDirectory(defaultDir);
    const msg = `无法访问路径 ${resolved}: ${err instanceof Error ? err.message : String(err)}`;
    return {
      content: [{ type: 'text' as const, text: msg }],
      structuredContent: {
        mode: 'browser',
        ...listing,
        recentFiles,
        quickDirs,
        error: msg,
      },
    };
  }
}

const server = new McpServer({
  name: 'doc-viewer',
  version: '1.8.0',
});

// 1. UI Resource
registerAppResource(
  server,
  'Doc Viewer UI',
  APP_URI,
  {
    description: 'Interactive PDF and Word (.docx) previewer with mouse zoom, annotations, and live reload',
    mimeType: RESOURCE_MIME_TYPE,
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const html = await loadAppHtml();
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: RESOURCE_MIME_TYPE,
          text: html,
          _meta: {
            ui: {
              prefersBorder: false,
            },
          },
        },
      ],
    };
  },
);

// 2. Side pane + Global entrypoint tool
registerAppTool(
  server,
  'preview_document',
  {
    title: '文档预览',
    description:
      'Open the interactive Doc Viewer in the Antigravity side pane to preview local PDF (.pdf) or Word (.docx) documents with mouse zoom, inline edit annotations, and live reload.',
    inputSchema: {
      path: z
        .string()
        .optional()
        .describe(
          'Optional path to a .pdf or .docx file to preview, or a folder to browse. Leave empty to open the file browser.',
        ),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: '文档预览' },
          { type: 'global', title: '文档预览' },
        ],
      },
    },
  },
  async ({ path: rawPath }) => handlePreviewDocument(rawPath, '侧边栏'),
);

// 3. Inline conversation preview tool
registerAppTool(
  server,
  'preview_document_inline',
  {
    title: '对话内预览文档',
    description:
      'Render the interactive PDF (.pdf) and Word (.docx) document viewer directly inline inside the conversation thread.',
    inputSchema: {
      path: z
        .string()
        .optional()
        .describe(
          'Optional path to a .pdf or .docx file to preview inline, or a folder to browse.',
        ),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
    },
  },
  async ({ path: rawPath }) => handlePreviewDocument(rawPath, '对话区'),
);

// 4. App-only tool: chunked file reader
server.registerTool(
  'app_read_file_chunk',
  {
    description: 'Read a base64-encoded byte chunk from a local .pdf or .docx file.',
    inputSchema: {
      path: z.string().describe('Absolute or ~-prefixed path to a .pdf or .docx file'),
      offset: z.number().int().min(0).optional().describe('Byte offset to start reading'),
      length: z
        .number()
        .int()
        .min(1)
        .max(MAX_CHUNK_SIZE)
        .optional()
        .describe('Number of bytes to read'),
    },
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async ({ path: rawPath, offset = 0, length = DEFAULT_CHUNK_SIZE }) => {
    try {
      const chunk = await readFileChunk(dataDir, recentJsonPath, rawPath, offset, length);
      return {
        content: [{ type: 'text', text: `Read ${chunk.length} bytes from ${chunk.name}` }],
        structuredContent: chunk,
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
      };
    }
  },
);

// 5. App-only tool: directory listing
server.registerTool(
  'app_list_dir',
  {
    description: 'List folders and .pdf / .docx files in a directory.',
    inputSchema: {
      dir: z.string().optional().describe('Directory path to list'),
    },
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async ({ dir }) => {
    const quickDirs = await getQuickDirs();
    const target = dir && dir.trim() ? dir : quickDirs[0]?.path || os.homedir();
    const listing = await listDirectory(target);
    return {
      content: [{ type: 'text', text: `Listed ${listing.cwd}` }],
      structuredContent: {
        ...listing,
        quickDirs,
      },
    };
  },
);

// 6. App-only tool: recent files & quick directories
server.registerTool(
  'app_get_recent',
  {
    description: 'Get recently opened documents and quick directory shortcuts.',
    inputSchema: {},
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async () => {
    const [recentFiles, quickDirs] = await Promise.all([
      readRecentFiles(recentJsonPath),
      getQuickDirs(),
    ]);
    return {
      content: [{ type: 'text', text: `${recentFiles.length} recent files` }],
      structuredContent: {
        recentFiles,
        quickDirs,
      },
    };
  },
);

// 7. App-only tool: open in another application
server.registerTool(
  'app_open_external',
  {
    description: 'Open a local .pdf or .docx file with the OS default or a chosen application.',
    inputSchema: {
      path: z.string().describe('Path to the file to open externally'),
      appId: z
        .string()
        .optional()
        .describe('Optional application path or __default__ / __browse_app__ / __win_openwith__'),
    },
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async ({ path: rawPath, appId }) => {
    try {
      const name = await openExternalFile(rawPath, appId);
      return {
        content: [{ type: 'text', text: `已在外部应用中打开 ${name}` }],
        structuredContent: { ok: true },
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
      };
    }
  },
);

// 8. App-only tool: list installed applications
server.registerTool(
  'app_list_open_apps',
  {
    description: 'List installed applications suitable for opening a .pdf or .docx file.',
    inputSchema: {
      path: z.string().describe('Path to the .pdf or .docx file'),
    },
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async ({ path: rawPath }) => {
    try {
      const apps = await listOpenWithApps(rawPath);
      return {
        content: [{ type: 'text', text: `Found ${apps.length} applications` }],
        structuredContent: { apps },
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
      };
    }
  },
);

// 9. App-only tool: reveal file in OS file manager
server.registerTool(
  'app_reveal_in_finder',
  {
    description: 'Reveal a local .pdf or .docx file in Finder / Explorer.',
    inputSchema: {
      path: z.string().describe('Path to the file or directory to reveal'),
    },
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async ({ path: rawPath }) => {
    try {
      const resolved = await revealInFileManager(rawPath);
      return {
        content: [{ type: 'text', text: `已在文件管理器中定位 ${path.basename(resolved)}` }],
        structuredContent: { ok: true, path: resolved },
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
      };
    }
  },
);

// 10. App-only tool: file stat for live auto-reload after edits
server.registerTool(
  'app_file_stat',
  {
    description: 'Check modification time and size of a local .pdf or .docx file.',
    inputSchema: {
      path: z.string().describe('Path to the local .pdf or .docx file'),
    },
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async ({ path: rawPath }) => {
    try {
      const st = await getFileStat(rawPath);
      return {
        content: [{ type: 'text', text: `mtime=${st.mtime} size=${st.size}` }],
        structuredContent: st,
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
      };
    }
  },
);

// 11. App-only tool: save cropped PNG snapshot of an annotated PDF region
server.registerTool(
  'app_save_snapshot',
  {
    description: 'Save a cropped PNG snapshot of a selected document region for AI inspection.',
    inputSchema: {
      pngDataUrl: z.string().describe('Base64 PNG data URL (data:image/png;base64,...)'),
    },
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async ({ pngDataUrl }) => {
    try {
      const res = await saveAnnotationSnapshot(dataDir, pngDataUrl);
      return {
        content: [{ type: 'text', text: `Saved snapshot: ${res.path}` }],
        structuredContent: res,
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
      };
    }
  },
);

// 12. App-only tool: check whether LibreOffice is installed
server.registerTool(
  'app_check_libreoffice',
  {
    description: 'Check if LibreOffice is installed for optional high-fidelity rendering.',
    inputSchema: {},
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async () => {
    const status = await detectLibreOffice();
    return {
      content: [{ type: 'text', text: status.installed ? `LibreOffice: ${status.path}` : 'LibreOffice not installed' }],
      structuredContent: status,
    };
  },
);

// 13. App-only tool: convert Office document to cached PDF using LibreOffice
server.registerTool(
  'app_convert_with_libreoffice',
  {
    description: 'Convert a local Office document (.docx/.doc/.pptx/.ppt) to a cached high-fidelity PDF via LibreOffice.',
    inputSchema: {
      path: z.string().describe('Path to the local Office document'),
    },
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async ({ path: rawPath }) => {
    try {
      const res = await convertWithLibreOffice(dataDir, rawPath);
      return {
        content: [
          {
            type: 'text',
            text: res.installed ? `Converted to PDF: ${res.pdfPath}` : 'LibreOffice not installed',
          },
        ],
        structuredContent: res,
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
      };
    }
  },
);

// 14. App-only tool: open official LibreOffice download page in browser
server.registerTool(
  'app_open_download_url',
  {
    description: 'Open the official LibreOffice download page in the default browser.',
    inputSchema: {
      url: z.string().describe('Official LibreOffice download URL'),
    },
    _meta: {
      ui: {
        visibility: ['app'],
      },
    },
  },
  async ({ url }) => {
    try {
      await openSafeExternalUrl(url);
      return {
        content: [{ type: 'text', text: `Opened ${url}` }],
        structuredContent: { ok: true },
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
      };
    }
  },
);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error('doc-viewer MCP server error:', err);
  process.exit(1);
});
