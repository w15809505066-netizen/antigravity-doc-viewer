import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath, pathToFileURL } from 'node:url';
import {
  DEFAULT_CHUNK_SIZE,
  convertWithLibreOffice,
  detectLibreOffice,
  findConversationDocs,
  getFileStat,
  getQuickDirs,
  listDirectory,
  listOpenWithApps,
  openExternalFile,
  openSafeExternalUrl,
  readFileChunk,
  readRecentFiles,
  revealInFileManager,
  saveAnnotationSnapshot,
} from './fs-helpers.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const dataDir =
  process.env.PLUGIN_DATA ||
  path.join(os.homedir(), '.gemini', 'config', 'plugins', 'doc-viewer', '.data');
const recentJsonPath = path.join(dataDir, 'recent.json');
const uiHtmlPath = path.resolve(__dirname, '..', '..', '..', 'ui', 'dist', 'index.html');

async function loadSidecarSdk() {
  const appDataDir =
    process.env.ANTIGRAVITY_APP_DATA_DIR?.trim() ||
    path.join(os.homedir(), '.gemini', 'antigravity');
  const sdkPath = path.join(appDataDir, 'lib', 'node_modules', 'sidecar_sdk', 'index.mjs');
  return import(pathToFileURL(sdkPath).href);
}

async function main() {
  const { SidecarApp, Response } = await loadSidecarSdk();
  const app = new SidecarApp();

  const serveUi = async () => {
    const html = await fs.readFile(uiHtmlPath, 'utf8');
    // Inject Antigravity sidecar bridge before the inline app script
    const body = html.replace('<script>', '<script src="/preload.js"></script>\n<script>');
    return new Response(body, {
      contentType: 'text/html; charset=utf-8',
      status: 200,
      headers: {
        'Cache-Control': 'no-store, no-cache, must-revalidate',
      },
    });
  };

  app.page('/ui.html', serveUi);
  app.page('/', serveUi);

  app.api('/api/app_list_dir', async (data: { dir?: string }) => {
    const quickDirs = await getQuickDirs();
    const target = data?.dir && data.dir.trim() ? data.dir : quickDirs[0]?.path || os.homedir();
    const listing = await listDirectory(target);
    return { ...listing, quickDirs };
  });

  app.api(
    '/api/app_read_file_chunk',
    async (data: { path: string; offset?: number; length?: number }) => {
      return readFileChunk(
        dataDir,
        recentJsonPath,
        data.path,
        data.offset ?? 0,
        data.length ?? DEFAULT_CHUNK_SIZE,
      );
    },
  );

  app.api('/api/app_get_recent', async () => {
    const [recentFiles, quickDirs] = await Promise.all([
      readRecentFiles(recentJsonPath),
      getQuickDirs(),
    ]);
    return { recentFiles, quickDirs };
  });

  app.api('/api/app_open_external', async (data: { path: string; appId?: string }) => {
    await openExternalFile(data.path, data.appId);
    return { ok: true };
  });

  app.api('/api/app_list_open_apps', async (data: { path: string }) => {
    const apps = await listOpenWithApps(data.path);
    return { apps };
  });

  app.api('/api/app_reveal_in_finder', async (data: { path: string }) => {
    const resolved = await revealInFileManager(data.path);
    return { ok: true, path: resolved };
  });

  app.api('/api/app_conversation_files', async (data: { conversationId?: string }) => {
    const convId = data?.conversationId || process.env.ANTIGRAVITY_CONVERSATION_ID || '';
    const files = await findConversationDocs(convId);
    return { conversationId: convId, files };
  });

  app.api('/api/app_file_stat', async (data: { path: string }) => {
    return getFileStat(data.path);
  });

  app.api('/api/app_save_snapshot', async (data: { pngDataUrl: string }) => {
    return saveAnnotationSnapshot(dataDir, data.pngDataUrl);
  });

  app.api('/api/app_check_libreoffice', async () => {
    return detectLibreOffice();
  });

  app.api('/api/app_convert_with_libreoffice', async (data: { path: string }) => {
    return convertWithLibreOffice(dataDir, data.path);
  });

  app.api('/api/app_open_download_url', async (data: { url: string }) => {
    await openSafeExternalUrl(data.url);
    return { ok: true };
  });

  await app.run();
}

main().catch((err) => {
  console.error('doc-viewer sidecar error:', err);
  process.exit(1);
});
