import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const repoRoot = path.resolve(__dirname, '..');

function resolveOutRoot() {
  for (const arg of process.argv.slice(2)) {
    if (arg.startsWith('--out=')) {
      return path.resolve(arg.slice('--out='.length));
    }
  }
  return repoRoot;
}

const outRoot = resolveOutRoot();

async function build() {
  await fs.mkdir(path.join(outRoot, 'ui', 'dist'), { recursive: true });
  await fs.mkdir(path.join(outRoot, 'server'), { recursive: true });
  await fs.mkdir(path.join(outRoot, 'sidecars', 'viewer', 'dist'), { recursive: true });

  // 1. Bundle self-contained single-file HTML UI (PDF.js + docx-preview + MCP Apps SDK)
  const uiResult = await esbuild.build({
    entryPoints: [path.join(repoRoot, 'src', 'app.ts')],
    bundle: true,
    minify: true,
    format: 'iife',
    target: ['es2022', 'chrome120', 'safari16'],
    write: false,
    define: {
      'process.env.NODE_ENV': '"production"',
    },
  });

  const jsCode = uiResult.outputFiles[0].text;
  const cssCode = await fs.readFile(path.join(repoRoot, 'src', 'styles.css'), 'utf8');
  const safeJs = jsCode.replace(/<\/script>/gi, '<\\/script>');

  const html = `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>文档预览 (PDF / Word)</title>
<style>${cssCode}</style>
</head>
<body>
<div id="root"></div>
<script>${safeJs}</script>
</body>
</html>`;

  const htmlOutPath = path.join(outRoot, 'ui', 'dist', 'index.html');
  await fs.writeFile(htmlOutPath, html, 'utf8');
  const htmlSizeMB = (Buffer.byteLength(html, 'utf8') / (1024 * 1024)).toFixed(2);
  console.log(`Built UI HTML: ${htmlOutPath} (${htmlSizeMB} MiB)`);

  // 2. Bundle standalone Node MCP Server
  const serverOutPath = path.join(outRoot, 'server', 'index.mjs');
  await esbuild.build({
    entryPoints: [path.join(repoRoot, 'src', 'server.ts')],
    bundle: true,
    platform: 'node',
    format: 'esm',
    target: 'node20',
    outfile: serverOutPath,
    banner: {
      js: `import { createRequire as __createRequire } from 'node:module'; const require = __createRequire(import.meta.url);`,
    },
  });
  const srvStat = await fs.stat(serverOutPath);
  console.log(`Built MCP Server: ${serverOutPath} (${(srvStat.size / 1024).toFixed(1)} KiB)`);

  // 3. Bundle standalone Sidecar Server
  const sidecarOutPath = path.join(outRoot, 'sidecars', 'viewer', 'dist', 'server.mjs');
  await esbuild.build({
    entryPoints: [path.join(repoRoot, 'src', 'sidecar-server.ts')],
    bundle: true,
    platform: 'node',
    format: 'esm',
    target: 'node20',
    outfile: sidecarOutPath,
  });
  const sidecarStat = await fs.stat(sidecarOutPath);
  console.log(`Built Sidecar Server: ${sidecarOutPath} (${(sidecarStat.size / 1024).toFixed(1)} KiB)`);
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
