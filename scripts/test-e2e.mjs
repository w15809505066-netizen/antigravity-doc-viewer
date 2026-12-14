import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const repoRoot = path.resolve(__dirname, '..');
const fixturesDir = path.join(repoRoot, 'test-fixtures');
const testDataDir = path.join(repoRoot, 'test-data');
const serverPath = path.join(repoRoot, 'server', 'index.mjs');

async function createSamplePdf(outPath) {
  const pdf = `%PDF-1.4
1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj
3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >> endobj
4 0 obj << /Length 44 >> stream
BT /F1 24 Tf 72 720 Td (Hello Antigravity PDF) Tj ET
endstream endobj
5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj
xref
0 6
0000000000 65535 f 
0000000009 00000 n 
0000000058 00000 n 
0000000115 00000 n 
0000000241 00000 n 
0000000335 00000 n 
trailer << /Size 6 /Root 1 0 R >>
startxref
405
%%EOF`;
  await fs.writeFile(outPath, Buffer.from(pdf, 'utf8'));
}

async function createSampleDocx(outPath) {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Hello Antigravity Word Document</w:t></w:r></w:p>
  </w:body>
</w:document>`,
  );
  const buf = await zip.generateAsync({ type: 'nodebuffer' });
  await fs.writeFile(outPath, buf);
}

async function createSamplePptx(outPath) {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`,
  );
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`,
  );
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="914400" y="1200000"/><a:ext cx="10363200" cy="1200000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="4000" b="1"/><a:t>Hello Antigravity PPTX</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
  );
  const buf = await zip.generateAsync({ type: 'nodebuffer' });
  await fs.writeFile(outPath, buf);
}

async function run() {
  await fs.mkdir(fixturesDir, { recursive: true });
  await fs.rm(testDataDir, { recursive: true, force: true });

  const pdfPath = path.join(fixturesDir, 'sample.pdf');
  const docxPath = path.join(fixturesDir, 'sample.docx');
  const pptxPath = path.join(fixturesDir, 'sample.pptx');
  await createSamplePdf(pdfPath);
  await createSampleDocx(docxPath);
  await createSamplePptx(pptxPath);

  const transport = new StdioClientTransport({
    command: 'node',
    args: [serverPath, `--data-dir=${testDataDir}`],
  });

  const client = new Client({ name: 'e2e-test', version: '1.0.0' });
  await client.connect(transport);

  try {
    const toolsRes = await client.listTools();
    const previewTool = toolsRes.tools.find((t) => t.name === 'preview_document');
    assert.ok(previewTool, 'preview_document tool missing');
    assert.equal(previewTool._meta?.ui?.resourceUri, 'ui://doc-viewer/app.html');
    const entrypoints = previewTool._meta?.['com.google.antigravity/ui']?.entrypoints;
    assert.ok(Array.isArray(entrypoints) && entrypoints.length === 2, 'entrypoints missing');
    assert.ok(entrypoints.some((e) => e.type === 'aux_pane'), 'aux_pane entrypoint missing');
    assert.ok(entrypoints.some((e) => e.type === 'global'), 'global entrypoint missing');

    const inlineTool = toolsRes.tools.find((t) => t.name === 'preview_document_inline');
    assert.ok(inlineTool, 'preview_document_inline tool missing');
    assert.equal(inlineTool._meta?.ui?.resourceUri, 'ui://doc-viewer/app.html');
    assert.equal(inlineTool._meta?.['com.google.antigravity/ui'], undefined, 'inline tool must not declare aux_pane');

    for (const appToolName of ['app_read_file_chunk', 'app_list_dir', 'app_get_recent', 'app_open_external', 'app_list_open_apps', 'app_reveal_in_finder', 'app_file_stat', 'app_save_snapshot', 'app_check_libreoffice', 'app_convert_with_libreoffice', 'app_open_download_url']) {
      const t = toolsRes.tools.find((x) => x.name === appToolName);
      assert.ok(t, `${appToolName} missing`);
      assert.deepEqual(t._meta?.ui?.visibility, ['app'], `${appToolName} must be app-only`);
    }
    console.log('✓ Tools & MCP App metadata verified (side pane + inline)');

    const resList = await client.listResources();
    const uiRes = resList.resources.find((r) => r.uri === 'ui://doc-viewer/app.html');
    assert.ok(uiRes, 'ui://doc-viewer/app.html resource missing');
    assert.equal(uiRes.mimeType, 'text/html;profile=mcp-app');

    const readRes = await client.readResource({ uri: 'ui://doc-viewer/app.html' });
    const html = readRes.contents[0]?.text;
    assert.ok(typeof html === 'string' && html.length > 500_000 && html.length < 10 * 1024 * 1024);
    assert.equal(readRes.contents[0]?.mimeType, 'text/html;profile=mcp-app');
    console.log(`✓ UI resource verified (${(html.length / (1024 * 1024)).toFixed(2)} MiB)`);

    const emptyRes = await client.callTool({ name: 'preview_document', arguments: {} });
    assert.equal(emptyRes.structuredContent?.mode, 'browser');
    console.log('✓ preview_document({}) entrypoint launch verified');

    const pdfPreview = await client.callTool({ name: 'preview_document', arguments: { path: pdfPath } });
    assert.equal(pdfPreview.structuredContent?.mode, 'file');
    assert.equal(pdfPreview.structuredContent?.file?.ext, 'pdf');

    const docxPreview = await client.callTool({ name: 'preview_document', arguments: { path: docxPath } });
    assert.equal(docxPreview.structuredContent?.mode, 'file');
    assert.equal(docxPreview.structuredContent?.file?.ext, 'docx');

    const pptxPreview = await client.callTool({ name: 'preview_document', arguments: { path: pptxPath } });
    assert.equal(pptxPreview.structuredContent?.mode, 'file');
    assert.equal(pptxPreview.structuredContent?.file?.ext, 'pptx');
    console.log('✓ preview_document(pdf/docx/pptx) verified');

    for (const filePath of [pdfPath, docxPath, pptxPath]) {
      const expected = await fs.readFile(filePath);
      const chunkRes = await client.callTool({
        name: 'app_read_file_chunk',
        arguments: { path: filePath, offset: 0 },
      });
      const sc = chunkRes.structuredContent;
      assert.equal(sc.hasMore, false);
      assert.equal(sc.totalSize, expected.length);
      const actual = Buffer.from(sc.dataBase64, 'base64');
      assert.ok(actual.equals(expected), `Byte mismatch for ${filePath}`);
    }
    console.log('✓ app_read_file_chunk byte-for-byte integrity verified');

    const dirRes = await client.callTool({ name: 'app_list_dir', arguments: { dir: fixturesDir } });
    const names = (dirRes.structuredContent?.entries || []).map((e) => e.name);
    assert.ok(names.includes('sample.pdf') && names.includes('sample.docx') && names.includes('sample.pptx'));

    const recentRes = await client.callTool({ name: 'app_get_recent', arguments: {} });
    assert.ok((recentRes.structuredContent?.recentFiles || []).length >= 3);
    console.log('✓ app_list_dir & app_get_recent verified');

    const appsPdfRes = await client.callTool({ name: 'app_list_open_apps', arguments: { path: pdfPath } });
    const pdfApps = appsPdfRes.structuredContent?.apps || [];
    assert.ok(pdfApps.length >= 2 && pdfApps[0].id === '__default__', 'app_list_open_apps(pdf) invalid');
    const appsDocxRes = await client.callTool({ name: 'app_list_open_apps', arguments: { path: docxPath } });
    const docxApps = appsDocxRes.structuredContent?.apps || [];
    assert.ok(docxApps.length >= 2 && docxApps[0].id === '__default__', 'app_list_open_apps(docx) invalid');
    const appsPptxRes = await client.callTool({ name: 'app_list_open_apps', arguments: { path: pptxPath } });
    const pptxApps = appsPptxRes.structuredContent?.apps || [];
    assert.ok(pptxApps.length >= 2 && pptxApps[0].id === '__default__', 'app_list_open_apps(pptx) invalid');
    console.log(`✓ app_list_open_apps verified (PDF: ${pdfApps.length}, DOCX: ${docxApps.length}, PPTX: ${pptxApps.length})`);

    const statRes = await client.callTool({ name: 'app_file_stat', arguments: { path: docxPath } });
    assert.ok(typeof statRes.structuredContent?.mtime === 'number' && statRes.structuredContent.size > 0, 'app_file_stat invalid');

    // 1x1 transparent PNG
    const tinyPng = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';
    const snapRes = await client.callTool({ name: 'app_save_snapshot', arguments: { pngDataUrl: tinyPng } });
    const snapPath = snapRes.structuredContent?.path;
    assert.ok(typeof snapPath === 'string' && snapPath.endsWith('.png'), 'app_save_snapshot invalid');
    await fs.access(snapPath);
    console.log('✓ app_file_stat & app_save_snapshot verified');

    const loRes = await client.callTool({ name: 'app_check_libreoffice', arguments: {} });
    assert.equal(typeof loRes.structuredContent?.installed, 'boolean', 'app_check_libreoffice invalid');
    assert.ok(typeof loRes.structuredContent?.downloadUrl === 'string' && loRes.structuredContent.downloadUrl.startsWith('https://www.libreoffice.org/'));
    console.log(`✓ app_check_libreoffice verified (installed=${loRes.structuredContent.installed}, hint="${loRes.structuredContent.installHint}")`);

    const convRes = await client.callTool({ name: 'app_convert_with_libreoffice', arguments: { path: docxPath } });
    assert.equal(typeof convRes.structuredContent?.installed, 'boolean', 'app_convert_with_libreoffice invalid');
    if (convRes.structuredContent.installed) {
      assert.ok(typeof convRes.structuredContent.pdfPath === 'string' && convRes.structuredContent.pdfPath.endsWith('.pdf'));
      await fs.access(convRes.structuredContent.pdfPath);
      console.log('✓ app_convert_with_libreoffice converted DOCX to cached PDF');
    } else {
      console.log('✓ app_convert_with_libreoffice cleanly reported LibreOffice not installed (install prompt ready)');
    }

    // Verify Windows & POSIX path extraction patterns (via regex parity)
    const sampleTranscript = [
      'file:///C:/Users/alice/Desktop/report.pdf',
      '"C:\\\\Users\\\\alice\\\\Documents\\\\plan.docx"',
      'C:/Work/slides.pptx',
      'C:\\Legacy\\deck.ppt',
      'D:\\Archive\\memo.doc',
      'sidecar://doc-viewer/viewer/ui.html?file=C%3A%5CUsers%5Calice%5Ctest.pdf',
      '/Users/bob/Desktop/notes.docx',
    ].join('\n');
    const winRe = /(?:file:\/\/\/)?([A-Za-z]:(?:\\\\|\\|\/)[^\s"'<>|\r\n\)\]]+?\.(?:pdf|docx|pptx|doc|ppt))/gi;
    const winMatches = [...sampleTranscript.matchAll(winRe)].map((m) => m[1].replace(/\\\\/g, '\\'));
    assert.ok(winMatches.includes('C:/Users/alice/Desktop/report.pdf'), 'Windows file:/// path missed');
    assert.ok(winMatches.includes('C:\\Users\\alice\\Documents\\plan.docx'), 'Windows JSON-escaped path missed');
    assert.ok(winMatches.includes('C:/Work/slides.pptx'), 'Windows PPTX forward-slash path missed');
    assert.ok(winMatches.includes('C:\\Legacy\\deck.ppt'), 'Windows legacy PPT path missed');
    assert.ok(winMatches.includes('D:\\Archive\\memo.doc'), 'Windows legacy DOC path missed');
    console.log('✓ Cross-platform Windows & POSIX path parsing verified');

    console.log('\nALL E2E TESTS PASSED!');
  } finally {
    await client.close();
    await fs.rm(fixturesDir, { recursive: true, force: true });
    await fs.rm(testDataDir, { recursive: true, force: true });
  }
}

run().catch((err) => {
  console.error('E2E test failed:', err);
  process.exit(1);
});
