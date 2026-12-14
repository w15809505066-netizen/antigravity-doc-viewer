import JSZip from 'jszip';

const EMU_PER_PX = 9525; // 914400 EMU/inch ÷ 96 px/inch

interface ThemeColorMap {
  [key: string]: string;
}

interface PlaceholderBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

interface SlideRels {
  [rId: string]: { target: string; type: string };
}

function emuToPx(raw: string | null | undefined, fallback = 0): number {
  if (!raw) return fallback;
  const n = Number(raw);
  return Number.isFinite(n) ? n / EMU_PER_PX : fallback;
}

function localName(el: Element): string {
  return el.localName || el.nodeName.split(':').pop() || '';
}

function directChildren(parent: Element, name?: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.children.length; i++) {
    const ch = parent.children[i];
    if (!name || localName(ch) === name) out.push(ch);
  }
  return out;
}

function firstChild(parent: Element | null | undefined, name: string): Element | null {
  if (!parent) return null;
  for (let i = 0; i < parent.children.length; i++) {
    const ch = parent.children[i];
    if (localName(ch) === name) return ch;
  }
  return null;
}

function resolveZipPath(baseFile: string, relTarget: string): string {
  if (relTarget.startsWith('/')) return relTarget.slice(1);
  const baseParts = baseFile.split('/').slice(0, -1);
  for (const part of relTarget.split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') baseParts.pop();
    else baseParts.push(part);
  }
  return baseParts.join('/');
}

function parseXml(text: string): Document {
  return new DOMParser().parseFromString(text, 'application/xml');
}

async function readZipXml(zip: JSZip, zipPath: string): Promise<Document | null> {
  const entry = zip.file(zipPath);
  if (!entry) return null;
  const text = await entry.async('string');
  return parseXml(text);
}

async function readRels(zip: JSZip, partPath: string): Promise<SlideRels> {
  const parts = partPath.split('/');
  const fileName = parts.pop() || '';
  const relsPath = [...parts, '_rels', `${fileName}.rels`].join('/');
  const doc = await readZipXml(zip, relsPath);
  const map: SlideRels = {};
  if (!doc) return map;
  const rels = doc.getElementsByTagName('*');
  for (let i = 0; i < rels.length; i++) {
    const el = rels[i];
    if (localName(el) !== 'Relationship') continue;
    const id = el.getAttribute('Id');
    const target = el.getAttribute('Target');
    const type = el.getAttribute('Type') || '';
    if (id && target) {
      map[id] = { target, type };
    }
  }
  return map;
}

function applyLumTint(hex: string, lumMod?: number, lumOff?: number, alpha?: number): string {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return hex;
  let r = parseInt(clean.slice(0, 2), 16);
  let g = parseInt(clean.slice(2, 4), 16);
  let b = parseInt(clean.slice(4, 6), 16);
  if (typeof lumMod === 'number') {
    const f = lumMod / 100000;
    r = Math.round(r * f);
    g = Math.round(g * f);
    b = Math.round(b * f);
  }
  if (typeof lumOff === 'number') {
    const off = Math.round((lumOff / 100000) * 255);
    r += off;
    g += off;
    b += off;
  }
  r = Math.max(0, Math.min(255, r));
  g = Math.max(0, Math.min(255, g));
  b = Math.max(0, Math.min(255, b));
  if (typeof alpha === 'number' && alpha < 100000) {
    return `rgba(${r}, ${g}, ${b}, ${(alpha / 100000).toFixed(3)})`;
  }
  return `rgb(${r}, ${g}, ${b})`;
}

function resolveColorNode(colorParent: Element | null, theme: ThemeColorMap): string | null {
  if (!colorParent) return null;
  const srgb = firstChild(colorParent, 'srgbClr');
  const scheme = firstChild(colorParent, 'schemeClr');
  const node = srgb || scheme;
  if (!node) return null;

  let baseHex: string | null = null;
  if (srgb) {
    const val = srgb.getAttribute('val');
    if (val && /^[0-9a-fA-F]{6}$/.test(val)) baseHex = `#${val}`;
  } else if (scheme) {
    const val = scheme.getAttribute('val') || '';
    baseHex = theme[val] || null;
  }
  if (!baseHex) return null;

  const lumModEl = firstChild(node, 'lumMod');
  const lumOffEl = firstChild(node, 'lumOff');
  const alphaEl = firstChild(node, 'alpha');
  const lumMod = lumModEl ? Number(lumModEl.getAttribute('val')) : undefined;
  const lumOff = lumOffEl ? Number(lumOffEl.getAttribute('val')) : undefined;
  const alpha = alphaEl ? Number(alphaEl.getAttribute('val')) : undefined;
  return applyLumTint(baseHex, lumMod, lumOff, alpha);
}

function extractFillCss(container: Element | null, theme: ThemeColorMap): string | null {
  if (!container) return null;
  if (firstChild(container, 'noFill')) return 'transparent';
  const solid = firstChild(container, 'solidFill');
  if (solid) return resolveColorNode(solid, theme);

  const grad = firstChild(container, 'gradFill');
  if (grad) {
    const gsLst = firstChild(grad, 'gsLst');
    if (gsLst) {
      const stops: string[] = [];
      for (const gs of directChildren(gsLst, 'gs')) {
        const col = resolveColorNode(gs, theme);
        const pos = Number(gs.getAttribute('pos') || '0') / 1000;
        if (col) stops.push(`${col} ${pos.toFixed(1)}%`);
      }
      if (stops.length >= 2) {
        const lin = firstChild(grad, 'lin');
        const ang = lin ? Number(lin.getAttribute('ang') || '0') / 60000 : 90;
        return `linear-gradient(${Math.round(ang + 90)}deg, ${stops.join(', ')})`;
      }
    }
  }
  return null;
}

async function loadThemeColors(zip: JSZip): Promise<ThemeColorMap> {
  const defaults: ThemeColorMap = {
    dk1: '#111111',
    lt1: '#ffffff',
    dk2: '#1f2937',
    lt2: '#f3f4f6',
    tx1: '#111111',
    tx2: '#374151',
    bg1: '#ffffff',
    bg2: '#f3f4f6',
    accent1: '#2563eb',
    accent2: '#ea580c',
    accent3: '#6b7280',
    accent4: '#eab308',
    accent5: '#0284c7',
    accent6: '#16a34a',
    hlink: '#2563eb',
    folHlink: '#7c3aed',
  };

  const themeFile = Object.keys(zip.files).find((f) => /^ppt\/theme\/theme\d*\.xml$/i.test(f));
  if (!themeFile) return defaults;
  const doc = await readZipXml(zip, themeFile);
  if (!doc) return defaults;

  const all = doc.getElementsByTagName('*');
  let clrScheme: Element | null = null;
  for (let i = 0; i < all.length; i++) {
    if (localName(all[i]) === 'clrScheme') {
      clrScheme = all[i];
      break;
    }
  }
  if (!clrScheme) return defaults;

  for (const entry of directChildren(clrScheme)) {
    const key = localName(entry);
    const srgb = firstChild(entry, 'srgbClr');
    const sys = firstChild(entry, 'sysClr');
    const hex = srgb?.getAttribute('val') || sys?.getAttribute('lastClr');
    if (hex && /^[0-9a-fA-F]{6}$/.test(hex)) {
      defaults[key] = `#${hex}`;
    }
  }
  defaults.tx1 = defaults.dk1;
  defaults.tx2 = defaults.dk2;
  defaults.bg1 = defaults.lt1;
  defaults.bg2 = defaults.lt2;
  return defaults;
}

function readTransformBox(xfrm: Element | null): {
  x: number;
  y: number;
  w: number;
  h: number;
  rot: number;
} | null {
  if (!xfrm) return null;
  const off = firstChild(xfrm, 'off');
  const ext = firstChild(xfrm, 'ext');
  if (!off || !ext) return null;
  const rotRaw = xfrm.getAttribute('rot');
  const rot = rotRaw ? Number(rotRaw) / 60000 : 0;
  return {
    x: emuToPx(off.getAttribute('x')),
    y: emuToPx(off.getAttribute('y')),
    w: emuToPx(ext.getAttribute('cx')),
    h: emuToPx(ext.getAttribute('cy')),
    rot,
  };
}

function collectPlaceholderBoxes(doc: Document | null): Map<string, PlaceholderBox> {
  const map = new Map<string, PlaceholderBox>();
  if (!doc) return map;
  const all = doc.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const sp = all[i];
    if (localName(sp) !== 'sp') continue;
    const nvSpPr = firstChild(sp, 'nvSpPr');
    const nvPr = firstChild(nvSpPr, 'nvPr');
    const ph = firstChild(nvPr, 'ph');
    if (!ph) continue;
    const spPr = firstChild(sp, 'spPr');
    const box = readTransformBox(firstChild(spPr, 'xfrm'));
    if (!box || box.w <= 0 || box.h <= 0) continue;
    const type = ph.getAttribute('type') || 'body';
    const idx = ph.getAttribute('idx') || '';
    if (idx) map.set(`idx:${idx}`, box);
    if (!map.has(`type:${type}`)) map.set(`type:${type}`, box);
  }
  return map;
}

async function loadImageDataUrl(zip: JSZip, zipPath: string, cache: Map<string, string>): Promise<string | null> {
  if (cache.has(zipPath)) return cache.get(zipPath)!;
  const entry = zip.file(zipPath);
  if (!entry) return null;
  const ext = zipPath.split('.').pop()?.toLowerCase() || 'png';
  const mime =
    ext === 'jpg' || ext === 'jpeg'
      ? 'image/jpeg'
      : ext === 'gif'
        ? 'image/gif'
        : ext === 'svg'
          ? 'image/svg+xml'
          : ext === 'webp'
            ? 'image/webp'
            : ext === 'bmp'
              ? 'image/bmp'
              : 'image/png';
  const b64 = await entry.async('base64');
  const url = `data:${mime};base64,${b64}`;
  cache.set(zipPath, url);
  return url;
}

function renderTextBody(
  txBody: Element,
  theme: ThemeColorMap,
  defaultFontSizePx: number,
  slideNum: number,
  shapeName: string,
): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'pptx-txbody';
  wrap.dataset.slide = String(slideNum);
  wrap.dataset.shape = shapeName;

  const bodyPr = firstChild(txBody, 'bodyPr');
  if (bodyPr) {
    const anchor = bodyPr.getAttribute('anchor');
    if (anchor === 'ctr') wrap.style.justifyContent = 'center';
    else if (anchor === 'b') wrap.style.justifyContent = 'flex-end';
    const lIns = emuToPx(bodyPr.getAttribute('lIns'), 7);
    const rIns = emuToPx(bodyPr.getAttribute('rIns'), 7);
    const tIns = emuToPx(bodyPr.getAttribute('tIns'), 4);
    const bIns = emuToPx(bodyPr.getAttribute('bIns'), 4);
    wrap.style.padding = `${tIns}px ${rIns}px ${bIns}px ${lIns}px`;
  }

  let autoNumCounter = 1;
  for (const pEl of directChildren(txBody, 'p')) {
    const pDom = document.createElement('p');
    pDom.className = 'pptx-p';
    pDom.dataset.slide = String(slideNum);
    pDom.dataset.shape = shapeName;

    const pPr = firstChild(pEl, 'pPr');
    let bulletText = '';
    if (pPr) {
      const algn = pPr.getAttribute('algn');
      if (algn === 'ctr') pDom.style.textAlign = 'center';
      else if (algn === 'r') pDom.style.textAlign = 'right';
      else if (algn === 'just') pDom.style.textAlign = 'justify';

      const lvl = Number(pPr.getAttribute('lvl') || '0');
      if (lvl > 0) pDom.style.paddingLeft = `${lvl * 18}px`;

      const buNone = firstChild(pPr, 'buNone');
      if (!buNone) {
        const buChar = firstChild(pPr, 'buChar');
        const buAuto = firstChild(pPr, 'buAutoNum');
        if (buChar) {
          bulletText = `${buChar.getAttribute('char') || '•'} `;
        } else if (buAuto) {
          bulletText = `${autoNumCounter++}. `;
        }
      }
    }

    const runs = directChildren(pEl).filter((c) => {
      const n = localName(c);
      return n === 'r' || n === 'br' || n === 'fld';
    });

    if (bulletText && runs.length > 0) {
      const bSpan = document.createElement('span');
      bSpan.textContent = bulletText;
      pDom.appendChild(bSpan);
    }

    let hasText = false;
    for (const rEl of runs) {
      const tag = localName(rEl);
      if (tag === 'br') {
        pDom.appendChild(document.createElement('br'));
        continue;
      }
      const tEl = firstChild(rEl, 't');
      const txt = tEl?.textContent || '';
      if (!txt) continue;
      hasText = true;

      const span = document.createElement('span');
      span.textContent = txt;

      const rPr = firstChild(rEl, 'rPr') || firstChild(pPr, 'defRPr');
      let fontSizePx = defaultFontSizePx;
      if (rPr) {
        const szRaw = rPr.getAttribute('sz');
        if (szRaw) {
          const pt = Number(szRaw) / 100;
          if (pt > 0) fontSizePx = pt * (96 / 72);
        }
        if (rPr.getAttribute('b') === '1') span.style.fontWeight = '700';
        if (rPr.getAttribute('i') === '1') span.style.fontStyle = 'italic';
        const u = rPr.getAttribute('u');
        if (u && u !== 'none') span.style.textDecoration = 'underline';

        const col = extractFillCss(rPr, theme);
        if (col && col !== 'transparent') span.style.color = col;

        const latin = firstChild(rPr, 'latin');
        const ea = firstChild(rPr, 'ea');
        const typeface = ea?.getAttribute('typeface') || latin?.getAttribute('typeface');
        if (typeface && !typeface.startsWith('+')) {
          span.style.fontFamily = `"${typeface}", "PingFang SC", "Microsoft YaHei", sans-serif`;
        }
      }
      span.style.fontSize = `${Math.max(9, fontSizePx)}px`;
      pDom.appendChild(span);
    }

    if (!hasText) {
      pDom.innerHTML = '&nbsp;';
      pDom.style.fontSize = `${Math.max(10, defaultFontSizePx * 0.7)}px`;
    }
    wrap.appendChild(pDom);
  }
  return wrap;
}

function renderTable(
  tbl: Element,
  theme: ThemeColorMap,
  slideNum: number,
  shapeName: string,
): HTMLElement {
  const table = document.createElement('table');
  table.className = 'pptx-table';
  table.dataset.slide = String(slideNum);
  table.dataset.shape = shapeName;

  const tblGrid = firstChild(tbl, 'tblGrid');
  if (tblGrid) {
    const cols = directChildren(tblGrid, 'gridCol');
    const totalW = cols.reduce((acc, c) => acc + emuToPx(c.getAttribute('w'), 80), 0) || 1;
    const colgroup = document.createElement('colgroup');
    for (const c of cols) {
      const col = document.createElement('col');
      const w = emuToPx(c.getAttribute('w'), 80);
      col.style.width = `${((w / totalW) * 100).toFixed(2)}%`;
      colgroup.appendChild(col);
    }
    table.appendChild(colgroup);
  }

  const tbody = document.createElement('tbody');
  for (const trEl of directChildren(tbl, 'tr')) {
    const tr = document.createElement('tr');
    const h = emuToPx(trEl.getAttribute('h'));
    if (h > 0) tr.style.height = `${h}px`;

    for (const tcEl of directChildren(trEl, 'tc')) {
      if (tcEl.getAttribute('hMerge') === '1' || tcEl.getAttribute('vMerge') === '1') {
        continue;
      }
      const td = document.createElement('td');
      td.dataset.slide = String(slideNum);
      td.dataset.shape = shapeName;
      const gridSpan = Number(tcEl.getAttribute('gridSpan') || '1');
      const rowSpan = Number(tcEl.getAttribute('rowSpan') || '1');
      if (gridSpan > 1) td.colSpan = gridSpan;
      if (rowSpan > 1) td.rowSpan = rowSpan;

      const tcPr = firstChild(tcEl, 'tcPr');
      const fill = extractFillCss(tcPr, theme);
      if (fill && fill !== 'transparent') td.style.background = fill;

      const txBody = firstChild(tcEl, 'txBody');
      if (txBody) {
        td.appendChild(renderTextBody(txBody, theme, 15, slideNum, shapeName));
      }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  table.appendChild(tbody);
  return table;
}

async function renderShapeTree(
  spTree: Element,
  targetCanvas: HTMLElement,
  zip: JSZip,
  slidePath: string,
  rels: SlideRels,
  theme: ThemeColorMap,
  placeholders: Map<string, PlaceholderBox>,
  imageCache: Map<string, string>,
  slideNum: number,
  slideW: number,
  slideH: number,
): Promise<void> {
  for (const node of directChildren(spTree)) {
    const tag = localName(node);

    // Group shapes (recursive)
    if (tag === 'grpSp') {
      const grpSpPr = firstChild(node, 'grpSpPr');
      const xfrm = firstChild(grpSpPr, 'xfrm');
      const box = readTransformBox(xfrm);
      const chOff = firstChild(xfrm, 'chOff');
      const chExt = firstChild(xfrm, 'chExt');
      const grpEl = document.createElement('div');
      grpEl.className = 'pptx-group';
      if (box && chOff && chExt) {
        const chW = emuToPx(chExt.getAttribute('cx'), box.w) || box.w || 1;
        const chH = emuToPx(chExt.getAttribute('cy'), box.h) || box.h || 1;
        const chX = emuToPx(chOff.getAttribute('x'));
        const chY = emuToPx(chOff.getAttribute('y'));
        grpEl.style.left = `${box.x}px`;
        grpEl.style.top = `${box.y}px`;
        grpEl.style.width = `${chW}px`;
        grpEl.style.height = `${chH}px`;
        const sx = box.w / chW;
        const sy = box.h / chH;
        grpEl.style.transformOrigin = 'top left';
        grpEl.style.transform = `scale(${sx}, ${sy}) translate(${-chX}px, ${-chY}px)`;
      } else {
        grpEl.style.left = '0px';
        grpEl.style.top = '0px';
        grpEl.style.width = `${slideW}px`;
        grpEl.style.height = `${slideH}px`;
      }
      await renderShapeTree(
        node,
        grpEl,
        zip,
        slidePath,
        rels,
        theme,
        placeholders,
        imageCache,
        slideNum,
        slideW,
        slideH,
      );
      targetCanvas.appendChild(grpEl);
      continue;
    }

    // Picture (<p:pic>)
    if (tag === 'pic') {
      const spPr = firstChild(node, 'spPr');
      const box = readTransformBox(firstChild(spPr, 'xfrm'));
      const blipFill = firstChild(node, 'blipFill');
      const blip = firstChild(blipFill, 'blip');
      const rId =
        blip?.getAttribute('r:embed') ||
        blip?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
      if (!box || !rId || !rels[rId]) continue;
      const imgZipPath = resolveZipPath(slidePath, rels[rId].target);
      const dataUrl = await loadImageDataUrl(zip, imgZipPath, imageCache);
      if (!dataUrl) continue;

      const img = document.createElement('img');
      img.className = 'pptx-img';
      img.src = dataUrl;
      img.style.left = `${box.x}px`;
      img.style.top = `${box.y}px`;
      img.style.width = `${box.w}px`;
      img.style.height = `${box.h}px`;
      if (box.rot) img.style.transform = `rotate(${box.rot}deg)`;
      targetCanvas.appendChild(img);
      continue;
    }

    // Table / GraphicFrame (<p:graphicFrame>)
    if (tag === 'graphicFrame') {
      const nvPr = firstChild(node, 'nvGraphicFramePr');
      const cNvPr = firstChild(nvPr, 'cNvPr');
      const shapeName = cNvPr?.getAttribute('name') || '表格';
      const box = readTransformBox(firstChild(node, 'xfrm'));
      const graphic = firstChild(node, 'graphic');
      const graphicData = firstChild(graphic, 'graphicData');
      const tbl = firstChild(graphicData, 'tbl');
      if (!box || !tbl) continue;

      const frame = document.createElement('div');
      frame.className = 'pptx-shape';
      frame.style.left = `${box.x}px`;
      frame.style.top = `${box.y}px`;
      frame.style.width = `${box.w}px`;
      frame.style.minHeight = `${box.h}px`;
      frame.appendChild(renderTable(tbl, theme, slideNum, shapeName));
      targetCanvas.appendChild(frame);
      continue;
    }

    // Shape / TextBox (<p:sp>)
    if (tag === 'sp') {
      const nvSpPr = firstChild(node, 'nvSpPr');
      const cNvPr = firstChild(nvSpPr, 'cNvPr');
      const shapeName = cNvPr?.getAttribute('name') || '文本框';
      const nvPr = firstChild(nvSpPr, 'nvPr');
      const ph = firstChild(nvPr, 'ph');
      const phType = ph?.getAttribute('type') || '';
      const phIdx = ph?.getAttribute('idx') || '';

      const spPr = firstChild(node, 'spPr');
      let box = readTransformBox(firstChild(spPr, 'xfrm'));
      if ((!box || box.w <= 0 || box.h <= 0) && ph) {
        const inherited =
          (phIdx && placeholders.get(`idx:${phIdx}`)) ||
          (phType && placeholders.get(`type:${phType}`)) ||
          placeholders.get('type:body');
        if (inherited) {
          box = { ...inherited, rot: 0 };
        } else if (phType === 'ctrTitle' || phType === 'title') {
          box = { x: slideW * 0.08, y: slideH * 0.08, w: slideW * 0.84, h: slideH * 0.18, rot: 0 };
        } else if (phType === 'subTitle') {
          box = { x: slideW * 0.12, y: slideH * 0.45, w: slideW * 0.76, h: slideH * 0.2, rot: 0 };
        } else {
          box = { x: slideW * 0.08, y: slideH * 0.28, w: slideW * 0.84, h: slideH * 0.62, rot: 0 };
        }
      }
      if (!box || box.w <= 0 || box.h <= 0) continue;

      const shapeEl = document.createElement('div');
      shapeEl.className = 'pptx-shape';
      shapeEl.dataset.slide = String(slideNum);
      shapeEl.dataset.shape = shapeName;
      shapeEl.style.left = `${box.x}px`;
      shapeEl.style.top = `${box.y}px`;
      shapeEl.style.width = `${box.w}px`;
      shapeEl.style.minHeight = `${box.h}px`;
      if (box.rot) shapeEl.style.transform = `rotate(${box.rot}deg)`;

      const prstGeom = firstChild(spPr, 'prstGeom');
      const prst = prstGeom?.getAttribute('prst');
      if (prst === 'roundRect') shapeEl.style.borderRadius = '10px';
      else if (prst === 'ellipse') shapeEl.style.borderRadius = '50%';

      const fillCss = extractFillCss(spPr, theme);
      if (fillCss && fillCss !== 'transparent') {
        shapeEl.style.background = fillCss;
      }

      const ln = firstChild(spPr, 'ln');
      if (ln) {
        const lnColor = extractFillCss(ln, theme);
        if (lnColor && lnColor !== 'transparent') {
          const lnW = Math.max(1, emuToPx(ln.getAttribute('w'), 1));
          shapeEl.style.border = `${lnW}px solid ${lnColor}`;
        }
      }

      const txBody = firstChild(node, 'txBody');
      if (txBody) {
        const defaultSz =
          phType === 'ctrTitle'
            ? 44
            : phType === 'title'
              ? 32
              : phType === 'subTitle'
                ? 24
                : 18;
        shapeEl.appendChild(renderTextBody(txBody, theme, defaultSz, slideNum, shapeName));
      }

      targetCanvas.appendChild(shapeEl);
    }
  }
}

async function extractSpeakerNotes(zip: JSZip, slidePath: string, rels: SlideRels): Promise<string> {
  const noteRel = Object.values(rels).find((r) => r.type.includes('/notesSlide'));
  if (!noteRel) return '';
  const notesPath = resolveZipPath(slidePath, noteRel.target);
  const doc = await readZipXml(zip, notesPath);
  if (!doc) return '';
  const all = doc.getElementsByTagName('*');
  const lines: string[] = [];
  for (let i = 0; i < all.length; i++) {
    if (localName(all[i]) === 't' && all[i].textContent?.trim()) {
      lines.push(all[i].textContent.trim());
    }
  }
  return lines.join(' ').trim();
}

export async function renderPptx(
  bytes: Uint8Array,
  hostEl: HTMLElement,
): Promise<{ pageCount: number; slideWidth: number; slideHeight: number }> {
  const zip = await JSZip.loadAsync(bytes);
  const theme = await loadThemeColors(zip);
  const imageCache = new Map<string, string>();

  // 1. Determine slide dimensions and ordered slide paths
  let slideW = 960;
  let slideH = 540;
  const slidePaths: string[] = [];

  const presDoc = await readZipXml(zip, 'ppt/presentation.xml');
  const presRels = await readRels(zip, 'ppt/presentation.xml');

  if (presDoc) {
    const all = presDoc.getElementsByTagName('*');
    for (let i = 0; i < all.length; i++) {
      const el = all[i];
      const tag = localName(el);
      if (tag === 'sldSz') {
        const cx = emuToPx(el.getAttribute('cx'));
        const cy = emuToPx(el.getAttribute('cy'));
        if (cx > 100 && cy > 100) {
          slideW = Math.round(cx);
          slideH = Math.round(cy);
        }
      } else if (tag === 'sldId') {
        const rId =
          el.getAttribute('r:id') ||
          el.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
        if (rId && presRels[rId]) {
          slidePaths.push(resolveZipPath('ppt/presentation.xml', presRels[rId].target));
        }
      }
    }
  }

  // Fallback: enumerate ppt/slides/slideN.xml numerically
  if (!slidePaths.length) {
    const found = Object.keys(zip.files)
      .filter((f) => /^ppt\/slides\/slide\d+\.xml$/i.test(f))
      .sort((a, b) => {
        const na = Number(a.match(/slide(\d+)\.xml/i)?.[1] || '0');
        const nb = Number(b.match(/slide(\d+)\.xml/i)?.[1] || '0');
        return na - nb;
      });
    slidePaths.push(...found);
  }

  if (!slidePaths.length) {
    throw new Error('该 .pptx 文件中未找到可渲染的幻灯片');
  }

  hostEl.innerHTML = '';
  const wrapper = document.createElement('div');
  wrapper.className = 'pptx-wrapper';
  hostEl.appendChild(wrapper);

  for (let idx = 0; idx < slidePaths.length; idx++) {
    const slideNum = idx + 1;
    const slidePath = slidePaths[idx];
    const slideDoc = await readZipXml(zip, slidePath);
    if (!slideDoc) continue;
    const rels = await readRels(zip, slidePath);

    // Load layout placeholders & background fallback
    const layoutRel = Object.values(rels).find((r) => r.type.includes('/slideLayout'));
    const layoutPath = layoutRel ? resolveZipPath(slidePath, layoutRel.target) : null;
    const layoutDoc = layoutPath ? await readZipXml(zip, layoutPath) : null;
    const placeholders = collectPlaceholderBoxes(layoutDoc);

    const block = document.createElement('div');
    block.className = 'pptx-slide-block';

    const slideEl = document.createElement('section');
    slideEl.className = 'pptx-slide';
    slideEl.dataset.page = String(slideNum);
    slideEl.style.width = `${slideW}px`;
    slideEl.style.height = `${slideH}px`;
    slideEl.style.background = theme.bg1 || '#ffffff';
    slideEl.style.color = theme.tx1 || '#111111';

    const cSld = firstChild(slideDoc.documentElement, 'cSld');
    const bgEl = firstChild(cSld, 'bg') || (layoutDoc ? firstChild(firstChild(layoutDoc.documentElement, 'cSld'), 'bg') : null);
    if (bgEl) {
      const bgPr = firstChild(bgEl, 'bgPr');
      const bgCss = extractFillCss(bgPr, theme);
      if (bgCss && bgCss !== 'transparent') {
        slideEl.style.background = bgCss;
      } else {
        const blipFill = firstChild(bgPr, 'blipFill');
        const blip = firstChild(blipFill, 'blip');
        const rId =
          blip?.getAttribute('r:embed') ||
          blip?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
        if (rId && rels[rId]) {
          const bgImg = await loadImageDataUrl(zip, resolveZipPath(slidePath, rels[rId].target), imageCache);
          if (bgImg) {
            slideEl.style.backgroundImage = `url("${bgImg}")`;
            slideEl.style.backgroundSize = 'cover';
            slideEl.style.backgroundPosition = 'center';
          }
        }
      }
    }

    const spTree = firstChild(cSld, 'spTree');
    if (spTree) {
      await renderShapeTree(
        spTree,
        slideEl,
        zip,
        slidePath,
        rels,
        theme,
        placeholders,
        imageCache,
        slideNum,
        slideW,
        slideH,
      );
    }

    block.appendChild(slideEl);

    const notes = await extractSpeakerNotes(zip, slidePath, rels);
    if (notes) {
      const details = document.createElement('details');
      details.className = 'pptx-notes';
      details.style.width = `${slideW}px`;
      const summary = document.createElement('summary');
      summary.textContent = `🗒️ 第 ${slideNum} 页演讲者备注`;
      const body = document.createElement('div');
      body.className = 'pptx-notes-body';
      body.textContent = notes;
      details.appendChild(summary);
      details.appendChild(body);
      block.appendChild(details);
    }

    const pageLabel = document.createElement('div');
    pageLabel.className = 'pdf-page-num';
    pageLabel.textContent = `第 ${slideNum} / ${slidePaths.length} 页`;
    block.appendChild(pageLabel);

    wrapper.appendChild(block);
  }

  return { pageCount: slidePaths.length, slideWidth: slideW, slideHeight: slideH };
}
