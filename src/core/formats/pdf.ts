/**
 * PDF import ("PDF reflow", like Word's PDF opening): text with fonts, sizes, colours,
 * bold/italic, paragraphs, alignment, indents, headings, bullet and numbered lists,
 * links, repeated headers/footers (page numbers become PAGE fields) and raster images.
 * Vector drawings and exact table layout are not reconstructed.
 */
import { zlibSync } from 'fflate';
import { WordDocument } from '../model/document';
import { DocBuilder, RunFmt } from './builder';
import { PasswordRequiredError } from './crypto';
import { dataUrl } from '../util/bytes';
import { schema } from '../model/schema';

// ---------------------------------------------------------------- pdf.js loading

let pdfjsPromise: Promise<any> | null = null;
/** Load pdf.js once; the worker runs on the same thread ("fake worker"). */
export function loadPdfJs(): Promise<any> {
  if (!pdfjsPromise) {
    pdfjsPromise = (async () => {
      const g = globalThis as any;
      if (!g.pdfjsWorker) g.pdfjsWorker = await import('pdfjs-dist/legacy/build/pdf.worker.mjs');
      return await import('pdfjs-dist/legacy/build/pdf.mjs');
    })();
  }
  return pdfjsPromise;
}

export function isPdf(bytes: Uint8Array): boolean {
  // %PDF may follow some junk bytes (allowed within the first 1 KB)
  const n = Math.min(bytes.length - 4, 1024);
  for (let i = 0; i < n; i++) if (bytes[i] === 0x25 && bytes[i + 1] === 0x50 && bytes[i + 2] === 0x44 && bytes[i + 3] === 0x46) return true;
  return false;
}

// ---------------------------------------------------------------- PNG encoding

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
  return t;
})();
function crc32(b: Uint8Array, s = 0, e = b.length): number {
  let c = 0xffffffff;
  for (let i = s; i < e; i++) c = CRC_TABLE[(c ^ b[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/** Encode raw pixels (1 = gray 1bpp packed, 2 = RGB, 3 = RGBA) as PNG. */
export function encodePng(width: number, height: number, data: Uint8Array | Uint8ClampedArray, kind: number): Uint8Array {
  const ch = kind === 3 ? 4 : 3;
  const raw = new Uint8Array((width * ch + 1) * height);
  let o = 0;
  if (kind === 1) {
    const rowBytes = (width + 7) >> 3;
    for (let y = 0; y < height; y++) {
      raw[o++] = 0;
      for (let x = 0; x < width; x++) {
        const v = data[y * rowBytes + (x >> 3)] & (0x80 >> (x & 7)) ? 255 : 0;
        raw[o++] = v; raw[o++] = v; raw[o++] = v;
      }
    }
  } else {
    const rowLen = width * ch;
    for (let y = 0; y < height; y++) {
      raw[o++] = 0;
      raw.set(data.subarray(y * rowLen, y * rowLen + rowLen), o);
      o += rowLen;
    }
  }
  const idat = zlibSync(raw, { level: 6 });
  const chunks: Uint8Array[] = [new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])];
  const chunk = (type: string, body: Uint8Array) => {
    const c = new Uint8Array(12 + body.length);
    const dv = new DataView(c.buffer);
    dv.setUint32(0, body.length);
    for (let i = 0; i < 4; i++) c[4 + i] = type.charCodeAt(i);
    c.set(body, 8);
    dv.setUint32(8 + body.length, crc32(c, 4, 8 + body.length));
    chunks.push(c);
  };
  const ihdr = new Uint8Array(13);
  const dv = new DataView(ihdr.buffer);
  dv.setUint32(0, width); dv.setUint32(4, height);
  ihdr[8] = 8; ihdr[9] = ch === 4 ? 6 : 2;
  chunk('IHDR', ihdr);
  chunk('IDAT', idat);
  chunk('IEND', new Uint8Array(0));
  let len = 0;
  for (const c of chunks) len += c.length;
  const out = new Uint8Array(len);
  let p = 0;
  for (const c of chunks) { out.set(c, p); p += c.length; }
  return out;
}

// ---------------------------------------------------------------- page analysis

interface Item {
  str: string; x: number; y: number; w: number; size: number;
  font: string; bold: boolean; italic: boolean; color: string; link: string | null;
}
interface Line { items: Item[]; y: number; x: number; end: number; size: number; text: string }
interface ListInfo { kind: 'bullet' | 'number'; level: number; start: number; skip: number; textX: number }
interface PImage { x: number; y: number; w: number; h: number; src: string }
interface PageData { width: number; height: number; lines: Line[]; images: PImage[] }

const BULLETS = /^[•●○■□▪◦‣⁃∙·–—*-]$/;

/** 'BAAAAA+TimesNewRomanPS-BoldItalicMT' → Times New Roman, bold, italic. */
export function parseFontName(raw: string | undefined, fallback: string): { family: string; bold: boolean; italic: boolean } {
  let name = (raw || '').replace(/^[A-Z]{6}\+/, '');
  if (!name) return { family: fallback === 'monospace' ? 'Courier New' : fallback === 'serif' ? 'Times New Roman' : 'Calibri', bold: false, italic: false };
  const bold = /bold|black|heavy|semibold|demi/i.test(name);
  const italic = /italic|oblique|inclined/i.test(name);
  let fam = name.split(/[-,]/)[0];
  fam = fam.replace(/(PSMT|PS|MT)$/, '');
  if (!/\s/.test(fam)) fam = fam.replace(/([a-z])([A-Z])/g, '$1 $2');
  return { family: fam.trim() || 'Calibri', bold, italic };
}

const median = (xs: number[]) => { if (!xs.length) return 0; const s = [...xs].sort((a, b) => a - b); return s[s.length >> 1]; };

function mul(m1: number[], m2: number[]): number[] {
  return [
    m1[0] * m2[0] + m1[2] * m2[1], m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3], m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4], m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];
}

function imageSrc(img: any): string | null {
  if (!img) return null;
  if (img.data && img.width && img.height) {
    const kind = img.kind || (img.data.length >= img.width * img.height * 4 ? 3 : img.data.length >= img.width * img.height * 3 ? 2 : 1);
    return dataUrl(encodePng(img.width, img.height, img.data, kind), 'image/png');
  }
  const bmp = img.bitmap;
  if (bmp && typeof document !== 'undefined') {
    const c = document.createElement('canvas');
    c.width = bmp.width; c.height = bmp.height;
    c.getContext('2d')!.drawImage(bmp, 0, 0);
    return c.toDataURL('image/png');
  }
  return null;
}

async function analysePage(pdfjs: any, page: any): Promise<PageData> {
  const vp = page.getViewport({ scale: 1 });
  const [tc, ops, annots] = await Promise.all([
    page.getTextContent({ disableNormalization: false }),
    page.getOperatorList(),
    page.getAnnotations().catch(() => []),
  ]);
  const OPS = pdfjs.OPS;
  // walk the operator list: fill colour of every shown glyph, and placed images
  const colorChars: { ch: string; color: string }[] = [];
  const images: PImage[] = [];
  let fill = '000000';
  let ctm = [1, 0, 0, 1, 0, 0];
  const stack: { ctm: number[]; fill: string }[] = [];
  const getObj = (id: string) => {
    try {
      if (id.startsWith('g_')) return page.commonObjs.has(id) ? page.commonObjs.get(id) : null;
      return page.objs.has(id) ? page.objs.get(id) : null;
    } catch { return null; }
  };
  const place = (img: any) => {
    const w = Math.hypot(ctm[0], ctm[1]), h = Math.hypot(ctm[2], ctm[3]);
    if (w < 8 || h < 8) return;
    const src = imageSrc(img);
    if (!src) return;
    const top = Math.max(ctm[5], ctm[5] + ctm[3]);
    images.push({ x: Math.min(ctm[4], ctm[4] + ctm[0]), y: top, w, h, src });
  };
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i], a = ops.argsArray[i];
    switch (fn) {
      case OPS.save: stack.push({ ctm, fill }); break;
      case OPS.restore: { const s = stack.pop(); if (s) { ctm = s.ctm; fill = s.fill; } break; }
      case OPS.transform: ctm = mul(ctm, a); break;
      case OPS.paintFormXObjectBegin: stack.push({ ctm, fill }); if (Array.isArray(a[0]) && a[0].length === 6) ctm = mul(ctm, a[0]); break;
      case OPS.paintFormXObjectEnd: { const s = stack.pop(); if (s) { ctm = s.ctm; fill = s.fill; } break; }
      case OPS.setFillRGBColor: if (typeof a[0] === 'string') fill = a[0].replace('#', ''); else if (a.length >= 3) fill = a.slice(0, 3).map((v: number) => Math.round(v).toString(16).padStart(2, '0')).join(''); break;
      case OPS.setFillGray: { const v = Math.round((a[0] ?? 0) * 255).toString(16).padStart(2, '0'); fill = v + v + v; break; }
      case OPS.showText: case OPS.showSpacedText: case OPS.nextLineShowText: case OPS.nextLineSetSpacingShowText: {
        const glyphs = a[a.length - 1];
        if (Array.isArray(glyphs)) for (const g of glyphs) {
          if (g && typeof g === 'object' && g.unicode) for (const ch of g.unicode as string) if (!/\s/.test(ch)) colorChars.push({ ch, color: fill });
        }
        break;
      }
      case OPS.paintImageXObject: case OPS.paintImageXObjectRepeat: place(getObj(a[0])); break;
      case OPS.paintInlineImageXObject: place(a[0]); break;
    }
  }
  // links
  const links: { rect: number[]; url: string }[] = [];
  for (const an of annots as any[]) if (an.subtype === 'Link' && an.url && an.rect) links.push({ rect: an.rect, url: an.url });

  const fonts = new Map<string, { family: string; bold: boolean; italic: boolean }>();
  const fontOf = (id: string) => {
    let f = fonts.get(id);
    if (!f) {
      let raw: string | undefined;
      try { raw = page.commonObjs.has(id) ? page.commonObjs.get(id)?.name : undefined; } catch { /* not loaded */ }
      f = parseFontName(raw, tc.styles?.[id]?.fontFamily || 'sans-serif');
      fonts.set(id, f);
    }
    return f;
  };
  const items: Item[] = [];
  let ci = 0;
  for (const it of tc.items as any[]) {
    if (typeof it.str !== 'string' || !it.transform) continue;
    const t = it.transform;
    const size = Math.hypot(t[2], t[3]) || Math.hypot(t[0], t[1]);
    // colour: match visible characters against the glyph stream
    let color = '000000';
    const visible = it.str.replace(/\s/g, '');
    if (visible) {
      const first = visible[0];
      let k = ci;
      while (k < colorChars.length && colorChars[k].ch !== first && k - ci < 40) k++;
      if (k < colorChars.length && colorChars[k].ch === first) { color = colorChars[k].color; ci = k + visible.length; }
    }
    if (!it.str) continue;
    const f = fontOf(it.fontName);
    const x = t[4], y = t[5];
    let link: string | null = null;
    for (const l of links) if (x + 1 >= l.rect[0] && x + 1 <= l.rect[2] && y + size * 0.3 >= l.rect[1] && y + size * 0.3 <= l.rect[3]) { link = l.url; break; }
    items.push({ str: it.str, x, y, w: it.width, size: Math.round(size * 2) / 2, font: f.family, bold: f.bold, italic: f.italic, color, link });
  }
  // lines: group by baseline
  items.sort((a, b) => b.y - a.y || a.x - b.x);
  const lines: Line[] = [];
  for (const it of items) {
    let line: Line | undefined;
    for (let j = lines.length - 1; j >= Math.max(0, lines.length - 3); j--) {
      const l = lines[j];
      if (Math.abs(l.y - it.y) <= Math.max(l.size, it.size) * 0.4) { line = l; break; }
    }
    if (!line) { line = { items: [], y: it.y, x: 0, end: 0, size: it.size, text: '' }; lines.push(line); }
    line.items.push(it);
    if (it.str.trim() && it.size > line.size) { line.size = it.size; line.y = it.y; }
  }
  for (const l of lines) {
    l.items.sort((a, b) => a.x - b.x);
    // drop leading whitespace-only items
    while (l.items.length && !l.items[0].str.trim()) l.items.shift();
    while (l.items.length && !l.items[l.items.length - 1].str.trim()) l.items.pop();
    if (!l.items.length) continue;
    l.x = l.items[0].x;
    l.end = Math.max(...l.items.map((i) => i.x + i.w));
    l.text = l.items.map((i) => i.str).join('');
  }
  return { width: vp.width, height: vp.height, lines: lines.filter((l) => l.items.length), images };
}

// ---------------------------------------------------------------- document building

const normRepeat = (s: string) => s.replace(/\d+/g, '#').replace(/\s+/g, ' ').trim();

export interface PdfReadOptions { password?: string }

export async function readPdf(bytes: Uint8Array, opts: PdfReadOptions = {}): Promise<WordDocument> {
  const pdfjs = await loadPdfJs();
  let pdf: any, task: any;
  try {
    task = pdfjs.getDocument({
      data: bytes.slice(), password: opts.password, disableFontFace: true, isEvalSupported: false,
      fontExtraProperties: true, isOffscreenCanvasSupported: false, isImageDecoderSupported: false, useSystemFonts: false, verbosity: 0,
    });
    pdf = await task.promise;
  } catch (e: any) {
    if (e?.name === 'PasswordException') throw new PasswordRequiredError(e.code === 2);
    throw e;
  }
  const pages: PageData[] = [];
  for (let n = 1; n <= pdf.numPages; n++) {
    const page = await pdf.getPage(n);
    pages.push(await analysePage(pdfjs, page));
    page.cleanup();
  }
  let info: any = {};
  try { info = (await pdf.getMetadata())?.info || {}; } catch { /* no metadata */ }
  await task.destroy?.();
  return buildDocument(pages, info);
}

function buildDocument(pages: PageData[], info: any): WordDocument {
  const wd = new WordDocument();
  wd.sourceFormat = 'pdf';
  if (info.Title) wd.props.title = String(info.Title);
  if (info.Author) wd.props.creator = String(info.Author);
  if (info.Subject) wd.props.subject = String(info.Subject);
  if (info.Keywords) wd.props.keywords = String(info.Keywords);
  const b = new DocBuilder();
  if (!pages.length) { b.endPara(); wd.doc = b.finish(); return wd; }

  // page geometry and margins from the text extent
  const p0 = pages[0];
  const allLines = pages.flatMap((p) => p.lines);
  const sizes = new Map<number, number>();
  for (const l of allLines) for (const it of l.items) sizes.set(it.size, (sizes.get(it.size) || 0) + it.str.length);
  const bodySize = [...sizes.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] || 11;

  // repeated headers / footers
  const headerTexts = new Set<string>(), footerTexts = new Set<string>();
  const isHeaderZone = (p: PageData, l: Line) => l.y > p.height * 0.9;
  const isFooterZone = (p: PageData, l: Line) => l.y < p.height * 0.1;
  if (pages.length > 1) {
    const count = (pick: (p: PageData) => Line[]) => {
      const m = new Map<string, number>();
      for (const p of pages) for (const t of new Set(pick(p).map((l) => normRepeat(l.text)))) m.set(t, (m.get(t) || 0) + 1);
      return m;
    };
    const hc = count((p) => p.lines.filter((l) => isHeaderZone(p, l)));
    const fc = count((p) => p.lines.filter((l) => isFooterZone(p, l)));
    const need = Math.max(2, Math.ceil(pages.length * 0.6));
    for (const [t, c] of hc) if (c >= need && t) headerTexts.add(t);
    for (const [t, c] of fc) if (c >= need && t) footerTexts.add(t);
  } else {
    // single page: an isolated line near the top/bottom edge
    const ls = p0.lines;
    if (ls.length > 2 && isHeaderZone(p0, ls[0]) && ls[0].y - ls[1].y > ls[0].size * 3) headerTexts.add(normRepeat(ls[0].text));
    const last = ls[ls.length - 1];
    if (ls.length > 2 && isFooterZone(p0, last) && ls[ls.length - 2].y - last.y > last.size * 3) footerTexts.add(normRepeat(last.text));
  }
  let headerLines: Line[] | null = null, footerLines: Line[] | null = null;
  let headerPage = 0, footerPage = 0;
  const body: { page: number; lines: Line[]; images: PImage[] }[] = pages.map((p, pi) => {
    const keep: Line[] = [];
    const hdr: Line[] = [], ftr: Line[] = [];
    for (const l of p.lines) {
      const t = normRepeat(l.text);
      if (isHeaderZone(p, l) && headerTexts.has(t)) hdr.push(l);
      else if (isFooterZone(p, l) && footerTexts.has(t)) ftr.push(l);
      else keep.push(l);
    }
    if (hdr.length && !headerLines) { headerLines = hdr; headerPage = pi + 1; }
    if (ftr.length && !footerLines) { footerLines = ftr; footerPage = pi + 1; }
    return { page: pi, lines: keep, images: p.images };
  });

  const bodyLeft = median(allLines.filter((l) => l.size <= bodySize * 1.05).map((l) => l.x)) || 72;
  const lefts = allLines.map((l) => l.x);
  const leftMargin = Math.max(18, Math.min(bodyLeft, ...lefts.filter((x) => x > 0)));
  const rightEdge = (() => {
    // most documents have symmetric margins; trust long lines only when several end at the same x
    const symmetric = p0.width - leftMargin;
    const ends = allLines.filter((l) => l.items.length > 3 || l.end - l.x > (symmetric - leftMargin) * 0.6).map((l) => l.end).sort((a, b) => b - a);
    if (!ends.length) return symmetric;
    const p90 = ends[Math.min(ends.length - 1, Math.floor(ends.length * 0.1))];
    const cluster = ends.filter((e) => Math.abs(e - p90) < 3).length;
    if (p90 > symmetric + 2 || (cluster >= 3 && p90 > leftMargin + (symmetric - leftMargin) * 0.5)) return p90;
    return symmetric;
  })();
  const ys = pages.flatMap((p) => p.lines.map((l) => l.y));
  const topY = Math.max(...body.flatMap((p) => p.lines.map((l) => l.y + l.size)), 0);
  const botY = Math.min(...body.flatMap((p) => p.lines.map((l) => l.y)), p0.height);
  const tw = (pt: number) => Math.round(pt * 20);
  wd.section = {
    ...wd.section,
    pageWidth: tw(p0.width), pageHeight: tw(p0.height),
    orientation: p0.width > p0.height ? 'landscape' : 'portrait',
    marginLeft: tw(leftMargin), marginRight: tw(Math.max(18, p0.width - rightEdge)),
    marginTop: ys.length ? tw(Math.max(18, Math.min(p0.height - topY, 144))) : 1440,
    marginBottom: ys.length ? tw(Math.max(18, Math.min(botY, p0.height - topY, 144))) : 1440,
  };
  wd.section.header = Math.min(708, Math.round(wd.section.marginTop / 2));
  wd.section.footer = Math.min(708, Math.round(wd.section.marginBottom / 2));
  wd.styles.docDefaults.pPr = { ...wd.styles.docDefaults.pPr, spAfter: 0, line: 240, lineRule: 'auto' };

  const fmtOf = (it: Item): RunFmt => {
    const f: RunFmt = { font: it.font, size: it.size };
    if (it.bold) f.bold = true;
    if (it.italic) f.italic = true;
    if (it.color && it.color !== '000000') f.color = it.color.toUpperCase();
    if (it.link) { f.link = { href: it.link }; f.cstyle = 'Hyperlink'; }
    return f;
  };
  /** Emit the runs of one line (items joined with spaces/tabs). */
  const emitLine = (b: DocBuilder, l: Line, startAt = 0, pageNo = 0) => {
    let prev: Item | null = null;
    let pendingSpace = '' as '' | ' ' | '\t';
    for (let i = startAt; i < l.items.length; i++) {
      const it = l.items[i];
      if (!it.str.trim()) {
        // pdf.js reports the space between words (and column gaps) as whitespace items
        if (prev) pendingSpace = it.w > it.size * 2.5 || pendingSpace === '\t' ? '\t' : ' ';
        continue;
      }
      const f = fmtOf(it);
      if (Math.abs(it.y - l.y) > l.size * 0.15 && it.size < l.size * 0.9) f.vertAlign = it.y > l.y ? 'superscript' : 'subscript';
      if (prev) {
        const gap = it.x - (prev.x + prev.w);
        const sp = /\s$/.test(prev.str) || /^\s/.test(it.str);
        if (!sp && (pendingSpace === '\t' || gap > it.size * 2.5)) b.text('\t', fmtOf(prev));
        else if (!sp && (pendingSpace || gap > it.size * 0.15)) b.text(' ', fmtOf(prev));
      }
      pendingSpace = '';
      const s = it.str;
      if (pageNo && /^\d+$/.test(s.trim()) && +s.trim() === pageNo) { b.field('PAGE', s.trim(), f); prev = it; continue; }
      b.text(s.replace(/\s+/g, ' '), f);
      prev = it;
    }
  };
  /** Split a line into column segments at wide gaps. */
  const segmentsOf = (l: Line): Line[] => {
    const segs: Item[][] = [[]];
    let prev: Item | null = null;
    for (const it of l.items) {
      const blank = !it.str.trim();
      const gap = prev ? it.x - (prev.x + prev.w) : 0;
      if ((blank && it.w > it.size * 1.8) || (!blank && prev && gap > it.size * 1.8)) { if (segs[segs.length - 1].length) segs.push([]); if (blank) { prev = it; continue; } }
      if (!blank || segs[segs.length - 1].length) segs[segs.length - 1].push(it);
      prev = it;
    }
    return segs.map((items) => {
      while (items.length && !items[items.length - 1].str.trim()) items.pop();
      return items;
    }).filter((items) => items.length).map((items) => ({
      items, y: l.y, size: l.size, x: items[0].x, end: Math.max(...items.map((i) => i.x + i.w)), text: items.map((i) => i.str).join(''),
    }));
  };
  // header / footer stories
  const story = (ls: Line[] | null, pageNo: number) => {
    if (!ls) return null;
    const hb = new DocBuilder();
    for (const l of ls) {
      emitLine(hb, l, 0, pageNo);
      const mid = (l.x + l.end) / 2;
      const align = Math.abs(mid - p0.width / 2) < 20 && l.x > leftMargin + 30 ? 'center' : l.x > p0.width / 2 ? 'right' : null;
      hb.endPara({ align: align as any, spAfter: 0 });
    }
    return hb.finish();
  };
  const hs = story(headerLines, headerPage), fs = story(footerLines, footerPage);
  if (hs) wd.headers.default = hs;
  if (fs) wd.footers.default = fs;

  // list instances
  let bulletList: string | null = null;
  let numberList: string | null = null;
  let lastListKind: 'bullet' | 'number' | null = null;
  const bulletLevels: number[] = [];
  const levelFor = (x: number) => {
    let i = bulletLevels.findIndex((v) => Math.abs(v - x) < 6);
    if (i < 0) { bulletLevels.push(x); bulletLevels.sort((a, b) => a - b); i = bulletLevels.findIndex((v) => Math.abs(v - x) < 6); }
    return Math.min(i, 8);
  };

  let prevPageEnd: number | null = null;
  let prevPageHeight = 0;
  let pageBreak = false;
  let para: Line[] = [];
  let listInfo = null as ListInfo | null;
  let spBefore = 0;

  const flush = () => {
    if (!para.length) return;
    const first = para[0];
    const rest = para.slice(1);
    const attrs: any = { spBefore: Math.max(0, Math.round(spBefore * 20)), spAfter: 0 };
    if (pageBreak) { attrs.pageBreakBefore = true; pageBreak = false; }
    const runs = para.flatMap((l) => l.items);
    const textLen = runs.reduce((n, i) => n + i.str.length, 0);
    const maxSize = Math.max(...runs.map((i) => i.size));
    const allBold = runs.every((i) => i.bold || !i.str.trim());
    // line spacing from the distance between lines
    if (para.length > 1) {
      const gaps = para.slice(1).map((l, i) => para[i].y - l.y);
      const ratio = median(gaps) / (maxSize * 1.15);
      if (ratio > 1.2) { attrs.line = Math.round(Math.min(3, ratio) * 240); attrs.lineRule = 'auto'; }
    }
    if (listInfo) {
      const id = listInfo.kind === 'bullet' ? (bulletList ??= wd.numbering.createList('bullet')) : (() => {
        if (!numberList || lastListKind !== 'number') numberList = wd.numbering.createList('number');
        if (listInfo!.start !== 1 && lastListKind !== 'number') numberList = wd.numbering.restart(numberList, listInfo!.level, listInfo!.start);
        return numberList;
      })();
      attrs.numId = id;
      attrs.ilvl = listInfo.level;
      const lvl = wd.numbering.level(id, listInfo.level);
      const textIndent = tw(listInfo.textX - leftMargin);
      if (lvl && Math.abs((lvl.indLeft ?? 0) - textIndent) > 60) { attrs.indLeft = Math.max(0, textIndent); attrs.indFirst = -Math.max(0, tw(listInfo.textX - first.x)); }
      lastListKind = listInfo.kind;
    } else {
      lastListKind = null;
      const minRest = rest.length ? Math.min(...rest.map((l) => l.x)) : first.x;
      const base = rest.length ? minRest : first.x;
      const single = para.length === 1;
      const mid = (first.x + first.end) / 2;
      const centre = (leftMargin + rightEdge) / 2;
      const fullLines = para.slice(0, -1).filter((l) => Math.abs(l.end - rightEdge) < 2).length;
      if (single && Math.abs(mid - centre) < 6 && first.x > leftMargin + 18) attrs.align = 'center';
      else if (single && Math.abs(first.end - rightEdge) < 3 && first.x > leftMargin + (rightEdge - leftMargin) * 0.4) attrs.align = 'right';
      else if (!single && para.every((l) => Math.abs((l.x + l.end) / 2 - centre) < 6) && first.x > leftMargin + 18) attrs.align = 'center';
      else {
        if (!single && fullLines >= 1 && fullLines === para.length - 1 && para.length > 2) attrs.align = 'justify';
        const ind = tw(base - leftMargin);
        if (ind > 40) attrs.indLeft = ind;
        const firstInd = tw(first.x - base);
        if (Math.abs(firstInd) > 40) attrs.indFirst = firstInd;
      }
      // headings: short, larger or bold-and-larger text
      if (textLen < 150 && para.length <= 3 && maxSize >= bodySize * 1.12 && (allBold || maxSize >= bodySize * 1.3)) {
        attrs.styleId = maxSize >= bodySize * 1.45 ? 'Heading1' : maxSize >= bodySize * 1.25 ? 'Heading2' : 'Heading3';
        attrs.keepNext = true;
      }
    }
    para.forEach((l, i) => {
      const startAt = i === 0 && listInfo ? listInfo.skip : 0;
      if (i > 0) {
        // join lines: hyphenated words are glued back
        const prevText = para[i - 1].text;
        if (/[A-Za-zÀ-ɏ]-$/.test(prevText) && /^[a-zà-ɏ]/.test(l.text)) removeTrailingHyphen(b);
        else if (!/\s$/.test(prevText)) b.text(' ', fmtOf(para[i - 1].items[para[i - 1].items.length - 1]));
      }
      emitLine(b, l, startAt);
    });
    b.endPara(attrs);
    para = [];
    listInfo = null;
  };

  for (const pg of body) {
    const lines = pg.lines;
    // merge images into the flow by their top edge
    type Block = { kind: 'line'; line: Line } | { kind: 'image'; img: PImage };
    const flow: Block[] = lines.map((line) => ({ kind: 'line' as const, line }));
    const pageArea = pages[pg.page].width * pages[pg.page].height;
    for (const img of pg.images) {
      // a full-page scan under OCR text adds nothing
      if (lines.length && img.w * img.h > pageArea * 0.7) continue;
      const at = flow.findIndex((bl) => bl.kind === 'line' && bl.line.y < img.y);
      flow.splice(at < 0 ? flow.length : at, 0, { kind: 'image', img });
    }
    let lastY: number | null = null, lastSize = bodySize;
    pageBreak = false;
    if (pg.page > 0) {
      // a page that ended well above its bottom margin was a deliberate break
      const firstY = lines.length ? lines[0].y : null;
      if (prevPageEnd != null && prevPageEnd > prevPageHeight * 0.3) pageBreak = true;
      if (firstY == null) pageBreak = true;
      // a paragraph carried over from the previous page ends unless this page continues it
      const head = flow[0];
      if (para.length && (pageBreak || head?.kind !== 'line' || Math.abs(head.line.size - para[para.length - 1].size) > 1.2)) flush();
    }
    /** Emit a run of aligned multi-column lines starting at flow[k] as a table; returns lines used. */
    const tryTable = (k: number): number => {
      const first = flow[k];
      if (first.kind !== 'line') return 0;
      const s0 = segmentsOf(first.line);
      if (s0.length < 2) return 0;
      const cols = s0.map((sg) => sg.x);
      const rows: Line[][] = [s0];
      let prevY = first.line.y;
      for (let j = k + 1; j < flow.length; j++) {
        const bl = flow[j];
        if (bl.kind !== 'line') break;
        if (prevY - bl.line.y > bl.line.size * 2.6) break;
        const sg = segmentsOf(bl.line);
        if (sg.length < 2 || !sg.every((x) => cols.some((c) => Math.abs(c - x.x) < 6))) break;
        rows.push(sg);
        prevY = bl.line.y;
      }
      if (rows.length < 2) return 0;
      flush();
      const maxEnd = Math.max(rightEdge, ...rows.flat().map((x) => x.end));
      const widths = cols.map((c, i) => tw((i + 1 < cols.length ? cols[i + 1] : maxEnd) - c));
      const ind = tw(cols[0] - leftMargin);
      b.startTable({ borders: true, indTw: Math.abs(ind) > 40 ? ind : null, widthTw: widths.reduce((a, w) => a + w, 0) });
      for (const r of rows) {
        b.startRow();
        cols.forEach((c, ci) => {
          b.startCell({ widthTw: widths[ci] });
          for (const sg of r) if (Math.abs(sg.x - c) < 6) emitLine(b, sg);
          b.endPara({ spAfter: 0 });
          b.endCell();
        });
        b.endRow();
      }
      b.endTable();
      lastY = rows[rows.length - 1][0].y;
      return rows.length;
    };

    for (let k = 0; k < flow.length; k++) {
      const used = tryTable(k);
      if (used) { k += used - 1; continue; }
      const bl = flow[k];
      if (bl.kind === 'image') {
        flush();
        const img = bl.img;
        const centred = Math.abs(img.x + img.w / 2 - (leftMargin + rightEdge) / 2) < 12;
        b.image(img.src, Math.round(img.w * 100) / 100, Math.round(img.h * 100) / 100, { contentType: 'image/png' });
        const attrs: any = { spAfter: 0 };
        if (pageBreak) { attrs.pageBreakBefore = true; pageBreak = false; }
        if (centred && img.x > leftMargin + 12) attrs.align = 'center';
        else if (img.x > leftMargin + 12) attrs.indLeft = tw(img.x - leftMargin);
        b.endPara(attrs);
        lastY = img.y - img.h;
        continue;
      }
      const l = bl.line;
      const gap = lastY == null ? 0 : lastY - l.y;
      const expected = Math.max(l.size, lastSize) * 1.25;
      // list markers
      let marker: ListInfo | null = null;
      const firstStr = l.items[0].str.trim();
      const second = l.items.find((it, i) => i > 0 && it.str.trim());
      const markerGap = second ? second.x - (l.items[0].x + l.items[0].w) : 0;
      const bulletMatch = BULLETS.test(firstStr) || /^[•●○■▪◦]\s/.test(l.items[0].str);
      if (second && (bulletMatch && (markerGap > l.size * 0.3 || /\s$/.test(l.items[0].str)) || (/^\d{1,3}[.)]$/.test(firstStr) && markerGap > l.size * 0.5))) {
        const isBullet = !/^\d/.test(firstStr);
        const skip = l.items.indexOf(second);
        marker = { kind: isBullet ? 'bullet' : 'number', level: levelFor(l.x), start: isBullet ? 1 : parseInt(firstStr, 10), skip, textX: second.x };
      } else if (/^[•●▪◦]\s+\S/.test(l.items[0].str)) {
        // bullet and text in one item
        marker = null;
      }
      let newPara = para.length === 0;
      if (!newPara) {
        const prev = para[para.length - 1];
        const prevFull = Math.abs(prev.end - rightEdge) < l.size * 2.5 || (listInfo && prev.end > rightEdge - l.size * 4);
        if (marker) newPara = true;
        else if (gap > expected * 1.3) newPara = true;
        else if (Math.abs(l.size - prev.size) > 1.2) newPara = true;
        else if (!prevFull) newPara = true;
        else if (listInfo ? Math.abs(l.x - listInfo.textX) > l.size : l.x > prev.x + l.size * 0.8 && para.length > 1) newPara = true;
        else if (!listInfo && para.length === 1 && l.x > prev.x + l.size * 0.8) newPara = true;
      }
      if (newPara) {
        flush();
        spBefore = lastY == null ? 0 : Math.max(0, gap - l.size * 1.2);
        if (pg.page > 0 && lastY == null) spBefore = 0;
        listInfo = marker;
      }
      para.push(l);
      lastY = l.y; lastSize = l.size;
    }
    // keep a paragraph open across the page break when its last line runs to the right edge
    const tail = para[para.length - 1];
    if (!tail || listInfo || Math.abs(tail.end - rightEdge) > tail.size * 2.5 || para[0].size > bodySize * 1.12) flush();
    prevPageEnd = lastY ?? pages[pg.page].height;
    prevPageHeight = pages[pg.page].height;
  }
  flush();
  wd.doc = b.finish();
  return wd;
}

/** Remove a soft hyphen left at the end of the current paragraph text (de-hyphenation). */
function removeTrailingHyphen(b: DocBuilder) {
  const bb = b as any;
  if (bb.pendingText && bb.pendingText.endsWith('-')) { bb.pendingText = bb.pendingText.slice(0, -1); return; }
  const last = bb.inl[bb.inl.length - 1];
  if (last && last.isText && last.text.endsWith('-')) {
    const t = last.text.slice(0, -1);
    if (t) bb.inl[bb.inl.length - 1] = schema.text(t, last.marks); else bb.inl.pop();
  }
}
