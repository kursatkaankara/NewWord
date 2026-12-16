/** Shared OOXML helpers: relationships, content types, property parsing. */
import { XEl, attr, child, elements, parseXml, onOff } from '../../util/xml';
import { fromUtf8 } from '../../util/bytes';
import { RunProps, ParaProps } from '../../model/styles';
import { SectionProps, defaultSection } from '../../model/document';

export type ZipFiles = Record<string, Uint8Array>;

export const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
};

export const REL = {
  officeDocument: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  styles: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
  numbering: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
  settings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
  theme: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
  image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
  hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
  header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
  footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
  footnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
  endnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
  coreProps: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  extProps: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
  customProps: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties',
  vbaProject: 'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
  wordVbaData: 'http://schemas.microsoft.com/office/2006/relationships/wordVbaData',
  attachedTemplate: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate',
  fontTable: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable',
  webSettings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings',
};

export interface Rel { id: string; type: string; target: string; external: boolean }

export function resolvePath(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/');
  parts.pop();
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

export function relsPathFor(part: string): string {
  const i = part.lastIndexOf('/');
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}

export function readRels(files: ZipFiles, part: string): Map<string, Rel> {
  const map = new Map<string, Rel>();
  const relsPath = part === '' ? '_rels/.rels' : relsPathFor(part);
  const f = getFile(files, relsPath);
  if (!f) return map;
  const doc = parseXml(fromUtf8(f));
  for (const r of elements(doc.documentElement, 'Relationship')) {
    const external = r.getAttribute('TargetMode') === 'External';
    const target = r.getAttribute('Target') || '';
    map.set(r.getAttribute('Id') || '', {
      id: r.getAttribute('Id') || '',
      type: r.getAttribute('Type') || '',
      target: external ? target : resolvePath(part === '' ? '' : part, target),
      external,
    });
  }
  return map;
}

/** Case-insensitive file lookup (some producers vary the casing). */
export function getFile(files: ZipFiles, path: string): Uint8Array | undefined {
  if (files[path]) return files[path];
  const lower = path.toLowerCase();
  for (const k of Object.keys(files)) if (k.toLowerCase() === lower) return files[k];
  return undefined;
}

export function readXmlPart(files: ZipFiles, path: string): Document | null {
  const f = getFile(files, path);
  return f ? parseXml(fromUtf8(f)) : null;
}

export interface ThemeFonts { major: string; minor: string; colors: Record<string, string> }

export function parseTheme(doc: Document | null): ThemeFonts {
  const t: ThemeFonts = { major: 'Calibri Light', minor: 'Calibri', colors: {} };
  if (!doc) return t;
  const walk = (n: Node, fn: (e: XEl) => void) => {
    for (let c = n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) { fn(c as XEl); walk(c, fn); }
  };
  walk(doc, (e) => {
    const ln = (e as any).localName;
    if (ln === 'majorFont') { const l = child(e, 'latin'); if (l) t.major = l.getAttribute('typeface') || t.major; }
    if (ln === 'minorFont') { const l = child(e, 'latin'); if (l) t.minor = l.getAttribute('typeface') || t.minor; }
    if (ln === 'clrScheme') {
      for (const c of elements(e)) {
        const v = child(c, 'srgbClr')?.getAttribute('val') || child(c, 'sysClr')?.getAttribute('lastClr');
        if (v) t.colors[(c as any).localName] = v;
      }
    }
  });
  return t;
}

const intAttr = (el: XEl | null, name: string): number | undefined => {
  const v = attr(el, name);
  if (v === null || v === undefined || v === '') return undefined;
  const n = parseInt(v, 10);
  return isNaN(n) ? undefined : n;
};

export function parseRunProps(rPr: XEl | null, theme?: ThemeFonts): RunProps {
  const r: RunProps = {};
  if (!rPr) return r;
  for (const e of elements(rPr)) {
    switch ((e as any).localName) {
      case 'b': r.bold = onOff(e); break;
      case 'i': r.italic = onOff(e); break;
      case 'strike': r.strike = onOff(e); break;
      case 'dstrike': r.dstrike = onOff(e); break;
      case 'caps': r.caps = onOff(e); break;
      case 'smallCaps': r.smallCaps = onOff(e); break;
      case 'vanish': r.hidden = onOff(e); break;
      case 'u': {
        const v = attr(e, 'w:val') || 'single';
        r.underline = v;
        break;
      }
      case 'vertAlign': {
        const v = attr(e, 'w:val');
        if (v === 'superscript' || v === 'subscript' || v === 'baseline') r.vertAlign = v;
        break;
      }
      case 'rFonts': {
        let f = attr(e, 'w:ascii') || attr(e, 'w:hAnsi');
        const th = attr(e, 'w:asciiTheme') || attr(e, 'w:hAnsiTheme');
        if (!f && th && theme) f = th.startsWith('major') ? theme.major : theme.minor;
        if (f) r.font = f;
        break;
      }
      case 'font': { // Word 2003 XML auxiliary wx:font
        const f = attr(e, 'wx:val');
        if (f && !r.font) r.font = f;
        break;
      }
      case 'sz': { const n = intAttr(e, 'w:val'); if (n) r.size = n / 2; break; }
      case 'color': {
        const v = attr(e, 'w:val');
        const th = attr(e, 'w:themeColor');
        if (v && /^[0-9a-fA-F]{6}$/.test(v)) r.color = v.toUpperCase();
        else if (v === 'auto') r.color = 'auto';
        else if (th && theme?.colors[th]) r.color = theme.colors[th];
        break;
      }
      case 'highlight': { const v = attr(e, 'w:val'); if (v) r.highlight = v; break; }
      case 'shd': {
        const fill = attr(e, 'w:fill');
        if (fill && /^[0-9a-fA-F]{6}$/.test(fill) && fill.toLowerCase() !== 'ffffff') r.shade = fill.toUpperCase();
        break;
      }
      case 'spacing': { const n = intAttr(e, 'w:val'); if (n) r.spacing = n; break; }
    }
  }
  return r;
}

export function parseParaProps(pPr: XEl | null): ParaProps {
  const p: ParaProps = {};
  if (!pPr) return p;
  for (const e of elements(pPr)) {
    switch ((e as any).localName) {
      case 'jc': {
        const v = attr(e, 'w:val');
        p.align = v === 'center' ? 'center' : v === 'right' || v === 'end' ? 'right' : v === 'both' || v === 'distribute' || v === 'justify' ? 'justify' : 'left';
        break;
      }
      case 'ind': {
        const l = intAttr(e, 'w:left') ?? intAttr(e, 'w:start');
        const r = intAttr(e, 'w:right') ?? intAttr(e, 'w:end');
        const f = intAttr(e, 'w:firstLine');
        const h = intAttr(e, 'w:hanging');
        if (l !== undefined) p.indLeft = l;
        if (r !== undefined) p.indRight = r;
        if (h !== undefined) p.indFirst = -h;
        else if (f !== undefined) p.indFirst = f;
        break;
      }
      case 'spacing': {
        const b = intAttr(e, 'w:before'); const a = intAttr(e, 'w:after'); const line = intAttr(e, 'w:line');
        if (b !== undefined) p.spBefore = b;
        if (a !== undefined) p.spAfter = a;
        if (attr(e, 'w:beforeAutospacing') === '1') p.spBefore = 280;
        if (attr(e, 'w:afterAutospacing') === '1') p.spAfter = 280;
        if (line !== undefined) {
          p.line = line;
          const rule = attr(e, 'w:lineRule');
          p.lineRule = rule === 'exact' ? 'exact' : rule === 'atLeast' ? 'atLeast' : 'auto';
        }
        break;
      }
      case 'listPr': { // Word 2003 XML: w:ilfo is the list instance (mapped to numId)
        const ilfo = attr(child(e, 'ilfo'), 'w:val');
        const ilvl = intAttr(child(e, 'ilvl'), 'w:val');
        if (ilfo !== null) p.numId = ilfo;
        if (ilvl !== undefined) p.ilvl = ilvl;
        break;
      }
      case 'numPr': {
        const numId = attr(child(e, 'numId'), 'w:val');
        const ilvl = intAttr(child(e, 'ilvl'), 'w:val');
        if (numId !== null && numId !== undefined) p.numId = numId;
        if (ilvl !== undefined) p.ilvl = ilvl;
        break;
      }
      case 'keepNext': p.keepNext = onOff(e); break;
      case 'keepLines': p.keepLines = onOff(e); break;
      case 'pageBreakBefore': p.pageBreakBefore = onOff(e); break;
      case 'contextualSpacing': p.contextualSpacing = onOff(e); break;
      case 'outlineLvl': p.outlineLvl = intAttr(e, 'w:val'); break;
      case 'shd': {
        const fill = attr(e, 'w:fill');
        if (fill && /^[0-9a-fA-F]{6}$/.test(fill) && fill.toLowerCase() !== 'ffffff') p.shading = fill.toUpperCase();
        break;
      }
      case 'tabs': {
        p.tabs = elements(e, 'tab').map((t) => ({ val: attr(t, 'w:val'), pos: intAttr(t, 'w:pos'), leader: attr(t, 'w:leader') }));
        break;
      }
    }
  }
  return p;
}

export function parseSectPr(s: XEl | null): SectionProps & { headerRefs?: Record<string, string>; footerRefs?: Record<string, string> } {
  const sec: any = defaultSection('Letter');
  if (!s) return sec;
  const pgSz = child(s, 'pgSz');
  if (pgSz) {
    sec.pageWidth = intAttr(pgSz, 'w:w') ?? sec.pageWidth;
    sec.pageHeight = intAttr(pgSz, 'w:h') ?? sec.pageHeight;
    sec.orientation = attr(pgSz, 'w:orient') === 'landscape' ? 'landscape' : 'portrait';
  }
  const m = child(s, 'pgMar');
  if (m) {
    sec.marginTop = Math.abs(intAttr(m, 'w:top') ?? sec.marginTop);
    sec.marginBottom = Math.abs(intAttr(m, 'w:bottom') ?? sec.marginBottom);
    sec.marginLeft = intAttr(m, 'w:left') ?? intAttr(m, 'w:start') ?? sec.marginLeft;
    sec.marginRight = intAttr(m, 'w:right') ?? intAttr(m, 'w:end') ?? sec.marginRight;
    sec.header = intAttr(m, 'w:header') ?? sec.header;
    sec.footer = intAttr(m, 'w:footer') ?? sec.footer;
    sec.gutter = intAttr(m, 'w:gutter') ?? 0;
  }
  sec.titlePg = !!onOff(child(s, 'titlePg'));
  const cols = child(s, 'cols');
  sec.cols = intAttr(cols, 'w:num') || 1;
  sec.type = attr(child(s, 'type'), 'w:val') || 'nextPage';
  const pgNum = child(s, 'pgNumType');
  if (pgNum) sec.pgNumStart = intAttr(pgNum, 'w:start') ?? null;
  sec.headerRefs = {};
  sec.footerRefs = {};
  for (const h of elements(s, 'headerReference')) sec.headerRefs[attr(h, 'w:type') || 'default'] = attr(h, 'r:id');
  for (const f of elements(s, 'footerReference')) sec.footerRefs[attr(f, 'w:type') || 'default'] = attr(f, 'r:id');
  return sec;
}
