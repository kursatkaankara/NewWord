/**
 * ProseMirror schema modelled after the WordprocessingML document model.
 *
 * Units: paragraph metrics are stored in twips (1/20 pt) like Word does;
 * font sizes in points; colors as 6-digit hex strings without '#'.
 * A null attribute means "inherit from the style" (no direct formatting).
 */
import { Schema, NodeSpec, MarkSpec, DOMOutputSpec, Node as PMNode, Mark } from 'prosemirror-model';
import { tableNodes } from 'prosemirror-tables';

export const twipToPt = (t: number) => t / 20;
export const ptToTwip = (p: number) => Math.round(p * 20);

const HIGHLIGHT_COLORS: Record<string, string> = {
  yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000',
  darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff',
};
export const highlightToCss = (name: string) => HIGHLIGHT_COLORS[name] || (/^[0-9a-f]{6}$/i.test(name) ? '#' + name : '#ffff00');
export const HIGHLIGHT_NAMES = Object.keys(HIGHLIGHT_COLORS);

export interface ParaAttrs {
  styleId: string | null;
  align: 'left' | 'center' | 'right' | 'justify' | null;
  indLeft: number | null;
  indRight: number | null;
  indFirst: number | null; // positive: first line indent, negative: hanging
  spBefore: number | null;
  spAfter: number | null;
  line: number | null;
  lineRule: 'auto' | 'exact' | 'atLeast' | null;
  numId: string | null;
  ilvl: number | null;
  keepNext: boolean | null;
  keepLines: boolean | null;
  pageBreakBefore: boolean | null;
  shading: string | null;
  sectPr: any | null; // section properties when this paragraph ends a section
  extra: any | null; // opaque properties kept for round-tripping
}

export const defaultParaAttrs: ParaAttrs = {
  styleId: null, align: null, indLeft: null, indRight: null, indFirst: null, spBefore: null, spAfter: null,
  line: null, lineRule: null, numId: null, ilvl: null, keepNext: null, keepLines: null, pageBreakBefore: null,
  shading: null, sectPr: null, extra: null,
};

function paraAttrSpec() {
  const a: Record<string, { default: any }> = {};
  for (const k of Object.keys(defaultParaAttrs)) a[k] = { default: (defaultParaAttrs as any)[k] };
  return a;
}

/** CSS for directly applied paragraph formatting. */
export function paraDirectCss(a: Partial<ParaAttrs>): string {
  const s: string[] = [];
  if (a.align) s.push(`text-align:${a.align}`);
  if (a.indLeft != null) s.push(`margin-left:${twipToPt(a.indLeft)}pt`);
  if (a.indRight != null) s.push(`margin-right:${twipToPt(a.indRight)}pt`);
  if (a.indFirst != null) s.push(`text-indent:${twipToPt(a.indFirst)}pt`);
  if (a.spBefore != null) s.push(`padding-top:${twipToPt(a.spBefore)}pt`);
  if (a.spAfter != null) s.push(`padding-bottom:${twipToPt(a.spAfter)}pt`);
  if (a.line != null) s.push(`line-height:${lineHeightCss(a.line, a.lineRule || 'auto')}`);
  if (a.shading) s.push(`background-color:#${a.shading}`);
  return s.join(';');
}

/** Word's "single" spacing is roughly 1.15 × the font size for common fonts. */
export const SINGLE_LINE_FACTOR = 1.17;
export function lineHeightCss(line: number, rule: string): string {
  if (rule === 'exact') return `${twipToPt(line)}pt`;
  if (rule === 'atLeast') return `max(${twipToPt(line)}pt, ${SINGLE_LINE_FACTOR}em)`;
  return String(Math.round((line / 240) * SINGLE_LINE_FACTOR * 1000) / 1000);
}

function cssLenToTwips(v: string | null | undefined): number | null {
  if (!v) return null;
  const m = /^(-?[\d.]+)(pt|px|in|cm|mm|em)?$/.exec(v.trim());
  if (!m) return null;
  const n = parseFloat(m[1]);
  switch (m[2]) {
    case 'px': return Math.round(n * 15);
    case 'in': return Math.round(n * 1440);
    case 'cm': return Math.round((n * 1440) / 2.54);
    case 'mm': return Math.round((n * 1440) / 25.4);
    case 'em': return Math.round(n * 240);
    default: return Math.round(n * 20);
  }
}

function parseParaStyle(el: HTMLElement): Partial<ParaAttrs> {
  const st = el.style;
  const a: Partial<ParaAttrs> = {};
  const ds = el.getAttribute('data-style');
  if (ds) a.styleId = ds;
  const ta = st?.textAlign || el.getAttribute('align');
  if (ta === 'center' || ta === 'right' || ta === 'justify' || ta === 'left') a.align = ta;
  if (st) {
    const ml = cssLenToTwips(st.marginLeft); if (ml) a.indLeft = ml;
    const ti = cssLenToTwips(st.textIndent); if (ti) a.indFirst = ti;
  }
  return a;
}

const headingRule = (level: number) => ({
  tag: `h${level}`,
  getAttrs: (el: HTMLElement) => ({ ...parseParaStyle(el), styleId: `Heading${level}` }),
});

const nodes: Record<string, NodeSpec> = {
  doc: { content: 'block+' },
  paragraph: {
    group: 'block',
    content: 'inline*',
    attrs: paraAttrSpec(),
    parseDOM: [
      { tag: 'p', getAttrs: (el) => parseParaStyle(el as HTMLElement) },
      headingRule(1), headingRule(2), headingRule(3), headingRule(4), headingRule(5), headingRule(6),
      { tag: 'li', getAttrs: (el) => ({ ...parseParaStyle(el as HTMLElement), styleId: 'ListParagraph' }) },
      { tag: 'blockquote', getAttrs: () => ({ styleId: 'Quote' }) },
      { tag: 'pre', preserveWhitespace: 'full', getAttrs: () => ({ styleId: 'HTMLPreformatted' }) },
      { tag: 'div', priority: 1, getAttrs: (el) => parseParaStyle(el as HTMLElement) },
    ],
    toDOM(node): DOMOutputSpec {
      const a = node.attrs as ParaAttrs;
      const attrs: Record<string, string> = { 'data-style': a.styleId || 'Normal' };
      const css = paraDirectCss(a);
      if (css) attrs.style = css;
      if (a.numId && a.numId !== '0') attrs['data-list'] = `${a.numId}:${a.ilvl || 0}`;
      if (a.pageBreakBefore) attrs['data-pbb'] = '1';
      if (a.sectPr) attrs['data-sect'] = a.sectPr.type || 'nextPage';
      return ['p', attrs, 0];
    },
  },
  text: { group: 'inline' },
  hard_break: {
    inline: true, group: 'inline', selectable: false,
    parseDOM: [{ tag: 'br' }],
    toDOM: () => ['br'],
  },
  page_break: {
    inline: true, group: 'inline', atom: true, selectable: true,
    attrs: { kind: { default: 'page' } },
    parseDOM: [{ tag: 'span.nw-pagebreak', getAttrs: (el) => ({ kind: (el as HTMLElement).getAttribute('data-kind') || 'page' }) }],
    toDOM: (node) => ['span', { class: 'nw-pagebreak', 'data-kind': node.attrs.kind, contenteditable: 'false' }],
  },
  image: {
    inline: true, group: 'inline', atom: true, draggable: true,
    attrs: {
      src: { default: '' }, width: { default: null }, height: { default: null }, alt: { default: '' },
      name: { default: null }, contentType: { default: null }, placeholder: { default: false },
    },
    parseDOM: [{
      tag: 'img[src]',
      getAttrs: (el) => {
        const e = el as HTMLImageElement;
        const w = e.getAttribute('width'); const h = e.getAttribute('height');
        return { src: e.getAttribute('src'), alt: e.getAttribute('alt') || '', width: w ? parseFloat(w) * 0.75 : null, height: h ? parseFloat(h) * 0.75 : null };
      },
    }],
    toDOM(node): DOMOutputSpec {
      const { src, width, height, alt, placeholder } = node.attrs;
      const style: string[] = [];
      if (width) style.push(`width:${width}pt`);
      if (height) style.push(`height:${height}pt`);
      if (placeholder) return ['span', { class: 'nw-img-placeholder', style: style.join(';'), title: alt || 'image' }, alt || '🖼'];
      return ['img', { src, alt, style: style.join(';') }];
    },
  },
  field: {
    inline: true, group: 'inline', atom: true,
    attrs: { code: { default: '' }, result: { default: '' } },
    parseDOM: [{ tag: 'span.nw-field', getAttrs: (el) => ({ code: (el as HTMLElement).getAttribute('data-code') || '', result: (el as HTMLElement).textContent || '' }) }],
    toDOM: (node) => ['span', { class: 'nw-field', 'data-code': node.attrs.code, contenteditable: 'false' }, fieldDisplay(node.attrs.code, node.attrs.result)],
  },
  footnote_ref: {
    inline: true, group: 'inline', atom: true,
    attrs: { id: { default: '0' }, kind: { default: 'footnote' }, custom: { default: null } },
    toDOM: (node) => ['sup', { class: 'nw-fnref', 'data-id': node.attrs.id, 'data-kind': node.attrs.kind, contenteditable: 'false' }, node.attrs.custom || '*'],
  },
  bookmark: {
    // Transient marker used by importers/exporters; never kept in a live document.
    inline: true, group: 'inline', atom: true,
    attrs: { name: { default: '' }, kind: { default: 'start' } },
    toDOM: () => ['span', { class: 'nw-bm' }],
  },
  ...tableNodes({
    tableGroup: 'block',
    cellContent: 'block+',
    cellAttributes: {
      background: {
        default: null,
        getFromDOM: (dom) => (dom as HTMLElement).style?.backgroundColor || null,
        setDOMAttr: (value, attrs) => { if (value) attrs.style = (attrs.style || '') + `background-color:${String(value).startsWith('#') || String(value).startsWith('rgb') ? value : '#' + value};`; },
      },
      valign: {
        default: null,
        getFromDOM: () => null,
        setDOMAttr: (value, attrs) => { if (value) attrs.style = (attrs.style || '') + `vertical-align:${value === 'center' ? 'middle' : value};`; },
      },
      widthTw: {
        default: null,
        getFromDOM: () => null,
        setDOMAttr: () => {},
      },
    },
  }),
};

// Extra attributes on the table node.
nodes.table = {
  ...nodes.table,
  attrs: { styleId: { default: null }, align: { default: null }, borders: { default: true }, widthTw: { default: null }, indTw: { default: null }, extra: { default: null } },
  toDOM(node): DOMOutputSpec {
    const attrs: Record<string, string> = { class: node.attrs.borders ? 'nw-table nw-table-borders' : 'nw-table' };
    if (node.attrs.styleId) attrs['data-style'] = node.attrs.styleId;
    const style: string[] = [];
    if (node.attrs.align === 'center') style.push('margin-left:auto;margin-right:auto');
    else if (node.attrs.align === 'right') style.push('margin-left:auto');
    if (node.attrs.indTw) style.push(`margin-left:${twipToPt(node.attrs.indTw)}pt`);
    if (style.length) attrs.style = style.join(';');
    return ['table', attrs, ['tbody', 0]];
  },
};

export function fieldDisplay(code: string, result: string): string {
  const c = (code || '').trim().split(/\s+/)[0]?.toUpperCase();
  if (c === 'PAGE') return result || '1';
  if (c === 'NUMPAGES' || c === 'SECTIONPAGES') return result || '1';
  return result || '';
}

const boolMark = (tagRules: MarkSpec['parseDOM'], on: (val: boolean) => DOMOutputSpec): MarkSpec => ({
  attrs: { val: { default: true } },
  parseDOM: tagRules,
  toDOM: (mark) => on(mark.attrs.val !== false),
});

const marks: Record<string, MarkSpec> = {
  link: {
    attrs: { href: { default: '' }, anchor: { default: null }, title: { default: null } },
    inclusive: false,
    parseDOM: [{ tag: 'a[href]', getAttrs: (el) => ({ href: (el as HTMLElement).getAttribute('href'), title: (el as HTMLElement).getAttribute('title') }) }],
    toDOM: (mark) => ['a', { href: mark.attrs.href || (mark.attrs.anchor ? '#' + mark.attrs.anchor : ''), title: mark.attrs.title || mark.attrs.href, class: 'nw-link' }, 0],
  },
  cstyle: {
    attrs: { val: { default: '' } },
    toDOM: (mark) => ['span', { 'data-cstyle': mark.attrs.val }, 0],
  },
  bold: boolMark(
    [{ tag: 'strong' }, { tag: 'b', getAttrs: (el) => ((el as HTMLElement).style.fontWeight !== 'normal' ? null : false) },
      { style: 'font-weight', getAttrs: (v) => (/^(bold(er)?|[6-9]\d{2})$/.test(v as string) ? null : (v === 'normal' || v === '400' ? { val: false } : false)) }],
    (on) => ['span', { style: `font-weight:${on ? 'bold' : 'normal'}` }, 0]),
  italic: boolMark(
    [{ tag: 'i' }, { tag: 'em' }, { style: 'font-style', getAttrs: (v) => (v === 'italic' ? null : v === 'normal' ? { val: false } : false) }],
    (on) => ['span', { style: `font-style:${on ? 'italic' : 'normal'}` }, 0]),
  underline: {
    attrs: { val: { default: 'single' } },
    parseDOM: [{ tag: 'u' }, { style: 'text-decoration', getAttrs: (v) => (/underline/.test(v as string) ? null : false) },
      { style: 'text-decoration-line', getAttrs: (v) => (/underline/.test(v as string) ? null : false) }],
    toDOM: (mark) => {
      const v = mark.attrs.val;
      if (v === 'none') return ['span', { class: 'nw-u-none' }, 0];
      const style = v === 'double' ? 'double' : v === 'dotted' ? 'dotted' : v === 'dash' || v === 'dashed' ? 'dashed' : v === 'wave' || v === 'wavy' ? 'wavy' : 'solid';
      return ['span', { class: 'nw-u', style: `--nw-u-style:${style}${v === 'thick' ? ';--nw-u-thick:2px' : ''}` }, 0];
    },
  },
  strike: boolMark([{ tag: 's' }, { tag: 'strike' }, { tag: 'del' }, { style: 'text-decoration', getAttrs: (v) => (/line-through/.test(v as string) ? null : false) }],
    (on) => ['span', { class: on ? 'nw-s' : 'nw-s-none' }, 0]),
  dstrike: boolMark([], (on) => ['span', { class: on ? 'nw-ds' : 'nw-s-none' }, 0]),
  vertAlign: {
    attrs: { val: { default: 'superscript' } },
    excludes: 'vertAlign',
    parseDOM: [{ tag: 'sup', getAttrs: () => ({ val: 'superscript' }) }, { tag: 'sub', getAttrs: () => ({ val: 'subscript' }) },
      { style: 'vertical-align', getAttrs: (v) => (v === 'super' ? { val: 'superscript' } : v === 'sub' ? { val: 'subscript' } : false) }],
    toDOM: (mark) => [mark.attrs.val === 'subscript' ? 'sub' : mark.attrs.val === 'baseline' ? 'span' : 'sup', 0],
  },
  font: {
    attrs: { val: { default: '' } },
    parseDOM: [{ style: 'font-family', getAttrs: (v) => ({ val: String(v).split(',')[0].replace(/["']/g, '').trim() }) },
      { tag: 'font[face]', getAttrs: (el) => ({ val: (el as HTMLElement).getAttribute('face') }) }],
    toDOM: (mark) => ['span', { style: `font-family:${fontStack(mark.attrs.val)}` }, 0],
  },
  size: {
    attrs: { val: { default: 11 } },
    parseDOM: [{ style: 'font-size', getAttrs: (v) => { const t = cssLenToTwips(v as string); return t ? { val: t / 20 } : false; } }],
    toDOM: (mark) => ['span', { style: `font-size:${mark.attrs.val}pt` }, 0],
  },
  color: {
    attrs: { val: { default: '000000' } },
    parseDOM: [{ style: 'color', getAttrs: (v) => { const h = cssColorToHex(v as string); return h ? { val: h } : false; } },
      { tag: 'font[color]', getAttrs: (el) => { const h = cssColorToHex((el as HTMLElement).getAttribute('color') || ''); return h ? { val: h } : false; } }],
    toDOM: (mark) => ['span', { style: `color:${mark.attrs.val === 'auto' ? 'inherit' : '#' + mark.attrs.val}` }, 0],
  },
  highlight: {
    attrs: { val: { default: 'yellow' } },
    parseDOM: [{ tag: 'mark' }, { style: 'background-color', getAttrs: (v) => { const h = cssColorToHex(v as string); return h && h !== 'ffffff' ? { val: hexToHighlight(h) } : false; } }],
    toDOM: (mark) => ['span', { style: mark.attrs.val === 'none' ? '' : `background-color:${highlightToCss(mark.attrs.val)}` }, 0],
  },
  shade: {
    attrs: { val: { default: 'ffffff' } },
    toDOM: (mark) => ['span', { style: `background-color:#${mark.attrs.val}` }, 0],
  },
  caps: boolMark([], (on) => ['span', { style: `text-transform:${on ? 'uppercase' : 'none'}` }, 0]),
  smallCaps: boolMark([], (on) => ['span', { style: `font-variant:${on ? 'small-caps' : 'normal'}` }, 0]),
  hidden: boolMark([], (on) => ['span', { class: on ? 'nw-hidden' : '' }, 0]),
  spacing: {
    attrs: { val: { default: 0 } }, // character spacing in twips
    toDOM: (mark) => ['span', { style: `letter-spacing:${twipToPt(mark.attrs.val)}pt` }, 0],
  },
};

export const schema = new Schema({ nodes, marks });

/** Fallback stacks so documents written with Office fonts look right on a Mac without Office. */
const FONT_FALLBACKS: Record<string, string> = {
  calibri: '"Calibri", "Carlito", "Helvetica Neue", Arial, sans-serif',
  'calibri light': '"Calibri Light", "Carlito", "Helvetica Neue", Arial, sans-serif',
  aptos: '"Aptos", "Calibri", "Carlito", "Helvetica Neue", sans-serif',
  'aptos display': '"Aptos Display", "Aptos", "Carlito", "Helvetica Neue", sans-serif',
  cambria: '"Cambria", "Caladea", Georgia, "Times New Roman", serif',
  'times new roman': '"Times New Roman", Times, "Liberation Serif", serif',
  arial: 'Arial, "Liberation Sans", Helvetica, sans-serif',
  'courier new': '"Courier New", Courier, "Liberation Mono", monospace',
  'segoe ui': '"Segoe UI", -apple-system, "Helvetica Neue", sans-serif',
  tahoma: 'Tahoma, Verdana, sans-serif',
  verdana: 'Verdana, sans-serif',
  georgia: 'Georgia, serif',
  garamond: 'Garamond, "EB Garamond", Georgia, serif',
  symbol: 'Symbol, serif',
};
export function fontStack(name: string): string {
  if (!name) return 'inherit';
  const k = name.toLowerCase();
  if (FONT_FALLBACKS[k]) return FONT_FALLBACKS[k];
  return `"${name.replace(/"/g, '')}", "Carlito", "Helvetica Neue", sans-serif`;
}

export function cssColorToHex(v: string): string | null {
  if (!v) return null;
  v = v.trim().toLowerCase();
  let m = /^#([0-9a-f]{6})$/.exec(v);
  if (m) return m[1];
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(v);
  if (m) return m[1] + m[1] + m[2] + m[2] + m[3] + m[3];
  m = /^rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(v);
  if (m) return [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('');
  const named: Record<string, string> = { black: '000000', white: 'ffffff', red: 'ff0000', green: '008000', blue: '0000ff', yellow: 'ffff00', gray: '808080', grey: '808080', navy: '000080', maroon: '800000', purple: '800080', teal: '008080', olive: '808000', silver: 'c0c0c0', orange: 'ffa500', lime: '00ff00', aqua: '00ffff', fuchsia: 'ff00ff' };
  return named[v] || null;
}

export function hexToHighlight(hex: string): string {
  let best = 'yellow', bestD = Infinity;
  const r = parseInt(hex.slice(0, 2), 16), g = parseInt(hex.slice(2, 4), 16), b = parseInt(hex.slice(4, 6), 16);
  for (const [name, css] of Object.entries(HIGHLIGHT_COLORS)) {
    const R = parseInt(css.slice(1, 3), 16), G = parseInt(css.slice(3, 5), 16), B = parseInt(css.slice(5, 7), 16);
    const d = (r - R) ** 2 + (g - G) ** 2 + (b - B) ** 2;
    if (d < bestD) { bestD = d; best = name; }
  }
  return best;
}

export type { PMNode, Mark };
