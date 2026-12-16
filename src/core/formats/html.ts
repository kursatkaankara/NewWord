/**
 * HTML import/export (web pages and Word's own HTML dialect) and MHTML (.mht/.mhtml) single-file web pages.
 */
import { Node as PMNode, Mark } from 'prosemirror-model';
import { WordDocument, insertBookmarkMarkers, SectionProps } from '../model/document';
import { RunProps, ParaProps, RUN_PROP_KEYS, StyleDef, StyleSheet } from '../model/styles';
import { NumLevel, ListCounter } from '../model/numbering';
import { schema, ParaAttrs, cssColorToHex, hexToHighlight, highlightToCss, twipToPt } from '../model/schema';
import { DocBuilder, RunFmt, fmtMarks, imageAttrs, decoder, codepageLabel } from './builder';
import { INLINE_FIELDS } from './docx/reader';
import { parseDataUrl, sniffImageType, imageSize, fromBase64, toBase64, dataUrl, extToMime, mimeToExt } from '../util/bytes';

// ================================================================== HTML parser

export interface HNode { tag: string; attrs: Record<string, string>; children: (HNode | string)[]; parent: HNode | null }

const VOID = new Set(['br', 'img', 'hr', 'meta', 'link', 'input', 'col', 'area', 'base', 'wbr', 'source', 'param', 'embed', 'track', 'basefont', 'frame', 'keygen']);
const RAW = new Set(['script', 'style', 'textarea', 'title', 'xmp', 'plaintext']);
const BLOCK = new Set(['p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'li', 'table', 'pre', 'blockquote', 'address', 'center', 'dl', 'dt', 'dd',
  'figure', 'figcaption', 'section', 'article', 'header', 'footer', 'nav', 'main', 'aside', 'form', 'fieldset', 'hr', 'menu', 'dir', 'details', 'summary', 'caption']);

const ENT: Record<string, string> = {
  nbsp: '\u00a0', amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", copy: '©', reg: '®', trade: '™', hellip: '…', mdash: '—', ndash: '–',
  lsquo: '‘', rsquo: '’', ldquo: '“', rdquo: '”', sbquo: '‚', bdquo: '„', bull: '•', middot: '·', euro: '€', laquo: '«', raquo: '»', deg: '°',
  plusmn: '±', times: '×', divide: '÷', para: '¶', sect: '§', shy: '\u00ad', iexcl: '¡', iquest: '¿', cent: '¢', pound: '£', yen: '¥', curren: '¤',
  brvbar: '¦', uml: '¨', ordf: 'ª', not: '¬', macr: '¯', sup2: '²', sup3: '³', acute: '´', micro: 'µ', cedil: '¸', sup1: '¹', ordm: 'º',
  frac14: '¼', frac12: '½', frac34: '¾', ensp: '\u2002', emsp: '\u2003', thinsp: '\u2009', zwnj: '\u200c', zwj: '\u200d', lrm: '\u200e', rlm: '\u200f',
  dagger: '†', Dagger: '‡', permil: '‰', lsaquo: '‹', rsaquo: '›', larr: '←', rarr: '→', uarr: '↑', darr: '↓', harr: '↔', check: '✓', hearts: '♥',
  Agrave: 'À', Aacute: 'Á', Acirc: 'Â', Atilde: 'Ã', Auml: 'Ä', Aring: 'Å', AElig: 'Æ', Ccedil: 'Ç', Egrave: 'È', Eacute: 'É', Ecirc: 'Ê', Euml: 'Ë',
  Igrave: 'Ì', Iacute: 'Í', Icirc: 'Î', Iuml: 'Ï', ETH: 'Ð', Ntilde: 'Ñ', Ograve: 'Ò', Oacute: 'Ó', Ocirc: 'Ô', Otilde: 'Õ', Ouml: 'Ö', Oslash: 'Ø',
  Ugrave: 'Ù', Uacute: 'Ú', Ucirc: 'Û', Uuml: 'Ü', Yacute: 'Ý', THORN: 'Þ', szlig: 'ß', agrave: 'à', aacute: 'á', acirc: 'â', atilde: 'ã', auml: 'ä',
  aring: 'å', aelig: 'æ', ccedil: 'ç', egrave: 'è', eacute: 'é', ecirc: 'ê', euml: 'ë', igrave: 'ì', iacute: 'í', icirc: 'î', iuml: 'ï', eth: 'ð',
  ntilde: 'ñ', ograve: 'ò', oacute: 'ó', ocirc: 'ô', otilde: 'õ', ouml: 'ö', oslash: 'ø', ugrave: 'ù', uacute: 'ú', ucirc: 'û', uuml: 'ü', yacute: 'ý',
  thorn: 'þ', yuml: 'ÿ', OElig: 'Œ', oelig: 'œ', Scaron: 'Š', scaron: 'š', Yuml: 'Ÿ', fnof: 'ƒ', circ: 'ˆ', tilde: '˜', alpha: 'α', beta: 'β', gamma: 'γ',
  delta: 'δ', pi: 'π', sigma: 'σ', omega: 'ω', Omega: 'Ω', mu: 'μ', infin: '∞', ne: '≠', le: '≤', ge: '≥', sum: '∑', minus: '−', radic: '√',
};
export function decodeEntities(s: string): string {
  if (s.indexOf('&') < 0) return s;
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z][a-z0-9]*);?/gi, (m, e: string) => {
    if (e[0] === '#') {
      const n = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      if (!n || n > 0x10ffff) return m;
      if (n >= 0x80 && n <= 0x9f) return decoder('windows-1252')!.decode(new Uint8Array([n])); // legacy cp1252 references
      return String.fromCodePoint(n);
    }
    return ENT[e] ?? ENT[e.toLowerCase()] ?? m;
  });
}

/** Tolerant HTML parser producing a light tree. Word's `<![if ...]>` blocks become `#if` nodes. */
export function parseHtml(src: string): HNode {
  const root: HNode = { tag: '#root', attrs: {}, children: [], parent: null };
  const stack: HNode[] = [root];
  const top = () => stack[stack.length - 1];
  const close = (tag: string) => {
    for (let i = stack.length - 1; i > 0; i--) {
      if (stack[i].tag === tag) { stack.length = i; return true; }
      if (tag !== '#if' && (stack[i].tag === 'table' || stack[i].tag === '#if') && tag !== 'table') return false;
    }
    return false;
  };
  const autoClose = (tag: string) => {
    const t = top().tag;
    if (BLOCK.has(tag)) {
      // a block start closes an open <p>, together with the inline elements still open inside it
      for (let i = stack.length - 1; i > 0; i--) {
        const x = stack[i].tag;
        if (x === 'p') { stack.length = i; break; }
        if (BLOCK.has(x) || x === '#if' || x === 'td' || x === 'th' || x === 'li' || x === 'body') break;
      }
    }
    void t;
    if (tag === 'li') { for (let i = stack.length - 1; i > 0; i--) { const x = stack[i].tag; if (x === 'li') { stack.length = i; break; } if (x === 'ul' || x === 'ol' || x === 'table') break; } }
    if (tag === 'dt' || tag === 'dd') { for (let i = stack.length - 1; i > 0; i--) { const x = stack[i].tag; if (x === 'dt' || x === 'dd') { stack.length = i; break; } if (x === 'dl') break; } }
    if (tag === 'td' || tag === 'th') { for (let i = stack.length - 1; i > 0; i--) { const x = stack[i].tag; if (x === 'td' || x === 'th') { stack.length = i; break; } if (x === 'tr' || x === 'table') break; } }
    if (tag === 'tr') { for (let i = stack.length - 1; i > 0; i--) { const x = stack[i].tag; if (x === 'tr') { stack.length = i; break; } if (x === 'table') break; } }
    if (tag === 'option') { if (top().tag === 'option') stack.pop(); }
  };
  let i = 0;
  const n = src.length;
  while (i < n) {
    const lt = src.indexOf('<', i);
    if (lt < 0) { top().children.push(decodeEntities(src.slice(i))); break; }
    if (lt > i) top().children.push(decodeEntities(src.slice(i, lt)));
    i = lt;
    if (src.startsWith('<!--', i)) {
      const end = src.indexOf('-->', i + 4);
      const body = src.slice(i + 4, end < 0 ? n : end);
      // Word: <!--[if gte mso 9]><xml>...</xml><![endif]-->
      if (/^\[if [^\]]*\]>/.test(body)) top().children.push({ tag: '#comment-if', attrs: { body }, children: [], parent: top() });
      i = end < 0 ? n : end + 3;
      continue;
    }
    if (src.startsWith('<![', i)) {
      const end = src.indexOf(']>', i);
      const cond = src.slice(i + 3, end < 0 ? n : end);
      i = end < 0 ? n : end + 2;
      if (/^CDATA\[/.test(cond)) { const ce = src.indexOf(']]>', i - 2); continue; }
      if (/^endif/i.test(cond)) { close('#if'); continue; }
      if (/^if\b/i.test(cond)) { const node: HNode = { tag: '#if', attrs: { cond: cond.slice(2).trim() }, children: [], parent: top() }; top().children.push(node); stack.push(node); }
      continue;
    }
    if (src[i + 1] === '!' || src[i + 1] === '?') { const end = src.indexOf('>', i); i = end < 0 ? n : end + 1; continue; }
    if (src[i + 1] === '/') {
      const end = src.indexOf('>', i);
      const tag = src.slice(i + 2, end < 0 ? n : end).trim().toLowerCase();
      i = end < 0 ? n : end + 1;
      if (tag === 'p' && !stack.some((s) => s.tag === 'p')) { top().children.push({ tag: 'p', attrs: {}, children: [], parent: top() }); continue; }
      close(tag);
      continue;
    }
    const m = /^<([a-zA-Z][\w:.-]*)/.exec(src.slice(i, i + 64));
    if (!m) { top().children.push('<'); i++; continue; }
    const tag = m[1].toLowerCase();
    let j = i + m[0].length;
    const attrs: Record<string, string> = {};
    // attributes
    for (;;) {
      while (j < n && /\s/.test(src[j])) j++;
      if (j >= n || src[j] === '>' || (src[j] === '/' && src[j + 1] === '>')) break;
      const am = /^([^\s=>\/]+)/.exec(src.slice(j, j + 256));
      if (!am) { j++; continue; }
      const name = am[1].toLowerCase();
      j += am[0].length;
      while (j < n && /\s/.test(src[j])) j++;
      let val = '';
      if (src[j] === '=') {
        j++;
        while (j < n && /\s/.test(src[j])) j++;
        const q = src[j];
        if (q === '"' || q === "'") { const e = src.indexOf(q, j + 1); val = src.slice(j + 1, e < 0 ? n : e); j = e < 0 ? n : e + 1; }
        else { const vm = /^[^\s>]*/.exec(src.slice(j, j + 4096))!; val = vm[0]; j += vm[0].length; }
      }
      attrs[name] = decodeEntities(val);
    }
    const selfClose = src[j] === '/';
    j = src.indexOf('>', j);
    i = j < 0 ? n : j + 1;
    autoClose(tag);
    const node: HNode = { tag, attrs, children: [], parent: top() };
    top().children.push(node);
    if (RAW.has(tag)) {
      const endRe = new RegExp(`</${tag}\\s*>`, 'i');
      const rest = src.slice(i);
      const em = endRe.exec(rest);
      const body = em ? rest.slice(0, em.index) : rest;
      node.children.push(tag === 'title' || tag === 'textarea' ? decodeEntities(body) : body);
      i += em ? em.index + em[0].length : rest.length;
      continue;
    }
    if (!VOID.has(tag) && !selfClose) stack.push(node);
  }
  return root;
}

export function textContent(n: HNode | string): string {
  if (typeof n === 'string') return n;
  return n.children.map(textContent).join('');
}
function findAll(n: HNode, pred: (x: HNode) => boolean, out: HNode[] = []): HNode[] {
  for (const c of n.children) if (typeof c !== 'string') { if (pred(c)) out.push(c); findAll(c, pred, out); }
  return out;
}

// ================================================================== CSS

export type Decls = Record<string, string>;
interface Rule { sel: { tag: string | null; cls: string | null; id: string | null }; spec: number; decls: Decls; order: number }

export function parseDecls(s: string): Decls {
  const d: Decls = {};
  for (const part of s.split(';')) {
    const k = part.indexOf(':');
    if (k < 0) continue;
    const name = part.slice(0, k).trim().toLowerCase();
    const val = part.slice(k + 1).replace(/!\s*important/i, '').trim();
    if (name) d[name] = val;
  }
  return d;
}

class CssSheet {
  rules: Rule[] = [];
  page: Decls = {};
  lists = new Map<string, Map<number, Decls>>(); // l0 → level → decls
  order = 0;
  add(css: string) {
    css = css.replace(/\/\*[\s\S]*?\*\//g, '').replace(/<!--|-->/g, '');
    const re = /([^{}]+)\{([^{}]*)\}/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(css))) {
      const selText = m[1].trim();
      const decls = parseDecls(m[2]);
      if (/^@page/i.test(selText)) { Object.assign(this.page, decls); continue; }
      const lm = /^@list\s+(l\d+)(?::level(\d+))?/i.exec(selText);
      if (lm) {
        if (!this.lists.has(lm[1])) this.lists.set(lm[1], new Map());
        if (lm[2]) this.lists.get(lm[1])!.set(+lm[2], decls);
        continue;
      }
      if (selText.startsWith('@')) continue;
      for (const one of selText.split(',')) {
        const s = one.trim();
        const sm = /^([a-zA-Z][\w-]*)?(?:\.([\w-]+))?(?:#([\w-]+))?$/.exec(s);
        if (!sm || (!sm[1] && !sm[2] && !sm[3])) continue;
        const sel = { tag: sm[1] ? sm[1].toLowerCase() : null, cls: sm[2] || null, id: sm[3] || null };
        const spec = (sel.id ? 100 : 0) + (sel.cls ? 10 : 0) + (sel.tag ? 1 : 0);
        this.rules.push({ sel, spec, decls, order: this.order++ });
      }
    }
  }
  /** Declarations from the sheet (by specificity) and the inline style. */
  compute(el: HNode): Decls {
    const classes = (el.attrs.class || '').split(/\s+/).filter(Boolean);
    const matched = this.rules.filter((r) =>
      (!r.sel.tag || r.sel.tag === el.tag) && (!r.sel.cls || classes.some((c) => c.toLowerCase() === r.sel.cls!.toLowerCase())) && (!r.sel.id || r.sel.id === el.attrs.id));
    matched.sort((a, b) => a.spec - b.spec || a.order - b.order);
    const d: Decls = {};
    for (const r of matched) Object.assign(d, r.decls);
    if (el.attrs.style) Object.assign(d, parseDecls(el.attrs.style));
    return d;
  }
}

/** CSS length → twips. `pct` is the reference for percentages and em (in twips). */
export function cssLen(v: string | undefined, em = 240): number | null {
  if (!v) return null;
  const m = /^(-?[\d.]+)\s*(pt|px|in|cm|mm|pc|em|rem|ex|%)?/i.exec(v.trim());
  if (!m) return null;
  const x = parseFloat(m[1]);
  if (isNaN(x)) return null;
  switch ((m[2] || 'px').toLowerCase()) {
    case 'pt': return Math.round(x * 20);
    case 'px': return Math.round(x * 15);
    case 'in': return Math.round(x * 1440);
    case 'cm': return Math.round((x * 1440) / 2.54);
    case 'mm': return Math.round((x * 1440) / 25.4);
    case 'pc': return Math.round(x * 240);
    case 'em': case 'rem': return Math.round(x * em);
    case 'ex': return Math.round(x * em / 2);
    case '%': return Math.round((x / 100) * em);
  }
  return null;
}

const FONT_SIZES: Record<string, number> = { 'xx-small': 7, 'x-small': 7.5, small: 10, medium: 12, large: 13.5, 'x-large': 18, 'xx-large': 24, smaller: 10, larger: 14 };
const HTML_FONT_SIZE = [0, 7.5, 10, 12, 13.5, 18, 24, 36];

function firstFont(v: string): string {
  const f = v.split(',')[0].trim().replace(/^["']|["']$/g, '');
  const generic: Record<string, string> = { serif: 'Times New Roman', 'sans-serif': 'Arial', monospace: 'Courier New', cursive: 'Comic Sans MS', fantasy: 'Impact', 'system-ui': 'Helvetica Neue' };
  return generic[f.toLowerCase()] || f;
}

/** Character formatting from CSS declarations (only properties present). */
function cssRun(d: Decls, parentSize: number): RunFmt {
  const r: RunFmt = {};
  const fw = d['font-weight'];
  if (fw) r.bold = /bold|bolder|[6-9]00/.test(fw);
  const fs = d['font-style'];
  if (fs) r.italic = /italic|oblique/.test(fs);
  const td = d['text-decoration'] || d['text-decoration-line'] || '';
  if (td) {
    if (/underline/.test(td)) r.underline = /double/.test(td + (d['text-decoration-style'] || '')) ? 'double' : 'single';
    else if (/none/.test(td)) r.underline = 'none';
    if (/line-through/.test(td)) r.strike = true;
    else if (/none/.test(td)) r.strike = false;
  }
  const tu = d['text-underline'];
  if (tu) r.underline = /double/.test(tu) ? 'double' : /none/.test(tu) ? 'none' : 'single';
  if (d['font-family']) r.font = firstFont(d['font-family']);
  if (d.font) {
    // shorthand: [style] [weight] size[/line] family
    const fm = /(?:(italic|oblique)\s+)?(?:(bold|[6-9]00)\s+)?([\d.]+(?:pt|px|em|%))(?:\/\S+)?\s+(.+)$/.exec(d.font);
    if (fm) {
      if (fm[1]) r.italic = true;
      if (fm[2]) r.bold = true;
      const t = cssLen(fm[3], parentSize * 20);
      if (t) r.size = t / 20;
      r.font = firstFont(fm[4]);
    }
  }
  const fsz = d['font-size'];
  if (fsz) {
    if (FONT_SIZES[fsz]) r.size = fsz === 'smaller' ? parentSize * 0.83 : fsz === 'larger' ? parentSize * 1.2 : FONT_SIZES[fsz];
    else { const t = cssLen(fsz, parentSize * 20); if (t) r.size = Math.round(t / 10) / 2; }
  }
  if (d.color) { const c = cssColorToHex(d.color); if (c) r.color = c.toUpperCase(); else if (/windowtext|auto/i.test(d.color)) r.color = 'auto'; }
  const bg = d['background-color'] || d.background || d['mso-highlight'];
  if (bg && !/transparent|none|inherit/i.test(bg)) {
    const c = cssColorToHex(bg.split(/\s+/)[0]);
    if (c && c.toLowerCase() !== 'ffffff') { if (d['mso-highlight']) r.highlight = hexToHighlight(c); else r.shade = c.toUpperCase(); }
  }
  const va = d['vertical-align'];
  if (va === 'super' || va === 'sub') r.vertAlign = va === 'super' ? 'superscript' : 'subscript';
  else if (va === 'baseline') r.vertAlign = 'baseline';
  const tt = d['text-transform'];
  if (tt) r.caps = tt === 'uppercase';
  const fv = d['font-variant'];
  if (fv) r.smallCaps = /small-caps/.test(fv);
  if (d.display === 'none' || d['mso-hide'] === 'all' || d.visibility === 'hidden') r.hidden = true;
  const ls = d['letter-spacing'];
  if (ls && ls !== 'normal') { const t = cssLen(ls, parentSize * 20); if (t) r.spacing = t; }
  return r;
}

/** Paragraph formatting from CSS declarations. */
function cssPara(d: Decls, fontSize: number): Partial<ParaAttrs> & { tabs?: any } {
  const a: Partial<ParaAttrs> = {};
  const em = fontSize * 20;
  const ta = d['text-align'];
  if (ta) a.align = ta === 'center' ? 'center' : ta === 'right' || ta === 'end' ? 'right' : ta === 'justify' ? 'justify' : 'left';
  const margin = d.margin ? d.margin.split(/\s+/) : null;
  const side = (k: 'top' | 'right' | 'bottom' | 'left') => {
    if (d['margin-' + k] !== undefined) return d['margin-' + k];
    if (!margin) return undefined;
    const idx = { top: 0, right: 1, bottom: 2, left: 3 }[k];
    return margin[idx] ?? margin[idx === 3 ? 1 : idx === 2 ? 0 : idx === 1 ? 0 : 0];
  };
  const ml = side('left'); if (ml !== undefined && ml !== 'auto') { const t = cssLen(ml, em); if (t !== null) a.indLeft = t; }
  const mr = side('right'); if (mr !== undefined && mr !== 'auto') { const t = cssLen(mr, em); if (t !== null) a.indRight = t; }
  const mt = side('top'); if (mt !== undefined && mt !== 'auto') { const t = cssLen(mt, em); if (t !== null) a.spBefore = Math.max(0, t); }
  const mb = side('bottom'); if (mb !== undefined && mb !== 'auto') { const t = cssLen(mb, em); if (t !== null) a.spAfter = Math.max(0, t); }
  if (d['mso-margin-top-alt'] && /auto/.test(d['mso-margin-top-alt'])) a.spBefore = 280;
  if (d['mso-margin-bottom-alt'] && /auto/.test(d['mso-margin-bottom-alt'])) a.spAfter = 280;
  const ti = d['text-indent']; if (ti) { const t = cssLen(ti, em); if (t !== null) a.indFirst = t; }
  const lh = d['line-height'];
  if (lh && lh !== 'normal') {
    const pm = /^([\d.]+)%$/.exec(lh);
    if (pm) { a.line = Math.round((parseFloat(pm[1]) / 100) * 240); a.lineRule = 'auto'; }
    else if (/^[\d.]+$/.test(lh)) { a.line = Math.round(parseFloat(lh) * 240); a.lineRule = 'auto'; }
    else { const t = cssLen(lh, em); if (t) { a.line = t; a.lineRule = d['mso-line-height-rule'] === 'exactly' ? 'exact' : 'atLeast'; } }
  }
  const pbb = d['page-break-before'] || d['break-before'];
  if (pbb && /always|page/.test(pbb)) a.pageBreakBefore = true;
  if (d['page-break-after'] && /avoid/.test(d['page-break-after'])) a.keepNext = true;
  if (d['page-break-inside'] && /avoid/.test(d['page-break-inside'])) a.keepLines = true;
  const bg = d['background-color'] || d.background;
  if (bg && !/transparent|none/.test(bg)) { const c = cssColorToHex(bg.split(/\s+/)[0]); if (c && c.toLowerCase() !== 'ffffff') a.shading = c.toUpperCase(); }
  return a;
}

// ================================================================== reader

export interface HtmlReadOptions {
  /** Resolve an image or linked resource (relative URL, file path or cid:) to bytes. */
  loadResource?: (url: string) => { data: Uint8Array; mime?: string } | null;
  /** Base URL/path of the document, for relative links. */
  baseUrl?: string;
}

/** Character set of an HTML byte stream (BOM, meta charset, UTF-8 validity, fallback). */
export function decodeHtmlBytes(bytes: Uint8Array): string {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return decoder('utf-8')!.decode(bytes.subarray(3));
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return decoder('utf-16le')!.decode(bytes.subarray(2));
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return decoder('utf-16be')!.decode(bytes.subarray(2));
  const head = decoder('windows-1252')!.decode(bytes.subarray(0, 4096));
  const m = /<meta[^>]+charset\s*=\s*["']?([\w-]+)/i.exec(head) || /<\?xml[^>]+encoding\s*=\s*["']([\w-]+)/i.exec(head);
  if (m) { const d = decoder(m[1].toLowerCase()); if (d) return d.decode(bytes); }
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch { return decoder('windows-1254')!.decode(bytes); }
}

export function readHtml(input: Uint8Array | string, opts: HtmlReadOptions = {}): WordDocument {
  const text = typeof input === 'string' ? input : decodeHtmlBytes(input);
  return new HtmlReader(text, opts).read();
}

interface Ctx { run: RunFmt; para: Partial<ParaAttrs>; pre: boolean; list: { numId: string; ilvl: number } | null; size: number; styleId: string | null; inTh?: boolean }

const MSO_LIST_FMT: Record<string, string> = {
  bullet: 'bullet', 'alpha-lower': 'lowerLetter', 'alpha-upper': 'upperLetter', 'roman-lower': 'lowerRoman', 'roman-upper': 'upperRoman',
  'arabic-leading-zero': 'decimalZero', none: 'none', image: 'bullet',
};
const OL_TYPE: Record<string, string> = { '1': 'decimal', a: 'lowerLetter', A: 'upperLetter', i: 'lowerRoman', I: 'upperRoman' };
const CSS_LIST: Record<string, string> = {
  disc: 'bullet', circle: 'bullet', square: 'bullet', decimal: 'decimal', 'decimal-leading-zero': 'decimalZero', 'lower-alpha': 'lowerLetter', 'lower-latin': 'lowerLetter',
  'upper-alpha': 'upperLetter', 'upper-latin': 'upperLetter', 'lower-roman': 'lowerRoman', 'upper-roman': 'upperRoman', none: 'none',
};
const BULLETS: Record<string, string> = { disc: '•', circle: 'o', square: '▪' };

class HtmlBuilder extends DocBuilder {
  pre = false;
  endPara(attrs: Partial<ParaAttrs> = {}) {
    if (!this.pre) this.trimTrailingSpace();
    super.endPara(attrs);
  }
}

class HtmlReader {
  wd = new WordDocument();
  css = new CssSheet();
  b = new HtmlBuilder();
  isWord = false;
  msoLists = new Map<string, string>(); // "l0|lfo1" → numId
  footnotes = new Map<string, HNode>();
  listLevelsSet = new Set<string>();
  root!: HNode;

  constructor(private src: string, private opts: HtmlReadOptions) {}

  read(): WordDocument {
    this.root = parseHtml(this.src);
    this.isWord = /urn:schemas-microsoft-com:office:word|content=["']?Microsoft Word|mso-/i.test(this.src.slice(0, 20000));
    for (const st of findAll(this.root, (x) => x.tag === 'style')) this.css.add(textContent(st));
    this.meta();
    this.pageSetup();
    if (this.isWord) this.wordStyles();
    // Word footnotes live in divs with mso-element:footnote
    for (const d of findAll(this.root, (x) => x.tag === 'div' && /mso-element:\s*(footnote|endnote)\b/.test(x.attrs.style || ''))) {
      if (d.attrs.id) this.footnotes.set(d.attrs.id, d);
    }
    const body = findAll(this.root, (x) => x.tag === 'body')[0] || this.root;
    const ctx: Ctx = { run: {}, para: {}, pre: false, list: null, size: this.baseSize(), styleId: null };
    this.blockChildren(body, ctx);
    this.wd.setContentWithMarkers(this.b.finish());
    this.wd.sourceFormat = 'html';
    return this.wd;
  }

  baseSize(): number { return this.wd.styles.resolveRun(null).size || 11; }

  // -------------------------------------------------------------- head

  meta() {
    const title = findAll(this.root, (x) => x.tag === 'title')[0];
    if (title) this.wd.props.title = textContent(title).trim() || undefined;
    for (const m of findAll(this.root, (x) => x.tag === 'meta')) {
      const name = (m.attrs.name || '').toLowerCase();
      const c = m.attrs.content;
      if (!c) continue;
      if (name === 'author' || name === 'dcterms.creator' || name === 'dc.creator') this.wd.props.creator = c;
      else if (name === 'description' || name === 'dcterms.description') this.wd.props.description = c;
      else if (name === 'keywords') this.wd.props.keywords = c;
      else if (name === 'dcterms.title' && !this.wd.props.title) this.wd.props.title = c;
    }
    // Word document properties in <!--[if gte mso 9]><xml>
    for (const c of findAll(this.root, (x) => x.tag === '#comment-if')) {
      const body = c.attrs.body;
      const dp = /<o:DocumentProperties>([\s\S]*?)<\/o:DocumentProperties>/.exec(body);
      if (dp) {
        const g = (t: string) => { const m = new RegExp(`<o:${t}>([\\s\\S]*?)</o:${t}>`).exec(dp[1]); return m ? decodeEntities(m[1]) : undefined; };
        const p = this.wd.props;
        p.creator = g('Author') ?? p.creator; p.lastModifiedBy = g('LastAuthor'); p.keywords = g('Keywords') ?? p.keywords;
        p.description = g('Description') ?? p.description; p.subject = g('Subject'); p.company = g('Company'); p.manager = g('Manager');
        p.category = g('Category'); p.created = g('Created'); p.modified = g('LastSaved'); p.revision = g('Revision');
      }
      const cp = /<o:CustomDocumentProperties>([\s\S]*?)<\/o:CustomDocumentProperties>/.exec(body);
      if (cp) {
        const re = /<o:([\w.-]+)\s+dt:dt="(\w+)"[^>]*>([\s\S]*?)<\/o:\1>/g;
        let m: RegExpExecArray | null;
        while ((m = re.exec(cp[1]))) {
          const name = m[1].replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
          const v = decodeEntities(m[3]);
          this.wd.customProps.set(name, m[2] === 'boolean' ? v === '1' : /float|number|i4|int/.test(m[2]) ? Number(v) : v);
        }
      }
      const vars = /<w:DocumentVariables>([\s\S]*?)<\/w:DocumentVariables>/.exec(body);
      if (vars) {
        const re = /<w:([\w.-]+)>([\s\S]*?)<\/w:\1>/g;
        let m: RegExpExecArray | null;
        while ((m = re.exec(vars[1]))) this.wd.variables.set(m[1], decodeEntities(m[2]));
      }
    }
  }

  pageSetup() {
    const p = this.css.page;
    const s: SectionProps = this.wd.section;
    if (p.size) {
      const parts = p.size.split(/\s+/);
      const w = cssLen(parts[0]); const h = cssLen(parts[1]);
      if (w && h) { s.pageWidth = w; s.pageHeight = h; s.orientation = w > h ? 'landscape' : 'portrait'; }
      if (/landscape/.test(p.size)) s.orientation = 'landscape';
    }
    if (p.margin) {
      const m = p.margin.split(/\s+/).map((x) => cssLen(x));
      const [t, r, b, l] = [m[0], m[1] ?? m[0], m[2] ?? m[0], m[3] ?? m[1] ?? m[0]];
      if (t != null) s.marginTop = t; if (r != null) s.marginRight = r; if (b != null) s.marginBottom = b; if (l != null) s.marginLeft = l;
    }
    for (const k of ['top', 'right', 'bottom', 'left'] as const) {
      const v = cssLen(p['margin-' + k]);
      if (v != null) (s as any)['margin' + k[0].toUpperCase() + k.slice(1)] = v;
    }
    const hm = cssLen(p['mso-header-margin']); if (hm != null) s.header = hm;
    const fm = cssLen(p['mso-footer-margin']); if (fm != null) s.footer = fm;
  }

  /** Word HTML: p.MsoNormal, h1, p.MsoTitle … define the document's styles. */
  wordStyles() {
    const st = this.wd.styles;
    for (const r of this.css.rules) {
      const style = this.styleForSelector(r.sel.tag, r.sel.cls);
      if (!style) continue;
      const def = st.get(style);
      if (!def) continue;
      const base = def.basedOn ? st.resolveRun(def.basedOn) : st.docDefaults.rPr;
      const run = cssRun(r.decls, base.size || 11);
      delete run.link;
      Object.assign(def.rPr, run);
      const pa = cssPara(r.decls, run.size || base.size || 11);
      for (const [k, v] of Object.entries(pa)) if (v !== undefined && k !== 'tabs') (def.pPr as any)[k] = v;
    }
  }

  styleForSelector(tag: string | null, cls: string | null): string | null {
    const st = this.wd.styles;
    if (tag && /^h[1-6]$/.test(tag) && !cls) return 'Heading' + tag[1];
    if (!cls) return tag === 'p' && this.isWord ? null : null;
    let name = cls.replace(/^Mso/, '').replace(/Cx[A-Z]\w*$/, '');
    if (/^ListParagraph/.test(name)) name = 'ListParagraph';
    if (name === 'Normal' || name === 'NormalWeb' && false) return st.defaultParagraphStyleId();
    const found = st.find(name) || [...st.styles.values()].find((s) => s.name.replace(/\s+/g, '').toLowerCase() === name.toLowerCase() && s.type !== 'table');
    if (found) return found.id;
    if (this.isWord && /^Mso/.test(cls)) {
      const def = StyleSheetDefaultsFind(name);
      if (def) { st.add(JSON.parse(JSON.stringify(def))); return def.id; }
    }
    // Word turns every class that has a style rule into a style of its own
    if (this.isWord && /^[A-Za-z][\w-]*$/.test(name)) {
      const rule = this.css.rules.find((r) => r.sel.cls === cls && !r.sel.id);
      if (rule) {
        const isChar = rule.sel.tag === 'span' || (tag === 'span');
        const label = rule.decls['mso-style-name']?.replace(/^["']|["']$/g, '') ||
          (/^Mso/.test(cls) ? name.replace(/([a-z])([A-Z0-9])/g, '$1 $2') : name);
        const id = label.replace(/[^\p{L}\p{N}]/gu, '') || name;
        if (!st.get(id)) st.add({ id, name: label, type: isChar ? 'character' : 'paragraph', basedOn: isChar ? null : st.defaultParagraphStyleId(), next: null, link: null, rPr: {}, pPr: {}, custom: true } as any);
        return id;
      }
    }
    return null;
  }

  // -------------------------------------------------------------- blocks

  /** Process children of a block container. */
  blockChildren(el: HNode, ctx: Ctx) {
    for (const c of el.children) this.node(c, ctx);
  }

  node(c: HNode | string, ctx: Ctx) {
    if (typeof c === 'string') { this.text(c, ctx); return; }
    const tag = c.tag;
    if (tag === '#comment-if' || tag === 'head' || tag === 'script' || tag === 'style' || tag === 'title' || tag === 'meta' || tag === 'link' || tag === 'xml' || tag === 'noscript' || tag === 'template') return;
    if (tag === '#if') {
      if (/!supportLists|!supportFootnotes|!supportAnnotations|!supportMisalignedColumns|!supportEmptyParas/i.test(c.attrs.cond)) {
        if (/!supportEmptyParas/i.test(c.attrs.cond)) return;
        if (/!supportLists/i.test(c.attrs.cond) && !ctx.para.numId && !ctx.list) { /* keep the visible marker when the list wasn't recognised */ this.inlineChildren(c, ctx); }
        return;
      }
      if (/!vml|!mso/i.test(c.attrs.cond) || /^!/.test(c.attrs.cond)) this.inlineChildren(c, ctx);
      return;
    }
    const d = this.css.compute(c);
    if (d.display === 'none' || d['mso-element'] === 'footnote-list' || d['mso-element'] === 'endnote-list' || /mso-element:\s*(footnote|endnote|comment|header|footer)/.test(c.attrs.style || '')) return;
    if (d['mso-element'] === 'field-begin' || d['mso-element'] === 'field-separator' || d['mso-element'] === 'field-end') return;
    switch (tag) {
      case 'br': {
        const pb = d['page-break-before'] || d['break-before'] || '';
        if (/always|page/.test(pb)) { this.b.text('\x0c', this.marks(ctx)); return; }
        this.b.text('\x0b', this.marks(ctx));
        return;
      }
      case 'img': this.image(c, d, ctx); return;
      case 'hr': this.endBlock(ctx); this.b.endPara({ styleId: ctx.styleId || null }); return;
      case 'table': this.table(c, d, ctx); return;
      case 'ul': case 'ol': case 'menu': case 'dir': this.list(c, d, ctx); return;
      case 'a': this.anchor(c, d, ctx); return;
      case 'o:p':
        // Word writes <o:p>&nbsp;</o:p> to keep empty paragraphs open: that is not content
        if (c.children.every((x) => typeof x === 'string' && /^[\s\u00a0]*$/.test(x))) return;
        this.inlineChildren(c, ctx); return;
    }
    if (BLOCK.has(tag) || d.display === 'block' && tag !== 'span') { this.block(c, d, ctx); return; }
    this.inline(c, d, ctx);
  }

  /** End the current paragraph if it has content. */
  endBlock(ctx: Ctx) {
    if (this.b.hasInline) this.b.endPara(this.paraAttrs(ctx));
  }

  paraAttrs(ctx: Ctx): Partial<ParaAttrs> {
    const st = this.wd.styles;
    const styleId = ctx.styleId || null;
    const base = st.resolvePara(styleId);
    const a: Partial<ParaAttrs> = { styleId };
    for (const [k, v] of Object.entries(ctx.para)) {
      if (v === undefined || v === null) continue;
      if (k === 'numId' || k === 'ilvl') { (a as any)[k] = v; continue; }
      const bv = (base as any)[k];
      const dflt: Record<string, any> = { align: 'left', indLeft: 0, indRight: 0, indFirst: 0, spBefore: 0, spAfter: 0, line: 240, lineRule: 'auto' };
      if (v !== (bv ?? dflt[k])) (a as any)[k] = v;
    }
    if (a.line !== undefined && a.lineRule === undefined) a.lineRule = (ctx.para.lineRule as any) || 'auto';
    if (ctx.list) {
      a.numId = ctx.list.numId;
      a.ilvl = ctx.list.ilvl;
      const lvl = this.wd.numbering.level(a.numId, a.ilvl);
      if (lvl && a.indLeft === lvl.indLeft) delete a.indLeft;
      if (lvl && lvl.hanging != null && a.indFirst === -lvl.hanging) delete a.indFirst;
    }
    return a;
  }

  block(el: HNode, d: Decls, ctx: Ctx) {
    this.endBlock(ctx);
    const inner = this.childCtx(el, d, ctx, true);
    // Word lists: mso-list: l0 level1 lfo1
    const ml = /l(\d+)\s+level(\d+)\s+lfo(\d+)/.exec(d['mso-list'] || '');
    if (ml) inner.list = { numId: this.msoList(ml[1], ml[3]), ilvl: +ml[2] - 1 };
    else if (el.tag !== 'li' && el.tag !== 'p' && el.tag !== 'div' && ctx.list) inner.list = null;
    if (el.tag === 'p' && ctx.list && !ml) inner.list = ctx.list;
    const startLen = this.b.tableDepth;
    this.blockChildren(el, inner);
    void startLen;
    if (this.b.hasInline || (el.tag === 'p' || /^h[1-6]$/.test(el.tag) || el.tag === 'li')) {
      if (!this.b.hasInline && el.tag === 'p' && !el.children.length && false) return;
      this.b.endPara(this.paraAttrs(inner));
    }
    // a list item's following paragraphs are not numbered
    if (el.tag === 'li' && ctx.list) ctx.list = { ...ctx.list };
  }

  childCtx(el: HNode, d: Decls, ctx: Ctx, isBlock: boolean): Ctx {
    const run: RunFmt = { ...ctx.run, ...this.semanticRun(el), ...cssRun(d, ctx.size) };
    const size = run.size || ctx.size;
    const out: Ctx = { run, para: isBlock ? {} : ctx.para, pre: ctx.pre || el.tag === 'pre' || /pre/.test(d['white-space'] || ''), list: ctx.list, size, styleId: ctx.styleId, inTh: ctx.inTh };
    if (isBlock) {
      const sid = this.styleOf(el);
      if (sid) out.styleId = sid === this.wd.styles.defaultParagraphStyleId() ? null : sid;
      // inherited paragraph properties
      if (ctx.para.align && !d['text-align']) out.para.align = ctx.para.align;
      Object.assign(out.para, cssPara(d, size));
      if (el.attrs.align) out.para.align = el.attrs.align === 'middle' ? 'center' : (el.attrs.align as any);
      if (el.tag === 'center') out.para.align = 'center';
      // style-level run props should not become direct formatting: drop those equal to the style's
      const sr = this.wd.styles.resolveRun(out.styleId);
      for (const k of RUN_PROP_KEYS) if ((run as any)[k] !== undefined && (run as any)[k] === (sr as any)[k]) delete (run as any)[k];
    }
    return out;
  }

  styleOf(el: HNode): string | null {
    const cls = (el.attrs.class || '').split(/\s+/).filter(Boolean);
    for (const c of cls) { const s = this.styleForSelector(el.tag, c); if (s) return s; }
    if (/^h[1-6]$/.test(el.tag)) return 'Heading' + el.tag[1];
    if (el.tag === 'pre') return 'HTMLPreformatted';
    if (el.tag === 'blockquote') return 'Quote';
    if (el.tag === 'li') return 'ListParagraph';
    if (el.tag === 'p' || el.tag === 'div') return null;
    return null;
  }

  semanticRun(el: HNode): RunFmt {
    switch (el.tag) {
      case 'b': case 'strong': return { bold: true };
      case 'i': case 'em': case 'cite': case 'dfn': case 'var': return { italic: true };
      case 'u': case 'ins': return { underline: 'single' };
      case 's': case 'strike': case 'del': return { strike: true };
      case 'sup': return { vertAlign: 'superscript' };
      case 'sub': return { vertAlign: 'subscript' };
      case 'code': case 'tt': case 'kbd': case 'samp': return { font: 'Courier New' };
      case 'mark': return { highlight: 'yellow' };
      case 'th': return { bold: true };
      case 'font': {
        const r: RunFmt = {};
        if (el.attrs.face) r.font = firstFont(el.attrs.face);
        if (el.attrs.color) { const c = cssColorToHex(el.attrs.color); if (c) r.color = c.toUpperCase(); }
        if (el.attrs.size) { const n = parseInt(el.attrs.size, 10); if (n >= 1 && n <= 7) r.size = HTML_FONT_SIZE[/^[+-]/.test(el.attrs.size) ? Math.min(7, Math.max(1, 3 + n)) : n]; }
        return r;
      }
    }
    return {};
  }

  marks(ctx: Ctx): readonly Mark[] {
    return fmtMarks(this.relRun(ctx));
  }

  /** Run formatting relative to the paragraph style. */
  relRun(ctx: Ctx): RunFmt {
    const sr = this.wd.styles.resolveRun(ctx.styleId);
    const r: RunFmt = {};
    for (const k of RUN_PROP_KEYS) {
      const v = (ctx.run as any)[k];
      if (v === undefined) continue;
      const bv = (sr as any)[k];
      const falsy = (x: any) => x === false || x === undefined || x === 'none' || x === 'baseline' || x === 'auto';
      if (v !== bv && !(falsy(v) && falsy(bv))) (r as any)[k] = v;
    }
    if (ctx.run.link) r.link = ctx.run.link;
    if (ctx.run.cstyle) r.cstyle = ctx.run.cstyle;
    return r;
  }

  inline(el: HNode, d: Decls, ctx: Ctx) {
    const inner = this.childCtx(el, d, ctx, false);
    // Word: <span style='mso-tab-count:2'>&nbsp;&nbsp; </span>
    const tabs = d['mso-tab-count'];
    if (tabs) { this.ensureStarted(ctx); this.b.text('\t'.repeat(parseInt(tabs, 10) || 1), this.marks(inner)); return; }
    if (d['mso-field-code'] !== undefined) return;
    const cls = el.attrs.class || '';
    if (/^ListLabel/.test(cls) && ctx.list) return; // LibreOffice list markers
    if (cls === 'odfLiEnd') { this.afterLiEnd = true; return; } // LibreOffice: a filler &nbsp; follows
    if (el.tag === 'span' && /^Mso\w+/.test(cls) && !/MsoFootnoteReference|MsoEndnoteReference|MsoHyperlink|MsoCommentReference/.test(cls)) {
      const s = this.wd.styles.find(cls.replace(/^Mso/, ''));
      if (s && s.type === 'character') inner.run = { ...inner.run, cstyle: s.id };
    }
    this.inlineChildren(el, inner);
  }

  inlineChildren(el: HNode, ctx: Ctx) {
    for (const c of el.children) this.node(c, ctx);
  }

  ensureStarted(ctx: Ctx) { void ctx; }

  afterLiEnd = false;

  text(s: string, ctx: Ctx) {
    if (this.afterLiEnd) {
      if (/^[\s\u00a0]*$/.test(s)) return;
      this.afterLiEnd = false;
    }
    if (!ctx.pre) {
      s = s.replace(/[\t\n\r\f ]+/g, ' ');
      if (!this.b.hasInline) s = s.replace(/^ +/, '');
      if (!s) return;
    } else {
      s = s.replace(/\r\n?/g, '\n');
      const lines = s.split('\n');
      this.b.pre = true;
      lines.forEach((line, i) => {
        if (i > 0) this.b.endPara(this.paraAttrs(ctx));
        if (line) this.b.text(line, this.marks(ctx));
      });
      this.b.pre = false;
      return;
    }
    if (this.b.tableDepth && !this.b.inCell && !s.trim()) return;
    this.b.text(s, this.marks(ctx));
  }

  anchor(el: HNode, d: Decls, ctx: Ctx) {
    const style = el.attrs.style || '';
    const fn = /mso-(footnote|endnote)-id:\s*(\w+)/.exec(style);
    if (fn) { this.footnoteRef(fn[1] as any, fn[2], ctx); return; }
    const name = el.attrs.name || el.attrs.id;
    const href = el.attrs.href;
    // back-references inside notes
    if (href && /^#_(ftn|edn)ref\d+/.test(href)) return;
    if (name && !/^_(ftn|edn)\d+$/.test(name)) {
      if (!href) { this.b.bookmark(name, 'start'); this.inlineChildren(el, ctx); this.b.bookmark(name, 'end'); return; }
      this.b.bookmark(name, 'start');
      this.b.bookmark(name, 'end');
    }
    if (href !== undefined) {
      const inner = this.childCtx(el, d, ctx, false);
      const anchor = href.startsWith('#') ? decodeURIComponent(href.slice(1)) : null;
      inner.run = { ...inner.run, link: anchor ? { href: '', anchor } : { href, anchor: null } };
      if (!inner.run.cstyle && this.wd.styles.find('Hyperlink')) {
        // links look like links via the Hyperlink character style, like Word
        inner.run.cstyle = this.wd.styles.find('Hyperlink')!.id;
        const hr = this.wd.styles.resolveRun(ctx.styleId, inner.run.cstyle);
        for (const k of ['color', 'underline'] as const) if ((inner.run as any)[k] === (hr as any)[k]) delete (inner.run as any)[k];
      }
      this.inlineChildren(el, inner);
      return;
    }
    this.inlineChildren(el, ctx);
  }

  footnoteRef(kind: 'footnote' | 'endnote', id: string, ctx: Ctx) {
    const div = this.footnotes.get(id);
    const num = id.replace(/\D/g, '') || String(this.wd.footnotes.size + 1);
    if (div) {
      const sub = new HtmlReader('', this.opts);
      sub.wd = this.wd; sub.css = this.css; sub.isWord = this.isWord; sub.msoLists = this.msoLists; sub.root = this.root;
      sub.blockChildren(div, { run: {}, para: {}, pre: false, list: null, size: this.baseSize(), styleId: null });
      const tmp = new WordDocument();
      tmp.setContentWithMarkers(sub.b.finish());
      (kind === 'footnote' ? this.wd.footnotes : this.wd.endnotes).set(num, tmp.doc);
    }
    this.b.footnoteRef(num, kind, this.relRun({ ...ctx, run: { ...ctx.run, vertAlign: undefined } }));
  }

  image(el: HNode, d: Decls, ctx: Ctx) {
    const src = el.attrs.src || '';
    if (!src) return;
    let data: Uint8Array | null = null;
    let mime: string | undefined;
    const du = src.startsWith('data:') ? parseDataUrl(src) : null;
    if (du) { data = du.data; mime = du.mime; }
    else if (this.opts.loadResource) {
      const r = this.opts.loadResource(src);
      if (r) { data = r.data; mime = r.mime; }
    }
    const px = (v: string | undefined) => { if (!v) return null; const t = cssLen(/^\d+(\.\d+)?$/.test(v) ? v + 'px' : v); return t ? t / 20 : null; };
    let w = px(d.width) ?? px(el.attrs.width);
    let h = px(d.height) ?? px(el.attrs.height);
    const alt = el.attrs.alt || el.attrs.title || '';
    if (data) {
      const sz = imageSize(data);
      if (sz && (!w || !h)) {
        if (w && !h) h = (w * sz.h) / sz.w; else if (h && !w) w = (h * sz.w) / sz.h; else { w = sz.w * 0.75; h = sz.h * 0.75; }
      }
      this.b.image('', w, h, { ...imageAttrs(data, sniffImageType(data) || mime), alt }, this.relRun(ctx));
    } else if (/^https?:/i.test(src)) {
      this.b.image(src, w, h, { alt, contentType: null, placeholder: false }, this.relRun(ctx));
    } else {
      this.b.image('', w || 72, h || 72, { alt: alt || src, placeholder: true }, this.relRun(ctx));
    }
  }

  // -------------------------------------------------------------- lists

  msoList(l: string, lfo: string): string {
    const key = `l${l}|${lfo}`;
    let numId = this.msoLists.get(key);
    if (numId) return numId;
    const nb = this.wd.numbering;
    const absKey = 'html-l' + l;
    if (!nb.abstracts.has(absKey)) {
      const levels: NumLevel[] = [];
      const defs = this.css.lists.get('l' + l) || new Map();
      for (let i = 0; i < 9; i++) {
        const dd = defs.get(i + 1) || {};
        const fmt = MSO_LIST_FMT[dd['mso-level-number-format'] || ''] || (dd['mso-level-number-format'] ? 'decimal' : i === 0 && !defs.size ? 'bullet' : 'decimal');
        let text = (dd['mso-level-text'] || (fmt === 'bullet' ? '•' : `%${i + 1}.`)).replace(/^["']|["']$/g, '').replace(/\\(.)/g, '$1');
        text = decodeCssEscapes(text);
        const ml = cssLen(dd['margin-left']);
        const ti = cssLen(dd['text-indent']);
        const font = dd['font-family'] ? firstFont(dd['font-family']) : undefined;
        levels.push({ ilvl: i, start: parseInt(dd['mso-level-start-at'] || '1', 10) || 1, numFmt: fmt, lvlText: text, jc: dd['mso-level-number-position'] === 'right' ? 'right' : 'left', indLeft: ml ?? 720 * (i + 1), hanging: ti != null && ti < 0 ? -ti : 360, suff: dd['mso-level-tab-stop'] === 'none' ? 'space' : 'tab', rPr: font ? { font } : {} });
      }
      nb.abstracts.set(absKey, { id: absKey, levels, multiLevelType: 'hybridMultilevel' });
    }
    numId = String(nb.nums.size + 1);
    while (nb.nums.has(numId)) numId = String(+numId + 1);
    nb.nums.set(numId, { id: numId, abstractId: absKey, startOverrides: {} });
    this.msoLists.set(key, numId);
    return numId;
  }

  list(el: HNode, d: Decls, ctx: Ctx) {
    this.endBlock(ctx);
    const nb = this.wd.numbering;
    const ordered = el.tag === 'ol';
    const ilvl = ctx.list ? Math.min(8, ctx.list.ilvl + 1) : 0;
    let numId = ctx.list?.numId;
    if (!numId) numId = nb.createList(ordered ? 'number' : 'bullet');
    const abs = nb.abstracts.get(nb.nums.get(numId)!.abstractId)!;
    const lvl = abs.levels[ilvl];
    const key = numId + ':' + ilvl;
    if (lvl && !this.listLevelsSet.has(key)) {
      this.listLevelsSet.add(key);
      const lst = d['list-style-type'] || (d['list-style'] || '').split(/\s+/)[0];
      const fmt = (lst && CSS_LIST[lst]) || (ordered ? OL_TYPE[el.attrs.type || '1'] || 'decimal' : 'bullet');
      lvl.numFmt = fmt;
      lvl.lvlText = fmt === 'bullet' ? BULLETS[lst || ''] || ['•', 'o', '▪'][ilvl % 3] : `%${ilvl + 1}.`;
      if (fmt === 'bullet') lvl.rPr = lvl.lvlText === 'o' ? { font: 'Courier New' } : {};
      if (el.attrs.start) lvl.start = parseInt(el.attrs.start, 10) || 1;
    } else if (lvl && ctx.list === null && el.attrs.start) {
      numId = nb.restart(numId, ilvl, parseInt(el.attrs.start, 10) || 1);
    }
    const inner: Ctx = { ...ctx, run: { ...ctx.run, ...cssRun(d, ctx.size) }, list: { numId, ilvl }, para: {} };
    for (const c of el.children) {
      if (typeof c === 'string') { if (c.trim()) this.text(c, inner); continue; }
      if (c.tag === 'li') this.listItem(c, inner);
      else this.node(c, inner);
    }
    this.endBlock(inner);
  }

  listItem(li: HNode, ctx: Ctx) {
    this.endBlock(ctx);
    const d = this.css.compute(li);
    const inner = this.childCtx(li, d, ctx, true);
    if (!inner.styleId) inner.styleId = this.wd.styles.find('List Paragraph')?.id || null;
    inner.list = ctx.list;
    let first = true;
    for (const c of li.children) {
      if (typeof c !== 'string' && (c.tag === 'p' || c.tag === 'div') ) {
        if (this.b.hasInline) { this.b.endPara(this.paraAttrs(inner)); first = false; }
        const pd = this.css.compute(c);
        const pctx = this.childCtx(c, pd, inner, true);
        pctx.styleId = pctx.styleId || inner.styleId;
        pctx.list = first ? inner.list : null;
        if (!first) pctx.para.indLeft = this.wd.numbering.level(inner.list!.numId, inner.list!.ilvl)?.indLeft;
        this.inlineChildren(c, pctx);
        this.b.endPara(this.paraAttrs(pctx));
        first = false;
        continue;
      }
      if (typeof c !== 'string' && (c.tag === 'ul' || c.tag === 'ol')) {
        if (this.b.hasInline || first) { this.b.endPara(this.paraAttrs(first ? inner : { ...inner, list: null })); first = false; }
        this.list(c, this.css.compute(c), inner);
        continue;
      }
      this.node(c, first ? inner : { ...inner, list: null });
    }
    if (this.b.hasInline || first) this.b.endPara(this.paraAttrs(first ? inner : { ...inner, list: null }));
  }

  // -------------------------------------------------------------- tables

  table(el: HNode, d: Decls, ctx: Ctx) {
    this.endBlock(ctx);
    const border = el.attrs.border && el.attrs.border !== '0' ? true : /solid|double|dotted|dashed/.test(d.border || d['border-top'] || '') ? true : null;
    const align = el.attrs.align === 'center' || (d['margin-left'] === 'auto' && d['margin-right'] === 'auto') ? 'center' : el.attrs.align === 'right' ? 'right' : null;
    const caption = findChild(el, 'caption');
    if (caption) { const cctx = this.childCtx(caption, this.css.compute(caption), ctx, true); cctx.styleId = this.wd.styles.find('Caption')?.id || null; this.inlineChildren(caption, cctx); this.b.endPara(this.paraAttrs(cctx)); }
    const widthTw = cssLen(d.width) || (el.attrs.width && /^\d+$/.test(el.attrs.width) ? +el.attrs.width * 15 : null);
    this.b.startTable({ borders: border ?? false, align, widthTw: widthTw && widthTw > 0 && !/%/.test(d.width || el.attrs.width || '') ? widthTw : null });
    const rows: HNode[] = [];
    const collect = (n: HNode) => { for (const c of n.children) if (typeof c !== 'string') { if (c.tag === 'tr') rows.push(c); else if (c.tag === 'thead' || c.tag === 'tbody' || c.tag === 'tfoot') collect(c); } };
    collect(el);
    const tctx: Ctx = { ...ctx, list: null, para: {} };
    let anyBorder = !!border;
    for (const tr of rows) {
      this.b.startRow();
      const trd = this.css.compute(tr);
      for (const c of tr.children) {
        if (typeof c === 'string' || (c.tag !== 'td' && c.tag !== 'th')) continue;
        const cd = { ...trd, ...this.css.compute(c) };
        if (/solid|double|dotted|dashed/.test(cd.border || cd['border-top'] || cd['border-bottom'] || '')) anyBorder = true;
        const bg = c.attrs.bgcolor || cd['background-color'] || cd.background;
        const bgHex = bg ? cssColorToHex(bg.split(/\s+/)[0]) : null;
        const va = c.attrs.valign || cd['vertical-align'];
        const w = cssLen(cd.width) || (c.attrs.width && /^\d+$/.test(c.attrs.width) ? +c.attrs.width * 15 : null);
        this.b.startCell({
          colspan: parseInt(c.attrs.colspan || '1', 10) || 1, rowspan: parseInt(c.attrs.rowspan || '1', 10) || 1,
          background: bgHex && bgHex !== 'ffffff' ? bgHex.toUpperCase() : null, valign: va === 'middle' || va === 'center' ? 'center' : va === 'bottom' ? 'bottom' : null,
          widthTw: w && !/%/.test(cd.width || c.attrs.width || '') ? w : null,
        });
        const cctx = this.childCtx(c, cd, { ...tctx, run: { ...tctx.run, ...(c.tag === 'th' ? { bold: true } : {}) } }, true);
        this.blockChildren(c, cctx);
        if (this.b.hasInline) this.b.endPara(this.paraAttrs(cctx));
        this.b.endCell();
      }
      this.b.endRow();
    }
    // borders found on cells
    (this.b as any).tables[(this.b as any).tables.length - 1].attrs.borders = anyBorder || border === null && false;
    this.b.endTable();
  }
}

function findChild(el: HNode, tag: string): HNode | null {
  for (const c of el.children) if (typeof c !== 'string' && c.tag === tag) return c;
  return null;
}

function decodeCssEscapes(s: string): string {
  return s.replace(/\\([0-9a-f]{1,6})\s?/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)));
}

function StyleSheetDefaultsFind(name: string): StyleDef | undefined {
  return StyleSheet.defaults().find(name);
}

// ================================================================== writer

const escH = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const pt = (tw: number) => `${Math.round(twipToPt(tw) * 100) / 100}pt`;

function runCssText(r: RunProps): string {
  const s: string[] = [];
  if (r.font) s.push(`font-family:"${r.font.replace(/"/g, '')}"`);
  if (r.size) s.push(`font-size:${r.size}pt`);
  if (r.bold !== undefined) s.push(`font-weight:${r.bold ? 'bold' : 'normal'}`);
  if (r.italic !== undefined) s.push(`font-style:${r.italic ? 'italic' : 'normal'}`);
  const deco: string[] = [];
  if (r.underline && r.underline !== 'none') deco.push('underline');
  if (r.strike || r.dstrike) deco.push('line-through');
  if (deco.length) s.push(`text-decoration:${deco.join(' ')}`);
  else if (r.underline === 'none' || r.strike === false) s.push('text-decoration:none');
  if (r.underline === 'double') s.push('text-underline:double');
  if (r.color && r.color !== 'auto') s.push(`color:#${r.color}`);
  if (r.highlight && r.highlight !== 'none') s.push(`background:${highlightToCss(r.highlight)};mso-highlight:${highlightToCss(r.highlight)}`);
  else if (r.shade) s.push(`background:#${r.shade}`);
  if (r.vertAlign === 'superscript') s.push('vertical-align:super');
  else if (r.vertAlign === 'subscript') s.push('vertical-align:sub');
  if (r.caps !== undefined) s.push(`text-transform:${r.caps ? 'uppercase' : 'none'}`);
  if (r.smallCaps !== undefined) s.push(`font-variant:${r.smallCaps ? 'small-caps' : 'normal'}`);
  if (r.hidden) s.push('display:none;mso-hide:all');
  if (r.spacing) s.push(`letter-spacing:${twipToPt(r.spacing)}pt`);
  return s.join(';');
}

function paraCssText(p: ParaProps & Partial<ParaAttrs>, full = false): string {
  const s: string[] = [];
  if (p.align) s.push(`text-align:${p.align}`);
  if (full || p.spBefore != null) s.push(`margin-top:${pt(p.spBefore || 0)}`);
  if (full || p.indRight != null) s.push(`margin-right:${pt(p.indRight || 0)}`);
  if (full || p.spAfter != null) s.push(`margin-bottom:${pt(p.spAfter || 0)}`);
  if (full || p.indLeft != null) s.push(`margin-left:${pt(p.indLeft || 0)}`);
  if (p.indFirst != null && (full || p.indFirst)) s.push(`text-indent:${pt(p.indFirst)}`);
  if (p.line != null) {
    const rule = p.lineRule || 'auto';
    if (rule === 'auto') s.push(`line-height:${Math.round((p.line / 240) * 100)}%`);
    else s.push(`line-height:${pt(p.line)}${rule === 'exact' ? ';mso-line-height-rule:exactly' : ''}`);
  }
  if (p.keepNext) s.push('page-break-after:avoid');
  if (p.keepLines) s.push('page-break-inside:avoid');
  if (p.pageBreakBefore) s.push('page-break-before:always');
  if (p.shading) s.push(`background:#${p.shading}`);
  return s.join(';');
}

const MSO_FMT: Record<string, string> = { bullet: 'bullet', lowerLetter: 'alpha-lower', upperLetter: 'alpha-upper', lowerRoman: 'roman-lower', upperRoman: 'roman-upper', decimalZero: 'arabic-leading-zero', none: 'none' };

export interface HtmlWriteOptions {
  /** Called for each embedded image: return the URL to use (MHT parts); default: data URI. */
  imageUrl?: (data: Uint8Array, mime: string, index: number) => string;
  /** Word "filtered" HTML: no Office-specific markup. */
  filtered?: boolean;
}

export class HtmlWriter {
  counter: ListCounter;
  classOf = new Map<string, string>();
  absIdx = new Map<string, number>();
  lfoIdx = new Map<string, number>();
  images = 0;
  notes: string[] = [];
  noteNo = { footnote: 0, endnote: 0 };

  constructor(private wd: WordDocument, private opts: HtmlWriteOptions = {}) {
    this.counter = new ListCounter(wd.numbering);
  }

  styleClass(s: StyleDef): string {
    if (this.classOf.has(s.id)) return this.classOf.get(s.id)!;
    const pas = s.name.split(/\s+/).map((x) => x.charAt(0).toUpperCase() + x.slice(1)).join('').replace(/[^A-Za-z0-9_-]/g, '');
    const cls = s.builtIn !== false ? 'Mso' + pas : pas || s.id;
    this.classOf.set(s.id, cls);
    return cls;
  }

  css(): string {
    const st = this.wd.styles;
    const rules: string[] = [];
    const sec = this.wd.section;
    for (const s of st.styles.values()) {
      if (s.type === 'paragraph') {
        const r = st.resolveRun(s.id);
        const p = st.resolvePara(s.id);
        const sel = /^Heading[1-6]$/.test(s.id) ? `h${s.id.slice(-1)}` : `p.${this.styleClass(s)}, li.${this.styleClass(s)}, div.${this.styleClass(s)}`;
        rules.push(`${sel}\n\t{${this.opts.filtered ? '' : `mso-style-name:"${s.name}";`}${paraCssText(p, true)};${runCssText(r)}}`);
      } else if (s.type === 'character') {
        const r: RunProps = {};
        for (const c of st.chain(s.id)) Object.assign(r, c.rPr);
        rules.push(`span.${this.styleClass(s)}\n\t{${this.opts.filtered ? '' : `mso-style-name:"${s.name}";`}${runCssText(r)}}`);
      }
    }
    rules.push(`@page WordSection1\n\t{size:${pt(sec.pageWidth)} ${pt(sec.pageHeight)};margin:${pt(sec.marginTop)} ${pt(sec.marginRight)} ${pt(sec.marginBottom)} ${pt(sec.marginLeft)};mso-header-margin:${pt(sec.header)};mso-footer-margin:${pt(sec.footer)};}`);
    rules.push('div.WordSection1\n\t{page:WordSection1;}');
    // lists
    let li = 0;
    for (const a of this.wd.numbering.abstracts.values()) {
      const n = li++;
      this.absIdx.set(a.id, n);
      rules.push(`@list l${n}\n\t{mso-list-type:${a.multiLevelType === 'multilevel' ? 'multilevel' : 'hybrid'};}`);
      for (const l of a.levels) {
        const text = l.numFmt === 'bullet' ? l.lvlText : l.lvlText.replace(/%(\d)/g, '%$1');
        rules.push(`@list l${n}:level${l.ilvl + 1}\n\t{mso-level-number-format:${MSO_FMT[l.numFmt] || 'arabic'};mso-level-text:"${text.replace(/["\\]/g, '\\$&')}";mso-level-start-at:${l.start};mso-level-tab-stop:none;mso-level-number-position:${l.jc === 'right' ? 'right' : 'left'};margin-left:${pt(l.indLeft || 0)};text-indent:${pt(-(l.hanging || 0))};${l.rPr?.font ? `font-family:"${l.rPr.font}";` : ''}}`);
      }
    }
    let lfo = 1;
    for (const num of this.wd.numbering.nums.values()) this.lfoIdx.set(num.id, lfo++);
    rules.push('ol\n\t{margin-bottom:0cm;}\nul\n\t{margin-bottom:0cm;}');
    return rules.join('\n');
  }

  write(): string {
    const wd = this.wd;
    const css = this.css();
    const doc = insertBookmarkMarkers(wd.doc, wd.bookmarks);
    const body: string[] = [];
    this.blocks(doc, body);
    const p = wd.props;
    const xmlProps = this.opts.filtered ? '' : `<!--[if gte mso 9]><xml>
<o:DocumentProperties>${p.creator ? `<o:Author>${escH(p.creator)}</o:Author>` : ''}${p.lastModifiedBy ? `<o:LastAuthor>${escH(p.lastModifiedBy)}</o:LastAuthor>` : ''}${p.subject ? `<o:Subject>${escH(p.subject)}</o:Subject>` : ''}${p.keywords ? `<o:Keywords>${escH(p.keywords)}</o:Keywords>` : ''}${p.description ? `<o:Description>${escH(p.description)}</o:Description>` : ''}${p.company ? `<o:Company>${escH(p.company)}</o:Company>` : ''}${p.created ? `<o:Created>${escH(p.created)}</o:Created>` : ''}${p.modified ? `<o:LastSaved>${escH(p.modified)}</o:LastSaved>` : ''}</o:DocumentProperties>
${wd.customProps.size ? `<o:CustomDocumentProperties>${[...wd.customProps].map(([k, v]) => { const tag = k.replace(/[^A-Za-z0-9_.-]/g, (c) => `_x${c.charCodeAt(0).toString(16).padStart(4, '0')}_`); const t = typeof v === 'boolean' ? 'boolean' : typeof v === 'number' ? 'float' : 'string'; return `<o:${tag} dt:dt="${t}">${escH(typeof v === 'boolean' ? (v ? '1' : '0') : String(v))}</o:${tag}>`; }).join('')}</o:CustomDocumentProperties>` : ''}
${wd.variables.size ? `<w:WordDocument><w:DocumentVariables>${[...wd.variables].filter(([k]) => /^[A-Za-z_][\w.-]*$/.test(k)).map(([k, v]) => `<w:${k}>${escH(v)}</w:${k}>`).join('')}</w:DocumentVariables></w:WordDocument>` : ''}
</xml><![endif]-->`;
    const notes = this.notes.length ? `<div style='mso-element:footnote-list'><br clear=all><hr align=left size=1 width="33%">${this.notes.join('\n')}</div>` : '';
    return `<html xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns:dt="uuid:C2F41010-65B3-11d1-A29F-00AA00C14882" xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta http-equiv=Content-Type content="text/html; charset=utf-8">
<meta name=ProgId content=Word.Document>
<meta name=Generator content="NewWord">
<title>${escH(p.title || '')}</title>
${xmlProps}
<style>
<!--
${css}
-->
</style>
</head>
<body lang=TR style='tab-interval:${pt(wd.settings.defaultTabStop)};word-wrap:break-word'>
<div class=WordSection1>
${body.join('\n')}
${notes}
</div>
</body>
</html>
`;
  }

  blocks(container: PMNode, out: string[]) {
    container.forEach((b) => {
      if (b.type.name === 'paragraph') out.push(this.paragraph(b));
      else if (b.type.name === 'table') out.push(this.table(b));
    });
  }

  paragraph(p: PMNode): string {
    const st = this.wd.styles;
    const a = p.attrs as ParaAttrs;
    const style = st.get(a.styleId) || st.get(st.defaultParagraphStyleId())!;
    const heading = /^Heading([1-6])$/.exec(style?.id || '');
    const tag = heading ? `h${heading[1]}` : 'p';
    const direct: any = {};
    for (const k of ['align', 'indLeft', 'indRight', 'indFirst', 'spBefore', 'spAfter', 'line', 'lineRule', 'keepNext', 'keepLines', 'pageBreakBefore', 'shading'] as const) if (a[k] != null) direct[k] = a[k];
    if (direct.line != null && !direct.lineRule) direct.lineRule = 'auto';
    let css = paraCssText(direct);
    let marker = '';
    const resolved = st.resolvePara(style?.id);
    const numId = a.numId ?? resolved.numId;
    if (numId && numId !== '0') {
      const ilvl = a.ilvl ?? resolved.ilvl ?? 0;
      const num = this.wd.numbering.nums.get(numId);
      const lvl = this.wd.numbering.level(numId, ilvl);
      const m = this.counter.next(numId, ilvl);
      if (num && lvl && m != null) {
        const l = this.absIdx.get(num.abstractId) ?? 0;
        const indLeft = direct.indLeft ?? lvl.indLeft ?? 720;
        const hang = lvl.hanging ?? 360;
        css = [css, `margin-left:${pt(indLeft)}`, `text-indent:${pt(direct.indFirst ?? -hang)}`, this.opts.filtered ? '' : `mso-list:l${l} level${ilvl + 1} lfo${this.lfoIdx.get(numId)}`].filter(Boolean).join(';');
        const font = lvl.rPr?.font ? ` style='font-family:"${lvl.rPr.font}"'` : '';
        // Word writes Symbol/Wingdings bullets as the font's own code (U+F0B7 → "·" in Symbol)
        const shown = lvl.numFmt === 'bullet' ? (lvl.lvlText || '•').replace(/[\uf020-\uf0ff]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xf000)) : m;
        const inner = `<span${font}>${escH(shown)}<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span></span>`;
        marker = this.opts.filtered ? inner : `<![if !supportLists]>${inner}<![endif]>`;
      }
    }
    const cls = heading ? '' : ` class=${this.styleClass(style)}`;
    const content = this.inlines(p, style?.id || null);
    return `<${tag}${cls}${css ? ` style='${css}'` : ''}>${marker}${content || (this.opts.filtered ? '&nbsp;' : '<o:p>&nbsp;</o:p>')}</${tag}>`;
  }

  inlines(p: PMNode, styleId: string | null): string {
    const out: string[] = [];
    let link: Mark | null = null;
    const closeLink = () => { if (link) { out.push('</a>'); link = null; } };
    // a bookmark whose range lies inside this paragraph and crosses no link becomes <a name>…</a>
    const kids: PMNode[] = [];
    p.forEach((n) => { kids.push(n); });
    const wrap = new Set<number>();
    let openBm: string | null = null;
    kids.forEach((n, i) => {
      if (n.type.name !== 'bookmark' || n.attrs.kind !== 'start') return;
      const j = kids.findIndex((m, k) => k > i && m.type.name === 'bookmark' && m.attrs.kind === 'end' && m.attrs.name === n.attrs.name);
      if (j < 0) return;
      const inner = kids.slice(i + 1, j);
      if (inner.some((m) => m.type.name === 'bookmark' || m.marks.some((mk) => mk.type.name === 'link'))) return;
      if (i > 0 && kids[i - 1].marks.some((mk) => mk.type.name === 'link') && kids[j + 1]?.marks.some((mk) => mk.type.name === 'link')) return;
      wrap.add(i); wrap.add(j);
    });
    kids.forEach((n, idx) => {
      const lm = n.marks.find((m) => m.type.name === 'link') || null;
      if (link && (!lm || !lm.eq(link))) closeLink();
      if (lm && !link) {
        link = lm;
        const href = lm.attrs.href || (lm.attrs.anchor ? '#' + lm.attrs.anchor : '');
        out.push(`<a href="${escH(href)}">`);
      }
      const r: RunProps = {};
      let cs: string | null = null;
      for (const m of n.marks) {
        if (m.type.name === 'link') continue;
        if (m.type.name === 'cstyle') { cs = m.attrs.val; continue; }
        (r as any)[m.type.name] = m.attrs.val;
      }
      const css = runCssText(r);
      const csDef = cs ? this.wd.styles.get(cs) : null;
      const open = csDef || css ? `<span${csDef ? ` class=${this.styleClass(csDef)}` : ''}${css ? ` style='${css}'` : ''}>` : '';
      const close = open ? '</span>' : '';
      switch (n.type.name) {
        case 'text': {
          let t = escH(n.text || '');
          t = t.replace(/\t/g, this.opts.filtered ? '&nbsp;&nbsp;&nbsp; ' : "<span style='mso-tab-count:1'>&nbsp;&nbsp;&nbsp; </span>").replace(/ {2,}/g, (m) => ' ' + '&nbsp;'.repeat(m.length - 1));
          out.push(open + t + close);
          break;
        }
        case 'hard_break': out.push('<br>'); break;
        case 'page_break': out.push(`<br clear=all style='page-break-before:always'>`); break;
        case 'field': out.push(open + escH(n.attrs.result || '') + close); break;
        case 'bookmark':
          if (wrap.has(idx)) {
            if (n.attrs.kind === 'start') { closeLink(); out.push(`<a name="${escH(n.attrs.name)}">`); openBm = n.attrs.name; }
            else if (openBm) { out.push('</a>'); openBm = null; }
          } else if (n.attrs.kind === 'start') out.push(`<a name="${escH(n.attrs.name)}"></a>`);
          break;
        case 'image': out.push(this.image(n)); break;
        case 'footnote_ref': out.push(this.noteRef(n)); break;
      }
    });
    closeLink();
    void styleId;
    return out.join('');
  }

  image(n: PMNode): string {
    let src = n.attrs.src || '';
    const parsed = parseDataUrl(src);
    if (parsed && this.opts.imageUrl) src = this.opts.imageUrl(parsed.data, sniffImageType(parsed.data) || parsed.mime, ++this.images);
    const w = n.attrs.width ? Math.round(n.attrs.width / 0.75) : null;
    const h = n.attrs.height ? Math.round(n.attrs.height / 0.75) : null;
    return `<img${w ? ` width=${w}` : ''}${h ? ` height=${h}` : ''} src="${escH(src)}"${n.attrs.alt ? ` alt="${escH(n.attrs.alt)}"` : ''}>`;
  }

  noteRef(n: PMNode): string {
    const kind: 'footnote' | 'endnote' = n.attrs.kind === 'endnote' ? 'endnote' : 'footnote';
    const pre = kind === 'footnote' ? 'ftn' : 'edn';
    const no = ++this.noteNo[kind];
    const doc = (kind === 'footnote' ? this.wd.footnotes : this.wd.endnotes).get(n.attrs.id);
    const label = kind === 'footnote' ? String(no) : toRomanLower(no);
    if (doc) {
      const inner: string[] = [];
      this.blocks(doc, inner);
      const back = `<a style='mso-${kind}-id:${pre}${no}' href="#_${pre}ref${no}" name="_${pre}${no}" title=""><span class=Mso${kind === 'footnote' ? 'Footnote' : 'Endnote'}Reference><sup>[${label}]</sup></span></a>`;
      if (inner.length) inner[0] = inner[0].replace(/^(<[^>]+>)/, `$1${back}`);
      this.notes.push(`<div style='mso-element:${kind}' id=${pre}${no}>${inner.join('\n')}</div>`);
    }
    return `<a style='mso-${kind}-id:${pre}${no}' href="#_${pre}${no}" name="_${pre}ref${no}" title=""><sup>[${label}]</sup></a>`;
  }

  table(t: PMNode): string {
    const rows: string[] = [];
    const borders = t.attrs.borders !== false;
    const cellBorder = borders ? 'border:solid windowtext 1.0pt;' : 'border:none;';
    t.forEach((row) => {
      const cells: string[] = [];
      row.forEach((cell) => {
        const a = cell.attrs;
        const w = a.widthTw || (Array.isArray(a.colwidth) && a.colwidth[0] ? a.colwidth.reduce((s: number, x: number) => s + x, 0) * 15 : null);
        const style = `${w ? `width:${pt(w)};` : ''}${cellBorder}${a.background ? `background:#${String(a.background).replace('#', '')};` : ''}padding:0cm 5.4pt 0cm 5.4pt`;
        const inner: string[] = [];
        this.blocks(cell, inner);
        cells.push(`<td${a.colspan > 1 ? ` colspan=${a.colspan}` : ''}${a.rowspan > 1 ? ` rowspan=${a.rowspan}` : ''}${w ? ` width=${Math.round(w / 15)}` : ''} valign=${a.valign === 'center' ? 'middle' : a.valign || 'top'} style='${style}'>${inner.join('\n')}</td>`);
      });
      rows.push(`<tr>${cells.join('\n')}</tr>`);
    });
    const align = t.attrs.align === 'center' ? ' align=center' : t.attrs.align === 'right' ? ' align=right' : '';
    return `<table class=${borders ? 'MsoTableGrid' : 'MsoNormalTable'} border=${borders ? 1 : 0} cellspacing=0 cellpadding=0${align} style='border-collapse:collapse;${borders ? 'border:none' : ''}'>\n${rows.join('\n')}\n</table>`;
  }
}

function toRomanLower(n: number): string {
  const map: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let s = '';
  for (const [v, r] of map) while (n >= v) { s += r; n -= v; }
  return s;
}

export function writeHtml(wd: WordDocument, opts: HtmlWriteOptions = {}): Uint8Array {
  return new TextEncoder().encode(new HtmlWriter(wd, opts).write());
}

// ================================================================== MHTML

interface MimePart { headers: Record<string, string>; body: Uint8Array }

function parseHeaders(text: string): Record<string, string> {
  const h: Record<string, string> = {};
  const unfolded = text.replace(/\r?\n[ \t]+/g, ' ');
  for (const line of unfolded.split(/\r?\n/)) {
    const k = line.indexOf(':');
    if (k > 0) h[line.slice(0, k).trim().toLowerCase()] = line.slice(k + 1).trim();
  }
  return h;
}
function headerParam(v: string | undefined, name: string): string | null {
  if (!v) return null;
  const m = new RegExp(`${name}\\s*=\\s*(?:"([^"]*)"|([^;\\s]+))`, 'i').exec(v);
  return m ? (m[1] ?? m[2]) : null;
}
function latin1(b: Uint8Array): string { let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000)); return s; }

function decodeQP(s: string): Uint8Array {
  const out: number[] = [];
  const t = s.replace(/=\r?\n/g, '');
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (c === '=' && /^[0-9A-Fa-f]{2}$/.test(t.substr(i + 1, 2))) { out.push(parseInt(t.substr(i + 1, 2), 16)); i += 2; }
    else out.push(t.charCodeAt(i) & 0xff);
  }
  return new Uint8Array(out);
}

export function parseMime(bytes: Uint8Array): MimePart[] {
  const raw = latin1(bytes);
  const hdrEnd = raw.search(/\r?\n\r?\n/);
  const top = parseHeaders(raw.slice(0, hdrEnd < 0 ? raw.length : hdrEnd));
  const boundary = headerParam(top['content-type'], 'boundary');
  const decode = (headers: Record<string, string>, body: string): Uint8Array => {
    const enc = (headers['content-transfer-encoding'] || '').toLowerCase();
    if (enc === 'base64') return fromBase64(body);
    if (enc === 'quoted-printable') return decodeQP(body);
    const b = new Uint8Array(body.length);
    for (let i = 0; i < body.length; i++) b[i] = body.charCodeAt(i) & 0xff;
    return b;
  };
  if (!boundary) {
    const body = raw.slice(hdrEnd).replace(/^\r?\n\r?\n/, '');
    return [{ headers: top, body: decode(top, body) }];
  }
  const parts: MimePart[] = [];
  const sep = '--' + boundary;
  const chunks = raw.split(sep);
  for (let i = 1; i < chunks.length; i++) {
    let c = chunks[i];
    if (c.startsWith('--')) break;
    c = c.replace(/^\r?\n/, '');
    const he = c.search(/\r?\n\r?\n/);
    if (he < 0) continue;
    const headers = parseHeaders(c.slice(0, he));
    const body = c.slice(he).replace(/^\r?\n\r?\n/, '').replace(/\r?\n$/, '');
    parts.push({ headers, body: decode(headers, body) });
  }
  return parts;
}

export function readMht(bytes: Uint8Array): WordDocument {
  const parts = parseMime(bytes);
  const html = parts.find((p) => /text\/html/i.test(p.headers['content-type'] || '')) || parts[0];
  if (!html) throw new Error('Geçersiz MHT dosyası');
  const cs = headerParam(html.headers['content-type'], 'charset');
  const text = cs && decoder(cs.toLowerCase()) ? decoder(cs.toLowerCase())!.decode(html.body) : decodeHtmlBytes(html.body);
  const base = html.headers['content-location'] || '';
  const byLoc = new Map<string, MimePart>();
  for (const p of parts) {
    const loc = p.headers['content-location'];
    if (loc) byLoc.set(loc, p);
    const id = p.headers['content-id'];
    if (id) byLoc.set('cid:' + id.replace(/^<|>$/g, ''), p);
  }
  const resolve = (url: string): string => {
    if (/^[a-z]+:/i.test(url)) return url;
    const dir = base.replace(/[^/\\]*$/, '');
    return dir + url;
  };
  const wd = readHtml(text, {
    loadResource: (url) => {
      const p = byLoc.get(url) || byLoc.get(resolve(url)) || [...byLoc.entries()].find(([k]) => k.endsWith('/' + url.replace(/^\.\//, '')))?.[1];
      if (!p) return null;
      return { data: p.body, mime: (p.headers['content-type'] || '').split(';')[0] };
    },
  });
  wd.sourceFormat = 'mht';
  return wd;
}

function qpEncode(s: string): string {
  const bytes = new TextEncoder().encode(s);
  let out = '';
  let line = 0;
  for (let i = 0; i < bytes.length; i++) {
    const b = bytes[i];
    let piece: string;
    if (b === 0x0a) { out += '\r\n'; line = 0; continue; }
    if (b === 0x0d) continue;
    if ((b >= 33 && b <= 126 && b !== 61) || b === 32) piece = String.fromCharCode(b);
    else piece = '=' + b.toString(16).toUpperCase().padStart(2, '0');
    if (line + piece.length > 75) { out += '=\r\n'; line = 0; }
    out += piece;
    line += piece.length;
  }
  return out;
}

export function writeMht(wd: WordDocument): Uint8Array {
  const boundary = '----=_NextPart_01DA0000.NEWWORD0';
  const files: { loc: string; mime: string; data: Uint8Array }[] = [];
  const name = (wd.name || 'Belge').replace(/\.[^.]+$/, '').replace(/[^\w.-]/g, '_');
  const html = new HtmlWriter(wd, {
    imageUrl: (data, mime, i) => {
      const loc = `${name}_files/image${String(i).padStart(3, '0')}.${mimeToExt(mime)}`;
      files.push({ loc, mime, data });
      return loc;
    },
  }).write();
  const parts: string[] = [];
  parts.push(`MIME-Version: 1.0\r\nX-Document-Type: Word\r\nContent-Type: multipart/related; boundary="${boundary}"\r\n\r\nThis document is a Single File Web Page, also known as a Web Archive file.\r\n`);
  parts.push(`--${boundary}\r\nContent-Location: file:///C:/${name}.htm\r\nContent-Transfer-Encoding: quoted-printable\r\nContent-Type: text/html; charset="utf-8"\r\n\r\n${qpEncode(html)}\r\n`);
  for (const f of files) {
    parts.push(`--${boundary}\r\nContent-Location: file:///C:/${f.loc}\r\nContent-Transfer-Encoding: base64\r\nContent-Type: ${f.mime}\r\n\r\n${toBase64(f.data).replace(/.{76}/g, '$&\r\n')}\r\n`);
  }
  parts.push(`--${boundary}--\r\n`);
  const s = parts.join('');
  const out = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i) & 0xff;
  return out;
}

export { dataUrl, extToMime, INLINE_FIELDS, codepageLabel };
