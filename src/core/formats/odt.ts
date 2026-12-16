/**
 * OpenDocument Text (.odt, .ott and flat .fodt) reader and writer.
 *
 * Styles map onto Word styles (Standard → Normal, Heading_20_1 → Heading1 …); automatic
 * styles become direct formatting; list styles become numbering definitions; Word macros
 * that LibreOffice keeps as "Option VBASupport 1" Basic modules are read back as VBA.
 */
import { Node as PMNode, Mark } from 'prosemirror-model';
import { unzipSync, zipSync, strToU8 } from 'fflate';
import { WordDocument, SectionProps, defaultSection, insertBookmarkMarkers, VbaModule, HeaderKind } from '../model/document';
import { StyleSheet, StyleDef, RunProps, ParaProps, RUN_PROP_KEYS } from '../model/styles';
import { NumLevel, ListCounter } from '../model/numbering';
import { ParaAttrs, hexToHighlight, highlightToCss, HIGHLIGHT_NAMES } from '../model/schema';
import { parseXml, esc, XEl } from '../util/xml';
import { fromUtf8, utf8, parseDataUrl, sniffImageType, mimeToExt, extToMime } from '../util/bytes';
import { withAttributes, splitAttributes } from '../vba/ovba';
import { DocBuilder, RunFmt, CellAttrs, imageAttrs, schema } from './builder';
import { INLINE_FIELDS } from './docx/reader';

// ================================================================== XML access

const NSP: Record<string, string> = {
  'urn:oasis:names:tc:opendocument:xmlns:office:1.0': 'office',
  'urn:oasis:names:tc:opendocument:xmlns:style:1.0': 'style',
  'urn:oasis:names:tc:opendocument:xmlns:text:1.0': 'text',
  'urn:oasis:names:tc:opendocument:xmlns:table:1.0': 'table',
  'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0': 'draw',
  'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0': 'fo',
  'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0': 'svg',
  'urn:oasis:names:tc:opendocument:xmlns:meta:1.0': 'meta',
  'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0': 'number',
  'urn:oasis:names:tc:opendocument:xmlns:of:1.2': 'of',
  'http://www.w3.org/1999/xlink': 'xlink',
  'http://purl.org/dc/elements/1.1/': 'dc',
  'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0': 'loext',
  'http://openoffice.org/2000/script': 'script',
  'http://openoffice.org/2000/library': 'library',
  'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0': 'manifest',
  'http://www.w3.org/XML/1998/namespace': 'xml',
};

/** Canonical qualified name of an element or attribute ("text:p"), whatever prefix the file used. */
function qn(n: any): string {
  const p = (n.namespaceURI && NSP[n.namespaceURI]) || (n.prefix || '');
  const ln = n.localName || String(n.nodeName).replace(/^.*:/, '');
  return p ? `${p}:${ln}` : ln;
}
function kids(el: Node | null | undefined): XEl[] {
  const out: XEl[] = [];
  if (!el) return out;
  for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) out.push(c as XEl);
  return out;
}
function kid(el: Node | null | undefined, name: string): XEl | null {
  return kids(el).find((k) => qn(k) === name) || null;
}
function atts(el: XEl | null | undefined): Record<string, string> {
  const o: Record<string, string> = {};
  if (!el) return o;
  for (let i = 0; i < el.attributes.length; i++) { const a = el.attributes[i]; o[qn(a)] = a.value; }
  return o;
}
function at(el: XEl | null | undefined, name: string): string | null {
  if (!el) return null;
  for (let i = 0; i < el.attributes.length; i++) { const a = el.attributes[i]; if (qn(a) === name) return a.value; }
  return null;
}

/** "_20_" → " " (ODF style names escape characters outside NCName). */
export function decodeStyleName(s: string): string {
  return s.replace(/_([0-9a-fA-F]{2,4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
}
export function encodeStyleName(s: string): string {
  let out = '';
  for (const ch of s) out += /[A-Za-z0-9.\-]/.test(ch) ? ch : `_${ch.codePointAt(0)!.toString(16).toUpperCase().padStart(2, '0')}_`;
  return /^[A-Za-z_]/.test(out) ? out : '_' + out;
}

/** ODF length → twips. */
export function odfLen(v: string | null | undefined): number | null {
  if (!v) return null;
  const m = /^(-?[\d.]+)\s*(in|cm|mm|pt|pc|px|em)?$/.exec(v.trim());
  if (!m) return null;
  const n = parseFloat(m[1]);
  const f: Record<string, number> = { in: 1440, cm: 566.929, mm: 56.6929, pt: 20, pc: 240, px: 15, em: 240 };
  return Math.round(n * (f[m[2] || 'pt'] ?? 20));
}
const twToIn = (tw: number) => `${+(tw / 1440).toFixed(4)}in`;
const twToCm = (tw: number) => `${+(tw / 566.929).toFixed(3)}cm`;

// ================================================================== reader

interface OStyle {
  name: string; family: string; auto: boolean;
  parent: string | null; display: string | null; listStyle: string | null; master: string | null;
  next: string | null; outline: number | null; cls: string | null;
  text: Record<string, string>; para: Record<string, string>; tabs: any[];
  cell: Record<string, string>; table: Record<string, string>; col: Record<string, string>; row: Record<string, string>; graphic: Record<string, string>;
}

interface OListLevel { kind: 'number' | 'bullet' | 'image' | 'none'; a: Record<string, string>; props: Record<string, string>; align: Record<string, string>; text: Record<string, string> }
interface OListStyle { name: string; levels: Map<number, OListLevel> }

interface Ctx { run: RunFmt; listStyle: string | null; listLevel: number; inItem: number; inHeaderFooter: boolean; styles: 'content' | 'styles' }

const BUILTIN_ODF: Record<string, string> = {
  Standard: 'Normal', Default: 'Normal', 'Text body': 'BodyText', 'Body Text': 'BodyText', Title: 'Title', Subtitle: 'Subtitle',
  Quotations: 'Quote', Quote: 'Quote', 'List Paragraph': 'ListParagraph', Header: 'Header', Footer: 'Footer', Caption: 'Caption',
  Footnote: 'FootnoteText', 'Footnote Text': 'FootnoteText', Endnote: 'EndnoteText', 'Endnote Text': 'EndnoteText',
  'Preformatted Text': 'HTMLPreformatted', 'Internet link': 'Hyperlink', Hyperlink: 'Hyperlink',
  'Footnote Symbol': 'FootnoteReference', 'Footnote anchor': 'FootnoteReference', 'Footnote Reference': 'FootnoteReference',
  'Endnote Symbol': 'EndnoteReference', 'Endnote anchor': 'EndnoteReference', 'Endnote Reference': 'EndnoteReference',
  'Strong Emphasis': 'Strong', Strong: 'Strong', Emphasis: 'Emphasis', 'No Spacing': 'NoSpacing',
  'List Bullet': 'ListBullet', 'List Number': 'ListNumber',
  // LibreOffice's names for Word's list styles
  'List 1': 'ListBullet', 'List 2': 'ListBullet2', 'List 3': 'ListBullet3', 'List 4': 'ListBullet4', 'List 5': 'ListBullet5',
  'Numbering 1': 'ListNumber', 'Numbering 2': 'ListNumber2', 'Numbering 3': 'ListNumber3', 'Numbering 4': 'ListNumber4', 'Numbering 5': 'ListNumber5',
  'List 1 Cont.': 'ListContinue', 'List 2 Cont.': 'ListContinue2', 'List 3 Cont.': 'ListContinue3',
  'Contents 1': 'TOC1', 'Contents 2': 'TOC2', 'Contents 3': 'TOC3', 'Contents Heading': 'TOCHeading', 'Table Contents': 'TableContents',
};
/** Word's names of the built-in styles reached through BUILTIN_ODF. */
const WORD_NAMES: Record<string, string> = {
  BodyText: 'Body Text', ListParagraph: 'List Paragraph', FootnoteText: 'footnote text', EndnoteText: 'endnote text',
  HTMLPreformatted: 'HTML Preformatted', FootnoteReference: 'footnote reference', EndnoteReference: 'endnote reference',
  NoSpacing: 'No Spacing', Header: 'header', Footer: 'footer', Caption: 'caption', TOC1: 'toc 1', TOC2: 'toc 2', TOC3: 'toc 3', TOCHeading: 'TOC Heading',
  ListBullet: 'List Bullet', ListBullet2: 'List Bullet 2', ListBullet3: 'List Bullet 3', ListBullet4: 'List Bullet 4', ListBullet5: 'List Bullet 5',
  ListNumber: 'List Number', ListNumber2: 'List Number 2', ListNumber3: 'List Number 3', ListNumber4: 'List Number 4', ListNumber5: 'List Number 5',
  ListContinue: 'List Continue', ListContinue2: 'List Continue 2', ListContinue3: 'List Continue 3',
};
const SKIP_CHAR_STYLES = new Set(['Default Paragraph Font']);

function underlineOf(t: Record<string, string>): string | undefined {
  const st = t['style:text-underline-style'];
  if (!st) return undefined;
  if (st === 'none') return 'none';
  const dbl = t['style:text-underline-type'] === 'double';
  const w = t['style:text-underline-width'];
  const map: Record<string, string> = { solid: dbl ? 'double' : (w === 'bold' ? 'thick' : 'single'), dotted: 'dotted', dash: 'dash', 'long-dash': 'dashLong', 'dot-dash': 'dotDash', 'dot-dot-dash': 'dotDotDash', wave: dbl ? 'wavyDouble' : 'wave' };
  if (t['style:text-underline-mode'] === 'skip-white-space') return 'words';
  return map[st] || 'single';
}

export class OdtReader {
  wd = new WordDocument();
  files: Record<string, Uint8Array> = {};
  common = new Map<string, OStyle>(); // family:name
  autoContent = new Map<string, OStyle>();
  autoStyles = new Map<string, OStyle>();
  listStyles = new Map<string, OListStyle>(); // named + automatic (content) list styles
  autoListStyles = new Map<string, OListStyle>(); // automatic list styles of styles.xml
  fonts = new Map<string, string>();
  pageLayouts = new Map<string, XEl>();
  masters = new Map<string, XEl>();
  styleIds = new Map<string, string>(); // odf paragraph/text style name → Word style id
  listNums = new Map<string, string>(); // list style name → numId
  listUsed = new Set<string>(); // list styles already used by a text:list
  listIds = new Map<string, string>(); // xml:id of a text:list → numId
  lastListOfStyle = new Map<string, string>(); // style name → numId used last
  outlineNum: string | null = null;
  b = new DocBuilder();
  noteNo = 0;
  firstMaster: string | null = null;
  defaultTextSize = 12;

  read(contentXml: Document | null, stylesXml: Document | null, metaXml: Document | null): WordDocument {
    const wd = this.wd;
    wd.sourceFormat = 'odt';
    wd.styles = new StyleSheet();
    wd.styles.docDefaults = { rPr: { font: 'Liberation Serif', size: 12 }, pPr: { spAfter: 0, line: 240, lineRule: 'auto' } };
    wd.section = defaultSection('A4');
    const sroot = stylesXml?.documentElement || null;
    const croot = contentXml?.documentElement || null;
    for (const root of [sroot, croot]) {
      if (!root) continue;
      for (const k of kids(kid(root, 'office:font-face-decls'))) {
        const n = at(k, 'style:name'); const fam = at(k, 'svg:font-family');
        if (n) this.fonts.set(n, (fam || n).replace(/^['"]|['"]$/g, ''));
      }
    }
    if (sroot) {
      this.collectStyles(kid(sroot, 'office:styles'), this.common, false);
      this.collectStyles(kid(sroot, 'office:automatic-styles'), this.autoStyles, true, this.autoListStyles);
      for (const m of kids(kid(sroot, 'office:master-styles'))) if (qn(m) === 'style:master-page') this.masters.set(at(m, 'style:name') || 'Standard', m);
    }
    if (croot) {
      this.collectStyles(kid(croot, 'office:styles'), this.common, false);
      this.collectStyles(kid(croot, 'office:automatic-styles'), this.autoContent, true);
      for (const m of kids(kid(croot, 'office:master-styles'))) if (qn(m) === 'style:master-page') this.masters.set(at(m, 'style:name') || 'Standard', m);
    }
    this.buildStyles(sroot ? kid(sroot, 'office:styles') : croot ? kid(croot, 'office:styles') : null);
    if (metaXml?.documentElement || croot) this.readMeta(kid(metaXml?.documentElement || croot, 'office:meta'));
    if (croot) {
      const body = kid(kid(croot, 'office:body'), 'office:text');
      if (body) {
        this.blocks(body, this.ctx('content'));
      }
    }
    const doc = this.b.finish();
    wd.setContentWithMarkers(doc);
    this.pageSetup();
    return wd;
  }

  ctx(styles: 'content' | 'styles'): Ctx {
    return { run: {}, listStyle: null, listLevel: -1, inItem: 0, inHeaderFooter: styles === 'styles', styles };
  }

  // ---------------------------------------------------------------- styles

  collectStyles(container: XEl | null, into: Map<string, OStyle>, auto: boolean, lists = this.listStyles) {
    for (const el of kids(container)) {
      const name = qn(el);
      if (name === 'style:style' || name === 'style:default-style') {
        const a = atts(el);
        const s: OStyle = {
          name: name === 'style:default-style' ? '#default' : a['style:name'] || '', family: a['style:family'] || 'paragraph', auto,
          parent: a['style:parent-style-name'] || null, display: a['style:display-name'] || null, listStyle: a['style:list-style-name'] ?? null,
          master: a['style:master-page-name'] || null, next: a['style:next-style-name'] || null,
          outline: a['style:default-outline-level'] ? +a['style:default-outline-level'] : null, cls: a['style:class'] || null,
          text: {}, para: {}, tabs: [], cell: {}, table: {}, col: {}, row: {}, graphic: {},
        };
        for (const p of kids(el)) {
          const pn = qn(p);
          if (pn === 'style:text-properties') s.text = atts(p);
          else if (pn === 'style:paragraph-properties') {
            s.para = atts(p);
            const ts = kid(p, 'style:tab-stops');
            for (const t of kids(ts)) {
              const ta = atts(t);
              const pos = odfLen(ta['style:position']);
              if (pos == null) continue;
              const type: Record<string, string> = { left: 'left', right: 'right', center: 'center', char: 'decimal' };
              s.tabs.push({ val: type[ta['style:type'] || 'left'] || 'left', pos, leader: ta['style:leader-text'] === '.' || ta['style:leader-style'] === 'dotted' ? 'dot' : ta['style:leader-style'] === 'solid' ? 'underscore' : ta['style:leader-text'] === '-' ? 'hyphen' : null });
            }
          } else if (pn === 'style:table-cell-properties') s.cell = atts(p);
          else if (pn === 'style:table-properties') s.table = atts(p);
          else if (pn === 'style:table-column-properties') s.col = atts(p);
          else if (pn === 'style:table-row-properties') s.row = atts(p);
          else if (pn === 'style:graphic-properties') s.graphic = atts(p);
        }
        into.set(`${s.family}:${s.name}`, s);
      } else if (name === 'text:list-style' || name === 'text:outline-style') {
        const ls: OListStyle = { name: name === 'text:outline-style' ? '#outline' : at(el, 'style:name') || '', levels: new Map() };
        for (const l of kids(el)) {
          const ln = qn(l);
          const kind = ln === 'text:list-level-style-number' || ln === 'text:outline-level-style' ? 'number' : ln === 'text:list-level-style-bullet' ? 'bullet' : ln === 'text:list-level-style-image' ? 'image' : null;
          if (!kind) continue;
          const props = kid(l, 'style:list-level-properties');
          ls.levels.set(+(at(l, 'text:level') || '1'), { kind, a: atts(l), props: atts(props), align: atts(kid(props, 'style:list-level-label-alignment')), text: atts(kid(l, 'style:text-properties')) });
        }
        lists.set(ls.name, ls);
      } else if (name === 'style:page-layout') {
        this.pageLayouts.set(at(el, 'style:name') || '', el);
      }
    }
  }

  find(family: string, name: string | null, where: 'content' | 'styles'): OStyle | undefined {
    if (!name) return undefined;
    const key = `${family}:${name}`;
    return (where === 'content' ? this.autoContent.get(key) : this.autoStyles.get(key)) || this.common.get(key);
  }

  /** Word style id of a named ODF style. */
  wordStyleId(s: OStyle): string | null {
    const known = this.styleIds.get(`${s.family}:${s.name}`);
    if (known) return known;
    const label = s.display || decodeStyleName(s.name);
    if (s.family === 'text' && SKIP_CHAR_STYLES.has(label)) return null;
    const h = /^Heading (\d)$/.exec(label);
    let id = h ? 'Heading' + h[1] : BUILTIN_ODF[label] || label.replace(/[^\p{L}\p{N}]/gu, '') || s.name;
    if (s.family === 'text' && /^Heading\d$/.test(id)) id += 'Char';
    // paragraph and character styles share one id space in Word
    const other = this.wd.styles.get(id);
    if (other && other.type !== (s.family === 'text' ? 'character' : 'paragraph')) id += s.family === 'text' ? 'Char' : 'Para';
    this.styleIds.set(`${s.family}:${s.name}`, id);
    return id;
  }

  fontName(t: Record<string, string>): string | undefined {
    const n = t['style:font-name'];
    if (n) return this.fonts.get(n) || decodeStyleName(n);
    const f = t['fo:font-family'];
    return f ? f.split(',')[0].trim().replace(/^['"]|['"]$/g, '') : undefined;
  }

  runProps(t: Record<string, string>, baseSize: number): RunProps {
    const r: RunProps = {};
    const fw = t['fo:font-weight'];
    if (fw) r.bold = fw === 'bold' || (+fw >= 600);
    const fs = t['fo:font-style'];
    if (fs) r.italic = fs === 'italic' || fs === 'oblique';
    const u = underlineOf(t);
    if (u) r.underline = u;
    const lt = t['style:text-line-through-style'];
    if (lt) {
      if (lt === 'none') { r.strike = false; r.dstrike = false; }
      else if (t['style:text-line-through-type'] === 'double') r.dstrike = true;
      else r.strike = true;
    }
    const pos = t['style:text-position'];
    if (pos) {
      const p = pos.split(/\s+/)[0];
      r.vertAlign = p === 'super' || parseFloat(p) > 0 ? 'superscript' : p === 'sub' || parseFloat(p) < 0 ? 'subscript' : 'baseline';
    }
    const font = this.fontName(t);
    if (font) r.font = font;
    const sz = t['fo:font-size'];
    if (sz) {
      if (/%$/.test(sz)) r.size = Math.round(baseSize * parseFloat(sz) / 50) / 2;
      else { const tw = odfLen(sz); if (tw != null) r.size = Math.round(tw / 10) / 2; }
    }
    const c = t['fo:color'];
    if (c && /^#[0-9a-f]{6}$/i.test(c)) r.color = c.slice(1).toUpperCase();
    if (t['style:use-window-font-color'] === 'true' && !c) r.color = 'auto';
    const bg = t['fo:background-color'];
    if (bg && bg !== 'transparent' && /^#[0-9a-f]{6}$/i.test(bg)) {
      const hex = bg.slice(1).toUpperCase();
      const hl = hexToHighlight(hex);
      if (hl && highlightToCss(hl).replace('#', '').toUpperCase() === hex) r.highlight = hl; else r.shade = hex;
    }
    const tt = t['fo:text-transform'];
    if (tt) r.caps = tt === 'uppercase';
    const fv = t['fo:font-variant'];
    if (fv) r.smallCaps = fv === 'small-caps';
    if (t['text:display'] === 'none') r.hidden = true;
    const ls = t['fo:letter-spacing'];
    if (ls && ls !== 'normal') { const tw = odfLen(ls); if (tw != null) r.spacing = tw; }
    return r;
  }

  paraProps(p: Record<string, string>): ParaProps {
    const o: ParaProps = {};
    const al = p['fo:text-align'];
    if (al) o.align = ({ start: 'left', left: 'left', end: 'right', right: 'right', center: 'center', justify: 'justify' } as Record<string, any>)[al] || 'left';
    const len = (k: string) => odfLen(p[k]);
    const ml = len('fo:margin-left'); if (ml != null) o.indLeft = ml;
    const mr = len('fo:margin-right'); if (mr != null) o.indRight = mr;
    const ti = len('fo:text-indent'); if (ti != null) o.indFirst = ti;
    const mt = len('fo:margin-top'); if (mt != null) o.spBefore = Math.max(0, mt);
    const mb = len('fo:margin-bottom'); if (mb != null) o.spAfter = Math.max(0, mb);
    const lh = p['fo:line-height'];
    if (lh && lh !== 'normal') {
      if (/%$/.test(lh)) { o.line = Math.round(240 * parseFloat(lh) / 100); o.lineRule = 'auto'; }
      else { const tw = odfLen(lh); if (tw != null) { o.line = tw; o.lineRule = 'exact'; } }
    } else if (lh === 'normal') { o.line = 240; o.lineRule = 'auto'; }
    const al2 = odfLen(p['style:line-height-at-least']);
    if (al2 != null) { o.line = al2; o.lineRule = 'atLeast'; }
    if (p['fo:break-before'] === 'page') o.pageBreakBefore = true;
    if (p['fo:keep-with-next'] === 'always') o.keepNext = true;
    if (p['fo:keep-together'] === 'always') o.keepLines = true;
    const bg = p['fo:background-color'];
    if (bg && /^#[0-9a-f]{6}$/i.test(bg)) o.shading = bg.slice(1).toUpperCase();
    if (p['style:contextual-spacing'] === 'true') o.contextualSpacing = true;
    return o;
  }

  buildStyles(officeStyles: XEl | null) {
    const st = this.wd.styles;
    const def = this.common.get('paragraph:#default');
    if (def) {
      const r = this.runProps(def.text, 12);
      st.docDefaults.rPr = { ...st.docDefaults.rPr, ...r };
      Object.assign(st.docDefaults.pPr, this.paraProps(def.para));
      const tab = odfLen(def.para['style:tab-stop-distance']);
      if (tab) this.wd.settings.defaultTabStop = tab;
    }
    this.defaultTextSize = st.docDefaults.rPr.size || 12;
    const named = [...this.common.values()].filter((s) => (s.family === 'paragraph' || s.family === 'text') && s.name !== '#default');
    // ids first, so basedOn can refer to them
    const defs: [OStyle, StyleDef][] = [];
    const order = named.sort((a, b) => (a.name === 'Standard' ? -1 : b.name === 'Standard' ? 1 : 0));
    for (const s of order) {
      const id = this.wordStyleId(s);
      if (!id) continue;
      const label = s.display || decodeStyleName(s.name);
      const h = /^Heading (\d)$/.exec(label);
      const sd: StyleDef = { id, name: h ? `heading ${h[1]}` : id === 'Normal' ? 'Normal' : WORD_NAMES[id] || label, type: s.family === 'text' ? 'character' : 'paragraph', basedOn: null, next: null, pPr: {}, rPr: {} };
      st.add(sd);
      defs.push([s, sd]);
    }
    for (const [s, sd] of defs) {
      const parent = s.parent ? this.common.get(`${s.family}:${s.parent}`) : undefined;
      const parentId = parent ? this.wordStyleId(parent) : null;
      sd.basedOn = parentId && parentId !== sd.id ? parentId : null;
      if (s.next) { const n = this.common.get(`paragraph:${s.next}`); if (n) sd.next = this.wordStyleId(n); }
      const baseSize = st.resolveRun(sd.basedOn ?? null).size || this.defaultTextSize;
      sd.rPr = this.runProps(s.text, baseSize);
      if (sd.type === 'paragraph') {
        sd.pPr = this.paraProps(s.para);
        if (s.tabs.length) sd.pPr.tabs = s.tabs;
        const h = /^Heading(\d)$/.exec(sd.id);
        if (h || s.outline) sd.pPr.outlineLvl = (h ? +h[1] : s.outline!) - 1;
        if (h) sd.quick = true;
        if (s.listStyle) {
          const numId = this.numFor(s.listStyle, 'styles');
          if (numId) { sd.pPr.numId = numId; sd.pPr.ilvl = s.outline ? s.outline - 1 : 0; }
        }
      }
    }
    if (!st.get('Normal')) st.add({ id: 'Normal', name: 'Normal', type: 'paragraph', pPr: {}, rPr: {}, quick: true });
    for (const need of ['Heading1', 'Heading2', 'Heading3', 'Hyperlink', 'FootnoteText', 'FootnoteReference', 'ListParagraph']) {
      if (!st.get(need)) { const d = StyleSheet.defaults().get(need); if (d) st.add(JSON.parse(JSON.stringify(d))); }
    }
    // outline numbering of headings (text:outline-style with visible numbers)
    const outline = this.listStyles.get('#outline');
    if (outline && [...outline.levels.values()].some((l) => (l.a['style:num-format'] || '') !== '' || l.a['style:num-prefix'] || l.a['style:num-suffix'])) {
      const numId = this.numFor('#outline', 'styles');
      if (numId) for (let i = 1; i <= 9; i++) {
        const h = st.get('Heading' + i);
        if (h && h.pPr.numId == null) { h.pPr.numId = numId; h.pPr.ilvl = i - 1; }
      }
    }
    void officeStyles;
  }

  /** Numbering definition for an ODF list style (created on first use). */
  numFor(listName: string, where: 'content' | 'styles'): string | null {
    const key = (where === 'styles' && this.autoListStyles.has(listName) ? 's:' : '') + listName;
    const known = this.listNums.get(key);
    if (known) return known;
    const ls = (where === 'styles' && this.autoListStyles.get(listName)) || this.listStyles.get(listName);
    if (!ls) return null;
    const num = this.wd.numbering;
    let absId = 1; while (num.abstracts.has(String(absId))) absId++;
    const levels: NumLevel[] = [];
    for (let i = 1; i <= 9; i++) {
      const l = ls.levels.get(i);
      const prevIndent = levels.length ? levels[levels.length - 1].indLeft! : 0;
      if (!l) { levels.push({ ilvl: i - 1, start: 1, numFmt: 'decimal', lvlText: `%${i}.`, indLeft: prevIndent + 720, hanging: 360, suff: 'tab' }); continue; }
      let indLeft: number, hanging: number;
      if (l.props['text:list-level-position-and-space-mode'] === 'label-alignment' || l.align['fo:margin-left'] != null) {
        indLeft = odfLen(l.align['fo:margin-left']) ?? 720 * i;
        hanging = -(odfLen(l.align['fo:text-indent']) ?? -360);
      } else {
        const before = odfLen(l.props['text:space-before']) ?? 0;
        const width = odfLen(l.props['text:min-label-width']) ?? 360;
        indLeft = before + width; hanging = width;
      }
      const follow = l.align['text:label-followed-by'];
      const lvl: NumLevel = { ilvl: i - 1, start: +(l.a['text:start-value'] || '1'), numFmt: 'decimal', lvlText: '', indLeft, hanging, suff: follow === 'space' ? 'space' : follow === 'nothing' ? 'nothing' : 'tab' };
      const font = this.fontName(l.text);
      if (font) lvl.rPr = { font };
      if (l.kind === 'bullet' || l.kind === 'image') {
        lvl.numFmt = 'bullet';
        lvl.lvlText = l.a['text:bullet-char'] || '•';
      } else {
        const f = l.a['style:num-format'] ?? '1';
        lvl.numFmt = f === '' ? 'none' : ({ '1': 'decimal', a: 'lowerLetter', A: 'upperLetter', i: 'lowerRoman', I: 'upperRoman', '01, 02, 03, ...': 'decimalZero' } as Record<string, string>)[f] || 'decimal';
        const lf = l.a['loext:num-list-format'];
        if (lf != null) lvl.lvlText = lf.replace(/%(\d)%/g, '%$1');
        else {
          const shown = Math.max(1, Math.min(i, +(l.a['text:display-levels'] || '1')));
          const nums = Array.from({ length: shown }, (_, k) => `%${i - shown + k + 1}`).join('.');
          lvl.lvlText = (l.a['style:num-prefix'] || '') + (lvl.numFmt === 'none' ? '' : nums) + (l.a['style:num-suffix'] || '');
        }
      }
      levels.push(lvl);
    }
    const multi = levels.some((l) => /%\d.*%\d/.test(l.lvlText));
    num.abstracts.set(String(absId), { id: String(absId), levels, multiLevelType: multi ? 'multilevel' : 'hybridMultilevel' });
    let numId = 1; while (num.nums.has(String(numId))) numId++;
    num.nums.set(String(numId), { id: String(numId), abstractId: String(absId), startOverrides: {} });
    this.listNums.set(key, String(numId));
    return String(numId);
  }

  readMeta(meta: XEl | null) {
    const p = this.wd.props;
    for (const el of kids(meta)) {
      const v = el.textContent || '';
      switch (qn(el)) {
        case 'dc:title': p.title = v; break;
        case 'dc:subject': p.subject = v; break;
        case 'dc:description': p.description = v; break;
        case 'meta:keyword': p.keywords = p.keywords ? p.keywords + ', ' + v : v; break;
        case 'meta:initial-creator': p.creator = v; break;
        case 'dc:creator': p.lastModifiedBy = v; break;
        case 'meta:creation-date': p.created = v.replace(/(\.\d+)?$/, '').replace(/^(\d{4}-\d\d-\d\dT[\d:]+)$/, '$1Z'); break;
        case 'dc:date': p.modified = v.replace(/(\.\d+)?$/, '').replace(/^(\d{4}-\d\d-\d\dT[\d:]+)$/, '$1Z'); break;
        case 'meta:editing-cycles': p.revision = v; break;
        case 'meta:generator': p.application = v; break;
        case 'meta:template': { const t = at(el, 'xlink:title') || at(el, 'xlink:href'); if (t) this.wd.attachedTemplate = t; break; }
        case 'meta:user-defined': {
          const name = at(el, 'meta:name'); if (!name) break;
          const type = at(el, 'meta:value-type');
          if (name === 'Company') p.company = v; else if (name === 'Manager') p.manager = v; else if (name === 'Category') p.category = v;
          else if (name === 'AppVersion' || name === 'DocSecurity' || name === 'HyperlinksChanged' || name === 'LinksUpToDate' || name === 'ScaleCrop' || name === 'ShareDoc') break;
          else this.wd.customProps.set(name, type === 'float' ? +v : type === 'boolean' ? v === 'true' : v);
          break;
        }
      }
    }
  }

  // ---------------------------------------------------------------- page setup, headers, footers

  pageSetup() {
    const master = this.masters.get(this.firstMaster || 'Standard') || this.masters.values().next().value;
    if (!master) return;
    const layout = this.pageLayouts.get(at(master, 'style:page-layout-name') || '');
    const sec: SectionProps = this.wd.section;
    if (layout) {
      const p = atts(kid(layout, 'style:page-layout-properties'));
      const w = odfLen(p['fo:page-width']), h = odfLen(p['fo:page-height']);
      if (w) sec.pageWidth = w;
      if (h) sec.pageHeight = h;
      sec.orientation = p['style:print-orientation'] === 'landscape' || (w && h && w > h) ? 'landscape' : 'portrait';
      const m = (k: string) => odfLen(p[k]);
      sec.marginTop = m('fo:margin-top') ?? sec.marginTop;
      sec.marginBottom = m('fo:margin-bottom') ?? sec.marginBottom;
      sec.marginLeft = m('fo:margin-left') ?? sec.marginLeft;
      sec.marginRight = m('fo:margin-right') ?? sec.marginRight;
      const cols = kid(kid(layout, 'style:page-layout-properties'), 'style:columns');
      if (cols) sec.cols = Math.max(1, +(at(cols, 'fo:column-count') || '1'));
      if (p['style:first-page-number'] && /^\d+$/.test(p['style:first-page-number'])) sec.pgNumStart = +p['style:first-page-number'];
      // ODF: the page margin is the distance to the header; Word: to the body text
      const hf = (name: string) => {
        const hp = atts(kid(kid(layout, name), 'style:header-footer-properties'));
        // the header height includes the spacing to the body text
        return odfLen(hp['fo:min-height']) ?? odfLen(hp['svg:height']) ?? (odfLen(name === 'style:header-style' ? hp['fo:margin-bottom'] : hp['fo:margin-top']) ?? 0);
      };
      if (kid(master, 'style:header')) { sec.header = sec.marginTop; sec.marginTop += hf('style:header-style'); }
      if (kid(master, 'style:footer')) { sec.footer = sec.marginBottom; sec.marginBottom += hf('style:footer-style'); }
    }
    const story = (el: XEl | null): PMNode | null => {
      if (!el || at(el, 'style:display') === 'false') return null;
      const saved = this.b;
      this.b = new DocBuilder();
      this.blocks(el, this.ctx('styles'));
      const doc = this.b.finish();
      this.b = saved;
      return doc;
    };
    const set = (kind: HeaderKind, h: XEl | null, f: XEl | null) => {
      const hd = story(h); if (hd) this.wd.headers[kind] = hd;
      const fd = story(f); if (fd) this.wd.footers[kind] = fd;
    };
    set('default', kid(master, 'style:header'), kid(master, 'style:footer'));
    const hl = kid(master, 'style:header-left'), fl = kid(master, 'style:footer-left');
    if (hl || fl) { set('even', hl, fl); this.wd.settings.evenAndOddHeaders = true; }
    const hfst = kid(master, 'style:header-first') || kid(master, 'loext:header-first');
    const ffst = kid(master, 'style:footer-first') || kid(master, 'loext:footer-first');
    if (hfst || ffst) { set('first', hfst, ffst); sec.titlePg = true; }
  }

  // ---------------------------------------------------------------- body

  blocks(parent: XEl, ctx: Ctx) {
    for (const el of kids(parent)) this.block(el, ctx);
  }

  block(el: XEl, ctx: Ctx) {
    switch (qn(el)) {
      case 'text:p': case 'text:h': this.paragraph(el, ctx); return;
      case 'text:list': this.list(el, ctx); return;
      case 'table:table': this.table(el, ctx); return;
      case 'text:section': case 'text:index-body': case 'text:deletion': case 'office:forms': case 'text:numbered-paragraph':
      case 'text:table-of-content': case 'text:alphabetical-index': case 'text:illustration-index': case 'text:table-index':
      case 'text:object-index': case 'text:user-index': case 'text:bibliography': case 'text:index-title':
        if (qn(el) === 'text:deletion' || qn(el) === 'office:forms') return;
        if (qn(el) === 'text:numbered-paragraph') { const p = kid(el, 'text:p') || kid(el, 'text:h'); if (p) this.paragraph(p, { ...ctx, listStyle: at(el, 'text:list-id') ? ctx.listStyle : ctx.listStyle, listLevel: +(at(el, 'text:level') || '1') - 1, inItem: 1 }); return; }
        if (/^text:(table-of-content|alphabetical-index|illustration-index|table-index|object-index|user-index|bibliography)$/.test(qn(el))) { const body = kid(el, 'text:index-body'); if (body) this.blocks(body, ctx); return; }
        this.blocks(el, ctx); return;
      case 'text:sequence-decls': case 'text:variable-decls': case 'text:tracked-changes': case 'office:scripts': case 'text:soft-page-break': return;
      case 'text:user-field-decls':
        for (const d of kids(el)) {
          const name = at(d, 'text:name');
          if (name) this.wd.variables.set(name, at(d, 'office:string-value') ?? at(d, 'office:value') ?? '');
        }
        return;
      case 'draw:frame': case 'draw:a': case 'draw:custom-shape': case 'draw:rect': case 'draw:g':
        this.inline(el, ctx); if (this.b.hasInline) this.b.endPara({}); return;
      default:
        return;
    }
  }

  list(el: XEl, ctx: Ctx) {
    const style = at(el, 'text:style-name') || ctx.listStyle;
    const level = ctx.listLevel + 1;
    let numId = style ? this.numFor(style, ctx.styles) : null;
    if (numId && level === 0 && style) {
      // a new top-level list restarts its numbering unless it continues an earlier one
      const contList = at(el, 'text:continue-list');
      const cont = at(el, 'text:continue-numbering') === 'true';
      if (contList && this.listIds.has(contList)) numId = this.listIds.get(contList)!;
      else if (cont && this.lastListOfStyle.has(style)) numId = this.lastListOfStyle.get(style)!;
      else if (this.listUsed.has(style)) {
        const lvl = this.wd.numbering.level(numId, 0);
        numId = this.wd.numbering.restart(numId, 0, lvl?.start ?? 1);
      }
      this.listUsed.add(style);
      this.lastListOfStyle.set(style, numId);
      const xid = at(el, 'xml:id');
      if (xid) this.listIds.set(xid, numId);
    } else if (numId && level > 0 && ctx.listStyle === style) {
      numId = (ctx as any).numId || numId;
    }
    for (const item of kids(el)) {
      const n = qn(item);
      if (n !== 'text:list-item' && n !== 'text:list-header') continue;
      let itemNum = numId;
      const sv = at(item, 'text:start-value');
      if (sv && itemNum) {
        itemNum = this.wd.numbering.restart(itemNum, level, +sv);
        if (level === 0 && style) { this.lastListOfStyle.set(style, itemNum); numId = itemNum; }
      }
      let first = n === 'text:list-item';
      for (const c of kids(item)) {
        const cn = qn(c);
        if (cn === 'text:number') continue;
        const sub: Ctx & { numId?: string | null; numbered?: boolean } = { ...ctx, listStyle: style, listLevel: level, inItem: first ? 1 : 2 };
        sub.numId = itemNum;
        if (cn === 'text:list') { first = false; this.list(c, sub); continue; }
        this.block(c, sub);
        if (cn === 'text:p' || cn === 'text:h') first = false;
      }
    }
  }

  paragraph(el: XEl, ctx: Ctx & { numId?: string | null }) {
    const styleName = at(el, 'text:style-name');
    let s = this.find('paragraph', styleName, ctx.styles);
    const auto = s?.auto ? s : undefined;
    const named = auto ? this.find('paragraph', auto.parent, ctx.styles) : s;
    if (auto?.master || (named && named.master)) {
      const m = auto?.master || named!.master!;
      if (this.firstMaster === null) this.firstMaster = m;
      else if (!ctx.inHeaderFooter) this.pendingPageBreak = true;
    }
    const styleId = named ? this.wordStyleId(named) : null;
    const st = this.wd.styles;
    const styleRun = st.resolveRun(styleId);
    // paragraph-level text properties of an automatic style are direct formatting of every run
    const run: RunFmt = auto ? this.runProps(auto.text, styleRun.size || this.defaultTextSize) : {};
    if (this.firstMaster === null && !ctx.inHeaderFooter) this.firstMaster = 'Standard';
    const pctx: Ctx = { ...ctx, run };
    this.inlines(el, pctx);
    const attrs: Partial<ParaAttrs> = { styleId: styleId === st.defaultParagraphStyleId() ? null : styleId };
    if (auto) {
      const pp = this.paraProps(auto.para);
      const base = st.resolvePara(styleId);
      for (const [k, v] of Object.entries(pp)) {
        if (k === 'contextualSpacing') continue;
        if ((base as any)[k] !== v) (attrs as any)[k] = v;
      }
      if (auto.tabs.length) attrs.extra = { ...(attrs.extra || {}), tabs: auto.tabs };
    }
    if (this.pendingPageBreak && !ctx.inHeaderFooter) { attrs.pageBreakBefore = true; this.pendingPageBreak = false; }
    // numbering
    if (ctx.listLevel >= 0 && ctx.inItem === 1) {
      const listStyle = (auto?.listStyle) || ctx.listStyle;
      let numId = ctx.numId ?? (listStyle ? this.numFor(listStyle, ctx.styles) : null);
      if (auto?.listStyle && auto.listStyle !== ctx.listStyle) numId = this.numFor(auto.listStyle, ctx.styles);
      if (numId) {
        attrs.numId = numId;
        attrs.ilvl = Math.min(8, ctx.listLevel);
        const lvl = this.wd.numbering.level(numId, attrs.ilvl);
        if (lvl && attrs.indLeft === lvl.indLeft) delete attrs.indLeft;
        if (lvl && attrs.indFirst === -(lvl.hanging ?? 0)) delete attrs.indFirst;
        // the paragraph style's own numbering is enough
        const sp = st.resolvePara(styleId);
        if (sp.numId === numId && (sp.ilvl ?? 0) === attrs.ilvl) { delete attrs.numId; delete attrs.ilvl; }
      }
    } else if (ctx.listLevel >= 0 && ctx.inItem === 2) {
      const numId = ctx.numId;
      const lvl = numId ? this.wd.numbering.level(numId, ctx.listLevel) : undefined;
      if (lvl && attrs.indLeft == null) attrs.indLeft = lvl.indLeft;
      if (st.resolvePara(styleId).numId) attrs.numId = '0';
    } else if (st.resolvePara(styleId).numId && qn(el) === 'text:p' && !/^Heading/.test(styleId || '')) {
      // a list paragraph style used outside a list is not numbered in ODF
      attrs.numId = '0';
    }
    this.b.endPara(attrs);
  }
  pendingPageBreak = false;

  textStyleRun(name: string | null, ctx: Ctx): RunFmt {
    const s = this.find('text', name, ctx.styles);
    if (!s) return {};
    const out: RunFmt = {};
    let named: OStyle | undefined = s;
    if (s.auto) {
      Object.assign(out, this.runProps(s.text, ctx.run.size || this.defaultTextSize));
      named = s.parent ? this.find('text', s.parent, ctx.styles) : undefined;
    }
    if (named && !named.auto) { const id = this.wordStyleId(named); if (id) out.cstyle = id; }
    return out;
  }

  inlines(el: XEl, ctx: Ctx) {
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 3 || c.nodeType === 4) {
        const t = (c.nodeValue || '').replace(/[\r\n\t]+/g, ' ').replace(/ {2,}/g, ' ');
        if (t) this.b.text(t, ctx.run);
      } else if (c.nodeType === 1) this.inline(c as XEl, ctx);
    }
  }

  inline(el: XEl, ctx: Ctx) {
    const n = qn(el);
    switch (n) {
      case 'text:span': this.inlines(el, { ...ctx, run: { ...ctx.run, ...this.textStyleRun(at(el, 'text:style-name'), ctx) } }); return;
      case 'text:s': this.b.text(' '.repeat(Math.max(1, +(at(el, 'text:c') || '1'))), ctx.run); return;
      case 'text:tab': this.b.text('\t', ctx.run); return;
      case 'text:line-break': this.b.text('\x0b', ctx.run); return;
      case 'text:soft-page-break': case 'office:annotation-end': case 'text:change-start': case 'text:change-end': case 'text:change': case 'text:reference-mark-start': case 'text:reference-mark-end': case 'text:reference-mark': case 'text:alphabetical-index-mark': case 'text:toc-mark': case 'text:user-index-mark': case 'text:toc-mark-start': case 'text:toc-mark-end': case 'text:alphabetical-index-mark-start': case 'text:alphabetical-index-mark-end': return;
      case 'office:annotation': return;
      case 'text:a': {
        const href = at(el, 'xlink:href') || '';
        const link = href.startsWith('#') ? { href: '', anchor: decodeURIComponent(href.slice(1)) } : { href, anchor: null };
        const vs = at(el, 'text:style-name');
        const extra = vs ? this.textStyleRun(vs, ctx) : {};
        const run: RunFmt = { ...ctx.run, ...extra, link };
        if (!run.cstyle && this.wd.styles.get('Hyperlink')) run.cstyle = 'Hyperlink';
        this.inlines(el, { ...ctx, run });
        return;
      }
      case 'text:bookmark': { const nm = at(el, 'text:name'); if (nm) { this.b.bookmark(nm, 'start'); this.b.bookmark(nm, 'end'); } return; }
      case 'text:bookmark-start': { const nm = at(el, 'text:name'); if (nm) this.b.bookmark(nm, 'start'); return; }
      case 'text:bookmark-end': { const nm = at(el, 'text:name'); if (nm) this.b.bookmark(nm, 'end'); return; }
      case 'text:note': this.note(el, ctx); return;
      case 'draw:frame': this.frame(el, ctx); return;
      case 'draw:a': for (const k of kids(el)) this.inline(k, ctx); return;
      case 'draw:custom-shape': case 'draw:rect': case 'draw:ellipse': case 'draw:g': case 'draw:line': case 'draw:path': case 'draw:polygon': {
        // shapes: keep their text
        const ps = kids(el).filter((k) => qn(k) === 'text:p');
        ps.forEach((p, i) => { if (i) this.b.text(' ', ctx.run); this.inlines(p, ctx); });
        if (qn(el) === 'draw:g') for (const k of kids(el)) if (qn(k) !== 'text:p') this.inline(k, ctx);
        return;
      }
      case 'text:ruby': { const base = kid(el, 'text:ruby-base'); if (base) this.inlines(base, ctx); return; }
      case 'text:meta': case 'text:meta-field': case 'text:hidden-text': case 'text:conditional-text': case 'text:placeholder': case 'text:drop-down': case 'text:input': case 'text:text-input':
        if (n === 'text:hidden-text' && at(el, 'text:is-hidden') === 'true') return;
        if (n === 'text:conditional-text') { this.b.text(at(el, 'text:current-value') === 'false' ? at(el, 'text:string-value-if-false') || '' : at(el, 'text:string-value-if-true') || el.textContent || '', ctx.run); return; }
        this.inlines(el, ctx); return;
      default:
        if (this.field(el, ctx)) return;
        this.inlines(el, ctx);
    }
  }

  field(el: XEl, ctx: Ctx): boolean {
    const n = qn(el);
    const res = el.textContent || '';
    const f = (code: string) => { this.b.field(code, res, ctx.run); return true; };
    switch (n) {
      case 'text:page-number': return f('PAGE');
      case 'text:page-count': return f('NUMPAGES');
      case 'text:word-count': return f('NUMWORDS');
      case 'text:character-count': return f('NUMCHARS');
      case 'text:date': return f(at(el, 'text:fixed') === 'true' ? 'CREATEDATE' : 'DATE');
      case 'text:time': return f('TIME');
      case 'text:creation-date': return f('CREATEDATE');
      case 'text:modification-date': return f('SAVEDATE');
      case 'text:print-date': return f('PRINTDATE');
      case 'text:title': return f('TITLE');
      case 'text:subject': return f('SUBJECT');
      case 'text:keywords': return f('KEYWORDS');
      case 'text:description': return f('COMMENTS');
      case 'text:initial-creator': case 'text:author-name': return f('AUTHOR');
      case 'text:creator': return f('LASTSAVEDBY');
      case 'text:file-name': return f('FILENAME');
      case 'text:template-name': return f('TEMPLATE');
      case 'text:editing-cycles': return f('REVNUM');
      case 'text:user-field-get': case 'text:variable-get': return f(`DOCVARIABLE ${at(el, 'text:name') || ''}`);
      case 'text:user-defined': return f(`DOCPROPERTY "${at(el, 'text:name') || ''}"`);
      case 'text:sequence': return f(`SEQ ${at(el, 'text:name') || 'Figure'} \\* ARABIC`);
      case 'text:bookmark-ref': case 'text:reference-ref': case 'text:sequence-ref': {
        const ref = at(el, 'text:ref-name') || '';
        return f(at(el, 'text:reference-format') === 'page' ? `PAGEREF ${ref} \\h` : `REF ${ref} \\h`);
      }
      case 'text:note-ref': return f(`NOTEREF ${at(el, 'text:ref-name') || ''} \\h`);
      case 'text:execute-macro': return f(`MACROBUTTON ${at(el, 'text:name') || ''} ${res}`);
      case 'text:chapter': case 'text:sheet-name': case 'text:sender-firstname': case 'text:sender-lastname':
        this.b.text(res, ctx.run); return true;
    }
    return false;
  }

  note(el: XEl, ctx: Ctx) {
    const kind = at(el, 'text:note-class') === 'endnote' ? 'endnote' : 'footnote';
    const body = kid(el, 'text:note-body');
    const saved = this.b;
    this.b = new DocBuilder();
    if (body) this.blocks(body, { ...ctx, run: {}, listLevel: -1, inItem: 0 });
    const doc = this.b.finish();
    this.b = saved;
    const map = kind === 'endnote' ? this.wd.endnotes : this.wd.footnotes;
    let id = 1; while (map.has(String(id))) id++;
    map.set(String(id), doc);
    const ref = this.wd.styles.get(kind === 'endnote' ? 'EndnoteReference' : 'FootnoteReference') ? (kind === 'endnote' ? 'EndnoteReference' : 'FootnoteReference') : null;
    this.b.footnoteRef(String(id), kind, ref ? { ...ctx.run, cstyle: ref } : { ...ctx.run, vertAlign: 'superscript' });
  }

  frame(el: XEl, ctx: Ctx) {
    const w = odfLen(at(el, 'svg:width')), h = odfLen(at(el, 'svg:height'));
    const img = kid(el, 'draw:image');
    const name = at(el, 'draw:name') || '';
    const alt = kid(el, 'svg:desc')?.textContent || kid(el, 'svg:title')?.textContent || '';
    const tb = kid(el, 'draw:text-box');
    if (img) {
      // prefer a bitmap when several images are offered (e.g. SVG + PNG fallback)
      const imgs = kids(el).filter((k) => qn(k) === 'draw:image');
      let chosen = imgs[0];
      for (const i of imgs) { const href = at(i, 'xlink:href') || ''; if (/\.(png|jpe?g|gif|bmp)$/i.test(href)) { chosen = i; break; } }
      let bytes: Uint8Array | undefined;
      let mime = at(chosen, 'draw:mime-type') || '';
      const href = at(chosen, 'xlink:href');
      if (href) bytes = this.files[href.replace(/^\.\//, '')];
      else { const bin = kid(chosen, 'office:binary-data'); if (bin) bytes = Uint8Array.from(atob((bin.textContent || '').replace(/\s+/g, '')), (c) => c.charCodeAt(0)); }
      if (bytes) {
        if (!mime) mime = sniffImageType(bytes) || extToMime[(href || '').split('.').pop()!.toLowerCase()] || 'application/octet-stream';
        const ia = imageAttrs(bytes, mime);
        this.b.image(ia.src, w != null ? w / 20 : null, h != null ? h / 20 : null, { contentType: ia.contentType, placeholder: ia.placeholder, alt, name }, ctx.run);
      } else this.b.image('', w != null ? w / 20 : null, h != null ? h / 20 : null, { placeholder: true, alt, name }, ctx.run);
      return;
    }
    const obj = kid(el, 'draw:object') || kid(el, 'draw:object-ole');
    if (obj) {
      const repl = kids(el).find((k) => qn(k) === 'draw:image');
      if (!repl) this.b.image('', w != null ? w / 20 : null, h != null ? h / 20 : null, { placeholder: true, alt: alt || 'object', name }, ctx.run);
      return;
    }
    if (tb) {
      // text frames: their paragraphs flow inline into the anchor paragraph
      const ps = kids(tb);
      ps.forEach((p, i) => {
        if (qn(p) === 'text:p' || qn(p) === 'text:h') { if (i) this.b.text('\x0b', ctx.run); this.inlines(p, ctx); }
        else if (qn(p) === 'draw:frame') this.frame(p, ctx);
      });
    }
  }

  table(el: XEl, ctx: Ctx) {
    const ts = this.find('table', at(el, 'table:style-name'), ctx.styles);
    const attrs: any = { borders: false };
    if (ts) {
      const w = odfLen(ts.table['style:width']); if (w) attrs.widthTw = w;
      const al = ts.table['table:align']; if (al === 'center' || al === 'right') attrs.align = al;
      const ml = odfLen(ts.table['fo:margin-left']); if (ml && al !== 'center') attrs.indTw = ml;
    }
    // column widths
    const cols: number[] = [];
    const walkCols = (p: XEl) => {
      for (const c of kids(p)) {
        const cn = qn(c);
        if (cn === 'table:table-column') {
          const cs = this.find('table-column', at(c, 'table:style-name'), ctx.styles);
          const w = odfLen(cs?.col['style:column-width']) ?? 0;
          for (let i = 0; i < Math.min(1000, +(at(c, 'table:number-columns-repeated') || '1')); i++) cols.push(w);
        } else if (cn === 'table:table-columns' || cn === 'table:table-header-columns' || cn === 'table:table-column-group') walkCols(c);
      }
    };
    walkCols(el);
    this.b.startTable(attrs);
    let anyBorder = false;
    const rows = (p: XEl) => {
      for (const r of kids(p)) {
        const rn = qn(r);
        if (rn === 'table:table-rows' || rn === 'table:table-header-rows' || rn === 'table:table-row-group') { rows(r); continue; }
        if (rn !== 'table:table-row') continue;
        const rep = Math.min(100, +(at(r, 'table:number-rows-repeated') || '1'));
        for (let k = 0; k < rep; k++) {
          this.b.startRow();
          let col = 0;
          for (const c of kids(r)) {
            const cn = qn(c);
            if (cn === 'table:covered-table-cell') { col += +(at(c, 'table:number-columns-repeated') || '1'); continue; }
            if (cn !== 'table:table-cell') continue;
            const crep = Math.min(100, +(at(c, 'table:number-columns-repeated') || '1'));
            for (let j = 0; j < crep; j++) {
              const span = +(at(c, 'table:number-columns-spanned') || '1');
              const rspan = +(at(c, 'table:number-rows-spanned') || '1');
              const cs = this.find('table-cell', at(c, 'table:style-name'), ctx.styles);
              const ca: CellAttrs = { colspan: span, rowspan: rspan };
              const w = cols.slice(col, col + span).reduce((a, b) => a + b, 0);
              if (w) ca.widthTw = w;
              if (cs) {
                const bg = cs.cell['fo:background-color'];
                if (bg && /^#[0-9a-f]{6}$/i.test(bg)) ca.background = bg.slice(1).toUpperCase();
                const va = cs.cell['style:vertical-align'];
                if (va === 'middle' || va === 'bottom') ca.valign = va === 'middle' ? 'center' : 'bottom';
                const brd = [cs.cell['fo:border'], cs.cell['fo:border-top'], cs.cell['fo:border-left'], cs.cell['fo:border-bottom'], cs.cell['fo:border-right']];
                if (brd.some((x) => x && x !== 'none' && !/^0(\.0+)?\w*\s/.test(x))) anyBorder = true;
              }
              this.b.startCell(ca);
              this.blocks(c, { ...ctx, listLevel: -1, inItem: 0 });
              this.b.endCell();
              col += span;
            }
          }
          this.b.endRow();
        }
      }
    };
    rows(el);
    (this.b as any).tables[(this.b as any).tables.length - 1].attrs.borders = anyBorder;
    this.b.endTable();
  }
}

// ---------------------------------------------------------------- macros stored as Basic libraries

function readBasic(files: Record<string, Uint8Array>, wd: WordDocument) {
  const lc = files['Basic/script-lc.xml'];
  if (!lc) return;
  const libs = [...fromUtf8(lc).matchAll(/library:name="([^"]+)"/g)].map((m) => m[1]);
  const modules: VbaModule[] = [];
  let projectName = 'Project';
  for (const lib of libs) {
    const lb = files[`Basic/${lib}/script-lb.xml`];
    if (!lb) continue;
    const names = [...fromUtf8(lb).matchAll(/library:element library:name="([^"]+)"/g)].map((m) => m[1]);
    for (const nm of names) {
      const f = files[`Basic/${lib}/${nm}.xml`];
      if (!f) continue;
      const doc = parseXml(fromUtf8(f));
      const root = doc.documentElement;
      let code = (root.textContent || '').replace(/\r\n?/g, '\n');
      const mt = /^Rem Attribute VBA_ModuleType=(\w+)/m.exec(code);
      const vba = /Option VBASupport 1/i.test(code);
      const kind = at(root, 'script:moduleType');
      const type: VbaModule['type'] = mt ? (mt[1] === 'VBADocumentModule' ? 'document' : mt[1] === 'VBAClassModule' ? 'class' : mt[1] === 'VBAFormModule' ? 'form' : 'standard') : kind === 'document' ? 'document' : kind === 'class' ? 'class' : 'standard';
      code = code.replace(/^Rem Attribute VBA_ModuleType=\w+\n?/m, '').replace(/^Option VBASupport 1\n?/im, '').replace(/^Option ClassModule\n?/im, '');
      if (!vba && !code.trim()) continue;
      if (vba) projectName = lib;
      modules.push({ name: nm, type, code: withAttributes(nm, type, code.replace(/\n+$/, '\n')) });
    }
  }
  if (!modules.length || modules.every((m) => !splitAttributes(m.code).body.trim() && m.type !== 'document')) return;
  wd.vba = { name: projectName === 'Standard' ? 'Project' : projectName, modules, raw: null, dirty: true };
}

// ---------------------------------------------------------------- entry points

export function isFlatOdt(text: string): boolean {
  return /<office:document[\s>]/.test(text.slice(0, 4000)) && /opendocument/.test(text.slice(0, 4000));
}

export function readOdt(bytes: Uint8Array): WordDocument {
  if (bytes[0] === 0x3c || (bytes[0] === 0xef && bytes[3] === 0x3c)) return readFlatOdt(fromUtf8(bytes));
  const files = unzipSync(bytes);
  const get = (n: string) => (files[n] ? parseXml(fromUtf8(files[n])) : null);
  const r = new OdtReader();
  r.files = files;
  const wd = r.read(get('content.xml'), get('styles.xml'), get('meta.xml'));
  const mt = files['mimetype'] ? fromUtf8(files['mimetype']).trim() : '';
  wd.isTemplate = /template/.test(mt);
  wd.sourceFormat = wd.isTemplate ? 'ott' : 'odt';
  readBasic(files, wd);
  return wd;
}

export function readFlatOdt(text: string): WordDocument {
  const doc = parseXml(text);
  const r = new OdtReader();
  const wd = r.read(doc, doc, doc);
  wd.sourceFormat = 'fodt';
  return wd;
}

// ================================================================== writer

const NS_DECL = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"';

function textPropsXml(r: RunProps, fonts: Set<string>): string {
  const a: string[] = [];
  if (r.bold !== undefined) a.push(`fo:font-weight="${r.bold ? 'bold' : 'normal'}" style:font-weight-asian="${r.bold ? 'bold' : 'normal'}" style:font-weight-complex="${r.bold ? 'bold' : 'normal'}"`);
  if (r.italic !== undefined) a.push(`fo:font-style="${r.italic ? 'italic' : 'normal'}" style:font-style-asian="${r.italic ? 'italic' : 'normal'}" style:font-style-complex="${r.italic ? 'italic' : 'normal'}"`);
  if (r.underline !== undefined) {
    const u = r.underline;
    if (u === 'none') a.push('style:text-underline-style="none"');
    else {
      const map: Record<string, string> = { single: 'solid', double: 'solid', thick: 'solid', words: 'solid', dotted: 'dotted', dottedHeavy: 'dotted', dash: 'dash', dashLong: 'long-dash', dotDash: 'dot-dash', dotDotDash: 'dot-dot-dash', wave: 'wave', wavyDouble: 'wave', wavyHeavy: 'wave' };
      a.push(`style:text-underline-style="${map[u] || 'solid'}" style:text-underline-width="${u === 'thick' ? 'bold' : 'auto'}" style:text-underline-color="font-color"`);
      if (u === 'double' || u === 'wavyDouble') a.push('style:text-underline-type="double"');
      if (u === 'words') a.push('style:text-underline-mode="skip-white-space"');
    }
  }
  if (r.dstrike) a.push('style:text-line-through-style="solid" style:text-line-through-type="double"');
  else if (r.strike !== undefined) a.push(`style:text-line-through-style="${r.strike ? 'solid' : 'none'}"`);
  else if (r.dstrike === false) a.push('style:text-line-through-style="none"');
  if (r.vertAlign) a.push(`style:text-position="${r.vertAlign === 'superscript' ? 'super 58%' : r.vertAlign === 'subscript' ? 'sub 58%' : '0% 100%'}"`);
  if (r.font) { fonts.add(r.font); const n = esc(r.font); a.push(`style:font-name="${n}" style:font-name-asian="${n}" style:font-name-complex="${n}"`); }
  if (r.size) a.push(`fo:font-size="${r.size}pt" style:font-size-asian="${r.size}pt" style:font-size-complex="${r.size}pt"`);
  if (r.color) a.push(r.color === 'auto' ? 'style:use-window-font-color="true"' : `fo:color="#${r.color.toLowerCase()}"`);
  if (r.highlight && r.highlight !== 'none') a.push(`fo:background-color="${highlightToCss(r.highlight)}"`);
  else if (r.shade) a.push(`fo:background-color="#${r.shade.toLowerCase()}"`);
  if (r.caps !== undefined) a.push(`fo:text-transform="${r.caps ? 'uppercase' : 'none'}"`);
  if (r.smallCaps !== undefined) a.push(`fo:font-variant="${r.smallCaps ? 'small-caps' : 'normal'}"`);
  if (r.hidden) a.push('text:display="none"');
  if (r.spacing) a.push(`fo:letter-spacing="${twToIn(r.spacing)}"`);
  return a.length ? `<style:text-properties ${a.join(' ')}/>` : '';
}

function paraPropsXml(p: any, tabs?: any[]): string {
  const a: string[] = [];
  if (p.align) a.push(`fo:text-align="${({ left: 'start', right: 'end', center: 'center', justify: 'justify', both: 'justify', distribute: 'justify' } as Record<string, string>)[p.align as string] || 'start'}"`);
  if (p.indLeft != null) a.push(`fo:margin-left="${twToIn(p.indLeft)}"`);
  if (p.indRight != null) a.push(`fo:margin-right="${twToIn(p.indRight)}"`);
  if (p.indFirst != null) a.push(`fo:text-indent="${twToIn(p.indFirst)}" style:auto-text-indent="false"`);
  if (p.spBefore != null) a.push(`fo:margin-top="${twToIn(p.spBefore)}"`);
  if (p.spAfter != null) a.push(`fo:margin-bottom="${twToIn(p.spAfter)}"`);
  if (p.line != null) {
    if (p.lineRule === 'exact') a.push(`fo:line-height="${twToIn(p.line)}"`);
    else if (p.lineRule === 'atLeast') a.push(`style:line-height-at-least="${twToIn(p.line)}"`);
    else a.push(`fo:line-height="${Math.round(p.line / 2.4)}%"`);
  }
  if (p.pageBreakBefore) a.push('fo:break-before="page"');
  else if (p.breakColumn) a.push('fo:break-before="column"');
  if (p.keepNext) a.push('fo:keep-with-next="always"');
  if (p.keepLines) a.push('fo:keep-together="always"');
  if (p.shading) a.push(`fo:background-color="#${p.shading.toLowerCase()}"`);
  if (p.contextualSpacing) a.push('style:contextual-spacing="true"');
  let inner = '';
  if (tabs && tabs.length) {
    inner = '<style:tab-stops>' + tabs.filter((t) => t.pos != null && t.val !== 'clear').map((t) => `<style:tab-stop style:position="${twToIn(t.pos)}"${t.val && t.val !== 'left' && t.val !== 'start' ? ` style:type="${t.val === 'decimal' ? 'char' : t.val === 'end' ? 'right' : t.val}"${t.val === 'decimal' ? ' style:char=","' : ''}` : ''}${t.leader === 'dot' ? ' style:leader-style="dotted" style:leader-text="."' : t.leader === 'hyphen' ? ' style:leader-style="solid" style:leader-text="-"' : t.leader === 'underscore' ? ' style:leader-style="solid" style:leader-text="_"' : ''}/>`).join('') + '</style:tab-stops>';
  }
  if (!a.length && !inner) return '';
  return inner ? `<style:paragraph-properties ${a.join(' ')}>${inner}</style:paragraph-properties>` : `<style:paragraph-properties ${a.join(' ')}/>`;
}

/** ODF names of Word's built-in styles (as LibreOffice names them). */
const ODF_NAMES: Record<string, string> = { BodyText: 'Text body', Quote: 'Quotations', HTMLPreformatted: 'Preformatted Text', Hyperlink: 'Internet link', FootnoteText: 'Footnote', EndnoteText: 'Endnote', FootnoteReference: 'Footnote Symbol', EndnoteReference: 'Endnote Symbol', Header: 'Header', Footer: 'Footer', Caption: 'Caption', Strong: 'Strong Emphasis' };

export class OdtWriter {
  fonts = new Set<string>();
  pictures = new Map<string, { path: string; data: Uint8Array; mime: string }>();
  autoPara = new Map<string, string>(); // xml → name
  autoText = new Map<string, string>();
  autoOther: string[] = [];
  counter: ListCounter;
  tableNo = 0;
  frameNo = 0;
  styleNames = new Map<string, string>(); // word id → odf name
  listUsed = new Map<string, string>(); // numId → xml:id of the first list
  listSeq = 0;
  userFields = new Set<string>();

  constructor(public wd: WordDocument) { this.counter = new ListCounter(wd.numbering); }

  odfName(id: string | null | undefined): string {
    const st = this.wd.styles;
    if (!id) return 'Standard';
    if (this.styleNames.has(id)) return this.styleNames.get(id)!;
    const s = st.get(id);
    let n: string;
    if (!s) n = 'Standard';
    else if (id === st.defaultParagraphStyleId()) n = 'Standard';
    else n = encodeStyleName(this.displayName(id));
    this.styleNames.set(id, n);
    return n;
  }
  displayName(id: string): string {
    const s = this.wd.styles.get(id)!;
    const h = /^Heading(\d)$/.exec(id);
    return h ? `Heading ${h[1]}` : (ODF_NAMES[id] || s.name);
  }

  autoParaStyle(parent: string, props: string, listStyle: string | null, master: string | null = null): string {
    const key = `${parent}|${props}|${listStyle}|${master}`;
    let n = this.autoPara.get(key);
    if (!n) {
      n = `P${this.autoPara.size + 1}`;
      this.autoPara.set(key, n);
    }
    return n;
  }
  autoTextStyle(parent: string | null, props: string): string {
    const key = `${parent}|${props}`;
    let n = this.autoText.get(key);
    if (!n) { n = `T${this.autoText.size + 1}`; this.autoText.set(key, n); }
    return n;
  }

  listStyleName(numId: string): string { return `WWNum${numId}`; }

  listStyleXml(numId: string): string {
    const num = this.wd.numbering.nums.get(numId);
    const abs = num ? this.wd.numbering.abstracts.get(num.abstractId) : undefined;
    if (!abs) return '';
    const lv: string[] = [];
    for (let i = 0; i < 10; i++) {
      const l = abs.levels.find((x) => x.ilvl === i) || abs.levels[abs.levels.length - 1];
      if (!l) continue;
      const indLeft = l.indLeft ?? 720 * (i + 1);
      const hang = l.hanging ?? 360;
      const follow = l.suff === 'space' ? 'space' : l.suff === 'nothing' ? 'nothing' : 'listtab';
      const props = `<style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="${follow}"${follow === 'listtab' ? ` text:list-tab-stop-position="${twToIn(indLeft)}"` : ''} fo:text-indent="${twToIn(-hang)}" fo:margin-left="${twToIn(indLeft)}"/></style:list-level-properties>`;
      const tp = l.rPr ? textPropsXml(l.rPr, this.fonts) : '';
      if (l.numFmt === 'bullet') {
        lv.push(`<text:list-level-style-bullet text:level="${i + 1}" text:bullet-char="${esc(l.lvlText || '•')}">${props}${tp}</text:list-level-style-bullet>`);
      } else {
        const start = num!.startOverrides[i] ?? l.start ?? 1;
        const fmt = ({ decimal: '1', lowerLetter: 'a', upperLetter: 'A', lowerRoman: 'i', upperRoman: 'I', none: '', decimalZero: '01, 02, 03, ...' } as Record<string, string>)[l.numFmt] ?? '1';
        // prefix/suffix around the own number and the count of shown levels
        const text = l.lvlText || '';
        const m = /^(.*?)%(\d)(.*)$/.exec(text);
        let prefix = '', suffix = '', display = 1;
        if (m) {
          prefix = m[1];
          const rest = m[3];
          const lastIdx = text.lastIndexOf('%');
          suffix = text.slice(lastIdx + 2);
          display = (text.match(/%\d/g) || []).length;
          void rest;
        } else prefix = text;
        lv.push(`<text:list-level-style-number text:level="${i + 1}" loext:num-list-format="${esc(text.replace(/%(\d)/g, '%$1%'))}"${prefix ? ` style:num-prefix="${esc(prefix)}"` : ''}${suffix ? ` style:num-suffix="${esc(suffix)}"` : ''} style:num-format="${fmt}"${display > 1 ? ` text:display-levels="${display}"` : ''}${start !== 1 ? ` text:start-value="${start}"` : ''}>${props}${tp}</text:list-level-style-number>`);
      }
    }
    return `<text:list-style style:name="${this.listStyleName(numId)}">${lv.join('')}</text:list-style>`;
  }

  // ---------------------------------------------------------------- content

  body(doc: PMNode, out: string[], inHeader = false) {
    // group consecutive numbered paragraphs into text:list structures
    let open: { numId: string; depth: number } | null = null;
    const closeAll = () => {
      if (!open) return;
      for (let d = open.depth; d > 0; d--) out.push('</text:list-item></text:list>');
      open = null;
    };
    doc.forEach((n) => {
      if (n.type.name === 'paragraph') {
        const num = this.numOf(n);
        if (num) {
          const { numId, ilvl } = num;
          if (open && open.numId !== numId) closeAll();
          if (!open) {
            const xid = `list${++this.listSeq}`;
            const prev = this.listUsed.get(numId);
            out.push(`<text:list xml:id="${xid}" text:style-name="${this.listStyleName(numId)}"${prev ? ` text:continue-list="${prev}"` : ''}>`);
            if (!prev) this.listUsed.set(numId, xid);
            out.push('<text:list-item>');
            open = { numId, depth: 1 };
            for (let d = 1; d <= ilvl; d++) { out.push('<text:list><text:list-item>'); open.depth++; }
          } else {
            const target = ilvl + 1;
            while (open.depth > target) { out.push('</text:list-item></text:list>'); open.depth--; }
            if (open.depth === target) out.push('</text:list-item><text:list-item>');
            else while (open.depth < target) { out.push('<text:list><text:list-item>'); open.depth++; }
          }
          this.counter.next(numId, ilvl);
          this.paragraph(n, out, inHeader);
          return;
        }
        closeAll();
        this.paragraph(n, out, inHeader);
      } else if (n.type.name === 'table') { closeAll(); this.table(n, out, inHeader); }
    });
    closeAll();
  }

  numOf(p: PMNode): { numId: string; ilvl: number } | null {
    const st = this.wd.styles;
    const rp = st.resolvePara(p.attrs.styleId);
    const numId = p.attrs.numId ?? rp.numId;
    if (!numId || numId === '0' || !this.wd.numbering.nums.has(numId)) return null;
    return { numId, ilvl: Math.min(8, p.attrs.ilvl ?? rp.ilvl ?? 0) };
  }

  paragraph(p: PMNode, out: string[], inHeader: boolean) {
    const a = p.attrs as ParaAttrs;
    const st = this.wd.styles;
    const sid = a.styleId && st.get(a.styleId) ? a.styleId : null;
    const parent = this.odfName(sid);
    const h = /^Heading(\d)$/.exec(sid || '');
    const direct: any = {};
    for (const k of ['align', 'indLeft', 'indRight', 'indFirst', 'spBefore', 'spAfter', 'line', 'lineRule', 'keepNext', 'keepLines', 'pageBreakBefore', 'shading'] as const) if (a[k] != null && a[k] !== false) direct[k] = a[k];
    if (direct.line != null && !direct.lineRule) direct.lineRule = 'auto';
    const num = this.numOf(p);
    // a paragraph's own numbering which differs from its style's needs a list style on the paragraph
    const tabs = a.extra?.tabs;
    // split at page/column breaks: ODF breaks belong to paragraphs
    const segments: { nodes: PMNode[]; brk: 'page' | 'column' | null }[] = [{ nodes: [], brk: null }];
    p.forEach((c) => {
      if (c.type.name === 'page_break') segments.push({ nodes: [], brk: c.attrs.kind === 'column' ? 'column' : 'page' });
      else segments[segments.length - 1].nodes.push(c);
    });
    if (segments.length > 1 && segments[segments.length - 1].nodes.length === 0 && !inHeader) {
      // a break at the end of a paragraph: the next paragraph starts the new page
      const brk = segments.pop()!.brk;
      this.pendingBreak = brk;
    }
    segments.forEach((seg, i) => {
      const d = { ...direct };
      if (i > 0) { delete d.pageBreakBefore; delete d.spBefore; if (seg.brk === 'column') d.breakColumn = true; else d.pageBreakBefore = true; }
      if (i === 0 && this.pendingBreak && !inHeader) { if (this.pendingBreak === 'column') d.breakColumn = true; else d.pageBreakBefore = true; this.pendingBreak = null; }
      const props = paraPropsXml(d, tabs);
      const listStyle = num ? this.listStyleName(num.numId) : null;
      const sname = props || (num && st.resolvePara(sid).numId !== num.numId) ? this.autoParaStyle(parent, props, listStyle) : parent;
      const tag = h ? 'text:h' : 'text:p';
      const outline = h ? ` text:outline-level="${h[1]}"` : '';
      const inner = this.inlines(seg.nodes, sid);
      out.push(`<${tag} text:style-name="${esc(sname)}"${outline}>${inner}</${tag}>`);
    });
  }
  pendingBreak: 'page' | 'column' | null = null;

  inlines(nodes: PMNode[], styleId: string | null): string {
    const out: string[] = [];
    let link: Mark | null = null;
    const st = this.wd.styles;
    const sr = st.resolveRun(styleId);
    void sr;
    for (const n of nodes) {
      const lm = n.marks.find((m) => m.type.name === 'link') || null;
      if (link && (!lm || !lm.eq(link))) { out.push('</text:a>'); link = null; }
      if (lm && !link) {
        link = lm;
        const href = lm.attrs.href || (lm.attrs.anchor ? '#' + lm.attrs.anchor : '');
        out.push(`<text:a xlink:type="simple" xlink:href="${esc(href)}" text:style-name="Internet_20_link" text:visited-style-name="Visited_20_Internet_20_Link">`);
      }
      const r: RunProps = {};
      let cs: string | null = null;
      for (const m of n.marks) {
        if (m.type.name === 'link') continue;
        if (m.type.name === 'cstyle') { cs = m.attrs.val; continue; }
        (r as any)[m.type.name] = m.attrs.val;
      }
      if (cs === 'Hyperlink' && lm) cs = null;
      const props = textPropsXml(r, this.fonts);
      const csName = cs && st.get(cs) ? this.odfName(cs) : null;
      const span = props ? this.autoTextStyle(csName, props) : csName;
      const wrap = (s: string) => (span ? `<text:span text:style-name="${esc(span)}">${s}</text:span>` : s);
      switch (n.type.name) {
        case 'text': out.push(wrap(odfText(n.text || ''))); break;
        case 'hard_break': out.push('<text:line-break/>'); break;
        case 'field': out.push(wrap(this.field(n.attrs.code || '', n.attrs.result || ''))); break;
        case 'bookmark': out.push(`<text:bookmark-${n.attrs.kind === 'end' ? 'end' : 'start'} text:name="${esc(n.attrs.name)}"/>`); break;
        case 'image': out.push(this.image(n)); break;
        case 'footnote_ref': out.push(this.note(n)); break;
      }
    }
    if (link) out.push('</text:a>');
    return out.join('');
  }

  field(code: string, result: string): string {
    const c = code.trim();
    const kw = (/^(\S+)/.exec(c)?.[1] || '').toUpperCase();
    const r = esc(result);
    switch (kw) {
      case 'PAGE': return `<text:page-number text:select-page="current">${r || '1'}</text:page-number>`;
      case 'NUMPAGES': return `<text:page-count>${r || '1'}</text:page-count>`;
      case 'NUMWORDS': return `<text:word-count>${r}</text:word-count>`;
      case 'NUMCHARS': return `<text:character-count>${r}</text:character-count>`;
      case 'DATE': return `<text:date>${r}</text:date>`;
      case 'TIME': return `<text:time>${r}</text:time>`;
      case 'CREATEDATE': return `<text:creation-date>${r}</text:creation-date>`;
      case 'SAVEDATE': return `<text:modification-date>${r}</text:modification-date>`;
      case 'PRINTDATE': return `<text:print-date>${r}</text:print-date>`;
      case 'TITLE': return `<text:title>${r}</text:title>`;
      case 'SUBJECT': return `<text:subject>${r}</text:subject>`;
      case 'KEYWORDS': return `<text:keywords>${r}</text:keywords>`;
      case 'COMMENTS': return `<text:description>${r}</text:description>`;
      case 'AUTHOR': return `<text:initial-creator>${r}</text:initial-creator>`;
      case 'LASTSAVEDBY': return `<text:creator>${r}</text:creator>`;
      case 'FILENAME': return `<text:file-name text:display="name-and-extension">${r}</text:file-name>`;
      case 'TEMPLATE': return `<text:template-name>${r}</text:template-name>`;
      case 'REVNUM': return `<text:editing-cycles>${r}</text:editing-cycles>`;
      case 'DOCVARIABLE': {
        const name = (/^DOCVARIABLE\s+"?([^"\s\\]+)/i.exec(c)?.[1]) || '';
        if (!name) break;
        this.userFields.add(name);
        return `<text:user-field-get text:name="${esc(name)}">${r}</text:user-field-get>`;
      }
      case 'DOCPROPERTY': {
        const name = (/^DOCPROPERTY\s+"?([^"\\]+?)"?(\s|$)/i.exec(c)?.[1]) || '';
        if (name && this.wd.customProps.has(name)) return `<text:user-defined text:name="${esc(name)}">${r}</text:user-defined>`;
        break;
      }
      case 'REF': case 'PAGEREF': {
        const name = /^\S+\s+(\S+)/.exec(c)?.[1];
        if (name && !name.startsWith('\\')) return `<text:bookmark-ref text:reference-format="${kw === 'PAGEREF' ? 'page' : 'text'}" text:ref-name="${esc(name)}">${r}</text:bookmark-ref>`;
        break;
      }
      case 'SEQ': {
        const name = /^SEQ\s+(\S+)/i.exec(c)?.[1] || 'Figure';
        return `<text:sequence text:name="${esc(name)}" style:num-format="1" text:formula="ooow:${esc(name)}+1">${r}</text:sequence>`;
      }
    }
    void INLINE_FIELDS;
    return odfText(result);
  }

  image(n: PMNode): string {
    const parsed = parseDataUrl(n.attrs.src || '');
    const w = n.attrs.width ? `${+(n.attrs.width / 72).toFixed(4)}in` : null;
    const h = n.attrs.height ? `${+(n.attrs.height / 72).toFixed(4)}in` : null;
    const name = `Image${++this.frameNo}`;
    const size = `${w ? ` svg:width="${w}"` : ''}${h ? ` svg:height="${h}"` : ''}`;
    const desc = n.attrs.alt ? `<svg:desc>${esc(n.attrs.alt)}</svg:desc>` : '';
    if (!parsed) return `<draw:frame draw:style-name="fr1" draw:name="${name}" text:anchor-type="as-char"${size}><draw:text-box><text:p>${esc(n.attrs.alt || '')}</text:p></draw:text-box>${desc}</draw:frame>`;
    const mime = sniffImageType(parsed.data) || parsed.mime;
    const key = n.attrs.src;
    let pic = this.pictures.get(key);
    if (!pic) {
      pic = { path: `Pictures/image${this.pictures.size + 1}.${mimeToExt(mime) === 'jpeg' ? 'jpg' : mimeToExt(mime)}`, data: parsed.data, mime };
      this.pictures.set(key, pic);
    }
    return `<draw:frame draw:style-name="fr1" draw:name="${name}" text:anchor-type="as-char"${size} draw:z-index="0"><draw:image xlink:href="${pic.path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad" draw:mime-type="${mime}"/>${desc}</draw:frame>`;
  }

  noteNo = { footnote: 0, endnote: 0 };
  note(n: PMNode): string {
    const kind: 'footnote' | 'endnote' = n.attrs.kind === 'endnote' ? 'endnote' : 'footnote';
    const doc = (kind === 'footnote' ? this.wd.footnotes : this.wd.endnotes).get(n.attrs.id);
    const no = ++this.noteNo[kind];
    const inner: string[] = [];
    if (doc) this.body(doc, inner, true);
    return `<text:note text:id="${kind === 'footnote' ? 'ftn' : 'edn'}${no}" text:note-class="${kind}"><text:note-citation>${kind === 'footnote' ? no : toRomanLower(no)}</text:note-citation><text:note-body>${inner.join('') || '<text:p text:style-name="Footnote"/>'}</text:note-body></text:note>`;
  }

  table(t: PMNode, out: string[], inHeader: boolean) {
    const name = `Table${++this.tableNo}`;
    const a = t.attrs;
    // grid
    type Slot = { cell: PMNode | null; covered: boolean };
    const grid: Slot[][] = [];
    t.forEach((row, _o, r) => {
      grid[r] = grid[r] || [];
      let c = 0;
      row.forEach((cell) => {
        while (grid[r][c]) c++;
        const cs = cell.attrs.colspan || 1, rs = cell.attrs.rowspan || 1;
        for (let dr = 0; dr < rs; dr++) for (let dc = 0; dc < cs; dc++) {
          grid[r + dr] = grid[r + dr] || [];
          grid[r + dr][c + dc] = { cell: dr === 0 && dc === 0 ? cell : null, covered: !(dr === 0 && dc === 0) };
        }
        c += cs;
      });
    });
    const ncols = Math.max(1, ...grid.map((r) => r.length));
    const widths: number[] = Array(ncols).fill(0);
    grid.forEach((row) => row.forEach((s, c) => {
      if (!s?.cell || widths[c]) return;
      const cw = s.cell.attrs.colwidth as number[] | null;
      if (cw && cw.length) cw.forEach((w, k) => { if (!widths[c + k]) widths[c + k] = w * 15; });
      else if (s.cell.attrs.widthTw && (s.cell.attrs.colspan || 1) === 1) widths[c] = s.cell.attrs.widthTw;
    }));
    const textWidth = this.wd.section.pageWidth - this.wd.section.marginLeft - this.wd.section.marginRight;
    const known = widths.filter(Boolean);
    const fill = known.length ? Math.max(360, Math.round((textWidth - known.reduce((x, y) => x + y, 0)) / Math.max(1, ncols - known.length))) : Math.round(textWidth / ncols);
    for (let i = 0; i < ncols; i++) if (!widths[i]) widths[i] = fill;
    const total = widths.reduce((x, y) => x + y, 0);
    const align = a.align === 'center' ? 'center' : a.align === 'right' ? 'right' : a.indTw ? 'margins' : 'left';
    this.autoOther.push(`<style:style style:name="${name}" style:family="table"><style:table-properties style:width="${twToIn(total)}" table:align="${align === 'margins' ? 'left' : align}"${a.indTw ? ` fo:margin-left="${twToIn(a.indTw)}"` : ''}/></style:style>`);
    const colNames: string[] = [];
    widths.forEach((w, i) => {
      const cn = `${name}.C${i + 1}`;
      this.autoOther.push(`<style:style style:name="${cn}" style:family="table-column"><style:table-column-properties style:column-width="${twToIn(w)}"/></style:style>`);
      colNames.push(cn);
    });
    const cellStyles = new Map<string, string>();
    const cellStyle = (cell: PMNode): string => {
      const border = a.borders ? 'fo:border="0.5pt solid #000000"' : 'fo:border="none"';
      const bg = cell.attrs.background ? ` fo:background-color="#${String(cell.attrs.background).toLowerCase()}"` : '';
      const va = cell.attrs.valign === 'center' ? ' style:vertical-align="middle"' : cell.attrs.valign === 'bottom' ? ' style:vertical-align="bottom"' : '';
      const key = border + bg + va;
      let n = cellStyles.get(key);
      if (!n) {
        n = `${name}.S${cellStyles.size + 1}`;
        cellStyles.set(key, n);
        this.autoOther.push(`<style:style style:name="${n}" style:family="table-cell"><style:table-cell-properties fo:padding-left="0.075in" fo:padding-right="0.075in" fo:padding-top="0in" fo:padding-bottom="0in" ${border}${bg}${va}/></style:style>`);
      }
      return n;
    };
    out.push(`<table:table table:name="${name}" table:style-name="${name}">`);
    colNames.forEach((cn) => out.push(`<table:table-column table:style-name="${cn}"/>`));
    grid.forEach((row) => {
      out.push('<table:table-row>');
      for (let c = 0; c < ncols; c++) {
        const s = row[c];
        if (!s || s.covered) { out.push('<table:covered-table-cell/>'); continue; }
        const cell = s.cell!;
        const cs = cell.attrs.colspan || 1, rs = cell.attrs.rowspan || 1;
        const inner: string[] = [];
        const saved = this.counter;
        this.body(cell, inner, inHeader);
        this.counter = saved;
        out.push(`<table:table-cell table:style-name="${cellStyle(cell)}" office:value-type="string"${cs > 1 ? ` table:number-columns-spanned="${cs}"` : ''}${rs > 1 ? ` table:number-rows-spanned="${rs}"` : ''}>${inner.join('') || '<text:p/>'}</table:table-cell>`);
      }
      out.push('</table:table-row>');
    });
    out.push('</table:table>');
  }

  // ---------------------------------------------------------------- styles.xml

  stylesXml(headerXml: Record<string, string>): string {
    const st = this.wd.styles;
    const defs: string[] = [];
    const dr = st.docDefaults.rPr;
    const dp = st.docDefaults.pPr;
    defs.push(`<style:default-style style:family="paragraph">${paraPropsXml({ ...dp, line: dp.line, lineRule: dp.lineRule }, undefined).replace('/>', ` style:tab-stop-distance="${twToIn(this.wd.settings.defaultTabStop || 708)}"/>`).replace('<style:paragraph-properties  ', '<style:paragraph-properties ') || `<style:paragraph-properties style:tab-stop-distance="${twToIn(this.wd.settings.defaultTabStop || 708)}"/>`}${textPropsXml({ font: dr.font, size: dr.size }, this.fonts)}</style:default-style>`);
    defs.push('<style:default-style style:family="table"><style:table-properties table:border-model="collapsing"/></style:default-style>');
    const used = new Set<string>();
    for (const s of st.styles.values()) {
      if (s.type !== 'paragraph' && s.type !== 'character') continue;
      const name = this.odfName(s.id);
      if (used.has(name)) continue;
      used.add(name);
      const family = s.type === 'character' ? 'text' : 'paragraph';
      const display = s.id === st.defaultParagraphStyleId() ? 'Standard' : this.displayName(s.id);
      const parent = s.basedOn && st.get(s.basedOn) && st.get(s.basedOn)!.type === s.type ? this.odfName(s.basedOn) : null;
      const next = s.next && st.get(s.next) ? this.odfName(s.next) : null;
      const h = /^Heading(\d)$/.exec(s.id);
      const pPr: any = { ...s.pPr };
      const numId = pPr.numId && pPr.numId !== '0' && this.wd.numbering.nums.has(pPr.numId) ? pPr.numId : null;
      const attrs = [`style:name="${name}"`, display !== name ? `style:display-name="${esc(display)}"` : '', `style:family="${family}"`, parent ? `style:parent-style-name="${parent}"` : '', next ? `style:next-style-name="${next}"` : '', h ? `style:default-outline-level="${h[1]}"` : '', numId ? `style:list-style-name="${this.listStyleName(numId)}"` : '', family === 'paragraph' ? `style:class="${h ? 'text' : 'text'}"` : ''].filter(Boolean).join(' ');
      const inner = (family === 'paragraph' ? paraPropsXml(pPr, pPr.tabs) : '') + textPropsXml(s.rPr, this.fonts);
      defs.push(inner ? `<style:style ${attrs}>${inner}</style:style>` : `<style:style ${attrs}/>`);
    }
    if (!used.has('Standard')) defs.unshift('<style:style style:name="Standard" style:family="paragraph" style:class="text"/>');
    if (!used.has('Internet_20_link')) defs.push('<style:style style:name="Internet_20_link" style:display-name="Internet link" style:family="text"><style:text-properties fo:color="#0563c1" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>');
    defs.push('<style:style style:name="Visited_20_Internet_20_Link" style:display-name="Visited Internet Link" style:family="text"><style:text-properties fo:color="#954f72" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>');
    if (!used.has('Footnote')) defs.push('<style:style style:name="Footnote" style:family="paragraph" style:parent-style-name="Standard" style:class="extra"><style:paragraph-properties fo:margin-left="0in" fo:margin-right="0in" fo:text-indent="0in"/><style:text-properties fo:font-size="10pt"/></style:style>');
    defs.push('<style:style style:name="Graphics" style:family="graphic"><style:graphic-properties text:anchor-type="as-char" svg:y="0in" style:vertical-pos="top" style:vertical-rel="baseline"/></style:style>');
    // list styles for every numbering instance used by styles or paragraphs
    const lists = [...this.wd.numbering.nums.keys()].map((id) => this.listStyleXml(id)).join('');
    const sec = this.wd.section;
    const hasH = !!(this.wd.headers.default || this.wd.headers.even || this.wd.headers.first);
    const hasF = !!(this.wd.footers.default || this.wd.footers.even || this.wd.footers.first);
    const hdrH = Math.max(0, sec.marginTop - sec.header);
    const ftrH = Math.max(0, sec.marginBottom - sec.footer);
    const layout = `<style:page-layout style:name="Mpm1"><style:page-layout-properties fo:page-width="${twToIn(sec.pageWidth)}" fo:page-height="${twToIn(sec.pageHeight)}" style:print-orientation="${sec.orientation}" fo:margin-top="${twToIn(hasH ? sec.header : sec.marginTop)}" fo:margin-bottom="${twToIn(hasF ? sec.footer : sec.marginBottom)}" fo:margin-left="${twToIn(sec.marginLeft)}" fo:margin-right="${twToIn(sec.marginRight)}" style:writing-mode="lr-tb"${sec.pgNumStart ? ` style:first-page-number="${sec.pgNumStart}"` : ''}>${sec.cols > 1 ? `<style:columns fo:column-count="${sec.cols}" fo:column-gap="0.5in"/>` : ''}</style:page-layout-properties><style:header-style>${hasH ? `<style:header-footer-properties fo:min-height="${twToIn(hdrH)}" fo:margin-bottom="${twToIn(Math.max(0, hdrH - 280))}" style:dynamic-spacing="true"/>` : ''}</style:header-style><style:footer-style>${hasF ? `<style:header-footer-properties fo:min-height="${twToIn(ftrH)}" fo:margin-top="${twToIn(Math.max(0, ftrH - 280))}" style:dynamic-spacing="true"/>` : ''}</style:footer-style></style:page-layout>`;
    const autoStyles = this.autoStylesXml(true);
    const master = `<style:master-page style:name="Standard" style:page-layout-name="Mpm1">${headerXml.header ? `<style:header>${headerXml.header}</style:header>` : ''}${headerXml.headerEven ? `<style:header-left>${headerXml.headerEven}</style:header-left>` : ''}${headerXml.headerFirst ? `<style:header-first>${headerXml.headerFirst}</style:header-first>` : ''}${headerXml.footer ? `<style:footer>${headerXml.footer}</style:footer>` : ''}${headerXml.footerEven ? `<style:footer-left>${headerXml.footerEven}</style:footer-left>` : ''}${headerXml.footerFirst ? `<style:footer-first>${headerXml.footerFirst}</style:footer-first>` : ''}</style:master-page>`;
    return `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles ${NS_DECL} office:version="1.3"><office:font-face-decls>${this.fontDecls()}</office:font-face-decls><office:styles>${defs.join('')}${lists}<text:notes-configuration text:note-class="footnote" style:num-format="1" text:start-value="0" text:footnotes-position="page" text:start-numbering-at="document"/><text:notes-configuration text:note-class="endnote" style:num-format="i" text:start-value="0"/></office:styles><office:automatic-styles>${layout}${autoStyles}</office:automatic-styles><office:master-styles>${master}</office:master-styles></office:document-styles>`;
  }

  fontDecls(): string {
    return [...this.fonts].map((f) => `<style:font-face style:name="${esc(f)}" svg:font-family="${esc(/\s/.test(f) ? `'${f}'` : f)}"/>`).join('');
  }

  autoStylesXml(reset: boolean): string {
    const out: string[] = [];
    for (const [key, name] of this.autoPara) {
      const [parent, props, list, master] = key.split('|');
      out.push(`<style:style style:name="${name}" style:family="paragraph" style:parent-style-name="${parent}"${list !== 'null' ? ` style:list-style-name="${list}"` : ''}${master !== 'null' ? ` style:master-page-name="${master}"` : ''}>${props}</style:style>`);
    }
    for (const [key, name] of this.autoText) {
      const i = key.indexOf('|');
      const parent = key.slice(0, i), props = key.slice(i + 1);
      out.push(`<style:style style:name="${name}" style:family="text"${parent !== 'null' ? ` style:parent-style-name="${parent}"` : ''}>${props}</style:style>`);
    }
    out.push(...this.autoOther);
    if (this.frameNo) out.push('<style:style style:name="fr1" style:family="graphic" style:parent-style-name="Graphics"><style:graphic-properties style:vertical-pos="top" style:vertical-rel="baseline" style:mirror="none" fo:clip="rect(0in, 0in, 0in, 0in)"/></style:style>');
    if (reset) { this.autoPara = new Map(); this.autoText = new Map(); this.autoOther = []; this.frameNo = 0; }
    return out.join('');
  }

  metaXml(): string {
    const p = this.wd.props;
    const m: string[] = [];
    const tag = (t: string, v?: string) => { if (v) m.push(`<${t}>${esc(v)}</${t}>`); };
    m.push('<meta:generator>NewWord</meta:generator>');
    tag('dc:title', p.title); tag('dc:subject', p.subject); tag('dc:description', p.description);
    if (p.keywords) for (const k of p.keywords.split(/\s*[,;]\s*/).filter(Boolean)) tag('meta:keyword', k);
    tag('meta:initial-creator', p.creator); tag('dc:creator', p.lastModifiedBy || p.creator);
    const dt = (v?: string) => (v ? v.replace(/Z$/, '') : undefined);
    tag('meta:creation-date', dt(p.created)); tag('dc:date', dt(p.modified));
    if (p.revision) tag('meta:editing-cycles', p.revision);
    if (this.wd.attachedTemplate && this.wd.attachedTemplate !== 'Normal.dotm') m.push(`<meta:template xlink:type="simple" xlink:actuate="onRequest" xlink:title="${esc(this.wd.attachedTemplate)}" xlink:href=""/>`);
    for (const [k, v] of [['Company', p.company], ['Manager', p.manager], ['Category', p.category]] as const) if (v) m.push(`<meta:user-defined meta:name="${k}">${esc(v)}</meta:user-defined>`);
    for (const [k, v] of this.wd.customProps) m.push(`<meta:user-defined meta:name="${esc(k)}"${typeof v === 'number' ? ' meta:value-type="float"' : typeof v === 'boolean' ? ' meta:value-type="boolean"' : ''}>${esc(String(v))}</meta:user-defined>`);
    return `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS_DECL} office:version="1.3"><office:meta>${m.join('')}</office:meta></office:document-meta>`;
  }

  write(template = false): Uint8Array {
    const wd = this.wd;
    const doc = insertBookmarkMarkers(wd.doc, wd.bookmarks);
    // headers and footers first: their automatic styles go to styles.xml
    const hx: Record<string, string> = {};
    const story = (d?: PMNode) => { if (!d) return ''; const o: string[] = []; const saved = this.counter; this.counter = new ListCounter(this.wd.numbering); this.body(d, o, true); this.counter = saved; return o.join(''); };
    hx.header = story(wd.headers.default); hx.footer = story(wd.footers.default);
    if (wd.settings.evenAndOddHeaders) { hx.headerEven = story(wd.headers.even); hx.footerEven = story(wd.footers.even); }
    if (wd.section.titlePg) { hx.headerFirst = story(wd.headers.first) || '<text:p/>'; hx.footerFirst = story(wd.footers.first) || '<text:p/>'; }
    const hfAuto = this.autoStylesXml(true);
    const bodyOut: string[] = [];
    this.body(doc, bodyOut);
    const contentAuto = this.autoStylesXml(true);
    const styles = this.stylesXml(hx).replace('</office:automatic-styles>', hfAuto + '</office:automatic-styles>');
    const decls: string[] = [];
    const vars = new Set([...wd.variables.keys(), ...this.userFields]);
    if (vars.size) decls.push('<text:user-field-decls>' + [...vars].map((k) => `<text:user-field-decl office:value-type="string" office:string-value="${esc(wd.variables.get(k) ?? '')}" text:name="${esc(k)}"/>`).join('') + '</text:user-field-decls>');
    const content = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS_DECL} office:version="1.3"><office:font-face-decls>${this.fontDecls()}</office:font-face-decls><office:automatic-styles>${contentAuto}</office:automatic-styles><office:body><office:text>${decls.join('')}${bodyOut.join('') || '<text:p text:style-name="Standard"/>'}</office:text></office:body></office:document-content>`;
    const mime = template ? 'application/vnd.oasis.opendocument.text-template' : 'application/vnd.oasis.opendocument.text';
    const files: Record<string, Uint8Array | [Uint8Array, any]> = {};
    files['mimetype'] = [strToU8(mime), { level: 0 }];
    const manifest: string[] = [`<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${mime}"/>`];
    const add = (path: string, data: Uint8Array, type: string) => { files[path] = data; manifest.push(`<manifest:file-entry manifest:full-path="${esc(path)}" manifest:media-type="${type}"/>`); };
    add('content.xml', utf8(content), 'text/xml');
    add('styles.xml', utf8(styles), 'text/xml');
    add('meta.xml', utf8(this.metaXml()), 'text/xml');
    for (const pic of this.pictures.values()) add(pic.path, pic.data, pic.mime);
    if (wd.vba && wd.vba.modules.length) this.writeBasic(add);
    files['META-INF/manifest.xml'] = utf8(`<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">${manifest.join('')}</manifest:manifest>`);
    return zipSync(files as any, { level: 6 });
  }

  /** Word macros as LibreOffice "VBA support" Basic modules, so they survive in the ODT. */
  writeBasic(add: (path: string, data: Uint8Array, type: string) => void) {
    const vba = this.wd.vba!;
    const lib = /^[A-Za-z_]\w*$/.test(vba.name || '') && vba.name !== 'Standard' ? vba.name : 'Project';
    const doctype = (t: string, dtd: string) => `<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE ${t} PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "${dtd}">\n`;
    add('Basic/script-lc.xml', utf8(doctype('library:libraries', 'libraries.dtd') + `<library:libraries xmlns:library="http://openoffice.org/2000/library" xmlns:xlink="http://www.w3.org/1999/xlink">\n <library:library library:name="Standard" library:link="false"/>\n <library:library library:name="${lib}" library:link="false"/>\n</library:libraries>`), 'text/xml');
    add('Basic/Standard/script-lb.xml', utf8(doctype('library:library', 'library.dtd') + '<library:library xmlns:library="http://openoffice.org/2000/library" library:name="Standard" library:readonly="false" library:passwordprotected="false"/>'), 'text/xml');
    const els: string[] = [];
    for (const m of vba.modules) {
      const body = splitAttributes(m.code).body;
      const vt = m.type === 'document' ? 'VBADocumentModule' : m.type === 'class' ? 'VBAClassModule' : m.type === 'form' ? 'VBAFormModule' : 'VBAModule';
      const mt = m.type === 'document' ? 'document' : m.type === 'class' || m.type === 'form' ? 'class' : 'normal';
      const code = `Rem Attribute ${'VBA_ModuleType'}=${vt}\nOption VBASupport 1\n${m.type === 'class' || m.type === 'form' ? 'Option ClassModule\n' : ''}${body}\n`;
      add(`Basic/${lib}/${m.name}.xml`, utf8(doctype('script:module', 'module.dtd') + `<script:module xmlns:script="http://openoffice.org/2000/script" script:name="${esc(m.name)}" script:language="StarBasic" script:moduleType="${mt}">${esc(code).replace(/'/g, '&apos;')}</script:module>`), 'text/xml');
      els.push(` <library:element library:name="${esc(m.name)}"/>`);
    }
    add(`Basic/${lib}/script-lb.xml`, utf8(doctype('library:library', 'library.dtd') + `<library:library xmlns:library="http://openoffice.org/2000/library" library:name="${lib}" library:readonly="false" library:passwordprotected="false">\n${els.join('\n')}\n</library:library>`), 'text/xml');
  }
}

/** Text with ODF whitespace elements. */
function odfText(s: string): string {
  let out = '';
  let spaces = 0;
  const flush = (atStart: boolean) => {
    if (!spaces) return;
    if (atStart) out += spaces === 1 ? '<text:s/>' : `<text:s text:c="${spaces}"/>`;
    else out += ' ' + (spaces > 1 ? (spaces === 2 ? '<text:s/>' : `<text:s text:c="${spaces - 1}"/>`) : '');
    spaces = 0;
  };
  let start = true;
  for (const ch of s) {
    if (ch === ' ') { spaces++; continue; }
    flush(start && out === '');
    start = false;
    if (ch === '\t') out += '<text:tab/>';
    else if (ch === '\n' || ch === '\x0b') out += '<text:line-break/>';
    else out += esc(ch);
  }
  flush(out === '');
  return out;
}

function toRomanLower(n: number): string {
  const map: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let s = '';
  for (const [v, r] of map) while (n >= v) { s += r; n -= v; }
  return s;
}

export function writeOdt(wd: WordDocument, opts: { template?: boolean } = {}): Uint8Array {
  return new OdtWriter(wd).write(!!opts.template);
}

export { HIGHLIGHT_NAMES, RUN_PROP_KEYS, twToCm, schema };
