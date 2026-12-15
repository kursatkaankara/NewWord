/**
 * Word style sheet: paragraph / character / table styles with basedOn inheritance,
 * document defaults and helpers to resolve effective formatting and produce CSS.
 */
import { ParaAttrs, twipToPt, lineHeightCss, fontStack, highlightToCss } from './schema';

export interface RunProps {
  bold?: boolean; italic?: boolean; underline?: string; strike?: boolean; dstrike?: boolean;
  vertAlign?: string; font?: string; size?: number; color?: string; highlight?: string; shade?: string;
  caps?: boolean; smallCaps?: boolean; hidden?: boolean; spacing?: number;
}
export type ParaProps = Partial<Omit<ParaAttrs, 'styleId' | 'sectPr' | 'extra'>> & { contextualSpacing?: boolean; outlineLvl?: number; tabs?: any[] };

export type StyleType = 'paragraph' | 'character' | 'table' | 'numbering';
export interface StyleDef {
  id: string;
  name: string;
  type: StyleType;
  basedOn?: string | null;
  next?: string | null;
  link?: string | null;
  pPr: ParaProps;
  rPr: RunProps;
  builtIn?: boolean;
  quick?: boolean; // shown in the styles gallery (qFormat)
  uiPriority?: number;
  hidden?: boolean;
  raw?: string; // original XML for round-trip of unsupported properties (table styles)
}

export const RUN_PROP_KEYS: (keyof RunProps)[] = ['bold', 'italic', 'underline', 'strike', 'dstrike', 'vertAlign', 'font', 'size', 'color', 'highlight', 'shade', 'caps', 'smallCaps', 'hidden', 'spacing'];
export const PARA_PROP_KEYS = ['align', 'indLeft', 'indRight', 'indFirst', 'spBefore', 'spAfter', 'line', 'lineRule', 'numId', 'ilvl', 'keepNext', 'keepLines', 'pageBreakBefore', 'shading'] as const;

/** Built-in style names in English (as stored in files) mapped to Turkish UI names. */
export const BUILTIN_LOCAL_NAMES: Record<string, { tr: string; en: string }> = {
  normal: { tr: 'Normal', en: 'Normal' },
  'heading 1': { tr: 'Başlık 1', en: 'Heading 1' }, 'heading 2': { tr: 'Başlık 2', en: 'Heading 2' },
  'heading 3': { tr: 'Başlık 3', en: 'Heading 3' }, 'heading 4': { tr: 'Başlık 4', en: 'Heading 4' },
  'heading 5': { tr: 'Başlık 5', en: 'Heading 5' }, 'heading 6': { tr: 'Başlık 6', en: 'Heading 6' },
  'heading 7': { tr: 'Başlık 7', en: 'Heading 7' }, 'heading 8': { tr: 'Başlık 8', en: 'Heading 8' },
  'heading 9': { tr: 'Başlık 9', en: 'Heading 9' },
  title: { tr: 'Konu Başlığı', en: 'Title' }, subtitle: { tr: 'Alt Konu Başlığı', en: 'Subtitle' },
  quote: { tr: 'Alıntı', en: 'Quote' }, 'intense quote': { tr: 'Güçlü Alıntı', en: 'Intense Quote' },
  'list paragraph': { tr: 'Liste Paragraf', en: 'List Paragraph' }, 'no spacing': { tr: 'Aralık Yok', en: 'No Spacing' },
  strong: { tr: 'Güçlü', en: 'Strong' }, emphasis: { tr: 'Vurgu', en: 'Emphasis' },
  hyperlink: { tr: 'Köprü', en: 'Hyperlink' }, 'table grid': { tr: 'Tablo Kılavuzu', en: 'Table Grid' },
  header: { tr: 'Üstbilgi', en: 'Header' }, footer: { tr: 'Altbilgi', en: 'Footer' },
  caption: { tr: 'Resim Yazısı', en: 'Caption' }, 'default paragraph font': { tr: 'Varsayılan Paragraf Yazı Tipi', en: 'Default Paragraph Font' },
  'footnote text': { tr: 'Dipnot Metni', en: 'Footnote Text' }, 'footnote reference': { tr: 'Dipnot Başvurusu', en: 'Footnote Reference' },
  'body text': { tr: 'Gövde Metni', en: 'Body Text' }, 'list bullet': { tr: 'Liste Madde İşareti', en: 'List Bullet' },
  'list number': { tr: 'Liste Numarası', en: 'List Number' }, 'table normal': { tr: 'Normal Tablo', en: 'Table Normal' },
  'toc 1': { tr: 'T 1', en: 'TOC 1' }, 'toc 2': { tr: 'T 2', en: 'TOC 2' }, 'toc 3': { tr: 'T 3', en: 'TOC 3' },
  'subtle emphasis': { tr: 'Hafif Vurgulama', en: 'Subtle Emphasis' }, 'intense emphasis': { tr: 'Güçlü Vurgulama', en: 'Intense Emphasis' },
  'book title': { tr: 'Kitap Başlığı', en: 'Book Title' },
};

/** WdBuiltinStyle constants → English built-in name. */
export const WD_BUILTIN_STYLE: Record<number, string> = {
  [-1]: 'Normal', [-2]: 'heading 1', [-3]: 'heading 2', [-4]: 'heading 3', [-5]: 'heading 4', [-6]: 'heading 5',
  [-7]: 'heading 6', [-8]: 'heading 7', [-9]: 'heading 8', [-10]: 'heading 9', [-20]: 'toc 1', [-21]: 'toc 2', [-22]: 'toc 3',
  [-30]: 'footnote text', [-32]: 'header', [-33]: 'footer', [-35]: 'caption', [-38]: 'footnote reference',
  [-49]: 'List Bullet', [-50]: 'List Number', [-63]: 'Title', [-66]: 'Default Paragraph Font', [-67]: 'Body Text',
  [-75]: 'Subtitle', [-86]: 'Hyperlink', [-88]: 'Strong', [-89]: 'Emphasis', [-106]: 'Normal Table', [-155]: 'Table Grid',
  [-158]: 'No Spacing', [-180]: 'List Paragraph', [-181]: 'Quote', [-182]: 'Intense Quote',
  [-260]: 'Subtle Emphasis', [-261]: 'Intense Emphasis', [-265]: 'Book Title',
};

export class StyleSheet {
  styles = new Map<string, StyleDef>();
  docDefaults: { rPr: RunProps; pPr: ParaProps } = { rPr: {}, pPr: {} };
  /** Raw latentStyles XML kept for round-tripping. */
  latentXml: string | null = null;

  static createDefault(): StyleSheet {
    const s = new StyleSheet();
    s.docDefaults = {
      rPr: { font: 'Calibri', size: 11 },
      pPr: { spAfter: 160, line: 259, lineRule: 'auto' },
    };
    const add = (d: Partial<StyleDef> & { id: string; name: string; type: StyleType }) =>
      s.add({ pPr: {}, rPr: {}, builtIn: true, ...d });
    add({ id: 'Normal', name: 'Normal', type: 'paragraph', quick: true, uiPriority: 0 });
    add({ id: 'DefaultParagraphFont', name: 'Default Paragraph Font', type: 'character', uiPriority: 1, hidden: true });
    add({ id: 'TableNormal', name: 'Normal Table', type: 'table', hidden: true });
    const hColor = '2F5496';
    const heads: [number, RunProps, ParaProps][] = [
      [1, { font: 'Calibri Light', size: 16, color: hColor }, { spBefore: 240, spAfter: 0 }],
      [2, { font: 'Calibri Light', size: 13, color: hColor }, { spBefore: 40, spAfter: 0 }],
      [3, { font: 'Calibri Light', size: 12, color: '1F3763' }, { spBefore: 40, spAfter: 0 }],
      [4, { font: 'Calibri Light', italic: true, color: hColor }, { spBefore: 40, spAfter: 0 }],
      [5, { font: 'Calibri Light', color: hColor }, { spBefore: 40, spAfter: 0 }],
      [6, { font: 'Calibri Light', color: '1F3763' }, { spBefore: 40, spAfter: 0 }],
      [7, { font: 'Calibri Light', italic: true, color: '1F3763' }, { spBefore: 40, spAfter: 0 }],
      [8, { font: 'Calibri Light', size: 10.5, color: '272727' }, { spBefore: 40, spAfter: 0 }],
      [9, { font: 'Calibri Light', size: 10.5, italic: true, color: '272727' }, { spBefore: 40, spAfter: 0 }],
    ];
    for (const [lvl, rPr, pPr] of heads) {
      add({ id: `Heading${lvl}`, name: `heading ${lvl}`, type: 'paragraph', basedOn: 'Normal', next: 'Normal', quick: true, uiPriority: 9,
        rPr, pPr: { ...pPr, keepNext: true, keepLines: true, outlineLvl: lvl - 1 } });
    }
    add({ id: 'Title', name: 'Title', type: 'paragraph', basedOn: 'Normal', next: 'Normal', quick: true, uiPriority: 10,
      rPr: { font: 'Calibri Light', size: 28, spacing: -10 }, pPr: { spAfter: 0, line: 240, lineRule: 'auto', contextualSpacing: true } });
    add({ id: 'Subtitle', name: 'Subtitle', type: 'paragraph', basedOn: 'Normal', next: 'Normal', quick: true, uiPriority: 11,
      rPr: { color: '5A5A5A', spacing: 15 }, pPr: {} });
    add({ id: 'NoSpacing', name: 'No Spacing', type: 'paragraph', quick: true, uiPriority: 1, pPr: { spAfter: 0, line: 240, lineRule: 'auto' } });
    add({ id: 'Quote', name: 'Quote', type: 'paragraph', basedOn: 'Normal', next: 'Normal', quick: true, uiPriority: 29,
      rPr: { italic: true, color: '404040' }, pPr: { spBefore: 200, spAfter: 160, indLeft: 864, indRight: 864, align: 'center' } });
    add({ id: 'IntenseQuote', name: 'Intense Quote', type: 'paragraph', basedOn: 'Normal', next: 'Normal', quick: true, uiPriority: 30,
      rPr: { italic: true, color: '4472C4' }, pPr: { spBefore: 360, spAfter: 360, indLeft: 864, indRight: 864, align: 'center' } });
    add({ id: 'ListParagraph', name: 'List Paragraph', type: 'paragraph', basedOn: 'Normal', quick: true, uiPriority: 34, pPr: { indLeft: 720, contextualSpacing: true } });
    add({ id: 'Caption', name: 'caption', type: 'paragraph', basedOn: 'Normal', next: 'Normal', uiPriority: 35, rPr: { italic: true, size: 9, color: '44546A' }, pPr: { spAfter: 200, line: 240, lineRule: 'auto' } });
    add({ id: 'Header', name: 'header', type: 'paragraph', basedOn: 'Normal', uiPriority: 99, pPr: { spAfter: 0, line: 240, lineRule: 'auto' } });
    add({ id: 'Footer', name: 'footer', type: 'paragraph', basedOn: 'Normal', uiPriority: 99, pPr: { spAfter: 0, line: 240, lineRule: 'auto' } });
    add({ id: 'FootnoteText', name: 'footnote text', type: 'paragraph', basedOn: 'Normal', uiPriority: 99, rPr: { size: 10 }, pPr: { spAfter: 0, line: 240, lineRule: 'auto' } });
    add({ id: 'FootnoteReference', name: 'footnote reference', type: 'character', basedOn: 'DefaultParagraphFont', uiPriority: 99, rPr: { vertAlign: 'superscript' } });
    add({ id: 'Strong', name: 'Strong', type: 'character', basedOn: 'DefaultParagraphFont', quick: true, uiPriority: 22, rPr: { bold: true } });
    add({ id: 'Emphasis', name: 'Emphasis', type: 'character', basedOn: 'DefaultParagraphFont', quick: true, uiPriority: 20, rPr: { italic: true } });
    add({ id: 'Hyperlink', name: 'Hyperlink', type: 'character', basedOn: 'DefaultParagraphFont', uiPriority: 99, rPr: { color: '0563C1', underline: 'single' } });
    add({ id: 'TableGrid', name: 'Table Grid', type: 'table', basedOn: 'TableNormal', uiPriority: 39, pPr: { spAfter: 0, line: 240, lineRule: 'auto' } });
    add({ id: 'HTMLPreformatted', name: 'HTML Preformatted', type: 'paragraph', basedOn: 'Normal', uiPriority: 99, rPr: { font: 'Courier New', size: 10 }, pPr: { spAfter: 0, line: 240, lineRule: 'auto' } });
    return s;
  }

  add(def: StyleDef) { this.styles.set(def.id, def); return def; }

  get(id: string | null | undefined): StyleDef | undefined {
    if (!id) return undefined;
    return this.styles.get(id);
  }

  /** Default paragraph style id (usually "Normal"). */
  defaultParagraphStyleId(): string {
    for (const s of this.styles.values()) if (s.type === 'paragraph' && s.name.toLowerCase() === 'normal') return s.id;
    return 'Normal';
  }

  /** Find a style by id, English/Turkish name or WdBuiltinStyle constant. */
  find(nameOrId: string | number): StyleDef | undefined {
    if (typeof nameOrId === 'number') {
      const n = WD_BUILTIN_STYLE[nameOrId];
      if (!n) return undefined;
      nameOrId = n;
    }
    const key = String(nameOrId).toLowerCase();
    if (this.styles.has(String(nameOrId))) return this.styles.get(String(nameOrId));
    for (const s of this.styles.values()) if (s.name.toLowerCase() === key || s.id.toLowerCase() === key) return s;
    for (const [builtin, loc] of Object.entries(BUILTIN_LOCAL_NAMES)) {
      if (loc.tr.toLocaleLowerCase('tr') === String(nameOrId).toLocaleLowerCase('tr') || loc.en.toLowerCase() === key) {
        for (const s of this.styles.values()) if (s.name.toLowerCase() === builtin) return s;
      }
    }
    return undefined;
  }

  /** Ensure a built-in style exists (adding it from the defaults if missing). */
  ensure(nameOrId: string | number): StyleDef | undefined {
    const found = this.find(nameOrId);
    if (found) return found;
    const def = StyleSheet.defaults().find(nameOrId);
    if (def) {
      const copy: StyleDef = JSON.parse(JSON.stringify(def));
      if (copy.basedOn && !this.styles.has(copy.basedOn)) copy.basedOn = this.defaultParagraphStyleId();
      this.add(copy);
      return copy;
    }
    return undefined;
  }

  private static _defaults: StyleSheet | null = null;
  static defaults(): StyleSheet { return (this._defaults ??= StyleSheet.createDefault()); }

  displayName(s: StyleDef, lang: string = 'tr'): string {
    const b = BUILTIN_LOCAL_NAMES[s.name.toLowerCase()];
    if (b) return lang.startsWith('tr') ? b.tr : b.en;
    return s.name;
  }

  /** Chain of styles from the root ancestor down to the style itself. */
  chain(id: string | null | undefined): StyleDef[] {
    const out: StyleDef[] = [];
    const seen = new Set<string>();
    let cur = this.get(id);
    while (cur && !seen.has(cur.id)) {
      out.unshift(cur);
      seen.add(cur.id);
      cur = this.get(cur.basedOn || undefined);
    }
    return out;
  }

  resolveRun(paraStyleId: string | null | undefined, charStyleId?: string | null): RunProps {
    const r: RunProps = { ...this.docDefaults.rPr };
    const pid = paraStyleId || this.defaultParagraphStyleId();
    for (const s of this.chain(pid)) Object.assign(r, s.rPr);
    if (charStyleId) for (const s of this.chain(charStyleId)) mergeRun(r, s.rPr);
    return r;
  }

  resolvePara(paraStyleId: string | null | undefined): ParaProps {
    const p: ParaProps = { ...this.docDefaults.pPr };
    const pid = paraStyleId || this.defaultParagraphStyleId();
    for (const s of this.chain(pid)) Object.assign(p, s.pPr);
    return p;
  }

  clone(): StyleSheet {
    const s = new StyleSheet();
    s.docDefaults = JSON.parse(JSON.stringify(this.docDefaults));
    for (const [k, v] of this.styles) s.styles.set(k, JSON.parse(JSON.stringify(v)));
    s.latentXml = this.latentXml;
    return s;
  }

  /** CSS rules for the editor; scoped under the given selector. */
  toCss(scope = '.nw-doc'): string {
    const rules: string[] = [];
    const base = { ...this.docDefaults.rPr };
    rules.push(`${scope} { ${runCss(base)} }`);
    for (const s of this.styles.values()) {
      if (s.type === 'paragraph') {
        const r = this.resolveRun(s.id);
        const p = this.resolvePara(s.id);
        rules.push(`${scope} p[data-style="${cssEsc(s.id)}"] { ${runCss(r)} ${paraCss(p)} }`);
        if (p.contextualSpacing) {
          rules.push(`${scope} p[data-style="${cssEsc(s.id)}"]:has(+ p[data-style="${cssEsc(s.id)}"]) { padding-bottom: 0 }`);
          rules.push(`${scope} p[data-style="${cssEsc(s.id)}"] + p[data-style="${cssEsc(s.id)}"] { padding-top: 0 }`);
        }
      } else if (s.type === 'character') {
        const r: RunProps = {};
        for (const c of this.chain(s.id)) Object.assign(r, c.rPr);
        rules.push(`${scope} [data-cstyle="${cssEsc(s.id)}"] { ${runCss(r, true)} }`);
      } else if (s.type === 'table') {
        const p: ParaProps = {};
        for (const c of this.chain(s.id)) Object.assign(p, c.pPr);
        const css = paraCss(p);
        if (css) rules.push(`${scope} table[data-style="${cssEsc(s.id)}"] p { ${css} }`);
      }
    }
    // Paragraphs whose style is unknown fall back to Normal.
    const normal = this.defaultParagraphStyleId();
    rules.unshift(`${scope} p { ${runCss(this.resolveRun(normal))} ${paraCss(this.resolvePara(normal))} }`);
    return rules.join('\n');
  }
}

function cssEsc(s: string) { return s.replace(/["\\]/g, '\\$&'); }

export function mergeRun(into: RunProps, from: RunProps) {
  for (const k of RUN_PROP_KEYS) {
    const v = (from as any)[k];
    if (v === undefined) continue;
    (into as any)[k] = v;
  }
}

export function runCss(r: RunProps, partial = false): string {
  const s: string[] = [];
  if (r.font) s.push(`font-family:${fontStack(r.font)}`);
  if (r.size) s.push(`font-size:${r.size}pt`);
  if (r.bold !== undefined) s.push(`font-weight:${r.bold ? 'bold' : 'normal'}`);
  else if (!partial) s.push('font-weight:normal');
  if (r.italic !== undefined) s.push(`font-style:${r.italic ? 'italic' : 'normal'}`);
  if (r.color && r.color !== 'auto') s.push(`color:#${r.color}`);
  const deco: string[] = [];
  if (r.underline && r.underline !== 'none') deco.push('underline');
  if (r.strike) deco.push('line-through');
  if (deco.length) s.push(`text-decoration:${deco.join(' ')}`);
  if (r.caps) s.push('text-transform:uppercase');
  if (r.smallCaps) s.push('font-variant:small-caps');
  if (r.highlight) s.push(`background-color:${highlightToCss(r.highlight)}`);
  if (r.spacing) s.push(`letter-spacing:${twipToPt(r.spacing)}pt`);
  if (r.vertAlign === 'superscript') s.push('vertical-align:super;font-size:smaller');
  if (r.vertAlign === 'subscript') s.push('vertical-align:sub;font-size:smaller');
  return s.map((x) => x + ';').join(' ');
}

export function paraCss(p: ParaProps): string {
  const s: string[] = [];
  if (p.align) s.push(`text-align:${p.align}`);
  s.push(`margin-left:${twipToPt(p.indLeft || 0)}pt`);
  s.push(`margin-right:${twipToPt(p.indRight || 0)}pt`);
  s.push(`text-indent:${twipToPt(p.indFirst || 0)}pt`);
  s.push(`padding-top:${twipToPt(p.spBefore || 0)}pt`);
  s.push(`padding-bottom:${twipToPt(p.spAfter || 0)}pt`);
  s.push(`line-height:${lineHeightCss(p.line ?? 240, p.lineRule || 'auto')}`);
  if (p.shading) s.push(`background-color:#${p.shading}`);
  return s.map((x) => x + ';').join(' ');
}
