/**
 * WordprocessingML (.docx/.docm/.dotx/.dotm, and namespace-compatible XML variants) reader.
 */
import { Node as PMNode, Mark } from 'prosemirror-model';
import { unzipSync } from 'fflate';
import { schema, ParaAttrs, defaultParaAttrs } from '../../model/schema';
import { WordDocument, SectionProps } from '../../model/document';
import { StyleSheet, StyleDef, RunProps } from '../../model/styles';
import { Numbering, NumLevel } from '../../model/numbering';
import { XEl, attr, child, elements, localName, textOf, parseXml, descendants } from '../../util/xml';
import { fromUtf8, dataUrl, sniffImageType, displayableImage, extToMime } from '../../util/bytes';
import {
  ZipFiles, REL, Rel, readRels, getFile, readXmlPart, parseTheme, ThemeFonts, parseRunProps, parseParaProps, parseSectPr,
} from './ooxml';
import { readVbaProject } from '../../vba/ovba';
import { XMLSerializer as XSer } from '@xmldom/xmldom';

export function unzip(bytes: Uint8Array): ZipFiles {
  return unzipSync(bytes);
}

export function readDocx(bytes: Uint8Array): WordDocument {
  return readDocxFiles(unzip(bytes));
}

export function runPropsToMarks(r: RunProps, cstyle?: string | null): readonly Mark[] {
  let set: readonly Mark[] = Mark.none;
  const m = schema.marks;
  const add = (mk: Mark) => { set = mk.addToSet(set); };
  if (cstyle) add(m.cstyle.create({ val: cstyle }));
  if (r.bold !== undefined) add(m.bold.create({ val: r.bold }));
  if (r.italic !== undefined) add(m.italic.create({ val: r.italic }));
  if (r.underline !== undefined) add(m.underline.create({ val: r.underline }));
  if (r.strike !== undefined) add(m.strike.create({ val: r.strike }));
  if (r.dstrike !== undefined) add(m.dstrike.create({ val: r.dstrike }));
  if (r.vertAlign && r.vertAlign !== 'baseline') add(m.vertAlign.create({ val: r.vertAlign }));
  if (r.font) add(m.font.create({ val: r.font }));
  if (r.size) add(m.size.create({ val: r.size }));
  if (r.color) add(m.color.create({ val: r.color }));
  if (r.highlight && r.highlight !== 'none') add(m.highlight.create({ val: r.highlight }));
  if (r.shade) add(m.shade.create({ val: r.shade }));
  if (r.caps !== undefined) add(m.caps.create({ val: r.caps }));
  if (r.smallCaps !== undefined) add(m.smallCaps.create({ val: r.smallCaps }));
  if (r.hidden !== undefined) add(m.hidden.create({ val: r.hidden }));
  if (r.spacing) add(m.spacing.create({ val: r.spacing }));
  return set;
}

export function paraPropsToAttrs(p: ReturnType<typeof parseParaProps>, styleId: string | null): ParaAttrs {
  const a: ParaAttrs = { ...defaultParaAttrs, styleId };
  for (const k of ['align', 'indLeft', 'indRight', 'indFirst', 'spBefore', 'spAfter', 'line', 'lineRule', 'numId', 'ilvl', 'keepNext', 'keepLines', 'pageBreakBefore', 'shading'] as const) {
    if ((p as any)[k] !== undefined) (a as any)[k] = (p as any)[k];
  }
  if (p.tabs || p.contextualSpacing !== undefined || p.outlineLvl !== undefined) {
    a.extra = { tabs: p.tabs, contextualSpacing: p.contextualSpacing, outlineLvl: p.outlineLvl };
  }
  return a;
}

interface FieldState {
  code: string; phase: 'code' | 'result'; emitted: boolean; link?: { href: string; anchor: string | null };
  /** Collecting the result text of a single-paragraph field that becomes a `field` node. */
  inline?: boolean; buf?: string; marks?: readonly Mark[] | null;
}

const SPECIAL_FIELDS = /^(PAGE|NUMPAGES|SECTIONPAGES)\b/i;
/** Fields whose result is plain text inside one paragraph: kept as `field` nodes so macros see them. */
export const INLINE_FIELDS = /^(?:=|(?:DOCVARIABLE|DOCPROPERTY|MERGEFIELD|MERGESEQ|MERGEREC|REF|PAGEREF|NOTEREF|STYLEREF|SEQ|DATE|TIME|CREATEDATE|SAVEDATE|PRINTDATE|EDITTIME|FILENAME|FILESIZE|AUTHOR|TITLE|SUBJECT|KEYWORDS|COMMENTS|LASTSAVEDBY|NUMWORDS|NUMCHARS|USERNAME|USERINITIALS|USERADDRESS|TEMPLATE|REVNUM|INFO|SECTION|SYMBOL|LISTNUM|AUTONUM|AUTONUMLGL|AUTONUMOUT|MACROBUTTON|QUOTE|IF|ASK|FILLIN|SET|COMPARE|BIDIOUTLINE|GOTOBUTTON|BARCODE|DISPLAYBARCODE)\b)/i;

export class BodyParser {
  fieldStack: FieldState[] = [];
  bookmarkNames = new Map<string, string>();
  pendingMarkers: PMNode[] = [];
  floating: PMNode[] = [];
  imageCache = new Map<string, { src: string; mime: string }>();

  constructor(
    public files: ZipFiles,
    public part: string,
    public rels: Map<string, Rel>,
    public theme: ThemeFonts,
    public wd: WordDocument,
  ) {}

  blocks(container: XEl): PMNode[] {
    const out: PMNode[] = [];
    for (const el of elements(container)) this.block(el, out);
    if (this.pendingMarkers.length) {
      out.push(schema.node('paragraph', null, this.pendingMarkers));
      this.pendingMarkers = [];
    }
    return out;
  }

  block(el: XEl, out: PMNode[]) {
    switch (localName(el)) {
      case 'p': {
        out.push(this.paragraph(el));
        if (this.floating.length) { out.push(...this.floating); this.floating = []; }
        break;
      }
      case 'tbl': {
        const t = this.table(el);
        if (t) out.push(t);
        break;
      }
      case 'sdt': {
        const c = child(el, 'sdtContent');
        if (c) for (const e of elements(c)) this.block(e, out);
        break;
      }
      case 'customXml': case 'ins': case 'moveTo': case 'smartTag':
        for (const e of elements(el)) this.block(e, out);
        break;
      case 'AlternateContent': {
        const choice = child(el, 'Choice') || child(el, 'Fallback');
        if (choice) for (const e of elements(choice)) this.block(e, out);
        break;
      }
      case 'bookmarkStart': case 'bookmarkEnd':
        this.marker(el, this.pendingMarkers);
        break;
      case 'annotation': // Word 2003 XML bookmarks (aml:annotation)
        this.annotation(el, this.pendingMarkers);
        break;
      case 'sect': case 'sub-section': // Word 2003 XML wrappers
        for (const e of elements(el)) this.block(e, out);
        break;
      case 'oMathPara': {
        out.push(schema.node('paragraph', { ...defaultParaAttrs, align: 'center' }, this.mathText(el)));
        break;
      }
    }
  }

  marker(el: XEl, into: PMNode[]) {
    const id = attr(el, 'w:id') || '';
    if (localName(el) === 'bookmarkStart') {
      const name = attr(el, 'w:name') || '';
      if (!name) return;
      this.bookmarkNames.set(id, name);
      into.push(schema.node('bookmark', { name, kind: 'start' }));
    } else {
      const name = this.bookmarkNames.get(id);
      if (name) into.push(schema.node('bookmark', { name, kind: 'end' }));
    }
  }

  annotation(el: XEl, into: PMNode[]) {
    const t = attr(el, 'w:type') || '';
    if (t === 'Word.Bookmark.Start') {
      const name = attr(el, 'w:name') || '';
      if (!name) return;
      this.bookmarkNames.set('a' + (attr(el, 'aml:id') || ''), name);
      into.push(schema.node('bookmark', { name, kind: 'start' }));
    } else if (t === 'Word.Bookmark.End') {
      const name = this.bookmarkNames.get('a' + (attr(el, 'aml:id') || ''));
      if (name) into.push(schema.node('bookmark', { name, kind: 'end' }));
    } else if (t === 'Word.Insertion') {
      // tracked insertion: content is part of the text
      for (const c of elements(el, 'content')) this.inlines(c, into, Mark.none);
    }
  }

  /** Word 2003 XML stores footnote/endnote text inline in the reference run. */
  inlineNote(el: XEl, out: PMNode[], marks: readonly Mark[]) {
    const kind = localName(el) === 'endnote' ? 'endnote' : 'footnote';
    const map = kind === 'footnote' ? this.wd.footnotes : this.wd.endnotes;
    let n = map.size + 1;
    while (map.has(String(n))) n++;
    const id = String(n);
    const saved = { fs: this.fieldStack, pm: this.pendingMarkers, fl: this.floating };
    this.fieldStack = []; this.pendingMarkers = []; this.floating = [];
    const bl = this.blocks(el);
    this.fieldStack = saved.fs; this.pendingMarkers = saved.pm; this.floating = saved.fl;
    map.set(id, stripMarkers(schema.node('doc', null, bl.length ? bl : [schema.node('paragraph')])));
    out.push(schema.node('footnote_ref', { id, kind, custom: null }, undefined, marks.filter((m) => m.type !== schema.marks.cstyle)));
  }

  paragraph(p: XEl): PMNode {
    const pPr = child(p, 'pPr');
    const props = parseParaProps(pPr);
    let styleId = attr(child(pPr, 'pStyle'), 'w:val');
    if (styleId && !this.wd.styles.get(styleId)) {
      const byName = this.wd.styles.find(styleId);
      styleId = byName ? byName.id : styleId;
    }
    const attrs = paraPropsToAttrs(props, styleId);
    const sp = child(pPr, 'sectPr');
    if (sp) {
      const s = parseSectPr(sp) as any;
      delete s.headerRefs; delete s.footerRefs;
      attrs.sectPr = s;
    }
    const inline: PMNode[] = [];
    if (this.pendingMarkers.length) { inline.push(...this.pendingMarkers); this.pendingMarkers = []; }
    this.inlines(p, inline, Mark.none);
    this.releaseCollectors(inline);
    return schema.node('paragraph', attrs, inline);
  }

  inlines(container: XEl, out: PMNode[], baseMarks: readonly Mark[]) {
    for (const el of elements(container)) {
      switch (localName(el)) {
        case 'r': this.run(el, out, baseMarks); break;
        case 'hyperlink': case 'hlink': {
          const rid = attr(el, 'r:id');
          const anchor = attr(el, 'w:anchor') || attr(el, 'w:bookmark');
          let href = attr(el, 'w:dest') || '';
          if (rid && this.rels.get(rid)) href = this.rels.get(rid)!.target;
          const link = schema.marks.link.create({ href: href || (anchor ? '#' + anchor : ''), anchor: anchor || null });
          this.inlines(el, out, link.addToSet(baseMarks));
          break;
        }
        case 'fldSimple': {
          const instr = (attr(el, 'w:instr') || '').trim();
          if (SPECIAL_FIELDS.test(instr)) {
            out.push(schema.node('field', { code: instr, result: textOf(el) }));
          } else if (INLINE_FIELDS.test(instr) && !this.suppressed()) {
            const r0 = descendants(el, 'r')[0];
            const rPr = r0 ? child(r0, 'rPr') : null;
            let fm = baseMarks;
            for (const m of runPropsToMarks(parseRunProps(rPr, this.theme), attr(child(rPr, 'rStyle'), 'w:val'))) fm = m.addToSet(fm);
            const collector = this.collector();
            if (collector) collector.buf += textOf(el);
            else out.push(schema.node('field', { code: instr, result: descendants(el, 't').map(textOf).join('') }, undefined, fm));
          } else {
            const link = this.hyperlinkFromCode(instr);
            this.inlines(el, out, link ? schema.marks.link.create(link).addToSet(baseMarks) : baseMarks);
          }
          break;
        }
        case 'bookmarkStart': case 'bookmarkEnd':
          this.marker(el, out);
          break;
        case 'annotation':
          this.annotation(el, out);
          break;
        case 'ins': case 'moveTo': case 'smartTag': case 'customXml': case 'dir': case 'bdo':
          this.inlines(el, out, baseMarks);
          break;
        case 'sdt': {
          const c = child(el, 'sdtContent');
          if (c) this.inlines(c, out, baseMarks);
          break;
        }
        case 'AlternateContent': {
          const choice = child(el, 'Choice') || child(el, 'Fallback');
          if (choice) this.inlines(choice, out, baseMarks);
          break;
        }
        case 'oMath': out.push(...this.mathText(el)); break;
        case 'pict': case 'drawing': this.drawing(el, out, baseMarks); break;
      }
    }
  }

  mathText(el: XEl): PMNode[] {
    const t = descendants(el, 't').map((x) => textOf(x)).join('');
    return t ? [schema.text(t, [schema.marks.italic.create({ val: true }), schema.marks.font.create({ val: 'Cambria Math' })])] : [];
  }

  hyperlinkFromCode(code: string): { href: string; anchor: string | null } | null {
    const m = /^\s*HYPERLINK\s+(?:\\l\s+)?"([^"]*)"(?:\s+\\l\s+"([^"]*)")?/i.exec(code);
    if (!m) return null;
    const local = /\\l/.test(code.split('"')[0]);
    if (local) return { href: '#' + m[1], anchor: m[1] };
    return { href: m[1], anchor: m[2] || null };
  }

  /** The innermost field collecting its result as text, if any. */
  collector(): FieldState | undefined {
    for (let i = this.fieldStack.length - 1; i >= 0; i--) if (this.fieldStack[i].inline) return this.fieldStack[i];
    return undefined;
  }

  /** A paragraph ends inside a collecting field: its result spans paragraphs, so keep it as plain text. */
  releaseCollectors(out: PMNode[]) {
    for (const f of this.fieldStack) {
      if (!f.inline) continue;
      if (f.buf) out.push(schema.text(f.buf, f.marks || Mark.none));
      f.inline = false; f.buf = '';
    }
  }

  inField(): FieldState | undefined {
    return this.fieldStack[this.fieldStack.length - 1];
  }

  /** True when run content must be suppressed (field codes or replaced field results). */
  suppressed(): boolean {
    for (const f of this.fieldStack) {
      if (f.phase === 'code') return true;
      if (SPECIAL_FIELDS.test(f.code.trim())) return true;
    }
    return false;
  }

  run(r: XEl, out: PMNode[], baseMarks: readonly Mark[]) {
    const rPr = child(r, 'rPr');
    const props = parseRunProps(rPr, this.theme);
    const cstyle = attr(child(rPr, 'rStyle'), 'w:val');
    let marks = baseMarks;
    for (const m of runPropsToMarks(props, cstyle)) marks = m.addToSet(marks);
    const linkField = this.fieldStack.find((f) => f.phase === 'result' && f.link);
    if (linkField) marks = schema.marks.link.create(linkField.link).addToSet(marks);

    const text = (t: string) => {
      if (!t || this.suppressed()) return;
      const c = this.collector();
      if (c) { c.buf += t; if (!c.marks) c.marks = marks; return; }
      out.push(schema.text(t, marks));
    };
    for (const el of elements(r)) {
      switch (localName(el)) {
        case 't': text(textOf(el)); break;
        case 'tab': case 'ptab': text('\t'); break;
        case 'noBreakHyphen': text('‑'); break;
        case 'softHyphen': text('­'); break;
        case 'sym': {
          const ch = attr(el, 'w:char');
          if (ch) text(String.fromCharCode(parseInt(ch, 16)));
          break;
        }
        case 'br': case 'cr': {
          if (this.suppressed()) break;
          const type = attr(el, 'w:type');
          if (type === 'page') out.push(schema.node('page_break', { kind: 'page' }, undefined, marks));
          else if (type === 'column') out.push(schema.node('page_break', { kind: 'column' }, undefined, marks));
          else out.push(schema.node('hard_break', null, undefined, marks));
          break;
        }
        case 'fldChar': {
          const t = attr(el, 'w:fldCharType');
          if (t === 'begin') this.fieldStack.push({ code: '', phase: 'code', emitted: false });
          else if (t === 'separate') {
            const f = this.inField();
            if (f) {
              f.phase = 'result';
              const code = f.code.trim();
              if (SPECIAL_FIELDS.test(code) && !this.fieldStack.slice(0, -1).some((x) => x.phase === 'code')) {
                out.push(schema.node('field', { code, result: '' }, undefined, marks));
                f.emitted = true;
              }
              const link = this.hyperlinkFromCode(code);
              if (link) f.link = link;
              else if (!f.emitted && INLINE_FIELDS.test(code) && !this.suppressed()) { f.inline = true; f.buf = ''; f.marks = null; }
            }
          } else if (t === 'end') {
            const f = this.fieldStack.pop();
            if (f && !f.emitted && SPECIAL_FIELDS.test(f.code.trim()) && !this.suppressed()) out.push(schema.node('field', { code: f.code.trim(), result: '' }, undefined, marks));
            else if (f && f.inline) {
              const outer = this.collector();
              if (outer) outer.buf += f.buf || '';
              else out.push(schema.node('field', { code: f.code.trim(), result: f.buf || '' }, undefined, f.marks || marks));
            }
          }
          break;
        }
        case 'instrText': {
          const f = this.inField();
          if (f && f.phase === 'code') f.code += textOf(el);
          break;
        }
        case 'footnoteReference': case 'endnoteReference': {
          if (this.suppressed()) break;
          const id = attr(el, 'w:id') || '0';
          out.push(schema.node('footnote_ref', { id, kind: localName(el) === 'footnoteReference' ? 'footnote' : 'endnote', custom: null }));
          break;
        }
        case 'drawing': case 'pict': case 'object':
          if (!this.suppressed()) this.drawing(el, out, marks);
          break;
        case 'AlternateContent': {
          const choice = child(el, 'Choice') || child(el, 'Fallback');
          if (choice) {
            const fake = choice;
            for (const e of elements(fake)) {
              if (localName(e) === 'drawing' || localName(e) === 'pict') this.drawing(e, out, marks);
            }
          }
          break;
        }
        case 'footnoteRef': case 'endnoteRef': break;
        case 'footnote': case 'endnote':
          if (!this.suppressed()) this.inlineNote(el, out, marks);
          break;
      }
    }
  }

  loadImage(rid: string | null): { src: string; mime: string } | null {
    if (!rid) return null;
    if (this.imageCache.has(rid)) return this.imageCache.get(rid)!;
    const rel = this.rels.get(rid);
    if (!rel || rel.external) return null;
    const bytes = getFile(this.files, rel.target);
    if (!bytes) return null;
    const ext = rel.target.split('.').pop()!.toLowerCase();
    const mime = sniffImageType(bytes) || extToMime[ext] || 'application/octet-stream';
    const res = { src: dataUrl(bytes, mime), mime };
    this.imageCache.set(rid, res);
    return res;
  }

  imageNode(img: { src: string; mime: string }, wPt: number | null, hPt: number | null, alt: string, marks: readonly Mark[]): PMNode {
    return schema.node('image', {
      src: img.src, width: wPt, height: hPt, alt, contentType: img.mime, placeholder: !displayableImage(img.mime),
    }, undefined, marks.filter((m) => m.type === schema.marks.link));
  }

  /** DrawingML / VML pictures and text boxes. */
  drawing(el: XEl, out: PMNode[], marks: readonly Mark[]) {
    const ln = localName(el);
    if (ln === 'drawing') {
      for (const holder of elements(el)) {
        const extent = child(holder, 'extent');
        const cx = parseInt(attr(extent, 'cx') || '0', 10);
        const cy = parseInt(attr(extent, 'cy') || '0', 10);
        const docPr = child(holder, 'docPr');
        const alt = attr(docPr, 'descr') || attr(docPr, 'title') || '';
        const blip = descendants(holder, 'blip')[0];
        if (blip) {
          const img = this.loadImage(attr(blip, 'r:embed') || attr(blip, 'r:link'));
          if (img) out.push(this.imageNode(img, cx ? cx / 12700 : null, cy ? cy / 12700 : null, alt, marks));
          continue;
        }
        const txbx = descendants(holder, 'txbxContent')[0];
        if (txbx) { this.textbox(txbx); continue; }
        if (descendants(holder, 'chart').length) {
          out.push(schema.node('image', { src: '', width: cx / 12700 || 300, height: cy / 12700 || 200, alt: 'Grafik / Chart', placeholder: true }));
        }
      }
      return;
    }
    // VML (w:pict / w:object)
    const imagedata = descendants(el, 'imagedata')[0];
    if (imagedata) {
      const img = this.loadImage(attr(imagedata, 'r:id') || attr(imagedata, 'r:pict'));
      const shape = (imagedata.parentNode as XEl) || null;
      const style = shape?.getAttribute?.('style') || '';
      const w = /width:\s*([\d.]+)(pt|in|px)?/.exec(style);
      const h = /height:\s*([\d.]+)(pt|in|px)?/.exec(style);
      const toPt = (m: RegExpExecArray | null) => (m ? (m[2] === 'in' ? +m[1] * 72 : m[2] === 'px' ? +m[1] * 0.75 : +m[1]) : null);
      if (img) out.push(this.imageNode(img, toPt(w), toPt(h), '', marks));
      else {
        // Word 2003 XML stores images inline as w:binData.
        const src = imagedata.getAttribute('src') || '';
        const bin = this.wd2003Images?.get(src);
        if (bin) out.push(this.imageNode(bin, toPt(w), toPt(h), '', marks));
      }
      return;
    }
    const txbx = descendants(el, 'txbxContent')[0];
    if (txbx) this.textbox(txbx);
  }

  wd2003Images?: Map<string, { src: string; mime: string }>;

  textbox(txbx: XEl) {
    const saved = this.floating;
    this.floating = [];
    const blocks = this.blocks(txbx);
    this.floating = saved;
    for (const b of blocks) if (b.type.name === 'paragraph') {
      this.floating.push(b.type.create({ ...b.attrs, shading: b.attrs.shading || 'F2F2F2' }, b.content));
    } else this.floating.push(b);
  }

  table(tbl: XEl): PMNode | null {
    const tblPr = child(tbl, 'tblPr');
    const styleId = attr(child(tblPr, 'tblStyle'), 'w:val');
    const grid = elements(child(tbl, 'tblGrid'), 'gridCol').map((g) => parseInt(attr(g, 'w:w') || '0', 10));
    const borders = this.tableHasBorders(tblPr, styleId);
    const jc = attr(child(tblPr, 'jc'), 'w:val');
    const tblW = child(tblPr, 'tblW');
    const ind = child(tblPr, 'tblInd');

    interface CellDesc { attrs: any; content: PMNode[]; col: number; rowspan: number; skip?: boolean }
    const rows: CellDesc[][] = [];
    const rowEls: XEl[] = [];
    const collectRows = (c: XEl) => {
      for (const e of elements(c)) {
        const n = localName(e);
        if (n === 'tr') rowEls.push(e);
        else if (n === 'sdt') { const sc = child(e, 'sdtContent'); if (sc) collectRows(sc); }
        else if (n === 'customXml' || n === 'ins') collectRows(e);
      }
    };
    collectRows(tbl);
    const openByCol = new Map<number, CellDesc>();
    for (const tr of rowEls) {
      const row: CellDesc[] = [];
      const trPr = child(tr, 'trPr');
      let col = parseInt(attr(child(trPr, 'gridBefore'), 'w:val') || '0', 10);
      const cellEls: XEl[] = [];
      const collectCells = (c: XEl) => {
        for (const e of elements(c)) {
          const n = localName(e);
          if (n === 'tc') cellEls.push(e);
          else if (n === 'sdt') { const sc = child(e, 'sdtContent'); if (sc) collectCells(sc); }
          else if (n === 'customXml' || n === 'ins') collectCells(e);
        }
      };
      collectCells(tr);
      for (const tc of cellEls) {
        const tcPr = child(tc, 'tcPr');
        const span = parseInt(attr(child(tcPr, 'gridSpan'), 'w:val') || '1', 10) || 1;
        const vm = child(tcPr, 'vMerge');
        const vmVal = vm ? attr(vm, 'w:val') || 'continue' : null;
        const hm = child(tcPr, 'hMerge');
        if (hm && (attr(hm, 'w:val') || 'continue') === 'continue') {
          const prev = row[row.length - 1];
          if (prev) { prev.attrs.colspan += 1; col += span; continue; }
        }
        if (vmVal === 'continue' && openByCol.has(col)) {
          openByCol.get(col)!.rowspan += 1;
          col += span;
          continue;
        }
        const content = this.blocks(tc).filter((n) => n.type.name !== 'table' || true);
        if (!content.length || content[content.length - 1].type.name === 'table') content.push(schema.node('paragraph'));
        const shd = attr(child(tcPr, 'shd'), 'w:fill');
        const valign = attr(child(tcPr, 'vAlign'), 'w:val');
        const tcW = child(tcPr, 'tcW');
        const widths: number[] = [];
        for (let i = 0; i < span; i++) widths.push(Math.round((grid[col + i] || 1440) / 15));
        const desc: CellDesc = {
          attrs: {
            colspan: span, rowspan: 1, colwidth: widths,
            background: shd && /^[0-9a-fA-F]{6}$/.test(shd) ? shd : null,
            valign: valign === 'center' || valign === 'bottom' ? valign : null,
            widthTw: tcW && attr(tcW, 'w:type') === 'dxa' ? parseInt(attr(tcW, 'w:w') || '0', 10) : null,
          },
          content, col, rowspan: 1,
        };
        if (vmVal === 'restart') openByCol.set(col, desc);
        else for (let i = 0; i < span; i++) openByCol.delete(col + i);
        row.push(desc);
        col += span;
      }
      rows.push(row);
    }
    const rowNodes: PMNode[] = [];
    for (const row of rows) {
      if (!row.length) continue;
      const cells = row.map((c) => schema.nodes.table_cell.create({ ...c.attrs, rowspan: c.rowspan }, c.content));
      rowNodes.push(schema.nodes.table_row.create(null, cells));
    }
    if (!rowNodes.length) return null;
    try {
      return schema.nodes.table.create({
        styleId, borders, align: jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : null,
        widthTw: tblW && attr(tblW, 'w:type') === 'dxa' ? parseInt(attr(tblW, 'w:w') || '0', 10) : null,
        indTw: ind ? parseInt(attr(ind, 'w:w') || '0', 10) || null : null,
      }, rowNodes);
    } catch {
      return null;
    }
  }

  tableHasBorders(tblPr: XEl | null, styleId: string | null): boolean {
    const b = child(tblPr, 'tblBorders');
    if (b) return elements(b).some((e) => { const v = attr(e, 'w:val'); return v && v !== 'nil' && v !== 'none'; });
    const chain = this.wd.styles.chain(styleId);
    for (const s of chain.reverse()) {
      if (s.raw && /tblBorders/.test(s.raw)) return /<w:(top|insideH|left)\b[^>]*w:val="(single|double|thick|dotted|dashed)/.test(s.raw);
    }
    return !!styleId && /grid/i.test(styleId);
  }
}

function parseStyles(doc: Document | null, theme: ThemeFonts): StyleSheet {
  if (!doc) return StyleSheet.createDefault();
  const s = new StyleSheet();
  const root = doc.documentElement;
  const dd = child(root, 'docDefaults');
  s.docDefaults = {
    rPr: { font: theme.minor, size: 10, ...parseRunProps(child(child(dd, 'rPrDefault'), 'rPr'), theme) },
    pPr: parseParaProps(child(child(dd, 'pPrDefault'), 'pPr')),
  };
  for (const st of elements(root, 'style')) {
    const type = (attr(st, 'w:type') || 'paragraph') as StyleDef['type'];
    const id = attr(st, 'w:styleId') || '';
    const def: StyleDef = {
      id,
      name: attr(child(st, 'name'), 'w:val') || id,
      type,
      basedOn: attr(child(st, 'basedOn'), 'w:val'),
      next: attr(child(st, 'next'), 'w:val'),
      link: attr(child(st, 'link'), 'w:val'),
      pPr: parseParaProps(child(st, 'pPr')),
      rPr: parseRunProps(child(st, 'rPr'), theme),
      quick: !!child(st, 'qFormat'),
      uiPriority: parseInt(attr(child(st, 'uiPriority'), 'w:val') || '99', 10),
      hidden: !!child(st, 'semiHidden') || !!child(st, 'hidden'),
      builtIn: attr(st, 'w:customStyle') !== '1',
    };
    if (type === 'table' || child(st, 'tblPr') || child(st, 'tblStylePr')) def.raw = new XSer().serializeToString(st as any);
    s.add(def);
  }
  return s;
}

function parseNumbering(doc: Document | null): Numbering {
  const n = new Numbering();
  if (!doc) return n;
  const root = doc.documentElement;
  for (const an of elements(root, 'abstractNum')) {
    const id = attr(an, 'w:abstractNumId') || '0';
    const levels: NumLevel[] = elements(an, 'lvl').map((lvl) => {
      const pPr = parseParaProps(child(lvl, 'pPr'));
      return {
        ilvl: parseInt(attr(lvl, 'w:ilvl') || '0', 10),
        start: parseInt(attr(child(lvl, 'start'), 'w:val') || '1', 10),
        numFmt: attr(child(lvl, 'numFmt'), 'w:val') || 'decimal',
        lvlText: attr(child(lvl, 'lvlText'), 'w:val') ?? '',
        jc: attr(child(lvl, 'lvlJc'), 'w:val') || 'left',
        indLeft: pPr.indLeft ?? undefined,
        hanging: pPr.indFirst != null && pPr.indFirst < 0 ? -pPr.indFirst : undefined,
        suff: (attr(child(lvl, 'suff'), 'w:val') as any) || 'tab',
        rPr: parseRunProps(child(lvl, 'rPr')),
      };
    });
    n.abstracts.set(id, { id, levels, multiLevelType: attr(child(an, 'multiLevelType'), 'w:val') || undefined });
  }
  for (const num of elements(root, 'num')) {
    const id = attr(num, 'w:numId') || '0';
    const startOverrides: Record<number, number> = {};
    for (const o of elements(num, 'lvlOverride')) {
      const so = child(o, 'startOverride');
      if (so) startOverrides[parseInt(attr(o, 'w:ilvl') || '0', 10)] = parseInt(attr(so, 'w:val') || '1', 10);
    }
    n.nums.set(id, { id, abstractId: attr(child(num, 'abstractNumId'), 'w:val') || '0', startOverrides });
  }
  return n;
}


function parseCoreProps(wd: WordDocument, files: ZipFiles, rootRels: Map<string, Rel>) {
  const find = (type: string) => [...rootRels.values()].find((r) => r.type === type)?.target;
  const core = readXmlPart(files, find(REL.coreProps) || 'docProps/core.xml');
  if (core) {
    const g = (n: string) => { const e = descendants(core, n)[0]; return e ? textOf(e) : undefined; };
    wd.props = {
      title: g('title'), subject: g('subject'), creator: g('creator'), keywords: g('keywords'), description: g('description'),
      lastModifiedBy: g('lastModifiedBy'), revision: g('revision'), created: g('created'), modified: g('modified'), category: g('category'),
    };
  }
  const app = readXmlPart(files, find(REL.extProps) || 'docProps/app.xml');
  if (app) {
    const g = (n: string) => { const e = descendants(app, n)[0]; return e ? textOf(e) : undefined; };
    wd.props.company = g('Company'); wd.props.manager = g('Manager'); wd.props.template = g('Template'); wd.props.application = g('Application');
  }
  const custom = readXmlPart(files, find(REL.customProps) || 'docProps/custom.xml');
  if (custom) {
    for (const p of descendants(custom, 'property')) {
      const name = p.getAttribute('name') || '';
      const v = elements(p)[0];
      if (!v) continue;
      const ln = localName(v);
      const t = textOf(v);
      wd.customProps.set(name, ln === 'bool' ? t === 'true' || t === '1' : /^(i[1248]|ui[1248]|int|uint|r[48]|decimal)$/.test(ln) ? Number(t) : t);
    }
  }
}

export function readDocxFiles(files: ZipFiles): WordDocument {
  const rootRels = readRels(files, '');
  let mainPart = [...rootRels.values()].find((r) => r.type === REL.officeDocument || r.type.endsWith('/officeDocument'))?.target || 'word/document.xml';
  if (!getFile(files, mainPart)) mainPart = 'word/document.xml';
  const docXml = readXmlPart(files, mainPart);
  if (!docXml) throw new Error('Geçersiz Word belgesi: word/document.xml bulunamadı');
  const rels = readRels(files, mainPart);
  const relOf = (type: string) => [...rels.values()].find((r) => r.type === type);
  const theme = parseTheme(readXmlPart(files, relOf(REL.theme)?.target || 'word/theme/theme1.xml'));

  const wd = new WordDocument();
  const ctXml = getFile(files, '[Content_Types].xml');
  const ct = ctXml ? fromUtf8(ctXml) : '';
  wd.isTemplate = /template\.main\+xml/.test(ct);
  wd.sourceFormat = /macroEnabled/i.test(ct) ? (wd.isTemplate ? 'dotm' : 'docm') : wd.isTemplate ? 'dotx' : 'docx';

  wd.styles = parseStyles(readXmlPart(files, relOf(REL.styles)?.target || 'word/styles.xml'), theme);
  wd.numbering = parseNumbering(readXmlPart(files, relOf(REL.numbering)?.target || ''));

  // settings: document variables, headers, tab stops, attached template
  const settingsPart = relOf(REL.settings)?.target;
  const settings = settingsPart ? readXmlPart(files, settingsPart) : null;
  if (settings) {
    const root = settings.documentElement;
    for (const v of descendants(root, 'docVar')) wd.variables.set(attr(v, 'w:name') || '', attr(v, 'w:val') || '');
    wd.settings.evenAndOddHeaders = !!child(root, 'evenAndOddHeaders');
    const dts = attr(child(root, 'defaultTabStop'), 'w:val');
    if (dts) wd.settings.defaultTabStop = parseInt(dts, 10);
    wd.settings.trackRevisions = !!child(root, 'trackRevisions');
    const at = child(root, 'attachedTemplate');
    if (at) {
      const srels = readRels(files, settingsPart!);
      const t = srels.get(attr(at, 'r:id') || '');
      if (t) wd.attachedTemplate = decodeURIComponent(t.target.replace(/^file:\/+/, '/'));
    }
  }

  const body = child(docXml.documentElement, 'body');
  const parser = new BodyParser(files, mainPart, rels, theme, wd);
  const blocks = body ? parser.blocks(body) : [];
  const finalSect = parseSectPr(child(body, 'sectPr'));
  wd.section = { ...finalSect };
  delete (wd.section as any).headerRefs;
  delete (wd.section as any).footerRefs;
  const content = schema.node('doc', null, blocks.length ? blocks : [schema.node('paragraph')]);
  wd.setContentWithMarkers(content);

  // headers & footers: use the final section's references, falling back to earlier sections
  const allSects = [child(body, 'sectPr'), ...descendants(body, 'sectPr')];
  const loadHF = (kind: 'header' | 'footer') => {
    for (const s of allSects) {
      if (!s) continue;
      const sp = parseSectPr(s);
      const refs = kind === 'header' ? sp.headerRefs : sp.footerRefs;
      if (!refs || !Object.keys(refs).length) continue;
      for (const [type, rid] of Object.entries(refs)) {
        const rel = rels.get(rid);
        if (!rel) continue;
        const x = readXmlPart(files, rel.target);
        if (!x) continue;
        const p = new BodyParser(files, rel.target, readRels(files, rel.target), theme, wd);
        const bl = p.blocks(x.documentElement);
        const d = schema.node('doc', null, bl.length ? bl : [schema.node('paragraph')]);
        const target = kind === 'header' ? wd.headers : wd.footers;
        if (!(target as any)[type]) (target as any)[type] = stripMarkers(d);
      }
      return;
    }
  };
  loadHF('header');
  loadHF('footer');

  // footnotes & endnotes
  const loadNotes = (type: string, tag: string, into: Map<string, PMNode>) => {
    const part = relOf(type)?.target;
    if (!part) return;
    const x = readXmlPart(files, part);
    if (!x) return;
    const p = new BodyParser(files, part, readRels(files, part), theme, wd);
    for (const fn of elements(x.documentElement, tag)) {
      const t = attr(fn, 'w:type');
      if (t === 'separator' || t === 'continuationSeparator' || t === 'continuationNotice') continue;
      const bl = p.blocks(fn);
      into.set(attr(fn, 'w:id') || '', stripMarkers(schema.node('doc', null, bl.length ? bl : [schema.node('paragraph')])));
    }
  };
  loadNotes(REL.footnotes, 'footnote', wd.footnotes);
  loadNotes(REL.endnotes, 'endnote', wd.endnotes);

  parseCoreProps(wd, files, rootRels);

  // VBA project
  const vbaRel = relOf(REL.vbaProject);
  const vbaPath = vbaRel?.target || (getFile(files, 'word/vbaProject.bin') ? 'word/vbaProject.bin' : null);
  if (vbaPath) {
    const bin = getFile(files, vbaPath);
    if (bin) {
      try {
        wd.vba = readVbaProject(bin);
      } catch (e: any) {
        wd.warnings.push('VBA projesi okunamadı: ' + e.message);
      }
      const vdRels = readRels(files, vbaPath);
      const vd = [...vdRels.values()].find((r) => r.type === REL.wordVbaData);
      const vdBytes = vd && getFile(files, vd.target);
      if (vdBytes) wd.vbaDataXml = fromUtf8(vdBytes);
    }
  }
  if (getFile(files, 'word/comments.xml')) wd.warnings.push('Açıklamalar (yorumlar) bu sürümde gösterilmiyor.');
  return wd;
}

function stripMarkers(doc: PMNode): PMNode {
  let has = false;
  doc.descendants((n) => { if (n.type.name === 'bookmark') has = true; return !has; });
  if (!has) return doc;
  const wd = new WordDocument();
  wd.setContentWithMarkers(doc);
  return wd.doc;
}

export { parseStyles, parseNumbering, parseXml };
