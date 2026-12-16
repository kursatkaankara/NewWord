/**
 * Rich Text Format reader and writer (RTF 1.9.1 as written by Word, plus the
 * dialects of WordPad, TextEdit, LibreOffice and older Word versions).
 */
import { Node as PMNode, Mark } from 'prosemirror-model';
import { WordDocument, SectionProps, defaultSection, insertBookmarkMarkers } from '../model/document';
import { StyleSheet, StyleDef, RunProps, ParaProps, RUN_PROP_KEYS } from '../model/styles';
import { Numbering, NumLevel, ListCounter } from '../model/numbering';
import { schema, ParaAttrs, defaultParaAttrs, highlightToCss, HIGHLIGHT_NAMES } from '../model/schema';
import { DocBuilder, RunFmt, CellAttrs, codepageLabel, decoder, fmtMarks, imageAttrs } from './builder';
import { INLINE_FIELDS } from './docx/reader';
import { parseDataUrl, sniffImageType, imageSize } from '../util/bytes';
import { nfcToNumFmt, numFmtToNfc } from './wordml';

// ================================================================== tokenizer

type Tok =
  | { t: 'open' } | { t: 'close' }
  | { t: 'word'; w: string; p: number | null }
  | { t: 'sym'; c: string }
  | { t: 'hex'; b: number }
  | { t: 'text'; s: string } // raw bytes as latin1 chars
  | { t: 'bin'; data: Uint8Array };

function* tokenize(b: Uint8Array): Generator<Tok> {
  let i = 0;
  const n = b.length;
  while (i < n) {
    const c = b[i];
    if (c === 0x7b) { i++; yield { t: 'open' }; continue; }
    if (c === 0x7d) { i++; yield { t: 'close' }; continue; }
    if (c === 0x5c) {
      i++;
      if (i >= n) break;
      const d = b[i];
      if ((d >= 0x61 && d <= 0x7a) || (d >= 0x41 && d <= 0x5a)) {
        let j = i;
        while (j < n && ((b[j] >= 0x61 && b[j] <= 0x7a) || (b[j] >= 0x41 && b[j] <= 0x5a))) j++;
        const w = String.fromCharCode(...b.subarray(i, j));
        let p: number | null = null;
        let k = j;
        if (k < n && (b[k] === 0x2d || (b[k] >= 0x30 && b[k] <= 0x39))) {
          let neg = false;
          if (b[k] === 0x2d) { neg = true; k++; }
          let v = 0, digits = 0;
          while (k < n && b[k] >= 0x30 && b[k] <= 0x39) { v = v * 10 + (b[k] - 0x30); k++; digits++; }
          if (digits) p = neg ? -v : v; else k = j;
        }
        if (k < n && b[k] === 0x20) k++;
        i = k;
        if (w === 'bin' && p && p > 0) {
          yield { t: 'bin', data: b.subarray(i, i + p) };
          i += p;
          continue;
        }
        yield { t: 'word', w, p };
        continue;
      }
      if (d === 0x27) { // \'hh
        const h = String.fromCharCode(b[i + 1] || 48, b[i + 2] || 48);
        i += 3;
        yield { t: 'hex', b: parseInt(h, 16) || 0 };
        continue;
      }
      if (d === 0x0d || d === 0x0a) { i++; yield { t: 'word', w: 'par', p: null }; continue; }
      i++;
      yield { t: 'sym', c: String.fromCharCode(d) };
      continue;
    }
    if (c === 0x0d || c === 0x0a) { i++; continue; }
    let j = i;
    while (j < n && b[j] !== 0x7b && b[j] !== 0x7d && b[j] !== 0x5c && b[j] !== 0x0d && b[j] !== 0x0a) j++;
    let s = '';
    for (let k = i; k < j; k += 0x4000) s += String.fromCharCode(...b.subarray(k, Math.min(j, k + 0x4000)));
    i = j;
    yield { t: 'text', s };
  }
}

// ================================================================== reader state

interface FontDef { name: string; charset: number; cp: number }

const CHARSET_CP: Record<number, number> = {
  0: 1252, 2: 42, 77: 10000, 128: 932, 129: 949, 130: 1361, 134: 936, 136: 950, 161: 1253, 162: 1254, 163: 1258,
  177: 1255, 178: 1256, 186: 1257, 204: 1251, 222: 874, 238: 1250, 255: 437,
};

/** Absolute character formatting (what \plain resets). */
interface CharState {
  bold: boolean; italic: boolean; underline: string; strike: boolean; dstrike: boolean; caps: boolean; smallCaps: boolean; hidden: boolean;
  vertAlign: string; font: number; size: number; color: number; highlight: number; shade: number; spacing: number; cstyle: number | null;
}
function plainChar(deff: number, defSize: number): CharState {
  return { bold: false, italic: false, underline: 'none', strike: false, dstrike: false, caps: false, smallCaps: false, hidden: false, vertAlign: 'baseline', font: deff, size: defSize, color: 0, highlight: 0, shade: -1, spacing: 0, cstyle: null };
}

interface ParaState {
  style: number; align: ParaAttrs['align']; indLeft: number; indRight: number; indFirst: number; spBefore: number; spAfter: number;
  sl: number; slmult: number; keepNext: boolean; keepLines: boolean; pageBreakBefore: boolean; inTable: boolean; itap: number;
  ls: number; ilvl: number; outline: number | null; shading: number; tabs: any[] | null; contextual: boolean;
}
function plainPara(): ParaState {
  return { style: 0, align: 'left', indLeft: 0, indRight: 0, indFirst: 0, spBefore: 0, spAfter: 0, sl: 0, slmult: 0, keepNext: false, keepLines: false, pageBreakBefore: false, inTable: false, itap: 0, ls: 0, ilvl: 0, outline: null, shading: -1, tabs: null, contextual: false };
}

interface RowDef { cells: { right: number; vmerge: 'restart' | 'continue' | null; hmerge: 'restart' | 'continue' | null; bg: number; valign: string | null; width?: number }[]; left: number; align: string | null; pendingCell: { vmerge: any; hmerge: any; bg: number; valign: string | null; width?: number } }
const newRowDef = (): RowDef => ({ cells: [], left: 0, align: null, pendingCell: { vmerge: null, hmerge: null, bg: -1, valign: null } });

type DestKind = 'body' | 'skip' | 'fonttbl' | 'font' | 'colortbl' | 'stylesheet' | 'style' | 'info' | 'infoitem' | 'fldinst' | 'pict'
  | 'listtable' | 'list' | 'listlevel' | 'leveltext' | 'levelnumbers' | 'listname' | 'listoverridetable' | 'listoverride' | 'lfolevel'
  | 'bkmkstart' | 'bkmkend' | 'listtext' | 'shape' | 'sn' | 'sv' | 'upr' | 'docvar' | 'docvaritem' | 'userprops' | 'propname' | 'staticval'
  | 'defchp' | 'defpap' | 'datafield' | 'nesttableprops';

interface State {
  dest: DestKind;
  ch: CharState;
  pa: ParaState;
  uc: number;
  link: { href: string; anchor: string | null } | null;
  field: FieldCtx | null;
  owner?: Destination;  // destination object owned by this group (finished when it closes)
  starAllowed?: boolean;
  first: boolean;      // no token seen yet in this group
  star: boolean;       // \* seen at group start
}

interface FieldCtx { inst: string; kind: 'link' | 'inline' | 'other' | 'nested'; buf: string; marks: readonly Mark[] | null; inResult: boolean; code?: string; parent: FieldCtx | null }

type Destination = {
  end(st: State): void;
  text?(s: string): void;
  /** Control words inside the destination (and its nested groups); true when consumed. */
  word?(w: string, p: number | null): boolean;
  binary?(d: Uint8Array): void;
  /** A direct child group opens / closes. */
  childOpen?(): void;
  childClose?(): void;
  /** Text arrives undecoded (picture hex data). */
  raw?: boolean;
};

// ================================================================== reader

export function readRtf(bytes: Uint8Array): WordDocument {
  return new RtfReader(bytes).read();
}

class RtfReader {
  wd = new WordDocument();
  fonts = new Map<number, FontDef>();
  colors: (string | null)[] = [];
  styleIdOf = new Map<number, string>();
  charStyleIdOf = new Map<number, string>();
  lists = new Map<number, { id: string; levels: NumLevel[]; hybrid: boolean; simple: boolean }>();
  overrides = new Map<number, { listId: number; starts: Record<number, number> }>();
  ansiCp = 1252;
  deff = 0;
  defSize = 24;
  defChp: CharState | null = null;
  defPap: ParaState | null = null;
  builder = new DocBuilder();
  builders: DocBuilder[] = [];
  stack: State[] = [];
  st!: State;
  bytes: number[] = [];
  bytesCp = 1252;
  ucSkip = 0;
  section: SectionProps = rtfDefaultSection();
  docSection: SectionProps = rtfDefaultSection();
  sectionStarted = false;
  rowDef: RowDef = newRowDef();
  nestRowDef: RowDef = newRowDef();
  pendingListText = '';
  paraCount = 0;
  footnoteSeq = 0;

  constructor(private data: Uint8Array) {}

  read(): WordDocument {
    if (!/^\{\\rtf/.test(String.fromCharCode(...this.data.subarray(0, 6)))) throw new Error('RTF değil');
    this.st = { dest: 'body', ch: plainChar(0, 24), pa: plainPara(), uc: 1, link: null, field: null, first: true, star: false };
    let depth = 0;
    for (const tok of tokenize(this.data)) {
      if (tok.t === 'open') {
        this.flushBytes();
        this.ucSkip = 0;
        const p = this.st;
        if (p.owner?.childOpen) p.owner.childOpen();
        this.stack.push(p);
        this.st = { dest: p.dest, ch: { ...p.ch }, pa: { ...p.pa }, uc: p.uc, link: p.link, field: p.field, first: true, star: false };
        depth++;
        continue;
      }
      if (tok.t === 'close') {
        this.flushBytes();
        this.ucSkip = 0;
        if (!this.stack.length) break;
        const closing = this.st;
        this.st = this.stack.pop()!;
        if (closing.owner) closing.owner.end(closing);
        if (this.st.owner?.childClose) this.st.owner.childClose();
        depth--;
        if (depth <= 0) break;
        continue;
      }
      const wasFirst = this.st.first;
      this.st.first = false;
      if (tok.t === 'sym' && tok.c === '*' && wasFirst) { this.st.star = true; this.st.first = true; continue; }
      if (tok.t === 'word') this.word(tok.w, tok.p, wasFirst);
      else if (tok.t === 'sym') this.symbol(tok.c);
      else if (tok.t === 'hex') this.hex(tok.b);
      else if (tok.t === 'text') this.rawText(tok.s);
      else if (tok.t === 'bin') this.binary(tok.data);
    }
    this.flushBytes();
    return this.finish();
  }

  // -------------------------------------------------------------- text plumbing

  /** Code page of the current font. */
  cp(): number {
    const f = this.fonts.get(this.st.ch.font);
    if (f && f.cp) {
      const d = this.st.dest;
      if (f.cp === 42 && (d === 'font' || d === 'fonttbl' || d === 'stylesheet' || d === 'style' || d === 'info' || d === 'infoitem')) return this.ansiCp;
      return f.cp;
    }
    return this.ansiCp;
  }

  rawText(s: string) {
    if (this.st.dest === 'skip') return;
    const o = this.st.dest !== 'body' ? this.findOwner() : undefined;
    if (o?.raw) { o.text?.(s); return; }
    for (let k = 0; k < s.length; k++) {
      if (this.ucSkip > 0) { this.ucSkip--; continue; }
      this.byte(s.charCodeAt(k));
    }
  }
  hex(b: number) {
    if (this.st.dest === 'skip') return;
    if (this.ucSkip > 0) { this.ucSkip--; return; }
    this.byte(b);
  }
  byte(b: number) {
    const cp = this.cp();
    if (this.bytes.length && cp !== this.bytesCp) this.flushBytes();
    this.bytesCp = cp;
    this.bytes.push(b);
  }
  flushBytes() {
    if (!this.bytes.length) return;
    const arr = new Uint8Array(this.bytes);
    this.bytes = [];
    let s: string;
    if (this.bytesCp === 42) s = String.fromCharCode(...[...arr].map((x) => (x >= 0x20 ? 0xf000 + x : x)));
    else {
      const d = decoder(codepageLabel(this.bytesCp)) || decoder('windows-1252')!;
      s = d.decode(arr);
    }
    this.text(s);
  }
  /** Decoded text for the current destination. */
  text(s: string) {
    const st = this.st;
    switch (st.dest) {
      case 'body': this.bodyText(s); break;
      case 'skip': break;
      default: if (st.owner?.text) st.owner.text(s); else this.findOwner()?.text?.(s); break;
    }
  }
  findOwner(): Destination | undefined {
    if (this.st.owner) return this.st.owner;
    for (let i = this.stack.length - 1; i >= 0; i--) if (this.stack[i].owner) return this.stack[i].owner;
    return undefined;
  }
  uni(code: number) {
    this.flushBytes();
    if (code < 0) code += 65536;
    this.text(String.fromCharCode(code));
    this.ucSkip = this.st.uc;
  }
  binary(data: Uint8Array) {
    if (this.st.dest === 'skip') return;
    const o = this.findOwner();
    if (o && o.binary) o.binary(data);
  }

  // -------------------------------------------------------------- body text

  get b(): DocBuilder { return this.builder; }

  bodyText(s: string) {
    if (!s) return;
    const f = this.st.field;
    if (f && !f.inResult) { f.inst += s; return; }
    if (f && f.kind === 'nested') { let q: FieldCtx | null = f.parent; while (q && q.kind === 'nested') q = q.parent; if (q) q.inst += s; return; }
    this.ensureParaStarted();
    if (f && f.kind === 'inline' && f.inResult) { f.buf += s; if (!f.marks) f.marks = this.marks(); return; }
    this.b.text(s, this.marks());
  }

  /** Called before content is added to a paragraph: table cells and pending list text. */
  ensureParaStarted() {
    const pa = this.st.pa;
    this.syncTable(pa);
    if (this.pendingListText) {
      const t = this.pendingListText;
      this.pendingListText = '';
      if (!pa.ls) this.b.text(t, this.marks());
    }
  }

  /** Open table/row/cell containers to match the paragraph's table nesting level. */
  syncTable(pa: ParaState) {
    const want = pa.inTable ? Math.max(1, pa.itap || 1) : 0;
    while (this.b.tableDepth > want) this.b.endTable();
    for (;;) {
      const d = this.b.tableDepth;
      if (d > 0) {
        if (!this.b.rowOpen) this.b.startRow();
        if (!this.b.inCell) this.b.startCell({});
      }
      if (d >= want) break;
      this.b.startTable();
    }
  }

  marks(): readonly Mark[] {
    const r = this.runProps(this.st.ch);
    let m = fmtMarks(r);
    if (this.st.link) m = schema.marks.link.create({ href: this.st.link.href, anchor: this.st.link.anchor }).addToSet(m);
    return m;
  }

  /** Run properties relative to the paragraph/character style. */
  runProps(ch: CharState): RunFmt {
    const abs = this.absRun(ch);
    const paraStyle = this.styleIdOf.get(this.st.pa.style) || null;
    const cstyle = ch.cstyle != null ? this.charStyleIdOf.get(ch.cstyle) || null : null;
    const base = this.resolvedRun(paraStyle, cstyle);
    const out: RunFmt = {};
    for (const k of RUN_PROP_KEYS) {
      const a = (abs as any)[k];
      const bv = (base as any)[k];
      if (a === undefined) continue;
      if (a !== bv && !(isFalsy(a) && isFalsy(bv))) (out as any)[k] = a;
    }
    if (cstyle) out.cstyle = cstyle;
    return out;
  }

  private runCache = new Map<string, RunProps>();
  resolvedRun(para: string | null, cstyle: string | null): RunProps {
    const key = para + '|' + cstyle;
    let r = this.runCache.get(key);
    if (!r) { r = this.wd.styles.resolveRun(para, cstyle); this.runCache.set(key, r); }
    return r;
  }

  absRun(ch: CharState): RunProps {
    const r: RunProps = {
      bold: ch.bold, italic: ch.italic, underline: ch.underline, strike: ch.strike, dstrike: ch.dstrike, caps: ch.caps, smallCaps: ch.smallCaps, hidden: ch.hidden,
      vertAlign: ch.vertAlign, size: ch.size / 2, spacing: ch.spacing,
    };
    const f = this.fonts.get(ch.font);
    if (f) r.font = f.name;
    r.color = ch.color > 0 && this.colors[ch.color] ? this.colors[ch.color]! : 'auto';
    if (ch.highlight > 0 && this.colors[ch.highlight]) r.highlight = nearestHighlight(this.colors[ch.highlight]!);
    else r.highlight = 'none';
    if (ch.shade >= 0 && this.colors[ch.shade]) r.shade = this.colors[ch.shade]!;
    return r;
  }

  paraAttrs(pa: ParaState): Partial<ParaAttrs> {
    const styleId = this.styleIdOf.get(pa.style) || this.wd.styles.defaultParagraphStyleId();
    const base = this.wd.styles.resolvePara(styleId);
    const abs: ParaProps = {
      align: pa.align, indLeft: pa.indLeft, indRight: pa.indRight, indFirst: pa.indFirst, spBefore: pa.spBefore, spAfter: pa.spAfter,
      keepNext: pa.keepNext, keepLines: pa.keepLines, pageBreakBefore: pa.pageBreakBefore,
    };
    if (pa.sl === 0) { abs.line = 240; abs.lineRule = 'auto'; }
    else if (pa.slmult) { abs.line = Math.abs(pa.sl); abs.lineRule = 'auto'; }
    else if (pa.sl < 0) { abs.line = -pa.sl; abs.lineRule = 'exact'; }
    else { abs.line = pa.sl; abs.lineRule = 'atLeast'; }
    if (pa.shading >= 0 && this.colors[pa.shading]) abs.shading = this.colors[pa.shading]!;
    const a: Partial<ParaAttrs> = { styleId };
    const dflt: Record<string, any> = { align: 'left', indLeft: 0, indRight: 0, indFirst: 0, spBefore: 0, spAfter: 0, keepNext: false, keepLines: false, pageBreakBefore: false, line: 240, lineRule: 'auto' };
    for (const [k, v] of Object.entries(abs)) {
      const bv = (base as any)[k] ?? dflt[k];
      if (k === 'lineRule') continue;
      if (k === 'line') {
        const br = base.lineRule || 'auto';
        if (v !== (base.line ?? 240) || abs.lineRule !== br) { a.line = v as number; a.lineRule = abs.lineRule as any; }
        continue;
      }
      if (v !== bv) (a as any)[k] = v;
    }
    if (pa.ls) {
      a.numId = String(pa.ls);
      a.ilvl = pa.ilvl;
      // the list's own indents are not direct formatting
      const lvl = this.wd.numbering.level(a.numId, pa.ilvl);
      if (lvl && a.indLeft === lvl.indLeft) delete a.indLeft;
      if (lvl && lvl.hanging != null && a.indFirst === -lvl.hanging) delete a.indFirst;
    } else if (base.numId && base.numId !== '0') {
      a.numId = '0';
    }
    if (pa.tabs || pa.outline != null || pa.contextual) a.extra = { tabs: pa.tabs || undefined, outlineLvl: pa.outline ?? undefined, contextualSpacing: pa.contextual || undefined };
    return a;
  }

  endParagraph(kind: 'par' | 'cell' | 'nestcell' | 'row') {
    const pa = this.st.pa;
    this.ensureParaStarted();
    this.releaseField();
    this.b.endPara(this.paraAttrs(pa));
    this.paraCount++;
  }

  releaseField() {
    for (const s of [this.st, ...this.stack]) {
      const f = s.field;
      if (f && f.kind === 'inline' && f.inResult && f.buf) {
        this.b.text(f.buf, f.marks || Mark.none);
        f.buf = '';
        f.kind = 'other';
      }
    }
  }

  // -------------------------------------------------------------- control words

  symbol(c: string) {
    if (c !== '\\' && c !== '{' && c !== '}') this.flushBytes();
    switch (c) {
      case '\\': case '{': case '}': this.rawTextLiteral(c); break;
      case '~': this.flushBytes(); this.text(' '); break;
      case '-': this.flushBytes(); this.text('­'); break;
      case '_': this.flushBytes(); this.text('‑'); break;
      case '|': case ':': break;
      default: break;
    }
  }
  rawTextLiteral(c: string) {
    if (this.st.dest === 'skip') return;
    if (this.ucSkip > 0) { this.ucSkip--; return; }
    this.flushBytes();
    this.text(c);
  }

  /** Start a destination owned by the current group. */
  dest(kind: DestKind, owner?: Destination) {
    this.flushBytes();
    this.st.dest = kind;
    if (owner) this.st.owner = owner;
  }

  word(w: string, p: number | null, first: boolean) {
    this.flushBytes();
    const st = this.st;
    if (this.ucSkip > 0 && w !== 'u') { this.ucSkip--; if (w !== 'par' && w !== 'tab') return; }
    if (st.dest === 'skip') return;
    // destinations
    if (first && this.destinationWord(w, p)) return;
    if (this.st.dest === 'skip') return;
    const o = this.findOwner();
    if (o?.word && o.word(w, p)) return;
    if (st.dest !== 'body' && this.inDestWord(w, p)) return;
    if (this.charWord(w, p, st.ch)) return;
    if (this.paraWord(w, p, st.pa)) return;
    if (this.sectWord(w, p)) return;
    if (this.tableWord(w, p)) return;
    switch (w) {
      case 'u': this.uni(p ?? 0); return;
      case 'uc': st.uc = p ?? 1; return;
      case 'par': case 'sect': {
        if (st.dest !== 'body') { if (st.dest === 'infoitem' || st.dest === 'staticval' || st.dest === 'fldinst') return; return; }
        if (st.field && !st.field.inResult) return;
        this.flushBytes();
        this.endParagraph('par');
        if (w === 'sect') this.sectionBreak();
        return;
      }
      case 'cell': case 'nestcell': {
        if (st.dest !== 'body') return;
        this.flushBytes();
        const pa = st.pa;
        if (!pa.inTable) { pa.inTable = true; }
        if (w === 'nestcell' && pa.itap < 2) pa.itap = 2;
        this.endParagraph('cell');
        this.b.endCell();
        return;
      }
      case 'row': case 'nestrow': {
        if (st.dest !== 'body' && st.dest !== 'nesttableprops') return;
        this.flushBytes();
        const def = w === 'nestrow' ? this.nestRowDef : this.rowDef;
        if (w === 'row') { while (this.b.tableDepth > 1) this.b.endTable(); }
        if (this.b.inCell) { if (this.b.hasInline) this.endParagraph('cell'); this.b.endCell(); }
        const attrs: CellAttrs[] = def.cells.map((c, i) => ({
          widthTw: c.width ?? Math.max(0, c.right - (i ? def.cells[i - 1].right : def.left)), vmerge: c.vmerge, hmerge: c.hmerge,
          background: c.bg > 0 ? this.colors[c.bg] ?? null : null, valign: c.valign,
        }));
        this.b.endRow(attrs);
        return;
      }
      case 'tab': this.flushBytes(); this.text('\t'); return;
      case 'line': this.flushBytes(); this.text('\x0b'); return;
      case 'page': this.flushBytes(); if (st.dest === 'body') this.text('\x0c'); return;
      case 'column': this.flushBytes(); if (st.dest === 'body') this.text('\x0e'); return;
      case 'emdash': this.flushBytes(); this.text('—'); return;
      case 'endash': this.flushBytes(); this.text('–'); return;
      case 'emspace': this.flushBytes(); this.text(' '); return;
      case 'enspace': this.flushBytes(); this.text(' '); return;
      case 'qmspace': this.flushBytes(); this.text(' '); return;
      case 'bullet': this.flushBytes(); this.text('•'); return;
      case 'lquote': this.flushBytes(); this.text('‘'); return;
      case 'rquote': this.flushBytes(); this.text('’'); return;
      case 'ldblquote': this.flushBytes(); this.text('“'); return;
      case 'rdblquote': this.flushBytes(); this.text('”'); return;
      case 'zwj': this.flushBytes(); this.text('‍'); return;
      case 'zwnj': this.flushBytes(); this.text('‌'); return;
      case 'ltrmark': this.flushBytes(); this.text('‎'); return;
      case 'rtlmark': this.flushBytes(); this.text('‏'); return;
      case 'chftn': return; // footnote marks come with the \footnote group
      case 'chpgn': this.flushBytes(); if (st.dest === 'body') { this.ensureParaStarted(); this.b.field('PAGE', '', this.runProps(st.ch)); } return;
      case 'chdate': this.flushBytes(); if (st.dest === 'body') { this.ensureParaStarted(); this.b.field('DATE', new Date().toLocaleDateString(), this.runProps(st.ch)); } return;
      case 'ansicpg': this.ansiCp = p || 1252; return;
      case 'mac': this.ansiCp = 10000; return;
      case 'pc': this.ansiCp = 437; return;
      case 'pca': this.ansiCp = 850; return;
      case 'deff': this.deff = p ?? 0; st.ch.font = this.deff; return;
      case 'deftab': this.wd.settings.defaultTabStop = p ?? 720; return;
      case 'facingp': this.wd.settings.evenAndOddHeaders = true; return;
      case 'revisions': this.wd.settings.trackRevisions = true; return;
    }
  }

  /** Destination control words at the start of a group. Returns true when handled. */
  destinationWord(w: string, p: number | null): boolean {
    const st = this.st;
    switch (w) {
      case 'fonttbl': this.fontTable(); return true;
      case 'colortbl': this.colorTable(); return true;
      case 'stylesheet': this.dest('stylesheet', { end: () => this.finishStyles() }); return true;
      case 'info': this.dest('info', { end: () => {} }); return true;
      case 'listtable': this.dest('listtable', { end: () => {} }); return true;
      case 'listoverridetable': this.dest('listoverridetable', { end: () => {} }); return true;
      case 'listtext': case 'pntext': {
        let buf = '';
        this.dest('listtext', { text: (s) => { buf += s; }, end: () => { this.pendingListText = buf.replace(/\t$/, '') + (buf.endsWith('\t') ? '\t' : ''); } });
        return true;
      }
      case 'field': {
        this.flushBytes();
        if (st.dest !== 'body') return false;
        const f: FieldCtx = { inst: '', kind: 'other', buf: '', marks: null, inResult: false, parent: st.field };
        st.field = f;
        st.owner = { end: () => this.endField(f) };
        return true;
      }
      case 'fldinst': {
        if (!st.field) { this.dest('skip'); return true; }
        st.field.inResult = false;
        return true;
      }
      case 'fldrslt': {
        const f = st.field;
        if (!f) return true;
        this.startFieldResult(f);
        return true;
      }
      case 'bkmkstart': case 'bkmkend': {
        if (st.dest !== 'body') { this.dest('skip'); return true; }
        let name = '';
        const kind = w === 'bkmkstart' ? 'start' : 'end';
        this.dest('bkmkstart', { text: (s) => { name += s; }, end: () => { this.ensureParaStarted(); this.b.bookmark(name.trim(), kind); } });
        return true;
      }
      case 'pict': this.picture(); return true;
      case 'shppict': return true; // contains \pict
      case 'nonshppict': case 'shprslt': this.dest('skip'); return true;
      case 'shp': return true;
      case 'shpinst': this.dest('shape'); return true;
      case 'sp': return true;
      case 'sn': this.dest('sn', { end: () => {} }); return true;
      case 'sv': this.dest('sv', { end: () => {} }); return true;
      case 'shptxt': this.dest('body'); return true;
      case 'object': return true;
      case 'objdata': case 'objclass': case 'objname': case 'objalias': case 'objsect': case 'objitem': case 'objtopic': case 'oleclsid': this.dest('skip'); return true;
      case 'result': this.dest('body'); return true;
      case 'footnote': this.note(p); return true;
      case 'header': case 'headerr': case 'headerl': case 'headerf': case 'footer': case 'footerr': case 'footerl': case 'footerf': this.headerFooter(w); return true;
      case 'upr': case 'ud': return true; // both the ANSI and the Unicode version are read; the later one wins
      case 'docvar': this.docVar(); return true;
      case 'userprops': this.dest('userprops', { end: () => {} }); return true;
      case 'propname': {
        let name = '';
        this.dest('propname', { text: (s) => { name += s; }, end: () => { this.propName = name; } });
        return true;
      }
      case 'staticval': {
        let v = '';
        this.dest('staticval', { text: (s) => { v += s; }, end: () => { this.setUserProp(v); } });
        return true;
      }
      case 'defchp': this.dest('defchp', { end: (s) => { this.defChp = { ...s.ch }; } }); this.st.ch = plainChar(this.deff, 24); return true;
      case 'defpap': this.dest('defpap', { end: (s) => { this.defPap = { ...s.pa }; } }); this.st.pa = plainPara(); return true;
      case 'nesttableprops': this.st.dest = 'nesttableprops'; return true;
      case 'nonesttables': this.dest('skip'); return true;
      case 'list': if (st.dest === 'listtable') { this.listDef(); return true; } return false;
      case 'listoverride': if (st.dest === 'listoverridetable') { this.listOverride(); return true; } return false;
      case 'listlevel': if (st.dest === 'list') { this.listLevel(); return true; } return false;
      case 'lfolevel': if (st.dest === 'listoverride') { this.lfoLevel(); return true; } return false;
      case 'leveltext': case 'levelnumbers': case 'listname': case 'liststylename': {
        if (st.dest !== 'listlevel' && st.dest !== 'list') { this.dest('skip'); return true; }
        const lvl = this.curLevel;
        const bytes: string[] = [];
        this.dest(w === 'leveltext' ? 'leveltext' : 'skip', { text: (s) => { bytes.push(s); }, end: () => { if (w === 'leveltext' && lvl) lvl.raw = bytes.join(''); } });
        return true;
      }
      case 'title': case 'subject': case 'author': case 'operator': case 'keywords': case 'doccomm': case 'comment': case 'company': case 'manager': case 'category':
      case 'hlinkbase':
        if (st.dest === 'info') { this.infoItem(w); return true; }
        return false;
      case 'creatim': case 'revtim': case 'printim': case 'buptim':
        if (st.dest === 'info') { this.infoDate(w); return true; }
        return false;
      case 'version': case 'vern': case 'edmins': case 'nofpages': case 'nofwords': case 'nofchars': case 'nofcharsws': case 'id':
        return false;
    }
    // inside the font table each group is a font, inside the style sheet a style
    if (st.dest === 'fonttbl' && w === 'f') { this.fontDef(p ?? 0, true); return true; }
    if (st.dest === 'stylesheet' && !st.star) {
      if (w === 's' || w === 'cs' || w === 'ds' || w === 'ts') { this.styleDef(w, p ?? 0); return true; }
      if (w !== 'upr' && w !== 'ud') { this.styleDef('s', 0); return false; }
    }
    if (st.dest === 'stylesheet' && st.star && (w === 'cs' || w === 'ts' || w === 'ds')) { this.styleDef(w, p ?? 0); return true; }
    if (IGNORABLE_DESTS.has(w)) { this.dest('skip'); return true; }
    if (st.star) { this.dest('skip'); return true; }
    return false;
  }

  /** Words inside non-body destinations (fonts, styles, list levels). */
  inDestWord(w: string, p: number | null): boolean {
    const st = this.st;
    switch (st.dest) {
      case 'font': case 'fonttbl': {
        if (w === 'f') { this.fontDef(p ?? 0, false); return true; }
        const f = this.curFont;
        if (!f) return true;
        if (w === 'fcharset') { f.charset = p ?? 0; f.cp = p === 1 ? this.ansiCp : CHARSET_CP[p ?? 0] ?? 0; }
        else if (w === 'cpg') f.cp = p ?? f.cp;
        return !(w === 'u' || w === 'uc');
      }
      case 'style': {
        const s = this.curStyle;
        if (!s) return true;
        if (w === 'sbasedon') { s.basedOn = p; return true; }
        if (w === 'snext') { s.next = p; return true; }
        if (w === 'sqformat') { s.def.quick = true; return true; }
        if (w === 'ssemihidden' || w === 'shidden') { s.def.hidden = true; return true; }
        if (w === 'spriority') { s.def.uiPriority = p ?? 99; return true; }
        if (w === 'additive' || w === 'slink' || w === 'sautoupd' || w === 'slocked' || w === 'sunhideused') return true;
        if (this.charWord(w, p, s.ch)) return true;
        if (this.paraWord(w, p, s.pa)) return true;
        return true;
      }
      case 'listlevel': {
        const l = this.curLevel;
        if (!l) return true;
        switch (w) {
          case 'levelnfc': case 'levelnfcn': l.lvl.numFmt = nfcToNumFmt(p ?? 0); return true;
          case 'leveljc': case 'leveljcn': l.lvl.jc = p === 1 ? 'center' : p === 2 ? 'right' : 'left'; return true;
          case 'levelstartat': l.lvl.start = p ?? 1; return true;
          case 'levelfollow': l.lvl.suff = p === 1 ? 'space' : p === 2 ? 'nothing' : 'tab'; return true;
          case 'li': case 'lin': l.lvl.indLeft = p ?? 0; return true;
          case 'fi': if ((p ?? 0) < 0) l.lvl.hanging = -(p ?? 0); else l.lvl.hanging = 0; return true;
          case 'f': { const fd = this.fonts.get(p ?? 0); if (fd) l.lvl.rPr = { ...(l.lvl.rPr || {}), font: fd.name }; l.cp = fd?.cp || 0; return true; }
          case 'b': l.lvl.rPr = { ...(l.lvl.rPr || {}), bold: p !== 0 }; return true;
          case 'levelnorestart': return true;
          case 'levellegal': return true;
        }
        return true;
      }
      case 'list': {
        const l = this.curList;
        if (!l) return true;
        if (w === 'listid') l.idNum = p ?? 0;
        else if (w === 'listhybrid') l.hybrid = true;
        else if (w === 'listsimple') l.simple = (p ?? 1) !== 0;
        return true;
      }
      case 'listoverride': {
        const o = this.curOverride;
        if (!o) return true;
        if (w === 'listid') o.listId = p ?? 0;
        else if (w === 'ls') o.ls = p ?? 0;
        return true;
      }
      case 'lfolevel': {
        const o = this.curOverride;
        if (!o) return true;
        if (w === 'listoverridestartat') o.pendingStart = true;
        else if (w === 'levelstartat' && o.pendingStart) o.starts[o.lfoIndex] = p ?? 1;
        return true;
      }
      case 'nesttableprops': return false; // handled by tableWord with the nested row definition
      case 'defchp': case 'defpap': return false;
      case 'shape': case 'sn': case 'sv': case 'userprops': case 'docvar': case 'docvaritem': case 'propname': case 'staticval': case 'listtext': case 'bkmkstart': case 'bkmkend':
        if (w === 'proptype' && st.dest === 'userprops') { this.propType = p ?? 30; return true; }
        if (w === 'u' || w === 'uc' || w === 'tab' || w === 'emdash' || w === 'endash' || w === 'bullet' || w === 'lquote' || w === 'rquote' || w === 'ldblquote' || w === 'rdblquote') return false;
        if (st.dest === 'listtext') return this.charWord(w, p, st.ch) || false;
        return true;
      case 'info': case 'infoitem':
        return !(w === 'u' || w === 'uc' || w === 'tab' || w === 'emdash' || w === 'endash' || w === 'bullet' || w === 'lquote' || w === 'rquote' || w === 'ldblquote' || w === 'rdblquote');
      case 'stylesheet': case 'listtable': case 'listoverridetable': case 'colortbl':
        return true;
    }
    return false;
  }

  charWord(w: string, p: number | null, ch: CharState): boolean {
    const on = p === null || p !== 0;
    switch (w) {
      case 'plain': Object.assign(ch, this.defChp ? { ...this.defChp, font: this.defChp.font } : plainChar(this.deff, 24)); return true;
      case 'b': ch.bold = on; return true;
      case 'i': ch.italic = on; return true;
      case 'ul': ch.underline = on ? 'single' : 'none'; return true;
      case 'ulnone': ch.underline = 'none'; return true;
      case 'uld': ch.underline = 'dotted'; return true;
      case 'uldb': ch.underline = 'double'; return true;
      case 'ulw': ch.underline = 'words'; return true;
      case 'ulth': ch.underline = 'thick'; return true;
      case 'ulwave': ch.underline = 'wave'; return true;
      case 'uldash': ch.underline = 'dash'; return true;
      case 'uldashd': ch.underline = 'dotDash'; return true;
      case 'uldashdd': ch.underline = 'dotDotDash'; return true;
      case 'ulthd': ch.underline = 'dottedHeavy'; return true;
      case 'ulldash': ch.underline = 'dashLong'; return true;
      case 'strike': ch.strike = on; return true;
      case 'striked': ch.dstrike = on; return true;
      case 'caps': ch.caps = on; return true;
      case 'scaps': ch.smallCaps = on; return true;
      case 'v': ch.hidden = on; return true;
      case 'super': ch.vertAlign = 'superscript'; return true;
      case 'sub': ch.vertAlign = 'subscript'; return true;
      case 'nosupersub': ch.vertAlign = 'baseline'; return true;
      case 'f': ch.font = p ?? 0; return true;
      case 'fs': ch.size = p ?? 24; return true;
      case 'cf': ch.color = p ?? 0; return true;
      case 'highlight': ch.highlight = p ?? 0; return true;
      case 'cb': case 'chcbpat': ch.shade = p ?? -1; return true;
      case 'expndtw': ch.spacing = p ?? 0; return true;
      case 'expnd': ch.spacing = (p ?? 0) * 5; return true;
      case 'cs': ch.cstyle = p; return true;
      case 'lang': case 'langfe': case 'langnp': case 'langfenp': case 'noproof': case 'kerning': case 'loch': case 'hich': case 'dbch':
      case 'af': case 'afs': case 'ab': case 'ai': case 'alang': case 'rtlch': case 'ltrch': case 'insrsid': case 'charrsid': case 'cgrid':
      case 'fcs': case 'chshdng': case 'chcfpat': case 'kerningexpnd':
        return true;
    }
    return false;
  }

  paraWord(w: string, p: number | null, pa: ParaState): boolean {
    const v = p ?? 0;
    switch (w) {
      case 'pard': {
        const keepTable = false;
        Object.assign(pa, this.defPap ? { ...this.defPap } : plainPara());
        void keepTable;
        return true;
      }
      case 's': pa.style = v; return true;
      case 'ql': pa.align = 'left'; return true;
      case 'qc': pa.align = 'center'; return true;
      case 'qr': pa.align = 'right'; return true;
      case 'qj': case 'qd': pa.align = 'justify'; return true;
      case 'li': case 'lin': pa.indLeft = v; return true;
      case 'ri': case 'rin': pa.indRight = v; return true;
      case 'fi': pa.indFirst = v; return true;
      case 'sb': pa.spBefore = v; return true;
      case 'sa': pa.spAfter = v; return true;
      case 'sbauto': if (p) pa.spBefore = 280; return true;
      case 'saauto': if (p) pa.spAfter = 280; return true;
      case 'sl': pa.sl = v; return true;
      case 'slmult': pa.slmult = v; return true;
      case 'keepn': pa.keepNext = p !== 0; return true;
      case 'keep': pa.keepLines = p !== 0; return true;
      case 'pagebb': pa.pageBreakBefore = p !== 0; return true;
      case 'intbl': pa.inTable = true; if (!pa.itap) pa.itap = 1; return true;
      case 'itap': pa.itap = v; pa.inTable = v > 0; return true;
      case 'ls': pa.ls = v; return true;
      case 'ilvl': pa.ilvl = v; return true;
      case 'outlinelevel': pa.outline = v; return true;
      case 'cbpat': pa.shading = v; return true;
      case 'contextualspace': pa.contextual = true; return true;
      case 'tx': case 'tb': {
        pa.tabs = [...(pa.tabs || []), { val: this.pendingTab.val || 'left', pos: v, leader: this.pendingTab.leader || null }];
        this.pendingTab = {};
        return true;
      }
      case 'tqr': this.pendingTab.val = 'right'; return true;
      case 'tqc': this.pendingTab.val = 'center'; return true;
      case 'tqdec': this.pendingTab.val = 'decimal'; return true;
      case 'tldot': this.pendingTab.leader = 'dot'; return true;
      case 'tlhyph': this.pendingTab.leader = 'hyphen'; return true;
      case 'tlul': this.pendingTab.leader = 'underscore'; return true;
      case 'tlth': this.pendingTab.leader = 'heavy'; return true;
      case 'widctlpar': case 'nowidctlpar': case 'hyphpar': case 'aspalpha': case 'aspnum': case 'faauto': case 'adjustright': case 'adjustleft': case 'rtlpar': case 'ltrpar':
      case 'wrapdefault': case 'nooverflow': case 'pararsid': case 'yts': case 'tscellwidthfts': case 'tscellwidth': case 'shading': case 'cfpat': case 'level': case 'noline':
      case 'brdrt': case 'brdrb': case 'brdrl': case 'brdrr': case 'brdrs': case 'brdrw': case 'brsp': case 'brdrcf': case 'box':
        return true;
    }
    return false;
  }
  pendingTab: { val?: string; leader?: string } = {};

  sectWord(w: string, p: number | null): boolean {
    const v = p ?? 0;
    const s = this.sectionStarted ? this.section : this.docSection;
    const both = (k: keyof SectionProps, val: any) => { (this.docSection as any)[k] = val; if (!this.sectionStarted) (this.section as any)[k] = val; };
    switch (w) {
      case 'paperw': both('pageWidth', v); return true;
      case 'paperh': both('pageHeight', v); return true;
      case 'margl': both('marginLeft', v); return true;
      case 'margr': both('marginRight', v); return true;
      case 'margt': both('marginTop', v); return true;
      case 'margb': both('marginBottom', v); return true;
      case 'gutter': both('gutter', v); return true;
      case 'landscape': both('orientation', 'landscape'); return true;
      case 'sectd': this.section = { ...this.docSection, titlePg: false, cols: 1, type: 'nextPage', pgNumStart: null }; this.sectionStarted = true; return true;
      case 'pgwsxn': this.section.pageWidth = v; return true;
      case 'pghsxn': this.section.pageHeight = v; return true;
      case 'marglsxn': this.section.marginLeft = v; return true;
      case 'margrsxn': this.section.marginRight = v; return true;
      case 'margtsxn': this.section.marginTop = v; return true;
      case 'margbsxn': this.section.marginBottom = v; return true;
      case 'guttersxn': this.section.gutter = v; return true;
      case 'lndscpsxn': this.section.orientation = 'landscape'; return true;
      case 'headery': this.section.header = v; return true;
      case 'footery': this.section.footer = v; return true;
      case 'titlepg': this.section.titlePg = true; return true;
      case 'cols': this.section.cols = v || 1; return true;
      case 'sbknone': this.section.type = 'continuous'; return true;
      case 'sbkcol': this.section.type = 'nextColumn'; return true;
      case 'sbkpage': this.section.type = 'nextPage'; return true;
      case 'sbkeven': this.section.type = 'evenPage'; return true;
      case 'sbkodd': this.section.type = 'oddPage'; return true;
      case 'pgnstarts': this.section.pgNumStart = v; return true;
      case 'pgnrestart': return true;
    }
    void s;
    return false;
  }

  tableWord(w: string, p: number | null): boolean {
    const def = this.st.dest === 'nesttableprops' ? this.nestRowDef : this.rowDef;
    const v = p ?? 0;
    switch (w) {
      case 'trowd': {
        const nd = newRowDef();
        if (this.st.dest === 'nesttableprops') this.nestRowDef = nd; else this.rowDef = nd;
        return true;
      }
      case 'trleft': def.left = v; return true;
      case 'trqc': def.align = 'center'; return true;
      case 'trqr': def.align = 'right'; return true;
      case 'cellx': {
        const pc = def.pendingCell;
        def.cells.push({ right: v, vmerge: pc.vmerge, hmerge: pc.hmerge, bg: pc.bg, valign: pc.valign, width: pc.width });
        def.pendingCell = { vmerge: null, hmerge: null, bg: -1, valign: null };
        return true;
      }
      case 'clvmgf': def.pendingCell.vmerge = 'restart'; return true;
      case 'clvmrg': def.pendingCell.vmerge = 'continue'; return true;
      case 'clmgf': def.pendingCell.hmerge = 'restart'; return true;
      case 'clmrg': def.pendingCell.hmerge = 'continue'; return true;
      case 'clcbpat': def.pendingCell.bg = v; return true;
      case 'clvertalc': def.pendingCell.valign = 'center'; return true;
      case 'clvertalb': def.pendingCell.valign = 'bottom'; return true;
      case 'clvertalt': def.pendingCell.valign = null; return true;
      case 'clwWidth': def.pendingCell.width = v > 0 ? v : undefined; return true;
      case 'clftsWidth': if (v !== 3) def.pendingCell.width = undefined; return true;
      case 'trgaph': case 'trrh': case 'trhdr': case 'trkeep': case 'trautofit': case 'trftsWidth': case 'trwWidth': case 'trpaddl': case 'trpaddr': case 'trpaddfl': case 'trpaddfr':
      case 'trbrdrt': case 'trbrdrb': case 'trbrdrl': case 'trbrdrr': case 'trbrdrh': case 'trbrdrv': case 'clbrdrt': case 'clbrdrb': case 'clbrdrl': case 'clbrdrr':
      case 'tblind': case 'tblindtype': case 'tbllkhdrrows': case 'tbllklastrow': case 'tbllkhdrcols': case 'tbllklastcol': case 'tbllknorowband': case 'tbllknocolband':
      case 'trspdl': case 'trspdr': case 'trspdfl': case 'trspdfr': case 'trspdt': case 'trspdb': case 'trpaddt': case 'trpaddb': case 'trpaddft': case 'trpaddfb':
      case 'clpadl': case 'clpadr': case 'clpadt': case 'clpadb': case 'clpadfl': case 'clpadfr': case 'clpadft': case 'clpadfb': case 'cltxlrtb': case 'clshdng': case 'clcfpat':
      case 'trftsWidthB': case 'trwWidthB': case 'trftsWidthA': case 'trwWidthA': case 'lastrow': case 'irow': case 'irowband': case 'ts': case 'tblrsid': case 'clshdrawnil': case 'clNoWrap': case 'clhidemark':
        return true;
    }
    return false;
  }

  // -------------------------------------------------------------- tables of the header

  curFont: FontDef | null = null;
  fontName = '';
  fontTable() {
    this.dest('fonttbl', {
      text: (t) => {
        for (const ch of t) {
          if (ch === ';') this.finishFont();
          else this.fontName += ch;
        }
      },
      end: () => this.finishFont(),
    });
  }
  finishFont() {
    if (this.curFont && !this.curFont.name) this.curFont.name = this.fontName.trim();
    this.fontName = '';
  }
  fontDef(num: number, group: boolean) {
    this.finishFont();
    const f: FontDef = { name: '', charset: 0, cp: 0 };
    this.curFont = f;
    this.fonts.set(num, f);
    this.st.ch.font = num;
    if (group) {
      this.st.dest = 'font';
      this.st.owner = { text: (t) => { for (const ch of t) { if (ch === ';') this.finishFont(); else this.fontName += ch; } }, end: () => this.finishFont() };
    }
  }

  colorTable() {
    let r = 0, g = 0, bl = 0, any = false;
    const colors: (string | null)[] = [];
    const hex = (n: number) => n.toString(16).padStart(2, '0').toUpperCase();
    this.dest('colortbl', {
      text: (s) => {
        for (const ch of s) if (ch === ';') { colors.push(any ? hex(r) + hex(g) + hex(bl) : null); r = g = bl = 0; any = false; }
      },
      word: (w, p) => {
        if (w === 'red') { r = p ?? 0; any = true; }
        else if (w === 'green') { g = p ?? 0; any = true; }
        else if (w === 'blue') { bl = p ?? 0; any = true; }
        return true;
      },
      end: () => { this.colors = colors; },
    });
  }


  curStyle: { def: StyleDef; type: 'paragraph' | 'character' | 'table'; basedOn: number | null; next: number | null; ch: CharState; pa: ParaState } | null = null;
  styleDef(w: string, num: number) {
    const type = w === 'cs' ? 'character' : w === 'ts' || w === 'tsrowd' ? 'table' : 'paragraph';
    const s = {
      def: { id: '', name: '', type, pPr: {}, rPr: {}, builtIn: true } as StyleDef, type: type as any, basedOn: null as number | null, next: null as number | null,
      ch: type === 'character' ? plainChar(this.deff, 24) : this.defChp ? { ...this.defChp } : plainChar(this.deff, 24),
      pa: this.defPap ? { ...this.defPap } : plainPara(),
    };
    if (w === 'ds') return this.dest('skip');
    this.curStyle = s;
    let name = '';
    this.dest('style', {
      text: (t) => { name += t; },
      end: () => {
        s.def.name = name.replace(/;\s*$/, '').trim();
        const key = (type === 'character' ? 'c' : type === 'table' ? 't' : 'p') + num;
        (this.styleKeys ||= []).push([key, num, s]);
      },
    });
    this.st.ch = s.ch;
    this.st.pa = s.pa;
  }
  styleKeys: [string, number, any][] | null = null;

  finishStyles() {
    const sheet = new StyleSheet();
    sheet.docDefaults = { rPr: {}, pPr: {} };
    const used = new Set<string>();
    const idFor = (name: string, type: string) => {
      let base = name.toLowerCase() === 'normal' && type === 'paragraph' ? 'Normal'
        : name.split(/[\s_-]+/).filter(Boolean).map((x) => x.charAt(0).toUpperCase() + x.slice(1)).join('').replace(/[^\p{L}\p{N}]/gu, '') || 'Style';
      let id = base, k = 1;
      while (used.has(id)) id = base + ++k;
      used.add(id);
      return id;
    };
    const entries = this.styleKeys || [];
    for (const [key, num, s] of entries) {
      s.def.id = idFor(s.def.name || key, s.type);
      if (s.type === 'paragraph') this.styleIdOf.set(num, s.def.id);
      else if (s.type === 'character') this.charStyleIdOf.set(num, s.def.id);
    }
    // style formatting relative to the parent (RTF styles list complete formatting)
    const defCh = this.defChp || plainChar(this.deff, 24);
    const defPa = this.defPap || plainPara();
    const byKey = new Map<string, any>(entries.map(([k, , s]) => [k, s]));
    const plainCh = plainChar(this.deff, 24);
    for (const [, , s] of entries) {
      const def: StyleDef = s.def;
      const pk = s.type === 'character' ? 'c' : s.type === 'table' ? 't' : 'p';
      const parent = s.basedOn != null && s.basedOn !== 222 ? byKey.get(pk + s.basedOn) : null;
      if (parent && parent !== s) def.basedOn = parent.def.id;
      if (s.next != null && s.type === 'paragraph') def.next = this.styleIdOf.get(s.next) || null;
      // RTF lists complete formatting: store each style relative to its parent
      const baseCh = parent ? parent.ch : s.type === 'character' ? plainCh : defCh;
      def.rPr = runDiff(this.absRun(s.ch), this.absRun(baseCh));
      if (s.type === 'paragraph') {
        def.pPr = paraDiff(s.pa, parent ? parent.pa : defPa, this.colors);
        if (s.pa.ls) { def.pPr.numId = String(s.pa.ls); def.pPr.ilvl = s.pa.ilvl; }
      }
      if (/^heading [1-9]$/i.test(def.name) && def.pPr.outlineLvl === undefined && !parent?.def.name.match(/^heading/i)) def.pPr.outlineLvl = +def.name.slice(-1) - 1;
      sheet.add(def);
    }
    if (!sheet.find('Normal')) sheet.add({ id: 'Normal', name: 'Normal', type: 'paragraph', pPr: {}, rPr: {}, builtIn: true });
    sheet.docDefaults.rPr = this.absRun(defCh);
    for (const k of ['bold', 'italic', 'strike', 'dstrike', 'caps', 'smallCaps', 'hidden'] as const) if (sheet.docDefaults.rPr[k] === false) delete sheet.docDefaults.rPr[k];
    if (sheet.docDefaults.rPr.underline === 'none') delete sheet.docDefaults.rPr.underline;
    if (sheet.docDefaults.rPr.vertAlign === 'baseline') delete sheet.docDefaults.rPr.vertAlign;
    if (sheet.docDefaults.rPr.color === 'auto') delete sheet.docDefaults.rPr.color;
    if (sheet.docDefaults.rPr.highlight === 'none') delete sheet.docDefaults.rPr.highlight;
    if (!sheet.docDefaults.rPr.spacing) delete sheet.docDefaults.rPr.spacing;
    sheet.docDefaults.pPr = paraDiff(defPa, plainPara(), this.colors);
    this.wd.styles = sheet;
    this.runCache.clear();
    this.st.ch = plainChar(this.deff, 24);
  }

  // -------------------------------------------------------------- lists

  curList: { id: string; idNum: number; levels: NumLevel[]; hybrid: boolean; simple: boolean } | null = null;
  curLevel: { lvl: NumLevel; raw: string; cp: number } | null = null;
  curOverride: { listId: number; ls: number; starts: Record<number, number>; lfoIndex: number; pendingStart: boolean } | null = null;

  listDef() {
    const l = { id: '', idNum: 0, levels: [] as NumLevel[], hybrid: false, simple: false };
    this.curList = l;
    this.dest('list', {
      end: () => {
        l.id = String(l.idNum);
        this.lists.set(l.idNum, l);
        this.wd.numbering.abstracts.set(l.id, { id: l.id, levels: l.levels, multiLevelType: l.simple ? 'singleLevel' : l.hybrid ? 'hybridMultilevel' : 'multilevel' });
      },
    });
  }
  listLevel() {
    const list = this.curList;
    if (!list) return this.dest('skip');
    const lvl: NumLevel = { ilvl: list.levels.length, start: 1, numFmt: 'decimal', lvlText: '', jc: 'left', suff: 'tab' };
    const holder = { lvl, raw: '', cp: 0 };
    this.curLevel = holder;
    this.dest('listlevel', {
      end: () => {
        // leveltext: first char is the length, placeholders \'00..\'08 are level numbers
        const raw = holder.raw.replace(/;$/, '');
        if (raw.length) {
          const len = raw.charCodeAt(0);
          const body = raw.slice(1, 1 + len);
          let t = '';
          for (const ch of body) {
            const c = ch.charCodeAt(0);
            t += c < 9 && lvl.numFmt !== 'bullet' ? `%${c + 1}` : ch;
          }
          lvl.lvlText = t;
        }
        list.levels.push(lvl);
      },
    });
  }
  listOverride() {
    const o = { listId: 0, ls: 0, starts: {} as Record<number, number>, lfoIndex: -1, pendingStart: false };
    this.curOverride = o;
    this.dest('listoverride', {
      end: () => {
        this.overrides.set(o.ls, { listId: o.listId, starts: o.starts });
        this.wd.numbering.nums.set(String(o.ls), { id: String(o.ls), abstractId: String(o.listId), startOverrides: o.starts });
      },
    });
  }
  lfoLevel() {
    const o = this.curOverride;
    if (!o) return this.dest('skip');
    o.lfoIndex++;
    o.pendingStart = false;
    this.dest('lfolevel', { end: () => {} });
  }

  // -------------------------------------------------------------- info, variables, properties

  infoItem(w: string) {
    let v = '';
    this.dest('infoitem', {
      text: (s) => { v += s; },
      end: () => {
        const p = this.wd.props;
        const map: Record<string, keyof typeof p> = { title: 'title', subject: 'subject', author: 'creator', operator: 'lastModifiedBy', keywords: 'keywords', doccomm: 'description', company: 'company', manager: 'manager', category: 'category' };
        const k = map[w];
        if (k) (p as any)[k] = v;
      },
    });
  }
  infoDate(w: string) {
    const d = { yr: 0, mo: 1, dy: 1, hr: 0, min: 0, sec: 0 };
    this.dest('infoitem', {
      word: (word, p) => { if (word in d) { (d as any)[word] = p ?? 0; return true; } return false; },
      end: () => {
        if (!d.yr) return;
        const iso = new Date(Date.UTC(d.yr, d.mo - 1, d.dy, d.hr, d.min, d.sec)).toISOString().replace(/\.\d+Z$/, 'Z');
        if (w === 'creatim') this.wd.props.created = iso;
        else if (w === 'revtim') this.wd.props.modified = iso;
      },
    });
  }

  docVar() {
    const parts: string[] = [];
    let cur: string | null = null;
    this.dest('docvar', {
      childOpen: () => { cur = ''; },
      text: (s) => { if (cur !== null) cur += s; },
      childClose: () => { if (cur !== null) parts.push(cur); cur = null; },
      end: () => { if (parts.length >= 1) this.wd.variables.set(parts[0], parts[1] ?? ''); },
    });
  }

  propName = '';
  propType = 30;
  setUserProp(v: string) {
    const t = this.propType;
    this.wd.customProps.set(this.propName, t === 3 ? parseInt(v, 10) : t === 5 ? parseFloat(v) : t === 11 ? v === '1' || /true/i.test(v) : v);
  }

  // -------------------------------------------------------------- fields

  startFieldResult(f: FieldCtx) {
    const code = f.inst.trim();
    f.code = code;
    f.inResult = true;
    if (f.parent && (!f.parent.inResult || f.parent.kind === 'nested')) { f.kind = 'nested'; return; }
    const m = /^HYPERLINK\s+(?:\\l\s+)?"([^"]*)"(?:\s+\\l\s+"([^"]*)")?/i.exec(code) || /^HYPERLINK\s+(\S+)/i.exec(code);
    if (m) {
      const local = /^HYPERLINK\s+\\l/i.test(code);
      f.kind = 'link';
      this.st.link = local ? { href: '#' + m[1], anchor: m[1] } : { href: m[1], anchor: m[2] || null };
    } else if (/^(PAGE|NUMPAGES|SECTIONPAGES)\b/i.test(code) || INLINE_FIELDS.test(code)) {
      f.kind = 'inline';
      f.buf = '';
      f.marks = null;
    } else f.kind = 'other';
  }
  endField(f: FieldCtx) {
    if (f.kind === 'nested') return;
    if (!f.inResult && f.parent && !f.parent.inResult) return;
    if (f.kind === 'inline' && f.code) {
      this.ensureParaStarted();
      const node = schema.nodes.field.create({ code: f.code, result: f.buf });
      this.b.inline(node, f.marks || this.marks());
      f.kind = 'other';
    } else if (!f.inResult && f.inst.trim()) {
      // field without a result group
      const code = f.inst.trim();
      if (/^(PAGE|NUMPAGES|SECTIONPAGES)\b/i.test(code) || INLINE_FIELDS.test(code)) { this.ensureParaStarted(); this.b.field(code, ''); }
    }
  }

  // -------------------------------------------------------------- pictures

  picture() {
    const info = { type: '', w: 0, h: 0, wg: 0, hg: 0, sx: 100, sy: 100 };
    let hex: string[] = [];
    let bin: Uint8Array | null = null;
    const inBody = this.st.dest === 'body' || this.st.dest === 'shape' || this.st.dest === 'sv';
    this.dest('pict', {
      text: (s) => { hex.push(s); },
      end: () => {
        if (!inBody) return;
        let data: Uint8Array;
        if (bin) data = bin;
        else {
          const h = hex.join('').replace(/[^0-9a-fA-F]/g, '');
          data = new Uint8Array(h.length >> 1);
          for (let i = 0; i < data.length; i++) data[i] = parseInt(h.substr(i * 2, 2), 16);
        }
        hex = [];
        if (!data.length) return;
        let mime = info.type === 'png' ? 'image/png' : info.type === 'jpeg' ? 'image/jpeg' : info.type === 'emf' ? 'image/x-emf' : info.type === 'wmf' ? 'image/x-wmf' : info.type === 'dib' ? 'image/bmp' : sniffImageType(data) || 'application/octet-stream';
        if (info.type === 'dib') data = dibToBmp(data);
        if (info.type === 'wmf') data = wmfWithHeader(data, info.w, info.h);
        const wTw = info.wg || (info.w && mime !== 'image/x-wmf' ? info.w * 15 : info.w ? info.w * 1440 / 2540 : 0);
        const hTw = info.hg || (info.h && mime !== 'image/x-wmf' ? info.h * 15 : info.h ? info.h * 1440 / 2540 : 0);
        let wPt = wTw ? (wTw / 20) * (info.sx / 100) : null;
        let hPt = hTw ? (hTw / 20) * (info.sy / 100) : null;
        if (!wPt || !hPt) { const sz = imageSize(data); if (sz) { wPt = sz.w * 0.75; hPt = sz.h * 0.75; } }
        mime = sniffImageType(data) || mime;
        this.ensureParaStarted();
        this.b.image('', wPt ? Math.round(wPt * 10) / 10 : null, hPt ? Math.round(hPt * 10) / 10 : null, imageAttrs(data, mime), this.runProps(this.st.ch));
      },
      binary: (d: Uint8Array) => { bin = d; },
      raw: true,
      word: (w, p) => {
      switch (w) {
        case 'pngblip': info.type = 'png'; return true;
        case 'jpegblip': info.type = 'jpeg'; return true;
        case 'emfblip': info.type = 'emf'; return true;
        case 'wmetafile': info.type = 'wmf'; return true;
        case 'dibitmap': info.type = 'dib'; return true;
        case 'macpict': info.type = 'pict'; return true;
        case 'picw': info.w = p ?? 0; return true;
        case 'pich': info.h = p ?? 0; return true;
        case 'picwgoal': info.wg = p ?? 0; return true;
        case 'pichgoal': info.hg = p ?? 0; return true;
        case 'picscalex': info.sx = p ?? 100; return true;
        case 'picscaley': info.sy = p ?? 100; return true;
      }
      return true;
      },
    });
  }

  // -------------------------------------------------------------- notes, headers, footers

  /** Redirect body output into a separate builder until the group closes. */
  subDocument(done: (doc: PMNode) => void, word?: (w: string, p: number | null) => boolean) {
    const saved = { rowDef: this.rowDef, list: this.pendingListText };
    this.flushBytes();
    this.builders.push(this.builder);
    this.builder = new DocBuilder();
    this.rowDef = newRowDef();
    this.pendingListText = '';
    this.st.field = null;
    this.st.link = null;
    this.st.dest = 'body';
    this.st.pa = this.defPap ? { ...this.defPap } : plainPara();
    this.st.owner = {
      word,
      end: () => {
        const doc = this.builder.finish();
        this.builder = this.builders.pop()!;
        this.rowDef = saved.rowDef;
        this.pendingListText = saved.list;
        const tmp = new WordDocument();
        tmp.setContentWithMarkers(doc);
        done(tmp.doc);
      },
    };
  }

  note(p: number | null) {
    if (this.st.dest !== 'body') { this.dest('skip'); return; }
    this.flushBytes();
    this.ensureParaStarted();
    const fmt = this.runProps(this.st.ch);
    delete fmt.vertAlign;
    let endnote = false;
    const id = String(++this.footnoteSeq);
    this.subDocument((doc) => {
      (endnote ? this.wd.endnotes : this.wd.footnotes).set(id, doc);
      this.b.footnoteRef(id, endnote ? 'endnote' : 'footnote', fmt);
    }, (w) => { if (w === 'ftnalt') { endnote = true; return true; } return false; });
    void p;
  }

  headerFooter(w: string) {
    const isHeader = w.startsWith('header');
    const kind = /[l]$/.test(w) ? 'even' : /f$/.test(w) ? 'first' : 'default';
    const target = isHeader ? this.wd.headers : this.wd.footers;
    this.subDocument((doc) => { if (!target[kind]) target[kind] = doc; });
  }

  // -------------------------------------------------------------- sections

  sectionBreak() {
    const sec = { ...this.section } as any;
    this.b.patchLastParagraph({ sectPr: sec });
  }

  finish(): WordDocument {
    const doc = this.builder.finish();
    this.wd.setContentWithMarkers(doc);
    this.wd.section = { ...this.section };
    if (!this.wd.styles.find('Normal')) this.wd.styles.add({ id: 'Normal', name: 'Normal', type: 'paragraph', pPr: {}, rPr: {}, builtIn: true });
    // lists referenced by paragraphs but not defined (old \pn numbering) — drop the reference
    this.wd.sourceFormat = 'rtf';
    return this.wd;
  }
}

/** RTF defaults: Letter paper, 1.25" side and 1" top/bottom margins. */
function rtfDefaultSection(): SectionProps {
  return { ...defaultSection('Letter'), marginLeft: 1800, marginRight: 1800, marginTop: 1440, marginBottom: 1440, header: 720, footer: 720 };
}

/** Groups to skip entirely. */
const IGNORABLE_DESTS = new Set([
  'xe', 'tc', 'tcn', 'themedata', 'colorschememapping', 'latentstyles', 'datastore', 'xmlnstbl', 'rsidtbl', 'generator', 'pn', 'pnseclvl',
  'revtbl', 'mmathPr', 'wgrffmtfilter', 'pgdsctbl', 'filetbl', 'listpicture', 'protusertbl', 'factoidname', 'annotation', 'atnid', 'atnauthor',
  'atrfstart', 'atrfend', 'atndate', 'atnref', 'atnparent', 'atnicn', 'fchars', 'lchars', 'background', 'pgptbl', 'aftnsep', 'aftnsepc', 'aftncn',
  'ftnsep', 'ftnsepc', 'ftncn', 'template', 'formfield', 'datafield', 'fldtype', 'ffname', 'ffdeftext', 'ffformat', 'ffhelptext',
  'ffstattext', 'ffentrymcr', 'ffexitmcr', 'falt', 'panose', 'fname', 'keycode', 'blipuid', 'bliptag', 'passwordhash', 'ebcstart', 'ebcend',
  'oldcprops', 'oldpprops', 'oldtprops', 'oldsprops', 'mmath', 'moMath', 'fontemb', 'fontfile',
  'hl', 'hlfr', 'hlsrc', 'hlloc', 'linkval', 'mhtmltag', 'htmltag', 'xform', 'wgrffmtfilter', 'pnsecdflt', 'pxe', 'bkmkcolf', 'bkmkcoll',
]);

function isFalsy(v: any) { return v === false || v === 0 || v === 'none' || v === 'baseline' || v === 'auto' || v === undefined || v === null; }

function runDiff(abs: RunProps, base: RunProps): RunProps {
  const out: RunProps = {};
  for (const k of RUN_PROP_KEYS) {
    const a = (abs as any)[k];
    const b = (base as any)[k];
    if (a === undefined) continue;
    if (a !== b && !(isFalsy(a) && isFalsy(b))) (out as any)[k] = a;
  }
  return out;
}

function paraDiff(pa: ParaState, base: ParaState, colors: (string | null)[]): ParaProps {
  const out: ParaProps = {};
  if (pa.align !== base.align) out.align = pa.align;
  if (pa.indLeft !== base.indLeft) out.indLeft = pa.indLeft;
  if (pa.indRight !== base.indRight) out.indRight = pa.indRight;
  if (pa.indFirst !== base.indFirst) out.indFirst = pa.indFirst;
  if (pa.spBefore !== base.spBefore) out.spBefore = pa.spBefore;
  if (pa.spAfter !== base.spAfter) out.spAfter = pa.spAfter;
  if (pa.sl !== base.sl || pa.slmult !== base.slmult) {
    if (pa.sl === 0) { out.line = 240; out.lineRule = 'auto'; }
    else if (pa.slmult) { out.line = Math.abs(pa.sl); out.lineRule = 'auto'; }
    else if (pa.sl < 0) { out.line = -pa.sl; out.lineRule = 'exact'; }
    else { out.line = pa.sl; out.lineRule = 'atLeast'; }
  }
  if (pa.keepNext !== base.keepNext) out.keepNext = pa.keepNext;
  if (pa.keepLines !== base.keepLines) out.keepLines = pa.keepLines;
  if (pa.pageBreakBefore !== base.pageBreakBefore) out.pageBreakBefore = pa.pageBreakBefore;
  if (pa.outline != null) out.outlineLvl = pa.outline;
  if (pa.contextual) out.contextualSpacing = true;
  if (pa.shading >= 0 && colors[pa.shading]) out.shading = colors[pa.shading]!;
  return out;
}

function hexToRgb(h: string): [number, number, number] { return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)]; }
export function nearestHighlight(hex: string): string {
  const [r, g, b] = hexToRgb(hex);
  let best = 'yellow', bd = Infinity;
  for (const name of HIGHLIGHT_NAMES) {
    const [r2, g2, b2] = hexToRgb(highlightToCss(name).slice(1));
    const d = (r - r2) ** 2 + (g - g2) ** 2 + (b - b2) ** 2;
    if (d < bd) { bd = d; best = name; }
  }
  return best;
}

/** A DIB (BITMAPINFOHEADER + bits) as a BMP file. */
export function dibToBmp(dib: Uint8Array): Uint8Array {
  const dv = new DataView(dib.buffer, dib.byteOffset, dib.byteLength);
  const hdr = dv.getUint32(0, true);
  const bits = dv.getUint16(14, true);
  const clrUsed = hdr >= 36 ? dv.getUint32(32, true) : 0;
  const palette = bits <= 8 ? (clrUsed || 1 << bits) * 4 : 0;
  const out = new Uint8Array(14 + dib.length);
  const o = new DataView(out.buffer);
  out[0] = 0x42; out[1] = 0x4d;
  o.setUint32(2, out.length, true);
  o.setUint32(10, 14 + hdr + palette, true);
  out.set(dib, 14);
  return out;
}

/** RTF stores WMF without the placeable header; add one so the data is a valid .wmf file. */
export function wmfWithHeader(data: Uint8Array, picw: number, pich: number): Uint8Array {
  if (data[0] === 0xd7 && data[1] === 0xcd) return data;
  const h = new Uint8Array(22);
  const dv = new DataView(h.buffer);
  dv.setUint32(0, 0x9ac6cdd7, true);
  dv.setInt16(6, 0, true); dv.setInt16(8, 0, true);
  dv.setInt16(10, Math.min(32767, Math.round(picw * 1440 / 2540) || 1440), true);
  dv.setInt16(12, Math.min(32767, Math.round(pich * 1440 / 2540) || 1440), true);
  dv.setUint16(14, 1440, true);
  let x = 0;
  for (let i = 0; i < 10; i++) x ^= dv.getUint16(i * 2, true);
  dv.setUint16(20, x, true);
  const out = new Uint8Array(22 + data.length);
  out.set(h); out.set(data, 22);
  return out;
}

export { RtfReader };

// ================================================================== writer

const HEX = Array.from({ length: 256 }, (_, i) => i.toString(16).padStart(2, '0'));

/** RTF-escape text: ASCII stays, everything else becomes \uN? */
export function rtfEscape(s: string): string {
  let out = '';
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c === 0x5c) out += '\\\\';
    else if (c === 0x7b) out += '\\{';
    else if (c === 0x7d) out += '\\}';
    else if (c === 0x09) out += '\\tab ';
    else if (c === 0x0b) out += '\\line ';
    else if (c === 0xa0) out += '\\~';
    else if (c === 0xad) out += '\\-';
    else if (c === 0x2011) out += '\\_';
    else if (c < 0x20) continue;
    else if (c < 0x80) out += s[i];
    else out += `\\u${c > 32767 ? c - 65536 : c}?`;
  }
  return out;
}

/** A group with control words and text: the space after the control words is only a delimiter. */
const grp = (ctl: string, text: string) => `{${ctl}${ctl && text ? ' ' : ''}${text}}`;

const SYMBOL_FONTS = /^(symbol|wingdings( [23])?|webdings|zapf ?dingbats|marlett)$/i;

class RtfWriter {
  fonts: string[] = [];
  colors: string[] = [];
  styleNum = new Map<string, number>();
  absNum = new Map<string, number>();
  lsNum = new Map<string, number>();
  counter: ListCounter;
  textWidth: number;
  defaults: RunProps;

  constructor(private wd: WordDocument) {
    this.counter = new ListCounter(wd.numbering);
    const s = wd.section;
    this.textWidth = Math.max(1440, s.pageWidth - s.marginLeft - s.marginRight);
    this.defaults = wd.styles.docDefaults.rPr;
  }

  font(name: string | undefined): number {
    const n = name || this.defaults.font || 'Calibri';
    let i = this.fonts.findIndex((f) => f.toLowerCase() === n.toLowerCase());
    if (i < 0) { i = this.fonts.length; this.fonts.push(n); }
    return i;
  }
  color(hex: string): number {
    const h = hex.toUpperCase();
    let i = this.colors.indexOf(h);
    if (i < 0) { i = this.colors.length; this.colors.push(h); }
    return i + 1;
  }

  /** Character formatting as RTF control words, relative to \plain (the document defaults). */
  runCtl(r: RunProps, cstyle?: string | null): string {
    const d = this.defaults;
    let o = '';
    if (cstyle && this.styleNum.has(cstyle)) o += `\\cs${this.styleNum.get(cstyle)}`;
    const flag = (v: boolean | undefined, dv: boolean | undefined, w: string) => { if (!!v !== !!dv) o += v ? `\\${w}` : `\\${w}0`; };
    flag(r.bold, d.bold, 'b');
    flag(r.italic, d.italic, 'i');
    if ((r.underline || 'none') !== (d.underline || 'none')) {
      const u = r.underline || 'none';
      o += u === 'none' ? '\\ulnone' : u === 'double' ? '\\uldb' : u === 'dotted' ? '\\uld' : u === 'thick' ? '\\ulth' : u === 'wave' ? '\\ulwave' : u === 'dash' ? '\\uldash' : u === 'words' ? '\\ulw' : '\\ul';
    }
    flag(r.strike, d.strike, 'strike');
    if (!!r.dstrike !== !!d.dstrike) o += r.dstrike ? '\\striked1' : '\\striked0';
    flag(r.caps, d.caps, 'caps');
    flag(r.smallCaps, d.smallCaps, 'scaps');
    flag(r.hidden, d.hidden, 'v');
    if (r.vertAlign === 'superscript') o += '\\super';
    else if (r.vertAlign === 'subscript') o += '\\sub';
    if (r.font && r.font !== d.font) o += `\\f${this.font(r.font)}`;
    if (r.size && r.size !== d.size) o += `\\fs${Math.round(r.size * 2)}`;
    if (r.color && r.color !== 'auto' && r.color !== d.color) o += `\\cf${this.color(r.color)}`;
    if (r.highlight && r.highlight !== 'none') o += `\\highlight${this.color(highlightToCss(r.highlight).slice(1))}`;
    if (r.shade) o += `\\chcbpat${this.color(r.shade)}`;
    if (r.spacing) o += `\\expndtw${r.spacing}`;
    return o;
  }

  /** Paragraph formatting (absolute values: \pard resets to the defaults). */
  paraCtl(p: ParaProps, a?: Partial<ParaAttrs>): string {
    let o = '';
    const al = p.align;
    o += al === 'center' ? '\\qc' : al === 'right' ? '\\qr' : al === 'justify' ? '\\qj' : '\\ql';
    if (p.indLeft) o += `\\li${p.indLeft}\\lin${p.indLeft}`;
    if (p.indRight) o += `\\ri${p.indRight}\\rin${p.indRight}`;
    if (p.indFirst) o += `\\fi${p.indFirst}`;
    o += `\\sb${p.spBefore || 0}\\sa${p.spAfter || 0}`;
    const line = p.line ?? 240;
    const rule = p.lineRule || 'auto';
    o += rule === 'exact' ? `\\sl-${line}\\slmult0` : rule === 'atLeast' ? `\\sl${line}\\slmult0` : `\\sl${line}\\slmult1`;
    if (p.keepNext) o += '\\keepn';
    if (p.keepLines) o += '\\keep';
    if (p.pageBreakBefore) o += '\\pagebb';
    if (p.shading) o += `\\cbpat${this.color(p.shading)}`;
    const extra = a?.extra;
    const outline = extra?.outlineLvl ?? p.outlineLvl;
    if (outline != null) o += `\\outlinelevel${outline}`;
    if (p.contextualSpacing || extra?.contextualSpacing) o += '\\contextualspace';
    const tabs = extra?.tabs || p.tabs;
    if (Array.isArray(tabs)) {
      for (const t of tabs) {
        if (t?.pos == null || t.val === 'clear') continue;
        if (t.val === 'right' || t.val === 'end') o += '\\tqr';
        else if (t.val === 'center') o += '\\tqc';
        else if (t.val === 'decimal') o += '\\tqdec';
        if (t.leader === 'dot') o += '\\tldot';
        else if (t.leader === 'hyphen') o += '\\tlhyph';
        else if (t.leader === 'underscore') o += '\\tlul';
        o += `\\tx${t.pos}`;
      }
    }
    return o;
  }

  // ---------------------------------------------------------------- header tables

  styleSheet(): string {
    const st = this.wd.styles;
    const normal = st.defaultParagraphStyleId();
    this.styleNum.set(normal, 0);
    let n = 1;
    for (const s of st.styles.values()) if (!this.styleNum.has(s.id) && (s.type === 'paragraph' || s.type === 'character')) this.styleNum.set(s.id, n++);
    const out: string[] = [];
    for (const s of st.styles.values()) {
      const num = this.styleNum.get(s.id);
      if (num === undefined) continue;
      const based = s.basedOn && this.styleNum.has(s.basedOn) ? `\\sbasedon${this.styleNum.get(s.basedOn)}` : '';
      if (s.type === 'paragraph') {
        const p = st.resolvePara(s.id);
        const r = st.resolveRun(s.id);
        const next = s.next && this.styleNum.has(s.next) ? `\\snext${this.styleNum.get(s.next)}` : `\\snext${num}`;
        const ls = p.numId && p.numId !== '0' && this.lsNum.has(p.numId) ? `\\ls${this.lsNum.get(p.numId)}\\ilvl${p.ilvl || 0}` : '';
        out.push(`{${num ? `\\s${num}` : ''}${this.paraCtl(p)}${ls}${this.runCtl(r)}${based}${next}${s.quick ? '\\sqformat' : ''} ${rtfEscape(s.name)};}`);
      } else {
        const r: RunProps = {};
        for (const c of st.chain(s.id)) Object.assign(r, c.rPr);
        const saved = this.defaults;
        this.defaults = {};
        const ctl = this.runCtl(r);
        this.defaults = saved;
        out.push(`{\\*\\cs${num}\\additive${ctl}${based} ${rtfEscape(s.name)};}`);
      }
    }
    return `{\\stylesheet${out.join('\n')}}`;
  }

  listTables(): string {
    const nb = this.wd.numbering;
    let i = 1;
    for (const a of nb.abstracts.values()) this.absNum.set(a.id, /^\d+$/.test(a.id) && +a.id > 0 ? +a.id : 1000 + i++);
    let k = 1;
    for (const num of nb.nums.values()) { if (num.id !== '0') this.lsNum.set(num.id, k++); }
    if (!nb.abstracts.size) return '';
    const lists: string[] = [];
    for (const a of nb.abstracts.values()) {
      const levels = a.levels.map((l) => {
        const parts: string[] = [];
        let len = 0;
        const nums: number[] = [];
        const text = l.lvlText || '';
        for (let j = 0; j < text.length; j++) {
          const m = /^%([1-9])/.exec(text.slice(j));
          if (m && l.numFmt !== 'bullet') { parts.push(`\\'${HEX[+m[1] - 1]}`); len++; nums.push(len); j++; continue; }
          parts.push(rtfEscape(text[j]));
          len++;
        }
        const nfc = numFmtToNfc(l.numFmt);
        const jc = l.jc === 'center' ? 1 : l.jc === 'right' ? 2 : 0;
        const follow = l.suff === 'space' ? 1 : l.suff === 'nothing' ? 2 : 0;
        const fnt = l.rPr?.font ? `\\f${this.font(l.rPr.font)}` : '';
        return `{\\listlevel\\levelnfc${nfc}\\levelnfcn${nfc}\\leveljc${jc}\\leveljcn${jc}\\levelfollow${follow}\\levelstartat${l.start}{\\leveltext\\'${HEX[len & 255]}${parts.join('')};}{\\levelnumbers${nums.map((x) => `\\'${HEX[x]}`).join('')};}${fnt}\\fi-${l.hanging || 0}\\li${l.indLeft || 0}\\lin${l.indLeft || 0}}`;
      }).join('');
      const type = a.multiLevelType === 'singleLevel' ? '\\listsimple1' : a.multiLevelType === 'multilevel' ? '' : '\\listhybrid';
      lists.push(`{\\list\\listtemplateid${this.absNum.get(a.id)}${type}${levels}{\\listname ;}\\listid${this.absNum.get(a.id)}}`);
    }
    const ovs: string[] = [];
    for (const num of nb.nums.values()) {
      if (!this.lsNum.has(num.id)) continue;
      const absId = this.absNum.get(num.abstractId) ?? 1;
      const starts = Object.entries(num.startOverrides);
      let lfo = '\\listoverridecount0';
      if (starts.length) {
        const max = Math.max(...starts.map(([l]) => +l));
        lfo = `\\listoverridecount${max + 1}`;
        for (let l = 0; l <= max; l++) lfo += num.startOverrides[l] != null ? `{\\lfolevel\\listoverridestartat\\levelstartat${num.startOverrides[l]}}` : '{\\lfolevel}';
      }
      ovs.push(`{\\listoverride\\listid${absId}${lfo}\\ls${this.lsNum.get(num.id)}}`);
    }
    return `{\\*\\listtable${lists.join('\n')}}\n{\\*\\listoverridetable${ovs.join('')}}`;
  }

  info(): string {
    const p = this.wd.props;
    const item = (w: string, v?: string, star = false) => (v ? `{${star ? '\\*' : ''}\\${w} ${rtfEscape(v)}}` : '');
    const date = (w: string, iso?: string) => {
      if (!iso) return '';
      const d = new Date(iso);
      if (isNaN(+d)) return '';
      return `{\\${w}\\yr${d.getUTCFullYear()}\\mo${d.getUTCMonth() + 1}\\dy${d.getUTCDate()}\\hr${d.getUTCHours()}\\min${d.getUTCMinutes()}}`;
    };
    return `{\\info${item('title', p.title)}${item('subject', p.subject)}${item('author', p.creator)}${item('manager', p.manager, true)}${item('company', p.company, true)}${item('operator', p.lastModifiedBy)}${item('category', p.category)}${item('keywords', p.keywords)}${item('doccomm', p.description)}${date('creatim', p.created)}${date('revtim', p.modified)}}`;
  }

  userProps(): string {
    if (!this.wd.customProps.size) return '';
    const items = [...this.wd.customProps].map(([k, v]) => {
      const t = typeof v === 'boolean' ? 11 : typeof v === 'number' ? (Number.isInteger(v) ? 3 : 5) : 30;
      const val = typeof v === 'boolean' ? (v ? '1' : '0') : String(v);
      return `{\\propname ${rtfEscape(k)}}\\proptype${t}{\\staticval ${rtfEscape(val)}}`;
    });
    return `{\\*\\userprops ${items.join('\n')}}`;
  }

  sectCtl(s: SectionProps): string {
    let o = `\\sectd\\pgwsxn${s.pageWidth}\\pghsxn${s.pageHeight}\\marglsxn${s.marginLeft}\\margrsxn${s.marginRight}\\margtsxn${s.marginTop}\\margbsxn${s.marginBottom}\\guttersxn${s.gutter || 0}\\headery${s.header}\\footery${s.footer}`;
    if (s.orientation === 'landscape') o += '\\lndscpsxn';
    if (s.titlePg) o += '\\titlepg';
    if (s.cols && s.cols > 1) o += `\\cols${s.cols}`;
    const t = s.type;
    o += t === 'continuous' ? '\\sbknone' : t === 'nextColumn' ? '\\sbkcol' : t === 'evenPage' ? '\\sbkeven' : t === 'oddPage' ? '\\sbkodd' : '\\sbkpage';
    if (s.pgNumStart != null) o += `\\pgnstarts${s.pgNumStart}\\pgnrestart`;
    return o;
  }

  // ---------------------------------------------------------------- body

  blocks(container: PMNode, depth: number, out: string[], opts: { sections?: SectionProps[]; secIdx?: { i: number }; noFinalPar?: boolean } = {}) {
    const n = container.childCount;
    container.forEach((b, _, idx) => {
      if (b.type.name === 'paragraph') {
        const last = idx === n - 1;
        const term = opts.noFinalPar && last ? '' : '\\par';
        out.push(this.paragraph(b, depth, term));
        if (depth === 0 && b.attrs.sectPr && opts.sections && opts.secIdx) {
          opts.secIdx.i++;
          const next = opts.sections[opts.secIdx.i];
          if (next) out.push(`\\sect${this.sectCtl(next)}\n`);
        }
      } else if (b.type.name === 'table') this.table(b, depth + 1, out);
    });
  }

  paragraph(p: PMNode, depth: number, terminator: string): string {
    const st = this.wd.styles;
    const a = p.attrs as ParaAttrs;
    const styleId = a.styleId && st.get(a.styleId) ? a.styleId : st.defaultParagraphStyleId();
    const resolved: ParaProps = { ...st.resolvePara(styleId) };
    for (const k of ['align', 'indLeft', 'indRight', 'indFirst', 'spBefore', 'spAfter', 'line', 'lineRule', 'keepNext', 'keepLines', 'pageBreakBefore', 'shading', 'numId', 'ilvl'] as const) {
      if (a[k] != null) (resolved as any)[k] = a[k];
    }
    let o = '\\pard\\plain';
    if (depth >= 1) o += depth > 1 ? `\\intbl\\itap${depth}` : '\\intbl';
    const sn = this.styleNum.get(styleId) ?? 0;
    if (sn) o += `\\s${sn}`;
    // numbering
    let listText = '';
    const numId = resolved.numId;
    if (numId && numId !== '0' && this.lsNum.has(numId)) {
      const ilvl = resolved.ilvl ?? 0;
      const lvl = this.wd.numbering.level(numId, ilvl);
      if (lvl) {
        if (resolved.indLeft == null && lvl.indLeft != null) resolved.indLeft = lvl.indLeft;
        if (resolved.indFirst == null && lvl.hanging) resolved.indFirst = -lvl.hanging;
        const marker = this.counter.next(numId, ilvl) || '';
        const mk = lvl.numFmt === 'bullet' ? (lvl.lvlText || '•') : marker;
        const f = lvl.rPr?.font ? `\\f${this.font(lvl.rPr.font)}` : '';
        listText = `{\\listtext\\pard\\plain${f} ${rtfEscape(mk)}${lvl.suff === 'nothing' ? '' : lvl.suff === 'space' ? ' ' : '\\tab'}}`;
      }
      o += this.paraCtl(resolved, a) + `\\ls${this.lsNum.get(numId)}\\ilvl${ilvl}`;
    } else o += this.paraCtl(resolved, a);
    const runBase = st.resolveRun(styleId);
    o += this.runCtl(runBase) + ' ' + listText + this.inlines(p, styleId) + terminator + '\n';
    return o;
  }

  inlines(p: PMNode, styleId: string): string {
    const out: string[] = [];
    const st = this.wd.styles;
    let link: Mark | null = null;
    let linkBuf: string[] = [];
    const flushLink = () => {
      if (!link) return;
      const href = link.attrs.href || '';
      const code = link.attrs.anchor && (!href || href === '#' + link.attrs.anchor) ? `HYPERLINK \\\\l "${rtfEscape(link.attrs.anchor)}"` : `HYPERLINK "${rtfEscape(href)}"${link.attrs.anchor ? ` \\\\l "${rtfEscape(link.attrs.anchor)}"` : ''}`;
      out.push(`{\\field{\\*\\fldinst {${code}}}{\\fldrslt {${linkBuf.join('')}}}}`);
      link = null;
      linkBuf = [];
    };
    p.forEach((n) => {
      const lm = n.marks.find((m) => m.type.name === 'link') || null;
      if (link && (!lm || !lm.eq(link))) flushLink();
      if (lm && !link) link = lm;
      const target = link ? linkBuf : out;
      const cs = n.marks.find((m) => m.type.name === 'cstyle')?.attrs.val || null;
      const r: RunProps = { ...st.resolveRun(styleId, cs) };
      for (const m of n.marks) {
        const k = m.type.name;
        if (k === 'link' || k === 'cstyle') continue;
        (r as any)[k] = m.attrs.val;
      }
      const ctl = this.runCtl(r, cs);
      switch (n.type.name) {
        case 'text': target.push(grp(ctl, rtfEscape(n.text || ''))); break;
        case 'hard_break': target.push('\\line '); break;
        case 'page_break': target.push(n.attrs.kind === 'column' ? '\\column ' : '\\page '); break;
        case 'field': target.push(`{\\field{\\*\\fldinst ${grp(ctl, rtfEscape(n.attrs.code))}}{\\fldrslt ${grp(ctl, rtfEscape(n.attrs.result || ''))}}}`); break;
        case 'bookmark': target.push(`{\\*\\bkmk${n.attrs.kind === 'end' ? 'end' : 'start'} ${rtfEscape(n.attrs.name)}}`); break;
        case 'image': target.push(this.picture(n)); break;
        case 'footnote_ref': target.push(this.note(n, ctl)); break;
      }
    });
    flushLink();
    return out.join('');
  }

  note(n: PMNode, ctl: string): string {
    const isEnd = n.attrs.kind === 'endnote';
    const doc = (isEnd ? this.wd.endnotes : this.wd.footnotes).get(n.attrs.id);
    const mark = `{${ctl}\\super\\chftn}`;
    if (!doc) return mark;
    const parts: string[] = [];
    const st = this.wd.styles;
    const fnStyle = st.find(isEnd ? 'endnote text' : 'footnote text');
    doc.forEach((b, _, i) => {
      if (b.type.name !== 'paragraph') { this.table(b, 1, parts); return; }
      let pr = this.paragraph(fnStyle && !b.attrs.styleId ? b.type.create({ ...b.attrs, styleId: fnStyle.id }, b.content) : b, 0, i === doc.childCount - 1 ? '' : '\\par');
      if (i === 0) pr = pr.replace(/ (\{\\listtext[^}]*\})?/, (m) => m + '{\\super\\chftn} ');
      parts.push(pr);
    });
    return `${mark}{\\footnote${isEnd ? '\\ftnalt' : ''}${parts.join('')}}`;
  }

  picture(n: PMNode): string {
    const parsed = parseDataUrl(n.attrs.src || '');
    if (!parsed) return '';
    let data = parsed.data;
    const mime = sniffImageType(data) || parsed.mime;
    let kind = '';
    let extra = '';
    if (mime === 'image/png') kind = '\\pngblip';
    else if (mime === 'image/jpeg') kind = '\\jpegblip';
    else if (mime === 'image/x-emf') kind = '\\emfblip';
    else if (mime === 'image/x-wmf') {
      kind = '\\wmetafile8';
      if (data[0] === 0xd7 && data[1] === 0xcd) data = data.subarray(22);
    } else if (mime === 'image/bmp') { kind = '\\dibitmap0'; data = data.subarray(14); }
    else return rtfEscape(n.attrs.alt ? `[${n.attrs.alt}]` : '');
    const px = imageSize(parsed.data);
    const wPt = n.attrs.width || (px ? px.w * 0.75 : 100);
    const hPt = n.attrs.height || (px ? px.h * 0.75 : 100);
    if (px) extra += `\\picw${px.w}\\pich${px.h}`;
    else extra += `\\picw${Math.round(wPt * 2540 / 72)}\\pich${Math.round(hPt * 2540 / 72)}`;
    extra += `\\picwgoal${Math.round(wPt * 20)}\\pichgoal${Math.round(hPt * 20)}`;
    const hex: string[] = [];
    let line = '';
    for (let i = 0; i < data.length; i++) {
      line += HEX[data[i]];
      if (line.length >= 128) { hex.push(line); line = ''; }
    }
    if (line) hex.push(line);
    return `{\\*\\shppict{\\pict${kind}${extra}\n${hex.join('\n')}\n}}`;
  }

  table(t: PMNode, depth: number, out: string[]) {
    // slots per row, with placeholders for vertically merged cells
    interface Slot { cell: PMNode | null; width: number; vmerge: 'restart' | 'continue' | null; colspan: number }
    const rows: Slot[][] = [];
    const pending = new Map<number, { left: number; width: number; colspan: number }>();
    let ncols = 0;
    t.forEach((row) => { let c = 0; row.forEach((cell) => { c += cell.attrs.colspan || 1; }); ncols = Math.max(ncols, c); });
    const colW = Math.round(this.textWidth / Math.max(1, ncols)) / Math.max(1, depth);
    const widthOf = (cell: PMNode) => {
      if (cell.attrs.widthTw) return cell.attrs.widthTw as number;
      if (Array.isArray(cell.attrs.colwidth) && cell.attrs.colwidth.every((x: any) => x > 0)) return Math.round(cell.attrs.colwidth.reduce((s: number, x: number) => s + x, 0) * 15);
      return Math.round(colW * (cell.attrs.colspan || 1));
    };
    t.forEach((row) => {
      const slots: Slot[] = [];
      let col = 0;
      const flushPending = () => {
        while (pending.has(col)) {
          const pd = pending.get(col)!;
          slots.push({ cell: null, width: pd.width, vmerge: 'continue', colspan: pd.colspan });
          pd.left--;
          if (pd.left <= 0) pending.delete(col);
          col += pd.colspan;
        }
      };
      row.forEach((cell) => {
        flushPending();
        const span = cell.attrs.colspan || 1;
        const w = widthOf(cell);
        const rs = cell.attrs.rowspan || 1;
        slots.push({ cell, width: w, vmerge: rs > 1 ? 'restart' : null, colspan: span });
        if (rs > 1) pending.set(col, { left: rs - 1, width: w, colspan: span });
        col += span;
      });
      flushPending();
      rows.push(slots);
    });
    const borders = t.attrs.borders !== false;
    for (const slots of rows) {
      let x = t.attrs.indTw || 0;
      let def = `\\trowd\\trgaph108\\trleft${x}`;
      if (t.attrs.align === 'center') def += '\\trqc';
      else if (t.attrs.align === 'right') def += '\\trqr';
      if (borders) def += '\\trbrdrt\\brdrs\\brdrw10\\trbrdrl\\brdrs\\brdrw10\\trbrdrb\\brdrs\\brdrw10\\trbrdrr\\brdrs\\brdrw10\\trbrdrh\\brdrs\\brdrw10\\trbrdrv\\brdrs\\brdrw10';
      for (const s of slots) {
        x += s.width;
        if (s.vmerge === 'restart') def += '\\clvmgf';
        else if (s.vmerge === 'continue') def += '\\clvmrg';
        const c = s.cell;
        if (c?.attrs.valign === 'center') def += '\\clvertalc';
        else if (c?.attrs.valign === 'bottom') def += '\\clvertalb';
        if (borders) def += '\\clbrdrt\\brdrs\\brdrw10\\clbrdrl\\brdrs\\brdrw10\\clbrdrb\\brdrs\\brdrw10\\clbrdrr\\brdrs\\brdrw10';
        if (c?.attrs.background) def += `\\clcbpat${this.color(String(c.attrs.background).replace('#', ''))}`;
        def += `\\clftsWidth3\\clwWidth${s.width}\\cellx${x}`;
      }
      if (depth === 1) out.push(def + '\n');
      for (const s of slots) {
        const endCell = depth > 1 ? '\\nestcell' : '\\cell';
        if (!s.cell) { out.push(`\\pard\\plain\\intbl${depth > 1 ? `\\itap${depth}` : ''}${endCell}\n`); continue; }
        const blocks: PMNode[] = [];
        s.cell.forEach((b) => blocks.push(b));
        if (!blocks.length || blocks[blocks.length - 1].type.name !== 'paragraph') blocks.push(schema.node('paragraph'));
        blocks.forEach((b, i) => {
          if (b.type.name === 'table') this.table(b, depth + 1, out);
          else out.push(this.paragraph(b, depth, i === blocks.length - 1 ? endCell : '\\par'));
        });
      }
      if (depth === 1) out.push(`\\pard\\plain\\intbl{${def}\\row}\n`);
      else out.push(`{\\*\\nesttableprops${def}\\nestrow}{\\nonesttables\\par}\n`);
    }
  }

  write(): Uint8Array {
    const wd = this.wd;
    const doc = insertBookmarkMarkers(wd.doc, wd.bookmarks);
    // pass 1: collect fonts/colors from the header tables while writing the body
    this.font(this.defaults.font);
    const lists = this.listTables();
    const styles = this.styleSheet();
    const sections: SectionProps[] = [];
    doc.forEach((b) => { if (b.type.name === 'paragraph' && b.attrs.sectPr) sections.push({ ...wd.section, ...b.attrs.sectPr }); });
    sections.push(wd.section);
    const body: string[] = [];
    body.push(this.sectCtl(sections[0]) + '\n');
    const hf = (kind: 'header' | 'footer', which: 'default' | 'first' | 'even', ctl: string) => {
      const d = (kind === 'header' ? wd.headers : wd.footers)[which];
      if (!d) return;
      const parts: string[] = [];
      this.blocks(d, 0, parts);
      body.push(`{\\${ctl}${parts.join('')}}\n`);
    };
    const even = wd.settings.evenAndOddHeaders;
    hf('header', 'default', even ? 'headerr' : 'header');
    hf('footer', 'default', even ? 'footerr' : 'footer');
    if (even) { hf('header', 'even', 'headerl'); hf('footer', 'even', 'footerl'); }
    hf('header', 'first', 'headerf');
    hf('footer', 'first', 'footerf');
    // a fresh counter for the body (header lists must not advance it)
    this.counter = new ListCounter(wd.numbering);
    this.blocks(doc, 0, body, { sections, secIdx: { i: 0 } });
    const info = this.info();
    const user = this.userProps();
    const vars = [...wd.variables].map(([k, v]) => `{\\*\\docvar {${rtfEscape(k)}}{${rtfEscape(v)}}}`).join('\n');
    const d = this.defaults;
    const defchp = `{\\*\\defchp${d.size ? `\\fs${Math.round(d.size * 2)}` : ''}}`;
    const dp = wd.styles.docDefaults.pPr;
    const defpap = `{\\*\\defpap\\ql\\sb${dp.spBefore || 0}\\sa${dp.spAfter || 0}${dp.line ? (dp.lineRule === 'exact' ? `\\sl-${dp.line}\\slmult0` : dp.lineRule === 'atLeast' ? `\\sl${dp.line}\\slmult0` : `\\sl${dp.line}\\slmult1`) : ''}}`;
    const fonttbl = `{\\fonttbl${this.fonts.map((f, i) => `{\\f${i}\\fnil\\fcharset${SYMBOL_FONTS.test(f) ? 2 : 0} ${rtfEscape(f)};}`).join('')}}`;
    const colortbl = `{\\colortbl;${this.colors.map((c) => `\\red${parseInt(c.slice(0, 2), 16)}\\green${parseInt(c.slice(2, 4), 16)}\\blue${parseInt(c.slice(4, 6), 16)};`).join('')}}`;
    const s = wd.section;
    const docFmt = `\\paperw${s.pageWidth}\\paperh${s.pageHeight}\\margl${s.marginLeft}\\margr${s.marginRight}\\margt${s.marginTop}\\margb${s.marginBottom}\\gutter${s.gutter || 0}${s.orientation === 'landscape' ? '\\landscape' : ''}\\deftab${wd.settings.defaultTabStop}${even ? '\\facingp' : ''}${wd.settings.trackRevisions ? '\\revisions' : ''}\\viewkind1\\uc1`;
    const header = `{\\rtf1\\ansi\\ansicpg1252\\deff0\\deflang1055\\uc1\n${fonttbl}\n${colortbl}\n${defchp}${defpap}\n${styles}\n${lists}\n${info}\n${user}\n${docFmt}\n${vars}\n`;
    const text = header + body.join('') + '}';
    const out = new Uint8Array(text.length);
    for (let i = 0; i < text.length; i++) out[i] = text.charCodeAt(i) & 0x7f;
    return out;
  }
}

export function writeRtf(wd: WordDocument): Uint8Array {
  return new RtfWriter(wd).write();
}
