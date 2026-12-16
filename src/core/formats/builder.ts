/**
 * Streaming document builder shared by the importers (RTF, HTML, ODT, DOC, PDF, text):
 * paragraphs of formatted runs, inline atoms, nested tables, bookmarks.
 */
import { Node as PMNode, Mark } from 'prosemirror-model';
import { schema, ParaAttrs, defaultParaAttrs } from '../model/schema';
import { RunProps } from '../model/styles';
import { runPropsToMarks } from './docx/reader';
import { dataUrl, sniffImageType, displayableImage } from '../util/bytes';

export interface RunFmt extends RunProps {
  cstyle?: string | null;
  link?: { href: string; anchor?: string | null } | null;
}

export function fmtMarks(f: RunFmt): readonly Mark[] {
  let m = runPropsToMarks(f, f.cstyle);
  if (f.link && (f.link.href || f.link.anchor)) m = schema.marks.link.create({ href: f.link.href || '', anchor: f.link.anchor ?? null }).addToSet(m);
  return m;
}

export interface CellAttrs {
  colspan?: number; rowspan?: number; widthTw?: number | null; background?: string | null; valign?: string | null;
  /** Word-style merges (RTF/DOC): resolved into colspan/rowspan when the table ends. */
  vmerge?: 'restart' | 'continue' | null; hmerge?: 'restart' | 'continue' | null;
}

interface Container { blocks: PMNode[]; cell?: CellAttrs }
interface RawCell { attrs: CellAttrs; content: PMNode[] }
interface TableCtx { attrs: any; rows: RawCell[][]; cells: RawCell[] | null; depth: number }

export class DocBuilder {
  private stack: Container[] = [{ blocks: [] }];
  private tables: TableCtx[] = [];
  private inl: PMNode[] = [];
  private pendingText = '';
  private pendingMarks: readonly Mark[] = Mark.none;

  private get top(): Container { return this.stack[this.stack.length - 1]; }

  /** Append text; \v → line break, \f → page break, \x0e → column break; \r and \n are ignored. */
  text(s: string, f: RunFmt | readonly Mark[] = {}) {
    if (!s) return;
    const marks: readonly Mark[] = Array.isArray(f) ? (f as readonly Mark[]) : fmtMarks(f as RunFmt);
    const parts = s.split(/([\x0b\x0c\x0e])/);
    for (const part of parts) {
      if (!part) continue;
      if (part === '\x0b') { this.inline(schema.nodes.hard_break.create(), marks); continue; }
      if (part === '\x0c' || part === '\x0e') { this.inline(schema.nodes.page_break.create({ kind: part === '\x0e' ? 'column' : 'page' }), marks); continue; }
      const clean = part.replace(/[\r\n\x00]/g, '');
      if (!clean) continue;
      if (this.pendingText && Mark.sameSet(marks, this.pendingMarks)) this.pendingText += clean;
      else { this.flushText(); this.pendingText = clean; this.pendingMarks = marks; }
    }
  }
  private flushText() {
    if (this.pendingText) { this.inl.push(schema.text(this.pendingText, this.pendingMarks)); this.pendingText = ''; }
  }
  inline(node: PMNode, marks?: readonly Mark[] | RunFmt) {
    this.flushText();
    if (marks && node.type.name !== 'bookmark') {
      const m: readonly Mark[] = Array.isArray(marks) ? (marks as readonly Mark[]) : fmtMarks(marks as RunFmt);
      node = node.mark(m.filter((x) => node.type.allowsMarkType(x.type)));
    }
    this.inl.push(node);
  }
  image(src: string, width: number | null, height: number | null, extra: Record<string, any> = {}, marks?: RunFmt) {
    this.inline(schema.nodes.image.create({ src, width, height, ...extra }), marks);
  }
  field(code: string, result: string, marks?: RunFmt) { this.inline(schema.nodes.field.create({ code, result }), marks); }
  bookmark(name: string, kind: 'start' | 'end') { this.inline(schema.nodes.bookmark.create({ name, kind })); }
  footnoteRef(id: string, kind: 'footnote' | 'endnote', marks?: RunFmt) { this.inline(schema.nodes.footnote_ref.create({ id, kind }), marks); }

  /** Remove trailing spaces at the end of the current paragraph (HTML whitespace collapsing). */
  trimTrailingSpace() {
    if (this.pendingText) { this.pendingText = this.pendingText.replace(/ +$/, ''); return; }
    const last = this.inl[this.inl.length - 1];
    if (last && last.isText) {
      const t = last.text!.replace(/ +$/, '');
      if (t !== last.text) { if (t) this.inl[this.inl.length - 1] = schema.text(t, last.marks); else this.inl.pop(); }
    }
  }

  /** True when the current paragraph has content. */
  get hasInline(): boolean { return this.inl.length > 0 || this.pendingText.length > 0; }

  endPara(attrs: Partial<ParaAttrs> = {}) {
    this.flushText();
    const a: any = { ...defaultParaAttrs };
    for (const [k, v] of Object.entries(attrs)) if (v !== undefined && k in a) a[k] = v;
    this.top.blocks.push(schema.node('paragraph', a, this.inl));
    this.inl = [];
  }
  /** Push a prebuilt block node. */
  block(node: PMNode) {
    if (this.hasInline) this.endPara();
    this.top.blocks.push(node);
  }

  get tableDepth(): number { return this.tables.length; }
  /** Inside a cell of the innermost open table? */
  get inCell(): boolean {
    const t = this.tables[this.tables.length - 1];
    return !!t && this.stack.length === t.depth + 1 && !!this.top.cell;
  }
  /** Is a row of the innermost table open? */
  get rowOpen(): boolean { const t = this.tables[this.tables.length - 1]; return !!t && !!t.cells; }

  startTable(attrs: any = {}) {
    if (this.hasInline) this.endPara();
    this.tables.push({ attrs, rows: [], cells: null, depth: this.stack.length });
  }
  startRow() {
    if (!this.tables.length) this.startTable();
    const t = this.tables[this.tables.length - 1];
    if (t.cells) this.endRow();
    t.cells = [];
  }
  startCell(attrs: CellAttrs = {}) {
    const t = this.tables[this.tables.length - 1];
    if (!t || !t.cells) this.startRow();
    else if (this.inCell) this.endCell();
    this.stack.push({ blocks: [], cell: attrs });
  }
  endCell() {
    // close tables opened inside this cell
    while (this.tables.length && this.tables[this.tables.length - 1].depth === this.stack.length && this.stack.length > 1) this.endTable();
    if (!this.inCell) return;
    if (this.hasInline || !this.top.blocks.length) this.endPara();
    const c = this.stack.pop()!;
    const t = this.tables[this.tables.length - 1];
    t.cells!.push({ attrs: c.cell!, content: normalizeCellBlocks(c.blocks) });
  }
  /** End the row; `cellAttrs` (by cell index) override attributes given when the cells started. */
  endRow(cellAttrs?: CellAttrs[]) {
    const t = this.tables[this.tables.length - 1];
    if (!t) return;
    if (this.inCell) this.endCell();
    if (t.cells && t.cells.length) {
      if (cellAttrs) t.cells.forEach((c, i) => { if (cellAttrs[i]) c.attrs = { ...c.attrs, ...cellAttrs[i] }; });
      t.rows.push(t.cells);
    }
    t.cells = null;
  }
  endTable() {
    const t = this.tables[this.tables.length - 1];
    if (!t) return;
    if (t.cells) this.endRow();
    this.tables.pop();
    const rows = resolveMerges(t.rows);
    if (rows.length) this.top.blocks.push(schema.nodes.table.create({ borders: true, ...t.attrs }, rows));
  }

  /** Set attributes on the last finished paragraph of the current container (e.g. a section break). */
  patchLastParagraph(attrs: Partial<ParaAttrs>): boolean {
    const b = this.top.blocks;
    for (let i = b.length - 1; i >= 0; i--) {
      if (b[i].type.name === 'paragraph') { b[i] = b[i].type.create({ ...b[i].attrs, ...attrs }, b[i].content, b[i].marks); return true; }
      break;
    }
    return false;
  }

  finish(): PMNode {
    while (this.tables.length) this.endTable();
    if (this.hasInline) this.endPara();
    const blocks = this.stack[0].blocks;
    if (!blocks.length || blocks[blocks.length - 1].type.name !== 'paragraph') blocks.push(schema.node('paragraph'));
    return schema.node('doc', null, blocks);
  }
}

/** Turn raw rows (with Word-style merge flags) into table_row nodes with colspan/rowspan. */
function resolveMerges(rows: RawCell[][]): PMNode[] {
  interface Out { attrs: CellAttrs; content: PMNode[]; colspan: number; rowspan: number; col: number }
  const outRows: Out[][] = [];
  const openByCol = new Map<number, Out>();
  for (const row of rows) {
    const out: Out[] = [];
    let col = 0;
    for (const c of row) {
      const a = c.attrs;
      const span = Math.max(1, a.colspan || 1);
      if (a.hmerge === 'continue' && out.length) {
        const prev = out[out.length - 1];
        prev.colspan += span;
        if (prev.attrs.widthTw && a.widthTw) prev.attrs = { ...prev.attrs, widthTw: prev.attrs.widthTw + a.widthTw };
        col += span;
        continue;
      }
      if (a.vmerge === 'continue' && openByCol.has(col)) {
        openByCol.get(col)!.rowspan += 1;
        col += span;
        continue;
      }
      const o: Out = { attrs: a, content: c.content, colspan: span, rowspan: Math.max(1, a.rowspan || 1), col };
      if (a.vmerge === 'restart') openByCol.set(col, o);
      else openByCol.delete(col);
      out.push(o);
      col += span;
    }
    if (out.length) outRows.push(out);
  }
  return outRows.map((r) => schema.nodes.table_row.create(null, r.map((o) => {
    const a = o.attrs;
    return schema.nodes.table_cell.create({
      colspan: o.colspan, rowspan: o.rowspan,
      colwidth: a.widthTw ? Array(o.colspan).fill(Math.max(1, Math.round(a.widthTw / 15 / o.colspan))) : null,
      background: a.background ?? null, valign: a.valign ?? null, widthTw: a.widthTw ?? null,
    }, o.content);
  })));
}

function normalizeCellBlocks(blocks: PMNode[]): PMNode[] {
  if (!blocks.length) return [schema.node('paragraph')];
  // a cell must end with a paragraph (its end-of-cell mark)
  if (blocks[blocks.length - 1].type.name !== 'paragraph') return [...blocks, schema.node('paragraph')];
  return blocks;
}

// ------------------------------------------------------------------ text encodings

const decoders = new Map<string, TextDecoder | null>();
export function decoder(label: string): TextDecoder | null {
  if (decoders.has(label)) return decoders.get(label)!;
  let d: TextDecoder | null = null;
  try { d = new TextDecoder(label); } catch { d = null; }
  decoders.set(label, d);
  return d;
}

/** Windows code page → WHATWG encoding label. */
export function codepageLabel(cp: number): string {
  switch (cp) {
    case 65001: return 'utf-8';
    case 1200: return 'utf-16le';
    case 1201: return 'utf-16be';
    case 10000: return 'macintosh';
    case 932: return 'shift_jis';
    case 936: return 'gbk';
    case 949: return 'euc-kr';
    case 950: return 'big5';
    case 874: return 'windows-874';
    case 28591: return 'iso-8859-1';
    case 28599: return 'iso-8859-9';
    case 20127: return 'us-ascii';
    case 437: case 850: case 852: case 857: case 866: return cp === 866 ? 'ibm866' : 'windows-1252';
    default: return cp >= 1250 && cp <= 1258 ? `windows-${cp}` : 'windows-1252';
  }
}

export function decodeBytes(bytes: Uint8Array, cp: number): string {
  const d = decoder(codepageLabel(cp)) || decoder('windows-1252')!;
  return d.decode(bytes);
}

const encoders = new Map<number, Map<string, number>>();
/** Encode text in a single-byte code page (unmappable characters become '?'), or UTF-8/16. */
export function encodeText(text: string, cp: number, bom = false): Uint8Array {
  if (cp === 65001) {
    const b = new TextEncoder().encode(text);
    if (!bom) return b;
    const out = new Uint8Array(b.length + 3); out.set([0xef, 0xbb, 0xbf]); out.set(b, 3); return out;
  }
  if (cp === 1200 || cp === 1201) {
    const out = new Uint8Array(text.length * 2 + (bom ? 2 : 0));
    let o = 0;
    if (bom) { out[0] = cp === 1200 ? 0xff : 0xfe; out[1] = cp === 1200 ? 0xfe : 0xff; o = 2; }
    for (let i = 0; i < text.length; i++) {
      const c = text.charCodeAt(i);
      if (cp === 1200) { out[o++] = c & 0xff; out[o++] = c >> 8; } else { out[o++] = c >> 8; out[o++] = c & 0xff; }
    }
    return out;
  }
  let table = encoders.get(cp);
  if (!table) {
    table = new Map();
    const d = decoder(codepageLabel(cp)) || decoder('windows-1252')!;
    for (let b = 0; b < 256; b++) { const ch = d.decode(new Uint8Array([b])); if (ch.length === 1 && ch !== '�') table.set(ch, b); }
    encoders.set(cp, table);
  }
  const out = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) out[i] = table.get(text[i]) ?? 0x3f;
  return out;
}

/** Can the text be written in a single-byte code page without loss? */
export function encodable(text: string, cp: number): boolean {
  encodeText('', cp);
  const t = encoders.get(cp);
  if (!t) return false;
  for (const ch of text) if (!t.has(ch)) return false;
  return true;
}

/** Decode a text file: BOM, UTF-16 heuristics, strict UTF-8, then a legacy code page. */
export function decodeTextFile(bytes: Uint8Array, fallbackCp = 1252): { text: string; cp: number } {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return { text: decoder('utf-8')!.decode(bytes.subarray(3)), cp: 65001 };
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return { text: decoder('utf-16le')!.decode(bytes.subarray(2)), cp: 1200 };
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return { text: decoder('utf-16be')!.decode(bytes.subarray(2)), cp: 1201 };
  // UTF-16 without BOM: many zero bytes in odd (LE) or even (BE) positions
  const n = Math.min(bytes.length, 4096);
  let zeroOdd = 0, zeroEven = 0;
  for (let i = 0; i < n; i++) if (bytes[i] === 0) { if (i & 1) zeroOdd++; else zeroEven++; }
  if (n > 8 && zeroOdd > n / 4 && zeroEven < n / 20) return { text: decoder('utf-16le')!.decode(bytes), cp: 1200 };
  if (n > 8 && zeroEven > n / 4 && zeroOdd < n / 20) return { text: decoder('utf-16be')!.decode(bytes), cp: 1201 };
  try {
    return { text: new TextDecoder('utf-8', { fatal: true }).decode(bytes), cp: 65001 };
  } catch { /* not UTF-8 */ }
  // Turkish letters in windows-1254 (Ğ İ Ş ğ ı ş) suggest that code page
  let tr = 0;
  for (let i = 0; i < Math.min(bytes.length, 65536); i++) { const b = bytes[i]; if (b === 0xd0 || b === 0xdd || b === 0xde || b === 0xf0 || b === 0xfd || b === 0xfe) tr++; }
  const cp = tr > 2 ? 1254 : fallbackCp;
  return { text: decodeBytes(bytes, cp), cp };
}

// ------------------------------------------------------------------ images

/** Image node attributes: browsers cannot show EMF/WMF/TIFF, so those become placeholders keeping the data. */
export function imageAttrs(b: Uint8Array, mime?: string | null): { src: string; contentType: string; placeholder: boolean } {
  const m = mime || sniffImageType(b) || 'application/octet-stream';
  return { src: dataUrl(b, m), contentType: m, placeholder: !displayableImage(m) };
}

export { schema, defaultParaAttrs };
export type { ParaAttrs };
