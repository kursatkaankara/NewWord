/**
 * Tables, rows, columns and cells.
 */
import { Node as PMNode } from 'prosemirror-model';
import { ComObject, defineMembers, ro, rw, method, dummy, Args } from '../vba/com';
import { toNumber, toStr, toBool, deobj, LOCALE, parseDateString } from '../vba/values';
import { schema, twipToPt, ptToTwip } from '../model/schema';
import { DocContext, Story, LivePos, TableInfo, ParaSeg } from './story';
import { replaceText } from './edit';
import { BordersObj, ShadingObj } from './format';
import { wdError } from './constants';
import { RangeObj, RangeBase, SpanSource } from './range';
import { StyleObj, findStyleArg } from './styleobj';
import { sectionAt } from './sections';
import { insertField } from './collections';

const num = (a: Args, i: number, def: number) => (a.has(i) ? toNumber(a.get(i)) : def);

type RowInfo = TableInfo['rows'][0];
type CellInfo = RowInfo['cells'][0];

function tableAt(st: Story, pos: number): TableInfo | undefined { return st.map.tables.find((t) => t.pos === pos); }
function locateRow(st: Story, pos: number): { t: TableInfo; r: RowInfo; ri: number } | null {
  for (const t of st.map.tables) for (let ri = 0; ri < t.rows.length; ri++) if (t.rows[ri].pos === pos) return { t, r: t.rows[ri], ri };
  return null;
}
function locateCell(st: Story, pos: number): { t: TableInfo; r: RowInfo; ri: number; c: CellInfo; ci: number } | null {
  for (const t of st.map.tables) for (let ri = 0; ri < t.rows.length; ri++) {
    const r = t.rows[ri];
    for (let ci = 0; ci < r.cells.length; ci++) if (r.cells[ci].pos === pos) return { t, r, ri, c: r.cells[ci], ci };
  }
  return null;
}

function emptyParaLike(cell: PMNode | null): PMNode {
  const first = cell?.firstChild;
  const attrs = first && first.isTextblock ? { ...first.attrs, sectPr: null, numId: null, ilvl: null } : null;
  return schema.node('paragraph', attrs);
}
function newCellLike(cell: PMNode): PMNode {
  return cell.type.create({ ...cell.attrs, colspan: 1, rowspan: 1, colwidth: cell.attrs.colwidth ? [cell.attrs.colwidth[0]] : null }, emptyParaLike(cell));
}
/** Is a cell empty (one empty paragraph)? */
function cellEmpty(cell: PMNode): boolean { return cell.childCount === 1 && cell.firstChild!.isTextblock && cell.firstChild!.content.size === 0; }

function textWidthTw(ctx: DocContext, w: number): number {
  const p = sectionAt(ctx, w).props;
  return Math.max(720, p.pageWidth - p.marginLeft - p.marginRight);
}

// ------------------------------------------------------------------ Table

export class TableObj extends ComObject {
  live: LivePos;
  constructor(public ctx: DocContext, public st: Story, pos: number) { super(); this.live = new LivePos(st, pos, pos, 1, 1); }
  get className() { return 'Table'; }
  pos(): number { this.live.sync(); return this.live.from; }
  info(): TableInfo { const t = tableAt(this.st, this.pos()); if (!t) throw wdError(5825); return t; }
  range(): RangeObj { const t = this.info(); return new RangeObj(this.ctx, this.st, t.w, t.end); }
  rowObjs(): RowObj[] { return this.info().rows.map((r) => new RowObj(this.ctx, this.st, r.pos)); }
  cell(r: number, c: number): CellObj {
    const t = this.info();
    const row = t.rows[r - 1];
    if (!row) throw wdError(5941);
    const cell = row.cells[c - 1];
    if (!cell) throw wdError(5941);
    return new CellObj(this.ctx, this.st, cell.pos);
  }
  uniform(): boolean {
    const t = this.info();
    const n = t.rows[0]?.cells.length ?? 0;
    let ok = true;
    t.node.forEach((row) => { if (row.childCount !== n) ok = false; row.forEach((c) => { if (c.attrs.colspan > 1 || c.attrs.rowspan > 1) ok = false; }); });
    return ok;
  }
  hasVMerge(): boolean { let v = false; this.info().node.forEach((row) => row.forEach((c) => { if (c.attrs.rowspan > 1) v = true; })); return v; }
  maxCols(): number { return Math.max(0, ...this.info().rows.map((r) => r.cells.length)); }
  remove() {
    const t = this.info();
    this.st.transact((tr) => {
      const $p = tr.doc.resolve(t.pos);
      if ($p.parent.childCount === 1 && $p.parent.type.name !== 'doc') tr.replaceWith(t.pos, t.pos + t.node.nodeSize, schema.node('paragraph'));
      else tr.delete(t.pos, t.pos + t.node.nodeSize);
    });
  }
  setCells(fn: (cell: PMNode) => any) {
    const t = this.info();
    this.st.transact((tr) => { t.node.descendants((n, p) => { if (n.type.name === 'table_cell' || n.type.name === 'table_header') { tr.setNodeMarkup(t.pos + 1 + p, undefined, { ...n.attrs, ...fn(n) }); return false; } return true; }); });
  }
  /** Convert to text; returns the Word span of the resulting paragraphs. */
  toText(sep: any): [number, number] {
    const t = this.info();
    const sepStr = sepOf(sep);
    const paras: PMNode[] = [];
    t.node.forEach((row) => {
      if (sepStr === null) {
        row.forEach((cell) => cell.forEach((p) => { if (p.isTextblock) paras.push(p.type.create({ ...p.attrs }, p.content)); }));
        return;
      }
      const parts: PMNode[] = [];
      let attrs: any = null;
      let firstCell = true;
      row.forEach((cell) => {
        if (!firstCell) parts.push(schema.text(sepStr));
        firstCell = false;
        let firstPara = true;
        cell.forEach((p) => {
          if (!p.isTextblock) return;
          if (!attrs) attrs = { ...p.attrs };
          if (!firstPara) parts.push(schema.text(' '));
          firstPara = false;
          p.forEach((x) => parts.push(x));
        });
      });
      paras.push(schema.node('paragraph', attrs, parts.filter((x) => !x.isText || x.text)));
    });
    const startW = t.w;
    this.st.transact((tr) => tr.replaceWith(t.pos, t.pos + t.node.nodeSize, paras));
    const m = this.st.map;
    const seg = m.segAt(startW);
    let end = seg.w;
    for (let i = 0, k = seg.index; i < paras.length && k < m.segs.length; i++, k++) end = m.segs[k].w + (m.segs[k] as ParaSeg).len + 1;
    return [startW, end];
  }
  sortRows(excludeHeader: boolean, field: number, type: number, desc: boolean) {
    const t = this.info();
    const rows: PMNode[] = [];
    t.node.forEach((r) => rows.push(r));
    const head = excludeHeader ? rows.slice(0, 1) : [];
    const body = excludeHeader ? rows.slice(1) : rows;
    const key = (r: PMNode) => { const c = r.childCount >= field ? r.child(field - 1) : null; return c ? c.textContent : ''; };
    const loc = LOCALE.tag.startsWith('tr') ? 'tr' : undefined;
    body.sort((a, b) => {
      let c: number;
      if (type === 1) c = (parseFloat(key(a).replace(',', '.')) || 0) - (parseFloat(key(b).replace(',', '.')) || 0);
      else if (type === 2) c = (parseDateString(key(a))?.v ?? 0) - (parseDateString(key(b))?.v ?? 0);
      else c = key(a).localeCompare(key(b), loc, { sensitivity: 'base', numeric: true });
      return desc ? -c : c;
    });
    this.st.transact((tr) => tr.replaceWith(t.pos + 1, t.pos + t.node.nodeSize - 1, [...head, ...body]));
  }
}

function sepOf(sep: any): string | null {
  sep = deobj(sep);
  if (typeof sep === 'string') return sep;
  switch (toNumber(sep ?? 1)) {
    case 0: return null;
    case 2: return ',';
    case 3: return LOCALE.decimal === ',' ? ';' : ',';
    default: return '\t';
  }
}

defineMembers(TableObj, {
  Range: ro(function (this: TableObj) { return this.range(); }),
  Rows: ro(function (this: TableObj) { return new RowsObj(this, null); }),
  Columns: ro(function (this: TableObj) { return new ColumnsObj(this, null); }),
  Cell: method(['Row', 'Column'], function (this: TableObj, a) { return this.cell(num(a, 0, 1), num(a, 1, 1)); }),
  Delete: method([], function (this: TableObj) { this.remove(); }),
  Select: method([], function (this: TableObj) { const t = this.info(); this.ctx.selectW(this.st, t.w, t.end); }),
  Style: rw(function (this: TableObj) {
    const id = this.info().node.attrs.styleId;
    const d = this.ctx.wd.styles.get(id);
    const owner = this.ctx.om?.styleOwner;
    return d && owner ? new StyleObj(owner, d) : d?.name ?? '';
  }, function (this: TableObj, v) {
    const d = findStyleArg(this.ctx.wd.styles, v);
    if (!d) throw wdError(5834);
    const t = this.info();
    this.st.transact((tr) => tr.setNodeMarkup(t.pos, undefined, { ...t.node.attrs, styleId: d.id }));
  }),
  Borders: ro(function (this: TableObj) {
    const t = this.info();
    return new BordersObj((on) => { const tt = this.info(); this.st.transact((tr) => tr.setNodeMarkup(tt.pos, undefined, { ...tt.node.attrs, borders: on })); }, !!t.node.attrs.borders);
  }),
  Shading: ro(function (this: TableObj) {
    return new ShadingObj(() => this.info().node.firstChild?.firstChild?.attrs.background ?? null, (hex) => this.setCells(() => ({ background: hex === 'auto' ? null : hex })));
  }),
  Uniform: ro(function (this: TableObj) { return this.uniform(); }),
  NestingLevel: ro(function (this: TableObj) { return this.info().depth; }),
  Tables: ro(function (this: TableObj) { return new TablesObj(this.ctx, this.st, this.range(), this.info().depth); }),
  ConvertToText: method(['Separator', 'NestedTables'], function (this: TableObj, a) {
    const [s, e] = this.toText(a.has(0) ? a.get(0) : 1);
    return new RangeObj(this.ctx, this.st, s, e);
  }),
  Split: method(['BeforeRow'], function (this: TableObj, a) {
    const t = this.info();
    let ri = 0;
    const br = a.get(0);
    if (br instanceof RowObj) ri = br.loc().ri; else ri = toNumber(deobj(br)) - 1;
    if (ri <= 0 || ri >= t.rows.length) throw wdError(5941);
    const rows: PMNode[] = [];
    t.node.forEach((r) => rows.push(r));
    const first = t.node.type.create(t.node.attrs, rows.slice(0, ri));
    const second = t.node.type.create(t.node.attrs, rows.slice(ri));
    const p = schema.node('paragraph');
    this.st.transact((tr) => tr.replaceWith(t.pos, t.pos + t.node.nodeSize, [first, p, second]));
    return new TableObj(this.ctx, this.st, t.pos + first.nodeSize + p.nodeSize);
  }),
  Sort: method(['ExcludeHeader', 'FieldNumber', 'SortFieldType', 'SortOrder'], function (this: TableObj, a) {
    this.sortRows(a.has(0) ? toBool(a.get(0)) : false, num(a, 1, 1), num(a, 2, 0), num(a, 3, 0) === 1);
  }),
  SortAscending: method([], function (this: TableObj) { this.sortRows(false, 1, 0, false); }),
  SortDescending: method([], function (this: TableObj) { this.sortRows(false, 1, 0, true); }),
  AutoFitBehavior: method(['Behavior'], function () {}),
  AutoFormat: method(['Format', 'ApplyBorders', 'ApplyShading', 'ApplyFont', 'ApplyColor', 'ApplyHeadingRows', 'ApplyLastRow', 'ApplyFirstColumn', 'ApplyLastColumn', 'AutoFit'], function () {}),
  UpdateAutoFormat: method([], function () {}),
  ApplyStyleHeadingRows: dummy(true), ApplyStyleLastRow: dummy(false), ApplyStyleFirstColumn: dummy(true), ApplyStyleLastColumn: dummy(false),
  ApplyStyleRowBands: dummy(true), ApplyStyleColumnBands: dummy(false), ApplyStyleDirectFormatting: method(['StyleName'], () => {}),
  AllowAutoFit: dummy(true), AllowPageBreaks: dummy(true), PreferredWidth: dummy(0), PreferredWidthType: dummy(1), Spacing: dummy(0),
  TopPadding: dummy(0), BottomPadding: dummy(0), LeftPadding: dummy(5.4), RightPadding: dummy(5.4), Title: dummy(''), Descr: dummy(''),
  ID: dummy(''), TableDirection: dummy(1), AutoFormatType: ro(() => 0),
  Application: ro(function (this: TableObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: TableObj) { return this.ctx.om; }),
});

// ------------------------------------------------------------------ Rows / Row

export class RowObj extends ComObject {
  live: LivePos;
  constructor(public ctx: DocContext, public st: Story, pos: number) { super(); this.live = new LivePos(st, pos, pos, 1, 1); }
  get className() { return 'Row'; }
  loc() { this.live.sync(); const l = locateRow(this.st, this.live.from); if (!l) throw wdError(5825); return l; }
  table(): TableObj { return new TableObj(this.ctx, this.st, this.loc().t.pos); }
  remove() {
    const { t, r } = this.loc();
    if (t.rows.length === 1) { this.table().remove(); return; }
    this.st.transact((tr) => tr.delete(r.pos, r.pos + r.node.nodeSize));
  }
  setCells(fn: (c: PMNode) => any) {
    const { r } = this.loc();
    this.st.transact((tr) => r.node.forEach((c, off) => tr.setNodeMarkup(r.pos + 1 + off, undefined, { ...c.attrs, ...fn(c) })));
  }
}
defineMembers(RowObj, {
  Range: ro(function (this: RowObj) { const { r } = this.loc(); return new RangeObj(this.ctx, this.st, r.w, r.end); }),
  Cells: ro(function (this: RowObj) { const { r } = this.loc(); return new CellsObj(this.ctx, this.st, () => this.loc().r.cells.map((c) => c.pos), this.table(), r.pos); }),
  Index: ro(function (this: RowObj) { return this.loc().ri + 1; }),
  IsFirst: ro(function (this: RowObj) { return this.loc().ri === 0; }),
  IsLast: ro(function (this: RowObj) { const l = this.loc(); return l.ri === l.t.rows.length - 1; }),
  Next: ro(function (this: RowObj) { const l = this.loc(); const n = l.t.rows[l.ri + 1]; return n ? new RowObj(this.ctx, this.st, n.pos) : null; }),
  Previous: ro(function (this: RowObj) { const l = this.loc(); const n = l.t.rows[l.ri - 1]; return n ? new RowObj(this.ctx, this.st, n.pos) : null; }),
  Delete: method([], function (this: RowObj) { this.remove(); }),
  Select: method([], function (this: RowObj) { const { r } = this.loc(); this.ctx.selectW(this.st, r.w, r.end); }),
  Shading: ro(function (this: RowObj) { return new ShadingObj(() => this.loc().r.node.firstChild?.attrs.background ?? null, (hex) => this.setCells(() => ({ background: hex === 'auto' ? null : hex }))); }),
  Borders: ro(() => new BordersObj()),
  ConvertToText: method(['Separator', 'NestedTables'], function (this: RowObj, a) {
    const t = this.table();
    const [s, e] = t.toText(a.has(0) ? a.get(0) : 1);
    return new RangeObj(this.ctx, this.st, s, e);
  }),
  NestingLevel: ro(function (this: RowObj) { return this.loc().t.depth; }),
  HeadingFormat: dummy(0), Height: dummy(0), HeightRule: dummy(0), AllowBreakAcrossPages: dummy(-1), Alignment: dummy(0), LeftIndent: dummy(0),
  SpaceBetweenColumns: dummy(5.4), ID: dummy(''),
  SetHeight: method(['RowHeight', 'HeightRule'], function () {}), SetLeftIndent: method(['LeftIndent', 'RulerStyle'], function () {}),
  Application: ro(function (this: RowObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: RowObj) { return this.table(); }),
});

export class RowsObj extends ComObject {
  constructor(public table: TableObj, public span: [number, number] | null) { super(); }
  get className() { return 'Rows'; }
  rows(): RowInfo[] { const t = this.table.info(); return this.span ? t.rows.slice(this.span[0], this.span[1]) : t.rows; }
  item(i: number): RowObj {
    if (this.table.hasVMerge()) throw wdError(5991);
    const r = this.rows()[i - 1];
    if (!r) throw wdError(5941);
    return new RowObj(this.table.ctx, this.table.st, r.pos);
  }
  $enum() { return this.rows().map((r) => new RowObj(this.table.ctx, this.table.st, r.pos)); }
}
defineMembers(RowsObj, {
  Count: ro(function (this: RowsObj) { return this.rows().length; }),
  Item: ro(function (this: RowsObj, a) { return this.item(toNumber(a.get(0))); }, ['Index']),
  First: ro(function (this: RowsObj) { return this.item(1); }),
  Last: ro(function (this: RowsObj) { return this.item(this.rows().length); }),
  Add: method(['BeforeRow'], function (this: RowsObj, a) {
    const tbl = this.table;
    const t = tbl.info();
    let ref: RowInfo, insertPos: number;
    const br = a.has(0) ? a.get(0) : null;
    if (br instanceof RowObj) { ref = br.loc().r; insertPos = ref.pos; }
    else { ref = t.rows[t.rows.length - 1]; insertPos = t.pos + t.node.nodeSize - 1; }
    const cells: PMNode[] = [];
    ref.node.forEach((c) => cells.push(c.type.create({ ...c.attrs, rowspan: 1 }, emptyParaLike(c))));
    const row = ref.node.type.create(ref.node.attrs, cells);
    tbl.st.transact((tr) => tr.insert(insertPos, row));
    return new RowObj(tbl.ctx, tbl.st, insertPos);
  }),
  Delete: method([], function (this: RowsObj) {
    const rows = this.rows();
    const t = this.table.info();
    if (rows.length >= t.rows.length) { this.table.remove(); return; }
    this.table.st.transact((tr) => { for (const r of [...rows].reverse()) tr.delete(r.pos, r.pos + r.node.nodeSize); });
  }),
  Select: method([], function (this: RowsObj) { const rows = this.rows(); this.table.ctx.selectW(this.table.st, rows[0].w, rows[rows.length - 1].end); }),
  ConvertToText: method(['Separator', 'NestedTables'], function (this: RowsObj, a) { const [s, e] = this.table.toText(a.has(0) ? a.get(0) : 1); return new RangeObj(this.table.ctx, this.table.st, s, e); }),
  Alignment: rw(function (this: RowsObj) { return ({ center: 1, right: 2 } as any)[this.table.info().node.attrs.align] ?? 0; }, function (this: RowsObj, v) {
    const t = this.table.info(); const align = ({ 0: null, 1: 'center', 2: 'right' } as any)[toNumber(v)] ?? null;
    this.table.st.transact((tr) => tr.setNodeMarkup(t.pos, undefined, { ...t.node.attrs, align }));
  }),
  LeftIndent: rw(function (this: RowsObj) { return twipToPt(this.table.info().node.attrs.indTw || 0); }, function (this: RowsObj, v) {
    const t = this.table.info();
    this.table.st.transact((tr) => tr.setNodeMarkup(t.pos, undefined, { ...t.node.attrs, indTw: ptToTwip(toNumber(v)) }));
  }),
  HeadingFormat: dummy(0), Height: dummy(0), HeightRule: dummy(0), AllowBreakAcrossPages: dummy(-1), SpaceBetweenColumns: dummy(5.4),
  WrapAroundText: dummy(0), AllowOverlap: dummy(0), Shading: ro(function (this: RowsObj) { return this.table.$invoke('get', 'Shading'); }), Borders: ro(() => new BordersObj()),
  DistributeHeight: method([], function () {}), SetHeight: method(['RowHeight', 'HeightRule'], function () {}), SetLeftIndent: method(['LeftIndent', 'RulerStyle'], function () {}),
  NestingLevel: ro(function (this: RowsObj) { return this.table.info().depth; }),
  Application: ro(function (this: RowsObj) { return this.table.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: RowsObj) { return this.table; }),
}, 'Item');

// ------------------------------------------------------------------ Columns / Column

export class ColumnObj extends ComObject {
  constructor(public table: TableObj, public index: number) { super(); }
  get className() { return 'Column'; }
  cells(): CellInfo[] { return this.table.info().rows.map((r) => r.cells[this.index - 1]).filter(Boolean) as CellInfo[]; }
  remove() {
    const t = this.table.info();
    if (t.rows.every((r) => r.cells.length <= 1)) { this.table.remove(); return; }
    this.table.st.transact((tr) => {
      for (const r of [...t.rows].reverse()) {
        const c = r.cells[this.index - 1];
        if (!c) continue;
        if (r.cells.length === 1) tr.delete(r.pos, r.pos + r.node.nodeSize);
        else tr.delete(c.pos, c.pos + c.node.nodeSize);
      }
    });
  }
}
defineMembers(ColumnObj, {
  Cells: ro(function (this: ColumnObj) { return new CellsObj(this.table.ctx, this.table.st, () => this.cells().map((c) => c.pos), this.table, null); }),
  Index: ro(function (this: ColumnObj) { return this.index; }),
  IsFirst: ro(function (this: ColumnObj) { return this.index === 1; }),
  IsLast: ro(function (this: ColumnObj) { return this.index === this.table.maxCols(); }),
  Next: ro(function (this: ColumnObj) { return this.index < this.table.maxCols() ? new ColumnObj(this.table, this.index + 1) : null; }),
  Previous: ro(function (this: ColumnObj) { return this.index > 1 ? new ColumnObj(this.table, this.index - 1) : null; }),
  Delete: method([], function (this: ColumnObj) { this.remove(); }),
  Select: method([], function (this: ColumnObj) { const c = this.cells(); if (c.length) this.table.ctx.selectW(this.table.st, c[0].w, c[c.length - 1].end); }),
  Width: rw(function (this: ColumnObj) { const c = this.cells()[0]; return c?.node.attrs.widthTw ? twipToPt(c.node.attrs.widthTw) : twipToPt(Math.round(textWidthTw(this.table.ctx, 0) / Math.max(1, this.table.maxCols()))); },
    function (this: ColumnObj, v) { const tw = ptToTwip(toNumber(v)); const cs = this.cells(); this.table.st.transact((tr) => { for (const c of cs) tr.setNodeMarkup(c.pos, undefined, { ...c.node.attrs, widthTw: tw }); }); }),
  SetWidth: method(['ColumnWidth', 'RulerStyle'], function (this: ColumnObj, a) { this.$invoke('let', 'Width', [], null, a.get(0)); }),
  Shading: ro(function (this: ColumnObj) {
    return new ShadingObj(() => this.cells()[0]?.node.attrs.background ?? null, (hex) => { const cs = this.cells(); this.table.st.transact((tr) => { for (const c of cs) tr.setNodeMarkup(c.pos, undefined, { ...c.node.attrs, background: hex === 'auto' ? null : hex }); }); });
  }),
  Borders: ro(() => new BordersObj()),
  AutoFit: method([], function () {}), PreferredWidth: dummy(0), PreferredWidthType: dummy(1),
  SortAscending: method([], function (this: ColumnObj) { this.table.sortRows(false, this.index, 0, false); }),
  SortDescending: method([], function (this: ColumnObj) { this.table.sortRows(false, this.index, 0, true); }),
  NestingLevel: ro(function (this: ColumnObj) { return this.table.info().depth; }),
  Application: ro(function (this: ColumnObj) { return this.table.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: ColumnObj) { return this.table; }),
});

export class ColumnsObj extends ComObject {
  constructor(public table: TableObj, public span: [number, number] | null) { super(); }
  get className() { return 'Columns'; }
  indices(): number[] { const n = this.table.maxCols(); const [a, b] = this.span ?? [0, n]; const out: number[] = []; for (let i = a; i < Math.min(b, n); i++) out.push(i + 1); return out; }
  item(i: number): ColumnObj {
    if (!this.table.uniform()) throw wdError(5992);
    const idx = this.indices()[i - 1];
    if (!idx) throw wdError(5941);
    return new ColumnObj(this.table, idx);
  }
  $enum() { return this.indices().map((i) => new ColumnObj(this.table, i)); }
}
defineMembers(ColumnsObj, {
  Count: ro(function (this: ColumnsObj) { return this.indices().length; }),
  Item: ro(function (this: ColumnsObj, a) { return this.item(toNumber(a.get(0))); }, ['Index']),
  First: ro(function (this: ColumnsObj) { return this.item(1); }),
  Last: ro(function (this: ColumnsObj) { return this.item(this.indices().length); }),
  Add: method(['BeforeColumn'], function (this: ColumnsObj, a) {
    const tbl = this.table;
    const t = tbl.info();
    const bc = a.has(0) ? a.get(0) : null;
    const before = bc instanceof ColumnObj ? bc.index - 1 : null;
    tbl.st.transact((tr) => {
      for (const r of [...t.rows].reverse()) {
        const ci = before === null ? r.cells.length : Math.min(before, r.cells.length);
        const ref = r.cells[Math.min(ci, r.cells.length - 1)];
        const pos = ci < r.cells.length ? r.cells[ci].pos : r.pos + r.node.nodeSize - 1;
        tr.insert(pos, newCellLike(ref.node));
      }
    });
    return new ColumnObj(tbl, before === null ? tbl.maxCols() : before + 1);
  }),
  Delete: method([], function (this: ColumnsObj) { for (const i of [...this.indices()].reverse()) new ColumnObj(this.table, i).remove(); }),
  Select: method([], function (this: ColumnsObj) { this.table.$invoke('call', 'Select'); }),
  Width: rw(function (this: ColumnsObj) { return new ColumnObj(this.table, 1).$invoke('get', 'Width'); }, function (this: ColumnsObj, v) { for (const i of this.indices()) new ColumnObj(this.table, i).$invoke('let', 'Width', [], null, v); }),
  SetWidth: method(['ColumnWidth', 'RulerStyle'], function (this: ColumnsObj, a) { for (const i of this.indices()) new ColumnObj(this.table, i).$invoke('let', 'Width', [], null, a.get(0)); }),
  AutoFit: method([], function () {}), DistributeWidth: method([], function () {}), PreferredWidth: dummy(0), PreferredWidthType: dummy(1),
  Shading: ro(function (this: ColumnsObj) { return this.table.$invoke('get', 'Shading'); }), Borders: ro(() => new BordersObj()),
  NestingLevel: ro(function (this: ColumnsObj) { return this.table.info().depth; }),
  Application: ro(function (this: ColumnsObj) { return this.table.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: ColumnsObj) { return this.table; }),
}, 'Item');

// ------------------------------------------------------------------ Cells / Cell

export class CellObj extends ComObject {
  live: LivePos;
  constructor(public ctx: DocContext, public st: Story, pos: number) { super(); this.live = new LivePos(st, pos, pos, 1, 1); }
  get className() { return 'Cell'; }
  loc() { this.live.sync(); const l = locateCell(this.st, this.live.from); if (!l) throw wdError(5825); return l; }
  table(): TableObj { return new TableObj(this.ctx, this.st, this.loc().t.pos); }
  setAttrs(a: any) { const { c } = this.loc(); this.st.transact((tr) => tr.setNodeMarkup(c.pos, undefined, { ...c.node.attrs, ...a })); }
  remove(shift: number) {
    const l = this.loc();
    if (shift === 2) { new RowObj(this.ctx, this.st, l.r.pos).remove(); return; }
    if (shift === 3) { new ColumnObj(this.table(), l.ci + 1).remove(); return; }
    if (l.r.cells.length === 1) { new RowObj(this.ctx, this.st, l.r.pos).remove(); return; }
    this.st.transact((tr) => tr.delete(l.c.pos, l.c.pos + l.c.node.nodeSize));
  }
  merge(other: CellObj) {
    const a = this.loc(), b = other.loc();
    if (a.t.pos !== b.t.pos) throw wdError(4198);
    const content: PMNode[] = [];
    const add = (cell: PMNode) => { if (!cellEmpty(cell) || !content.length) cell.forEach((n) => content.push(n)); };
    if (a.ri === b.ri) {
      const [c0, c1] = a.ci <= b.ci ? [a.ci, b.ci] : [b.ci, a.ci];
      const cells = a.r.cells.slice(c0, c1 + 1);
      let colspan = 0;
      const widths: number[] = [];
      let tw = 0;
      for (const c of cells) { add(c.node); colspan += c.node.attrs.colspan || 1; if (c.node.attrs.colwidth) widths.push(...c.node.attrs.colwidth); tw += c.node.attrs.widthTw || 0; }
      const first = cells[0].node;
      const merged = first.type.create({ ...first.attrs, colspan, colwidth: widths.length === colspan ? widths : null, widthTw: tw || null }, content);
      const from = cells[0].pos, to = cells[cells.length - 1].pos + cells[cells.length - 1].node.nodeSize;
      this.st.transact((tr) => tr.replaceWith(from, to, merged));
      this.live.set(from, from);
      return;
    }
    if (a.ci === b.ci) {
      const [r0, r1] = a.ri <= b.ri ? [a.ri, b.ri] : [b.ri, a.ri];
      const cells = a.t.rows.slice(r0, r1 + 1).map((r) => r.cells[a.ci]).filter(Boolean);
      for (const c of cells) add(c.node);
      const first = cells[0];
      this.st.transact((tr) => {
        for (const c of [...cells.slice(1)].reverse()) tr.delete(c.pos, c.pos + c.node.nodeSize);
        tr.replaceWith(first.pos, first.pos + first.node.nodeSize, first.node.type.create({ ...first.node.attrs, rowspan: cells.length }, content));
      });
      this.live.set(first.pos, first.pos);
      return;
    }
    throw wdError(4198);
  }
}
defineMembers(CellObj, {
  Range: ro(function (this: CellObj) { const { c } = this.loc(); return new RangeObj(this.ctx, this.st, c.w, c.end); }),
  RowIndex: ro(function (this: CellObj) { return this.loc().ri + 1; }),
  ColumnIndex: ro(function (this: CellObj) { return this.loc().ci + 1; }),
  Row: ro(function (this: CellObj) { return new RowObj(this.ctx, this.st, this.loc().r.pos); }),
  Column: ro(function (this: CellObj) { return new ColumnObj(this.table(), this.loc().ci + 1); }),
  Next: ro(function (this: CellObj) {
    const l = this.loc();
    const n = l.r.cells[l.ci + 1] ?? l.t.rows[l.ri + 1]?.cells[0];
    return n ? new CellObj(this.ctx, this.st, n.pos) : null;
  }),
  Previous: ro(function (this: CellObj) {
    const l = this.loc();
    const prevRow = l.t.rows[l.ri - 1];
    const n = l.r.cells[l.ci - 1] ?? (prevRow ? prevRow.cells[prevRow.cells.length - 1] : undefined);
    return n ? new CellObj(this.ctx, this.st, n.pos) : null;
  }),
  Delete: method(['ShiftCells'], function (this: CellObj, a) { this.remove(num(a, 0, 0)); }),
  Select: method([], function (this: CellObj) { const { c } = this.loc(); this.ctx.selectW(this.st, c.w, c.end); }),
  Merge: method(['MergeTo'], function (this: CellObj, a) { const o = a.get(0); if (!(o instanceof CellObj)) throw wdError(4120); this.merge(o); }),
  Split: method(['NumRows', 'NumColumns'], function (this: CellObj, a) {
    const n = Math.max(1, num(a, 1, num(a, 0, 1) > 1 && !a.has(1) ? 1 : 2));
    const { c } = this.loc();
    const cells: PMNode[] = [c.node.type.create({ ...c.node.attrs, colspan: 1, colwidth: null }, c.node.content)];
    for (let i = 1; i < n; i++) cells.push(newCellLike(c.node));
    this.st.transact((tr) => tr.replaceWith(c.pos, c.pos + c.node.nodeSize, cells));
  }),
  Width: rw(function (this: CellObj) {
    const { c, r } = this.loc();
    return c.node.attrs.widthTw ? twipToPt(c.node.attrs.widthTw) : twipToPt(Math.round(textWidthTw(this.ctx, c.w) / Math.max(1, r.cells.length)));
  }, function (this: CellObj, v) { this.setAttrs({ widthTw: ptToTwip(toNumber(v)) }); }),
  SetWidth: method(['ColumnWidth', 'RulerStyle'], function (this: CellObj, a) { this.setAttrs({ widthTw: ptToTwip(toNumber(a.get(0))) }); }),
  VerticalAlignment: rw(function (this: CellObj) { return ({ center: 1, bottom: 3 } as any)[this.loc().c.node.attrs.valign] ?? 0; },
    function (this: CellObj, v) { this.setAttrs({ valign: ({ 0: null, 1: 'center', 3: 'bottom' } as any)[toNumber(v)] ?? null }); }),
  Shading: ro(function (this: CellObj) { return new ShadingObj(() => this.loc().c.node.attrs.background ?? null, (hex) => this.setAttrs({ background: hex === 'auto' ? null : hex })); }),
  Borders: ro(() => new BordersObj()),
  Tables: ro(function (this: CellObj) { const { c, t } = this.loc(); return new TablesObj(this.ctx, this.st, new RangeObj(this.ctx, this.st, c.w, c.end), t.depth); }),
  NestingLevel: ro(function (this: CellObj) { return this.loc().t.depth; }),
  Formula: method(['Formula', 'NumFormat'], function (this: CellObj, a) {
    const { c } = this.loc();
    const f = a.has(0) ? toStr(a.get(0)) : '=SUM(ABOVE)';
    const fmt = a.has(1) ? ` \\# "${toStr(a.get(1))}"` : '';
    insertField(this.ctx, this.st, c.w, c.end - 1, (f.startsWith('=') ? f : '=' + f) + fmt, null);
  }),
  AutoSum: method([], function (this: CellObj) { this.$invoke('call', 'Formula', ['=SUM(ABOVE)']); }),
  Height: dummy(0), HeightRule: dummy(0), FitText: dummy(false), WordWrap: dummy(true), TopPadding: dummy(0), BottomPadding: dummy(0),
  LeftPadding: dummy(5.4), RightPadding: dummy(5.4), PreferredWidth: dummy(0), PreferredWidthType: dummy(1), ID: dummy(''),
  SetHeight: method(['RowHeight', 'HeightRule'], function () {}),
  Application: ro(function (this: CellObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: CellObj) { return this.table(); }),
});

export class CellsObj extends ComObject {
  constructor(public ctx: DocContext, public st: Story, public positions: () => number[], public table: TableObj | null, public rowPos: number | null) { super(); }
  get className() { return 'Cells'; }
  items(): CellObj[] { return this.positions().map((p) => new CellObj(this.ctx, this.st, p)); }
  $enum() { return this.items(); }
}
defineMembers(CellsObj, {
  Count: ro(function (this: CellsObj) { return this.positions().length; }),
  Item: ro(function (this: CellsObj, a) {
    const l = this.positions();
    const v = deobj(a.get(0));
    const i = toNumber(v);
    if (i < 1 || i > l.length) throw wdError(5941);
    return new CellObj(this.ctx, this.st, l[i - 1]);
  }, ['Index']),
  Add: method(['BeforeCell'], function (this: CellsObj, a) {
    if (this.rowPos === null) throw wdError(4198);
    const loc = locateRow(this.st, this.rowPos);
    if (!loc) throw wdError(5825);
    const bc = a.has(0) ? a.get(0) : null;
    const ref = loc.r.cells[loc.r.cells.length - 1];
    const pos = bc instanceof CellObj ? bc.loc().c.pos : loc.r.pos + loc.r.node.nodeSize - 1;
    this.st.transact((tr) => tr.insert(pos, newCellLike(ref.node)));
    return new CellObj(this.ctx, this.st, pos);
  }),
  Delete: method(['ShiftCells'], function (this: CellsObj, a) {
    const shift = num(a, 0, 0);
    for (const c of this.items().reverse()) { try { c.remove(shift); } catch { /* already gone */ } }
  }),
  Merge: method([], function (this: CellsObj) { const it = this.items(); if (it.length > 1) it[0].merge(it[it.length - 1]); }),
  Split: method(['NumRows', 'NumColumns', 'MergeBeforeSplit'], function () {}),
  Width: rw(function (this: CellsObj) { return this.items()[0]?.$invoke('get', 'Width') ?? 0; }, function (this: CellsObj, v) { for (const c of this.items()) c.$invoke('let', 'Width', [], null, v); }),
  SetWidth: method(['ColumnWidth', 'RulerStyle'], function (this: CellsObj, a) { for (const c of this.items()) c.$invoke('let', 'Width', [], null, a.get(0)); }),
  VerticalAlignment: rw(function (this: CellsObj) { return this.items()[0]?.$invoke('get', 'VerticalAlignment') ?? 0; }, function (this: CellsObj, v) { for (const c of this.items()) c.$invoke('let', 'VerticalAlignment', [], null, v); }),
  Shading: ro(function (this: CellsObj) {
    const items = this.items();
    return new ShadingObj(() => items[0]?.loc().c.node.attrs.background ?? null, (hex) => { for (const c of items) c.setAttrs({ background: hex === 'auto' ? null : hex }); });
  }),
  Borders: ro(() => new BordersObj()),
  Height: dummy(0), HeightRule: dummy(0), PreferredWidth: dummy(0), PreferredWidthType: dummy(1),
  DistributeWidth: method([], function () {}), DistributeHeight: method([], function () {}), AutoFit: method([], function () {}),
  SetHeight: method(['RowHeight', 'HeightRule'], function () {}),
  NestingLevel: ro(function (this: CellsObj) { return this.table?.info().depth ?? 0; }),
  Application: ro(function (this: CellsObj) { return this.ctx.om?.app?.appObj ?? null; }),
}, 'Item');

// ------------------------------------------------------------------ Tables

export class TablesObj extends ComObject {
  constructor(public ctx: DocContext, public st: Story, public src: SpanSource, public nestedIn = 0) { super(); }
  get className() { return 'Tables'; }
  list(): TableInfo[] {
    const [s, e] = this.src.span();
    const hit = this.st.map.tables.filter((t) => t.depth > this.nestedIn && t.w < Math.max(e, s + 1) && t.end > s);
    if (!hit.length) return [];
    const min = Math.min(...hit.map((t) => t.depth));
    return hit.filter((t) => t.depth === min);
  }
  $enum() { return this.list().map((t) => new TableObj(this.ctx, this.st, t.pos)); }
}
defineMembers(TablesObj, {
  Count: ro(function (this: TablesObj) { return this.list().length; }),
  Item: ro(function (this: TablesObj, a) {
    const l = this.list(); const i = toNumber(deobj(a.get(0)));
    if (i < 1 || i > l.length || Math.floor(i) !== i) throw wdError(5941);
    return new TableObj(this.ctx, this.st, l[i - 1].pos);
  }, ['Index']),
  Add: method(['Range', 'NumRows', 'NumColumns', 'DefaultTableBehavior', 'AutoFitBehavior'], function (this: TablesObj, a) {
    const r = a.get(0);
    if (!(r instanceof RangeBase)) throw wdError(4120);
    return addTable(r, Math.max(1, num(a, 1, 1)), Math.max(1, num(a, 2, 1)), num(a, 3, 0));
  }),
  NestingLevel: ro(function (this: TablesObj) { return this.nestedIn + 1; }),
  Application: ro(function (this: TablesObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: TablesObj) { return this.ctx.om; }),
}, 'Item');

/** Insert a rows × cols table at a range (Tables.Add). */
export function addTable(r: RangeBase, rows: number, cols: number, behavior: number, content?: (ri: number, ci: number, attrs: any) => PMNode): TableObj {
  const ctx = r.ctx;
  const story = r.story();
  let [s, e] = r.span();
  if (e > s) { [s] = replaceText(story, s, e, '', ctx.wd.styles); }
  const map = story.map;
  const pm = map.toPM(s, 'start');
  const tw = Math.round(textWidthTw(ctx, s) / cols);
  let tablePos = 0;
  const styleId = behavior === 1 ? (ctx.wd.styles.ensure('Table Grid')?.id ?? null) : null;
  story.transact((tr) => {
    const $p = tr.doc.resolve(pm);
    const para = $p.parent;
    const pattrs = { styleId: para.attrs.styleId ?? null };
    const rowNodes: PMNode[] = [];
    for (let i = 0; i < rows; i++) {
      const cells: PMNode[] = [];
      for (let j = 0; j < cols; j++) cells.push(schema.nodes.table_cell.create({ widthTw: tw }, content ? content(i, j, pattrs) : schema.node('paragraph', pattrs)));
      rowNodes.push(schema.nodes.table_row.create(null, cells));
    }
    const table = schema.nodes.table.create({ borders: true, styleId, widthTw: null }, rowNodes);
    let at: number;
    if ($p.parentOffset === 0) at = $p.before();
    else { tr.split(pm); at = pm + 1; }
    tr.insert(at, table);
    tablePos = at;
  });
  return new TableObj(ctx, story, tablePos);
}

/** Range.ConvertToTable. */
export function convertToTable(r: RangeBase, sep: any, numRows: number, numCols: number): TableObj {
  const ctx = r.ctx;
  const story = r.story();
  const m = story.map;
  const [s, e] = r.span();
  const i0 = m.segIndexAt(s), i1 = e > s ? m.segIndexAt(e - 1) : i0;
  const segs = m.segs.slice(i0, i1 + 1).filter((x) => x.kind === 'para' && !x.cell) as ParaSeg[];
  if (!segs.length) throw wdError(4198);
  const sepStr = sepOf(sep);
  let grid: { nodes: PMNode[]; attrs: any }[][] = [];
  if (sepStr === null) {
    const cols = Math.max(1, numCols || 1);
    let row: { nodes: PMNode[]; attrs: any }[] = [];
    for (const seg of segs) {
      const nodes: PMNode[] = []; seg.node.forEach((n) => nodes.push(n));
      row.push({ nodes, attrs: { ...seg.node.attrs, sectPr: null, numId: null, ilvl: null } });
      if (row.length === cols) { grid.push(row); row = []; }
    }
    if (row.length) grid.push(row);
  } else {
    for (const seg of segs) {
      const attrs = { ...seg.node.attrs, sectPr: null, numId: null, ilvl: null };
      const cells: { nodes: PMNode[]; attrs: any }[] = [{ nodes: [], attrs }];
      seg.node.forEach((n) => {
        if (!n.isText) { cells[cells.length - 1].nodes.push(n); return; }
        const parts = n.text!.split(sepStr);
        parts.forEach((p, k) => {
          if (k > 0) cells.push({ nodes: [], attrs });
          if (p) cells[cells.length - 1].nodes.push(schema.text(p, n.marks));
        });
      });
      grid.push(cells);
    }
  }
  const cols = Math.max(numCols || 0, ...grid.map((g) => g.length));
  if (numRows && numRows > grid.length) while (grid.length < numRows) grid.push([]);
  grid = grid.map((row) => { while (row.length < cols) row.push({ nodes: [], attrs: row[0]?.attrs ?? null }); return row; });
  const tw = Math.round(textWidthTw(ctx, s) / cols);
  const table = schema.nodes.table.create({ borders: true }, grid.map((row) => schema.nodes.table_row.create(null, row.map((c) => schema.nodes.table_cell.create({ widthTw: tw }, schema.node('paragraph', c.attrs, c.nodes))))));
  const from = segs[0].pos;
  const last = segs[segs.length - 1];
  const to = last.pos + last.node.nodeSize;
  const needsPara = last.mark === 'end';
  story.transact((tr) => tr.replaceWith(from, to, needsPara ? [table, schema.node('paragraph', { styleId: last.node.attrs.styleId })] : [table]));
  return new TableObj(ctx, story, from);
}

function rangeTable(r: RangeBase): { t: TableInfo; s: number; e: number } | null {
  const m = r.map;
  const [s, e] = r.span();
  const t = m.innermostTableAt(s);
  return t ? { t, s, e } : null;
}

export function cellsOfRange(r: RangeBase): CellsObj {
  const ctx = r.ctx, st = r.story();
  const src = r.dup();
  return new CellsObj(ctx, st, () => {
    const x = rangeTable(src);
    if (!x) return [];
    const out: number[] = [];
    for (const row of x.t.rows) for (const c of row.cells) if (c.w < Math.max(x.e, x.s + 1) && c.end > x.s) out.push(c.pos);
    return out;
  }, null, null);
}
export function rowsOfRange(r: RangeBase): RowsObj | any {
  const x = rangeTable(r);
  if (!x) return new (class extends ComObject { get className() { return 'Rows'; } $enum() { return []; } $invoke(mode: any, name: string, pos: any[] = [], named: any = null, value?: any) { if (name.toLowerCase() === 'count') return 0; throw wdError(5941); } })();
  const idx = x.t.rows.map((row, i) => (row.w < Math.max(x.e, x.s + 1) && row.end > x.s ? i : -1)).filter((i) => i >= 0);
  return new RowsObj(new TableObj(r.ctx, r.story(), x.t.pos), [idx[0], idx[idx.length - 1] + 1]);
}
export function columnsOfRange(r: RangeBase): ColumnsObj | any {
  const x = rangeTable(r);
  if (!x) return new (class extends ComObject { get className() { return 'Columns'; } $enum() { return []; } $invoke(mode: any, name: string) { if (name.toLowerCase() === 'count') return 0; throw wdError(5941); } })();
  let a = Infinity, b = -1;
  for (const row of x.t.rows) row.cells.forEach((c, i) => { if (c.w < Math.max(x.e, x.s + 1) && c.end > x.s) { a = Math.min(a, i); b = Math.max(b, i); } });
  return new ColumnsObj(new TableObj(r.ctx, r.story(), x.t.pos), [a, b + 1]);
}
