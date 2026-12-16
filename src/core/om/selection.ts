/**
 * The Selection object: a RangeBase whose span is the document window's selection.
 *
 * Differences from Range that macros depend on: an insertion point cannot be placed after the
 * final paragraph mark, typing methods collapse to the end of what they inserted, Move* methods
 * take an Extend argument (moving the active end), ExtendMode makes moves extend, and
 * formatting an insertion point affects the text typed next.
 */
import { Mark, MarkType } from 'prosemirror-model';
import { defineMembers, ro, rw, method, Args } from '../vba/com';
import { toNumber, toStr, toBool } from '../vba/values';
import { schema } from '../model/schema';
import { DocContext, Story, marksAt } from './story';
import { RangeBase, RangeObj, unitBounds, moveUnits, unitStartsOf, wdCharacter, wdWord, wdSentence, wdParagraph, wdLine, wdStory, wdScreen, wdWindow, wdSection, wdCell, wdRow, wdColumn, wdTable } from './range';
import { lineBoundsW, lineStartsW } from './layout';
import { replaceText } from './edit';
import { wdError } from './constants';
import * as coll from './collections';

const BOOL_KEYS = new Set(['bold', 'italic', 'strike', 'dstrike', 'caps', 'smallCaps', 'hidden']);

interface TypingState { story: Story; ver: number; pos: number; marks: readonly Mark[] }

const typingStates = new WeakMap<DocContext, TypingState>();

export class SelectionObj extends RangeBase {
  extendMode = false;
  private extendLevel = 0;
  constructor(ctx: DocContext) { super(ctx); }
  get className() { return 'Selection'; }
  get isSelection() { return true; }

  story(): Story { return this.ctx.selW().story; }
  span(): [number, number] { const s = this.ctx.selW(); return [s.s, s.e]; }
  get startIsActive(): boolean { return !this.ctx.selW().anchorIsStart; }

  /** An insertion point may not follow the final paragraph mark. */
  maxPos(): number { return Math.max(0, this.map.length - 1); }

  setSpan(s: number, e: number, story: Story = this.story(), startActive = this.startIsActive) {
    const len = story.map.length;
    s = Math.max(0, Math.min(Math.round(s), len));
    e = Math.max(s, Math.min(Math.round(e), len));
    if (s === e && s > len - 1) s = e = Math.max(0, len - 1);
    this.ctx.selectW(story, s, e, !startActive);
  }

  /** Move the active end to p (anchor stays); the ends swap when they cross. */
  private extendTo(p: number) {
    const [s, e] = this.span();
    const anchor = this.startIsActive ? e : s;
    p = Math.max(0, Math.min(p, this.map.length));
    if (p >= anchor) this.setSpan(anchor, p, this.story(), false);
    else this.setSpan(p, anchor, this.story(), true);
  }
  private activePos(): number { const [s, e] = this.span(); return this.startIsActive ? s : e; }

  // ---- typing formatting
  typingMarks(): readonly Mark[] | null {
    const st = typingStates.get(this.ctx);
    const story = this.story();
    const [s] = this.span();
    if (st && st.story === story && st.ver === story.version && st.pos === s) return st.marks;
    if (story === this.ctx.main && this.ctx.state.storedMarks) return this.ctx.state.storedMarks;
    return null;
  }
  setStoredMark(key: string, value: any): boolean {
    const story = this.story();
    const [s, e] = this.span();
    if (s !== e) return false;
    const pm = story.map.toPM(s);
    let marks: readonly Mark[] = this.typingMarks() ?? marksAt(story.doc, pm);
    const type = schema.marks[key] as MarkType | undefined;
    if (!type) return false;
    marks = type.removeFromSet(marks);
    if (value !== null && value !== undefined) {
      const $p = story.doc.resolve(pm);
      const styleRun: any = this.styles.resolveRun($p.parent.attrs?.styleId ?? null);
      if (BOOL_KEYS.has(key)) {
        if (value) marks = type.create({ val: true }).addToSet(marks);
        else if (styleRun[key]) marks = type.create({ val: false }).addToSet(marks);
      } else if (!(key === 'highlight' && value === 'none')) {
        marks = type.create(key === 'cstyle' ? { val: value } : { val: value }).addToSet(marks);
      }
    }
    typingStates.set(this.ctx, { story, ver: story.version, pos: s, marks });
    if (story === this.ctx.main) {
      const tr = this.ctx.state.tr.setStoredMarks(marks);
      this.ctx.dispatch(tr);
      typingStates.set(this.ctx, { story, ver: story.version, pos: s, marks });
    }
    return true;
  }

  // ---- typing
  typeText(text: string) {
    this.checkWritable();
    const app = this.app;
    const [s, e] = this.span();
    if (s !== e && app && app.options && app.options.replaceSelection === false) this.setSpan(s, s);
    this.setText(text);
    const [, ne] = this.span();
    this.setSpan(ne, ne);
  }
  typeBackspace() {
    this.checkWritable();
    const [s, e] = this.span();
    const story = this.story();
    if (s !== e) { this.deleteUnits(wdCharacter, 1); return; }
    if (s === 0) return;
    const map = story.map;
    const seg = map.segAt(s);
    if (seg.kind === 'para' && seg.w === s) {
      // at the start of a paragraph: Backspace first removes a list number
      const nodeAttrs = seg.node.attrs;
      const num = coll.effectiveNum(this.ctx.wd, seg.node);
      if (num.numId && num.numId !== '0') {
        story.transact((tr) => tr.setNodeMarkup(seg.pos, undefined, { ...nodeAttrs, numId: '0', ilvl: null }));
        return;
      }
      const prev = map.segs[seg.index - 1];
      // the previous character is a cell or row mark: nothing happens
      if (!prev || prev.kind === 'row' || (prev.kind === 'para' && prev.mark === 'cell')) return;
      if (seg.table && (!prev.kind || (prev as any).table?.pos !== seg.table.pos)) return;
    }
    const [ns] = replaceText(story, s - 1, s, '', this.styles);
    this.setSpan(ns, ns);
  }
  deleteKey(unit: number, count: number): number {
    const [s, e] = this.span();
    if (s === e && count > 0) {
      const map = this.map;
      const flat = map.flat;
      // the next character is a cell mark or the final mark: nothing happens
      if (s >= map.length - 1 || flat[s] === '\x07') return 0;
    }
    return this.deleteUnits(unit, count);
  }

  collapse(dir: number) {
    const [s, e] = this.span();
    const p = dir === 0 ? Math.min(e, this.maxPos()) : s;
    this.setSpan(p, p);
  }

  // ---- keyboard-style movement
  private moving(extend: any): boolean { return this.extendMode || toNumber(extend ?? 0) === 1; }

  homeKey(unit: number, extend: boolean): number {
    const story = this.story();
    const p = this.activePos();
    let t = 0;
    const map = story.map;
    switch (unit) {
      case wdStory: t = 0; break;
      case wdLine: t = lineBoundsW(this.ctx, story, Math.min(p, this.maxPos()))[0]; break;
      case wdRow: case wdColumn: {
        const tb = map.innermostTableAt(p);
        if (!tb) return 0;
        const ri = tb.rows.findIndex((r) => p >= r.w && p < r.end);
        if (ri < 0) return 0;
        if (unit === wdRow) t = tb.rows[ri].w;
        else {
          const ci = Math.max(0, tb.rows[ri].cells.findIndex((c) => p >= c.w && p < c.end));
          t = (tb.rows[0].cells[ci] ?? tb.rows[0].cells[0]).w;
        }
        break;
      }
      default: t = unitBounds(this.ctx, story, unit, p)[0];
    }
    const [s, e] = this.span();
    if (extend) this.extendTo(t); else this.setSpan(t, t);
    return extend ? t - p : t - s + (s !== e ? 0 : 0);
  }
  endKey(unit: number, extend: boolean): number {
    const story = this.story();
    const p = this.activePos();
    const map = story.map;
    let t = 0;
    switch (unit) {
      case wdStory: t = extend ? map.length : this.maxPos(); break;
      case wdLine: {
        const [, b] = lineBoundsW(this.ctx, story, Math.min(p, this.maxPos()));
        t = b;
        if (extend) {
          // extending to the end of the last line of a paragraph includes its mark
          const seg = map.segAt(Math.min(p, this.maxPos()));
          if (b >= seg.w + seg.len) t = seg.w + seg.len + 1;
        }
        break;
      }
      case wdRow: case wdColumn: {
        const tb = map.innermostTableAt(p);
        if (!tb) return 0;
        const ri = tb.rows.findIndex((r) => p >= r.w && p < r.end);
        if (ri < 0) return 0;
        if (unit === wdRow) { const cells = tb.rows[ri].cells; t = cells[cells.length - 1].end - 1; }
        else {
          const ci = Math.max(0, tb.rows[ri].cells.findIndex((c) => p >= c.w && p < c.end));
          const last = tb.rows[tb.rows.length - 1];
          t = (last.cells[ci] ?? last.cells[last.cells.length - 1]).end - 1;
        }
        break;
      }
      default: t = unitBounds(this.ctx, story, unit, Math.max(0, p - (p > 0 && this.span()[0] !== this.span()[1] ? 1 : 0)))[1];
    }
    const [, e] = this.span();
    if (extend) this.extendTo(t);
    else { t = Math.min(t, this.maxPos()); this.setSpan(t, t); }
    return extend ? t - p : t - e;
  }

  /** MoveLeft / MoveRight. */
  moveH(dir: 1 | -1, unit: number, count: number, extend: boolean): number {
    if (count < 0) { dir = (-dir) as 1 | -1; count = -count; }
    if (!count) return 0;
    const story = this.story();
    const [s, e] = this.span();
    if (unit === wdCell) return this.moveCell(dir, count, extend);
    if (extend) {
      const p = this.activePos();
      const [np, m] = moveUnits(this.ctx, story, unit, p, dir * count, story.map.length);
      this.extendTo(np);
      return Math.abs(m);
    }
    let moved = 0;
    let p = dir > 0 ? e : s;
    if (s !== e) { moved = 1; count--; }
    if (count > 0) {
      const [np, m] = moveUnits(this.ctx, story, unit, p, dir * count, this.maxPos());
      p = np; moved += Math.abs(m);
    }
    p = Math.min(p, this.maxPos());
    this.setSpan(p, p);
    return moved;
  }

  private moveCell(dir: 1 | -1, count: number, extend: boolean): number {
    const map = this.map;
    const p = this.activePos();
    const tb = map.innermostTableAt(p);
    if (!tb) return 0;
    const cells = tb.rows.flatMap((r) => r.cells);
    let i = cells.findIndex((c) => p >= c.w && p < c.end);
    if (i < 0) i = 0;
    let moved = 0;
    for (let k = 0; k < count; k++) {
      const ni = i + dir;
      if (ni < 0 || ni >= cells.length) break;
      i = ni; moved++;
    }
    const c = cells[i];
    if (extend) this.extendTo(dir > 0 ? c.end : c.w);
    else this.setSpan(c.w, c.end - 1);
    return moved;
  }

  /** MoveUp / MoveDown. */
  moveV(dir: 1 | -1, unit: number, count: number, extend: boolean): number {
    if (count < 0) { dir = (-dir) as 1 | -1; count = -count; }
    if (!count) return 0;
    const story = this.story();
    const ctx = this.ctx;
    const [s, e] = this.span();
    let p = extend ? this.activePos() : dir > 0 ? e : s;
    let moved = 0;
    if (unit === wdParagraph) {
      const starts = story.map.segs.map((x) => x.w);
      for (let k = 0; k < count; k++) {
        let t: number | undefined;
        if (dir > 0) t = starts.find((x) => x > p);
        else { const cur = [...starts].reverse().find((x) => x <= p) ?? 0; t = cur < p ? cur : [...starts].reverse().find((x) => x < p); }
        if (t === undefined) { if (dir > 0 && p < story.map.length) { t = extend ? story.map.length : this.maxPos(); if (t === p) break; } else break; }
        p = t; moved++;
      }
    } else {
      const lines = unit === wdScreen || unit === wdWindow ? count * 40 : count;
      const starts = lineStartsW(ctx, story);
      const q = Math.min(p, this.maxPos());
      let li = 0;
      for (let i = 0; i < starts.length; i++) if (starts[i] <= q) li = i;
      const col = q - starts[li];
      let tl = li;
      for (let k = 0; k < lines; k++) {
        const n = tl + dir;
        if (n < 0 || n >= starts.length) break;
        tl = n; moved++;
      }
      if (unit === wdScreen || unit === wdWindow) moved = moved ? Math.ceil(moved / 40) : 0;
      if (tl === li) {
        // already on the first/last line: Word moves to the start/end of that line
        const [a, b] = lineBoundsW(ctx, story, q);
        p = dir > 0 ? (extend ? Math.max(b, p) : b) : a;
        if (dir > 0 && extend && tl === starts.length - 1) p = story.map.length;
      } else {
        const [a, b] = lineBoundsW(ctx, story, starts[tl]);
        p = Math.min(a + col, b);
      }
    }
    if (extend) this.extendTo(p);
    else { p = Math.min(p, this.maxPos()); this.setSpan(p, p); }
    return moved;
  }

  // ---- extend mode (F8)
  extend(ch: string | null) {
    const [s, e] = this.span();
    const story = this.story();
    if (ch) {
      const flat = this.map.flat;
      const i = flat.indexOf(ch, e);
      if (i >= 0) this.setSpan(s, i + 1, story, false);
      this.extendMode = true;
      return;
    }
    if (!this.extendMode) { this.extendMode = true; this.extendLevel = 0; return; }
    const units = [wdWord, wdSentence, wdParagraph, wdSection, wdStory];
    const unit = units[Math.min(this.extendLevel, units.length - 1)];
    this.extendLevel++;
    const [a] = unitBounds(this.ctx, story, unit, s);
    const [, b] = unitBounds(this.ctx, story, unit, e > s ? e - 1 : s);
    this.setSpan(a, Math.max(b, e), story, false);
  }
  shrink() {
    const [s, e] = this.span();
    if (s === e) return;
    const story = this.story();
    const units = [wdCharacter, wdWord, wdSentence, wdParagraph, wdSection];
    this.extendLevel = Math.max(0, this.extendLevel - 1);
    const unit = units[Math.min(this.extendLevel, units.length - 1)];
    if (unit === wdCharacter) { this.setSpan(s, s); return; }
    const [a, b] = unitBounds(this.ctx, story, unit, s);
    if (a === s && b >= e) this.setSpan(s, s); else this.setSpan(a, Math.min(b, e));
  }

  selectTablePart(kind: 'row' | 'column' | 'cell' | 'table') {
    const [s, e] = this.span();
    const map = this.map;
    const tb = map.innermostTableAt(s);
    if (!tb) throw wdError(4605, 'This method or property is not available because some or all of the object does not refer to a table.');
    if (kind === 'table') { this.setSpan(tb.w, tb.end); return; }
    const r0 = tb.rows.findIndex((r) => s >= r.w && s < r.end);
    const r1 = tb.rows.findIndex((r) => Math.max(s, e - 1) >= r.w && Math.max(s, e - 1) < r.end);
    if (r0 < 0) return;
    if (kind === 'row') { this.setSpan(tb.rows[r0].w, tb.rows[Math.max(r0, r1)].end); return; }
    const ci = Math.max(0, tb.rows[r0].cells.findIndex((c) => s >= c.w && s < c.end));
    if (kind === 'cell') { const c = tb.rows[r0].cells[ci]; this.setSpan(c.w, c.end); return; }
    const first = tb.rows[0].cells[ci] ?? tb.rows[0].cells[0];
    const lastRow = tb.rows[tb.rows.length - 1];
    const last = lastRow.cells[ci] ?? lastRow.cells[lastRow.cells.length - 1];
    this.setSpan(first.w, last.end);
  }

  /** SelectCurrentAlignment / Indent / Spacing / Tabs: extend over paragraphs with the same value. */
  selectCurrentPara(keys: string[]) {
    const [s] = this.span();
    const map = this.map;
    const segs = map.segs.filter((x) => x.kind === 'para') as any[];
    let i = segs.findIndex((x) => s >= x.w && s <= x.w + x.len);
    if (i < 0) return;
    const sig = (x: any) => keys.map((k) => JSON.stringify(x.node.attrs[k] ?? null)).join('|');
    const ref = sig(segs[i]);
    let a = i, b = i;
    while (a > 0 && sig(segs[a - 1]) === ref) a--;
    while (b < segs.length - 1 && sig(segs[b + 1]) === ref) b++;
    this.setSpan(segs[a].w, segs[b].w + segs[b].len + 1);
  }
  selectCurrentFont() {
    const [s] = this.span();
    const starts = unitStartsOf(this.ctx, this.story(), 13)!;
    let a = 0, b = this.map.length;
    for (const x of starts) { if (x <= s) a = x; else { b = x; break; } }
    this.setSpan(a, b);
  }

  clearFormatting(char: boolean, para: boolean) {
    const [s, e] = this.span();
    const story = this.story();
    const map = this.map;
    if (char) {
      if (s === e) {
        typingStates.delete(this.ctx);
        if (story === this.ctx.main) this.ctx.dispatch(this.ctx.state.tr.setStoredMarks([]));
      } else {
        const from = map.toPM(s), to = map.toPM(e, 'end');
        story.transact((tr) => {
          for (const k of ['bold', 'italic', 'underline', 'strike', 'dstrike', 'vertAlign', 'font', 'size', 'color', 'highlight', 'shade', 'caps', 'smallCaps', 'hidden', 'spacing', 'cstyle']) tr.removeMark(from, to, schema.marks[k]);
        });
      }
    }
    if (para) {
      const normal = this.styles.defaultParagraphStyleId();
      const def = this.styles.get(normal);
      if (def) this.setStyle(def.name);
      const pt = this.paraTarget();
      pt.setPara({ align: null, indLeft: null, indRight: null, indFirst: null, spBefore: null, spAfter: null, line: null, lineRule: null } as any);
    }
  }

  selectRange(r: RangeBase) {
    const [s, e] = r.span();
    this.setSpan(s, e, r.story(), false);
  }
}

const num = (a: Args, i: number, def: number) => (a.has(i) ? toNumber(a.get(i)) : def);
const str = (a: Args, i: number, def = '') => (a.has(i) ? toStr(a.get(i)) : def);

defineMembers(SelectionObj, {
  Type: ro(function (this: SelectionObj) {
    const [s, e] = this.span();
    if (s === e) return 1;
    if (e === s + 1 && this.map.flat[s] === '\x01') return 7;
    const tb = this.map.innermostTableAt(s);
    if (tb && e > s) {
      const r = tb.rows.find((x) => s >= x.w && s < x.end);
      if (r && s === r.w && e >= r.end && e <= tb.end) return 5;
    }
    return 2;
  }),
  Active: ro(() => true),
  Flags: rw(function (this: SelectionObj) { return (this.startIsActive ? 0 : 1) | 2; }, function () {}),
  StartIsActive: rw(function (this: SelectionObj) { return this.startIsActive; }, function (this: SelectionObj, v) {
    const [s, e] = this.span();
    this.setSpan(s, e, this.story(), toBool(v));
  }),
  ExtendMode: rw(function (this: SelectionObj) { return this.extendMode; }, function (this: SelectionObj, v) { this.extendMode = toBool(v); }),
  ColumnSelectMode: rw(() => false, function () {}),
  IPAtEndOfLine: ro(() => false),
  IsEndOfRowMark: ro(function (this: SelectionObj) { return this.information(31); }),
  Range: ro(function (this: SelectionObj) { return this.dup(); }),
  TypeText: method(['Text'], function (this: SelectionObj, a) { this.typeText(str(a, 0)); }),
  TypeParagraph: method([], function (this: SelectionObj) { this.typeText('\r'); }),
  InsertParagraph: method([], function (this: SelectionObj) { this.setText('\r'); }),
  TypeBackspace: method([], function (this: SelectionObj) { this.typeBackspace(); }),
  Delete: method(['Unit', 'Count'], function (this: SelectionObj, a) { return this.deleteKey(num(a, 0, wdCharacter), num(a, 1, 1)); }),
  Collapse: method(['Direction'], function (this: SelectionObj, a) { this.collapse(num(a, 0, 1)); }),
  HomeKey: method(['Unit', 'Extend'], function (this: SelectionObj, a) { return this.homeKey(num(a, 0, wdLine), this.extendMode || num(a, 1, 0) === 1); }),
  EndKey: method(['Unit', 'Extend'], function (this: SelectionObj, a) { return this.endKey(num(a, 0, wdLine), this.extendMode || num(a, 1, 0) === 1); }),
  MoveLeft: method(['Unit', 'Count', 'Extend'], function (this: SelectionObj, a) { return this.moveH(-1, num(a, 0, wdCharacter), num(a, 1, 1), this.extendMode || num(a, 2, 0) === 1); }),
  MoveRight: method(['Unit', 'Count', 'Extend'], function (this: SelectionObj, a) { return this.moveH(1, num(a, 0, wdCharacter), num(a, 1, 1), this.extendMode || num(a, 2, 0) === 1); }),
  MoveUp: method(['Unit', 'Count', 'Extend'], function (this: SelectionObj, a) { return this.moveV(-1, num(a, 0, wdLine), num(a, 1, 1), this.extendMode || num(a, 2, 0) === 1); }),
  MoveDown: method(['Unit', 'Count', 'Extend'], function (this: SelectionObj, a) { return this.moveV(1, num(a, 0, wdLine), num(a, 1, 1), this.extendMode || num(a, 2, 0) === 1); }),
  Extend: method(['Character'], function (this: SelectionObj, a) { this.extend(a.has(0) ? str(a, 0) : null); }),
  Shrink: method([], function (this: SelectionObj) { this.shrink(); }),
  EscapeKey: method([], function (this: SelectionObj) { this.extendMode = false; }),
  SelectRow: method([], function (this: SelectionObj) { this.selectTablePart('row'); }),
  SelectColumn: method([], function (this: SelectionObj) { this.selectTablePart('column'); }),
  SelectCell: method([], function (this: SelectionObj) { this.selectTablePart('cell'); }),
  SelectCurrentAlignment: method([], function (this: SelectionObj) { this.selectCurrentPara(['align']); }),
  SelectCurrentIndent: method([], function (this: SelectionObj) { this.selectCurrentPara(['indLeft', 'indRight', 'indFirst']); }),
  SelectCurrentSpacing: method([], function (this: SelectionObj) { this.selectCurrentPara(['spBefore', 'spAfter', 'line', 'lineRule']); }),
  SelectCurrentTabs: method([], function (this: SelectionObj) { this.selectCurrentPara(['tabs']); }),
  SelectCurrentFont: method([], function (this: SelectionObj) { this.selectCurrentFont(); }),
  SelectCurrentColor: method([], function (this: SelectionObj) { this.selectCurrentFont(); }),
  ClearFormatting: method([], function (this: SelectionObj) { this.clearFormatting(true, true); }),
  ClearCharacterDirectFormatting: method([], function (this: SelectionObj) { this.clearFormatting(true, false); }),
  ClearCharacterAllFormatting: method([], function (this: SelectionObj) { this.clearFormatting(true, false); }),
  ClearCharacterStyle: method([], function (this: SelectionObj) { this.clearFormatting(true, false); }),
  ClearParagraphDirectFormatting: method([], function (this: SelectionObj) { this.paraTarget().setPara({ align: null, indLeft: null, indRight: null, indFirst: null, spBefore: null, spAfter: null, line: null, lineRule: null } as any); }),
  ClearParagraphAllFormatting: method([], function (this: SelectionObj) { this.clearFormatting(false, true); }),
  ClearParagraphStyle: method([], function (this: SelectionObj) { this.clearFormatting(false, true); }),
  BoldRun: method([], function (this: SelectionObj) { const f = this.fontTarget(); f.setRun('bold', !(f.getRun('bold') === true)); }),
  ItalicRun: method([], function (this: SelectionObj) { const f = this.fontTarget(); f.setRun('italic', !(f.getRun('italic') === true)); }),
  GoTo: method(['What', 'Which', 'Count', 'Name'], function (this: SelectionObj, a) {
    const r = this.goTo(num(a, 0, 1), num(a, 1, 1), num(a, 2, 1), str(a, 3));
    const what = num(a, 0, 1);
    if (what === -1) this.selectRange(r);
    else { const [s] = r.span(); this.setSpan(s, s, r.story()); }
    return r;
  }),
  GoToNext: method(['What'], function (this: SelectionObj, a) { const r = this.goTo(num(a, 0, 1), 2, 1, ''); const [s] = r.span(); this.setSpan(s, s, r.story()); return r; }),
  GoToPrevious: method(['What'], function (this: SelectionObj, a) { const r = this.goTo(num(a, 0, 1), 3, 1, ''); const [s] = r.span(); this.setSpan(s, s, r.story()); return r; }),
  NextField: method([], function (this: SelectionObj) {
    const [s, e] = this.span();
    const p = Math.max(e, s + (s === e ? 0 : 1));
    for (const f of new coll.FieldsObj(this.ctx, this.story(), null).items()) if (f.w() >= p) { f.$invoke('call', 'Select'); return f; }
    return null;
  }),
  PreviousField: method([], function (this: SelectionObj) {
    const [s] = this.span();
    for (const f of new coll.FieldsObj(this.ctx, this.story(), null).items().reverse()) if (f.w() < s) { f.$invoke('call', 'Select'); return f; }
    return null;
  }),
  HeaderFooter: ro(function (this: SelectionObj) {
    const st = this.story();
    const map: Record<number, [string, boolean]> = { 7: ['default', true], 10: ['first', true], 6: ['even', true], 9: ['default', false], 11: ['first', false], 8: ['even', false] };
    const x = map[st.type];
    if (!x) throw wdError(4605);
    return new coll.HeaderFooterObj(this.ctx, x[0] as any, x[1], 1);
  }),
  CopyFormat: method([], function (this: SelectionObj) { const app = this.app; if (app) app.formatClip = this.dup(); }),
  PasteFormat: method([], function (this: SelectionObj) {
    const src = this.app?.formatClip as RangeObj | undefined;
    if (!src) return;
    const f = src.fontTarget();
    const t = this.fontTarget();
    for (const k of ['bold', 'italic', 'underline', 'font', 'size', 'color', 'highlight'] as const) t.setRun(k, f.getRun(k));
  }),
  ToggleCharacterCode: method([], function () {}),
  WholeStory: method([], function (this: SelectionObj) { const story = this.story(); this.setSpan(0, story.map.length, story, false); }),
  SetRange: method(['Start', 'End'], function (this: SelectionObj, a) {
    const len = this.map.length;
    let s = Math.max(0, Math.min(num(a, 0, 0), len)), e = Math.max(0, Math.min(num(a, 1, s), len));
    if (e < s) [s, e] = [e, s];
    this.setSpan(s, e, this.story(), false);
  }),
  Select: method([], function () {}),
  Information: ro(function (this: SelectionObj, a) { return this.information(num(a, 0, 0)); }, ['Type']),
  ShapeRange: ro(() => new coll.EmptyCollection('ShapeRange')),
  ChildShapeRange: ro(() => new coll.EmptyCollection('ShapeRange')),
  HasChildShapeRange: ro(() => false),
  Orientation: rw(() => 0, function () {}),
  LanguageDetected: rw(() => false, function () {}),
  NoProofing: rw(() => 0, function () {}),
  SelectionMode: rw(() => 0, function () {}),
  EndOf: method(['Unit', 'Extend'], function (this: SelectionObj, a) { return this.endOf(num(a, 0, wdWord), num(a, 1, 0) === 1 || this.extendMode); }),
  StartOf: method(['Unit', 'Extend'], function (this: SelectionObj, a) { return this.startOf(num(a, 0, wdWord), num(a, 1, 0) === 1 || this.extendMode); }),
  Expand: method(['Unit'], function (this: SelectionObj, a) {
    const unit = num(a, 0, wdWord);
    if (unit === wdTable || unit === wdRow || unit === wdCell) {
      const [s] = this.span();
      if (!this.map.innermostTableAt(s)) return 0;
    }
    return this.expand(unit);
  }),
});

export { RangeObj };
