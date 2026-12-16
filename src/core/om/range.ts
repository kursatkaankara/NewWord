/**
 * The Range object and the base class it shares with Selection.
 *
 * Positions are Word character positions (see story.ts). A Range keeps a live ProseMirror
 * position pair so that it follows edits made elsewhere, and caches the exact Word positions
 * as long as the story has not changed.
 */
import { Node as PMNode, Mark } from 'prosemirror-model';
import { ComObject, defineMembers, ro, rw, method, dummy, Args } from '../vba/com';
import { toNumber, toStr, toBool, deobj, nowDate, toDate, LOCALE, MISSING } from '../vba/values';
import { vbFormat } from '../vba/format';
import { schema } from '../model/schema';
import { StyleSheet, StyleDef } from '../model/styles';
import { DocContext, Story, LivePos, TextMap, ParaSeg } from './story';
import { replaceText, replaceWithSlice, clipOf, insertText, Clip } from './edit';
import { FontObj, RangeFontTarget, ParagraphFormatObj, RangeParaTarget, copyFont, eachPara, BordersObj, ShadingObj } from './format';
import { FindObj, FindHost } from './find';
import { UNDEFINED, COLOR_INDEX_HIGHLIGHT, wdError } from './constants';
import { StyleObj, findStyleArg } from './styleobj';
import { pageOfW, pageCount, pageStartsW, lineStartsW, lineBoundsW, lineInfoW } from './layout';
import * as coll from './collections';

export const wdCharacter = 1, wdWord = 2, wdSentence = 3, wdParagraph = 4, wdLine = 5, wdStory = 6, wdScreen = 7,
  wdSection = 8, wdColumn = 9, wdRow = 10, wdWindow = 11, wdCell = 12, wdCharacterFormatting = 13,
  wdParagraphFormatting = 14, wdTable = 15, wdItem = 16;

/** Anything with a story and a span: ranges, the selection, whole stories. */
export interface SpanSource {
  ctx: DocContext;
  story(): Story;
  span(): [number, number];
}

export function storySource(ctx: DocContext, story: Story): SpanSource {
  return { ctx, story: () => story, span: () => [0, story.map.length] };
}

// ------------------------------------------------------------------ unit boundaries

export function sectionStarts(map: TextMap): number[] {
  const out = [0];
  for (const s of map.segs) {
    if (s.kind === 'para' && !s.cell && s.node.attrs.sectPr) {
      const e = s.w + s.len + 1;
      if (e < map.length) out.push(e);
    }
  }
  return out;
}

function cellStarts(map: TextMap): number[] {
  const out: number[] = [];
  for (const t of map.tables) for (const r of t.rows) for (const c of r.cells) out.push(c.w);
  return out.sort((a, b) => a - b);
}
function rowStarts(map: TextMap): number[] {
  const out: number[] = [];
  for (const t of map.tables) for (const r of t.rows) out.push(r.w);
  return out.sort((a, b) => a - b);
}
function tableStarts(map: TextMap): number[] { return map.tables.filter((t) => t.depth === 1).map((t) => t.w); }

function fmtRunStarts(map: TextMap): number[] {
  const out: number[] = [];
  for (const s of map.segs) {
    out.push(s.w);
    if (s.kind !== 'para') continue;
    let w = s.w;
    let prev: readonly Mark[] | null = null;
    s.node.forEach((c) => {
      if (prev && !Mark.sameSet(prev, c.marks)) out.push(w);
      prev = c.marks;
      w += c.isText ? c.text!.length : 1;
    });
    if (s.len > 0) out.push(s.w + s.len);
  }
  return [...new Set(out)].sort((a, b) => a - b);
}

/** Sorted unit start positions, or null for characters. */
export function unitStartsOf(ctx: DocContext, story: Story, unit: number): number[] | null {
  const map = story.map;
  switch (unit) {
    case wdCharacter: return null;
    case wdWord: return map.wordStarts();
    case wdSentence: return map.sentenceStarts();
    case wdLine: case wdScreen: case wdWindow: return lineStartsW(ctx, story);
    case wdSection: return sectionStarts(map);
    case wdCell: return cellStarts(map);
    case wdRow: return rowStarts(map);
    case wdTable: return tableStarts(map);
    case wdStory: return [0];
    case wdCharacterFormatting: return fmtRunStarts(map);
    case wdParagraph: case wdParagraphFormatting: case wdItem: default: return map.segs.map((s) => s.w);
  }
}

/** [start, end) of the unit containing p. */
export function unitBounds(ctx: DocContext, story: Story, unit: number, p: number): [number, number] {
  const map = story.map;
  const len = map.length;
  p = Math.max(0, Math.min(p, len - 1));
  switch (unit) {
    case wdCharacter: case wdWord: case wdSentence: case wdCell: case wdRow: case wdTable: case wdParagraph: case wdParagraphFormatting:
      return map.unitAt(unit === wdParagraphFormatting ? wdParagraph : unit, p);
    case wdStory: return [0, len];
    case wdLine: case wdScreen: case wdWindow: {
      const [a, b] = lineBoundsW(ctx, story, p);
      const seg = map.segAt(p);
      const end = b >= seg.w + seg.len ? seg.w + seg.len + 1 : b;
      return [a, end];
    }
    default: {
      const starts = unitStartsOf(ctx, story, unit)!;
      let lo = 0;
      for (let i = 0; i < starts.length; i++) if (starts[i] <= p) lo = i;
      return [starts[lo] ?? 0, starts[lo + 1] ?? len];
    }
  }
}

function nextStart(starts: number[], p: number): number | undefined {
  let lo = 0, hi = starts.length - 1, ans: number | undefined;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (starts[mid] > p) { ans = starts[mid]; hi = mid - 1; } else lo = mid + 1;
  }
  return ans;
}
function prevStart(starts: number[], p: number): number | undefined {
  let lo = 0, hi = starts.length - 1, ans: number | undefined;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (starts[mid] < p) { ans = starts[mid]; lo = mid + 1; } else hi = mid - 1;
  }
  return ans;
}

/** Move position p by count units; returns [new position, units moved]. */
export function moveUnits(ctx: DocContext, story: Story, unit: number, p: number, count: number, maxPos: number): [number, number] {
  if (!count) return [p, 0];
  if (unit === wdCharacter) {
    const np = Math.max(0, Math.min(maxPos, p + count));
    return [np, np - p];
  }
  if (unit === wdStory) {
    const np = count > 0 ? maxPos : 0;
    return [np, np === p ? 0 : count > 0 ? 1 : -1];
  }
  const starts = unitStartsOf(ctx, story, unit)!;
  let moved = 0;
  if (count > 0) {
    for (let i = 0; i < count; i++) {
      let n = nextStart(starts, p);
      if (n === undefined || n > maxPos) n = p < maxPos && (unit === wdParagraph || unit === wdWord || unit === wdSentence || unit === wdLine || unit === wdSection || unit === wdCharacterFormatting) ? maxPos : undefined;
      if (n === undefined) break;
      p = n; moved++;
    }
  } else {
    for (let i = 0; i < -count; i++) {
      const n = prevStart(starts, p);
      if (n === undefined) break;
      p = n; moved--;
    }
  }
  return [p, moved];
}

// ------------------------------------------------------------------ helpers

const CASE_LOCALE = () => (LOCALE.tag.startsWith('tr') ? 'tr-TR' : undefined);
function upper(s: string) { return s.toLocaleUpperCase(CASE_LOCALE()); }
function lower(s: string) { return s.toLocaleLowerCase(CASE_LOCALE()); }
function titleWords(s: string) { return lower(s).replace(/(^|[^\p{L}\p{N}'’])(\p{L})/gu, (_, a, b) => a + upper(b)); }
function titleSentence(s: string) {
  let out = lower(s);
  out = out.replace(/(^\s*|[.!?\r]\s*)(\p{L})/gu, (_, a, b) => a + upper(b));
  return out;
}
function toggleCase(s: string) { return [...s].map((c) => (c === upper(c) ? lower(c) : upper(c))).join(''); }

/** Convert a Word date/time picture (M = month, m = minute) to a VBA Format string. */
export function wordDatePicture(pic: string): string {
  let out = '';
  for (let i = 0; i < pic.length; i++) {
    const c = pic[i];
    if (c === "'") { const j = pic.indexOf("'", i + 1); const lit = j < 0 ? pic.slice(i + 1) : pic.slice(i + 1, j); out += lit.replace(/./g, (x) => '\\' + x); i = j < 0 ? pic.length : j; continue; }
    if (c === 'M') out += 'm';
    else if (c === 'm') out += 'n';
    else if (c === 'H') out += 'h';
    else if (c === 'y' || c === 'Y') out += 'y';
    else if (c === 'D') out += 'd';
    else out += c;
  }
  return out;
}

export function defaultDatePicture(): string {
  return LOCALE.tag.startsWith('tr') ? 'dd.MM.yyyy' : 'M/d/yyyy';
}

/** Copy styles referenced by a clip that the target stylesheet lacks. */
export function mergeClipStyles(clip: Clip, target: StyleSheet) {
  const src = clip.styles;
  if (!src || src === target) return;
  const ids = new Set<string>();
  const visit = (n: PMNode) => {
    if (n.attrs && n.attrs.styleId) ids.add(n.attrs.styleId);
    for (const m of n.marks) if (m.type.name === 'cstyle' && m.attrs.val) ids.add(m.attrs.val);
    n.forEach(visit);
  };
  clip.slice.content.forEach(visit);
  if (clip.firstAttrs?.styleId) ids.add(clip.firstAttrs.styleId);
  if (clip.lastAttrs?.styleId) ids.add(clip.lastAttrs.styleId);
  for (const id of ids) {
    let cur: StyleDef | undefined = src.get(id);
    while (cur && !target.get(cur.id)) {
      target.add(JSON.parse(JSON.stringify(cur)));
      cur = src.get(cur.basedOn || undefined);
    }
  }
}

// ------------------------------------------------------------------ the base class

export abstract class RangeBase extends ComObject implements SpanSource {
  private _find: FindObj | null = null;
  constructor(public ctx: DocContext) { super(); }
  abstract story(): Story;
  abstract span(): [number, number];
  abstract setSpan(s: number, e: number): void;
  get isSelection(): boolean { return false; }

  get map(): TextMap { return this.story().map; }
  get styles(): StyleSheet { return this.ctx.wd.styles; }
  get app(): any { return this.ctx.om?.app ?? null; }
  get docObj(): any { return this.ctx.om ?? null; }
  lang(): string { return this.app?.lang || 'en'; }
  /** Largest position an insertion point may take. */
  maxPos(): number { return this.map.length; }
  range(s: number, e: number, story: Story = this.story()): RangeObj { return new RangeObj(this.ctx, story, s, e); }
  dup(): RangeObj { const [s, e] = this.span(); return this.range(s, e); }
  checkWritable() { if (this.ctx.readOnly && this.ctx.om?.protectedForEdit?.()) throw wdError(6124); }
  /** Marks for text typed at an insertion point (selection: stored marks). */
  typingMarks(): readonly Mark[] | null { return null; }

  // ---- text
  getText(): string { const [s, e] = this.span(); return this.map.text(s, e); }
  setText(text: string) {
    this.checkWritable();
    const [s, e] = this.span();
    const story = this.story();
    const map = story.map;
    const exact = story === this.ctx.main && e > s
      ? this.ctx.wd.bookmarks.filter((b) => b.from < b.to && map.fromPM(b.from) === s && map.fromPM(b.to) === e) : [];
    const [ns, ne] = replaceText(story, s, e, text, this.styles, s === e ? this.typingMarks() : null);
    if (exact.length) this.ctx.wd.bookmarks = this.ctx.wd.bookmarks.filter((b) => !exact.includes(b));
    this.setSpan(ns, ne);
  }

  // ---- collapse / expand / move
  collapse(dir: number) {
    const [s, e] = this.span();
    if (dir === 0) this.setSpan(e, e); else this.setSpan(s, s);
  }
  expand(unit: number): number {
    const [s, e] = this.span();
    const story = this.story();
    const [a] = unitBounds(this.ctx, story, unit, s);
    const [, b] = unitBounds(this.ctx, story, unit, e > s ? e - 1 : s);
    const nb = Math.max(b, e);
    this.setSpan(a, nb);
    return (s - a) + (nb - e);
  }
  move(unit: number, count: number): number {
    let [s, e] = this.span();
    let moved = 0;
    let p = s;
    if (s !== e) {
      p = count >= 0 ? e : s;
      if (count !== 0) { moved = count > 0 ? 1 : -1; count -= moved; }
    }
    const [np, m] = moveUnits(this.ctx, this.story(), unit, p, count, this.maxPos());
    this.setSpan(np, np);
    return moved + m;
  }
  moveStart(unit: number, count: number): number {
    const [s, e] = this.span();
    const [np, m] = moveUnits(this.ctx, this.story(), unit, s, count, this.map.length);
    this.setSpan(np, Math.max(np, e));
    return m;
  }
  moveEnd(unit: number, count: number): number {
    const [s, e] = this.span();
    const [np, m] = moveUnits(this.ctx, this.story(), unit, e, count, this.map.length);
    this.setSpan(Math.min(s, np), np);
    return m;
  }
  /** MoveUntil / MoveWhile family. which: 0 both (collapse), 1 start, 2 end. */
  moveScan(cset: string, count: number, which: 0 | 1 | 2, until: boolean): number {
    const [s, e] = this.span();
    const flat = this.map.flat;
    const len = this.map.length;
    const has = (c: string) => cset.includes(c === '\x07' ? '\r' : c) || cset.includes(c);
    const fwd = count > 0;
    const lim = Math.abs(count);
    let p = which === 1 ? s : which === 2 ? e : fwd ? e : s;
    const start = p;
    if (fwd) {
      const stop = Math.min(len, p + lim);
      if (until) {
        let i = p;
        while (i < stop && !has(flat[i])) i++;
        if (i >= stop) return 0;
        p = i;
      } else {
        while (p < stop && has(flat[p])) p++;
      }
    } else {
      const stop = Math.max(0, p - lim);
      if (until) {
        let i = p - 1;
        while (i >= stop && !has(flat[i])) i--;
        if (i < stop) return 0;
        p = i + 1;
      } else {
        while (p > stop && has(flat[p - 1])) p--;
      }
    }
    if (which === 0) this.setSpan(p, p);
    else if (which === 1) this.setSpan(p, Math.max(p, e));
    else this.setSpan(Math.min(s, p), p);
    return p - start;
  }
  startOf(unit: number, extend: boolean): number {
    const [s, e] = this.span();
    const [a] = unitBounds(this.ctx, this.story(), unit, s);
    if (extend) this.setSpan(a, e); else this.setSpan(a, a);
    return a - s;
  }
  endOf(unit: number, extend: boolean): number {
    const [s, e] = this.span();
    const [, b0] = unitBounds(this.ctx, this.story(), unit, e > s ? e - 1 : e);
    const b = Math.min(b0, extend ? this.map.length : this.maxPos());
    if (extend) this.setSpan(s, Math.max(s, b)); else this.setSpan(b, b);
    return b - e;
  }
  nextUnit(unit: number, count: number): RangeObj | null {
    const [s, e] = this.span();
    const story = this.story();
    const len = this.map.length;
    let [a, b] = unitBounds(this.ctx, story, unit, e > s ? e - 1 : e);
    if (count < 0) return this.prevUnit(unit, -count);
    for (let i = 0; i < count; i++) {
      if (b >= len) return null;
      [a, b] = unitBounds(this.ctx, story, unit, b);
    }
    return this.range(a, b);
  }
  prevUnit(unit: number, count: number): RangeObj | null {
    const [s] = this.span();
    const story = this.story();
    let [a, b] = unitBounds(this.ctx, story, unit, s);
    for (let i = 0; i < count; i++) {
      if (a <= 0) return null;
      [a, b] = unitBounds(this.ctx, story, unit, a - 1);
    }
    return this.range(a, b);
  }

  // ---- insertion
  insertAfter(text: string) {
    this.checkWritable();
    const [s, e] = this.span();
    const story = this.story();
    const map = story.map;
    const atEnd = e >= map.length;
    let sp = { from: 0, to: 0 };
    const marks = s === e ? this.typingMarks() : null;
    story.transact((tr) => { sp = insertText(tr, map.toPM(e, 'start'), text, marks, this.styles); });
    const nm = story.map;
    const ins = nm.fromPM(sp.from);
    this.setSpan(Math.min(s, ins), atEnd ? nm.length : nm.fromPM(sp.to));
  }
  insertBefore(text: string) {
    this.checkWritable();
    const [s, e] = this.span();
    const story = this.story();
    const map = story.map;
    const oldLen = map.length;
    let sp = { from: 0, to: 0 };
    const marks = s === e ? this.typingMarks() : null;
    story.transact((tr) => { sp = insertText(tr, map.toPM(s, 'start'), text, marks, this.styles); });
    const nm = story.map;
    this.setSpan(nm.fromPM(sp.from), e + (nm.length - oldLen));
  }
  insertBreak(type: number) {
    this.checkWritable();
    if (type >= 2 && type <= 5) {
      const kind = ({ 2: 'nextPage', 3: 'continuous', 4: 'evenPage', 5: 'oddPage' } as any)[type];
      const [s, e] = this.span();
      const story = this.story();
      const sect = coll.sectionAt(this.ctx, s);
      const [ns, ne] = replaceText(story, s, e, '\r', this.styles);
      void ns;
      // the paragraph that ends with the new mark carries the section properties
      const m = story.map;
      const seg = m.segAt(Math.max(0, ne - 1)) as ParaSeg;
      story.transact((tr) => tr.setNodeMarkup(seg.pos, undefined, { ...seg.node.attrs, sectPr: { ...sect.props, type: kind } }));
      this.setSpan(ne, ne);
      return;
    }
    const ch = type === 8 ? '\x0e' : type === 7 ? '\x0c' : '\x0b';
    this.setText(ch);
    if (this.isSelection) this.collapse(0);
  }
  deleteUnits(unit: number, count: number): number {
    this.checkWritable();
    const [s, e] = this.span();
    const story = this.story();
    const before = story.map.length;
    if (s !== e) {
      const exact = story === this.ctx.main ? this.ctx.wd.bookmarks.filter((b) => b.from < b.to && story.map.fromPM(b.from) === s && story.map.fromPM(b.to) === e) : [];
      const [ns] = replaceText(story, s, e, '', this.styles);
      if (exact.length) this.ctx.wd.bookmarks = this.ctx.wd.bookmarks.filter((b) => !exact.includes(b));
      this.setSpan(ns, ns);
      return story.map.length === before ? 0 : 1;
    }
    if (!count) return 0;
    let a = s, b = s, m: number;
    if (count > 0) [b, m] = moveUnits(this.ctx, story, unit, s, count, before);
    else [a, m] = moveUnits(this.ctx, story, unit, s, count, before);
    if (b <= a) return 0;
    const [ns] = replaceText(story, a, b, '', this.styles);
    this.setSpan(ns, ns);
    return story.map.length === before ? 0 : m;
  }
  insertSymbol(code: number, font: string | null) {
    const ch = String.fromCharCode(code < 0 ? code & 0xffff : code);
    this.setText(ch);
    if (font) {
      const [s, e] = this.span();
      const m = this.map;
      this.story().transact((tr) => tr.addMark(m.toPM(s), m.toPM(e, 'end'), schema.marks.font.create({ val: font })));
    }
    if (this.isSelection) this.collapse(0);
  }

  // ---- clipboard
  copy() {
    const [s, e] = this.span();
    const app = this.app;
    const clip = clipOf(this.map, s, e, this.styles);
    if (app) app.clipboard = clip;
    app?.host?.setClipboardText?.(clip.text.replace(/\x07/g, ''));
  }
  cut() { this.copy(); this.deleteUnits(wdCharacter, 1); }
  paste() {
    this.checkWritable();
    const app = this.app;
    const clip: Clip | null = app?.clipboard ?? null;
    const sys: string | undefined = app?.host?.getClipboardText?.();
    if (!clip || (sys !== undefined && sys !== null && sys !== clip.text.replace(/\x07/g, ''))) {
      if (sys === undefined || sys === null) throw wdError(4605, 'This method or property is not available because the Clipboard is empty or not valid.');
      this.setText(sys);
      if (this.isSelection) this.collapse(0);
      return;
    }
    mergeClipStyles(clip, this.styles);
    const [s, e] = this.span();
    const [ns, ne] = replaceWithSlice(this.story(), s, e, clip);
    if (this.isSelection) this.setSpan(ne, ne); else this.setSpan(ns, ne);
  }
  setFormattedText(v: any) {
    this.checkWritable();
    if (!(v instanceof RangeBase)) { this.setText(toStr(v)); return; }
    const [vs, ve] = v.span();
    const clip = clipOf(v.map, vs, ve, v.styles);
    mergeClipStyles(clip, this.styles);
    const [s, e] = this.span();
    const [ns, ne] = replaceWithSlice(this.story(), s, e, clip);
    this.setSpan(ns, ne);
  }

  // ---- formatting
  fontTarget(): RangeFontTarget {
    return new RangeFontTarget(this.story(), () => this.span(), () => this.styles, this.isSelection ? (k, v) => this.setStoredMark(k, v) : undefined);
  }
  setStoredMark(_key: string, _value: any): boolean { return false; }
  paraTarget(): RangeParaTarget { return new RangeParaTarget(this.story(), () => this.span(), () => this.styles); }
  pmSpan(): [number, number] { const [s, e] = this.span(); const m = this.map; return [m.toPM(s, 'start'), e > s ? m.toPM(e, 'end') : m.toPM(s, 'start')]; }

  getStyle(): any {
    const [from, to] = this.pmSpan();
    const doc = this.story().doc;
    let cs: string | null | undefined = undefined;
    let mixedChar = false;
    doc.nodesBetween(from, to, (n) => {
      if (n.isInline) {
        const v = n.marks.find((m) => m.type.name === 'cstyle')?.attrs.val || null;
        if (cs === undefined) cs = v; else if (cs !== v) mixedChar = true;
        return false;
      }
      return true;
    });
    const owner = this.docObj?.styleOwner;
    const mk = (d: StyleDef | undefined) => (d && owner ? new StyleObj(owner, d) : d ? d.name : null);
    if (!mixedChar && cs) {
      const paras = new Set<number>();
      eachPara(doc, from, to, (_n, pos) => paras.add(pos));
      if (paras.size <= 1) return mk(this.styles.get(cs));
    }
    const pid = this.paraTarget().getPara('styleId');
    if (pid === UNDEFINED) return null;
    return mk(this.styles.get(pid) || this.styles.get(this.styles.defaultParagraphStyleId()));
  }
  setStyle(v: any) {
    this.checkWritable();
    const def = findStyleArg(this.styles, v);
    if (!def) throw wdError(5834);
    const story = this.story();
    const [from, to] = this.pmSpan();
    if (def.type === 'character') {
      if (from === to) { this.setStoredMark('cstyle', def.id); return; }
      story.transact((tr) => { tr.removeMark(from, to, schema.marks.cstyle); tr.addMark(from, to, schema.marks.cstyle.create({ val: def.id })); });
    } else if (def.type === 'table') {
      const map = this.map;
      const [s, e] = this.span();
      story.transact((tr) => {
        for (const t of map.tables) if (t.w < Math.max(e, s + 1) && t.end > s) tr.setNodeMarkup(t.pos, undefined, { ...t.node.attrs, styleId: def.id });
      });
    } else if (def.type === 'paragraph') {
      const [ss, se] = this.span();
      const pfrom = from, pto = this.map.toPM(Math.max(ss, se - (se > ss ? 1 : 0)), 'start');
      story.transact((tr) => {
        eachPara(story.doc, pfrom, pto, (n, pos) => tr.setNodeMarkup(pos, undefined, {
          ...n.attrs, styleId: def.id, align: null, indLeft: null, indRight: null, indFirst: null, spBefore: null, spAfter: null,
          line: null, lineRule: null, keepNext: null, keepLines: null, pageBreakBefore: null,
          numId: def.pPr.numId !== undefined ? null : n.attrs.numId, ilvl: def.pPr.numId !== undefined ? null : n.attrs.ilvl,
        }));
        // applying a paragraph style removes character styles matching the paragraph style's linked style
      });
    }
    this.ctx.emit('format');
  }
  getCase(): number {
    const t = this.getText().replace(/[^\p{L}]/gu, '');
    if (!t) return 0;
    if (t === upper(t)) return 1;
    if (t === lower(t)) return 0;
    const words = this.getText();
    if (words === titleWords(words)) return 2;
    return UNDEFINED;
  }
  setCase(n: number) {
    this.checkWritable();
    const [from, to] = this.pmSpan();
    const story = this.story();
    const doc = story.doc;
    const nodes: { pos: number; node: PMNode; a: number; b: number }[] = [];
    let full = '';
    doc.nodesBetween(from, to, (node, pos) => {
      if (node.isText) {
        const a = Math.max(from, pos), b = Math.min(to, pos + node.nodeSize);
        if (b > a) { nodes.push({ pos, node, a, b }); full += node.text!.slice(a - pos, b - pos); }
        return false;
      }
      if (node.isTextblock && nodes.length) full += '\r';
      return true;
    });
    let fn: (s: string) => string;
    switch (n) {
      case 1: fn = upper; break;
      case 0: fn = lower; break;
      case 2: fn = titleWords; break;
      case 4: fn = titleSentence; break;
      case 5: fn = toggleCase; break;
      case -1: { const c = this.getCase(); fn = c === 0 ? upper : c === 1 ? titleWords : lower; break; }
      default: return;
    }
    const conv = fn(full);
    const parts = conv.length === full.length ? null : null;
    void parts;
    story.transact((tr) => {
      let off = 0;
      const pieces: { a: number; b: number; text: string; marks: readonly Mark[] }[] = [];
      for (const x of nodes) {
        const orig = x.node.text!.slice(x.a - x.pos, x.b - x.pos);
        while (full[off] === '\r') off++;
        const text = conv.length === full.length ? conv.slice(off, off + orig.length) : fn(orig);
        off += orig.length;
        if (text !== orig) pieces.push({ a: x.a, b: x.b, text, marks: x.node.marks });
      }
      for (let i = pieces.length - 1; i >= 0; i--) {
        const p = pieces[i];
        tr.replaceWith(p.a, p.b, schema.text(p.text, p.marks));
      }
    });
  }
  getHighlight(): number {
    const v = this.fontTarget().getRun('highlight');
    if (v === UNDEFINED) return UNDEFINED;
    if (!v || v === 'none') return 0;
    for (const [k, name] of Object.entries(COLOR_INDEX_HIGHLIGHT)) if (name === v) return +k;
    return 0;
  }
  setHighlight(n: number) {
    const name = COLOR_INDEX_HIGHLIGHT[n];
    this.fontTarget().setRun('highlight', !n || !name || name === 'none' ? null : name);
  }

  // ---- information
  information(type: number): any {
    const [s, e] = this.span();
    const story = this.story();
    const map = story.map;
    const ctx = this.ctx;
    const active = this.isSelection && !(this as any).startIsActive ? e : this.isSelection ? s : e;
    const inTable = (p: number) => map.innermostTableAt(p);
    const rowCol = (p: number): [number, number] => {
      const t = inTable(p);
      if (!t) return [-1, -1];
      for (let r = 0; r < t.rows.length; r++) {
        const row = t.rows[r];
        if (p >= row.w && p < row.end) {
          for (let c = 0; c < row.cells.length; c++) if (p >= row.cells[c].w && p < row.cells[c].end) return [r + 1, c + 1];
          return [r + 1, row.cells.length];
        }
      }
      return [-1, -1];
    };
    switch (type) {
      case 1: case 3: return pageOfW(ctx, story, Math.max(0, active - (active > s ? 1 : 0)));
      case 2: return coll.sectionAt(ctx, active).index;
      case 4: return pageCount(ctx);
      case 5: return lineInfoW(ctx, story, s).x;
      case 6: return lineInfoW(ctx, story, s).y;
      case 7: return lineInfoW(ctx, story, s).x - ctx.wd.section.marginLeft / 20;
      case 8: return lineInfoW(ctx, story, s).y - ctx.wd.section.marginTop / 20;
      case 9: return lineInfoW(ctx, story, s).col;
      case 10: return lineInfoW(ctx, story, s).line;
      case 11: return false;
      case 12: return !!inTable(s);
      case 13: return rowCol(s)[0];
      case 14: return rowCol(Math.max(s, e - 1))[0];
      case 15: { const t = inTable(s); return t ? t.rows.length : -1; }
      case 16: return rowCol(s)[1];
      case 17: return rowCol(Math.max(s, e - 1))[1];
      case 18: { const t = inTable(s); return t ? Math.max(...t.rows.map((r) => r.cells.length)) : -1; }
      case 19: return this.app?.zoom ?? 100;
      case 20: return (this as any).extendMode ? 1 : 0;
      case 21: case 22: case 23: return false;
      case 24: return !!ctx.wd.settings.trackRevisions;
      case 25: return story.type === 2 || story.type === 3;
      case 26: return false;
      case 28: return story.type >= 6 && story.type <= 11;
      case 31: { const seg = map.segAt(s); return seg.kind === 'row'; }
      case 32: {
        const $p = story.doc.resolve(map.toPM(s));
        const n = $p.nodeAfter;
        return n && n.type.name === 'footnote_ref' ? (n.attrs.kind === 'endnote' ? 2 : 1) : 0;
      }
      case 33: return ({ 6: 0, 7: 1, 8: 2, 9: 3, 10: 4, 11: 5 } as any)[story.type] ?? -1;
      case 34: case 37: case 38: case 41: case 42: case 43: case 44: case 46: return false;
      case 35: return story.type === 2;
      case 36: return story.type === 3;
      case 45: { const $p = story.doc.resolve(map.toPM(s)); return $p.nodeAfter?.type.name === 'field'; }
      default: throw wdError(5843);
    }
  }

  /** Range.GoTo / Selection.GoTo target. */
  goTo(what: number, which: number, count: number, name: string): RangeObj {
    const [s] = this.span();
    const ctx = this.ctx;
    let story = this.story();
    const main = ctx.main;
    let targets: number[] = [];
    const map = () => story.map;
    if (what === -1) {
      const bm = coll.findBookmark(ctx, name);
      if (!bm) throw wdError(5101);
      const m = main.map;
      return new RangeObj(ctx, main, m.fromPM(bm.from), m.fromPM(bm.to));
    }
    switch (what) {
      case 1: story = main; targets = pageStartsW(ctx); break;
      case 0: story = main; targets = sectionStarts(main.map); break;
      case 2: targets = tableStarts(map()); break;
      case 3: story = main; targets = lineStartsW(ctx, main); break;
      case 4: case 5: case 7: case 8: {
        const kind = what === 4 ? 'footnote' : what === 5 ? 'endnote' : what === 7 ? 'field' : 'image';
        const m = map();
        story.doc.descendants((n, pos) => {
          if (n.type.name === (kind === 'endnote' ? 'footnote_ref' : kind === 'footnote' ? 'footnote_ref' : kind)) {
            if (kind === 'footnote' && n.attrs.kind !== 'footnote') return false;
            if (kind === 'endnote' && n.attrs.kind !== 'endnote') return false;
            if (kind === 'field' && name && !String(n.attrs.code).trim().toUpperCase().startsWith(name.toUpperCase())) return false;
            targets.push(m.fromPM(pos));
          }
          return true;
        });
        break;
      }
      case 11: {
        const m = map();
        for (const seg of m.segs) {
          if (seg.kind !== 'para') continue;
          const lvl = (this.styles.resolvePara(seg.node.attrs.styleId) as any).outlineLvl;
          if (lvl !== undefined && lvl !== null && lvl < 9) targets.push(seg.w);
        }
        break;
      }
      case 12: { const len = map().length; const pct = Math.max(0, Math.min(100, count || 0)); return this.range(Math.round((len - 1) * pct / 100), Math.round((len - 1) * pct / 100)); }
      default: return this.range(s, s);
    }
    targets = [...new Set(targets)].sort((a, b) => a - b);
    if (!targets.length) return this.range(s, s, this.story());
    let t: number | undefined;
    const n = Math.max(1, count || 1);
    if (which === -1) t = targets[targets.length - 1];
    else if (which === 2) { const after = targets.filter((x) => x > s); t = after[Math.min(after.length, n) - 1] ?? undefined; if (t === undefined) t = s; }
    else if (which === 3) { const before = targets.filter((x) => x < s); t = before[before.length - Math.min(before.length, n)]; if (t === undefined) t = targets[0]; }
    else t = targets[Math.min(targets.length, n) - 1];
    return new RangeObj(ctx, story, t, t);
  }

  computeStatistics(stat: number): number {
    const text = this.getText().replace(/\x07/g, '');
    switch (stat) {
      case 0: return (text.match(/[^\s\x0b\x0c\x01\x02]+/g) || []).length;
      case 1: { const [s, e] = this.span(); const st = lineStartsW(this.ctx, this.story()); return Math.max(1, st.filter((x) => x >= s && x < Math.max(e, s + 1)).length); }
      case 2: { const [s, e] = this.span(); return pageOfW(this.ctx, this.story(), Math.max(s, e - 1)) - pageOfW(this.ctx, this.story(), s) + 1; }
      case 3: return text.replace(/[\s\x0b\x0c]/g, '').length;
      case 4: return text.split('\r').filter((p) => /\S/.test(p)).length;
      case 5: return text.replace(/[\r\n\x0b\x0c]/g, '').length;
      default: return 0;
    }
  }

  inRange(o: any): boolean {
    if (!(o instanceof RangeBase) || o.story() !== this.story()) return false;
    const [s, e] = this.span(); const [os, oe] = o.span();
    return s >= os && e <= oe;
  }

  findHost(): FindHost {
    const self = this;
    return {
      story: () => self.story(),
      span: () => self.span(),
      setSpan: (a, b) => self.setSpan(a, b),
      isSelection: self.isSelection,
      styles: () => self.styles,
      clipboardText: () => (self.app?.host?.getClipboardText?.() ?? self.app?.clipboard?.text ?? ''),
      findStyle: (v) => findStyleArg(self.styles, v) ?? null,
    };
  }
  get find(): FindObj {
    if (!this._find) this._find = new FindObj(this.findHost(), this);
    return this._find;
  }

  insertFile(path: string, bookmark: string | null) {
    const app = this.app;
    if (!app?.loadDocumentFile) throw wdError(4198);
    const wd = app.loadDocumentFile(path);
    const other = new DocContext(wd);
    const m = other.main.map;
    let a = 0, b = m.length;
    if (bookmark) {
      const bm = wd.bookmarks.find((x) => x.name.toLowerCase() === bookmark.toLowerCase());
      if (!bm) throw wdError(5101);
      a = m.fromPM(bm.from); b = m.fromPM(bm.to);
    }
    const clip = clipOf(m, a, b, wd.styles);
    mergeClipStyles(clip, this.styles);
    const [s, e] = this.span();
    const [ns, ne] = replaceWithSlice(this.story(), s, e, clip);
    if (this.isSelection) this.setSpan(ne, ne); else this.setSpan(ns, ne);
  }

  insertDateTime(fmt: string | null, asField: boolean) {
    const pic = fmt || defaultDatePicture();
    const text = vbFormat(nowDate(), wordDatePicture(pic));
    if (asField) {
      const [s, e] = this.span();
      const [ns, ne] = coll.insertField(this.ctx, this.story(), s, e, `DATE \\@ "${pic}"`, text);
      if (this.isSelection) this.setSpan(ne, ne); else this.setSpan(ns, ne);
    } else {
      this.setText(text);
      if (this.isSelection) this.collapse(0);
    }
  }
}

const num = (a: Args, i: number, def: number) => (a.has(i) ? toNumber(a.get(i)) : def);
const str = (a: Args, i: number, def = '') => (a.has(i) ? toStr(a.get(i)) : def);

defineMembers(RangeBase, {
  Text: rw(function (this: RangeBase) { return this.getText(); }, function (this: RangeBase, v) { this.setText(toStr(v)); }),
  Start: rw(function (this: RangeBase) { return this.span()[0]; }, function (this: RangeBase, v) {
    const n = Math.max(0, Math.min(toNumber(v), this.map.length));
    const [, e] = this.span();
    this.setSpan(n, Math.max(n, e));
  }),
  End: rw(function (this: RangeBase) { return this.span()[1]; }, function (this: RangeBase, v) {
    const n = Math.max(0, Math.min(toNumber(v), this.map.length));
    const [s] = this.span();
    this.setSpan(Math.min(s, n), n);
  }),
  StoryType: ro(function (this: RangeBase) { return this.story().type; }),
  StoryLength: ro(function (this: RangeBase) { return this.map.length; }),
  SetRange: method(['Start', 'End'], function (this: RangeBase, a) {
    const len = this.map.length;
    let s = Math.max(0, Math.min(num(a, 0, 0), len)), e = Math.max(0, Math.min(num(a, 1, s), len));
    if (e < s) [s, e] = [e, s];
    this.setSpan(s, e);
  }),
  Collapse: method(['Direction'], function (this: RangeBase, a) { this.collapse(num(a, 0, 1)); }),
  Expand: method(['Unit'], function (this: RangeBase, a) { return this.expand(num(a, 0, wdWord)); }),
  Move: method(['Unit', 'Count'], function (this: RangeBase, a) { return this.move(num(a, 0, wdCharacter), num(a, 1, 1)); }),
  MoveStart: method(['Unit', 'Count'], function (this: RangeBase, a) { return this.moveStart(num(a, 0, wdCharacter), num(a, 1, 1)); }),
  MoveEnd: method(['Unit', 'Count'], function (this: RangeBase, a) { return this.moveEnd(num(a, 0, wdCharacter), num(a, 1, 1)); }),
  MoveUntil: method(['Cset', 'Count'], function (this: RangeBase, a) { return this.moveScan(str(a, 0), num(a, 1, 1073741823), 0, true); }),
  MoveWhile: method(['Cset', 'Count'], function (this: RangeBase, a) { return this.moveScan(str(a, 0), num(a, 1, 1073741823), 0, false); }),
  MoveStartUntil: method(['Cset', 'Count'], function (this: RangeBase, a) { return this.moveScan(str(a, 0), num(a, 1, 1073741823), 1, true); }),
  MoveStartWhile: method(['Cset', 'Count'], function (this: RangeBase, a) { return this.moveScan(str(a, 0), num(a, 1, 1073741823), 1, false); }),
  MoveEndUntil: method(['Cset', 'Count'], function (this: RangeBase, a) { return this.moveScan(str(a, 0), num(a, 1, 1073741823), 2, true); }),
  MoveEndWhile: method(['Cset', 'Count'], function (this: RangeBase, a) { return this.moveScan(str(a, 0), num(a, 1, 1073741823), 2, false); }),
  StartOf: method(['Unit', 'Extend'], function (this: RangeBase, a) { return this.startOf(num(a, 0, wdWord), num(a, 1, 0) === 1); }),
  EndOf: method(['Unit', 'Extend'], function (this: RangeBase, a) { return this.endOf(num(a, 0, wdWord), num(a, 1, 0) === 1); }),
  Next: method(['Unit', 'Count'], function (this: RangeBase, a) { return this.nextUnit(num(a, 0, wdCharacter), num(a, 1, 1)); }),
  Previous: method(['Unit', 'Count'], function (this: RangeBase, a) { return this.prevUnit(num(a, 0, wdCharacter), num(a, 1, 1)); }),
  WholeStory: method([], function (this: RangeBase) { this.setSpan(0, this.map.length); }),
  InsertAfter: method(['Text'], function (this: RangeBase, a) { this.insertAfter(str(a, 0)); }),
  InsertBefore: method(['Text'], function (this: RangeBase, a) { this.insertBefore(str(a, 0)); }),
  InsertParagraphAfter: method([], function (this: RangeBase) { this.insertAfter('\r'); }),
  InsertParagraphBefore: method([], function (this: RangeBase) { this.insertBefore('\r'); }),
  InsertParagraph: method([], function (this: RangeBase) { this.setText('\r'); }),
  InsertBreak: method(['Type'], function (this: RangeBase, a) { this.insertBreak(num(a, 0, 7)); }),
  InsertSymbol: method(['CharacterNumber', 'Font', 'Unicode', 'Bias'], function (this: RangeBase, a) { this.insertSymbol(num(a, 0, 32), a.has(1) ? toStr(a.get(1)) : null); }),
  InsertDateTime: method(['DateTimeFormat', 'InsertAsField', 'InsertAsFullWidth', 'DateLanguage', 'CalendarType'], function (this: RangeBase, a) {
    this.insertDateTime(a.has(0) ? toStr(a.get(0)) : null, a.has(1) ? toBool(a.get(1)) : false);
  }),
  InsertFile: method(['FileName', 'Range', 'ConfirmConversions', 'Link', 'Attachment'], function (this: RangeBase, a) {
    this.insertFile(str(a, 0), a.has(1) && str(a, 1) ? str(a, 1) : null);
  }),
  InsertXML: method(['XML', 'Transform'], function () { throw wdError(4198); }),
  InsertCaption: method(['Label', 'Title', 'TitleAutoText', 'Position', 'ExcludeLabel'], function (this: RangeBase, a) {
    const label = str(a, 0, 'Figure');
    const title = str(a, 1);
    this.insertAfter(`\r${label} ${title}`);
  }),
  InsertCrossReference: method(['ReferenceType', 'ReferenceKind', 'ReferenceItem', 'InsertAsHyperlink', 'IncludePosition', 'SeparateNumbers', 'SeparatorString'], function (this: RangeBase, a) {
    const item = str(a, 2);
    const [s, e] = this.span();
    coll.insertField(this.ctx, this.story(), s, e, `REF ${item} \\h`, '');
  }),
  Delete: method(['Unit', 'Count'], function (this: RangeBase, a) { return this.deleteUnits(num(a, 0, wdCharacter), num(a, 1, 1)); }),
  Select: method([], function (this: RangeBase) {
    const [s, e] = this.span();
    const story = this.story();
    if (story !== this.ctx.main && story.type >= 6 && story.type <= 11) this.ctx.seekView = ({ 7: 1, 10: 2, 6: 3, 9: 4, 11: 5, 8: 6 } as any)[story.type] ?? 0;
    this.ctx.selectW(story, s, e);
  }),
  Copy: method([], function (this: RangeBase) { this.copy(); }),
  Cut: method([], function (this: RangeBase) { this.cut(); }),
  Paste: method([], function (this: RangeBase) { this.paste(); }),
  PasteSpecial: method(['IconIndex', 'Link', 'Placement', 'DisplayAsIcon', 'DataType', 'IconFileName', 'IconLabel'], function (this: RangeBase, a) {
    if (a.has(4) && toNumber(a.get(4)) === 2) { const t = this.app?.host?.getClipboardText?.() ?? this.app?.clipboard?.text ?? ''; this.setText(t.replace(/\x07/g, '')); return; }
    this.paste();
  }),
  PasteAndFormat: method(['Type'], function (this: RangeBase, a) {
    if (num(a, 0, 0) === 22) { const t = this.app?.host?.getClipboardText?.() ?? this.app?.clipboard?.text ?? ''; this.setText(t.replace(/\x07/g, '')); if (this.isSelection) this.collapse(0); return; }
    this.paste();
  }),
  PasteAsNestedTable: method([], function (this: RangeBase) { this.paste(); }),
  PasteAppendTable: method([], function (this: RangeBase) { this.paste(); }),
  FormattedText: rw(function (this: RangeBase) { return this.dup(); }, function (this: RangeBase, v) { this.setFormattedText(v); }),
  Font: rw(function (this: RangeBase) { return new FontObj(this.fontTarget()); }, function (this: RangeBase, v) { if (v && v.t) copyFont(v.t, this.fontTarget()); }),
  ParagraphFormat: rw(function (this: RangeBase) {
    const pf = new ParagraphFormatObj(this.paraTarget(), () => this.getStyle());
    (pf as any).__setStyle = (x: any) => this.setStyle(x);
    return pf;
  }, function (this: RangeBase, v) {
    if (!v || !v.t) return;
    const keys = ['align', 'indLeft', 'indRight', 'indFirst', 'spBefore', 'spAfter', 'line', 'lineRule', 'keepNext', 'keepLines', 'pageBreakBefore'];
    const vals: any = {};
    for (const k of keys) { const x = v.t.getPara(k); if (x !== UNDEFINED && x !== undefined) vals[k] = x; }
    this.paraTarget().setPara(vals);
  }),
  Bold: rw(function (this: RangeBase) { return new FontObj(this.fontTarget()).$invoke('get', 'Bold'); }, function (this: RangeBase, v) { new FontObj(this.fontTarget()).$invoke('let', 'Bold', [], null, v); }),
  Italic: rw(function (this: RangeBase) { return new FontObj(this.fontTarget()).$invoke('get', 'Italic'); }, function (this: RangeBase, v) { new FontObj(this.fontTarget()).$invoke('let', 'Italic', [], null, v); }),
  Underline: rw(function (this: RangeBase) { return new FontObj(this.fontTarget()).$invoke('get', 'Underline'); }, function (this: RangeBase, v) { new FontObj(this.fontTarget()).$invoke('let', 'Underline', [], null, v); }),
  BoldBi: dummy(0), ItalicBi: dummy(0),
  HighlightColorIndex: rw(function (this: RangeBase) { return this.getHighlight(); }, function (this: RangeBase, v) { this.setHighlight(toNumber(v)); }),
  Case: rw(function (this: RangeBase) { return this.getCase(); }, function (this: RangeBase, v) { this.setCase(toNumber(v)); }),
  Style: rw(function (this: RangeBase) { return this.getStyle(); }, function (this: RangeBase, v) { this.setStyle(v); }),
  CharacterStyle: ro(function (this: RangeBase) { const st = this.getStyle(); return st && st.def && st.def.type === 'character' ? st : null; }),
  ParagraphStyle: ro(function (this: RangeBase) {
    const pid = this.paraTarget().getPara('styleId');
    const d = pid === UNDEFINED ? undefined : this.styles.get(pid);
    const owner = this.docObj?.styleOwner;
    return d && owner ? new StyleObj(owner, d) : null;
  }),
  Shading: ro(function (this: RangeBase) { const t = this.fontTarget(); return new ShadingObj(() => t.getRun('shade'), (hex) => t.setRun('shade', hex === 'auto' ? null : hex)); }),
  Borders: ro(function () { return new BordersObj(); }),
  LanguageID: dummy(1033), LanguageIDFarEast: dummy(0), LanguageIDOther: dummy(0), NoProofing: dummy(0), LanguageDetected: dummy(false),
  SpellingChecked: dummy(true), GrammarChecked: dummy(true), Orientation: dummy(0), CombineCharacters: dummy(false), DisableCharacterSpaceGrid: dummy(false),
  HorizontalInVertical: dummy(0), TwoLinesInOne: dummy(0), ShowAll: dummy(false), FitTextWidth: dummy(0), Kana: dummy(0), CharacterWidth: dummy(0),
  EmphasisMark: dummy(0), ID: dummy(''), IsEndOfRowMark: ro(function (this: RangeBase) { return this.information(31); }),
  Find: ro(function (this: RangeBase) { return this.find; }),
  Duplicate: ro(function (this: RangeBase) { return this.dup(); }),
  Information: ro(function (this: RangeBase, a) { return this.information(num(a, 0, 0)); }, ['Type']),
  InRange: method(['Range'], function (this: RangeBase, a) { return this.inRange(a.get(0)); }),
  InStory: method(['Range'], function (this: RangeBase, a) { const o = a.get(0); return o instanceof RangeBase && o.story() === this.story(); }),
  IsEqual: method(['Range'], function (this: RangeBase, a) {
    const o = a.get(0);
    if (!(o instanceof RangeBase) || o.story() !== this.story()) return false;
    const [s, e] = this.span(); const [os, oe] = o.span();
    return s === os && e === oe;
  }),
  GoTo: method(['What', 'Which', 'Count', 'Name'], function (this: RangeBase, a) { return this.goTo(num(a, 0, 1), num(a, 1, 1), num(a, 2, 1), str(a, 3)); }),
  GoToNext: method(['What'], function (this: RangeBase, a) { return this.goTo(num(a, 0, 1), 2, 1, ''); }),
  GoToPrevious: method(['What'], function (this: RangeBase, a) { return this.goTo(num(a, 0, 1), 3, 1, ''); }),
  ComputeStatistics: method(['Statistic', 'IncludeFootnotesAndEndnotes'], function (this: RangeBase, a) { return this.computeStatistics(num(a, 0, 0)); }),
  CheckSpelling: method([], function () {}), CheckGrammar: method([], function () {}), CheckSynonyms: method([], function () {}),
  GetSpellingSuggestions: method([], function () { return new coll.EmptyCollection('SpellingSuggestions'); }),
  SpellingErrors: ro(() => new coll.EmptyCollection('ProofreadingErrors')),
  GrammaticalErrors: ro(() => new coll.EmptyCollection('ProofreadingErrors')),
  Revisions: ro(() => new coll.RevisionsStub()),
  Comments: ro(function (this: RangeBase) { return new coll.CommentsObj(this.ctx); }),
  ContentControls: ro(() => new coll.EmptyCollection('ContentControls')),
  FormFields: ro(() => new coll.EmptyCollection('FormFields')),
  Frames: ro(() => new coll.EmptyCollection('Frames')),
  ShapeRange: ro(() => new coll.EmptyCollection('ShapeRange')),
  OMaths: ro(() => new coll.EmptyCollection('OMaths')),
  Paragraphs: ro(function (this: RangeBase) { return new coll.ParagraphsObj(this.dup()); }),
  Words: ro(function (this: RangeBase) { return new coll.UnitListObj(this.dup(), wdWord, 'Words'); }),
  Characters: ro(function (this: RangeBase) { return new coll.UnitListObj(this.dup(), wdCharacter, 'Characters'); }),
  Sentences: ro(function (this: RangeBase) { return new coll.UnitListObj(this.dup(), wdSentence, 'Sentences'); }),
  Tables: ro(function (this: RangeBase) { return new coll.TablesObj(this.ctx, this.story(), this.dup()); }),
  Cells: ro(function (this: RangeBase) { return coll.cellsOfRange(this); }),
  Rows: ro(function (this: RangeBase) { return coll.rowsOfRange(this); }),
  Columns: ro(function (this: RangeBase) { return coll.columnsOfRange(this); }),
  Bookmarks: ro(function (this: RangeBase) { return new coll.BookmarksObj(this.ctx, this.dup()); }),
  Fields: ro(function (this: RangeBase) { return new coll.FieldsObj(this.ctx, this.story(), this.dup()); }),
  Hyperlinks: ro(function (this: RangeBase) { return new coll.HyperlinksObj(this.ctx, this.story(), this.dup()); }),
  InlineShapes: ro(function (this: RangeBase) { return new coll.InlineShapesObj(this.ctx, this.story(), this.dup()); }),
  Footnotes: ro(function (this: RangeBase) { return new coll.FootnotesObj(this.ctx, 'footnote', this.dup()); }),
  Endnotes: ro(function (this: RangeBase) { return new coll.FootnotesObj(this.ctx, 'endnote', this.dup()); }),
  Sections: ro(function (this: RangeBase) { return new coll.SectionsObj(this.ctx, this.dup()); }),
  ListFormat: ro(function (this: RangeBase) { return new coll.ListFormatObj(this.dup()); }),
  ListParagraphs: ro(function (this: RangeBase) { return new coll.ParagraphsObj(this.dup(), true); }),
  ListStyle: ro(() => null),
  ConvertToTable: method(['Separator', 'NumRows', 'NumColumns', 'InitialColumnWidth', 'Format', 'ApplyBorders', 'ApplyShading', 'ApplyFont', 'ApplyColor', 'ApplyHeadingRows', 'ApplyLastRow', 'ApplyFirstColumn', 'ApplyLastColumn', 'AutoFit', 'AutoFitBehavior', 'DefaultTableBehavior'],
    function (this: RangeBase, a) { return coll.convertToTable(this, a.has(0) ? deobj(a.get(0)) : 1, num(a, 1, 0), num(a, 2, 0)); }),
  Sort: method(['ExcludeHeader', 'FieldNumber', 'SortFieldType', 'SortOrder'], function (this: RangeBase, a) { coll.sortParagraphs(this, a.has(0) ? toBool(a.get(0)) : false, num(a, 3, 0) === 1); }),
  SortAscending: method([], function (this: RangeBase) { coll.sortParagraphs(this, false, false); }),
  SortDescending: method([], function (this: RangeBase) { coll.sortParagraphs(this, false, true); }),
  Relocate: method(['Direction'], function () {}),
  TextRetrievalMode: ro(() => new coll.TextRetrievalModeObj()),
  NextStoryRange: ro(function (this: RangeBase) { return coll.nextStoryRange(this); }),
  Document: ro(function (this: RangeBase) { return this.docObj; }),
  Application: ro(function (this: RangeBase) { return this.app?.appObj ?? null; }),
  Creator: ro(() => 1297307460),
  Parent: ro(function (this: RangeBase) { return this.docObj; }),
  XML: ro(function () { return ''; }),
  WordOpenXML: ro(function () { return ''; }),
}, 'Text');

// ------------------------------------------------------------------ Range

export class RangeObj extends RangeBase {
  live: LivePos;
  ws = 0;
  we = 0;
  constructor(ctx: DocContext, public st: Story, s: number, e: number) {
    super(ctx);
    this.live = new LivePos(st, 0, 0);
    this.setSpan(s, e);
  }
  static fromPM(ctx: DocContext, story: Story, from: number, to: number): RangeObj {
    const r = new RangeObj(ctx, story, 0, 0);
    const m = story.map;
    r.ws = m.fromPM(from);
    r.we = Math.max(r.ws, m.fromPM(to));
    r.live.set(from, Math.max(from, to));
    return r;
  }
  get className() { return 'Range'; }
  story() { return this.st; }
  span(): [number, number] {
    if (this.live.ver !== this.st.version) {
      const [a, b] = this.live.w;
      this.ws = a; this.we = Math.max(a, b);
    }
    const len = this.st.map.length;
    if (this.we > len) this.we = len;
    if (this.ws > this.we) this.ws = this.we;
    return [this.ws, this.we];
  }
  setSpan(s: number, e: number) {
    const m = this.st.map;
    s = Math.max(0, Math.min(Math.round(s), m.length));
    e = Math.max(0, Math.min(Math.round(e), m.length));
    if (e < s) e = s;
    this.ws = s; this.we = e;
    const from = m.toPM(s, 'start');
    this.live.set(from, e === s ? from : Math.max(from, m.toPMLiveEnd(e)));
  }
}

export { MISSING, toDate };
