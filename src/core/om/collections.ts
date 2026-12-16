/**
 * Collections and small objects hanging off Range/Document: Paragraphs, Words, Characters,
 * Sentences, Bookmarks, Fields, Hyperlinks, InlineShapes, Footnotes, ListFormat …
 * Tables live in tables.ts and sections/headers in sections.ts (re-exported here).
 */
import { Node as PMNode, Mark } from 'prosemirror-model';
import { ComObject, defineMembers, ro, rw, method, dummy, Args } from '../vba/com';
import { toNumber, toStr, toBool, deobj, nowDate, LOCALE, VbDate, toDate } from '../vba/values';
import { vbFormat } from '../vba/format';
import { schema } from '../model/schema';
import { ListCounter, toRoman, toLetters } from '../model/numbering';
import { Bookmark } from '../model/document';
import { DocContext, Story, LivePos, ParaSeg, textMapOf } from './story';
import { deletionOps, applyDeletions, marksForReplace } from './edit';
import { ParagraphFormatObj, RangeParaTarget, RangeFontTarget, FontObj, BordersObj } from './format';
import { UNDEFINED, wdError } from './constants';
import { StyleObj } from './styleobj';
import { RangeObj, RangeBase, SpanSource, wordDatePicture, defaultDatePicture, wdParagraph } from './range';
import { pageOfW, pageCount } from './layout';
import { sectionAt, sectionsOf } from './sections';

export * from './tables';
export * from './sections';

const num = (a: Args, i: number, def: number) => (a.has(i) ? toNumber(a.get(i)) : def);
const str = (a: Args, i: number, def = '') => (a.has(i) ? toStr(a.get(i)) : def);

function indexArg(a: Args): any { return deobj(a.get(0)); }
function pick<T>(list: T[], i: any): T {
  const n = toNumber(i);
  if (!Number.isFinite(n) || n < 1 || n > list.length || Math.floor(n) !== n) throw wdError(5941);
  return list[n - 1];
}

// ------------------------------------------------------------------ misc stubs

export class EmptyCollection extends ComObject {
  constructor(public name: string) { super(); }
  get className() { return this.name; }
  $enum() { return []; }
}
defineMembers(EmptyCollection, {
  Count: ro(() => 0),
  Item: ro(() => { throw wdError(5941); }, ['Index']),
  Add: method([], () => { throw wdError(4198); }),
}, 'Item');

export class RevisionsStub extends ComObject {
  get className() { return 'Revisions'; }
  $enum() { return []; }
}
defineMembers(RevisionsStub, {
  Count: ro(() => 0),
  Item: ro(() => { throw wdError(5941); }, ['Index']),
  AcceptAll: method([], () => {}), RejectAll: method([], () => {}),
}, 'Item');

class CommentObj extends ComObject {
  constructor(public scope: RangeObj, public text: string, public author: string) { super(); }
  get className() { return 'Comment'; }
}
defineMembers(CommentObj, {
  Scope: ro(function (this: CommentObj) { return this.scope; }),
  Range: ro(function (this: CommentObj) { return { Text: this.text } as any; }),
  Author: rw(function (this: CommentObj) { return this.author; }, function (this: CommentObj, v) { this.author = toStr(v); }),
  Initial: dummy(''), Date: ro(() => nowDate()), Done: dummy(false),
  Delete: method([], function (this: CommentObj) { const l = (this.scope.ctx as any).comments as CommentObj[]; const i = l.indexOf(this); if (i >= 0) l.splice(i, 1); }),
});
export class CommentsObj extends ComObject {
  constructor(public ctx: DocContext) { super(); if (!(ctx as any).comments) (ctx as any).comments = []; }
  get className() { return 'Comments'; }
  list(): CommentObj[] { return (this.ctx as any).comments; }
  $enum() { return [...this.list()]; }
}
defineMembers(CommentsObj, {
  Count: ro(function (this: CommentsObj) { return this.list().length; }),
  Item: ro(function (this: CommentsObj, a) { return pick(this.list(), a.get(0)); }, ['Index']),
  Add: method(['Range', 'Text'], function (this: CommentsObj, a) {
    const r = a.get(0) as RangeObj;
    const c = new CommentObj(r instanceof RangeBase ? r.dup() : r, str(a, 1), this.ctx.om?.app?.userName ?? '');
    this.list().push(c);
    return c;
  }),
  ShowBy: dummy(''),
}, 'Item');

export class TextRetrievalModeObj extends ComObject {
  get className() { return 'TextRetrievalMode'; }
}
defineMembers(TextRetrievalModeObj, { IncludeHiddenText: dummy(false), IncludeFieldCodes: dummy(false), ViewType: dummy(3), Duplicate: ro(function (this: any) { return this; }) });

// ------------------------------------------------------------------ paragraphs

export class ParagraphObj extends ParagraphFormatObj {
  live: LivePos;
  constructor(public ctx: DocContext, public st: Story, pm: number) {
    super(null as any);
    this.live = new LivePos(st, pm, pm, -1, -1);
    this.t = new RangeParaTarget(st, () => this.span(), () => ctx.wd.styles);
  }
  get className() { return 'Paragraph'; }
  seg() { this.live.sync(); const m = this.st.map; return m.segAt(m.fromPM(this.live.from)); }
  span(): [number, number] { const s = this.seg(); return [s.w, s.w + s.len + 1]; }
  range(): RangeObj { const [s, e] = this.span(); return new RangeObj(this.ctx, this.st, s, e); }
}
const segPM = (s: { pm: number }) => s.pm;
defineMembers(ParagraphObj, {
  Range: ro(function (this: ParagraphObj) { return this.range(); }),
  Format: rw(function (this: ParagraphObj) { return new ParagraphFormatObj(this.t, () => this.range().getStyle()); }, function (this: ParagraphObj, v) { this.range().$invoke('let', 'ParagraphFormat', [], null, v); }),
  Style: rw(function (this: ParagraphObj) {
    const seg = this.seg();
    const st = this.ctx.wd.styles;
    const d = st.get(seg.kind === 'para' ? seg.node.attrs.styleId : null) || st.get(st.defaultParagraphStyleId());
    const owner = this.ctx.om?.styleOwner;
    return d && owner ? new StyleObj(owner, d) : d?.name ?? '';
  }, function (this: ParagraphObj, v) { this.range().setStyle(v); }),
  Next: method(['Count'], function (this: ParagraphObj, a) {
    const n = num(a, 0, 1);
    const m = this.st.map;
    const seg = m.segs[this.seg().index + n];
    return seg ? new ParagraphObj(this.ctx, this.st, segPM(seg)) : null;
  }),
  Previous: method(['Count'], function (this: ParagraphObj, a) {
    const n = num(a, 0, 1);
    const m = this.st.map;
    const seg = m.segs[this.seg().index - n];
    return seg ? new ParagraphObj(this.ctx, this.st, segPM(seg)) : null;
  }),
  OutlineLevel: rw(function (this: ParagraphObj) { const v = this.t.getPara('outlineLvl'); return v == null || v === UNDEFINED ? 10 : v + 1; }, function () {}),
  ParaID: ro(function (this: ParagraphObj) { return this.seg().index + 1; }),
  TextID: ro(() => 0), ID: dummy(''), IsStyleSeparator: ro(() => false),
  OpenUp: method([], function (this: ParagraphObj) { this.t.setPara({ spBefore: 240 }); }),
  CloseUp: method([], function (this: ParagraphObj) { this.t.setPara({ spBefore: 0 }); }),
  OpenOrCloseUp: method([], function (this: ParagraphObj) { const v = this.t.getPara('spBefore'); this.t.setPara({ spBefore: v ? 0 : 240 }); }),
  TabIndent: method(['Count'], function (this: ParagraphObj, a) { const v = this.t.getPara('indLeft') || 0; this.t.setPara({ indLeft: Math.max(0, v + 720 * num(a, 0, 1)) }); }),
  TabHangingIndent: method(['Count'], function (this: ParagraphObj, a) { const v = this.t.getPara('indFirst') || 0; this.t.setPara({ indFirst: v - 720 * num(a, 0, 1) }); }),
  SelectNumber: method([], function (this: ParagraphObj) { this.range().$invoke('call', 'Select'); }),
  DropCap: ro(() => null),
  Application: ro(function (this: ParagraphObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: ParagraphObj) { return this.ctx.om; }),
});

export class ParagraphsObj extends ParagraphFormatObj {
  constructor(public src: SpanSource, public listOnly = false) {
    super(new RangeParaTarget(src.story(), () => src.span(), () => src.ctx.wd.styles));
  }
  get className() { return this.listOnly ? 'ListParagraphs' : 'Paragraphs'; }
  segs() {
    const story = this.src.story();
    const m = story.map;
    const [s, e] = this.src.span();
    const i0 = m.segIndexAt(s);
    const i1 = e > s ? m.segIndexAt(e - 1) + 1 : i0 + 1;
    let out = m.segs.slice(i0, i1);
    if (this.listOnly) {
      const wd = this.src.ctx.wd;
      out = out.filter((x) => x.kind === 'para' && effectiveNum(wd, x.node).numId);
    }
    return out;
  }
  item(i: any): ParagraphObj { return new ParagraphObj(this.src.ctx, this.src.story(), segPM(pick(this.segs(), i))); }
  range(): RangeObj { const [s, e] = this.src.span(); return new RangeObj(this.src.ctx, this.src.story(), s, e); }
  $enum() { const st = this.src.story(); return this.segs().map((x) => new ParagraphObj(this.src.ctx, st, segPM(x))); }
}
defineMembers(ParagraphsObj, {
  Count: ro(function (this: ParagraphsObj) { return this.segs().length; }),
  Item: ro(function (this: ParagraphsObj, a) { return this.item(a.get(0)); }, ['Index']),
  First: ro(function (this: ParagraphsObj) { return this.item(1); }),
  Last: ro(function (this: ParagraphsObj) { return this.item(this.segs().length); }),
  Add: method(['Range'], function (this: ParagraphsObj, a) {
    const ctx = this.src.ctx;
    const story = this.src.story();
    const r = a.get(0);
    if (r instanceof RangeBase) {
      const [s] = r.span();
      const rr = new RangeObj(ctx, r.story(), s, s);
      rr.insertBefore('\r');
      return new ParagraphObj(ctx, r.story(), r.story().map.toPM(s));
    }
    const m = story.map;
    const rr = new RangeObj(ctx, story, m.length, m.length);
    rr.insertAfter('\r');
    const nm = story.map;
    const last = nm.segs[nm.segs.length - 1];
    return new ParagraphObj(ctx, story, last.pm);
  }),
  Format: rw(function (this: ParagraphsObj) { return new ParagraphFormatObj(this.t); }, function (this: ParagraphsObj, v) { this.range().$invoke('let', 'ParagraphFormat', [], null, v); }),
  Style: rw(function (this: ParagraphsObj) { return this.range().getStyle(); }, function (this: ParagraphsObj, v) { this.range().setStyle(v); }),
  OutlinePromote: method([], function () {}), OutlineDemote: method([], function () {}),
  OpenUp: method([], function (this: ParagraphsObj) { this.t.setPara({ spBefore: 240 }); }),
  CloseUp: method([], function (this: ParagraphsObj) { this.t.setPara({ spBefore: 0 }); }),
  TabIndent: method(['Count'], function (this: ParagraphsObj, a) { const v = this.t.getPara('indLeft'); this.t.setPara({ indLeft: Math.max(0, (v === UNDEFINED ? 0 : v || 0) + 720 * num(a, 0, 1)) }); }),
  Application: ro(function (this: ParagraphsObj) { return this.src.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: ParagraphsObj) { return this.src.ctx.om; }),
}, 'Item');

// ------------------------------------------------------------------ words / characters / sentences

export class UnitListObj extends ComObject {
  constructor(public src: SpanSource, public unit: number, public name: string) { super(); }
  get className() { return this.name; }
  bounds(): { starts: number[] | null; i0: number; i1: number; s: number; e: number; len: number } {
    const m = this.src.story().map;
    const [s, e] = this.src.span();
    if (this.unit === 1) return { starts: null, i0: s, i1: e > s ? e : Math.min(s + 1, m.length), s, e, len: m.length };
    const starts = this.unit === 2 ? m.wordStarts() : m.sentenceStarts();
    const lastLE = (v: number) => { let lo = 0, hi = starts.length - 1, ans = 0; while (lo <= hi) { const mid = (lo + hi) >> 1; if (starts[mid] <= v) { ans = mid; lo = mid + 1; } else hi = mid - 1; } return ans; };
    const i0 = lastLE(Math.min(s, m.length - 1));
    let i1 = i0 + 1;
    if (e > s) { i1 = lastLE(e - 1) + 1; }
    return { starts, i0, i1, s, e, len: m.length };
  }
  count() { const b = this.bounds(); return Math.max(0, b.i1 - b.i0); }
  item(i: any): RangeObj {
    const b = this.bounds();
    const n = toNumber(i);
    if (n < 1 || n > b.i1 - b.i0 || Math.floor(n) !== n) throw wdError(5941);
    const story = this.src.story();
    if (!b.starts) return new RangeObj(this.src.ctx, story, b.i0 + n - 1, b.i0 + n);
    const a = b.starts[b.i0 + n - 1];
    const z = b.starts[b.i0 + n] ?? b.len;
    return new RangeObj(this.src.ctx, story, a, z);
  }
  $enum() { const c = this.count(); const out: RangeObj[] = []; for (let i = 1; i <= c; i++) out.push(this.item(i)); return out; }
}
defineMembers(UnitListObj, {
  Count: ro(function (this: UnitListObj) { return this.count(); }),
  Item: ro(function (this: UnitListObj, a) { return this.item(a.get(0)); }, ['Index']),
  First: ro(function (this: UnitListObj) { return this.item(1); }),
  Last: ro(function (this: UnitListObj) { return this.item(this.count()); }),
  Application: ro(function (this: UnitListObj) { return this.src.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: UnitListObj) { return this.src.ctx.om; }),
}, 'Item');

// ------------------------------------------------------------------ bookmarks

const BM_NAME = /^[_\p{L}][\p{L}\p{N}_]{0,39}$/u;

export function findBookmark(ctx: DocContext, name: string): Bookmark | undefined {
  const k = name.toLowerCase();
  return ctx.wd.bookmarks.find((b) => b.name.toLowerCase() === k);
}

export class BookmarkObj extends ComObject {
  constructor(public ctx: DocContext, public bm: Bookmark) { super(); }
  get className() { return 'Bookmark'; }
  alive() { if (!this.ctx.wd.bookmarks.includes(this.bm)) throw wdError(5825); return this.bm; }
  w(): [number, number] { const b = this.alive(); const m = this.ctx.main.map; return [m.fromPM(b.from), m.fromPM(b.to)]; }
  setW(s: number, e: number) {
    const b = this.alive();
    const m = this.ctx.main.map;
    s = Math.max(0, Math.min(s, m.length)); e = Math.max(s, Math.min(e, m.length));
    b.from = m.toPM(s, 'start'); b.to = e === s ? b.from : Math.max(b.from, m.toPM(e, 'end'));
  }
}
defineMembers(BookmarkObj, {
  Name: ro(function (this: BookmarkObj) { return this.bm.name; }),
  Range: ro(function (this: BookmarkObj) { const [s, e] = this.w(); return new RangeObj(this.ctx, this.ctx.main, s, e); }),
  Start: rw(function (this: BookmarkObj) { return this.w()[0]; }, function (this: BookmarkObj, v) { const [, e] = this.w(); const n = toNumber(v); this.setW(n, Math.max(n, e)); }),
  End: rw(function (this: BookmarkObj) { return this.w()[1]; }, function (this: BookmarkObj, v) { const [s] = this.w(); const n = toNumber(v); this.setW(Math.min(s, n), n); }),
  Empty: ro(function (this: BookmarkObj) { const [s, e] = this.w(); return s === e; }),
  Column: ro(() => false),
  StoryType: ro(() => 1),
  Delete: method([], function (this: BookmarkObj) { this.alive(); this.ctx.wd.bookmarks = this.ctx.wd.bookmarks.filter((b) => b !== this.bm); }),
  Select: method([], function (this: BookmarkObj) { const [s, e] = this.w(); this.ctx.selectW(this.ctx.main, s, e); }),
  Copy: method(['Name'], function (this: BookmarkObj, a) {
    const b = this.alive();
    const name = str(a, 0);
    if (!BM_NAME.test(name)) throw wdError(5828);
    this.ctx.wd.bookmarks = this.ctx.wd.bookmarks.filter((x) => x.name.toLowerCase() !== name.toLowerCase());
    const nb = { name, from: b.from, to: b.to };
    this.ctx.wd.bookmarks.push(nb);
    return new BookmarkObj(this.ctx, nb);
  }),
  Application: ro(function (this: BookmarkObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: BookmarkObj) { return this.ctx.om; }),
});

export class BookmarksObj extends ComObject {
  constructor(public ctx: DocContext, public src: SpanSource | null) { super(); }
  get className() { return 'Bookmarks'; }
  list(): Bookmark[] {
    const ctx = this.ctx;
    const showHidden = !!(ctx as any).showHiddenBookmarks;
    let l = ctx.wd.bookmarks.filter((b) => showHidden || !b.name.startsWith('_'));
    if (this.src) {
      if (this.src.story() !== ctx.main) return [];
      const [s, e] = this.src.span();
      const m = ctx.main.map;
      l = l.filter((b) => { const bs = m.fromPM(b.from), be = m.fromPM(b.to); return bs <= e && be >= s && !(be === s && e > s && bs < s) && !(bs === e && e > s && be > e); });
      return l.sort((a, b) => a.from - b.from || a.to - b.to);
    }
    if ((ctx as any).bookmarkSorting === 1) return l.sort((a, b) => a.from - b.from || a.to - b.to);
    return l.sort((a, b) => (a.name.toLowerCase() < b.name.toLowerCase() ? -1 : a.name.toLowerCase() > b.name.toLowerCase() ? 1 : 0));
  }
  $enum() { return this.list().map((b) => new BookmarkObj(this.ctx, b)); }
}
defineMembers(BookmarksObj, {
  Count: ro(function (this: BookmarksObj) { return this.list().length; }),
  Item: ro(function (this: BookmarksObj, a) {
    const v = indexArg(a);
    if (typeof v === 'string') {
      const b = this.list().find((x) => x.name.toLowerCase() === v.toLowerCase()) || (this.src ? undefined : findBookmark(this.ctx, v));
      if (!b) throw wdError(5941);
      return new BookmarkObj(this.ctx, b);
    }
    return new BookmarkObj(this.ctx, pick(this.list(), v));
  }, ['Index']),
  Exists: method(['Name'], function (this: BookmarksObj, a) {
    const n = str(a, 0).toLowerCase();
    return (this.src ? this.list() : this.ctx.wd.bookmarks).some((b) => b.name.toLowerCase() === n);
  }),
  Add: method(['Name', 'Range'], function (this: BookmarksObj, a) {
    const name = str(a, 0);
    if (!BM_NAME.test(name)) throw wdError(5828);
    const ctx = this.ctx;
    let r: any = a.has(1) ? a.get(1) : null;
    let s: number, e: number;
    if (r instanceof RangeBase) {
      if (r.story() !== ctx.main) throw wdError(4605, 'Bookmarks are supported in the main text only.');
      [s, e] = r.span();
    } else if (this.src && this.src.story() === ctx.main) [s, e] = this.src.span();
    else { const sel = ctx.selW(); if (sel.story !== ctx.main) throw wdError(4605); s = sel.s; e = sel.e; }
    ctx.wd.bookmarks = ctx.wd.bookmarks.filter((b) => b.name.toLowerCase() !== name.toLowerCase());
    const m = ctx.main.map;
    const from = m.toPM(s, 'start');
    const bm = { name, from, to: e === s ? from : Math.max(from, m.toPM(e, 'end')) };
    ctx.wd.bookmarks.push(bm);
    void r;
    return new BookmarkObj(ctx, bm);
  }),
  ShowHidden: rw(function (this: BookmarksObj) { return !!(this.ctx as any).showHiddenBookmarks; }, function (this: BookmarksObj, v) { (this.ctx as any).showHiddenBookmarks = toBool(v); }),
  DefaultSorting: rw(function (this: BookmarksObj) { return (this.ctx as any).bookmarkSorting ?? 0; }, function (this: BookmarksObj, v) { (this.ctx as any).bookmarkSorting = toNumber(v); }),
  Application: ro(function (this: BookmarksObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: BookmarksObj) { return this.ctx.om; }),
}, 'Item');

// ------------------------------------------------------------------ fields

const FIELD_TYPES: Record<string, number> = {
  '': -1, REF: 3, FTNREF: 5, SET: 6, IF: 7, INDEX: 8, TC: 9, STYLEREF: 10, RD: 11, SEQ: 12, TOC: 13, INFO: 14, TITLE: 15,
  SUBJECT: 16, AUTHOR: 17, KEYWORDS: 18, COMMENTS: 19, LASTSAVEDBY: 20, CREATEDATE: 21, SAVEDATE: 22, PRINTDATE: 23,
  REVNUM: 24, EDITTIME: 25, NUMPAGES: 26, NUMWORDS: 27, NUMCHARS: 28, FILENAME: 29, TEMPLATE: 30, DATE: 31, TIME: 32,
  PAGE: 33, '=': 34, QUOTE: 35, INCLUDE: 36, PAGEREF: 37, ASK: 38, FILLIN: 39, DATA: 40, NEXT: 41, NEXTIF: 42,
  SKIPIF: 43, MERGEREC: 44, DDE: 45, DDEAUTO: 46, GLOSSARY: 47, PRINT: 48, EQ: 49, GOTOBUTTON: 50, MACROBUTTON: 51,
  AUTONUMOUT: 52, AUTONUMLGL: 53, AUTONUM: 54, IMPORT: 55, LINK: 56, SYMBOL: 57, EMBED: 58, MERGEFIELD: 59,
  USERNAME: 60, USERINITIALS: 61, USERADDRESS: 62, BARCODE: 63, DOCVARIABLE: 64, SECTION: 65, SECTIONPAGES: 66,
  INCLUDEPICTURE: 67, INCLUDETEXT: 68, FILESIZE: 69, FORMTEXT: 70, FORMCHECKBOX: 71, NOTEREF: 72, TOA: 73, TA: 74,
  MERGESEQ: 75, PRIVATE: 77, DATABASE: 78, AUTOTEXT: 79, COMPARE: 80, ADDIN: 81, FORMDROPDOWN: 83, ADVANCE: 84,
  DOCPROPERTY: 85, CONTROL: 87, HYPERLINK: 88, AUTOTEXTLIST: 89, LISTNUM: 90, HTMLCONTROL: 91, BIDIOUTLINE: 92,
  ADDRESSBLOCK: 93, GREETINGLINE: 94, SHAPE: 95, CITATION: 96, BIBLIOGRAPHY: 97, MERGEBARCODE: 98, DISPLAYBARCODE: 99,
};
const FIELD_NAMES: Record<number, string> = Object.fromEntries(Object.entries(FIELD_TYPES).map(([k, v]) => [v, k]));

/** Split a field code into keyword, arguments and switches. */
export function parseFieldCode(code: string): { kw: string; args: string[]; sw: Map<string, string[]> } {
  const toks: string[] = [];
  const re = /"((?:[^"\\]|\\.)*)"|(\\[*@#!a-zA-Z]+)|([^\s"]+)/g;
  let m: RegExpExecArray | null;
  const t = code.trim();
  if (t.startsWith('=')) return { kw: '=', args: [t.slice(1).replace(/\\[#*@].*$/, '').trim()], sw: switchesOf(t) };
  while ((m = re.exec(t))) toks.push(m[1] !== undefined ? '\u0001' + m[1].replace(/\\(.)/g, '$1') : m[0]);
  const kw = (toks.shift() || '').replace(/^\u0001/, '').toUpperCase();
  const args: string[] = [];
  const sw = new Map<string, string[]>();
  let cur: string | null = null;
  for (const tok of toks) {
    if (!tok.startsWith('\u0001') && tok.startsWith('\\')) { cur = tok.toLowerCase(); if (!sw.has(cur)) sw.set(cur, []); continue; }
    const v = tok.replace(/^\u0001/, '');
    if (cur && sw.get(cur)!.length === 0 && cur !== '\\h' && cur !== '\\p' && cur !== '\\r') { sw.get(cur)!.push(v); cur = null; continue; }
    args.push(v);
    cur = null;
  }
  return { kw, args, sw };
}
function switchesOf(t: string): Map<string, string[]> {
  const sw = new Map<string, string[]>();
  const re = /(\\[*@#])\s*(?:"([^"]*)"|(\S+))/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(t))) sw.set(m[1], [m[2] ?? m[3]]);
  return sw;
}

function applyFormatSwitches(text: string, sw: Map<string, string[]>, numeric?: number): string {
  const pic = sw.get('\\#')?.[0];
  if (pic !== undefined && numeric !== undefined) text = vbFormat(numeric, pic.replace(/x/g, '#'));
  for (const f of sw.get('\\*') || []) {
    switch (f.toLowerCase()) {
      case 'upper': text = text.toLocaleUpperCase(); break;
      case 'lower': text = text.toLocaleLowerCase(); break;
      case 'caps': text = text.replace(/(^|\s)(\p{L})/gu, (_, a, b) => a + b.toLocaleUpperCase()); break;
      case 'firstcap': text = text.charAt(0).toLocaleUpperCase() + text.slice(1); break;
      case 'roman': if (numeric !== undefined) text = toRoman(numeric).toLowerCase(); break;
      case 'roman_upper': break;
      case 'alphabetic': if (numeric !== undefined) text = f === 'ALPHABETIC' ? toLetters(numeric).toUpperCase() : toLetters(numeric).toLowerCase(); break;
      case 'arabic': if (numeric !== undefined) text = String(numeric); break;
      case 'ordinal': if (numeric !== undefined) text = numeric + (LOCALE.tag.startsWith('tr') ? '.' : ([, 'st', 'nd', 'rd'][numeric % 100 > 10 && numeric % 100 < 14 ? 0 : numeric % 10] || 'th')); break;
      default: break;
    }
    if (f === 'ROMAN' && numeric !== undefined) text = toRoman(numeric);
  }
  return text;
}

/** Evaluate a simple field formula (= expression). */
function evalFormula(expr: string, ctx: DocContext, cellCtx: { above: number[]; left: number[]; below: number[]; right: number[] } | null): number {
  let i = 0;
  const s = expr.replace(/\s+/g, '');
  const peek = () => s[i];
  const fail = () => { throw new Error('Syntax Error'); };
  const listArg = (name: string): number[] => {
    const u = name.toUpperCase();
    if (cellCtx && (u === 'ABOVE' || u === 'LEFT' || u === 'BELOW' || u === 'RIGHT')) return (cellCtx as any)[u.toLowerCase()];
    const bm = findBookmark(ctx, name);
    if (bm) { const m = ctx.main.map; const t = m.text(m.fromPM(bm.from), m.fromPM(bm.to)); const v = parseFloat(t.replace(/[^\d.,-]/g, '').replace(',', '.')); return isNaN(v) ? [] : [v]; }
    return [];
  };
  const primary = (): number[] => {
    if (peek() === '(') { i++; const v = expr0(); if (peek() !== ')') fail(); i++; return [v]; }
    if (peek() === '-') { i++; return primary().map((x) => -x); }
    const mNum = /^\d+(?:[.,]\d+)?%?/.exec(s.slice(i));
    if (mNum) { i += mNum[0].length; let v = parseFloat(mNum[0].replace(',', '.')); if (mNum[0].endsWith('%')) v /= 100; return [v]; }
    const mId = /^[A-Za-z_][A-Za-z0-9_]*/.exec(s.slice(i));
    if (!mId) fail();
    i += mId![0].length;
    const name = mId![0].toUpperCase();
    if (peek() === '(') {
      i++;
      const vals: number[] = [];
      while (peek() !== ')') {
        const m2 = /^(ABOVE|BELOW|LEFT|RIGHT)\b/i.exec(s.slice(i));
        if (m2) { i += m2[0].length; vals.push(...listArg(m2[0])); }
        else vals.push(expr0());
        if (peek() === ',' || peek() === ';') i++;
        else if (peek() !== ')') fail();
      }
      i++;
      switch (name) {
        case 'SUM': return [vals.reduce((a, b) => a + b, 0)];
        case 'AVERAGE': return [vals.length ? vals.reduce((a, b) => a + b, 0) / vals.length : 0];
        case 'MIN': return [Math.min(...vals)];
        case 'MAX': return [Math.max(...vals)];
        case 'PRODUCT': return [vals.reduce((a, b) => a * b, 1)];
        case 'COUNT': return [vals.length];
        case 'ABS': return [Math.abs(vals[0] ?? 0)];
        case 'INT': return [Math.trunc(vals[0] ?? 0)];
        case 'ROUND': { const f = Math.pow(10, vals[1] ?? 0); return [Math.round((vals[0] ?? 0) * f) / f]; }
        case 'MOD': return [(vals[0] ?? 0) % (vals[1] ?? 1)];
        case 'SIGN': return [Math.sign(vals[0] ?? 0)];
        case 'NOT': return [vals[0] ? 0 : 1];
        case 'AND': return [vals.every(Boolean) ? 1 : 0];
        case 'OR': return [vals.some(Boolean) ? 1 : 0];
        case 'IF': return [vals[0] ? vals[1] ?? 0 : vals[2] ?? 0];
        case 'TRUE': return [1];
        case 'FALSE': return [0];
        default: fail();
      }
    }
    if (name === 'TRUE') return [1];
    if (name === 'FALSE') return [0];
    const l = listArg(mId![0]);
    return [l.reduce((a, b) => a + b, 0)];
  };
  const power = (): number => { let v = primary()[0]; while (peek() === '^') { i++; v = Math.pow(v, primary()[0]); } return v; };
  const term = (): number => { let v = power(); while (peek() === '*' || peek() === '/') { const op = s[i++]; const r = power(); v = op === '*' ? v * r : v / r; } return v; };
  const sum = (): number => { let v = term(); while (peek() === '+' || peek() === '-') { const op = s[i++]; const r = term(); v = op === '+' ? v + r : v - r; } return v; };
  const expr0 = (): number => {
    let v = sum();
    const m = /^(<=|>=|<>|=|<|>)/.exec(s.slice(i));
    if (m) { i += m[0].length; const r = sum(); v = ({ '<=': v <= r, '>=': v >= r, '<>': v !== r, '=': v === r, '<': v < r, '>': v > r } as any)[m[0]] ? 1 : 0; }
    return v;
  };
  const v = expr0();
  if (i < s.length) fail();
  return v;
}

function propValue(ctx: DocContext, name: string): string | null {
  const p = ctx.wd.props as any;
  const map: Record<string, string> = { title: 'title', subject: 'subject', author: 'creator', keywords: 'keywords', comments: 'description', lastsavedby: 'lastModifiedBy', 'last author': 'lastModifiedBy', category: 'category', company: 'company', manager: 'manager', template: 'template' };
  const k = map[name.toLowerCase()];
  if (k) return p[k] ?? '';
  const c = [...ctx.wd.customProps.entries()].find(([n]) => n.toLowerCase() === name.toLowerCase());
  return c ? String(c[1]) : null;
}

/** Compute the result of a field; null keeps the current result. */
export function evalField(ctx: DocContext, story: Story, w: number, code: string, seq?: Map<string, number>): string | null {
  const { kw, args, sw } = parseFieldCode(code);
  const wd = ctx.wd;
  const app = ctx.om?.app;
  const date = (d: VbDate, def: string) => vbFormat(d, wordDatePicture(sw.get('\\@')?.[0] || def));
  const parsedDate = (s?: string) => { if (!s) return null; const d = new Date(s); return isNaN(d.getTime()) ? null : toDate(new VbDate((d.getTime() - d.getTimezoneOffset() * 60000) / 86400000 + 25569)); };
  try {
    switch (kw) {
      case 'DATE': return applyFormatSwitches(date(nowDate(), defaultDatePicture()), sw);
      case 'TIME': return applyFormatSwitches(date(nowDate(), LOCALE.time24 ? 'HH:mm' : 'h:mm am/pm'), sw);
      case 'CREATEDATE': { const d = parsedDate(wd.props.created); return d ? date(d, defaultDatePicture() + ' h:mm:ss am/pm') : ''; }
      case 'SAVEDATE': { const d = parsedDate(wd.props.modified); return d ? date(d, defaultDatePicture() + ' h:mm:ss am/pm') : ''; }
      case 'PRINTDATE': return '0/0/0000 0:00:00 AM';
      case 'PAGE': { const n = pageOfW(ctx, story, w); return applyFormatSwitches(String(n), sw, n); }
      case 'NUMPAGES': case 'SECTIONPAGES': { const n = pageCount(ctx); return applyFormatSwitches(String(n), sw, n); }
      case 'SECTION': { const n = story === ctx.main ? sectionAt(ctx, w).index : 1; return applyFormatSwitches(String(n), sw, n); }
      case 'AUTHOR': case 'TITLE': case 'SUBJECT': case 'KEYWORDS': case 'COMMENTS': case 'LASTSAVEDBY':
        if (args[0] !== undefined) {
          const key = ({ AUTHOR: 'creator', TITLE: 'title', SUBJECT: 'subject', KEYWORDS: 'keywords', COMMENTS: 'description', LASTSAVEDBY: 'lastModifiedBy' } as any)[kw];
          (wd.props as any)[key] = args[0];
        }
        return applyFormatSwitches(propValue(ctx, kw === 'LASTSAVEDBY' ? 'lastsavedby' : kw) ?? '', sw);
      case 'FILENAME': return applyFormatSwitches(sw.has('\\p') ? wd.filePath || wd.name || '' : wd.name || ctx.om?.name || '', sw);
      case 'TEMPLATE': return applyFormatSwitches(wd.attachedTemplate || 'Normal.dotm', sw);
      case 'USERNAME': return applyFormatSwitches(args[0] ?? app?.userName ?? '', sw);
      case 'USERINITIALS': return applyFormatSwitches(args[0] ?? app?.userInitials ?? '', sw);
      case 'USERADDRESS': return applyFormatSwitches(args[0] ?? '', sw);
      case 'DOCVARIABLE': {
        const v = [...wd.variables.entries()].find(([n]) => n.toLowerCase() === (args[0] || '').toLowerCase());
        return v ? applyFormatSwitches(v[1], sw) : 'Error! No document variable supplied.';
      }
      case 'DOCPROPERTY': { const v = propValue(ctx, args[0] || ''); return v === null ? 'Error! Unknown document property name.' : applyFormatSwitches(v, sw); }
      case 'NUMWORDS': { const t = ctx.main.map.flat; const n = (t.match(/[^\s\x07\x0b\x0c\x01\x02\x13]+/g) || []).length; return applyFormatSwitches(String(n), sw, n); }
      case 'NUMCHARS': { const n = ctx.main.map.flat.replace(/[\s\x07\x0b\x0c\x01\x02\x13]/g, '').length; return applyFormatSwitches(String(n), sw, n); }
      case 'QUOTE': return applyFormatSwitches(args.join(' '), sw);
      case 'SEQ': {
        if (!seq) return null;
        const id = (args[0] || '').toLowerCase();
        let n = seq.get(id) ?? 0;
        if (sw.has('\\r')) n = parseInt(args[1] ?? '1', 10) || 1;
        else if (!sw.has('\\c')) n++;
        seq.set(id, n);
        if (sw.has('\\h')) return '';
        return applyFormatSwitches(String(n), sw, n);
      }
      case '=': {
        const cellCtx = tableNumbers(ctx, story, w);
        const v = evalFormula(args[0] || '0', ctx, cellCtx);
        const pic = sw.get('\\#')?.[0];
        return pic ? applyFormatSwitches('', sw, v) : applyFormatSwitches(String(Math.round(v * 1e10) / 1e10).replace('.', LOCALE.decimal), sw, v);
      }
      case 'REF': case 'PAGEREF': case 'NOTEREF': {
        const bm = findBookmark(ctx, args[0] || '');
        if (!bm) return 'Error! Reference source not found.';
        const m = ctx.main.map;
        if (kw === 'PAGEREF') return String(pageOfW(ctx, ctx.main, m.fromPM(bm.from)));
        return applyFormatSwitches(m.text(m.fromPM(bm.from), m.fromPM(bm.to)).replace(/[\r\x07]+$/, ''), sw);
      }
      case 'MERGEFIELD': return null;
      default: {
        // a bare bookmark name is a REF field
        if (kw && findBookmark(ctx, kw) && !FIELD_TYPES[kw]) return evalField(ctx, story, w, 'REF ' + code.trim(), seq);
        return null;
      }
    }
  } catch {
    return kw === '=' ? '!Syntax Error' : null;
  }
}

/** Numbers above/left/below/right of a field in a table cell (for =SUM(ABOVE) etc.). */
function tableNumbers(ctx: DocContext, story: Story, w: number) {
  const map = story.map;
  const t = map.innermostTableAt(w);
  if (!t) return null;
  let ri = -1, ci = -1;
  t.rows.forEach((r, i) => r.cells.forEach((c, j) => { if (w >= c.w && w < c.end) { ri = i; ci = j; } }));
  if (ri < 0) return null;
  const val = (r: number, c: number): number | null => {
    const cell = t.rows[r]?.cells[c];
    if (!cell) return null;
    const txt = map.text(cell.w, cell.end).replace(/[\r\x07]/g, '').replace(/[^\d.,-]/g, '');
    if (!txt) return null;
    const v = parseFloat(LOCALE.decimal === ',' ? txt.replace(/\./g, '').replace(',', '.') : txt.replace(/,/g, ''));
    return isNaN(v) ? null : v;
  };
  const collect = (cells: [number, number][]) => { const out: number[] = []; for (const [r, c] of cells) { const v = val(r, c); if (v !== null) out.push(v); } return out; };
  const above: [number, number][] = []; for (let r = ri - 1; r >= 0; r--) above.push([r, ci]);
  const below: [number, number][] = []; for (let r = ri + 1; r < t.rows.length; r++) below.push([r, ci]);
  const left: [number, number][] = []; for (let c = ci - 1; c >= 0; c--) left.push([ri, c]);
  const right: [number, number][] = []; for (let c = ci + 1; c < t.rows[ri].cells.length; c++) right.push([ri, c]);
  return { above: collect(above), below: collect(below), left: collect(left), right: collect(right) };
}

/** Replace Word range [s, e) with a field; returns the field's Word span. */
export function insertField(ctx: DocContext, story: Story, s: number, e: number, code: string, result: string | null): [number, number] {
  const map = story.map;
  const pmFrom = map.toPM(s, 'start');
  const pmTo = map.toPM(e, 'end');
  const marks = marksForReplace(map.doc, pmFrom, pmTo);
  let at = pmFrom;
  const res = result ?? evalField(ctx, story, s, code) ?? '';
  story.transact((tr) => {
    at = applyDeletions(tr, deletionOps(map, s, e), pmFrom);
    tr.insert(at, schema.nodes.field.create({ code, result: res }, null, marks));
  });
  const nm = story.map;
  const w = nm.fromPM(at);
  return [w, w + 1];
}

export class FieldPartObj extends ComObject {
  constructor(public field: FieldObj, public part: 'code' | 'result') { super(); }
  get className() { return 'Range'; }
}
defineMembers(FieldPartObj, {
  Text: rw(function (this: FieldPartObj) {
    const n = this.field.node();
    return this.part === 'code' ? ` ${n.attrs.code.trim()} ` : n.attrs.result;
  }, function (this: FieldPartObj, v) { this.field.setAttrs(this.part === 'code' ? { code: toStr(v).trim() } : { result: toStr(v) }); }),
  Start: ro(function (this: FieldPartObj) { return this.field.w(); }),
  End: ro(function (this: FieldPartObj) { return this.field.w() + 1; }),
  Font: ro(function (this: FieldPartObj) { return this.field.range().$invoke('get', 'Font'); }),
  Bold: rw(function (this: FieldPartObj) { return this.field.range().$invoke('get', 'Bold'); }, function (this: FieldPartObj, v) { this.field.range().$invoke('let', 'Bold', [], null, v); }),
  Italic: rw(function (this: FieldPartObj) { return this.field.range().$invoke('get', 'Italic'); }, function (this: FieldPartObj, v) { this.field.range().$invoke('let', 'Italic', [], null, v); }),
  Select: method([], function (this: FieldPartObj) { this.field.range().$invoke('call', 'Select'); }),
  Fields: ro(function (this: FieldPartObj) { return new EmptyCollection('Fields'); }),
  Duplicate: ro(function (this: FieldPartObj) { return this.field.range(); }),
  Document: ro(function (this: FieldPartObj) { return this.field.ctx.om; }),
}, 'Text');

export class FieldObj extends ComObject {
  live: LivePos;
  locked = false;
  showCodes = false;
  constructor(public ctx: DocContext, public st: Story, pm: number) { super(); this.live = new LivePos(st, pm, pm, 1, 1); }
  get className() { return 'Field'; }
  pos(): number { this.live.sync(); return this.live.from; }
  node(): PMNode {
    const n = this.st.doc.nodeAt(this.pos());
    if (!n || n.type.name !== 'field') throw wdError(5825);
    return n;
  }
  w(): number { return this.st.map.fromPM(this.pos()); }
  range(): RangeObj { const w = this.w(); return new RangeObj(this.ctx, this.st, w, w + 1); }
  setAttrs(a: any) { const n = this.node(); const p = this.pos(); this.st.transact((tr) => tr.setNodeMarkup(p, undefined, { ...n.attrs, ...a }, n.marks)); }
  update(seq?: Map<string, number>): boolean {
    if (this.locked) return true;
    const n = this.node();
    const r = evalField(this.ctx, this.st, this.w(), n.attrs.code, seq);
    if (r !== null && r !== n.attrs.result) this.setAttrs({ result: r });
    return true;
  }
  unlink() {
    const n = this.node();
    const p = this.pos();
    const text = n.attrs.result || '';
    this.st.transact((tr) => { if (text) tr.replaceWith(p, p + 1, schema.text(text, n.marks)); else tr.delete(p, p + 1); });
  }
}
defineMembers(FieldObj, {
  Code: rw(function (this: FieldObj) { return new FieldPartObj(this, 'code'); }, function (this: FieldObj, v) { this.setAttrs({ code: toStr(v && v.$invoke ? v.$invoke('get', 'Text') : v).trim() }); }),
  Result: rw(function (this: FieldObj) { return new FieldPartObj(this, 'result'); }, function (this: FieldObj, v) { this.setAttrs({ result: toStr(v && v.$invoke ? v.$invoke('get', 'Text') : v) }); }),
  Type: ro(function (this: FieldObj) { const kw = parseFieldCode(this.node().attrs.code).kw; return FIELD_TYPES[kw] ?? -1; }),
  Kind: ro(() => 2),
  Index: ro(function (this: FieldObj) { const all = allFields(this.ctx, this.st); return all.indexOf(this.pos()) + 1; }),
  Locked: rw(function (this: FieldObj) { return this.locked; }, function (this: FieldObj, v) { this.locked = toBool(v); }),
  ShowCodes: rw(function (this: FieldObj) { return this.showCodes; }, function (this: FieldObj, v) { this.showCodes = toBool(v); }),
  Update: method([], function (this: FieldObj) { return this.update(seqBefore(this.ctx, this.st, this.pos())); }),
  UpdateSource: method([], function () {}),
  Unlink: method([], function (this: FieldObj) { this.unlink(); }),
  Delete: method([], function (this: FieldObj) { const p = this.pos(); this.node(); this.st.transact((tr) => tr.delete(p, p + 1)); }),
  Select: method([], function (this: FieldObj) { const w = this.w(); this.ctx.selectW(this.st, w, w + 1); }),
  Copy: method([], function (this: FieldObj) { this.range().copy(); }),
  Cut: method([], function (this: FieldObj) { this.range().cut(); }),
  DoClick: method([], function (this: FieldObj) {
    const { kw, args } = parseFieldCode(this.node().attrs.code);
    if (kw === 'HYPERLINK' && args[0]) this.ctx.om?.app?.host?.openUrl?.(args[0]);
    if (kw === 'MACROBUTTON' && args[0]) this.ctx.om?.app?.runMacro?.(args[0]);
  }),
  Data: dummy(''),
  Next: ro(function (this: FieldObj) { const all = allFields(this.ctx, this.st); const i = all.indexOf(this.pos()); return i >= 0 && i + 1 < all.length ? new FieldObj(this.ctx, this.st, all[i + 1]) : null; }),
  Previous: ro(function (this: FieldObj) { const all = allFields(this.ctx, this.st); const i = all.indexOf(this.pos()); return i > 0 ? new FieldObj(this.ctx, this.st, all[i - 1]) : null; }),
  LinkFormat: ro(() => null), OLEFormat: ro(() => null), InlineShape: ro(() => null),
  Application: ro(function (this: FieldObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: FieldObj) { return this.ctx.om; }),
}, 'Code');

function allFields(ctx: DocContext, story: Story, from = 0, to = Infinity): number[] {
  void ctx;
  const out: number[] = [];
  story.doc.descendants((n, pos) => { if (n.type.name === 'field' && pos >= from && pos < to) out.push(pos); return !n.isInline; });
  return out;
}
/** SEQ counters of the fields before PM position `pos`. */
function seqBefore(ctx: DocContext, story: Story, pos: number): Map<string, number> {
  const seq = new Map<string, number>();
  story.doc.descendants((n, p) => {
    if (n.type.name === 'field' && p < pos && /^\s*SEQ\b/i.test(n.attrs.code)) evalField(ctx, story, 0, n.attrs.code, seq);
    return !n.isInline;
  });
  return seq;
}

export class FieldsObj extends ComObject {
  constructor(public ctx: DocContext, public st: Story, public src: SpanSource | null) { super(); }
  get className() { return 'Fields'; }
  positions(): number[] {
    if (!this.src) return allFields(this.ctx, this.st);
    const [s, e] = this.src.span();
    const m = this.st.map;
    const from = m.toPM(s, 'start'), to = e > s ? m.toPM(e, 'end') : from + 1;
    return allFields(this.ctx, this.st, from, to);
  }
  items(): FieldObj[] { return this.positions().map((p) => new FieldObj(this.ctx, this.st, p)); }
  updateAll(): number {
    const seq = new Map<string, number>();
    for (const f of this.items()) f.update(seq);
    return 0;
  }
  $enum() { return this.items(); }
}
defineMembers(FieldsObj, {
  Count: ro(function (this: FieldsObj) { return this.positions().length; }),
  Item: ro(function (this: FieldsObj, a) { return pick(this.items(), a.get(0)); }, ['Index']),
  Update: method([], function (this: FieldsObj) { return this.updateAll(); }),
  Unlink: method([], function (this: FieldsObj) { for (const f of this.items().reverse()) f.unlink(); }),
  ToggleShowCodes: method([], function () {}),
  Locked: rw(() => 0, function (this: FieldsObj, v) { for (const f of this.items()) f.locked = toBool(v); }),
  UpdateSource: method([], function () {}),
  Add: method(['Range', 'Type', 'Text', 'PreserveFormatting'], function (this: FieldsObj, a) {
    const r = a.get(0) as RangeBase;
    if (!(r instanceof RangeBase)) throw wdError(4120);
    const type = num(a, 1, -1);
    const text = str(a, 2);
    const kw = type === -1 ? '' : FIELD_NAMES[type] ?? '';
    let code = (kw ? kw + (text ? ' ' + text : '') : text).trim();
    if (a.has(3) ? toBool(a.get(3)) : true) code += /MERGEFORMAT/i.test(code) || type === -1 ? '' : ' \\* MERGEFORMAT';
    const [s, e] = r.span();
    const story = r.story();
    const [fs] = insertField(this.ctx, story, s, e, code, null);
    const pm = story.map.toPM(fs);
    const f = new FieldObj(this.ctx, story, pm);
    f.update(seqBefore(this.ctx, story, pm));
    return f;
  }),
  Application: ro(function (this: FieldsObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: FieldsObj) { return this.ctx.om; }),
}, 'Item');

// ------------------------------------------------------------------ hyperlinks

export class HyperlinkObj extends ComObject {
  live: LivePos;
  constructor(public ctx: DocContext, public st: Story, from: number, to: number) { super(); this.live = new LivePos(st, from, to, 1, -1); }
  get className() { return 'Hyperlink'; }
  pm(): [number, number] { this.live.sync(); return [this.live.from, this.live.to]; }
  mark(): Mark {
    const [from, to] = this.pm();
    let mk: Mark | null = null;
    this.st.doc.nodesBetween(from, to, (n) => { if (!mk && n.isInline) mk = n.marks.find((m) => m.type.name === 'link') || null; return !mk; });
    if (!mk) throw wdError(5825);
    return mk;
  }
  setAttrs(a: any) {
    const [from, to] = this.pm();
    const m = this.mark();
    this.st.transact((tr) => { tr.removeMark(from, to, schema.marks.link); tr.addMark(from, to, schema.marks.link.create({ ...m.attrs, ...a })); });
  }
  range(): RangeObj { const [from, to] = this.pm(); return RangeObj.fromPM(this.ctx, this.st, from, to); }
}
defineMembers(HyperlinkObj, {
  Address: rw(function (this: HyperlinkObj) { const h = this.mark().attrs.href || ''; return h.replace(/\?subject=.*$/i, ''); }, function (this: HyperlinkObj, v) { this.setAttrs({ href: toStr(v) }); }),
  SubAddress: rw(function (this: HyperlinkObj) { return this.mark().attrs.anchor || ''; }, function (this: HyperlinkObj, v) { this.setAttrs({ anchor: toStr(v) || null }); }),
  ScreenTip: rw(function (this: HyperlinkObj) { return this.mark().attrs.title || ''; }, function (this: HyperlinkObj, v) { this.setAttrs({ title: toStr(v) || null }); }),
  EmailSubject: rw(function (this: HyperlinkObj) { const m = /\?subject=(.*)$/i.exec(this.mark().attrs.href || ''); return m ? decodeURIComponent(m[1]) : ''; },
    function (this: HyperlinkObj, v) { const h = (this.mark().attrs.href || '').replace(/\?subject=.*$/i, ''); this.setAttrs({ href: h + '?subject=' + encodeURIComponent(toStr(v)) }); }),
  TextToDisplay: rw(function (this: HyperlinkObj) { return this.range().getText(); }, function (this: HyperlinkObj, v) {
    const m = this.mark();
    const r = this.range();
    r.setText(toStr(v));
    const [s, e] = r.span();
    const mm = this.st.map;
    const from = mm.toPM(s), to = mm.toPM(e, 'end');
    this.st.transact((tr) => tr.addMark(from, to, m));
    this.live.set(from, to);
  }),
  Name: ro(function (this: HyperlinkObj) { const a = this.mark().attrs; return a.href || a.anchor || ''; }),
  Range: ro(function (this: HyperlinkObj) { return this.range(); }),
  Type: ro(() => 0),
  Target: dummy(''), ExtraInfoRequired: ro(() => false), Shape: ro(() => null),
  Delete: method([], function (this: HyperlinkObj) { const [from, to] = this.pm(); this.st.transact((tr) => { tr.removeMark(from, to, schema.marks.link); tr.removeMark(from, to, schema.marks.cstyle); }); }),
  Follow: method(['NewWindow', 'AddHistory', 'ExtraInfo', 'Method', 'HeaderInfo'], function (this: HyperlinkObj) {
    const a = this.mark().attrs;
    if (a.href) this.ctx.om?.app?.host?.openUrl?.(a.href);
    else if (a.anchor) { const bm = findBookmark(this.ctx, a.anchor); if (bm) { const m = this.ctx.main.map; this.ctx.selectW(this.ctx.main, m.fromPM(bm.from), m.fromPM(bm.from)); } }
  }),
  AddToFavorites: method([], function () {}), CreateNewDocument: method(['FileName', 'EditNow', 'Overwrite'], function () {}),
  Application: ro(function (this: HyperlinkObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: HyperlinkObj) { return this.ctx.om; }),
}, 'Name');

export class HyperlinksObj extends ComObject {
  constructor(public ctx: DocContext, public st: Story, public src: SpanSource | null) { super(); }
  get className() { return 'Hyperlinks'; }
  spans(): [number, number][] {
    const doc = this.st.doc;
    let from = 0, to = doc.content.size;
    if (this.src) { const [s, e] = this.src.span(); const m = this.st.map; from = m.toPM(s, 'start'); to = e > s ? m.toPM(e, 'end') : from; }
    const out: [number, number][] = [];
    let cur: { mark: Mark; a: number; b: number } | null = null;
    doc.descendants((n, pos) => {
      if (!n.isInline) return true;
      const mk = n.marks.find((m) => m.type.name === 'link');
      const end = pos + n.nodeSize;
      if (mk && cur && cur.mark.eq(mk) && cur.b === pos) cur.b = end;
      else {
        if (cur) out.push([cur.a, cur.b]);
        cur = mk ? { mark: mk, a: pos, b: end } : null;
      }
      return false;
    });
    if (cur) out.push([(cur as any).a, (cur as any).b]);
    return out.filter(([a, b]) => (this.src ? a < Math.max(to, from + 1) && b > from : true));
  }
  items(): HyperlinkObj[] { return this.spans().map(([a, b]) => new HyperlinkObj(this.ctx, this.st, a, b)); }
  $enum() { return this.items(); }
}
defineMembers(HyperlinksObj, {
  Count: ro(function (this: HyperlinksObj) { return this.spans().length; }),
  Item: ro(function (this: HyperlinksObj, a) { return pick(this.items(), a.get(0)); }, ['Index']),
  Add: method(['Anchor', 'Address', 'SubAddress', 'ScreenTip', 'TextToDisplay', 'Target'], function (this: HyperlinksObj, a) {
    let anchor = a.get(0);
    if (!(anchor instanceof RangeBase)) throw wdError(4120);
    const r = anchor.dup();
    const address = str(a, 1), sub = str(a, 2), tip = str(a, 3);
    if (a.has(4)) r.setText(str(a, 4));
    else if (r.span()[0] === r.span()[1]) r.setText(address || sub);
    const [s, e] = r.span();
    const story = r.story();
    const m = story.map;
    const from = m.toPM(s), to = m.toPM(e, 'end');
    const hs = this.ctx.wd.styles.ensure('Hyperlink');
    story.transact((tr) => {
      tr.removeMark(from, to, schema.marks.link);
      tr.addMark(from, to, schema.marks.link.create({ href: address, anchor: sub || null, title: tip || null }));
      if (hs) tr.addMark(from, to, schema.marks.cstyle.create({ val: hs.id }));
    });
    return new HyperlinkObj(this.ctx, story, from, to);
  }),
  Application: ro(function (this: HyperlinksObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: HyperlinksObj) { return this.ctx.om; }),
}, 'Item');

// ------------------------------------------------------------------ inline shapes

/** Natural size (px) of an image given as a data URL. */
export function imageSize(src: string): { w: number; h: number } | null {
  const m = /^data:([^;,]+)?(;base64)?,(.*)$/s.exec(src);
  if (!m || !m[2]) return null;
  let bytes: Uint8Array;
  try {
    const bin = typeof atob === 'function' ? atob(m[3].slice(0, 70000)) : Buffer.from(m[3].slice(0, 70000), 'base64').toString('binary');
    bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  } catch { return null; }
  return imageSizeOf(bytes);
}
export function imageSizeOf(b: Uint8Array): { w: number; h: number } | null {
  if (b[0] === 0x89 && b[1] === 0x50) return { w: (b[16] << 24) | (b[17] << 16) | (b[18] << 8) | b[19], h: (b[20] << 24) | (b[21] << 16) | (b[22] << 8) | b[23] };
  if (b[0] === 0x47 && b[1] === 0x49) return { w: b[6] | (b[7] << 8), h: b[8] | (b[9] << 8) };
  if (b[0] === 0x42 && b[1] === 0x4d) return { w: b[18] | (b[19] << 8) | (b[20] << 16), h: Math.abs((b[22] | (b[23] << 8) | (b[24] << 16) | (b[25] << 24)) | 0) };
  if (b[0] === 0xff && b[1] === 0xd8) {
    let i = 2;
    while (i + 9 < b.length) {
      if (b[i] !== 0xff) { i++; continue; }
      const marker = b[i + 1];
      const len = (b[i + 2] << 8) | b[i + 3];
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) return { h: (b[i + 5] << 8) | b[i + 6], w: (b[i + 7] << 8) | b[i + 8] };
      i += 2 + len;
    }
  }
  return null;
}

export class InlineShapeObj extends ComObject {
  live: LivePos;
  constructor(public ctx: DocContext, public st: Story, pm: number) { super(); this.live = new LivePos(st, pm, pm, 1, 1); }
  get className() { return 'InlineShape'; }
  pos() { this.live.sync(); return this.live.from; }
  node(): PMNode { const n = this.st.doc.nodeAt(this.pos()); if (!n || n.type.name !== 'image') throw wdError(5825); return n; }
  setAttrs(a: any) { const n = this.node(); const p = this.pos(); this.st.transact((tr) => tr.setNodeMarkup(p, undefined, { ...n.attrs, ...a }, n.marks)); }
  natural(): { w: number; h: number } {
    const n = this.node();
    const sz = imageSize(n.attrs.src);
    if (sz) return { w: sz.w * 0.75, h: sz.h * 0.75 };
    return { w: n.attrs.width || 100, h: n.attrs.height || 100 };
  }
  size(): { w: number; h: number } { const n = this.node(); const nat = this.natural(); return { w: n.attrs.width ?? nat.w, h: n.attrs.height ?? nat.h }; }
  lock = true;
}
defineMembers(InlineShapeObj, {
  Width: rw(function (this: InlineShapeObj) { return this.size().w; }, function (this: InlineShapeObj, v) {
    const w = toNumber(v); const cur = this.size();
    this.setAttrs(this.lock ? { width: w, height: cur.h * (w / (cur.w || 1)) } : { width: w });
  }),
  Height: rw(function (this: InlineShapeObj) { return this.size().h; }, function (this: InlineShapeObj, v) {
    const h = toNumber(v); const cur = this.size();
    this.setAttrs(this.lock ? { height: h, width: cur.w * (h / (cur.h || 1)) } : { height: h });
  }),
  ScaleWidth: rw(function (this: InlineShapeObj) { return Math.round((this.size().w / this.natural().w) * 100); }, function (this: InlineShapeObj, v) { this.setAttrs({ width: this.natural().w * toNumber(v) / 100 }); }),
  ScaleHeight: rw(function (this: InlineShapeObj) { return Math.round((this.size().h / this.natural().h) * 100); }, function (this: InlineShapeObj, v) { this.setAttrs({ height: this.natural().h * toNumber(v) / 100 }); }),
  LockAspectRatio: rw(function (this: InlineShapeObj) { return this.lock ? -1 : 0; }, function (this: InlineShapeObj, v) { this.lock = toNumber(v) !== 0; }),
  AlternativeText: rw(function (this: InlineShapeObj) { return this.node().attrs.alt || ''; }, function (this: InlineShapeObj, v) { this.setAttrs({ alt: toStr(v) }); }),
  Title: rw(function (this: InlineShapeObj) { return this.node().attrs.name || ''; }, function (this: InlineShapeObj, v) { this.setAttrs({ name: toStr(v) }); }),
  Type: ro(() => 3),
  Range: ro(function (this: InlineShapeObj) { const w = this.st.map.fromPM(this.pos()); return new RangeObj(this.ctx, this.st, w, w + 1); }),
  Delete: method([], function (this: InlineShapeObj) { const p = this.pos(); this.node(); this.st.transact((tr) => tr.delete(p, p + 1)); }),
  Select: method([], function (this: InlineShapeObj) { const w = this.st.map.fromPM(this.pos()); this.ctx.selectW(this.st, w, w + 1); }),
  Reset: method([], function (this: InlineShapeObj) { this.setAttrs({ width: null, height: null }); }),
  ConvertToShape: method([], function (this: InlineShapeObj) { return this; }),
  Borders: ro(() => new BordersObj()),
  Fill: ro(() => null), Line: ro(() => null), PictureFormat: ro(() => null), Field: ro(() => null), Hyperlink: ro(() => null),
  HorizontalLineFormat: ro(() => null), IsPictureBullet: ro(() => false), OLEFormat: ro(() => null), LinkFormat: ro(() => null),
  TextEffect: ro(() => null), HasChart: ro(() => false), HasSmartArt: ro(() => false),
  Application: ro(function (this: InlineShapeObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: InlineShapeObj) { return this.ctx.om; }),
});

const MIME: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf' };
function toBase64(b: Uint8Array): string {
  if (typeof Buffer !== 'undefined') return Buffer.from(b).toString('base64');
  let s = '';
  for (let i = 0; i < b.length; i++) s += String.fromCharCode(b[i]);
  return btoa(s);
}

export class InlineShapesObj extends ComObject {
  constructor(public ctx: DocContext, public st: Story, public src: SpanSource | null) { super(); }
  get className() { return 'InlineShapes'; }
  positions(): number[] {
    let from = 0, to = Infinity;
    if (this.src) { const [s, e] = this.src.span(); const m = this.st.map; from = m.toPM(s, 'start'); to = e > s ? m.toPM(e, 'end') : from + 1; }
    const out: number[] = [];
    this.st.doc.descendants((n, pos) => { if (n.type.name === 'image' && pos >= from && pos < to) out.push(pos); return !n.isInline; });
    return out;
  }
  items() { return this.positions().map((p) => new InlineShapeObj(this.ctx, this.st, p)); }
  $enum() { return this.items(); }
}
defineMembers(InlineShapesObj, {
  Count: ro(function (this: InlineShapesObj) { return this.positions().length; }),
  Item: ro(function (this: InlineShapesObj, a) { return pick(this.items(), a.get(0)); }, ['Index']),
  AddPicture: method(['FileName', 'LinkToFile', 'SaveWithDocument', 'Range'], function (this: InlineShapesObj, a) {
    const path = str(a, 0);
    const app = this.ctx.om?.app;
    const bytes: Uint8Array | null = app?.readFile ? app.readFile(path) : null;
    if (!bytes) throw wdError(5152, 'This is not a valid file name.');
    const ext = (path.split('.').pop() || '').toLowerCase();
    const mime = MIME[ext] || 'image/png';
    const src = `data:${mime};base64,${toBase64(bytes)}`;
    const sz = imageSizeOf(bytes);
    let r: any = a.has(3) ? a.get(3) : null;
    let story = this.st;
    let s: number, e: number;
    if (r instanceof RangeBase) { story = r.story(); [s, e] = r.span(); }
    else if (this.src) { [s, e] = this.src.span(); }
    else { const sel = this.ctx.selW(); story = sel.story; s = sel.s; e = sel.e; }
    const map = story.map;
    const pmFrom = map.toPM(s, 'start');
    let at = pmFrom;
    story.transact((tr) => {
      at = applyDeletions(tr, deletionOps(map, s, e), pmFrom);
      tr.insert(at, schema.nodes.image.create({ src, width: sz ? sz.w * 0.75 : null, height: sz ? sz.h * 0.75 : null, contentType: mime, name: path.split(/[\\/]/).pop() }));
    });
    void r;
    return new InlineShapeObj(this.ctx, story, at);
  }),
  AddHorizontalLineStandard: method(['Range'], function () { return null; }),
  New: method(['Range'], function () { return null; }),
  Application: ro(function (this: InlineShapesObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: InlineShapesObj) { return this.ctx.om; }),
}, 'Item');

// ------------------------------------------------------------------ footnotes / endnotes

export class FootnoteObj extends ComObject {
  live: LivePos;
  constructor(public ctx: DocContext, public kind: 'footnote' | 'endnote', pm: number) { super(); this.live = new LivePos(ctx.main, pm, pm, 1, 1); }
  get className() { return this.kind === 'footnote' ? 'Footnote' : 'Endnote'; }
  pos() { this.live.sync(); return this.live.from; }
  node(): PMNode { const n = this.ctx.main.doc.nodeAt(this.pos()); if (!n || n.type.name !== 'footnote_ref') throw wdError(5825); return n; }
  story(): Story { return this.ctx.story(`${this.kind}:${this.node().attrs.id}`); }
}
defineMembers(FootnoteObj, {
  Range: ro(function (this: FootnoteObj) { const st = this.story(); const len = st.map.length; return new RangeObj(this.ctx, st, 0, Math.max(0, len - 1)); }),
  Reference: ro(function (this: FootnoteObj) { const w = this.ctx.main.map.fromPM(this.pos()); return new RangeObj(this.ctx, this.ctx.main, w, w + 1); }),
  Index: ro(function (this: FootnoteObj) { return noteRefs(this.ctx, this.kind).indexOf(this.pos()) + 1; }),
  Delete: method([], function (this: FootnoteObj) {
    const n = this.node(); const p = this.pos();
    const store = this.kind === 'footnote' ? this.ctx.wd.footnotes : this.ctx.wd.endnotes;
    this.ctx.main.transact((tr) => tr.delete(p, p + 1));
    store.delete(n.attrs.id);
    this.ctx.stories.delete(`${this.kind}:${n.attrs.id}`);
  }),
  Application: ro(function (this: FootnoteObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: FootnoteObj) { return this.ctx.om; }),
});

function noteRefs(ctx: DocContext, kind: string, from = 0, to = Infinity): number[] {
  const out: number[] = [];
  ctx.main.doc.descendants((n, pos) => { if (n.type.name === 'footnote_ref' && (n.attrs.kind || 'footnote') === kind && pos >= from && pos < to) out.push(pos); return !n.isInline; });
  return out;
}

export class FootnotesObj extends ComObject {
  constructor(public ctx: DocContext, public kind: 'footnote' | 'endnote', public src: SpanSource | null) { super(); }
  get className() { return this.kind === 'footnote' ? 'Footnotes' : 'Endnotes'; }
  positions(): number[] {
    if (!this.src || this.src.story() !== this.ctx.main) return this.src ? [] : noteRefs(this.ctx, this.kind);
    const [s, e] = this.src.span(); const m = this.ctx.main.map;
    const from = m.toPM(s, 'start'), to = e > s ? m.toPM(e, 'end') : from + 1;
    return noteRefs(this.ctx, this.kind, from, to);
  }
  items() { return this.positions().map((p) => new FootnoteObj(this.ctx, this.kind, p)); }
  $enum() { return this.items(); }
}
defineMembers(FootnotesObj, {
  Count: ro(function (this: FootnotesObj) { return this.positions().length; }),
  Item: ro(function (this: FootnotesObj, a) { return pick(this.items(), a.get(0)); }, ['Index']),
  Add: method(['Range', 'Reference', 'Text'], function (this: FootnotesObj, a) {
    const r = a.get(0);
    if (!(r instanceof RangeBase) || r.story() !== this.ctx.main) throw wdError(4605);
    const ctx = this.ctx;
    const store = this.kind === 'footnote' ? ctx.wd.footnotes : ctx.wd.endnotes;
    let id = 1;
    for (const k of store.keys()) { const n = parseInt(k, 10); if (!isNaN(n) && n >= id) id = n + 1; }
    const [, e] = r.span();
    const m = ctx.main.map;
    const at = m.toPM(e, 'start');
    const custom = a.has(1) && str(a, 1) ? str(a, 1) : null;
    const marks = ctx.main.doc.resolve(at).marks();
    ctx.main.transact((tr) => tr.insert(at, schema.nodes.footnote_ref.create({ id: String(id), kind: this.kind, custom }, null, marks)));
    const styleName = this.kind === 'footnote' ? 'footnote text' : 'endnote text';
    const st = ctx.wd.styles.ensure(styleName) || ctx.wd.styles.find(styleName);
    const text = str(a, 2);
    store.set(String(id), schema.node('doc', null, [schema.node('paragraph', { styleId: st?.id ?? null }, text ? [schema.text(text)] : [])]));
    return new FootnoteObj(ctx, this.kind, at);
  }),
  Location: dummy(0), NumberStyle: dummy(0), StartingNumber: dummy(1), NumberingRule: dummy(0),
  Separator: ro(() => null), ContinuationSeparator: ro(() => null), ContinuationNotice: ro(() => null),
  Convert: method([], function () {}), SwapWithEndnotes: method([], function () {}),
  ResetSeparator: method([], function () {}), ResetContinuationSeparator: method([], function () {}), ResetContinuationNotice: method([], function () {}),
  Application: ro(function (this: FootnotesObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: FootnotesObj) { return this.ctx.om; }),
}, 'Item');

// ------------------------------------------------------------------ lists

/** numId / ilvl of a paragraph, including numbering inherited from its style. */
export function effectiveNum(wd: DocContext['wd'], node: PMNode): { numId: string | null; ilvl: number } {
  let numId = node.attrs.numId;
  let ilvl = node.attrs.ilvl;
  if (numId === null || numId === undefined) {
    const pp: any = wd.styles.resolvePara(node.attrs.styleId);
    numId = pp.numId ?? null;
    if (ilvl === null || ilvl === undefined) ilvl = pp.ilvl ?? 0;
  }
  if (numId === '0' || numId === 0 || !wd.numbering.nums.has(String(numId))) return { numId: null, ilvl: ilvl ?? 0 };
  return { numId: String(numId), ilvl: ilvl ?? 0 };
}

const listCache = new WeakMap<PMNode, Map<number, { text: string; value: number }>>();
/** List marker text and counter value for every numbered paragraph of a story (PM position → info). */
export function listInfo(wd: DocContext['wd'], doc: PMNode): Map<number, { text: string; value: number }> {
  let m = listCache.get(doc);
  if (m) return m;
  m = new Map();
  const counter = new ListCounter(wd.numbering);
  const mm = m;
  doc.descendants((n, pos) => {
    if (!n.isTextblock) return true;
    const { numId, ilvl } = effectiveNum(wd, n);
    if (numId) {
      const t = counter.next(numId, ilvl);
      if (t !== null) mm.set(pos, { text: t, value: counter.lastValue });
    }
    return false;
  });
  listCache.set(doc, m);
  return m;
}

export class ListTemplateObj extends ComObject {
  constructor(public kind: 'bullet' | 'number' | 'multilevel', public index = 1) { super(); }
  get className() { return 'ListTemplate'; }
}
class ListLevelObj extends ComObject {
  constructor(public index: number) { super(); }
  get className() { return 'ListLevel'; }
}
defineMembers(ListLevelObj, {
  Index: ro(function (this: ListLevelObj) { return this.index; }),
  NumberFormat: dummy('%1.'), NumberStyle: dummy(0), NumberPosition: dummy(18), TextPosition: dummy(36), TabPosition: dummy(36),
  TrailingCharacter: dummy(0), Alignment: dummy(0), StartAt: dummy(1), ResetOnHigher: dummy(0), LinkedStyle: dummy(''),
  Font: ro(() => null), ResetOnHigherOld: dummy(false), PictureBullet: ro(() => null),
  ApplyPictureBullet: method(['FileName'], () => null),
});
class ListLevelsObj extends ComObject {
  get className() { return 'ListLevels'; }
  $enum() { return Array.from({ length: 9 }, (_, i) => new ListLevelObj(i + 1)); }
}
defineMembers(ListLevelsObj, { Count: ro(() => 9), Item: ro(function (_a) { return new ListLevelObj(toNumber(_a.get(0))); }, ['Index']) }, 'Item');
defineMembers(ListTemplateObj, {
  ListLevels: ro(() => new ListLevelsObj()),
  OutlineNumbered: rw(function (this: ListTemplateObj) { return this.kind === 'multilevel'; }, function (this: ListTemplateObj, v) { if (toBool(v)) this.kind = 'multilevel'; }),
  Name: dummy(''),
  Convert: method(['Level'], function (this: ListTemplateObj) { return this; }),
});

export class ListGalleryObj extends ComObject {
  constructor(public kind: 'bullet' | 'number' | 'multilevel') { super(); }
  get className() { return 'ListGallery'; }
}
class ListTemplatesObj extends ComObject {
  constructor(public kind: 'bullet' | 'number' | 'multilevel') { super(); }
  get className() { return 'ListTemplates'; }
  $enum() { return Array.from({ length: 7 }, (_, i) => new ListTemplateObj(this.kind, i + 1)); }
}
defineMembers(ListTemplatesObj, {
  Count: ro(() => 7),
  Item: ro(function (this: ListTemplatesObj, a) { return new ListTemplateObj(this.kind, toNumber(a.get(0))); }, ['Index']),
  Add: method(['OutlineNumbered', 'Name'], function (this: ListTemplatesObj, a) { return new ListTemplateObj(a.has(0) && toBool(a.get(0)) ? 'multilevel' : this.kind); }),
}, 'Item');
defineMembers(ListGalleryObj, {
  ListTemplates: ro(function (this: ListGalleryObj) { return new ListTemplatesObj(this.kind); }),
  Modified: ro(() => false), Reset: method(['Index'], () => {}),
});
export class ListGalleriesObj extends ComObject {
  get className() { return 'ListGalleries'; }
  $enum() { return [new ListGalleryObj('bullet'), new ListGalleryObj('number'), new ListGalleryObj('multilevel')]; }
}
defineMembers(ListGalleriesObj, {
  Count: ro(() => 3),
  Item: ro(function (_a) { const n = toNumber(_a.get(0)); return new ListGalleryObj(n === 1 ? 'bullet' : n === 2 ? 'number' : 'multilevel'); }, ['Index']),
}, 'Item');

export class ListFormatObj extends ComObject {
  constructor(public src: SpanSource) { super(); }
  get className() { return 'ListFormat'; }
  paras(): ParaSeg[] {
    const m = this.src.story().map;
    const [s, e] = this.src.span();
    const i0 = m.segIndexAt(s);
    const i1 = e > s ? m.segIndexAt(e - 1) + 1 : i0 + 1;
    return m.segs.slice(i0, i1).filter((x) => x.kind === 'para') as ParaSeg[];
  }
  first(): ParaSeg | null { return this.paras()[0] ?? null; }
  kindOf(seg: ParaSeg | null): number {
    if (!seg) return 0;
    const wd = this.src.ctx.wd;
    const { numId, ilvl } = effectiveNum(wd, seg.node);
    if (!numId) return 0;
    if (wd.numbering.isBullet(numId, ilvl)) return 2;
    const num = wd.numbering.nums.get(numId)!;
    const abs = wd.numbering.abstracts.get(num.abstractId);
    if (abs && abs.multiLevelType === 'multilevel') return 4;
    // without a declared type: outline numbering when a level shows the number of another level
    if (abs && !abs.multiLevelType && abs.levels.some((l) => [...l.lvlText.matchAll(/%(\d)/g)].some((m) => +m[1] !== l.ilvl + 1))) return 4;
    return 3;
  }
  setNum(numId: string | null, ilvlFn?: (seg: ParaSeg) => number) {
    const story = this.src.story();
    const wd = this.src.ctx.wd;
    const segs = this.paras();
    story.transact((tr) => {
      for (const seg of segs) {
        const styleNum = (wd.styles.resolvePara(seg.node.attrs.styleId) as any).numId;
        const attrs: any = { ...seg.node.attrs };
        if (numId) { attrs.numId = numId; attrs.ilvl = ilvlFn ? ilvlFn(seg) : (seg.node.attrs.ilvl ?? 0); if (attrs.indLeft !== null && !seg.node.attrs.numId) attrs.indLeft = null; attrs.indFirst = null; }
        else { attrs.numId = styleNum ? '0' : null; attrs.ilvl = null; }
        tr.setNodeMarkup(seg.pos, undefined, attrs);
      }
    });
  }
  applyKind(kind: 'bullet' | 'number' | 'multilevel', toggle: boolean, continuePrev: boolean) {
    const want = kind === 'bullet' ? 2 : kind === 'number' ? 3 : 4;
    const first = this.first();
    if (toggle && this.kindOf(first) === want) { this.setNum(null); return; }
    const wd = this.src.ctx.wd;
    let numId: string | null = null;
    if (continuePrev && first) {
      const prev = this.src.story().map.segs.slice(0, first.index).reverse().find((x) => x.kind === 'para') as ParaSeg | undefined;
      if (prev && this.kindOf(prev) === want) numId = effectiveNum(wd, prev.node).numId;
    }
    if (!numId) numId = wd.numbering.createList(kind);
    this.setNum(numId);
  }
}
defineMembers(ListFormatObj, {
  ListType: ro(function (this: ListFormatObj) {
    const segs = this.paras();
    const kinds = new Set(segs.map((s) => this.kindOf(s)));
    if (kinds.size > 1) return kinds.has(0) ? 0 : 5;
    return this.kindOf(segs[0] ?? null);
  }),
  ListString: ro(function (this: ListFormatObj) {
    const f = this.first();
    if (!f) return '';
    return listInfo(this.src.ctx.wd, this.src.story().doc).get(f.pos)?.text ?? '';
  }),
  ListValue: ro(function (this: ListFormatObj) {
    const f = this.first();
    if (!f) return 0;
    return listInfo(this.src.ctx.wd, this.src.story().doc).get(f.pos)?.value ?? 0;
  }),
  ListLevelNumber: rw(function (this: ListFormatObj) {
    const f = this.first();
    return f ? effectiveNum(this.src.ctx.wd, f.node).ilvl + 1 : 1;
  }, function (this: ListFormatObj, v) {
    const lvl = Math.max(0, Math.min(8, toNumber(v) - 1));
    const story = this.src.story();
    const segs = this.paras();
    story.transact((tr) => { for (const s of segs) tr.setNodeMarkup(s.pos, undefined, { ...s.node.attrs, ilvl: lvl }); });
  }),
  ApplyBulletDefault: method(['DefaultListBehavior'], function (this: ListFormatObj) { this.applyKind('bullet', true, true); }),
  ApplyNumberDefault: method(['DefaultListBehavior'], function (this: ListFormatObj) { this.applyKind('number', true, true); }),
  ApplyOutlineNumberDefault: method(['DefaultListBehavior'], function (this: ListFormatObj) { this.applyKind('multilevel', true, false); }),
  ApplyListTemplate: method(['ListTemplate', 'ContinuePreviousList', 'ApplyTo', 'DefaultListBehavior'], function (this: ListFormatObj, a) {
    const t = a.get(0) as ListTemplateObj;
    this.applyKind(t?.kind || 'number', false, a.has(1) ? toBool(a.get(1)) : false);
  }),
  ApplyListTemplateWithLevel: method(['ListTemplate', 'ContinuePreviousList', 'ApplyTo', 'DefaultListBehavior', 'ApplyLevel'], function (this: ListFormatObj, a) {
    const t = a.get(0) as ListTemplateObj;
    this.applyKind(t?.kind || 'number', false, a.has(1) ? toBool(a.get(1)) : false);
    if (a.has(4)) this.$invoke('let', 'ListLevelNumber', [], null, a.get(4));
  }),
  RemoveNumbers: method(['NumberType'], function (this: ListFormatObj) { this.setNum(null); }),
  ListIndent: method([], function (this: ListFormatObj) {
    const story = this.src.story(); const segs = this.paras();
    story.transact((tr) => { for (const s of segs) if (s.node.attrs.numId) tr.setNodeMarkup(s.pos, undefined, { ...s.node.attrs, ilvl: Math.min(8, (s.node.attrs.ilvl ?? 0) + 1) }); });
  }),
  ListOutdent: method([], function (this: ListFormatObj) {
    const story = this.src.story(); const segs = this.paras();
    story.transact((tr) => { for (const s of segs) if (s.node.attrs.numId) tr.setNodeMarkup(s.pos, undefined, { ...s.node.attrs, ilvl: Math.max(0, (s.node.attrs.ilvl ?? 0) - 1) }); });
  }),
  CanContinuePreviousList: method(['ListTemplate'], function () { return 0; }),
  CountNumberedItems: method(['NumberType', 'Level'], function (this: ListFormatObj) { return this.paras().filter((s) => effectiveNum(this.src.ctx.wd, s.node).numId).length; }),
  ConvertNumbersToText: method(['NumberType'], function (this: ListFormatObj) {
    const ctx = this.src.ctx;
    const story = this.src.story();
    const info = listInfo(ctx.wd, story.doc);
    const segs = this.paras().filter((s) => info.has(s.pos));
    story.transact((tr) => {
      for (const s of [...segs].reverse()) {
        const t = info.get(s.pos)!.text;
        tr.setNodeMarkup(s.pos, undefined, { ...s.node.attrs, numId: null, ilvl: null });
        tr.insert(s.pos + 1, schema.text(t + '\t'));
      }
    });
  }),
  List: ro(function (this: ListFormatObj) { return this.first() ? new ListObj(this.src) : null; }),
  ListTemplate: ro(function (this: ListFormatObj) { const k = this.kindOf(this.first()); return k ? new ListTemplateObj(k === 2 ? 'bullet' : k === 4 ? 'multilevel' : 'number') : null; }),
  SingleList: ro(() => true), SingleListTemplate: ro(() => true), ListPictureBullet: ro(() => null),
  Application: ro(function (this: ListFormatObj) { return this.src.ctx.om?.app?.appObj ?? null; }),
}, 'ListType');

/** A list: the contiguous run of paragraphs sharing the list of the first paragraph. */
export class ListObj extends ComObject {
  constructor(public src: SpanSource) { super(); }
  get className() { return 'List'; }
  span(): [number, number] {
    const m = this.src.story().map;
    const wd = this.src.ctx.wd;
    const [s] = this.src.span();
    const i = m.segIndexAt(s);
    const seg = m.segs[i];
    if (seg.kind !== 'para') return [seg.w, seg.w + 1];
    const id = effectiveNum(wd, seg.node).numId;
    let a = i, b = i;
    while (a > 0 && m.segs[a - 1].kind === 'para' && effectiveNum(wd, (m.segs[a - 1] as ParaSeg).node).numId === id) a--;
    while (b + 1 < m.segs.length && m.segs[b + 1].kind === 'para' && effectiveNum(wd, (m.segs[b + 1] as ParaSeg).node).numId === id) b++;
    const last = m.segs[b];
    return [m.segs[a].w, last.w + last.len + 1];
  }
}
defineMembers(ListObj, {
  Range: ro(function (this: ListObj) { const [s, e] = this.span(); return new RangeObj(this.src.ctx, this.src.story(), s, e); }),
  ListParagraphs: ro(function (this: ListObj) { const [s, e] = this.span(); return new ParagraphsObj(new RangeObj(this.src.ctx, this.src.story(), s, e), true); }),
  SingleListTemplate: ro(() => true), StyleName: ro(() => ''),
  CountNumberedItems: method([], function (this: ListObj) { const [s, e] = this.span(); return new ParagraphsObj(new RangeObj(this.src.ctx, this.src.story(), s, e), true).$invoke('get', 'Count'); }),
  RemoveNumbers: method([], function (this: ListObj) { const [s, e] = this.span(); new ListFormatObj(new RangeObj(this.src.ctx, this.src.story(), s, e)).setNum(null); }),
});

// ------------------------------------------------------------------ sorting

export function sortParagraphs(r: RangeBase, excludeHeader: boolean, desc: boolean) {
  const story = r.story();
  const m = story.map;
  const [s, e] = r.span();
  const i0 = m.segIndexAt(s), i1 = e > s ? m.segIndexAt(e - 1) : i0;
  const segs = m.segs.slice(i0, i1 + 1).filter((x) => x.kind === 'para' && !x.cell) as ParaSeg[];
  if (segs.length < 2) return;
  const head = excludeHeader ? segs.slice(0, 1) : [];
  const body = excludeHeader ? segs.slice(1) : segs;
  const loc = LOCALE.tag.startsWith('tr') ? 'tr' : undefined;
  const lastIsFinal = body[body.length - 1].mark === 'end';
  const sorted = [...body].sort((a, b) => {
    const c = m.text(a.w, a.w + a.len).localeCompare(m.text(b.w, b.w + b.len), loc, { sensitivity: 'base', numeric: true });
    return desc ? -c : c;
  });
  const from = segs[0].pos;
  const lastSeg = segs[segs.length - 1];
  const to = lastSeg.pos + lastSeg.node.nodeSize;
  const nodes = [...head, ...sorted].map((x) => x.node);
  void lastIsFinal;
  story.transact((tr) => tr.replaceWith(from, to, nodes));
}

/** Range.NextStoryRange: the next footnote/endnote story; null for the main story and headers. */
export function nextStoryRange(r: RangeBase): RangeObj | null {
  const story = r.story();
  const ctx = r.ctx;
  const [kind, id] = story.key.split(':');
  if (kind !== 'footnote' && kind !== 'endnote') return null;
  const ids: string[] = [];
  ctx.main.doc.descendants((n) => { if (n.type.name === 'footnote_ref' && (n.attrs.kind || 'footnote') === kind) ids.push(n.attrs.id); return !n.isInline; });
  const i = ids.indexOf(id);
  if (i < 0 || i + 1 >= ids.length) return null;
  const st = ctx.story(`${kind}:${ids[i + 1]}`);
  return new RangeObj(ctx, st, 0, st.map.length);
}

export { textMapOf, sectionsOf, wdParagraph, FontObj, RangeFontTarget };
