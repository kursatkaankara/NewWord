/**
 * Sections, PageSetup, HeadersFooters / HeaderFooter and PageNumbers.
 * A section ends with a paragraph carrying section properties (sectPr); the last section
 * uses the document's final section properties.
 */
import { ComObject, defineMembers, ro, rw, method, dummy } from '../vba/com';
import { toNumber, toBool, deobj } from '../vba/values';
import { schema, twipToPt, ptToTwip } from '../model/schema';
import { SectionProps, HeaderKind } from '../model/document';
import { DocContext, ParaSeg } from './story';
import { wdError } from './constants';
import { RangeObj, RangeBase, SpanSource } from './range';

export interface SectionInfo { index: number; start: number; end: number; props: SectionProps; paraPos: number | null }

export function sectionsOf(ctx: DocContext): SectionInfo[] {
  const map = ctx.main.map;
  const out: SectionInfo[] = [];
  let start = 0;
  for (const s of map.segs) {
    if (s.kind === 'para' && !s.cell && s.node.attrs.sectPr) {
      const end = s.w + s.len + 1;
      if (end >= map.length) break;
      out.push({ index: out.length + 1, start, end, props: { ...ctx.wd.section, ...s.node.attrs.sectPr }, paraPos: s.pos });
      start = end;
    }
  }
  out.push({ index: out.length + 1, start, end: map.length, props: ctx.wd.section, paraPos: null });
  return out;
}

export function sectionAt(ctx: DocContext, w: number): SectionInfo {
  const all = sectionsOf(ctx);
  for (const s of all) if (w >= s.start && w < s.end) return s;
  return all[all.length - 1];
}

function setSectionProps(ctx: DocContext, info: SectionInfo, partial: Partial<SectionProps>) {
  if (info.paraPos === null) {
    Object.assign(ctx.wd.section, partial);
    ctx.saved = false;
    ctx.emit('section');
    return;
  }
  const node = ctx.main.doc.nodeAt(info.paraPos);
  if (!node) return;
  ctx.main.transact((tr) => tr.setNodeMarkup(info.paraPos!, undefined, { ...node.attrs, sectPr: { ...node.attrs.sectPr, ...partial } }));
}

const PAPERS: [number, number, number][] = [
  [2, 12240, 15840], [4, 12240, 20160], [7, 11906, 16838], [9, 8391, 11906], [6, 16838, 23811], [11, 10318, 14570],
  [5, 10440, 15120], [1, 15840, 24480], [10, 14170, 20015], [3, 12240, 15840], [8, 11906, 16838],
];
const SECT_START: Record<string, number> = { continuous: 0, nextColumn: 1, nextPage: 2, evenPage: 3, oddPage: 4 };
const SECT_START_REV: Record<number, string> = { 0: 'continuous', 1: 'nextColumn', 2: 'nextPage', 3: 'evenPage', 4: 'oddPage' };

export class PageSetupObj extends ComObject {
  constructor(public ctx: DocContext, public which: number | 'all') { super(); }
  get className() { return 'PageSetup'; }
  targets(): SectionInfo[] {
    const all = sectionsOf(this.ctx);
    if (this.which === 'all') return all;
    const s = all[this.which - 1];
    if (!s) throw wdError(5825);
    return [s];
  }
  props(): SectionProps { return this.targets()[0].props; }
  set(partial: Partial<SectionProps> | ((p: SectionProps) => Partial<SectionProps>)) {
    // apply from the last section backwards so paragraph positions stay valid
    for (const t of this.targets().reverse()) setSectionProps(this.ctx, t, typeof partial === 'function' ? partial(t.props) : partial);
  }
}
const ptProp = (k: keyof SectionProps) => rw(function (this: PageSetupObj) { return twipToPt(this.props()[k] as number); },
  function (this: PageSetupObj, v) { this.set({ [k]: ptToTwip(toNumber(v)) } as any); });
defineMembers(PageSetupObj, {
  TopMargin: ptProp('marginTop'), BottomMargin: ptProp('marginBottom'), LeftMargin: ptProp('marginLeft'), RightMargin: ptProp('marginRight'),
  PageWidth: ptProp('pageWidth'), PageHeight: ptProp('pageHeight'), HeaderDistance: ptProp('header'), FooterDistance: ptProp('footer'), Gutter: ptProp('gutter'),
  Orientation: rw(function (this: PageSetupObj) { return this.props().orientation === 'landscape' ? 1 : 0; }, function (this: PageSetupObj, v) {
    const want = toNumber(v) === 1 ? 'landscape' : 'portrait';
    this.set((p) => {
      if (p.orientation === want) return {};
      const wide = p.pageWidth > p.pageHeight;
      const swap = (want === 'landscape') !== wide;
      return swap ? { orientation: want, pageWidth: p.pageHeight, pageHeight: p.pageWidth } : { orientation: want };
    });
  }),
  PaperSize: rw(function (this: PageSetupObj) {
    const p = this.props();
    const w = Math.min(p.pageWidth, p.pageHeight), h = Math.max(p.pageWidth, p.pageHeight);
    for (const [id, pw, ph] of PAPERS) if (Math.abs(pw - w) < 40 && Math.abs(ph - h) < 40) return id;
    return 41;
  }, function (this: PageSetupObj, v) {
    const id = toNumber(v);
    const paper = PAPERS.find((x) => x[0] === id);
    if (!paper) return;
    this.set((p) => (p.orientation === 'landscape' ? { pageWidth: paper[2], pageHeight: paper[1] } : { pageWidth: paper[1], pageHeight: paper[2] }));
  }),
  DifferentFirstPageHeaderFooter: rw(function (this: PageSetupObj) { return this.props().titlePg ? -1 : 0; }, function (this: PageSetupObj, v) { this.set({ titlePg: toNumber(v) !== 0 }); }),
  OddAndEvenPagesHeaderFooter: rw(function (this: PageSetupObj) { return this.ctx.wd.settings.evenAndOddHeaders ? -1 : 0; }, function (this: PageSetupObj, v) { this.ctx.wd.settings.evenAndOddHeaders = toNumber(v) !== 0; this.ctx.emit('section'); }),
  SectionStart: rw(function (this: PageSetupObj) { return SECT_START[this.props().type || 'nextPage'] ?? 2; }, function (this: PageSetupObj, v) { this.set({ type: SECT_START_REV[toNumber(v)] || 'nextPage' }); }),
  TextColumns: ro(function (this: PageSetupObj) { return new TextColumnsObj(this); }),
  VerticalAlignment: dummy(0), MirrorMargins: dummy(0), SuppressEndnotes: dummy(0), GutterPos: dummy(0), GutterStyle: dummy(0),
  GutterOnTop: dummy(false), CharsLine: dummy(0), LinesPage: dummy(0), LayoutMode: dummy(0), BookFoldPrinting: dummy(false),
  BookFoldRevPrinting: dummy(false), BookFoldPrintingSheets: dummy(1), TwoPagesOnOne: dummy(false), FirstPageTray: dummy(0), OtherPagesTray: dummy(0),
  ShowGrid: dummy(false), SectionDirection: dummy(1),
  LineNumbering: ro(() => new LineNumberingObj()),
  Borders: ro(() => null),
  TogglePortrait: method([], function (this: PageSetupObj) { this.$invoke('let', 'Orientation', [], null, this.props().orientation === 'landscape' ? 0 : 1); }),
  SetAsTemplateDefault: method([], function () {}),
  Application: ro(function (this: PageSetupObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: PageSetupObj) { return this.ctx.om; }),
});

class LineNumberingObj extends ComObject { get className() { return 'LineNumbering'; } }
defineMembers(LineNumberingObj, { Active: dummy(0), CountBy: dummy(1), DistanceFromText: dummy(0), RestartMode: dummy(0), StartingNumber: dummy(1) });

class TextColumnsObj extends ComObject {
  constructor(public ps: PageSetupObj) { super(); }
  get className() { return 'TextColumns'; }
}
defineMembers(TextColumnsObj, {
  Count: rw(function (this: TextColumnsObj) { return this.ps.props().cols || 1; }, function (this: TextColumnsObj, v) { this.ps.set({ cols: Math.max(1, toNumber(v)) }); }),
  SetCount: method(['NumColumns'], function (this: TextColumnsObj, a) { this.ps.set({ cols: Math.max(1, toNumber(a.get(0))) }); }),
  Spacing: dummy(36), EvenlySpaced: dummy(-1), LineBetween: dummy(0), Width: dummy(0), FlowDirection: dummy(0),
  Add: method(['Width', 'Spacing', 'EvenlySpaced'], function (this: TextColumnsObj) { this.ps.set((p) => ({ cols: (p.cols || 1) + 1 })); return null; }),
});

// ------------------------------------------------------------------ headers / footers

const HF_KIND: Record<number, HeaderKind> = { 1: 'default', 2: 'first', 3: 'even' };

export class HeaderFooterObj extends ComObject {
  constructor(public ctx: DocContext, public kind: HeaderKind, public isHeader: boolean, public sectionIndex: number) { super(); }
  get className() { return 'HeaderFooter'; }
  key() { return `${this.isHeader ? 'header' : 'footer'}:${this.kind}`; }
  story() { return this.ctx.story(this.key()); }
  range(): RangeObj { const st = this.story(); return new RangeObj(this.ctx, st, 0, st.map.length); }
}
defineMembers(HeaderFooterObj, {
  Range: ro(function (this: HeaderFooterObj) { return this.range(); }),
  Exists: rw(function (this: HeaderFooterObj) {
    if (this.kind === 'first') return !!sectionsOf(this.ctx)[this.sectionIndex - 1]?.props.titlePg;
    if (this.kind === 'even') return !!this.ctx.wd.settings.evenAndOddHeaders;
    return true;
  }, function (this: HeaderFooterObj, v) {
    const on = toBool(v);
    if (this.kind === 'first') new PageSetupObj(this.ctx, this.sectionIndex).set({ titlePg: on });
    else if (this.kind === 'even') { this.ctx.wd.settings.evenAndOddHeaders = on; this.ctx.emit('section'); }
  }),
  IsHeader: ro(function (this: HeaderFooterObj) { return this.isHeader; }),
  Index: ro(function (this: HeaderFooterObj) { return ({ default: 1, first: 2, even: 3 } as any)[this.kind]; }),
  LinkToPrevious: rw(function (this: HeaderFooterObj) { return this.sectionIndex > 1; }, function () {}),
  PageNumbers: ro(function (this: HeaderFooterObj) { return new PageNumbersObj(this); }),
  Shapes: ro(() => new (EmptyColl as any)('Shapes')),
  Application: ro(function (this: HeaderFooterObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: HeaderFooterObj) { return this.ctx.om; }),
}, 'Range');

class EmptyColl extends ComObject {
  constructor(public name: string) { super(); }
  get className() { return this.name; }
  $enum() { return []; }
}
defineMembers(EmptyColl, { Count: ro(() => 0), Item: ro(() => { throw wdError(5941); }, ['Index']) }, 'Item');

export class HeadersFootersObj extends ComObject {
  constructor(public ctx: DocContext, public isHeader: boolean, public sectionIndex: number) { super(); }
  get className() { return 'HeadersFooters'; }
  $enum() { return [1, 2, 3].map((i) => new HeaderFooterObj(this.ctx, HF_KIND[i], this.isHeader, this.sectionIndex)); }
}
defineMembers(HeadersFootersObj, {
  Count: ro(() => 3),
  Item: ro(function (this: HeadersFootersObj, a) {
    const k = HF_KIND[toNumber(a.get(0))];
    if (!k) throw wdError(5941);
    return new HeaderFooterObj(this.ctx, k, this.isHeader, this.sectionIndex);
  }, ['Index']),
}, 'Item');

class PageNumberObj extends ComObject {
  constructor(public hf: HeaderFooterObj, public pos: number) { super(); }
  get className() { return 'PageNumber'; }
}
defineMembers(PageNumberObj, {
  Alignment: rw(function (this: PageNumberObj) {
    const st = this.hf.story(); const $p = st.doc.resolve(Math.min(this.pos, st.doc.content.size));
    return ({ left: 0, center: 1, right: 2 } as any)[$p.parent.attrs.align || 'left'] ?? 0;
  }, function (this: PageNumberObj, v) {
    const st = this.hf.story(); const $p = st.doc.resolve(this.pos);
    const align = ({ 0: 'left', 1: 'center', 2: 'right', 3: 'left', 4: 'right' } as any)[toNumber(v)] || 'left';
    st.transact((tr) => tr.setNodeMarkup($p.before(), undefined, { ...$p.parent.attrs, align }));
  }),
  Index: ro(() => 1),
  Delete: method([], function (this: PageNumberObj) { const st = this.hf.story(); const p = this.pos; st.transact((tr) => tr.delete(p, p + 1)); }),
  Select: method([], function () {}), Copy: method([], function () {}), Cut: method([], function () {}),
});

export class PageNumbersObj extends ComObject {
  constructor(public hf: HeaderFooterObj) { super(); }
  get className() { return 'PageNumbers'; }
  positions(): number[] {
    const out: number[] = [];
    this.hf.story().doc.descendants((n, pos) => { if (n.type.name === 'field' && /^\s*PAGE\b/i.test(n.attrs.code)) out.push(pos); return !n.isInline; });
    return out;
  }
  $enum() { return this.positions().map((p) => new PageNumberObj(this.hf, p)); }
}
defineMembers(PageNumbersObj, {
  Count: ro(function (this: PageNumbersObj) { return this.positions().length; }),
  Item: ro(function (this: PageNumbersObj, a) {
    const l = this.positions(); const i = toNumber(a.get(0));
    if (i < 1 || i > l.length) throw wdError(5941);
    return new PageNumberObj(this.hf, l[i - 1]);
  }, ['Index']),
  Add: method(['PageNumberAlignment', 'FirstPage'], function (this: PageNumbersObj, a) {
    const hf = this.hf;
    const st = hf.story();
    const align = ({ 0: 'left', 1: 'center', 2: 'right', 3: 'left', 4: 'right' } as any)[a.has(0) ? toNumber(a.get(0)) : 2] || 'right';
    const field = schema.nodes.field.create({ code: 'PAGE', result: '1' });
    let at = 0;
    st.transact((tr) => {
      const doc = tr.doc;
      const only = doc.childCount === 1 && doc.firstChild!.isTextblock && doc.firstChild!.content.size === 0;
      if (only) {
        tr.setNodeMarkup(0, undefined, { ...doc.firstChild!.attrs, align });
        tr.insert(1, field);
        at = 1;
      } else {
        const p = schema.node('paragraph', { styleId: doc.lastChild?.attrs.styleId ?? null, align }, [field]);
        at = doc.content.size + 1;
        tr.insert(doc.content.size, p);
      }
    });
    if (a.has(1) && !toBool(a.get(1))) new PageSetupObj(hf.ctx, hf.sectionIndex).set({ titlePg: true });
    return new PageNumberObj(hf, at);
  }),
  ShowFirstPageNumber: rw(function (this: PageNumbersObj) { return !sectionsOf(this.hf.ctx)[this.hf.sectionIndex - 1]?.props.titlePg; }, function (this: PageNumbersObj, v) { new PageSetupObj(this.hf.ctx, this.hf.sectionIndex).set({ titlePg: !toBool(v) }); }),
  RestartNumberingAtSection: rw(function (this: PageNumbersObj) { return sectionsOf(this.hf.ctx)[this.hf.sectionIndex - 1]?.props.pgNumStart != null; },
    function (this: PageNumbersObj, v) { new PageSetupObj(this.hf.ctx, this.hf.sectionIndex).set({ pgNumStart: toBool(v) ? 1 : null }); }),
  StartingNumber: rw(function (this: PageNumbersObj) { return sectionsOf(this.hf.ctx)[this.hf.sectionIndex - 1]?.props.pgNumStart ?? 0; },
    function (this: PageNumbersObj, v) { new PageSetupObj(this.hf.ctx, this.hf.sectionIndex).set({ pgNumStart: toNumber(v) }); }),
  NumberStyle: dummy(0), IncludeChapterNumber: dummy(false), HeadingLevelForChapter: dummy(0), ChapterPageSeparator: dummy(0), DoubleQuote: dummy(false),
}, 'Item');

// ------------------------------------------------------------------ sections

export class SectionObj extends ComObject {
  constructor(public ctx: DocContext, public index: number) { super(); }
  get className() { return 'Section'; }
  info(): SectionInfo { const s = sectionsOf(this.ctx)[this.index - 1]; if (!s) throw wdError(5825); return s; }
}
defineMembers(SectionObj, {
  Range: ro(function (this: SectionObj) { const s = this.info(); return new RangeObj(this.ctx, this.ctx.main, s.start, s.end); }),
  PageSetup: rw(function (this: SectionObj) { return new PageSetupObj(this.ctx, this.index); }, function (this: SectionObj, v) {
    if (!(v instanceof PageSetupObj)) return;
    const p = v.props();
    new PageSetupObj(this.ctx, this.index).set({ ...p });
  }),
  Headers: ro(function (this: SectionObj) { return new HeadersFootersObj(this.ctx, true, this.index); }),
  Footers: ro(function (this: SectionObj) { return new HeadersFootersObj(this.ctx, false, this.index); }),
  Index: ro(function (this: SectionObj) { return this.index; }),
  ProtectedForForms: dummy(false),
  Borders: ro(() => null),
  Application: ro(function (this: SectionObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: SectionObj) { return this.ctx.om; }),
});

export class SectionsObj extends ComObject {
  constructor(public ctx: DocContext, public src: SpanSource | null) { super(); }
  get className() { return 'Sections'; }
  list(): SectionInfo[] {
    const all = sectionsOf(this.ctx);
    if (!this.src) return all;
    if (this.src.story() !== this.ctx.main) return [all[0]];
    const [s, e] = this.src.span();
    return all.filter((x) => x.start < Math.max(e, s + 1) && x.end > s);
  }
  $enum() { return this.list().map((x) => new SectionObj(this.ctx, x.index)); }
}
defineMembers(SectionsObj, {
  Count: ro(function (this: SectionsObj) { return this.list().length; }),
  Item: ro(function (this: SectionsObj, a) {
    const l = this.list(); const i = toNumber(deobj(a.get(0)));
    if (i < 1 || i > l.length) throw wdError(5941);
    return new SectionObj(this.ctx, l[i - 1].index);
  }, ['Index']),
  First: ro(function (this: SectionsObj) { return new SectionObj(this.ctx, this.list()[0].index); }),
  Last: ro(function (this: SectionsObj) { const l = this.list(); return new SectionObj(this.ctx, l[l.length - 1].index); }),
  Add: method(['Range', 'Start'], function (this: SectionsObj, a) {
    const r = a.get(0);
    const type = a.has(1) ? toNumber(a.get(1)) : 2;
    const brk = ({ 0: 3, 1: 2, 2: 2, 3: 4, 4: 5 } as any)[type] ?? 2;
    let rr: RangeObj;
    if (r instanceof RangeBase) rr = r.dup();
    else { const m = this.ctx.main.map; rr = new RangeObj(this.ctx, this.ctx.main, m.length, m.length); }
    rr.collapse(1);
    rr.insertBreak(brk);
    return new SectionObj(this.ctx, sectionAt(this.ctx, rr.span()[0]).index);
  }),
  PageSetup: ro(function (this: SectionsObj) { return new PageSetupObj(this.ctx, 'all'); }),
  Application: ro(function (this: SectionsObj) { return this.ctx.om?.app?.appObj ?? null; }),
  Parent: ro(function (this: SectionsObj) { return this.ctx.om; }),
}, 'Item');

export type { ParaSeg };
