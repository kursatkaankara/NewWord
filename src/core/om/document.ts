/**
 * Document, Window, View and the document-level collections (Variables, document properties,
 * StoryRanges, Lists).
 */
import { ComObject, defineMembers, ro, rw, method, dummy, Args } from '../vba/com';
import { toNumber, toStr, toBool, deobj, VbDate, VbRuntimeError, EMPTY, jsDateToVb, toDate, dateParts, isNumericValue } from '../vba/values';
import { ParaSeg, DocContext, Story } from './story';
import { RangeObj, storySource, wdWord, wdCharacter, wdSentence, SpanSource } from './range';
import { SelectionObj } from './selection';
import { StylesObj, StyleOwner } from './styleobj';
import * as coll from './collections';
import { wdError } from './constants';
import { pageCount } from './layout';
import type { WordApp } from './app';

const num = (a: Args, i: number, def: number) => (a.has(i) ? toNumber(a.get(i)) : def);
const str = (a: Args, i: number, def = '') => (a.has(i) ? toStr(a.get(i)) : def);

// ------------------------------------------------------------------ Variables

export class VariableObj extends ComObject {
  constructor(public doc: DocumentObj, public name: string) { super(); }
  get className() { return 'Variable'; }
  get vars() { return this.doc.ctx.wd.variables; }
  key(): string | undefined { const l = this.name.toLowerCase(); for (const k of this.vars.keys()) if (k.toLowerCase() === l) return k; return undefined; }
}
defineMembers(VariableObj, {
  Name: ro(function (this: VariableObj) { const k = this.key(); if (k === undefined) throw wdError(5825); return k; }),
  Value: rw(function (this: VariableObj) {
    const k = this.key();
    if (k === undefined) throw wdError(5825);
    return this.vars.get(k)!;
  }, function (this: VariableObj, v) {
    const k = this.key() ?? this.name;
    this.vars.set(k, toStr(v));
    this.doc.changed();
  }),
  Index: ro(function (this: VariableObj) { const k = this.key(); return k === undefined ? 0 : sortedVarNames(this.doc).indexOf(k) + 1; }),
  Delete: method([], function (this: VariableObj) { const k = this.key(); if (k !== undefined) { this.vars.delete(k); this.doc.changed(); } }),
  Application: ro(function (this: VariableObj) { return this.doc.app.appObj; }),
  Parent: ro(function (this: VariableObj) { return this.doc; }),
}, 'Value');

function sortedVarNames(doc: DocumentObj): string[] {
  return [...doc.ctx.wd.variables.keys()].sort((a, b) => a.toLowerCase().localeCompare(b.toLowerCase()));
}

export class VariablesObj extends ComObject {
  constructor(public doc: DocumentObj) { super(); }
  get className() { return 'Variables'; }
  $enum() { return sortedVarNames(this.doc).map((n) => new VariableObj(this.doc, n)); }
}
defineMembers(VariablesObj, {
  Count: ro(function (this: VariablesObj) { return this.doc.ctx.wd.variables.size; }),
  Item: ro(function (this: VariablesObj, a) {
    const v = deobj(a.get(0));
    if (typeof v === 'number') {
      const names = sortedVarNames(this.doc);
      if (v < 1 || v > names.length) throw wdError(5941);
      return new VariableObj(this.doc, names[v - 1]);
    }
    return new VariableObj(this.doc, toStr(v));
  }, ['Index']),
  Add: method(['Name', 'Value'], function (this: VariablesObj, a) {
    const name = str(a, 0);
    if (!name) throw wdError(5843);
    const o = new VariableObj(this.doc, name);
    if (o.key() !== undefined) throw new VbRuntimeError(5903, 'The variable name already exists.');
    this.doc.ctx.wd.variables.set(name, a.has(1) ? toStr(a.get(1)) : '');
    this.doc.changed();
    return o;
  }),
  Application: ro(function (this: VariablesObj) { return this.doc.app.appObj; }),
  Parent: ro(function (this: VariablesObj) { return this.doc; }),
}, 'Item');

// ------------------------------------------------------------------ document properties

const BUILTIN_PROPS: [string, string | null, number][] = [
  // name, CoreProps key (or computed), msoPropertyType
  ['Title', 'title', 4], ['Subject', 'subject', 4], ['Author', 'creator', 4], ['Keywords', 'keywords', 4], ['Comments', 'description', 4],
  ['Template', 'template', 4], ['Last author', 'lastModifiedBy', 4], ['Revision number', 'revision', 4], ['Application name', 'application', 4],
  ['Last print date', 'lastPrinted', 3], ['Creation date', 'created', 3], ['Last save time', 'modified', 3], ['Total editing time', null, 1],
  ['Number of pages', null, 1], ['Number of words', null, 1], ['Number of characters', null, 1], ['Security', null, 1], ['Category', 'category', 4],
  ['Format', null, 4], ['Manager', 'manager', 4], ['Company', 'company', 4], ['Number of bytes', null, 1], ['Number of lines', null, 1],
  ['Number of paragraphs', null, 1], ['Number of slides', null, 1], ['Number of notes', null, 1], ['Number of hidden Slides', null, 1],
  ['Number of multimedia clips', null, 1], ['Hyperlink base', 'hyperlinkBase', 4], ['Number of characters (with spaces)', null, 1],
  ['Content type', null, 4], ['Content status', 'contentStatus', 4], ['Language', 'language', 4], ['Document version', 'version', 4],
];

const ISO_DATE = /^\d{4}-\d\d-\d\dT\d\d:\d\d(:\d\d(\.\d+)?)?Z?$/;

function isoToVb(s: string): VbDate | null {
  const d = new Date(s);
  if (isNaN(d.getTime())) return null;
  return jsDateToVb(d);
}
function vbToIso(v: any): string {
  const p = dateParts(toDate(v));
  const local = new Date(p.year, p.month - 1, p.day, p.hour, p.minute, p.second);
  return local.toISOString().replace(/\.\d+Z$/, 'Z');
}

export class DocumentPropertyObj extends ComObject {
  constructor(public doc: DocumentObj, public name: string, public builtin: boolean) { super(); }
  get className() { return 'DocumentProperty'; }
  spec() { return BUILTIN_PROPS.find((p) => p[0].toLowerCase() === this.name.toLowerCase()); }
  customKey(): string | undefined { const l = this.name.toLowerCase(); for (const k of this.doc.ctx.wd.customProps.keys()) if (k.toLowerCase() === l) return k; return undefined; }
  getValue(): any {
    const wd = this.doc.ctx.wd;
    if (!this.builtin) {
      const k = this.customKey();
      if (k === undefined) throw wdError(5825);
      const v = wd.customProps.get(k)!;
      if (typeof v === 'string' && ISO_DATE.test(v)) return isoToVb(v) ?? v;
      return v;
    }
    const sp = this.spec()!;
    const content = this.doc.content();
    switch (sp[0]) {
      case 'Number of pages': return pageCount(this.doc.ctx);
      case 'Number of words': return content.computeStatistics(0);
      case 'Number of characters': return content.computeStatistics(3);
      case 'Number of characters (with spaces)': return content.computeStatistics(5);
      case 'Number of lines': return content.computeStatistics(1);
      case 'Number of paragraphs': return content.computeStatistics(4);
      case 'Total editing time': case 'Security': case 'Number of bytes': case 'Number of slides': case 'Number of notes':
      case 'Number of hidden Slides': case 'Number of multimedia clips': return 0;
      case 'Format': return '';
      case 'Application name': return (wd.props as any).application || 'Microsoft Office Word';
      case 'Template': return (wd.props as any).template || wd.attachedTemplate || 'Normal.dotm';
    }
    const v = (wd.props as any)[sp[1]!];
    if (sp[2] === 3) {
      if (!v) throw new VbRuntimeError(-2147467259, 'Automation error\nUnspecified error');
      return isoToVb(v) ?? v;
    }
    return v ?? '';
  }
  setValue(v: any) {
    const wd = this.doc.ctx.wd;
    if (!this.builtin) {
      const k = this.customKey() ?? this.name;
      wd.customProps.set(k, toPropValue(v, propTypeOf(wd.customProps.get(k))));
    } else {
      const sp = this.spec()!;
      if (!sp[1]) return; // computed statistics are read-only (silently ignored by Word)
      (wd.props as any)[sp[1]] = sp[2] === 3 ? vbToIso(v) : toStr(v);
    }
    this.doc.changed();
  }
}

function propTypeOf(v: any): number {
  if (v === undefined) return 4;
  if (typeof v === 'boolean') return 2;
  if (typeof v === 'number') return Number.isInteger(v) ? 1 : 5;
  if (typeof v === 'string' && ISO_DATE.test(v)) return 3;
  return 4;
}
function toPropValue(v: any, type: number): string | number | boolean {
  v = deobj(v);
  switch (type) {
    case 1: return Math.round(toNumber(v));
    case 2: return toBool(v);
    case 3: return vbToIso(v);
    case 5: return toNumber(v);
    default: return toStr(v);
  }
}

defineMembers(DocumentPropertyObj, {
  Name: ro(function (this: DocumentPropertyObj) { return this.builtin ? this.spec()![0] : this.customKey() ?? this.name; }),
  Value: rw(function (this: DocumentPropertyObj) { return this.getValue(); }, function (this: DocumentPropertyObj, v) { this.setValue(v); }),
  Type: rw(function (this: DocumentPropertyObj) {
    if (this.builtin) return this.spec()![2];
    return propTypeOf(this.doc.ctx.wd.customProps.get(this.customKey() ?? ''));
  }, function (this: DocumentPropertyObj, v) {
    if (this.builtin) return;
    const k = this.customKey();
    if (k !== undefined) this.doc.ctx.wd.customProps.set(k, toPropValue(this.doc.ctx.wd.customProps.get(k), toNumber(v)));
  }),
  LinkToContent: rw(() => false, function () {}),
  LinkSource: rw(() => '', function () {}),
  Delete: method([], function (this: DocumentPropertyObj) {
    if (this.builtin) throw new VbRuntimeError(5, 'Invalid procedure call or argument');
    const k = this.customKey();
    if (k !== undefined) { this.doc.ctx.wd.customProps.delete(k); this.doc.changed(); }
  }),
  Application: ro(function (this: DocumentPropertyObj) { return this.doc.app.appObj; }),
  Creator: ro(() => 1297307460),
  Parent: ro(function (this: DocumentPropertyObj) { return this.doc; }),
}, 'Value');

export class DocumentPropertiesObj extends ComObject {
  constructor(public doc: DocumentObj, public builtin: boolean) { super(); }
  get className() { return 'DocumentProperties'; }
  names(): string[] { return this.builtin ? BUILTIN_PROPS.map((p) => p[0]) : [...this.doc.ctx.wd.customProps.keys()]; }
  $enum() { return this.names().map((n) => new DocumentPropertyObj(this.doc, n, this.builtin)); }
}
defineMembers(DocumentPropertiesObj, {
  Count: ro(function (this: DocumentPropertiesObj) { return this.names().length; }),
  Item: ro(function (this: DocumentPropertiesObj, a) {
    const v = deobj(a.get(0));
    const names = this.names();
    if (typeof v === 'number' || (this.builtin && isNumericValue(v) && typeof v !== 'string')) {
      const i = toNumber(v);
      if (i < 1 || i > names.length) throw new VbRuntimeError(5, 'Invalid procedure call or argument');
      return new DocumentPropertyObj(this.doc, names[i - 1], this.builtin);
    }
    const n = toStr(v);
    const hit = names.find((x) => x.toLowerCase() === n.toLowerCase());
    if (!hit) throw new VbRuntimeError(5, 'Invalid procedure call or argument');
    return new DocumentPropertyObj(this.doc, hit, this.builtin);
  }, ['Index']),
  Add: method(['Name', 'LinkToContent', 'Type', 'Value', 'LinkSource'], function (this: DocumentPropertiesObj, a) {
    if (this.builtin) throw new VbRuntimeError(5, 'Invalid procedure call or argument');
    const name = str(a, 0);
    const wd = this.doc.ctx.wd;
    for (const k of wd.customProps.keys()) if (k.toLowerCase() === name.toLowerCase()) throw new VbRuntimeError(-2147467259, 'Automation error\nUnspecified error');
    const type = num(a, 2, 4);
    wd.customProps.set(name, toPropValue(a.has(3) ? a.get(3) : '', type));
    this.doc.changed();
    return new DocumentPropertyObj(this.doc, name, false);
  }),
  Application: ro(function (this: DocumentPropertiesObj) { return this.doc.app.appObj; }),
  Creator: ro(() => 1297307460),
  Parent: ro(function (this: DocumentPropertiesObj) { return this.doc; }),
}, 'Item');

// ------------------------------------------------------------------ Window / Pane / View

export class ZoomObj extends ComObject {
  constructor(public win: WindowObj) { super(); }
  get className() { return 'Zoom'; }
}
defineMembers(ZoomObj, {
  Percentage: rw(function (this: ZoomObj) { return this.win.zoom; }, function (this: ZoomObj, v) {
    const n = Math.round(toNumber(v));
    if (n < 10 || n > 500) throw wdError(5843);
    this.win.zoom = n; this.win.doc.ctx.emit('view');
  }),
  PageFit: rw(function (this: ZoomObj) { return this.win.pageFit; }, function (this: ZoomObj, v) { this.win.pageFit = toNumber(v); this.win.doc.ctx.emit('view'); }),
  PageColumns: dummy(1), PageRows: dummy(1),
}, 'Percentage');

const SEEK_STORY: Record<number, string> = { 1: 'header:default', 2: 'header:first', 3: 'header:even', 4: 'footer:default', 5: 'footer:first', 6: 'footer:even' };

export class ViewObj extends ComObject {
  constructor(public win: WindowObj) { super(); }
  get className() { return 'View'; }
  get ctx(): DocContext { return this.win.doc.ctx; }
  setSeek(n: number) {
    const ctx = this.ctx;
    if (n !== 0 && (ctx.viewType === 1 || ctx.viewType === 2 || ctx.viewType === 6)) throw wdError(4605, 'This method or property is not available because this command is not available for reading.');
    if (n === 0) {
      ctx.seekView = 0;
      const saved = this.win.mainSel;
      ctx.altSel = null;
      if (saved) ctx.selectW(ctx.main, Math.min(saved[0], ctx.main.map.length), Math.min(saved[1], ctx.main.map.length));
      else ctx.emit('selection');
      return;
    }
    if (n === 9 || n === 10) n = n === 9 ? 1 : 4;
    let key = SEEK_STORY[n];
    if (n === 7 || n === 8) {
      const kind = n === 7 ? 'footnote' : 'endnote';
      let id: string | null = null;
      ctx.main.doc.descendants((nd) => { if (!id && nd.type.name === 'footnote_ref' && (nd.attrs.kind || 'footnote') === kind) id = nd.attrs.id; return !id && !nd.isInline; });
      if (!id) throw wdError(4198);
      key = `${kind}:${id}`;
    }
    if (!key) throw wdError(5843);
    if (ctx.seekView === 0) { const sel = ctx.selW(); if (sel.story === ctx.main) this.win.mainSel = [sel.s, sel.e]; }
    ctx.seekView = n;
    const story = ctx.story(key);
    ctx.selectW(story, 0, 0);
  }
}
defineMembers(ViewObj, {
  Type: rw(function (this: ViewObj) { return this.ctx.viewType; }, function (this: ViewObj, v) {
    const t = toNumber(v);
    if (t !== 3 && this.ctx.seekView) this.setSeek(0);
    this.ctx.viewType = t; this.ctx.emit('view');
  }),
  SeekView: rw(function (this: ViewObj) { return this.ctx.seekView; }, function (this: ViewObj, v) { this.setSeek(toNumber(v)); }),
  Zoom: ro(function (this: ViewObj) { return new ZoomObj(this.win); }),
  ShowAll: rw(function (this: ViewObj) { return this.win.showAll; }, function (this: ViewObj, v) { this.win.showAll = toBool(v); this.ctx.emit('view'); }),
  ShowFieldCodes: rw(function (this: ViewObj) { return this.win.showFieldCodes; }, function (this: ViewObj, v) { this.win.showFieldCodes = toBool(v); this.ctx.emit('view'); }),
  ShowParagraphs: rw(function (this: ViewObj) { return this.win.showAll; }, function (this: ViewObj, v) { this.win.showAll = toBool(v); this.ctx.emit('view'); }),
  ShowHiddenText: dummy(false), ShowTabs: dummy(false), ShowSpaces: dummy(false), ShowHyphens: dummy(false), ShowBookmarks: dummy(false),
  ShowDrawings: dummy(true), ShowPicturePlaceHolders: dummy(false), ShowTextBoundaries: dummy(false), ShowHighlight: dummy(true),
  ShowRevisionsAndComments: dummy(true), ShowComments: dummy(true), ShowInsertionsAndDeletions: dummy(true), ShowFormatChanges: dummy(true),
  RevisionsView: dummy(0), RevisionsFilter: ro(() => null), MarkupMode: dummy(0), Draft: dummy(false), FullScreen: dummy(false),
  SplitSpecial: dummy(0), TableGridlines: dummy(true), ShowFirstLineOnly: dummy(false), ShowFormat: dummy(true), DisplayPageBoundaries: dummy(true),
  DisplayBackgrounds: dummy(false), ShowMainTextLayer: dummy(true), ShowOptionalBreaks: dummy(false), ReadingLayout: dummy(false),
  ShowCropMarks: dummy(true), ShowXMLMarkup: dummy(false), ShowObjectAnchors: dummy(false), Magnifier: dummy(false), WrapToWindow: dummy(false),
  ShowOtherAuthors: dummy(true), ShowMarkupAreaHighlight: dummy(false), Panning: dummy(false), ConflictMode: dummy(false),
  NextHeaderFooter: method([], function () {}),
  PreviousHeaderFooter: method([], function () {}),
  ShowHeading: method(['Level'], function () {}),
  ShowAllHeadings: method([], function () {}),
  CollapseOutline: method(['Range'], function () {}),
  ExpandOutline: method(['Range'], function () {}),
}, 'Type');

export class PaneObj extends ComObject {
  constructor(public win: WindowObj) { super(); }
  get className() { return 'Pane'; }
}
defineMembers(PaneObj, {
  View: ro(function (this: PaneObj) { return this.win.view; }),
  Selection: ro(function (this: PaneObj) { return this.win.doc.selection; }),
  Document: ro(function (this: PaneObj) { return this.win.doc; }),
  Index: ro(() => 1),
  Zooms: ro(function (this: PaneObj) { return new ZoomObj(this.win); }),
  Activate: method([], function (this: PaneObj) { this.win.doc.activate(); }),
  Close: method([], function () {}),
  SmallScroll: method(['Down', 'Up', 'ToRight', 'ToLeft'], function () {}),
  LargeScroll: method(['Down', 'Up', 'ToRight', 'ToLeft'], function () {}),
  PageScroll: method(['Down', 'Up'], function () {}),
  AutoScroll: method(['Velocity'], function () {}),
  DisplayRulers: dummy(true), DisplayVerticalRuler: dummy(true), HorizontalPercentScrolled: dummy(0), VerticalPercentScrolled: dummy(0),
  MinimumFontSize: dummy(8), BrowseWidth: dummy(0), Frameset: ro(() => null), Pages: ro(() => new coll.EmptyCollection('Pages')),
  Next: ro(() => null), Previous: ro(() => null),
  Application: ro(function (this: PaneObj) { return this.win.doc.app.appObj; }),
  Parent: ro(function (this: PaneObj) { return this.win; }),
});

export class PanesObj extends ComObject {
  constructor(public win: WindowObj) { super(); }
  get className() { return 'Panes'; }
  $enum() { return [this.win.pane]; }
}
defineMembers(PanesObj, {
  Count: ro(() => 1),
  Item: ro(function (this: PanesObj, a) { if (num(a, 0, 1) !== 1) throw wdError(5941); return this.win.pane; }, ['Index']),
  Add: method(['SplitVertical'], function (this: PanesObj) { return this.win.pane; }),
}, 'Item');

export class WindowObj extends ComObject {
  zoom = 100;
  pageFit = 0;
  showAll = false;
  showFieldCodes = false;
  mainSel: [number, number] | null = null;
  view: ViewObj;
  pane: PaneObj;
  windowState = 0;
  constructor(public doc: DocumentObj) { super(); this.view = new ViewObj(this); this.pane = new PaneObj(this); }
  get className() { return 'Window'; }
}
defineMembers(WindowObj, {
  Caption: rw(function (this: WindowObj) { return this.doc.caption ?? this.doc.name; }, function (this: WindowObj, v) { this.doc.caption = toStr(v); this.doc.app.host.windowChanged?.(this.doc.ctx); }),
  View: ro(function (this: WindowObj) { return this.view; }),
  ActivePane: ro(function (this: WindowObj) { return this.pane; }),
  Panes: ro(function (this: WindowObj) { return new PanesObj(this); }),
  Selection: ro(function (this: WindowObj) { return this.doc.selection; }),
  Document: ro(function (this: WindowObj) { return this.doc; }),
  Activate: method([], function (this: WindowObj) { this.doc.activate(); }),
  Close: method(['SaveChanges', 'RouteDocument'], function (this: WindowObj, a) { this.doc.close(a.has(0) ? toNumber(a.get(0)) : -2); }),
  WindowState: rw(function (this: WindowObj) { return this.windowState; }, function (this: WindowObj, v) { this.windowState = toNumber(v); this.doc.app.host.windowChanged?.(this.doc.ctx); }),
  Visible: rw(function (this: WindowObj) { return this.doc.ctx.visible; }, function (this: WindowObj, v) { this.doc.ctx.visible = toBool(v); this.doc.app.host.windowChanged?.(this.doc.ctx); }),
  Active: ro(function (this: WindowObj) { return this.doc.app.active === this.doc.ctx; }),
  Index: ro(function (this: WindowObj) { return this.doc.app.windowOrder().indexOf(this.doc.ctx) + 1; }),
  WindowNumber: ro(() => 1),
  Type: ro(() => 0),
  Width: dummy(800), Height: dummy(600), Left: dummy(0), Top: dummy(0), UsableWidth: dummy(780), UsableHeight: dummy(560),
  Split: dummy(false), SplitVertical: dummy(0), DisplayRulers: dummy(true), DisplayVerticalRuler: dummy(true),
  DisplayScreenTips: dummy(true), DisplayHorizontalScrollBar: dummy(true), DisplayVerticalScrollBar: dummy(true),
  DisplayLeftScrollBar: dummy(false), DisplayRightRuler: dummy(false), DocumentMap: dummy(false), DocumentMapPercentWidth: dummy(25),
  EnvelopeVisible: dummy(false), HorizontalPercentScrolled: dummy(0), VerticalPercentScrolled: dummy(0), StyleAreaWidth: dummy(0),
  ShowSourceDocuments: dummy(0), Thumbnails: dummy(false), IMEMode: dummy(0), ShowRibbon: dummy(true),
  SmallScroll: method(['Down', 'Up', 'ToRight', 'ToLeft'], function () {}),
  LargeScroll: method(['Down', 'Up', 'ToRight', 'ToLeft'], function () {}),
  PageScroll: method(['Down', 'Up'], function () {}),
  ScrollIntoView: method(['Obj', 'Start'], function () {}),
  ToggleShowAllReviewers: method([], function () {}),
  ToggleRibbon: method([], function () {}),
  NewWindow: method([], function (this: WindowObj) { return this; }),
  PrintOut: method([], function (this: WindowObj) { if (this.doc.app.beforePrint(this.doc.ctx)) this.doc.app.host.print?.(this.doc.ctx); }),
  GetPoint: method(['ScreenPixelsLeft', 'ScreenPixelsTop', 'ScreenPixelsWidth', 'ScreenPixelsHeight', 'obj'], function () {}),
  RangeFromPoint: method(['x', 'y'], function (this: WindowObj) { return this.doc.range(0, 0); }),
  Next: ro(function (this: WindowObj) { const o = this.doc.app.windowOrder(); const i = o.indexOf(this.doc.ctx); return o[i + 1]?.om?.window ?? null; }),
  Previous: ro(function (this: WindowObj) { const o = this.doc.app.windowOrder(); const i = o.indexOf(this.doc.ctx); return i > 0 ? o[i - 1]?.om?.window ?? null : null; }),
  Application: ro(function (this: WindowObj) { return this.doc.app.appObj; }),
  Parent: ro(function (this: WindowObj) { return this.doc.app.appObj; }),
}, 'Caption');

export class WindowsObj extends ComObject {
  constructor(public app: WordApp, public only: DocumentObj | null = null) { super(); }
  get className() { return 'Windows'; }
  list(): WindowObj[] {
    if (this.only) return [this.only.window];
    return this.app.windowOrder().map((c) => (c.om as DocumentObj).window);
  }
  $enum() { return this.list(); }
}
defineMembers(WindowsObj, {
  Count: ro(function (this: WindowsObj) { return this.list().length; }),
  Item: ro(function (this: WindowsObj, a) {
    const v = deobj(a.get(0));
    const l = this.list();
    if (typeof v === 'number') { if (v < 1 || v > l.length) throw wdError(5941); return l[v - 1]; }
    const n = toStr(v).toLowerCase();
    const w = l.find((x) => (x.doc.caption ?? x.doc.name).toLowerCase() === n || x.doc.name.toLowerCase() === n);
    if (!w) throw wdError(5941);
    return w;
  }, ['Index']),
  Add: method(['Window'], function (this: WindowsObj) { return this.app.active ? (this.app.active.om as DocumentObj).window : null; }),
  Arrange: method(['ArrangeStyle'], function () {}),
  CompareSideBySideWith: method(['Document'], function () { return true; }),
  BreakSideBySide: method([], function () { return true; }),
  ResetPositionsSideBySide: method([], function () {}),
  SyncScrollingSideBySide: dummy(false),
  Application: ro(function (this: WindowsObj) { return this.app.appObj; }),
  Parent: ro(function (this: WindowsObj) { return this.app.appObj; }),
}, 'Item');

// ------------------------------------------------------------------ StoryRanges / Lists

export class StoryRangesObj extends ComObject {
  constructor(public doc: DocumentObj) { super(); }
  get className() { return 'StoryRanges'; }
  stories(): Story[] {
    const ctx = this.doc.ctx;
    const wd = ctx.wd;
    const out: Story[] = [ctx.main];
    const firstNote = (kind: string) => {
      let id: string | null = null;
      ctx.main.doc.descendants((n) => { if (!id && n.type.name === 'footnote_ref' && (n.attrs.kind || 'footnote') === kind) id = n.attrs.id; return !id && !n.isInline; });
      return id;
    };
    const fn = firstNote('footnote');
    if (fn) out.push(ctx.story('footnote:' + fn));
    const en = firstNote('endnote');
    if (en) out.push(ctx.story('endnote:' + en));
    for (const [key, k] of [['header:even', 'even'], ['header:default', 'default'], ['footer:even', 'even'], ['footer:default', 'default'], ['header:first', 'first'], ['footer:first', 'first']] as const) {
      const store = key.startsWith('header') ? wd.headers : wd.footers;
      if (store[k as 'even']) out.push(ctx.story(key));
    }
    return out;
  }
  byType(t: number): Story | null {
    return this.stories().find((s) => s.type === t) ?? null;
  }
  $enum() { return this.stories().map((s) => new RangeObj(this.doc.ctx, s, 0, s.map.length)); }
}
defineMembers(StoryRangesObj, {
  Count: ro(function (this: StoryRangesObj) { return this.stories().length; }),
  Item: ro(function (this: StoryRangesObj, a) {
    const s = this.byType(num(a, 0, 1));
    if (!s) throw wdError(5941);
    return new RangeObj(this.doc.ctx, s, 0, s.map.length);
  }, ['Index']),
  Application: ro(function (this: StoryRangesObj) { return this.doc.app.appObj; }),
  Parent: ro(function (this: StoryRangesObj) { return this.doc; }),
}, 'Item');

export class ListsObj extends ComObject {
  constructor(public doc: DocumentObj, public src: SpanSource | null = null) { super(); }
  get className() { return 'Lists'; }
  groups(): RangeObj[] {
    const ctx = this.doc.ctx;
    const map = ctx.main.map;
    const groups = new Map<string, [number, number]>();
    const order: string[] = [];
    for (const s of map.segs) {
      if (s.kind !== 'para') continue;
      const n = coll.effectiveNum(ctx.wd, (s as ParaSeg).node);
      if (!n.numId || n.numId === '0') continue;
      const g = groups.get(n.numId);
      if (g) g[1] = s.w + s.len + 1;
      else { groups.set(n.numId, [s.w, s.w + s.len + 1]); order.push(n.numId); }
    }
    // Word lists the most recently started list first
    return order.map((id) => groups.get(id)!).sort((a, b) => b[0] - a[0]).map(([a, b]) => new RangeObj(ctx, ctx.main, a, b));
  }
  $enum() { return this.groups().map((r) => new coll.ListObj(r)); }
}
defineMembers(ListsObj, {
  Count: ro(function (this: ListsObj) { return this.groups().length; }),
  Item: ro(function (this: ListsObj, a) {
    const g = this.groups(); const i = num(a, 0, 1);
    if (i < 1 || i > g.length) throw wdError(5941);
    return new coll.ListObj(g[i - 1]);
  }, ['Index']),
  Application: ro(function (this: ListsObj) { return this.doc.app.appObj; }),
  Parent: ro(function (this: ListsObj) { return this.doc; }),
}, 'Item');

// ------------------------------------------------------------------ VBProject (minimal VBIDE)

export class CodeModuleObj extends ComObject {
  constructor(public doc: DocumentObj, public modName: string) { super(); }
  get className() { return 'CodeModule'; }
  mod() { const m = this.doc.ctx.wd.vba?.modules.find((x) => x.name.toLowerCase() === this.modName.toLowerCase()); if (!m) throw wdError(5825); return m; }
  lines(): string[] { const { body } = splitAttrs(this.mod().code); return body === '' ? [] : body.replace(/\r\n/g, '\n').split('\n'); }
  setLines(lines: string[]) {
    const m = this.mod();
    const { attrs } = splitAttrs(m.code);
    m.code = (attrs.length ? attrs.join('\r\n') + '\r\n' : '') + lines.join('\r\n');
    const vba = this.doc.ctx.wd.vba!;
    vba.dirty = true;
    this.doc.changed();
    this.doc.app.invalidateMacros(this.doc.ctx);
  }
}
function splitAttrs(code: string): { attrs: string[]; body: string } {
  const lines = code.replace(/\r\n/g, '\n').split('\n');
  let i = 0;
  while (i < lines.length && /^\s*(Attribute\s+VB_|VERSION\s+\d|BEGIN\b|END\s*$|\s+(MultiUse|Persistable|DataBindingBehavior|DataSourceBehavior|MTSTransactionMode)\b)/i.test(lines[i])) i++;
  return { attrs: lines.slice(0, i), body: lines.slice(i).join('\n') };
}
defineMembers(CodeModuleObj, {
  CountOfLines: ro(function (this: CodeModuleObj) { return this.lines().length; }),
  CountOfDeclarationLines: ro(function (this: CodeModuleObj) {
    const l = this.lines(); let n = 0;
    for (let i = 0; i < l.length; i++) { if (/^\s*((Public|Private|Friend|Static)\s+)*(Sub|Function|Property)\b/i.test(l[i])) break; if (/\S/.test(l[i])) n = i + 1; }
    return n;
  }),
  Lines: ro(function (this: CodeModuleObj, a) { const l = this.lines(); const s = num(a, 0, 1); const c = num(a, 1, 1); return l.slice(s - 1, s - 1 + c).join('\r\n'); }, ['StartLine', 'Count']),
  InsertLines: method(['Line', 'Code'], function (this: CodeModuleObj, a) {
    const l = this.lines(); const at = Math.max(1, Math.min(num(a, 0, 1), l.length + 1));
    l.splice(at - 1, 0, ...str(a, 1).replace(/\r\n/g, '\n').split('\n'));
    this.setLines(l);
  }),
  DeleteLines: method(['StartLine', 'Count'], function (this: CodeModuleObj, a) { const l = this.lines(); l.splice(num(a, 0, 1) - 1, num(a, 1, 1)); this.setLines(l); }),
  ReplaceLine: method(['Line', 'Code'], function (this: CodeModuleObj, a) { const l = this.lines(); l[num(a, 0, 1) - 1] = str(a, 1); this.setLines(l); }),
  AddFromString: method(['String'], function (this: CodeModuleObj, a) {
    const l = this.lines(); let at = 0;
    for (let i = 0; i < l.length; i++) { if (/^\s*((Public|Private|Friend|Static)\s+)*(Sub|Function|Property)\b/i.test(l[i])) break; at = i + 1; }
    l.splice(at, 0, ...str(a, 0).replace(/\r\n/g, '\n').split('\n'));
    this.setLines(l);
  }),
  AddFromFile: method(['FileName'], function (this: CodeModuleObj, a) {
    const data = this.doc.app.readFile(str(a, 0));
    const text = new TextDecoder('latin1').decode(data);
    const l = this.lines(); l.push(...splitAttrs(text).body.split('\n')); this.setLines(l);
  }),
  Find: method(['Target', 'StartLine', 'StartColumn', 'EndLine', 'EndColumn', 'WholeWord', 'MatchCase', 'PatternSearch'], function (this: CodeModuleObj, a) {
    const t = str(a, 0); const mc = a.has(6) ? toBool(a.get(6)) : false;
    return this.lines().some((x) => (mc ? x : x.toLowerCase()).includes(mc ? t : t.toLowerCase()));
  }),
  ProcStartLine: ro(function (this: CodeModuleObj, a) {
    const name = str(a, 0).toLowerCase();
    const l = this.lines();
    const i = l.findIndex((x) => new RegExp(`^\\s*((Public|Private|Friend|Static)\\s+)*(Sub|Function|Property\\s+(Get|Let|Set))\\s+${name}\\b`, 'i').test(x));
    return i + 1;
  }, ['ProcName', 'ProcKind']),
  ProcCountLines: ro(function (this: CodeModuleObj, a) {
    const name = str(a, 0).toLowerCase();
    const l = this.lines();
    const i = l.findIndex((x) => new RegExp(`^\\s*((Public|Private|Friend|Static)\\s+)*(Sub|Function|Property\\s+(Get|Let|Set))\\s+${name}\\b`, 'i').test(x));
    if (i < 0) return 0;
    let j = i; while (j < l.length && !/^\s*End\s+(Sub|Function|Property)\b/i.test(l[j])) j++;
    return j - i + 1;
  }, ['ProcName', 'ProcKind']),
  Name: ro(function (this: CodeModuleObj) { return this.mod().name; }),
  Parent: ro(function (this: CodeModuleObj) { return new VBComponentObj(this.doc, this.modName); }),
});

export class VBComponentObj extends ComObject {
  constructor(public doc: DocumentObj, public modName: string) { super(); }
  get className() { return 'VBComponent'; }
}
defineMembers(VBComponentObj, {
  Name: rw(function (this: VBComponentObj) { return new CodeModuleObj(this.doc, this.modName).mod().name; }, function (this: VBComponentObj, v) {
    const m = new CodeModuleObj(this.doc, this.modName).mod();
    m.name = toStr(v); this.modName = m.name; this.doc.ctx.wd.vba!.dirty = true; this.doc.app.invalidateMacros(this.doc.ctx);
  }),
  Type: ro(function (this: VBComponentObj) { const t = new CodeModuleObj(this.doc, this.modName).mod().type; return ({ standard: 1, class: 2, form: 3, document: 100 } as any)[t]; }),
  CodeModule: ro(function (this: VBComponentObj) { return new CodeModuleObj(this.doc, this.modName); }),
  Export: method(['FileName'], function (this: VBComponentObj, a) {
    const code = new CodeModuleObj(this.doc, this.modName).mod().code;
    this.doc.app.writeFile(str(a, 0), new TextEncoder().encode(code));
  }),
  Activate: method([], function () {}),
  Properties: ro(() => new coll.EmptyCollection('Properties')),
  Designer: ro(() => null),
  Saved: ro(() => true),
});

export class VBComponentsObj extends ComObject {
  constructor(public doc: DocumentObj) { super(); }
  get className() { return 'VBComponents'; }
  ensure() {
    const wd = this.doc.ctx.wd;
    if (!wd.vba) wd.vba = { name: 'Project', modules: [{ name: 'ThisDocument', type: 'document', code: '' }], raw: null, dirty: true };
    return wd.vba;
  }
  $enum() { return this.ensure().modules.map((m) => new VBComponentObj(this.doc, m.name)); }
}
defineMembers(VBComponentsObj, {
  Count: ro(function (this: VBComponentsObj) { return this.ensure().modules.length; }),
  Item: ro(function (this: VBComponentsObj, a) {
    const v = deobj(a.get(0)); const mods = this.ensure().modules;
    const m = typeof v === 'number' ? mods[v - 1] : mods.find((x) => x.name.toLowerCase() === toStr(v).toLowerCase());
    if (!m) throw new VbRuntimeError(9);
    return new VBComponentObj(this.doc, m.name);
  }, ['Index']),
  Add: method(['ComponentType'], function (this: VBComponentsObj, a) {
    const t = num(a, 0, 1);
    const vba = this.ensure();
    const base = t === 2 ? 'Class' : t === 3 ? 'UserForm' : 'Module';
    let i = 1; while (vba.modules.some((m) => m.name.toLowerCase() === (base + i).toLowerCase())) i++;
    const name = base + i;
    vba.modules.push({ name, type: t === 2 ? 'class' : t === 3 ? 'form' : 'standard', code: '' });
    vba.dirty = true;
    this.doc.app.invalidateMacros(this.doc.ctx);
    return new VBComponentObj(this.doc, name);
  }),
  Remove: method(['VBComponent'], function (this: VBComponentsObj, a) {
    const c = a.get(0) as VBComponentObj; const vba = this.ensure();
    vba.modules = vba.modules.filter((m) => m.name.toLowerCase() !== c.modName.toLowerCase());
    vba.dirty = true;
    this.doc.app.invalidateMacros(this.doc.ctx);
  }),
  Import: method(['FileName'], function (this: VBComponentsObj, a) {
    const path = str(a, 0);
    const text = new TextDecoder('latin1').decode(this.doc.app.readFile(path));
    const nm = /Attribute\s+VB_Name\s*=\s*"([^"]+)"/i.exec(text)?.[1] || path.split(/[\\/]/).pop()!.replace(/\.\w+$/, '');
    const type = /\.cls$/i.test(path) ? 'class' : /\.frm$/i.test(path) ? 'form' : 'standard';
    const vba = this.ensure();
    vba.modules.push({ name: nm, type, code: text.replace(/\r?\n/g, '\r\n') });
    vba.dirty = true;
    this.doc.app.invalidateMacros(this.doc.ctx);
    return new VBComponentObj(this.doc, nm);
  }),
}, 'Item');

export class VBProjectObj extends ComObject {
  constructor(public doc: DocumentObj) { super(); }
  get className() { return 'VBProject'; }
}
defineMembers(VBProjectObj, {
  Name: rw(function (this: VBProjectObj) { return this.doc.ctx.wd.vba?.name ?? 'Project'; }, function (this: VBProjectObj, v) { new VBComponentsObj(this.doc).ensure().name = toStr(v); }),
  VBComponents: ro(function (this: VBProjectObj) { return new VBComponentsObj(this.doc); }),
  References: ro(() => new coll.EmptyCollection('References')),
  Protection: ro(function (this: VBProjectObj) { return this.doc.ctx.wd.vba?.locked ? 1 : 0; }),
  Description: dummy(''), HelpFile: dummy(''), Mode: ro(() => 0), Type: ro(() => 0),
  FileName: ro(function (this: VBProjectObj) { return this.doc.ctx.wd.filePath ?? ''; }),
  Saved: ro(() => true),
});

// ------------------------------------------------------------------ Document

export class DocumentObj extends ComObject {
  selection: SelectionObj;
  window: WindowObj;
  untitledName: string;
  caption: string | null = null;
  protection = -1;
  protectPassword = '';
  styleOwner: StyleOwner;
  readOnlyFile = false;
  closed = false;
  constructor(public app: WordApp, public ctx: DocContext, untitledName: string) {
    super();
    ctx.om = this;
    this.untitledName = untitledName;
    this.selection = new SelectionObj(ctx);
    this.window = new WindowObj(this);
    const self = this;
    this.styleOwner = {
      styles: () => self.ctx.wd.styles,
      lang: () => self.app.lang,
      changed: () => { self.changed(); self.ctx.emit('styles'); },
      app: () => self.app.appObj,
      doc: () => self,
    };
  }
  get className() { return 'Document'; }
  get name(): string { return this.ctx.wd.name || this.untitledName; }
  get fullName(): string { return this.ctx.wd.filePath || this.name; }
  get path(): string { const p = this.ctx.wd.filePath; if (!p) return ''; const i = Math.max(p.lastIndexOf('/'), p.lastIndexOf('\\')); return i > 0 ? p.slice(0, i) : ''; }
  changed() { this.ctx.saved = false; }
  protectedForEdit(): boolean { return this.protection === 3 || this.protection === 1 || this.protection === 2; }
  content(): RangeObj { const m = this.ctx.main.map; return new RangeObj(this.ctx, this.ctx.main, 0, m.length); }
  range(s: number, e: number): RangeObj {
    const len = this.ctx.main.map.length;
    s = Math.max(0, Math.min(s, len)); e = Math.max(0, Math.min(e, len));
    if (e < s) [s, e] = [e, s];
    return new RangeObj(this.ctx, this.ctx.main, s, e);
  }
  src(): SpanSource { return storySource(this.ctx, this.ctx.main); }
  activate() { this.app.activate(this.ctx); }
  close(saveChanges: number) { this.app.closeDocument(this.ctx, saveChanges); }
}

const FORMAT_OF_SOURCE: Record<string, number> = { doc: 0, dot: 1, txt: 2, rtf: 6, html: 8, htm: 8, mht: 9, mhtml: 9, xml: 11, docx: 12, docm: 13, dotx: 14, dotm: 15, pdf: 17, odt: 23 };

defineMembers(DocumentObj, {
  Name: ro(function (this: DocumentObj) { return this.name; }),
  FullName: ro(function (this: DocumentObj) { return this.fullName; }),
  Path: ro(function (this: DocumentObj) { return this.path; }),
  Content: ro(function (this: DocumentObj) { return this.content(); }),
  Range: method(['Start', 'End'], function (this: DocumentObj, a) {
    const len = this.ctx.main.map.length;
    const s = a.has(0) ? toNumber(a.get(0)) : 0;
    const e = a.has(1) ? toNumber(a.get(1)) : a.has(0) ? s : len;
    if (!a.has(0) && !a.has(1)) return this.range(0, len);
    if (s < 0 || e < 0) throw wdError(5843);
    return this.range(s, a.has(1) ? e : len);
  }),
  Paragraphs: ro(function (this: DocumentObj) { return new coll.ParagraphsObj(this.src()); }),
  Words: ro(function (this: DocumentObj) { return new coll.UnitListObj(this.src(), wdWord, 'Words'); }),
  Characters: ro(function (this: DocumentObj) { return new coll.UnitListObj(this.src(), wdCharacter, 'Characters'); }),
  Sentences: ro(function (this: DocumentObj) { return new coll.UnitListObj(this.src(), wdSentence, 'Sentences'); }),
  Tables: ro(function (this: DocumentObj) { return new coll.TablesObj(this.ctx, this.ctx.main, this.src()); }),
  Bookmarks: ro(function (this: DocumentObj) { return new coll.BookmarksObj(this.ctx, null); }),
  Fields: ro(function (this: DocumentObj) { return new coll.FieldsObj(this.ctx, this.ctx.main, null); }),
  Hyperlinks: ro(function (this: DocumentObj) { return new coll.HyperlinksObj(this.ctx, this.ctx.main, null); }),
  InlineShapes: ro(function (this: DocumentObj) { return new coll.InlineShapesObj(this.ctx, this.ctx.main, null); }),
  Shapes: ro(() => new coll.EmptyCollection('Shapes')),
  Footnotes: ro(function (this: DocumentObj) { return new coll.FootnotesObj(this.ctx, 'footnote', null); }),
  Endnotes: ro(function (this: DocumentObj) { return new coll.FootnotesObj(this.ctx, 'endnote', null); }),
  Sections: ro(function (this: DocumentObj) { return new coll.SectionsObj(this.ctx, null); }),
  Comments: ro(function (this: DocumentObj) { return new coll.CommentsObj(this.ctx); }),
  Revisions: ro(() => new coll.RevisionsStub()),
  ListParagraphs: ro(function (this: DocumentObj) { return new coll.ParagraphsObj(this.src(), true); }),
  Lists: ro(function (this: DocumentObj) { return new ListsObj(this); }),
  ListTemplates: ro(() => new coll.EmptyCollection('ListTemplates')),
  Styles: ro(function (this: DocumentObj) { return new StylesObj(this.styleOwner); }),
  Variables: ro(function (this: DocumentObj) { return new VariablesObj(this); }),
  BuiltInDocumentProperties: ro(function (this: DocumentObj) { return new DocumentPropertiesObj(this, true); }),
  CustomDocumentProperties: ro(function (this: DocumentObj) { return new DocumentPropertiesObj(this, false); }),
  StoryRanges: ro(function (this: DocumentObj) { return new StoryRangesObj(this); }),
  ContentControls: ro(() => new coll.EmptyCollection('ContentControls')),
  FormFields: ro(() => new coll.EmptyCollection('FormFields')),
  Frames: ro(() => new coll.EmptyCollection('Frames')),
  TablesOfContents: ro(() => new coll.EmptyCollection('TablesOfContents')),
  TablesOfFigures: ro(() => new coll.EmptyCollection('TablesOfFigures')),
  TablesOfAuthorities: ro(() => new coll.EmptyCollection('TablesOfAuthorities')),
  Indexes: ro(() => new coll.EmptyCollection('Indexes')),
  OMaths: ro(() => new coll.EmptyCollection('OMaths')),
  Subdocuments: ro(() => new coll.EmptyCollection('Subdocuments')),
  XMLNodes: ro(() => new coll.EmptyCollection('XMLNodes')),
  CustomXMLParts: ro(() => new coll.EmptyCollection('CustomXMLParts')),
  PageSetup: rw(function (this: DocumentObj) { return new coll.PageSetupObj(this.ctx, 'all'); }, function (this: DocumentObj, v) {
    if (v instanceof coll.PageSetupObj) new coll.PageSetupObj(this.ctx, 'all').set({ ...v.props() });
  }),
  ActiveWindow: ro(function (this: DocumentObj) { return this.window; }),
  Windows: ro(function (this: DocumentObj) { return new WindowsObj(this.app, this); }),
  Saved: rw(function (this: DocumentObj) { return this.ctx.saved; }, function (this: DocumentObj, v) { this.ctx.saved = toBool(v); }),
  ReadOnly: ro(function (this: DocumentObj) { return this.readOnlyFile; }),
  ReadOnlyRecommended: dummy(false),
  Save: method(['NoPrompt', 'OriginalFormat'], function (this: DocumentObj) { this.app.saveDocument(this.ctx, null, null); }),
  SaveAs: method(['FileName', 'FileFormat', 'LockComments', 'Password', 'AddToRecentFiles', 'WritePassword', 'ReadOnlyRecommended', 'EmbedTrueTypeFonts', 'SaveNativePictureFormat', 'SaveFormsData', 'SaveAsAOCELetter', 'Encoding', 'InsertLineBreaks', 'AllowSubstitutions', 'LineEnding', 'AddBiDiMarks'], function (this: DocumentObj, a) {
    this.app.saveDocument(this.ctx, a.has(0) ? str(a, 0) : this.name, a.has(1) ? toNumber(a.get(1)) : null, a.has(11) ? toNumber(a.get(11)) : null);
  }),
  SaveAs2: method(['FileName', 'FileFormat', 'LockComments', 'Password', 'AddToRecentFiles', 'WritePassword', 'ReadOnlyRecommended', 'EmbedTrueTypeFonts', 'SaveNativePictureFormat', 'SaveFormsData', 'SaveAsAOCELetter', 'Encoding', 'InsertLineBreaks', 'AllowSubstitutions', 'LineEnding', 'AddBiDiMarks', 'CompatibilityMode'], function (this: DocumentObj, a) {
    this.app.saveDocument(this.ctx, a.has(0) ? str(a, 0) : this.name, a.has(1) ? toNumber(a.get(1)) : null, a.has(11) ? toNumber(a.get(11)) : null);
  }),
  SaveFormat: ro(function (this: DocumentObj) { return FORMAT_OF_SOURCE[this.ctx.wd.sourceFormat] ?? 12; }),
  Close: method(['SaveChanges', 'OriginalFormat', 'RouteDocument'], function (this: DocumentObj, a) { this.close(a.has(0) ? toNumber(a.get(0)) : -2); }),
  Activate: method([], function (this: DocumentObj) { this.activate(); }),
  Select: method([], function (this: DocumentObj) { const m = this.ctx.main.map; this.ctx.selectW(this.ctx.main, 0, m.length); }),
  PrintOut: method(['Background', 'Append', 'Range', 'OutputFileName', 'From', 'To', 'Item', 'Copies', 'Pages', 'PageType', 'PrintToFile', 'Collate', 'FileName', 'ActivePrinterMacGX', 'ManualDuplexPrint'], function (this: DocumentObj, a) {
    if (!this.app.beforePrint(this.ctx)) return;
    if (a.has(3) && str(a, 3)) this.app.host.exportPdf?.(this.ctx, str(a, 3));
    else this.app.host.print?.(this.ctx);
  }),
  PrintPreview: rw(() => false, function () {}),
  ClosePrintPreview: method([], function () {}),
  ExportAsFixedFormat: method(['OutputFileName', 'ExportFormat', 'OpenAfterExport', 'OptimizeFor', 'Range', 'From', 'To', 'Item', 'IncludeDocProps', 'KeepIRM', 'CreateBookmarks', 'DocStructureTags', 'BitmapMissingFonts', 'UseISO19005_1', 'FixedFormatExtClassPtr'], function (this: DocumentObj, a) {
    const path = str(a, 0);
    if (!this.app.host.exportPdf) throw wdError(4198);
    this.app.host.exportPdf(this.ctx, path);
    if (a.has(2) && toBool(a.get(2))) this.app.host.openUrl?.(path);
  }),
  ExportAsFixedFormat2: method(['OutputFileName', 'ExportFormat', 'OpenAfterExport'], function (this: DocumentObj, a) {
    if (!this.app.host.exportPdf) throw wdError(4198);
    this.app.host.exportPdf(this.ctx, str(a, 0));
  }),
  Undo: method(['Times'], function (this: DocumentObj, a) { return this.ctx.undo(num(a, 0, 1), false); }),
  Redo: method(['Times'], function (this: DocumentObj, a) { return this.ctx.undo(num(a, 0, 1), true); }),
  UndoClear: method([], function (this: DocumentObj) { this.ctx.undoStack.length = 0; this.ctx.redoStack.length = 0; }),
  Repaginate: method([], function () {}),
  ComputeStatistics: method(['Statistic', 'IncludeFootnotesAndEndnotes'], function (this: DocumentObj, a) {
    const st = num(a, 0, 0);
    if (st === 2) return pageCount(this.ctx);
    return this.content().computeStatistics(st);
  }),
  GoTo: method(['What', 'Which', 'Count', 'Name'], function (this: DocumentObj, a) { return this.content().$invoke('call', 'GoTo', a.pos, a.named); }),
  CountNumberedItems: method(['NumberType', 'Level'], function (this: DocumentObj, a) {
    const lvl = a.has(1) ? toNumber(a.get(1)) : 0;
    let n = 0;
    for (const s of this.ctx.main.map.segs) {
      if (s.kind !== 'para') continue;
      const e = coll.effectiveNum(this.ctx.wd, (s as ParaSeg).node);
      if (e.numId && e.numId !== '0' && (!lvl || e.ilvl + 1 === lvl)) n++;
    }
    return n;
  }),
  ConvertNumbersToText: method(['NumberType'], function (this: DocumentObj) { new coll.ListFormatObj(this.content()).$invoke('call', 'ConvertNumbersToText'); }),
  RemoveNumbers: method(['NumberType'], function (this: DocumentObj) { new coll.ListFormatObj(this.content()).$invoke('call', 'RemoveNumbers'); }),
  ProtectionType: ro(function (this: DocumentObj) { return this.protection; }),
  Protect: method(['Type', 'NoReset', 'Password', 'UseIRM', 'EnforceStyleLock'], function (this: DocumentObj, a) {
    if (this.protection !== -1) throw wdError(4605, 'This method or property is not available because the document is already protected.');
    this.protection = num(a, 0, 3);
    this.protectPassword = str(a, 2);
    this.ctx.readOnly = this.protectedForEdit();
  }),
  Unprotect: method(['Password'], function (this: DocumentObj, a) {
    if (this.protection === -1) throw wdError(4605, 'This method or property is not available because the document is not protected.');
    if (this.protectPassword && str(a, 0) !== this.protectPassword) {
      const pw = this.app.host.inputBox?.(this.app.lang === 'tr' ? 'Parola:' : 'Password:', 'Unprotect Document', '');
      if (pw !== this.protectPassword) throw new VbRuntimeError(5485, 'The password is incorrect.');
    }
    this.protection = -1; this.protectPassword = '';
    this.ctx.readOnly = false;
  }),
  TrackRevisions: rw(function (this: DocumentObj) { return !!this.ctx.wd.settings.trackRevisions; }, function (this: DocumentObj, v) { this.ctx.wd.settings.trackRevisions = toBool(v); this.changed(); }),
  ShowRevisions: dummy(true), PrintRevisions: dummy(true), TrackFormatting: dummy(true), TrackMoves: dummy(true),
  AcceptAllRevisions: method([], function () {}), RejectAllRevisions: method([], function () {}),
  AcceptAllRevisionsShown: method([], function () {}), RejectAllRevisionsShown: method([], function () {}),
  DeleteAllComments: method([], function (this: DocumentObj) { (this.ctx as any).comments = []; }),
  DeleteAllCommentsShown: method([], function (this: DocumentObj) { (this.ctx as any).comments = []; }),
  DeleteAllInkAnnotations: method([], function () {}),
  AttachedTemplate: rw(function (this: DocumentObj) { return this.app.templateObj(this.ctx.wd.attachedTemplate || 'Normal.dotm'); }, function (this: DocumentObj, v) {
    const s = v && typeof v === 'object' && (v as any).$invoke ? toStr((v as any).$invoke('get', 'FullName')) : toStr(v);
    this.ctx.wd.attachedTemplate = s; this.changed();
  }),
  DefaultTabStop: rw(function (this: DocumentObj) { return this.ctx.wd.settings.defaultTabStop / 20; }, function (this: DocumentObj, v) { this.ctx.wd.settings.defaultTabStop = Math.round(toNumber(v) * 20); this.changed(); }),
  Kind: dummy(0),
  Type: ro(function (this: DocumentObj) { return this.ctx.wd.isTemplate ? 1 : 0; }),
  HasVBProject: ro(function (this: DocumentObj) { return this.ctx.wd.hasMacros(); }),
  VBProject: ro(function (this: DocumentObj) { return new VBProjectObj(this); }),
  CodeName: ro(() => 'ThisDocument'),
  CompatibilityMode: ro(function (this: DocumentObj) { return this.ctx.wd.settings.compatMode ?? 15; }),
  SetCompatibilityMode: method(['Mode'], function (this: DocumentObj, a) { this.ctx.wd.settings.compatMode = num(a, 0, 15); }),
  Final: dummy(false), Password: dummy(''), WritePassword: dummy(''), HasPassword: ro(() => false), WriteReserved: ro(() => false),
  SpellingChecked: dummy(true), GrammarChecked: dummy(true), ShowSpellingErrors: dummy(true), ShowGrammaticalErrors: dummy(true),
  EmbedTrueTypeFonts: dummy(false), SaveSubsetFonts: dummy(false), UpdateStylesOnOpen: dummy(false), AutoHyphenation: dummy(false),
  HyphenationZone: dummy(18), ConsecutiveHyphensLimit: dummy(0), HyphenateCaps: dummy(true), FormsDesign: ro(() => false),
  RemovePersonalInformation: dummy(false), RemoveDateAndTime: dummy(false), EnforceStyle: dummy(false), LockTheme: dummy(false),
  LockQuickStyleSet: dummy(false), OptimizeForWord97: dummy(false), DoNotEmbedSystemFonts: dummy(true), Background: ro(() => null),
  GridDistanceHorizontal: dummy(9), GridDistanceVertical: dummy(9), SnapToGrid: dummy(true), SnapToShapes: dummy(true),
  JustificationMode: dummy(0), KerningByAlgorithm: dummy(false), NoLineBreakAfter: dummy(''), NoLineBreakBefore: dummy(''),
  ClickAndTypeParagraphStyle: dummy('Normal'), LanguageDetected: dummy(false), TextEncoding: dummy(65001), TextLineEnding: dummy(0),
  ActiveTheme: ro(() => 'Office'), ActiveThemeDisplayName: ro(() => 'Office'), DocumentTheme: ro(() => null), ReadingModeLayoutFrozen: dummy(false),
  IsMasterDocument: ro(() => false), IsSubdocument: ro(() => false), IsInAutosave: ro(() => false), AutoSaveOn: dummy(false),
  MailMerge: ro(() => new coll.EmptyCollection('MailMerge')), Envelope: ro(() => null), Email: ro(() => null), WebOptions: ro(() => null),
  Scripts: ro(() => new coll.EmptyCollection('Scripts')), Signatures: ro(() => new coll.EmptyCollection('Signatures')),
  DocumentInspectors: ro(() => new coll.EmptyCollection('DocumentInspectors')), Permission: ro(() => null),
  Sync: ro(() => null), SmartDocument: ro(() => null), Research: ro(() => null), ServerPolicy: ro(() => null),
  Bibliography: ro(() => null), ContentTypeProperties: ro(() => new coll.EmptyCollection('MetaProperties')),
  DocumentLibraryVersions: ro(() => new coll.EmptyCollection('DocumentLibraryVersions')),
  CopyStylesFromTemplate: method(['Template'], function (this: DocumentObj, a) {
    const other = this.app.loadDocumentFile(str(a, 0));
    for (const d of other.styles.styles.values()) this.ctx.wd.styles.add(JSON.parse(JSON.stringify(d)));
    this.changed(); this.ctx.emit('styles');
  }),
  UpdateStyles: method([], function () {}),
  Reload: method([], function () {}),
  Compare: method(['Name'], function () { throw wdError(4198); }),
  Merge: method(['FileName'], function () { throw wdError(4198); }),
  CheckSpelling: method([], function () {}), CheckGrammar: method([], function () {}),
  FitToPages: method([], function () {}),
  ManualHyphenation: method([], function () {}),
  SelectAllEditableRanges: method([], function () {}),
  ToggleFormsDesign: method([], function () {}),
  FollowHyperlink: method(['Address', 'SubAddress', 'NewWindow', 'AddHistory', 'ExtraInfo', 'Method', 'HeaderInfo'], function (this: DocumentObj, a) { this.app.host.openUrl?.(str(a, 0)); }),
  RunAutoMacro: method(['Which'], function (this: DocumentObj, a) {
    const which = num(a, 0, 2);
    const name = ({ 0: 'AutoExec', 1: 'AutoNew', 2: 'AutoOpen', 3: 'AutoClose', 4: 'AutoExit' } as any)[which];
    if (name) this.app.runMacro(name, [], this.ctx, true);
  }),
  Application: ro(function (this: DocumentObj) { return this.app.appObj; }),
  Creator: ro(() => 1297307460),
  Parent: ro(function (this: DocumentObj) { return this.app.appObj; }),
}, 'Name');

export { EMPTY };
