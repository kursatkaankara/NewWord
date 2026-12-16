/**
 * Font and ParagraphFormat objects. Both work on a "target": a range of a story (direct
 * formatting, effective values resolved through styles) or a style definition.
 */
import { Node as PMNode, MarkType } from 'prosemirror-model';
import { Transform } from 'prosemirror-transform';
import { schema, twipToPt, ptToTwip } from '../model/schema';
import { StyleSheet, StyleDef, RunProps, ParaProps } from '../model/styles';
import { ComObject, defineMembers, rw, ro, method, dummy } from '../vba/com';
import { toNumber, toStr, toBool, VbRuntimeError, deobj } from '../vba/values';
import { Story } from './story';
import {
  UNDEFINED, TOGGLE, bgrToHex, hexToBgr, COLOR_INDEX_HEX, UNDERLINE_TO_WD, WD_TO_UNDERLINE, ALIGN_TO_WD, WD_TO_ALIGN,
} from './constants';

const RUN_MARKS = ['bold', 'italic', 'underline', 'strike', 'dstrike', 'vertAlign', 'font', 'size', 'color', 'highlight', 'shade', 'caps', 'smallCaps', 'hidden', 'spacing'] as const;
type RunKey = typeof RUN_MARKS[number];
const BOOL_KEYS = new Set(['bold', 'italic', 'strike', 'dstrike', 'caps', 'smallCaps', 'hidden']);

/** Visit each paragraph intersecting [from, to] with the clipped inline range. */
export function eachPara(doc: PMNode, from: number, to: number, fn: (node: PMNode, pos: number, a: number, b: number) => void) {
  doc.nodesBetween(from, Math.max(to, from), (node, pos) => {
    if (node.isTextblock) {
      const a = Math.max(from, pos + 1), b = Math.min(to, pos + 1 + node.content.size);
      fn(node, pos, a, b);
      return false;
    }
    return true;
  });
  if (from === to) {
    // collapsed: nodesBetween may visit nothing at a paragraph boundary
    let visited = false;
    doc.nodesBetween(from, from, (n) => { if (n.isTextblock) visited = true; return !visited; });
    if (!visited) {
      const $p = doc.resolve(from);
      if ($p.parent.isTextblock) fn($p.parent, $p.before(), from, from);
    }
  }
}

/** Effective run properties of a text node inside a paragraph. */
export function effectiveRun(styles: StyleSheet, para: PMNode, marks: readonly { type: { name: string }; attrs: any }[]): RunProps {
  const cs = marks.find((m) => m.type.name === 'cstyle');
  const r: any = styles.resolveRun(para.attrs.styleId, cs ? cs.attrs.val : null);
  for (const m of marks) if ((RUN_MARKS as readonly string[]).includes(m.type.name)) r[m.type.name] = m.attrs.val;
  return r;
}

export interface FontTarget {
  getRun(key: RunKey): any; // value, or UNDEFINED when mixed
  setRun(key: RunKey, value: any): void; // value null = remove direct formatting
  reset?(): void;
}

/** Font target for a range of a story. */
export class RangeFontTarget implements FontTarget {
  constructor(public story: Story, public span: () => [number, number], public styles: () => StyleSheet, public storedMarks?: (key: RunKey, value: any) => boolean) {}
  private pm(): [number, number] {
    const [a, b] = this.span();
    const m = this.story.map;
    return [m.toPM(a, 'start'), m.toPM(b, 'end')];
  }
  getRun(key: RunKey): any {
    const [from, to] = this.pm();
    const doc = this.story.doc;
    const styles = this.styles();
    let value: any = undefined;
    let mixed = false;
    const consider = (v: any) => {
      if (v === undefined) v = BOOL_KEYS.has(key) ? false : key === 'underline' ? 'none' : key === 'vertAlign' ? 'baseline' : key === 'spacing' ? 0 : key === 'color' ? 'auto' : key === 'highlight' ? 'none' : null;
      if (value === undefined) value = v;
      else if (value !== v) mixed = true;
    };
    if (from >= to) {
      const $p = doc.resolve(from);
      const stored = (this.story === this.story.ctx.main && this.story.ctx.state.storedMarks) || null;
      consider((effectiveRun(styles, $p.parent, (stored || $p.marks()) as any) as any)[key]);
      return value;
    }
    eachPara(doc, from, to, (para, _pos, a, b) => {
      if (a >= b) return;
      doc.nodesBetween(a, b, (n) => {
        if (n.isInline) {
          consider((effectiveRun(styles, para, n.marks as any) as any)[key]);
          return false;
        }
        return true;
      });
    });
    if (value === undefined) {
      const $p = doc.resolve(from);
      consider((effectiveRun(styles, $p.parent, $p.marks() as any) as any)[key]);
    }
    return mixed ? UNDEFINED : value;
  }
  setRun(key: RunKey, value: any) {
    const [from, to] = this.pm();
    if (from >= to) { this.storedMarks?.(key, value); return; }
    const styles = this.styles();
    const type = schema.marks[key] as MarkType;
    this.story.transact((tr) => {
      eachPara(this.story.doc, from, to, (para, _pos, a, b) => {
        if (a >= b) return;
        applyRunMark(tr, type, key, value, a, b, styles.resolveRun(para.attrs.styleId) as any);
      });
    });
  }
  reset() {
    const [from, to] = this.pm();
    if (from >= to) return;
    this.story.transact((tr) => {
      for (const k of RUN_MARKS) tr.removeMark(from, to, schema.marks[k]);
    });
  }
}

export function applyRunMark(tr: Transform, type: MarkType, key: string, value: any, a: number, b: number, styleRun: any) {
  if (value === null || value === undefined) { tr.removeMark(a, b, type); return; }
  if (BOOL_KEYS.has(key)) {
    if (value) tr.addMark(a, b, type.create({ val: true }));
    else if (styleRun[key]) tr.addMark(a, b, type.create({ val: false }));
    else tr.removeMark(a, b, type);
    return;
  }
  if (key === 'underline' && value === 'none' && !styleRun.underline) { tr.removeMark(a, b, type); return; }
  if (key === 'vertAlign' && value === 'baseline' && !styleRun.vertAlign) { tr.removeMark(a, b, type); return; }
  if (key === 'highlight' && value === 'none') { tr.removeMark(a, b, type); return; }
  tr.addMark(a, b, type.create({ val: value }));
}

/** Font target for a style definition. */
export class StyleFontTarget implements FontTarget {
  constructor(public styles: StyleSheet, public def: StyleDef, public onChange?: () => void) {}
  getRun(key: RunKey): any {
    const r: any = this.def.type === 'character' ? this.styles.resolveRun(null, this.def.id) : this.styles.resolveRun(this.def.id);
    return r[key];
  }
  setRun(key: RunKey, value: any) {
    if (value === null) delete (this.def.rPr as any)[key];
    else (this.def.rPr as any)[key] = value;
    this.onChange?.();
  }
  reset() { this.def.rPr = {}; this.onChange?.(); }
}

const tri = (v: any) => (v === UNDEFINED ? UNDEFINED : v ? -1 : 0);
function boolIn(v: any, cur: () => any): boolean {
  const n = toNumber(v);
  if (n === TOGGLE) return !cur();
  return n !== 0;
}

export class FontObj extends ComObject {
  constructor(public t: FontTarget) { super(); }
  get className() { return 'Font'; }
}
const fbool = (key: RunKey) => rw(function (this: FontObj) { return tri(this.t.getRun(key)); }, function (this: FontObj, v) { this.t.setRun(key, boolIn(v, () => { const c = this.t.getRun(key); return c !== UNDEFINED && !!c; })); });
defineMembers(FontObj, {
  Name: rw(function (this: FontObj) { const v = this.t.getRun('font'); return v === UNDEFINED ? '' : v || ''; }, function (this: FontObj, v) { this.t.setRun('font', toStr(v)); }),
  NameAscii: rw(function (this: FontObj) { const v = this.t.getRun('font'); return v === UNDEFINED ? '' : v || ''; }, function (this: FontObj, v) { this.t.setRun('font', toStr(v)); }),
  NameOther: rw(function (this: FontObj) { const v = this.t.getRun('font'); return v === UNDEFINED ? '' : v || ''; }, function (this: FontObj, v) { this.t.setRun('font', toStr(v)); }),
  NameBi: dummy(''), NameFarEast: dummy(''),
  Size: rw(function (this: FontObj) { const v = this.t.getRun('size'); return v ?? 11; }, function (this: FontObj, v) {
    const n = toNumber(v);
    if (n < 1 || n > 1638) throw new VbRuntimeError(4608, 'Value out of range');
    this.t.setRun('size', Math.round(n * 2) / 2);
  }),
  Bold: fbool('bold'), Italic: fbool('italic'), StrikeThrough: fbool('strike'), DoubleStrikeThrough: fbool('dstrike'),
  AllCaps: fbool('caps'), SmallCaps: fbool('smallCaps'), Hidden: fbool('hidden'),
  BoldBi: dummy(0), ItalicBi: dummy(0), Outline: dummy(0), Shadow: dummy(0), Emboss: dummy(0), Engrave: dummy(0), Kerning: dummy(0),
  Underline: rw(function (this: FontObj) {
    const v = this.t.getRun('underline');
    if (v === UNDEFINED) return UNDEFINED;
    return UNDERLINE_TO_WD[v || 'none'] ?? 1;
  }, function (this: FontObj, v) {
    let n = toNumber(v);
    if (n === -1 || n === TOGGLE) n = n === TOGGLE ? (this.t.getRun('underline') && this.t.getRun('underline') !== 'none' ? 0 : 1) : 1;
    this.t.setRun('underline', WD_TO_UNDERLINE[n] || 'single');
  }),
  UnderlineColor: dummy(-16777216),
  Superscript: rw(function (this: FontObj) { const v = this.t.getRun('vertAlign'); return v === UNDEFINED ? UNDEFINED : v === 'superscript' ? -1 : 0; },
    function (this: FontObj, v) { const on = boolIn(v, () => this.t.getRun('vertAlign') === 'superscript'); this.t.setRun('vertAlign', on ? 'superscript' : 'baseline'); }),
  Subscript: rw(function (this: FontObj) { const v = this.t.getRun('vertAlign'); return v === UNDEFINED ? UNDEFINED : v === 'subscript' ? -1 : 0; },
    function (this: FontObj, v) { const on = boolIn(v, () => this.t.getRun('vertAlign') === 'subscript'); this.t.setRun('vertAlign', on ? 'subscript' : 'baseline'); }),
  Color: rw(function (this: FontObj) { const v = this.t.getRun('color'); return v === UNDEFINED ? UNDEFINED : hexToBgr(v); },
    function (this: FontObj, v) { this.t.setRun('color', bgrToHex(toNumber(v))); }),
  ColorIndex: rw(function (this: FontObj) {
    const v = this.t.getRun('color');
    if (v === UNDEFINED) return UNDEFINED;
    const hex = (v || 'auto').toUpperCase();
    for (const [k, h] of Object.entries(COLOR_INDEX_HEX)) if (h.toUpperCase() === hex) return +k;
    return 0;
  }, function (this: FontObj, v) { this.t.setRun('color', COLOR_INDEX_HEX[toNumber(v)] || 'auto'); }),
  TextColor: ro(function (this: FontObj) { return new ColorFormat(() => this.t.getRun('color'), (hex) => this.t.setRun('color', hex)); }),
  Spacing: rw(function (this: FontObj) { const v = this.t.getRun('spacing'); return v === UNDEFINED ? UNDEFINED : twipToPt(v || 0); },
    function (this: FontObj, v) { const n = ptToTwip(toNumber(v)); this.t.setRun('spacing', n || null); }),
  Scaling: dummy(100), Position: dummy(0),
  Shading: ro(function (this: FontObj) { return new ShadingObj(() => this.t.getRun('shade'), (hex) => this.t.setRun('shade', hex === 'auto' ? null : hex)); }),
  Borders: ro(function () { return new BordersObj(); }),
  Reset: method([], function (this: FontObj) { this.t.reset?.(); }),
  Grow: method([], function (this: FontObj) { const s = this.t.getRun('size') || 11; this.t.setRun('size', nextSize(s, 1)); }),
  Shrink: method([], function (this: FontObj) { const s = this.t.getRun('size') || 11; this.t.setRun('size', nextSize(s, -1)); }),
  Duplicate: ro(function (this: FontObj) { return new FontObj(new DetachedFont(this.t)); }),
}, 'Name');

const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
function nextSize(s: number, dir: number): number {
  if (dir > 0) return SIZES.find((x) => x > s) ?? s + 10;
  return [...SIZES].reverse().find((x) => x < s) ?? Math.max(1, s - 1);
}

/** Snapshot of a font (Font.Duplicate) that can be assigned back with Range.Font = f. */
class DetachedFont implements FontTarget {
  values: Record<string, any> = {};
  constructor(src: FontTarget) { for (const k of RUN_MARKS) this.values[k] = src.getRun(k); }
  getRun(key: RunKey) { return this.values[key]; }
  setRun(key: RunKey, v: any) { this.values[key] = v; }
}
export function copyFont(from: FontTarget, to: FontTarget) {
  for (const k of RUN_MARKS) {
    const v = from.getRun(k);
    if (v !== UNDEFINED && v !== undefined) to.setRun(k, v);
  }
}

export class ColorFormat extends ComObject {
  constructor(private get: () => any, private set: (hex: string) => void) { super(); }
  get className() { return 'ColorFormat'; }
}
defineMembers(ColorFormat, {
  RGB: rw(function (this: any) { const v = this.get(); return v === UNDEFINED ? UNDEFINED : hexToBgr(v); }, function (this: any, v) { this.set(bgrToHex(toNumber(v))); }),
  ObjectThemeColor: dummy(0), TintAndShade: dummy(0), Type: ro(() => 1),
}, 'RGB');

export class ShadingObj extends ComObject {
  constructor(private get: () => any, private set: (hex: string) => void) { super(); }
  get className() { return 'Shading'; }
}
defineMembers(ShadingObj, {
  BackgroundPatternColor: rw(function (this: any) { const v = this.get(); return v === UNDEFINED ? UNDEFINED : v ? hexToBgr(v) : -16777216; }, function (this: any, v) { this.set(bgrToHex(toNumber(v))); }),
  BackgroundPatternColorIndex: rw(function (this: any) { return 0; }, function (this: any, v) { this.set(COLOR_INDEX_HEX[toNumber(v)] || 'auto'); }),
  ForegroundPatternColor: dummy(-16777216), ForegroundPatternColorIndex: dummy(0), Texture: dummy(0),
});

export class BordersObj extends ComObject {
  enable = 0;
  constructor(public onEnable?: (on: boolean) => void, initial = false) { super(); this.enable = initial ? 1 : 0; }
  get className() { return 'Borders'; }
  $enum() { return [1, 2, 3, 4].map(() => new BorderObj()); }
}
defineMembers(BordersObj, {
  Enable: rw(function (this: BordersObj) { return this.enable ? -1 : 0; }, function (this: BordersObj, v) { this.enable = toNumber(v) ? 1 : 0; this.onEnable?.(!!this.enable); }),
  Item: ro(function () { return new BorderObj(); }, ['Index']),
  Count: ro(() => 4),
  InsideLineStyle: dummy(1), OutsideLineStyle: dummy(1), InsideLineWidth: dummy(4), OutsideLineWidth: dummy(4),
  InsideColor: dummy(-16777216), OutsideColor: dummy(-16777216), Shadow: dummy(0), DistanceFromTop: dummy(1), DistanceFromBottom: dummy(1),
  DistanceFromLeft: dummy(4), DistanceFromRight: dummy(4),
}, 'Item');
export class BorderObj extends ComObject {
  get className() { return 'Border'; }
}
defineMembers(BorderObj, { LineStyle: dummy(1), LineWidth: dummy(4), Color: dummy(-16777216), ColorIndex: dummy(0), Visible: dummy(-1) });

// ------------------------------------------------------------------ paragraph format

type ParaKey = 'align' | 'indLeft' | 'indRight' | 'indFirst' | 'spBefore' | 'spAfter' | 'line' | 'lineRule' | 'keepNext' | 'keepLines' | 'pageBreakBefore' | 'shading' | 'styleId' | 'outlineLvl';

export interface ParaTarget {
  getPara(key: ParaKey): any;
  setPara(values: Partial<Record<ParaKey, any>>): void;
}

export class RangeParaTarget implements ParaTarget {
  constructor(public story: Story, public span: () => [number, number], public styles: () => StyleSheet) {}
  private pm(): [number, number] {
    const [a, b] = this.span();
    const m = this.story.map;
    return [m.toPM(a, 'start'), m.toPM(Math.max(a, b - (b > a ? 1 : 0)), 'start')];
  }
  getPara(key: ParaKey): any {
    const [from, to] = this.pm();
    const styles = this.styles();
    let value: any = undefined, mixed = false;
    eachPara(this.story.doc, from, to, (para) => {
      let v: any;
      if (key === 'styleId') v = para.attrs.styleId || styles.defaultParagraphStyleId();
      else if (key === 'outlineLvl') v = (styles.resolvePara(para.attrs.styleId) as any).outlineLvl;
      else { v = para.attrs[key]; if (v === null || v === undefined) v = (styles.resolvePara(para.attrs.styleId) as any)[key]; }
      if (value === undefined) value = v ?? null;
      else if (value !== (v ?? null)) mixed = true;
    });
    return mixed ? UNDEFINED : value;
  }
  setPara(values: Partial<Record<ParaKey, any>>) {
    const [from, to] = this.pm();
    this.story.transact((tr) => {
      eachPara(this.story.doc, from, to, (para, pos) => {
        tr.setNodeMarkup(pos, undefined, { ...para.attrs, ...values });
      });
    });
  }
}

export class StyleParaTarget implements ParaTarget {
  constructor(public styles: StyleSheet, public def: StyleDef, public onChange?: () => void) {}
  getPara(key: ParaKey): any {
    if (key === 'styleId') return this.def.id;
    return (this.styles.resolvePara(this.def.id) as any)[key === 'outlineLvl' ? 'outlineLvl' : key] ?? null;
  }
  setPara(values: Partial<Record<ParaKey, any>>) {
    for (const [k, v] of Object.entries(values)) {
      if (k === 'styleId') continue;
      if (v === null) delete (this.def.pPr as any)[k]; else (this.def.pPr as any)[k] = v;
    }
    this.onChange?.();
  }
}

const twipProp = (key: ParaKey) => rw(function (this: ParagraphFormatObj) { const v = this.t.getPara(key); return v === UNDEFINED ? UNDEFINED : twipToPt(v || 0); },
  function (this: ParagraphFormatObj, v) { this.t.setPara({ [key]: ptToTwip(toNumber(v)) }); });
const boolProp = (key: ParaKey) => rw(function (this: ParagraphFormatObj) { const v = this.t.getPara(key); return v === UNDEFINED ? UNDEFINED : v ? -1 : 0; },
  function (this: ParagraphFormatObj, v) { this.t.setPara({ [key]: boolIn(v, () => !!this.t.getPara(key)) }); });

export function lineSpacingRule(line: number | null, rule: string | null): number {
  if (rule === 'exact') return 4;
  if (rule === 'atLeast') return 3;
  const l = line ?? 240;
  if (l === 240) return 0;
  if (l === 360) return 1;
  if (l === 480) return 2;
  return 5;
}

export class ParagraphFormatObj extends ComObject {
  constructor(public t: ParaTarget, public styleObj?: () => any) { super(); }
  get className() { return 'ParagraphFormat'; }
}
defineMembers(ParagraphFormatObj, {
  Alignment: rw(function (this: ParagraphFormatObj) { const v = this.t.getPara('align'); return v === UNDEFINED ? UNDEFINED : ALIGN_TO_WD[v || 'left'] ?? 0; },
    function (this: ParagraphFormatObj, v) { this.t.setPara({ align: WD_TO_ALIGN[toNumber(v)] || 'left' }); }),
  LeftIndent: twipProp('indLeft'), RightIndent: twipProp('indRight'), FirstLineIndent: twipProp('indFirst'),
  SpaceBefore: twipProp('spBefore'), SpaceAfter: twipProp('spAfter'),
  KeepWithNext: boolProp('keepNext'), KeepTogether: boolProp('keepLines'), PageBreakBefore: boolProp('pageBreakBefore'),
  LineSpacingRule: rw(function (this: ParagraphFormatObj) {
    const l = this.t.getPara('line'), r = this.t.getPara('lineRule');
    if (l === UNDEFINED || r === UNDEFINED) return UNDEFINED;
    return lineSpacingRule(l, r);
  }, function (this: ParagraphFormatObj, v) {
    const n = toNumber(v);
    const cur = this.t.getPara('line'); const rule = this.t.getPara('lineRule');
    const pts = rule === 'auto' || !rule ? ((cur || 240) / 240) * 12 : twipToPt(cur || 240);
    switch (n) {
      case 0: this.t.setPara({ line: 240, lineRule: 'auto' }); break;
      case 1: this.t.setPara({ line: 360, lineRule: 'auto' }); break;
      case 2: this.t.setPara({ line: 480, lineRule: 'auto' }); break;
      case 3: this.t.setPara({ line: ptToTwip(Math.max(pts, 12)), lineRule: 'atLeast' }); break;
      case 4: this.t.setPara({ line: ptToTwip(pts), lineRule: 'exact' }); break;
      default: this.t.setPara({ line: Math.round((pts / 12) * 240), lineRule: 'auto' });
    }
  }),
  LineSpacing: rw(function (this: ParagraphFormatObj) {
    const l = this.t.getPara('line'), r = this.t.getPara('lineRule');
    if (l === UNDEFINED || r === UNDEFINED) return UNDEFINED;
    if (!r || r === 'auto') return ((l ?? 240) / 240) * 12;
    return twipToPt(l ?? 240);
  }, function (this: ParagraphFormatObj, v) {
    const pts = toNumber(v);
    const r = this.t.getPara('lineRule');
    if (!r || r === 'auto' || r === UNDEFINED) this.t.setPara({ line: Math.round((pts / 12) * 240), lineRule: 'auto' });
    else this.t.setPara({ line: ptToTwip(pts) });
  }),
  Space1: method([], function (this: ParagraphFormatObj) { this.t.setPara({ line: 240, lineRule: 'auto' }); }),
  Space15: method([], function (this: ParagraphFormatObj) { this.t.setPara({ line: 360, lineRule: 'auto' }); }),
  Space2: method([], function (this: ParagraphFormatObj) { this.t.setPara({ line: 480, lineRule: 'auto' }); }),
  OutlineLevel: rw(function (this: ParagraphFormatObj) { const v = this.t.getPara('outlineLvl'); return v === UNDEFINED ? UNDEFINED : v == null ? 10 : v + 1; }, function () {}),
  Style: rw(function (this: ParagraphFormatObj) { return this.styleObj ? this.styleObj() : this.t.getPara('styleId'); }, function (this: ParagraphFormatObj, v) {
    const id = typeof v === 'object' && v && v.def ? v.def.id : null;
    if (id) this.t.setPara({ styleId: id });
    else (this as any).__setStyle?.(deobj(v));
  }),
  Shading: ro(function (this: ParagraphFormatObj) { return new ShadingObj(() => this.t.getPara('shading'), (hex) => this.t.setPara({ shading: hex === 'auto' ? null : hex })); }),
  Borders: ro(function () { return new BordersObj(); }),
  TabStops: ro(function () { return new TabStopsObj(); }),
  WidowControl: dummy(-1), NoLineNumber: dummy(0), Hyphenation: dummy(-1), SpaceBeforeAuto: dummy(0), SpaceAfterAuto: dummy(0),
  CharacterUnitLeftIndent: dummy(0), CharacterUnitRightIndent: dummy(0), CharacterUnitFirstLineIndent: dummy(0),
  LineUnitBefore: dummy(0), LineUnitAfter: dummy(0), MirrorIndents: dummy(0), DisableLineHeightGrid: dummy(0),
  TextboxTightWrap: dummy(0), ReadingOrder: dummy(1), BaseLineAlignment: dummy(4), AutoAdjustRightIndent: dummy(-1),
  Reset: method([], function (this: ParagraphFormatObj) {
    this.t.setPara({ align: null, indLeft: null, indRight: null, indFirst: null, spBefore: null, spAfter: null, line: null, lineRule: null, keepNext: null, keepLines: null, pageBreakBefore: null, shading: null });
  }),
  Indent: method([], function (this: ParagraphFormatObj) { const v = this.t.getPara('indLeft'); this.t.setPara({ indLeft: (v === UNDEFINED ? 0 : v || 0) + 720 }); }),
  Outdent: method([], function (this: ParagraphFormatObj) { const v = this.t.getPara('indLeft'); this.t.setPara({ indLeft: Math.max(0, (v === UNDEFINED ? 0 : v || 0) - 720) }); }),
  Duplicate: ro(function (this: ParagraphFormatObj) { return this; }),
});

export class TabStopsObj extends ComObject {
  get className() { return 'TabStops'; }
  $enum() { return []; }
}
defineMembers(TabStopsObj, {
  Count: ro(() => 0),
  Add: method(['Position', 'Alignment', 'Leader'], function () { return null; }),
  ClearAll: method([], function () {}),
  Item: ro(function () { throw new VbRuntimeError(5941); }, ['Index']),
}, 'Item');

export { toBool };
export type { RunKey, ParaKey, ParaProps };
