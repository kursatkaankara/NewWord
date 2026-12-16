/**
 * Style and Styles objects.
 */
import { StyleSheet, StyleDef } from '../model/styles';
import { ComObject, defineMembers, ro, rw, method, dummy } from '../vba/com';
import { toNumber, toStr, toBool, deobj } from '../vba/values';
import { FontObj, StyleFontTarget, ParagraphFormatObj, StyleParaTarget, BordersObj, ShadingObj, copyFont } from './format';
import { wdError } from './constants';

export interface StyleOwner {
  styles(): StyleSheet;
  lang(): string;
  changed(): void;
  app(): any;
  doc(): any;
}

const TYPE_TO_WD: Record<string, number> = { paragraph: 1, character: 2, table: 3, numbering: 4 };
const WD_TO_TYPE: Record<number, StyleDef['type']> = { 1: 'paragraph', 2: 'character', 3: 'table', 4: 'numbering', 5: 'paragraph', 6: 'paragraph' };

/** Resolve a style argument (Style object, name, local name, id or WdBuiltinStyle constant). */
export function findStyleArg(styles: StyleSheet, v: any): StyleDef | undefined {
  if (v && typeof v === 'object' && v.def && v.def.id) return styles.get(v.def.id) || v.def;
  v = deobj(v);
  if (typeof v === 'number') return styles.ensure(v);
  const s = toStr(v);
  if (!s) return undefined;
  return styles.find(s) || styles.ensure(s);
}

export class StyleObj extends ComObject {
  constructor(public owner: StyleOwner, public def: StyleDef) { super(); }
  get className() { return 'Style'; }
  get nameLocal() { return this.owner.styles().displayName(this.def, this.owner.lang()); }
}
defineMembers(StyleObj, {
  NameLocal: rw(function (this: StyleObj) { return this.nameLocal; }, function (this: StyleObj, v) { this.def.name = toStr(v); this.owner.changed(); }),
  Description: ro(function (this: StyleObj) {
    const r: any = this.def.type === 'character' ? this.owner.styles().resolveRun(null, this.def.id) : this.owner.styles().resolveRun(this.def.id);
    const parts = [`Font: ${r.font || '(Default)'}`, `${r.size ?? 11} pt`];
    if (r.bold) parts.push('Bold');
    if (r.italic) parts.push('Italic');
    if (this.def.basedOn) parts.push(`Based on: ${this.def.basedOn}`);
    return parts.join(', ');
  }),
  Type: ro(function (this: StyleObj) { return TYPE_TO_WD[this.def.type] ?? 1; }),
  BuiltIn: ro(function (this: StyleObj) { return !!this.def.builtIn || !!StyleSheet.defaults().find(this.def.name); }),
  InUse: ro(() => true),
  Font: rw(function (this: StyleObj) { return new FontObj(new StyleFontTarget(this.owner.styles(), this.def, () => this.owner.changed())); },
    function (this: StyleObj, v) { if (v && v.t) copyFont(v.t, new StyleFontTarget(this.owner.styles(), this.def, () => this.owner.changed())); }),
  ParagraphFormat: rw(function (this: StyleObj) { return new ParagraphFormatObj(new StyleParaTarget(this.owner.styles(), this.def, () => this.owner.changed()), () => this); },
    function (this: StyleObj, v) {
      if (!v || !v.t) return;
      const keys = ['align', 'indLeft', 'indRight', 'indFirst', 'spBefore', 'spAfter', 'line', 'lineRule', 'keepNext', 'keepLines', 'pageBreakBefore'];
      const vals: any = {};
      for (const k of keys) { const x = v.t.getPara(k); if (x !== 9999999 && x !== undefined) vals[k] = x; }
      new StyleParaTarget(this.owner.styles(), this.def, () => this.owner.changed()).setPara(vals);
    }),
  BaseStyle: rw(function (this: StyleObj) {
    const b = this.owner.styles().get(this.def.basedOn || undefined);
    return b ? this.owner.styles().displayName(b, this.owner.lang()) : '';
  }, function (this: StyleObj, v) {
    const s = deobj(v);
    if (s === '' || s === null) { this.def.basedOn = null; this.owner.changed(); return; }
    const b = findStyleArg(this.owner.styles(), v);
    if (!b) throw wdError(5834);
    this.def.basedOn = b.id; this.owner.changed();
  }),
  NextParagraphStyle: rw(function (this: StyleObj) {
    const n = this.owner.styles().get(this.def.next || this.def.id);
    return n ? new StyleObj(this.owner, n) : this;
  }, function (this: StyleObj, v) {
    const b = findStyleArg(this.owner.styles(), v);
    if (!b) throw wdError(5834);
    this.def.next = b.id; this.owner.changed();
  }),
  LinkStyle: rw(function (this: StyleObj) { const l = this.owner.styles().get(this.def.link || undefined); return l ? new StyleObj(this.owner, l) : this; }, function (this: StyleObj, v) {
    const b = findStyleArg(this.owner.styles(), v); if (b) { this.def.link = b.id; this.owner.changed(); }
  }),
  Linked: ro(function (this: StyleObj) { return !!this.def.link; }),
  QuickStyle: rw(function (this: StyleObj) { return !!this.def.quick; }, function (this: StyleObj, v) { this.def.quick = toBool(v); this.owner.changed(); }),
  Priority: rw(function (this: StyleObj) { return this.def.uiPriority ?? 99; }, function (this: StyleObj, v) { this.def.uiPriority = toNumber(v); }),
  Visibility: rw(function (this: StyleObj) { return !!this.def.hidden; }, function (this: StyleObj, v) { this.def.hidden = toBool(v); this.owner.changed(); }),
  UnhideWhenUsed: dummy(false), Locked: dummy(false), AutomaticallyUpdate: dummy(false), NoProofing: dummy(0), LanguageID: dummy(1033),
  NoSpaceBetweenParagraphsOfSameStyle: dummy(false), ListLevelNumber: dummy(0), ListTemplate: ro(() => null), Frame: ro(() => null), Table: ro(() => null),
  Borders: ro(function () { return new BordersObj(); }),
  Shading: ro(function (this: StyleObj) {
    return new ShadingObj(() => this.def.pPr.shading ?? null, (hex) => { (this.def.pPr as any).shading = hex === 'auto' ? null : hex; this.owner.changed(); });
  }),
  LinkToListTemplate: method(['ListTemplate', 'ListLevelNumber'], function () {}),
  Delete: method([], function (this: StyleObj) {
    const st = this.owner.styles();
    if (StyleSheet.defaults().find(this.def.name) && /^(normal|default paragraph font)$/i.test(this.def.name)) throw wdError(4198);
    st.styles.delete(this.def.id);
    this.owner.changed();
  }),
  Application: ro(function (this: StyleObj) { return this.owner.app(); }),
  Creator: ro(() => 1297307460),
  Parent: ro(function (this: StyleObj) { return this.owner.doc(); }),
}, 'NameLocal');

export class StylesObj extends ComObject {
  constructor(public owner: StyleOwner) { super(); }
  get className() { return 'Styles'; }
  list(): StyleDef[] { return [...this.owner.styles().styles.values()]; }
  $enum() { return this.list().map((d) => new StyleObj(this.owner, d)); }
}
defineMembers(StylesObj, {
  Count: ro(function (this: StylesObj) { return this.list().length; }),
  Item: ro(function (this: StylesObj, a) {
    const v = deobj(a.get(0));
    if (typeof v === 'number' && v > 0) {
      const l = this.list();
      if (v > l.length) throw wdError(5941);
      return new StyleObj(this.owner, l[v - 1]);
    }
    const d = findStyleArg(this.owner.styles(), a.get(0));
    if (!d) throw wdError(5834);
    return new StyleObj(this.owner, d);
  }, ['Index']),
  Add: method(['Name', 'Type'], function (this: StylesObj, a) {
    const name = toStr(a.get(0));
    const st = this.owner.styles();
    if (!name) throw wdError(5843);
    if (st.find(name)) throw wdError(5173, 'This style name already exists or is reserved for a built-in style.');
    const type = WD_TO_TYPE[a.has(1) ? toNumber(a.get(1)) : 1] || 'paragraph';
    let id = name.replace(/[^A-Za-z0-9]/g, '') || 'Style';
    while (st.styles.has(id)) id += '1';
    const def: StyleDef = { id, name, type, basedOn: type === 'paragraph' ? st.defaultParagraphStyleId() : type === 'character' ? null : null, pPr: {}, rPr: {}, quick: true, uiPriority: 99 };
    st.add(def);
    this.owner.changed();
    return new StyleObj(this.owner, def);
  }),
  Application: ro(function (this: StylesObj) { return this.owner.app(); }),
  Parent: ro(function (this: StylesObj) { return this.owner.doc(); }),
}, 'Item');
