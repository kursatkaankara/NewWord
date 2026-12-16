/**
 * UserForm runtime: the form object behind a form module (Me), its MSForms controls with
 * their properties and events, Load/Unload/Show/Hide semantics, and the state that the UI
 * renders (the UI sends user events back and receives the controls that changed).
 */
import { ComObject, InvokeMode, Args } from '../vba/com';
import { ControlDesign, FormDesign, FontDesign } from '../vba/forms';
import { VbArray, EMPTY, NULL, toStr, toNumber, toBool, deobj, VbRuntimeError, Cell, MISSING } from '../vba/values';
import type { VbaInterpreter, ModuleRt } from '../vba/interpreter';
import { raiseHostEvent, hasEventSinks } from '../vba/interpreter';

export interface ControlState {
  name: string; type: string; left: number; top: number; width: number; height: number;
  caption: string; value: any; text: string; enabled: boolean; visible: boolean; locked: boolean;
  fore: string | null; back: string | null; backStyle: number; borderStyle: number; borderColor: string | null; specialEffect: number;
  font: FontDesign | null; align: number; multiLine: boolean; wordWrap: boolean; passwordChar: string; maxLength: number;
  list: string[][]; listIndex: number; selected: boolean[]; multiSelect: number; style: number; columnCount: number;
  min: number; max: number; smallChange: number; largeChange: number; orientation: number;
  picture: string | null; tip: string; isDefault: boolean; isCancel: boolean; tabIndex: number; tabStop: boolean;
  groupName: string; children: ControlState[];
}
export interface FormState {
  id: number; caption: string; width: number; height: number; back: string | null; fore: string | null;
  font: FontDesign | null; startUpPosition: number; controls: ControlState[]; left?: number; top?: number;
}
export interface FormUpdate { form?: { caption: string; width: number; height: number; back: string | null }; controls: ControlState[]; focus?: string | null; closed?: boolean }
/** An event coming from the UI. */
export interface UiEvent {
  control: string | null; event: string;
  value?: any; listIndex?: number; selected?: boolean[]; key?: number; shift?: number;
}

const CHECKABLE = new Set(['CheckBox', 'OptionButton', 'ToggleButton']);
const LISTS = new Set(['ListBox', 'ComboBox']);
const PROGIDS: Record<string, string> = {
  'forms.label.1': 'Label', 'forms.commandbutton.1': 'CommandButton', 'forms.textbox.1': 'TextBox', 'forms.listbox.1': 'ListBox',
  'forms.combobox.1': 'ComboBox', 'forms.checkbox.1': 'CheckBox', 'forms.optionbutton.1': 'OptionButton', 'forms.togglebutton.1': 'ToggleButton',
  'forms.frame.1': 'Frame', 'forms.multipage.1': 'MultiPage', 'forms.tabstrip.1': 'TabStrip', 'forms.scrollbar.1': 'ScrollBar',
  'forms.spinbutton.1': 'SpinButton', 'forms.image.1': 'Image',
};

/** MSForms.ReturnBoolean / ReturnInteger passed to Cancel / KeyAscii parameters. */
export class ReturnValueObj extends ComObject {
  constructor(public v: any, private kind: 'Boolean' | 'Integer') { super(); }
  get className() { return 'Return' + this.kind; }
  get defaultMember() { return 'value'; }
  $has(n: string) { return n.toLowerCase() === 'value'; }
  $invoke(mode: InvokeMode, name: string, _pos: any[] = [], _n: any = null, value?: any): any {
    if (name.toLowerCase() !== 'value') throw new VbRuntimeError(438);
    if (mode === 'let' || mode === 'set') { this.v = this.kind === 'Boolean' ? toBool(value) : toNumber(value); return undefined; }
    return this.v;
  }
  $default() { return this.v; }
}

class FontObj extends ComObject {
  constructor(private target: { getFont(): FontDesign; setFont(f: FontDesign): void }) { super(); }
  get className() { return 'Font'; }
  $has(n: string) { return ['name', 'size', 'bold', 'italic', 'underline', 'strikethrough', 'weight', 'charset'].includes(n.toLowerCase()); }
  $invoke(mode: InvokeMode, name: string, _pos: any[] = [], _n: any = null, value?: any): any {
    const f = { ...this.target.getFont() };
    const l = name.toLowerCase();
    if (mode === 'let') {
      if (l === 'name') f.name = toStr(value);
      else if (l === 'size') f.size = toNumber(value);
      else if (l === 'bold') f.bold = toBool(value);
      else if (l === 'italic') f.italic = toBool(value);
      else if (l === 'underline') f.underline = toBool(value);
      else if (l === 'strikethrough') f.strike = toBool(value);
      else if (l === 'weight') f.bold = toNumber(value) >= 600;
      else if (l !== 'charset') throw new VbRuntimeError(438);
      this.target.setFont(f);
      return undefined;
    }
    switch (l) {
      case 'name': return f.name;
      case 'size': return f.size;
      case 'bold': return f.bold;
      case 'italic': return f.italic;
      case 'underline': return f.underline;
      case 'strikethrough': return f.strike;
      case 'weight': return f.bold ? 700 : 400;
      case 'charset': return 0;
    }
    throw new VbRuntimeError(438);
  }
}

/** Controls collection of a form, frame or page. */
class ControlsObj extends ComObject {
  constructor(private owner: UserFormBase | FormControlObj) { super(); }
  get className() { return 'Controls'; }
  private items(): FormControlObj[] { return this.owner instanceof UserFormBase ? [...this.owner.controls.values()] : this.owner.allDescendants(); }
  get defaultMember() { return 'item'; }
  $has(n: string) { return ['count', 'item', 'add', 'remove', 'clear'].includes(n.toLowerCase()); }
  $enum() { return this.items(); }
  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null, _value?: any): any {
    const l = name.toLowerCase();
    const a = new Args(pos, named, l === 'add' ? ['bstrProgID', 'Name', 'Visible'] : ['varg']);
    const form = this.owner instanceof UserFormBase ? this.owner : this.owner.form;
    switch (l) {
      case 'count': return this.items().length;
      case 'item': {
        const k = deobj(a.get(0));
        const list = this.items();
        if (typeof k === 'number') { const c = list[k]; if (!c) throw new VbRuntimeError(-2147024809, 'Could not get the Item property. Invalid argument.'); return c; }
        const c = list.find((x) => x.p.name.toLowerCase() === toStr(k).toLowerCase());
        if (!c) throw new VbRuntimeError(-2147024809, 'Could not find the specified object.');
        return c;
      }
      case 'add': {
        const prog = toStr(a.get(0)).toLowerCase();
        const type = PROGIDS[prog];
        if (!type) throw new VbRuntimeError(-2147221005, 'Invalid class string');
        const nm = a.has(1) ? toStr(a.get(1)) : type + (form.controls.size + 1);
        const d = blankDesign(nm, type);
        d.visible = a.has(2) ? toBool(a.get(2)) : true;
        const c = new FormControlObj(form, d, this.owner instanceof FormControlObj ? this.owner : null);
        if (this.owner instanceof FormControlObj) this.owner.children.push(c);
        else form.top.push(c);
        form.register(c);
        form.structureChanged = true;
        return c;
      }
      case 'remove': {
        const k = deobj(a.get(0));
        const c = typeof k === 'number' ? this.items()[k] : this.items().find((x) => x.p.name.toLowerCase() === toStr(k).toLowerCase());
        if (c) form.removeControl(c);
        return undefined;
      }
      case 'clear': for (const c of this.items()) form.removeControl(c); return undefined;
    }
    throw new VbRuntimeError(438);
  }
}

class PagesObj extends ComObject {
  constructor(private mp: FormControlObj) { super(); }
  get className() { return 'Pages'; }
  get defaultMember() { return 'item'; }
  $has(n: string) { return ['count', 'item', 'add', 'remove'].includes(n.toLowerCase()); }
  $enum() { return this.mp.children; }
  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null): any {
    const l = name.toLowerCase();
    const a = new Args(pos, named, ['varg', 'Caption', 'Index']);
    if (l === 'count') return this.mp.children.length;
    if (l === 'item') {
      const k = deobj(a.get(0));
      const c = typeof k === 'number' ? this.mp.children[k] : this.mp.children.find((x) => x.p.name.toLowerCase() === toStr(k).toLowerCase());
      if (!c) throw new VbRuntimeError(-2147024809, 'Invalid argument.');
      return c;
    }
    if (l === 'add') {
      const nm = a.has(0) ? toStr(a.get(0)) : 'Page' + (this.mp.children.length + 1);
      const d = blankDesign(nm, 'Page');
      d.caption = a.has(1) ? toStr(a.get(1)) : nm;
      const c = new FormControlObj(this.mp.form, d, this.mp);
      this.mp.children.splice(a.has(2) ? toNumber(a.get(2)) : this.mp.children.length, 0, c);
      this.mp.form.register(c);
      this.mp.form.structureChanged = true;
      return c;
    }
    if (l === 'remove') { const c = this.mp.children[toNumber(a.get(0))]; if (c) this.mp.form.removeControl(c); return undefined; }
    throw new VbRuntimeError(438);
  }
}

export function blankDesign(name: string, type: string): ControlDesign {
  const big = type === 'Frame' || type === 'MultiPage' || type === 'ListBox';
  return {
    name, type, id: 0, left: 0, top: 0, width: big ? 120 : 72, height: big ? 72 : 18, tabIndex: 0, tabStop: true, visible: true, isDefault: false, isCancel: false,
    enabled: true, locked: false, caption: type === 'Label' || type === 'CommandButton' || CHECKABLE.has(type) || type === 'Frame' ? name : '', value: '',
    tag: '', tip: '', groupName: '', fore: null, back: null, backStyle: 1, borderStyle: 0, borderColor: null, specialEffect: 0, font: null, align: 1,
    multiLine: false, wordWrap: type === 'Label', autoSize: false, passwordChar: '', maxLength: 0, style: 0, listStyle: 0, multiSelect: 0, columnCount: 1, listRows: 8,
    min: 0, max: type === 'SpinButton' ? 100 : 32767, position: 0, smallChange: 1, largeChange: 1, orientation: -1, picture: null, children: [],
  };
}

const DEFAULT_FONT: FontDesign = { name: 'Tahoma', size: 8.25, bold: false, italic: false, underline: false, strike: false };

/** One MSForms control. */
export class FormControlObj extends ComObject {
  p: ControlState & { tag: string; selStart: number; selLength: number; boundColumn: number; textColumn: number; columnWidths: string; controlSource: string; autoSize: boolean };
  children: FormControlObj[] = [];
  constructor(public form: UserFormBase, d: ControlDesign, public parent: FormControlObj | null) {
    super();
    const checkable = CHECKABLE.has(d.type);
    let value: any = d.value;
    if (checkable) value = d.value === '1' ? true : d.value === '' && d.type !== 'CheckBox' ? false : d.value === '0' ? false : d.value === '' ? false : NULL;
    else if (d.type === 'ScrollBar' || d.type === 'SpinButton') value = d.position;
    else if (d.type === 'MultiPage' || d.type === 'TabStrip') value = Math.max(0, d.selected ?? 0);
    else if (d.type === 'CommandButton') value = false;
    this.p = {
      name: d.name, type: d.type, left: d.left, top: d.top, width: d.width, height: d.height, caption: d.caption, value,
      text: typeof value === 'string' ? value : '', enabled: d.enabled, visible: d.visible, locked: d.locked, fore: d.fore, back: d.back,
      backStyle: d.backStyle, borderStyle: d.borderStyle, borderColor: d.borderColor, specialEffect: d.specialEffect,
      font: d.font ? { ...d.font } : null, align: d.align, multiLine: d.multiLine, wordWrap: d.wordWrap, passwordChar: d.passwordChar, maxLength: d.maxLength,
      list: [], listIndex: -1, selected: [], multiSelect: d.multiSelect, style: d.style, columnCount: d.columnCount,
      min: d.min, max: d.max, smallChange: d.smallChange, largeChange: d.largeChange, orientation: d.orientation,
      picture: d.picture, tip: d.tip, isDefault: d.isDefault, isCancel: d.isCancel, tabIndex: d.tabIndex, tabStop: d.tabStop,
      groupName: d.groupName, children: [], tag: d.tag, selStart: 0, selLength: 0, boundColumn: 1, textColumn: -1, columnWidths: '',
      controlSource: d.controlSource || '', autoSize: d.autoSize,
    };
    if (LISTS.has(d.type)) this.p.text = d.value;
    for (const c of d.children) this.children.push(new FormControlObj(form, c, this));
  }
  get className() { return this.p.type; }
  get defaultMember() { return this.p.type === 'Label' || this.p.type === 'Frame' || this.p.type === 'Page' ? 'caption' : this.p.type === 'Image' ? 'picture' : 'value'; }
  $default() { return this.$invoke('get', this.defaultMember); }
  allDescendants(): FormControlObj[] { const out: FormControlObj[] = []; const walk = (cs: FormControlObj[]) => { for (const c of cs) { out.push(c); walk(c.children); } }; walk(this.children); return out; }
  private touch() { this.form.changed.add(this); }

  state(): ControlState {
    return { ...this.p, list: this.p.list.map((r) => r.map((x) => toStr(x))), selected: [...this.p.selected], value: this.uiValue(), children: this.children.map((c) => c.state()) };
  }
  private uiValue(): any {
    const v = this.p.value;
    if (v === NULL) return null;
    if (v === EMPTY) return '';
    return typeof v === 'object' ? toStr(v) : v;
  }

  // ---- values and events
  private fire(event: string, ...args: any[]) { return this.form.fireControl(this.p.name, event, args); }

  /** Set Value as Word does (Change / Click events fire only when it changes). */
  setValue(v: any, fromUi = false) {
    const t = this.p.type;
    if (CHECKABLE.has(t)) {
      const nv = v === NULL || v === null ? NULL : toBool(v);
      if (nv === this.p.value) return;
      this.p.value = nv; this.touch();
      if (t === 'OptionButton' && nv === true) {
        for (const o of this.form.optionGroup(this)) if (o !== this && o.p.value === true) { o.p.value = false; o.touch(); o.fire('Change'); }
      }
      this.fire('Change');
      if (nv === true || t !== 'OptionButton') this.fire('Click');
      return;
    }
    if (t === 'ScrollBar' || t === 'SpinButton') {
      let n = Math.round(toNumber(v));
      const lo = Math.min(this.p.min, this.p.max), hi = Math.max(this.p.min, this.p.max);
      if (n < lo || n > hi) { if (!fromUi) throw new VbRuntimeError(380, 'Could not set the Value property. Invalid property value.'); n = Math.max(lo, Math.min(hi, n)); }
      if (n === this.p.value) return;
      this.p.value = n; this.touch(); this.fire('Change');
      return;
    }
    if (t === 'MultiPage' || t === 'TabStrip') {
      const n = Math.round(toNumber(v));
      const count = t === 'MultiPage' ? this.children.length : Math.max(1, this.p.list.length);
      if (n < 0 || n >= count) throw new VbRuntimeError(380, 'Could not set the Value property. Invalid property value.');
      if (n === this.p.value) return;
      this.p.value = n; this.touch(); this.fire('Change');
      return;
    }
    if (LISTS.has(t)) {
      if (t === 'ListBox' && this.p.multiSelect) return;
      const s = v === NULL ? '' : toStr(v);
      const col = Math.max(0, this.p.boundColumn - 1);
      const idx = this.p.list.findIndex((r) => toStr(r[col] ?? '') === s);
      if (t === 'ListBox' && idx < 0 && s !== '') throw new VbRuntimeError(380, 'Could not set the Value property. Invalid property value.');
      const changed = idx !== this.p.listIndex || this.p.text !== this.textFor(idx, s);
      this.p.listIndex = idx;
      this.p.value = s; this.p.text = this.textFor(idx, s);
      if (!changed) return;
      this.touch();
      this.fire('Change');
      if (idx >= 0) this.fire('Click');
      return;
    }
    if (t === 'CommandButton') { this.p.value = toBool(v); return; }
    // TextBox and the rest
    let s = v === NULL ? '' : toStr(v);
    if (this.p.maxLength > 0 && s.length > this.p.maxLength) s = s.slice(0, this.p.maxLength);
    if (s === this.p.value) return;
    this.p.value = s; this.p.text = s; this.touch();
    this.fire('Change');
  }
  private textFor(idx: number, fallback: string): string {
    if (idx < 0) return fallback;
    const tc = this.p.textColumn < 0 ? 0 : Math.max(0, this.p.textColumn - 1);
    return toStr(this.p.list[idx]?.[tc] ?? '');
  }
  setListIndex(i: number) {
    if (i < -1 || i >= this.p.list.length) throw new VbRuntimeError(380, 'Could not set the ListIndex property. Invalid property value.');
    if (this.p.type === 'ListBox' && this.p.multiSelect) {
      if (i === this.p.listIndex) return;
      this.p.listIndex = i; this.touch();
      return;
    }
    if (i === this.p.listIndex) return;
    const col = Math.max(0, this.p.boundColumn - 1);
    this.p.listIndex = i;
    this.p.value = i < 0 ? (this.p.type === 'ComboBox' ? this.p.value : NULL) : toStr(this.p.list[i]?.[col] ?? '');
    this.p.text = i < 0 ? (this.p.type === 'ComboBox' ? this.p.text : '') : this.textFor(i, '');
    if (i < 0 && this.p.type === 'ListBox') this.p.value = NULL;
    this.touch();
    this.fire('Change');
    if (i >= 0) this.fire('Click');
  }

  /** Apply an event from the UI and run the matching event procedures. */
  uiEvent(ev: UiEvent) {
    const t = this.p.type;
    switch (ev.event) {
      case 'Click':
        if (t === 'CommandButton' || t === 'Label' || t === 'Image' || t === 'Frame') { this.fire('Click'); return; }
        if (CHECKABLE.has(t)) { this.setValue(ev.value, true); return; }
        if (LISTS.has(t)) {
          if (ev.selected && this.p.multiSelect) {
            this.p.selected = ev.selected.slice(); if (ev.listIndex != null) this.p.listIndex = ev.listIndex;
            this.touch(); this.fire('Change'); return;
          }
          if (ev.listIndex != null) this.setListIndex(ev.listIndex);
          return;
        }
        this.fire('Click');
        return;
      case 'Change':
        if (t === 'ComboBox' && ev.listIndex == null) {
          const s = toStr(ev.value ?? '');
          const idx = this.p.list.findIndex((r) => toStr(r[Math.max(0, this.p.boundColumn - 1)] ?? '') === s);
          this.p.listIndex = idx; this.p.value = s; this.p.text = s;
          this.fire('Change');
          return;
        }
        if (LISTS.has(t) && ev.listIndex != null) { this.setListIndex(ev.listIndex); return; }
        this.setValue(ev.value, true);
        return;
      case 'SpinUp': case 'SpinDown': {
        const step = this.p.smallChange * (ev.event === 'SpinUp' ? 1 : -1) * (this.p.orientation === 0 ? 1 : 1);
        this.fire(ev.event);
        const lo = Math.min(this.p.min, this.p.max), hi = Math.max(this.p.min, this.p.max);
        this.setValue(Math.max(lo, Math.min(hi, toNumber(this.p.value) + (this.p.min <= this.p.max ? step : -step))), true);
        return;
      }
      case 'DblClick': { const c = new ReturnValueObj(false, 'Boolean'); this.fire('DblClick', c); return; }
      case 'Enter': this.fire('Enter'); return;
      case 'Exit': { const c = new ReturnValueObj(false, 'Boolean'); this.fire('Exit', c); if (c.v) this.form.focus = this.p.name; return; }
      case 'AfterUpdate': {
        const c = new ReturnValueObj(false, 'Boolean');
        this.fire('BeforeUpdate', c);
        if (!c.v) this.fire('AfterUpdate');
        return;
      }
      case 'KeyPress': { const k = new ReturnValueObj(ev.key ?? 0, 'Integer'); this.fire('KeyPress', k); return; }
      case 'KeyDown': case 'KeyUp': { const k = new ReturnValueObj(ev.key ?? 0, 'Integer'); this.fire(ev.event, k, ev.shift ?? 0); return; }
    }
  }

  // ---- automation members
  $has(name: string) { return name.toLowerCase() in MEMBER_NAMES || this.children.some((c) => c.p.name.toLowerCase() === name.toLowerCase()); }
  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null, value?: any): any {
    const l = name.toLowerCase();
    const p = this.p;
    const set = mode === 'let' || mode === 'set';
    const a = new Args(pos, named, MEMBER_NAMES[l] || []);
    const num = (i: number) => toNumber(a.get(i));
    const prop = <K extends keyof typeof p>(k: K, conv: (v: any) => any = (x) => x) => {
      if (set) { p[k] = conv(value) as any; this.touch(); return undefined; }
      return p[k];
    };
    switch (l) {
      case 'name': return set ? (p.name = toStr(value), this.touch(), undefined) : p.name;
      case 'caption': return prop('caption', toStr);
      case 'value': if (set) { this.setValue(value); return undefined; } return p.value;
      case 'text':
        if (set) { if (LISTS.has(p.type)) { this.setValue(value); } else this.setValue(value); return undefined; }
        return LISTS.has(p.type) ? p.text : typeof p.value === 'string' ? p.value : toStr(p.value === NULL ? '' : p.value);
      case 'enabled': return prop('enabled', toBool);
      case 'visible': return prop('visible', toBool);
      case 'locked': return prop('locked', toBool);
      case 'left': return prop('left', toNumber);
      case 'top': return prop('top', toNumber);
      case 'width': return prop('width', toNumber);
      case 'height': return prop('height', toNumber);
      case 'tag': return prop('tag', toStr);
      case 'controltiptext': return prop('tip', toStr);
      case 'tabindex': return prop('tabIndex', toNumber);
      case 'tabstop': return prop('tabStop', toBool);
      case 'default': return prop('isDefault', toBool);
      case 'cancel': return prop('isCancel', toBool);
      case 'forecolor': if (set) { p.fore = colorToCss(toNumber(value)); this.touch(); return undefined; } return cssToColor(p.fore, 0x80000012);
      case 'backcolor': if (set) { p.back = colorToCss(toNumber(value)); this.touch(); return undefined; } return cssToColor(p.back, 0x8000000f);
      case 'bordercolor': if (set) { p.borderColor = colorToCss(toNumber(value)); this.touch(); return undefined; } return cssToColor(p.borderColor, 0x80000006);
      case 'backstyle': return prop('backStyle', toNumber);
      case 'borderstyle': return prop('borderStyle', toNumber);
      case 'specialeffect': return prop('specialEffect', toNumber);
      case 'textalign': return prop('align', toNumber);
      case 'multiline': return prop('multiLine', toBool);
      case 'wordwrap': return prop('wordWrap', toBool);
      case 'autosize': return prop('autoSize', toBool);
      case 'passwordchar': return prop('passwordChar', (v) => toStr(v).slice(0, 1));
      case 'maxlength': return prop('maxLength', toNumber);
      case 'min': return prop('min', toNumber);
      case 'max': return prop('max', toNumber);
      case 'smallchange': return prop('smallChange', toNumber);
      case 'largechange': return prop('largeChange', toNumber);
      case 'orientation': return prop('orientation', toNumber);
      case 'groupname': return prop('groupName', toStr);
      case 'controlsource': return prop('controlSource', toStr);
      case 'rowsource': return set ? undefined : '';
      case 'style': return prop('style', toNumber);
      case 'multiselect': return prop('multiSelect', toNumber);
      case 'columncount': return prop('columnCount', toNumber);
      case 'boundcolumn': return prop('boundColumn', toNumber);
      case 'textcolumn': return prop('textColumn', toNumber);
      case 'columnwidths': return prop('columnWidths', toStr);
      case 'listrows': case 'columnheads': case 'liststyle': case 'matchentry': case 'showdropbuttonwhen': case 'enterkeybehavior':
      case 'tabkeybehavior': case 'scrollbars': case 'mousepointer': case 'accelerator': case 'picturesizemode': case 'picturealignment':
      case 'pictureposition': case 'takefocusonclick': case 'selectionmargin': case 'integralheight': case 'dropbuttonstyle': case 'helpcontextid':
      case 'imemode': case 'autotab': case 'autowordselect': case 'hideselection': case 'triplestate': case 'delay': case 'proportionalthumb':
        return set ? undefined : 0;
      case 'font': return new FontObj({ getFont: () => p.font || { ...(this.form.font || DEFAULT_FONT) }, setFont: (f) => { p.font = f; this.touch(); } });
      case 'picture': if (set) { p.picture = null; this.touch(); return undefined; } return EMPTY;
      case 'parent': return this.parent ?? this.form.instanceOrSelf();
      case 'object': return this;
      case 'controls': return new ControlsObj(this);
      case 'pages': return new PagesObj(this);
      case 'selstart': return prop('selStart', toNumber);
      case 'sellength': return prop('selLength', toNumber);
      case 'seltext': {
        const s = toStr(p.value === NULL ? '' : p.value);
        if (set) { const v = toStr(value); this.setValue(s.slice(0, p.selStart) + v + s.slice(p.selStart + p.selLength)); return undefined; }
        return s.substr(p.selStart, p.selLength);
      }
      case 'textlength': return toStr(p.value === NULL ? '' : p.value).length;
      case 'linecount': return toStr(p.value).split(/\r\n|\r|\n/).length;
      case 'curline': return 0;
      case 'setfocus': this.form.focus = p.name; this.form.focusChanged = true; return undefined;
      case 'move':
        if (a.has(0)) p.left = num(0); if (a.has(1)) p.top = num(1); if (a.has(2)) p.width = num(2); if (a.has(3)) p.height = num(3);
        this.touch(); return undefined;
      case 'zorder': case 'copy': case 'cut': case 'paste': case 'redraw': case 'repaint': return undefined;
      case 'index': return this.parent ? this.parent.children.indexOf(this) : [...this.form.controls.values()].indexOf(this);
      // ---- lists
      case 'additem': {
        const item = a.has(0) ? a.get(0) : '';
        const idx = a.has(1) ? num(1) : p.list.length;
        if (idx < 0 || idx > p.list.length) throw new VbRuntimeError(-2147024809, 'Invalid argument.');
        p.list.splice(idx, 0, [toStr(item)]);
        p.selected.splice(idx, 0, false);
        if (p.listIndex >= idx) p.listIndex++;
        this.touch();
        return undefined;
      }
      case 'removeitem': {
        const idx = num(0);
        if (idx < 0 || idx >= p.list.length) throw new VbRuntimeError(-2147024809, 'Invalid argument.');
        p.list.splice(idx, 1); p.selected.splice(idx, 1);
        if (p.listIndex === idx) { p.listIndex = -1; if (p.type === 'ListBox') p.value = NULL; }
        else if (p.listIndex > idx) p.listIndex--;
        this.touch();
        return undefined;
      }
      case 'clear':
        p.list = []; p.selected = []; p.listIndex = -1;
        if (p.type === 'ListBox') p.value = NULL; else { p.value = ''; p.text = ''; }
        this.touch();
        return undefined;
      case 'listcount': return p.list.length;
      case 'listindex': if (set) { this.setListIndex(Math.round(toNumber(value))); return undefined; } return p.listIndex;
      case 'topindex': return set ? undefined : 0;
      case 'selected': {
        const i = num(0);
        if (i < 0 || i >= p.list.length) throw new VbRuntimeError(-2147024809, 'Invalid argument.');
        if (set) {
          const b = toBool(value);
          if (!p.multiSelect) { if (b) this.setListIndex(i); else if (p.listIndex === i) this.setListIndex(-1); return undefined; }
          if (!!p.selected[i] !== b) { p.selected[i] = b; this.touch(); this.fire('Change'); }
          return undefined;
        }
        return p.multiSelect ? !!p.selected[i] : p.listIndex === i;
      }
      case 'list': case 'column': {
        const isCol = l === 'column';
        if (!a.has(0)) {
          if (set) {
            const v = deobj(value);
            p.list = [];
            if (v instanceof VbArray) {
              if (v.dims.length === 1) { const d = v.dims[0]; for (let i = d.lb; i <= d.ub; i++) p.list.push([toStr(v.get([i]))]); }
              else if (v.dims.length === 2) {
                const [r, c] = v.dims;
                for (let i = r.lb; i <= r.ub; i++) { const row: string[] = []; for (let j = c.lb; j <= c.ub; j++) row.push(toStr(v.get([i, j]))); p.list.push(row); }
                if (isCol) p.list = transpose(p.list);
              }
            } else p.list = [[toStr(v)]];
            p.selected = p.list.map(() => false);
            p.listIndex = -1;
            this.touch();
            return undefined;
          }
          if (!p.list.length) return NULL;
          const cols = Math.max(p.columnCount, ...p.list.map((r) => r.length), 1);
          const arr = new VbArray(isCol ? [{ lb: 0, ub: cols - 1 }, { lb: 0, ub: p.list.length - 1 }] : [{ lb: 0, ub: p.list.length - 1 }, { lb: 0, ub: Math.max(cols, 10) - 1 }]);
          p.list.forEach((r, i) => { for (let j = 0; j < cols; j++) arr.set(isCol ? [j, i] : [i, j], r[j] ?? NULL); });
          return arr;
        }
        let row = num(0), col = a.has(1) ? num(1) : 0;
        if (isCol) { [row, col] = [a.has(1) ? num(1) : -1, num(0)]; }
        if (isCol && row < 0) {
          if (set) throw new VbRuntimeError(-2147024809, 'Invalid argument.');
          return VbArray.fromList(p.list.map((r) => r[col] ?? NULL));
        }
        if (row < 0 || row >= p.list.length) throw new VbRuntimeError(-2147024809, 'Could not get the List property. Invalid argument.');
        if (set) {
          const r = p.list[row];
          while (r.length <= col) r.push('');
          r[col] = toStr(value);
          this.touch();
          return undefined;
        }
        const v = p.list[row][col];
        return v === undefined ? NULL : v;
      }
    }
    // controls inside frames are members of the frame too
    const child = this.children.find((c) => c.p.name.toLowerCase() === l);
    if (child) {
      if (set) return child.$invoke('let', child.defaultMember, [], null, value);
      return pos.length ? child.$invoke('get', child.defaultMember, pos) : child;
    }
    throw new VbRuntimeError(438, `Object doesn't support this property or method (${p.type}.${name})`);
  }
}

const MEMBER_NAMES: Record<string, string[]> = Object.fromEntries([
  'name', 'caption', 'value', 'text', 'enabled', 'visible', 'locked', 'left', 'top', 'width', 'height', 'tag', 'controltiptext', 'tabindex',
  'tabstop', 'default', 'cancel', 'forecolor', 'backcolor', 'bordercolor', 'backstyle', 'borderstyle', 'specialeffect', 'textalign', 'multiline',
  'wordwrap', 'autosize', 'passwordchar', 'maxlength', 'min', 'max', 'smallchange', 'largechange', 'orientation', 'groupname', 'controlsource',
  'rowsource', 'style', 'multiselect', 'columncount', 'boundcolumn', 'textcolumn', 'columnwidths', 'listrows', 'columnheads', 'liststyle',
  'matchentry', 'showdropbuttonwhen', 'enterkeybehavior', 'tabkeybehavior', 'scrollbars', 'mousepointer', 'accelerator', 'picturesizemode',
  'picturealignment', 'pictureposition', 'takefocusonclick', 'selectionmargin', 'integralheight', 'dropbuttonstyle', 'helpcontextid', 'imemode',
  'autotab', 'autowordselect', 'hideselection', 'triplestate', 'delay', 'proportionalthumb', 'font', 'picture', 'parent', 'object', 'controls',
  'pages', 'selstart', 'sellength', 'seltext', 'textlength', 'linecount', 'curline', 'setfocus', 'zorder', 'copy', 'cut', 'paste', 'redraw',
  'repaint', 'index', 'listcount', 'listindex', 'topindex', 'clear',
].map((n) => [n, [] as string[]]).concat([
  ['move', ['Left', 'Top', 'Width', 'Height', 'Layout']], ['additem', ['pvargItem', 'pvargIndex']], ['removeitem', ['pvargIndex']],
  ['selected', ['pvargIndex']], ['list', ['pvargIndex', 'pvargColumn']], ['column', ['pvargColumn', 'pvargIndex']],
] as [string, string[]][]));

function transpose(m: string[][]): string[][] {
  const rows = Math.max(0, ...m.map((r) => r.length));
  return Array.from({ length: rows }, (_, i) => m.map((r) => r[i] ?? ''));
}

export function colorToCss(v: number): string {
  v = v >>> 0;
  if ((v >>> 24) === 0x80) return `sys:${v & 0xff}`;
  const r = v & 0xff, g = (v >> 8) & 0xff, b = (v >> 16) & 0xff;
  return '#' + [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join('');
}
function cssToColor(c: string | null, def: number): number {
  if (!c) return def | 0;
  if (c.startsWith('sys:')) return (0x80000000 | +c.slice(4)) | 0;
  const m = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(c);
  if (!m) return def | 0;
  return parseInt(m[1], 16) | (parseInt(m[2], 16) << 8) | (parseInt(m[3], 16) << 16);
}

let nextFormId = 1;

/** Host base of a UserForm module (Me): Show / Hide go to the UI, controls come from the design. */
const EXTENDER_EVENTS = new Set(['enter', 'exit', 'beforeupdate', 'afterupdate']);

export class UserFormBase extends ComObject {
  props = new Map<string, any>();
  controls = new Map<string, FormControlObj>();
  top: FormControlObj[] = [];
  visible = false;
  id = nextFormId++;
  caption = '';
  width = 240; height = 180;
  back: string | null = null; fore: string | null = null; font: FontDesign | null = null;
  left: number | undefined; topPos: number | undefined;
  startUpPosition = 1;
  changed = new Set<FormControlObj>();
  formChanged = false;
  structureChanged = false;
  focus: string | null = null;
  focusChanged = false;
  /** The interpreter running this form's module (set by the application). */
  interp: VbaInterpreter | null = null;

  constructor(public host: { showUserForm?(form: UserFormBase, modal: boolean): void; hideUserForm?(form: UserFormBase): void; refresh?(): void },
    public mod: ModuleRt, public design: FormDesign | null) {
    super();
    this.reset();
  }
  get className() { return 'UserForm'; }

  /** (Re)create the controls from the design: a freshly loaded form. */
  reset() {
    this.controls.clear();
    this.top = [];
    this.props.clear();
    const d = this.design;
    this.caption = d?.caption ?? this.mod.name;
    this.width = d?.width ?? 240; this.height = d?.height ?? 180;
    this.back = d?.back ?? null; this.fore = d?.fore ?? null; this.font = d?.font ?? null;
    this.startUpPosition = d?.startUpPosition ?? 1;
    this.left = undefined; this.topPos = undefined;
    for (const c of d?.controls ?? []) { const o = new FormControlObj(this, c, null); this.top.push(o); this.register(o); }
    this.changed.clear();
    this.focus = null;
  }
  register(c: FormControlObj) {
    if (c.p.name) this.controls.set(c.p.name.toLowerCase(), c);
    for (const ch of c.children) this.register(ch);
  }
  removeControl(c: FormControlObj) {
    const strip = (x: FormControlObj) => { this.controls.delete(x.p.name.toLowerCase()); x.children.forEach(strip); };
    strip(c);
    if (c.parent) c.parent.children = c.parent.children.filter((x) => x !== c);
    else this.top = this.top.filter((x) => x !== c);
    this.structureChanged = true;
  }
  optionGroup(c: FormControlObj): FormControlObj[] {
    const all = [...this.controls.values()].filter((o) => o.p.type === 'OptionButton');
    if (c.p.groupName) return all.filter((o) => o.p.groupName === c.p.groupName);
    return all.filter((o) => !o.p.groupName && o.parent === c.parent);
  }
  instanceOrSelf(): any { return this.mod.predeclared ?? this; }

  // ---- events
  private runEvent(procName: string, args: any[]): boolean {
    const interp = this.interp;
    if (!interp) return false;
    const proc = this.mod.ast ? this.mod.findProc(procName.toLowerCase()) : undefined;
    if (!proc || proc.kind !== 'sub') return false;
    interp.runProcRefs(this.mod, proc, args);
    return true;
  }
  fireControl(control: string, event: string, args: any[]) {
    this.runEvent(`${control}_${event}`, args);
    // a class module can hold the control in a WithEvents variable ("control arrays"); the
    // container's events (Enter, Exit, BeforeUpdate, AfterUpdate) do not reach such handlers
    if (EXTENDER_EVENTS.has(event.toLowerCase())) return;
    const c = this.controls.get(control.toLowerCase());
    if (c && hasEventSinks(c)) raiseHostEvent(c, event, args, (_interp, run) => run());
  }
  fireForm(event: string, args: any[] = []) { return this.runEvent(`UserForm_${event}`, args); }

  /** Called by the interpreter right after the default instance is created (Load). */
  $onLoad() { this.fireForm('Initialize'); }

  /** Unload: QueryClose (can be cancelled), hide, Terminate, then a fresh instance next time. */
  $unload(closeMode = 1): boolean {
    const cancel = new Cell(0, 'integer');
    this.fireForm('QueryClose', [cancel, new Cell(closeMode, 'integer')]);
    if (toNumber(cancel.v) !== 0) return false;
    if (this.visible) { this.visible = false; this.host.hideUserForm?.(this); }
    this.fireForm('Terminate');
    this.mod.predeclared = null;
    this.mod.initialized = false;
    this.reset();
    return true;
  }

  show(modal: boolean) {
    if (!this.host.showUserForm) throw new VbRuntimeError(424, 'UserForms are not available in this environment.');
    if (this.visible) { if (modal) throw new VbRuntimeError(400, 'Form already displayed; can\'t show modally'); return; }
    this.visible = true;
    // the UI starts from the full state: earlier changes are already in it
    this.changed.clear();
    this.formChanged = this.structureChanged = this.focusChanged = false;
    this.host.showUserForm(this, modal);
  }
  hide() {
    if (!this.visible) return;
    this.visible = false;
    this.host.hideUserForm?.(this);
  }

  /** Apply an event from the UI (user input) and run the event procedures. */
  uiEvent(ev: UiEvent) {
    if (ev.control == null) {
      switch (ev.event) {
        case 'Close': this.$unload(0); return;
        case 'Activate': this.fireForm('Activate'); return;
        case 'Click': this.fireForm('Click'); return;
        case 'DblClick': this.fireForm('DblClick', [new ReturnValueObj(false, 'Boolean')]); return;
        case 'KeyPress': this.fireForm('KeyPress', [new ReturnValueObj(ev.key ?? 0, 'Integer')]); return;
      }
      return;
    }
    const c = this.controls.get(ev.control.toLowerCase());
    if (c) c.uiEvent(ev);
  }

  // ---- state for the UI
  state(): FormState {
    return {
      id: this.id, caption: this.caption, width: this.width, height: this.height, back: this.back, fore: this.fore,
      font: this.font, startUpPosition: this.startUpPosition, controls: this.top.map((c) => c.state()), left: this.left, top: this.topPos,
    };
  }
  /** What changed since the last call (for the UI). */
  takeUpdates(): FormUpdate {
    const u: FormUpdate = { controls: [] };
    if (this.structureChanged) {
      // controls were added or removed: send everything
      u.controls = this.top.map((c) => c.state());
      (u as any).replace = true;
    } else {
      for (const c of this.changed) u.controls.push(c.state());
    }
    if (this.formChanged || this.structureChanged) u.form = { caption: this.caption, width: this.width, height: this.height, back: this.back };
    if (this.focusChanged) u.focus = this.focus;
    this.changed.clear();
    this.formChanged = this.structureChanged = this.focusChanged = false;
    if (!this.visible) u.closed = true;
    return u;
  }

  // ---- automation
  $has(name: string) { return name.toLowerCase() in FORM_MEMBERS || this.controls.has(name.toLowerCase()); }
  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null, value?: any): any {
    const l = name.toLowerCase();
    const set = mode === 'let' || mode === 'set';
    const a = new Args(pos, named, FORM_MEMBERS[l] || []);
    switch (l) {
      case 'show': this.show(!a.has(0) || toNumber(a.get(0)) !== 0); return undefined;
      case 'hide': this.hide(); return undefined;
      case 'visible': if (set) { if (toBool(value)) this.show(false); else this.hide(); return undefined; } return this.visible;
      case 'caption': if (set) { this.caption = toStr(value); this.formChanged = true; return undefined; } return this.caption;
      case 'name': return this.mod.name;
      case 'width': if (set) { this.width = Math.max(0, toNumber(value) - 4.5); this.formChanged = true; return undefined; } return this.width + 4.5;
      case 'height': if (set) { this.height = Math.max(0, toNumber(value) - 23.25); this.formChanged = true; return undefined; } return this.height + 23.25;
      case 'insidewidth': return this.width;
      case 'insideheight': return this.height;
      case 'left': if (set) { this.left = toNumber(value); this.formChanged = true; return undefined; } return this.left ?? 0;
      case 'top': if (set) { this.topPos = toNumber(value); this.formChanged = true; return undefined; } return this.topPos ?? 0;
      case 'startupposition': if (set) { this.startUpPosition = toNumber(value); return undefined; } return this.startUpPosition;
      case 'backcolor': if (set) { this.back = colorToCss(toNumber(value)); this.formChanged = true; return undefined; } return cssToColor(this.back, 0x8000000f);
      case 'forecolor': if (set) { this.fore = colorToCss(toNumber(value)); this.formChanged = true; return undefined; } return cssToColor(this.fore, 0x80000012);
      case 'font': return new FontObj({ getFont: () => this.font || { ...DEFAULT_FONT }, setFont: (f) => { this.font = f; this.formChanged = true; } });
      case 'controls': return new ControlsObj(this);
      case 'activecontrol': return this.focus ? this.controls.get(this.focus.toLowerCase()) ?? null : null;
      case 'repaint': this.host.refresh?.(); return undefined;
      case 'tag': if (set) { this.props.set('tag', toStr(value)); return undefined; } return this.props.get('tag') ?? '';
      case 'move':
        if (a.has(0)) this.left = toNumber(a.get(0)); if (a.has(1)) this.topPos = toNumber(a.get(1));
        if (a.has(2)) this.width = toNumber(a.get(2)) - 4.5; if (a.has(3)) this.height = toNumber(a.get(3)) - 23.25;
        this.formChanged = true; return undefined;
      case 'printform': case 'setfocus': case 'scrollbars': case 'scrollheight': case 'scrollwidth': case 'scrollleft': case 'scrolltop':
      case 'zoom': case 'picture': case 'enabled': case 'borderstyle': case 'specialeffect': case 'cycle': case 'mousepointer': case 'helpcontextid':
      case 'whatsthisbutton': case 'whatsthishelp': case 'keepscrollbarsvisible': case 'drawbuffer':
        return set ? undefined : l === 'enabled' ? true : 0;
    }
    const c = this.controls.get(l);
    if (c) {
      if (set) return c.$invoke('let', c.defaultMember, [], null, value);
      return pos.length ? c.$invoke('get', c.defaultMember, pos, named) : c;
    }
    if (set) { this.props.set(l, value); return undefined; }
    if (this.props.has(l)) return this.props.get(l);
    throw new VbRuntimeError(438, `Object doesn't support this property or method (UserForm.${name})`);
  }
}

const FORM_MEMBERS: Record<string, string[]> = Object.fromEntries([
  'show', 'hide', 'visible', 'caption', 'name', 'width', 'height', 'insidewidth', 'insideheight', 'left', 'top', 'startupposition', 'backcolor',
  'forecolor', 'font', 'controls', 'activecontrol', 'repaint', 'tag', 'printform', 'setfocus', 'scrollbars', 'scrollheight', 'scrollwidth',
  'scrollleft', 'scrolltop', 'zoom', 'picture', 'enabled', 'borderstyle', 'specialeffect', 'cycle', 'mousepointer', 'helpcontextid',
  'whatsthisbutton', 'whatsthishelp', 'keepscrollbarsvisible', 'drawbuffer',
].map((n) => [n, [] as string[]]).concat([['show', ['Modal']], ['move', ['Left', 'Top', 'Width', 'Height']]] as [string, string[]][]));

export { MISSING };
