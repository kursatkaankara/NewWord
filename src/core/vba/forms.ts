/**
 * UserForm designs from a VBA project ([MS-OFORMS]): the form's size and caption and every
 * control with its position, size, caption/value, colours, font and list settings.
 * Each form has a designer storage named after its module: "\x03VBFrame" (text),
 * "f" (the form control and its sites), "o" (models of the simple controls) and
 * "iNN" sub-storages for container controls (Frame, MultiPage and its pages).
 */
import * as CFB from 'cfb';

export interface FontDesign { name: string; size: number; bold: boolean; italic: boolean; underline: boolean; strike: boolean }

export interface ControlDesign {
  name: string;
  /** Label, CommandButton, TextBox, ListBox, ComboBox, CheckBox, OptionButton, ToggleButton, Frame, MultiPage, Page, TabStrip, ScrollBar, SpinButton, Image */
  type: string;
  id: number;
  left: number; top: number; width: number; height: number; // points
  tabIndex: number; tabStop: boolean; visible: boolean; isDefault: boolean; isCancel: boolean;
  enabled: boolean; locked: boolean;
  caption: string; value: string; tag: string; tip: string; groupName: string;
  fore: string | null; back: string | null; backStyle: number; borderStyle: number; borderColor: string | null; specialEffect: number;
  font: FontDesign | null; align: number; // 1 left, 2 right, 3 centre
  multiLine: boolean; wordWrap: boolean; autoSize: boolean; passwordChar: string; maxLength: number;
  style: number; // ComboBox: 0 dropdown combo, 2 dropdown list
  listStyle: number; multiSelect: number; columnCount: number; listRows: number;
  min: number; max: number; position: number; smallChange: number; largeChange: number; orientation: number;
  picture: string | null; // data URL
  children: ControlDesign[];
  /** MultiPage: index of the selected page. */
  selected?: number;
  controlSource?: string; rowSource?: string;
}

export interface FormDesign {
  name: string; caption: string; width: number; height: number; // client area in points
  fore: string | null; back: string | null; font: FontDesign | null; startUpPosition: number;
  controls: ControlDesign[];
}

const HIMETRIC_PT = 72 / 2540;
const hm = (v: number) => Math.round(v * HIMETRIC_PT * 100) / 100;

/** OLE_COLOR → CSS colour (system colours mapped to the usual Windows/Mac values). */
const SYSTEM_COLORS: Record<number, string> = {
  0x00: '#c8c8c8', 0x01: '#3a6ea5', 0x02: '#0054e3', 0x03: '#7a96df', 0x04: '#f0f0f0', 0x05: '#ffffff', 0x06: '#646464',
  0x07: '#000000', 0x08: '#000000', 0x09: '#ffffff', 0x0a: '#b4b4b4', 0x0b: '#f4f7fc', 0x0c: '#ababab', 0x0d: '#0078d7',
  0x0e: '#ffffff', 0x0f: '#f0f0f0', 0x10: '#a0a0a0', 0x11: '#6d6d6d', 0x12: '#000000', 0x13: '#000000', 0x14: '#ffffff',
  0x15: '#696969', 0x16: '#e3e3e3', 0x17: '#000000', 0x18: '#ffffe1',
};
export function oleColor(v: number | undefined | null): string | null {
  if (v == null) return null;
  v >>>= 0;
  if ((v & 0xff000000) === 0x80000000) return SYSTEM_COLORS[v & 0xff] ?? '#f0f0f0';
  const r = v & 0xff, g = (v >> 8) & 0xff, b = (v >> 16) & 0xff;
  return '#' + [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join('');
}

const GUID_STDFONT = '0be352038f9111ce9de300aa004bb851';
const GUID_TEXTPROPS = 'afc20920da4e11ce8ef800aa006b2b58';
const GUID_STDPICTURE = '0be352048f9111ce9de300aa004bb851';

function guidAt(b: Uint8Array, o: number): string {
  const hex = (s: number, e: number, rev: boolean) => {
    const part = Array.from(b.subarray(o + s, o + e));
    if (rev) part.reverse();
    return part.map((x) => x.toString(16).padStart(2, '0')).join('');
  };
  return hex(0, 4, true) + hex(4, 6, true) + hex(6, 8, true) + hex(8, 16, false);
}

function decodeAnsi(b: Uint8Array): string {
  try { return new TextDecoder('windows-1252').decode(b); } catch { return String.fromCharCode(...b); }
}

/** Reader for the [MS-OFORMS] property blocks (header, mask, aligned data, extra data, stream data). */
class PropReader {
  start: number; pos: number; end: number;
  private mask: bigint;
  private bit = 0;
  private large: (() => void)[] = [];
  private streams: ('picture' | 'font')[] = [];
  pictures: (string | null)[] = [];
  font: FontDesign | null = null;
  constructor(public b: Uint8Array, off: number, wide = false) {
    this.start = off;
    const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
    const cb = dv.getUint16(off + 2, true);
    this.end = off + 4 + cb;
    if (wide) { this.mask = dv.getBigUint64(off + 4, true); this.pos = off + 12; }
    else { this.mask = BigInt(dv.getUint32(off + 4, true)); this.pos = off + 8; }
  }
  private dv() { return new DataView(this.b.buffer, this.b.byteOffset, this.b.byteLength); }
  private has(): boolean { const r = ((this.mask >> BigInt(this.bit)) & 1n) === 1n; this.bit++; return r; }
  align(n: number) { const rel = (this.pos - this.start) % n; if (rel) this.pos += n - rel; }
  skipBit() { this.bit++; }
  u8(def?: number): number | undefined { if (!this.has()) return def; return this.b[this.pos++]; }
  u16(def?: number): number | undefined { if (!this.has()) return def; this.align(2); const v = this.dv().getUint16(this.pos, true); this.pos += 2; return v; }
  i16(def?: number): number | undefined { if (!this.has()) return def; this.align(2); const v = this.dv().getInt16(this.pos, true); this.pos += 2; return v; }
  u32(def?: number): number | undefined { if (!this.has()) return def; this.align(4); const v = this.dv().getUint32(this.pos, true); this.pos += 4; return v; }
  i32(def?: number): number | undefined { if (!this.has()) return def; this.align(4); const v = this.dv().getInt32(this.pos, true); this.pos += 4; return v; }
  bool(): boolean { return this.has(); }
  str(set: (s: string) => void) {
    if (!this.has()) return;
    this.align(4);
    const c = this.dv().getUint32(this.pos, true); this.pos += 4;
    const size = c & 0x7fffffff, compressed = !!(c & 0x80000000);
    this.large.push(() => {
      const raw = this.b.subarray(this.pos, this.pos + size);
      set(compressed ? decodeAnsi(raw) : new TextDecoder('utf-16le').decode(raw));
      this.pos += size;
    });
  }
  pair(set: (w: number, h: number) => void) {
    if (!this.has()) return;
    this.large.push(() => {
      const dv = this.dv();
      set(dv.getInt32(this.pos, true), dv.getInt32(this.pos + 4, true));
      this.pos += 8;
    });
  }
  picture() { if (!this.has()) return; this.align(2); this.pos += 2; this.streams.push('picture'); }
  fontProp() { if (!this.has()) return; this.align(2); this.pos += 2; this.streams.push('font'); }
  /** Read the extra data block and stream data; leaves `pos` after the structure. */
  finish(): number {
    this.align(4);
    for (const l of this.large) { l(); this.align(4); }
    this.pos = this.end;
    for (const s of this.streams) {
      if (s === 'picture') this.pictures.push(readGuidAndPicture(this));
      else this.font = readGuidAndFont(this);
    }
    return this.pos;
  }
}

function readStdPicture(r: { b: Uint8Array; pos: number }): string | null {
  const dv = new DataView(r.b.buffer, r.b.byteOffset, r.b.byteLength);
  const pre = dv.getUint32(r.pos, true);
  if (pre !== 0x0000746c) return null;
  const size = dv.getUint32(r.pos + 4, true);
  const data = r.b.subarray(r.pos + 8, r.pos + 8 + size);
  r.pos += 8 + size;
  const mime = data[0] === 0x42 && data[1] === 0x4d ? 'image/bmp' : data[0] === 0xff && data[1] === 0xd8 ? 'image/jpeg'
    : data[0] === 0x47 && data[1] === 0x49 ? 'image/gif' : data[0] === 0x89 && data[1] === 0x50 ? 'image/png' : null;
  if (!mime) return null;
  let bin = '';
  for (let i = 0; i < data.length; i += 0x8000) bin += String.fromCharCode(...data.subarray(i, i + 0x8000));
  return `data:${mime};base64,${btoa(bin)}`;
}

function readGuidAndPicture(r: PropReader): string | null {
  const g = guidAt(r.b, r.pos);
  r.pos += 16;
  if (g !== GUID_STDPICTURE) return null;
  return readStdPicture(r);
}

function readGuidAndFont(r: { b: Uint8Array; pos: number }): FontDesign | null {
  const g = guidAt(r.b, r.pos);
  r.pos += 16;
  if (g === GUID_STDFONT) return readStdFont(r);
  if (g === GUID_TEXTPROPS) { const f = readTextProps(r.b, r.pos); r.pos = f.end; return f.font; }
  return null;
}

function readStdFont(r: { b: Uint8Array; pos: number }): FontDesign {
  const b = r.b, p = r.pos;
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  // Version(1) Charset(2) Flags(1) Weight(2) Height(4) FaceLen(1) Face; some writers omit one byte
  const tryLayout = (charsetLen: number) => {
    let o = p + 1 + charsetLen;
    const flags = b[o++];
    const weight = dv.getUint16(o, true); o += 2;
    const height = dv.getUint32(o, true); o += 4;
    const len = b[o++];
    const face = b.subarray(o, o + len);
    const ok = weight >= 100 && weight <= 1000 && height > 0 && height < 20000000 && len > 0 && Array.from(face).every((c) => c >= 0x20);
    return { ok, flags, weight, height, face: decodeAnsi(face), end: o + len };
  };
  let l = tryLayout(2);
  if (!l.ok) { const l1 = tryLayout(0); if (l1.ok) l = l1; }
  r.pos = l.end;
  return {
    name: l.face || 'Tahoma', size: Math.round(l.height / 100) / 100,
    bold: l.weight >= 600 || !!(l.flags & 1), italic: !!(l.flags & 2), underline: !!(l.flags & 4), strike: !!(l.flags & 8),
  };
}

function readTextProps(b: Uint8Array, off: number): { font: FontDesign; align: number; end: number } {
  const r = new PropReader(b, off);
  let name = 'Tahoma';
  r.str((s) => (name = s));
  const effects = r.u32(0)!;
  const height = r.i32(165)!; // twips
  r.skipBit(); // unused
  r.u8(); // charset
  r.u8(); // pitch and family
  const align = r.u8(1)!;
  const weight = r.u16(400)!;
  const end = r.finish();
  return {
    font: { name, size: Math.round((height / 20) * 100) / 100, bold: !!(effects & 1) || weight >= 600, italic: !!(effects & 2), underline: !!(effects & 4), strike: !!(effects & 8) },
    align, end,
  };
}

function blank(name: string, type: string): ControlDesign {
  return {
    name, type, id: 0, left: 0, top: 0, width: 72, height: 18, tabIndex: 0, tabStop: true, visible: true, isDefault: false, isCancel: false,
    enabled: true, locked: false, caption: '', value: '', tag: '', tip: '', groupName: '', fore: null, back: null, backStyle: 1,
    borderStyle: 0, borderColor: null, specialEffect: 0, font: null, align: 1, multiLine: false, wordWrap: false, autoSize: false,
    passwordChar: '', maxLength: 0, style: 0, listStyle: 0, multiSelect: 0, columnCount: 1, listRows: 8,
    min: 0, max: 32767, position: 0, smallChange: 1, largeChange: 1, orientation: -1, picture: null, children: [],
  };
}

const TYPE_BY_CLSID: Record<number, string> = {
  7: 'Page', 12: 'Image', 14: 'Frame', 15: 'TextBox', 16: 'SpinButton', 17: 'CommandButton', 18: 'TabStrip', 21: 'Label',
  23: 'TextBox', 24: 'ListBox', 25: 'ComboBox', 26: 'CheckBox', 27: 'OptionButton', 28: 'ToggleButton', 47: 'ScrollBar', 57: 'MultiPage',
};
const MORPH_TYPES: Record<number, string> = { 1: 'TextBox', 2: 'ListBox', 3: 'ComboBox', 4: 'CheckBox', 5: 'OptionButton', 6: 'ToggleButton', 7: 'ComboBox' };

interface Site { name: string; tag: string; id: number; flags: number; streamLen: number; tabIndex: number; clsid: number; left: number; top: number; tip: string; controlSource: string; rowSource: string }

/** The form (container) control at the start of an "f" stream; returns its properties and sites. */
function readContainer(f: Uint8Array): { caption: string; width: number; height: number; fore: string | null; back: string | null; font: FontDesign | null; picture: string | null; sites: Site[]; flags: number } {
  const r = new PropReader(f, 0);
  r.skipBit();
  const back = r.u32();
  const fore = r.u32();
  r.u32(); // next available ID
  r.skipBit(); r.skipBit();
  const flags = r.u32(0x00000004)!;
  r.u8(); // border style
  r.u8(); // mouse pointer
  r.u8(); // scroll bars
  let w = 4000, h = 3000;
  r.pair((a, b) => { w = a; h = b; });
  r.pair(() => {}); // logical size
  r.pair(() => {}); // scroll position
  r.u32(); // group count
  r.skipBit();
  r.picture(); // mouse icon
  r.u8(); // cycle
  r.u8(); // special effect
  r.u32(); // border colour
  let caption = '';
  r.str((s) => (caption = s));
  r.fontProp();
  r.picture();
  r.i32(); // zoom
  r.u8(); // picture alignment
  r.bool(); // tiling
  r.u8(); // picture size mode
  r.u32(); // shape cookie
  r.u32(); // draw buffer
  let pos = r.finish();
  const picture = r.pictures.find((p) => p) ?? null;
  const dv = new DataView(f.buffer, f.byteOffset, f.byteLength);
  // class table (for exotic controls)
  if (!(flags & 0x8000)) {
    const n = dv.getUint16(pos, true); pos += 2;
    for (let i = 0; i < n; i++) { const cr = new PropReader(f, pos); pos = cr.end; }
  }
  const sites: Site[] = [];
  if (pos + 8 > f.length) return { caption, width: hm(w), height: hm(h), fore: oleColor(fore), back: oleColor(back), font: r.font, picture, sites, flags };
  const anchor = pos;
  const count = dv.getUint32(pos, true);
  const bytes = dv.getUint32(pos + 4, true);
  pos += 8;
  const siteEnd = pos + bytes;
  let seen = 0;
  while (seen < count && pos < siteEnd) {
    pos++; // depth
    const tc = f[pos++];
    if (tc & 0x80) { pos++; seen += tc & 0x7f; } else seen++;
  }
  const rel = (pos - anchor) % 4;
  if (rel) pos += 4 - rel;
  for (let i = 0; i < count && pos < siteEnd; i++) {
    const s = new PropReader(f, pos);
    const site: Site = { name: '', tag: '', id: -1, flags: 0x33, streamLen: 0, tabIndex: -1, clsid: 0x7fff, left: 0, top: 0, tip: '', controlSource: '', rowSource: '' };
    s.str((v) => (site.name = v));
    s.str((v) => (site.tag = v));
    site.id = s.i32(-1)!;
    s.i32(); // help context
    site.flags = s.u32(0x33)!;
    site.streamLen = s.u32(0)!;
    site.tabIndex = s.i16(-1)!;
    site.clsid = s.u16(0x7fff)!;
    s.pair((l, t) => { site.left = l; site.top = t; });
    s.u16(); // group id
    s.skipBit();
    s.str((v) => (site.tip = v));
    s.str(() => {}); // licence key
    s.str((v) => (site.controlSource = v));
    s.str((v) => (site.rowSource = v));
    pos = s.finish();
    sites.push(site);
  }
  return { caption, width: hm(w), height: hm(h), fore: oleColor(fore), back: oleColor(back), font: r.font, picture, sites, flags };
}

/** Model of a simple control from the "o" stream. */
function readSimple(d: ControlDesign, clsid: number, o: Uint8Array, off: number) {
  if (off + 4 > o.length) return;
  const setSize = (w: number, h: number) => { d.width = hm(w); d.height = hm(h); };
  const applyFlags = (fl: number) => {
    d.enabled = !!(fl & 0x2); d.locked = !!(fl & 0x4); d.backStyle = fl & 0x8 ? 1 : 0;
    d.wordWrap = !!(fl & 0x00800000); d.autoSize = !!(fl & 0x10000000); d.multiLine = !!(fl & 0x80000000);
  };
  const textProps = (pos: number) => { if (pos + 4 <= o.length && o[pos] === 0 && o[pos + 1] === 2) { const t = readTextProps(o, pos); d.font = t.font; d.align = t.align; } };
  switch (clsid) {
    case 17: { // CommandButton
      const r = new PropReader(o, off);
      d.fore = oleColor(r.u32(0x80000012)); d.back = oleColor(r.u32(0x8000000f));
      applyFlags(r.u32(0x0000001b)!);
      r.str((s) => (d.caption = s));
      r.u32(); r.pair(setSize); r.u8(); r.picture(); r.u16(); r.bool(); r.picture();
      const end = r.finish();
      d.picture = r.pictures.find((p) => p) ?? null;
      textProps(end);
      d.align = 3;
      break;
    }
    case 21: { // Label
      const r = new PropReader(o, off);
      d.fore = oleColor(r.u32(0x80000012)); d.back = oleColor(r.u32(0x8000000f));
      applyFlags(r.u32(0x0080001b)!);
      r.str((s) => (d.caption = s));
      r.u32(); r.pair(setSize); r.u8();
      d.borderColor = oleColor(r.u32(0x80000006)); d.borderStyle = r.u16(0)!; d.specialEffect = r.u16(0)!;
      r.picture(); r.u16(); r.picture();
      const end = r.finish();
      d.picture = r.pictures.find((p) => p) ?? null;
      textProps(end);
      break;
    }
    case 15: case 23: case 24: case 25: case 26: case 27: case 28: { // MorphData
      const r = new PropReader(o, off, true);
      applyFlags(r.u32(0x2c80081b)!);
      d.back = oleColor(r.u32(0x80000005)); d.fore = oleColor(r.u32(0x80000008));
      d.maxLength = r.i32(0)!;
      d.borderStyle = r.u8(0)!;
      r.u8(); // scroll bars
      const display = r.u8(clsid === 24 ? 2 : clsid === 25 ? 3 : clsid === 26 ? 4 : clsid === 27 ? 5 : clsid === 28 ? 6 : 1)!;
      r.u8(); // mouse pointer
      r.pair(setSize);
      const pw = r.u16(0)!; d.passwordChar = pw ? String.fromCharCode(pw) : '';
      r.u32(); r.u16(); r.i16();
      d.columnCount = r.i16(1)!;
      d.listRows = r.u16(8)!;
      r.u16(); r.u8(); // column info count, match entry
      d.listStyle = r.u8(0)!;
      r.u8(); // show drop button when
      r.skipBit();
      r.u8(); // drop button style
      d.multiSelect = r.u8(0)!;
      r.str((s) => (d.value = s));
      r.str((s) => (d.caption = s));
      r.u32(); // picture position
      d.borderColor = oleColor(r.u32(0x80000006));
      d.specialEffect = r.u32(2)!;
      r.picture(); r.picture(); r.u16(); r.skipBit(); r.bool();
      r.str((s) => (d.groupName = s));
      const end = r.finish();
      d.picture = r.pictures[1] ?? null;
      textProps(end);
      d.type = MORPH_TYPES[display] || TYPE_BY_CLSID[clsid] || 'TextBox';
      if (display === 7) d.style = 2;
      if (d.type === 'CheckBox' || d.type === 'OptionButton' || d.type === 'ToggleButton') d.multiLine = false;
      break;
    }
    case 47: case 16: { // ScrollBar / SpinButton
      const r = new PropReader(o, off);
      d.fore = oleColor(r.u32(0x80000012)); d.back = oleColor(r.u32(0x8000000f));
      applyFlags(r.u32(0x0000001b)!);
      r.pair(setSize);
      if (clsid === 47) r.u8(); else r.skipBit();
      d.min = r.i32(0)!; d.max = r.i32(clsid === 47 ? 32767 : 100)!; d.position = r.i32(0)!;
      if (clsid === 47) r.skipBit();
      r.u32(); r.u32();
      d.smallChange = r.i32(1)!;
      if (clsid === 47) d.largeChange = r.i32(1)!;
      d.orientation = r.u32(0xffffffff)! | 0;
      r.finish();
      d.value = String(d.position);
      break;
    }
    case 12: { // Image
      const r = new PropReader(o, off);
      r.skipBit(); r.skipBit(); d.autoSize = r.bool();
      d.borderColor = oleColor(r.u32(0x80000006)); d.back = oleColor(r.u32(0x8000000f));
      d.borderStyle = r.u8(1)!; r.u8(); r.u8(); d.specialEffect = r.u8(0)!;
      r.pair(setSize); r.picture(); r.u8(); r.bool(); r.u32(); r.picture();
      r.finish();
      d.picture = r.pictures[0] ?? null;
      break;
    }
    case 18: { // TabStrip: size and tab captions
      const r = new PropReader(o, off);
      d.selected = r.i32(-1)!;
      d.back = oleColor(r.u32(0x8000000f)); d.fore = oleColor(r.u32(0x80000012));
      r.skipBit();
      r.pair(setSize);
      break;
    }
  }
}

function readStorage(cfb: CFB.CFB$Container, base: string, sites: Site[], depthLimit = 4): ControlDesign[] {
  const stream = (n: string) => {
    const e = CFB.find(cfb, base + '/' + n);
    return e && e.content ? Uint8Array.from(e.content as any) : null;
  };
  const o = stream('o') || new Uint8Array(0);
  let off = 0;
  const out: ControlDesign[] = [];
  for (const s of sites) {
    const clsid = s.clsid & 0x8000 ? -1 : s.clsid;
    const d = blank(s.name, TYPE_BY_CLSID[clsid] || 'Unknown');
    d.id = s.id; d.tag = s.tag; d.tip = s.tip; d.controlSource = s.controlSource; d.rowSource = s.rowSource;
    d.left = hm(s.left); d.top = hm(s.top);
    d.tabIndex = s.tabIndex; d.tabStop = !!(s.flags & 1); d.visible = !!(s.flags & 2);
    d.isDefault = !!(s.flags & 4); d.isCancel = !!(s.flags & 8);
    const streamed = !!(s.flags & 0x10);
    if (streamed) {
      try { readSimple(d, clsid, o, off); } catch { /* keep defaults */ }
      off += s.streamLen;
    } else if (depthLimit > 0) {
      // container control in its own storage
      const sub = base + '/i' + (s.id < 10 ? '0' : '') + s.id;
      const f = CFB.find(cfb, sub + '/f');
      if (f && f.content) {
        try {
          const c = readContainer(Uint8Array.from(f.content as any));
          d.caption = c.caption; d.width = c.width; d.height = c.height; d.fore = c.fore; d.back = c.back; d.font = c.font; d.picture = c.picture;
          d.children = readStorage(cfb, sub, c.sites, depthLimit - 1);
          if (d.type === 'MultiPage') {
            const x = CFB.find(cfb, sub + '/x');
            d.selected = 0;
            if (x && x.content) d.selected = readMultiPageSelected(Uint8Array.from(x.content as any));
            // pages are the Page children; their captions come from the page models
            d.children.forEach((p, i) => { if (!p.caption) p.caption = 'Page' + (i + 1); p.type = 'Page'; p.left = 0; p.top = 0; });
          }
        } catch { /* unreadable container */ }
      }
    }
    out.push(d);
  }
  return out;
}

function readMultiPageSelected(x: Uint8Array): number {
  try {
    const r = new PropReader(x, 0);
    r.skipBit();
    r.u32(); // page count? (MultiPagePropMask: unused, fPageCount, fID, ...)
    return 0;
  } catch { return 0; }
}

function parseVbFrame(text: string): { caption?: string; width?: number; height?: number; startUp?: number } {
  const out: any = {};
  const get = (k: string) => new RegExp(`^\\s*${k}\\s*=\\s*(.+?)\\s*$`, 'mi').exec(text)?.[1];
  const cap = get('Caption');
  if (cap) out.caption = cap.replace(/^"(.*)"$/, '$1').replace(/""/g, '"');
  const w = get('ClientWidth'), h = get('ClientHeight'), su = get('StartUpPosition');
  if (w) out.width = parseFloat(w) / 20;
  if (h) out.height = parseFloat(h) / 20;
  if (su) out.startUp = parseInt(su, 10);
  return out;
}

/** All UserForm designs of a vbaProject.bin (key: lower-case module name). */
export function readFormDesigns(vbaRaw: Uint8Array | null | undefined, formNames: string[]): Map<string, FormDesign> {
  const out = new Map<string, FormDesign>();
  if (!vbaRaw || !formNames.length) return out;
  let cfb: CFB.CFB$Container;
  try { cfb = CFB.read(vbaRaw, { type: 'array' } as any); } catch { return out; }
  const root = cfb.FullPaths[0];
  for (const name of formNames) {
    // the designer storage normally has the module's name (the PROJECT stream maps it otherwise)
    const base = root + name;
    const f = CFB.find(cfb, base + '/f');
    if (!f || !f.content) continue;
    try {
      const c = readContainer(Uint8Array.from(f.content as any));
      const vbf = CFB.find(cfb, base + '/\u0003VBFrame');
      const meta = vbf && vbf.content ? parseVbFrame(decodeAnsi(Uint8Array.from(vbf.content as any))) : {};
      out.set(name.toLowerCase(), {
        name, caption: meta.caption ?? c.caption ?? name,
        width: meta.width ?? c.width, height: meta.height ?? c.height,
        fore: c.fore, back: c.back, font: c.font, startUpPosition: meta.startUp ?? 1,
        controls: readStorage(cfb, base, c.sites),
      });
    } catch { /* skip unreadable form */ }
  }
  return out;
}
