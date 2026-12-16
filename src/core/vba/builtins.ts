/**
 * The VBA standard library (VBA.Strings, VBA.Conversion, VBA.DateTime, VBA.Math,
 * VBA.Information, VBA.Interaction, VBA.FileSystem) and the VBA constants.
 */
import type { VbaInterpreter, Frame } from './interpreter';
import type { Arg } from './ast';
import { Args } from './com';
import {
  EMPTY, NULL, MISSING, VbArray, VbDate, VbErrorValue, VbRecord, VbRuntimeError, toNumber, toStr, toBool, toDate, deobj,
  isObjectValue, isNumericValue, typeName, varType, bankersRound, dateFromParts, dateParts, nowDate, jsDateToVb,
  parseDateString, compareValues, errorMessage, coerce, LOCALE, numberToString,
} from './values';
import { vbFormat, formatNumberFn, formatCurrency, formatPercent, formatDateTime } from './format';

export interface Builtin {
  params?: string[];
  fn?: (a: Args, f: Frame) => any;
  raw?: (args: Arg[], f: Frame) => any;
}

export const VBA_CONSTANTS: Record<string, any> = {
  vbcrlf: '\r\n', vbcr: '\r', vblf: '\n', vbnewline: '\r\n', vbnullstring: '', vbnullchar: '\0', vbtab: '\t', vbback: '\b',
  vbformfeed: '\f', vbverticaltab: '\v', vbobjecterror: -2147221504,
  vbokonly: 0, vbokcancel: 1, vbabortretryignore: 2, vbyesnocancel: 3, vbyesno: 4, vbretrycancel: 5, vbcritical: 16,
  vbquestion: 32, vbexclamation: 48, vbinformation: 64, vbdefaultbutton1: 0, vbdefaultbutton2: 256, vbdefaultbutton3: 512,
  vbdefaultbutton4: 768, vbapplicationmodal: 0, vbsystemmodal: 4096, vbmsgboxhelpbutton: 16384, vbmsgboxsetforeground: 65536,
  vbmsgboxright: 524288, vbmsgboxrtlreading: 1048576,
  vbok: 1, vbcancel: 2, vbabort: 3, vbretry: 4, vbignore: 5, vbyes: 6, vbno: 7,
  vbempty: 0, vbnull: 1, vbinteger: 2, vblong: 3, vbsingle: 4, vbdouble: 5, vbcurrency: 6, vbdate: 7, vbstring: 8,
  vbobject: 9, vberror: 10, vbboolean: 11, vbvariant: 12, vbdataobject: 13, vbdecimal: 14, vbbyte: 17, vblonglong: 20,
  vbuserdefinedtype: 36, vbarray: 8192,
  vbbinarycompare: 0, vbtextcompare: 1, vbdatabasecompare: 2,
  vbuppercase: 1, vblowercase: 2, vbpropercase: 3, vbwide: 4, vbnarrow: 8, vbkatakana: 16, vbhiragana: 32, vbunicode: 64, vbfromunicode: 128,
  vbusesystemdayofweek: 0, vbsunday: 1, vbmonday: 2, vbtuesday: 3, vbwednesday: 4, vbthursday: 5, vbfriday: 6, vbsaturday: 7,
  vbusesystem: 0, vbfirstjan1: 1, vbfirstfourdays: 2, vbfirstfullweek: 3,
  vbgeneraldate: 0, vblongdate: 1, vbshortdate: 2, vblongtime: 3, vbshorttime: 4,
  vbtrue: -1, vbfalse: 0, vbusedefault: -2,
  vbblack: 0, vbred: 255, vbgreen: 65280, vbyellow: 65535, vbblue: 16711680, vbmagenta: 16711935, vbcyan: 16776960, vbwhite: 16777215,
  vbmethod: 1, vbget: 2, vblet: 4, vbset: 8,
  vbnormal: 0, vbreadonly: 1, vbhidden: 2, vbsystem: 4, vbvolume: 8, vbdirectory: 16, vbarchive: 32, vbalias: 64,
  vbhide: 0, vbnormalfocus: 1, vbminimizedfocus: 2, vbmaximizedfocus: 3, vbnormalnofocus: 4, vbminimizednofocus: 6,
  vbkeyreturn: 13, vbkeyescape: 27, vbkeyspace: 32, vbkeytab: 9, vbkeyback: 8, vbkeydelete: 46,
};

// ----------------------------------------------------------------- code pages
const cpCache = new Map<string, { dec: string[]; enc: Map<string, number> }>();
function codepage(interp: VbaInterpreter) {
  const name = interp.locale.tag.toLowerCase().startsWith('tr') ? 'windows-1254' : 'windows-1252';
  let cp = cpCache.get(name);
  if (!cp) {
    const bytes = new Uint8Array(256);
    for (let i = 0; i < 256; i++) bytes[i] = i;
    let text: string;
    try { text = new TextDecoder(name).decode(bytes); } catch { text = String.fromCharCode(...bytes); }
    const dec = [...text];
    const enc = new Map<string, number>();
    dec.forEach((c, i) => { if (!enc.has(c)) enc.set(c, i); });
    cp = { dec, enc };
    cpCache.set(name, cp);
  }
  return cp;
}

// ----------------------------------------------------------------- helpers
const isNull = (v: any) => deobj(v) === NULL;
function num(a: Args, i: number, def?: number): number {
  const v = a.get(i);
  if (v === MISSING) { if (def === undefined) throw new VbRuntimeError(449); return def; }
  return toNumber(v);
}
function str(a: Args, i: number, def?: string): string {
  const v = a.get(i);
  if (v === MISSING) { if (def === undefined) throw new VbRuntimeError(449); return def; }
  return toStr(v);
}
function int(a: Args, i: number, def?: number): number { return bankersRound(num(a, i, def)); }
function compareMode(a: Args, i: number, f: Frame | null): boolean {
  const v = a.get(i);
  if (v === MISSING) return !!f?.module?.options?.compareText;
  return toNumber(v) === 1;
}
function req(v: any) { if (v === MISSING) throw new VbRuntimeError(449); return v; }

function indexOf(hay: string, needle: string, from: number, text: boolean): number {
  if (!text) return hay.indexOf(needle, from);
  const tag = LOCALE.tag;
  return hay.toLocaleLowerCase(tag).indexOf(needle.toLocaleLowerCase(tag), from);
}
function lastIndexOf(hay: string, needle: string, from: number, text: boolean): number {
  if (!text) return hay.lastIndexOf(needle, from);
  const tag = LOCALE.tag;
  return hay.toLocaleLowerCase(tag).lastIndexOf(needle.toLocaleLowerCase(tag), from);
}

export function vbVal(s: string): number {
  let t = s.replace(/[ \t\r\n]/g, '');
  let m = /^&H([0-9A-F]+)/i.exec(t);
  if (m) { let v = parseInt(m[1], 16); if (m[1].length <= 4 && v > 0x7fff) v -= 0x10000; else if (v > 0x7fffffff) v -= 0x100000000; return v; }
  m = /^&O([0-7]+)/i.exec(t);
  if (m) return parseInt(m[1], 8);
  m = /^[+-]?(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?/.exec(t);
  if (!m) return 0;
  return parseFloat(m[0].replace(/[dD]/, 'e'));
}

function hexOf(v: any, radix: number): string {
  v = deobj(v);
  if (v === NULL) return NULL as any;
  if (v === EMPTY) return '0';
  let n = bankersRound(toNumber(v));
  if (n < 0) {
    if (n >= -32768 && typeName(v) === 'Integer') n += 0x10000;
    else n += 0x100000000;
  }
  return n.toString(radix).toUpperCase();
}

function toVbArray(items: any[], lb = 0, elemType = 'variant'): VbArray {
  const a = VbArray.fromList(items, lb);
  a.elemType = elemType;
  return a;
}

// ----------------------------------------------------------------- dates
function addMonths(d: VbDate, months: number): VbDate {
  const p = dateParts(d);
  let y = p.year, m = p.month - 1 + months;
  y += Math.floor(m / 12); m = ((m % 12) + 12) % 12;
  const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  const nd = dateFromParts(y, m + 1, Math.min(p.day, last), p.hour, p.minute, p.second);
  return nd;
}

function dateAdd(interval: string, n: number, d: VbDate): VbDate {
  n = Math.trunc(n);
  switch (interval.toLowerCase()) {
    case 'yyyy': return addMonths(d, n * 12);
    case 'q': return addMonths(d, n * 3);
    case 'm': return addMonths(d, n);
    case 'y': case 'd': case 'w': return new VbDate(d.v + n);
    case 'ww': return new VbDate(d.v + n * 7);
    case 'h': return addSeconds(d, n * 3600);
    case 'n': return addSeconds(d, n * 60);
    case 's': return addSeconds(d, n);
  }
  throw new VbRuntimeError(5);
}
function addSeconds(d: VbDate, secs: number): VbDate {
  const p = dateParts(d);
  const base = Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second) + secs * 1000;
  const x = new Date(base);
  return dateFromParts(x.getUTCFullYear(), x.getUTCMonth() + 1, x.getUTCDate(), x.getUTCHours(), x.getUTCMinutes(), x.getUTCSeconds());
}
function absMs(d: VbDate): number {
  const p = dateParts(d);
  return Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second);
}
function dateDiff(interval: string, d1: VbDate, d2: VbDate, firstDay: number): number {
  const p1 = dateParts(d1), p2 = dateParts(d2);
  const day1 = Math.floor(Date.UTC(p1.year, p1.month - 1, p1.day) / 86400000);
  const day2 = Math.floor(Date.UTC(p2.year, p2.month - 1, p2.day) / 86400000);
  switch (interval.toLowerCase()) {
    case 'yyyy': return p2.year - p1.year;
    case 'q': return (p2.year * 4 + Math.floor((p2.month - 1) / 3)) - (p1.year * 4 + Math.floor((p1.month - 1) / 3));
    case 'm': return (p2.year * 12 + p2.month) - (p1.year * 12 + p1.month);
    case 'y': case 'd': return day2 - day1;
    case 'w': return Math.trunc((day2 - day1) / 7);
    case 'ww': {
      // number of firstDay-of-week boundaries crossed
      const fd = (firstDay || 1) - 1; // 0 = Sunday
      const weekStart = (day: number) => { const wd = ((day + 4) % 7 + 7) % 7; return day - ((wd - fd + 7) % 7); }; // 1970-01-01 was Thursday
      return Math.round((weekStart(day2) - weekStart(day1)) / 7);
    }
    case 'h': return Math.floor(absMs(d2) / 3600000) - Math.floor(absMs(d1) / 3600000);
    case 'n': return Math.floor(absMs(d2) / 60000) - Math.floor(absMs(d1) / 60000);
    case 's': return Math.round((absMs(d2) - absMs(d1)) / 1000);
  }
  throw new VbRuntimeError(5);
}
function weekday(d: VbDate, firstDay: number): number {
  const wd = dateParts(d).weekday; // 0 = Sunday
  const fd = (firstDay || 1) - 1;
  return ((wd - fd + 7) % 7) + 1;
}
function weekOfYear(d: VbDate, firstDay: number, firstWeek: number): number {
  const p = dateParts(d);
  const fd = (firstDay || 1) - 1;
  const jan1 = new Date(Date.UTC(p.year, 0, 1));
  const doy = Math.round((Date.UTC(p.year, p.month - 1, p.day) - jan1.getTime()) / 86400000);
  const jan1wd = (jan1.getUTCDay() - fd + 7) % 7; // 0 = first day of week
  let week = Math.floor((doy + jan1wd) / 7) + 1;
  if (firstWeek === 2 && jan1wd > 3) week--; // first week with four days
  if (firstWeek === 3 && jan1wd > 0) week--; // first full week
  if (week < 1) week = weekOfYear(dateFromParts(p.year - 1, 12, 31), firstDay, firstWeek);
  return week;
}

function dateSerial(y: number, m: number, d: number): VbDate {
  y = Math.trunc(y); m = Math.trunc(m); d = Math.trunc(d);
  if (y >= 0 && y < 30) y += 2000; else if (y >= 30 && y < 100) y += 1900;
  const t = Date.UTC(2000, 0, 1);
  const x = new Date(t);
  x.setUTCFullYear(y, m - 1, d);
  const days = Math.round((x.getTime() - Date.UTC(1899, 11, 30)) / 86400000);
  return new VbDate(days);
}

// ----------------------------------------------------------------- Rnd (VBA's 24-bit LCG)
function rndNext(interp: VbaInterpreter): number {
  let s = interp.state.rnd ?? 0x50000;
  s = (Math.imul(s, 0x43fd43fd) + 0xc39ec3) & 0xffffff;
  interp.state.rnd = s;
  return s / 16777216;
}
export function vbRandomize(interp: VbaInterpreter, seed?: number) {
  const n = seed === undefined ? secondsSinceMidnight() : seed;
  const buf = new DataView(new ArrayBuffer(8));
  buf.setFloat64(0, n, true);
  let hi = buf.getUint32(4, true);
  hi = ((hi & 0xffff) ^ (hi >>> 16)) << 8;
  const s = interp.state.rnd ?? 0x50000;
  interp.state.rnd = ((s & 0xff) | hi) & 0xffffff;
}
function secondsSinceMidnight(): number {
  const n = new Date();
  return n.getHours() * 3600 + n.getMinutes() * 60 + n.getSeconds() + n.getMilliseconds() / 1000;
}

// ----------------------------------------------------------------- Dir()
function globToRegex(pat: string): RegExp {
  let re = '';
  for (const c of pat) {
    if (c === '*') re += '.*';
    else if (c === '?') re += '.';
    else re += c.replace(/[.+^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp('^' + re + '$', 'i');
}
export function splitPath(p: string): { dir: string; name: string } {
  const i = Math.max(p.lastIndexOf('/'), p.lastIndexOf('\\'), p.lastIndexOf(':'));
  return i < 0 ? { dir: '', name: p } : { dir: p.slice(0, i + 1), name: p.slice(i + 1) };
}

/** Normalise a path coming from a macro: Windows separators → POSIX, old Mac colon paths → POSIX. */
export function normPath(p: string): string {
  if (/^[A-Za-z]:\\/.test(p)) return p.replace(/\\/g, '/'); // keep drive letter; the host may map it
  if (!p.includes('/') && p.includes(':') && !/^[A-Za-z]:/.test(p)) {
    // HFS path "Macintosh HD:Users:me:file.docx"
    const parts = p.split(':');
    return '/' + parts.slice(1).join('/');
  }
  return p.replace(/\\/g, '/');
}

// ----------------------------------------------------------------- the table
export function createBuiltins(interp: VbaInterpreter): Map<string, Builtin> {
  const B = new Map<string, Builtin>();
  const def = (names: string, params: string[], fn: (a: Args, f: Frame) => any) => {
    for (const n of names.split(',')) B.set(n.trim().toLowerCase(), { params, fn });
  };
  for (const [k, v] of Object.entries(VBA_CONSTANTS)) B.set(k, { fn: () => v });

  // ---------------- strings
  def('Len', ['Expression'], (a) => {
    const v = deobj(a.get(0));
    if (v === NULL) return NULL;
    if (v instanceof VbRecord) return v.fields.size * 4;
    return toStr(v).length;
  });
  def('LenB', ['Expression'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : toStr(v).length * 2; });
  def('Left,LeftB', ['String', 'Length'], (a) => {
    const v = deobj(a.get(0)); if (v === NULL) return NULL;
    const n = int(a, 1); if (n < 0) throw new VbRuntimeError(5);
    return toStr(v).slice(0, n);
  });
  def('Right,RightB', ['String', 'Length'], (a) => {
    const v = deobj(a.get(0)); if (v === NULL) return NULL;
    const n = int(a, 1); if (n < 0) throw new VbRuntimeError(5);
    const s = toStr(v);
    return n >= s.length ? s : s.slice(s.length - n);
  });
  def('Mid,MidB', ['String', 'Start', 'Length'], (a) => {
    const v = deobj(a.get(0)); if (v === NULL) return NULL;
    const st = int(a, 1); if (st < 1) throw new VbRuntimeError(5);
    const s = toStr(v);
    if (!a.has(2)) return s.slice(st - 1);
    const n = int(a, 2); if (n < 0) throw new VbRuntimeError(5);
    return s.substr(st - 1, n);
  });
  def('InStr,InStrB', ['Start', 'String1', 'String2', 'Compare'], (a, f) => {
    let start = 1, s1: any, s2: any, cmpIdx = 3;
    const p = a.pos;
    const named = a.named;
    if (named && (named.has('string1') || named.has('string2'))) {
      start = a.has(0) ? int(a, 0) : 1; s1 = a.get(1); s2 = a.get(2);
    } else if (p.length >= 3 || (p.length === 2 && false)) {
      start = int(a, 0); s1 = p[1]; s2 = p[2];
    } else { s1 = p[0]; s2 = p[1]; cmpIdx = 99; }
    if (start < 1) throw new VbRuntimeError(5);
    s1 = deobj(s1); s2 = deobj(s2);
    if (s1 === NULL || s2 === NULL) return NULL;
    const hay = toStr(s1), needle = toStr(s2);
    const text = cmpIdx === 3 ? compareMode(a, 3, f) : !!f?.module?.options?.compareText;
    if (start > hay.length) return needle === '' && start === hay.length + 1 ? 0 : 0;
    if (needle === '') return start;
    return indexOf(hay, needle, start - 1, text) + 1;
  });
  def('InStrRev', ['StringCheck', 'StringMatch', 'Start', 'Compare'], (a, f) => {
    const hay = str(a, 0), needle = str(a, 1);
    let start = a.has(2) ? int(a, 2) : -1;
    if (start === 0 || start < -1) throw new VbRuntimeError(5);
    if (start === -1) start = hay.length;
    if (start > hay.length) return 0;
    if (needle === '') return start;
    const from = start - needle.length;
    if (from < 0) return 0;
    return lastIndexOf(hay, needle, from, compareMode(a, 3, f)) + 1;
  });
  def('Replace', ['Expression', 'Find', 'Replace', 'Start', 'Count', 'Compare'], (a, f) => {
    const v = deobj(a.get(0)); if (v === NULL) throw new VbRuntimeError(94);
    const s = toStr(v), find = str(a, 1), rep = str(a, 2);
    const start = a.has(3) ? int(a, 3) : 1;
    let count = a.has(4) ? int(a, 4) : -1;
    if (start < 1 || count < -1) throw new VbRuntimeError(5);
    const text = compareMode(a, 5, f);
    let src = s.slice(start - 1);
    if (!find || count === 0) return src;
    let out = '', i = 0;
    for (;;) {
      if (count === 0) break;
      const j = indexOf(src, find, i, text);
      if (j < 0) break;
      out += src.slice(i, j) + rep;
      i = j + find.length;
      if (count > 0) count--;
    }
    return out + src.slice(i);
  });
  def('Trim', ['String'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : toStr(v).replace(/^ +| +$/g, ''); });
  def('LTrim', ['String'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : toStr(v).replace(/^ +/, ''); });
  def('RTrim', ['String'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : toStr(v).replace(/ +$/, ''); });
  def('UCase', ['String'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : toStr(v).toLocaleUpperCase(interp.locale.tag); });
  def('LCase', ['String'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : toStr(v).toLocaleLowerCase(interp.locale.tag); });
  def('StrConv', ['String', 'Conversion', 'LocaleID'], (a) => {
    const v = deobj(a.get(0));
    const conv = int(a, 1);
    if (v instanceof VbArray && conv & 64) return v.data.map((b) => String.fromCharCode(toNumber(b))).join('');
    let s = toStr(v);
    const tag = interp.locale.tag;
    if ((conv & 3) === 1) s = s.toLocaleUpperCase(tag);
    else if ((conv & 3) === 2) s = s.toLocaleLowerCase(tag);
    else if ((conv & 3) === 3) s = s.toLocaleLowerCase(tag).replace(/(^|[\s\0])(\S)/gu, (_m, p, c) => p + c.toLocaleUpperCase(tag));
    if (conv & 128) { const enc = codepage(interp).enc; return toVbArray([...s].map((c) => enc.get(c) ?? 63), 0, 'byte'); }
    return s;
  });
  def('Space', ['Number'], (a) => { const n = int(a, 0); if (n < 0) throw new VbRuntimeError(5); return ' '.repeat(n); });
  def('String', ['Number', 'Character'], (a) => {
    const n = int(a, 0); if (n < 0) throw new VbRuntimeError(5);
    const c = deobj(a.get(1));
    if (c === NULL) return NULL;
    const ch = typeof c === 'number' ? String.fromCharCode(c % 256) : toStr(c)[0];
    if (ch === undefined) throw new VbRuntimeError(5);
    return ch.repeat(n);
  });
  def('StrReverse', ['Expression'], (a) => [...str(a, 0)].reverse().join(''));
  def('StrComp', ['String1', 'String2', 'Compare'], (a, f) => {
    const x = deobj(a.get(0)), y = deobj(a.get(1));
    if (x === NULL || y === NULL) return NULL;
    return compareValues(toStr(x), toStr(y), compareMode(a, 2, f));
  });
  def('Asc,AscB', ['String'], (a) => {
    const s = str(a, 0); if (!s) throw new VbRuntimeError(5);
    const c = s[0];
    const code = codepage(interp).enc.get(c);
    if (code !== undefined) return code;
    return 63; // '?' for characters outside the ANSI code page
  });
  def('AscW', ['String'], (a) => {
    const s = str(a, 0); if (!s) throw new VbRuntimeError(5);
    const c = s.charCodeAt(0);
    return c > 32767 ? c - 65536 : c;
  });
  def('Chr,ChrB', ['CharCode'], (a) => {
    const n = int(a, 0);
    if (n < -32768 || n > 65535) throw new VbRuntimeError(5);
    if (n >= 0 && n < 256) return codepage(interp).dec[n];
    return String.fromCharCode(n & 0xffff);
  });
  def('ChrW', ['CharCode'], (a) => {
    const n = int(a, 0);
    if (n < -32768 || n > 65535) throw new VbRuntimeError(5);
    return String.fromCharCode(n & 0xffff);
  });
  def('Split', ['Expression', 'Delimiter', 'Limit', 'Compare'], (a, f) => {
    const s = str(a, 0);
    const delim = a.has(1) ? str(a, 1) : ' ';
    const limit = a.has(2) ? int(a, 2) : -1;
    const text = compareMode(a, 3, f);
    if (s === '') { const r = new VbArray([{ lb: 0, ub: -1 }], 'string'); r.data = []; return r; }
    if (delim === '') return toVbArray([s], 0, 'string');
    const parts: string[] = [];
    let i = 0;
    while (limit < 0 || parts.length < limit - 1) {
      const j = indexOf(s, delim, i, text);
      if (j < 0) break;
      parts.push(s.slice(i, j));
      i = j + delim.length;
    }
    parts.push(s.slice(i));
    return toVbArray(parts, 0, 'string');
  });
  def('Join', ['SourceArray', 'Delimiter'], (a) => {
    const arr = deobj(a.get(0));
    if (!(arr instanceof VbArray)) throw new VbRuntimeError(13);
    const d = a.has(1) ? str(a, 1) : ' ';
    return arr.data.map((x) => toStr(x)).join(d);
  });
  def('Filter', ['SourceArray', 'Match', 'Include', 'Compare'], (a, f) => {
    const arr = deobj(a.get(0));
    if (!(arr instanceof VbArray)) throw new VbRuntimeError(13);
    const m = str(a, 1);
    const inc = a.has(2) ? toBool(a.get(2)) : true;
    const text = compareMode(a, 3, f);
    const out = arr.data.map((x) => toStr(x)).filter((x) => (indexOf(x, m, 0, text) >= 0) === inc);
    if (!out.length) { const r = new VbArray([{ lb: 0, ub: -1 }], 'string'); r.data = []; return r; }
    return toVbArray(out, 0, 'string');
  });
  def('Format', ['Expression', 'Format', 'FirstDayOfWeek', 'FirstWeekOfYear'], (a) => vbFormat(a.get(0, EMPTY), a.has(1) ? str(a, 1) : '', a.has(2) ? int(a, 2) || 1 : 1, interp.locale));
  def('FormatNumber', ['Expression', 'NumDigitsAfterDecimal', 'IncludeLeadingDigit', 'UseParensForNegativeNumbers', 'GroupDigits'],
    (a) => formatNumberFn(num(a, 0), a.has(1) ? int(a, 1) : -1, a.has(2) ? int(a, 2) : -2, a.has(3) ? int(a, 3) : -2, a.has(4) ? int(a, 4) : -2, interp.locale));
  def('FormatCurrency', ['Expression', 'NumDigitsAfterDecimal', 'IncludeLeadingDigit', 'UseParensForNegativeNumbers', 'GroupDigits'],
    (a) => formatCurrency(num(a, 0), a.has(1) ? int(a, 1) : -1, !a.has(2) || int(a, 2) !== 0, a.has(3) ? int(a, 3) === -1 : false, !a.has(4) || int(a, 4) !== 0, interp.locale));
  def('FormatPercent', ['Expression', 'NumDigitsAfterDecimal', 'IncludeLeadingDigit', 'UseParensForNegativeNumbers', 'GroupDigits'],
    (a) => formatPercent(num(a, 0), a.has(1) ? int(a, 1) : -1, a.has(2) ? int(a, 2) : -2, a.has(3) ? int(a, 3) : -2, a.has(4) ? int(a, 4) : -2, interp.locale));
  def('FormatDateTime', ['Date', 'NamedFormat'], (a) => formatDateTime(a.get(0), a.has(1) ? int(a, 1) : 0, interp.locale));
  def('Val', ['String'], (a) => vbVal(toStr(a.get(0))));
  def('Str', ['Number'], (a) => {
    const v = deobj(a.get(0));
    if (v === NULL) return NULL;
    const n = toNumber(v);
    const s = numberToString(n, { ...interp.locale, decimal: '.' });
    return n >= 0 ? ' ' + s : s;
  });
  def('Hex', ['Number'], (a) => hexOf(a.get(0), 16));
  def('Oct', ['Number'], (a) => hexOf(a.get(0), 8));

  // ---------------- conversion
  const conv = (names: string, type: string) => def(names, ['Expression'], (a) => {
    const v = deobj(req(a.get(0)));
    if (v === NULL) throw new VbRuntimeError(94);
    return coerce(v, type);
  });
  conv('CBool', 'boolean'); conv('CByte', 'byte'); conv('CCur', 'currency'); conv('CDate,CVDate', 'date'); conv('CDbl', 'double');
  conv('CDec', 'decimal'); conv('CInt', 'integer'); conv('CLng', 'long'); conv('CLngLng', 'longlong'); conv('CLngPtr', 'longptr');
  conv('CSng', 'single'); conv('CStr', 'string');
  def('CVar', ['Expression'], (a) => a.get(0));
  def('CVErr', ['Expression'], (a) => new VbErrorValue(int(a, 0)));
  def('Int', ['Number'], (a) => { const v = deobj(a.get(0)); if (v === NULL) return NULL; return v instanceof VbDate ? new VbDate(Math.floor(v.v)) : Math.floor(toNumber(v)); });
  def('Fix', ['Number'], (a) => { const v = deobj(a.get(0)); if (v === NULL) return NULL; return v instanceof VbDate ? new VbDate(Math.trunc(v.v)) : Math.trunc(toNumber(v)); });
  def('Abs', ['Number'], (a) => { const v = deobj(a.get(0)); if (v === NULL) return NULL; return Math.abs(toNumber(v)); });
  def('Sgn', ['Number'], (a) => Math.sign(num(a, 0)));
  def('Sqr', ['Number'], (a) => { const n = num(a, 0); if (n < 0) throw new VbRuntimeError(5); return Math.sqrt(n); });
  def('Exp', ['Number'], (a) => { const r = Math.exp(num(a, 0)); if (!isFinite(r)) throw new VbRuntimeError(6); return r; });
  def('Log', ['Number'], (a) => { const n = num(a, 0); if (n <= 0) throw new VbRuntimeError(5); return Math.log(n); });
  def('Sin', ['Number'], (a) => Math.sin(num(a, 0)));
  def('Cos', ['Number'], (a) => Math.cos(num(a, 0)));
  def('Tan', ['Number'], (a) => Math.tan(num(a, 0)));
  def('Atn', ['Number'], (a) => Math.atan(num(a, 0)));
  def('Round', ['Number', 'NumDigitsAfterDecimal'], (a) => {
    const v = deobj(a.get(0)); if (v === NULL) return NULL;
    const d = a.has(1) ? int(a, 1) : 0;
    if (d < 0) throw new VbRuntimeError(5);
    return bankersRound(toNumber(v), d);
  });
  def('Rnd', ['Number'], (a) => {
    if (a.has(0)) {
      const n = num(a, 0);
      if (n === 0) return interp.state.rnd === undefined ? rndNext(interp) : (interp.state.rnd as number) / 16777216;
      if (n < 0) {
        const buf = new DataView(new ArrayBuffer(4));
        buf.setFloat32(0, n, true);
        const bits = buf.getUint32(0, true);
        interp.state.rnd = ((bits & 0xffffff) + (bits >>> 24)) & 0xffffff;
      }
    }
    return rndNext(interp);
  });

  // ---------------- information
  def('IsArray', ['VarName'], (a) => deobj(a.get(0, EMPTY)) instanceof VbArray || a.get(0) instanceof VbArray);
  def('IsDate', ['Expression'], (a) => {
    const v = deobj(a.get(0, EMPTY));
    if (v instanceof VbDate) return true;
    if (typeof v === 'string') return !!parseDateString(v, interp.locale);
    return false;
  });
  def('IsEmpty', ['Expression'], (a) => { const v = a.get(0, EMPTY); return v === EMPTY || (v !== null && !(v instanceof VbArray) && isObjectValue(v) ? false : deobj(v) === EMPTY); });
  def('IsError', ['Expression'], (a) => a.get(0, EMPTY) instanceof VbErrorValue);
  def('IsMissing', ['ArgName'], (a) => a.pos[0] === MISSING);
  def('IsNull', ['Expression'], (a) => { const v = a.get(0, EMPTY); return v === NULL || (v !== null && isObjectValue(v) && deobj(v) === NULL); });
  def('IsNumeric', ['Expression'], (a) => {
    const v = deobj(a.get(0, EMPTY));
    if (v instanceof VbDate) return false;
    return isNumericValue(v);
  });
  def('IsObject', ['Expression'], (a) => { const v = a.get(0, EMPTY); return v === null || isObjectValue(v); });
  def('TypeName', ['VarName'], (a) => typeName(a.get(0, EMPTY)));
  def('VarType', ['VarName'], (a) => varType(a.get(0, EMPTY)));
  def('LBound', ['ArrayName', 'Dimension'], (a) => {
    const arr = a.get(0);
    if (!(arr instanceof VbArray)) throw new VbRuntimeError(13);
    const d = a.has(1) ? int(a, 1) : 1;
    if (!arr.dims.length || d < 1 || d > arr.dims.length) throw new VbRuntimeError(9);
    return arr.dims[d - 1].lb;
  });
  def('UBound', ['ArrayName', 'Dimension'], (a) => {
    const arr = a.get(0);
    if (!(arr instanceof VbArray)) throw new VbRuntimeError(13);
    const d = a.has(1) ? int(a, 1) : 1;
    if (!arr.dims.length || d < 1 || d > arr.dims.length) throw new VbRuntimeError(9);
    return arr.dims[d - 1].ub;
  });
  def('Array', [], (a, f) => toVbArray(a.pos.map((x) => (x === MISSING ? MISSING : x)), f?.module?.options?.base || 0));
  def('IIf', ['Expression', 'TruePart', 'FalsePart'], (a) => (toBool(a.get(0)) ? a.get(1, EMPTY) : a.get(2, EMPTY)));
  def('Choose', ['Index'], (a) => {
    const i = Math.trunc(num(a, 0));
    if (i < 1 || i >= a.pos.length) return NULL;
    return a.pos[i];
  });
  def('Switch', [], (a) => {
    for (let i = 0; i + 1 < a.pos.length; i += 2) if (toBool(a.pos[i])) return a.pos[i + 1];
    return NULL;
  });
  def('VarPtr,ObjPtr,StrPtr', ['Var'], () => 0);
  def('Error', ['ErrorNumber'], (a) => (a.has(0) ? errorMessage(int(a, 0)) : interp.err.description));
  def('Erl', [], () => 0);
  def('RGB', ['Red', 'Green', 'Blue'], (a) => {
    const c = (i: number) => Math.max(0, Math.min(255, int(a, i)));
    return c(0) + c(1) * 256 + c(2) * 65536;
  });
  def('QBColor', ['Color'], (a) => {
    const t = [0x000000, 0x800000, 0x008000, 0x808000, 0x000080, 0x800080, 0x008080, 0xc0c0c0, 0x808080, 0xff0000, 0x00ff00, 0xffff00, 0x0000ff, 0xff00ff, 0x00ffff, 0xffffff];
    const n = int(a, 0); if (n < 0 || n > 15) throw new VbRuntimeError(5);
    return t[n];
  });

  // ---------------- date & time
  def('Now', [], () => nowDate());
  def('Date', [], () => new VbDate(Math.trunc(nowDate().v)));
  def('Time', [], () => { const d = nowDate(); return new VbDate(d.v - Math.trunc(d.v)); });
  def('Timer', [], () => Math.round(secondsSinceMidnight() * 100) / 100);
  def('Year', ['Date'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : dateParts(toDate(v)).year; });
  def('Month', ['Date'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : dateParts(toDate(v)).month; });
  def('Day', ['Date'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : dateParts(toDate(v)).day; });
  def('Hour', ['Time'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : dateParts(toDate(v)).hour; });
  def('Minute', ['Time'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : dateParts(toDate(v)).minute; });
  def('Second', ['Time'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : dateParts(toDate(v)).second; });
  def('Weekday', ['Date', 'FirstDayOfWeek'], (a) => { const v = deobj(a.get(0)); return v === NULL ? NULL : weekday(toDate(v), a.has(1) ? int(a, 1) : 1); });
  def('WeekdayName', ['Weekday', 'Abbreviate', 'FirstDayOfWeek'], (a) => {
    const n = int(a, 0); if (n < 1 || n > 7) throw new VbRuntimeError(5);
    const fd = a.has(2) ? int(a, 2) || 1 : 1;
    const idx = (n - 1 + fd - 1) % 7;
    return a.has(1) && toBool(a.get(1)) ? interp.locale.dayAbbr[idx] : interp.locale.dayNames[idx];
  });
  def('MonthName', ['Month', 'Abbreviate'], (a) => {
    const n = int(a, 0); if (n < 1 || n > 12) throw new VbRuntimeError(5);
    return a.has(1) && toBool(a.get(1)) ? interp.locale.monthAbbr[n - 1] : interp.locale.monthNames[n - 1];
  });
  def('DateSerial', ['Year', 'Month', 'Day'], (a) => dateSerial(num(a, 0), num(a, 1), num(a, 2)));
  def('TimeSerial', ['Hour', 'Minute', 'Second'], (a) => {
    const secs = Math.trunc(num(a, 0)) * 3600 + Math.trunc(num(a, 1)) * 60 + Math.trunc(num(a, 2));
    return new VbDate(secs / 86400);
  });
  def('DateValue', ['Date'], (a) => {
    const v = deobj(a.get(0));
    const d = v instanceof VbDate ? v : typeof v === 'string' ? parseDateString(v, interp.locale) : toDate(v);
    if (!d) throw new VbRuntimeError(13);
    return new VbDate(Math.trunc(d.v));
  });
  def('TimeValue', ['Time'], (a) => {
    const v = deobj(a.get(0));
    const d = v instanceof VbDate ? v : typeof v === 'string' ? parseDateString(v, interp.locale) : toDate(v);
    if (!d) throw new VbRuntimeError(13);
    return new VbDate(Math.abs(d.v - Math.trunc(d.v)));
  });
  def('DateAdd', ['Interval', 'Number', 'Date'], (a) => dateAdd(str(a, 0), num(a, 1), toDate(a.get(2))));
  def('DateDiff', ['Interval', 'Date1', 'Date2', 'FirstDayOfWeek', 'FirstWeekOfYear'], (a) =>
    dateDiff(str(a, 0), toDate(a.get(1)), toDate(a.get(2)), a.has(3) ? int(a, 3) || 1 : 1));
  def('DatePart', ['Interval', 'Date', 'FirstDayOfWeek', 'FirstWeekOfYear'], (a) => {
    const d = toDate(a.get(1));
    const p = dateParts(d);
    const fd = a.has(2) ? int(a, 2) || 1 : 1;
    switch (str(a, 0).toLowerCase()) {
      case 'yyyy': return p.year;
      case 'q': return Math.floor((p.month - 1) / 3) + 1;
      case 'm': return p.month;
      case 'y': return Math.round((Date.UTC(p.year, p.month - 1, p.day) - Date.UTC(p.year, 0, 1)) / 86400000) + 1;
      case 'd': return p.day;
      case 'w': return weekday(d, fd);
      case 'ww': return weekOfYear(d, fd, a.has(3) ? int(a, 3) || 1 : 1);
      case 'h': return p.hour;
      case 'n': return p.minute;
      case 's': return p.second;
    }
    throw new VbRuntimeError(5);
  });

  // ---------------- interaction
  def('MsgBox', ['Prompt', 'Buttons', 'Title', 'HelpFile', 'Context'], (a) => {
    interp.host.refresh?.();
    const prompt = toStr(a.get(0, ''));
    const buttons = a.has(1) ? int(a, 1) : 0;
    const title = a.has(2) ? toStr(a.get(2)) : 'Microsoft Word';
    return interp.host.msgBox(prompt, buttons, title);
  });
  def('InputBox', ['Prompt', 'Title', 'Default', 'XPos', 'YPos', 'HelpFile', 'Context'], (a) => {
    interp.host.refresh?.();
    const r = interp.host.inputBox(toStr(a.get(0, '')), a.has(1) ? toStr(a.get(1)) : 'Microsoft Word', a.has(2) ? toStr(a.get(2)) : '');
    return r === null ? '' : r;
  });
  // Load / Unload of UserForms (the form object's base does the work)
  def('Load', ['Object'], (a) => { const o = a.get(0); return o === MISSING ? undefined : undefined; });
  def('Unload', ['Object'], (a) => {
    const o = a.get(0);
    const base = o && (o.base ?? o);
    if (base && typeof base.$unload === 'function') base.$unload(1);
    else throw new VbRuntimeError(361, "Can't load or unload this object");
  });
  def('DoEvents', [], () => {
    interp.host.refresh?.();
    if (interp.host.checkInterrupt?.()) throw new VbRuntimeError(18, 'Code execution has been interrupted');
    return 0;
  });
  def('Beep', [], () => { interp.host.beep?.(); return EMPTY; });
  def('Environ,Environ$', ['Expression'], (a) => {
    const v = deobj(a.get(0));
    if (typeof v === 'number') return '';
    const name = toStr(v);
    return interp.host.environ?.(name) ?? '';
  });
  def('Command', [], () => '');
  def('CreateObject', ['Class', 'ServerName'], (a) => interp.instantiate(str(a, 0)));
  def('GetObject', ['PathName', 'Class'], (a) => {
    if (interp.host.getObject) return interp.host.getObject(a.has(0) ? str(a, 0) : '', a.has(1) ? str(a, 1) : '');
    throw new VbRuntimeError(429);
  });
  def('CallByName', ['Object', 'ProcName', 'CallType'], (a) => {
    const obj = a.get(0);
    const name = str(a, 1);
    const ct = int(a, 2);
    const rest = a.pos.slice(3);
    const ev = { pos: rest.map((v) => ({ value: v, ref: null })), named: null };
    if (ct === 4 || ct === 8) {
      const value = rest[rest.length - 1];
      ev.pos = ev.pos.slice(0, -1);
      return interp.invokeOn(obj, ct === 8 ? 'set' : 'let', name, ev, value);
    }
    return interp.invokeOn(obj, ct === 1 ? 'call' : 'get', name, ev);
  });
  def('SendKeys', ['String', 'Wait'], () => EMPTY);
  def('AppActivate', ['Title', 'Wait'], () => EMPTY);
  def('Shell', ['PathName', 'WindowStyle'], (a) => {
    if (!interp.host.shell) throw new VbRuntimeError(53);
    return interp.host.shell(str(a, 0), a.has(1) ? int(a, 1) : 2);
  });
  def('MacScript', ['Script'], (a) => {
    const h: any = interp.host;
    if (!h.appleScript) throw new VbRuntimeError(5, 'MacScript is not available');
    return h.appleScript(str(a, 0));
  });
  def('AppleScriptTask', ['AppleScriptFile', 'SubName', 'Parameter'], (a) => {
    const h: any = interp.host;
    if (!h.appleScriptTask) throw new VbRuntimeError(5, 'AppleScriptTask is not available');
    return h.appleScriptTask(str(a, 0), str(a, 1), a.has(2) ? str(a, 2) : '');
  });

  // ---------------- file system
  const fs = () => interp.requireFs();
  def('FreeFile', ['RangeNumber'], (a) => {
    const start = a.has(0) && int(a, 0) === 1 ? 256 : 1;
    for (let i = start; i < start + 255; i++) if (!interp.files.has(i)) return i;
    throw new VbRuntimeError(67);
  });
  def('EOF', ['FileNumber'], (a) => { const f = interp.getFile(int(a, 0)); return f.mode === 'input' ? f.pos >= f.lines.length && !((f as any).fields?.length) : true; });
  def('LOF', ['FileNumber'], (a) => { const f = interp.getFile(int(a, 0)); interp.flushFile(f); return fs().exists(f.path) ? fs().stat(f.path).size : 0; });
  def('Loc', ['FileNumber'], (a) => interp.getFile(int(a, 0)).pos);
  def('FileLen', ['PathName'], (a) => { const p = normPath(str(a, 0)); if (!fs().exists(p)) throw new VbRuntimeError(53); return fs().stat(p).size; });
  def('FileDateTime', ['PathName'], (a) => { const p = normPath(str(a, 0)); if (!fs().exists(p)) throw new VbRuntimeError(53); return jsDateToVb(fs().stat(p).mtime); });
  def('GetAttr', ['PathName'], (a) => { const p = normPath(str(a, 0)); if (!fs().exists(p)) throw new VbRuntimeError(53); return fs().isDir(p) ? 16 : 32; });
  def('SetAttr', ['PathName', 'Attributes'], () => EMPTY);
  def('Kill', ['PathName'], (a) => {
    const p = normPath(str(a, 0));
    const { dir, name } = splitPath(p);
    if (/[*?]/.test(name)) {
      const re = globToRegex(name);
      const list = fs().readDir(dir || fs().cwd()).filter((n) => re.test(n));
      if (!list.length) throw new VbRuntimeError(53);
      for (const n of list) fs().unlink(dir + n);
      return EMPTY;
    }
    if (!fs().exists(p)) throw new VbRuntimeError(53);
    fs().unlink(p);
    return EMPTY;
  });
  def('MkDir', ['Path'], (a) => { const p = normPath(str(a, 0)); if (fs().exists(p)) throw new VbRuntimeError(75); fs().mkdir(p); return EMPTY; });
  def('RmDir', ['Path'], (a) => { const p = normPath(str(a, 0)); if (!fs().exists(p)) throw new VbRuntimeError(76); fs().rmdir(p); return EMPTY; });
  def('ChDir', ['Path'], (a) => { fs().chdir?.(normPath(str(a, 0))); return EMPTY; });
  def('ChDrive', ['Drive'], () => EMPTY);
  def('CurDir', ['Drive'], () => fs().cwd());
  def('FileCopy', ['Source', 'Destination'], (a) => {
    const s = normPath(str(a, 0));
    if (!fs().exists(s)) throw new VbRuntimeError(53);
    fs().copyFile(s, normPath(str(a, 1)));
    return EMPTY;
  });
  def('Dir', ['PathName', 'Attributes'], (a) => {
    if (a.has(0)) {
      const p = normPath(str(a, 0));
      const attrs = a.has(1) ? int(a, 1) : 0;
      let { dir, name } = splitPath(p);
      if (p && fs().exists(p) && fs().isDir(p) && !/[*?]/.test(name)) {
        // Dir("folder") without a trailing separator returns the folder name when vbDirectory is requested
        if (attrs & 16) { interp.state.dir = []; return name; }
        dir = p.endsWith('/') ? p : p + '/'; name = '*';
      }
      if (!name) name = '*';
      let list: string[] = [];
      try {
        const base = dir || fs().cwd() + '/';
        if (/[*?]/.test(name)) {
          const re = globToRegex(name === '*.*' ? '*' : name);
          list = fs().readDir(base).filter((n) => !n.startsWith('.') && re.test(n));
          list = list.filter((n) => (attrs & 16) || !fs().isDir(base + n));
          list.sort((x, y) => x.localeCompare(y));
        } else if (fs().exists(dir + name)) {
          if (!fs().isDir(dir + name) || attrs & 16) list = [name];
        }
      } catch { list = []; }
      interp.state.dir = list;
    }
    const st: string[] | undefined = interp.state.dir;
    if (!st) throw new VbRuntimeError(5);
    return st.length ? st.shift()! : '';
  });
  return B;
}

