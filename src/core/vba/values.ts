/** VBA runtime values, conversions and operators. */

export class VbEmptyT { toString() { return ''; } }
export class VbNullT { toString() { return 'Null'; } }
export class VbMissingT { toString() { return ''; } }
export const EMPTY = new VbEmptyT();
export const NULL = new VbNullT();
export const MISSING = new VbMissingT();

export class VbDate {
  constructor(public v: number) {}
}

export class VbErrorValue {
  constructor(public code: number) {}
}

/** User-defined type instance (value semantics). */
export class VbRecord {
  constructor(public typeName: string, public fields: Map<string, { name: string; cell: Cell }>) {}
  clone(): VbRecord {
    const f = new Map<string, { name: string; cell: Cell }>();
    for (const [k, v] of this.fields) f.set(k, { name: v.name, cell: new Cell(copyValue(v.cell.v), v.cell.t) });
    return new VbRecord(this.typeName, f);
  }
}

export interface Dim { lb: number; ub: number }

export class VbArray {
  data: any[];
  constructor(public dims: Dim[], public elemType: string = 'variant', fill?: () => any) {
    const n = dims.reduce((a, d) => a * Math.max(0, d.ub - d.lb + 1), dims.length ? 1 : 0);
    this.data = new Array(n);
    const init = fill || (() => defaultValue(elemType));
    for (let i = 0; i < n; i++) this.data[i] = init();
  }
  static fromList(items: any[], lb = 0): VbArray {
    const a = new VbArray([{ lb, ub: lb + items.length - 1 }]);
    a.data = items.slice();
    return a;
  }
  get initialized() { return this.dims.length > 0; }
  index(idx: number[]): number {
    if (idx.length !== this.dims.length) throw new VbRuntimeError(9);
    let off = 0, mul = 1;
    // column-major (first index varies fastest) like VBA
    for (let i = 0; i < idx.length; i++) {
      const d = this.dims[i];
      const k = Math.round(idx[i]);
      if (k < d.lb || k > d.ub) throw new VbRuntimeError(9);
      off += (k - d.lb) * mul;
      mul *= d.ub - d.lb + 1;
    }
    return off;
  }
  get(idx: number[]) { return this.data[this.index(idx)]; }
  set(idx: number[], v: any) { this.data[this.index(idx)] = v; }
  clone(): VbArray {
    const a = new VbArray([], this.elemType);
    a.dims = this.dims.map((d) => ({ ...d }));
    a.data = this.data.map(copyValue);
    return a;
  }
  redim(dims: Dim[], preserve: boolean) {
    if (!preserve || !this.dims.length) {
      const fresh = new VbArray(dims, this.elemType);
      this.dims = fresh.dims; this.data = fresh.data;
      return;
    }
    if (dims.length !== this.dims.length) throw new VbRuntimeError(9);
    for (let i = 0; i < dims.length - 1; i++) if (dims[i].lb !== this.dims[i].lb || dims[i].ub !== this.dims[i].ub) throw new VbRuntimeError(9);
    const fresh = new VbArray(dims, this.elemType);
    const oldLast = this.dims[this.dims.length - 1];
    const newLast = dims[dims.length - 1];
    const inner = this.data.length / Math.max(1, oldLast.ub - oldLast.lb + 1);
    for (let k = Math.max(oldLast.lb, newLast.lb); k <= Math.min(oldLast.ub, newLast.ub); k++) {
      for (let j = 0; j < inner; j++) fresh.data[(k - newLast.lb) * inner + j] = this.data[(k - oldLast.lb) * inner + j];
    }
    this.dims = fresh.dims; this.data = fresh.data;
  }
}

/** A variable slot. `t` is the declared type (lower-case). */
export class Cell {
  constructor(public v: any = EMPTY, public t: string = 'variant', public fixedLen?: number) {}
}

export class VbRuntimeError extends Error {
  constructor(public number: number, public description?: string, public source = '') {
    super(description || errorMessage(number));
  }
}

export const ERROR_MESSAGES: Record<number, string> = {
  3: 'Return without GoSub', 5: 'Invalid procedure call or argument', 6: 'Overflow', 7: 'Out of memory', 9: 'Subscript out of range',
  10: 'This array is fixed or temporarily locked', 11: 'Division by zero', 13: 'Type mismatch', 14: 'Out of string space',
  20: 'Resume without error', 28: 'Out of stack space', 35: 'Sub or Function not defined', 51: 'Internal error',
  52: 'Bad file name or number', 53: 'File not found', 54: 'Bad file mode', 55: 'File already open', 57: 'Device I/O error',
  58: 'File already exists', 61: 'Disk full', 62: 'Input past end of file', 67: 'Too many files', 68: 'Device unavailable',
  70: 'Permission denied', 71: 'Disk not ready', 74: "Can't rename with different drive", 75: 'Path/File access error',
  76: 'Path not found', 91: 'Object variable or With block variable not set', 92: 'For loop not initialized',
  93: 'Invalid pattern string', 94: 'Invalid use of Null', 97: "Can not call friend function on object which is not an instance of defining class",
  98: 'A property or method call cannot include a reference to a private object', 287: 'Application-defined or object-defined error',
  321: 'Invalid file format', 380: 'Invalid property value', 381: 'Invalid property array index', 383: 'Property is read-only',
  387: 'Property not settable', 422: 'Property not found', 423: 'Property or method not found', 424: 'Object required',
  429: "ActiveX component can't create object", 430: "Class does not support Automation or does not support expected interface",
  438: "Object doesn't support this property or method", 440: 'Automation error', 445: "Object doesn't support this action",
  446: "Object doesn't support named arguments", 448: 'Named argument not found', 449: 'Argument not optional',
  450: 'Wrong number of arguments or invalid property assignment', 451: 'Property let procedure not defined and property get procedure did not return an object',
  453: "Specified DLL function not found", 457: 'This key is already associated with an element of this collection',
  458: 'Variable uses an Automation type not supported in Visual Basic', 5941: 'The requested member of the collection does not exist.',
  4198: 'Command failed', 4605: 'This method or property is not available because this command is not available for reading.',
  5152: 'This is not a valid file name.', 5174: 'This file could not be found.', 6124: 'You are not allowed to edit this selection because it is protected.',
};
export function errorMessage(n: number): string {
  return ERROR_MESSAGES[n] || (n ? 'Application-defined or object-defined error' : '');
}

export function defaultValue(type: string): any {
  switch (type) {
    case 'integer': case 'long': case 'longlong': case 'longptr': case 'single': case 'double': case 'currency': case 'decimal': case 'byte':
      return 0;
    case 'string': return '';
    case 'boolean': return false;
    case 'date': return new VbDate(0);
    case 'object': return null;
    case 'variant': case '': return EMPTY;
    default: return null; // object types
  }
}

export function copyValue(v: any): any {
  if (v instanceof VbArray) return v.clone();
  if (v instanceof VbRecord) return v.clone();
  return v;
}

// ------------------------------------------------------------------ locale

export interface VbLocale {
  tag: string;
  decimal: string;
  group: string;
  dateOrder: 'dmy' | 'mdy' | 'ymd';
  dateSep: string;
  time24: boolean;
  am: string;
  pm: string;
  monthNames: string[];
  monthAbbr: string[];
  dayNames: string[]; // Sunday first
  dayAbbr: string[];
  currency: string;
  currencyAfter: boolean;
}

const localeCache = new Map<string, VbLocale>();
export function makeLocale(tag?: string): VbLocale {
  let t = tag;
  if (!t) {
    try { t = (typeof navigator !== 'undefined' && navigator.language) || Intl.DateTimeFormat().resolvedOptions().locale; } catch { t = 'en-US'; }
  }
  t = t || 'en-US';
  if (localeCache.has(t)) return localeCache.get(t)!;
  let loc: VbLocale;
  try {
    const nf = new Intl.NumberFormat(t).formatToParts(12345.6);
    const decimal = nf.find((p) => p.type === 'decimal')?.value || '.';
    const group = nf.find((p) => p.type === 'group')?.value || (decimal === ',' ? '.' : ',');
    const df = new Intl.DateTimeFormat(t, { year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(new Date(2003, 10, 22));
    const order = df.filter((p) => p.type === 'year' || p.type === 'month' || p.type === 'day').map((p) => p.type[0]).join('');
    const sep = df.find((p) => p.type === 'literal')?.value?.trim() || '/';
    const tf = new Intl.DateTimeFormat(t, { hour: 'numeric' }).resolvedOptions();
    const h12 = (tf as any).hour12 ?? /h12|h11/.test((tf as any).hourCycle || '');
    const month = (m: number, style: 'long' | 'short') => new Intl.DateTimeFormat(t, { month: style }).format(new Date(2001, m, 15));
    const day = (d: number, style: 'long' | 'short') => new Intl.DateTimeFormat(t, { weekday: style }).format(new Date(2001, 0, 7 + d));
    const parts = new Intl.DateTimeFormat(t, { hour: 'numeric', hour12: true }).formatToParts(new Date(2001, 0, 1, 9));
    const am = parts.find((p) => p.type === 'dayPeriod')?.value || 'AM';
    const pmParts = new Intl.DateTimeFormat(t, { hour: 'numeric', hour12: true }).formatToParts(new Date(2001, 0, 1, 21));
    const pm = pmParts.find((p) => p.type === 'dayPeriod')?.value || 'PM';
    const cur = new Intl.NumberFormat(t, { style: 'currency', currency: /^tr/i.test(t) ? 'TRY' : /^en-GB/i.test(t) ? 'GBP' : /^(de|fr|es|it|nl|pt|fi|el|sk|sl|et|lv|lt)/i.test(t) ? 'EUR' : 'USD' }).formatToParts(1);
    const curSym = cur.find((p) => p.type === 'currency')?.value || '$';
    const curAfter = cur.findIndex((p) => p.type === 'currency') > cur.findIndex((p) => p.type === 'integer');
    loc = {
      tag: t, decimal, group: group === ' ' || group === ' ' ? ' ' : group,
      dateOrder: (order === 'dmy' || order === 'mdy' || order === 'ymd' ? order : 'mdy') as any,
      dateSep: sep, time24: !h12, am, pm,
      monthNames: Array.from({ length: 12 }, (_, i) => month(i, 'long')),
      monthAbbr: Array.from({ length: 12 }, (_, i) => month(i, 'short').replace(/\.$/, '')),
      dayNames: Array.from({ length: 7 }, (_, i) => day(i, 'long')),
      dayAbbr: Array.from({ length: 7 }, (_, i) => day(i, 'short').replace(/\.$/, '')),
      currency: curSym, currencyAfter: curAfter,
    };
  } catch {
    loc = {
      tag: 'en-US', decimal: '.', group: ',', dateOrder: 'mdy', dateSep: '/', time24: false, am: 'AM', pm: 'PM',
      monthNames: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
      monthAbbr: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
      dayNames: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
      dayAbbr: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], currency: '$', currencyAfter: false,
    };
  }
  localeCache.set(t, loc);
  return loc;
}

/** The locale used by conversions; set by the interpreter. */
export let LOCALE: VbLocale = makeLocale('en-US');
export function setLocale(l: VbLocale) { LOCALE = l; }

// ------------------------------------------------------------------ dates

const MS_PER_DAY = 86400000;
const EPOCH = Date.UTC(1899, 11, 30);

export function dateFromParts(y: number, m: number, d: number, h = 0, mi = 0, s = 0): VbDate {
  const days = Math.round((Date.UTC(y, m - 1, d) - EPOCH) / MS_PER_DAY);
  const frac = (h * 3600 + mi * 60 + s) / 86400;
  // OLE dates before 1899-12-30 store the time part as a positive fraction
  return new VbDate(days >= 0 ? days + frac : days - frac);
}

export function dateParts(d: VbDate) {
  const v = d.v;
  let days = Math.trunc(v);
  let frac = Math.abs(v - days);
  let secs = Math.round(frac * 86400);
  if (secs >= 86400) { secs -= 86400; days += v >= 0 ? 1 : -1; }
  const dt = new Date(EPOCH + days * MS_PER_DAY);
  return {
    year: dt.getUTCFullYear(), month: dt.getUTCMonth() + 1, day: dt.getUTCDate(), weekday: dt.getUTCDay(),
    hour: Math.floor(secs / 3600), minute: Math.floor((secs % 3600) / 60), second: secs % 60,
  };
}

export function nowDate(): VbDate {
  const n = new Date();
  return dateFromParts(n.getFullYear(), n.getMonth() + 1, n.getDate(), n.getHours(), n.getMinutes(), n.getSeconds());
}

export function jsDateToVb(n: Date): VbDate {
  return dateFromParts(n.getFullYear(), n.getMonth() + 1, n.getDate(), n.getHours(), n.getMinutes(), n.getSeconds());
}

export function parseDateString(s: string, loc: VbLocale = LOCALE): VbDate | null {
  s = s.trim();
  if (!s) return null;
  let datePart: VbDate | null = null;
  let timeSecs: number | null = null;
  const tm = /(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm]?|ÖÖ|ÖS)?\s*$/.exec(s);
  let rest = s;
  if (tm) {
    let h = +tm[1];
    const ap = (tm[4] || '').toLowerCase();
    if ((ap.startsWith('p') || ap === 'ös') && h < 12) h += 12;
    if ((ap.startsWith('a') || ap === 'öö') && h === 12) h = 0;
    if (h > 23 || +tm[2] > 59) return null;
    timeSecs = h * 3600 + +tm[2] * 60 + (+tm[3] || 0);
    rest = s.slice(0, tm.index).trim();
  }
  if (rest) {
    let m = /^(\d{1,4})[\/\-.](\d{1,2})[\/\-.](\d{1,4})$/.exec(rest);
    if (m) {
      let a = +m[1], b = +m[2], c = +m[3];
      let y: number, mo: number, d: number;
      if (m[1].length === 4) { y = a; mo = b; d = c; }
      else if (loc.dateOrder === 'dmy') { d = a; mo = b; y = c; }
      else if (loc.dateOrder === 'ymd') { y = a; mo = b; d = c; }
      else { mo = a; d = b; y = c; }
      if (mo > 12 && d <= 12) [mo, d] = [d, mo];
      if (y < 100) y += y < 30 ? 2000 : 1900;
      if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
      datePart = dateFromParts(y, mo, d);
    } else if ((m = /^(\d{1,2})[\/\-.](\d{1,2})$/.exec(rest))) {
      const y = new Date().getFullYear();
      const a = +m[1], b = +m[2];
      datePart = loc.dateOrder === 'dmy' ? dateFromParts(y, b, a) : dateFromParts(y, a, b);
    } else {
      // month names: "January 5, 2020", "5 Ocak 2020", "5-Jan-2020"
      const lower = rest.toLocaleLowerCase(loc.tag);
      let month = -1;
      const lists = [loc.monthNames, loc.monthAbbr, ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'], ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']];
      for (const list of lists) {
        for (let i = 0; i < 12 && month < 0; i++) {
          const n = list[i].toLocaleLowerCase(loc.tag);
          if (n && new RegExp(`(^|[^\\p{L}])${n}([^\\p{L}]|$)`, 'u').test(lower)) month = i + 1;
        }
        if (month > 0) break;
      }
      const nums = rest.match(/\d+/g) || [];
      if (month > 0 && nums.length >= 1) {
        const d = +nums[0]!;
        const y = nums.length > 1 ? +nums[1]! : new Date().getFullYear();
        datePart = dateFromParts(y < 100 ? y + 2000 : y, month, d);
      } else return null;
    }
  }
  if (!datePart && timeSecs === null) return null;
  return new VbDate((datePart ? datePart.v : 0) + (timeSecs !== null ? timeSecs / 86400 : 0));
}

// ------------------------------------------------------------------ conversion

export interface ObjLike { $default?(): any }

/** Resolve an object to its default property value (e.g. Range → Text). */
export function deobj(v: any): any {
  for (let i = 0; i < 5 && v && typeof v === 'object' && typeof v.$default === 'function'; i++) v = v.$default();
  return v;
}

export function isObjectValue(v: any): boolean {
  return v === null || (typeof v === 'object' && !(v instanceof VbEmptyT) && !(v instanceof VbNullT) && !(v instanceof VbMissingT) && !(v instanceof VbDate) && !(v instanceof VbArray) && !(v instanceof VbRecord) && !(v instanceof VbErrorValue));
}

export function bankersRound(x: number, digits = 0): number {
  const f = Math.pow(10, digits);
  const y = x * f;
  const r = Math.round(y);
  const diff = Math.abs(y % 1);
  if (Math.abs(diff - 0.5) < 1e-9) {
    const fl = Math.floor(y);
    return (fl % 2 === 0 ? fl : fl + 1) / f;
  }
  return r / f;
}

export function parseNumberString(s: string, loc: VbLocale = LOCALE): number | null {
  let t = s.trim();
  if (!t) return null;
  if (/^&H[0-9A-F]+&?$/i.test(t)) return parseInt(t.replace(/&$/, '').slice(2), 16);
  if (/^&O[0-7]+&?$/i.test(t)) return parseInt(t.replace(/&$/, '').slice(2), 8);
  let neg = false;
  if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1); }
  if (loc.currency) t = t.replace(loc.currency, '').trim();
  t = t.replace(/[\s  ]/g, '');
  if (loc.decimal === ',') {
    // VBA ignores thousands separators: with a comma decimal separator "1.234,5" → 1234.5 and "1.5" → 15
    t = t.replace(/\./g, '').replace(',', '.');
  } else {
    t = t.split(loc.group || ',').join('');
  }
  if (t.endsWith('%')) { const n = parseNumberString(t.slice(0, -1), { ...loc, decimal: '.', group: '' }); return n === null ? null : n / 100; }
  if (!/^[+-]?(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?$/.test(t)) return null;
  const n = parseFloat(t.replace(/[dD]/, 'e'));
  return neg ? -n : n;
}

export function toNumber(v: any): number {
  v = deobj(v);
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? -1 : 0;
  if (typeof v === 'string') {
    const n = parseNumberString(v);
    if (n === null) {
      const d = parseDateString(v);
      if (d) return d.v;
      throw new VbRuntimeError(13);
    }
    return n;
  }
  if (v === EMPTY || v === MISSING) return 0;
  if (v instanceof VbDate) return v.v;
  if (v === NULL) throw new VbRuntimeError(94);
  if (v instanceof VbErrorValue) throw new VbRuntimeError(13);
  if (v === null || v === undefined) throw new VbRuntimeError(91);
  throw new VbRuntimeError(13);
}

/** Format a double the way VBA's CStr does (up to 15 significant digits, %G-like). */
export function numberToString(n: number, loc: VbLocale = LOCALE): string {
  if (Object.is(n, -0)) n = 0;
  if (!isFinite(n)) return n > 0 ? '1.#INF' : n < 0 ? '-1.#INF' : '-1.#IND';
  let s: string;
  if (Number.isInteger(n) && Math.abs(n) < 1e15) s = String(n);
  else {
    const exp = n === 0 ? 0 : Math.floor(Math.log10(Math.abs(n)));
    if (exp >= 15 || exp < -4) {
      let [mant, e] = n.toExponential(14).split('e');
      mant = mant.replace(/\.?0+$/, '');
      const en = parseInt(e, 10);
      s = `${mant}E${en < 0 ? '-' : '+'}${String(Math.abs(en)).padStart(2, '0')}`;
    } else {
      s = String(parseFloat(n.toPrecision(15)));
      if (/e/.test(s)) s = n.toFixed(Math.min(20, 15 - exp));
      s = s.replace(/(\.\d*?)0+$/, '$1').replace(/\.$/, '');
    }
  }
  return loc.decimal !== '.' ? s.replace('.', loc.decimal) : s;
}

export function formatDateDefault(d: VbDate, loc: VbLocale = LOCALE): string {
  const p = dateParts(d);
  const hasDate = Math.trunc(d.v) !== 0;
  const hasTime = Math.abs(d.v - Math.trunc(d.v)) > 1e-9;
  let out = '';
  if (hasDate || !hasTime) out = shortDate(p, loc);
  if (hasTime) {
    const t = longTime(p, loc);
    out = out ? out + ' ' + t : t;
  }
  return out;
}

export function shortDate(p: ReturnType<typeof dateParts>, loc: VbLocale = LOCALE): string {
  const dd = String(p.day).padStart(2, '0');
  const mm = String(p.month).padStart(2, '0');
  const y = String(p.year).padStart(4, '0');
  const s = loc.dateSep;
  if (loc.dateOrder === 'dmy') return `${dd}${s}${mm}${s}${y}`;
  if (loc.dateOrder === 'ymd') return `${y}${s}${mm}${s}${dd}`;
  return `${p.month}${s}${p.day}${s}${y}`;
}

export function longTime(p: ReturnType<typeof dateParts>, loc: VbLocale = LOCALE): string {
  const mi = String(p.minute).padStart(2, '0');
  const se = String(p.second).padStart(2, '0');
  if (loc.time24) return `${String(p.hour).padStart(2, '0')}:${mi}:${se}`;
  const h = p.hour % 12 === 0 ? 12 : p.hour % 12;
  return `${h}:${mi}:${se} ${p.hour < 12 ? loc.am : loc.pm}`;
}

export function toStr(v: any): string {
  v = deobj(v);
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return numberToString(v);
  if (typeof v === 'boolean') return v ? 'True' : 'False';
  if (v === EMPTY || v === MISSING) return '';
  if (v instanceof VbDate) return formatDateDefault(v);
  if (v === NULL) throw new VbRuntimeError(94);
  if (v instanceof VbErrorValue) return `Error ${v.code}`;
  if (v === null || v === undefined) throw new VbRuntimeError(91);
  throw new VbRuntimeError(13);
}

export function toBool(v: any): boolean {
  v = deobj(v);
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'string') {
    const l = v.trim().toLowerCase();
    if (l === 'true' || l === 'doğru') return true;
    if (l === 'false' || l === 'yanlış') return false;
    const n = parseNumberString(v);
    if (n === null) throw new VbRuntimeError(13);
    return n !== 0;
  }
  if (v === EMPTY || v === MISSING) return false;
  if (v instanceof VbDate) return v.v !== 0;
  if (v === NULL) throw new VbRuntimeError(94);
  throw new VbRuntimeError(13);
}

export function toDate(v: any): VbDate {
  v = deobj(v);
  if (v instanceof VbDate) return v;
  if (typeof v === 'number') return new VbDate(v);
  if (typeof v === 'boolean') return new VbDate(v ? -1 : 0);
  if (typeof v === 'string') {
    const d = parseDateString(v);
    if (d) return d;
    const n = parseNumberString(v);
    if (n !== null) return new VbDate(n);
    throw new VbRuntimeError(13);
  }
  if (v === EMPTY) return new VbDate(0);
  if (v === NULL) throw new VbRuntimeError(94);
  throw new VbRuntimeError(13);
}

export function toInt(v: any, min: number, max: number): number {
  const n = bankersRound(toNumber(v));
  if (n < min || n > max) throw new VbRuntimeError(6);
  return n;
}

/** Coerce a value for assignment to a variable of the given declared type. */
export function coerce(v: any, type: string, fixedLen?: number): any {
  switch (type) {
    case 'variant': case '':
      return v;
    case 'integer': return toInt(v, -32768, 32767);
    case 'long': case 'longptr': return toInt(v, -2147483648, 2147483647);
    case 'longlong': return toInt(v, -9.2e18, 9.2e18);
    case 'byte': return toInt(v, 0, 255);
    case 'single': return Math.fround(toNumber(v));
    case 'double': case 'decimal': return toNumber(v);
    case 'currency': return Math.round(toNumber(v) * 10000) / 10000;
    case 'string': {
      const s = toStr(v);
      if (fixedLen) return s.length >= fixedLen ? s.slice(0, fixedLen) : s + ' '.repeat(fixedLen - s.length);
      return s;
    }
    case 'boolean': return toBool(v);
    case 'date': return toDate(v);
    default:
      return v;
  }
}

export function isNumericValue(v: any): boolean {
  v = deobj(v);
  if (typeof v === 'number' || typeof v === 'boolean') return true;
  if (v === EMPTY) return true;
  if (typeof v === 'string') return parseNumberString(v) !== null;
  return false;
}

export function typeName(v: any): string {
  if (v === EMPTY) return 'Empty';
  if (v === NULL) return 'Null';
  if (v === MISSING) return 'Error';
  if (v === null || v === undefined) return 'Nothing';
  if (typeof v === 'string') return 'String';
  if (typeof v === 'boolean') return 'Boolean';
  if (typeof v === 'number') {
    if (Number.isInteger(v) && v >= -32768 && v <= 32767) return 'Integer';
    if (Number.isInteger(v) && v >= -2147483648 && v <= 2147483647) return 'Long';
    return 'Double';
  }
  if (v instanceof VbDate) return 'Date';
  if (v instanceof VbErrorValue) return 'Error';
  if (v instanceof VbArray) return (v.elemType === 'variant' ? 'Variant' : capitalize(v.elemType)) + '()';
  if (v instanceof VbRecord) return v.typeName;
  if (typeof v.$typeName === 'function') return v.$typeName();
  if (v.className) return v.className;
  return 'Object';
}

export function capitalize(s: string) { return s ? s[0].toUpperCase() + s.slice(1) : s; }

export function varType(v: any): number {
  if (v === EMPTY) return 0;
  if (v === NULL) return 1;
  if (v === MISSING || v instanceof VbErrorValue) return 10;
  if (v instanceof VbArray) {
    const map: Record<string, number> = { integer: 2, long: 3, single: 4, double: 5, currency: 6, date: 7, string: 8, boolean: 11, variant: 12, byte: 17 };
    return 8192 + (map[v.elemType] ?? 12);
  }
  const t = typeName(v);
  const map: Record<string, number> = { Integer: 2, Long: 3, Single: 4, Double: 5, Currency: 6, Date: 7, String: 8, Boolean: 11, Byte: 17 };
  if (map[t] !== undefined) return map[t];
  if (v instanceof VbRecord) return 36;
  return 9;
}

// ------------------------------------------------------------------ operators

export interface CompareOpts { text: boolean }

function strCompare(a: string, b: string, text: boolean): number {
  if (text) {
    const r = a.localeCompare(b, LOCALE.tag, { sensitivity: 'accent' });
    return r < 0 ? -1 : r > 0 ? 1 : 0;
  }
  return a < b ? -1 : a > b ? 1 : 0;
}

export function compareValues(a: any, b: any, text = false): number | null {
  a = deobj(a); b = deobj(b);
  if (a === NULL || b === NULL) return null;
  if (a === MISSING) a = EMPTY;
  if (b === MISSING) b = EMPTY;
  const isNum = (x: any) => typeof x === 'number' || typeof x === 'boolean' || x instanceof VbDate;
  if (typeof a === 'string' && typeof b === 'string') return strCompare(a, b, text);
  if (a === EMPTY && b === EMPTY) return 0;
  if (typeof a === 'string' && b === EMPTY) return strCompare(a, '', text);
  if (a === EMPTY && typeof b === 'string') return strCompare('', b, text);
  if ((isNum(a) || a === EMPTY) && (isNum(b) || b === EMPTY)) {
    const x = toNumber(a), y = toNumber(b);
    return x < y ? -1 : x > y ? 1 : 0;
  }
  if (typeof a === 'string' && isNum(b)) {
    const n = parseNumberString(a) ?? (b instanceof VbDate ? parseDateString(a)?.v ?? null : null);
    if (n === null) throw new VbRuntimeError(13);
    const y = toNumber(b);
    return n < y ? -1 : n > y ? 1 : 0;
  }
  if (isNum(a) && typeof b === 'string') {
    const r = compareValues(b, a, text);
    return r === null ? null : -r;
  }
  throw new VbRuntimeError(13);
}

export function likeMatch(s: string, pattern: string, text: boolean): boolean {
  let re = '';
  for (let i = 0; i < pattern.length; i++) {
    const c = pattern[i];
    if (c === '?') re += '.';
    else if (c === '*') re += '[\\s\\S]*';
    else if (c === '#') re += '\\d';
    else if (c === '[') {
      const end = pattern.indexOf(']', i + 1);
      if (end < 0) throw new VbRuntimeError(93);
      let cls = pattern.slice(i + 1, end);
      if (cls.startsWith('!')) cls = '^' + cls.slice(1);
      re += '[' + cls.replace(/\\/g, '\\\\').replace(/\]/g, '\\]') + ']';
      i = end;
    } else re += c.replace(/[.*+?^${}()|[\]\\\/]/g, '\\$&');
  }
  return new RegExp('^' + re + '$', text ? 'iu' : 'u').test(s);
}

function bothBool(a: any, b: any) { return typeof a === 'boolean' && typeof b === 'boolean'; }

function toLong(v: any): number {
  const n = bankersRound(toNumber(v));
  return n | 0;
}

export function binaryOp(op: string, a: any, b: any, text = false): any {
  switch (op) {
    case '&': {
      a = deobj(a); b = deobj(b);
      if (a === NULL && b === NULL) return NULL;
      return (a === NULL ? '' : toStr(a)) + (b === NULL ? '' : toStr(b));
    }
    case '+': {
      a = deobj(a); b = deobj(b);
      if (a === NULL || b === NULL) return NULL;
      if (typeof a === 'string' && typeof b === 'string') return a + b;
      if (typeof a === 'string' && b === EMPTY) return a;
      if (a === EMPTY && typeof b === 'string') return b;
      if (a instanceof VbDate || b instanceof VbDate) return new VbDate(toNumber(a) + toNumber(b));
      return toNumber(a) + toNumber(b);
    }
    case '-': {
      a = deobj(a); b = deobj(b);
      if (a === NULL || b === NULL) return NULL;
      if (a instanceof VbDate && b instanceof VbDate) return a.v - b.v;
      if (a instanceof VbDate) return new VbDate(a.v - toNumber(b));
      return toNumber(a) - toNumber(b);
    }
    case '*': if (deobj(a) === NULL || deobj(b) === NULL) return NULL; return toNumber(a) * toNumber(b);
    case '/': {
      if (deobj(a) === NULL || deobj(b) === NULL) return NULL;
      const y = toNumber(b);
      if (y === 0) throw new VbRuntimeError(toNumber(a) === 0 ? 6 : 11);
      return toNumber(a) / y;
    }
    case '\\': {
      if (deobj(a) === NULL || deobj(b) === NULL) return NULL;
      const y = bankersRound(toNumber(b));
      if (y === 0) throw new VbRuntimeError(11);
      return Math.trunc(bankersRound(toNumber(a)) / y);
    }
    case 'mod': {
      if (deobj(a) === NULL || deobj(b) === NULL) return NULL;
      const y = bankersRound(toNumber(b));
      if (y === 0) throw new VbRuntimeError(11);
      const r = bankersRound(toNumber(a)) % y;
      return Object.is(r, -0) ? 0 : r;
    }
    case '^': {
      const x = toNumber(a), y = toNumber(b);
      if (x < 0 && !Number.isInteger(y)) throw new VbRuntimeError(5);
      return Math.pow(x, y);
    }
    case '=': case '<>': case '<': case '>': case '<=': case '>=': {
      const c = compareValues(a, b, text);
      if (c === null) return NULL;
      switch (op) {
        case '=': return c === 0;
        case '<>': return c !== 0;
        case '<': return c < 0;
        case '>': return c > 0;
        case '<=': return c <= 0;
        default: return c >= 0;
      }
    }
    case 'like': {
      a = deobj(a); b = deobj(b);
      if (a === NULL || b === NULL) return NULL;
      return likeMatch(toStr(a), toStr(b), text);
    }
    case 'is': {
      if (!isObjectValue(a) || !isObjectValue(b)) throw new VbRuntimeError(424);
      const ua = a && a.$identity ? a.$identity() : a;
      const ub = b && b.$identity ? b.$identity() : b;
      return ua === ub;
    }
    case 'and': {
      a = deobj(a); b = deobj(b);
      if (a === NULL || b === NULL) { if (a === false || b === false) return false; return NULL; }
      if (bothBool(a, b)) return a && b;
      return toLong(a) & toLong(b);
    }
    case 'or': {
      a = deobj(a); b = deobj(b);
      if (a === NULL || b === NULL) { if (a === true || b === true) return true; return NULL; }
      if (bothBool(a, b)) return a || b;
      return toLong(a) | toLong(b);
    }
    case 'xor': {
      a = deobj(a); b = deobj(b);
      if (a === NULL || b === NULL) return NULL;
      if (bothBool(a, b)) return a !== b;
      return toLong(a) ^ toLong(b);
    }
    case 'eqv': {
      a = deobj(a); b = deobj(b);
      if (bothBool(a, b)) return a === b;
      return ~(toLong(a) ^ toLong(b));
    }
    case 'imp': {
      a = deobj(a); b = deobj(b);
      if (bothBool(a, b)) return !a || b;
      return ~toLong(a) | toLong(b);
    }
  }
  throw new VbRuntimeError(5, 'Unknown operator ' + op);
}

export function unaryOp(op: string, a: any): any {
  a = deobj(a);
  if (op === '-') {
    if (a === NULL) return NULL;
    if (a instanceof VbDate) return new VbDate(-a.v);
    return -toNumber(a);
  }
  if (op === 'not') {
    if (a === NULL) return NULL;
    if (typeof a === 'boolean') return !a;
    return ~toLong(a);
  }
  throw new VbRuntimeError(5);
}
