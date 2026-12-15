/**
 * VBA Format() and friends (FormatNumber, FormatCurrency, FormatPercent, FormatDateTime).
 * Locale-aware: decimal/group separators, month/day names and AM/PM come from the VbLocale.
 */
import {
  VbLocale, LOCALE, VbDate, dateParts, toNumber, toStr, deobj, EMPTY, NULL, numberToString, formatDateDefault,
  shortDate, longTime, parseDateString, parseNumberString, bankersRound, VbRuntimeError,
} from './values';

function isDateLike(v: any): boolean { return v instanceof VbDate; }

const NAMED_NUMBER: Record<string, string> = {
  'general number': 'G', currency: 'C', fixed: 'F', standard: 'S', percent: 'P', scientific: 'E',
  'yes/no': 'YN', 'true/false': 'TF', 'on/off': 'OO',
};
const NAMED_DATE = new Set(['general date', 'long date', 'medium date', 'short date', 'long time', 'medium time', 'short time']);

export function vbFormat(value: any, fmt: string = '', firstDayOfWeek = 1, loc: VbLocale = LOCALE): string {
  let v = deobj(value);
  if (v === NULL) return '';
  if (v === EMPTY && !fmt) return '';
  const lf = fmt.toLowerCase();
  if (!fmt) {
    if (typeof v === 'number') return numberToString(v, loc);
    return toStr(v);
  }
  if (NAMED_DATE.has(lf)) {
    const d = toDateLoose(v, loc);
    if (!d) return toStr(v);
    return namedDate(d, lf, loc);
  }
  if (NAMED_NUMBER[lf]) {
    if (typeof v === 'string') {
      const n = parseNumberString(v, loc);
      if (n === null) return v;
      v = n;
    }
    const n = v === EMPTY ? 0 : toNumber(v);
    switch (NAMED_NUMBER[lf]) {
      case 'G': return numberToString(n, loc);
      case 'C': return formatCurrency(n, 2, true, true, true, loc);
      case 'F': return fixed(n, 2, false, loc);
      case 'S': return fixed(n, 2, true, loc);
      case 'P': return fixed(n * 100, 2, false, loc) + '%';
      case 'E': return sci(n, '0.00E+00', loc);
      case 'YN': return n !== 0 ? 'Yes' : 'No';
      case 'TF': return n !== 0 ? 'True' : 'False';
      case 'OO': return n !== 0 ? 'On' : 'Off';
    }
  }
  // decide date vs number vs string format
  if (isDateFormat(fmt)) {
    const d = toDateLoose(v, loc);
    if (d) return formatDate(d, fmt, firstDayOfWeek, loc);
    return toStr(v);
  }
  if (/^[@&<>!]+/.test(fmt) || (/[@&]/.test(fmt) && !/[0#]/.test(fmt))) return formatString(toStr(v), fmt);
  let n: number | null = null;
  if (typeof v === 'number') n = v;
  else if (typeof v === 'boolean') n = v ? -1 : 0;
  else if (v instanceof VbDate) n = v.v;
  else if (v === EMPTY) n = 0;
  else if (typeof v === 'string') n = parseNumberString(v, loc);
  if (n === null) return typeof v === 'string' ? v : toStr(v);
  return formatNumberPattern(n, fmt, loc, v === EMPTY);
}

function toDateLoose(v: any, loc: VbLocale): VbDate | null {
  if (v instanceof VbDate) return v;
  if (typeof v === 'number') return new VbDate(v);
  if (typeof v === 'string') {
    const d = parseDateString(v, loc);
    if (d) return d;
    const n = parseNumberString(v, loc);
    return n === null ? null : new VbDate(n);
  }
  if (v === EMPTY) return new VbDate(0);
  return null;
}

function namedDate(d: VbDate, name: string, loc: VbLocale): string {
  const p = dateParts(d);
  switch (name) {
    case 'general date': return formatDateDefault(d, loc);
    case 'long date': return longDate(p, loc);
    case 'medium date': return `${String(p.day).padStart(2, '0')}-${loc.monthAbbr[p.month - 1]}-${String(p.year % 100).padStart(2, '0')}`;
    case 'short date': return shortDate(p, loc);
    case 'long time': return longTime(p, loc);
    case 'medium time': {
      const h = p.hour % 12 === 0 ? 12 : p.hour % 12;
      return `${String(h).padStart(2, '0')}:${String(p.minute).padStart(2, '0')} ${p.hour < 12 ? loc.am : loc.pm}`;
    }
    case 'short time': return `${String(p.hour).padStart(2, '0')}:${String(p.minute).padStart(2, '0')}`;
  }
  return formatDateDefault(d, loc);
}

export function longDate(p: ReturnType<typeof dateParts>, loc: VbLocale): string {
  try {
    return new Intl.DateTimeFormat(loc.tag, { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric', timeZone: 'UTC' }).format(new Date(Date.UTC(p.year, p.month - 1, p.day)));
  } catch {
    return `${loc.dayNames[p.weekday]}, ${loc.monthNames[p.month - 1]} ${p.day}, ${p.year}`;
  }
}

function isDateFormat(fmt: string): boolean {
  // strip literals
  const s = fmt.replace(/"[^"]*"/g, '').replace(/\\./g, '');
  if (/[0#]/.test(s) && !/[dmyhnsqw]/i.test(s.replace(/e[+-]/gi, ''))) return false;
  return /[dmyhnswq]|am\/pm|a\/p|ttttt|c/i.test(s) && !/[0#]/.test(s);
}

function formatDate(d: VbDate, fmt: string, firstDay: number, loc: VbLocale): string {
  const p = dateParts(d);
  const hasAmPm = /am\/pm|a\/p|ampm/i.test(fmt);
  let out = '';
  let i = 0;
  let lastWasHour = false;
  const tokens: { t: string; lit?: boolean }[] = [];
  while (i < fmt.length) {
    const c = fmt[i];
    if (c === '"') {
      const end = fmt.indexOf('"', i + 1);
      tokens.push({ t: fmt.slice(i + 1, end < 0 ? fmt.length : end), lit: true });
      i = end < 0 ? fmt.length : end + 1;
      continue;
    }
    if (c === '\\') { tokens.push({ t: fmt[i + 1] || '', lit: true }); i += 2; continue; }
    const rest = fmt.slice(i);
    const m = /^(am\/pm|a\/p|ampm|ttttt|dddddd|ddddd|dddd|ddd|dd|d|ww|w|mmmm|mmm|mm|m|q|yyyy|yy|y|hh|h|nn|n|ss|s|c|\/|:)/i.exec(rest);
    if (m) { tokens.push({ t: m[1] }); i += m[1].length; continue; }
    tokens.push({ t: c, lit: true });
    i++;
  }
  // m after h (or before s) means minutes
  for (let k = 0; k < tokens.length; k++) {
    const t = tokens[k];
    if (t.lit) continue;
    const l = t.t.toLowerCase();
    if (l === 'm' || l === 'mm') {
      let prev = k - 1;
      while (prev >= 0 && (tokens[prev].lit || tokens[prev].t === ':')) prev--;
      let next = k + 1;
      while (next < tokens.length && (tokens[next].lit || tokens[next].t === ':')) next++;
      const pv = prev >= 0 ? tokens[prev].t.toLowerCase() : '';
      const nv = next < tokens.length ? tokens[next].t.toLowerCase() : '';
      if (pv === 'h' || pv === 'hh' || nv === 's' || nv === 'ss') t.t = l === 'm' ? 'n' : 'nn';
    }
  }
  const hour12 = (h: number) => (h % 12 === 0 ? 12 : h % 12);
  for (const tk of tokens) {
    if (tk.lit) { out += tk.t; continue; }
    const t = tk.t;
    const l = t.toLowerCase();
    switch (l) {
      case '/': out += loc.dateSep; break;
      case ':': out += ':'; break;
      case 'd': out += p.day; break;
      case 'dd': out += String(p.day).padStart(2, '0'); break;
      case 'ddd': out += loc.dayAbbr[p.weekday]; break;
      case 'dddd': out += loc.dayNames[p.weekday]; break;
      case 'ddddd': out += shortDate(p, loc); break;
      case 'dddddd': out += longDate(p, loc); break;
      case 'w': out += ((p.weekday - (firstDay - 1) + 7) % 7) + 1; break;
      case 'ww': {
        const jan1 = new Date(Date.UTC(p.year, 0, 1));
        const doy = Math.round((Date.UTC(p.year, p.month - 1, p.day) - jan1.getTime()) / 86400000);
        const off = (jan1.getUTCDay() - (firstDay - 1) + 7) % 7;
        out += Math.floor((doy + off) / 7) + 1;
        break;
      }
      case 'm': out += p.month; break;
      case 'mm': out += String(p.month).padStart(2, '0'); break;
      case 'mmm': out += loc.monthAbbr[p.month - 1]; break;
      case 'mmmm': out += loc.monthNames[p.month - 1]; break;
      case 'q': out += Math.floor((p.month - 1) / 3) + 1; break;
      case 'y': {
        const doy = Math.round((Date.UTC(p.year, p.month - 1, p.day) - Date.UTC(p.year, 0, 1)) / 86400000) + 1;
        out += doy;
        break;
      }
      case 'yy': out += String(p.year % 100).padStart(2, '0'); break;
      case 'yyyy': out += String(p.year).padStart(4, '0'); break;
      case 'h': out += hasAmPm ? hour12(p.hour) : p.hour; break;
      case 'hh': out += String(hasAmPm ? hour12(p.hour) : p.hour).padStart(2, '0'); break;
      case 'n': out += p.minute; break;
      case 'nn': out += String(p.minute).padStart(2, '0'); break;
      case 's': out += p.second; break;
      case 'ss': out += String(p.second).padStart(2, '0'); break;
      case 'ttttt': out += longTime(p, loc); break;
      case 'c': out += formatDateDefault(d, loc); break;
      case 'am/pm': out += t === 'AM/PM' ? (p.hour < 12 ? 'AM' : 'PM') : t === 'am/pm' ? (p.hour < 12 ? 'am' : 'pm') : (p.hour < 12 ? 'AM' : 'PM'); break;
      case 'a/p': out += t[0] === 'A' ? (p.hour < 12 ? 'A' : 'P') : (p.hour < 12 ? 'a' : 'p'); break;
      case 'ampm': out += p.hour < 12 ? loc.am : loc.pm; break;
      default: out += t;
    }
    lastWasHour = l === 'h' || l === 'hh';
  }
  void lastWasHour;
  return out;
}

function formatString(s: string, fmt: string): string {
  let upper: boolean | null = null;
  let f = fmt;
  if (f.startsWith('<')) { upper = false; f = f.slice(1); }
  else if (f.startsWith('>')) { upper = true; f = f.slice(1); }
  let leftToRight = false;
  if (f.startsWith('!')) { leftToRight = true; f = f.slice(1); }
  if (upper === true) s = s.toUpperCase();
  if (upper === false) s = s.toLowerCase();
  const slots = [...f].filter((c) => c === '@' || c === '&').length;
  if (!slots) return s;
  const chars = [...s];
  let out = '';
  if (!leftToRight) {
    // fill from right
    let si = chars.length - 1;
    const res: string[] = [];
    for (let i = f.length - 1; i >= 0; i--) {
      const c = f[i];
      if (c === '@') res.unshift(si >= 0 ? chars[si--] : ' ');
      else if (c === '&') res.unshift(si >= 0 ? chars[si--] : '');
      else res.unshift(c);
    }
    out = (si >= 0 ? chars.slice(0, si + 1).join('') : '') + res.join('');
  } else {
    let si = 0;
    for (const c of f) {
      if (c === '@') out += si < chars.length ? chars[si++] : ' ';
      else if (c === '&') out += si < chars.length ? chars[si++] : '';
      else out += c;
    }
    if (si < chars.length) out += chars.slice(si).join('');
  }
  return out;
}

function splitSections(fmt: string): string[] {
  const out: string[] = [];
  let cur = '';
  let inq = false;
  for (let i = 0; i < fmt.length; i++) {
    const c = fmt[i];
    if (c === '"') inq = !inq;
    if (c === '\\' && !inq) { cur += c + (fmt[i + 1] || ''); i++; continue; }
    if (c === ';' && !inq) { out.push(cur); cur = ''; continue; }
    cur += c;
  }
  out.push(cur);
  return out;
}

function formatNumberPattern(n: number, fmt: string, loc: VbLocale, isEmpty = false): string {
  const secs = splitSections(fmt);
  let sec = secs[0];
  let neg = false;
  if (n < 0 && secs.length > 1 && secs[1] !== '') { sec = secs[1]; neg = true; n = -n; }
  else if (n === 0 && secs.length > 2 && secs[2] !== '') { sec = secs[2]; }
  if (isEmpty && secs.length > 3) return literalOnly(secs[3]);
  const r = applyNumberSection(Math.abs(n), sec, loc);
  if (n < 0 && !neg) {
    // a negative number formatted by a positive section gets a leading minus unless it rounds to zero
    if (/[1-9]/.test(r)) return '-' + r;
    return r;
  }
  return r;
}

function literalOnly(s: string): string {
  return s.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1');
}

function applyNumberSection(n: number, sec: string, loc: VbLocale): string {
  if (!sec) return '';
  // tokenise
  type Tok = { k: 'd'; c: string } | { k: 'lit'; s: string } | { k: 'dec' } | { k: 'grp' } | { k: 'pct' } | { k: 'exp'; s: string };
  const toks: Tok[] = [];
  for (let i = 0; i < sec.length; i++) {
    const c = sec[i];
    if (c === '"') { const e = sec.indexOf('"', i + 1); toks.push({ k: 'lit', s: sec.slice(i + 1, e < 0 ? sec.length : e) }); i = e < 0 ? sec.length : e; continue; }
    if (c === '\\') { toks.push({ k: 'lit', s: sec[i + 1] || '' }); i++; continue; }
    if (c === '0' || c === '#' || c === '?') { toks.push({ k: 'd', c }); continue; }
    if (c === '.') { toks.push({ k: 'dec' }); continue; }
    if (c === ',') { toks.push({ k: 'grp' }); continue; }
    if (c === '%') { toks.push({ k: 'pct' }); continue; }
    if ((c === 'E' || c === 'e') && (sec[i + 1] === '+' || sec[i + 1] === '-')) { toks.push({ k: 'exp', s: sec.slice(i, i + 2) }); i++; continue; }
    if (c === '*' || c === '_') { i++; continue; }
    toks.push({ k: 'lit', s: c });
  }
  const hasDigits = toks.some((t) => t.k === 'd');
  if (!hasDigits) return toks.map((t) => (t.k === 'lit' ? t.s : t.k === 'pct' ? '%' : t.k === 'dec' ? loc.decimal : t.k === 'grp' ? loc.group : '')).join('');
  if (toks.some((t) => t.k === 'pct')) n *= 100;
  const decIdx = toks.findIndex((t) => t.k === 'dec');
  const expIdx = toks.findIndex((t) => t.k === 'exp');
  const intEnd = decIdx >= 0 ? decIdx : expIdx >= 0 ? expIdx : toks.length;
  // scaling commas: commas immediately left of the decimal point (or end) divide by 1000
  let scale = 0;
  let intToks: Tok[];
  {
    let j = intEnd - 1;
    while (j >= 0 && toks[j].k === 'lit') j--;
    const litStart = j + 1;
    while (j >= 0 && toks[j].k === 'grp') { scale++; j--; }
    intToks = scale ? [...toks.slice(0, j + 1), ...toks.slice(litStart, intEnd)] : toks.slice(0, intEnd);
  }
  const useGroup = intToks.some((t, i) => t.k === 'grp' && intToks.slice(0, i).some((x) => x.k === 'd') && intToks.slice(i + 1).some((x) => x.k === 'd'));
  n = n / Math.pow(1000, scale);
  const fracToks = decIdx >= 0 ? toks.slice(decIdx + 1, expIdx >= 0 ? expIdx : toks.length) : [];
  const fracDigits = fracToks.filter((t) => t.k === 'd').length;
  const fracReq = fracToks.filter((t) => t.k === 'd' && t.c === '0').length;
  let expStr = '';
  if (expIdx >= 0) {
    const expDigitToks = toks.slice(expIdx + 1).filter((t) => t.k === 'd');
    let e = n === 0 ? 0 : Math.floor(Math.log10(n));
    const intDigitCount = Math.max(1, intToks.filter((t) => t.k === 'd').length);
    e = e - (intDigitCount - 1);
    let mant = n / Math.pow(10, e);
    mant = roundHalfAway(mant, fracDigits);
    if (mant >= Math.pow(10, intDigitCount)) { mant /= 10; e++; }
    n = mant;
    const es = String(Math.abs(e)).padStart(Math.max(1, expDigitToks.filter((t) => t.c === '0').length), '0');
    const expTok = toks[expIdx] as any;
    expStr = expTok.s[0] + (e < 0 ? '-' : expTok.s[1] === '+' ? '+' : '') + es;
  }
  const rounded = roundHalfAway(n, fracDigits);
  let [ip, fp = ''] = rounded.toFixed(fracDigits).split('.');
  if (ip === '0') ip = '';
  // fraction: trim optional trailing digits
  if (fracDigits) {
    let fchars = fp.split('');
    while (fchars.length > fracReq && fchars[fchars.length - 1] === '0') fchars.pop();
    fp = fchars.join('');
  }
  // integer part: fill digit placeholders right to left
  const intDigitToks = intToks.filter((t) => t.k === 'd') as { k: 'd'; c: string }[];
  const minInt = (() => { const i = intDigitToks.findIndex((t) => t.c === '0'); return i < 0 ? 0 : intDigitToks.length - i; })();
  const digits = ip.padStart(minInt, '0');
  let out = '';
  const litOf = (t: Tok) => (t.k === 'lit' ? t.s : t.k === 'pct' ? '%' : '');
  const firstD = intToks.findIndex((t) => t.k === 'd');
  const lastD = intToks.length - 1 - [...intToks].reverse().findIndex((t) => t.k === 'd');
  if (firstD < 0) {
    out = intToks.map(litOf).join('');
  } else if (useGroup) {
    const grouped = digits.replace(/\B(?=(\d{3})+(?!\d))/g, loc.group);
    out = intToks.slice(0, firstD).map(litOf).join('') + grouped + intToks.slice(lastD + 1).map(litOf).join('');
  } else {
    const parts: string[] = [];
    let di = digits.length - 1;
    for (let k = intToks.length - 1; k >= 0; k--) {
      const t = intToks[k];
      if (t.k === 'd') {
        if (k === firstD) { parts.unshift(di >= 0 ? digits.slice(0, di + 1) : t.c === '?' ? ' ' : ''); di = -1; }
        else if (di >= 0) parts.unshift(digits[di--]);
        else if (t.c === '?') parts.unshift(' ');
      } else parts.unshift(litOf(t));
    }
    out = parts.join('');
  }
  if (decIdx >= 0) {
    let fo = '';
    let fi = 0;
    for (const t of fracToks) {
      if (t.k === 'd') {
        if (fi < fp.length) fo += fp[fi++];
        else if (t.c === '?') fo += ' ';
      } else if (t.k === 'lit') fo += t.s;
      else if (t.k === 'pct') fo += '%';
    }
    if (fp.length || fracReq || fracToks.some((t) => t.k === 'd' && t.c === '?')) out += loc.decimal + fo;
    else out += loc.decimal + fo; // VBA keeps the decimal separator for "#.##" → "5."
  }
  if (expIdx >= 0) {
    out += expStr;
    for (const t of toks.slice(expIdx + 1)) if (t.k === 'lit') out += t.s;
  }
  return out;
}

function roundHalfAway(n: number, digits: number): number {
  const f = Math.pow(10, digits);
  const y = Math.abs(n) * f;
  const r = Math.floor(y + 0.5 + 1e-9);
  return (Math.sign(n) || 1) * r / f;
}

function fixed(n: number, digits: number, group: boolean, loc: VbLocale): string {
  const neg = n < 0;
  const r = roundHalfAway(Math.abs(n), digits);
  let [ip, fp] = r.toFixed(digits).split('.');
  if (group) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, loc.group);
  const s = fp !== undefined ? ip + loc.decimal + fp : ip;
  return (neg && /[1-9]/.test(s) ? '-' : '') + s;
}

function sci(n: number, fmt: string, loc: VbLocale): string { return applyNumberSection(Math.abs(n), fmt, loc).replace(/^/, n < 0 ? '-' : ''); }

/** tristate: -1 true, 0 false, -2 use default. */
export function formatNumberFn(n: number, digits = -1, leadingZero = -2, parensNeg = -2, group = -2, loc: VbLocale = LOCALE): string {
  if (digits < 0) digits = 2;
  const neg = n < 0;
  const r = roundHalfAway(Math.abs(n), digits);
  let [ip, fp] = r.toFixed(digits).split('.');
  if (group !== 0) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, loc.group);
  if (ip === '0' && leadingZero === 0 && digits > 0) ip = '';
  let s = fp !== undefined ? ip + loc.decimal + fp : ip;
  if (neg && /[1-9]/.test(s)) s = parensNeg === -1 ? `(${s})` : '-' + s;
  return s;
}

export function formatCurrency(n: number, digits = -1, leadingZero = true, parensNeg = false, group = true, loc: VbLocale = LOCALE): string {
  const neg = n < 0;
  let s = formatNumberFn(Math.abs(n), digits < 0 ? 2 : digits, leadingZero ? -1 : 0, 0, group ? -1 : 0, loc);
  s = loc.currencyAfter ? `${s} ${loc.currency}` : `${loc.currency}${s}`;
  if (neg && /[1-9]/.test(s)) s = parensNeg ? `(${s})` : '-' + s;
  return s;
}

export function formatPercent(n: number, digits = -1, leadingZero = -2, parensNeg = -2, group = -2, loc: VbLocale = LOCALE): string {
  return formatNumberFn(n * 100, digits, leadingZero, parensNeg, group, loc) + '%';
}

export function formatDateTime(v: any, named = 0, loc: VbLocale = LOCALE): string {
  const d = toDateLoose(deobj(v), loc);
  if (!d) throw new VbRuntimeError(13);
  const p = dateParts(d);
  switch (named) {
    case 1: return longDate(p, loc);
    case 2: return shortDate(p, loc);
    case 3: return longTime(p, loc);
    case 4: return `${String(p.hour).padStart(2, '0')}:${String(p.minute).padStart(2, '0')}`;
    default: return formatDateDefault(d, loc);
  }
}

export { bankersRound };
