/**
 * Find / Replacement objects with Word's search semantics: special characters (^p, ^t, ^#,
 * ^& …), Word wildcards (?, *, @, {n,m}, [!a-z], <, >, \1), whole words, case, formatting,
 * wrapping, and the "continue after the last hit" behaviour of repeated Execute calls.
 */
import { Node as PMNode } from 'prosemirror-model';
import { ComObject, defineMembers, rw, ro, method, Args } from '../vba/com';
import { toBool, toNumber, toStr, deobj, VbRuntimeError, MISSING } from '../vba/values';
import { schema } from '../model/schema';
import type { StyleSheet, StyleDef } from '../model/styles';
import { Story, TextMap, LivePos } from './story';
import { deletionOps, applyDeletions, insertText, marksForReplace } from './edit';
import { FontObj, FontTarget, effectiveRun, ParagraphFormatObj, ParaTarget, applyRunMark, eachPara } from './format';
import { UNDEFINED, COLOR_INDEX_HIGHLIGHT } from './constants';

// ------------------------------------------------------------------ pattern conversion

const WORDCH = '[\\p{L}\\p{N}_]';

function escapeRe(s: string) { return s.replace(/[.*+?^${}()|[\]\\\/]/g, '\\$&'); }

/** Character produced by a ^ code, or null when the code is a pattern class. */
function caretChar(code: string): string | null {
  switch (code) {
    case 'p': return '\r';
    case 't': return '\t';
    case 'l': return '\x0b';
    case 'm': return '\x0c';
    case 'n': return '\x0e';
    case 's': return ' ';
    case '~': return '‑';
    case '-': return '­';
    case '+': return '—';
    case '=': return '–';
    case '^': return '^';
    case 'f': case '2': return '\x02';
    case 'e': return '\x02';
    case 'g': case '1': return '\x01';
    case 'd': case '19': case '21': return '\x13';
    case 'b': return '\x0c';
    case 'a': return '\x05';
  }
  return null;
}

/** Convert a non-wildcard Word find string to a regex source. */
export function plainToRegex(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (c === '^' && i + 1 < text.length) {
      const n = text[i + 1];
      i++;
      if (n === '?') { out += '[^\\r\\x07]'; continue; }
      if (n === '#') { out += '\\p{Nd}'; continue; }
      if (n === '$') { out += '\\p{L}'; continue; }
      if (n === 'w') { out += '[ \\t\\u00a0]+'; continue; }
      if (n === '0' || /\d/.test(n)) {
        const m = /^\d{1,3}/.exec(text.slice(i + (n === '0' ? 1 : 0)));
        if (m) { out += escapeRe(String.fromCharCode(parseInt(m[0], 10))); i += m[0].length - (n === '0' ? 0 : 1); continue; }
      }
      if (n === 'u') {
        const m = /^\d{1,5}/.exec(text.slice(i + 1));
        if (m) { out += escapeRe(String.fromCharCode(parseInt(m[0], 10))); i += m[0].length; continue; }
      }
      const ch = caretChar(n);
      if (ch !== null) { out += escapeRe(ch); continue; }
      throw new VbRuntimeError(5560, `"^${n}" is not a valid special character for the Find What box.`);
    }
    if (c === '\r' || c === '\n') { out += '\\r'; if (c === '\r' && text[i + 1] === '\n') i++; continue; }
    if (c === '"') { out += '["“”„]'; continue; }
    if (c === "'") { out += "['‘’]"; continue; }
    out += escapeRe(c);
  }
  return out;
}

/** Convert a Word wildcard pattern to a regex source. */
export function wildcardToRegex(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    switch (c) {
      case '?': out += '[\\s\\S]'; break;
      case '*': out += '[\\s\\S]*?'; break;
      case '@': out += '+'; break;
      case '<': out += `(?<!${WORDCH})(?=${WORDCH})`; break;
      case '>': out += `(?<=${WORDCH})(?!${WORDCH})`; break;
      case '(': case ')': out += c; break;
      case '{': {
        const end = text.indexOf('}', i);
        if (end < 0) throw new VbRuntimeError(5560, 'The Find What text contains a Pattern Match expression which is not valid.');
        const body = text.slice(i + 1, end).replace(/;/g, ',');
        if (!/^\d*(,\d*)?$/.test(body)) throw new VbRuntimeError(5560, 'The Find What text contains a Pattern Match expression which is not valid.');
        out += '{' + (body.startsWith(',') ? '0' + body : body) + '}';
        i = end;
        break;
      }
      case '[': {
        const end = text.indexOf(']', i + 2);
        if (end < 0) throw new VbRuntimeError(5560, 'The Find What text contains a Pattern Match expression which is not valid.');
        let body = text.slice(i + 1, end);
        let neg = false;
        if (body.startsWith('!')) { neg = true; body = body.slice(1); }
        let cls = '';
        for (let k = 0; k < body.length; k++) {
          const b = body[k];
          if (b === '\\' && k + 1 < body.length) { cls += escapeRe(body[++k]); continue; }
          if (b === '^' && k + 1 < body.length) {
            const n = body[++k];
            if (/\d/.test(n)) {
              const m = /^\d{1,5}/.exec(body.slice(k));
              cls += escapeRe(String.fromCharCode(parseInt(m![0], 10)));
              k += m![0].length - 1;
              continue;
            }
            const ch = caretChar(n);
            cls += escapeRe(ch ?? n);
            continue;
          }
          cls += b === '-' ? '-' : escapeRe(b);
        }
        out += '[' + (neg ? '^' : '') + cls + ']';
        i = end;
        break;
      }
      case '\\': {
        const n = text[i + 1];
        if (n !== undefined) { out += escapeRe(n); i++; } else out += '\\\\';
        break;
      }
      case '^': {
        const n = text[i + 1];
        if (n === undefined) { out += '\\^'; break; }
        if (/\d/.test(n)) {
          const m = /^\d{1,5}/.exec(text.slice(i + 1))!;
          out += escapeRe(String.fromCharCode(parseInt(m[0], 10)));
          i += m[0].length;
          break;
        }
        const ch = caretChar(n);
        if (ch === null) throw new VbRuntimeError(5560, `"^${n}" is not a valid special character for the Find What box or is not supported when the Use Wildcards check box is selected.`);
        out += escapeRe(ch);
        i++;
        break;
      }
      case '\r': case '\n': out += '\\r'; if (c === '\r' && text[i + 1] === '\n') i++; break;
      default: out += escapeRe(c);
    }
  }
  return out;
}

/** Expand a replacement string for one hit. */
export function expandReplacement(rep: string, m: RegExpExecArray, wildcards: boolean, clipboard: string): string {
  let out = '';
  for (let i = 0; i < rep.length; i++) {
    const c = rep[i];
    if (c === '\\' && wildcards && i + 1 < rep.length) {
      const n = rep[i + 1];
      if (/[1-9]/.test(n)) { out += m[+n] ?? ''; i++; continue; }
      out += n; i++; continue;
    }
    if (c === '^' && i + 1 < rep.length) {
      const n = rep[i + 1];
      i++;
      if (n === '&') { out += m[0]; continue; }
      if (n === 'c') { out += clipboard; continue; }
      if (/\d/.test(n)) {
        const mm = /^\d{1,5}/.exec(rep.slice(i))!;
        out += String.fromCharCode(parseInt(mm[0], 10));
        i += mm[0].length - 1;
        continue;
      }
      if (n === 'u') { const mm = /^\d{1,5}/.exec(rep.slice(i + 1)); if (mm) { out += String.fromCharCode(parseInt(mm[0], 10)); i += mm[0].length; continue; } }
      const ch = caretChar(n);
      if (ch !== null) { out += ch; continue; }
      throw new VbRuntimeError(5560, `"^${n}" is not a valid special character for the Replace With box.`);
    }
    out += c;
  }
  return out;
}

// ------------------------------------------------------------------ formatting criteria

/** Recorded font properties for Find.Font / Replacement.Font. */
export class CriteriaFont implements FontTarget {
  values = new Map<string, any>();
  getRun(key: string) { return this.values.has(key) ? this.values.get(key) : key === 'font' ? '' : key === 'size' ? UNDEFINED : UNDEFINED; }
  setRun(key: string, v: any) { this.values.set(key, v); }
  reset() { this.values.clear(); }
}
export class CriteriaPara implements ParaTarget {
  values = new Map<string, any>();
  getPara(key: string) { return this.values.has(key) ? this.values.get(key) : UNDEFINED; }
  setPara(v: Record<string, any>) { for (const [k, x] of Object.entries(v)) this.values.set(k, x); }
}

interface Criteria { font: CriteriaFont; para: CriteriaPara; style: StyleDef | null; highlight: boolean | null }

function hasCriteria(c: Criteria) { return c.font.values.size > 0 || c.para.values.size > 0 || !!c.style || c.highlight !== null; }

/** Returns per-character booleans "matches formatting criteria" for map positions (lazy, run based). */
function criteriaChecker(map: TextMap, styles: StyleSheet, c: Criteria): (a: number, b: number) => boolean {
  const cache = new Map<number, boolean>();
  const doc = map.doc;
  const ok = (w: number): boolean => {
    if (cache.has(w)) return cache.get(w)!;
    const seg = map.segAt(w);
    let res = true;
    if (seg.kind !== 'para') res = !c.font.values.size;
    else {
      const para = seg.node;
      if (c.style) {
        if (c.style.type === 'character') {
          const pm = seg.pm + (w - seg.w);
          const n = doc.resolve(Math.min(pm, seg.pm + seg.len)).nodeAfter;
          res = !!n?.marks.some((m) => m.type.name === 'cstyle' && m.attrs.val === c.style!.id);
        } else res = (para.attrs.styleId || styles.defaultParagraphStyleId()) === c.style.id;
      }
      if (res && c.para.values.size) {
        const eff: any = { ...styles.resolvePara(para.attrs.styleId) };
        for (const [k, v] of Object.entries(para.attrs)) if (v !== null && v !== undefined) eff[k] = v;
        for (const [k, v] of c.para.values) if ((eff[k] ?? null) !== v) { res = false; break; }
      }
      if (res && (c.font.values.size || c.highlight !== null)) {
        if (w >= seg.w + seg.len) res = !c.font.values.size && c.highlight === null;
        else {
          const pm = seg.pm + (w - seg.w);
          const n = doc.resolve(pm).nodeAfter;
          const marks = n ? n.marks : [];
          const eff: any = effectiveRun(styles, para, marks as any);
          for (const [k, v] of c.font.values) {
            const ev = eff[k] ?? (k === 'bold' || k === 'italic' || k === 'strike' || k === 'caps' || k === 'smallCaps' || k === 'hidden' || k === 'dstrike' ? false : k === 'underline' ? 'none' : k === 'vertAlign' ? 'baseline' : null);
            if (ev !== v) { res = false; break; }
          }
          if (res && c.highlight !== null) {
            const hl = marks.some((m) => m.type.name === 'highlight' && m.attrs.val !== 'none');
            res = hl === c.highlight;
          }
        }
      }
    }
    cache.set(w, res);
    return res;
  };
  return (a, b) => {
    for (let i = a; i < b; i++) if (!ok(i)) return false;
    return true;
  };
}

// ------------------------------------------------------------------ the Find host interface

export interface FindHost {
  story(): Story;
  span(): [number, number];
  setSpan(a: number, b: number): void;
  isSelection: boolean;
  styles(): StyleSheet;
  clipboardText(): string;
  findStyle(v: any): StyleDef | null;
}

export class ReplacementObj extends ComObject {
  text = '';
  font = new CriteriaFont();
  para = new CriteriaPara();
  style: StyleDef | null = null;
  highlight: boolean | null = null;
  constructor(public host: FindHost) { super(); }
  get className() { return 'Replacement'; }
  clear() { this.font.reset(); this.para.values.clear(); this.style = null; this.highlight = null; }
}
defineMembers(ReplacementObj, {
  Text: rw(function (this: ReplacementObj) { return this.text; }, function (this: ReplacementObj, v) { this.text = toStr(v); }),
  Font: rw(function (this: ReplacementObj) { return new FontObj(this.font); }, function () {}),
  ParagraphFormat: rw(function (this: ReplacementObj) { return new ParagraphFormatObj(this.para); }, function () {}),
  Style: rw(function (this: ReplacementObj) { return this.style ? this.style.name : ''; }, function (this: ReplacementObj, v) { this.style = this.host.findStyle(v); }),
  Highlight: rw(function (this: ReplacementObj) { return this.highlight === null ? UNDEFINED : this.highlight ? -1 : 0; }, function (this: ReplacementObj, v) { this.highlight = toNumber(v) !== 0; }),
  ClearFormatting: method([], function (this: ReplacementObj) { this.clear(); }),
  Frame: ro(() => null),
  LanguageID: rw(() => 0, () => {}), NoProofing: rw(() => 0, () => {}),
});

export class FindObj extends ComObject {
  text = '';
  forward = true;
  wrap = 0;
  format = false;
  matchCase = false;
  matchWholeWord = false;
  matchWildcards = false;
  matchSoundsLike = false;
  matchAllWordForms = false;
  matchPrefix = false;
  matchSuffix = false;
  ignorePunct = false;
  ignoreSpace = false;
  found = false;
  font = new CriteriaFont();
  para = new CriteriaPara();
  style: StyleDef | null = null;
  highlight: boolean | null = null;
  replacement: ReplacementObj;
  /** Continuation state after a successful find. */
  last: { hit: LivePos; scopeEnd: LivePos; scopeStart: LivePos; wrapped: boolean } | null = null;
  constructor(public host: FindHost, public parentObj: any = null) {
    super();
    this.replacement = new ReplacementObj(host);
    if (host.isSelection) this.wrap = 1;
  }
  get className() { return 'Find'; }

  criteria(): Criteria { return { font: this.font, para: this.para, style: this.style, highlight: this.highlight }; }

  buildRegex(): RegExp | null {
    if (!this.text) return null;
    let src = this.matchWildcards ? wildcardToRegex(this.text) : plainToRegex(this.text);
    if (this.matchWholeWord && !this.matchWildcards) src = `(?<!${WORDCH})(?:${src})(?!${WORDCH})`;
    if (this.matchPrefix && !this.matchWildcards) src = `(?<!${WORDCH})(?:${src})`;
    if (this.matchSuffix && !this.matchWildcards) src = `(?:${src})(?!${WORDCH})`;
    let flags = 'gu';
    if (!this.matchCase && !this.matchWildcards) flags += 'i';
    try { return new RegExp(src, flags); }
    catch { throw new VbRuntimeError(5560, 'The Find What text contains a Pattern Match expression which is not valid.'); }
  }

  /** All matches in [a, b) of the map (non-overlapping, ascending). */
  matchesIn(map: TextMap, a: number, b: number, limit = Infinity): { s: number; e: number; m: RegExpExecArray }[] {
    const out: { s: number; e: number; m: RegExpExecArray }[] = [];
    if (b <= a) return out;
    const re = this.buildRegex();
    const fmt = this.format && hasCriteria(this.criteria()) ? criteriaChecker(map, this.host.styles(), this.criteria()) : null;
    if (!re) {
      if (!fmt) return out;
      // formatting-only search: maximal runs that satisfy the criteria
      let i = a;
      while (i < b && out.length < limit) {
        while (i < b && (!fmt(i, i + 1) || map.flat[i] === '\x07')) i++;
        if (i >= b) break;
        let j = i + 1;
        while (j < b && fmt(j, j + 1) && map.flat[j] !== '\x07') j++;
        const fake = [map.flat.slice(i, j)] as any as RegExpExecArray;
        fake.index = i;
        out.push({ s: i, e: j, m: fake });
        i = j;
      }
      return out;
    }
    re.lastIndex = a;
    const flat = map.flat;
    let m: RegExpExecArray | null;
    while (out.length < limit && (m = re.exec(flat))) {
      const s = m.index, e = s + m[0].length;
      if (e > b || s >= b) break;
      if (m[0].length === 0) { re.lastIndex = s + 1; continue; }
      if (fmt && !fmt(s, e)) { re.lastIndex = s + 1; continue; }
      out.push({ s, e, m });
    }
    return out;
  }

  /** Execute: returns true when found (and moves the host range/selection). */
  execute(a: Args): boolean {
    const names = ['FindText', 'MatchCase', 'MatchWholeWord', 'MatchWildcards', 'MatchSoundsLike', 'MatchAllWordForms', 'Forward', 'Wrap', 'Format', 'ReplaceWith', 'Replace'];
    if (a.has(0)) this.text = toStr(a.get(0));
    if (a.has(1)) this.matchCase = toBool(a.get(1));
    if (a.has(2)) this.matchWholeWord = toBool(a.get(2));
    if (a.has(3)) this.matchWildcards = toBool(a.get(3));
    if (a.has(4)) this.matchSoundsLike = toBool(a.get(4));
    if (a.has(5)) this.matchAllWordForms = toBool(a.get(5));
    if (a.has(6)) this.forward = toBool(a.get(6));
    if (a.has(7)) this.wrap = toNumber(a.get(7));
    if (a.has(8)) this.format = toBool(a.get(8));
    if (a.has(9)) this.replacement.text = toStr(a.get(9));
    const replaceMode = a.has(10) ? toNumber(a.get(10)) : 0;
    void names;
    return this.run(replaceMode);
  }

  run(replaceMode: number): boolean {
    const story = this.host.story();
    let map = story.map;
    let [rs, re] = this.host.span();
    // Continue after the previous hit when the range/selection is still that hit.
    let scopeStart = rs, scopeEnd = re;
    let continuing = false;
    if (this.last && this.last.hit.story === story) {
      const [hs, he] = this.last.hit.w;
      if (hs === rs && he === re && re > rs) {
        continuing = true;
        const [ss] = this.last.scopeStart.w;
        const [, se] = this.last.scopeEnd.w;
        scopeStart = ss; scopeEnd = se;
        if (this.forward) rs = re; else re = rs;
      }
    }
    const collapsed = !continuing && rs === re;
    if (collapsed) {
      if (this.forward) { scopeStart = rs; scopeEnd = map.length; } else { scopeStart = 0; scopeEnd = rs; }
    }
    const searchFrom = continuing ? (this.forward ? rs : scopeStart) : scopeStart;
    const searchTo = continuing ? (this.forward ? scopeEnd : re) : scopeEnd;
    const wrapAllowed = this.wrap === 1 && (collapsed || this.host.isSelection);

    if (replaceMode === 2) return this.replaceAll(story, searchFrom, searchTo, wrapAllowed, collapsed || continuing);

    let hit = this.pick(map, searchFrom, searchTo);
    if (!hit && wrapAllowed) {
      if (this.forward) hit = this.pick(map, 0, Math.min(searchFrom, map.length));
      else hit = this.pick(map, searchTo, map.length);
    }
    this.found = !!hit;
    if (!hit) {
      this.last = null;
      if (!this.host.isSelection && !continuing) { /* Word leaves the range unchanged on failure */ }
      return false;
    }
    let [s, e] = [hit.s, hit.e];
    if (replaceMode === 1) {
      [s, e] = this.replaceHits(story, [hit]);
      map = story.map;
    }
    this.host.setSpan(s, e);
    const sm = story.map;
    const ss = Math.min(scopeStart, s), se = Math.max(scopeEnd, e);
    this.last = {
      hit: new LivePos(story, sm.toPM(s), sm.toPMLiveEnd(e), -1, 1),
      scopeStart: new LivePos(story, sm.toPM(ss), sm.toPM(ss)),
      scopeEnd: new LivePos(story, sm.toPMLiveEnd(se), sm.toPMLiveEnd(se)),
      wrapped: false,
    };
    return true;
  }

  pick(map: TextMap, a: number, b: number) {
    if (this.forward) return this.matchesIn(map, a, b, 1)[0] || null;
    const all = this.matchesIn(map, a, b);
    return all.length ? all[all.length - 1] : null;
  }

  /** Replace the given hits (descending order applied) in one transaction; returns the span of the first replacement. */
  replaceHits(story: Story, hits: { s: number; e: number; m: RegExpExecArray }[]): [number, number] {
    const map = story.map;
    const styles = this.host.styles();
    const rep = this.replacement;
    const repFmt = rep.font.values.size > 0 || rep.para.values.size > 0 || !!rep.style || rep.highlight !== null;
    const keepText = rep.text === '' && repFmt && this.format;
    const clip = rep.text.includes('^c') ? this.host.clipboardText() : '';
    let firstSpan: { from: number; to: number } | null = null;
    story.transact((tr) => {
      const startSteps = tr.steps.length;
      const sorted = [...hits].sort((x, y) => y.s - x.s);
      const spans: { from: number; to: number }[] = [];
      for (const h of sorted) {
        const pmFrom = map.toPM(h.s, 'start');
        const pmTo = map.toPM(h.e, 'end');
        let span: { from: number; to: number };
        if (keepText) {
          const mp = tr.mapping.slice(startSteps);
          span = { from: mp.map(pmFrom, 1), to: mp.map(pmTo, -1) };
        } else {
          const text = expandReplacement(rep.text, h.m, this.matchWildcards, clip);
          const marks = marksForReplace(map.doc, pmFrom, pmTo);
          // map original positions through the steps applied so far
          const before = tr.steps.length;
          const mp = tr.mapping.slice(startSteps);
          const ops = deletionOps(map, h.s, h.e).map((o) => ({ from: mp.map(o.from, 1), to: mp.map(o.to, -1) }));
          const at = applyDeletions(tr, ops, mp.map(pmFrom, -1));
          span = insertText(tr, at, text, marks, styles);
          void before;
        }
        if (repFmt) applyReplacementFormat(tr, span.from, span.to, rep, styles);
        spans.push(span);
      }
      // spans were collected in descending order; map earlier ones through later steps
      if (spans.length) {
        const lastIdx = spans.length - 1; // the first hit in document order
        firstSpan = spans[lastIdx];
      }
    });
    if (!firstSpan) return [hits[0].s, hits[0].s];
    const nm = story.map;
    const fs = firstSpan as { from: number; to: number };
    return [nm.fromPM(fs.from), nm.fromPM(fs.to)];
  }

  replaceAll(story: Story, from: number, to: number, wrapAllowed: boolean, _fromIP: boolean): boolean {
    const map = story.map;
    let hits = this.matchesIn(map, from, to);
    if (wrapAllowed && from > 0) hits = [...this.matchesIn(map, 0, from).filter((h) => h.e <= from), ...hits];
    this.found = hits.length > 0;
    this.last = null;
    if (!hits.length) return false;
    // avoid overlapping hits
    const clean: typeof hits = [];
    let lastEnd = -1;
    for (const h of hits.sort((x, y) => x.s - y.s)) { if (h.s >= lastEnd) { clean.push(h); lastEnd = h.e; } }
    this.replaceHits(story, clean);
    return true;
  }
}

function applyReplacementFormat(tr: any, from: number, to: number, rep: ReplacementObj, styles: StyleSheet) {
  if (to <= from && !rep.para.values.size && !(rep.style && rep.style.type === 'paragraph')) return;
  const doc: PMNode = tr.doc;
  if (rep.style) {
    if (rep.style.type === 'character') tr.addMark(from, to, schema.marks.cstyle.create({ val: rep.style.id }));
    else eachPara(doc, from, to, (p, pos) => tr.setNodeMarkup(pos, undefined, { ...p.attrs, styleId: rep.style!.id }));
  }
  if (rep.para.values.size) {
    const vals = Object.fromEntries(rep.para.values);
    eachPara(tr.doc, from, to, (p, pos) => tr.setNodeMarkup(pos, undefined, { ...p.attrs, ...vals }));
  }
  if (to > from) {
    for (const [k, v] of rep.font.values) {
      if (v === UNDEFINED) continue;
      eachPara(tr.doc, from, to, (p, _pos, a, b) => { if (b > a) applyRunMark(tr, schema.marks[k], k, v, a, b, styles.resolveRun(p.attrs.styleId) as any); });
    }
    if (rep.highlight !== null) {
      if (rep.highlight) tr.addMark(from, to, schema.marks.highlight.create({ val: COLOR_INDEX_HIGHLIGHT[7] }));
      else tr.removeMark(from, to, schema.marks.highlight);
    }
  }
}

const fb = (k: keyof FindObj) => rw(function (this: any) { return this[k] ? -1 : 0; }, function (this: any, v) { this[k] = toBool(v); });
defineMembers(FindObj, {
  Text: rw(function (this: FindObj) { return this.text; }, function (this: FindObj, v) { this.text = toStr(v); this.last = null; }),
  Replacement: ro(function (this: FindObj) { return this.replacement; }),
  Forward: fb('forward'), Format: fb('format'), MatchCase: fb('matchCase'), MatchWholeWord: fb('matchWholeWord'),
  MatchWildcards: fb('matchWildcards'), MatchSoundsLike: fb('matchSoundsLike'), MatchAllWordForms: fb('matchAllWordForms'),
  MatchPrefix: fb('matchPrefix'), MatchSuffix: fb('matchSuffix'), IgnorePunct: fb('ignorePunct'), IgnoreSpace: fb('ignoreSpace'),
  MatchByte: fb('matchCase'), MatchKashida: rw(() => 0, () => {}), MatchDiacritics: rw(() => 0, () => {}), MatchAlefHamza: rw(() => 0, () => {}),
  MatchControl: rw(() => 0, () => {}), MatchPhrase: rw(() => 0, () => {}), MatchFuzzy: rw(() => 0, () => {}), CorrectHangulEndings: rw(() => 0, () => {}),
  NoProofing: rw(() => 0, () => {}), LanguageID: rw(() => 0, () => {}), HitHighlight: method(['FindText'], () => true), ClearHitHighlight: method([], () => true),
  Wrap: rw(function (this: FindObj) { return this.wrap; }, function (this: FindObj, v) { this.wrap = toNumber(v); }),
  Found: ro(function (this: FindObj) { return this.found; }),
  Font: rw(function (this: FindObj) { return new FontObj(this.font); }, function () {}),
  ParagraphFormat: rw(function (this: FindObj) { return new ParagraphFormatObj(this.para); }, function () {}),
  Style: rw(function (this: FindObj) { return this.style ? this.style.name : ''; }, function (this: FindObj, v) { this.style = this.host.findStyle(v); }),
  Highlight: rw(function (this: FindObj) { return this.highlight === null ? UNDEFINED : this.highlight ? -1 : 0; }, function (this: FindObj, v) { this.highlight = toNumber(v) !== 0; }),
  Parent: ro(function (this: FindObj) { return this.parentObj; }),
  ClearFormatting: method([], function (this: FindObj) { this.font.reset(); this.para.values.clear(); this.style = null; this.highlight = null; }),
  ClearAllFuzzyOptions: method([], function () {}),
  SetAllFuzzyOptions: method([], function () {}),
  Execute: method(['FindText', 'MatchCase', 'MatchWholeWord', 'MatchWildcards', 'MatchSoundsLike', 'MatchAllWordForms', 'Forward', 'Wrap', 'Format', 'ReplaceWith', 'Replace', 'MatchKashida', 'MatchDiacritics', 'MatchAlefHamza', 'MatchControl'],
    function (this: FindObj, a) { return this.execute(a); }),
  Execute2007: method(['FindText', 'MatchCase', 'MatchWholeWord', 'MatchWildcards', 'MatchSoundsLike', 'MatchAllWordForms', 'Forward', 'Wrap', 'Format', 'ReplaceWith', 'Replace'],
    function (this: FindObj, a) { return this.execute(a); }),
});

export { MISSING, deobj };
