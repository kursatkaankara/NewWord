/** VBA lexer. Produces a flat token stream; newlines and ':' separate statements. */

export type TokType = 'id' | 'num' | 'str' | 'date' | 'op' | 'nl' | 'eof';

export interface Token {
  t: TokType;
  v: string; // original text (identifier name without suffix, operator, string contents)
  lv: string; // lower-cased value (identifiers / operators)
  n?: number; // numeric value
  suffix?: string; // type suffix for identifiers / numbers (%, &, !, #, @, $, ^)
  line: number;
  col: number;
  sp: boolean; // whitespace before the token
  bracket?: boolean; // [identifier]
}

export class VbaSyntaxError extends Error {
  constructor(msg: string, public line: number, public col = 0) {
    super(msg);
  }
}

const isIdStart = (c: string) => /[A-Za-z_À-￿]/.test(c);
const isIdChar = (c: string) => /[A-Za-z0-9_À-￿]/.test(c);

const DATE_LITERAL = /^#\s*(\d{1,4}[\/\-.]\d{1,2}[\/\-.]\d{1,4}(\s+\d{1,2}:\d{2}(:\d{2})?\s*([AP]M)?)?|\d{1,2}:\d{2}(:\d{2})?\s*([AP]M)?|[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{2,4})\s*#/i;

export function tokenize(src: string): Token[] {
  const toks: Token[] = [];
  let i = 0;
  let line = 1;
  let lineStart = 0;
  let sp = false;
  const n = src.length;
  const push = (t: TokType, v: string, extra: Partial<Token> = {}) => {
    toks.push({ t, v, lv: v.toLowerCase(), line, col: i - lineStart, sp, ...extra });
    sp = false;
  };
  const atStmtStart = () => {
    const last = toks[toks.length - 1];
    return !last || last.t === 'nl';
  };
  while (i < n) {
    const c = src[i];
    if (c === ' ' || c === '\t' || c === ' ') { i++; sp = true; continue; }
    if (c === '\r' || c === '\n') {
      if (c === '\r' && src[i + 1] === '\n') i++;
      i++;
      if (!toks.length || toks[toks.length - 1].t !== 'nl' || toks[toks.length - 1].v !== '\n') push('nl', '\n');
      line++;
      lineStart = i;
      continue;
    }
    // line continuation: whitespace + '_' + optional spaces + newline
    if (c === '_' && (sp || i === lineStart) ) {
      let j = i + 1;
      while (j < n && (src[j] === ' ' || src[j] === '\t')) j++;
      if (j >= n || src[j] === '\r' || src[j] === '\n') {
        if (src[j] === '\r' && src[j + 1] === '\n') j++;
        i = j + 1;
        line++;
        lineStart = i;
        sp = true;
        continue;
      }
    }
    if (c === "'") {
      while (i < n && src[i] !== '\r' && src[i] !== '\n') {
        // a comment can be continued with " _" at the end of the line
        if (src[i] === '_' && /[ \t]/.test(src[i - 1] || '') && /^[ \t]*(\r\n|\r|\n)/.test(src.slice(i + 1, i + 4))) {
          i++;
          while (src[i] === ' ' || src[i] === '\t') i++;
          if (src[i] === '\r' && src[i + 1] === '\n') i++;
          i++;
          line++;
          lineStart = i;
          continue;
        }
        i++;
      }
      continue;
    }
    if (c === '"') {
      let s = '';
      i++;
      for (;;) {
        if (i >= n || src[i] === '\r' || src[i] === '\n') break; // unterminated: VBA editor would close it
        if (src[i] === '"') {
          if (src[i + 1] === '"') { s += '"'; i += 2; continue; }
          i++;
          break;
        }
        s += src[i++];
      }
      push('str', s);
      continue;
    }
    if (c === '#') {
      const m = DATE_LITERAL.exec(src.slice(i, i + 40));
      if (m) {
        push('date', m[1].trim());
        i += m[0].length;
        continue;
      }
      push('op', '#');
      i++;
      continue;
    }
    if (c === '&' && /[hHoO]/.test(src[i + 1] || '')) {
      const hex = /[hH]/.test(src[i + 1]);
      const m = (hex ? /^[0-9A-Fa-f]+/ : /^[0-7]+/).exec(src.slice(i + 2));
      if (m) {
        let v = parseInt(m[0], hex ? 16 : 8);
        i += 2 + m[0].length;
        let suffix = '';
        if (src[i] === '&' || src[i] === '%' || src[i] === '^') suffix = src[i++];
        // &HFFFF is an Integer (-1); &HFFFFFFFF is a Long (-1)
        if (suffix !== '&' && m[0].length <= 4 && v > 0x7fff) v -= 0x10000;
        else if (v > 0x7fffffff && v <= 0xffffffff) v -= 0x100000000;
        push('num', m[0], { n: v, suffix: suffix || (m[0].length > 4 ? '&' : '%') });
        continue;
      }
    }
    if (/[0-9]/.test(c) || (c === '.' && /[0-9]/.test(src[i + 1] || ''))) {
      const m = /^(\d*\.?\d*)([eEdD][+-]?\d+)?/.exec(src.slice(i))!;
      let text = m[0];
      i += text.length;
      let suffix = '';
      if (/[%&!#@^]/.test(src[i] || '') && !isIdChar(src[i + 1] || ' ')) suffix = src[i++];
      const v = parseFloat(text.replace(/[dD]/, 'e'));
      push('num', text, { n: v, suffix: suffix || (/[.eEdD]/.test(text) ? '#' : '') });
      continue;
    }
    if (c === '[') {
      const end = src.indexOf(']', i);
      if (end > i) {
        push('id', src.slice(i + 1, end), { bracket: true });
        i = end + 1;
        continue;
      }
    }
    if (isIdStart(c)) {
      let j = i + 1;
      while (j < n && isIdChar(src[j])) j++;
      const name = src.slice(i, j);
      let suffix = '';
      if (j < n && /[%&!#@$^]/.test(src[j])) {
        // '!' followed by an identifier is the bang operator, not a suffix
        if (!(src[j] === '!' && isIdStart(src[j + 1] || ''))) {
          // '&' followed by space/expression is concatenation: only treat as suffix if no space follows and not followed by identifier char
          if (src[j] === '&' && (isIdChar(src[j + 1] || '') || src[j + 1] === '"' || src[j + 1] === '(')) {
            suffix = '';
          } else suffix = src[j];
        }
      }
      if (name.toLowerCase() === 'rem' && atStmtStart()) {
        while (i < n && src[i] !== '\r' && src[i] !== '\n') i++;
        continue;
      }
      push('id', name, suffix ? { suffix } : {});
      i = j + (suffix ? 1 : 0);
      continue;
    }
    const two = src.slice(i, i + 2);
    if (two === '<>' || two === '<=' || two === '>=' || two === ':=' || two === '=<' || two === '=>' || two === '><') {
      const norm = two === '=<' ? '<=' : two === '=>' ? '>=' : two === '><' ? '<>' : two;
      push('op', norm);
      i += 2;
      continue;
    }
    if (c === ':') {
      push('nl', ':');
      i++;
      continue;
    }
    if ('+-*/\\^&=<>(),.;!'.includes(c)) {
      push('op', c);
      i++;
      continue;
    }
    // unknown character: skip it
    i++;
  }
  push('nl', '\n');
  push('eof', '');
  return toks;
}
