/**
 * Word list numbering (abstractNum / num definitions) and marker text computation.
 */
import { RunProps } from './styles';

export interface NumLevel {
  ilvl: number;
  start: number;
  numFmt: string; // decimal, bullet, lowerLetter, upperLetter, lowerRoman, upperRoman, none, decimalZero, ordinal ...
  lvlText: string; // e.g. "%1." or "•"
  jc?: string;
  indLeft?: number; // twips
  hanging?: number; // twips
  suff?: 'tab' | 'space' | 'nothing';
  rPr?: RunProps;
  restart?: number;
}
export interface AbstractNum { id: string; levels: NumLevel[]; raw?: string; multiLevelType?: string }
export interface NumInstance { id: string; abstractId: string; startOverrides: Record<number, number> }

const BULLET_FONT_MAP: Record<string, string> = {
  '': '•', '': '▪', '': '➢', '': '✓', '': '❖', '': '◆', '': '■',
  '': '❑', '': '◆', '': '➔', '': '⇨', '': '➞', '': '○', '': '◦',
  '': '–', '': '•', '': '—',
};
export function displayBullet(text: string): string {
  if (!text) return '•';
  let out = '';
  for (const ch of text) out += BULLET_FONT_MAP[ch] ?? (ch.charCodeAt(0) >= 0xf000 && ch.charCodeAt(0) <= 0xf0ff ? '•' : ch);
  return out;
}

export function toRoman(n: number): string {
  if (n <= 0 || n >= 4000) return String(n);
  const map: [number, string][] = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
  let s = '';
  for (const [v, r] of map) while (n >= v) { s += r; n -= v; }
  return s;
}
export function toLetters(n: number): string {
  if (n <= 0) return '';
  // Word repeats the letter: a..z, aa..zz, aaa...
  const letter = String.fromCharCode(97 + ((n - 1) % 26));
  return letter.repeat(Math.floor((n - 1) / 26) + 1);
}

export function formatNumber(n: number, fmt: string): string {
  switch (fmt) {
    case 'lowerLetter': return toLetters(n);
    case 'upperLetter': return toLetters(n).toUpperCase();
    case 'lowerRoman': return toRoman(n).toLowerCase();
    case 'upperRoman': return toRoman(n);
    case 'decimalZero': return n < 10 ? '0' + n : String(n);
    case 'ordinal': return n + '.';
    case 'none': return '';
    case 'bullet': return '';
    default: return String(n);
  }
}

export class Numbering {
  abstracts = new Map<string, AbstractNum>();
  nums = new Map<string, NumInstance>();

  clone(): Numbering {
    const n = new Numbering();
    for (const [k, v] of this.abstracts) n.abstracts.set(k, JSON.parse(JSON.stringify(v)));
    for (const [k, v] of this.nums) n.nums.set(k, JSON.parse(JSON.stringify(v)));
    return n;
  }

  level(numId: string | null | undefined, ilvl: number): NumLevel | undefined {
    if (!numId) return undefined;
    const num = this.nums.get(numId);
    if (!num) return undefined;
    const abs = this.abstracts.get(num.abstractId);
    if (!abs) return undefined;
    return abs.levels.find((l) => l.ilvl === ilvl) || abs.levels[Math.min(ilvl, abs.levels.length - 1)];
  }

  isBullet(numId: string | null | undefined, ilvl = 0): boolean {
    return this.level(numId, ilvl)?.numFmt === 'bullet';
  }

  private nextId(map: Map<string, unknown>): string {
    let i = 1;
    while (map.has(String(i))) i++;
    return String(i);
  }

  /** Create a new list definition (bullet or numbered), returns the numId. */
  createList(kind: 'bullet' | 'number' | 'multilevel'): string {
    const absId = this.nextId(this.abstracts);
    const levels: NumLevel[] = [];
    const bullets = ['•', 'o', '▪'];
    const numFmts = ['decimal', 'lowerLetter', 'lowerRoman'];
    for (let i = 0; i < 9; i++) {
      const indLeft = 720 * (i + 1);
      if (kind === 'bullet') {
        levels.push({ ilvl: i, start: 1, numFmt: 'bullet', lvlText: bullets[i % 3], indLeft, hanging: 360, suff: 'tab', rPr: i % 3 === 1 ? { font: 'Courier New' } : {} });
      } else if (kind === 'multilevel') {
        const text = Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join('.') + '.';
        levels.push({ ilvl: i, start: 1, numFmt: 'decimal', lvlText: text, indLeft: 360 + 432 * i, hanging: 360 + 72 * i, suff: 'tab' });
      } else {
        levels.push({ ilvl: i, start: 1, numFmt: numFmts[i % 3], lvlText: `%${i + 1}.`, indLeft, hanging: 360, suff: 'tab', jc: i % 3 === 2 ? 'right' : 'left' });
      }
    }
    this.abstracts.set(absId, { id: absId, levels, multiLevelType: kind === 'multilevel' ? 'multilevel' : 'hybridMultilevel' });
    const numId = this.nextId(this.nums);
    this.nums.set(numId, { id: numId, abstractId: absId, startOverrides: {} });
    return numId;
  }

  /** New num instance restarting the given list at `start`. */
  restart(numId: string, ilvl: number, start = 1): string {
    const num = this.nums.get(numId);
    if (!num) return numId;
    const id = this.nextId(this.nums);
    this.nums.set(id, { id, abstractId: num.abstractId, startOverrides: { [ilvl]: start } });
    return id;
  }
}

/**
 * Computes list marker strings for a sequence of paragraphs (document order).
 * Counters continue across paragraphs sharing the same list instance; a num with
 * start overrides gets its own counters, otherwise counters are shared by abstractNum.
 */
export class ListCounter {
  private counters = new Map<string, number[]>();
  /** Counter value of the level of the last paragraph passed to next(). */
  lastValue = 0;
  constructor(private numbering: Numbering) {}

  next(numId: string, ilvl: number): string | null {
    const num = this.numbering.nums.get(numId);
    if (!num) return null;
    const abs = this.numbering.abstracts.get(num.abstractId);
    if (!abs) return null;
    const hasOverride = Object.keys(num.startOverrides).length > 0;
    const key = hasOverride ? 'n' + numId : 'a' + abs.id;
    let c = this.counters.get(key);
    const startOf = (l: number) => num.startOverrides[l] ?? abs.levels.find((x) => x.ilvl === l)?.start ?? 1;
    if (!c) {
      c = [];
      for (let i = 0; i < 9; i++) c.push(startOf(i) - 1);
      this.counters.set(key, c);
    }
    c[ilvl] = (c[ilvl] ?? 0) + 1;
    this.lastValue = c[ilvl];
    for (let i = ilvl + 1; i < 9; i++) c[i] = startOf(i) - 1;
    const lvl = abs.levels.find((x) => x.ilvl === ilvl);
    if (!lvl) return '•';
    if (lvl.numFmt === 'bullet') return displayBullet(lvl.lvlText);
    return lvl.lvlText.replace(/%([1-9])/g, (_, d) => {
      const li = +d - 1;
      const l = abs.levels.find((x) => x.ilvl === li);
      const val = li === ilvl ? c![li] : Math.max(c![li], startOf(li));
      return formatNumber(val, l?.numFmt || 'decimal');
    });
  }
}
