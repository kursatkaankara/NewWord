/**
 * Word 97-2003 binary documents (.doc, .dot) — reader, following [MS-DOC].
 *
 * Text comes from the piece table, formatting from the CHPX/PAPX FKPs and the style sheet,
 * lists from PlfLst/PlfLfo; tables, sections, headers/footers, notes, fields, bookmarks,
 * inline and floating pictures, document properties, variables and the VBA project
 * (Macros storage) are read as well. RC4-encrypted files are opened with a password.
 *
 * Saving as .doc writes RTF content (see writeDoc), which Word opens transparently.
 */
import * as CFB from 'cfb';
import { unzlibSync } from 'fflate';
import { WordDocument, SectionProps, VbaProjectData, HeaderKind } from '../model/document';
import { StyleSheet, StyleDef, RunProps, ParaProps } from '../model/styles';
import { NumLevel } from '../model/numbering';
import { ParaAttrs, HIGHLIGHT_NAMES } from '../model/schema';
import { decodeText, sniffImageType } from '../util/bytes';
import { readVbaProject } from '../vba/ovba';
import { DocBuilder, RunFmt, CellAttrs, imageAttrs, codepageLabel } from './builder';
import { INLINE_FIELDS } from './docx/reader';
import { nfcToNumFmt } from './wordml';
import { dibToBmp, writeRtf } from './rtf';
import { docDecryptor, PasswordRequiredError } from './crypto';

// ================================================================== binary helpers

const u16 = (b: Uint8Array, o: number) => b[o] | (b[o + 1] << 8);
const i16 = (b: Uint8Array, o: number) => (u16(b, o) << 16) >> 16;
const u32 = (b: Uint8Array, o: number) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
const i32 = (b: Uint8Array, o: number) => u32(b, o) | 0;
const utf16 = (b: Uint8Array, o: number, cch: number) => { let s = ''; for (let i = 0; i < cch; i++) s += String.fromCharCode(u16(b, o + 2 * i)); return s; };

function entry(cfb: CFB.CFB$Container, path: string): Uint8Array | null {
  const want = path.toLowerCase();
  for (let i = 0; i < cfb.FullPaths.length; i++) {
    const fp = cfb.FullPaths[i].toLowerCase().replace(/^[^/]*\//, '').replace(/\/$/, '');
    if (fp === want && cfb.FileIndex[i].type === 2) {
      const c: any = cfb.FileIndex[i].content;
      return c ? (c instanceof Uint8Array ? c : Uint8Array.from(c)) : new Uint8Array(0);
    }
  }
  return null;
}

/** A PLC: n+1 CPs followed by n data elements of `size` bytes. */
function plc(buf: Uint8Array, fc: number, lcb: number, size: number): { cps: number[]; data: (i: number) => number } {
  if (!lcb || fc + lcb > buf.length) return { cps: [], data: () => 0 };
  const n = Math.floor((lcb - 4) / (4 + size));
  const cps: number[] = [];
  for (let i = 0; i <= n; i++) cps.push(u32(buf, fc + 4 * i));
  return { cps, data: (i) => fc + 4 * (n + 1) + i * size };
}

/** STTB of strings (extended: UTF-16). */
function sttb(buf: Uint8Array, fc: number, lcb: number): { strings: string[]; extra: Uint8Array[]; end: number } {
  const strings: string[] = []; const extra: Uint8Array[] = [];
  if (!lcb || fc + 6 > buf.length) return { strings, extra, end: fc };
  let p = fc;
  const first = u16(buf, p); p += 2;
  const ext = first === 0xffff;
  const n = ext ? u16(buf, p) : first; if (ext) p += 2;
  const cbExtra = u16(buf, p); p += 2;
  for (let i = 0; i < n && p < fc + lcb + 0x10000 && p < buf.length; i++) {
    if (ext) { const cch = u16(buf, p); p += 2; strings.push(utf16(buf, p, cch)); p += 2 * cch; }
    else { const cch = buf[p]; p += 1; strings.push(decodeText(buf.subarray(p, p + cch), 'windows-1252')); p += cch; }
    extra.push(buf.subarray(p, p + cbExtra)); p += cbExtra;
  }
  return { strings, extra, end: p };
}

// ================================================================== sprms

/** Iterate the sprms of a grpprl: (opcode, operand offset, operand length). */
function eachSprm(g: Uint8Array, start: number, end: number, fn: (op: number, p: number, len: number) => void) {
  let p = start;
  while (p + 2 <= end) {
    const op = u16(g, p); p += 2;
    const spra = op >> 13;
    let len: number;
    switch (spra) {
      case 0: case 1: len = 1; break;
      case 2: case 4: case 5: len = 2; break;
      case 3: len = 4; break;
      case 7: len = 3; break;
      default:
        if (op === 0xd608 || op === 0xd609 && false) { len = u16(g, p) + 1; }
        else if (op === 0xc615 && g[p] === 255) {
          const del = g[p + 1];
          const add = g[p + 2 + del * 4];
          len = 1 + 1 + del * 4 + 1 + add * 3;
        } else len = g[p] + 1;
    }
    if (p + len > end) len = Math.max(0, end - p);
    fn(op, p, len);
    p += len;
  }
}

const ICO = ['auto', '000000', '0000FF', '00FFFF', '00FF00', 'FF00FF', 'FF0000', 'FFFF00', 'FFFFFF', '000080', '008080', '008000', '800080', '800000', '808000', '808080', 'C0C0C0'];
const ICO_HL = ['none', 'black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray'];
const KUL: Record<number, string> = { 0: 'none', 1: 'single', 2: 'words', 3: 'double', 4: 'dotted', 6: 'thick', 7: 'dash', 9: 'dotDash', 10: 'dotDotDash', 11: 'wave', 20: 'dottedHeavy', 23: 'dashedHeavy', 25: 'dashDotHeavy', 26: 'dashDotDotHeavy', 27: 'wavyHeavy', 39: 'dashLong', 43: 'wavyDouble', 55: 'dashLongHeavy' };
const colorRef = (b: Uint8Array, p: number): string | null => (b[p + 3] === 0xff ? null : [b[p], b[p + 1], b[p + 2]].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase());

interface Chp extends RunProps {
  istd?: number; picLoc?: number; spec?: boolean; data?: boolean; ole2?: boolean; sym?: { ftc: number; ch: number };
  del?: boolean; fldVanish?: boolean;
}
interface Pap extends ParaProps {
  istd?: number; ilfo?: number; inTable?: boolean; ttp?: boolean; itap?: number; innerCell?: boolean; innerTtp?: boolean; tabsAdd?: { pos: number; val: string; leader: string | null }[]; tabsDel?: number[];
  huge?: number;
}
interface TapCell { width: number; vmerge?: 'restart' | 'continue' | null; hmerge?: 'restart' | 'continue' | null; valign?: string | null; bg?: string | null; border: boolean }
interface Tap { cells: TapCell[]; jc?: string; dxaLeft?: number; borders: boolean; width?: number; istd?: number }

// ================================================================== reader

export interface DocReadOptions { password?: string }

interface Piece { cpStart: number; cpEnd: number; fc: number; compressed: boolean; prm: number }
interface Run { fcStart: number; fcEnd: number; g: Uint8Array | null; off: number; len: number; istd?: number }

class DocReader {
  wd = new WordDocument();
  cfb!: CFB.CFB$Container;
  main!: Uint8Array;
  table!: Uint8Array;
  data: Uint8Array | null = null;
  pieces: Piece[] = [];
  prcs: Uint8Array[] = [];
  text = '';
  chpx: Run[] = [];
  papx: Run[] = [];
  fonts: string[] = [];
  styleIds = new Map<number, string>(); // istd → Word style id (null: default char font)
  styleTypes = new Map<number, number>();
  ccp = { text: 0, ftn: 0, hdd: 0, atn: 0, edn: 0, txbx: 0, hdrTxbx: 0 };
  b = new DocBuilder();
  bookmarks = new Map<number, { name: string; kind: 'start' | 'end' }[]>();
  noteRefs = new Map<number, { kind: 'footnote' | 'endnote'; id: string }>();
  sectionEnds: number[] = [];
  sections: SectionProps[] = [];
  shapes = new Map<number, { pib: number; txbx?: number }>(); // spid → blip index
  blips: ({ bytes: Uint8Array; mime: string } | null)[] = [];
  spa = new Map<number, { lid: number; w: number; h: number }>(); // cp → anchor
  txbxStories = new Map<number, [number, number]>(); // lid → cp range
  lstToAbs = new Map<number, string>();
  fib = (i: number): [number, number] => [u32(this.main, 154 + 8 * i), u32(this.main, 158 + 8 * i)];
  defaultFont = 'Times New Roman';

  read(bytes: Uint8Array, opts: DocReadOptions): WordDocument {
    this.cfb = CFB.read(bytes, { type: 'array' } as any);
    const main = entry(this.cfb, 'WordDocument');
    if (!main) throw new Error('Not a Word document (WordDocument stream missing)');
    this.main = main;
    if (u16(main, 0) !== 0xa5ec) throw new Error('Unsupported Word file (Word 6/95 or older)');
    const flags = u16(main, 0x0a);
    let table = entry(this.cfb, flags & 0x0200 ? '1Table' : '0Table');
    if (!table) throw new Error('Table stream missing');
    this.data = entry(this.cfb, 'Data');
    if (flags & 0x0100) {
      if (flags & 0x8000) throw new Error('XOR-obfuscated documents are not supported');
      if (opts.password == null) throw new PasswordRequiredError(false);
      const dec = docDecryptor(table, opts.password);
      this.main = dec.decrypt(main, 68);
      table = dec.decrypt(table, dec.headerLength);
      if (this.data) this.data = dec.decrypt(this.data);
      this.main[0x0a] &= ~0x01; this.main[0x0b] &= ~0x01; // clear fEncrypted
    }
    this.table = table;
    const wd = this.wd;
    wd.sourceFormat = flags & 0x0001 ? 'dot' : 'doc';
    wd.isTemplate = !!(flags & 0x0001);
    const m = this.main;
    this.ccp = { text: i32(m, 76), ftn: i32(m, 80), hdd: i32(m, 84), atn: i32(m, 92), edn: i32(m, 96), txbx: i32(m, 100), hdrTxbx: i32(m, 104) };
    this.readPieces();
    this.readFkps();
    this.readFonts();
    this.readStyles();
    this.readLists();
    this.readDop();
    this.readSections();
    this.readBookmarks();
    this.readNotesRefs();
    this.readShapes();
    this.readTextboxes();
    // main text
    this.story(0, this.ccp.text, 'main');
    wd.setContentWithMarkers(this.b.finish());
    wd.section = this.sections[this.sections.length - 1] || wd.section;
    this.readNotes();
    this.readHeaders();
    this.readProps();
    this.readVariables();
    this.readVba();
    return wd;
  }

  // ---------------------------------------------------------------- text

  readPieces() {
    const [fc, lcb] = this.fib(33);
    const t = this.table;
    let p = fc;
    const end = fc + lcb;
    while (p < end) {
      const clxt = t[p];
      if (clxt === 1) { const cb = u16(t, p + 1); this.prcs.push(t.subarray(p + 3, p + 3 + cb)); p += 3 + cb; continue; }
      if (clxt !== 2) break;
      const len = u32(t, p + 1);
      const pl = plc(t, p + 5, len, 8);
      for (let i = 0; i < pl.cps.length - 1; i++) {
        const d = pl.data(i);
        const fcc = u32(t, d + 2);
        const compressed = !!(fcc & 0x40000000);
        this.pieces.push({ cpStart: pl.cps[i], cpEnd: pl.cps[i + 1], fc: compressed ? (fcc & 0x3fffffff) / 2 : fcc, compressed, prm: u16(t, d + 6) });
      }
      break;
    }
    if (!this.pieces.length) {
      // non-complex file without a CLX
      const fcMin = u32(this.main, 0x18), fcMac = u32(this.main, 0x1c);
      this.pieces.push({ cpStart: 0, cpEnd: fcMac - fcMin, fc: fcMin, compressed: true, prm: 0 });
    }
    const parts: string[] = [];
    for (const pc of this.pieces) {
      const n = pc.cpEnd - pc.cpStart;
      if (pc.compressed) parts.push(decodeText(this.main.subarray(pc.fc, pc.fc + n), 'windows-1252'));
      else parts.push(utf16(this.main, pc.fc, n));
    }
    this.text = parts.join('');
  }

  pieceIdx(cp: number): number {
    let lo = 0, hi = this.pieces.length - 1;
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (this.pieces[mid].cpStart <= cp) lo = mid; else hi = mid - 1; }
    return lo;
  }
  fcOf(cp: number, pi = this.pieceIdx(cp)): number {
    const pc = this.pieces[pi];
    return pc.compressed ? pc.fc + (cp - pc.cpStart) : pc.fc + 2 * (cp - pc.cpStart);
  }

  readFkps() {
    const m = this.main;
    const pages = (idx: number) => { const [fc, lcb] = this.fib(idx); const p = plc(this.table, fc, lcb, 4); const out: number[] = []; for (let i = 0; i < p.cps.length - 1; i++) out.push(u32(this.table, p.data(i)) & 0x3fffff); return out; };
    for (const pn of pages(12)) {
      const base = pn * 512;
      if (base + 512 > m.length) continue;
      const crun = m[base + 511];
      for (let i = 0; i < crun; i++) {
        const b = m[base + 4 * (crun + 1) + i];
        const run: Run = { fcStart: u32(m, base + 4 * i), fcEnd: u32(m, base + 4 * (i + 1)), g: null, off: 0, len: 0 };
        if (b) { const o = base + b * 2; run.g = m; run.off = o + 1; run.len = m[o]; }
        this.chpx.push(run);
      }
    }
    for (const pn of pages(13)) {
      const base = pn * 512;
      if (base + 512 > m.length) continue;
      const cpara = m[base + 511];
      for (let i = 0; i < cpara; i++) {
        const b = m[base + 4 * (cpara + 1) + 13 * i];
        const run: Run = { fcStart: u32(m, base + 4 * i), fcEnd: u32(m, base + 4 * (i + 1)), g: null, off: 0, len: 0, istd: 0 };
        if (b) {
          let o = base + b * 2;
          let cb = m[o++];
          let len: number;
          if (cb === 0) { cb = m[o++]; len = 2 * cb; } else len = 2 * cb - 1;
          run.istd = u16(m, o); run.g = m; run.off = o + 2; run.len = Math.max(0, len - 2);
        }
        this.papx.push(run);
      }
    }
    this.chpx.sort((a, b) => a.fcStart - b.fcStart);
    this.papx.sort((a, b) => a.fcStart - b.fcStart);
  }

  runAt(runs: Run[], fc: number): Run | null {
    let lo = 0, hi = runs.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const r = runs[mid];
      if (fc < r.fcStart) hi = mid - 1; else if (fc >= r.fcEnd) lo = mid + 1; else return r;
    }
    return null;
  }

  readFonts() {
    const [fc, lcb] = this.fib(15);
    const t = this.table;
    if (!lcb) return;
    let p = fc;
    let n = u16(t, p); p += 2;
    if (n === 0xffff) { n = u16(t, p); p += 2; }
    p += 2; // cbExtra
    for (let i = 0; i < n && p < fc + lcb; i++) {
      const cb = t[p] + 1;
      // FFN: cbFfnM1, flags, wWeight, chs, ixchSzAlt, panose[10], fs[24], xszFfn
      let s = '';
      for (let q = p + 40; q + 1 < p + cb; q += 2) { const c = u16(t, q); if (!c) break; s += String.fromCharCode(c); }
      this.fonts.push(s);
      p += cb;
    }
  }

  // ---------------------------------------------------------------- property application

  applyChp(r: Chp, g: Uint8Array, start: number, end: number, base: RunProps) {
    eachSprm(g, start, end, (op, p) => {
      const tog = (k: keyof RunProps) => {
        const v = g[p];
        if (v === 0 || v === 1) (r as any)[k] = v === 1;
        else if (v === 0x80) delete (r as any)[k];
        else if (v === 0x81) (r as any)[k] = !(base as any)[k];
      };
      switch (op) {
        case 0x0835: tog('bold'); break;
        case 0x0836: tog('italic'); break;
        case 0x0837: tog('strike'); break;
        case 0x2a53: tog('dstrike'); break;
        case 0x083a: tog('smallCaps'); break;
        case 0x083b: tog('caps'); break;
        case 0x083c: tog('hidden'); break;
        case 0x2a3e: r.underline = KUL[g[p]] || 'single'; break;
        case 0x2a42: r.color = ICO[g[p]] || 'auto'; break;
        case 0x6870: { const c = colorRef(g, p); r.color = c || 'auto'; break; }
        case 0x4a43: r.size = u16(g, p) / 2; break;
        case 0x2a48: r.vertAlign = g[p] === 1 ? 'superscript' : g[p] === 2 ? 'subscript' : 'baseline'; break;
        case 0x4a4f: { const f = this.fonts[u16(g, p)]; if (f) r.font = f; break; }
        case 0x2a0c: { const h = ICO_HL[g[p]]; if (h && h !== 'none') r.highlight = h; else delete r.highlight; break; }
        case 0x8840: r.spacing = i16(g, p); break;
        case 0x4866: { const v = u16(g, p); const back = (v >> 5) & 0x1f; if (back && ICO[back] !== 'auto') r.shade = ICO[back]; break; }
        case 0xca71: { const c = colorRef(g, p + 5); if (c) r.shade = c; break; }
        case 0x4a30: r.istd = u16(g, p); break;
        case 0x2a33: for (const k of Object.keys(r)) if (k !== 'istd' && k !== 'picLoc' && k !== 'spec') delete (r as any)[k]; break;
        case 0x6a03: r.picLoc = u32(g, p); break;
        case 0x0855: r.spec = g[p] !== 0; break;
        case 0x0806: r.data = g[p] !== 0; break;
        case 0x080a: r.ole2 = g[p] !== 0; break;
        case 0x6a09: r.sym = { ftc: u16(g, p), ch: u16(g, p + 2) }; break;
        case 0x0800: r.del = g[p] !== 0; break;
        case 0x0802: r.fldVanish = g[p] !== 0; break;
      }
    });
  }

  applyPap(a: Pap, g: Uint8Array, start: number, end: number, tap?: Tap) {
    eachSprm(g, start, end, (op, p, len) => {
      switch (op) {
        case 0x4600: a.istd = u16(g, p); break;
        case 0x2403: case 0x2461: a.align = (['left', 'center', 'right', 'justify', 'justify', 'justify'] as const)[g[p]] || 'left'; break;
        case 0x2405: a.keepLines = !!g[p]; break;
        case 0x2406: a.keepNext = !!g[p]; break;
        case 0x2407: a.pageBreakBefore = !!g[p]; break;
        case 0x260a: a.ilvl = g[p]; break;
        case 0x460b: a.ilfo = u16(g, p); break;
        case 0x840e: case 0x845d: a.indRight = i16(g, p); break;
        case 0x840f: case 0x845e: a.indLeft = i16(g, p); break;
        case 0x8411: case 0x8460: a.indFirst = i16(g, p); break;
        case 0x6412: {
          const dya = i16(g, p), mult = i16(g, p + 2);
          if (mult) { a.line = dya; a.lineRule = 'auto'; } else if (dya < 0) { a.line = -dya; a.lineRule = 'exact'; } else { a.line = dya; a.lineRule = 'atLeast'; }
          break;
        }
        case 0xa413: a.spBefore = u16(g, p); break;
        case 0xa414: a.spAfter = u16(g, p); break;
        case 0x2416: a.inTable = !!g[p]; break;
        case 0x2417: a.ttp = !!g[p]; break;
        case 0x6649: a.itap = i32(g, p); break;
        case 0x664a: a.itap = (a.itap ?? (a.inTable ? 1 : 0)) + i32(g, p); break;
        case 0x244b: a.innerCell = !!g[p]; break;
        case 0x244c: a.innerTtp = !!g[p]; break;
        case 0x442d: { const v = u16(g, p); const back = (v >> 5) & 0x1f; if (back && ICO[back] !== 'auto') a.shading = ICO[back]; break; }
        case 0xc64d: { const c = colorRef(g, p + 5); if (c) a.shading = c; break; }
        case 0x2640: a.outlineLvl = g[p] < 9 ? g[p] : undefined; break;
        case 0x246d: a.contextualSpacing = !!g[p]; break;
        case 0x6646: a.huge = u32(g, p); break;
        case 0xc60d: case 0xc615: {
          // tab stops: delete list then add list (+ tbd per added stop)
          let q = p + 1;
          const del = g[q++];
          a.tabsDel = a.tabsDel || [];
          for (let i = 0; i < del; i++) a.tabsDel.push(i16(g, q + 2 * i));
          q += del * 2 * (op === 0xc615 ? 2 : 1);
          const add = g[q++];
          a.tabsAdd = a.tabsAdd || [];
          for (let i = 0; i < add; i++) {
            const tbd = g[q + add * 2 + i];
            const jc = tbd & 7, tlc = (tbd >> 3) & 7;
            a.tabsAdd.push({ pos: i16(g, q + 2 * i), val: (['left', 'center', 'right', 'decimal', 'bar', 'left', 'left', 'left'] as const)[jc], leader: ([null, 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot', null, null] as const)[tlc] });
          }
          void len;
          break;
        }
        default:
          if (tap && (op >> 10 & 7) === 5) this.applyTap(tap, op, g, p);
      }
    });
  }

  applyTap(t: Tap, op: number, g: Uint8Array, p: number) {
    switch (op) {
      case 0xd608: {
        const cb = u16(g, p);
        const n = g[p + 2];
        const centers: number[] = [];
        for (let i = 0; i <= n; i++) centers.push(i16(g, p + 3 + 2 * i));
        const tc0 = p + 3 + 2 * (n + 1);
        const tcEnd = p + 2 + cb - 1;
        t.cells = [];
        for (let i = 0; i < n; i++) {
          const cell: TapCell = { width: centers[i + 1] - centers[i], border: false };
          const o = tc0 + 20 * i;
          if (o + 20 <= tcEnd + 1) {
            const f = u16(g, o);
            if (f & 0x20) cell.vmerge = f & 0x40 ? 'restart' : 'continue';
            if (f & 0x02) cell.hmerge = 'continue'; else if (f & 0x01) cell.hmerge = 'restart';
            const va = (f >> 7) & 3;
            cell.valign = va === 1 ? 'center' : va === 2 ? 'bottom' : null;
            for (let k = 0; k < 4; k++) { const bt = g[o + 4 + 4 * k + 1]; if (bt && bt !== 0xff) cell.border = true; }
          }
          t.cells.push(cell);
        }
        if (centers.length) t.dxaLeft = centers[0];
        break;
      }
      case 0x5400: case 0x548a: t.jc = ['left', 'center', 'right'][u16(g, p)] || 'left'; break;
      case 0xd605: { const cb = g[p]; for (let k = 0; k < cb / 4; k++) { const bt = g[p + 1 + 4 * k + 1]; if (bt && bt !== 0xff) t.borders = true; } break; }
      case 0xd613: { const cb = g[p]; for (let k = 0; k < cb / 8; k++) { const bt = g[p + 1 + 8 * k + 5]; if (bt && bt !== 0xff) t.borders = true; } break; }
      case 0xd609: { const cb = g[p]; for (let i = 0; i < cb / 2 && i < t.cells.length; i++) { const back = (u16(g, p + 1 + 2 * i) >> 5) & 0x1f; if (back && ICO[back] !== 'auto') t.cells[i].bg = ICO[back]; } break; }
      case 0xd612: { const cb = g[p]; for (let i = 0; i < cb / 10 && i < t.cells.length; i++) { const c = colorRef(g, p + 1 + 10 * i + 4); if (c && c !== 'FFFFFF') t.cells[i].bg = c; } break; }
      case 0xd62b: { const itc = g[p + 1], f = g[p + 2]; if (t.cells[itc]) t.cells[itc].vmerge = f === 3 ? 'restart' : f === 1 ? 'continue' : null; break; }
      case 0xd62c: { const a = g[p + 1], z = g[p + 2], v = g[p + 3]; for (let i = a; i < z && i < t.cells.length; i++) t.cells[i].valign = v === 1 ? 'center' : v === 2 ? 'bottom' : null; break; }
      case 0xf614: { const fts = g[p]; const w = u16(g, p + 1); if (fts === 3) t.width = w; break; }
      case 0x563a: t.istd = u16(g, p); break;
    }
  }

  /** Paragraph properties of the paragraph whose mark is at `cp`. */
  papAt(cp: number): { pap: Pap; tap: Tap } {
    const pi = this.pieceIdx(cp);
    const fc = this.fcOf(cp, pi);
    const run = this.runAt(this.papx, fc);
    const pap: Pap = { istd: run?.istd ?? 0 };
    const tap: Tap = { cells: [], borders: false };
    if (run?.g) this.applyPap(pap, run.g, run.off, run.off + run.len, tap);
    if (pap.huge != null && this.data) {
      const o = pap.huge;
      const cb = u16(this.data, o);
      this.applyPap(pap, this.data, o + 2, o + 2 + cb, tap);
    }
    this.applyPrm(this.pieces[pi].prm, (g, s, e) => this.applyPap(pap, g, s, e, tap));
    return { pap, tap };
  }

  applyPrm(prm: number, fn: (g: Uint8Array, s: number, e: number) => void) {
    if (!prm) return;
    if (prm & 1) {
      const g = this.prcs[prm >> 1];
      if (g) fn(g, 0, g.length);
    } else {
      const isprm = (prm >> 1) & 0x7f;
      if (!isprm) return;
      const op = PRM0_SPRMS[isprm];
      if (!op) return;
      fn(Uint8Array.of(op & 0xff, op >> 8, prm >> 8), 0, 3);
    }
  }

  // ---------------------------------------------------------------- styles

  readStyles() {
    const [fc, lcb] = this.fib(1);
    const t = this.table;
    const st = new StyleSheet();
    this.wd.styles = st;
    if (!lcb) { this.wd.styles = StyleSheet.createDefault(); return; }
    const cbStshi = u16(t, fc);
    const s = fc + 2;
    const cstd = u16(t, s);
    const cbBase = u16(t, s + 2);
    const ftc = u16(t, s + 12);
    this.defaultFont = this.fonts[ftc] || 'Times New Roman';
    st.docDefaults = { rPr: { font: this.defaultFont, size: 10 }, pPr: { spAfter: 0, line: 240, lineRule: 'auto' } };
    interface Raw { istd: number; sti: number; stk: number; base: number; next: number; name: string; papx?: [number, number]; chpx?: [number, number] }
    const raws: Raw[] = [];
    let p = s + cbStshi;
    for (let istd = 0; istd < cstd && p + 2 <= fc + lcb; istd++) {
      const cb = u16(t, p); p += 2;
      if (!cb) continue;
      const o = p;
      p += cb;
      const sti = u16(t, o) & 0x0fff;
      const w1 = u16(t, o + 2), w2 = u16(t, o + 4);
      const stk = w1 & 0xf, base = w1 >> 4, cupx = w2 & 0xf, next = w2 >> 4;
      let q = o + cbBase;
      const cch = u16(t, q);
      const name = utf16(t, q + 2, cch);
      q += 2 + 2 * cch + 2;
      if ((q - o) & 1) q++;
      const r: Raw = { istd, sti, stk, base, next, name };
      const upx: [number, number][] = [];
      for (let k = 0; k < cupx && q + 2 <= o + cb; k++) {
        const len = u16(t, q);
        upx.push([q + 2, len]);
        q += 2 + len;
        if (len & 1) q++;
      }
      if (stk === 1) { r.papx = upx[0]; r.chpx = upx[1]; }
      else if (stk === 2) r.chpx = upx[0];
      else if (stk === 3) { r.papx = upx[1]; r.chpx = upx[2]; }
      raws.push(r);
    }
    const byIstd = new Map(raws.map((r) => [r.istd, r]));
    const used = new Set<string>();
    const pascal = (n: string) => n.split(/[^\p{L}\p{N}]+/u).filter(Boolean).map((w) => w[0].toUpperCase() + w.slice(1)).join('') || 'Style';
    for (const r of raws) {
      const name = r.name.split(',')[0].trim() || `Style${r.istd}`;
      if (r.stk === 2 && (r.sti === 65 || name === 'Default Paragraph Font')) continue;
      if (r.stk === 4 || (r.stk === 3 && (r.sti === 105 || name === 'Normal Table' || name === 'Table Normal'))) continue;
      let id = r.istd === 0 ? 'Normal' : pascal(name);
      while (used.has(id)) id += 'X';
      used.add(id);
      this.styleIds.set(r.istd, id);
      this.styleTypes.set(r.istd, r.stk);
    }
    const done = new Set<number>();
    const build = (r: Raw, depth = 0) => {
      if (done.has(r.istd) || depth > 20) return;
      const id = this.styleIds.get(r.istd);
      if (!id) { done.add(r.istd); return; }
      const baseRaw = r.base !== 0x0fff ? byIstd.get(r.base) : undefined;
      if (baseRaw) build(baseRaw, depth + 1);
      const baseId = baseRaw ? this.styleIds.get(baseRaw.istd) ?? null : null;
      const name = r.name.split(',')[0].trim();
      const h = /^heading (\d)$/i.exec(name);
      const def: StyleDef = {
        id, name: r.istd === 0 ? 'Normal' : h ? `heading ${h[1]}` : name, type: r.stk === 2 ? 'character' : r.stk === 3 ? 'table' : 'paragraph',
        basedOn: baseId, next: null, pPr: {}, rPr: {},
      };
      st.add(def);
      const baseRun = st.resolveRun(def.type === 'character' ? null : baseId, def.type === 'character' ? baseId : null);
      if (r.chpx) { const c: Chp = {}; this.applyChp(c, t, r.chpx[0], r.chpx[0] + r.chpx[1], baseRun); def.rPr = cleanRun(c); }
      if (r.papx && r.papx[1] >= 2) {
        const pa: Pap = {};
        this.applyPap(pa, t, r.papx[0] + 2, r.papx[0] + r.papx[1]);
        def.pPr = this.paraFromPap(pa);
        if (pa.tabsAdd?.length) def.pPr.tabs = pa.tabsAdd.map((x) => ({ val: x.val, pos: x.pos, leader: x.leader }));
      }
      if (h) { def.pPr.outlineLvl = +h[1] - 1; def.quick = true; }
      done.add(r.istd);
    };
    for (const r of raws) build(r);
    for (const r of raws) {
      const def = st.get(this.styleIds.get(r.istd) || '');
      if (def && r.next !== 0x0fff && r.next !== r.istd) def.next = this.styleIds.get(r.next) || null;
    }
    if (!st.get('Normal')) st.add({ id: 'Normal', name: 'Normal', type: 'paragraph', pPr: {}, rPr: {} });
    for (const need of ['Hyperlink', 'FootnoteReference', 'FootnoteText', 'EndnoteReference', 'EndnoteText']) {
      if (!st.get(need)) { const d = StyleSheet.defaults().get(need); if (d) st.add(JSON.parse(JSON.stringify(d))); }
    }
  }

  paraFromPap(pa: Pap): ParaProps {
    const o: ParaProps = {};
    for (const k of ['align', 'indLeft', 'indRight', 'indFirst', 'spBefore', 'spAfter', 'line', 'lineRule', 'keepNext', 'keepLines', 'pageBreakBefore', 'shading', 'outlineLvl', 'contextualSpacing'] as const) if ((pa as any)[k] !== undefined) (o as any)[k] = (pa as any)[k];
    if (pa.ilfo !== undefined) { o.numId = pa.ilfo ? String(pa.ilfo) : '0'; o.ilvl = pa.ilvl ?? 0; }
    else if (pa.ilvl !== undefined) o.ilvl = pa.ilvl;
    return o;
  }

  // ---------------------------------------------------------------- lists

  readLists() {
    const t = this.table;
    const num = this.wd.numbering;
    const [fcL, lcbL] = this.fib(73);
    if (lcbL) {
      const c = i16(t, fcL);
      let lvlPos = fcL + lcbL;
      for (let i = 0; i < c; i++) {
        const o = fcL + 2 + 28 * i;
        const lsid = i32(t, o);
        const simple = !!(t[o + 26] & 1);
        const absId = String(i + 1);
        const levels: NumLevel[] = [];
        for (let l = 0; l < (simple ? 1 : 9); l++) {
          const r = this.readLvl(lvlPos, l);
          levels.push(r.lvl);
          lvlPos = r.end;
        }
        num.abstracts.set(absId, { id: absId, levels, multiLevelType: simple ? 'singleLevel' : t[o + 26] & 0x10 ? 'hybridMultilevel' : 'multilevel' });
        this.lstToAbs.set(lsid, absId);
      }
    }
    const [fcF, lcbF] = this.fib(74);
    if (lcbF) {
      const n = i32(t, fcF);
      let dataPos = fcF + 4 + 16 * n;
      for (let i = 0; i < n; i++) {
        const o = fcF + 4 + 16 * i;
        const lsid = i32(t, o);
        const clfolvl = t[o + 12];
        const absId = this.lstToAbs.get(lsid);
        const overrides: Record<number, number> = {};
        dataPos += 4; // cp
        for (let k = 0; k < clfolvl; k++) {
          const start = i32(t, dataPos);
          const fl = t[dataPos + 4];
          const ilvl = fl & 0xf;
          if (fl & 0x10) overrides[ilvl] = start;
          dataPos += 8;
          if (fl & 0x20) { const r = this.readLvl(dataPos, ilvl); dataPos = r.end; overrides[ilvl] = r.lvl.start; }
        }
        if (absId) num.nums.set(String(i + 1), { id: String(i + 1), abstractId: absId, startOverrides: overrides });
      }
    }
  }

  readLvl(o: number, ilvl: number): { lvl: NumLevel; end: number } {
    const t = this.table;
    const start = i32(t, o);
    const nfc = t[o + 4];
    const jc = t[o + 5] & 3;
    const follow = t[o + 15];
    const cbChpx = t[o + 24], cbPapx = t[o + 25];
    let q = o + 28;
    const pa: Pap = {};
    this.applyPap(pa, t, q, q + cbPapx);
    q += cbPapx;
    const c: Chp = {};
    this.applyChp(c, t, q, q + cbChpx, {});
    q += cbChpx;
    const cch = u16(t, q);
    let text = '';
    for (let i = 0; i < cch; i++) { const ch = u16(t, q + 2 + 2 * i); text += ch < 9 ? `%${ch + 1}` : String.fromCharCode(ch); }
    q += 2 + 2 * cch;
    const numFmt = nfcToNumFmt(nfc);
    const lvl: NumLevel = {
      ilvl, start, numFmt, lvlText: text, jc: ['left', 'center', 'right'][jc] || 'left',
      indLeft: pa.indLeft ?? 720 * (ilvl + 1), hanging: pa.indFirst != null ? -pa.indFirst : 360,
      suff: follow === 1 ? 'space' : follow === 2 ? 'nothing' : 'tab',
    };
    const rp = cleanRun(c);
    if (Object.keys(rp).length) lvl.rPr = rp;
    return { lvl, end: q };
  }

  readDop() {
    const [fc, lcb] = this.fib(31);
    if (lcb < 12) return;
    this.wd.settings.evenAndOddHeaders = !!(this.table[fc] & 1);
    const tab = u16(this.table, fc + 10);
    if (tab) this.wd.settings.defaultTabStop = tab;
  }

  // ---------------------------------------------------------------- sections

  readSections() {
    const [fc, lcb] = this.fib(6);
    const p = plc(this.table, fc, lcb, 12);
    for (let i = 0; i < p.cps.length - 1; i++) {
      const fcSepx = u32(this.table, p.data(i) + 2);
      const s: SectionProps = { pageWidth: 12240, pageHeight: 15840, marginTop: 1440, marginBottom: 1440, marginLeft: 1800, marginRight: 1800, header: 720, footer: 720, gutter: 0, orientation: 'portrait', titlePg: false, cols: 1, type: 'nextPage' };
      if (fcSepx !== 0xffffffff && fcSepx + 2 < this.main.length) {
        const cb = u16(this.main, fcSepx);
        eachSprm(this.main, fcSepx + 2, fcSepx + 2 + cb, (op, q) => {
          const g = this.main;
          switch (op) {
            case 0xb01f: s.pageWidth = u16(g, q); break;
            case 0xb020: s.pageHeight = u16(g, q); break;
            case 0xb021: s.marginLeft = u16(g, q); break;
            case 0xb022: s.marginRight = u16(g, q); break;
            case 0x9023: s.marginTop = Math.abs(i16(g, q)); break;
            case 0x9024: s.marginBottom = Math.abs(i16(g, q)); break;
            case 0xb025: s.gutter = u16(g, q); break;
            case 0xb017: s.header = u16(g, q); break;
            case 0xb018: s.footer = u16(g, q); break;
            case 0x301d: s.orientation = g[q] === 2 ? 'landscape' : 'portrait'; break;
            case 0x500b: s.cols = u16(g, q) + 1; break;
            case 0x3009: s.type = ['continuous', 'nextColumn', 'nextPage', 'evenPage', 'oddPage'][g[q]] || 'nextPage'; break;
            case 0x300a: s.titlePg = !!g[q]; break;
            case 0x501c: case 0x7044: if (s.pgNumStart !== undefined || true) s.pgNumStart = u16(g, q); break;
            case 0x3011: if (!g[q]) s.pgNumStart = null; break;
          }
        });
      }
      if (s.pgNumStart != null && !(this.pgnRestart(fcSepx))) s.pgNumStart = null;
      this.sections.push(s);
      this.sectionEnds.push(p.cps[i + 1]);
    }
  }

  pgnRestart(fcSepx: number): boolean {
    if (fcSepx === 0xffffffff) return false;
    let r = false;
    const cb = u16(this.main, fcSepx);
    eachSprm(this.main, fcSepx + 2, fcSepx + 2 + cb, (op, q) => { if (op === 0x3011) r = !!this.main[q]; });
    return r;
  }

  // ---------------------------------------------------------------- bookmarks, notes, shapes

  readBookmarks() {
    const names = sttb(this.table, ...this.fib(21)).strings;
    if (!names.length) return;
    const [fcF, lcbF] = this.fib(22), [fcL, lcbL] = this.fib(23);
    const bkf = plc(this.table, fcF, lcbF, 4);
    const bkl = plc(this.table, fcL, lcbL, 0);
    const add = (cp: number, v: { name: string; kind: 'start' | 'end' }) => { const a = this.bookmarks.get(cp) || []; a.push(v); this.bookmarks.set(cp, a); };
    for (let i = 0; i < names.length && i < bkf.cps.length - 1; i++) {
      const start = bkf.cps[i];
      const ibkl = u16(this.table, bkf.data(i));
      const end = bkl.cps[ibkl] ?? start;
      if (start > this.ccp.text) continue;
      add(start, { name: names[i], kind: 'start' });
      add(Math.min(end, this.ccp.text), { name: names[i], kind: 'end' });
    }
  }

  readNotesRefs() {
    for (const [kind, idx] of [['footnote', 2], ['endnote', 46]] as const) {
      const [fc, lcb] = this.fib(idx);
      const p = plc(this.table, fc, lcb, 2);
      for (let i = 0; i < p.cps.length - 1; i++) this.noteRefs.set(p.cps[i], { kind, id: String(i + 1) });
    }
  }

  readNotes() {
    const starts = { footnote: this.ccp.text, endnote: this.ccp.text + this.ccp.ftn + this.ccp.hdd + this.ccp.atn };
    for (const [kind, idx] of [['footnote', 3], ['endnote', 47]] as const) {
      const [fc, lcb] = this.fib(idx);
      const p = plc(this.table, fc, lcb, 0);
      const map = kind === 'footnote' ? this.wd.footnotes : this.wd.endnotes;
      for (let i = 0; i < p.cps.length - 2 || (i < p.cps.length - 1 && i < [...this.noteRefs.values()].filter((r) => r.kind === kind).length); i++) {
        const a = starts[kind] + p.cps[i], z = starts[kind] + p.cps[i + 1];
        this.b = new DocBuilder();
        this.story(a, z, kind);
        map.set(String(i + 1), this.b.finish());
      }
    }
  }

  readHeaders() {
    const [fc, lcb] = this.fib(11);
    if (!lcb) return;
    const cps: number[] = [];
    for (let i = 0; i < lcb / 4; i++) cps.push(u32(this.table, fc + 4 * i));
    const base = this.ccp.text + this.ccp.ftn;
    const nsec = Math.floor((cps.length - 1 - 6) / 6);
    const kinds: [HeaderKind, 'headers' | 'footers'][] = [['even', 'headers'], ['default', 'headers'], ['even', 'footers'], ['default', 'footers'], ['first', 'headers'], ['first', 'footers']];
    for (let j = 0; j < 6; j++) {
      let found: [number, number] | null = null;
      for (let s = 0; s < nsec; s++) {
        const k = 6 + 6 * s + j;
        if (k + 1 >= cps.length) break;
        if (cps[k + 1] > cps[k]) found = [cps[k], cps[k + 1]];
      }
      if (!found) continue;
      this.b = new DocBuilder();
      this.story(base + found[0], base + found[1], 'header');
      const doc = this.b.finish();
      // the story's final paragraph mark is a guard
      let content = doc;
      if (doc.childCount > 1 && doc.lastChild!.type.name === 'paragraph' && doc.lastChild!.childCount === 0) content = doc.copy(doc.content.cut(0, doc.content.size - doc.lastChild!.nodeSize));
      const [kind, where] = kinds[j];
      if (content.textContent.trim() || content.childCount > 1 || (content.firstChild && content.firstChild.childCount)) this.wd[where][kind] = content;
    }
  }

  readShapes() {
    const [fcSpa, lcbSpa] = this.fib(40);
    const p = plc(this.table, fcSpa, lcbSpa, 26);
    for (let i = 0; i < p.cps.length - 1; i++) {
      const d = p.data(i);
      this.spa.set(p.cps[i], { lid: i32(this.table, d), w: i32(this.table, d + 12) - i32(this.table, d + 4), h: i32(this.table, d + 16) - i32(this.table, d + 8) });
    }
    const [fc, lcb] = this.fib(50);
    if (!lcb || !this.spa.size) return;
    const t = this.table;
    const walk = (s: number, e: number, fn: (type: number, inst: number, o: number, len: number) => boolean | void) => {
      let q = s;
      while (q + 8 <= e) {
        const vi = u16(t, q), type = u16(t, q + 2), len = u32(t, q + 4);
        const recurse = fn(type, vi >> 4, q + 8, len);
        if ((vi & 0xf) === 0xf && recurse !== false) walk(q + 8, Math.min(e, q + 8 + len), fn);
        q += 8 + len;
      }
    };
    let curSp: number | null = null;
    walk(fc, fc + lcb, (type, inst, o, len) => {
      if (type === 0xf007) {
        // FBSE
        const cbName = t[o + 33];
        const size = u32(t, o + 20);
        const foDelay = u32(t, o + 28);
        let blip: { bytes: Uint8Array; mime: string } | null = null;
        if (len > 36 + cbName) blip = findBlip(t, o + 36 + cbName, o + len);
        else if (foDelay !== 0xffffffff && size) blip = findBlip(this.main, foDelay, Math.min(this.main.length, foDelay + size));
        this.blips.push(blip);
        return false;
      }
      if (type === 0xf00a) { curSp = u32(t, o); this.shapes.set(curSp, { pib: 0 }); }
      if (type === 0xf00b && curSp !== null) {
        for (let k = 0; k < inst; k++) {
          const opid = u16(t, o + 6 * k), val = u32(t, o + 6 * k + 2);
          const pid = opid & 0x3fff;
          if (pid === 0x104) this.shapes.get(curSp)!.pib = val;
          if (pid === 0x80) this.shapes.get(curSp)!.txbx = val;
        }
      }
      return true;
    });
  }

  readTextboxes() {
    const [fc, lcb] = this.fib(56);
    const p = plc(this.table, fc, lcb, 22);
    const base = this.ccp.text + this.ccp.ftn + this.ccp.hdd + this.ccp.atn + this.ccp.edn;
    for (let i = 0; i < p.cps.length - 1; i++) {
      const lid = i32(this.table, p.data(i) + 14);
      this.txbxStories.set(lid, [base + p.cps[i], base + p.cps[i + 1]]);
    }
  }

  // ---------------------------------------------------------------- stories

  /** Parse the text range [start, end) as paragraphs and tables into this.b. */
  story(start: number, end: number, kind: 'main' | 'footnote' | 'endnote' | 'header' | 'txbx') {
    const text = this.text;
    let ps = start;
    const fields: { inst: string; sep: boolean; mode: 'link' | 'inline' | 'pass' | 'inst'; res: string; marks: RunFmt | null; link: RunFmt['link'] }[] = [];
    let link: RunFmt['link'] = null;
    const st = this.wd.styles;
    const rowEnds = (depth: number) => { void depth; };
    void rowEnds;
    while (ps < end) {
      // paragraph end: \r, cell mark, or a section break at a section boundary
      let pe = ps;
      while (pe < end) {
        const c = text.charCodeAt(pe);
        if (c === 13 || c === 7) break;
        if (c === 12 && kind === 'main' && this.sectionEnds.includes(pe + 1) && pe + 1 < this.ccp.text) break;
        pe++;
      }
      if (pe >= end) pe = end - 1;
      const term = text.charCodeAt(pe);
      const { pap, tap } = this.papAt(pe);
      const depth = pap.itap ?? (pap.inTable ? 1 : 0);
      const rowEnd = depth === 1 ? !!pap.ttp && term === 7 || (!!pap.ttp && depth === 1) : depth > 1 && !!pap.innerTtp;
      if (rowEnd && depth > 0) {
        this.syncTable(depth, false);
        this.endRow(tap);
        ps = pe + 1;
        continue;
      }
      this.syncTable(depth, true);
      const styleId = this.styleIds.get(pap.istd ?? 0) ?? null;
      const paraStyle = styleId && st.get(styleId)?.type === 'paragraph' ? styleId : null;
      // runs
      let lastKey = -1;
      let fmt: RunFmt = {};
      let chp: Chp = {};
      for (let cp = ps; cp < pe; cp++) {
        if (kind === 'main') this.emitBookmarks(cp);
        const pi = this.pieceIdx(cp);
        const fc = this.fcOf(cp, pi);
        const run = this.runAt(this.chpx, fc);
        const key = (run ? run.fcStart : -2) * 1024 + pi;
        if (key !== lastKey) {
          lastKey = key;
          chp = {};
          const cstyle = (c: Chp) => (c.istd !== undefined ? this.styleIds.get(c.istd) : undefined);
          const pre: Chp = {};
          if (run?.g) this.applyChp(pre, run.g, run.off, run.off + run.len, {});
          this.applyPrm(this.pieces[pi].prm, (g, s, e) => this.applyChp(pre, g, s, e, {}));
          const cs = cstyle(pre);
          const base = st.resolveRun(paraStyle, cs && st.get(cs)?.type === 'character' ? cs : null);
          if (run?.g) this.applyChp(chp, run.g, run.off, run.off + run.len, base);
          this.applyPrm(this.pieces[pi].prm, (g, s, e) => this.applyChp(chp, g, s, e, base));
          fmt = cleanRun(chp);
          for (const k of Object.keys(fmt) as (keyof RunProps)[]) if ((fmt as any)[k] === (base as any)[k]) delete (fmt as any)[k];
          if (cs && st.get(cs)?.type === 'character') fmt.cstyle = cs;
        }
        if (chp.del) continue;
        const ch = text.charCodeAt(cp);
        const top = fields[fields.length - 1];
        // fields
        if (chp.spec || ch === 0x13 || ch === 0x14 || ch === 0x15) {
          if (ch === 0x13) {
            if (top && top.mode === 'inline') { this.flushInline(top); top.mode = 'pass'; }
            fields.push({ inst: '', sep: false, mode: top && !top.sep ? 'inst' : 'pass', res: '', marks: null, link: null });
            continue;
          }
          if (ch === 0x14 && top) {
            top.sep = true;
            const code = top.inst.trim();
            if (top.mode !== 'inst') {
              const hl = /^HYPERLINK\s+(?:\\l\s+)?"?([^"\s]*)"?(?:.*?\\l\s+"([^"]*)")?/i.exec(code);
              if (hl) {
                top.mode = 'link'; top.link = link;
                const anchorOnly = /^HYPERLINK\s+\\l/i.test(code);
                link = anchorOnly ? { href: '', anchor: hl[1] } : { href: hl[1], anchor: hl[2] || null };
              } else if (INLINE_FIELDS.test(code) && !/^(IF|SET|ASK|FILLIN|QUOTE|COMPARE|GOTOBUTTON|MACROBUTTON)\b/i.test(code)) top.mode = 'inline';
              else top.mode = 'pass';
            }
            continue;
          }
          if (ch === 0x15 && top) {
            fields.pop();
            const code = top.inst.trim();
            const parent = fields[fields.length - 1];
            if (top.mode === 'inst') { if (parent && !parent.sep) parent.inst += top.res; continue; }
            if (!top.sep) {
              if (INLINE_FIELDS.test(code) && !/^(XE|TC|RD|TA|SET|ASK)\b/i.test(code)) this.b.field(code, '', { ...fmt, link });
              continue;
            }
            if (top.mode === 'link') link = top.link;
            if (top.mode === 'inline') this.b.field(code, top.res, top.marks || fmt);
            continue;
          }
          if (chp.spec) {
            this.special(ch, cp, chp, { ...fmt, link }, kind);
            continue;
          }
        }
        const s = this.char(ch, chp);
        if (s === null) continue;
        if (top && !top.sep) { top.inst += s; continue; }
        if (top && top.mode === 'inst') { top.res += s; continue; }
        if (top && top.mode === 'inline') { if (!top.marks) top.marks = { ...fmt, link }; top.res += s; continue; }
        if (s === '\f' && kind !== 'main') continue;
        this.b.text(s, { ...fmt, link });
      }
      if (kind === 'main') this.emitBookmarks(pe);
      // a field result running over the paragraph end becomes plain text
      for (const f of fields) if (f.mode === 'inline') { this.flushInline(f); f.mode = 'pass'; }
      const attrs = this.paraAttrs(pap, paraStyle);
      if (term === 12 && kind === 'main') {
        const si = this.sectionEnds.indexOf(pe + 1);
        if (si >= 0 && si < this.sections.length - 1) attrs.sectPr = this.sections[si];
      }
      this.b.endPara(attrs);
      if (depth > 0 && ((depth === 1 && term === 7) || (depth > 1 && pap.innerCell))) this.b.endCell();
      ps = pe + 1;
    }
    this.syncTable(0, false);
  }

  flushInline(f: { res: string; marks: RunFmt | null }) {
    if (f.res) this.b.text(f.res, f.marks || {});
    f.res = '';
  }

  emitBookmarks(cp: number) {
    const list = this.bookmarks.get(cp);
    if (!list) return;
    for (const v of list) if (v.kind === 'end') this.b.bookmark(v.name, 'end');
    for (const v of list) if (v.kind === 'start') this.b.bookmark(v.name, 'start');
    // zero-length bookmarks: the end was emitted before the start
    for (const v of list) if (v.kind === 'start' && list.some((x) => x.kind === 'end' && x.name === v.name)) this.b.bookmark(v.name, 'end');
    this.bookmarks.delete(cp);
  }

  char(ch: number, chp: Chp): string | null {
    switch (ch) {
      case 9: return '\t';
      case 11: return '\x0b';
      case 12: return '\f';
      case 14: return '\x0e';
      case 30: return '‑';
      case 31: return '­';
      case 0: case 1: case 2: case 3: case 4: case 5: case 6: case 8: case 10: case 7: case 13: return null;
    }
    if (ch < 32) return null;
    void chp;
    return String.fromCharCode(ch);
  }

  special(ch: number, cp: number, chp: Chp, fmt: RunFmt, kind: string) {
    switch (ch) {
      case 0x01: {
        if (chp.data || chp.picLoc == null || !this.data) return;
        const pic = this.picture(chp.picLoc);
        if (pic) this.b.image(pic.src, pic.w, pic.h, { contentType: pic.contentType, placeholder: pic.placeholder }, fmt);
        return;
      }
      case 0x02: {
        if (kind !== 'main') return;
        const ref = this.noteRefs.get(cp);
        if (ref) this.b.footnoteRef(ref.id, ref.kind, fmt);
        return;
      }
      case 0x08: {
        const a = this.spa.get(cp);
        if (!a) return;
        const sh = this.shapes.get(a.lid);
        const blip = sh && sh.pib ? this.blips[sh.pib - 1] : null;
        if (blip) {
          const ia = imageAttrs(blip.bytes, blip.mime);
          this.b.image(ia.src, Math.abs(a.w) / 20 || null, Math.abs(a.h) / 20 || null, { contentType: ia.contentType, placeholder: ia.placeholder }, fmt);
          return;
        }
        const tx = this.txbxStories.get(a.lid);
        if (tx && kind === 'main') {
          // text box: its text flows inline at the anchor
          const s = this.text.slice(tx[0], tx[1]).replace(/[\x00-\x08\x0e-\x1f]/g, '').replace(/[\r\x07]+$/, '').replace(/[\r\x07]/g, '\x0b');
          if (s.trim()) this.b.text(s, fmt);
        }
        return;
      }
      case 0x28: {
        if (chp.sym) {
          const font = this.fonts[chp.sym.ftc];
          const c = chp.sym.ch;
          this.b.text(String.fromCharCode(c < 0x100 && font && /symbol|wingdings|webdings/i.test(font) ? 0xf000 + c : c), { ...fmt, font: font || fmt.font });
        } else this.b.text('(', fmt);
        return;
      }
    }
  }

  picture(fc: number): { src: string; contentType: string; placeholder: boolean; w: number | null; h: number | null } | null {
    const d = this.data!;
    if (fc + 0x44 > d.length) return null;
    const lcb = i32(d, fc);
    const cbHeader = u16(d, fc + 4);
    const mm = i16(d, fc + 6);
    const dxaGoal = i16(d, fc + 0x1c), dyaGoal = i16(d, fc + 0x1e);
    const mx = u16(d, fc + 0x20) || 1000, my = u16(d, fc + 0x22) || 1000;
    const crop = [i16(d, fc + 0x24), i16(d, fc + 0x26), i16(d, fc + 0x28), i16(d, fc + 0x2a)];
    let q = fc + cbHeader;
    if (mm === 0x66) q += 1 + d[q];
    const blip = findBlip(d, q, Math.min(d.length, fc + lcb));
    const w = ((dxaGoal - crop[0] - crop[2]) * mx) / 1000 / 20;
    const h = ((dyaGoal - crop[1] - crop[3]) * my) / 1000 / 20;
    if (!blip) return { src: '', contentType: '', placeholder: true, w: w || null, h: h || null };
    const ia = imageAttrs(blip.bytes, blip.mime);
    return { ...ia, w: w > 0 ? w : null, h: h > 0 ? h : null };
  }

  // ---------------------------------------------------------------- tables

  syncTable(depth: number, openCell: boolean) {
    const b = this.b;
    while (b.tableDepth > depth) {
      if (b.inCell) b.endCell();
      if (b.rowOpen) b.endRow();
      b.endTable();
    }
    while (b.tableDepth < depth) {
      if (b.tableDepth > 0) { if (!b.rowOpen) b.startRow(); if (!b.inCell) b.startCell(); }
      b.startTable({ borders: false });
    }
    if (depth > 0) {
      if (!b.rowOpen) b.startRow();
      if (openCell && !b.inCell) b.startCell();
    }
  }

  endRow(tap: Tap) {
    const b = this.b;
    if (b.inCell) b.endCell();
    const attrs: CellAttrs[] = tap.cells.map((c) => ({ widthTw: c.width > 0 ? c.width : null, vmerge: c.vmerge ?? null, hmerge: c.hmerge ?? null, valign: c.valign ?? null, background: c.bg ?? null }));
    const borders = tap.borders || tap.cells.some((c) => c.border);
    const t: any = (b as any).tables[(b as any).tables.length - 1];
    if (t) {
      if (borders) t.attrs.borders = true;
      if (tap.jc && tap.jc !== 'left') t.attrs.align = tap.jc;
      if (tap.width) t.attrs.widthTw = tap.width;
      if (tap.istd != null && this.styleIds.get(tap.istd)) t.attrs.styleId = this.styleIds.get(tap.istd);
    }
    b.endRow(attrs);
  }

  paraAttrs(pap: Pap, styleId: string | null): Partial<ParaAttrs> {
    const st = this.wd.styles;
    const base = st.resolvePara(styleId);
    const props = this.paraFromPap(pap);
    const a: Partial<ParaAttrs> = { styleId: styleId === st.defaultParagraphStyleId() ? null : styleId };
    for (const [k, v] of Object.entries(props)) {
      if (k === 'outlineLvl' || k === 'contextualSpacing') continue;
      if (k === 'numId' || k === 'ilvl') continue;
      if ((base as any)[k] !== v) (a as any)[k] = v;
    }
    if (props.numId !== undefined) {
      if (props.numId !== (base.numId ?? '0') || (props.ilvl ?? 0) !== (base.ilvl ?? 0)) {
        if (props.numId === '0' && !base.numId) { /* nothing */ } else { a.numId = props.numId; a.ilvl = props.ilvl ?? 0; }
      }
      const lvl = a.numId && a.numId !== '0' ? this.wd.numbering.level(a.numId, a.ilvl ?? 0) : base.numId ? this.wd.numbering.level(base.numId, props.ilvl ?? base.ilvl ?? 0) : undefined;
      if (lvl && a.indLeft === lvl.indLeft) delete a.indLeft;
      if (lvl && a.indFirst === -(lvl.hanging ?? 0)) delete a.indFirst;
    } else if (pap.ilvl !== undefined && base.numId && pap.ilvl !== (base.ilvl ?? 0)) a.ilvl = pap.ilvl;
    if (pap.tabsAdd?.length || pap.tabsDel?.length) {
      const tabs = (pap.tabsAdd || []).map((x) => ({ val: x.val, pos: x.pos, leader: x.leader }));
      for (const d of pap.tabsDel || []) if (!tabs.some((x) => x.pos === d)) tabs.push({ val: 'clear', pos: d, leader: null });
      a.extra = { tabs };
    }
    return a;
  }

  // ---------------------------------------------------------------- properties, variables, macros

  readProps() {
    const p = this.wd.props;
    const si = entry(this.cfb, '\u0005SummaryInformation');
    if (si) {
      const sets = propertySets(si);
      const v = sets[0]?.props;
      if (v) {
        const str = (k: number) => (typeof v.get(k) === 'string' ? (v.get(k) as string) : undefined);
        p.title = str(2); p.subject = str(3); p.creator = str(4); p.keywords = str(5); p.description = str(6);
        const tpl = str(7); if (tpl) this.wd.attachedTemplate = tpl;
        p.lastModifiedBy = str(8); p.revision = str(9); p.application = str(18);
        const d = (k: number) => { const x = v.get(k); return x instanceof Date ? x.toISOString().replace(/\.\d+Z$/, 'Z') : undefined; };
        p.created = d(12); p.modified = d(13);
      }
    }
    const dsi = entry(this.cfb, '\u0005DocumentSummaryInformation');
    if (dsi) {
      const sets = propertySets(dsi);
      const v = sets[0]?.props;
      if (v) {
        if (typeof v.get(2) === 'string') p.category = v.get(2) as string;
        if (typeof v.get(14) === 'string') p.manager = v.get(14) as string;
        if (typeof v.get(15) === 'string') p.company = v.get(15) as string;
      }
      const custom = sets[1];
      if (custom?.dict) for (const [pid, name] of custom.dict) {
        const val = custom.props.get(pid);
        if (val === undefined || name === '_PID_LINKBASE' || name === '_PID_HLINKS') continue;
        this.wd.customProps.set(name, val instanceof Date ? val.toISOString() : (val as any));
      }
    }
    for (const k of Object.keys(p) as (keyof typeof p)[]) if (p[k] === undefined || p[k] === '') delete p[k];
    const assoc = sttb(this.table, ...this.fib(32)).strings;
    if (assoc[1]) this.wd.attachedTemplate = assoc[1].split(/[\\/]/).pop() || assoc[1];
  }

  readVariables() {
    const [fc, lcb] = this.fib(60);
    if (!lcb) return;
    const t = this.table;
    const r = sttb(t, fc, lcb);
    let p = r.end;
    for (const name of r.strings) {
      if (p + 2 > fc + lcb) break;
      const cch = u16(t, p);
      const val = utf16(t, p + 2, cch);
      p += 2 + 2 * cch;
      this.wd.variables.set(name, val);
    }
  }

  readVba() {
    const prefix = this.cfb.FullPaths.find((x) => /^[^/]*\/Macros\/VBA\/dir$/i.test(x));
    if (!prefix) return;
    try {
      // a vbaProject.bin with the Macros storage at its root, so saving as .docm keeps it unchanged
      const out = CFB.utils.cfb_new();
      for (let i = 0; i < this.cfb.FullPaths.length; i++) {
        const fp = this.cfb.FullPaths[i];
        const m = /^[^/]*\/Macros\/(.+[^/])$/i.exec(fp);
        if (!m || this.cfb.FileIndex[i].type !== 2) continue;
        const c: any = this.cfb.FileIndex[i].content;
        CFB.utils.cfb_add(out, '/' + m[1], c instanceof Uint8Array ? c : Uint8Array.from(c || []));
      }
      const bin = new Uint8Array(CFB.write(out, { type: 'array' } as any) as any);
      const vba: VbaProjectData = readVbaProject(bin);
      this.wd.vba = vba;
    } catch (e: any) {
      this.wd.warnings.push('VBA projesi okunamadı: ' + (e?.message || e));
    }
  }
}

/** Isprm (Prm0) → sprm opcode, for single-sprm piece modifiers. */
const PRM0_SPRMS: Record<number, number> = {
  0x04: 0x4600, 0x05: 0x2403, 0x07: 0x2405, 0x08: 0x2406, 0x09: 0x2407, 0x0c: 0x240c, 0x0e: 0x840e, 0x0f: 0x840f, 0x11: 0x8411,
  0x13: 0xa413, 0x14: 0xa414, 0x16: 0x2416, 0x17: 0x2417, 0x35: 0x0835, 0x36: 0x0836, 0x37: 0x0837, 0x38: 0x0838, 0x39: 0x0839,
  0x3a: 0x083a, 0x3b: 0x083b, 0x3c: 0x083c, 0x3e: 0x2a3e, 0x42: 0x2a42, 0x48: 0x2a48, 0x0a: 0x260a, 0x2c: 0x2a0c, 0x47: 0x2a53 & 0, 0x53: 0x2a53,
};

function cleanRun(c: Chp): RunProps {
  const o: RunProps = {};
  for (const k of ['bold', 'italic', 'underline', 'strike', 'dstrike', 'vertAlign', 'font', 'size', 'color', 'highlight', 'shade', 'caps', 'smallCaps', 'hidden', 'spacing'] as const) if ((c as any)[k] !== undefined) (o as any)[k] = (c as any)[k];
  if (o.vertAlign === 'baseline') delete o.vertAlign;
  if (o.underline === 'none') o.underline = 'none';
  return o;
}

// ================================================================== OfficeArt blips

/** Find the first picture (blip) record in [s, e) and return its bytes. */
export function findBlip(b: Uint8Array, s: number, e: number): { bytes: Uint8Array; mime: string } | null {
  let q = s;
  while (q + 8 <= e) {
    const vi = u16(b, q), type = u16(b, q + 2), len = u32(b, q + 4);
    const inst = vi >> 4;
    const o = q + 8;
    const end = Math.min(e, o + len);
    if ((vi & 0xf) === 0xf) { const r = findBlip(b, o, end); if (r) return r; }
    else if (type === 0xf007) { const cbName = b[o + 33]; const r = findBlip(b, o + 36 + cbName, end); if (r) return r; }
    else if (type >= 0xf018 && type <= 0xf117) {
      const two = (x: number) => (inst === x ? 32 : 16);
      switch (type) {
        case 0xf01a: case 0xf01b: case 0xf01c: {
          const uid = two(type === 0xf01a ? 0x3d5 : type === 0xf01b ? 0x217 : 0x543);
          const h = o + uid;
          const compressed = b[h + 32] === 0;
          let data = b.subarray(h + 34, end);
          if (compressed) { try { data = unzlibSync(data); } catch { /* keep raw */ } }
          const mime = type === 0xf01a ? 'image/x-emf' : type === 0xf01b ? 'image/x-wmf' : 'image/x-pict';
          if (type === 0xf01b && !(data[0] === 0xd7 && data[1] === 0xcd)) {
            // add a placeable header from the record's bounds (rcBounds: 4×i32 in EMU-free units)
            const w = i32(b, h + 12) - i32(b, h + 4), hh = i32(b, h + 16) - i32(b, h + 8);
            const ph = new Uint8Array(22);
            const dv = new DataView(ph.buffer);
            dv.setUint32(0, 0x9ac6cdd7, true);
            dv.setInt16(10, Math.min(32767, w || 1440), true); dv.setInt16(12, Math.min(32767, hh || 1440), true);
            dv.setUint16(14, 1440, true);
            let x = 0; for (let i = 0; i < 10; i++) x ^= dv.getUint16(i * 2, true);
            dv.setUint16(20, x, true);
            const out = new Uint8Array(22 + data.length); out.set(ph); out.set(data, 22); data = out;
          }
          return { bytes: data, mime };
        }
        case 0xf01d: case 0xf02a: { const data = b.subarray(o + (inst === 0x46b || inst === 0x6e3 ? 33 : 17), end); return { bytes: data, mime: 'image/jpeg' }; }
        case 0xf01e: { const data = b.subarray(o + two(0x6e1) + 1, end); return { bytes: data, mime: 'image/png' }; }
        case 0xf01f: { const data = dibToBmp(b.subarray(o + two(0x7a9) + 1, end)); return { bytes: data, mime: 'image/bmp' }; }
        case 0xf029: { const data = b.subarray(o + two(0x6e5) + 1, end); return { bytes: data, mime: 'image/tiff' }; }
      }
    }
    q = o + len;
  }
  return null;
}

// ================================================================== OLE property sets

export interface PropertySet { fmtid: string; props: Map<number, string | number | boolean | Date>; dict?: Map<number, string> }

export function propertySets(b: Uint8Array): PropertySet[] {
  const out: PropertySet[] = [];
  if (b.length < 48 || u16(b, 0) !== 0xfffe) return out;
  const n = u32(b, 24);
  for (let i = 0; i < n && i < 4; i++) {
    const fmtid = [...b.subarray(28 + 20 * i, 44 + 20 * i)].map((x) => x.toString(16).padStart(2, '0')).join('');
    const so = u32(b, 44 + 20 * i);
    if (so + 8 > b.length) continue;
    const count = u32(b, so + 4);
    const entries: [number, number][] = [];
    for (let k = 0; k < count; k++) entries.push([u32(b, so + 8 + 8 * k), u32(b, so + 12 + 8 * k)]);
    let cp = 1252;
    const cpe = entries.find(([pid]) => pid === 1);
    if (cpe) cp = u16(b, so + cpe[1] + 4);
    const label = codepageLabel(cp === 1200 ? 1200 : cp);
    const set: PropertySet = { fmtid, props: new Map() };
    for (const [pid, off] of entries) {
      const o = so + off;
      if (o + 4 > b.length) continue;
      if (pid === 0) {
        // dictionary
        const dict = new Map<number, string>();
        const c = u32(b, o);
        let q = o + 4;
        for (let k = 0; k < c && q + 8 <= b.length; k++) {
          const id = u32(b, q), cch = u32(b, q + 4);
          q += 8;
          if (cp === 1200) { dict.set(id, utf16(b, q, cch).replace(/\0+$/, '')); q += 2 * cch; q = (q + 3) & ~3; }
          else { dict.set(id, decodeText(b.subarray(q, q + cch), label).replace(/\0+$/, '')); q += cch; }
        }
        set.dict = dict;
        continue;
      }
      const type = u16(b, o);
      let v: string | number | boolean | Date | undefined;
      switch (type) {
        case 2: v = i16(b, o + 4); break;
        case 3: case 0x16: v = i32(b, o + 4); break;
        case 0x13: case 0x17: v = u32(b, o + 4); break;
        case 5: v = new DataView(b.buffer, b.byteOffset + o + 4, 8).getFloat64(0, true); break;
        case 0xb: v = u16(b, o + 4) !== 0; break;
        case 0x1e: { const cb = u32(b, o + 4); v = cp === 1200 ? utf16(b, o + 8, cb / 2) : decodeText(b.subarray(o + 8, o + 8 + cb), label); v = (v as string).replace(/\0+$/, ''); break; }
        case 0x1f: { const cch = u32(b, o + 4); v = utf16(b, o + 8, cch).replace(/\0+$/, ''); break; }
        case 0x40: {
          const lo = u32(b, o + 4), hi = u32(b, o + 8);
          const ms = (hi * 0x100000000 + lo) / 10000 - 11644473600000;
          if (ms > 0) v = new Date(ms);
          break;
        }
      }
      if (v !== undefined) set.props.set(pid, v);
    }
    out.push(set);
  }
  return out;
}

// ================================================================== entry points

export function isOle(bytes: Uint8Array): boolean {
  return bytes.length > 8 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0;
}

export function readDoc(bytes: Uint8Array, opts: DocReadOptions = {}): WordDocument {
  return new DocReader().read(bytes, opts);
}

/**
 * Save as .doc: Word, LibreOffice and Pages open RTF content in a .doc file as a normal document.
 * Text, formatting, styles, lists, tables, pictures, notes, headers and footers are kept; macros are not
 * (save as .docm or .dotm to keep them).
 */
export function writeDoc(wd: WordDocument): Uint8Array {
  return writeRtf(wd);
}

export { HIGHLIGHT_NAMES, sniffImageType };
