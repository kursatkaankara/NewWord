/**
 * Word character positions ↔ ProseMirror positions, stories (main text, headers, footers,
 * footnotes) and the per-document context used by the object model.
 *
 * Word sees a story as a flat sequence of character positions: paragraph text followed by a
 * paragraph mark (\r); the last paragraph of a table cell ends with an end-of-cell mark and each
 * table row ends with an end-of-row mark (both read back as \r\x07). Inline objects (pictures,
 * fields, breaks, footnote references) occupy one position each.
 */
import { Node as PMNode, Mark, Fragment } from 'prosemirror-model';
import { Transform, Mappable } from 'prosemirror-transform';
import { EditorState, Transaction, TextSelection, Selection as PMSelection } from 'prosemirror-state';
import { schema, fieldDisplay } from '../model/schema';
import { WordDocument, HeaderKind, emptyDoc } from '../model/document';

export interface ParaSeg {
  kind: 'para';
  w: number; // Word position of the first character
  len: number; // inline positions (node.content.size)
  pm: number; // ProseMirror position of the content start
  pos: number; // ProseMirror position of the paragraph node
  node: PMNode;
  mark: 'para' | 'cell' | 'end';
  cell: { pos: number; node: PMNode } | null;
  table: { pos: number; node: PMNode } | null;
  row: { pos: number; node: PMNode; index: number } | null;
  cellIndex: number;
  depth: number;
  index: number; // index in segs
}
export interface RowSeg {
  kind: 'row';
  w: number;
  len: 0;
  pm: number;
  pos: number; // row node position
  node: PMNode;
  table: { pos: number; node: PMNode };
  rowIndex: number;
  depth: number;
  index: number;
}
export type Seg = ParaSeg | RowSeg;

export interface TableInfo { pos: number; node: PMNode; w: number; end: number; depth: number; rows: { pos: number; node: PMNode; w: number; end: number; cells: { pos: number; node: PMNode; w: number; end: number }[] }[] }

export class TextMap {
  segs: Seg[] = [];
  flat = '';
  length = 0;
  fieldText = new Map<number, string>();
  tables: TableInfo[] = [];
  private _words: number[] | null = null;
  private _sentences: number[] | null = null;

  constructor(public doc: PMNode) {
    const chars: string[] = [];
    const segs = this.segs;
    const self = this;
    let w = 0;
    function addPara(node: PMNode, pos: number, ctx: { cell: ParaSeg['cell']; table: ParaSeg['table']; row: ParaSeg['row']; cellIndex: number; depth: number }) {
      const seg: ParaSeg = { kind: 'para', w, len: node.content.size, pm: pos + 1, pos, node, mark: 'para', ...ctx, index: segs.length };
      node.forEach((child) => {
        if (child.isText) { for (let i = 0; i < child.text!.length; i++) chars.push(child.text![i]); return; }
        switch (child.type.name) {
          case 'hard_break': chars.push('\x0b'); break;
          case 'page_break': chars.push(child.attrs.kind === 'column' ? '\x0e' : '\x0c'); break;
          case 'image': chars.push('\x01'); break;
          case 'footnote_ref': chars.push('\x02'); break;
          case 'field':
            self.fieldText.set(chars.length, fieldDisplay(child.attrs.code, child.attrs.result));
            chars.push('\x13');
            break;
          default: for (let i = 0; i < child.nodeSize; i++) chars.push('\x01');
        }
      });
      w += seg.len;
      chars.push('\r');
      w += 1;
      segs.push(seg);
      return seg;
    }
    function walk(node: PMNode, contentPos: number, ctx: { cell: ParaSeg['cell']; table: ParaSeg['table']; row: ParaSeg['row']; cellIndex: number; depth: number }) {
      node.forEach((child, offset) => {
        const cpos = contentPos + offset;
        if (child.isTextblock) addPara(child, cpos, ctx);
        else if (child.type.name === 'table') {
          const tinfo: TableInfo = { pos: cpos, node: child, w, end: w, depth: ctx.depth + 1, rows: [] };
          self.tables.push(tinfo);
          let rowIndex = 0;
          child.forEach((row, roff) => {
            const rpos = cpos + 1 + roff;
            const rinfo = { pos: rpos, node: row, w, end: w, cells: [] as TableInfo['rows'][0]['cells'] };
            tinfo.rows.push(rinfo);
            let cellIndex = 0;
            row.forEach((cell, coff) => {
              const cellPos = rpos + 1 + coff;
              const cinfo = { pos: cellPos, node: cell, w, end: w };
              const before = segs.length;
              walk(cell, cellPos + 1, {
                cell: { pos: cellPos, node: cell }, table: { pos: cpos, node: child }, row: { pos: rpos, node: row, index: rowIndex },
                cellIndex, depth: ctx.depth + 1,
              });
              // the last paragraph directly in this cell carries the end-of-cell mark
              for (let i = segs.length - 1; i >= before; i--) {
                const s = segs[i];
                if (s.kind === 'para' && s.cell?.pos === cellPos) { s.mark = 'cell'; chars[s.w + s.len] = '\x07'; break; }
              }
              cinfo.end = w;
              rinfo.cells.push(cinfo);
              cellIndex++;
            });
            const rs: RowSeg = { kind: 'row', w, len: 0, pm: rpos + row.nodeSize - 1, pos: rpos, node: row, table: { pos: cpos, node: child }, rowIndex, depth: ctx.depth + 1, index: segs.length };
            segs.push(rs);
            chars.push('\x07');
            w += 1;
            rinfo.end = w;
            rowIndex++;
          });
          tinfo.end = w;
        } else if (!child.isLeaf) walk(child, cpos + 1, ctx);
      });
    }
    walk(doc, 0, { cell: null, table: null, row: null, cellIndex: 0, depth: 0 });
    for (let i = segs.length - 1; i >= 0; i--) {
      const s = segs[i];
      if (s.kind === 'para' && !s.cell) { s.mark = 'end'; break; }
    }
    this.flat = chars.join('');
    this.length = w;
  }

  /** Index of the segment containing Word position w. */
  segIndexAt(w: number): number {
    const segs = this.segs;
    let lo = 0, hi = segs.length - 1;
    if (hi < 0) return -1;
    if (w >= this.length) return hi;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (segs[mid].w <= w) lo = mid; else hi = mid - 1;
    }
    return lo;
  }
  segAt(w: number): Seg { return this.segs[this.segIndexAt(w)]; }

  /** Nearest paragraph segment at or after (dir=1) / before (dir=-1) the segment index. */
  paraSegFrom(index: number, dir: 1 | -1): ParaSeg | null {
    for (let i = index; i >= 0 && i < this.segs.length; i += dir) if (this.segs[i].kind === 'para') return this.segs[i] as ParaSeg;
    return null;
  }

  /** Word position → ProseMirror position (always a valid text position). */
  toPM(w: number, side: 'start' | 'end' = 'start'): number {
    if (!this.segs.length) return 1;
    w = Math.max(0, Math.min(w, this.length));
    if (w >= this.length) {
      const last = this.paraSegFrom(this.segs.length - 1, -1)!;
      return last.pm + last.len;
    }
    const i = this.segIndexAt(w);
    const s = this.segs[i];
    if (s.kind === 'para') return s.pm + Math.min(w - s.w, s.len);
    // end-of-row mark
    if (side === 'start') {
      const n = this.paraSegFrom(i + 1, 1);
      if (n) return n.pm;
    }
    const p = this.paraSegFrom(i - 1, -1)!;
    return p.pm + p.len;
  }

  /** PM position to track the end of a range that stops at Word position w (after the final mark: end of the story). */
  toPMLiveEnd(w: number): number {
    if (w >= this.length) return this.doc.content.size;
    return this.toPM(w, 'end');
  }

  /** ProseMirror position → Word position. */
  fromPM(pm: number): number {
    const segs = this.segs;
    let lo = 0, hi = segs.length - 1;
    // last segment whose content start <= pm
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (segs[mid].pm <= pm) lo = mid; else hi = mid - 1;
    }
    const s = segs[lo];
    if (!s) return 0;
    if (s.kind === 'para' && pm >= s.pm && pm <= s.pm + s.len) return s.w + (pm - s.pm);
    if (s.pm > pm) return s.w;
    // between blocks: the next segment's start
    const next = segs[lo + 1];
    if (s.kind === 'row' && pm <= s.pm) return s.w;
    return next ? next.w : this.length;
  }

  /** Text of [a, b) as Word returns it (cell/row marks as \r\x07, fields as their result). */
  text(a: number, b: number): string {
    a = Math.max(0, a); b = Math.min(this.length, b);
    if (b <= a) return '';
    const raw = this.flat.slice(a, b);
    if (!/[\x07\x13]/.test(raw)) return raw;
    let out = '';
    for (let i = a; i < b; i++) {
      const c = this.flat[i];
      if (c === '\x07') out += '\r\x07';
      else if (c === '\x13') out += this.fieldText.get(i) ?? '';
      else out += c;
    }
    return out;
  }

  // ------------------------------------------------------------ unit boundaries
  /** Start positions of Word "words" (each word includes its trailing spaces). */
  wordStarts(): number[] {
    if (this._words) return this._words;
    const f = this.flat;
    const out: number[] = [];
    const isW = (c: string) => /[\p{L}\p{N}_]/u.test(c);
    const isSp = (c: string) => c === ' ' || c === ' ';
    let i = 0;
    while (i < f.length) {
      out.push(i);
      const c = f[i];
      if (isW(c)) {
        i++;
        while (i < f.length && (isW(f[i]) || ((f[i] === "'" || f[i] === '’') && i + 1 < f.length && isW(f[i + 1])))) i++;
      } else if (isSp(c)) {
        i++;
        while (i < f.length && isSp(f[i])) i++;
        continue;
      } else if (c === '\r' || c === '\x07' || c === '\x0b' || c === '\x0c' || c === '\x0e' || c === '\t' || c === '\x01' || c === '\x02' || c === '\x13') {
        i++;
      } else {
        i++;
        while (i < f.length && !isW(f[i]) && !isSp(f[i]) && !/[\r\x07\x0b\x0c\x0e\t\x01\x02\x13]/.test(f[i]) && f[i] === c) i++;
      }
      while (i < f.length && isSp(f[i])) i++;
    }
    this._words = out;
    return out;
  }

  sentenceStarts(): number[] {
    if (this._sentences) return this._sentences;
    const f = this.flat;
    const out: number[] = [0];
    let i = 0;
    while (i < f.length) {
      const c = f[i];
      if (c === '\r' || c === '\x07') { i++; if (i < f.length) out.push(i); continue; }
      if (c === '.' || c === '!' || c === '?') {
        let j = i + 1;
        while (j < f.length && /[.!?]/.test(f[j])) j++;
        while (j < f.length && /["'”’)\]]/.test(f[j])) j++;
        if (j < f.length && (f[j] === ' ' || f[j] === ' ' || f[j] === '\t')) {
          while (j < f.length && (f[j] === ' ' || f[j] === ' ' || f[j] === '\t')) j++;
          if (j < f.length && f[j] !== '\r' && f[j] !== '\x07') out.push(j);
          i = j;
          continue;
        }
        i = j;
        continue;
      }
      i++;
    }
    this._sentences = out;
    return out;
  }

  /** [start, end) of the unit containing position p. */
  unitAt(unit: number, p: number): [number, number] {
    p = Math.max(0, Math.min(p, this.length - 1));
    switch (unit) {
      case 1: return [p, p + 1];
      case 2: return boundsIn(this.wordStarts(), p, this.length);
      case 3: return boundsIn(this.sentenceStarts(), p, this.length);
      case 4: case 5: case 14: case 7: {
        const s = this.segAt(p);
        return [s.w, s.w + s.len + 1];
      }
      case 12: {
        const s = this.segAt(p);
        if (s.kind === 'para' && s.cell) {
          for (const t of this.tables) for (const r of t.rows) for (const c of r.cells) if (c.pos === s.cell.pos) return [c.w, c.end];
        }
        return [s.w, s.w + s.len + 1];
      }
      case 10: {
        const t = this.innermostTableAt(p);
        if (t) for (const r of t.rows) if (p >= r.w && p < r.end) return [r.w, r.end];
        return this.unitAt(4, p);
      }
      case 15: {
        const t = this.innermostTableAt(p);
        if (t) return [t.w, t.end];
        return this.unitAt(4, p);
      }
      case 8: case 6: default: return [0, this.length];
    }
  }

  innermostTableAt(p: number): TableInfo | null {
    let best: TableInfo | null = null;
    for (const t of this.tables) if (p >= t.w && p < t.end && (!best || t.depth > best.depth)) best = t;
    return best;
  }

  /** Sorted unit start positions for counting/iterating units. */
  unitStarts(unit: number): number[] {
    switch (unit) {
      case 1: return Array.from({ length: this.length }, (_, i) => i);
      case 2: return this.wordStarts();
      case 3: return this.sentenceStarts();
      case 4: case 5: case 14: return this.segs.map((s) => s.w);
      default: return [0];
    }
  }
}

function boundsIn(starts: number[], p: number, len: number): [number, number] {
  let lo = 0, hi = starts.length - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (starts[mid] <= p) lo = mid; else hi = mid - 1;
  }
  return [starts[lo] ?? 0, starts[lo + 1] ?? len];
}

// ------------------------------------------------------------------ stories

const mapCache = new WeakMap<PMNode, TextMap>();
export function textMapOf(doc: PMNode): TextMap {
  let m = mapCache.get(doc);
  if (!m) { m = new TextMap(doc); mapCache.set(doc, m); }
  return m;
}

/** Ensure a story ends with a paragraph (Word never ends a story with a table). */
export function normalizeStory(doc: PMNode): PMNode {
  const last = doc.lastChild;
  if (last && last.isTextblock) return doc;
  return doc.copy(doc.content.append(Fragment.from(schema.node('paragraph'))));
}

export class Story {
  maps: Mappable[] = [];
  base = 0;
  version = 0;
  constructor(
    public ctx: DocContext,
    public type: number,
    private getDocFn: () => PMNode,
    private commitFn: (tr: Transform) => void,
    private newTrFn?: () => Transform,
    public key = 'main',
  ) {}

  get doc(): PMNode { return this.getDocFn(); }
  get map(): TextMap { return textMapOf(this.doc); }
  newTr(): Transform { return this.newTrFn ? this.newTrFn() : new Transform(this.doc); }

  /** Apply `fn` to a new transform and commit it if it changed the document. */
  transact(fn: (tr: Transform) => void): Transform {
    const tr = this.newTr();
    fn(tr);
    if (tr.docChanged) this.commitFn(tr);
    return tr;
  }

  /** Record mappings of an applied transform so live ranges can follow the change. */
  record(tr: Transform) {
    for (const m of tr.mapping.maps) this.maps.push(m);
    this.version += tr.mapping.maps.length;
    if (this.maps.length > 200000) {
      const drop = this.maps.length - 100000;
      this.maps.splice(0, drop);
      this.base += drop;
    }
  }

  mapPos(pos: number, fromVersion: number, assoc: number): number {
    if (fromVersion < this.base) return Math.min(pos, this.doc.content.size);
    let p = pos;
    for (let i = fromVersion - this.base; i < this.maps.length; i++) p = this.maps[i].map(p, assoc);
    return p;
  }
}

/** A live position pair in a story (PM coordinates) that follows document changes. */
export class LivePos {
  ver: number;
  constructor(public story: Story, public from: number, public to: number, public assocFrom = 1, public assocTo = -1) { this.ver = story.version; }
  sync() {
    if (this.ver !== this.story.version) {
      const from = this.story.mapPos(this.from, this.ver, this.assocFrom);
      let to = this.story.mapPos(this.to, this.ver, this.assocTo);
      if (to < from) to = from;
      this.from = from; this.to = to;
      this.ver = this.story.version;
    }
  }
  set(from: number, to: number) { this.from = from; this.to = Math.max(from, to); this.ver = this.story.version; }
  /** Word positions. */
  get w(): [number, number] {
    this.sync();
    const m = this.story.map;
    return [m.fromPM(this.from), m.fromPM(this.to)];
  }
}

export interface ViewLike {
  state: EditorState;
  dispatch(tr: Transaction): void;
  focus?(): void;
}

/** Layout information supplied by the editor view (pagination); estimates are used without it. */
export interface LayoutInfo {
  pageOf(pm: number): number;
  pageCount(): number;
  /** Start PM positions of the visual lines of the main story (optional). */
  lineBounds?(pm: number): [number, number];
  pageStarts?(): number[];
  coords?(pm: number): { x: number; y: number; page: number } | null;
}

export type StoryKey = 'main' | `header:${HeaderKind}` | `footer:${HeaderKind}` | `footnote:${string}` | `endnote:${string}`;

/** Everything the object model needs to know about one open document. */
export class DocContext {
  main: Story;
  stories = new Map<string, Story>();
  private headlessState: EditorState;
  view: ViewLike | null = null;
  /** Selection in a non-main story (headers/footers while SeekView is active). */
  altSel: { story: Story; live: LivePos; anchorIsStart: boolean } | null = null;
  seekView = 0;
  viewType = 3;
  saved = true;
  readOnly = false;
  listeners = new Set<(kind: string) => void>();
  /** Set by the application layer: object model Document wrapper (cached). */
  om: any = null;
  windowState = 0;
  visible = true;
  bmVersion = 0;
  layout: LayoutInfo | null = null;
  /** Undo/redo history of the main story kept for Document.Undo / Redo. */
  undoStack: PMNode[] = [];
  redoStack: PMNode[] = [];
  private restoring = false;

  constructor(public wd: WordDocument) {
    wd.doc = normalizeStory(wd.doc);
    this.headlessState = EditorState.create({ schema, doc: wd.doc });
    this.main = new Story(this, 1, () => this.state.doc, (tr) => this.dispatch(tr as Transaction), () => this.state.tr, 'main');
    this.stories.set('main', this.main);
  }

  get state(): EditorState { return this.view ? this.view.state : this.headlessState; }

  /** While no view is attached: continue from this state (a view measured the layout with it). */
  replaceHeadlessState(st: EditorState) { if (!this.view) this.headlessState = st; }

  attachView(view: ViewLike | null) {
    // detaching keeps the view's latest state (plugins included) for headless edits
    if (!view && this.view) this.headlessState = this.view.state;
    if (view) this.headlessState = view.state;
    this.view = view;
  }

  /** Dispatch a transaction on the main story. */
  dispatch(tr: Transaction) {
    if (this.view) this.view.dispatch(tr);
    else {
      this.headlessState = this.headlessState.apply(tr);
      this.onTransaction(tr);
    }
  }

  /** Must be called for every transaction applied to the main story (including user edits). */
  onTransaction(tr: Transaction | Transform) {
    if (!tr.docChanged) return;
    if (!this.restoring) {
      this.undoStack.push(tr.before);
      if (this.undoStack.length > 100) this.undoStack.shift();
      this.redoStack.length = 0;
    }
    this.main.record(tr);
    // bookmarks follow the edit; the start sticks left so text inserted at the start is included
    for (const b of this.wd.bookmarks) {
      const empty = b.from === b.to;
      b.from = tr.mapping.map(b.from, -1);
      b.to = empty ? b.from : Math.max(b.from, tr.mapping.map(b.to, -1));
    }
    this.wd.doc = tr.doc;
    this.saved = false;
    this.emit('doc');
  }

  emit(kind: string) { for (const l of this.listeners) l(kind); }

  /** Undo / redo whole main-story states (Document.Undo / Document.Redo). */
  undo(times = 1, redo = false): boolean {
    let ok = false;
    for (let i = 0; i < times; i++) {
      const from = redo ? this.redoStack : this.undoStack;
      const to = redo ? this.undoStack : this.redoStack;
      const prev = from.pop();
      if (!prev) break;
      to.push(this.state.doc);
      this.restoring = true;
      try {
        const tr = this.state.tr.replaceWith(0, this.state.doc.content.size, prev.content);
        this.dispatch(tr);
      } finally { this.restoring = false; }
      ok = true;
    }
    return ok;
  }

  story(key: string): Story {
    let s = this.stories.get(key);
    if (s) return s;
    const [kind, sub] = key.split(':') as [string, string];
    const wd = this.wd;
    if (kind === 'header' || kind === 'footer') {
      const store = kind === 'header' ? wd.headers : wd.footers;
      const hk = sub as HeaderKind;
      const typeNum = kind === 'header' ? ({ default: 7, first: 10, even: 6 } as any)[hk] : ({ default: 9, first: 11, even: 8 } as any)[hk];
      s = new Story(this, typeNum, () => {
        if (!store[hk]) store[hk] = emptyDoc();
        return store[hk]!;
      }, (tr) => {
        store[hk] = normalizeStory(tr.doc);
        s!.record(tr);
        this.saved = false;
        this.emit('headers');
      }, undefined, key);
    } else if (kind === 'footnote' || kind === 'endnote') {
      const store = kind === 'footnote' ? wd.footnotes : wd.endnotes;
      s = new Story(this, kind === 'footnote' ? 2 : 3, () => {
        if (!store.has(sub)) store.set(sub, emptyDoc());
        return store.get(sub)!;
      }, (tr) => {
        store.set(sub, tr.doc);
        s!.record(tr);
        this.saved = false;
        this.emit('notes');
      }, undefined, key);
    } else throw new Error('Unknown story ' + key);
    this.stories.set(key, s);
    return s;
  }

  // ------------------------------------------------------------ selection
  /** Current selection as (story, PM from, PM to, anchorIsStart). */
  getSelection(): { story: Story; from: number; to: number; anchorIsStart: boolean } {
    if (this.altSel) {
      const l = this.altSel.live;
      l.sync();
      return { story: this.altSel.story, from: l.from, to: l.to, anchorIsStart: this.altSel.anchorIsStart };
    }
    const sel = this.state.selection;
    return { story: this.main, from: sel.from, to: sel.to, anchorIsStart: sel.anchor <= sel.head };
  }

  /** Word-position cache of the last selection set by the object model (keeps positions exact). */
  selCache: { story: Story; ws: number; we: number; from: number; to: number; ver: number } | null = null;

  /** Select Word range [s, e) of a story. */
  selectW(story: Story, s: number, e: number, anchorIsStart = true) {
    const m = story.map;
    s = Math.max(0, Math.min(s, m.length)); e = Math.max(s, Math.min(e, m.length));
    const from = m.toPM(s, 'start');
    const to = e === s ? from : Math.max(from, m.toPM(e, 'end'));
    this.setSelection(story, from, to, anchorIsStart);
    const cur = this.getSelection();
    this.selCache = { story, ws: s, we: e, from: cur.from, to: cur.to, ver: story.version };
  }

  /** Current selection in Word positions. */
  selW(): { story: Story; s: number; e: number; anchorIsStart: boolean } {
    const cur = this.getSelection();
    const c = this.selCache;
    if (c && c.story === cur.story && c.from === cur.from && c.to === cur.to && c.ver === cur.story.version) {
      return { story: cur.story, s: c.ws, e: c.we, anchorIsStart: cur.anchorIsStart };
    }
    const m = cur.story.map;
    const s = m.fromPM(cur.from);
    return { story: cur.story, s, e: Math.max(s, m.fromPM(cur.to)), anchorIsStart: cur.anchorIsStart };
  }

  setSelection(story: Story, from: number, to: number, anchorIsStart = true) {
    if (story !== this.main) {
      if (!this.altSel || this.altSel.story !== story) this.altSel = { story, live: new LivePos(story, from, to), anchorIsStart };
      else { this.altSel.live.set(from, to); this.altSel.anchorIsStart = anchorIsStart; }
      this.emit('selection');
      return;
    }
    this.altSel = null;
    const doc = this.state.doc;
    const a = clampText(doc, anchorIsStart ? from : to);
    const h = clampText(doc, anchorIsStart ? to : from);
    let sel: PMSelection;
    try { sel = TextSelection.create(doc, a, h); } catch { sel = PMSelection.near(doc.resolve(a)); }
    const tr = this.state.tr.setSelection(sel).scrollIntoView();
    this.dispatch(tr);
  }
}

/** Clamp a PM position to a valid inline-content position. */
export function clampText(doc: PMNode, pos: number): number {
  pos = Math.max(0, Math.min(pos, doc.content.size));
  const $p = doc.resolve(pos);
  if ($p.parent.inlineContent) return pos;
  const after = PMSelection.findFrom($p, 1, true);
  if (after) return after.from;
  const before = PMSelection.findFrom($p, -1, true);
  return before ? before.from : pos;
}

export function marksAt(doc: PMNode, pos: number): readonly Mark[] {
  const $p = doc.resolve(clampText(doc, pos));
  return $p.marks();
}
