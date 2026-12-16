/**
 * Editing primitives in Word coordinates: deleting a range with Word's rules (cell and
 * final paragraph marks survive, whole tables go away), inserting text with \r / \v / \f.
 */
import { Node as PMNode, Mark, Fragment, Slice } from 'prosemirror-model';
import { Transform } from 'prosemirror-transform';
import { schema } from '../model/schema';
import type { StyleSheet } from '../model/styles';
import { Story, TextMap, ParaSeg, clampText } from './story';

/** Normalise line endings the way Word does when text is inserted from VBA. */
export function normalizeInsertText(text: string): string {
  return text.replace(/\r\n/g, '\r').replace(/\n/g, '\r');
}

interface DelOp { from: number; to: number }

/** Compute PM deletion ranges for Word range [w1, w2) in `map` (Word's deletion semantics). */
export function deletionOps(map: TextMap, w1: number, w2: number): DelOp[] {
  w1 = Math.max(0, w1); w2 = Math.min(map.length, w2);
  if (w2 <= w1) return [];
  const ops: DelOp[] = [];
  // whole tables covered by the range are removed as a unit
  const covered = map.tables.filter((t) => t.w >= w1 && t.end <= w2);
  const inCovered = (pos: number) => covered.some((t) => pos > t.pos && pos < t.pos + t.node.nodeSize);
  for (const t of covered) if (!covered.some((o) => o !== t && t.pos > o.pos && t.pos < o.pos + o.node.nodeSize)) ops.push({ from: t.pos, to: t.pos + t.node.nodeSize });
  const segs = map.segs;
  let i = map.segIndexAt(w1);
  const containerKey = (s: ParaSeg) => (s.cell ? 'c' + s.cell.pos : 'top');
  while (i < segs.length && segs[i].w < w2) {
    const s = segs[i];
    if (s.kind !== 'para' || inCovered(s.pos)) { i++; continue; }
    // group consecutive paragraphs in the same container
    const key = containerKey(s);
    let j = i;
    while (j + 1 < segs.length && segs[j + 1].w < w2 && segs[j + 1].kind === 'para' && containerKey(segs[j + 1] as ParaSeg) === key && !inCovered(segs[j + 1].pos)) j++;
    const first = s, last = segs[j] as ParaSeg;
    const gs = Math.max(w1, first.w);
    const markPos = last.w + last.len;
    let from = first.pm + (gs - first.w);
    let to: number;
    if (w2 > markPos) {
      const next = segs[j + 1];
      if (last.mark === 'para' && next && next.kind === 'para' && containerKey(next) === key && w2 >= next.w) {
        if (gs === first.w) { from = first.pos; to = next.pos; } // whole paragraphs: remove the nodes, keep the next one intact
        else to = next.pm;
      } else to = last.pm + last.len; // cell marks, the final mark and marks before tables survive
    } else to = last.pm + (Math.min(w2, markPos) - last.w);
    if (to > from) ops.push({ from, to });
    i = j + 1;
  }
  ops.sort((a, b) => b.from - a.from);
  return ops;
}

/** Apply deletion ops; returns the mapped position of `anchorPm` in the transformed doc. */
export function applyDeletions(tr: Transform, ops: DelOp[], anchorPm: number): number {
  const start = tr.steps.length;
  for (const op of ops) {
    const m = tr.mapping.slice(start);
    const from = m.map(op.from, 1), to = m.map(op.to, -1);
    if (to > from) tr.delete(from, to);
  }
  return clampText(tr.doc, tr.mapping.slice(start).map(anchorPm, -1));
}

/** Inline nodes for a piece of Word text (no paragraph marks). */
function inlineNodes(text: string, marks: readonly Mark[]): PMNode[] {
  const out: PMNode[] = [];
  let buf = '';
  const flush = () => { if (buf) { out.push(schema.text(buf, marks)); buf = ''; } };
  for (const ch of text) {
    switch (ch) {
      case '\x0b': flush(); out.push(schema.nodes.hard_break.create(null, null, marks)); break;
      case '\x0c': flush(); out.push(schema.nodes.page_break.create({ kind: 'page' })); break;
      case '\x0e': flush(); out.push(schema.nodes.page_break.create({ kind: 'column' })); break;
      case '\x07': case '\x00': break;
      default: buf += ch;
    }
  }
  flush();
  return out;
}

/**
 * Insert Word text at a text position of tr.doc. Paragraph marks split the paragraph
 * (the new paragraph keeps the formatting, or takes the style's "next" style when the
 * split happens at the end of the paragraph). Returns the inserted span.
 */
export function insertText(tr: Transform, pos: number, text: string, marks: readonly Mark[] | null, styles?: StyleSheet, splits?: number[]): { from: number; to: number } {
  text = normalizeInsertText(text);
  pos = clampText(tr.doc, pos);
  const from = pos;
  if (!text) return { from, to: from };
  const useMarks = marks ?? tr.doc.resolve(pos).marks();
  const parts = text.split('\r');
  for (let i = 0; i < parts.length; i++) {
    const nodes = inlineNodes(parts[i], useMarks);
    if (nodes.length) {
      tr.insert(pos, nodes);
      pos += nodes.reduce((a, n) => a + n.nodeSize, 0);
    }
    if (i < parts.length - 1) {
      const $p = tr.doc.resolve(pos);
      const para = $p.parent;
      const atEnd = $p.parentOffset === para.content.size;
      let attrs: any = { ...para.attrs };
      if (atEnd && styles && attrs.styleId) {
        const st = styles.get(attrs.styleId);
        if (st?.next && st.next !== st.id) attrs = { ...attrs, styleId: st.next, numId: st.next ? attrs.numId : attrs.numId };
      }
      const hadSect = !!para.attrs.sectPr;
      splits?.push($p.before());
      tr.split(pos, 1, [{ type: para.type, attrs }]);
      if (hadSect) {
        // the section break stays with the paragraph mark, i.e. with the second half
        const paraPos = $p.before();
        tr.setNodeMarkup(paraPos, undefined, { ...para.attrs, sectPr: null });
      }
      pos += 2;
    }
  }
  return { from, to: pos };
}

/** Marks that newly inserted text over [w1, w2) should carry (formatting of the first character). */
export function marksForReplace(doc: PMNode, pmFrom: number, pmTo: number): readonly Mark[] {
  const p = clampText(doc, pmFrom);
  const $p = doc.resolve(p);
  if (pmTo > pmFrom && $p.nodeAfter && $p.nodeAfter.isText) return $p.nodeAfter.marks;
  return $p.marks();
}

/** Attributes of the paragraphs whose marks lie inside Word range [w1, w2). */
export function deletedMarkAttrs(map: TextMap, w1: number, w2: number): any[] {
  const out: any[] = [];
  if (w2 <= w1) return out;
  for (let i = map.segIndexAt(w1); i < map.segs.length && map.segs[i].w < w2; i++) {
    const s = map.segs[i];
    if (s.kind !== 'para' || s.mark !== 'para') continue;
    const mp = s.w + s.len;
    if (mp >= w1 && mp < w2) out.push({ ...s.node.attrs, sectPr: null });
  }
  return out;
}

/** Replace Word range [w1, w2) of a story with text. Returns the new Word span of the inserted text. */
export function replaceText(story: Story, w1: number, w2: number, text: string, styles?: StyleSheet, marksOverride?: readonly Mark[] | null): [number, number] {
  const map = story.map;
  const pmFrom = map.toPM(w1, 'start');
  const pmTo = map.toPM(w2, 'end');
  const marks = marksOverride ?? marksForReplace(map.doc, pmFrom, pmTo);
  const kept = deletedMarkAttrs(map, w1, w2);
  let span = { from: pmFrom, to: pmFrom };
  story.transact((tr) => {
    const at = applyDeletions(tr, deletionOps(map, w1, w2), pmFrom);
    const splits: number[] = [];
    span = insertText(tr, at, text, marks, styles, splits);
    // new paragraph marks take over the formatting of the marks they replace (in order)
    for (let k = 0; k < splits.length && k < kept.length; k++) {
      const node = tr.doc.nodeAt(splits[k]);
      if (node && node.isTextblock) tr.setNodeMarkup(splits[k], undefined, { ...kept[k], sectPr: node.attrs.sectPr });
    }
  });
  const nm = story.map;
  return [nm.fromPM(span.from), nm.fromPM(span.to)];
}

/** A piece of formatted content (Range.FormattedText, clipboard). */
export interface Clip {
  slice: Slice;
  text: string;
  /** Attributes of the first paragraph when the content starts at a paragraph start and spans a paragraph mark. */
  firstAttrs: any | null;
  /** Attributes of the last paragraph when its mark is part of the content. */
  lastAttrs: any | null;
  styles?: StyleSheet;
}

/** Replace a Word range with a clip (FormattedText / Paste). */
export function replaceWithSlice(story: Story, w1: number, w2: number, clip: Clip | Slice): [number, number] {
  const c: Clip = clip instanceof Slice ? { slice: clip, text: '', firstAttrs: null, lastAttrs: null } : clip;
  const map = story.map;
  const pmFrom = map.toPM(w1, 'start');
  let span = { from: pmFrom, to: pmFrom };
  story.transact((tr) => {
    const at = applyDeletions(tr, deletionOps(map, w1, w2), pmFrom);
    const $at = tr.doc.resolve(at);
    const atParaStart = $at.parent.isTextblock && $at.parentOffset === 0;
    const atParaEnd = $at.parent.isTextblock && $at.parentOffset === $at.parent.content.size;
    const paraPos = $at.parent.isTextblock ? $at.before() : -1;
    const before = tr.doc.content.size;
    tr.replace(at, at, c.slice);
    const grown = tr.doc.content.size - before;
    span = { from: at, to: at + grown };
    let multi = false;
    c.slice.content.forEach((n) => { if (n.isBlock) multi = true; });
    if (multi && c.firstAttrs && atParaStart && paraPos >= 0) {
      const n = tr.doc.nodeAt(paraPos);
      if (n && n.isTextblock) tr.setNodeMarkup(paraPos, undefined, { ...c.firstAttrs, sectPr: n.attrs.sectPr });
    }
    if (multi && c.lastAttrs && atParaEnd) {
      const $e = tr.doc.resolve(Math.min(span.to, tr.doc.content.size));
      if ($e.parent.isTextblock) {
        const pos = $e.before();
        tr.setNodeMarkup(pos, undefined, { ...c.lastAttrs, sectPr: $e.parent.attrs.sectPr });
      }
    }
  });
  const nm = story.map;
  return [nm.fromPM(span.from), nm.fromPM(span.to)];
}

/** The clip for a Word range (for FormattedText / Copy). */
export function sliceOf(map: TextMap, w1: number, w2: number): Slice {
  const from = map.toPM(w1, 'start');
  const to = map.toPM(w2, 'end');
  if (to <= from) return Slice.empty;
  return map.doc.slice(from, to);
}

export function clipOf(map: TextMap, w1: number, w2: number, styles?: StyleSheet): Clip {
  const slice = sliceOf(map, w1, w2);
  const first = map.segAt(w1);
  const lastSeg = w2 > w1 ? map.segAt(w2 - 1) : first;
  const spansMark = w2 > w1 && map.flat.slice(w1, w2).includes('\r');
  const firstAttrs = first.kind === 'para' && first.w === w1 && spansMark ? { ...first.node.attrs } : null;
  const lastAttrs = lastSeg.kind === 'para' && lastSeg.w + lastSeg.len === w2 - 1 ? { ...lastSeg.node.attrs } : null;
  return { slice, text: map.text(w1, w2), firstAttrs, lastAttrs, styles };
}

export { Fragment };
