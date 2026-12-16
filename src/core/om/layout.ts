/**
 * Page and line information for the object model. When the editor view supplies a
 * LayoutInfo (real pagination) it is used; otherwise pages and lines are estimated from
 * the text, the fonts and the page setup, which is what a headless run has to go on.
 */
import { Node as PMNode } from 'prosemirror-model';
import { DocContext, Story, textMapOf } from './story';

interface Estimate {
  pageStarts: number[]; // Word positions where pages start
  lines: { w: number; y: number; page: number; size: number }[]; // visual line starts
}

const cache = new WeakMap<PMNode, Estimate>();

export function estimate(ctx: DocContext): Estimate {
  const doc = ctx.main.doc;
  const hit = cache.get(doc);
  if (hit) return hit;
  const map = textMapOf(doc);
  const wd = ctx.wd;
  const sec = wd.section;
  const widthPt = Math.max(72, (sec.pageWidth - sec.marginLeft - sec.marginRight) / 20);
  const heightPt = Math.max(72, (sec.pageHeight - sec.marginTop - sec.marginBottom) / 20);
  const pageStarts = [0];
  const lines: Estimate['lines'] = [];
  let y = 0;
  let page = 1;
  const newPage = (w: number) => {
    if (pageStarts[pageStarts.length - 1] === w) return;
    pageStarts.push(w);
    page++;
    y = 0;
  };
  let rowStartY = 0;
  let rowMax = 0;
  let inRow = false;
  for (const seg of map.segs) {
    if (seg.kind === 'row') {
      y = rowStartY + rowMax;
      inRow = false;
      rowMax = 0;
      if (y > heightPt) newPage(seg.w + 1);
      continue;
    }
    const attrs = seg.node.attrs;
    const pp: any = { ...wd.styles.resolvePara(attrs.styleId) };
    for (const k of ['indLeft', 'indRight', 'spBefore', 'spAfter', 'line', 'lineRule', 'pageBreakBefore']) if (attrs[k] !== null && attrs[k] !== undefined) pp[k] = attrs[k];
    const run: any = wd.styles.resolveRun(attrs.styleId);
    let size = run.size ?? 11;
    seg.node.forEach((c) => { const m = c.marks.find((x) => x.type.name === 'size'); if (m && m.attrs.val > size) size = m.attrs.val; });
    const lh = pp.lineRule === 'exact' ? (pp.line || 240) / 20 : pp.lineRule === 'atLeast' ? Math.max((pp.line || 240) / 20, size * 1.17) : size * 1.17 * ((pp.line || 240) / 240);
    let width = widthPt - ((pp.indLeft || 0) + (pp.indRight || 0)) / 20;
    if (seg.cell && seg.row) {
      if (!inRow) { rowStartY = y; rowMax = 0; inRow = true; }
      width = width / Math.max(1, seg.row.node.childCount);
    }
    const cpl = Math.max(8, Math.floor(width / (size * 0.5)));
    let cy = seg.cell ? rowStartY + (rowMax > 0 && seg.cellIndex > 0 ? 0 : 0) : y;
    if (seg.cell) {
      // each cell starts at the top of the row; paragraphs in a cell stack up
      cy = (seg as any)._cellY ?? rowStartY;
    }
    if (!seg.cell && pp.pageBreakBefore && y > 0) { newPage(seg.w); cy = 0; }
    if (cy > 0) cy += (pp.spBefore || 0) / 20;
    const text = map.flat.slice(seg.w, seg.w + seg.len);
    let pieceStart = 0;
    const emitPiece = (from: number, to: number) => {
      const n = Math.max(1, Math.ceil((to - from) / cpl));
      for (let i = 0; i < n; i++) {
        if (!seg.cell && cy + lh > heightPt && cy > 0) { newPage(seg.w + from + i * cpl); cy = 0; }
        lines.push({ w: seg.w + Math.min(from + i * cpl, Math.max(from, to)), y: cy, page, size });
        cy += lh;
      }
    };
    for (let i = 0; i <= text.length; i++) {
      const c = text[i];
      if (i === text.length || c === '\x0b' || c === '\x0c' || c === '\x0e') {
        emitPiece(pieceStart, i);
        pieceStart = i + 1;
        if (c === '\x0c' && !seg.cell) { newPage(seg.w + i + 1); cy = 0; }
      }
    }
    cy += (pp.spAfter || 0) / 20;
    if (seg.cell) {
      // remember the running height of this cell for its next paragraph
      const next = map.segs[seg.index + 1];
      if (next && next.kind === 'para' && next.cell && next.cell.pos === seg.cell.pos) (next as any)._cellY = cy;
      rowMax = Math.max(rowMax, cy - rowStartY);
    } else {
      y = cy;
      if (attrs.sectPr && attrs.sectPr.type !== 'continuous') newPage(seg.w + seg.len + 1);
    }
  }
  // drop a trailing page start at the very end of the story
  while (pageStarts.length > 1 && pageStarts[pageStarts.length - 1] >= map.length) pageStarts.pop();
  const est = { pageStarts, lines };
  cache.set(doc, est);
  return est;
}

function lastLE(arr: number[], v: number): number {
  let lo = 0, hi = arr.length - 1, ans = 0;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (arr[mid] <= v) { ans = mid; lo = mid + 1; } else hi = mid - 1;
  }
  return ans;
}

/** 1-based page number of Word position w of a story. */
export function pageOfW(ctx: DocContext, story: Story, w: number): number {
  if (story !== ctx.main) return 1;
  if (ctx.layout) return ctx.layout.pageOf(story.map.toPM(w));
  return lastLE(estimate(ctx).pageStarts, w) + 1;
}

export function pageCount(ctx: DocContext): number {
  if (ctx.layout) return ctx.layout.pageCount();
  return estimate(ctx).pageStarts.length;
}

/** Word positions where pages start (main story). */
export function pageStartsW(ctx: DocContext): number[] {
  if (ctx.layout?.pageStarts) {
    const m = ctx.main.map;
    return ctx.layout.pageStarts().map((pm) => m.fromPM(pm));
  }
  return estimate(ctx).pageStarts;
}

/** Start positions of visual lines of a story (estimated unless the view supplies them). */
export function lineStartsW(ctx: DocContext, story: Story): number[] {
  if (story !== ctx.main) return story.map.segs.map((s) => s.w);
  return estimate(ctx).lines.map((l) => l.w);
}

/** [start, end) of the visual line containing w (end excludes the paragraph mark). */
export function lineBoundsW(ctx: DocContext, story: Story, w: number): [number, number] {
  const map = story.map;
  if (story === ctx.main && ctx.layout?.lineBounds) {
    const [a, b] = ctx.layout.lineBounds(map.toPM(w));
    return [map.fromPM(a), map.fromPM(b)];
  }
  const starts = lineStartsW(ctx, story);
  const i = lastLE(starts, w);
  const seg = map.segAt(w);
  const paraEnd = seg.w + seg.len; // position of the paragraph mark
  const next = starts[i + 1];
  const end = next !== undefined && next <= paraEnd ? next : paraEnd;
  return [Math.min(starts[i] ?? 0, w), Math.max(end, Math.min(w, paraEnd))];
}

/** Line number on its page and column of w (1-based), plus a position estimate in points. */
export function lineInfoW(ctx: DocContext, story: Story, w: number): { line: number; col: number; x: number; y: number } {
  const sec = ctx.wd.section;
  if (story === ctx.main && ctx.layout?.coords) {
    const c = ctx.layout.coords(story.map.toPM(w));
    if (c) {
      const [ls] = lineBoundsW(ctx, story, w);
      return { line: Math.max(1, Math.round((c.y - sec.marginTop / 20) / 14) + 1), col: w - ls + 1, x: c.x, y: c.y };
    }
  }
  if (story !== ctx.main) {
    const seg = story.map.segAt(w);
    return { line: seg.index + 1, col: w - seg.w + 1, x: sec.marginLeft / 20, y: sec.header / 20 };
  }
  const est = estimate(ctx);
  const starts = est.lines.map((l) => l.w);
  const i = lastLE(starts, w);
  const ln = est.lines[i] || { w: 0, y: 0, page: 1, size: 11 };
  let first = i;
  while (first > 0 && est.lines[first - 1].page === ln.page) first--;
  return { line: i - first + 1, col: w - ln.w + 1, x: sec.marginLeft / 20 + (w - ln.w) * ln.size * 0.5, y: sec.marginTop / 20 + ln.y };
}
