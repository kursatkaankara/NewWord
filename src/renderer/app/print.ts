/**
 * Printing and PDF export use the on-screen layout: every page is a fixed-size box that shows
 * its window of the paginated column (page sheet with header/footer + the text that the
 * pagination put on that page). Only the top-level blocks that reach a page are cloned for it,
 * so the output stays linear in the size of the document.
 */
import { twPx } from './docview';
import type { DocView } from './docview';
import type { UI } from './ui';

const PAGE_GAP = 20;

export interface PrintJob {
  html: string;
  pageWidthIn: number;
  pageHeightIn: number;
  margins: { top: number; bottom: number; left: number; right: number };
  landscape: boolean;
}

function collectCss(): string {
  const out: string[] = [];
  for (const sheet of Array.from(document.styleSheets)) {
    try {
      for (const r of Array.from(sheet.cssRules)) out.push(r.cssText);
    } catch { /* cross-origin sheet: skip */ }
  }
  return out.join('\n');
}

export function buildPrintHtml(_ui: UI, v: DocView): PrintJob {
  const sec = v.ctx.wd.section;
  const pw = twPx(sec.pageWidth), ph = twPx(sec.pageHeight);
  const stride = ph + PAGE_GAP;
  const z = v.zoom || 1;
  const column = v.column;
  const colTop = column.getBoundingClientRect().top;
  const pmDom = v.view.dom as HTMLElement;
  const kids = Array.from(pmDom.children) as HTMLElement[];
  // column-relative vertical extent of every top-level block (margins included)
  const boxes = kids.map((k) => {
    const r = k.getBoundingClientRect();
    const cs = getComputedStyle(k);
    const mt = parseFloat(cs.marginTop) || 0, mb = parseFloat(cs.marginBottom) || 0;
    const top = (r.top - colTop) / z, bottom = (r.bottom - colTop) / z;
    return { el: k, top, bottom, mt, mb, abs: cs.position === 'absolute' || cs.position === 'fixed' };
  });
  const contentCs = getComputedStyle(v.content);
  const domCs = getComputedStyle(pmDom);
  const contentTop = (parseFloat(contentCs.paddingTop) || 0) + (parseFloat(domCs.paddingTop) || 0) + (parseFloat(domCs.borderTopWidth) || 0);
  const pages = Math.max(1, v.pages);
  const sheets = Array.from(v.pageLayer.children) as HTMLElement[];

  const host = document.createElement('div');
  for (let k = 0; k < pages; k++) {
    const y0 = k * stride, y1 = y0 + ph;
    const pageBox = document.createElement('div');
    pageBox.className = 'print-page';
    const col = column.cloneNode(false) as HTMLElement;
    col.style.cssText = `position:absolute;left:0;top:${-y0}px;width:${pw}px;margin:0;zoom:1`;
    const layer = v.pageLayer.cloneNode(false) as HTMLElement;
    const sheet = sheets[k];
    if (sheet) layer.append(sheet.cloneNode(true));
    const content = v.content.cloneNode(false) as HTMLElement;
    content.style.minHeight = '';
    const dom = pmDom.cloneNode(false) as HTMLElement;
    dom.removeAttribute('contenteditable');
    let first = -1, last = -1;
    boxes.forEach((b, i) => {
      if (b.abs) return;
      if (b.bottom + b.mb >= y0 && b.top - b.mt <= y1) { if (first < 0) first = i; last = i; }
    });
    if (first >= 0) {
      const spacerH = boxes[first].top - boxes[first].mt - contentTop;
      if (spacerH > 0) {
        const sp = document.createElement('div');
        sp.style.cssText = `height:${spacerH}px;margin:0;padding:0`;
        dom.append(sp);
      }
      for (let i = first; i <= last; i++) dom.append(boxes[i].el.cloneNode(true));
    }
    content.append(dom);
    col.append(layer, content);
    pageBox.append(col);
    host.append(pageBox);
  }
  host.querySelectorAll('.ProseMirror-gapcursor, .ProseMirror-separator, .ProseMirror-trailingBreak[hidden]').forEach((e) => e.remove());
  host.querySelectorAll('[contenteditable]').forEach((e) => e.removeAttribute('contenteditable'));
  host.querySelectorAll('.ProseMirror-selectednode').forEach((e) => e.classList.remove('ProseMirror-selectednode'));

  const css = collectCss();
  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${escapeHtml(document.title)}</title>
<style>${css}</style>
<style>
@page { size: ${pw}px ${ph}px; margin: 0; }
html, body { margin: 0 !important; padding: 0 !important; background: #fff !important; overflow: visible !important; height: auto !important; }
body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.print-page { position: relative; width: ${pw}px; height: ${Math.floor(ph) - 1}px; overflow: hidden; break-after: page; page-break-after: always; }
.print-page:last-child { break-after: auto; page-break-after: auto; }
.print-page .page { box-shadow: none !important; border: none !important; outline: none !important; background: #fff !important; }
.print-page .page-header.empty, .print-page .page-footer.empty { visibility: hidden; }
.print-page .nw-gap, .print-page .nw-page-break::after, .print-page .nw-section-break::after { visibility: hidden; }
.print-page .nw-mark, .print-page .nw-pilcrow { display: none !important; }
.print-page .ProseMirror { caret-color: transparent; outline: none; }
.print-page .nw-bookmark::before, .print-page .nw-bookmark::after { display: none !important; }
.print-page .nw-comment-ref { background: none !important; }
.print-page .page-header, .print-page .page-footer { opacity: 1 !important; }
.print-page .nw-table td, .print-page .nw-table th { box-shadow: none !important; }
.print-page .selectedCell::after, .print-page .column-resize-handle { display: none !important; }
.print-page .nw-field { background: none !important; }
</style></head><body class="nw-print">${host.innerHTML}</body></html>`;
  return { html, pageWidthIn: sec.pageWidth / 1440, pageHeightIn: sec.pageHeight / 1440, margins: { top: 0, bottom: 0, left: 0, right: 0 }, landscape: sec.pageWidth > sec.pageHeight };
}

function escapeHtml(s: string) { return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]!)); }
