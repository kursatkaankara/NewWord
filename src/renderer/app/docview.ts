/**
 * The editing surface of one document: a ProseMirror EditorView laid out as Word pages.
 *
 * Pagination: the text flows in one column as wide as the page's text area; page gaps are
 * spacer widgets inserted where pages end (between blocks, inside a paragraph at a line
 * start, or before a table row). The page sheets, headers and footers are drawn in a layer
 * behind the text. The page breaks feed the object model (ctx.layout) so that macros asking
 * for page numbers get what is on screen.
 */
import { EditorState, Plugin, PluginKey, TextSelection, Transaction, Command } from 'prosemirror-state';
import { EditorView, Decoration, DecorationSet } from 'prosemirror-view';
import { history, undo, redo } from 'prosemirror-history';
import { keymap } from 'prosemirror-keymap';
import { baseKeymap, chainCommands, deleteSelection, joinBackward, selectNodeBackward } from 'prosemirror-commands';
import { tableEditing, goToNextCell } from 'prosemirror-tables';
import { dropCursor } from 'prosemirror-dropcursor';
import { gapCursor } from 'prosemirror-gapcursor';
import { DOMSerializer, Node as PMNode, Fragment } from 'prosemirror-model';
import { schema, twipToPt } from '../../core/model/schema';
import { DocContext, LayoutInfo } from '../../core/om/story';
import { listInfo, effectiveNum } from '../../core/om/collections';
import { pageOfW, pageCount as estPageCount } from '../../core/om/layout';
import type { WordApp } from '../../core/om/app';
import { toRoman } from '../../core/model/numbering';

export const PX_PER_PT = 96 / 72;
export const twPx = (tw: number) => (tw / 20) * PX_PER_PT;
const PAGE_GAP = 20;

const layoutKey = new PluginKey<LayoutState>('nw-layout');
interface LayoutState { gaps: DecorationSet; marks: boolean }

interface PageBreak { pos: number; y: number; kind: 'block' | 'inline' | 'row'; spacer: number; rowCells?: { pos: number; size: number }[] }

export type ViewMode = 'print' | 'web' | 'draft';

export interface DocViewHost {
  app: WordApp;
  onChange(view: DocView, docChanged: boolean): void;
  editHeader(view: DocView, kind: 'header' | 'footer', page: number): void;
  editNote(view: DocView, kind: 'footnote' | 'endnote', id: string): void;
  contextMenu(view: DocView, e: MouseEvent): void;
  /** Application.WindowBeforeDoubleClick: true when a macro cancelled the double click. */
  beforeDoubleClick?(view: DocView): boolean;
  openLink(href: string): void;
}

let nextId = 1;

export class DocView {
  id = nextId++;
  root: HTMLElement;
  zoomBox: HTMLElement;
  column: HTMLElement;
  pageLayer: HTMLElement;
  content: HTMLElement;
  styleEl: HTMLStyleElement;
  view: EditorView;
  zoom = 1;
  mode: ViewMode = 'print';
  showMarks = false;
  breaks: PageBreak[] = [];
  pages = 1;
  private layoutDoc: PMNode | null = null;
  private paginateTimer: any = null;
  private detached = false;
  private stylesVersion = '';
  scopeClass: string;

  constructor(public ctx: DocContext, public host: DocViewHost, parent: HTMLElement) {
    this.scopeClass = `nw-scope-${this.id}`;
    this.root = el('div', 'doc-scroll');
    this.zoomBox = el('div', 'doc-zoom');
    this.column = el('div', `doc-column ${this.scopeClass}`);
    this.pageLayer = el('div', 'page-layer');
    this.content = el('div', 'page-content');
    this.styleEl = document.createElement('style');
    this.column.append(this.pageLayer, this.content);
    this.zoomBox.append(this.column);
    this.root.append(this.styleEl, this.zoomBox);
    parent.append(this.root);

    const state = this.createState(ctx.state.doc, ctx.state.selection.from, ctx.state.selection.to);
    this.view = new EditorView(this.content, {
      state,
      dispatchTransaction: (tr) => this.dispatch(tr),
      attributes: { class: 'nw-doc', spellcheck: 'true', lang: host.app.lang === 'tr' ? 'tr' : 'en' },
      handleDOMEvents: {
        contextmenu: (_v, e) => { e.preventDefault(); this.host.contextMenu(this, e as MouseEvent); return true; },
      },
      handleClick: (_v, _pos, e) => {
        const a = (e.target as HTMLElement).closest?.('a[href]') as HTMLAnchorElement | null;
        if (a && (e.metaKey || e.ctrlKey)) { this.host.openLink(a.getAttribute('href') || ''); return true; }
        return false;
      },
      handleDoubleClickOn: (_v, _pos, node) => {
        if (node.type.name === 'footnote_ref') { this.host.editNote(this, node.attrs.kind === 'endnote' ? 'endnote' : 'footnote', node.attrs.id); return true; }
        return false;
      },
      handleDoubleClick: () => this.host.beforeDoubleClick?.(this) ?? false,
      transformPastedText: (text) => text.replace(/\r\n?/g, '\n'),
    });
    ctx.attachView(this.view);
    this.applyStyles(true);
    this.installLayout();
    this.pageLayer.addEventListener('dblclick', (e) => this.onLayerDblClick(e as MouseEvent));
    this.content.addEventListener('dblclick', (e) => {
      const target = e.target as HTMLElement;
      const fn = target.closest?.('.nw-note') as HTMLElement | null;
      if (fn) { this.host.editNote(this, fn.dataset.kind as any, fn.dataset.id!); return; }
      // the page sheets are behind the text: a double click in a top or bottom margin
      // (the content padding or a page gap) opens that page's header or footer
      if (this.mode === 'print' && (target === this.content || target === this.view.dom || target.classList.contains('nw-gap'))) {
        const hit = this.hitHeader(e as MouseEvent);
        if (hit) { e.preventDefault(); this.host.editHeader(this, hit.kind, hit.page); }
      }
    });
    new ResizeObserver(() => this.schedulePaginate()).observe(this.root);
    this.schedulePaginate(0);
  }

  // ------------------------------------------------------------------ state & plugins

  private createState(doc: PMNode, from = 1, to = from): EditorState {
    const st = EditorState.create({ schema, doc, plugins: this.plugins() });
    const max = doc.content.size;
    try {
      return st.apply(st.tr.setSelection(TextSelection.create(doc, Math.min(from, max), Math.min(to, max))));
    } catch { return st; }
  }

  private plugins(): Plugin[] {
    return [
      this.layoutPlugin(),
      history({ depth: 200, newGroupDelay: 600 }),
      keymap(this.keys()),
      keymap(baseKeymap),
      tableEditing(),
      dropCursor({ color: '#2b579a' }),
      gapCursor(),
    ];
  }

  private keys(): Record<string, Command> {
    const tab: Command = (state, dispatch) => {
      if (goToNextCell(1)(state, dispatch)) return true;
      if (this.listIndent(1, state, dispatch)) return true;
      if (dispatch) dispatch(state.tr.insertText('\t').scrollIntoView());
      return true;
    };
    const shiftTab: Command = (state, dispatch) => goToNextCell(-1)(state, dispatch) || this.listIndent(-1, state, dispatch) || true;
    return {
      'Mod-z': undo, 'Mod-y': redo, 'Shift-Mod-z': redo,
      Enter: (s, d) => this.enter(s, d),
      'Shift-Enter': (state, dispatch) => { dispatch?.(state.tr.replaceSelectionWith(schema.nodes.hard_break.create()).scrollIntoView()); return true; },
      'Mod-Enter': (state, dispatch) => { dispatch?.(state.tr.replaceSelectionWith(schema.nodes.page_break.create({ kind: 'page' })).scrollIntoView()); return true; },
      Tab: tab, 'Shift-Tab': shiftTab,
      Backspace: chainCommands((s, d) => this.backspaceList(s, d), deleteSelection, joinBackward, selectNodeBackward),
    };
  }

  /** Enter: split the paragraph like Word (the next style after a heading, end a list on an empty item). */
  private enter(state: EditorState, dispatch?: (tr: Transaction) => void): boolean {
    const { $from, $to } = state.selection;
    const para = $from.parent;
    if (para.type !== schema.nodes.paragraph || !$from.sameParent($to)) return false;
    const wd = this.ctx.wd;
    if (state.selection.empty && para.content.size === 0 && effectiveNum(wd, para).numId) {
      if (dispatch) dispatch(state.tr.setNodeMarkup($from.before(), undefined, { ...para.attrs, numId: para.attrs.numId == null ? '0' : null, ilvl: null, indLeft: null, indFirst: null }));
      return true;
    }
    if (!dispatch) return true;
    const tr = state.tr;
    if (!state.selection.empty) tr.deleteSelection();
    const $pos = tr.selection.$from;
    const atEnd = $pos.parentOffset === $pos.parent.content.size;
    const style = wd.styles.get(para.attrs.styleId || wd.styles.defaultParagraphStyleId());
    const nextStyle = atEnd && style?.next && style.next !== style.id ? style.next : null;
    const after: any = { ...para.attrs };
    if (nextStyle) { after.styleId = nextStyle; after.numId = null; after.ilvl = null; }
    const marks = state.storedMarks || $pos.marks();
    tr.split($pos.pos, 1, [{ type: schema.nodes.paragraph, attrs: after }]);
    // the section break stays with the paragraph mark (the second part)
    if (para.attrs.sectPr) tr.setNodeMarkup($pos.before(), undefined, { ...para.attrs, sectPr: null });
    if (!nextStyle) tr.ensureMarks(marks);
    dispatch(tr.scrollIntoView());
    return true;
  }

  private listIndent(dir: 1 | -1, state: EditorState, dispatch?: (tr: Transaction) => void): boolean {
    const { $from } = state.selection;
    const para = $from.parent;
    if (para.type !== schema.nodes.paragraph) return false;
    const num = effectiveNum(this.ctx.wd, para);
    if (!num.numId || (dir === 1 && $from.parentOffset !== 0 && state.selection.empty)) return false;
    const ilvl = Math.max(0, Math.min(8, num.ilvl + dir));
    if (dispatch) dispatch(state.tr.setNodeMarkup($from.before(), undefined, { ...para.attrs, numId: num.numId, ilvl, indLeft: null, indFirst: null }));
    return true;
  }

  private backspaceList(state: EditorState, dispatch?: (tr: Transaction) => void): boolean {
    const { $from, empty } = state.selection;
    if (!empty || $from.parentOffset !== 0) return false;
    const para = $from.parent;
    if (para.type !== schema.nodes.paragraph || !effectiveNum(this.ctx.wd, para).numId) return false;
    if (dispatch) dispatch(state.tr.setNodeMarkup($from.before(), undefined, { ...para.attrs, numId: para.attrs.numId == null ? '0' : null, ilvl: null }));
    return true;
  }

  // ------------------------------------------------------------------ transactions

  private dispatch(tr: Transaction) {
    const before = this.view.state;
    const state = before.apply(tr);
    this.view.updateState(state);
    if (tr.docChanged) {
      this.breaks = this.breaks.map((b) => ({ ...b, pos: tr.mapping.map(b.pos) }));
      this.ctx.onTransaction(tr);
      this.schedulePaginate();
    }
    // the pagination's own transactions (gap decorations only) are not edits
    if (tr.docChanged || tr.selectionSet || !tr.getMeta(layoutKey)) this.host.onChange(this, tr.docChanged);
  }

  /** A macro is about to run: the object model edits the document without the view. */
  detach() {
    if (this.detached) return;
    this.detached = true;
    this.ctx.attachView(null);
  }
  /** The macro ended: show what it did. */
  reattach() {
    if (!this.detached) return;
    this.detached = false;
    const st = this.ctx.state;
    if (st !== this.view.state) {
      // the headless state descends from the view's state (same plugins)
      if ((st as any).config === (this.view.state as any).config) this.view.updateState(st);
      else this.view.updateState(this.createState(st.doc, st.selection.from, st.selection.to));
    }
    this.ctx.attachView(this.view);
    this.applyStyles();
    this.schedulePaginate(0);
    this.host.onChange(this, true);
  }
  get isDetached() { return this.detached; }

  /** The document content was replaced from outside (Document.Undo, reload). */
  syncFromContext() {
    if (this.detached) return;
    if (this.view.state.doc !== this.ctx.wd.doc && this.ctx.state === this.view.state) return;
  }

  focus() { if (!this.detached) this.view.focus(); }

  destroy() {
    clearTimeout(this.paginateTimer);
    this.ctx.attachView(null);
    this.view.destroy();
    this.root.remove();
  }

  // ------------------------------------------------------------------ styles

  /** CSS for the document's styles and page metrics (scoped to this document). */
  applyStyles(force = false) {
    const wd = this.ctx.wd;
    const css = wd.styles.toCss(`.${this.scopeClass}`);
    const tab = twipToPt(wd.settings.defaultTabStop || 720);
    const key = css + '|' + tab + '|' + JSON.stringify(wd.section) + this.mode;
    if (!force && key === this.stylesVersion) return;
    this.stylesVersion = key;
    this.styleEl.textContent = `${css}\n.${this.scopeClass} .ProseMirror { tab-size: ${tab}pt; }`;
    this.applyPageGeometry();
    this.schedulePaginate(0);
  }

  private applyPageGeometry() {
    const sec = this.ctx.wd.section;
    const pw = twPx(sec.pageWidth), mL = twPx(sec.marginLeft + (sec.gutter || 0)), mR = twPx(sec.marginRight);
    const mT = twPx(Math.abs(sec.marginTop)), mB = twPx(Math.abs(sec.marginBottom));
    this.root.dataset.mode = this.mode;
    this.zoomBox.style.zoom = String(this.zoom);
    if (this.mode === 'print') {
      this.column.style.width = `${pw}px`;
      this.content.style.padding = `${mT}px ${mR}px ${mB}px ${mL}px`;
    } else {
      this.column.style.width = '';
      this.content.style.padding = this.mode === 'draft' ? '24px 32px' : `24px ${Math.max(24, mR / 2)}px 24px ${Math.max(24, mL / 2)}px`;
      this.content.style.minHeight = '';
    }
  }

  setZoom(z: number) {
    this.zoom = Math.max(0.1, Math.min(5, z));
    this.applyPageGeometry();
    this.schedulePaginate(0);
  }
  setMode(m: ViewMode) {
    this.mode = m;
    this.applyStyles(true);
    if (m !== 'print') this.clearGaps();
  }
  setShowMarks(on: boolean) {
    this.showMarks = on;
    this.root.classList.toggle('show-marks', on);
  }

  /** Zoom so that a whole page (or the page width) fits the window. */
  fitZoom(kind: 'page' | 'width') {
    const sec = this.ctx.wd.section;
    const w = this.root.clientWidth - 48, h = this.root.clientHeight - 48;
    const z = kind === 'width' ? w / twPx(sec.pageWidth) : Math.min(w / twPx(sec.pageWidth), h / twPx(sec.pageHeight));
    this.setZoom(Math.round(z * 100) / 100);
  }

  // ------------------------------------------------------------------ decorations

  private installLayout() { /* the layout plugin is part of the state */ }

  private layoutPlugin(): Plugin<LayoutState> {
    const self = this;
    return new Plugin<LayoutState>({
      key: layoutKey,
      state: {
        init: () => ({ gaps: DecorationSet.empty, marks: false }),
        apply(tr, value) {
          const meta = tr.getMeta(layoutKey) as Partial<LayoutState> | undefined;
          let gaps = value.gaps.map(tr.mapping, tr.doc);
          if (meta?.gaps) gaps = meta.gaps;
          return { gaps, marks: meta?.marks ?? value.marks };
        },
      },
      props: {
        decorations(state) {
          const ls = layoutKey.getState(state)!;
          const extra = self.staticDecorations(state.doc);
          return ls.gaps === DecorationSet.empty ? extra : extra.add(state.doc, (ls.gaps as any).find());
        },
      },
    });
  }

  private decoCache: { doc: PMNode; set: DecorationSet; styles: string } | null = null;
  /** List markers, footnote numbers and the notes area at the end. */
  private staticDecorations(doc: PMNode): DecorationSet {
    if (this.decoCache && this.decoCache.doc === doc && this.decoCache.styles === this.stylesVersion) return this.decoCache.set;
    const wd = this.ctx.wd;
    const decos: Decoration[] = [];
    const lists = listInfo(wd, doc);
    for (const [pos, info] of lists) {
      const node = doc.nodeAt(pos);
      if (!node) continue;
      const { numId, ilvl } = effectiveNum(wd, node);
      const lvl = wd.numbering.level(numId, ilvl);
      const pp: any = wd.styles.resolvePara(node.attrs.styleId);
      const left = node.attrs.indLeft ?? lvl?.indLeft ?? pp.indLeft ?? 0;
      const first = node.attrs.indFirst ?? (lvl?.hanging != null ? -lvl.hanging : pp.indFirst ?? 0);
      const hanging = Math.max(0, -first);
      decos.push(Decoration.node(pos, pos + node.nodeSize, { style: `margin-left:${twipToPt(left)}pt;text-indent:${twipToPt(first)}pt` }));
      const suff = lvl?.suff ?? 'tab';
      const text = info.text;
      const font = lvl?.rPr?.font;
      decos.push(Decoration.widget(pos + 1, () => {
        const s = document.createElement('span');
        s.className = 'nw-lm';
        s.contentEditable = 'false';
        s.textContent = text + (suff === 'space' ? ' ' : '');
        if (suff === 'tab' && hanging > 0) s.style.minWidth = `${twipToPt(hanging)}pt`;
        else if (suff === 'tab') s.style.paddingRight = '0.5em';
        if (font && /courier|symbol|wingdings/i.test(font) && !/^[•▪◦○■◆➢✓❖–—]$/.test(text)) s.style.fontFamily = font;
        if (lvl?.jc === 'right' && hanging > 0) s.style.textAlign = 'right';
        return s;
      }, { side: -1, key: `lm-${text}-${hanging}-${suff}`, ignoreSelection: true }));
    }
    // footnote / endnote reference numbers
    const notes: { kind: 'footnote' | 'endnote'; id: string; label: string }[] = [];
    let fn = 0, en = 0;
    doc.descendants((n, pos) => {
      if (n.type.name !== 'footnote_ref') return true;
      const kind = n.attrs.kind === 'endnote' ? 'endnote' : 'footnote';
      const label = n.attrs.custom || (kind === 'endnote' ? toRoman(++en).toLowerCase() : String(++fn));
      notes.push({ kind, id: n.attrs.id, label });
      decos.push(Decoration.node(pos, pos + n.nodeSize, { 'data-n': label }));
      return false;
    });
    if (notes.length) {
      decos.push(Decoration.widget(doc.content.size, () => this.notesArea(notes), { side: 1, key: 'notes-' + notes.map((x) => x.id + x.label).join(',') + '-' + this.notesVersion(), ignoreSelection: true }));
    }
    const set = DecorationSet.create(doc, decos);
    this.decoCache = { doc, set, styles: this.stylesVersion };
    return set;
  }

  private notesVer = 0;
  private notesVersion() { return this.notesVer; }
  /** Notes were edited: redraw the notes area. */
  notesChanged() {
    this.notesVer++;
    this.decoCache = null;
    this.view.dispatch(this.view.state.tr.setMeta('nw-redraw', true));
    this.schedulePaginate();
  }

  private notesArea(notes: { kind: 'footnote' | 'endnote'; id: string; label: string }[]): HTMLElement {
    const box = document.createElement('div');
    box.className = 'nw-notes';
    box.contentEditable = 'false';
    const ser = DOMSerializer.fromSchema(schema);
    for (const kind of ['footnote', 'endnote'] as const) {
      const list = notes.filter((n) => n.kind === kind);
      if (!list.length) continue;
      const hr = document.createElement('div');
      hr.className = 'nw-notes-sep';
      box.append(hr);
      for (const n of list) {
        const story = (kind === 'footnote' ? this.ctx.wd.footnotes : this.ctx.wd.endnotes).get(n.id);
        const item = document.createElement('div');
        item.className = 'nw-note';
        item.dataset.kind = kind;
        item.dataset.id = n.id;
        const num = document.createElement('sup');
        num.textContent = n.label;
        item.append(num);
        if (story) {
          const frag = ser.serializeFragment(story.content, { document });
          // the note text starts with its own reference mark; drop it
          (frag as DocumentFragment).querySelectorAll?.('.nw-fnref').forEach((x) => x.remove());
          item.append(frag);
        }
        box.append(item);
      }
    }
    return box;
  }

  // ------------------------------------------------------------------ pagination

  schedulePaginate(delay = 150) {
    clearTimeout(this.paginateTimer);
    this.paginateTimer = setTimeout(() => { this.paginateTimer = null; this.paginate(); }, delay);
  }

  private clearGaps() {
    const ls = layoutKey.getState(this.view.state);
    if (ls && ls.gaps !== DecorationSet.empty) this.view.dispatch(this.view.state.tr.setMeta(layoutKey, { gaps: DecorationSet.empty }).setMeta('addToHistory', false));
    this.breaks = [];
    this.pages = 1;
    this.pageLayer.innerHTML = '';
    this.layoutDoc = null;
  }

  /** Lay out the pages (synchronously: remove the gaps, measure, insert the new gaps). */
  paginate() {
    if (this.detached || !this.root.isConnected) return;
    if (this.mode !== 'print') { this.clearGaps(); this.ctx.layout = this.layoutInfo; this.layoutDoc = this.view.state.doc; return; }
    if (this.root.offsetParent === null) { this.schedulePaginate(400); return; } // hidden tab
    const sec = this.ctx.wd.section;
    const pageH = twPx(sec.pageHeight);
    const mT = twPx(Math.abs(sec.marginTop)), mB = twPx(Math.abs(sec.marginBottom));
    const H = Math.max(48, pageH - mT - mB);
    const scrollTop = this.root.scrollTop;

    // 1. natural layout
    const ls = layoutKey.getState(this.view.state);
    if (ls && ls.gaps !== DecorationSet.empty) this.view.dispatch(this.view.state.tr.setMeta(layoutKey, { gaps: DecorationSet.empty }).setMeta('addToHistory', false));
    const view = this.view;
    const doc = view.state.doc;
    const domTop = view.dom.getBoundingClientRect().top;
    const z = this.zoom || 1;
    const Y = (screenY: number) => (screenY - domTop) / z;

    // 2. find the breaks
    const breaks: PageBreak[] = [];
    let pageStart = 0;
    const addBreak = (pos: number, y: number, kind: PageBreak['kind'], rowCells?: PageBreak['rowCells']) => {
      if (y <= pageStart + 1) return false;
      breaks.push({ pos, y, kind, spacer: 0, rowCells });
      pageStart = y;
      return true;
    };
    const blocks: { node: PMNode; pos: number; dom: HTMLElement; top: number; bottom: number; inkBottom: number }[] = [];
    doc.forEach((node, offset) => {
      const dom = view.nodeDOM(offset) as HTMLElement | null;
      if (!dom || dom.nodeType !== 1) return;
      const r = dom.getBoundingClientRect();
      let inkBottom = Y(r.bottom);
      if (node.type === schema.nodes.paragraph) {
        const pb = parseFloat(getComputedStyle(dom).paddingBottom) || 0;
        inkBottom -= pb / 1;
      }
      blocks.push({ node, pos: offset, dom, top: Y(r.top), bottom: Y(r.bottom), inkBottom });
    });

    for (let i = 0; i < blocks.length; i++) {
      const b = blocks[i];
      const isPara = b.node.type === schema.nodes.paragraph;
      // page break before / after a section break
      if (isPara && (b.node.attrs.pageBreakBefore || this.styleFlag(b.node, 'pageBreakBefore')) && b.top > pageStart + 1) addBreak(b.pos, b.top, 'block');
      if (i > 0) {
        const prev = blocks[i - 1];
        const sp = prev.node.attrs?.sectPr;
        if (sp && sp.type !== 'continuous' && b.top > pageStart + 1 && breaks[breaks.length - 1]?.pos !== b.pos) addBreak(b.pos, b.top, 'block');
      }
      // hard page breaks inside the paragraph
      if (isPara) {
        b.node.forEach((child, off) => {
          if (child.type !== schema.nodes.page_break || child.attrs.kind === 'column') return;
          const p = b.pos + 1 + off + child.nodeSize;
          if (p >= b.pos + b.node.nodeSize - 1 && i + 1 < blocks.length) { addBreak(blocks[i + 1].pos, blocks[i + 1].top, 'block'); return; }
          const c = view.coordsAtPos(p, 1);
          addBreak(p, Y(c.top), 'inline');
        });
      }
      // overflow
      let guard = 0;
      while (b.inkBottom > pageStart + H + 0.5 && guard++ < 500) {
        const limit = pageStart + H;
        if (b.top >= limit - 0.5) {
          // the whole block starts below the page end
          if (!this.breakBefore(blocks, i, breaks, addBreak)) break;
          continue;
        }
        if (isPara) {
          if (b.node.attrs.keepLines && b.top > pageStart + 1) { if (!this.breakBefore(blocks, i, breaks, addBreak)) break; continue; }
          const p = this.firstLineBelow(b.pos, b.node, limit, Y);
          if (p == null || p <= b.pos + 1) { if (!this.breakBefore(blocks, i, breaks, addBreak)) break; continue; }
          const c = view.coordsAtPos(p, 1);
          if (!addBreak(p, Y(c.top), 'inline')) break;
        } else if (b.node.type === schema.nodes.table) {
          const r = this.rowBelow(b, limit, Y);
          if (!r || r.index === 0) { if (!this.breakBefore(blocks, i, breaks, addBreak)) break; continue; }
          if (!addBreak(r.pos, r.top, 'row', r.cells)) break;
        } else {
          if (!this.breakBefore(blocks, i, breaks, addBreak)) break;
        }
      }
    }

    // 3. spacers
    const decos: Decoration[] = [];
    let start = 0;
    breaks.forEach((br, k) => {
      const used = br.y - start;
      br.spacer = Math.max(0, pageH + PAGE_GAP - used);
      start = br.y;
      const h = br.spacer;
      if (br.kind === 'row') {
        for (const c of br.rowCells ?? []) decos.push(Decoration.node(c.pos, c.pos + c.size, { style: `padding-top:${h}px`, class: 'nw-row-gap' }));
      } else {
        decos.push(Decoration.widget(br.pos, () => {
          const s = document.createElement(br.kind === 'inline' ? 'span' : 'div');
          s.className = 'nw-gap';
          s.style.height = `${h}px`;
          s.contentEditable = 'false';
          return s;
        }, { side: -1, key: `gap-${k}-${Math.round(h)}-${br.kind}`, ignoreSelection: true }));
      }
    });
    this.breaks = breaks;
    this.pages = breaks.length + 1;
    this.view.dispatch(this.view.state.tr.setMeta(layoutKey, { gaps: DecorationSet.create(this.view.state.doc, decos) }).setMeta('addToHistory', false));
    this.layoutDoc = this.view.state.doc;
    this.ctx.layout = this.layoutInfo;
    this.drawPages();
    this.root.scrollTop = scrollTop;
  }

  private styleFlag(node: PMNode, key: string): boolean {
    const pp: any = this.ctx.wd.styles.resolvePara(node.attrs.styleId);
    return !!pp[key] && node.attrs[key] == null;
  }

  /** Break before block i (moving "keep with next" paragraphs along). */
  private breakBefore(blocks: any[], i: number, _breaks: PageBreak[], addBreak: (pos: number, y: number, kind: PageBreak['kind']) => boolean): boolean {
    let j = i;
    while (j > 0 && blocks[j - 1].node.type === schema.nodes.paragraph && (blocks[j - 1].node.attrs.keepNext ?? this.styleFlagRaw(blocks[j - 1].node, 'keepNext')) && j > i - 3) j--;
    if (j < i && !addBreak(blocks[j].pos, blocks[j].top, 'block')) j = i;
    if (j === i) return addBreak(blocks[i].pos, blocks[i].top, 'block');
    return true;
  }
  private styleFlagRaw(node: PMNode, key: string): boolean { const pp: any = this.ctx.wd.styles.resolvePara(node.attrs.styleId); return !!pp[key]; }

  /** First position of the paragraph whose line ends below `limit` (binary search). */
  private firstLineBelow(pos: number, node: PMNode, limit: number, Y: (y: number) => number): number | null {
    const start = pos + 1, end = pos + node.nodeSize - 1;
    if (end <= start) return null;
    const bottom = (p: number) => { try { return Y(this.view.coordsAtPos(p, 1).bottom); } catch { return 0; } };
    if (bottom(end) <= limit + 0.5) return null;
    let lo = start, hi = end;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (bottom(mid) > limit + 0.5) hi = mid; else lo = mid + 1;
    }
    // widow/orphan control: keep at least two lines on each side when possible
    return lo;
  }

  private rowBelow(b: { node: PMNode; pos: number; dom: HTMLElement }, limit: number, Y: (y: number) => number) {
    const rows = Array.from(b.dom.querySelectorAll(':scope > tbody > tr, :scope > tr')) as HTMLElement[];
    let rpos = b.pos + 1;
    for (let k = 0; k < b.node.childCount; k++) {
      const row = b.node.child(k);
      const dom = rows[k];
      if (dom) {
        const r = dom.getBoundingClientRect();
        if (Y(r.bottom) > limit + 0.5) {
          const cells: { pos: number; size: number }[] = [];
          let cpos = rpos + 1;
          row.forEach((cell) => { cells.push({ pos: cpos, size: cell.nodeSize }); cpos += cell.nodeSize; });
          return { index: k, pos: rpos, top: Y(r.top), cells };
        }
      }
      rpos += row.nodeSize;
    }
    return null;
  }

  // ------------------------------------------------------------------ page sheets

  private drawPages() {
    const sec = this.ctx.wd.section;
    const pw = twPx(sec.pageWidth), ph = twPx(sec.pageHeight);
    const mL = twPx(sec.marginLeft + (sec.gutter || 0)), mR = twPx(sec.marginRight);
    const hd = twPx(sec.header || 708), fd = twPx(sec.footer || 708);
    this.content.style.minHeight = `${this.pages * (ph + PAGE_GAP) - PAGE_GAP}px`;
    const layer = this.pageLayer;
    layer.innerHTML = '';
    const startNum = sec.pgNumStart ?? 1;
    for (let i = 0; i < this.pages; i++) {
      const page = el('div', 'page');
      page.style.cssText = `top:${i * (ph + PAGE_GAP)}px;width:${pw}px;height:${ph}px`;
      page.dataset.page = String(i + 1);
      const kind = this.headerKind(i);
      const h = this.storyBox('header', kind, i + startNum, this.pages);
      h.style.cssText = `top:${hd}px;left:${mL}px;right:${mR}px`;
      const f = this.storyBox('footer', kind, i + startNum, this.pages);
      f.style.cssText = `bottom:${fd}px;left:${mL}px;right:${mR}px`;
      page.append(h, f);
      layer.append(page);
    }
  }

  private headerKind(pageIndex: number): 'default' | 'first' | 'even' {
    const wd = this.ctx.wd;
    if (pageIndex === 0 && wd.section.titlePg) return 'first';
    if (wd.settings.evenAndOddHeaders && (pageIndex + (wd.section.pgNumStart ?? 1)) % 2 === 0) return 'even';
    return 'default';
  }

  private storyBox(kind: 'header' | 'footer', hk: 'default' | 'first' | 'even', pageNum: number, numPages: number): HTMLElement {
    const box = el('div', `page-${kind}`);
    box.dataset.kind = kind;
    box.dataset.hk = hk;
    const store = kind === 'header' ? this.ctx.wd.headers : this.ctx.wd.footers;
    const doc = store[hk] ?? (hk !== 'default' ? null : null);
    if (doc && doc.textContent.length + doc.childCount > 1 || doc?.firstChild?.childCount) {
      const frag = DOMSerializer.fromSchema(schema).serializeFragment(doc!.content, { document }) as DocumentFragment;
      frag.querySelectorAll('.nw-field').forEach((f) => {
        const code = ((f as HTMLElement).dataset.code || '').trim().split(/\s+/)[0]?.toUpperCase();
        if (code === 'PAGE') f.textContent = String(pageNum);
        else if (code === 'NUMPAGES' || code === 'SECTIONPAGES') f.textContent = String(numPages);
      });
      box.append(frag);
    } else {
      box.classList.add('empty');
    }
    return box;
  }

  private onLayerDblClick(e: MouseEvent) {
    const t = (e.target as HTMLElement).closest('.page-header, .page-footer') as HTMLElement | null;
    const page = (e.target as HTMLElement).closest('.page') as HTMLElement | null;
    if (t && page) this.host.editHeader(this, t.dataset.kind as any, +(page.dataset.page || 1));
  }

  /** The page sheets are behind the text: double clicks in a margin reach the layer. */
  hitHeader(e: MouseEvent): { kind: 'header' | 'footer'; page: number } | null {
    for (const box of Array.from(this.pageLayer.querySelectorAll('.page-header, .page-footer')) as HTMLElement[]) {
      const r = box.getBoundingClientRect();
      if (e.clientX >= r.left - 8 && e.clientX <= r.right + 8 && e.clientY >= r.top - 8 && e.clientY <= Math.max(r.bottom, r.top + 24) + 8) {
        return { kind: box.dataset.kind as any, page: +((box.closest('.page') as HTMLElement).dataset.page || 1) };
      }
    }
    return null;
  }

  redrawPages() { if (this.mode === 'print') this.drawPages(); }

  // ------------------------------------------------------------------ layout info for the object model

  private get layoutValid() { return this.ensureLayout(); }

  /**
   * Make sure the pages match the document before the object model reads them. Word keeps
   * paginating while a macro runs, so a detached view (macro running) lays out the macro's
   * current state now; the result is reused until the document changes again.
   */
  private ensureLayout(): boolean {
    if (this.mode !== 'print' || !this.root.isConnected || this.root.offsetParent === null) return false;
    const st = this.ctx.state;
    if (this.layoutDoc === st.doc) return true;
    if (!this.detached) {
      clearTimeout(this.paginateTimer);
      this.paginateTimer = null;
      this.paginate();
      return this.layoutDoc === this.ctx.state.doc;
    }
    if (st !== this.view.state) {
      if ((st as any).config === (this.view.state as any).config) this.view.updateState(st);
      else this.view.updateState(this.createState(st.doc, st.selection.from, st.selection.to));
    }
    this.detached = false;
    try { this.paginate(); } finally { this.detached = true; }
    this.ctx.replaceHeadlessState(this.view.state);
    return this.layoutDoc === this.ctx.state.doc;
  }
  private estimate<T>(fn: () => T): T {
    const saved = this.ctx.layout;
    this.ctx.layout = null;
    try { return fn(); } finally { this.ctx.layout = saved; }
  }

  readonly layoutInfo: LayoutInfo = {
    pageOf: (pm: number) => {
      if (!this.layoutValid) return this.estimate(() => pageOfW(this.ctx, this.ctx.main, this.ctx.main.map.fromPM(pm)));
      let n = 1;
      for (const b of this.breaks) if (b.pos <= pm) n++;
      return n;
    },
    pageCount: () => (this.layoutValid ? this.pages : this.estimate(() => estPageCount(this.ctx))),
    pageStarts: () => [0, ...this.breaks.map((b) => b.pos)],
    lineBounds: (pm: number): [number, number] => {
      if (!this.layoutValid) return [pm, pm];
      const doc = this.view.state.doc;
      const $p = doc.resolve(Math.max(0, Math.min(pm, doc.content.size)));
      if (!$p.parent.isTextblock) return [pm, pm];
      const start = $p.start(), end = $p.end();
      const top = (p: number) => { try { return Math.round(this.view.coordsAtPos(p, 1).top); } catch { return 0; } };
      const t0 = top(pm);
      let lo = start, hi = pm;
      while (lo < hi) { const mid = (lo + hi) >> 1; if (top(mid) >= t0) hi = mid; else lo = mid + 1; }
      let a = pm, b2 = end;
      while (a < b2) { const mid = (a + b2 + 1) >> 1; if (top(mid) <= t0) a = mid; else b2 = mid - 1; }
      return [lo, a];
    },
    coords: (pm: number) => {
      if (!this.layoutValid) return null;
      try {
        const c = this.view.coordsAtPos(pm, 1);
        const colRect = this.column.getBoundingClientRect();
        const z = this.zoom || 1;
        const sec = this.ctx.wd.section;
        const ph = twPx(sec.pageHeight) + PAGE_GAP;
        const y = (c.top - colRect.top) / z;
        const page = Math.floor(y / ph) + 1;
        return { x: ((c.left - colRect.left) / z) / PX_PER_PT, y: (y - (page - 1) * ph) / PX_PER_PT, page };
      } catch { return null; }
    },
  };

  /** Page of the cursor (1-based) for the status bar. */
  currentPage(): number {
    // for the status bar: the last layout (its breaks follow the edits) without forcing a new one
    const pm = this.view.state.selection.head;
    let n = 1;
    for (const b of this.breaks) if (b.pos <= pm) n++;
    return n;
  }

  /** Scroll so that page n is at the top. */
  scrollToPage(n: number) {
    const sec = this.ctx.wd.section;
    this.root.scrollTop = (n - 1) * (twPx(sec.pageHeight) + PAGE_GAP) * this.zoom;
  }

  /** Replace the doc of the view (e.g. after the whole document was reloaded). */
  replaceDoc(doc: PMNode) {
    this.view.updateState(this.createState(doc));
    this.ctx.attachView(this.view);
    this.schedulePaginate(0);
  }

  /** Serialize the document content for printing / PDF (pages are made by Chromium). */
  printHtml(): string {
    const ser = DOMSerializer.fromSchema(schema);
    const holder = document.createElement('div');
    holder.append(ser.serializeFragment(this.view.state.doc.content, { document }));
    // list markers are decorations: put them in
    const doc = this.view.state.doc;
    const lists = listInfo(this.ctx.wd, doc);
    const paras = Array.from(holder.querySelectorAll('p')) as HTMLElement[];
    let idx = 0;
    doc.descendants((n, pos) => {
      if (!n.isTextblock) return true;
      const p = paras[idx++];
      const info = lists.get(pos);
      if (p && info) {
        const { numId, ilvl } = effectiveNum(this.ctx.wd, n);
        const lvl = this.ctx.wd.numbering.level(numId, ilvl);
        const left = n.attrs.indLeft ?? lvl?.indLeft ?? 0;
        const first = n.attrs.indFirst ?? (lvl?.hanging != null ? -lvl.hanging : 0);
        p.style.marginLeft = `${twipToPt(left)}pt`;
        p.style.textIndent = `${twipToPt(first)}pt`;
        const s = document.createElement('span');
        s.className = 'nw-lm';
        s.textContent = info.text;
        if (first < 0) s.style.minWidth = `${twipToPt(-first)}pt`;
        p.prepend(s);
      }
      return false;
    });
    let fn = 0;
    holder.querySelectorAll('.nw-fnref').forEach((r) => { r.textContent = (r as HTMLElement).dataset.kind === 'endnote' ? '' : String(++fn); });
    const notes = this.content.querySelector('.nw-notes');
    if (notes) holder.append(notes.cloneNode(true));
    return holder.innerHTML;
  }

  headerFooterHtml(kind: 'header' | 'footer', hk: 'default' | 'first' | 'even'): string {
    const store = kind === 'header' ? this.ctx.wd.headers : this.ctx.wd.footers;
    const doc = store[hk] ?? store.default;
    if (!doc) return '';
    const holder = document.createElement('div');
    holder.append(DOMSerializer.fromSchema(schema).serializeFragment(doc.content, { document }));
    holder.querySelectorAll('.nw-field').forEach((f) => {
      const code = ((f as HTMLElement).dataset.code || '').trim().split(/\s+/)[0]?.toUpperCase();
      if (code === 'PAGE') f.innerHTML = '<span class="pageNumber"></span>';
      else if (code === 'NUMPAGES' || code === 'SECTIONPAGES') f.innerHTML = '<span class="totalPages"></span>';
    });
    return holder.innerHTML;
  }

  get css(): string { return this.styleEl.textContent || ''; }
}

function el(tag: string, cls: string): HTMLElement {
  const e = document.createElement(tag);
  e.className = cls;
  return e;
}

export { Fragment };
