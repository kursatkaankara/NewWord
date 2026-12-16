/**
 * Dialog boxes (Font, Paragraph, Page Setup, Find and Replace, Macros, …), the header /
 * footer and note editors, the context menu and the navigation pane.
 */
import * as path from 'node:path';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { history, undo, redo } from 'prosemirror-history';
import { keymap } from 'prosemirror-keymap';
import { baseKeymap, toggleMark } from 'prosemirror-commands';
import { Node as PMNode } from 'prosemirror-model';
import { schema } from '../../core/model/schema';
import { PAGE_SIZES } from '../../core/model/document';
import { BUILTIN_LOCAL_NAMES, StyleDef } from '../../core/model/styles';
import { MacroError } from '../../core/vba/interpreter';
import type { DocContext } from '../../core/om/story';
import { omGet, omLet, omCall } from './omx';
import { sendSync } from './ipc';
import { t, getLang } from './i18n';
import { icon } from './icons';
import { FONTS, SIZES } from './ribbon';
import { insertTable } from './commands';
import type { UI } from './ui';
import type { DocView } from './docview';

interface Button { label: string; primary?: boolean; cancel?: boolean; disabled?: boolean; onClick?: () => boolean | void }
interface DialogHandle { el: HTMLElement; body: HTMLElement; close(): void }

const UNDEF = 9999999;
const cm = (tw: number) => (Math.round((tw / 1440) * 2.54 * 100) / 100).toString();
const fromCm = (s: string) => Math.round((parseFloat(s.replace(',', '.')) / 2.54) * 1440);
const num = (s: string) => parseFloat(String(s).replace(',', '.'));
const fmtNum = (n: number) => (Math.round(n * 100) / 100).toString().replace('.', getLang() === 'tr' ? ',' : '.');

export class Dialogs {
  private stack: DialogHandle[] = [];
  private menuEl: HTMLElement | null = null;

  constructor(private ui: UI) {
    document.addEventListener('mousedown', (e) => { if (this.menuEl && !this.menuEl.contains(e.target as Node)) this.closeMenu(); });
    window.addEventListener('blur', () => this.closeMenu());
  }

  get isOpen() { return this.stack.length > 0; }
  private get sel() { return omGet(this.ui.app.appObj, 'Selection'); }

  // ------------------------------------------------------------------ framework

  open(title: string, body: HTMLElement, buttons: Button[], opts: { width?: number; modal?: boolean; onClose?: () => void; className?: string } = {}): DialogHandle {
    const modal = opts.modal !== false;
    const overlay = document.createElement('div');
    overlay.className = 'dlg-overlay' + (modal ? '' : ' modeless');
    const dlg = document.createElement('div');
    dlg.className = 'dlg ' + (opts.className ?? '');
    if (opts.width) dlg.style.width = `${opts.width}px`;
    const head = document.createElement('div');
    head.className = 'dlg-title';
    head.innerHTML = `<span></span><button class="dlg-x">${icon('close', 12)}</button>`;
    head.querySelector('span')!.textContent = title;
    const content = document.createElement('div');
    content.className = 'dlg-body';
    content.append(body);
    const foot = document.createElement('div');
    foot.className = 'dlg-buttons';
    let closed = false;
    const handle: DialogHandle = {
      el: dlg, body: content,
      close: () => {
        if (closed) return;
        closed = true;
        overlay.remove();
        this.stack = this.stack.filter((d) => d !== handle);
        opts.onClose?.();
        if (!this.stack.length) this.ui.active?.focus();
      },
    };
    const run = (b: Button) => { if (b.disabled) return; const r = b.onClick?.(); if (r !== false) handle.close(); };
    for (const b of buttons) {
      const btn = document.createElement('button');
      btn.textContent = b.label;
      if (b.primary) btn.className = 'primary';
      btn.disabled = !!b.disabled;
      btn.addEventListener('click', () => run(b));
      foot.append(btn);
    }
    head.querySelector('.dlg-x')!.addEventListener('click', () => { const c = buttons.find((b) => b.cancel); if (c) run(c); else handle.close(); });
    dlg.append(head, content, foot);
    overlay.append(dlg);
    document.body.append(overlay);
    // drag by the title
    head.addEventListener('mousedown', (e) => {
      if ((e.target as HTMLElement).closest('button')) return;
      const r = dlg.getBoundingClientRect();
      const dx = e.clientX - r.left, dy = e.clientY - r.top;
      dlg.style.position = 'fixed';
      const move = (ev: MouseEvent) => { dlg.style.left = `${ev.clientX - dx}px`; dlg.style.top = `${ev.clientY - dy}px`; dlg.style.margin = '0'; };
      const up = () => { document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); };
      document.addEventListener('mousemove', move);
      document.addEventListener('mouseup', up);
    });
    dlg.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); const c = buttons.find((b) => b.cancel); if (c) run(c); else handle.close(); }
      else if (e.key === 'Enter' && !(e.target as HTMLElement).closest('textarea, .ProseMirror, .cm-editor, select')) {
        const p = buttons.find((b) => b.primary);
        if (p) { e.preventDefault(); run(p); }
      }
    });
    this.stack.push(handle);
    requestAnimationFrame(() => {
      const first = content.querySelector('input:not([type=hidden]):not([disabled]), select, textarea, .ProseMirror') as HTMLElement | null;
      (first ?? foot.querySelector('button.primary') as HTMLElement | null)?.focus();
      if (first instanceof HTMLInputElement && first.type === 'text') first.select();
    });
    return handle;
  }

  message(text: string, kind: 'info' | 'warning' | 'error' = 'info', title = 'NewWord') {
    const b = h('div', 'msg-body');
    b.innerHTML = `<div class="msg-icon ${kind}">${kind === 'info' ? 'i' : '!'}</div><div class="msg-text"></div>`;
    b.querySelector('.msg-text')!.textContent = text;
    this.open(title, b, [{ label: t('btn.ok'), primary: true, cancel: true }], { width: 460 });
  }

  /** VBA's run-time / compile error box: End or Debug (opens the Visual Basic Editor at the line). */
  macroError(err: MacroError, ctx: DocContext | null) {
    const i = err.info;
    const b = h('div', 'msg-body');
    b.innerHTML = `<div class="msg-icon error">!</div><div class="msg-text"><b></b><p></p><small></small></div>`;
    b.querySelector('b')!.textContent = i.compile ? t('err.compile') : t('err.runtime', i.number);
    b.querySelector('p')!.textContent = i.description;
    if (i.module || i.proc) b.querySelector('small')!.textContent = `${i.module}${i.proc ? '.' + i.proc : ''}${i.line ? ` (${getLang() === 'tr' ? 'satır' : 'line'} ${i.line})` : ''}`;
    const canDebug = !!i.module;
    this.open('Microsoft Visual Basic', b, [
      { label: t('btn.end'), primary: !canDebug, cancel: true },
      { label: t('btn.debug'), primary: canDebug, disabled: !canDebug, onClick: () => { this.ui.vbe.open(ctx ?? undefined); this.ui.vbe.showError(err, ctx); } },
    ], { width: 480 });
  }

  // ------------------------------------------------------------------ header / footer / notes

  /** A small rich-text editor over a story (header, footer, note). */
  private storyEditor(doc: PMNode, scopeClass: string, opts: { pageField?: boolean } = {}): { el: HTMLElement; view: EditorView } {
    const wrap = h('div', 'story-editor ' + scopeClass);
    const bar = h('div', 'story-bar');
    const host = h('div', 'story-host');
    wrap.append(bar, host);
    const view = new EditorView(host, {
      state: EditorState.create({ schema, doc, plugins: [history(), keymap({ 'Mod-z': undo, 'Shift-Mod-z': redo, 'Mod-y': redo, 'Mod-b': toggleMark(schema.marks.bold), 'Mod-i': toggleMark(schema.marks.italic), 'Mod-u': toggleMark(schema.marks.underline) }), keymap(baseKeymap)] }),
      attributes: { class: 'nw-doc' },
    });
    const btn = (html: string, title: string, fn: () => void) => {
      const b = document.createElement('button');
      b.innerHTML = html; b.title = title;
      b.addEventListener('mousedown', (e) => { e.preventDefault(); fn(); view.focus(); });
      bar.append(b);
    };
    const tr = getLang() === 'tr';
    btn(`<b>${tr ? 'K' : 'B'}</b>`, t('btn.bold'), () => toggleMark(schema.marks.bold, { val: true })(view.state, view.dispatch));
    btn(`<i>${tr ? 'T' : 'I'}</i>`, t('btn.italic'), () => toggleMark(schema.marks.italic, { val: true })(view.state, view.dispatch));
    btn(`<u>${tr ? 'A' : 'U'}</u>`, t('btn.underline'), () => toggleMark(schema.marks.underline, { val: 'single' })(view.state, view.dispatch));
    const align = (a: string) => () => {
      const { from, to } = view.state.selection;
      const tr = view.state.tr;
      view.state.doc.nodesBetween(from, to, (n, pos) => { if (n.type === schema.nodes.paragraph) tr.setNodeMarkup(pos, undefined, { ...n.attrs, align: a }); });
      view.dispatch(tr);
    };
    btn(icon('alignLeft', 14), t('btn.alignLeft'), align('left'));
    btn(icon('center', 14), t('btn.center'), align('center'));
    btn(icon('alignRight', 14), t('btn.alignRight'), align('right'));
    if (opts.pageField) {
      btn(`${icon('pageNumber', 14)}`, t('btn.pageNumber'), () => view.dispatch(view.state.tr.replaceSelectionWith(schema.nodes.field.create({ code: 'PAGE', result: '1' }))));
      btn('#/##', 'NUMPAGES', () => view.dispatch(view.state.tr.replaceSelectionWith(schema.nodes.field.create({ code: 'NUMPAGES', result: '1' }))));
      btn(icon('date', 14), t('btn.date'), () => view.dispatch(view.state.tr.insertText(new Date().toLocaleDateString(getLang() === 'tr' ? 'tr-TR' : 'en-US'))));
    }
    return { el: wrap, view };
  }

  headerFooter(v: DocView, kind: 'header' | 'footer', page: number) {
    const wd = v.ctx.wd;
    const kinds: ('default' | 'first' | 'even')[] = ['default'];
    if (wd.section.titlePg) kinds.push('first');
    if (wd.settings.evenAndOddHeaders) kinds.push('even');
    let hk: 'default' | 'first' | 'even' = page === 1 && wd.section.titlePg ? 'first' : wd.settings.evenAndOddHeaders && page % 2 === 0 ? 'even' : 'default';
    const body = h('div', 'hf-dialog');
    const top = h('div', 'hf-top');
    const sel = document.createElement('select');
    const fill = () => {
      sel.innerHTML = '';
      for (const k of ['default', 'first', 'even'] as const) {
        if (k === 'first' && !first.input.checked) continue;
        if (k === 'even' && !oddEven.input.checked) continue;
        const o = document.createElement('option'); o.value = k; o.textContent = t('header.kind.' + k); sel.append(o);
      }
      if (![...sel.options].some((o) => o.value === hk)) hk = 'default';
      sel.value = hk;
    };
    const first = checkbox(t('header.first'), wd.section.titlePg);
    const oddEven = checkbox(t('header.oddEven'), wd.settings.evenAndOddHeaders);
    top.append(sel, first.label, oddEven.label);
    body.append(top);
    const edited = new Map<string, PMNode>();
    const store = kind === 'header' ? wd.headers : wd.footers;
    const blank = () => schema.nodes.doc.create(null, schema.nodes.paragraph.create({ styleId: wd.styles.find(kind)?.id ?? null }));
    let ed = this.storyEditor(store[hk] ?? blank(), v.scopeClass, { pageField: true });
    body.append(ed.el);
    const swap = () => {
      edited.set(hk, ed.view.state.doc);
      hk = sel.value as any;
      const next = this.storyEditor(edited.get(hk) ?? store[hk] ?? blank(), v.scopeClass, { pageField: true });
      ed.view.destroy();
      ed.el.replaceWith(next.el);
      ed = next;
      ed.view.focus();
    };
    sel.addEventListener('change', swap);
    first.input.addEventListener('change', fill);
    oddEven.input.addEventListener('change', fill);
    fill();
    this.open(t(kind === 'header' ? 'header.edit' : 'footer.edit'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        edited.set(hk, ed.view.state.doc);
        wd.section.titlePg = first.input.checked;
        wd.settings.evenAndOddHeaders = oddEven.input.checked;
        for (const [k, d] of edited) {
          const story = v.ctx.story(`${kind}:${k}`);
          story.transact((tr) => tr.replaceWith(0, tr.doc.content.size, d.content));
        }
        v.ctx.saved = false;
        ed.view.destroy();
        v.redrawPages();
        this.ui.windowChanged(v.ctx);
      } },
      { label: t('btn.cancel'), cancel: true, onClick: () => { ed.view.destroy(); } },
    ], { width: 640 });
  }

  noteEditor(v: DocView, kind: 'footnote' | 'endnote', id: string) {
    const store = kind === 'footnote' ? v.ctx.wd.footnotes : v.ctx.wd.endnotes;
    const doc = store.get(id) ?? schema.nodes.doc.create(null, schema.nodes.paragraph.create());
    const ed = this.storyEditor(doc, v.scopeClass);
    this.open(t(kind === 'footnote' ? 'footnotes' : 'endnotes'), ed.el, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        const story = v.ctx.story(`${kind}:${id}`);
        const d = ed.view.state.doc;
        story.transact((tr) => tr.replaceWith(0, tr.doc.content.size, d.content));
        ed.view.destroy();
        v.notesChanged();
      } },
      { label: t('btn.cancel'), cancel: true, onClick: () => { ed.view.destroy(); } },
    ], { width: 560 });
  }

  // ------------------------------------------------------------------ context menu & navigation

  contextMenu(v: DocView, e: MouseEvent) {
    this.closeMenu();
    const st = v.view.state;
    const $f = st.selection.$from;
    let inTable = false;
    for (let d = $f.depth; d > 0; d--) if ($f.node(d).type.name === 'table') inTable = true;
    const inLink = $f.marks().some((m) => m.type === schema.marks.link);
    const tr = getLang() === 'tr';
    const items: ([string, string] | null)[] = [
      [t('btn.cut'), 'edit.cut'], [t('btn.copy'), 'edit.copy'], [t('btn.paste'), 'edit.paste'], [tr ? 'Yalnızca Metni Yapıştır' : 'Paste Text Only', 'edit.pasteText'], null,
      [t('font.title') + '…', 'format.font'], [t('para.title') + '…', 'format.paragraph'], [t('btn.bullets'), 'format.bullets'], [t('btn.numbering'), 'format.numbering'], null,
      inLink ? [t('link.remove'), 'link.remove'] : [t('link.title') + '…', 'insert.link'],
    ];
    if (inTable) {
      items.push(null, [tr ? 'Üste Satır Ekle' : 'Insert Row Above', 'table.rowAbove'], [tr ? 'Alta Satır Ekle' : 'Insert Row Below', 'table.rowBelow'],
        [tr ? 'Sola Sütun Ekle' : 'Insert Column Left', 'table.colLeft'], [tr ? 'Sağa Sütun Ekle' : 'Insert Column Right', 'table.colRight'],
        [tr ? 'Hücreleri Birleştir' : 'Merge Cells', 'table.merge'], [tr ? 'Hücreyi Böl' : 'Split Cell', 'table.split'],
        [tr ? 'Satırı Sil' : 'Delete Row', 'table.deleteRow'], [tr ? 'Sütunu Sil' : 'Delete Column', 'table.deleteCol'], [tr ? 'Tabloyu Sil' : 'Delete Table', 'table.delete']);
    }
    const m = h('div', 'rmenu ctx-menu');
    for (const it of items) {
      if (!it) { m.append(document.createElement('hr')); continue; }
      const b = document.createElement('button');
      b.textContent = it[0];
      b.addEventListener('mousedown', (ev) => ev.preventDefault());
      b.addEventListener('click', () => { this.closeMenu(); this.ui.command(it[1]); });
      m.append(b);
    }
    document.body.append(m);
    m.style.left = `${Math.min(e.clientX, window.innerWidth - m.offsetWidth - 4)}px`;
    m.style.top = `${Math.min(e.clientY, window.innerHeight - m.offsetHeight - 4)}px`;
    this.menuEl = m;
  }
  closeMenu() { this.menuEl?.remove(); this.menuEl = null; }

  renderNav() {
    const pane = this.ui.navPane;
    const v = this.ui.active;
    pane.innerHTML = `<div class="nav-title">${t('nav.title')}</div>`;
    if (!v) return;
    const wd = v.ctx.wd;
    const list = h('div', 'nav-list');
    let any = false;
    v.view.state.doc.forEach((n, pos) => {
      if (n.type !== schema.nodes.paragraph || !n.textContent.trim()) return;
      const st = wd.styles.get(n.attrs.styleId);
      const pp: any = wd.styles.resolvePara(n.attrs.styleId);
      const m = /^heading\s*([1-9])$/i.exec(st?.name ?? '');
      const lvl = m ? +m[1] : pp.outlineLvl != null && pp.outlineLvl < 9 ? pp.outlineLvl + 1 : 0;
      if (!lvl) return;
      any = true;
      const b = document.createElement('button');
      b.className = 'nav-item';
      b.style.paddingLeft = `${8 + (lvl - 1) * 14}px`;
      b.textContent = n.textContent.trim();
      b.addEventListener('click', () => {
        v.view.dispatch(v.view.state.tr.setSelection(TextSelection.create(v.view.state.doc, pos + 1)).scrollIntoView());
        v.focus();
      });
      list.append(b);
    });
    if (!any) list.innerHTML = `<div class="nav-empty">${t('nav.empty')}</div>`;
    pane.append(list);
  }

  // ------------------------------------------------------------------ simple dialogs

  zoom(v: DocView) {
    const body = h('div', 'form-grid');
    const choices: [string, number | string][] = [['200%', 2], ['100%', 1], ['75%', 0.75], [t('btn.pageWidth'), 'width'], [t('btn.onePage'), 'page']];
    const radios = h('div', 'radio-col');
    let picked: number | string = v.zoom;
    for (const [label, val] of choices) {
      const r = radio('zoom', label, val === v.zoom);
      r.input.addEventListener('change', () => { picked = val; if (typeof val === 'number') pct.value = String(Math.round(val * 100)); });
      radios.append(r.label);
    }
    const pct = input('number', String(Math.round(v.zoom * 100)));
    pct.min = '10'; pct.max = '500';
    pct.addEventListener('input', () => { picked = num(pct.value) / 100; });
    body.append(radios, row(getLang() === 'tr' ? 'Yüzde:' : 'Percent:', pct));
    this.open(t('btn.zoom'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => { if (typeof picked === 'string') v.fitZoom(picked as any); else v.setZoom(picked); this.ui.updateStatus(); } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 320 });
  }

  goTo(v: DocView) {
    const body = h('div', 'form-grid');
    const inp = input('number', String(v.currentPage()));
    inp.min = '1';
    body.append(row(t('goto.page'), inp));
    this.open(t('goto.title'), body, [
      { label: t('btn.go'), primary: true, onClick: () => {
        const n = Math.max(1, Math.min(v.pages, Math.round(num(inp.value) || 1)));
        const pos = n === 1 ? 1 : v.breaks[n - 2]?.pos ?? 1;
        try { v.view.dispatch(v.view.state.tr.setSelection(TextSelection.near(v.view.state.doc.resolve(pos)))); } catch { /* ignore */ }
        v.scrollToPage(n);
      } },
      { label: t('btn.close'), cancel: true },
    ], { width: 340 });
  }

  insertTable(v: DocView) {
    const body = h('div', 'form-grid');
    const cols = input('number', '5'); cols.min = '1'; cols.max = '63';
    const rows = input('number', '2'); rows.min = '1'; rows.max = '32767';
    body.append(row(t('table.cols'), cols), row(t('table.rows'), rows));
    this.open(t('table.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => insertTable(this.ui, v, Math.round(num(rows.value)) || 1, Math.round(num(cols.value)) || 1) },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 320 });
  }

  hyperlink(v: DocView) {
    const st = v.view.state;
    const link = st.selection.$from.marks().find((m) => m.type === schema.marks.link);
    const body = h('div', 'form-grid');
    const text = input('text', st.doc.textBetween(st.selection.from, st.selection.to, ' '));
    const addr = input('text', link ? (link.attrs.href || (link.attrs.anchor ? '#' + link.attrs.anchor : '')) : 'https://');
    body.append(row(t('link.text'), text), row(t('link.address'), addr));
    const bms = v.ctx.wd.bookmarks.map((b) => b.name).filter((n) => !n.startsWith('_'));
    if (bms.length) {
      const s = document.createElement('select');
      s.innerHTML = `<option value="">${getLang() === 'tr' ? '— Bu belgedeki yer —' : '— Place in this document —'}</option>` + bms.map((b) => `<option>${esc(b)}</option>`).join('');
      s.addEventListener('change', () => { if (s.value) addr.value = '#' + s.value; });
      body.append(row('', s));
    }
    const buttons: Button[] = [
      { label: t('btn.ok'), primary: true, onClick: () => {
        const a = addr.value.trim();
        if (!a) return;
        const named: Record<string, any> = { Anchor: omGet(this.sel, 'Range'), TextToDisplay: text.value || a };
        if (a.startsWith('#')) named.SubAddress = a.slice(1); else named.Address = a;
        omCall(this.ui.app.docObj(v.ctx), 'Hyperlinks.Add', [], named);
      } },
    ];
    if (link) buttons.push({ label: t('link.remove'), onClick: () => this.ui.command('link.remove') });
    buttons.push({ label: t('btn.cancel'), cancel: true });
    this.open(t('link.title'), body, buttons, { width: 480 });
  }

  bookmark(v: DocView) {
    const body = h('div', 'form-grid');
    const name = input('text', '');
    const list = document.createElement('select');
    list.size = 8;
    list.className = 'listbox';
    const refill = () => {
      list.innerHTML = v.ctx.wd.bookmarks.filter((b) => !b.name.startsWith('_')).map((b) => `<option>${esc(b.name)}</option>`).join('');
    };
    refill();
    list.addEventListener('change', () => { name.value = list.value; });
    body.append(row(t('bookmark.name'), name), list);
    const doc = this.ui.app.docObj(v.ctx);
    this.open(t('bookmark.title'), body, [
      { label: t('btn.insert'), primary: true, onClick: () => { if (!/^[A-Za-z_À-ɏ][\wÀ-ɏ]*$/.test(name.value)) return false; omCall(doc, 'Bookmarks.Add', [name.value, omGet(this.sel, 'Range')]); } },
      { label: t('btn.delete'), onClick: () => { if (list.value) { try { omCall(omCall(doc, 'Bookmarks', [list.value]), 'Delete'); } catch { /* ignore */ } refill(); } return false; } },
      { label: t('btn.go'), onClick: () => { if (list.value) this.ui.command('goto.bookmark:' + list.value); } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 420 });
  }

  dateTime(_v: DocView) {
    const tr = getLang() === 'tr';
    const formats = tr
      ? ['dd.MM.yyyy', 'd MMMM yyyy', 'd MMMM yyyy dddd', 'dd.MM.yy', 'yyyy-MM-dd', 'MMMM yy', 'dd.MM.yyyy HH:mm', 'HH:mm', 'HH:mm:ss']
      : ['M/d/yyyy', 'dddd, MMMM d, yyyy', 'MMMM d, yyyy', 'M/d/yy', 'yyyy-MM-dd', 'd-MMM-yy', 'MMMM yy', 'M/d/yyyy h:mm am/pm', 'h:mm am/pm', 'HH:mm'];
    const body = h('div', 'form-grid');
    const list = document.createElement('select');
    list.size = 9;
    list.className = 'listbox';
    const now = new Date();
    for (const f of formats) {
      const o = document.createElement('option');
      o.value = f;
      o.textContent = formatDate(now, f, tr);
      list.append(o);
    }
    list.selectedIndex = 0;
    const upd = checkbox(t('date.update'), false);
    body.append(list, upd.label);
    this.open(t('date.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => { omCall(this.sel, 'InsertDateTime', [list.value || formats[0], upd.input.checked]); } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 360 });
  }

  field(v: DocView) {
    const body = h('div', 'form-grid');
    const codes = ['PAGE', 'NUMPAGES', 'DATE \\@ "dd.MM.yyyy"', 'TIME', 'AUTHOR', 'TITLE', 'FILENAME', 'NUMWORDS', 'CREATEDATE', 'SAVEDATE', 'USERNAME', 'DOCPROPERTY Company', 'DOCVARIABLE Name', 'REF Bookmark', 'SEQ Figure \\* ARABIC', 'IF 1 = 1 "Yes" "No"'];
    const list = document.createElement('select');
    list.size = 8;
    list.className = 'listbox';
    list.innerHTML = codes.map((c) => `<option>${esc(c)}</option>`).join('');
    const code = input('text', 'PAGE');
    list.addEventListener('change', () => { code.value = list.value; });
    body.append(list, row(t('field.code'), code));
    this.open(t('field.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        if (!code.value.trim()) return false;
        omCall(this.ui.app.docObj(v.ctx), 'Fields.Add', [omGet(this.sel, 'Range'), -1, code.value.trim(), true]);
        v.redrawPages();
      } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 420 });
  }

  symbol(_v: DocView) {
    const sets = 'çÇğĞıİöÖşŞüÜâÂîÎûÛ©®™§¶†‡•…–—‘’“”«»‹›€£¥¢$₺°±×÷≈≠≤≥∞√∑∏∫∂∆∇∈∉∩∪⊂⊃∧∨¬∀∃αβγδεζηθλμπρστφχψωΩΣΠΔΓ←↑→↓↔↕⇐⇒⇔½¼¾⅓⅔¹²³ⁿ✓✗★☆♠♣♥♦☺☹☎✉✂✈☀☁☂❄♪♫';
    const body = h('div', 'symbol-grid');
    let picked = '';
    const preview = h('div', 'symbol-preview');
    for (const ch of Array.from(sets)) {
      const b = document.createElement('button');
      b.textContent = ch;
      b.title = 'U+' + ch.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0');
      b.addEventListener('click', () => { picked = ch; preview.textContent = `${ch}  ${b.title}`; body.querySelectorAll('.on').forEach((x) => x.classList.remove('on')); b.classList.add('on'); });
      b.addEventListener('dblclick', () => { omCall(this.sel, 'TypeText', [ch]); });
      body.append(b);
    }
    const wrap = h('div', '');
    wrap.append(body, preview);
    this.open(t('symbol.title'), wrap, [
      { label: t('btn.insert'), primary: true, onClick: () => { if (picked) omCall(this.sel, 'TypeText', [picked]); return false; } },
      { label: t('btn.close'), cancel: true },
    ], { width: 520 });
  }

  wordCount(v: DocView) {
    const d = this.ui.app.docObj(v.ctx);
    const stat = (n: number) => { try { return omCall(d, 'ComputeStatistics', [n]); } catch { return '—'; } };
    const body = h('div', 'stats');
    const rows: [string, any][] = [[t('wc.pages'), stat(2)], [t('wc.words'), stat(0)], [t('wc.chars'), stat(3)], [t('wc.charsSp'), stat(5)], [t('wc.paras'), stat(4)], [t('wc.lines'), stat(1)]];
    body.innerHTML = '<table>' + rows.map(([a, b]) => `<tr><td>${esc(a)}</td><td>${esc(String(b))}</td></tr>`).join('') + '</table>';
    this.open(t('wordCount.title'), body, [{ label: t('btn.close'), primary: true, cancel: true }], { width: 340 });
  }

  properties(v: DocView) {
    const wd = v.ctx.wd;
    const body = h('div', 'form-grid');
    const fields: [keyof typeof wd.props, string][] = [['title', 'props.title2'], ['subject', 'props.subject'], ['creator', 'props.author'], ['keywords', 'props.keywords'], ['description', 'props.comments'], ['company', 'props.company'], ['category', 'props.category']];
    const inputs = new Map<string, HTMLInputElement>();
    for (const [k, label] of fields) { const i = input('text', (wd.props as any)[k] ?? ''); inputs.set(k, i); body.append(row(t(label), i)); }
    const info = h('div', 'props-info');
    info.textContent = `${t('props.file')}: ${wd.filePath ?? '—'}\n${t('props.format')}: ${wd.sourceFormat.toUpperCase()}\n${t('props.template')}: ${wd.attachedTemplate}`;
    body.append(info);
    this.open(t('props.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        for (const [k] of fields) { const val = inputs.get(k)!.value; if (((wd.props as any)[k] ?? '') !== val) { (wd.props as any)[k] = val; v.ctx.saved = false; } }
        this.ui.windowChanged(v.ctx);
      } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 480 });
  }

  // ------------------------------------------------------------------ find & replace

  findReplace(v: DocView, replace: boolean) {
    const body = h('div', 'form-grid find-dlg');
    const st = v.view.state;
    const what = input('text', st.selection.empty ? (this.lastFind ?? '') : st.doc.textBetween(st.selection.from, st.selection.to, ' ').slice(0, 255));
    const withIn = input('text', this.lastReplace ?? '');
    const matchCase = checkbox(t('find.case'), false);
    const whole = checkbox(t('find.whole'), false);
    const wild = checkbox(t('find.wild'), false);
    body.append(row(t('find.what'), what));
    const repRow = row(t('find.with'), withIn);
    body.append(repRow, matchCase.label, whole.label, wild.label);
    repRow.hidden = !replace;
    const status = h('div', 'find-status');
    body.append(status);
    const doc = this.ui.app.docObj(v.ctx);
    const exec = (findIn: any, replaceMode: number, wrap: number) => {
      this.lastFind = what.value; this.lastReplace = withIn.value;
      const f = omGet(findIn, 'Find');
      omCall(f, 'ClearFormatting');
      return omCall(f, 'Execute', [what.value, matchCase.input.checked, whole.input.checked, wild.input.checked, false, false, true, wrap, false, withIn.value, replaceMode]);
    };
    const findNext = () => {
      status.textContent = '';
      if (!what.value) return false;
      const found = exec(this.sel, 0, 1);
      if (!found) status.textContent = t('find.notFound');
      else v.view.dispatch(v.view.state.tr.scrollIntoView());
      return false;
    };
    const buttons: Button[] = [{ label: t('btn.findNext'), primary: true, onClick: findNext }];
    if (replace) {
      buttons.push({ label: t('btn.replace'), onClick: () => {
        if (!what.value) return false;
        const s = v.view.state;
        const cur = s.doc.textBetween(s.selection.from, s.selection.to, ' ');
        const same = matchCase.input.checked ? cur === what.value : cur.toLowerCase() === what.value.toLowerCase();
        if (same && !wild.input.checked) omCall(this.sel, 'TypeText', [withIn.value]);
        return findNext();
      } });
      buttons.push({ label: t('btn.replaceAll'), onClick: () => {
        if (!what.value) return false;
        let count = -1;
        if (!wild.input.checked) {
          const text = v.view.state.doc.textBetween(0, v.view.state.doc.content.size, '\n', ' ');
          const esc2 = what.value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
          const re = new RegExp(whole.input.checked ? `(?<![\\p{L}\\p{N}_])${esc2}(?![\\p{L}\\p{N}_])` : esc2, matchCase.input.checked ? 'gu' : 'giu');
          count = (text.match(re) || []).length;
        }
        exec(omGet(doc, 'Content'), 2, 0);
        status.textContent = count >= 0 ? t('find.replaced', count) : '✓';
        return false;
      } });
    }
    buttons.push({ label: t('btn.close'), cancel: true });
    this.open(t('find.title'), body, buttons, { width: 480, modal: false, className: 'find-dialog' });
  }
  private lastFind: string | null = null;
  private lastReplace: string | null = null;

  // ------------------------------------------------------------------ Font / Paragraph / Page Setup

  font(v: DocView) {
    const s = this.sel;
    const f = omGet(s, 'Font');
    const get = (p: string) => { try { return omGet(f, p); } catch { return null; } };
    const body = h('div', 'font-dlg');
    const name = input('text', String(get('Name') ?? ''));
    name.setAttribute('list', 'nw-fonts');
    const bold = get('Bold'), italic = get('Italic');
    const style = document.createElement('select');
    const styles = [[t('font.regular'), 0, 0], [t('btn.italic'), 0, 1], [t('btn.bold'), 1, 0], [`${t('btn.bold')} ${t('btn.italic')}`, 1, 1]] as const;
    style.innerHTML = styles.map((x, i) => `<option value="${i}">${esc(x[0])}</option>`).join('');
    style.value = String((bold && bold !== UNDEF ? 2 : 0) + (italic && italic !== UNDEF ? 1 : 0));
    const size = input('text', get('Size') === UNDEF ? '' : fmtNum(get('Size')));
    size.setAttribute('list', 'nw-sizes');
    const colorVal = get('Color');
    const color = input('color', wdColorToHex(colorVal));
    const underline = document.createElement('select');
    const uls: [number, string][] = [[0, t('font.none')], [1, '———'], [2, getLang() === 'tr' ? 'Yalnızca sözcükler' : 'Words only'], [3, '═══'], [4, '·······'], [7, '- - - -'], [11, '〰〰']];
    underline.innerHTML = uls.map(([v2, l]) => `<option value="${v2}">${esc(l)}</option>`).join('');
    const ulv = get('Underline');
    underline.value = String(ulv === UNDEF ? 0 : ulv ?? 0);
    const fx = (label: string, prop: string) => { const c = checkbox(label, !!get(prop) && get(prop) !== UNDEF); c.input.dataset.prop = prop; return c; };
    const effects = [fx(t('btn.strike'), 'StrikeThrough'), fx(t('font.dstrike'), 'DoubleStrikeThrough'), fx(t('btn.sup'), 'Superscript'), fx(t('btn.sub'), 'Subscript'),
      fx(t('font.smallCaps'), 'SmallCaps'), fx(t('font.caps'), 'AllCaps'), fx(t('font.hidden'), 'Hidden')];
    const spacing = input('text', fmtNum(get('Spacing') === UNDEF ? 0 : get('Spacing') ?? 0));
    const preview = h('div', 'font-preview');
    preview.textContent = v.view.state.selection.empty ? 'AaBbÇçĞğ' : v.view.state.doc.textBetween(v.view.state.selection.from, Math.min(v.view.state.selection.to, v.view.state.selection.from + 60), ' ') || 'AaBbÇçĞğ';
    const upd = () => {
      const sx = styles[+style.value];
      preview.style.fontFamily = `"${name.value}"`;
      preview.style.fontWeight = sx[1] ? 'bold' : 'normal';
      preview.style.fontStyle = sx[2] ? 'italic' : 'normal';
      preview.style.fontSize = `${Math.min(48, num(size.value) || 11)}pt`;
      preview.style.color = color.value;
      preview.style.textDecoration = [underline.value !== '0' ? 'underline' : '', effects[0].input.checked || effects[1].input.checked ? 'line-through' : ''].join(' ');
      preview.style.fontVariant = effects[4].input.checked ? 'small-caps' : 'normal';
      preview.style.textTransform = effects[5].input.checked ? 'uppercase' : 'none';
    };
    const top = h('div', 'font-top');
    top.append(col(t('font'), name), col(t('font.style'), style), col(t('size'), size));
    const mid = h('div', 'font-top');
    mid.append(col(t('btn.color'), color), col(t('font.underlineStyle'), underline), col(t('font.spacing'), spacing));
    const fxBox = h('fieldset', 'fx');
    fxBox.innerHTML = `<legend>${t('font.effects')}</legend>`;
    effects.forEach((e) => fxBox.append(e.label));
    body.append(top, mid, fxBox, preview);
    body.addEventListener('input', upd);
    body.addEventListener('change', upd);
    upd();
    let colorTouched = false;
    color.addEventListener('input', () => { colorTouched = true; });
    this.open(t('font.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        const ff = omGet(this.sel, 'Font');
        if (name.value.trim()) omLet(ff, 'Name', name.value.trim());
        const sx = styles[+style.value];
        omLet(ff, 'Bold', sx[1] ? -1 : 0);
        omLet(ff, 'Italic', sx[2] ? -1 : 0);
        const n = num(size.value);
        if (n > 0) omLet(ff, 'Size', Math.round(n * 2) / 2);
        if (colorTouched) omLet(ff, 'Color', hexToWd(color.value.slice(1)));
        omLet(ff, 'Underline', +underline.value);
        for (const e of effects) {
          const prop = e.input.dataset.prop!;
          const was = !!get(prop) && get(prop) !== UNDEF;
          if (was !== e.input.checked) omLet(ff, prop, e.input.checked ? -1 : 0);
        }
        const spc = num(spacing.value);
        if (!isNaN(spc)) omLet(ff, 'Spacing', spc);
      } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 520 });
  }

  paragraph(_v: DocView) {
    const pf = omGet(this.sel, 'ParagraphFormat');
    const get = (p: string) => { try { const x = omGet(pf, p); return x === UNDEF ? null : x; } catch { return null; } };
    const body = h('div', 'para-dlg');
    const align = document.createElement('select');
    align.innerHTML = [[0, t('btn.alignLeft')], [1, t('btn.center')], [2, t('btn.alignRight')], [3, t('btn.justify')]].map(([a, l]) => `<option value="${a}">${esc(String(l))}</option>`).join('');
    align.value = String(get('Alignment') ?? 0);
    const left = input('text', fmtNum(get('LeftIndent') ?? 0));
    const right = input('text', fmtNum(get('RightIndent') ?? 0));
    const fi = get('FirstLineIndent') ?? 0;
    const special = document.createElement('select');
    special.innerHTML = `<option value="none">${t('font.none')}</option><option value="first">${t('para.firstLine')}</option><option value="hanging">${t('para.hanging')}</option>`;
    special.value = fi > 0 ? 'first' : fi < 0 ? 'hanging' : 'none';
    const by = input('text', fmtNum(Math.abs(fi)));
    const before = input('text', fmtNum(get('SpaceBefore') ?? 0));
    const after = input('text', fmtNum(get('SpaceAfter') ?? 0));
    const rule = document.createElement('select');
    rule.innerHTML = [[0, t('para.single')], [1, t('para.onehalf')], [2, t('para.double')], [3, t('para.atLeast')], [4, t('para.exactly')], [5, t('para.multiple')]].map(([a, l]) => `<option value="${a}">${esc(String(l))}</option>`).join('');
    rule.value = String(get('LineSpacingRule') ?? 0);
    const ls = get('LineSpacing') ?? 12;
    const at = input('text', fmtNum(+rule.value === 5 ? ls / 12 : ls));
    const keepNext = checkbox(t('para.keepNext'), !!get('KeepWithNext'));
    const keepLines = checkbox(t('para.keepLines'), !!get('KeepTogether'));
    const pbb = checkbox(t('para.pageBreakBefore'), !!get('PageBreakBefore'));
    const sec1 = h('fieldset', ''); sec1.innerHTML = `<legend>${t('para.align')}</legend>`; sec1.append(row(t('para.align'), align));
    const sec2 = h('fieldset', 'grid2'); sec2.innerHTML = `<legend>${t('grp.indent')}</legend>`; sec2.append(row(t('para.left'), left), row(t('para.right'), right), row(t('para.special'), special), row(t('para.by'), by));
    const sec3 = h('fieldset', 'grid2'); sec3.innerHTML = `<legend>${t('grp.spacing')}</legend>`; sec3.append(row(t('para.before'), before), row(t('para.after'), after), row(t('para.lineSpacing'), rule), row(t('para.at'), at));
    const sec4 = h('fieldset', ''); sec4.innerHTML = `<legend>${getLang() === 'tr' ? 'Satır ve Sayfa Sonları' : 'Line and Page Breaks'}</legend>`; sec4.append(keepNext.label, keepLines.label, pbb.label);
    body.append(sec1, sec2, sec3, sec4);
    this.open(t('para.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        const p = omGet(this.sel, 'ParagraphFormat');
        omLet(p, 'Alignment', +align.value);
        omLet(p, 'LeftIndent', num(left.value) || 0);
        omLet(p, 'RightIndent', num(right.value) || 0);
        const b = num(by.value) || 0;
        omLet(p, 'FirstLineIndent', special.value === 'first' ? b : special.value === 'hanging' ? -b : 0);
        omLet(p, 'SpaceBefore', num(before.value) || 0);
        omLet(p, 'SpaceAfter', num(after.value) || 0);
        const r = +rule.value;
        omLet(p, 'LineSpacingRule', r);
        if (r >= 3) omLet(p, 'LineSpacing', r === 5 ? (num(at.value) || 1) * 12 : num(at.value) || 12);
        omLet(p, 'KeepWithNext', keepNext.input.checked);
        omLet(p, 'KeepTogether', keepLines.input.checked);
        omLet(p, 'PageBreakBefore', pbb.input.checked);
      } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 560 });
  }

  pageSetup(v: DocView) {
    const wd = v.ctx.wd;
    const sec = wd.section;
    const body = h('div', 'page-dlg');
    const top = input('text', cm(sec.marginTop)), bottom = input('text', cm(sec.marginBottom)), left = input('text', cm(sec.marginLeft)), right = input('text', cm(sec.marginRight));
    const hd = input('text', cm(sec.header || 708)), fd = input('text', cm(sec.footer || 708));
    const paper = document.createElement('select');
    const land = sec.pageWidth > sec.pageHeight;
    const cur = Object.entries(PAGE_SIZES).find(([, [w, hh]]) => Math.abs((land ? hh : w) - sec.pageWidth) < 30 && Math.abs((land ? w : hh) - sec.pageHeight) < 30)?.[0] ?? 'custom';
    paper.innerHTML = Object.keys(PAGE_SIZES).map((k) => `<option value="${k}">${k}</option>`).join('') + `<option value="custom">${t('page.custom')}</option>`;
    paper.value = cur;
    const pw = input('text', cm(sec.pageWidth)), ph = input('text', cm(sec.pageHeight));
    const orient = document.createElement('select');
    orient.innerHTML = `<option value="portrait">${t('btn.portrait')}</option><option value="landscape">${t('btn.landscape')}</option>`;
    orient.value = land ? 'landscape' : 'portrait';
    const sync = () => {
      const sz = PAGE_SIZES[paper.value];
      if (sz) { const [w, hh] = orient.value === 'landscape' ? [sz[1], sz[0]] : sz; pw.value = cm(w); ph.value = cm(hh); }
    };
    paper.addEventListener('change', sync);
    orient.addEventListener('change', () => { if (paper.value === 'custom') { const a = pw.value; pw.value = ph.value; ph.value = a; } else sync(); });
    const first = checkbox(t('header.first'), sec.titlePg);
    const oddEven = checkbox(t('header.oddEven'), wd.settings.evenAndOddHeaders);
    const m = h('fieldset', 'grid2'); m.innerHTML = `<legend>${t('page.margins')}</legend>`; m.append(row(t('page.top'), top), row(t('page.bottom'), bottom), row(t('page.left'), left), row(t('page.right'), right));
    const p = h('fieldset', 'grid2'); p.innerHTML = `<legend>${t('page.paper')}</legend>`; p.append(row(t('page.paper'), paper), row(t('btn.orientation'), orient), row(t('page.width'), pw), row(t('page.height'), ph));
    const l = h('fieldset', 'grid2'); l.innerHTML = `<legend>${t('grp.headerFooter')}</legend>`; l.append(row(t('page.headerDist'), hd), row(t('page.footerDist'), fd), first.label, oddEven.label);
    body.append(m, p, l);
    this.open(t('page.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        const val = (i: HTMLInputElement, def: number) => { const x = fromCm(i.value); return isNaN(x) ? def : Math.max(0, x); };
        sec.marginTop = val(top, sec.marginTop); sec.marginBottom = val(bottom, sec.marginBottom);
        sec.marginLeft = val(left, sec.marginLeft); sec.marginRight = val(right, sec.marginRight);
        sec.header = val(hd, sec.header); sec.footer = val(fd, sec.footer);
        sec.pageWidth = Math.max(1440, val(pw, sec.pageWidth)); sec.pageHeight = Math.max(1440, val(ph, sec.pageHeight));
        sec.orientation = sec.pageWidth > sec.pageHeight ? 'landscape' : 'portrait';
        sec.titlePg = first.input.checked;
        wd.settings.evenAndOddHeaders = oddEven.input.checked;
        v.ctx.saved = false;
        v.applyStyles(true);
        this.ui.windowChanged(v.ctx);
      } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 560 });
  }

  // ------------------------------------------------------------------ styles

  styles(v: DocView) {
    const wd = v.ctx.wd;
    const body = h('div', 'styles-dlg');
    const list = document.createElement('select');
    list.size = 14;
    list.className = 'listbox';
    const label = (s: StyleDef) => BUILTIN_LOCAL_NAMES[s.name.toLowerCase()]?.[getLang()] ?? s.name;
    const refill = () => {
      const all = [...wd.styles.styles.values()].filter((s) => (s.type === 'paragraph' || s.type === 'character') && !s.hidden)
        .sort((a, b) => label(a).localeCompare(label(b), getLang()));
      list.innerHTML = all.map((s) => `<option value="${esc(s.id)}">${esc(label(s))}${s.type === 'character' ? ' (a)' : ' ¶'}</option>`).join('');
      list.value = v.view.state.selection.$from.parent.attrs.styleId || wd.styles.defaultParagraphStyleId();
    };
    refill();
    body.append(list);
    const dlg = this.open(t('styles.title'), body, [
      { label: t('styles.apply'), primary: true, onClick: () => { if (list.value) this.ui.command('style:' + list.value); } },
      { label: t('styles.modify'), onClick: () => { const s = wd.styles.get(list.value); if (s) this.editStyle(v, s, refill); return false; } },
      { label: t('styles.new'), onClick: () => { this.editStyle(v, null, refill); return false; } },
      { label: t('btn.close'), cancel: true },
    ], { width: 380 });
    list.addEventListener('dblclick', () => { if (list.value) { this.ui.command('style:' + list.value); dlg.close(); } });
  }

  private editStyle(v: DocView, s: StyleDef | null, done: () => void) {
    const wd = v.ctx.wd;
    const isNew = !s;
    const run: any = s ? { ...wd.styles.resolveRun(s.type === 'paragraph' ? s.id : null, s.type === 'character' ? s.id : null) } : {};
    const para: any = s ? wd.styles.resolvePara(s.id) : {};
    const body = h('div', 'form-grid');
    const name = input('text', s?.name ?? (getLang() === 'tr' ? 'Stil1' : 'Style1'));
    name.disabled = !!s?.builtIn;
    const basedOn = document.createElement('select');
    basedOn.innerHTML = `<option value="">${t('font.none')}</option>` + [...wd.styles.styles.values()].filter((x) => x.type === 'paragraph').map((x) => `<option value="${esc(x.id)}">${esc(x.name)}</option>`).join('');
    basedOn.value = s?.basedOn ?? (isNew ? wd.styles.defaultParagraphStyleId() : '');
    const font = input('text', run.font ?? ''); font.setAttribute('list', 'nw-fonts');
    const size = input('text', run.size ? fmtNum(run.size) : '');
    const bold = checkbox(t('btn.bold'), !!run.bold), italic = checkbox(t('btn.italic'), !!run.italic), ul = checkbox(t('btn.underline'), !!run.underline && run.underline !== 'none');
    const color = input('color', '#' + (run.color && run.color !== 'auto' ? run.color : '000000'));
    const align = document.createElement('select');
    align.innerHTML = `<option value="">—</option><option value="left">${t('btn.alignLeft')}</option><option value="center">${t('btn.center')}</option><option value="right">${t('btn.alignRight')}</option><option value="justify">${t('btn.justify')}</option>`;
    align.value = para.align ?? '';
    const before = input('text', fmtNum((para.spBefore ?? 0) / 20)), after = input('text', fmtNum((para.spAfter ?? 0) / 20));
    const fromSel = checkbox(t('styles.fromSelection'), false);
    body.append(row(t('styles.name'), name), row(t('styles.basedOn'), basedOn), row(t('font'), font), row(t('size'), size), bold.label, italic.label, ul.label, row(t('btn.color'), color),
      row(t('para.align'), align), row(t('para.before'), before), row(t('para.after'), after));
    if (isNew) body.append(fromSel.label);
    this.open(isNew ? t('styles.new') : t('styles.modify'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        let def = s;
        if (!def) {
          const id = name.value.replace(/[^\p{L}\p{N}]/gu, '') || 'Style' + Date.now();
          if (wd.styles.get(id)) return false;
          def = { id, name: name.value, type: 'paragraph', basedOn: basedOn.value || null, next: id, pPr: {}, rPr: {}, quick: true, uiPriority: 50 };
          wd.styles.styles.set(id, def);
          if (fromSel.input.checked) {
            const f = omGet(this.sel, 'Font');
            def.rPr.font = omGet(f, 'Name'); def.rPr.size = omGet(f, 'Size'); def.rPr.bold = !!omGet(f, 'Bold'); def.rPr.italic = !!omGet(f, 'Italic');
          }
        } else if (!def.builtIn) def.name = name.value;
        def.basedOn = basedOn.value || null;
        if (!fromSel.input.checked) {
          if (font.value.trim()) def.rPr.font = font.value.trim();
          const n = num(size.value); if (n > 0) def.rPr.size = n;
          def.rPr.bold = bold.input.checked; def.rPr.italic = italic.input.checked;
          def.rPr.underline = ul.input.checked ? 'single' : 'none';
          def.rPr.color = color.value.slice(1).toUpperCase() === '000000' ? (def.rPr.color === undefined ? undefined : 'auto') : color.value.slice(1).toUpperCase();
          if (def.rPr.color === undefined) delete def.rPr.color;
        }
        if (def.type === 'paragraph') {
          if (align.value) def.pPr.align = align.value as any; else delete def.pPr.align;
          const b = num(before.value), a = num(after.value);
          if (!isNaN(b)) def.pPr.spBefore = Math.round(b * 20);
          if (!isNaN(a)) def.pPr.spAfter = Math.round(a * 20);
        }
        v.ctx.saved = false;
        v.applyStyles(true);
        this.ui.updateAll();
        done();
      } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 440 });
  }

  // ------------------------------------------------------------------ macros

  macros() {
    const app = this.ui.app;
    const ctx = app.active;
    const body = h('div', 'macros-dlg');
    const name = input('text', '');
    const list = document.createElement('select');
    list.size = 12;
    list.className = 'listbox';
    const where = document.createElement('select');
    const projects: { key: string; label: string }[] = [{ key: 'all', label: t('allProjects') }, { key: 'normal', label: 'Normal.dotm' }];
    if (ctx) projects.push({ key: 'doc', label: app.docObj(ctx).name });
    where.innerHTML = projects.map((p) => `<option value="${p.key}">${esc(p.label)}</option>`).join('');
    const desc = h('div', 'macro-desc');
    let macros: { module: string; name: string; project: string }[] = [];
    const normalName = app.normal?.vba?.name || 'Normal';
    const refill = () => {
      macros = app.listMacros(ctx);
      const filt = macros.filter((m) => where.value === 'all' || (where.value === 'normal' ? m.project === normalName : m.project !== normalName));
      list.innerHTML = filt.length ? filt.map((m) => `<option value="${esc(`${m.project}.${m.module}.${m.name}`)}">${esc(m.name)}</option>`).join('') : '';
      if (!filt.length) desc.textContent = t('noMacros');
      else { desc.textContent = ''; list.selectedIndex = 0; name.value = filt[0].name; showDesc(); }
    };
    const showDesc = () => {
      const m = macros.find((x) => `${x.project}.${x.module}.${x.name}` === list.value);
      desc.textContent = m ? `${m.project} › ${m.module} › ${m.name}` : '';
    };
    list.addEventListener('change', () => { const opt = list.selectedOptions[0]; if (opt) name.value = opt.textContent || ''; showDesc(); });
    where.addEventListener('change', refill);
    body.append(row(t('macroName'), name), list, row(t('macrosIn'), where), row(t('description'), desc));
    refill();
    const target = () => {
      const opt = list.selectedOptions[0];
      if (opt && opt.textContent === name.value) return list.value;
      return name.value.trim();
    };
    const dlg = this.open(t('btn.macros'), body, [
      { label: t('btn.run'), primary: true, onClick: () => { const n = target(); if (!n) return false; setTimeout(() => this.ui.runMacro(n), 0); } },
      { label: t('btn.edit'), onClick: () => { const n = target(); this.ui.vbe.open(ctx ?? undefined); if (n) this.ui.vbe.gotoProc(n); } },
      { label: t('btn.create'), onClick: () => {
        const n = name.value.trim();
        if (!/^[A-Za-zÀ-ɏ][\wÀ-ɏ]*$/.test(n)) return false;
        const wd = where.value === 'normal' || !ctx ? app.normal! : ctx.wd;
        this.ui.vbe.createMacro(wd, n);
      } },
      { label: t('btn.delete'), onClick: () => {
        const n = target();
        const m = macros.find((x) => `${x.project}.${x.module}.${x.name}` === n);
        if (!m) return false;
        if (sendSync<number>('msgbox', (getLang() === 'tr' ? `"${m.name}" makrosu silinsin mi?` : `Do you want to delete macro "${m.name}"?`), 4 + 32, 'NewWord') !== 6) return false;
        this.ui.vbe.deleteProc(m.project === normalName ? app.normal! : ctx!.wd, m.module, m.name);
        refill();
        return false;
      } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 460 });
    list.addEventListener('dblclick', () => { const n = target(); if (n) { dlg.close(); setTimeout(() => this.ui.runMacro(n), 0); } });
  }

  templates(v: DocView) {
    const wd = v.ctx.wd;
    const body = h('div', 'form-grid');
    const tpl = input('text', wd.attachedTemplate);
    const browse = document.createElement('button');
    browse.textContent = t('btn.attach');
    browse.addEventListener('click', () => {
      const f = sendSync<string[] | null>('file-dialog', { kind: 'open', nativeFilters: [{ name: t('templates.title'), extensions: ['dotm', 'dotx', 'dot'] }] });
      if (f?.length) tpl.value = f[0];
    });
    const r = row(t('templates.attached'), tpl);
    r.append(browse);
    body.append(r);
    this.open(t('templates.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        const val = tpl.value.trim() || 'Normal.dotm';
        if (val !== wd.attachedTemplate) { wd.attachedTemplate = /normal(\.dotm)?$/i.test(path.basename(val)) ? this.ui.app.normalPath : val; v.ctx.saved = false; this.ui.app.invalidateMacros(v.ctx); }
      } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 520 });
  }

  trust() {
    const s = this.ui.settings;
    const body = h('div', 'radio-col');
    const opts: [Settings['macroPolicy'], string][] = [['disableAll', t('trust.disableAll')], ['prompt', t('trust.prompt')], ['enableAll', t('trust.enableAll')]];
    let policy = s.macroPolicy;
    for (const [k, label] of opts) {
      const r = radio('policy', label, s.macroPolicy === k);
      r.input.addEventListener('change', () => { policy = k; });
      body.append(r.label);
    }
    const rem = checkbox(t('trust.trustedDocs'), s.rememberTrusted);
    const clear = document.createElement('button');
    clear.textContent = t('trust.clear') + ` (${s.trustedDocs.length})`;
    clear.addEventListener('click', () => { s.trustedDocs = []; clear.textContent = t('trust.clear') + ' (0)'; this.ui.saveSettings(); });
    body.append(document.createElement('hr'), rem.label, clear);
    this.open(t('trust.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => { s.macroPolicy = policy; s.rememberTrusted = rem.input.checked; this.ui.saveSettings(); } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 520 });
  }

  options() {
    const s = this.ui.settings;
    const body = h('div', 'form-grid');
    const lang = document.createElement('select');
    lang.innerHTML = '<option value="tr">Türkçe</option><option value="en">English</option>';
    lang.value = this.ui.lang;
    const user = input('text', s.userName ?? this.ui.info.userName);
    const ini = input('text', s.initials ?? '');
    const note = h('div', 'hint');
    note.textContent = t('options.restart');
    body.append(row(t('options.lang'), lang), row(t('options.userName'), user), row(t('options.initials'), ini), note);
    this.open(t('options.title'), body, [
      { label: t('btn.ok'), primary: true, onClick: () => {
        s.userName = user.value; s.initials = ini.value;
        this.ui.app.userNameOverride = user.value || null;
        this.ui.app.userInitials = ini.value;
        this.ui.saveSettings();
        if (lang.value !== this.ui.lang) this.ui.setLanguage(lang.value as any);
      } },
      { label: t('btn.cancel'), cancel: true },
    ], { width: 440 });
  }
}

type Settings = UI['settings'];

// ------------------------------------------------------------------ small DOM helpers

function h(tag: string, cls: string): HTMLElement { const e = document.createElement(tag); if (cls) e.className = cls; return e; }
function input(type: string, value: string): HTMLInputElement { const i = document.createElement('input'); i.type = type; i.value = value; return i; }
function row(label: string, control: HTMLElement): HTMLElement {
  const r = h('label', 'frow');
  const s = document.createElement('span');
  s.textContent = label;
  r.append(s, control);
  return r;
}
function col(label: string, control: HTMLElement): HTMLElement {
  const r = h('label', 'fcol');
  const s = document.createElement('span');
  s.textContent = label;
  r.append(s, control);
  return r;
}
function checkbox(label: string, checked: boolean) {
  const l = h('label', 'fcheck');
  const i = document.createElement('input');
  i.type = 'checkbox';
  i.checked = checked;
  const s = document.createElement('span');
  s.textContent = label;
  l.append(i, s);
  return { label: l, input: i };
}
function radio(name: string, label: string, checked: boolean) {
  const l = h('label', 'fcheck');
  const i = document.createElement('input');
  i.type = 'radio'; i.name = name; i.checked = checked;
  const s = document.createElement('span');
  s.textContent = label;
  l.append(i, s);
  return { label: l, input: i };
}
function esc(s: string) { return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]!)); }
function wdColorToHex(v: any): string {
  const n = Number(v);
  if (!isFinite(n) || n < 0 || n === UNDEF) return '#000000';
  const r = n & 255, g = (n >> 8) & 255, b = (n >> 16) & 255;
  return '#' + [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join('');
}
function hexToWd(hex: string) { const n = parseInt(hex, 16); return ((n >> 16) & 255) + (((n >> 8) & 255) << 8) + ((n & 255) << 16); }

const TR_MONTHS = ['Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran', 'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'];
const EN_MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const TR_DAYS = ['Pazar', 'Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Cumartesi'];
const EN_DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
/** Preview of a Word date picture (the object model formats the inserted text). */
function formatDate(d: Date, pic: string, tr: boolean): string {
  const months = tr ? TR_MONTHS : EN_MONTHS, days = tr ? TR_DAYS : EN_DAYS;
  const p2 = (n: number) => String(n).padStart(2, '0');
  const h12 = d.getHours() % 12 || 12;
  return pic.replace(/dddd|MMMM|MMM|yyyy|yy|dd|d|MM|M|HH|H|hh|h|mm|ss|am\/pm/g, (tok) => {
    switch (tok) {
      case 'dddd': return days[d.getDay()];
      case 'MMMM': return months[d.getMonth()];
      case 'MMM': return months[d.getMonth()].slice(0, 3);
      case 'yyyy': return String(d.getFullYear());
      case 'yy': return p2(d.getFullYear() % 100);
      case 'dd': return p2(d.getDate());
      case 'd': return String(d.getDate());
      case 'MM': return p2(d.getMonth() + 1);
      case 'M': return String(d.getMonth() + 1);
      case 'HH': return p2(d.getHours());
      case 'H': return String(d.getHours());
      case 'hh': return p2(h12);
      case 'h': return String(h12);
      case 'mm': return p2(d.getMinutes());
      case 'ss': return p2(d.getSeconds());
      case 'am/pm': return d.getHours() < 12 ? 'AM' : 'PM';
    }
    return tok;
  });
}

export { SIZES, FONTS };
