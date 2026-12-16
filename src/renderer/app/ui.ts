/**
 * The application window: document tabs, ribbon, message bar, document area, status bar,
 * and the controller that connects the Word object model (WordApp) with the views.
 */
import * as fs from 'node:fs';
import * as path from 'node:path';
import { WordApp } from '../../core/om/app';
import type { DocContext } from '../../core/om/story';
import type { UserFormBase } from '../../core/om/userform';
import { WordDocument } from '../../core/model/document';
import { MacroError } from '../../core/vba/interpreter';
import { VbRuntimeError } from '../../core/vba/values';
import { readDocx } from '../../core/formats/docx/reader';
import { createFormatIO, SAVE_FORMATS, openFilters, PasswordRequiredError, DEFAULT_EXTENSION } from '../../core/formats/index';
import { formatFromExtension } from '../../core/om/app';
import { effectiveRun } from '../../core/om/format';
import { DocView, DocViewHost, twPx } from './docview';
import { createHost, listenModelessForms, describeError } from './host';
import { sendSync, send, on, appInfo, AppInfo } from './ipc';
import { t, setLang, Lang } from './i18n';
import { icon } from './icons';
import { Ribbon, RibbonState } from './ribbon';
import { runCommand } from './commands';
import { Dialogs } from './dialogs';
import { Vbe } from './vbe';
import { buildPrintHtml } from './print';
import { setCwd } from './nodefs';

export interface Settings {
  lang?: Lang;
  userName?: string;
  initials?: string;
  macroPolicy: 'prompt' | 'disableAll' | 'enableAll';
  rememberTrusted: boolean;
  trustedDocs: string[];
  recent: string[];
}

export class UI implements DocViewHost {
  info: AppInfo;
  settings: Settings;
  lang: Lang;
  app!: WordApp;
  views = new Map<DocContext, DocView>();
  active: DocView | null = null;
  modeless = new Map<number, UserFormBase>();
  normalPath: string;
  ribbon!: Ribbon;
  dialogs!: Dialogs;
  vbe!: Vbe;
  macroRunning = false;
  private blocked = new WeakSet<DocContext>();
  private warned = new WeakSet<DocContext>();
  private lastSelKey = '';
  private statusText = '';
  private wordCountTimer: any = null;
  private ribbonTimer: any = null;
  // DOM
  root!: HTMLElement;
  tabsEl!: HTMLElement;
  msgbar!: HTMLElement;
  docArea!: HTMLElement;
  navPane!: HTMLElement;
  emptyEl!: HTMLElement;
  statusLeft!: HTMLElement;
  statusMsg!: HTMLElement;
  zoomLabel!: HTMLElement;
  zoomSlider!: HTMLInputElement;
  showNav = false;

  constructor() {
    this.info = appInfo();
    this.settings = this.loadSettings();
    this.lang = this.settings.lang ?? this.info.lang;
    setLang(this.lang);
    this.normalPath = path.join(this.info.userData, 'Normal.dotm');
  }

  // ------------------------------------------------------------------ settings

  private settingsFile() { return path.join(this.info.userData, 'settings.json'); }
  private loadSettings(): Settings {
    let s: any = {};
    try { s = JSON.parse(fs.readFileSync(path.join(this.info.userData, 'settings.json'), 'utf8')); } catch { /* defaults */ }
    return { macroPolicy: 'prompt', rememberTrusted: true, trustedDocs: [], recent: [], ...s };
  }
  saveSettings() {
    try { fs.mkdirSync(this.info.userData, { recursive: true }); fs.writeFileSync(this.settingsFile(), JSON.stringify(this.settings, null, 2)); } catch { /* ignore */ }
  }

  // ------------------------------------------------------------------ startup

  init() {
    this.buildDom();
    const io = createFormatIO({ pdfSync: (bytes, password) => this.convertPdf(bytes, password) });
    let normal: WordDocument | null = null;
    try {
      if (fs.existsSync(this.normalPath)) normal = io.load(new Uint8Array(fs.readFileSync(this.normalPath)), this.normalPath);
    } catch (e) { console.error('Normal.dotm could not be read', e); }
    if (!normal) { normal = WordDocument.blank(); normal.isTemplate = true; normal.sourceFormat = 'dotm'; }
    normal.filePath = this.normalPath;
    this.app = new WordApp(createHost(this), { lang: this.lang, io, normal, normalPath: this.normalPath });
    if (this.settings.userName) this.app.userNameOverride = this.settings.userName;
    this.app.userInitials = this.settings.initials ?? '';
    this.app.caption = 'Microsoft Word';
    setCwd(this.info.documents);
    this.dialogs = new Dialogs(this);
    this.vbe = new Vbe(this);
    this.ribbon = new Ribbon(this);
    this.root.querySelector('.ribbon-host')!.replaceWith(this.ribbon.el);
    listenModelessForms(this);
    on('command', (cmd: string) => this.command(cmd));
    on('open-files', (paths: string[]) => paths.forEach((p) => this.openPath(p)));
    on('app:close-request', () => this.closeAll());
    window.addEventListener('keydown', (e) => this.globalKey(e), true);

    const files = sendSync<string[]>('ready') ?? [];
    this.app.fireAutoExec();
    if (files.length) files.forEach((p) => this.openPath(p));
    else this.runSafely(() => this.app.newDocument());
    this.updateAll();
  }

  private buildDom() {
    const r = document.getElementById('app')!;
    r.innerHTML = `
      <div class="titlebar">
        <div class="qat">
          <button data-cmd="file.save" title="${t('btn.save')}">${icon('save', 16)}</button>
          <button data-cmd="edit.undo" title="${t('btn.undo')}">${icon('undo', 16)}</button>
          <button data-cmd="edit.redo" title="${t('btn.redo')}">${icon('redo', 16)}</button>
        </div>
        <div class="doc-tabs"></div>
        <div class="title-text"></div>
      </div>
      <div class="ribbon-host"></div>
      <div class="msgbar" hidden></div>
      <div class="main">
        <div class="nav-pane" hidden></div>
        <div class="doc-area">
          <div class="empty-state" hidden></div>
        </div>
      </div>
      <div class="statusbar">
        <div class="status-left"></div>
        <div class="status-msg"></div>
        <div class="status-right">
          <button data-cmd="view.print" class="sb-view" title="${t('btn.printLayout')}">${icon('printLayout', 15)}</button>
          <button data-cmd="view.web" class="sb-view" title="${t('btn.webLayout')}">${icon('web', 15)}</button>
          <button data-cmd="view.draft" class="sb-view" title="${t('btn.draft')}">${icon('draft', 15)}</button>
          <button data-cmd="view.zoomOut" class="sb-zoom">−</button>
          <input type="range" min="10" max="500" value="100" class="zoom-slider">
          <button data-cmd="view.zoomIn" class="sb-zoom">+</button>
          <button data-cmd="view.zoomDialog" class="zoom-label">100%</button>
        </div>
      </div>`;
    this.root = r;
    this.tabsEl = r.querySelector('.doc-tabs')!;
    this.msgbar = r.querySelector('.msgbar')!;
    this.docArea = r.querySelector('.doc-area')!;
    this.navPane = r.querySelector('.nav-pane')!;
    this.emptyEl = r.querySelector('.empty-state')!;
    this.statusLeft = r.querySelector('.status-left')!;
    this.statusMsg = r.querySelector('.status-msg')!;
    this.zoomLabel = r.querySelector('.zoom-label')!;
    this.zoomSlider = r.querySelector('.zoom-slider')!;
    r.addEventListener('click', (e) => {
      const b = (e.target as HTMLElement).closest('[data-cmd]') as HTMLElement | null;
      if (b && !b.closest('.ribbon')) this.command(b.dataset.cmd!);
    });
    this.zoomSlider.addEventListener('input', () => this.setZoom(+this.zoomSlider.value / 100));
    document.body.classList.toggle('mac', this.info.platform === 'darwin');
  }

  // ------------------------------------------------------------------ commands

  command(cmd: string) {
    if (this.macroRunning) return;
    try {
      runCommand(this, cmd);
    } catch (e: any) {
      if (e instanceof MacroError) this.reportMacroError(e, this.active?.ctx ?? null);
      else if (e instanceof VbRuntimeError) { if (e.number !== 4198) this.dialogs.message(e.description || String(e.number), 'warning'); }
      else { console.error(e); this.dialogs.message(String(e?.message ?? e), 'error'); }
    }
    this.scheduleRibbon();
  }

  private globalKey(e: KeyboardEvent) {
    if (e.key === 'F5' && this.vbe.isOpen) { e.preventDefault(); this.vbe.runCurrent(); return; }
    if (e.key === 'Escape' && this.vbe.isOpen && !this.dialogs.isOpen) { /* stays */ }
  }

  /** Run code that can raise VBA errors (macros, event handlers) and report them like Word. */
  runSafely(fn: () => void) {
    try { fn(); } catch (e: any) {
      if (e instanceof MacroError) this.reportMacroError(e, this.app?.active ?? null);
      else if (e instanceof VbRuntimeError) { if (e.number !== 4198) this.reportMacroError(new MacroError({ number: e.number, description: e.description ?? '', module: '', proc: '', line: 0 }), this.app?.active ?? null); }
      else { console.error(e); this.dialogs?.message(String(e?.message ?? e), 'error'); }
    }
  }

  runMacro(name: string, ctx?: DocContext | null) {
    this.runSafely(() => this.app.runMacro(name, [], ctx ?? this.app.active));
    this.updateAll();
  }

  // ------------------------------------------------------------------ host callbacks

  documentOpened(ctx: DocContext) {
    if (!ctx.visible) return;
    this.createView(ctx);
  }

  createView(ctx: DocContext): DocView {
    let v = this.views.get(ctx);
    if (v) return v;
    v = new DocView(ctx, this, this.docArea);
    v.root.hidden = true;
    this.views.set(ctx, v);
    if (this.macroRunning) v.detach();
    ctx.listeners.add((kind) => {
      if (kind === 'headers') v!.redrawPages();
      if (kind === 'notes') v!.notesChanged();
    });
    this.renderTabs();
    return v;
  }

  documentClosed(ctx: DocContext) {
    const v = this.views.get(ctx);
    if (v) { v.destroy(); this.views.delete(ctx); }
    if (this.active === v) this.active = null;
    this.renderTabs();
    if (!this.app.docs.length) this.showEmpty();
  }

  documentActivated(ctx: DocContext) {
    let v = this.views.get(ctx);
    if (!v && ctx.visible) v = this.createView(ctx);
    if (!v) return;
    for (const other of this.views.values()) other.root.hidden = other !== v;
    this.emptyEl.hidden = true;
    this.active = v;
    this.renderTabs();
    this.updateMsgBar();
    this.updateAll();
    if (!this.macroRunning) { v.schedulePaginate(0); requestAnimationFrame(() => v!.focus()); }
  }

  documentSaved(ctx: DocContext) {
    const p = ctx.wd.filePath;
    if (p) this.addRecent(p);
    this.renderTabs();
    this.updateTitle();
    this.setStatusText(t('saved'), 2500);
  }

  windowChanged(_ctx: DocContext) { this.renderTabs(); this.updateTitle(); }

  allowMacros(ctx: DocContext): boolean {
    const s = this.settings;
    if (s.macroPolicy === 'enableAll') return true;
    if (s.macroPolicy === 'disableAll') return false;
    const p = ctx.wd.filePath;
    if (!p) return true; // a new document: its code was written in this session
    if (p && (s.trustedDocs.includes(p) || p.startsWith(path.join(this.info.userData, 'Templates')) || p.startsWith(path.join(this.info.userData, 'Startup')))) return true;
    this.blocked.add(ctx);
    if (this.active?.ctx === ctx) this.updateMsgBar();
    return false;
  }

  /** "Enable Content" on the security bar: macros of this document may run (Document_Open runs now). */
  enableContent(ctx: DocContext) {
    this.blocked.delete(ctx);
    this.app.setMacrosAllowed(ctx, true);
    this.app.invalidateMacros(ctx);
    const p = ctx.wd.filePath;
    if (p && this.settings.rememberTrusted && !this.settings.trustedDocs.includes(p)) { this.settings.trustedDocs.push(p); this.saveSettings(); }
    this.updateMsgBar();
    this.runSafely(() => this.app.fireDocumentEvent(ctx, 'Open'));
    this.updateAll();
  }

  reportMacroError(err: MacroError, ctx: DocContext | null) {
    this.dialogs.macroError(err, ctx);
  }

  macroStateChanged(running: boolean) {
    this.macroRunning = running;
    send('macro:running', running);
    document.body.classList.toggle('macro-running', running);
    if (running) {
      for (const v of this.views.values()) v.detach();
      this.setStatusText(t('status.macro'));
    } else {
      // where a macro left the selection is not a WindowSelectionChange (Word raises it for the user)
      const a = this.app.active;
      if (a) { const sel = a.state.selection; this.lastSelKey = `${sel.from}:${sel.to}`; }
      for (const v of this.views.values()) v.reattach();
      this.setStatusText('');
      this.updateAll();
    }
  }

  refreshDuringMacro() { /* the renderer cannot repaint while a macro runs synchronously */ }
  flushStatus() { /* see refreshDuringMacro */ }

  // ------------------------------------------------------------------ DocViewHost

  onChange(view: DocView, docChanged: boolean) {
    if (view !== this.active) return;
    if (this.app.hasAppEventSinks && !this.app.running) {
      // Application.WindowSelectionChange, raised after the transaction (handlers may edit)
      const s = view.ctx.state.selection;
      const key = `${s.from}:${s.to}`;
      if (key !== this.lastSelKey) { this.lastSelKey = key; setTimeout(() => this.app.selectionChanged(view.ctx), 0); }
    }
    if (docChanged) { this.scheduleWordCount(); this.renderTabs(); this.updateTitle(); }
    this.scheduleRibbon();
  }

  editHeader(view: DocView, kind: 'header' | 'footer', page: number) { this.dialogs.headerFooter(view, kind, page); }
  editNote(view: DocView, kind: 'footnote' | 'endnote', id: string) { this.dialogs.noteEditor(view, kind, id); }
  contextMenu(view: DocView, e: MouseEvent) { if (!this.app.beforeClick(view.ctx, 'right')) this.dialogs.contextMenu(view, e); }
  beforeDoubleClick(view: DocView): boolean { return this.app.beforeClick(view.ctx, 'double'); }
  openLink(href: string) {
    if (href.startsWith('#')) { this.command('goto.bookmark:' + href.slice(1)); return; }
    send('open-url', href);
  }

  // ------------------------------------------------------------------ files

  /** pdf.js runs in the main process; this blocks until the PDF is converted (Documents.Open is synchronous). */
  convertPdf(bytes: Uint8Array, password?: string): WordDocument {
    this.setStatusText(t('pdf.converting'));
    const r = sendSync<any>('pdf:convert', bytes, password);
    this.setStatusText('');
    if (!r?.ok) {
      if (r?.password) throw new PasswordRequiredError(!!r.wrong);
      throw new Error(r?.message || 'PDF');
    }
    const wd = readDocx(new Uint8Array(r.data));
    wd.sourceFormat = 'pdf';
    wd.warnings.push(...(r.warnings || []));
    return wd;
  }

  openDialog() {
    const files = sendSync<string[] | null>('file-dialog', { kind: 'open', multi: true, nativeFilters: openFilters(this.lang), title: t('btn.open') });
    files?.forEach((p) => this.openPath(p));
  }

  openPath(p: string) {
    const pristine = this.app.docs.length === 1 && !this.app.docs[0].wd.filePath && this.app.docs[0].saved && this.app.docs[0].state.doc.textContent === '' ? this.app.docs[0] : null;
    this.setStatusText(t('opening'));
    try {
      this.app.openDocument(p);
      this.addRecent(p);
      if (pristine && this.app.docs.includes(pristine) && this.app.docs.length > 1 && pristine.saved) this.app.closeDocument(pristine, 0);
    } catch (e: any) {
      if (e instanceof VbRuntimeError && e.number === 4198) return;
      if (e instanceof MacroError) { this.reportMacroError(e, null); return; }
      this.dialogs.message(`${t('err.open')}: ${path.basename(p)}\n\n${describeError(e).description}`, 'error');
    } finally { this.setStatusText(''); }
  }

  newDocument(template?: string) {
    this.runSafely(() => this.app.newDocument(template ?? null));
  }

  newFromTemplate() {
    const files = sendSync<string[] | null>('file-dialog', { kind: 'open', nativeFilters: [{ name: t('templates.title'), extensions: ['dotx', 'dotm', 'dot', 'docx', 'docm'] }], initial: path.join(this.info.userData, 'Templates') });
    if (files?.length) this.newDocument(files[0]);
  }

  save(ctx: DocContext | null = this.active?.ctx ?? null): boolean {
    if (!ctx) return false;
    const wd = ctx.wd;
    if (!wd.filePath || wd.sourceFormat === 'pdf' || this.app.docObj(ctx).readOnlyFile) return this.saveAs(ctx);
    const fmt = this.app.formatOf(wd);
    if (!this.confirmFormat(ctx, fmt)) return this.saveAs(ctx);
    try {
      return this.app.saveDocument(ctx, null, null);
    } catch (e: any) {
      if (e instanceof VbRuntimeError && e.number === 4198) return false;
      this.dialogs.message(`${t('err.save')}\n\n${describeError(e).description}`, 'error');
      return false;
    }
  }

  saveAs(ctx: DocContext | null = this.active?.ctx ?? null): boolean {
    if (!ctx) return false;
    // Application.DocumentBeforeSave(Doc, SaveAsUI:=True, Cancel) before the dialog
    if (this.app.beforeSave(ctx, true) === null) return false;
    const wd = ctx.wd;
    const name = this.app.docObj(ctx).name.replace(/\.[^.]+$/, '');
    const preferred = wd.hasMacros() ? (wd.isTemplate ? 15 : 13) : wd.isTemplate ? 14 : 12;
    const formats = [...SAVE_FORMATS].sort((a, b) => (a.fmt === preferred ? -1 : b.fmt === preferred ? 1 : 0));
    const dir = wd.filePath ? path.dirname(wd.filePath) : this.info.documents;
    const picked = sendSync<string[] | null>('file-dialog', {
      kind: 'save', title: t('saveAs'), initial: path.join(dir, `${name}.${DEFAULT_EXTENSION[preferred]}`),
      nativeFilters: formats.map((f) => ({ name: this.lang === 'tr' ? f.tr : f.en, extensions: f.ext })),
    });
    if (!picked?.length) return false;
    let target = picked[0];
    let fmt = formatFromExtension(target);
    if (fmt === null) { fmt = preferred; target += '.' + DEFAULT_EXTENSION[fmt]; }
    if (fmt === 11) fmt = 19; // .xml: Word XML document (flat OPC)
    if (fmt === 12 && wd.hasMacros() && /\.docx$/i.test(target) === false) fmt = 13;
    if (!this.confirmFormat(ctx, fmt)) return false;
    try {
      if (!this.app.saveDocument(ctx, target, fmt, fmt === 2 || fmt === 7 ? 65001 : null, true)) return false;
      if (fmt === 17) this.setStatusText(t('exported', path.basename(target)), 4000);
      return true;
    } catch (e: any) {
      if (e instanceof VbRuntimeError && e.number === 4198) return false;
      this.dialogs.message(`${t('err.save')}\n\n${describeError(e).description}`, 'error');
      return false;
    }
  }

  /** Warn before a save that loses macros, like Word does. */
  private confirmFormat(ctx: DocContext, fmt: number): boolean {
    const wd = ctx.wd;
    if (wd.hasMacros() && [12, 14, 16, 24, 19, 21, 23, 6, 2, 7, 8, 9, 10].includes(fmt)) {
      return sendSync<number>('msgbox', t('macroWarn.docx'), 4 + 48, 'NewWord') === 6;
    }
    if ((fmt === 0 || fmt === 1) && !this.warned.has(ctx)) {
      this.warned.add(ctx);
      return sendSync<number>('msgbox', t('docWarn'), 1 + 64, 'NewWord') === 1;
    }
    return true;
  }

  exportPdfDialog() {
    const ctx = this.active?.ctx;
    if (!ctx) return;
    const name = this.app.docObj(ctx).name.replace(/\.[^.]+$/, '');
    const dir = ctx.wd.filePath ? path.dirname(ctx.wd.filePath) : this.info.documents;
    const picked = sendSync<string[] | null>('file-dialog', { kind: 'save', title: 'PDF', initial: path.join(dir, name + '.pdf'), nativeFilters: [{ name: 'PDF', extensions: ['pdf'] }] });
    if (!picked?.length) return;
    try {
      this.exportPdf(ctx, picked[0]);
      this.setStatusText(t('exported', path.basename(picked[0])), 4000);
      send('show-item', picked[0]);
    } catch (e: any) { this.dialogs.message(describeError(e).description, 'error'); }
  }

  /** PDF of the document as laid out on screen (headers, footers and page breaks included). */
  exportPdf(ctx: DocContext, target: string) {
    const job = this.withLayout(ctx, (v) => buildPrintHtml(this, v));
    const r = sendSync<string | null>('export-pdf', { ...job, path: target });
    if (typeof r === 'string' && r.startsWith('ERROR:')) throw new VbRuntimeError(5096, r.slice(6));
  }

  /** Print (macros raise DocumentBeforePrint themselves before they ask for it). */
  printDocument(ctx: DocContext | null = this.active?.ctx ?? null, fromMacro = false) {
    if (!ctx) return;
    if (!fromMacro && !this.app.beforePrint(ctx)) return;
    const job = this.withLayout(ctx, (v) => buildPrintHtml(this, v));
    send('print', job);
  }

  /** Run fn with an up-to-date paginated view of the document (also while a macro runs). */
  withLayout<T>(ctx: DocContext, fn: (v: DocView) => T): T {
    let v = this.views.get(ctx);
    let temp = false;
    if (!v) { v = new DocView(ctx, this, this.docArea); temp = true; v.root.style.cssText = 'position:absolute;left:-30000px;top:0;visibility:hidden'; }
    const wasDetached = v.isDetached;
    const mode = v.mode;
    const hidden = v.root.hidden;
    try {
      if (wasDetached) v.reattach();
      if (mode !== 'print') v.setMode('print');
      if (hidden) { v.root.hidden = false; v.root.style.visibility = 'hidden'; v.root.style.position = 'absolute'; }
      v.paginate();
      return fn(v);
    } finally {
      if (hidden) { v.root.hidden = true; v.root.style.visibility = ''; v.root.style.position = ''; }
      if (mode !== 'print') v.setMode(mode);
      if (temp) { v.destroy(); }
      else if (wasDetached) v.detach();
    }
  }

  close(ctx: DocContext | null = this.active?.ctx ?? null) {
    if (!ctx) return;
    try { this.app.closeDocument(ctx, -2); } catch (e: any) {
      if (e instanceof VbRuntimeError && e.number === 4198) return;
      if (e instanceof MacroError) this.reportMacroError(e, ctx);
      else throw e;
    }
  }

  /** Quit / window close: close every document (asking to save), then quit. */
  closeAll() {
    try {
      for (const c of [...this.app.docs]) this.app.closeDocument(c, -2);
    } catch (e: any) {
      if (e instanceof VbRuntimeError && e.number === 4198) { send('close-cancelled'); return; }
      if (e instanceof MacroError) { this.reportMacroError(e, null); return; }
    }
    this.app.appEvent('Quit', []);
    send('quit');
  }

  addRecent(p: string) {
    send('add-recent', p);
    this.settings.recent = [p, ...this.settings.recent.filter((x) => x !== p)].slice(0, 15);
    this.saveSettings();
  }

  // ------------------------------------------------------------------ chrome

  renderTabs() {
    const order = this.app?.docs ? [...this.app.docs].reverse() : [];
    this.tabsEl.innerHTML = '';
    for (const ctx of order) {
      if (!this.views.has(ctx)) continue;
      const tab = document.createElement('div');
      tab.className = 'doc-tab' + (this.active?.ctx === ctx ? ' active' : '');
      const name = this.app.docObj(ctx).name;
      tab.innerHTML = `<span class="tab-ic">${icon('word', 14)}</span><span class="tab-name"></span>${ctx.saved ? '' : '<span class="tab-dirty">●</span>'}<button class="tab-close" title="${t('btn.close')}">${icon('close', 12)}</button>`;
      tab.querySelector('.tab-name')!.textContent = name;
      tab.title = ctx.wd.filePath || name;
      tab.addEventListener('mousedown', (e) => { if (!(e.target as HTMLElement).closest('.tab-close')) { this.app.activate(ctx); } });
      tab.querySelector('.tab-close')!.addEventListener('click', (e) => { e.stopPropagation(); this.close(ctx); });
      this.tabsEl.append(tab);
    }
  }

  updateTitle() {
    const ctx = this.active?.ctx;
    const name = ctx ? this.app.docObj(ctx).name : 'NewWord';
    (this.root.querySelector('.title-text') as HTMLElement).textContent = ctx ? `${name} — NewWord` : 'NewWord';
    send('set-title', { title: ctx ? `${name} — NewWord` : 'NewWord', path: ctx?.wd.filePath ?? null, edited: ctx ? !ctx.saved : false });
  }

  showEmpty() {
    for (const v of this.views.values()) v.root.hidden = true;
    this.active = null;
    const e = this.emptyEl;
    e.hidden = false;
    e.innerHTML = `
      <div class="empty-card">
        <div class="empty-logo">${icon('word', 48)}</div>
        <h1>NewWord</h1>
        <div class="empty-actions">
          <button data-cmd="file.new">${icon('new')} ${t('btn.new')}</button>
          <button data-cmd="file.open">${icon('open')} ${t('btn.open')}</button>
        </div>
        <div class="recent"></div>
      </div>`;
    const rec = e.querySelector('.recent')!;
    for (const p of this.settings.recent.filter((x) => fs.existsSync(x)).slice(0, 8)) {
      const a = document.createElement('button');
      a.className = 'recent-item';
      a.innerHTML = `${icon('file', 16)}<span></span><small></small>`;
      a.querySelector('span')!.textContent = path.basename(p);
      a.querySelector('small')!.textContent = path.dirname(p);
      a.addEventListener('click', () => this.openPath(p));
      rec.append(a);
    }
    this.updateAll();
  }

  updateMsgBar() {
    const ctx = this.active?.ctx;
    const bar = this.msgbar;
    bar.innerHTML = '';
    bar.hidden = true;
    if (!ctx) return;
    const add = (html: string, button?: { label: string; fn: () => void }) => {
      const row = document.createElement('div');
      row.className = 'msgbar-row';
      row.innerHTML = html;
      if (button) {
        const b = document.createElement('button');
        b.textContent = button.label;
        b.addEventListener('click', button.fn);
        row.append(b);
      }
      const x = document.createElement('button');
      x.className = 'msgbar-close';
      x.innerHTML = icon('close', 12);
      x.addEventListener('click', () => { row.remove(); if (!bar.children.length) bar.hidden = true; });
      row.append(x);
      bar.append(row);
      bar.hidden = false;
    };
    if (this.blocked.has(ctx)) add(`${icon('shield', 16)}<b>${t('msgbar.security')}</b> ${t('msgbar.macrosDisabled')}`, { label: t('btn.enableContent'), fn: () => this.enableContent(ctx) });
    if (ctx.wd.sourceFormat === 'pdf') add(`${icon('pdf', 16)} ${t('msgbar.pdf')}`);
    if (this.app.docObj(ctx).readOnlyFile) add(`${icon('props', 16)} ${t('msgbar.readonly')}`);
  }

  setStatusText(text: string, timeout = 0) {
    this.statusText = text;
    if (this.statusMsg) this.statusMsg.textContent = text || this.app?.statusText || '';
    if (timeout) setTimeout(() => { if (this.statusText === text) this.setStatusText(''); }, timeout);
  }

  scheduleWordCount() {
    clearTimeout(this.wordCountTimer);
    this.wordCountTimer = setTimeout(() => this.updateStatus(), 300);
  }

  updateStatus() {
    const v = this.active;
    if (!v) { this.statusLeft.textContent = ''; return; }
    const doc = v.view.state.doc;
    const words = (doc.textBetween(0, doc.content.size, ' ', ' ').match(/[^\s ]+/g) || []).length;
    const sel = v.view.state.selection;
    let wordsText = t('status.words', words);
    if (!sel.empty) {
      const n = (doc.textBetween(sel.from, sel.to, ' ', ' ').match(/[^\s ]+/g) || []).length;
      wordsText = t('status.wordsSel', n, words);
    }
    const page = v.mode === 'print' ? t('status.page', v.currentPage(), v.pages) : '';
    this.statusLeft.innerHTML = '';
    for (const s of [page, wordsText, t('status.lang')]) {
      if (!s) continue;
      const span = document.createElement('span');
      span.textContent = s;
      this.statusLeft.append(span);
    }
    this.zoomLabel.textContent = `${Math.round(v.zoom * 100)}%`;
    this.zoomSlider.value = String(Math.round(v.zoom * 100));
    for (const b of Array.from(this.root.querySelectorAll('.sb-view')) as HTMLElement[]) b.classList.toggle('on', b.dataset.cmd === 'view.' + v.mode);
  }

  scheduleRibbon() {
    if (this.ribbonTimer) return;
    this.ribbonTimer = requestAnimationFrame(() => { this.ribbonTimer = null; this.updateRibbon(); this.updateStatus(); });
  }

  updateRibbon() {
    const v = this.active;
    const st: RibbonState = { hasDoc: !!v };
    if (v) {
      const state = v.view.state;
      const { $from } = state.selection;
      const para = $from.parent;
      const wd = v.ctx.wd;
      const marks = state.storedMarks || (state.selection.empty ? $from.marks() : (state.doc.nodeAt(state.selection.from)?.marks ?? $from.marks()));
      const run: any = effectiveRun(wd.styles, para, marks as any);
      const pp: any = { ...wd.styles.resolvePara(para.attrs.styleId) };
      for (const k of ['align']) if (para.attrs[k] != null) pp[k] = para.attrs[k];
      st.font = run.font || 'Calibri';
      st.size = run.size || 11;
      st.bold = !!run.bold; st.italic = !!run.italic; st.underline = !!run.underline && run.underline !== 'none';
      st.strike = !!run.strike; st.sup = run.vertAlign === 'superscript'; st.sub = run.vertAlign === 'subscript';
      st.align = pp.align || 'left';
      const sid = para.attrs.styleId || wd.styles.defaultParagraphStyleId();
      st.styleId = sid;
      const num = para.attrs.numId ?? pp.numId;
      st.list = num && num !== '0' ? (wd.numbering.isBullet(String(num), para.attrs.ilvl ?? pp.ilvl ?? 0) ? 'bullet' : 'number') : null;
      st.marks = v.showMarks;
      st.mode = v.mode;
      st.nav = this.showNav;
      st.canUndo = true;
    }
    this.ribbon.update(st);
    if (this.showNav) this.dialogs.renderNav();
  }

  updateAll() {
    this.renderTabs();
    this.updateTitle();
    this.updateRibbon();
    this.updateStatus();
  }

  setZoom(z: number) {
    if (!this.active) return;
    this.active.setZoom(z);
    this.updateStatus();
  }

  toggleNav() {
    this.showNav = !this.showNav;
    this.navPane.hidden = !this.showNav;
    if (this.showNav) this.dialogs.renderNav();
    this.updateRibbon();
  }

  /** Apply a language change to the whole interface (rebuilds the chrome). */
  setLanguage(lang: Lang) {
    this.settings.lang = lang;
    this.saveSettings();
    send('set-lang', lang);
    this.lang = lang;
    setLang(lang);
    this.app.lang = lang;
    const newRibbon = new Ribbon(this);
    this.ribbon.el.replaceWith(newRibbon.el);
    this.ribbon = newRibbon;
    this.updateAll();
  }

  /** Page width in px (for fit-to-width). */
  pageWidthPx(): number { return this.active ? twPx(this.active.ctx.wd.section.pageWidth) : 800; }
}
