/**
 * Electron main process: the application window, the macOS menu bar, file opening (Finder,
 * Dock, command line) and the services the renderer needs synchronously while a VBA macro
 * runs: message boxes, input boxes, file dialogs, UserForm windows and PDF export.
 *
 * Macros run synchronously in the document renderer (like VBA does in Word). A synchronous
 * IPC call blocks the renderer until the main process sets event.returnValue, which may
 * happen later (after a dialog window closes); this is what makes MsgBox, InputBox and
 * modal UserForms block the macro exactly like in Word.
 */
import { app, BrowserWindow, Menu, MenuItemConstructorOptions, dialog, ipcMain, shell, clipboard, ClipboardItem, nativeImage, IpcMainEvent, screen } from 'electron';
import { join } from 'node:path';
import { existsSync, readFileSync, writeFileSync, mkdirSync, unlinkSync } from 'node:fs';
import { tmpdir, userInfo, release } from 'node:os';
import { MAIN_MENU, MenuDef, menuLabel, Lang } from '../src/renderer/shared/menu';
import { OPEN_EXTENSIONS } from '../src/core/formats/index';

const isMac = process.platform === 'darwin';
let win: BrowserWindow | null = null;
let rendererReady = false;
let pendingFiles: string[] = [];
let allowQuit = false;
let macroRunning = false;
let interruptFlag = false;

// ------------------------------------------------------------------ settings / language

function settingsPath() { return join(app.getPath('userData'), 'settings.json'); }
function readSettings(): any {
  try { return JSON.parse(readFileSync(settingsPath(), 'utf8')); } catch { return {}; }
}
function currentLang(): Lang {
  const s = readSettings();
  if (s.lang === 'tr' || s.lang === 'en') return s.lang;
  return app.getLocale().toLowerCase().startsWith('tr') ? 'tr' : 'en';
}

// ------------------------------------------------------------------ files to open

function isDocumentPath(p: string) {
  const m = /\.([A-Za-z0-9]+)$/.exec(p);
  return !!m && OPEN_EXTENSIONS.includes(m[1].toLowerCase()) && existsSync(p);
}
function filesFromArgv(argv: string[]) {
  return argv.slice(app.isPackaged ? 1 : 2).filter((a) => !a.startsWith('-') && isDocumentPath(a));
}
function openFiles(paths: string[]) {
  if (!paths.length) return;
  if (win && rendererReady) {
    win.webContents.send('open-files', paths);
    if (win.isMinimized()) win.restore();
    win.focus();
  } else {
    pendingFiles.push(...paths);
    if (app.isReady() && !win) createWindow();
  }
}

// An error in a main-process callback must not stop the app with a blocking error box
// (the document window may be waiting for a synchronous reply): log it instead.
process.on('uncaughtException', (err) => { console.error('[main] uncaught exception:', err); });
process.on('unhandledRejection', (err) => { console.error('[main] unhandled rejection:', err); });

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', (_e, argv) => openFiles(filesFromArgv(argv)));
}
app.on('open-file', (e, path) => { e.preventDefault(); openFiles([path]); });
pendingFiles.push(...filesFromArgv(process.argv));

// ------------------------------------------------------------------ window

function createWindow() {
  const { width, height } = screen.getPrimaryDisplay().workAreaSize;
  win = new BrowserWindow({
    width: Math.min(1360, width), height: Math.min(900, height), minWidth: 720, minHeight: 480,
    title: 'NewWord', show: false, backgroundColor: '#e9e9ec',
    titleBarStyle: isMac ? 'hiddenInset' : 'default',
    trafficLightPosition: { x: 12, y: 12 },
    webPreferences: { nodeIntegration: true, contextIsolation: false, sandbox: false, spellcheck: true, backgroundThrottling: false },
  });
  rendererReady = false;
  win.loadFile(join(__dirname, '../renderer/index.html'));
  win.once('ready-to-show', () => win?.show());
  win.on('close', (e) => {
    if (allowQuit || !rendererReady) return;
    e.preventDefault();
    win?.webContents.send('app:close-request', 'window');
  });
  win.on('closed', () => { win = null; rendererReady = false; });
  // Esc / Cmd+. / Ctrl+Break interrupt a running macro (like Ctrl+Break in Word)
  win.webContents.on('before-input-event', (_e, input) => {
    if (!macroRunning || input.type !== 'keyDown') return;
    if (input.key === 'Escape' || input.key === 'Pause' || input.key === 'Cancel' || ((input.meta || input.control) && input.key === '.')) interruptFlag = true;
  });
  win.webContents.setWindowOpenHandler(({ url }) => { if (/^https?:|^mailto:/.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('file:')) { e.preventDefault(); if (/^https?:|^mailto:/.test(url)) shell.openExternal(url); } });
}

// ------------------------------------------------------------------ menu

function buildMenu(lang: Lang) {
  const send = (cmd: string) => () => {
    const target = BrowserWindow.getFocusedWindow();
    if (target && target !== win) {
      // a dialog window has focus: let editing commands act on it
      if (cmd === 'edit.undo') return target.webContents.undo();
      if (cmd === 'edit.redo') return target.webContents.redo();
    }
    win?.webContents.send('command', cmd);
  };
  const convert = (items: MenuDef[]): MenuItemConstructorOptions[] => items.map((d) => {
    if (d.sep) return { type: 'separator' };
    const o: MenuItemConstructorOptions = { label: menuLabel(d, lang) };
    if (d.accel) o.accelerator = d.accel;
    if (d.role) o.role = d.role as any;
    else if (d.cmd) o.click = send(d.cmd);
    if (d.items) o.submenu = convert(d.items);
    return o;
  });
  const template: MenuItemConstructorOptions[] = [];
  if (isMac) {
    template.push({
      label: 'NewWord',
      submenu: [
        { label: lang === 'tr' ? 'NewWord Hakkında' : 'About NewWord', click: send('help.about') },
        { type: 'separator' },
        { label: lang === 'tr' ? 'Tercihler…' : 'Preferences…', accelerator: 'Cmd+,', click: send('tools.options') },
        { type: 'separator' },
        { role: 'services', label: lang === 'tr' ? 'Servisler' : 'Services' },
        { type: 'separator' },
        { role: 'hide', label: lang === 'tr' ? 'NewWord\'ü Gizle' : 'Hide NewWord' },
        { role: 'hideOthers', label: lang === 'tr' ? 'Diğerlerini Gizle' : 'Hide Others' },
        { role: 'unhide', label: lang === 'tr' ? 'Tümünü Göster' : 'Show All' },
        { type: 'separator' },
        { label: lang === 'tr' ? 'NewWord\'den Çık' : 'Quit NewWord', accelerator: 'Cmd+Q', click: () => app.quit() },
      ],
    });
  }
  template.push(...convert(MAIN_MENU));
  if (!app.isPackaged) template.push({ label: 'Debug', submenu: [{ role: 'toggleDevTools' }, { role: 'reload' }] });
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

// ------------------------------------------------------------------ message boxes

const MB_LABELS: Record<Lang, Record<number, string>> = {
  tr: { 1: 'Tamam', 2: 'İptal', 3: 'Durdur', 4: 'Yeniden Dene', 5: 'Yoksay', 6: 'Evet', 7: 'Hayır' },
  en: { 1: 'OK', 2: 'Cancel', 3: 'Abort', 4: 'Retry', 5: 'Ignore', 6: 'Yes', 7: 'No' },
};
const MB_SETS: Record<number, number[]> = { 0: [1], 1: [1, 2], 2: [3, 4, 5], 3: [6, 7, 2], 4: [6, 7], 5: [4, 2] };

function parentFor(e: IpcMainEvent): BrowserWindow | undefined {
  return BrowserWindow.fromWebContents(e.sender) ?? win ?? undefined;
}

ipcMain.on('msgbox', (e, prompt: string, buttons: number, title: string) => {
  const lang = currentLang();
  const set = MB_SETS[buttons & 7] ?? [1];
  const icon = buttons & 0x70;
  const def = Math.min(set.length - 1, (buttons & 0x300) >> 8);
  const type = icon === 16 ? 'error' : icon === 32 ? 'question' : icon === 48 ? 'warning' : icon === 64 ? 'info' : 'none';
  const cancelIndex = set.indexOf(2) >= 0 ? set.indexOf(2) : set.length === 1 ? 0 : set.indexOf(7) >= 0 ? set.indexOf(7) : -1;
  const opts = {
    type: type as any, buttons: set.map((b) => MB_LABELS[lang][b]), defaultId: def, cancelId: cancelIndex < 0 ? undefined : cancelIndex,
    title: shownTitle(title), message: isMac ? (title && !DEFAULT_TITLES.has(title) ? title : String(prompt)) : String(prompt),
    detail: isMac && title && !DEFAULT_TITLES.has(title) ? String(prompt) : undefined, noLink: true,
  };
  const parent = parentFor(e);
  const r = parent ? dialog.showMessageBoxSync(parent, opts) : dialog.showMessageBoxSync(opts);
  e.returnValue = set[r] ?? set[0];
});

ipcMain.on('confirm-save', (e, name: string) => {
  const lang = currentLang();
  const parent = parentFor(e);
  const opts = {
    type: 'warning' as const, noLink: true, defaultId: 0, cancelId: 2,
    buttons: lang === 'tr' ? ['Kaydet', 'Kaydetme', 'İptal'] : ['Save', 'Don\'t Save', 'Cancel'],
    message: lang === 'tr' ? `"${name}" belgesindeki değişiklikleri kaydetmek istiyor musunuz?` : `Do you want to save the changes you made to "${name}"?`,
    detail: lang === 'tr' ? 'Kaydetmezseniz değişiklikleriniz kaybolur.' : 'Your changes will be lost if you don\'t save them.',
  };
  const r = parent ? dialog.showMessageBoxSync(parent, opts) : dialog.showMessageBoxSync(opts);
  e.returnValue = r === 0 ? 'save' : r === 1 ? 'discard' : 'cancel';
});

/**
 * The object model calls itself "Microsoft Word" (Application.Name, the default MsgBox title)
 * because macros test it; on screen the default titles show this application's name.
 */
const DEFAULT_TITLES = new Set(['Microsoft Word', 'Microsoft Visual Basic']);
function shownTitle(title: string | undefined | null): string {
  if (!title) return 'NewWord';
  if (title === 'Microsoft Word') return 'NewWord';
  if (title === 'Microsoft Visual Basic') return 'NewWord — VBA';
  return title;
}

// ------------------------------------------------------------------ InputBox / password prompt

interface PromptReq { kind: 'input' | 'password'; prompt: string; title: string; def: string; lang?: Lang; wrong?: boolean }
const prompts = new Map<number, { req: PromptReq; reply: IpcMainEvent; win: BrowserWindow; done: boolean; parent?: BrowserWindow }>();

function childWindow(parent: BrowserWindow | undefined, opts: Electron.BrowserWindowConstructorOptions) {
  return new BrowserWindow({
    parent, modal: false, show: false, minimizable: false, maximizable: false, fullscreenable: false,
    backgroundColor: '#ececec', useContentSize: true,
    webPreferences: { nodeIntegration: true, contextIsolation: false, sandbox: false, backgroundThrottling: false },
    ...opts,
  });
}
function centerOn(child: BrowserWindow, parent?: BrowserWindow) {
  if (!parent) { child.center(); return; }
  const p = parent.getBounds();
  const c = child.getBounds();
  child.setPosition(Math.round(p.x + (p.width - c.width) / 2), Math.round(p.y + Math.min(160, (p.height - c.height) / 3)));
}

ipcMain.on('prompt', (e, req: PromptReq) => {
  const parent = parentFor(e);
  const w = childWindow(parent, { width: 440, height: req.kind === 'password' ? 170 : 200, resizable: false, title: shownTitle(req.title) });
  const id = w.webContents.id;
  prompts.set(id, { req: { ...req, lang: req.lang ?? currentLang() }, reply: e, win: w, done: false, parent });
  parent?.setEnabled(false);
  w.loadFile(join(__dirname, '../renderer/prompt.html'));
  w.once('ready-to-show', () => { centerOn(w, parent); w.show(); });
  w.on('closed', () => finishPrompt(id, null));
});
ipcMain.on('prompt:get', (e) => { e.returnValue = prompts.get(e.sender.id)?.req ?? null; });
ipcMain.on('prompt:done', (e, value: string | null) => { finishPrompt(e.sender.id, value); });
ipcMain.on('prompt:resize', (e, h: number) => {
  const p = prompts.get(e.sender.id);
  if (p && !p.win.isDestroyed()) { const [w] = p.win.getContentSize(); p.win.setContentSize(w, Math.ceil(h)); }
});
function finishPrompt(id: number, value: string | null) {
  const p = prompts.get(id);
  if (!p || p.done) return;
  p.done = true;
  prompts.delete(id);
  p.parent?.setEnabled(true);
  p.reply.returnValue = value;
  if (!p.win.isDestroyed()) p.win.destroy();
  p.parent?.focus();
}

// ------------------------------------------------------------------ file dialogs

interface FileDialogRequest { kind: 'open' | 'save' | 'file' | 'folder'; title?: string; multi?: boolean; initial?: string; filters?: { description: string; extensions: string }[]; filterIndex?: number; buttonName?: string; nativeFilters?: { name: string; extensions: string[] }[] }

ipcMain.on('file-dialog', (e, req: FileDialogRequest) => {
  const parent = parentFor(e);
  let filters = req.nativeFilters;
  if (!filters && req.filters?.length) {
    filters = req.filters.map((f) => ({
      name: f.description,
      extensions: f.extensions.split(/[;,]/).map((x) => x.trim().replace(/^\*\.?/, '') || '*').map((x) => (x === '' ? '*' : x)),
    }));
    // the selected filter first (macOS has no filter index)
    if (req.filterIndex && req.filterIndex > 1 && req.filterIndex <= filters.length) {
      const [f] = filters.splice(req.filterIndex - 1, 1);
      filters.unshift(f);
    }
  }
  if (req.kind === 'save') {
    const opts = { title: req.title, defaultPath: req.initial, buttonLabel: req.buttonName, filters };
    const r = parent ? dialog.showSaveDialogSync(parent, opts) : dialog.showSaveDialogSync(opts);
    e.returnValue = r ? [r] : null;
    return;
  }
  const props: any[] = req.kind === 'folder' ? ['openDirectory', 'createDirectory'] : ['openFile'];
  if (req.multi) props.push('multiSelections');
  const opts = { title: req.title, defaultPath: req.initial, buttonLabel: req.buttonName, filters: req.kind === 'folder' ? undefined : filters, properties: props };
  const r = parent ? dialog.showOpenDialogSync(parent, opts) : dialog.showOpenDialogSync(opts);
  e.returnValue = r && r.length ? r : null;
});

// ------------------------------------------------------------------ UserForms

interface FormWin { id: number; win: BrowserWindow; state: any; modal: boolean; queue: any[]; waiter: IpcMainEvent | null; allowClose: boolean; owner: Electron.WebContents; disabled: BrowserWindow[] }
const forms = new Map<number, FormWin>();
const formByContents = new Map<number, FormWin>();
const FORM_SCALE = 4 / 3; // points → CSS pixels (forms are laid out in points, like on Windows at 96 dpi)

ipcMain.on('form:open', (e, state: any, modal: boolean) => {
  const existing = forms.get(state.id);
  if (existing && !existing.win.isDestroyed()) { existing.win.show(); e.returnValue = true; return; }
  const owner = parentFor(e);
  const w = childWindow(owner, {
    width: Math.max(80, Math.round(state.width * FORM_SCALE)), height: Math.max(40, Math.round(state.height * FORM_SCALE)),
    resizable: false, title: state.caption || ' ', backgroundColor: typeof state.back === 'string' && state.back.startsWith('#') ? state.back : '#f0f0f0',
  });
  const f: FormWin = { id: state.id, win: w, state, modal, queue: [], waiter: null, allowClose: false, owner: e.sender, disabled: [] };
  forms.set(state.id, f);
  const contentsId = w.webContents.id; // webContents can no longer be read once the window is destroyed
  formByContents.set(contentsId, f);
  if (modal) {
    for (const other of BrowserWindow.getAllWindows()) if (other !== w && other.isEnabled()) { other.setEnabled(false); f.disabled.push(other); }
  }
  w.loadFile(join(__dirname, '../renderer/form.html'));
  w.once('ready-to-show', () => {
    if (state.startUpPosition === 0 && state.left != null && state.top != null) w.setPosition(Math.round(state.left * FORM_SCALE), Math.round(state.top * FORM_SCALE));
    else if (state.startUpPosition === 2) w.center();
    else centerOn(w, owner);
    w.show();
    pushFormEvent(f, { control: null, event: 'Activate' });
  });
  w.on('close', (ev) => {
    if (f.allowClose) return;
    ev.preventDefault();
    pushFormEvent(f, { control: null, event: 'Close' });
  });
  w.on('closed', () => {
    for (const d of f.disabled) if (!d.isDestroyed()) d.setEnabled(true);
    f.disabled = [];
    forms.delete(f.id);
    formByContents.delete(contentsId);
    if (f.waiter) { f.waiter.returnValue = { closed: true }; f.waiter = null; }
  });
  e.returnValue = true;
});

function pushFormEvent(f: FormWin, ev: any) {
  if (f.waiter) { const w = f.waiter; f.waiter = null; w.returnValue = ev; return; }
  if (f.modal) { f.queue.push(ev); return; }
  if (!f.owner.isDestroyed()) f.owner.send('form:event', f.id, ev);
}

ipcMain.on('form:get-state', (e) => { e.returnValue = formByContents.get(e.sender.id)?.state ?? null; });
ipcMain.on('form:event', (e, ev: any) => { const f = formByContents.get(e.sender.id); if (f) pushFormEvent(f, ev); });
/** The document renderer waits for the next user event of a modal form. */
ipcMain.on('form:wait', (e, id: number) => {
  const f = forms.get(id);
  if (!f || f.win.isDestroyed()) { e.returnValue = { closed: true }; return; }
  if (f.queue.length) { e.returnValue = f.queue.shift(); return; }
  f.waiter = e;
});
ipcMain.on('form:update', (e, id: number, update: any) => {
  const f = forms.get(id);
  if (!f || f.win.isDestroyed()) { e.returnValue = false; return; }
  if (update.form) {
    f.win.setTitle(update.form.caption || ' ');
    const [cw, ch] = f.win.getContentSize();
    const nw = Math.round(update.form.width * FORM_SCALE), nh = Math.round(update.form.height * FORM_SCALE);
    if (cw !== nw || ch !== nh) { f.win.setResizable(true); f.win.setContentSize(Math.max(80, nw), Math.max(40, nh)); f.win.setResizable(false); }
  }
  f.win.webContents.send('form:apply', update);
  if (update.closed) closeForm(f);
  e.returnValue = true;
});
ipcMain.on('form:close', (e, id: number) => { const f = forms.get(id); if (f) closeForm(f); e.returnValue = true; });
function closeForm(f: FormWin) {
  f.allowClose = true;
  for (const d of f.disabled) if (!d.isDestroyed()) d.setEnabled(true);
  f.disabled = [];
  if (!f.win.isDestroyed()) f.win.close();
  f.owner.isDestroyed() || BrowserWindow.fromWebContents(f.owner)?.focus();
}

// ------------------------------------------------------------------ PDF export and printing

interface PdfJob { html: string; path?: string; landscape?: boolean; pageWidthIn: number; pageHeightIn: number; margins: { top: number; bottom: number; left: number; right: number }; headerTemplate?: string; footerTemplate?: string }

async function renderHidden(html: string): Promise<BrowserWindow> {
  const w = new BrowserWindow({ show: false, webPreferences: { sandbox: true, javascript: false } });
  const dir = join(tmpdir(), 'newword');
  mkdirSync(dir, { recursive: true });
  const file = join(dir, `print-${Date.now()}-${Math.random().toString(36).slice(2)}.html`);
  writeFileSync(file, html, 'utf8');
  await w.loadFile(file);
  try { unlinkSync(file); } catch { /* ignore */ }
  return w;
}

ipcMain.on('export-pdf', async (e, job: PdfJob) => {
  let w: BrowserWindow | null = null;
  try {
    w = await renderHidden(job.html);
    const data = await w.webContents.printToPDF({
      printBackground: true, preferCSSPageSize: true, landscape: false,
      pageSize: { width: job.pageWidthIn, height: job.pageHeightIn },
      margins: job.margins,
      displayHeaderFooter: !!(job.headerTemplate || job.footerTemplate),
      headerTemplate: job.headerTemplate || '<span></span>', footerTemplate: job.footerTemplate || '<span></span>',
      generateDocumentOutline: true, generateTaggedPDF: true,
    } as any);
    if (job.path) writeFileSync(job.path, data);
    e.returnValue = job.path ? null : Array.from(data);
  } catch (err: any) {
    e.returnValue = 'ERROR:' + (err?.message ?? String(err));
  } finally {
    w?.destroy();
  }
});

ipcMain.on('print', async (_e, job: PdfJob) => {
  const w = await renderHidden(job.html);
  w.webContents.print({
    silent: false, printBackground: true, landscape: false,
    margins: { marginType: 'none' },
    pageSize: { width: Math.round(job.pageWidthIn * 25400), height: Math.round(job.pageHeightIn * 25400) },
  }, () => w.destroy());
});

// ------------------------------------------------------------------ PDF import

/**
 * pdf.js is asynchronous; the object model opens documents synchronously (Documents.Open
 * in a macro). The renderer asks here and blocks until the PDF has been reflowed into a
 * Word document, which comes back as DOCX bytes.
 */
ipcMain.on('pdf:convert', async (e, bytes: Uint8Array, password?: string) => {
  try {
    const { readPdf } = await import('../src/core/formats/pdf');
    const { writeDocx } = await import('../src/core/formats/docx/writer');
    const wd = await readPdf(new Uint8Array(bytes), { password });
    e.returnValue = { ok: true, data: writeDocx(wd, 'docx'), warnings: wd.warnings };
  } catch (err: any) {
    e.returnValue = { ok: false, password: err?.name === 'PasswordRequiredError', wrong: !!err?.wrongPassword, message: String(err?.message ?? err) };
  }
});

// ------------------------------------------------------------------ misc services

ipcMain.on('app:info', (e) => {
  e.returnValue = {
    lang: currentLang(), userData: app.getPath('userData'), documents: app.getPath('documents'), home: app.getPath('home'),
    temp: app.getPath('temp'), appPath: app.getAppPath(), version: app.getVersion(), platform: process.platform,
    userName: (() => { try { return userInfo().username; } catch { return ''; } })(), osVersion: `${isMac ? 'Macintosh' : process.platform} ${release()}`,
    isPackaged: app.isPackaged,
  };
});
ipcMain.on('ready', (e) => {
  rendererReady = true;
  const files = pendingFiles;
  pendingFiles = [];
  e.returnValue = files;
});
ipcMain.on('macro:running', (_e, running: boolean) => { macroRunning = running; if (!running) interruptFlag = false; });
ipcMain.on('interrupt:check', (e) => { e.returnValue = interruptFlag; interruptFlag = false; });
// the clipboard API is asynchronous; macros read and write it synchronously
ipcMain.on('clipboard:read', async (e) => {
  let text = '', html = '';
  try {
    text = await clipboard.readText();
    for (const item of await clipboard.read()) {
      if (item.types.includes('text/html')) { html = await ((await item.getType('text/html')) as Blob).text(); break; }
    }
  } catch { /* empty clipboard */ }
  e.returnValue = { text, html };
});
ipcMain.on('clipboard:write', async (e, data: { text: string; html?: string }) => {
  try {
    const items: Record<string, string> = { 'text/plain': data.text };
    if (data.html) items['text/html'] = data.html;
    await clipboard.write([new ClipboardItem(items)]);
  } catch { try { await clipboard.writeText(data.text); } catch { /* ignore */ } }
  e.returnValue = true;
});
ipcMain.on('open-url', (_e, url: string) => { if (/^(https?|mailto|file):/i.test(url)) shell.openExternal(url); });
ipcMain.on('show-item', (_e, path: string) => shell.showItemInFolder(path));
ipcMain.on('beep', () => shell.beep());
ipcMain.on('set-title', (_e, t: { title: string; path?: string | null; edited?: boolean }) => {
  if (!win) return;
  win.setTitle(t.title);
  if (isMac) { win.setRepresentedFilename(t.path || ''); win.setDocumentEdited(!!t.edited); }
});
ipcMain.on('add-recent', (_e, path: string) => app.addRecentDocument(path));
ipcMain.on('set-lang', (_e, lang: Lang) => buildMenu(lang));
ipcMain.on('quit', () => { allowQuit = true; app.quit(); });
ipcMain.on('close-cancelled', () => { /* the user cancelled closing a document */ });
ipcMain.on('sleep', (e, ms: number) => { setTimeout(() => { e.returnValue = true; }, Math.max(0, Math.min(+ms || 0, 600000))); });
ipcMain.on('toggle-devtools', () => win?.webContents.toggleDevTools());
ipcMain.on('dock-icon', (_e, png: number[]) => { if (isMac && app.dock) app.dock.setIcon(nativeImage.createFromBuffer(Buffer.from(png))); });

// ------------------------------------------------------------------ lifecycle

app.on('before-quit', (e) => {
  if (allowQuit || !win || !rendererReady) return;
  e.preventDefault();
  win.webContents.send('app:close-request', 'quit');
});
app.on('window-all-closed', () => { if (!isMac || allowQuit) app.quit(); });
app.on('activate', () => { if (!win && app.isReady()) createWindow(); });

app.whenReady().then(() => {
  buildMenu(currentLang());
  createWindow();
});

// ribbon Cut / Copy / Paste act like the Edit menu roles
ipcMain.on('edit-role', (e, role: string) => {
  const wc = e.sender as any;
  if (['cut', 'copy', 'paste', 'pasteAndMatchStyle', 'selectAll', 'undo', 'redo'].includes(role)) wc[role]();
});
