/**
 * The Word application object model root: WordApp (the controller the UI talks to), the
 * Application / Global objects macros see, Documents, Templates, Options, Dialogs, FileDialog
 * and System; plus the macro runtime glue (one VBA interpreter per open document holding the
 * Normal template project, the attached template project and the document's own project).
 */
import { ComObject, defineMembers, ro, rw, method, dummy, Args, InvokeMode } from '../vba/com';
import { toNumber, toStr, toBool, deobj, toDate, nowDate, VbRuntimeError, EMPTY, LOCALE, MISSING, Cell } from '../vba/values';
import { VbaInterpreter, MacroHost, MacroError, FileSystem, ModuleRt, raiseHostEvent, hasEventSinks } from '../vba/interpreter';
import { WordDocument, stripAttributes } from '../model/document';
import { StyleSheet } from '../model/styles';
import { readDocx } from '../formats/docx/reader';
import { writeDocx } from '../formats/docx/writer';
import { DocContext } from './story';
import { UserFormBase } from './userform';
import { readFormDesigns, FormDesign } from '../vba/forms';
import { Clip } from './edit';
import { DocumentObj, WindowsObj } from './document';
import { WD_CONSTANTS, wdError } from './constants';
import * as coll from './collections';

// ------------------------------------------------------------------ host interface

export type SaveAnswer = 'save' | 'discard' | 'cancel';

export interface FileDialogRequest {
  kind: 'open' | 'save' | 'file' | 'folder';
  title?: string;
  multi?: boolean;
  initial?: string;
  filters?: { description: string; extensions: string }[];
  filterIndex?: number;
  buttonName?: string;
}

/** Services the application layer (Electron UI, tests, worker) provides to the object model. */
export interface WordAppHost {
  msgBox(prompt: string, buttons: number, title: string): number;
  inputBox(prompt: string, title: string, def: string): string | null;
  debugPrint?(text: string): void;
  fs?: FileSystem | null;
  readFile?(path: string): Uint8Array;
  writeFile?(path: string, data: Uint8Array): void;
  fileExists?(path: string): boolean;
  resolvePath?(path: string): string;
  environ?(name: string): string;
  userName?(): string;
  getClipboardText?(): string | null;
  setClipboardText?(text: string): void;
  openUrl?(url: string): void;
  statusBar?(text: string): void;
  print?(ctx: DocContext): void;
  exportPdf?(ctx: DocContext, path: string): void;
  fileDialog?(req: FileDialogRequest): string[] | null;
  confirmSave?(ctx: DocContext, name: string): SaveAnswer;
  /** Ask for the password of an encrypted document (null = cancelled). */
  askPassword?(fileName: string, wrong: boolean): string | null;
  /** A document was created/opened: the UI attaches a view (ctx.attachView) if it wants one. */
  documentOpened?(ctx: DocContext): void;
  documentClosed?(ctx: DocContext): void;
  documentActivated?(ctx: DocContext): void;
  documentSaved?(ctx: DocContext): void;
  windowChanged?(ctx: DocContext): void;
  /** Ask whether macros of a document may run (macro security). */
  allowMacros?(ctx: DocContext): boolean;
  reportMacroError?(err: MacroError, ctx: DocContext | null): void;
  /** Display a UserForm; for a modal form, return only once it is hidden or unloaded (form.visible false). */
  showUserForm?(form: UserFormBase, modal: boolean): void;
  hideUserForm?(form: UserFormBase): void;
  checkInterrupt?(): boolean;
  /** A macro started (true) or the outermost macro finished (false). */
  macroStateChanged?(running: boolean): void;
  beep?(): void;
  sleep?(ms: number): void;
  shell?(cmd: string, style: number): number;
  refresh?(): void;
  setTimer?(ms: number, fn: () => void): void;
  quit?(): void;
  createObject?(progId: string): any;
  saveNormal?(normal: WordDocument): void;
  appPath?: string;
  startupPath?: string;
  osVersion?: string;
}

/** Pluggable document formats (the full set lives in formats/index.ts). */
export interface FormatIO {
  load(bytes: Uint8Array, path: string, opts?: { password?: string }): WordDocument;
  /** Encode a document; fmt is a WdSaveFormat number. */
  save(wd: WordDocument, fmt: number, encoding?: number | null): Uint8Array;
  /** WdSaveFormat implied by a document's source format. */
  formatOf?(wd: WordDocument): number;
}

export const docxIO: FormatIO = {
  load: (bytes) => readDocx(bytes),
  save: (wd, fmt) => writeDocx(wd, fmt === 13 ? 'docm' : fmt === 14 ? 'dotx' : fmt === 15 ? 'dotm' : 'docx'),
};

const SOURCE_TO_FORMAT: Record<string, number> = { doc: 0, dot: 1, txt: 2, rtf: 6, html: 8, htm: 8, mht: 9, mhtml: 9, xml: 11, docx: 12, docm: 13, dotx: 14, dotm: 15, odt: 23, pdf: 12 };
const FORMAT_TO_SOURCE: Record<number, string> = { 0: 'doc', 1: 'dot', 2: 'txt', 3: 'txt', 4: 'txt', 5: 'txt', 6: 'rtf', 7: 'txt', 8: 'html', 9: 'mht', 10: 'html', 11: 'xml', 12: 'docx', 13: 'docm', 14: 'dotx', 15: 'dotm', 16: 'docx', 19: 'xml', 20: 'xml', 21: 'xml', 22: 'xml', 23: 'odt', 24: 'docx' };

const num = (a: Args, i: number, def: number) => (a.has(i) ? toNumber(a.get(i)) : def);
const str = (a: Args, i: number, def = '') => (a.has(i) ? toStr(a.get(i)) : def);
const single = (x: number) => Math.fround(x);

function baseName(p: string) { return p.split(/[\\/]/).pop() || p; }
function dirName(p: string) { const i = Math.max(p.lastIndexOf('/'), p.lastIndexOf('\\')); return i > 0 ? p.slice(0, i) : ''; }

// ------------------------------------------------------------------ the controller

export interface OpenOptions { password?: string; readOnly?: boolean; visible?: boolean; fireEvents?: boolean; isNew?: boolean; template?: string | null }

export class WordApp {
  /** Open documents, most recently opened first (the Documents collection order). */
  docs: DocContext[] = [];
  /** Window (activation) order, most recently activated first. */
  private zorder: DocContext[] = [];
  active: DocContext | null = null;
  clipboard: Clip | null = null;
  formatClip: any = null;
  lang: 'tr' | 'en';
  appObj: ApplicationObj;
  globalObj: GlobalObj;
  options: OptionsObj;
  io: FormatIO;
  normal: WordDocument | null = null;
  normalPath = 'Normal.dotm';
  templates = new Map<string, WordDocument>();
  screenUpdating = true;
  displayAlerts = -1;
  statusText = '';
  userNameOverride: string | null = null;
  userInitials = '';
  userAddress = '';
  visible = true;
  caption = 'Microsoft Word';
  activePrinter = '';
  autoMacrosDisabled = false;
  macrosDisabled = false;
  private untitled = 0;
  private interps = new Map<DocContext, VbaInterpreter>();
  /**
   * Projects that several documents use (Normal, attached templates): Word loads each once, so
   * their module-level variables and class modules are shared by every document.
   */
  private shared = new Map<WordDocument, { interp: VbaInterpreter; ctx: DocContext }>();
  private runStack: { interp: VbaInterpreter; ctx: DocContext }[] = [];
  private macroAllowed = new Map<DocContext, boolean>();
  profile = new Map<string, string>();

  constructor(public host: WordAppHost, opts: { lang?: 'tr' | 'en'; io?: FormatIO; normal?: WordDocument | null; normalPath?: string } = {}) {
    this.lang = opts.lang ?? 'en';
    this.io = opts.io ?? docxIO;
    this.normal = opts.normal ?? null;
    if (opts.normalPath) this.normalPath = opts.normalPath;
    this.appObj = new ApplicationObj(this);
    this.globalObj = new GlobalObj(this);
    this.options = new OptionsObj(this);
  }

  get userName(): string { return this.userNameOverride ?? this.host.userName?.() ?? (this.lang === 'tr' ? 'Kullanıcı' : 'User'); }
  get zoom(): number { return this.active ? (this.active.om as DocumentObj).window.zoom : 100; }

  windowOrder(): DocContext[] { return this.zorder.filter((c) => this.docs.includes(c)); }
  docObj(ctx: DocContext): DocumentObj { return ctx.om as DocumentObj; }

  // ---- files
  resolve(path: string): string { return this.host.resolvePath ? this.host.resolvePath(path) : path; }
  readFile(path: string): Uint8Array {
    if (!this.host.readFile) throw wdError(4198);
    const p = this.resolve(path);
    if (this.host.fileExists && !this.host.fileExists(p)) throw wdError(5174, `Sorry, we couldn't find your file. Was it moved, renamed, or deleted?\n(${p})`);
    try { return this.host.readFile(p); } catch (e: any) {
      if (e instanceof VbRuntimeError) throw e;
      throw wdError(5174, `Sorry, we couldn't find your file. Was it moved, renamed, or deleted?\n(${p})`);
    }
  }
  writeFile(path: string, data: Uint8Array) {
    if (!this.host.writeFile) throw wdError(4198);
    this.host.writeFile(this.resolve(path), data);
  }
  /** Parse a file into a document (used by Documents.Open, InsertFile, templates). */
  loadDocumentFile(path: string, opts: { password?: string } = {}): WordDocument {
    const p = this.resolve(path);
    const bytes = this.readFile(p);
    let wd: WordDocument;
    let password = opts.password;
    for (let attempt = 0; ; attempt++) {
      try { wd = this.io.load(bytes, p, password != null ? { password } : undefined); break; } catch (e: any) {
        if (e instanceof VbRuntimeError) throw e;
        if (e?.name === 'PasswordRequiredError') {
          // like Word: ask interactively when no (or a wrong) password was passed, up to 3 times
          const asked = attempt < 3 && this.host.askPassword ? this.host.askPassword(baseName(p), !!e.wrongPassword) : null;
          if (asked == null) {
            if (e.wrongPassword || password != null) throw new VbRuntimeError(5408, 'The password is incorrect. Word cannot open the document.');
            throw wdError(4198);
          }
          password = asked;
          continue;
        }
        throw new VbRuntimeError(5792, `The file appears to be corrupted. (${e?.message ?? e})`);
      }
    }
    wd.filePath = p;
    return wd;
  }

  // ---- documents
  /** Register a document and make it active. */
  addDocument(wd: WordDocument, opts: OpenOptions = {}): DocContext {
    const ctx = new DocContext(wd);
    const name = wd.filePath ? '' : `${this.lang === 'tr' ? 'Belge' : 'Document'}${++this.untitled}`;
    const d = new DocumentObj(this, ctx, name);
    d.readOnlyFile = !!opts.readOnly;
    ctx.visible = opts.visible !== false;
    ctx.saved = !opts.isNew || true;
    const prev = this.active;
    this.docs.unshift(ctx);
    this.zorder.unshift(ctx);
    this.active = ctx;
    this.host.documentOpened?.(ctx);
    if (ctx.visible) this.host.documentActivated?.(ctx);
    if (opts.fireEvents !== false) {
      this.fireDocumentEvent(ctx, opts.isNew ? 'New' : 'Open');
      if (this.docs.includes(ctx)) this.appEvent(opts.isNew ? 'NewDocument' : 'DocumentOpen', [d]);
    }
    if (this.docs.includes(ctx)) this.activationEvents(prev, ctx);
    return ctx;
  }

  openDocument(path: string, opts: OpenOptions = {}): DocContext {
    const p = this.resolve(path);
    const existing = this.docs.find((c) => c.wd.filePath && c.wd.filePath.toLowerCase() === p.toLowerCase());
    if (existing) { this.activate(existing); return existing; }
    const wd = this.loadDocumentFile(p, { password: opts.password });
    return this.addDocument(wd, opts);
  }

  newDocument(template?: string | null, opts: { asTemplate?: boolean; visible?: boolean } = {}): DocContext {
    let wd: WordDocument;
    if (template && !/^normal(\.dotm)?$/i.test(baseName(template))) {
      const tpl = this.loadDocumentFile(template);
      this.templates.set(tpl.filePath!.toLowerCase(), tpl);
      wd = this.loadDocumentFile(template);
      wd.attachedTemplate = tpl.filePath!;
      if (!opts.asTemplate) { wd.vba = null; wd.isTemplate = false; }
      wd.filePath = null;
      wd.sourceFormat = opts.asTemplate ? (tpl.vba ? 'dotm' : 'dotx') : 'docx';
    } else {
      wd = WordDocument.blank();
      if (this.normal) wd.styles = cloneStyles(this.normal.styles);
      wd.attachedTemplate = this.normalPath;
      wd.isTemplate = !!opts.asTemplate;
    }
    const ctx = this.addDocument(wd, { isNew: true, visible: opts.visible });
    ctx.saved = true;
    return ctx;
  }

  activate(ctx: DocContext) {
    if (!this.docs.includes(ctx)) throw wdError(5825);
    const prev = this.active;
    this.active = ctx;
    this.zorder = [ctx, ...this.zorder.filter((c) => c !== ctx)];
    this.host.documentActivated?.(ctx);
    this.activationEvents(prev, ctx);
  }

  /** WindowDeactivate / WindowActivate / DocumentChange when another document becomes active. */
  private activationEvents(prev: DocContext | null, next: DocContext | null) {
    if (prev === next || !hasEventSinks(this.appObj)) return;
    if (prev && this.docs.includes(prev)) { const d = this.docObj(prev); this.appEvent('WindowDeactivate', [d, d.window]); }
    if (next) { const d = this.docObj(next); this.appEvent('WindowActivate', [d, d.window]); }
    this.appEvent('DocumentChange', []);
  }

  /** Close a document. saveChanges: 0 don't save, -1 save, -2 prompt (WdSaveOptions). */
  closeDocument(ctx: DocContext, saveChanges = -2) {
    if (!this.docs.includes(ctx)) throw wdError(5825);
    const doc = this.docObj(ctx);
    // Application.DocumentBeforeClose(Doc, Cancel): a handler can keep the document open
    const cancel = new Cell(false, 'boolean');
    this.appEvent('DocumentBeforeClose', [doc, cancel]);
    if (toBool(cancel.v)) throw wdError(4198);
    if (!this.docs.includes(ctx)) return;
    this.fireDocumentEvent(ctx, 'Close');
    this.raiseEvent(doc, 'Close', []);
    if (!this.docs.includes(ctx)) return;
    if (!ctx.saved) {
      let ans: SaveAnswer = saveChanges === -1 ? 'save' : saveChanges === 0 ? 'discard' : 'cancel';
      if (saveChanges === -2) ans = this.host.confirmSave ? this.host.confirmSave(ctx, doc.name) : 'discard';
      if (ans === 'cancel') throw wdError(4198);
      if (ans === 'save' && !this.saveDocument(ctx, null, null)) throw wdError(4198);
    }
    const prev = this.active;
    this.docs = this.docs.filter((c) => c !== ctx);
    this.zorder = this.zorder.filter((c) => c !== ctx);
    this.interps.delete(ctx);
    this.macroAllowed.delete(ctx);
    (ctx.om as DocumentObj).closed = true;
    if (this.active === ctx) this.active = this.zorder[0] ?? null;
    this.host.documentClosed?.(ctx);
    if (this.active) this.host.documentActivated?.(this.active);
    if (prev === ctx) this.activationEvents(null, this.active);
  }

  /**
   * Application.DocumentBeforeSave(Doc, SaveAsUI, Cancel). Returns null when a handler cancelled
   * the save, else whether the Save As dialog is to be shown (a handler can ask for it).
   */
  beforeSave(ctx: DocContext, saveAsUI: boolean): boolean | null {
    const ui = new Cell(saveAsUI, 'boolean');
    const cancel = new Cell(false, 'boolean');
    this.appEvent('DocumentBeforeSave', [this.docObj(ctx), ui, cancel]);
    if (toBool(cancel.v)) return null;
    return toBool(ui.v);
  }

  /**
   * Save a document. path null = Save (prompting for a name when new); fmt = WdSaveFormat.
   * Returns false when a DocumentBeforeSave handler cancelled it. `eventFired`: the caller
   * already raised DocumentBeforeSave (the UI's Save As, before its dialog).
   */
  saveDocument(ctx: DocContext, path: string | null, fmt: number | null, encoding: number | null = null, eventFired = false): boolean {
    const wd = ctx.wd;
    const doc = this.docObj(ctx);
    let target = path;
    let askName = !target && (wd.sourceFormat === 'pdf' || !wd.filePath);
    if (!eventFired) {
      const r = this.beforeSave(ctx, askName);
      if (r === null) return false;
      if (r && !askName) { askName = true; target = null; }
    }
    if (!target) {
      target = askName ? null : wd.filePath;
      if (!target) {
        const picked = this.host.fileDialog?.({ kind: 'save', initial: doc.name.replace(/\.[^.]+$/, '') + '.docx', title: this.lang === 'tr' ? 'Farklı Kaydet' : 'Save As' });
        if (!picked || !picked.length) throw wdError(4198);
        target = picked[0];
        if (fmt === null) fmt = formatFromExtension(target) ?? 12;
      }
    }
    target = this.resolve(target);
    if (!/\.[A-Za-z0-9]{1,5}$/.test(baseName(target)) && path) {
      // Word appends the default extension of the format
      const f = fmt ?? this.formatOf(wd);
      target += ({ 0: '.doc', 1: '.dot', 2: '.txt', 6: '.rtf', 7: '.txt', 8: '.htm', 9: '.mht', 10: '.htm', 11: '.xml', 12: '.docx', 13: '.docm', 14: '.dotx', 15: '.dotm', 16: '.docx', 17: '.pdf', 23: '.odt' } as any)[f] ?? '.docx';
    }
    const format = fmt ?? this.formatOf(wd);
    if (format === 17 || format === 18) {
      if (!this.host.exportPdf) throw wdError(4198);
      this.host.exportPdf(ctx, target);
      return true;
    }
    const now = new Date();
    wd.props.modified = now.toISOString().replace(/\.\d+Z$/, 'Z');
    if (!wd.props.created) wd.props.created = wd.props.modified;
    wd.props.lastModifiedBy = this.userName;
    if (!wd.props.creator) wd.props.creator = this.userName;
    const bytes = this.io.save(wd, format, encoding);
    this.writeFile(target, bytes);
    wd.filePath = target;
    wd.sourceFormat = FORMAT_TO_SOURCE[format] ?? 'docx';
    wd.isTemplate = format === 1 || format === 14 || format === 15;
    doc.readOnlyFile = false;
    ctx.saved = true;
    this.host.documentSaved?.(ctx);
    this.host.windowChanged?.(ctx);
    return true;
  }

  formatOf(wd: WordDocument): number {
    if (this.io.formatOf) return this.io.formatOf(wd);
    return SOURCE_TO_FORMAT[wd.sourceFormat] ?? 12;
  }

  templateObj(path: string): TemplateObj {
    const isNormal = /^normal(\.dotm)?$/i.test(baseName(path)) || path === this.normalPath;
    return new TemplateObj(this, isNormal ? this.normalPath : path, isNormal ? 0 : 1);
  }

  // ---- macros
  /** Has the user allowed the macros of this document (asked once per document)? */
  macrosAllowed(ctx: DocContext): boolean {
    if (this.macrosDisabled) return false;
    let v = this.macroAllowed.get(ctx);
    if (v === undefined) {
      const hasOwn = ctx.wd.hasMacros();
      v = !hasOwn || (this.host.allowMacros ? this.host.allowMacros(ctx) : true);
      this.macroAllowed.set(ctx, v);
    }
    return v;
  }

  invalidateMacros(ctx?: DocContext) {
    if (!ctx) { this.interps.clear(); this.shared.clear(); return; }
    this.interps.delete(ctx);
    // the code of Normal or of a template changed: every document that uses it starts again
    if (this.shared.has(ctx.wd) || ctx.wd === this.normal || [...this.templates.values()].includes(ctx.wd)) {
      this.shared.delete(ctx.wd);
      this.interps.clear();
    }
  }

  /** The user's answer from the macro security bar ("Enable Content"). */
  setMacrosAllowed(ctx: DocContext, allowed: boolean) { this.macroAllowed.set(ctx, allowed); }
  macroDecision(ctx: DocContext): boolean | undefined { return this.macroAllowed.get(ctx); }

  /**
   * Run one line typed in the Immediate window (statements, or "? expr" to print a value).
   * Like the VBE, the line runs in the context of the document's project.
   */
  runImmediate(ctx: DocContext | null, line: string): void {
    const src = line.trim();
    if (!src) return;
    const body = src.startsWith('?') ? `Debug.Print ${src.slice(1)}` : /^print\s/i.test(src) ? `Debug.Print ${src.slice(6)}` : src;
    const c = ctx ?? this.active;
    if (!c) throw new MacroError({ number: 0, description: this.lang === 'tr' ? 'Açık belge yok.' : 'No document is open.', module: '', proc: '', line: 0 });
    const interp = this.interpreterFor(c);
    const name = '__Immediate__';
    interp.removeModules((m) => m.name === name);
    const mod = interp.addModule(name, 'standard', `Sub ImmediateLine()\n${body.replace(/:\s*$/, '')}\nEnd Sub\n`, 'Immediate');
    try {
      if (mod.compileError) throw new MacroError({ ...mod.compileError, line: 0 });
      const p = mod.findProc('immediateline')!;
      this.runIn(interp, c, () => interp.runProc(mod, p, []));
    } finally {
      interp.removeModules((m) => m.name === name);
    }
  }

  /** The VBA project that holds a document's code (created on demand for new modules). */
  ensureProject(wd: WordDocument): NonNullable<WordDocument['vba']> {
    if (!wd.vba) wd.vba = { name: 'Project', modules: [{ name: 'ThisDocument', type: 'document', code: 'Attribute VB_Name = "ThisDocument"\r\n' }], raw: null, dirty: true };
    return wd.vba;
  }

  /** Replace the code of a module edited in the Visual Basic Editor. */
  updateModuleCode(wd: WordDocument, moduleName: string, code: string) {
    const vba = this.ensureProject(wd);
    const m = vba.modules.find((x) => x.name.toLowerCase() === moduleName.toLowerCase());
    if (!m) throw wdError(5941);
    if (m.code === code) return;
    m.code = code;
    vba.dirty = true;
    this.afterProjectChange(wd);
  }

  addModule(wd: WordDocument, type: 'standard' | 'class', name?: string): string {
    const vba = this.ensureProject(wd);
    const base = type === 'class' ? 'Class' : 'Module';
    let n = name;
    if (!n) { let i = 1; while (vba.modules.some((m) => m.name.toLowerCase() === (base + i).toLowerCase())) i++; n = base + i; }
    const header = type === 'class'
      ? `Attribute VB_Name = "${n}"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n`
      : `Attribute VB_Name = "${n}"\r\n`;
    vba.modules.push({ name: n, type, code: header });
    vba.dirty = true;
    this.afterProjectChange(wd);
    return n;
  }

  removeModule(wd: WordDocument, name: string) {
    const vba = wd.vba;
    if (!vba) return;
    vba.modules = vba.modules.filter((m) => m.name.toLowerCase() !== name.toLowerCase() || m.type === 'document');
    vba.dirty = true;
    this.afterProjectChange(wd);
  }

  private afterProjectChange(wd: WordDocument) {
    // every interpreter that loaded this project (documents, Normal, templates) starts again
    if (wd === this.normal) { this.interps.clear(); this.shared.delete(wd); this.host.saveNormal?.(wd); return; }
    this.shared.delete(wd);
    for (const c of this.docs) {
      if (c.wd === wd) {
        this.interps.delete(c);
        // code the user writes in the editor runs (the security decision is made when a file is opened)
        if (!this.macroAllowed.has(c)) this.macroAllowed.set(c, true);
        c.saved = false;
        this.host.windowChanged?.(c);
      }
      else if (c.wd.attachedTemplate && wd.filePath && c.wd.attachedTemplate.toLowerCase() === wd.filePath.toLowerCase()) this.interps.delete(c);
    }
  }

  private attachedTemplateDoc(ctx: DocContext): WordDocument | null {
    const t = ctx.wd.attachedTemplate;
    if (!t || /^normal(\.dotm)?$/i.test(baseName(t)) || t === this.normalPath) return null;
    const key = t.toLowerCase();
    if (this.templates.has(key)) return this.templates.get(key)!;
    try {
      if (this.host.fileExists && !this.host.fileExists(t)) return null;
      const wd = this.loadDocumentFile(t);
      this.templates.set(key, wd);
      return wd;
    } catch { return null; }
  }

  private designCache = new WeakMap<object, Map<string, FormDesign>>();
  /** UserForm designs of a document's VBA project (parsed once). */
  formDesigns(wd: WordDocument): Map<string, FormDesign> {
    const vba = wd.vba;
    if (!vba) return new Map();
    let d = this.designCache.get(vba);
    if (!d) {
      d = readFormDesigns(vba.raw, vba.modules.filter((m) => m.type === 'form').map((m) => m.name));
      this.designCache.set(vba, d);
    }
    return d;
  }
  /** What UserForms need from the host. */
  get formHost() {
    const h = this.host;
    return {
      showUserForm: h.showUserForm ? (f: UserFormBase, modal: boolean) => h.showUserForm!(f, modal) : undefined,
      hideUserForm: (f: UserFormBase) => h.hideUserForm?.(f),
      refresh: () => h.refresh?.(),
    };
  }

  /** The VBA interpreter for a document (Normal + attached template + document projects). */
  interpreterFor(ctx: DocContext): VbaInterpreter {
    let interp = this.interps.get(ctx);
    if (interp) return interp;
    interp = this.newInterpreter(ctx);
    const doc = this.docObj(ctx);
    const addShared = (wd: WordDocument | null, projectName: string) => {
      if (!wd?.vba || wd === ctx.wd) return;
      const sp = this.sharedProject(wd, projectName);
      for (const rt of sp.interp.moduleOrder) {
        // standard and class modules: one copy (their variables keep one value for all documents)
        if (rt.type === 'standard' || rt.type === 'class') { interp!.addSharedModule(rt); continue; }
        // ThisDocument of a template stands for the document that uses it; forms belong to it too
        if (rt.type === 'document' && !/\S/.test(stripAttributes(rt.code))) continue;
        this.addProjectModule(interp!, wd, rt.name, rt.type, rt.code, rt.projectName, new TemplateDocBase(this, doc));
      }
    };
    addShared(this.normal, 'Normal');
    addShared(this.attachedTemplateDoc(ctx), 'TemplateProject');
    if (ctx.wd.vba) for (const m of ctx.wd.vba.modules) this.addProjectModule(interp, ctx.wd, m.name, m.type, m.code, ctx.wd.vba.name || 'Project', doc);
    this.interps.set(ctx, interp);
    return interp;
  }

  private newInterpreter(ctx: DocContext): VbaInterpreter {
    return new VbaInterpreter(this.macroHost(ctx), { locale: this.lang === 'tr' ? 'tr-TR' : 'en-US' });
  }

  private addProjectModule(interp: VbaInterpreter, wd: WordDocument, name: string, type: ModuleRt['type'], code: string, project: string, docBase: any): ModuleRt {
    const rt = interp.addModule(name, type, code, project);
    if (type === 'document') rt.hostBase = docBase;
    if (type === 'form') {
      const form = new UserFormBase(this.formHost, rt, this.formDesigns(wd).get(name.toLowerCase()) ?? null);
      form.interp = interp;
      rt.hostBase = form;
    }
    return rt;
  }

  /** The single loaded copy of a template project (Normal or an attached template). */
  private sharedProject(wd: WordDocument, projectName: string): { interp: VbaInterpreter; ctx: DocContext } {
    let sp = this.shared.get(wd);
    if (sp) return sp;
    const ctx = new DocContext(wd);
    const doc = new DocumentObj(this, ctx, wd === this.normal ? baseName(this.normalPath) : baseName(wd.filePath ?? 'Template.dotm'));
    const interp = this.newInterpreter(ctx);
    for (const m of wd.vba?.modules ?? []) this.addProjectModule(interp, wd, m.name, m.type, m.code, wd.vba!.name || projectName, doc);
    sp = { interp, ctx };
    this.shared.set(wd, sp);
    return sp;
  }

  /** The document (or template) whose project an interpreter runs. */
  private ctxOfInterp(interp: VbaInterpreter): DocContext | null {
    for (const [c, i] of this.interps) if (i === interp) return c;
    for (const sp of this.shared.values()) if (sp.interp === interp) return sp.ctx;
    return this.active;
  }

  macroHost(ctx: DocContext): MacroHost {
    const h = this.host;
    const app = this;
    return {
      msgBox: (p, b, t) => { if (app.screenUpdating) h.refresh?.(); return h.msgBox(p, b, t || 'Microsoft Word'); },
      inputBox: (p, t, d) => h.inputBox(p, t || 'Microsoft Word', d),
      debugPrint: (t) => h.debugPrint?.(t),
      fs: h.fs ?? null,
      environ: h.environ ? (n) => h.environ!(n) : undefined,
      globals: this.globalObj,
      constants: WD_CONSTANTS,
      createObject: (progId) => app.createObject(progId),
      getObject: (path, progId) => app.getObject(path, progId),
      checkInterrupt: h.checkInterrupt ? () => h.checkInterrupt!() : undefined,
      beep: h.beep ? () => h.beep!() : undefined,
      sleep: h.sleep ? (ms) => h.sleep!(ms) : undefined,
      shell: h.shell ? (c, s) => h.shell!(c, s) : undefined,
      refresh: () => { if (app.screenUpdating) h.refresh?.(); },
    };
    void ctx;
  }

  createObject(progId: string): any {
    const l = progId.toLowerCase();
    if (l === 'word.application' || l.startsWith('word.application.')) return this.appObj;
    if (l === 'word.document' || l.startsWith('word.document.')) return this.docObj(this.newDocument());
    return this.host.createObject?.(progId) ?? null;
  }
  getObject(path: string, progId: string): any {
    const l = (progId || '').toLowerCase();
    if (!path && (l.startsWith('word.application') || !l)) return this.appObj;
    if (path) return this.docObj(this.openDocument(path));
    throw new VbRuntimeError(429, 'ActiveX component can\'t create object');
  }

  /** The interpreter/document of the macro currently running (or the active document). */
  currentCtx(): DocContext | null {
    const top = this.runStack[this.runStack.length - 1];
    return top ? top.ctx : this.active;
  }
  get running(): boolean { return this.runStack.length > 0; }

  /** Run a macro by name. Throws MacroError at top level, VbRuntimeError when nested. */
  runMacro(name: string, args: any[] = [], ctx?: DocContext | null, ifExists = false): any {
    const c = ctx ?? this.currentCtx();
    if (!c) {
      // no document open: only Normal macros can run
      if (!this.normal) throw wdError(4248);
      return this.runInNormal(name, args, ifExists);
    }
    if (!this.macrosAllowed(c)) {
      if (ifExists) return EMPTY;
      throw new MacroError({ number: 0, description: this.lang === 'tr' ? 'Bu belgedeki makrolar devre dışı bırakıldı.' : 'Macros in this project are disabled.', module: '', proc: name, line: 0 });
    }
    const interp = this.interpreterFor(c);
    if (ifExists && !interp.findProcByName(name)) return EMPTY;
    return this.runIn(interp, c, () => interp.run(name, args));
  }

  private runInNormal(name: string, args: any[], ifExists: boolean): any {
    const { interp, ctx } = this.sharedProject(this.normal!, 'Normal');
    if (ifExists && !interp.findProcByName(name)) return EMPTY;
    return this.runIn(interp, ctx, () => interp.run(name, args));
  }

  /** Run code of a VBA project (the outermost call tells the host a macro is running). */
  runIn(interp: VbaInterpreter, ctx: DocContext, fn: () => any): any {
    const nested = this.runStack.length > 0;
    this.runStack.push({ interp, ctx });
    if (!nested) this.host.macroStateChanged?.(true);
    try {
      return fn();
    } catch (e: any) {
      if (nested && e instanceof MacroError) throw new VbRuntimeError(e.info.number || 440, e.info.description);
      throw e;
    } finally {
      this.runStack.pop();
      if (!nested) {
        this.screenUpdating = true;
        this.host.macroStateChanged?.(false);
        this.host.refresh?.();
      }
    }
  }

  // ---- events of objects held in WithEvents variables (Application, Document, controls)

  /** Raise an event of an OM object in every project that holds it WithEvents; true if a handler ran. */
  raiseEvent(source: any, event: string, args: any[]): boolean {
    if (this.macrosDisabled || !hasEventSinks(source)) return false;
    return raiseHostEvent(source, event, args, (interp, run) => {
      const c = this.ctxOfInterp(interp);
      try {
        if (c) this.runIn(interp, c, run); else run();
      } catch (e: any) {
        this.reportHandlerError(e, c);
      }
    });
  }
  /** Application events (Application_DocumentOpen …, in a class with WithEvents … As Application). */
  appEvent(event: string, args: any[]): boolean { return this.raiseEvent(this.appObj, event, args); }
  get hasAppEventSinks(): boolean { return !this.macrosDisabled && hasEventSinks(this.appObj); }

  private reportHandlerError(e: any, ctx: DocContext | null) {
    if (e instanceof MacroError) this.host.reportMacroError?.(e, ctx);
    else if (e instanceof VbRuntimeError) this.host.reportMacroError?.(new MacroError({ number: e.number, description: e.description ?? '', module: '', proc: '', line: 0 }), ctx);
    else throw e;
  }

  /** DocumentBeforePrint(Doc, Cancel): false when a handler cancelled the print. */
  beforePrint(ctx: DocContext): boolean {
    const cancel = new Cell(false, 'boolean');
    this.appEvent('DocumentBeforePrint', [this.docObj(ctx), cancel]);
    return !toBool(cancel.v);
  }

  /** WindowBeforeRightClick / WindowBeforeDoubleClick(Sel, Cancel): true when a handler cancelled. */
  beforeClick(ctx: DocContext, kind: 'right' | 'double'): boolean {
    if (!this.hasAppEventSinks || this.running) return false;
    const cancel = new Cell(false, 'boolean');
    this.appEvent(kind === 'right' ? 'WindowBeforeRightClick' : 'WindowBeforeDoubleClick', [this.docObj(ctx).selection, cancel]);
    return toBool(cancel.v);
  }

  /** WindowSelectionChange(Sel), raised by the UI when the user moves the selection. */
  selectionChanged(ctx: DocContext) {
    if (!this.hasAppEventSinks || this.running || !this.docs.includes(ctx)) return;
    this.appEvent('WindowSelectionChange', [this.docObj(ctx).selection]);
  }

  /** Run Document_<event> handlers (document project first, then templates) and Auto<event>. */
  fireDocumentEvent(ctx: DocContext, ev: 'Open' | 'New' | 'Close') {
    if (this.autoMacrosDisabled) return;
    const hasAny = ctx.wd.hasMacros() || this.normal?.hasMacros() || !!this.attachedTemplateDoc(ctx)?.hasMacros();
    if (!hasAny || !this.macrosAllowed(ctx)) return;
    let interp: VbaInterpreter;
    try { interp = this.interpreterFor(ctx); } catch { return; }
    const run = (fn: () => void) => {
      try { this.runIn(interp, ctx, fn); } catch (e: any) { this.reportHandlerError(e, ctx); }
    };
    const docMods = [...interp.moduleOrder].reverse().filter((m) => m.type === 'document');
    for (const m of docMods) {
      const p = m.ast ? m.findProc('document_' + ev.toLowerCase()) : undefined;
      if (p && p.kind === 'sub') run(() => interp.runProc(m, p, []));
    }
    // AutoOpen / AutoNew / AutoClose: the first one found (document, then templates)
    const autoName = 'auto' + ev.toLowerCase();
    const found = findAutoMacro(interp, autoName);
    if (found) run(() => interp.runProc(found.mod, found.proc, []));
  }

  /** AutoExec of the Normal template (application start). */
  fireAutoExec() {
    if (!this.normal?.hasMacros() || this.autoMacrosDisabled) return;
    try { this.runMacro('AutoExec', [], null, true); } catch (e: any) { if (e instanceof MacroError) this.host.reportMacroError?.(e, null); else throw e; }
  }

  listMacros(ctx: DocContext | null): { module: string; name: string; project: string }[] {
    if (!ctx) {
      // no document open: the macros of the Normal template
      if (!this.normal?.vba) return [];
      return this.sharedProject(this.normal, 'Normal').interp.listMacros();
    }
    try { return this.interpreterFor(ctx).listMacros(); } catch { return []; }
  }

  quit(saveChanges = -2) {
    for (const c of [...this.docs]) this.closeDocument(c, saveChanges);
    this.appEvent('Quit', []);
    this.host.quit?.();
  }
}

function findAutoMacro(interp: VbaInterpreter, autoName: string): { mod: ModuleRt; proc: any } | null {
  const mods = [...interp.moduleOrder].reverse();
  for (const m of mods) {
    if (!m.ast || m.type !== 'standard') continue;
    const p = m.findProc(autoName);
    if (p && p.kind === 'sub') return { mod: m, proc: p };
    if (m.lname === autoName) { const main = m.findProc('main'); if (main && main.kind === 'sub') return { mod: m, proc: main }; }
  }
  return null;
}

function cloneStyles(src: StyleSheet): StyleSheet {
  const s = new StyleSheet();
  s.docDefaults = JSON.parse(JSON.stringify(src.docDefaults));
  s.latentXml = src.latentXml;
  for (const d of src.styles.values()) s.add(JSON.parse(JSON.stringify(d)));
  return s;
}

export function formatFromExtension(path: string): number | null {
  const ext = (/\.([A-Za-z0-9]+)$/.exec(path)?.[1] || '').toLowerCase();
  return ({ doc: 0, dot: 1, txt: 2, rtf: 6, htm: 8, html: 8, mht: 9, mhtml: 9, xml: 11, docx: 12, docm: 13, dotx: 14, dotm: 15, pdf: 17, xps: 18, odt: 23 } as any)[ext] ?? null;
}

/** Host base of a template's ThisDocument module: behaves like the document using it. */
class TemplateDocBase extends ComObject {
  constructor(public app: WordApp, public doc: DocumentObj) { super(); }
  get className() { return 'Document'; }
  $has(name: string) { return this.doc.$has(name); }
  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null, value?: any) { return this.doc.$invoke(mode, name, pos, named, value); }
}


// ------------------------------------------------------------------ Documents

export class DocumentsObj extends ComObject {
  constructor(public app: WordApp) { super(); }
  get className() { return 'Documents'; }
  list(): DocumentObj[] { return this.app.docs.map((c) => c.om as DocumentObj); }
  $enum() { return this.list(); }
}
defineMembers(DocumentsObj, {
  Count: ro(function (this: DocumentsObj) { return this.app.docs.length; }),
  Item: ro(function (this: DocumentsObj, a) {
    const v = deobj(a.get(0));
    const l = this.list();
    if (typeof v === 'number') { if (v < 1 || v > l.length) throw wdError(5941); return l[v - 1]; }
    const n = toStr(v).toLowerCase();
    const d = l.find((x) => x.name.toLowerCase() === n || x.fullName.toLowerCase() === n);
    if (!d) throw new VbRuntimeError(4160, 'Bad file name.');
    return d;
  }, ['Index']),
  Add: method(['Template', 'NewTemplate', 'DocumentType', 'Visible'], function (this: DocumentsObj, a) {
    const ctx = this.app.newDocument(a.has(0) ? str(a, 0) || null : null, { asTemplate: a.has(1) ? toBool(a.get(1)) : false, visible: a.has(3) ? toBool(a.get(3)) : true });
    return ctx.om;
  }),
  Open: method(['FileName', 'ConfirmConversions', 'ReadOnly', 'AddToRecentFiles', 'PasswordDocument', 'PasswordTemplate', 'Revert', 'WritePasswordDocument', 'WritePasswordTemplate', 'Format', 'Encoding', 'Visible', 'OpenAndRepair', 'DocumentDirection', 'NoEncodingDialog', 'XMLTransform'], function (this: DocumentsObj, a) {
    const path = str(a, 0);
    if (!path) throw wdError(5174);
    const ctx = this.app.openDocument(path, { readOnly: a.has(2) ? toBool(a.get(2)) : false, visible: a.has(11) ? toBool(a.get(11)) : true, password: a.has(4) && str(a, 4) !== '' ? str(a, 4) : undefined });
    return ctx.om;
  }),
  OpenNoRepairDialog: method(['FileName', 'ConfirmConversions', 'ReadOnly', 'AddToRecentFiles', 'PasswordDocument', 'PasswordTemplate', 'Revert', 'WritePasswordDocument', 'WritePasswordTemplate', 'Format', 'Encoding', 'Visible'], function (this: DocumentsObj, a) {
    return this.app.openDocument(str(a, 0), { readOnly: a.has(2) ? toBool(a.get(2)) : false, visible: a.has(11) ? toBool(a.get(11)) : true, password: a.has(4) && str(a, 4) !== '' ? str(a, 4) : undefined }).om;
  }),
  Close: method(['SaveChanges', 'OriginalFormat', 'RouteDocument'], function (this: DocumentsObj, a) {
    const sc = a.has(0) ? toNumber(a.get(0)) : -2;
    for (const c of [...this.app.docs]) this.app.closeDocument(c, sc);
  }),
  Save: method(['NoPrompt', 'OriginalFormat'], function (this: DocumentsObj) {
    for (const c of this.app.docs) if (!c.saved) this.app.saveDocument(c, null, null);
  }),
  CanCheckOut: method(['FileName'], function () { return false; }),
  CheckOut: method(['FileName'], function () {}),
  AddBlogDocument: method([], function () { throw wdError(4198); }),
  Application: ro(function (this: DocumentsObj) { return this.app.appObj; }),
  Creator: ro(() => 1297307460),
  Parent: ro(function (this: DocumentsObj) { return this.app.appObj; }),
}, 'Item');

// ------------------------------------------------------------------ Templates

export class TemplateObj extends ComObject {
  saved = true;
  constructor(public app: WordApp, public path: string, public type: number) { super(); }
  get className() { return 'Template'; }
  get isNormal() { return this.type === 0; }
}
defineMembers(TemplateObj, {
  Name: ro(function (this: TemplateObj) { return baseName(this.path); }),
  FullName: ro(function (this: TemplateObj) { return this.path; }),
  Path: ro(function (this: TemplateObj) { return dirName(this.path); }),
  Type: ro(function (this: TemplateObj) { return this.type; }),
  Saved: rw(function (this: TemplateObj) { return this.saved; }, function (this: TemplateObj, v) { this.saved = toBool(v); }),
  Save: method([], function (this: TemplateObj) { if (this.isNormal && this.app.normal) this.app.host.saveNormal?.(this.app.normal); this.saved = true; }),
  OpenAsDocument: method([], function (this: TemplateObj) {
    if (this.isNormal && this.app.normal) return this.app.docObj(this.app.addDocument(this.app.normal, { fireEvents: false }));
    return this.app.docObj(this.app.openDocument(this.path, { fireEvents: false }));
  }),
  VBProject: ro(() => null),
  AutoTextEntries: ro(() => new coll.EmptyCollection('AutoTextEntries')),
  BuildingBlockEntries: ro(() => new coll.EmptyCollection('BuildingBlockEntries')),
  BuildingBlockTypes: ro(() => new coll.EmptyCollection('BuildingBlockTypes')),
  ListTemplates: ro(() => new coll.EmptyCollection('ListTemplates')),
  CustomDocumentProperties: ro(() => new coll.EmptyCollection('DocumentProperties')),
  BuiltInDocumentProperties: ro(() => new coll.EmptyCollection('DocumentProperties')),
  NoProofing: dummy(0), LanguageID: dummy(1033), LanguageIDFarEast: dummy(0), JustificationMode: dummy(0),
  KerningByAlgorithm: dummy(false), NoLineBreakAfter: dummy(''), NoLineBreakBefore: dummy(''), FarEastLineBreakLevel: dummy(0),
  Application: ro(function (this: TemplateObj) { return this.app.appObj; }),
  Creator: ro(() => 1297307460),
  Parent: ro(function (this: TemplateObj) { return this.app.appObj; }),
}, 'Name');

export class TemplatesObj extends ComObject {
  constructor(public app: WordApp) { super(); }
  get className() { return 'Templates'; }
  list(): TemplateObj[] {
    const out = [this.app.templateObj(this.app.normalPath)];
    const seen = new Set([this.app.normalPath.toLowerCase()]);
    for (const c of this.app.docs) {
      const t = c.wd.attachedTemplate;
      if (t && !seen.has(t.toLowerCase()) && !/^normal(\.dotm)?$/i.test(baseName(t))) { seen.add(t.toLowerCase()); out.push(this.app.templateObj(t)); }
    }
    return out;
  }
  $enum() { return this.list(); }
}
defineMembers(TemplatesObj, {
  Count: ro(function (this: TemplatesObj) { return this.list().length; }),
  Item: ro(function (this: TemplatesObj, a) {
    const v = deobj(a.get(0)); const l = this.list();
    if (typeof v === 'number') { if (v < 1 || v > l.length) throw wdError(5941); return l[v - 1]; }
    const n = toStr(v).toLowerCase();
    const t = l.find((x) => baseName(x.path).toLowerCase() === n || x.path.toLowerCase() === n);
    if (!t) throw wdError(5941);
    return t;
  }, ['Index']),
  LoadBuildingBlocks: method([], function () {}),
}, 'Item');

// ------------------------------------------------------------------ Options

const OPTION_DEFAULTS: Record<string, any> = {
  replaceselection: true, autowordselection: true, smartcutpaste: true, smartparaselection: true, allowdraganddrop: true,
  checkspellingasyoutype: true, checkgrammarasyoutype: true, checkgrammarwithspelling: true, suggestspellingcorrections: true,
  savenormalprompt: false, savepropertiesprompt: false, backgroundsave: true, createbackup: false, allowfastsave: false,
  confirmconversions: false, updatelinksatopen: true, overtype: false, printbackground: true, updatefieldsatprint: false,
  updatelinksatprint: false, printhiddentext: false, printfieldcodes: false, printdrawingobjects: true, printcomments: false,
  autoformatasyoutypereplacequotes: true, autoformatreplacequotes: true, autoformatasyoutypeapplynumberedlists: true,
  autoformatasyoutypeapplybulletedlists: true, autoformatasyoutypereplaceordinals: true, autoformatasyoutypereplacefractions: true,
  autoformatasyoutypereplacehyperlinks: true, autoformatasyoutypeapplyheadings: false, autoformatasyoutypeapplyborders: true,
  autoformatasyoutypeapplytables: true, autoformatasyoutypereplacesymbols: true, autoformatasyoutypedefinestyles: false,
  autoformatasyoutypeformatlistitembeginning: true, tabindentkey: true, insertedtextmark: 2, deletedtextmark: 1,
  pagination: true, wpdocnavkeys: false, wphelp: false, blueScreen: false, animatescreenmovements: true,
  defaultopenformat: 0, savenormaltemplate: true, saveinterval: 10, measurementunit: 1, usecharacterunit: false,
  displaypastedoptions: true, pasteadjustwordspacing: true, pasteadjustparagraphspacing: true, pastemergefromppt: true,
  pastemergelists: true, autokeyboardswitching: false, allowaccenteduppercase: false, insertorinsertsymbolsandexit: false,
  enablesound: false, sendmailattach: true, autocreatenewdrawings: false, shortmenunames: false, matchfuzzycase: false,
  allowreadingmode: false, warnbeforesavingprintingsendingmarkup: false, storersidonsave: true, showreadabilitystatistics: false,
  ignoreuppercase: true, ignoremixeddigits: true, ignoreinternetandfileaddresses: true, formatscanning: false, showformaterror: false,
  pasteformatbetweendocuments: 0, pasteformatbetweenstyleddocuments: 0, pasteformatfromexternalsource: 0, pasteformatwithinDocument: 0,
  printproperties: false, printreverse: false, printoddpagesinascendingorder: false, printevenpagesinascendingorder: false,
  mapPaperSize: true, defaulttray: '', defaulttrayid: 0, duplexprinting: false, updatestyleslist: true,
  usegermanspellingreform: false, defaultborderlinestyle: 1, defaultborderlinewidth: 4, defaultbordercolorindex: 0,
};

export class OptionsObj extends ComObject {
  store = new Map<string, any>();
  paths = new Map<number, string>();
  constructor(public app: WordApp) { super(); }
  get className() { return 'Options'; }
  get replaceSelection(): boolean { return toBool(this.get('replaceselection')); }
  get(l: string): any {
    if (this.store.has(l)) return this.store.get(l);
    if (l === 'measurementunit') return this.app.lang === 'tr' ? 1 : 0;
    return l in OPTION_DEFAULTS ? OPTION_DEFAULTS[l] : false;
  }
  $missingMember(mode: InvokeMode, name: string, _pos: any[], _named: any, value?: any): any {
    const l = name.toLowerCase();
    if (mode === 'let' || mode === 'set') { this.store.set(l, deobj(value)); return undefined; }
    return this.get(l);
  }
}
defineMembers(OptionsObj, {
  DefaultFilePath: rw(function (this: OptionsObj, a) {
    const p = num(a, 0, 0);
    if (this.paths.has(p)) return this.paths.get(p)!;
    const home = this.app.host.environ?.('HOME') || '';
    switch (p) {
      case 0: return home ? home + '/Documents' : '';
      case 2: case 1: return home ? home + '/Library/Group Containers/UBF8T346G9.Office/User Content/Templates' : '';
      case 8: return home ? home + '/Library/Group Containers/UBF8T346G9.Office/User Content/Startup/Word' : '';
      default: return '';
    }
  }, function (this: OptionsObj, v, a) { this.paths.set(num(a, 0, 0), toStr(v)); }, ['Path']),
  SetWPHelpOptions: method([], function () {}),
});

// ------------------------------------------------------------------ Dialogs / FileDialog

export class DialogObj extends ComObject {
  props = new Map<string, any>();
  constructor(public app: WordApp, public type: number) { super(); }
  get className() { return 'Dialog'; }
  $missingMember(mode: InvokeMode, name: string, _pos: any[], _named: any, value?: any): any {
    const l = name.toLowerCase();
    if (mode === 'let' || mode === 'set') { this.props.set(l, deobj(value)); return undefined; }
    if (this.props.has(l)) return this.props.get(l);
    if (l === 'name' && this.type === 84) return this.app.active ? this.app.docObj(this.app.active).name : '';
    return '';
  }
  show(execute: boolean): number {
    const app = this.app;
    const h = app.host;
    switch (this.type) {
      case 80: { // FileOpen
        const r = h.fileDialog?.({ kind: 'open', multi: true, initial: toStr(this.props.get('name') ?? '') });
        if (!r || !r.length) return 0;
        this.props.set('name', r[0]);
        if (execute) for (const p of r) app.openDocument(p);
        return -1;
      }
      case 84: { // FileSaveAs
        if (!app.active) throw wdError(4248);
        const r = h.fileDialog?.({ kind: 'save', initial: toStr(this.props.get('name') ?? app.docObj(app.active).name) });
        if (!r || !r.length) return 0;
        this.props.set('name', r[0]);
        if (execute) app.saveDocument(app.active, r[0], this.props.has('format') ? toNumber(this.props.get('format')) : formatFromExtension(r[0]));
        return -1;
      }
      case 79: if (execute) app.newDocument(); return -1; // FileNew
      case 88: case 87: if (!app.active) throw wdError(4248); if (execute) h.print?.(app.active); return -1; // FilePrint
      case 164: { // InsertFile
        const r = h.fileDialog?.({ kind: 'open' });
        if (!r || !r.length) return 0;
        if (execute && app.active) app.docObj(app.active).selection.insertFile(r[0], null);
        return -1;
      }
      case 163: { // InsertPicture
        const r = h.fileDialog?.({ kind: 'open', filters: [{ description: 'Pictures', extensions: '*.png;*.jpg;*.jpeg;*.gif;*.bmp' }] });
        if (!r || !r.length) return 0;
        if (execute && app.active) new coll.InlineShapesObj(app.active, app.active.main, null).$invoke('call', 'AddPicture', [r[0], false, true, app.docObj(app.active).selection.dup()]);
        return -1;
      }
      default: return 0;
    }
  }
}
defineMembers(DialogObj, {
  Show: method(['TimeOut'], function (this: DialogObj) { return this.show(true); }),
  Display: method(['TimeOut'], function (this: DialogObj) { return this.show(false); }),
  Execute: method([], function (this: DialogObj) {
    if (this.type === 80 && this.props.get('name')) this.app.openDocument(toStr(this.props.get('name')));
    if (this.type === 84 && this.props.get('name') && this.app.active) this.app.saveDocument(this.app.active, toStr(this.props.get('name')), this.props.has('format') ? toNumber(this.props.get('format')) : null);
  }),
  Update: method([], function () {}),
  Type: ro(function (this: DialogObj) { return this.type; }),
  DefaultTab: rw(function (this: DialogObj) { return this.props.get('defaulttab') ?? 0; }, function (this: DialogObj, v) { this.props.set('defaulttab', toNumber(v)); }),
  CommandName: ro(() => ''), CommandBarId: ro(() => 0),
  Application: ro(function (this: DialogObj) { return this.app.appObj; }),
});

export class DialogsObj extends ComObject {
  constructor(public app: WordApp) { super(); }
  get className() { return 'Dialogs'; }
}
defineMembers(DialogsObj, {
  Item: ro(function (this: DialogsObj, a) { return new DialogObj(this.app, num(a, 0, 0)); }, ['Index']),
  Count: ro(() => 230),
}, 'Item');

class FileDialogFiltersObj extends ComObject {
  list: { description: string; extensions: string }[] = [];
  get className() { return 'FileDialogFilters'; }
  $enum() { return this.list.map((f) => new FileDialogFilterObj(f)); }
}
class FileDialogFilterObj extends ComObject {
  constructor(public f: { description: string; extensions: string }) { super(); }
  get className() { return 'FileDialogFilter'; }
}
defineMembers(FileDialogFilterObj, {
  Description: ro(function (this: FileDialogFilterObj) { return this.f.description; }),
  Extensions: ro(function (this: FileDialogFilterObj) { return this.f.extensions; }),
});
defineMembers(FileDialogFiltersObj, {
  Count: ro(function (this: FileDialogFiltersObj) { return this.list.length; }),
  Item: ro(function (this: FileDialogFiltersObj, a) { const f = this.list[num(a, 0, 1) - 1]; if (!f) throw new VbRuntimeError(5); return new FileDialogFilterObj(f); }, ['Index']),
  Add: method(['Description', 'Extensions', 'Position'], function (this: FileDialogFiltersObj, a) {
    const f = { description: str(a, 0), extensions: str(a, 1) };
    const pos = a.has(2) ? num(a, 2, this.list.length + 1) : this.list.length + 1;
    this.list.splice(pos - 1, 0, f);
    return new FileDialogFilterObj(f);
  }),
  Clear: method([], function (this: FileDialogFiltersObj) { this.list = []; }),
  Delete: method(['filter'], function (this: FileDialogFiltersObj, a) { if (a.has(0)) this.list.splice(num(a, 0, 1) - 1, 1); else this.list = []; }),
}, 'Item');

class SelectedItemsObj extends ComObject {
  constructor(public items: string[]) { super(); }
  get className() { return 'FileDialogSelectedItems'; }
  $enum() { return this.items; }
}
defineMembers(SelectedItemsObj, {
  Count: ro(function (this: SelectedItemsObj) { return this.items.length; }),
  Item: ro(function (this: SelectedItemsObj, a) { const i = num(a, 0, 1); if (i < 1 || i > this.items.length) throw new VbRuntimeError(5); return this.items[i - 1]; }, ['Index']),
}, 'Item');

export class FileDialogObj extends ComObject {
  title = '';
  multi = false;
  initial = '';
  buttonName = '';
  filterIndex = 1;
  filters = new FileDialogFiltersObj();
  selected: string[] = [];
  constructor(public app: WordApp, public type: number) {
    super();
    if (type === 1 || type === 3) this.filters.list = [{ description: this.app.lang === 'tr' ? 'Tüm Dosyalar' : 'All Files', extensions: '*.*' }];
  }
  get className() { return 'FileDialog'; }
}
defineMembers(FileDialogObj, {
  Show: method([], function (this: FileDialogObj) {
    const kind = ({ 1: 'open', 2: 'save', 3: 'file', 4: 'folder' } as any)[this.type] ?? 'open';
    const r = this.app.host.fileDialog?.({ kind, title: this.title || undefined, multi: this.multi, initial: this.initial || undefined, filters: this.filters.list, filterIndex: this.filterIndex, buttonName: this.buttonName || undefined });
    if (!r || !r.length) { this.selected = []; return 0; }
    this.selected = r;
    return -1;
  }),
  Execute: method([], function (this: FileDialogObj) {
    if (this.type === 1) for (const p of this.selected) this.app.openDocument(p);
    else if (this.type === 2 && this.selected[0] && this.app.active) this.app.saveDocument(this.app.active, this.selected[0], formatFromExtension(this.selected[0]));
  }),
  Title: rw(function (this: FileDialogObj) { return this.title; }, function (this: FileDialogObj, v) { this.title = toStr(v); }),
  AllowMultiSelect: rw(function (this: FileDialogObj) { return this.multi; }, function (this: FileDialogObj, v) { this.multi = toBool(v); }),
  InitialFileName: rw(function (this: FileDialogObj) { return this.initial; }, function (this: FileDialogObj, v) { this.initial = toStr(v); }),
  ButtonName: rw(function (this: FileDialogObj) { return this.buttonName; }, function (this: FileDialogObj, v) { this.buttonName = toStr(v); }),
  FilterIndex: rw(function (this: FileDialogObj) { return this.filterIndex; }, function (this: FileDialogObj, v) { this.filterIndex = toNumber(v); }),
  Filters: ro(function (this: FileDialogObj) { return this.filters; }),
  SelectedItems: ro(function (this: FileDialogObj) { return new SelectedItemsObj(this.selected); }),
  InitialView: dummy(0), Item: ro(function (this: FileDialogObj) { return this.title; }),
  DialogType: ro(function (this: FileDialogObj) { return this.type; }),
  Application: ro(function (this: FileDialogObj) { return this.app.appObj; }),
});

// ------------------------------------------------------------------ System and stubs

export class SystemObj extends ComObject {
  constructor(public app: WordApp) { super(); }
  get className() { return 'System'; }
  iniPath(file: string) { return this.app.resolve(file); }
  readIni(file: string): Map<string, Map<string, string>> {
    const out = new Map<string, Map<string, string>>();
    let text = '';
    try { text = new TextDecoder().decode(this.app.readFile(file)); } catch { return out; }
    let sec = '';
    for (const line of text.split(/\r?\n/)) {
      const m = /^\s*\[(.*)\]\s*$/.exec(line);
      if (m) { sec = m[1].toLowerCase(); if (!out.has(sec)) out.set(sec, new Map()); continue; }
      const kv = /^\s*([^=;]+?)\s*=\s*(.*)$/.exec(line);
      if (kv) { if (!out.has(sec)) out.set(sec, new Map()); out.get(sec)!.set(kv[1].toLowerCase(), kv[2]); }
    }
    return out;
  }
}
defineMembers(SystemObj, {
  OperatingSystem: ro(() => 'Macintosh'),
  Version: ro(function (this: SystemObj) { return this.app.host.osVersion || '14.0'; }),
  ProcessorType: ro(() => 'arm64'),
  ComputerType: ro(() => 'Macintosh'),
  Country: ro(function (this: SystemObj) { return this.app.lang === 'tr' ? 90 : 1; }),
  LanguageDesignation: ro(function (this: SystemObj) { return this.app.lang === 'tr' ? 'Türkçe' : 'English (United States)'; }),
  HorizontalResolution: ro(() => 1440), VerticalResolution: ro(() => 900),
  FreeDiskSpace: ro(() => 100 * 1024 * 1024 * 1024),
  MathCoprocessorInstalled: ro(() => true), MouseAvailable: ro(() => true),
  Cursor: dummy(0), QuickTime: ro(() => false), MacintoshName: ro(() => 'Macintosh HD'),
  PrivateProfileString: rw(function (this: SystemObj, a) {
    const ini = this.readIni(str(a, 0));
    return ini.get(str(a, 1).toLowerCase())?.get(str(a, 2).toLowerCase()) ?? '';
  }, function (this: SystemObj, v, a) {
    const file = str(a, 0), sec = str(a, 1), key = str(a, 2);
    let text = '';
    try { text = new TextDecoder().decode(this.app.readFile(file)); } catch { text = ''; }
    const lines = text ? text.split(/\r?\n/) : [];
    let si = lines.findIndex((l) => l.trim().toLowerCase() === `[${sec.toLowerCase()}]`);
    if (si < 0) { lines.push(`[${sec}]`, `${key}=${toStr(v)}`); }
    else {
      let j = si + 1; let done = false;
      while (j < lines.length && !/^\s*\[/.test(lines[j])) {
        const kv = /^\s*([^=;]+?)\s*=/.exec(lines[j]);
        if (kv && kv[1].toLowerCase() === key.toLowerCase()) { lines[j] = `${key}=${toStr(v)}`; done = true; break; }
        j++;
      }
      if (!done) lines.splice(j, 0, `${key}=${toStr(v)}`);
      void si; si = -1;
    }
    this.app.writeFile(file, new TextEncoder().encode(lines.join('\n') + '\n'));
  }, ['FileName', 'Section', 'Key']),
  ProfileString: rw(function (this: SystemObj, a) { return this.app.profile.get(`${str(a, 0)}\\${str(a, 1)}`.toLowerCase()) ?? ''; },
    function (this: SystemObj, v, a) { this.app.profile.set(`${str(a, 0)}\\${str(a, 1)}`.toLowerCase(), toStr(v)); }, ['Section', 'Key']),
  Connect: method(['Path', 'Drive', 'Password'], function () {}),
  MSInfo: method([], function () {}),
});

class GenericStub extends ComObject {
  props = new Map<string, any>();
  constructor(public name: string, public app: WordApp) { super(); }
  get className() { return this.name; }
  $missingMember(mode: InvokeMode, name: string, _pos: any[], _named: any, value?: any): any {
    const l = name.toLowerCase();
    if (mode === 'let' || mode === 'set') { this.props.set(l, value); return undefined; }
    if (this.props.has(l)) return this.props.get(l);
    if (l === 'count') return 0;
    if (l === 'application') return this.app.appObj;
    if (l === 'visible' || l === 'enabled') return true;
    return mode === 'call' ? EMPTY : new GenericStub(name, this.app);
  }
  $enum() { return []; }
}

class WordBasicObj extends ComObject {
  constructor(public app: WordApp) { super(); }
  get className() { return 'WordBasic'; }
  $missingMember(mode: InvokeMode, name: string, pos: any[]): any {
    const l = name.toLowerCase().replace(/\$$/, '');
    switch (l) {
      case 'disableautomacros': this.app.autoMacrosDisabled = pos.length ? toBool(pos[0]) : true; return EMPTY;
      case 'msgbox': return this.app.host.msgBox(toStr(pos[0] ?? ''), toNumber(pos[2] ?? 0), toStr(pos[1] ?? 'Microsoft Word'));
      case 'filename': case 'filenamefromwindow': return this.app.active ? this.app.docObj(this.app.active).fullName : '';
      case 'fileclose': if (this.app.active) this.app.closeDocument(this.app.active, pos.length ? toNumber(pos[0]) : -2); return EMPTY;
      case 'filesave': if (this.app.active) this.app.saveDocument(this.app.active, null, null); return EMPTY;
      case 'screenupdating': this.app.screenUpdating = pos.length ? toBool(pos[0]) : true; return EMPTY;
      case 'sortarray': return EMPTY;
      default: void mode; return EMPTY;
    }
  }
}

// ------------------------------------------------------------------ Application

const FONT_NAMES = ['Arial', 'Arial Black', 'Avenir', 'Avenir Next', 'Baskerville', 'Calibri', 'Calibri Light', 'Cambria', 'Candara',
  'Century Gothic', 'Consolas', 'Constantia', 'Corbel', 'Courier', 'Courier New', 'Didot', 'Futura', 'Garamond', 'Geneva', 'Georgia',
  'Gill Sans', 'Helvetica', 'Helvetica Neue', 'Impact', 'Lucida Grande', 'Menlo', 'Monaco', 'Optima', 'Palatino', 'Segoe UI',
  'SF Pro', 'Symbol', 'Tahoma', 'Times', 'Times New Roman', 'Trebuchet MS', 'Verdana', 'Webdings', 'Wingdings'];

class FontNamesObj extends ComObject {
  get className() { return 'FontNames'; }
  $enum() { return FONT_NAMES; }
}
defineMembers(FontNamesObj, {
  Count: ro(() => FONT_NAMES.length),
  Item: ro(function (_a: Args) { const i = num(_a, 0, 1); if (i < 1 || i > FONT_NAMES.length) throw wdError(5941); return FONT_NAMES[i - 1]; }, ['Index']),
}, 'Item');

export class ApplicationObj extends ComObject {
  private stubs = new Map<string, ComObject>();
  constructor(public app: WordApp) { super(); }
  get className() { return 'Application'; }
  activeDoc(): DocumentObj {
    const c = this.app.active;
    if (!c) throw wdError(4248);
    return c.om as DocumentObj;
  }
  stub(name: string): ComObject {
    let s = this.stubs.get(name);
    if (!s) { s = new GenericStub(name, this.app); this.stubs.set(name, s); }
    return s;
  }
}

const RUN_PARAMS = ['MacroName', ...Array.from({ length: 30 }, (_, i) => `varg${i + 1}`)];

defineMembers(ApplicationObj, {
  Name: ro(() => 'Microsoft Word'),
  Version: ro(() => '16.0'),
  Build: ro(() => '16.92'),
  Application: ro(function (this: ApplicationObj) { return this; }),
  Parent: ro(function (this: ApplicationObj) { return this; }),
  Creator: ro(() => 1297307460),
  ActiveDocument: ro(function (this: ApplicationObj) { return this.activeDoc(); }),
  ActiveWindow: ro(function (this: ApplicationObj) { return this.activeDoc().window; }),
  Selection: ro(function (this: ApplicationObj) { return this.activeDoc().selection; }),
  Documents: ro(function (this: ApplicationObj) { return new DocumentsObj(this.app); }),
  Windows: ro(function (this: ApplicationObj) { return new WindowsObj(this.app); }),
  Templates: ro(function (this: ApplicationObj) { return new TemplatesObj(this.app); }),
  NormalTemplate: ro(function (this: ApplicationObj) { return this.app.templateObj(this.app.normalPath); }),
  Options: ro(function (this: ApplicationObj) { return this.app.options; }),
  Dialogs: ro(function (this: ApplicationObj) { return new DialogsObj(this.app); }),
  FileDialog: ro(function (this: ApplicationObj, a) { return new FileDialogObj(this.app, num(a, 0, 1)); }, ['FileDialogType']),
  System: ro(function (this: ApplicationObj) { return new SystemObj(this.app); }),
  ListGalleries: ro(() => new coll.ListGalleriesObj()),
  FontNames: ro(() => new FontNamesObj()),
  PortraitFontNames: ro(() => new FontNamesObj()),
  LandscapeFontNames: ro(() => new FontNamesObj()),
  MacroContainer: ro(function (this: ApplicationObj) {
    const ctx = this.app.currentCtx();
    return ctx ? ctx.om : this.app.templateObj(this.app.normalPath);
  }),
  ScreenUpdating: rw(function (this: ApplicationObj) { return this.app.screenUpdating; }, function (this: ApplicationObj, v) {
    this.app.screenUpdating = toBool(v);
    if (this.app.screenUpdating) this.app.host.refresh?.();
  }),
  ScreenRefresh: method([], function (this: ApplicationObj) { this.app.host.refresh?.(); }),
  DisplayAlerts: rw(function (this: ApplicationObj) { return this.app.displayAlerts; }, function (this: ApplicationObj, v) {
    const x = deobj(v);
    this.app.displayAlerts = typeof x === 'boolean' ? (x ? -1 : 0) : toNumber(x);
  }),
  StatusBar: rw(function (this: ApplicationObj) { return this.app.statusText; }, function (this: ApplicationObj, v) {
    const x = deobj(v);
    this.app.statusText = typeof x === 'boolean' ? '' : toStr(x);
    this.app.host.statusBar?.(this.app.statusText);
  }),
  DisplayStatusBar: dummy(true), DisplayRecentFiles: dummy(true), DisplayScrollBars: dummy(true), DisplayScreenTips: dummy(true),
  DisplayAutoCompleteTips: dummy(true), DisplayDocumentInformationPanel: dummy(false), ShowWindowsInTaskbar: dummy(true),
  ShowStartupDialog: dummy(false), ShowVisualBasicEditor: dummy(false), EnableCancelKey: dummy(1), AutomationSecurity: dummy(1),
  FeatureInstall: dummy(0), DefaultSaveFormat: dummy(''), DefaultTableSeparator: dummy('-'), DefaultLegalBlackline: dummy(false),
  BrowseExtraFileTypes: dummy(''), CustomizationContext: dummy(null), ChangeFileOpenDirectory: method(['Path'], function () {}),
  Visible: rw(function (this: ApplicationObj) { return this.app.visible; }, function (this: ApplicationObj, v) { this.app.visible = toBool(v); }),
  Caption: rw(function (this: ApplicationObj) { return this.app.caption; }, function (this: ApplicationObj, v) { this.app.caption = toStr(v); }),
  WindowState: dummy(0), Width: dummy(1024), Height: dummy(768), Left: dummy(0), Top: dummy(0), UsableWidth: dummy(1024), UsableHeight: dummy(700),
  ActivePrinter: rw(function (this: ApplicationObj) { return this.app.activePrinter; }, function (this: ApplicationObj, v) { this.app.activePrinter = toStr(v); }),
  Path: ro(function (this: ApplicationObj) { return this.app.host.appPath || '/Applications/NewWord.app/Contents/MacOS'; }),
  StartupPath: rw(function (this: ApplicationObj) { return this.app.host.startupPath || ''; }, function () {}),
  PathSeparator: ro(() => '/'),
  UserName: rw(function (this: ApplicationObj) { return this.app.userName; }, function (this: ApplicationObj, v) { this.app.userNameOverride = toStr(v); }),
  UserInitials: rw(function (this: ApplicationObj) { return this.app.userInitials || this.app.userName.split(/\s+/).map((w) => w[0] || '').join('').toUpperCase(); }, function (this: ApplicationObj, v) { this.app.userInitials = toStr(v); }),
  UserAddress: rw(function (this: ApplicationObj) { return this.app.userAddress; }, function (this: ApplicationObj, v) { this.app.userAddress = toStr(v); }),
  Language: ro(function (this: ApplicationObj) { return this.app.lang === 'tr' ? 1055 : 1033; }),
  Keyboard: method(['LangId'], function (this: ApplicationObj) { return this.app.lang === 'tr' ? 1055 : 1033; }),
  KeyboardLatin: method([], function () {}), KeyboardBidi: method([], function () {}), ToggleKeyboard: method([], function () {}),
  International: ro(function (this: ApplicationObj, a) {
    const i = num(a, 0, 0);
    switch (i) {
      case 17: return LOCALE.decimal === ',' ? ';' : ',';
      case 18: return LOCALE.decimal;
      case 19: return LOCALE.group;
      case 20: return LOCALE.currency;
      case 21: return LOCALE.time24;
      case 22: return LOCALE.am;
      case 23: return LOCALE.pm;
      case 24: return ':';
      case 25: return LOCALE.dateSep;
      case 26: return this.app.lang === 'tr' ? 1055 : 1033;
      case 27: return '(';
      case 28: return ')';
      default: return '';
    }
  }, ['Index']),
  CapsLock: ro(() => false), NumLock: ro(() => false), MathCoprocessorAvailable: ro(() => true), MouseAvailable: ro(() => true),
  IsSandboxed: ro(() => false), Interactive: dummy(true), Assistance: ro(() => null), Assistant: ro(() => null),
  Run: method(RUN_PARAMS, function (this: ApplicationObj, a) {
    const name = str(a, 0);
    const args: any[] = [];
    for (let i = 1; i <= 30; i++) { if (!a.has(i)) { if (i <= a.pos.length) { args.push(MISSING); continue; } break; } args.push(a.get(i)); }
    while (args.length && args[args.length - 1] === MISSING) args.pop();
    return this.app.runMacro(name, args);
  }),
  OnTime: method(['When', 'Name', 'Tolerance'], function (this: ApplicationObj, a) {
    const when = toDate(a.get(0)).v;
    const now = nowDate().v;
    const ms = Math.max(0, Math.round((when - now) * 86400000));
    const name = str(a, 1);
    const fire = () => {
      try { this.app.runMacro(name); } catch (e: any) { if (e instanceof MacroError) this.app.host.reportMacroError?.(e, this.app.active); }
    };
    if (this.app.host.setTimer) this.app.host.setTimer(ms, fire); else setTimeout(fire, ms);
  }),
  Quit: method(['SaveChanges', 'OriginalFormat', 'RouteDocument'], function (this: ApplicationObj, a) { this.app.quit(a.has(0) ? toNumber(a.get(0)) : -2); }),
  Activate: method([], function () {}),
  Move: method(['Left', 'Top'], function () {}),
  Resize: method(['Width', 'Height'], function () {}),
  NewWindow: method([], function (this: ApplicationObj) { return this.activeDoc().window; }),
  PrintOut: method(['Background'], function (this: ApplicationObj) { const c = this.activeDoc().ctx; if (this.app.beforePrint(c)) this.app.host.print?.(c); }),
  Repeat: method(['Times'], function () { return false; }),
  Help: method(['HelpType'], function () {}),
  CentimetersToPoints: method(['Centimeters'], function (a: Args) { return single(toNumber(a.get(0)) * 72 / 2.54); }),
  InchesToPoints: method(['Inches'], function (a: Args) { return single(toNumber(a.get(0)) * 72); }),
  LinesToPoints: method(['Lines'], function (a: Args) { return single(toNumber(a.get(0)) * 12); }),
  MillimetersToPoints: method(['Millimeters'], function (a: Args) { return single(toNumber(a.get(0)) * 72 / 25.4); }),
  PicasToPoints: method(['Picas'], function (a: Args) { return single(toNumber(a.get(0)) * 12); }),
  PixelsToPoints: method(['Pixels', 'fVertical'], function (a: Args) { return single(toNumber(a.get(0)) * 0.75); }),
  PointsToCentimeters: method(['Points'], function (a: Args) { return single(toNumber(a.get(0)) * 2.54 / 72); }),
  PointsToInches: method(['Points'], function (a: Args) { return single(toNumber(a.get(0)) / 72); }),
  PointsToLines: method(['Points'], function (a: Args) { return single(toNumber(a.get(0)) / 12); }),
  PointsToMillimeters: method(['Points'], function (a: Args) { return single(toNumber(a.get(0)) * 25.4 / 72); }),
  PointsToPicas: method(['Points'], function (a: Args) { return single(toNumber(a.get(0)) / 12); }),
  PointsToPixels: method(['Points', 'fVertical'], function (a: Args) { return single(toNumber(a.get(0)) / 0.75); }),
  CleanString: method(['String'], function (a: Args) {
    return str(a, 0).replace(/\r\x07/g, '\r').replace(/\x07/g, '').replace(/\x1e/g, '-').replace(/\x1f/g, '')
      .replace(/ /g, ' ').replace(/[\x0b\x0c\x0e]/g, ' ').replace(/[\x01-\x08\x0a\x0f-\x1d]/g, '');
  }),
  CheckSpelling: method(['Word'], function () { return true; }),
  CheckGrammar: method(['String'], function () { return true; }),
  GetSpellingSuggestions: method(['Word'], function () { return new coll.EmptyCollection('SpellingSuggestions'); }),
  BuildKeyCode: method(['Arg1', 'Arg2', 'Arg3', 'Arg4'], function (a: Args) { let n = 0; for (let i = 0; i < 4; i++) if (a.has(i)) n += toNumber(a.get(i)); return n; }),
  KeyString: method(['KeyCode', 'KeyCode2'], function () { return ''; }),
  FindKey: ro(function (this: ApplicationObj) { return this.stub('KeyBinding'); }, ['KeyCode', 'KeyCode2']),
  KeysBoundTo: ro(function (this: ApplicationObj) { return this.stub('KeysBoundTo'); }, ['KeyCategory', 'Command', 'CommandParameter']),
  KeyBindings: ro(function (this: ApplicationObj) { return this.stub('KeyBindings'); }),
  CommandBars: ro(function (this: ApplicationObj) { return this.stub('CommandBars'); }),
  AutoCorrect: ro(function (this: ApplicationObj) { return this.stub('AutoCorrect'); }),
  AutoCorrectEmail: ro(function (this: ApplicationObj) { return this.stub('AutoCorrect'); }),
  AutoCaptions: ro(function (this: ApplicationObj) { return this.stub('AutoCaptions'); }),
  CaptionLabels: ro(function (this: ApplicationObj) { return this.stub('CaptionLabels'); }),
  RecentFiles: ro(function (this: ApplicationObj) { return this.stub('RecentFiles'); }),
  AddIns: ro(function (this: ApplicationObj) { return this.stub('AddIns'); }),
  COMAddIns: ro(function (this: ApplicationObj) { return this.stub('COMAddIns'); }),
  CustomDictionaries: ro(function (this: ApplicationObj) { return this.stub('Dictionaries'); }),
  FileConverters: ro(function (this: ApplicationObj) { return this.stub('FileConverters'); }),
  Languages: ro(function (this: ApplicationObj) { return this.stub('Languages'); }),
  LanguageSettings: ro(function (this: ApplicationObj) { return this.stub('LanguageSettings'); }),
  Tasks: ro(function (this: ApplicationObj) { return this.stub('Tasks'); }),
  VBE: ro(function (this: ApplicationObj) { return this.stub('VBE'); }),
  Browser: ro(function (this: ApplicationObj) { return this.stub('Browser'); }),
  EmailOptions: ro(function (this: ApplicationObj) { return this.stub('EmailOptions'); }),
  MailingLabel: ro(function (this: ApplicationObj) { return this.stub('MailingLabel'); }),
  MailMessage: ro(function (this: ApplicationObj) { return this.stub('MailMessage'); }),
  SynonymInfo: ro(function (this: ApplicationObj) { return this.stub('SynonymInfo'); }, ['Word', 'LanguageID']),
  HangulHanjaDictionaries: ro(function (this: ApplicationObj) { return this.stub('HangulHanjaConversionDictionaries'); }),
  PickerDialog: ro(function (this: ApplicationObj) { return this.stub('PickerDialog'); }),
  OpenAttachmentsInFullScreen: dummy(false), SpecialMode: ro(() => false), PrintPreview: dummy(false),
  WordBasic: ro(function (this: ApplicationObj) { return new WordBasicObj(this.app); }),
  IsObjectValid: ro(function (this: ApplicationObj, a) { const o = a.get(0); return !(o instanceof DocumentObj && o.closed); }, ['Object']),
  OrganizerCopy: method(['Source', 'Destination', 'Name', 'Object'], function (this: ApplicationObj, a) {
    const findDoc = (p: string) => this.app.docs.find((c) => { const d = c.om as DocumentObj; return d.fullName.toLowerCase() === p.toLowerCase() || d.name.toLowerCase() === p.toLowerCase(); });
    const src = findDoc(str(a, 0)), dst = findDoc(str(a, 1));
    const obj = num(a, 3, 0);
    if (!src || !dst || obj !== 0) return;
    const d = src.wd.styles.find(str(a, 2));
    if (d) { dst.wd.styles.add(JSON.parse(JSON.stringify(d))); dst.saved = false; dst.emit('styles'); }
  }),
  OrganizerDelete: method(['Source', 'Name', 'Object'], function () {}),
  OrganizerRename: method(['Source', 'Name', 'NewName', 'Object'], function () {}),
  DDEInitiate: method(['App', 'Topic'], function () { throw wdError(4198); }),
  SendFax: method([], function () {}),
  LookupNameProperties: method(['Name'], function () {}),
  ListCommands: method(['ListAllCommands'], function () {}),
  NewDocument: ro(() => null),
  ProductCode: method([], function () { return '{00000000-0000-0000-0000-000000000000}'; }),
  DefaultWebOptions: method([], function (this: ApplicationObj) { return this.stub('DefaultWebOptions'); }),
  SetDefaultTheme: method(['Name', 'DocumentType'], function () {}),
  GetDefaultTheme: method(['DocumentType'], function () { return 'Office'; }),
  ThreeWayMerge: method([], function () {}),
  CompareDocuments: method([], function () { throw wdError(4198); }),
  MergeDocuments: method([], function () { throw wdError(4198); }),
  GoBack: method([], function () {}), GoForward: method([], function () {}),
  ToggleKeyboardWarnings: method([], function () {}),
  AutomaticChange: method([], function () {}),
  DiscussionSupport: method([], function () {}),
  SubstituteFont: method(['UnavailableFont', 'SubstituteFont'], function () {}),
  ResetIgnoreAll: method([], function () {}),
  ArbitraryXMLSupportAvailable: ro(() => false),
  Dummy1: method([], function () {}),
}, 'Name');

// ------------------------------------------------------------------ Global

const GLOBAL_MEMBERS = new Set([
  'activedocument', 'activeprinter', 'activewindow', 'addins', 'application', 'autocaptions', 'autocorrect', 'autocorrectemail',
  'captionlabels', 'commandbars', 'creator', 'customdictionaries', 'customizationcontext', 'dialogs', 'documents', 'fileconverters',
  'findkey', 'fontnames', 'hangulhanjadictionaries', 'issandboxed', 'keybindings', 'keysboundto', 'landscapefontnames', 'languages',
  'languagesettings', 'listgalleries', 'macrocontainer', 'normaltemplate', 'options', 'parent', 'portraitfontnames', 'printpreview',
  'recentfiles', 'selection', 'showvisualbasiceditor', 'statusbar', 'synonyminfo', 'system', 'tasks', 'templates', 'vbe', 'windows',
  'wordbasic', 'buildkeycode', 'centimeterstopoints', 'changefileopendirectory', 'checkspelling', 'cleanstring', 'getspellingsuggestions',
  'help', 'inchestopoints', 'keystring', 'linestopoints', 'millimeterstopoints', 'newwindow', 'picastopoints', 'pixelstopoints',
  'pointstocentimeters', 'pointstoinches', 'pointstolines', 'pointstomillimeters', 'pointstopicas', 'pointstopixels', 'repeat',
  'isobjectvalid', 'filedialog', 'international', 'organizercopy',
]);

/** Word's Global object: the members macros reach without qualification. */
export class GlobalObj extends ComObject {
  constructor(public app: WordApp) { super(); }
  get className() { return 'Global'; }
  $has(name: string) { return GLOBAL_MEMBERS.has(name.toLowerCase()); }
  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null, value?: any) {
    if (!this.$has(name)) throw new VbRuntimeError(438);
    return this.app.appObj.$invoke(mode, name, pos, named, value);
  }
}

export { DocContext, DocumentObj, MacroError };
