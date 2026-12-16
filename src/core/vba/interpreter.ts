/**
 * Tree-walking VBA interpreter.
 */
import { parseModule } from './parser';
import { VbaSyntaxError } from './lexer';
import { Expr, Arg, Stmt, Block, ProcDecl, ModuleAst, VarDecl, Param, TypeDecl, TypeRef } from './ast';
import {
  EMPTY, NULL, MISSING, Cell, VbArray, VbRecord, VbDate, VbRuntimeError, VbErrorValue, coerce, copyValue, defaultValue, deobj,
  toNumber, toStr, toBool, binaryOp, unaryOp, compareValues, isObjectValue, parseDateString, typeName, setLocale, makeLocale,
  VbLocale, numberToString, errorMessage, bankersRound,
} from './values';
import { ComObject, Args, InvokeMode, defineMembers, rw, method, ro } from './com';
import { createBuiltins, Builtin, vbRandomize } from './builtins';
import { createLibraryObject, VbCollection } from './objects';

export interface FileSystem {
  readFile(path: string): Uint8Array;
  writeFile(path: string, data: Uint8Array): void;
  exists(path: string): boolean;
  isDir(path: string): boolean;
  readDir(path: string): string[];
  mkdir(path: string): void;
  rmdir(path: string): void;
  unlink(path: string): void;
  rename(from: string, to: string): void;
  copyFile(from: string, to: string): void;
  stat(path: string): { size: number; mtime: Date; isDir: boolean };
  cwd(): string;
  chdir?(path: string): void;
  tempDir?(): string;
  homeDir?(): string;
}

export interface MacroHost {
  msgBox(prompt: string, buttons: number, title: string): number;
  inputBox(prompt: string, title: string, def: string): string | null;
  debugPrint(text: string): void;
  fs?: FileSystem | null;
  environ?(name: string): string;
  /** Word's global object (ActiveDocument, Selection, Documents, …). */
  globals?: ComObject | null;
  /** Host enumeration constants (lower-case names). */
  constants?: Record<string, number>;
  createObject?(progId: string): any;
  getObject?(path: string, progId: string): any;
  checkInterrupt?(): boolean;
  beep?(): void;
  sleep?(ms: number): void;
  shell?(cmd: string, style: number): number;
  /** Refresh the screen (e.g. before a MsgBox, like Word with ScreenUpdating=True). */
  refresh?(): void;
}

export interface MacroErrorInfo {
  number: number;
  description: string;
  module: string;
  proc: string;
  line: number;
  compile?: boolean;
}

export class MacroError extends Error {
  constructor(public info: MacroErrorInfo) {
    super(`${info.compile ? 'Compile error' : `Run-time error '${info.number}'`}: ${info.description}`);
  }
}

// --------------------------------------------------------------- control signals
class ExitSignal { constructor(public what: string) {} }
class GotoSignal { constructor(public label: string) {} }
interface PathEntry { block: Block; index: number; state?: any }
interface ResumeReq { path: PathEntry[]; mode: 'next' | 'retry' }
class EndSignal {}
class ReturnSignal {}
class ResumeSignal { constructor(public mode: 'next' | 'retry' | 'label', public label?: string) {} }

interface Ref { get(): any; set(v: any, isSet: boolean): void; cell?: Cell }

export type ModuleType = 'standard' | 'class' | 'document' | 'form';

/** A WithEvents variable that holds an event source: its handlers are <var>_<Event>. */
interface EventSink { mod: ModuleRt; inst: VbClassInstance; lname: string }
/** Event source (object identity) → the WithEvents variables that hold it (all projects). */
const eventSinks = new WeakMap<object, Set<EventSink>>();
function sourceKey(o: any): any { return o && typeof o.$identity === 'function' ? o.$identity() : o; }
function bindSink(source: any, sink: EventSink) {
  const k = sourceKey(source);
  if (!k || typeof k !== 'object') return;
  let set = eventSinks.get(k);
  if (!set) { set = new Set(); eventSinks.set(k, set); }
  set.add(sink);
}
function unbindSink(source: any, sink: EventSink) {
  const k = sourceKey(source);
  if (k && typeof k === 'object') eventSinks.get(k)?.delete(sink);
}
/** Is any WithEvents variable holding this object? */
export function hasEventSinks(source: any): boolean {
  const k = sourceKey(source);
  const set = k && typeof k === 'object' ? eventSinks.get(k) : undefined;
  return !!set && set.size > 0;
}
/**
 * Raise an event of a host object (Application, Document…) in every project that holds it in a
 * WithEvents variable. Cell arguments are passed ByRef (Cancel). `wrap` runs each handler
 * (the host uses it to mark a macro as running and to report errors).
 */
export function raiseHostEvent(source: any, event: string, args: any[], wrap: (interp: VbaInterpreter, run: () => void) => void): boolean {
  const k = sourceKey(source);
  const set = k && typeof k === 'object' ? eventSinks.get(k) : undefined;
  if (!set || !set.size) return false;
  let ran = false;
  for (const s of [...set]) {
    if (s.inst.terminated) { set.delete(s); continue; }
    const p = s.mod.findProc(`${s.lname}_${event.toLowerCase()}`);
    if (!p || p.kind !== 'sub') continue;
    ran = true;
    wrap(s.inst.interp, () => s.inst.interp.runProc(s.mod, p, args, s.inst));
  }
  return ran;
}

export class ModuleRt {
  lname: string;
  ast: ModuleAst | null = null;
  compileError: MacroErrorInfo | null = null;
  procs = new Map<string, ProcDecl[]>();
  vars = new Map<string, Cell>();
  varDecls = new Map<string, { decl: VarDecl; visibility: string }>();
  consts = new Map<string, { expr: Expr; type: TypeRef | null; value?: any; visibility: string }>();
  types = new Map<string, TypeDecl>();
  enumMembers = new Map<string, { expr: Expr | null; value?: any; prev?: string }>();
  enumNames = new Set<string>();
  declares = new Map<string, any>();
  predeclared: VbClassInstance | null = null;
  hostBase: any = null;
  initialized = false;
  constructor(public name: string, public type: ModuleType, public code: string, public projectName = '') {
    this.lname = name.toLowerCase();
  }
  get options() { return this.ast?.options || { explicit: false, base: 0, compareText: false, privateModule: false }; }
  get isClassLike() { return this.type !== 'standard'; }
  findProc(lname: string, kind?: string): ProcDecl | undefined {
    const list = this.procs.get(lname);
    if (!list) return undefined;
    if (!kind) return list.find((p) => p.kind !== 'let' && p.kind !== 'set') || list[0];
    return list.find((p) => p.kind === kind);
  }
}

export class VbClassInstance {
  fields = new Map<string, Cell>();
  terminated = false;
  constructor(public interp: VbaInterpreter, public mod: ModuleRt, public base: any = null) {}
  get className() { return this.mod.name; }
  $typeName() { return this.mod.name; }
  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null, value?: any): any {
    return this.interp.invokeInstance(this, mode, name.toLowerCase(), pos.map((v) => ({ value: v, ref: null })), named, value);
  }
  get defaultMember(): string | null {
    if (this.base && this.base.defaultMember) return this.base.defaultMember;
    return null;
  }
  $default(): any { return this.base && typeof this.base.$default === 'function' ? this.base.$default() : this; }
  $enum(): any[] | null {
    if (this.base && typeof this.base.$enum === 'function') return this.base.$enum();
    const p = this.mod.findProc('newenum');
    if (p) {
      const r = this.interp.callProc(this.mod, p, this, [], null);
      if (r && typeof r.$enum === 'function') return r.$enum();
    }
    return null;
  }
  $identity() { return this.base && this.mod.type === 'document' ? (this.base.$identity ? this.base.$identity() : this.base) : this; }
}

/** Reference to a standard module used as a qualifier (Module1.Foo). */
class ModuleRef {
  constructor(public interp: VbaInterpreter, public mod: ModuleRt) {}
  get className() { return this.mod.name; }
  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null, value?: any): any {
    return this.interp.invokeModule(this.mod, mode, name.toLowerCase(), pos.map((v) => ({ value: v, ref: null })), named, value);
  }
}

class ErrObject extends ComObject {
  number = 0;
  description = '';
  source = '';
  helpFile = '';
  helpContext = 0;
  line = 0;
  get className() { return 'ErrObject'; }
  clear() { this.number = 0; this.description = ''; this.source = ''; this.line = 0; }
  setFrom(e: VbRuntimeError, source: string, line: number) {
    this.number = e.number;
    this.description = e.description || errorMessage(e.number);
    this.source = e.source || source;
    this.line = line;
  }
}
defineMembers(ErrObject, {
  Number: rw(function () { return this.number; }, function (v) { this.number = toNumber(v); if (!this.description) this.description = errorMessage(this.number); }),
  Description: rw(function () { return this.description; }, function (v) { this.description = toStr(v); }),
  Source: rw(function () { return this.source; }, function (v) { this.source = toStr(v); }),
  HelpFile: rw(function () { return this.helpFile; }, function (v) { this.helpFile = toStr(v); }),
  HelpContext: rw(function () { return this.helpContext; }, function (v) { this.helpContext = toNumber(v); }),
  LastDllError: ro(() => 0),
  Clear: method([], function () { this.clear(); }),
  Raise: method(['Number', 'Source', 'Description', 'HelpFile', 'HelpContext'], function (a) {
    const n = toNumber(a.get(0));
    const desc = a.has(2) ? toStr(a.get(2)) : errorMessage(n);
    throw new VbRuntimeError(n, desc, a.has(1) ? toStr(a.get(1)) : '');
  }),
}, 'Number');

class DebugObject extends ComObject {
  constructor(private interp: VbaInterpreter) { super(); }
  get className() { return 'Debug'; }
}
defineMembers(DebugObject, {
  Print: method([], function (a) { this.interp.host.debugPrint(a.pos.map((v: any) => toStr(v)).join(' ')); }),
  Assert: method(['Condition'], function (a) { if (!toBool(a.get(0))) throw new VbRuntimeError(0, 'Debug.Assert failed'); }),
});

export class Frame {
  locals = new Map<string, Cell>();
  withStack: any[] = [];
  errMode: 'none' | 'resumenext' | 'goto' = 'none';
  errLabel: string | null = null;
  inHandler = false;
  errPath: PathEntry[] | null = null;
  line = 0;
  constructor(public module: ModuleRt, public proc: ProcDecl | null, public instance: VbClassInstance | null) {}
}

interface ArgVal { value: any; ref: Ref | null; missing?: boolean; name?: string }

interface OpenFile { path: string; mode: string; lines: string[]; pos: number; buffer: string[]; num: number }

const PRIMITIVES = new Set(['variant', 'integer', 'long', 'longlong', 'longptr', 'single', 'double', 'currency', 'decimal', 'byte', 'boolean', 'string', 'date', 'object', 'any']);

export interface InterpreterOptions {
  locale?: string | VbLocale;
  maxSteps?: number;
}

export class VbaInterpreter {
  modules = new Map<string, ModuleRt>();
  moduleOrder: ModuleRt[] = [];
  builtins: Map<string, Builtin>;
  err = new ErrObject();
  debug: DebugObject;
  files = new Map<number, OpenFile>();
  locale: VbLocale;
  steps = 0;
  depth = 0;
  staticStore = new WeakMap<object, Map<string, Map<string, Cell>>>();
  /** State used by builtins (Dir, Rnd …). */
  state: Record<string, any> = {};
  current: Frame | null = null;
  lastError: MacroErrorInfo | null = null;
  debugPending = '';

  constructor(public host: MacroHost, opts: InterpreterOptions = {}) {
    this.locale = typeof opts.locale === 'object' ? opts.locale : makeLocale(opts.locale);
    setLocale(this.locale);
    this.builtins = createBuiltins(this);
    this.debug = new DebugObject(this);
  }

  // ------------------------------------------------------------ project setup
  addModule(name: string, type: ModuleType, code: string, projectName = ''): ModuleRt {
    const m = new ModuleRt(name, type, code, projectName);
    try {
      m.ast = parseModule(code);
    } catch (e: any) {
      if (e instanceof VbaSyntaxError) {
        m.compileError = { number: 0, description: e.message, module: name, proc: '', line: e.line, compile: true };
      } else throw e;
    }
    if (m.ast) this.indexModule(m);
    // later projects (e.g. the document) shadow earlier ones (Normal) for unqualified names
    this.modules.set(m.lname, m);
    this.moduleOrder.push(m);
    return m;
  }

  /**
   * Use a module of another interpreter (a project shared by several documents, such as
   * Normal): its module-level variables keep one value for all of them, as in Word.
   */
  addSharedModule(m: ModuleRt): ModuleRt {
    this.modules.set(m.lname, m);
    this.moduleOrder.push(m);
    return m;
  }

  removeModules(predicate: (m: ModuleRt) => boolean) {
    this.moduleOrder = this.moduleOrder.filter((m) => !predicate(m));
    this.modules.clear();
    for (const m of this.moduleOrder) this.modules.set(m.lname, m);
  }

  private indexModule(m: ModuleRt) {
    const ast = m.ast!;
    for (const p of ast.procs) {
      const list = m.procs.get(p.lname) || [];
      list.push(p);
      m.procs.set(p.lname, list);
    }
    for (const v of ast.vars) m.varDecls.set(v.decl.lname, v);
    for (const c of ast.consts) m.consts.set(c.lname, { expr: c.value, type: c.type, visibility: c.visibility });
    for (const t of ast.types) m.types.set(t.lname, t);
    for (const e of ast.enums) {
      m.enumNames.add(e.lname);
      let prev: string | undefined;
      for (const mem of e.members) {
        m.enumMembers.set(mem.lname, { expr: mem.value, prev });
        prev = mem.lname;
      }
    }
    for (const d of ast.declares) m.declares.set(d.lname, d);
  }

  /** Make the document module (ThisDocument) forward to the host Document object. */
  setModuleHostBase(moduleName: string, base: any) {
    const m = this.modules.get(moduleName.toLowerCase());
    if (m) {
      m.hostBase = base;
      if (m.predeclared) m.predeclared.base = base;
    }
  }

  compileErrors(): MacroErrorInfo[] {
    return this.moduleOrder.filter((m) => m.compileError).map((m) => m.compileError!);
  }

  private initModule(m: ModuleRt) {
    if (m.initialized) return;
    m.initialized = true;
    if (m.compileError) throw new MacroError(m.compileError);
    if (m.type === 'standard') {
      for (const [lname, v] of m.varDecls) m.vars.set(lname, this.makeCell(v.decl, m));
    } else if (m.type === 'document' || m.type === 'form') {
      m.predeclared = new VbClassInstance(this, m, m.hostBase);
      this.initInstanceFields(m.predeclared);
      // a UserForm is loaded: its controls exist, then UserForm_Initialize runs
      if (m.type === 'form' && m.hostBase && typeof m.hostBase.$onLoad === 'function') m.hostBase.$onLoad();
    }
  }

  // ------------------------------------------------------------ public API
  /** Public parameterless Subs that appear in the Macros dialog. */
  listMacros(): { module: string; name: string; project: string }[] {
    const out: { module: string; name: string; project: string }[] = [];
    for (const m of this.moduleOrder) {
      if (!m.ast || m.options.privateModule) continue;
      if (m.type !== 'standard' && m.type !== 'document') continue;
      for (const p of m.ast.procs) {
        if (p.kind !== 'sub' || p.visibility === 'private') continue;
        if (p.params.some((x) => !x.optional && !x.paramArray)) continue;
        out.push({ module: m.name, name: p.name, project: m.projectName });
      }
    }
    return out;
  }

  findProcByName(name: string): { mod: ModuleRt; proc: ProcDecl } | null {
    const parts = name.split('.').map((s) => s.trim().toLowerCase());
    let procName = parts[parts.length - 1];
    let modName = parts.length >= 2 ? parts[parts.length - 2] : null;
    const projName = parts.length >= 3 ? parts[0] : null;
    const candidates = [...this.moduleOrder].reverse();
    for (const m of candidates) {
      if (modName && m.lname !== modName) continue;
      if (projName && m.projectName.toLowerCase() !== projName) continue;
      if (!m.ast) {
        if (modName && m.compileError) throw new MacroError(m.compileError);
        continue;
      }
      const p = m.findProc(procName);
      if (p && (p.kind === 'sub' || p.kind === 'function')) return { mod: m, proc: p };
    }
    // a module name alone with a project prefix ("Project.Module1.Macro" with no project match)
    if (modName && !projName) {
      const r = this.findProcByName(procName);
      if (r && r.mod.lname === modName) return r;
    }
    return null;
  }

  /** Run a macro by name. Throws MacroError on unhandled errors. */
  run(name: string, args: any[] = []): any {
    const found = this.findProcByName(name);
    if (!found) throw new MacroError({ number: 0, description: `Cannot run the macro "${name}". The macro may not be available in this document or all macros may be disabled.`, module: '', proc: name, line: 0 });
    return this.runProc(found.mod, found.proc, args);
  }

  /** Run a procedure; Cell arguments are passed ByRef. */
  runProcRefs(mod: ModuleRt, proc: ProcDecl, args: any[] = []): any { return this.runProc(mod, proc, args); }

  runProc(mod: ModuleRt, proc: ProcDecl, args: any[] = [], instance?: VbClassInstance | null): any {
    for (const m of this.moduleOrder) if (m.compileError && m === mod) throw new MacroError(m.compileError);
    setLocale(this.locale);
    const outer = this.depth === 0;
    if (outer) { this.steps = 0; this.err.clear(); }
    try {
      this.initModule(mod);
      const inst = instance !== undefined ? instance : mod.isClassLike ? mod.predeclared : null;
      // a Cell argument is passed by reference (event parameters such as Cancel)
      return this.callProc(mod, proc, inst, args.map((v) => (v instanceof Cell ? { value: v.v, ref: { get: () => v.v, set: (x: any) => { v.v = x; }, cell: v } } : { value: v, ref: null })), null);
    } catch (e: any) {
      if (e instanceof EndSignal) { if (outer) this.resetState(); return EMPTY; }
      if (e instanceof MacroError) throw e;
      if (e instanceof VbRuntimeError) {
        const f = this.current;
        const info: MacroErrorInfo = { number: e.number, description: e.description || errorMessage(e.number), module: (e as any).vbModule || mod.name, proc: (e as any).vbProc || proc.name, line: (e as any).vbLine || f?.line || 0 };
        this.lastError = info;
        throw new MacroError(info);
      }
      if (e instanceof ExitSignal || e instanceof GotoSignal || e instanceof ResumeSignal || e instanceof ReturnSignal) {
        throw new MacroError({ number: 0, description: 'Unexpected control flow: ' + e.constructor.name, module: mod.name, proc: proc.name, line: this.current?.line || 0 });
      }
      if (e instanceof RangeError && /call stack/i.test(e.message)) throw new MacroError({ number: 28, description: errorMessage(28), module: mod.name, proc: proc.name, line: this.current?.line || 0 });
      throw e;
    } finally {
      if (outer) {
        this.current = null;
        if (this.debugPending) { this.host.debugPrint(this.debugPending); this.debugPending = ''; }
      }
    }
  }

  /** Fire an event procedure (Document_Open, AutoOpen …) if present. Returns true if it ran. */
  fireEvent(procName: string, moduleType?: ModuleType): boolean {
    const l = procName.toLowerCase();
    for (const m of [...this.moduleOrder].reverse()) {
      if (moduleType && m.type !== moduleType) continue;
      const p = m.ast ? m.findProc(l) : undefined;
      if (p && p.kind === 'sub') { this.runProc(m, p, []); return true; }
    }
    return false;
  }

  resetState() {
    for (const m of this.moduleOrder) { m.initialized = false; m.vars.clear(); m.predeclared = null; }
    for (const f of this.files.values()) this.flushFile(f);
    this.files.clear();
  }

  // ------------------------------------------------------------ variables
  isUdt(lname: string, mod?: ModuleRt): TypeDecl | undefined {
    if (mod?.types.has(lname)) return mod.types.get(lname);
    for (const m of this.moduleOrder) if (m.types.has(lname)) return m.types.get(lname);
    return undefined;
  }

  typeKey(t: TypeRef | null): string {
    if (!t) return 'variant';
    const l = t.lname.replace(/^vba\./, '');
    if (PRIMITIVES.has(l)) return l === 'any' ? 'variant' : l;
    return l; // object type or UDT
  }

  makeRecord(td: TypeDecl, mod?: ModuleRt): VbRecord {
    const fields = new Map<string, { name: string; cell: Cell }>();
    for (const f of td.fields) fields.set(f.lname, { name: f.name, cell: this.makeCell(f, mod) });
    return new VbRecord(td.name, fields);
  }

  elemFill(type: string, mod?: ModuleRt): (() => any) | undefined {
    const udt = this.isUdt(type, mod);
    if (udt) return () => this.makeRecord(udt, mod);
    if (!PRIMITIVES.has(type)) return () => null;
    return undefined;
  }

  evalBounds(bounds: { lo: Expr | null; hi: Expr }[], mod: ModuleRt, f: Frame | null): { lb: number; ub: number }[] {
    const fr = f || new Frame(mod, null, null);
    return bounds.map((b) => ({ lb: b.lo ? Math.round(toNumber(this.evalExpr(b.lo, fr))) : mod.options.base, ub: Math.round(toNumber(this.evalExpr(b.hi, fr))) }));
  }

  makeCell(decl: VarDecl, mod?: ModuleRt, f: Frame | null = null): Cell {
    const t = this.typeKey(decl.type);
    if (decl.isArray) {
      const dims = decl.bounds ? this.evalBounds(decl.bounds, mod || f?.module || this.moduleOrder[0], f) : [];
      const arr = new VbArray(dims, PRIMITIVES.has(t) ? t : 'object', this.elemFill(t, mod));
      if (!PRIMITIVES.has(t) && !this.isUdt(t, mod)) arr.elemType = 'object';
      if (this.isUdt(t, mod)) arr.elemType = t;
      const c = new Cell(arr, 'array');
      (c as any).fixedArray = !!decl.bounds;
      (c as any).elemType = arr.elemType;
      return c;
    }
    const udt = this.isUdt(t, mod);
    if (udt) return new Cell(this.makeRecord(udt, mod), 'udt:' + t);
    const c = new Cell(defaultValue(PRIMITIVES.has(t) ? t : 'object'), PRIMITIVES.has(t) ? t : 'obj:' + t, decl.type?.fixedLen);
    if (c.t === 'string' && decl.type?.fixedLen) c.v = ' '.repeat(decl.type.fixedLen);
    if (decl.type?.isNew) (c as any).autoNew = decl.type.name;
    return c;
  }

  readCell(c: Cell): any {
    if (c.v === null && (c as any).autoNew) c.v = this.instantiate((c as any).autoNew);
    return c.v;
  }

  assignCell(c: Cell, v: any, isSet: boolean) {
    if (isSet) {
      if (v !== null && !isObjectValue(v)) throw new VbRuntimeError(424);
      if (c.t !== 'variant' && !c.t.startsWith('obj:') && c.t !== 'object') throw new VbRuntimeError(13);
      const sink = (c as any).sink as EventSink | undefined;
      if (sink) { if (c.v) unbindSink(c.v, sink); if (v) bindSink(v, sink); }
      c.v = v;
      return;
    }
    if (c.t === 'array') {
      if (!(v instanceof VbArray)) throw new VbRuntimeError(13);
      if ((c as any).fixedArray) throw new VbRuntimeError(10);
      const copy = v.clone();
      const et = (c as any).elemType;
      if (et && et !== 'variant' && PRIMITIVES.has(et)) copy.data = copy.data.map((x) => coerce(x, et));
      if (et) copy.elemType = et;
      c.v = copy;
      return;
    }
    if (c.t.startsWith('udt:')) {
      if (!(v instanceof VbRecord)) throw new VbRuntimeError(13);
      c.v = v.clone();
      return;
    }
    if (c.t.startsWith('obj:') || c.t === 'object') {
      // Let to an object variable assigns the object's default property
      const target = this.readCell(c);
      if (target === null) throw new VbRuntimeError(91);
      if (target && typeof target.$invoke === 'function' && target.defaultMember) { target.$invoke('let', target.defaultMember, [], null, v); return; }
      throw new VbRuntimeError(438);
    }
    if (v !== null && isObjectValue(v)) {
      if (v.defaultMember || (v.$default && v.base)) v = deobj(v);
      else if (typeof v.$default === 'function' && v.$default() !== v) v = deobj(v);
      else throw new VbRuntimeError(438);
    } else if (v === null) {
      throw new VbRuntimeError(91);
    }
    if (v instanceof VbArray || v instanceof VbRecord) {
      if (c.t !== 'variant') throw new VbRuntimeError(13);
      c.v = copyValue(v);
      return;
    }
    if (v === MISSING && c.t === 'variant') { c.v = MISSING; return; }
    c.v = coerce(v, c.t, c.fixedLen);
  }

  instantiate(className: string): any {
    const l = className.toLowerCase().replace(/^vba\./, '');
    const m = this.modules.get(l);
    if (m && m.type === 'class') {
      this.initModule(m);
      const inst = new VbClassInstance(this, m);
      this.initInstanceFields(inst);
      const init = m.findProc('class_initialize');
      if (init) this.callProc(m, init, inst, [], null);
      return inst;
    }
    const lib = createLibraryObject(l, this);
    if (lib) return lib;
    if (this.host.createObject) {
      const o = this.host.createObject(className);
      if (o) return o;
    }
    throw new VbRuntimeError(429, `User-defined type not defined or class not available: ${className}`);
  }

  initInstanceFields(inst: VbClassInstance) {
    for (const [lname, v] of inst.mod.varDecls) {
      const c = this.makeCell(v.decl, inst.mod);
      if (v.decl.withEvents) (c as any).sink = { mod: inst.mod, inst, lname } as EventSink;
      inst.fields.set(lname, c);
    }
  }

  // ------------------------------------------------------------ name resolution
  constValue(m: ModuleRt, lname: string): any {
    const c = m.consts.get(lname)!;
    if (c.value === undefined) {
      c.value = EMPTY; // guard against recursion
      const v = this.evalExpr(c.expr, new Frame(m, null, null));
      c.value = c.type ? coerce(v, this.typeKey(c.type)) : v;
    }
    return c.value;
  }

  enumValue(m: ModuleRt, lname: string): number {
    const e = m.enumMembers.get(lname)!;
    if (e.value === undefined) {
      e.value = 0;
      if (e.expr) e.value = toNumber(this.evalExpr(e.expr, new Frame(m, null, null)));
      else if (e.prev) e.value = this.enumValue(m, e.prev) + 1;
    }
    return e.value;
  }

  /** Resolve a simple name in the given frame. */
  resolve(lname: string, f: Frame): Resolution {
    const local = f.locals.get(lname);
    if (local) return { k: 'cell', cell: local };
    const m = f.module;
    if (f.instance) {
      const fld = f.instance.fields.get(lname);
      if (fld) return { k: 'cell', cell: fld };
      if (m.procs.has(lname)) return { k: 'proc', mod: m, inst: f.instance };
    }
    const mv = m.vars.get(lname);
    if (mv) return { k: 'cell', cell: mv };
    if (m.consts.has(lname)) return { k: 'value', value: this.constValue(m, lname) };
    if (m.enumMembers.has(lname)) return { k: 'value', value: this.enumValue(m, lname) };
    if (m.procs.has(lname)) return { k: 'proc', mod: m, inst: m.isClassLike ? f.instance || m.predeclared : null };
    if (m.declares.has(lname)) return { k: 'declare', decl: m.declares.get(lname) };
    if (m.isClassLike && m.hostBase && typeof m.hostBase.$has === 'function' && m.hostBase.$has(lname)) return { k: 'hostmember', obj: m.hostBase };
    // project level (later modules shadow earlier ones, document before Normal)
    for (let i = this.moduleOrder.length - 1; i >= 0; i--) {
      const om = this.moduleOrder[i];
      if (om === m || !om.ast) continue;
      if (om.type === 'standard') {
        if (!om.options.privateModule || om.projectName === m.projectName) {
          const decl = om.varDecls.get(lname);
          if (decl && decl.visibility === 'public') { this.initModule(om); return { k: 'cell', cell: om.vars.get(lname)! }; }
          const c = om.consts.get(lname);
          if (c && c.visibility === 'public') return { k: 'value', value: this.constValue(om, lname) };
          const ps = om.procs.get(lname);
          if (ps && ps.some((p) => p.visibility !== 'private')) return { k: 'proc', mod: om, inst: null };
          if (om.declares.has(lname)) return { k: 'declare', decl: om.declares.get(lname) };
        }
      }
      if (om.enumMembers.has(lname)) return { k: 'value', value: this.enumValue(om, lname) };
    }
    if (m.enumMembers.has(lname)) return { k: 'value', value: this.enumValue(m, lname) };
    const mod = this.modules.get(lname);
    if (mod) {
      if (mod.type === 'standard') return { k: 'value', value: new ModuleRef(this, mod) };
      if (mod.type === 'document' || mod.type === 'form') { this.initModule(mod); return { k: 'value', value: mod.predeclared }; }
    }
    switch (lname) {
      case 'err': return { k: 'value', value: this.err };
      case 'debug': return { k: 'value', value: this.debug };
      case 'me': return { k: 'value', value: f.instance };
    }
    const b = this.builtins.get(lname);
    if (b) return { k: 'builtin', b };
    const g = this.host.globals;
    if (g && g.$has(lname)) return { k: 'hostmember', obj: g };
    const hc = this.host.constants;
    if (hc && lname in hc) return { k: 'value', value: hc[lname] };
    if (lname === 'vba' || lname === 'strings' || lname === 'interaction' || lname === 'conversion' || lname === 'datetime' || lname === 'math' || lname === 'information' || lname === 'filesystem' || lname === 'fileSystem') {
      return { k: 'value', value: new LibQualifier(this) };
    }
    return { k: 'none' };
  }

  // ------------------------------------------------------------ procedure calls
  callProc(mod: ModuleRt, proc: ProcDecl, inst: VbClassInstance | null, args: ArgVal[], named: Map<string, ArgVal> | null, letValue?: ArgVal): any {
    if (++this.depth > 1500) { this.depth--; throw new VbRuntimeError(28); }
    const f = new Frame(mod, proc, inst);
    const prevCurrent = this.current;
    this.current = f;
    try {
      this.bindParams(f, proc, args, named, letValue);
      // return value slot
      let ret: Cell | null = null;
      if (proc.kind === 'function' || proc.kind === 'get') {
        const t = this.typeKey(proc.returnType);
        if (proc.returnsArray) ret = new Cell(new VbArray([], t), 'array');
        else {
          const udt = this.isUdt(t, mod);
          ret = udt ? new Cell(this.makeRecord(udt, mod), 'udt:' + t) : new Cell(defaultValue(PRIMITIVES.has(t) ? t : 'object'), PRIMITIVES.has(t) ? t : 'obj:' + t);
          if (t !== 'variant' && !PRIMITIVES.has(t) && !udt) ret.t = 'variant';
          if (t === 'object') ret.t = 'variant';
        }
        f.locals.set(proc.lname, ret);
      }
      // locals
      const owner: object = inst || mod;
      let statics = this.staticStore.get(owner);
      if (!statics) { statics = new Map(); this.staticStore.set(owner, statics); }
      let procStatics = statics.get(proc.lname + ':' + proc.kind);
      if (!procStatics) { procStatics = new Map(); statics.set(proc.lname + ':' + proc.kind, procStatics); }
      for (const d of proc.locals) {
        if (f.locals.has(d.lname)) continue;
        if (proc.staticLocals.has(d.lname)) {
          let c = procStatics.get(d.lname);
          if (!c) { c = this.makeCell(d, mod, f); procStatics.set(d.lname, c); }
          f.locals.set(d.lname, c);
        } else {
          f.locals.set(d.lname, this.makeCell(d, mod, f));
        }
      }
      for (const c of proc.localConsts) {
        const v = this.evalExpr(c.value, f);
        f.locals.set(c.lname, new Cell(c.type ? coerce(v, this.typeKey(c.type)) : v, 'const'));
      }
      try {
        this.execBody(proc.body, f);
      } catch (e) {
        if (e instanceof ExitSignal && (e.what === 'sub' || e.what === 'function' || e.what === 'property')) { /* normal exit */ }
        else throw e;
      }
      if (f.errMode !== 'none' || f.inHandler) { /* error state is local to the procedure */ }
      return ret ? ret.v : EMPTY;
    } catch (e: any) {
      if (e && typeof e === 'object') { (e as any).vbPath = undefined; (e as any).vbState = undefined; }
      if (e instanceof VbRuntimeError && !(e as any).vbLine) {
        (e as any).vbLine = f.line;
        (e as any).vbModule = mod.name;
        (e as any).vbProc = proc.name;
      }
      throw e;
    } finally {
      this.depth--;
      this.current = prevCurrent;
    }
  }

  bindParams(f: Frame, proc: ProcDecl, args: ArgVal[], named: Map<string, ArgVal> | null, letValue?: ArgVal) {
    const params = proc.params;
    let effective = params;
    let valueParam: Param | null = null;
    if ((proc.kind === 'let' || proc.kind === 'set') && params.length) {
      valueParam = params[params.length - 1];
      effective = params.slice(0, -1);
    }
    let ai = 0;
    for (let i = 0; i < effective.length; i++) {
      const p = effective[i];
      if (p.paramArray) {
        const rest = args.slice(ai).map((a) => (a.missing ? MISSING : a.value));
        f.locals.set(p.lname, new Cell(VbArray.fromList(rest, 0), 'variant'));
        ai = args.length;
        continue;
      }
      let a: ArgVal | undefined = named?.get(p.lname) ?? args[ai];
      ai++;
      if (!a || a.missing) {
        if (!p.optional) throw new VbRuntimeError(449);
        const t = this.typeKey(p.type);
        let v: any = p.def ? this.evalExpr(p.def, new Frame(f.module, null, null)) : t === 'variant' ? MISSING : defaultValue(PRIMITIVES.has(t) ? t : 'object');
        if (p.def && t !== 'variant' && PRIMITIVES.has(t)) v = coerce(v, t);
        f.locals.set(p.lname, new Cell(v, p.isArray ? 'array' : PRIMITIVES.has(t) ? t : 'variant'));
        continue;
      }
      f.locals.set(p.lname, this.paramCell(p, a));
    }
    if (named) for (const k of named.keys()) if (!params.some((p) => p.lname === k)) throw new VbRuntimeError(448);
    if (ai < args.length && !params.some((p) => p.paramArray) && args.slice(ai).some((a) => !a.missing)) throw new VbRuntimeError(450);
    if (valueParam) {
      if (!letValue) throw new VbRuntimeError(450);
      f.locals.set(valueParam.lname, this.paramCell(valueParam, { value: letValue.value, ref: null }));
    }
  }

  paramCell(p: Param, a: ArgVal): Cell {
    const t = this.typeKey(p.type);
    if (p.isArray) {
      if (!p.byVal && a.ref?.cell) return a.ref.cell;
      const v = a.value;
      if (!(v instanceof VbArray)) throw new VbRuntimeError(13);
      return new Cell(p.byVal ? v.clone() : v, 'array');
    }
    if (!p.byVal && a.ref?.cell) {
      const rc = a.ref.cell;
      if (t === 'variant' || rc.t === t || (rc.t.startsWith('obj:') && !PRIMITIVES.has(t)) || (rc.t.startsWith('udt:') && rc.t === 'udt:' + t)) return rc;
      if (rc.t === 'variant' && PRIMITIVES.has(t)) {
        // VBA would report "ByRef argument type mismatch"; we pass a converted copy and write it back
        const c = new Cell(coerce(rc.v, t), t);
        return c;
      }
    }
    if (!p.byVal && a.ref && !a.ref.cell) {
      // array element or record field: use a proxy cell writing through to the element
      const ref = a.ref;
      const proxy = new Cell(PRIMITIVES.has(t) && t !== 'variant' ? coerce(ref.get(), t) : ref.get(), PRIMITIVES.has(t) ? t : 'variant');
      return new Proxy(proxy, {
        set(target, prop, value) {
          (target as any)[prop] = value;
          if (prop === 'v') ref.set(value, isObjectValue(value));
          return true;
        },
      });
    }
    let v = a.value;
    if (v instanceof VbArray || v instanceof VbRecord) v = v.clone();
    const udt = this.isUdt(t);
    if (udt) return new Cell(v, 'udt:' + t);
    if (!PRIMITIVES.has(t)) return new Cell(v, 'variant');
    if (t === 'object') return new Cell(v, 'variant');
    return new Cell(t === 'variant' ? v : coerce(v, t), t);
  }

  /** Evaluate call arguments, keeping references for ByRef parameters. */
  evalArgs(args: Arg[], f: Frame): { pos: ArgVal[]; named: Map<string, ArgVal> | null } {
    const pos: ArgVal[] = [];
    let named: Map<string, ArgVal> | null = null;
    for (const a of args) {
      if (!a.e) { pos.push({ value: MISSING, ref: null, missing: true }); continue; }
      let av: ArgVal;
      if (!a.byVal && (a.e.k === 'id' || a.e.k === 'call' || a.e.k === 'member')) {
        const ref = this.tryRef(a.e, f);
        av = ref ? { value: ref.get(), ref } : { value: this.evalExpr(a.e, f), ref: null };
      } else av = { value: this.evalExpr(a.e, f), ref: null };
      if (a.name) { (named ||= new Map()).set(a.lname!, av); } else pos.push(av);
    }
    return { pos, named };
  }

  valuesOf(av: { pos: ArgVal[]; named: Map<string, ArgVal> | null }): { pos: any[]; named: Map<string, any> | null } {
    const pos = av.pos.map((a) => (a.missing ? MISSING : a.value));
    let named: Map<string, any> | null = null;
    if (av.named) { named = new Map(); for (const [k, v] of av.named) named.set(k, v.value); }
    return { pos, named };
  }

  /** Get a reference to an lvalue expression (for ByRef), or null. */
  tryRef(e: Expr, f: Frame): Ref | null {
    if (e.k === 'id') {
      const r = this.resolve(e.lname, f);
      if (r.k === 'cell') {
        const cell = r.cell;
        return { cell, get: () => this.readCell(cell), set: (v, s) => this.assignCell(cell, v, s) };
      }
      if (r.k === 'none' && !f.module.options.explicit && f.proc) {
        const cell = new Cell();
        f.locals.set(e.lname, cell);
        return { cell, get: () => cell.v, set: (v, s) => this.assignCell(cell, v, s) };
      }
      return null;
    }
    if (e.k === 'call' && e.fn.k === 'id') {
      const r = this.resolve(e.fn.lname, f);
      if (r.k === 'cell') {
        const arr = this.readCell(r.cell);
        if (arr instanceof VbArray && e.args.length) {
          const idx = e.args.map((a) => Math.round(toNumber(this.evalExpr(a.e!, f))));
          return { get: () => arr.get(idx), set: (v) => arr.set(idx, arr.elemType !== 'variant' && arr.elemType !== 'object' && PRIMITIVES.has(arr.elemType) ? coerce(v, arr.elemType) : copyValue(v)) };
        }
      }
      return null;
    }
    if (e.k === 'member') {
      const obj = e.obj ? this.evalExpr(e.obj, f) : this.withTop(f);
      if (obj instanceof VbRecord) {
        const fld = obj.fields.get(e.lname);
        if (!fld) throw new VbRuntimeError(438);
        const cell = fld.cell;
        return { cell, get: () => cell.v, set: (v, s) => this.assignCell(cell, v, s) };
      }
      return null;
    }
    return null;
  }

  withTop(f: Frame): any {
    if (!f.withStack.length) throw new VbRuntimeError(91, 'Invalid or unqualified reference');
    return f.withStack[f.withStack.length - 1];
  }

  /** Invoke a member on a value (host object, class instance, record …). */
  invokeOn(obj: any, mode: InvokeMode, name: string, args: { pos: ArgVal[]; named: Map<string, ArgVal> | null }, value?: any): any {
    if (obj instanceof VbClassInstance) return this.invokeInstance(obj, mode, name.toLowerCase(), args.pos, args.named, value);
    if (obj instanceof ModuleRef) return this.invokeModule(obj.mod, mode, name.toLowerCase(), args.pos, args.named, value);
    if (obj instanceof VbRecord) {
      const fld = obj.fields.get(name.toLowerCase());
      if (!fld) throw new VbRuntimeError(438);
      if (mode === 'let' || mode === 'set') { this.assignCell(fld.cell, value, mode === 'set'); return undefined; }
      if (args.pos.length) return this.indexValue(fld.cell.v, this.valuesOf(args).pos);
      return fld.cell.v;
    }
    if (obj === null || obj === undefined) throw new VbRuntimeError(91);
    if (typeof obj === 'object' && typeof obj.$invoke === 'function') {
      const { pos, named } = this.valuesOf(args);
      return obj.$invoke(mode, name, pos, named, value);
    }
    throw new VbRuntimeError(424);
  }

  invokeInstance(inst: VbClassInstance, mode: InvokeMode, lname: string, pos: ArgVal[], named: Map<string, ArgVal> | null, value?: any): any {
    const m = inst.mod;
    this.initModule(m);
    if (mode === 'let' || mode === 'set') {
      const p = m.findProc(lname, mode) || (mode === 'set' ? m.findProc(lname, 'let') : m.findProc(lname, 'set'));
      if (p) return this.callProc(m, p, inst, pos, named, { value, ref: null });
      const fld = inst.fields.get(lname);
      if (fld) { this.assignCell(fld, value, mode === 'set'); return undefined; }
    } else {
      const list = m.procs.get(lname);
      const p = list?.find((x) => x.kind === 'get' || x.kind === 'function' || x.kind === 'sub');
      if (p) {
        const r = this.callProc(m, p, inst, p.params.length || !pos.length ? pos : [], named);
        if (!p.params.length && pos.length) return this.indexValue(r, pos.map((a) => a.value));
        return r;
      }
      const fld = inst.fields.get(lname);
      if (fld) return pos.length ? this.indexValue(this.readCell(fld), pos.map((a) => a.value)) : this.readCell(fld);
    }
    // a call through an interface the class implements (Implements IShape → IShape_Area)
    for (const iface of m.ast?.implements ?? []) {
      const alt = `${iface}_${lname}`;
      if (m.procs.has(alt)) return this.invokeInstance(inst, mode, alt, pos, named, value);
    }
    if (inst.base) {
      const vals = this.valuesOf({ pos, named });
      return inst.base.$invoke(mode, lname, vals.pos, vals.named, value);
    }
    throw new VbRuntimeError(438);
  }

  invokeModule(m: ModuleRt, mode: InvokeMode, lname: string, pos: ArgVal[], named: Map<string, ArgVal> | null, value?: any): any {
    this.initModule(m);
    if (mode === 'let' || mode === 'set') {
      const p = m.findProc(lname, mode);
      if (p) return this.callProc(m, p, null, pos, named, { value, ref: null });
      const c = m.vars.get(lname);
      if (c) { this.assignCell(c, value, mode === 'set'); return undefined; }
      throw new VbRuntimeError(438);
    }
    const p = m.findProc(lname);
    if (p) return this.callProc(m, p, null, pos, named);
    const c = m.vars.get(lname);
    if (c) return pos.length ? this.indexValue(this.readCell(c), pos.map((a) => a.value)) : this.readCell(c);
    if (m.consts.has(lname)) return this.constValue(m, lname);
    throw new VbRuntimeError(438);
  }

  /** Apply index arguments to a value: array element or object default member. */
  indexValue(v: any, idx: any[]): any {
    if (v instanceof VbArray) return v.get(idx.map((x) => Math.round(toNumber(x))));
    if (v && typeof v === 'object' && typeof v.$invoke === 'function') {
      const dm = v.defaultMember;
      if (!dm) throw new VbRuntimeError(438);
      return v.$invoke('get', dm, idx, null);
    }
    if (typeof v === 'string' && !idx.length) return v;
    throw new VbRuntimeError(13);
  }

  callBuiltin(b: Builtin, args: Arg[], f: Frame): any {
    if (b.raw) return b.raw(args, f);
    const ev = this.evalArgs(args, f);
    const { pos, named } = this.valuesOf(ev);
    return b.fn!(new Args(pos, named, b.params), f);
  }

  callDeclare(d: any, args: any[]): any {
    const n = (d.alias || d.name).toLowerCase();
    if (n === 'sleep') { this.host.sleep?.(toNumber(args[0])); return EMPTY; }
    if (n === 'gettickcount' || n === 'gettickcount64') return Math.floor(performance.now());
    if (n === 'messagebeep') { this.host.beep?.(); return 1; }
    throw new VbRuntimeError(453, `Specified DLL function not found: ${d.name} (Windows API calls are not available)`);
  }

  // ------------------------------------------------------------ expressions
  evalExpr(e: Expr, f: Frame): any {
    switch (e.k) {
      case 'num': return e.v;
      case 'str': return e.v;
      case 'date': {
        const d = parseDateString(e.v, { ...this.locale, dateOrder: 'mdy' });
        if (!d) throw new VbRuntimeError(13);
        return d;
      }
      case 'lit':
        switch (e.v) {
          case 'true': return true;
          case 'false': return false;
          case 'nothing': return null;
          case 'empty': return EMPTY;
          default: return NULL;
        }
      case 'me':
        if (!f.instance) throw new VbRuntimeError(91, "Invalid use of Me keyword");
        return f.instance;
      case 'paren': return this.evalExpr(e.e, f);
      case 'bin': {
        const l = this.evalExpr(e.l, f);
        const r = this.evalExpr(e.r, f);
        return binaryOp(e.op, l, r, f.module.options.compareText);
      }
      case 'un': return unaryOp(e.op, this.evalExpr(e.e, f));
      case 'new': return this.instantiate(e.cls);
      case 'typeof': {
        const v = this.evalExpr(e.e, f);
        if (v === null) return false;
        const tn = e.type.toLowerCase().split('.').pop()!;
        if (tn === 'object') return isObjectValue(v);
        return typeName(v).toLowerCase() === tn || (v instanceof VbClassInstance && (v.mod.lname === tn || !!v.mod.ast?.implements?.includes(tn)));
      }
      case 'addressof': return e.name;
      case 'id': return this.evalId(e.lname, e.name, f);
      case 'member': {
        if (e.obj && e.obj.k === 'id' && (e.obj.lname === 'vba' || e.obj.lname === 'strings' || e.obj.lname === 'interaction' || e.obj.lname === 'conversion' || e.obj.lname === 'math' || e.obj.lname === 'datetime' || e.obj.lname === 'information' || e.obj.lname === 'filesystem') && this.resolve(e.obj.lname, f).k === 'value') {
          const b = this.builtins.get(e.lname);
          if (b) return this.callBuiltin(b, [], f);
        }
        const obj = e.obj ? this.evalExpr(e.obj, f) : this.withTop(f);
        if (e.bang) return this.invokeOn(obj, 'get', obj?.defaultMember || 'item', { pos: [{ value: e.name, ref: null }], named: null });
        return this.invokeOn(obj, 'get', e.name, { pos: [], named: null });
      }
      case 'call': return this.evalCall(e.fn, e.args, f, false);
    }
  }

  evalId(lname: string, name: string, f: Frame): any {
    const r = this.resolve(lname, f);
    switch (r.k) {
      case 'cell': {
        const v = this.readCell(r.cell);
        return v;
      }
      case 'value': return r.value;
      case 'proc': {
        const p = r.mod.findProc(lname, 'get') || r.mod.findProc(lname);
        if (!p) throw new VbRuntimeError(35);
        return this.callProc(r.mod, p, r.inst, [], null);
      }
      case 'builtin': return this.callBuiltin(r.b, [], f);
      case 'hostmember': return r.obj.$invoke('get', name, [], null);
      case 'declare': return this.callDeclare(r.decl, []);
      case 'none':
        if (f.module.options.explicit) throw new VbRuntimeError(0, `Variable not defined: ${name}`);
        if (f.proc) { const c = new Cell(); f.locals.set(lname, c); return EMPTY; }
        return EMPTY;
    }
  }

  evalCall(fn: Expr, args: Arg[], f: Frame, asStatement: boolean): any {
    if (fn.k === 'id') {
      const r = this.resolve(fn.lname, f);
      switch (r.k) {
        case 'cell': {
          // recursion: inside a function, F(x) calls F again
          if (f.proc && fn.lname === f.proc.lname && r.cell === f.locals.get(fn.lname) && !(r.cell.v instanceof VbArray && args.length)) {
            const ev = this.evalArgs(args, f);
            return this.callProc(f.module, f.proc, f.instance, ev.pos, ev.named);
          }
          const v = this.readCell(r.cell);
          const idx = args.map((a) => (a.e ? this.evalExpr(a.e, f) : MISSING));
          return this.indexValue(v, idx);
        }
        case 'value': {
          const idx = args.map((a) => (a.e ? this.evalExpr(a.e, f) : MISSING));
          return this.indexValue(r.value, idx);
        }
        case 'proc': {
          const p = r.mod.findProc(fn.lname, 'get') || r.mod.findProc(fn.lname);
          if (!p) throw new VbRuntimeError(35);
          const ev = this.evalArgs(args, f);
          if (!p.params.length && ev.pos.length) return this.indexValue(this.callProc(r.mod, p, r.inst, [], null), ev.pos.map((a) => a.value));
          return this.callProc(r.mod, p, r.inst, ev.pos, ev.named);
        }
        case 'builtin': return this.callBuiltin(r.b, args, f);
        case 'hostmember': {
          const ev = this.valuesOf(this.evalArgs(args, f));
          return r.obj.$invoke(asStatement ? 'call' : 'get', fn.name, ev.pos, ev.named);
        }
        case 'declare': return this.callDeclare(r.decl, args.map((a) => (a.e ? this.evalExpr(a.e, f) : MISSING)));
        case 'none':
          throw new VbRuntimeError(35, `Sub or Function not defined: ${fn.name}`);
      }
    }
    if (fn.k === 'member') {
      if (fn.obj && fn.obj.k === 'id' && ['vba', 'strings', 'interaction', 'conversion', 'math', 'datetime', 'information', 'filesystem'].includes(fn.obj.lname) && this.resolve(fn.obj.lname, f).k === 'value') {
        const b = this.builtins.get(fn.lname);
        if (b) return this.callBuiltin(b, args, f);
      }
      const obj = fn.obj ? this.evalExpr(fn.obj, f) : this.withTop(f);
      const ev = this.evalArgs(args, f);
      if (fn.bang) {
        const inner = this.invokeOn(obj, 'get', obj?.defaultMember || 'item', { pos: [{ value: fn.name, ref: null }], named: null });
        return this.indexValue(inner, ev.pos.map((a) => a.value));
      }
      return this.invokeOn(obj, asStatement ? 'call' : 'get', fn.name, ev);
    }
    // f(1)(2), (expr)(1) …
    const base = this.evalExpr(fn, f);
    const idx = args.map((a) => (a.e ? this.evalExpr(a.e, f) : MISSING));
    return this.indexValue(base, idx);
  }

  // ------------------------------------------------------------ assignment
  assign(target: Expr, value: any, isSet: boolean, f: Frame) {
    if (target.k === 'id') {
      const r = this.resolve(target.lname, f);
      if (r.k === 'cell') {
        if (r.cell.t === 'const') throw new VbRuntimeError(0, 'Assignment to constant not permitted');
        this.assignCell(r.cell, value, isSet);
        return;
      }
      if (r.k === 'proc') {
        const p = r.mod.findProc(target.lname, isSet ? 'set' : 'let') || r.mod.findProc(target.lname, isSet ? 'let' : 'set');
        if (!p) throw new VbRuntimeError(0, 'Function call on left-hand side of assignment must return Variant or Object');
        this.callProc(r.mod, p, r.inst, [], null, { value, ref: null });
        return;
      }
      if (r.k === 'hostmember') { r.obj.$invoke(isSet ? 'set' : 'let', target.name, [], null, value); return; }
      if (r.k === 'none') {
        if (f.module.options.explicit) throw new VbRuntimeError(0, `Variable not defined: ${target.name}`);
        const c = new Cell();
        (f.proc ? f.locals : f.module.vars).set(target.lname, c);
        this.assignCell(c, value, isSet);
        return;
      }
      throw new VbRuntimeError(0, `Can't assign to ${target.name}`);
    }
    if (target.k === 'member') {
      const obj = target.obj ? this.evalExpr(target.obj, f) : this.withTop(f);
      this.invokeOn(obj, isSet ? 'set' : 'let', target.name, { pos: [], named: null }, value);
      return;
    }
    if (target.k === 'call') {
      const fn = target.fn;
      if (fn.k === 'id' && (fn.lname === 'mid' || fn.lname === 'mid$' || fn.lname === 'midb')) {
        // Mid statement: Mid(s, start[, len]) = text
        const ref = this.tryRef(target.args[0].e!, f);
        if (!ref) throw new VbRuntimeError(424);
        const s = toStr(ref.get());
        const start = Math.round(toNumber(this.evalExpr(target.args[1].e!, f))) - 1;
        let rep = toStr(value);
        const maxLen = target.args[2]?.e ? Math.round(toNumber(this.evalExpr(target.args[2].e, f))) : rep.length;
        rep = rep.slice(0, Math.min(maxLen, s.length - start));
        ref.set(s.slice(0, start) + rep + s.slice(start + rep.length), false);
        return;
      }
      if (fn.k === 'id') {
        const r = this.resolve(fn.lname, f);
        if (r.k === 'cell') {
          const v = this.readCell(r.cell);
          const idx = target.args.map((a) => this.evalExpr(a.e!, f));
          if (v instanceof VbArray) {
            const et = v.elemType;
            let val = value;
            if (isSet) { if (val !== null && !isObjectValue(val)) throw new VbRuntimeError(424); }
            else {
              if (isObjectValue(val) && val !== null) val = deobj(val);
              if (et !== 'variant' && et !== 'object' && PRIMITIVES.has(et)) val = coerce(val, et);
              else val = copyValue(val);
            }
            v.set(idx.map((x) => Math.round(toNumber(x))), val);
            return;
          }
          if (v && typeof v.$invoke === 'function') {
            v.$invoke(isSet ? 'set' : 'let', v.defaultMember || 'item', idx, null, value);
            return;
          }
          if (v instanceof VbClassInstance) { this.invokeInstance(v, isSet ? 'set' : 'let', 'item', idx.map((x) => ({ value: x, ref: null })), null, value); return; }
          throw new VbRuntimeError(13);
        }
        if (r.k === 'proc') {
          const p = r.mod.findProc(fn.lname, isSet ? 'set' : 'let');
          if (p) {
            const ev = this.evalArgs(target.args, f);
            this.callProc(r.mod, p, r.inst, ev.pos, ev.named, { value, ref: null });
            return;
          }
        }
        if (r.k === 'hostmember') {
          const ev = this.valuesOf(this.evalArgs(target.args, f));
          r.obj.$invoke(isSet ? 'set' : 'let', fn.name, ev.pos, ev.named, value);
          return;
        }
      }
      if (fn.k === 'member') {
        const obj = fn.obj ? this.evalExpr(fn.obj, f) : this.withTop(f);
        const ev = this.evalArgs(target.args, f);
        if (obj instanceof VbRecord) {
          const fld = obj.fields.get(fn.lname);
          if (!fld) throw new VbRuntimeError(438);
          const arr = fld.cell.v;
          if (arr instanceof VbArray) { arr.set(ev.pos.map((a) => Math.round(toNumber(a.value))), value); return; }
        }
        this.invokeOn(obj, isSet ? 'set' : 'let', fn.name, ev, value);
        return;
      }
      const base = this.evalExpr(fn, f);
      const idx = target.args.map((a) => this.evalExpr(a.e!, f));
      if (base && typeof base.$invoke === 'function') { base.$invoke(isSet ? 'set' : 'let', base.defaultMember || 'item', idx, null, value); return; }
      throw new VbRuntimeError(424);
    }
    throw new VbRuntimeError(0, 'Invalid assignment target');
  }

  // ------------------------------------------------------------ statements
  execBody(block: Block, f: Frame) {
    try {
      this.execBlock(block, f, 0, true);
    } catch (e) {
      if (e instanceof GotoSignal) throw new VbRuntimeError(0, `Label not defined: ${e.label}`);
      throw e;
    }
  }

  execBlock(block: Block, f: Frame, start = 0, top = false, resume?: ResumeReq) {
    const stmts = block.stmts;
    let i = start;
    let pending: ResumeReq | undefined;
    const setResume = (r: ResumeReq) => {
      const entry = r.path[0];
      if (r.path.length === 1) { i = r.mode === 'retry' ? entry.index : entry.index + 1; pending = undefined; }
      else { i = entry.index; pending = r; }
    };
    if (resume) setResume(resume);
    while (i < stmts.length) {
      const s = stmts[i];
      try {
        f.line = s.line;
        if (++this.steps % 5000 === 0 && this.host.checkInterrupt?.()) throw new VbRuntimeError(18, 'Code execution has been interrupted');
        if (pending) {
          const p = pending;
          pending = undefined;
          this.resumeStmt(s, f, p.path[0], { path: p.path.slice(1), mode: p.mode });
        } else this.execStmt(s, f);
        i++;
      } catch (e: any) {
        if (e instanceof GotoSignal) {
          const idx = block.labels.get(e.label);
          if (idx !== undefined) { i = idx; continue; }
          throw e;
        }
        if (e instanceof ResumeSignal) {
          if (!top) throw e;
          f.inHandler = false;
          const path = f.errPath;
          f.errPath = null;
          this.err.clear();
          if (e.mode === 'label') { i = this.findLabelOrThrow(block, e.label!); continue; }
          if (!path || !path.length || path[0].block !== block) throw new VbRuntimeError(20);
          setResume({ path, mode: e.mode });
          continue;
        }
        const err = e instanceof VbRuntimeError ? e : e instanceof MacroError && !e.info.compile ? new VbRuntimeError(e.info.number, e.info.description) : null;
        if (err) {
          if (err.number === 18) throw e;
          if (f.errMode === 'resumenext' && !f.inHandler) {
            this.err.setFrom(err, f.module.projectName || 'VBAProject', s.line);
            i++;
            continue;
          }
          // remember where the error happened, so that Resume / Resume Next can continue there
          const ev = e as any;
          (ev.vbPath ||= []).push({ block, index: i, state: ev.vbState });
          ev.vbState = undefined;
          if (top && f.errMode === 'goto' && !f.inHandler && f.errLabel) {
            this.err.setFrom(err, f.module.projectName || 'VBAProject', s.line);
            f.inHandler = true;
            f.errPath = (ev.vbPath as PathEntry[]).slice().reverse();
            ev.vbPath = undefined;
            const idx = block.labels.get(f.errLabel);
            if (idx === undefined) throw new VbRuntimeError(0, `Label not defined: ${f.errLabel}`);
            i = idx;
            continue;
          }
        }
        throw e;
      }
    }
  }

  /** Continue a compound statement in the middle of one of its blocks (Resume / Resume Next). */
  resumeStmt(s: Stmt, f: Frame, entry: PathEntry, inner: ResumeReq) {
    const blk = inner.path[0].block;
    switch (s.k) {
      case 'if': case 'select':
        this.execBlock(blk, f, 0, false, inner);
        return;
      case 'for':
        if (!entry.state) break;
        this.runFor(s, f, entry.state.to, entry.state.step, inner);
        return;
      case 'foreach':
        if (!entry.state) break;
        this.runForEach(s, f, entry.state.items, entry.state.pos, inner);
        return;
      case 'do': this.runDo(s, f, inner); return;
      case 'while': this.runWhile(s, f, inner); return;
      case 'with': {
        f.withStack.push(entry.state?.obj);
        try { this.execBlock(s.body, f, 0, false, inner); } finally { f.withStack.pop(); }
        return;
      }
    }
    this.execStmt(s, f);
  }

  private tagState(e: any, state: any) {
    if (e instanceof VbRuntimeError || e instanceof MacroError) (e as any).vbState = state;
  }

  runFor(s: Extract<Stmt, { k: 'for' }>, f: Frame, to: number, step: number, resume?: ResumeReq) {
    const read = () => toNumber(this.evalExpr(s.v, f));
    try {
      let first = resume;
      while (first || (step >= 0 ? read() <= to : read() >= to)) {
        try { this.execBlock(s.body, f, 0, false, first); } catch (e) { this.tagState(e, { to, step }); throw e; }
        first = undefined;
        this.assign(s.v, read() + step, false, f);
      }
    } catch (e) {
      if (e instanceof ExitSignal && e.what === 'for') return;
      throw e;
    }
  }

  runForEach(s: Extract<Stmt, { k: 'foreach' }>, f: Frame, items: any[], start: number, resume?: ResumeReq) {
    try {
      for (let pos = start; pos < items.length; pos++) {
        const it = items[pos];
        if (!resume) this.assign(s.v, it, isObjectValue(it) && !(it instanceof VbRecord), f);
        try { this.execBlock(s.body, f, 0, false, resume); } catch (e) { this.tagState(e, { items, pos }); throw e; }
        resume = undefined;
      }
    } catch (e) {
      if (e instanceof ExitSignal && e.what === 'for') return;
      throw e;
    }
  }

  runDo(s: Extract<Stmt, { k: 'do' }>, f: Frame, resume?: ResumeReq) {
    const test = (c: { until: boolean; cond: Expr }) => {
      const v = this.evalExpr(c.cond, f);
      const b = v === NULL ? false : toBool(v);
      return c.until ? !b : b;
    };
    try {
      for (;;) {
        if (!resume && s.pre && !test(s.pre)) break;
        this.execBlock(s.body, f, 0, false, resume);
        resume = undefined;
        if (s.post && !test(s.post)) break;
      }
    } catch (e) {
      if (e instanceof ExitSignal && e.what === 'do') return;
      throw e;
    }
  }

  runWhile(s: Extract<Stmt, { k: 'while' }>, f: Frame, resume?: ResumeReq) {
    for (;;) {
      if (!resume) {
        const v = this.evalExpr(s.cond, f);
        if (v === NULL || !toBool(v)) break;
      }
      this.execBlock(s.body, f, 0, false, resume);
      resume = undefined;
    }
  }

  findLabelOrThrow(block: Block, label: string): number {
    const idx = block.labels.get(label);
    if (idx === undefined) throw new GotoSignal(label);
    return idx;
  }

  execStmt(s: Stmt, f: Frame): void {
    switch (s.k) {
      case 'nop': case 'label': case 'dim': case 'const': return;
      case 'assign': {
        let v = this.evalExpr(s.value, f);
        this.assign(s.target, v, s.set, f);
        return;
      }
      case 'call': {
        this.callStatement(s.callee, s.args, f);
        return;
      }
      case 'if': {
        for (const b of s.branches) {
          const c = this.evalExpr(b.cond, f);
          if (c !== NULL && toBool(c)) { this.execBlock(b.body, f); return; }
        }
        if (s.else) this.execBlock(s.else, f);
        return;
      }
      case 'select': {
        const v = this.evalExpr(s.expr, f);
        const text = f.module.options.compareText;
        for (const c of s.cases) {
          for (const t of c.tests) {
            let hit = false;
            if (t.k === 'val') hit = compareValues(v, this.evalExpr(t.e, f), text) === 0;
            else if (t.k === 'range') {
              const lo = compareValues(v, this.evalExpr(t.lo, f), text);
              const hi = compareValues(v, this.evalExpr(t.hi, f), text);
              hit = lo !== null && hi !== null && lo >= 0 && hi <= 0;
            } else {
              const r = binaryOp(t.op, v, this.evalExpr(t.e, f), text);
              hit = r === true;
            }
            if (hit) { this.execBlock(c.body, f); return; }
          }
        }
        if (s.else) this.execBlock(s.else, f);
        return;
      }
      case 'for': {
        const from = this.evalExpr(s.from, f);
        const to = toNumber(this.evalExpr(s.to, f));
        const step = s.step ? toNumber(this.evalExpr(s.step, f)) : 1;
        this.assign(s.v, from, false, f);
        this.runFor(s, f, to, step);
        return;
      }
      case 'foreach': {
        const coll = this.evalExpr(s.coll, f);
        let items: any[];
        if (coll instanceof VbArray) items = coll.data.slice();
        else if (coll && typeof coll.$enum === 'function') {
          const r = coll.$enum();
          if (!r) throw new VbRuntimeError(438);
          items = r;
        } else if (coll === null) throw new VbRuntimeError(91);
        else throw new VbRuntimeError(92, "For Each may only iterate over a collection object or an array");
        this.runForEach(s, f, items, 0);
        return;
      }
      case 'do': this.runDo(s, f); return;
      case 'while': this.runWhile(s, f); return;
      case 'with': {
        const obj = this.evalExpr(s.obj, f);
        f.withStack.push(obj);
        try { this.execBlock(s.body, f); } catch (e) { this.tagState(e, { obj }); throw e; } finally { f.withStack.pop(); }
        return;
      }
      case 'exit': throw new ExitSignal(s.what);
      case 'goto': throw new GotoSignal(s.label);
      case 'gosub': {
        const body = f.proc!.body;
        const idx = body.labels.get(s.label);
        if (idx === undefined) throw new VbRuntimeError(0, `Label not defined: ${s.label}`);
        try { this.execBlock(body, f, idx); } catch (e) { if (!(e instanceof ReturnSignal)) throw e; }
        return;
      }
      case 'return': throw new ReturnSignal();
      case 'ongoto': {
        const n = Math.round(toNumber(this.evalExpr(s.expr, f)));
        if (n >= 1 && n <= s.labels.length) {
          if (s.gosub) this.execStmt({ k: 'gosub', label: s.labels[n - 1], line: s.line }, f);
          else throw new GotoSignal(s.labels[n - 1]);
        }
        return;
      }
      case 'onerror':
        if (s.mode === 'resumenext') { f.errMode = 'resumenext'; this.err.clear(); }
        else if (s.mode === 'goto0') { f.errMode = 'none'; this.err.clear(); }
        else if (s.mode === 'gotominus1') { f.inHandler = false; this.err.clear(); }
        else { f.errMode = 'goto'; f.errLabel = s.label!; this.err.clear(); }
        return;
      case 'resume':
        if (!f.inHandler && s.mode !== 'label') throw new VbRuntimeError(20);
        throw new ResumeSignal(s.mode, s.label);
      case 'end': throw new EndSignal();
      case 'stop': this.host.debugPrint('[Stop]'); throw new EndSignal();
      case 'redim': {
        for (const it of s.items) {
          const dims = this.evalBounds(it.bounds, f.module, f);
          let ref = this.tryRef(it.target, f);
          let cell = ref?.cell;
          if (!cell && it.target.k === 'id') {
            cell = new Cell(new VbArray([], 'variant'), 'array');
            f.locals.set(it.target.lname, cell);
          }
          if (!cell) {
            // array member of a record / object property
            const cur = ref ? ref.get() : null;
            if (cur instanceof VbArray) { cur.redim(dims, s.preserve); continue; }
            throw new VbRuntimeError(13);
          }
          let arr = cell.v;
          if (!(arr instanceof VbArray)) {
            if (cell.t !== 'variant' && cell.t !== 'array') throw new VbRuntimeError(13);
            const t = it.type ? this.typeKey(it.type) : 'variant';
            arr = new VbArray([], PRIMITIVES.has(t) ? t : 'object');
            cell.v = arr;
          }
          if (it.type && !s.preserve) arr.elemType = PRIMITIVES.has(this.typeKey(it.type)) ? this.typeKey(it.type) : 'object';
          const fill = this.elemFill(arr.elemType, f.module);
          if (fill && !s.preserve) { const fresh = new VbArray(dims, arr.elemType, fill); arr.dims = fresh.dims; arr.data = fresh.data; }
          else arr.redim(dims, s.preserve);
        }
        return;
      }
      case 'erase': {
        for (const t of s.targets) {
          const ref = this.tryRef(t, f);
          const arr = ref?.get();
          if (arr instanceof VbArray) {
            if (ref?.cell && (ref.cell as any).fixedArray) arr.data = arr.data.map(() => defaultValue(arr.elemType));
            else { arr.dims = []; arr.data = []; }
          }
        }
        return;
      }
      case 'print': {
        let out = '';
        let col = s.debug ? this.debugPending.length : 0;
        for (const it of s.items) {
          if (it.e) {
            let v = this.evalExpr(it.e, f);
            v = deobj(v);
            let txt: string;
            if (typeof v === 'number') txt = (v >= 0 ? ' ' : '') + numberToString(v) + ' ';
            else if (v === NULL) txt = 'Null';
            else if (v instanceof VbErrorValue) txt = `Error ${v.code}`;
            else txt = toStr(v);
            out += txt;
            col += txt.length;
          }
          if (it.sep === ',') { const pad = 14 - (col % 14); out += ' '.repeat(pad); col += pad; }
        }
        const last = s.items[s.items.length - 1];
        const newline = !last || !last.sep;
        if (s.debug) {
          const line = this.debugPending + out;
          if (newline) { this.debugPending = ''; this.host.debugPrint(line); } else this.debugPending = line;
          return;
        }
        this.fileWrite(Math.round(toNumber(this.evalExpr(s.file!, f))), out + (newline ? '\r\n' : ''));
        return;
      }
      case 'write': {
        const parts = s.items.map((e) => {
          const v = deobj(this.evalExpr(e, f));
          if (typeof v === 'string') return `"${v}"`;
          if (typeof v === 'boolean') return v ? '#TRUE#' : '#FALSE#';
          if (v instanceof VbDate) return `#${toStr(v)}#`;
          if (v === NULL) return '#NULL#';
          if (v === EMPTY) return '';
          return numberToString(toNumber(v), { ...this.locale, decimal: '.' });
        });
        this.fileWrite(Math.round(toNumber(this.evalExpr(s.file, f))), parts.join(',') + '\r\n');
        return;
      }
      case 'open': this.fileOpen(toStr(this.evalExpr(s.path, f)), s.mode, Math.round(toNumber(this.evalExpr(s.file, f)))); return;
      case 'close': {
        if (!s.files.length) { for (const k of [...this.files.keys()]) this.fileClose(k); return; }
        for (const e of s.files) this.fileClose(Math.round(toNumber(this.evalExpr(e, f))));
        return;
      }
      case 'lineinput': {
        const file = this.getFile(Math.round(toNumber(this.evalExpr(s.file, f))));
        if (file.pos >= file.lines.length) throw new VbRuntimeError(62);
        this.assign(s.target, file.lines[file.pos++], false, f);
        return;
      }
      case 'input': {
        const file = this.getFile(Math.round(toNumber(this.evalExpr(s.file, f))));
        for (const t of s.targets) {
          const field = this.readInputField(file);
          this.assign(t, field, false, f);
        }
        return;
      }
      case 'name': {
        const fs = this.requireFs();
        fs.rename(toStr(this.evalExpr(s.from, f)), toStr(this.evalExpr(s.to, f)));
        return;
      }
      case 'raiseevent': {
        // only a class instance raises events; the handlers run in the projects that hold it
        const src = f.instance;
        if (!src) return;
        const set = eventSinks.get(sourceKey(src));
        if (!set || !set.size) return;
        const ev = this.evalArgs(s.args, f);
        for (const sink of [...set]) {
          if (sink.inst.terminated) { set.delete(sink); continue; }
          const p = sink.mod.findProc(`${sink.lname}_${s.lname}`);
          if (p && p.kind === 'sub') sink.inst.interp.callProc(sink.mod, p, sink.inst, ev.pos, null);
        }
        return;
      }
      case 'randomize': {
        vbRandomize(this, s.seed ? toNumber(this.evalExpr(s.seed, f)) : undefined);
        return;
      }
    }
  }

  callStatement(callee: Expr, args: Arg[], f: Frame) {
    if (callee.k === 'id') {
      const r = this.resolve(callee.lname, f);
      if (r.k === 'proc') {
        const p = r.mod.findProc(callee.lname);
        if (!p) throw new VbRuntimeError(35);
        const ev = this.evalArgs(args, f);
        this.callProc(r.mod, p, r.inst, ev.pos, ev.named);
        return;
      }
      if (r.k === 'none') throw new VbRuntimeError(35, `Sub or Function not defined: ${callee.name}`);
      if (r.k === 'cell' && !args.length) {
        const v = this.readCell(r.cell);
        if (v && typeof v.$invoke === 'function' && v.defaultMember) { v.$invoke('call', v.defaultMember, [], null); return; }
      }
      this.evalCall(callee, args, f, true);
      return;
    }
    if (callee.k === 'member') {
      this.evalCall(callee, args, f, true);
      return;
    }
    if (callee.k === 'call') { this.evalCall(callee.fn, callee.args, f, true); return; }
    this.evalExpr(callee, f);
  }

  // ------------------------------------------------------------ file I/O
  requireFs(): FileSystem {
    if (!this.host.fs) throw new VbRuntimeError(75, 'File access is not available');
    return this.host.fs;
  }

  fileOpen(path: string, mode: string, num: number) {
    if (this.files.has(num)) throw new VbRuntimeError(55);
    const fs = this.requireFs();
    const file: OpenFile = { path, mode, lines: [], pos: 0, buffer: [], num };
    if (mode === 'input') {
      if (!fs.exists(path)) throw new VbRuntimeError(53);
      const bytes = fs.readFile(path);
      let text: string;
      try { text = new TextDecoder('utf-8', { fatal: true }).decode(bytes); }
      catch { text = new TextDecoder(this.locale.tag.startsWith('tr') ? 'windows-1254' : 'windows-1252').decode(bytes); }
      if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
      file.lines = text.split(/\r\n|\r|\n/);
      if (file.lines.length && file.lines[file.lines.length - 1] === '') file.lines.pop();
    } else if (mode === 'output') {
      fs.writeFile(path, new Uint8Array());
    } else if (mode === 'append') {
      if (!fs.exists(path)) fs.writeFile(path, new Uint8Array());
    }
    this.files.set(num, file);
  }

  getFile(num: number): OpenFile {
    const f = this.files.get(num);
    if (!f) throw new VbRuntimeError(52);
    return f;
  }

  fileWrite(num: number, text: string) {
    const f = this.getFile(num);
    if (f.mode === 'input') throw new VbRuntimeError(54);
    f.buffer.push(text);
    if (f.buffer.length > 200) this.flushFile(f);
  }

  flushFile(f: OpenFile) {
    if (!f.buffer.length || f.mode === 'input') return;
    const fs = this.requireFs();
    const existing = fs.exists(f.path) ? fs.readFile(f.path) : new Uint8Array();
    const add = new TextEncoder().encode(f.buffer.join(''));
    const out = new Uint8Array(existing.length + add.length);
    out.set(existing); out.set(add, existing.length);
    fs.writeFile(f.path, out);
    f.buffer = [];
  }

  fileClose(num: number) {
    const f = this.files.get(num);
    if (!f) return;
    this.flushFile(f);
    this.files.delete(num);
  }

  readInputField(file: OpenFile): any {
    if (file.pos >= file.lines.length) throw new VbRuntimeError(62);
    if (!(file as any).fields || !(file as any).fields.length) {
      const line = file.lines[file.pos++];
      const fields: any[] = [];
      const re = /\s*("([^"]*)"|#([^#]*)#|[^,]*)\s*(,|$)/g;
      let m: RegExpExecArray | null;
      while ((m = re.exec(line)) && m[0] !== '') {
        if (m[2] !== undefined) fields.push(m[2]);
        else if (m[3] !== undefined) fields.push(m[3] === 'TRUE' ? true : m[3] === 'FALSE' ? false : parseDateString(m[3]) || m[3]);
        else { const t = m[1].trim(); const n = Number(t); fields.push(t !== '' && !isNaN(n) ? n : t); }
        if (!m[4]) break;
      }
      (file as any).fields = fields;
    }
    return (file as any).fields.shift();
  }
}

type Resolution =
  | { k: 'cell'; cell: Cell }
  | { k: 'value'; value: any }
  | { k: 'proc'; mod: ModuleRt; inst: VbClassInstance | null }
  | { k: 'builtin'; b: Builtin }
  | { k: 'hostmember'; obj: any }
  | { k: 'declare'; decl: any }
  | { k: 'none' };

/** `VBA.` / `Strings.` qualifier: forwards to builtins. */
class LibQualifier extends ComObject {
  constructor(private interp: VbaInterpreter) { super(); }
  get className() { return 'VBA'; }
  $has(name: string) { return this.interp.builtins.has(name.toLowerCase()); }
  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null): any {
    const l = name.toLowerCase();
    if (l === 'collection') return new VbCollection();
    const b = this.interp.builtins.get(l);
    if (!b) throw new VbRuntimeError(438);
    if (b.raw) {
      const args: Arg[] = pos.map((v) => ({ e: { k: 'lit', v: 'empty' } as Expr, __v: v } as any));
      // raw builtins need expressions: evaluate via constant expressions
      return b.raw(pos.map((v) => ({ e: constExpr(v) })), new Frame(this.interp.moduleOrder[0] || new ModuleRt('x', 'standard', ''), null, null));
    }
    return b.fn!(new Args(pos, named, b.params), null as any);
  }
}

const CONST_KEY = Symbol('const');
function constExpr(v: any): Expr {
  // A tiny trick: wrap a runtime value in an identifier expression resolved through a frame local.
  return { k: 'str', v, [CONST_KEY]: v } as any;
}

export { EMPTY, NULL, MISSING, VbArray, VbDate, VbRecord, VbRuntimeError, Cell, bankersRound };
