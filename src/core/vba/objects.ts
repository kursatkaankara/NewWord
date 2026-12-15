/**
 * Library objects available to VBA without the host: VBA.Collection, Scripting.Dictionary,
 * Scripting.FileSystemObject (+ File, Folder, TextStream), VBScript.RegExp, ADODB.Stream.
 */
import { ComObject, Args, defineMembers, ro, rw, method } from './com';
import { EMPTY, MISSING, VbArray, VbRuntimeError, VbDate, toNumber, toStr, toBool, deobj, isObjectValue, jsDateToVb, typeName } from './values';
import type { VbaInterpreter, FileSystem } from './interpreter';
import { normPath, splitPath } from './builtins';

// ----------------------------------------------------------------- Collection
export class VbCollection extends ComObject {
  items: { key: string | null; value: any }[] = [];
  get className() { return 'Collection'; }
  $enum() { return this.items.map((i) => i.value); }
  findKey(key: string): number {
    const k = key.toLowerCase();
    return this.items.findIndex((i) => i.key !== null && i.key === k);
  }
  resolveIndex(v: any): number {
    v = deobj(v);
    if (typeof v === 'string') {
      const i = this.findKey(v);
      if (i < 0) throw new VbRuntimeError(5);
      return i;
    }
    const n = Math.round(toNumber(v));
    if (n < 1 || n > this.items.length) throw new VbRuntimeError(9);
    return n - 1;
  }
}
defineMembers(VbCollection, {
  Add: method(['Item', 'Key', 'Before', 'After'], function (this: VbCollection, a) {
    const value = a.get(0);
    let key: string | null = null;
    if (a.has(1)) {
      key = toStr(a.get(1));
      if (this.findKey(key) >= 0) throw new VbRuntimeError(457);
      key = key.toLowerCase();
    }
    const entry = { key, value };
    if (a.has(2)) this.items.splice(this.resolveIndex(a.get(2)), 0, entry);
    else if (a.has(3)) this.items.splice(this.resolveIndex(a.get(3)) + 1, 0, entry);
    else this.items.push(entry);
  }),
  Count: ro(function (this: VbCollection) { return this.items.length; }),
  Item: ro(function (this: VbCollection, a) { return this.items[this.resolveIndex(a.get(0))].value; }, ['Index']),
  Remove: method(['Index'], function (this: VbCollection, a) { this.items.splice(this.resolveIndex(a.get(0)), 1); }),
}, 'Item');

// ----------------------------------------------------------------- Dictionary
export class Dictionary extends ComObject {
  map = new Map<any, { key: any; value: any }>();
  compareMode = 0;
  get className() { return 'Dictionary'; }
  norm(key: any): any {
    key = isObjectValue(key) && key !== null && !(key as any).$identity ? key : deobj(key);
    if (typeof key === 'string') return 's:' + (this.compareMode === 1 ? key.toLocaleLowerCase() : key);
    if (typeof key === 'number') return 'n:' + key;
    if (typeof key === 'boolean') return 'n:' + (key ? -1 : 0);
    if (key instanceof VbDate) return 'd:' + key.v;
    if (key === EMPTY) return 'e:';
    if (key instanceof VbArray) throw new VbRuntimeError(13);
    return key;
  }
  $enum() { return [...this.map.values()].map((e) => e.key); }
}
defineMembers(Dictionary, {
  Add: method(['Key', 'Item'], function (this: Dictionary, a) {
    const k = this.norm(a.get(0));
    if (this.map.has(k)) throw new VbRuntimeError(457);
    this.map.set(k, { key: a.get(0), value: a.get(1, EMPTY) });
  }),
  Exists: method(['Key'], function (this: Dictionary, a) { return this.map.has(this.norm(a.get(0))); }),
  Item: rw(function (this: Dictionary, a) {
    const key = a.get(0);
    const k = this.norm(key);
    let e = this.map.get(k);
    if (!e) { e = { key, value: EMPTY }; this.map.set(k, e); }
    return e.value;
  }, function (this: Dictionary, v, a) {
    const key = a.get(0);
    const k = this.norm(key);
    const e = this.map.get(k);
    if (e) e.value = v; else this.map.set(k, { key, value: v });
  }, ['Key']),
  Key: rw(function () { throw new VbRuntimeError(383); }, function (this: Dictionary, v, a) {
    const old = this.norm(a.get(0));
    const e = this.map.get(old);
    if (!e) throw new VbRuntimeError(32811, 'Method \'Key\' of object \'IDictionary\' failed');
    const nk = this.norm(v);
    if (this.map.has(nk)) throw new VbRuntimeError(457);
    // keep order: rebuild map
    const entries = [...this.map.entries()].map(([k, x]) => (k === old ? [nk, { key: v, value: x.value }] : [k, x])) as [any, any][];
    this.map = new Map(entries);
  }, ['Key']),
  Items: method([], function (this: Dictionary) { return VbArray.fromList([...this.map.values()].map((e) => e.value), 0); }),
  Keys: method([], function (this: Dictionary) { return VbArray.fromList([...this.map.values()].map((e) => e.key), 0); }),
  Count: ro(function (this: Dictionary) { return this.map.size; }),
  Remove: method(['Key'], function (this: Dictionary, a) {
    const k = this.norm(a.get(0));
    if (!this.map.has(k)) throw new VbRuntimeError(32811, 'Method \'Remove\' of object \'IDictionary\' failed');
    this.map.delete(k);
  }),
  RemoveAll: method([], function (this: Dictionary) { this.map.clear(); }),
  CompareMode: rw(function (this: Dictionary) { return this.compareMode; }, function (this: Dictionary, v) {
    if (this.map.size) throw new VbRuntimeError(5);
    this.compareMode = toNumber(v);
  }),
  HashVal: method(['Key'], function (this: Dictionary, a) { return toStr(a.get(0)).length; }),
}, 'Item');

// ----------------------------------------------------------------- RegExp
export class RegExpObj extends ComObject {
  pattern = '';
  global = false;
  ignoreCase = false;
  multiLine = false;
  get className() { return 'IRegExp2'; }
  build(forceGlobal = false): RegExp {
    let flags = 'u';
    if (this.global || forceGlobal) flags += 'g';
    if (this.ignoreCase) flags += 'i';
    if (this.multiLine) flags += 'm';
    try {
      return new RegExp(convertPattern(this.pattern), flags);
    } catch {
      try { return new RegExp(convertPattern(this.pattern), flags.replace('u', '')); }
      catch { throw new VbRuntimeError(5017, 'Syntax error in regular expression'); }
    }
  }
}

function convertPattern(p: string): string {
  // VBScript regex is close to JavaScript's; only a few differences matter
  return p;
}

export class MatchObj extends ComObject {
  constructor(public m: RegExpExecArray) { super(); }
  get className() { return 'IMatch2'; }
}
defineMembers(MatchObj, {
  Value: ro(function (this: MatchObj) { return this.m[0]; }),
  FirstIndex: ro(function (this: MatchObj) { return this.m.index; }),
  Length: ro(function (this: MatchObj) { return this.m[0].length; }),
  SubMatches: ro(function (this: MatchObj) { return new SubMatches(this.m.slice(1).map((x) => (x === undefined ? EMPTY : x))); }),
}, 'Value');

export class SubMatches extends ComObject {
  constructor(public items: any[]) { super(); }
  get className() { return 'ISubMatches'; }
  $enum() { return this.items.slice(); }
}
defineMembers(SubMatches, {
  Count: ro(function (this: SubMatches) { return this.items.length; }),
  Item: ro(function (this: SubMatches, a) {
    const i = Math.round(toNumber(a.get(0)));
    if (i < 0 || i >= this.items.length) throw new VbRuntimeError(5);
    return this.items[i];
  }, ['Index']),
}, 'Item');

export class MatchCollection extends ComObject {
  constructor(public items: MatchObj[]) { super(); }
  get className() { return 'IMatchCollection2'; }
  $enum() { return this.items.slice(); }
}
defineMembers(MatchCollection, {
  Count: ro(function (this: MatchCollection) { return this.items.length; }),
  Item: ro(function (this: MatchCollection, a) {
    const i = Math.round(toNumber(a.get(0)));
    if (i < 0 || i >= this.items.length) throw new VbRuntimeError(5);
    return this.items[i];
  }, ['Index']),
}, 'Item');

defineMembers(RegExpObj, {
  Pattern: rw(function (this: RegExpObj) { return this.pattern; }, function (this: RegExpObj, v) { this.pattern = toStr(v); }),
  Global: rw(function (this: RegExpObj) { return this.global; }, function (this: RegExpObj, v) { this.global = toBool(v); }),
  IgnoreCase: rw(function (this: RegExpObj) { return this.ignoreCase; }, function (this: RegExpObj, v) { this.ignoreCase = toBool(v); }),
  MultiLine: rw(function (this: RegExpObj) { return this.multiLine; }, function (this: RegExpObj, v) { this.multiLine = toBool(v); }),
  Test: method(['SourceString'], function (this: RegExpObj, a) { return this.build().test(toStr(a.get(0))); }),
  Execute: method(['SourceString'], function (this: RegExpObj, a) {
    const s = toStr(a.get(0));
    const re = this.build(true);
    const out: MatchObj[] = [];
    let m: RegExpExecArray | null;
    while ((m = re.exec(s))) {
      out.push(new MatchObj(m));
      if (m[0] === '') re.lastIndex++;
      if (!this.global) break;
    }
    return new MatchCollection(out);
  }),
  Replace: method(['SourceString', 'ReplaceString'], function (this: RegExpObj, a) {
    const s = toStr(a.get(0));
    const rep = deobj(a.get(1));
    const re = this.build();
    return s.replace(re, toStr(rep));
  }),
});

// ----------------------------------------------------------------- FileSystemObject
function fsOf(interp: VbaInterpreter): FileSystem { return interp.requireFs(); }
const join = (dir: string, name: string) => (dir.endsWith('/') ? dir + name : dir + '/' + name);

export class TextStream extends ComObject {
  lines: string[] = [];
  text = '';
  pos = 0; // char position for reading
  out: string[] = [];
  line = 1;
  column = 1;
  closed = false;
  constructor(public interp: VbaInterpreter, public path: string, public mode: number, public unicode: boolean) {
    super();
    const fs = fsOf(interp);
    if (mode === 1) {
      const bytes = fs.readFile(path);
      this.text = decodeBytes(bytes, unicode, interp);
    } else if (mode === 8) {
      if (fs.exists(path)) this.text = '';
    }
  }
  get className() { return 'TextStream'; }
  flush() {
    if (this.mode === 1 || !this.out.length) return;
    const fs = fsOf(this.interp);
    const existing = fs.exists(this.path) ? fs.readFile(this.path) : new Uint8Array();
    const add = this.unicode ? encodeUtf16(this.out.join(''), !existing.length) : new TextEncoder().encode(this.out.join(''));
    const buf = new Uint8Array(existing.length + add.length);
    buf.set(existing); buf.set(add, existing.length);
    fs.writeFile(this.path, buf);
    this.out = [];
  }
  write(s: string) {
    if (this.mode === 1) throw new VbRuntimeError(54);
    this.out.push(s);
    for (const c of s) { if (c === '\n') { this.line++; this.column = 1; } else this.column++; }
  }
  readLine(): string {
    if (this.pos >= this.text.length) throw new VbRuntimeError(62);
    const m = /\r\n|\r|\n/g;
    m.lastIndex = this.pos;
    const r = m.exec(this.text);
    let line: string;
    if (r) { line = this.text.slice(this.pos, r.index); this.pos = r.index + r[0].length; }
    else { line = this.text.slice(this.pos); this.pos = this.text.length; }
    this.line++;
    return line;
  }
}

function decodeBytes(bytes: Uint8Array, unicode: boolean, interp: VbaInterpreter): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return new TextDecoder('utf-8').decode(bytes.subarray(3));
  if (unicode) return new TextDecoder('utf-16le').decode(bytes);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); }
  catch { return new TextDecoder(interp.locale.tag.startsWith('tr') ? 'windows-1254' : 'windows-1252').decode(bytes); }
}
function encodeUtf16(s: string, bom: boolean): Uint8Array {
  const out = new Uint8Array((bom ? 2 : 0) + s.length * 2);
  let o = 0;
  if (bom) { out[0] = 0xff; out[1] = 0xfe; o = 2; }
  for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); out[o++] = c & 255; out[o++] = c >> 8; }
  return out;
}

defineMembers(TextStream, {
  ReadLine: method([], function (this: TextStream) { return this.readLine(); }),
  ReadAll: method([], function (this: TextStream) { const s = this.text.slice(this.pos); this.pos = this.text.length; return s; }),
  Read: method(['Characters'], function (this: TextStream, a) {
    const n = Math.round(toNumber(a.get(0)));
    const s = this.text.slice(this.pos, this.pos + n); this.pos += s.length; return s;
  }),
  Skip: method(['Characters'], function (this: TextStream, a) { this.pos += Math.round(toNumber(a.get(0))); }),
  SkipLine: method([], function (this: TextStream) { this.readLine(); }),
  Write: method(['Text'], function (this: TextStream, a) { this.write(toStr(a.get(0))); }),
  WriteLine: method(['Text'], function (this: TextStream, a) { this.write((a.has(0) ? toStr(a.get(0)) : '') + '\r\n'); }),
  WriteBlankLines: method(['Lines'], function (this: TextStream, a) { this.write('\r\n'.repeat(Math.round(toNumber(a.get(0))))); }),
  AtEndOfStream: ro(function (this: TextStream) { return this.pos >= this.text.length; }),
  AtEndOfLine: ro(function (this: TextStream) { return this.pos >= this.text.length || /[\r\n]/.test(this.text[this.pos]); }),
  Line: ro(function (this: TextStream) { return this.line; }),
  Column: ro(function (this: TextStream) { return this.column; }),
  Close: method([], function (this: TextStream) { this.flush(); this.closed = true; }),
});

export class FsoFile extends ComObject {
  constructor(public interp: VbaInterpreter, public path: string) { super(); }
  get className() { return 'File'; }
}
defineMembers(FsoFile, {
  Name: ro(function (this: FsoFile) { return splitPath(this.path).name; }),
  Path: ro(function (this: FsoFile) { return this.path; }),
  ShortName: ro(function (this: FsoFile) { return splitPath(this.path).name; }),
  ShortPath: ro(function (this: FsoFile) { return this.path; }),
  Size: ro(function (this: FsoFile) { return fsOf(this.interp).stat(this.path).size; }),
  Type: ro(function (this: FsoFile) { const n = splitPath(this.path).name; const i = n.lastIndexOf('.'); return i < 0 ? 'File' : n.slice(i + 1).toUpperCase() + ' File'; }),
  DateLastModified: ro(function (this: FsoFile) { return jsDateToVb(fsOf(this.interp).stat(this.path).mtime); }),
  DateCreated: ro(function (this: FsoFile) { return jsDateToVb(fsOf(this.interp).stat(this.path).mtime); }),
  DateLastAccessed: ro(function (this: FsoFile) { return jsDateToVb(fsOf(this.interp).stat(this.path).mtime); }),
  Attributes: rw(function () { return 32; }, function () {}),
  ParentFolder: ro(function (this: FsoFile) { return new FsoFolder(this.interp, splitPath(this.path).dir.replace(/\/$/, '') || '/'); }),
  Delete: method(['Force'], function (this: FsoFile) { fsOf(this.interp).unlink(this.path); }),
  Copy: method(['Destination', 'OverWriteFiles'], function (this: FsoFile, a) { copyTo(this.interp, this.path, normPath(toStr(a.get(0))), a.has(1) ? toBool(a.get(1)) : true); }),
  Move: method(['Destination'], function (this: FsoFile, a) { const d = normPath(toStr(a.get(0))); fsOf(this.interp).rename(this.path, d.endsWith('/') ? d + splitPath(this.path).name : d); }),
  OpenAsTextStream: method(['IOMode', 'Format'], function (this: FsoFile, a) {
    return openText(this.interp, this.path, a.has(0) ? toNumber(a.get(0)) : 1, false, a.has(1) ? toNumber(a.get(1)) : 0);
  }),
}, 'Path');

export class FsoFolder extends ComObject {
  constructor(public interp: VbaInterpreter, public path: string) { super(); }
  get className() { return 'Folder'; }
}
class FsoList extends ComObject {
  constructor(public items: ComObject[], public cls: string) { super(); }
  get className() { return this.cls; }
  $enum() { return this.items.slice(); }
}
defineMembers(FsoList, {
  Count: ro(function (this: FsoList) { return this.items.length; }),
  Item: ro(function (this: FsoList, a) {
    const k = deobj(a.get(0));
    const f = this.items.find((x: any) => splitPath(x.path).name.toLowerCase() === toStr(k).toLowerCase());
    if (!f) throw new VbRuntimeError(5);
    return f;
  }, ['Key']),
}, 'Item');
defineMembers(FsoFolder, {
  Name: ro(function (this: FsoFolder) { return splitPath(this.path.replace(/\/$/, '')).name; }),
  Path: ro(function (this: FsoFolder) { return this.path; }),
  ShortPath: ro(function (this: FsoFolder) { return this.path; }),
  IsRootFolder: ro(function (this: FsoFolder) { return this.path === '/'; }),
  ParentFolder: ro(function (this: FsoFolder) { const d = splitPath(this.path.replace(/\/$/, '')).dir; return d ? new FsoFolder(this.interp, d.replace(/\/$/, '') || '/') : null; }),
  DateLastModified: ro(function (this: FsoFolder) { return jsDateToVb(fsOf(this.interp).stat(this.path).mtime); }),
  DateCreated: ro(function (this: FsoFolder) { return jsDateToVb(fsOf(this.interp).stat(this.path).mtime); }),
  Size: ro(function (this: FsoFolder) {
    const fs = fsOf(this.interp);
    const walk = (p: string): number => fs.readDir(p).reduce((s, n) => { const q = join(p, n); return s + (fs.isDir(q) ? walk(q) : fs.stat(q).size); }, 0);
    return walk(this.path);
  }),
  Files: ro(function (this: FsoFolder) {
    const fs = fsOf(this.interp);
    return new FsoList(fs.readDir(this.path).filter((n) => !n.startsWith('.') && !fs.isDir(join(this.path, n))).sort().map((n) => new FsoFile(this.interp, join(this.path, n))), 'Files');
  }),
  SubFolders: ro(function (this: FsoFolder) {
    const fs = fsOf(this.interp);
    return new FsoList(fs.readDir(this.path).filter((n) => !n.startsWith('.') && fs.isDir(join(this.path, n))).sort().map((n) => new FsoFolder(this.interp, join(this.path, n))), 'Folders');
  }),
  Delete: method(['Force'], function (this: FsoFolder) { fsOf(this.interp).rmdir(this.path); }),
  CreateTextFile: method(['FileName', 'Overwrite', 'Unicode'], function (this: FsoFolder, a) {
    return createText(this.interp, join(this.path, toStr(a.get(0))), a.has(1) ? toBool(a.get(1)) : true, a.has(2) ? toBool(a.get(2)) : false);
  }),
}, 'Path');

function copyTo(interp: VbaInterpreter, src: string, dest: string, overwrite: boolean) {
  const fs = fsOf(interp);
  if (dest.endsWith('/') || (fs.exists(dest) && fs.isDir(dest))) dest = join(dest, splitPath(src).name);
  if (fs.exists(dest) && !overwrite) throw new VbRuntimeError(58);
  fs.copyFile(src, dest);
}

function openText(interp: VbaInterpreter, path: string, mode: number, create: boolean, format: number): TextStream {
  const fs = fsOf(interp);
  if (!fs.exists(path)) {
    if (mode === 1 || !create) throw new VbRuntimeError(53);
    fs.writeFile(path, new Uint8Array());
  }
  if (mode === 2) fs.writeFile(path, new Uint8Array());
  return new TextStream(interp, path, mode, format === -1);
}
function createText(interp: VbaInterpreter, path: string, overwrite: boolean, unicode: boolean): TextStream {
  const fs = fsOf(interp);
  if (fs.exists(path) && !overwrite) throw new VbRuntimeError(58);
  fs.writeFile(path, new Uint8Array());
  return new TextStream(interp, path, 2, unicode);
}

export class FileSystemObject extends ComObject {
  constructor(public interp: VbaInterpreter) { super(); }
  get className() { return 'FileSystemObject'; }
}
const P = (a: Args, i: number) => normPath(toStr(a.get(i)));
defineMembers(FileSystemObject, {
  FileExists: method(['FileSpec'], function (this: FileSystemObject, a) { const p = P(a, 0); const fs = fsOf(this.interp); return fs.exists(p) && !fs.isDir(p); }),
  FolderExists: method(['FolderSpec'], function (this: FileSystemObject, a) { const p = P(a, 0); const fs = fsOf(this.interp); return fs.exists(p) && fs.isDir(p); }),
  DriveExists: method(['DriveSpec'], function () { return true; }),
  GetFile: method(['FilePath'], function (this: FileSystemObject, a) { const p = P(a, 0); if (!fsOf(this.interp).exists(p)) throw new VbRuntimeError(53); return new FsoFile(this.interp, p); }),
  GetFolder: method(['FolderPath'], function (this: FileSystemObject, a) { const p = P(a, 0); if (!fsOf(this.interp).exists(p)) throw new VbRuntimeError(76); return new FsoFolder(this.interp, p); }),
  CreateFolder: method(['Path'], function (this: FileSystemObject, a) { const p = P(a, 0); const fs = fsOf(this.interp); if (fs.exists(p)) throw new VbRuntimeError(58); fs.mkdir(p); return new FsoFolder(this.interp, p); }),
  DeleteFile: method(['FileSpec', 'Force'], function (this: FileSystemObject, a) {
    const p = P(a, 0); const fs = fsOf(this.interp);
    const { dir, name } = splitPath(p);
    if (/[*?]/.test(name)) {
      const re = new RegExp('^' + name.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i');
      const list = fs.readDir(dir).filter((n) => re.test(n));
      if (!list.length) throw new VbRuntimeError(53);
      list.forEach((n) => fs.unlink(dir + n));
      return;
    }
    if (!fs.exists(p)) throw new VbRuntimeError(53);
    fs.unlink(p);
  }),
  DeleteFolder: method(['FolderSpec', 'Force'], function (this: FileSystemObject, a) { const p = P(a, 0); if (!fsOf(this.interp).exists(p)) throw new VbRuntimeError(76); fsOf(this.interp).rmdir(p); }),
  CopyFile: method(['Source', 'Destination', 'OverWriteFiles'], function (this: FileSystemObject, a) {
    const s = P(a, 0); if (!fsOf(this.interp).exists(s)) throw new VbRuntimeError(53);
    copyTo(this.interp, s, P(a, 1), a.has(2) ? toBool(a.get(2)) : true);
  }),
  MoveFile: method(['Source', 'Destination'], function (this: FileSystemObject, a) {
    const s = P(a, 0); let d = P(a, 1); const fs = fsOf(this.interp);
    if (!fs.exists(s)) throw new VbRuntimeError(53);
    if (d.endsWith('/') || (fs.exists(d) && fs.isDir(d))) d = join(d, splitPath(s).name);
    if (fs.exists(d)) throw new VbRuntimeError(58);
    fs.rename(s, d);
  }),
  MoveFolder: method(['Source', 'Destination'], function (this: FileSystemObject, a) { fsOf(this.interp).rename(P(a, 0), P(a, 1)); }),
  CopyFolder: method(['Source', 'Destination', 'OverWriteFiles'], function (this: FileSystemObject, a) {
    const fs = fsOf(this.interp);
    const copy = (s: string, d: string) => {
      if (!fs.exists(d)) fs.mkdir(d);
      for (const n of fs.readDir(s)) { const sp = join(s, n), dp = join(d, n); if (fs.isDir(sp)) copy(sp, dp); else fs.copyFile(sp, dp); }
    };
    copy(P(a, 0), P(a, 1));
  }),
  GetFileName: method(['Path'], function (this: any, a) { return splitPath(toStr(a.get(0)).replace(/[\/\\]$/, '')).name; }),
  GetBaseName: method(['Path'], function (this: any, a) { const n = splitPath(toStr(a.get(0)).replace(/[\/\\]$/, '')).name; const i = n.lastIndexOf('.'); return i <= 0 ? n : n.slice(0, i); }),
  GetExtensionName: method(['Path'], function (this: any, a) { const n = splitPath(toStr(a.get(0))).name; const i = n.lastIndexOf('.'); return i < 0 ? '' : n.slice(i + 1); }),
  GetParentFolderName: method(['Path'], function (this: any, a) { const d = splitPath(toStr(a.get(0)).replace(/[\/\\]$/, '')).dir; return d.length > 1 ? d.slice(0, -1) : d; }),
  GetDriveName: method(['Path'], function (this: any, a) { const m = /^[A-Za-z]:/.exec(toStr(a.get(0))); return m ? m[0] : ''; }),
  BuildPath: method(['Path', 'Name'], function (this: any, a) {
    const p = toStr(a.get(0)), n = toStr(a.get(1));
    const sep = p.includes('\\') && !p.includes('/') ? '\\' : '/';
    return p.endsWith('/') || p.endsWith('\\') || !p ? p + n : p + sep + n;
  }),
  GetAbsolutePathName: method(['Path'], function (this: FileSystemObject, a) {
    const p = P(a, 0);
    if (p.startsWith('/')) return p;
    return join(fsOf(this.interp).cwd(), p);
  }),
  GetTempName: method([], function () { return 'rad' + Math.random().toString(16).slice(2, 7).toUpperCase() + '.tmp'; }),
  GetSpecialFolder: method(['SpecialFolder'], function (this: FileSystemObject, a) {
    const fs = fsOf(this.interp);
    const n = toNumber(a.get(0));
    const p = n === 2 ? fs.tempDir?.() || '/tmp' : fs.homeDir?.() || '/';
    return new FsoFolder(this.interp, p);
  }),
  OpenTextFile: method(['FileName', 'IOMode', 'Create', 'Format'], function (this: FileSystemObject, a) {
    return openText(this.interp, P(a, 0), a.has(1) ? toNumber(a.get(1)) : 1, a.has(2) ? toBool(a.get(2)) : false, a.has(3) ? toNumber(a.get(3)) : 0);
  }),
  CreateTextFile: method(['FileName', 'Overwrite', 'Unicode'], function (this: FileSystemObject, a) {
    return createText(this.interp, P(a, 0), a.has(1) ? toBool(a.get(1)) : true, a.has(2) ? toBool(a.get(2)) : false);
  }),
});

// ----------------------------------------------------------------- ADODB.Stream (text mode subset)
export class AdoStream extends ComObject {
  type = 2; // adTypeText
  charset = 'Unicode';
  data: Uint8Array = new Uint8Array();
  text = '';
  position = 0;
  isOpen = false;
  lineSeparator = -1;
  constructor(public interp: VbaInterpreter) { super(); }
  get className() { return 'Stream'; }
  encoding(): string {
    const c = this.charset.toLowerCase();
    if (c === 'unicode' || c === 'utf-16') return 'utf-16le';
    if (c === 'utf-8') return 'utf-8';
    if (c === 'windows-1254' || c === 'iso-8859-9') return 'windows-1254';
    return c;
  }
}
defineMembers(AdoStream, {
  Type: rw(function (this: AdoStream) { return this.type; }, function (this: AdoStream, v) { this.type = toNumber(v); }),
  Charset: rw(function (this: AdoStream) { return this.charset; }, function (this: AdoStream, v) { this.charset = toStr(v); }),
  Position: rw(function (this: AdoStream) { return this.position; }, function (this: AdoStream, v) { this.position = toNumber(v); if (this.position === 0 && this.type === 2) { /* rewind */ } }),
  Size: ro(function (this: AdoStream) { return this.type === 2 ? this.text.length : this.data.length; }),
  EOS: ro(function (this: AdoStream) { return this.position >= (this.type === 2 ? this.text.length : this.data.length); }),
  LineSeparator: rw(function (this: AdoStream) { return this.lineSeparator; }, function (this: AdoStream, v) { this.lineSeparator = toNumber(v); }),
  Open: method(['Source', 'Mode', 'Options', 'UserName', 'Password'], function (this: AdoStream) { this.isOpen = true; this.text = ''; this.position = 0; }),
  Close: method([], function (this: AdoStream) { this.isOpen = false; }),
  WriteText: method(['Data', 'Options'], function (this: AdoStream, a) {
    this.text += toStr(a.get(0)) + (a.has(1) && toNumber(a.get(1)) === 1 ? (this.lineSeparator === 10 ? '\n' : this.lineSeparator === 13 ? '\r' : '\r\n') : '');
  }),
  ReadText: method(['NumChars'], function (this: AdoStream, a) {
    const n = a.has(0) ? toNumber(a.get(0)) : -1;
    if (n === -2) {
      const rest = this.text.slice(this.position);
      const m = /\r\n|\r|\n/.exec(rest);
      const line = m ? rest.slice(0, m.index) : rest;
      this.position += line.length + (m ? m[0].length : 0);
      return line;
    }
    const s = n < 0 ? this.text.slice(this.position) : this.text.slice(this.position, this.position + n);
    this.position += s.length;
    return s;
  }),
  SaveToFile: method(['FileName', 'Options'], function (this: AdoStream, a) {
    const p = P(a, 0);
    const fs = fsOf(this.interp);
    if (fs.exists(p) && !(a.has(1) && toNumber(a.get(1)) === 2)) throw new VbRuntimeError(3004, 'Write to file failed.');
    let bytes: Uint8Array;
    const enc = this.encoding();
    if (this.type === 1) bytes = this.data;
    else if (enc === 'utf-8') bytes = new Uint8Array([0xef, 0xbb, 0xbf, ...new TextEncoder().encode(this.text)]);
    else if (enc === 'utf-16le') bytes = encodeUtf16(this.text, true);
    else bytes = new Uint8Array([...this.text].map((c) => (c.charCodeAt(0) < 256 ? c.charCodeAt(0) : 63)));
    fs.writeFile(p, bytes);
  }),
  LoadFromFile: method(['FileName'], function (this: AdoStream, a) {
    const p = P(a, 0);
    const fs = fsOf(this.interp);
    if (!fs.exists(p)) throw new VbRuntimeError(3002, 'File could not be opened.');
    this.data = fs.readFile(p);
    let b = this.data;
    const enc = this.encoding();
    if (enc === 'utf-8' && b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) b = b.subarray(3);
    if (enc === 'utf-16le' && b[0] === 0xff && b[1] === 0xfe) b = b.subarray(2);
    try { this.text = new TextDecoder(enc).decode(b); } catch { this.text = new TextDecoder('utf-8').decode(b); }
    this.position = 0;
  }),
  Flush: method([], function () {}),
  SetEOS: method([], function (this: AdoStream) { this.text = this.text.slice(0, this.position); }),
  SkipLine: method([], function (this: AdoStream) {
    const rest = this.text.slice(this.position);
    const m = /\r\n|\r|\n/.exec(rest);
    this.position += m ? m.index + m[0].length : rest.length;
  }),
});

// ----------------------------------------------------------------- WScript.Shell (subset)
export class WshShell extends ComObject {
  constructor(public interp: VbaInterpreter) { super(); }
  get className() { return 'IWshShell3'; }
}
defineMembers(WshShell, {
  ExpandEnvironmentStrings: method(['Src'], function (this: WshShell, a) {
    return toStr(a.get(0)).replace(/%([^%]+)%/g, (m, n) => this.interp.host.environ?.(n) || m);
  }),
  SpecialFolders: ro(function (this: WshShell, a) {
    const name = toStr(a.get(0, '')).toLowerCase();
    const home = this.interp.host.fs?.homeDir?.() || '';
    if (name === 'desktop') return home + '/Desktop';
    if (name === 'mydocuments') return home + '/Documents';
    return home;
  }, ['Index']),
  Run: method(['Command', 'WindowStyle', 'WaitOnReturn'], function (this: WshShell, a) {
    if (!this.interp.host.shell) throw new VbRuntimeError(70);
    return this.interp.host.shell(toStr(a.get(0)), a.has(1) ? toNumber(a.get(1)) : 1);
  }),
  Popup: method(['Text', 'SecondsToWait', 'Title', 'Type'], function (this: WshShell, a) {
    return this.interp.host.msgBox(toStr(a.get(0)), a.has(3) ? toNumber(a.get(3)) : 0, a.has(2) ? toStr(a.get(2)) : 'Windows Script Host');
  }),
});

// ----------------------------------------------------------------- factory
export function createLibraryObject(progId: string, interp: VbaInterpreter): any {
  switch (progId.toLowerCase().replace(/\.\d+$/, '')) {
    case 'collection': case 'vba.collection': return new VbCollection();
    case 'scripting.dictionary': case 'dictionary': return new Dictionary();
    case 'scripting.filesystemobject': case 'filesystemobject': return new FileSystemObject(interp);
    case 'vbscript.regexp': case 'regexp': return new RegExpObj();
    case 'adodb.stream': return new AdoStream(interp);
    case 'wscript.shell': return new WshShell(interp);
  }
  return null;
}

export { MISSING, typeName };
