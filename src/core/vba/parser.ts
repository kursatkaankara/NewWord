/** Recursive-descent parser for VBA modules. */
import { Token, tokenize, VbaSyntaxError } from './lexer';
import {
  Expr, Arg, Stmt, Block, ProcDecl, ModuleAst, VarDecl, Param, TypeRef, Bound, CaseTest, ProcKind,
} from './ast';

const STMT_KEYWORDS = new Set([
  'if', 'else', 'elseif', 'end', 'endif', 'for', 'next', 'do', 'loop', 'while', 'wend', 'with', 'select', 'case', 'dim', 'redim',
  'static', 'const', 'exit', 'goto', 'gosub', 'return', 'on', 'resume', 'stop', 'call', 'set', 'let', 'erase', 'sub', 'function',
  'property', 'private', 'public', 'global', 'friend', 'type', 'enum', 'declare', 'option',
]);

const tokKey = (t: Token) => (t.t === 'id' && !t.bracket ? t.lv : '');

export class Parser {
  toks: Token[];
  pos = 0;
  pendingNext = 0;
  constructor(src: string) {
    this.toks = tokenize(src);
  }

  // ------------------------------------------------------------ token helpers
  peek(o = 0): Token { return this.toks[Math.min(this.pos + o, this.toks.length - 1)]; }
  next(): Token { return this.toks[this.pos++]; }
  isKw(kw: string, o = 0): boolean { return tokKey(this.peek(o)) === kw; }
  isOp(op: string, o = 0): boolean { const t = this.peek(o); return t.t === 'op' && t.v === op; }
  atEnd(): boolean { const t = this.peek(); return t.t === 'nl' || t.t === 'eof'; }
  atLineEnd(): boolean { const t = this.peek(); return (t.t === 'nl' && t.v === '\n') || t.t === 'eof'; }
  err(msg: string, t: Token = this.peek()): never { throw new VbaSyntaxError(msg, t.line, t.col); }
  expectKw(kw: string) { if (!this.isKw(kw)) this.err(`Expected: ${kw}`); return this.next(); }
  expectOp(op: string) { if (!this.isOp(op)) this.err(`Expected: ${op}`); return this.next(); }
  expectId(): Token { const t = this.peek(); if (t.t !== 'id') this.err('Expected: identifier'); return this.next(); }
  skipNl() { while (this.peek().t === 'nl') this.pos++; }
  skipLine() { while (!this.atLineEnd()) this.pos++; }
  endStmt() {
    const t = this.peek();
    if (t.t === 'nl' || t.t === 'eof') { if (t.t === 'nl') this.pos++; return; }
    if (this.isKw('else')) return; // single-line If
    this.err('Expected: end of statement');
  }

  // ------------------------------------------------------------ module
  parseModule(): ModuleAst {
    const m: ModuleAst = { options: { explicit: false, base: 0, compareText: false, privateModule: false }, vars: [], consts: [], procs: [], types: [], enums: [], declares: [] };
    for (;;) {
      this.skipNl();
      const t = this.peek();
      if (t.t === 'eof') break;
      const k = tokKey(t);
      if (k === 'implements') {
        this.next();
        let n = this.expectId().lv;
        while (this.isOp('.')) { this.next(); n = this.expectId().lv; }
        (m.implements ??= []).push(n);
        this.skipLine();
        continue;
      }
      if (k === 'attribute' || /^def(int|lng|str|bool|byte|cur|dbl|dec|date|obj|sng|var|lngptr|lnglng)$/.test(k) || k === 'event') { this.skipLine(); continue; }
      // event declarations ("Public Event Changed(…)") need no runtime declaration
      if ((k === 'public' || k === 'private' || k === 'friend') && tokKey(this.peek(1)) === 'event') { this.skipLine(); continue; }
      if (k === 'version' || (k === 'begin' && this.peek(1).t === 'nl')) {
        // exported class header: VERSION 1.0 CLASS / BEGIN ... END
        if (k === 'begin') { while (!(this.isKw('end') && this.peek(1).t === 'nl') && this.peek().t !== 'eof') this.pos++; }
        this.skipLine();
        continue;
      }
      if (k === 'option') {
        this.next();
        const o = this.next().lv;
        if (o === 'explicit') m.options.explicit = true;
        else if (o === 'base') m.options.base = this.next().n || 0;
        else if (o === 'compare') m.options.compareText = this.next().lv === 'text';
        else if (o === 'private') { m.options.privateModule = true; this.next(); }
        this.skipLine();
        continue;
      }
      let visibility: 'public' | 'private' | 'friend' = 'public';
      let explicitVis = false;
      let isStatic = false;
      for (;;) {
        const kk = tokKey(this.peek());
        if (kk === 'public' || kk === 'global') { visibility = 'public'; explicitVis = true; this.next(); }
        else if (kk === 'private') { visibility = 'private'; explicitVis = true; this.next(); }
        else if (kk === 'friend') { visibility = 'friend'; explicitVis = true; this.next(); }
        else if (kk === 'static') { isStatic = true; this.next(); }
        else break;
      }
      const kw = tokKey(this.peek());
      if (kw === 'sub' || kw === 'function' || kw === 'property') {
        m.procs.push(this.parseProc(visibility, isStatic));
      } else if (kw === 'const') {
        this.next();
        for (const c of this.parseConstItems()) m.consts.push({ ...c, visibility: visibility === 'private' ? 'private' : 'public' });
        this.endStmt();
      } else if (kw === 'type') {
        this.next();
        const name = this.expectId();
        this.endStmt();
        const fields: VarDecl[] = [];
        for (;;) {
          this.skipNl();
          if (this.isKw('end') && this.isKw('type', 1)) { this.next(); this.next(); break; }
          if (this.peek().t === 'eof') this.err('Expected: End Type');
          fields.push(this.parseVarDecl());
          this.endStmt();
        }
        m.types.push({ name: name.v, lname: name.lv, fields });
      } else if (kw === 'enum') {
        this.next();
        const name = this.expectId();
        this.endStmt();
        const members: { name: string; lname: string; value: Expr | null }[] = [];
        for (;;) {
          this.skipNl();
          if (this.isKw('end') && this.isKw('enum', 1)) { this.next(); this.next(); break; }
          if (this.peek().t === 'eof') this.err('Expected: End Enum');
          const id = this.expectId();
          let value: Expr | null = null;
          if (this.isOp('=')) { this.next(); value = this.parseExpr(); }
          members.push({ name: id.v, lname: id.lv, value });
          this.endStmt();
        }
        m.enums.push({ name: name.v, lname: name.lv, members });
      } else if (kw === 'declare') {
        this.next();
        if (this.isKw('ptrsafe')) this.next();
        const isFunction = this.isKw('function');
        this.next();
        const name = this.expectId();
        let lib = '', alias: string | null = null;
        if (this.isKw('lib')) { this.next(); lib = this.next().v; }
        if (this.isKw('alias')) { this.next(); alias = this.next().v; }
        const params = this.isOp('(') ? this.parseParams() : [];
        let returnType: TypeRef | null = null;
        if (this.isKw('as')) { this.next(); returnType = this.parseTypeRef(); }
        m.declares.push({ name: name.v, lname: name.lv, lib, alias, isFunction, params, returnType });
        this.endStmt();
      } else if (kw === 'dim' || explicitVis || kw === 'withevents') {
        if (kw === 'dim') this.next();
        do {
          if (this.isOp(',')) this.next();
          m.vars.push({ decl: this.parseVarDecl(), visibility: kw === 'dim' || visibility === 'private' ? (explicitVis && visibility === 'public' ? 'public' : 'private') : 'public' });
        } while (this.isOp(','));
        this.endStmt();
      } else {
        // stray statement outside a procedure: skip
        this.skipLine();
      }
    }
    return m;
  }

  parseProc(visibility: 'public' | 'private' | 'friend', isStatic: boolean): ProcDecl {
    const startTok = this.next();
    let kind: ProcKind = startTok.lv === 'sub' ? 'sub' : 'function';
    if (startTok.lv === 'property') {
      const pk = this.next().lv;
      kind = pk === 'get' ? 'get' : pk === 'let' ? 'let' : 'set';
    }
    const nameTok = this.expectId();
    const params = this.isOp('(') ? this.parseParams() : [];
    let returnType: TypeRef | null = nameTok.suffix ? suffixType(nameTok.suffix) : null;
    let returnsArray = false;
    if (this.isKw('as')) {
      this.next();
      returnType = this.parseTypeRef();
      if (this.isOp('(')) { this.next(); this.expectOp(')'); returnsArray = true; }
    }
    this.endStmt();
    const endKw = kind === 'sub' ? 'sub' : kind === 'function' ? 'function' : 'property';
    const body = this.parseBlock(() => this.isKw('end') && this.isKw(endKw, 1));
    const endLine = this.peek().line;
    this.next(); this.next();
    this.endStmt();
    const proc: ProcDecl = {
      kind, name: nameTok.v, lname: nameTok.lv, params, returnType, returnsArray, body, isStatic, visibility,
      line: startTok.line, endLine, locals: [], localConsts: [], staticLocals: new Set(),
    };
    collectLocals(body, proc);
    return proc;
  }

  parseParams(): Param[] {
    this.expectOp('(');
    const params: Param[] = [];
    while (!this.isOp(')')) {
      let optional = false, byVal = false, paramArray = false;
      for (;;) {
        if (this.isKw('optional')) { optional = true; this.next(); }
        else if (this.isKw('byval')) { byVal = true; this.next(); }
        else if (this.isKw('byref')) { byVal = false; this.next(); }
        else if (this.isKw('paramarray')) { paramArray = true; this.next(); }
        else break;
      }
      const name = this.expectId();
      let isArray = false;
      if (this.isOp('(')) { this.next(); this.expectOp(')'); isArray = true; }
      let type: TypeRef | null = name.suffix ? suffixType(name.suffix) : null;
      if (this.isKw('as')) { this.next(); type = this.parseTypeRef(); }
      let def: Expr | null = null;
      if (this.isOp('=')) { this.next(); def = this.parseExpr(); }
      params.push({ name: name.v, lname: name.lv, byVal, optional, paramArray, isArray, type, def });
      if (this.isOp(',')) this.next();
      else break;
    }
    this.expectOp(')');
    return params;
  }

  parseTypeRef(): TypeRef {
    let isNew = false;
    if (this.isKw('new')) { this.next(); isNew = true; }
    let name = this.expectId().v;
    while (this.isOp('.')) { this.next(); name += '.' + this.expectId().v; }
    const ref: TypeRef = { name, lname: name.toLowerCase(), isNew };
    if (ref.lname === 'string' && this.isOp('*')) {
      this.next();
      const n = this.next();
      ref.fixedLen = n.n ?? 0;
    }
    return ref;
  }

  parseVarDecl(): VarDecl {
    let withEvents = false;
    if (this.isKw('withevents')) { this.next(); withEvents = true; }
    const name = this.expectId();
    let isArray = false;
    let bounds: Bound[] | null = null;
    if (this.isOp('(')) {
      isArray = true;
      this.next();
      if (!this.isOp(')')) bounds = this.parseBounds();
      this.expectOp(')');
    }
    let type: TypeRef | null = name.suffix ? suffixType(name.suffix) : null;
    if (this.isKw('as')) { this.next(); type = this.parseTypeRef(); }
    return { name: name.v, lname: name.lv, type, isArray, bounds, withEvents };
  }

  parseBounds(): Bound[] {
    const bounds: Bound[] = [];
    for (;;) {
      const a = this.parseExpr();
      if (this.isKw('to')) { this.next(); bounds.push({ lo: a, hi: this.parseExpr() }); }
      else bounds.push({ lo: null, hi: a });
      if (this.isOp(',')) { this.next(); continue; }
      break;
    }
    return bounds;
  }

  parseConstItems() {
    const items: { name: string; lname: string; type: TypeRef | null; value: Expr }[] = [];
    do {
      if (this.isOp(',')) this.next();
      const name = this.expectId();
      let type: TypeRef | null = name.suffix ? suffixType(name.suffix) : null;
      if (this.isKw('as')) { this.next(); type = this.parseTypeRef(); }
      this.expectOp('=');
      items.push({ name: name.v, lname: name.lv, type, value: this.parseExpr() });
    } while (this.isOp(','));
    return items;
  }

  // ------------------------------------------------------------ blocks & statements
  parseBlock(stop: () => boolean): Block {
    const block: Block = { stmts: [], labels: new Map() };
    for (;;) {
      this.skipNl();
      const t = this.peek();
      if (t.t === 'eof') this.err('Unexpected end of module (missing End statement?)');
      if (this.pendingNext > 0) return block;
      if (stop()) return block;
      const prev = this.toks[this.pos - 1];
      const lineStart = !prev || (prev.t === 'nl' && prev.v === '\n');
      if (t.t === 'num' && lineStart) {
        this.next();
        const name = String(t.n);
        block.labels.set(name, block.stmts.length);
        block.stmts.push({ k: 'label', name, line: t.line });
        continue;
      }
      if (t.t === 'id' && lineStart && this.peek(1).t === 'nl' && this.peek(1).v === ':' && !STMT_KEYWORDS.has(t.lv) && !t.suffix) {
        this.next(); this.next();
        block.labels.set(t.lv, block.stmts.length);
        block.stmts.push({ k: 'label', name: t.lv, line: t.line });
        continue;
      }
      block.stmts.push(this.parseStatement());
    }
  }

  parseStatement(): Stmt {
    const t = this.peek();
    const line = t.line;
    const k = tokKey(t);
    const S = (s: any): Stmt => ({ ...s, line });
    switch (k) {
      case 'dim': case 'static': case 'private': case 'public': case 'global': {
        this.next();
        const decls: VarDecl[] = [];
        do { if (this.isOp(',')) this.next(); decls.push(this.parseVarDecl()); } while (this.isOp(','));
        this.endStmt();
        return S({ k: 'dim', kind: k, decls });
      }
      case 'const': {
        this.next();
        const items = this.parseConstItems();
        this.endStmt();
        return S({ k: 'const', items });
      }
      case 'redim': {
        this.next();
        let preserve = false;
        if (this.isKw('preserve')) { this.next(); preserve = true; }
        const items: { target: Expr; bounds: Bound[]; type: TypeRef | null }[] = [];
        do {
          if (this.isOp(',')) this.next();
          let target: Expr = this.parseSimpleTarget();
          this.expectOp('(');
          const bounds = this.parseBounds();
          this.expectOp(')');
          let type: TypeRef | null = null;
          if (this.isKw('as')) { this.next(); type = this.parseTypeRef(); }
          items.push({ target, bounds, type });
        } while (this.isOp(','));
        this.endStmt();
        return S({ k: 'redim', preserve, items });
      }
      case 'if': return this.parseIf(line);
      case 'select': return this.parseSelect(line);
      case 'for': return this.parseFor(line);
      case 'do': return this.parseDo(line);
      case 'while': {
        this.next();
        const cond = this.parseExpr();
        this.endStmt();
        const body = this.parseBlock(() => this.isKw('wend') || (this.isKw('end') && this.isKw('while', 1)));
        if (this.isKw('end')) this.next();
        this.next();
        this.endStmt();
        return S({ k: 'while', cond, body });
      }
      case 'with': {
        this.next();
        const obj = this.parseExpr();
        this.endStmt();
        const body = this.parseBlock(() => this.isKw('end') && this.isKw('with', 1));
        this.next(); this.next();
        this.endStmt();
        return S({ k: 'with', obj, body });
      }
      case 'exit': {
        this.next();
        const what = this.next().lv;
        this.endStmt();
        return S({ k: 'exit', what });
      }
      case 'goto': {
        this.next();
        const l = this.next();
        this.endStmt();
        return S({ k: 'goto', label: l.t === 'num' ? String(l.n) : l.lv });
      }
      case 'gosub': {
        this.next();
        const l = this.next();
        this.endStmt();
        return S({ k: 'gosub', label: l.t === 'num' ? String(l.n) : l.lv });
      }
      case 'return': this.next(); this.endStmt(); return S({ k: 'return' });
      case 'on': {
        this.next();
        if (this.isKw('local')) this.next();
        if (this.isKw('error')) {
          this.next();
          if (this.isKw('resume')) { this.next(); this.expectKw('next'); this.endStmt(); return S({ k: 'onerror', mode: 'resumenext' }); }
          this.expectKw('goto');
          if (this.isOp('-')) { this.next(); this.next(); this.endStmt(); return S({ k: 'onerror', mode: 'gotominus1' }); }
          const l = this.next();
          this.endStmt();
          if (l.t === 'num' && l.n === 0) return S({ k: 'onerror', mode: 'goto0' });
          return S({ k: 'onerror', mode: 'goto', label: l.t === 'num' ? String(l.n) : l.lv });
        }
        const expr = this.parseExpr();
        const gosub = this.isKw('gosub');
        this.next();
        const labels: string[] = [];
        do { if (this.isOp(',')) this.next(); const l = this.next(); labels.push(l.t === 'num' ? String(l.n) : l.lv); } while (this.isOp(','));
        this.endStmt();
        return S({ k: 'ongoto', expr, labels, gosub });
      }
      case 'resume': {
        this.next();
        if (this.atEnd() || this.isKw('else')) { this.endStmt(); return S({ k: 'resume', mode: 'retry' }); }
        if (this.isKw('next')) { this.next(); this.endStmt(); return S({ k: 'resume', mode: 'next' }); }
        const l = this.next();
        this.endStmt();
        if (l.t === 'num' && l.n === 0) return S({ k: 'resume', mode: 'retry' });
        return S({ k: 'resume', mode: 'label', label: l.t === 'num' ? String(l.n) : l.lv });
      }
      case 'end': {
        this.next();
        this.endStmt();
        return S({ k: 'end' });
      }
      case 'stop': this.next(); this.endStmt(); return S({ k: 'stop' });
      case 'set': {
        this.next();
        const target = this.parsePostfix();
        this.expectOp('=');
        const value = this.parseExpr();
        this.endStmt();
        return S({ k: 'assign', target, value, set: true });
      }
      case 'let': case 'lset': case 'rset': {
        this.next();
        const target = this.parsePostfix();
        this.expectOp('=');
        const value = this.parseExpr();
        this.endStmt();
        return S({ k: 'assign', target, value, set: false });
      }
      case 'call': {
        this.next();
        const e = this.parsePostfix();
        this.endStmt();
        if (e.k === 'call') return S({ k: 'call', callee: e.fn, args: e.args, explicit: true });
        return S({ k: 'call', callee: e, args: [], explicit: true });
      }
      case 'erase': {
        this.next();
        const targets: Expr[] = [];
        do { if (this.isOp(',')) this.next(); targets.push(this.parseSimpleTarget()); } while (this.isOp(','));
        this.endStmt();
        return S({ k: 'erase', targets });
      }
      case 'print': {
        if (this.isOp('#', 1)) {
          this.next(); this.next();
          const file = this.parseExpr();
          if (this.isOp(',')) this.next();
          const items = this.parsePrintItems();
          this.endStmt();
          return S({ k: 'print', file, items, debug: false });
        }
        break;
      }
      case 'write': {
        if (this.isOp('#', 1)) {
          this.next(); this.next();
          const file = this.parseExpr();
          const items: Expr[] = [];
          if (this.isOp(',')) {
            this.next();
            while (!this.atEnd()) { items.push(this.parseExpr()); if (this.isOp(',') || this.isOp(';')) this.next(); else break; }
          }
          this.endStmt();
          return S({ k: 'write', file, items });
        }
        break;
      }
      case 'open': {
        if (this.isOp('=', 1) || this.isOp('.', 1)) break;
        this.next();
        const path = this.parseExpr();
        let mode = 'random';
        if (this.isKw('for')) { this.next(); mode = this.next().lv; }
        while (!this.isKw('as') && !this.atEnd()) this.next(); // Access / Lock clauses
        this.expectKw('as');
        if (this.isOp('#')) this.next();
        const file = this.parseExpr();
        let len: Expr | null = null;
        if (this.isKw('len')) { this.next(); this.expectOp('='); len = this.parseExpr(); }
        this.endStmt();
        return S({ k: 'open', path, mode, file, len });
      }
      case 'close': {
        if (this.isOp('=', 1) || this.isOp('.', 1)) break;
        this.next();
        const files: Expr[] = [];
        while (!this.atEnd() && !this.isKw('else')) {
          if (this.isOp('#')) this.next();
          files.push(this.parseExpr());
          if (this.isOp(',')) this.next(); else break;
        }
        this.endStmt();
        return S({ k: 'close', files });
      }
      case 'line': {
        if (this.isKw('input', 1)) {
          this.next(); this.next();
          if (this.isOp('#')) this.next();
          const file = this.parseExpr();
          this.expectOp(',');
          const target = this.parsePostfix();
          this.endStmt();
          return S({ k: 'lineinput', file, target });
        }
        break;
      }
      case 'input': {
        if (this.isOp('#', 1)) {
          this.next(); this.next();
          const file = this.parseExpr();
          this.expectOp(',');
          const targets: Expr[] = [];
          do { if (this.isOp(',')) this.next(); targets.push(this.parsePostfix()); } while (this.isOp(','));
          this.endStmt();
          return S({ k: 'input', file, targets });
        }
        break;
      }
      case 'name': {
        if (!this.isOp('=', 1) && !this.isOp('.', 1) && !this.isOp('(', 1)) {
          this.next();
          const from = this.parseExpr();
          this.expectKw('as');
          const to = this.parseExpr();
          this.endStmt();
          return S({ k: 'name', from, to });
        }
        break;
      }
      case 'randomize': {
        if (this.isOp('=', 1)) break;
        this.next();
        const seed = this.atEnd() ? null : this.parseExpr();
        this.endStmt();
        return S({ k: 'randomize', seed });
      }
      case 'debug': {
        if (this.isOp('.', 1) && this.peek(2).lv === 'print') {
          this.next(); this.next(); this.next();
          const items = this.parsePrintItems();
          this.endStmt();
          return S({ k: 'print', file: null, items, debug: true });
        }
        break;
      }
      case 'raiseevent': {
        this.next();
        const e = this.parsePostfix();
        this.endStmt();
        const fn = e.k === 'call' ? e.fn : e;
        if (fn.k !== 'id') this.err('Expected: identifier');
        return S({ k: 'raiseevent', name: (fn as any).name, lname: (fn as any).lname, args: e.k === 'call' ? e.args : [] });
      }
      case 'attribute':
        this.skipLine();
        this.endStmt();
        return S({ k: 'nop' });
      case 'option':
        this.skipLine(); this.endStmt();
        return S({ k: 'nop' });
    }
    // assignment or call
    const startPos = this.pos;
    const target = this.parsePostfix();
    if (this.isOp('=')) {
      this.next();
      const value = this.parseExpr();
      this.endStmt();
      return S({ k: 'assign', target, value, set: false });
    }
    if (this.atEnd() || this.isKw('else')) {
      this.endStmt();
      if (target.k === 'call') {
        // "Foo (x)": the parentheses belong to the argument expression, which makes it ByVal
        let args = target.args;
        if ((target as any).parenPos !== undefined && args.length === 1 && args[0].e && !args[0].name) args = [{ ...args[0], byVal: true }];
        return S({ k: 'call', callee: target.fn, args, explicit: false });
      }
      return S({ k: 'call', callee: target, args: [], explicit: false });
    }
    // Call without parentheses where the first argument starts with '(' etc.
    let callee: Expr = target;
    if (target.k === 'call' && (target as any).parenPos !== undefined) {
      this.pos = (target as any).parenPos;
      callee = target.fn;
    }
    if (startPos === this.pos) this.err('Syntax error');
    const args = this.parseArgList();
    this.endStmt();
    return S({ k: 'call', callee, args, explicit: false });
  }

  parseSimpleTarget(): Expr {
    // identifier or member chain without call parentheses (used by ReDim / Erase)
    let e: Expr;
    if (this.isOp('.')) { this.next(); const n = this.expectId(); e = { k: 'member', obj: null, name: n.v, lname: n.lv }; }
    else { const n = this.expectId(); e = { k: 'id', name: n.v, lname: n.lv }; }
    while (this.isOp('.')) { this.next(); const n = this.expectId(); e = { k: 'member', obj: e, name: n.v, lname: n.lv }; }
    return e;
  }

  parsePrintItems(): { e: Expr | null; sep: string }[] {
    const items: { e: Expr | null; sep: string }[] = [];
    while (!this.atEnd() && !this.isKw('else')) {
      let e: Expr | null = null;
      if (!this.isOp(';') && !this.isOp(',')) e = this.parseExpr();
      let sep = '';
      if (this.isOp(';') || this.isOp(',')) sep = this.next().v;
      items.push({ e, sep });
      if (!sep) break;
    }
    return items;
  }

  parseIf(line: number): Stmt {
    this.next();
    const cond = this.parseExpr();
    this.expectKw('then');
    if (this.atLineEnd() || (this.peek().t === 'nl' && this.peek().v === ':' && this.peek(1).t === 'nl' && this.peek(1).v === '\n')) {
      // block If
      this.endStmt();
      const branches: { cond: Expr; body: Block }[] = [];
      const stop = () => this.isKw('elseif') || this.isKw('else') || this.isKw('endif') || (this.isKw('end') && this.isKw('if', 1));
      branches.push({ cond, body: this.parseBlock(stop) });
      let elseBlock: Block | null = null;
      for (;;) {
        if (this.isKw('elseif')) {
          this.next();
          const c = this.parseExpr();
          this.expectKw('then');
          this.endStmt();
          branches.push({ cond: c, body: this.parseBlock(stop) });
        } else if (this.isKw('else')) {
          this.next();
          if (this.peek().t === 'nl') this.next();
          elseBlock = this.parseBlock(stop);
        } else if (this.isKw('endif')) { this.next(); break; }
        else { this.next(); this.next(); break; }
      }
      this.endStmt();
      return { k: 'if', branches, else: elseBlock, line };
    }
    // single-line If
    const parseInline = (): Block => {
      const block: Block = { stmts: [], labels: new Map() };
      if (this.peek().t === 'num') {
        const n = this.next();
        block.stmts.push({ k: 'goto', label: String(n.n), line });
        return block;
      }
      for (;;) {
        if (this.peek().t === 'nl' && this.peek().v === ':') { this.next(); continue; }
        if (this.atLineEnd() || this.isKw('else')) break;
        const s = this.parseStatementInline();
        block.stmts.push(s);
      }
      return block;
    };
    const thenBlock = parseInline();
    let elseBlock: Block | null = null;
    if (this.isKw('else')) { this.next(); elseBlock = parseInline(); }
    if (this.atLineEnd() && this.peek().t === 'nl') this.next();
    return { k: 'if', branches: [{ cond, body: thenBlock }], else: elseBlock, line };
  }

  /** A statement inside a single-line If: must not consume the line terminator. */
  parseStatementInline(): Stmt {
    const save = this.toks;
    // temporarily make endStmt stop at ':' only by parsing normally; parseStatement's endStmt
    // consumes one 'nl' token, which for inline statements is either ':' or the final newline.
    const s = this.parseStatement();
    const prev = this.toks[this.pos - 1];
    if (prev && prev.t === 'nl' && prev.v === '\n') this.pos--; // give the newline back
    void save;
    return s;
  }

  parseSelect(line: number): Stmt {
    this.next();
    this.expectKw('case');
    const expr = this.parseExpr();
    this.endStmt();
    const cases: { tests: CaseTest[]; body: Block }[] = [];
    let elseBlock: Block | null = null;
    const stop = () => this.isKw('case') || (this.isKw('end') && this.isKw('select', 1));
    this.skipNl();
    while (!(this.isKw('end') && this.isKw('select', 1))) {
      this.skipNl();
      if (this.isKw('end') && this.isKw('select', 1)) break;
      this.expectKw('case');
      if (this.isKw('else')) {
        this.next();
        if (this.peek().t === 'nl') this.next();
        elseBlock = this.parseBlock(stop);
        continue;
      }
      const tests: CaseTest[] = [];
      do {
        if (this.isOp(',')) this.next();
        if (this.isKw('is')) {
          this.next();
          const op = this.next().v;
          tests.push({ k: 'is', op, e: this.parseExpr() });
        } else {
          const a = this.parseExpr();
          if (this.isKw('to')) { this.next(); tests.push({ k: 'range', lo: a, hi: this.parseExpr() }); }
          else tests.push({ k: 'val', e: a });
        }
      } while (this.isOp(','));
      if (this.peek().t === 'nl') this.next();
      cases.push({ tests, body: this.parseBlock(stop) });
    }
    this.next(); this.next();
    this.endStmt();
    return { k: 'select', expr, cases, else: elseBlock, line };
  }

  parseFor(line: number): Stmt {
    this.next();
    const stop = () => this.isKw('next');
    const finishNext = () => {
      if (this.pendingNext > 0) { this.pendingNext--; return; }
      this.expectKw('next');
      let count = 0;
      while (!this.atEnd() && !this.isKw('else')) {
        this.parsePostfix();
        count++;
        if (this.isOp(',')) this.next(); else break;
      }
      if (count > 1) this.pendingNext = count - 1;
      if (this.pendingNext === 0) this.endStmt();
    };
    if (this.isKw('each')) {
      this.next();
      const v = this.parsePostfix();
      this.expectKw('in');
      const coll = this.parseExpr();
      this.endStmt();
      const body = this.parseBlock(stop);
      finishNext();
      return { k: 'foreach', v, coll, body, line };
    }
    const v = this.parsePostfix();
    this.expectOp('=');
    const from = this.parseExpr();
    this.expectKw('to');
    const to = this.parseExpr();
    let step: Expr | null = null;
    if (this.isKw('step')) { this.next(); step = this.parseExpr(); }
    this.endStmt();
    const body = this.parseBlock(stop);
    finishNext();
    return { k: 'for', v, from, to, step, body, line };
  }

  parseDo(line: number): Stmt {
    this.next();
    let pre: { until: boolean; cond: Expr } | null = null;
    if (this.isKw('while') || this.isKw('until')) {
      const until = this.next().lv === 'until';
      pre = { until, cond: this.parseExpr() };
    }
    this.endStmt();
    const body = this.parseBlock(() => this.isKw('loop'));
    this.next();
    let post: { until: boolean; cond: Expr } | null = null;
    if (this.isKw('while') || this.isKw('until')) {
      const until = this.next().lv === 'until';
      post = { until, cond: this.parseExpr() };
    }
    this.endStmt();
    return { k: 'do', pre, post, body, line };
  }

  // ------------------------------------------------------------ arguments
  parseArgList(): Arg[] {
    const args: Arg[] = [];
    if (this.atEnd() || this.isKw('else')) return args;
    for (;;) {
      if (this.isOp(',')) { args.push({ e: null }); this.next(); continue; }
      args.push(this.parseArg());
      if (this.isOp(',')) {
        this.next();
        if (this.atEnd()) { args.push({ e: null }); break; }
        continue;
      }
      break;
    }
    return args;
  }

  parseArg(): Arg {
    if (this.peek().t === 'id' && this.isOp(':=', 1)) {
      const n = this.next();
      this.next();
      return { e: this.parseExpr(), name: n.v, lname: n.lv };
    }
    if (this.isKw('byval')) { this.next(); return { e: this.parseExpr(), byVal: true }; }
    return { e: this.parseExpr() };
  }

  parseParenArgs(): Arg[] {
    this.expectOp('(');
    const args: Arg[] = [];
    if (this.isOp(')')) { this.next(); return args; }
    for (;;) {
      if (this.isOp(',')) { args.push({ e: null }); this.next(); continue; }
      if (this.isOp(')')) { args.push({ e: null }); break; }
      args.push(this.parseArg());
      if (this.isOp(',')) { this.next(); if (this.isOp(')')) { args.push({ e: null }); break; } continue; }
      break;
    }
    this.expectOp(')');
    return args;
  }

  // ------------------------------------------------------------ expressions
  parseExpr(): Expr { return this.parseBinary(0); }

  private static LEVELS: { ops: string[]; kw?: boolean }[] = [
    { ops: ['imp'], kw: true },
    { ops: ['eqv'], kw: true },
    { ops: ['xor'], kw: true },
    { ops: ['or'], kw: true },
    { ops: ['and'], kw: true },
  ];

  parseBinary(level: number): Expr {
    if (level >= Parser.LEVELS.length) return this.parseNot();
    let l = this.parseBinary(level + 1);
    for (;;) {
      const lv = Parser.LEVELS[level];
      const k = tokKey(this.peek());
      if (lv.ops.includes(k)) {
        this.next();
        l = { k: 'bin', op: k, l, r: this.parseBinary(level + 1) };
      } else return l;
    }
  }

  parseNot(): Expr {
    if (this.isKw('not')) { this.next(); return { k: 'un', op: 'not', e: this.parseNot() }; }
    return this.parseCompare();
  }

  parseCompare(): Expr {
    let l = this.parseConcat();
    for (;;) {
      const t = this.peek();
      if (t.t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(t.v)) {
        this.next();
        l = { k: 'bin', op: t.v, l, r: this.parseConcat() };
      } else if (this.isKw('is') || this.isKw('like')) {
        const op = this.next().lv;
        l = { k: 'bin', op, l, r: this.parseConcat() };
      } else return l;
    }
  }

  parseConcat(): Expr {
    let l = this.parseAdd();
    while (this.isOp('&')) { this.next(); l = { k: 'bin', op: '&', l, r: this.parseAdd() }; }
    return l;
  }

  parseAdd(): Expr {
    let l = this.parseMod();
    while (this.isOp('+') || this.isOp('-')) { const op = this.next().v; l = { k: 'bin', op, l, r: this.parseMod() }; }
    return l;
  }

  parseMod(): Expr {
    let l = this.parseIntDiv();
    while (this.isKw('mod')) { this.next(); l = { k: 'bin', op: 'mod', l, r: this.parseIntDiv() }; }
    return l;
  }

  parseIntDiv(): Expr {
    let l = this.parseMul();
    while (this.isOp('\\')) { this.next(); l = { k: 'bin', op: '\\', l, r: this.parseMul() }; }
    return l;
  }

  parseMul(): Expr {
    let l = this.parseUnary();
    while (this.isOp('*') || this.isOp('/')) { const op = this.next().v; l = { k: 'bin', op, l, r: this.parseUnary() }; }
    return l;
  }

  parseUnary(): Expr {
    if (this.isOp('-')) { this.next(); return { k: 'un', op: '-', e: this.parseUnary() }; }
    if (this.isOp('+')) { this.next(); return this.parseUnary(); }
    if (this.isKw('not')) { this.next(); return { k: 'un', op: 'not', e: this.parseUnary() }; }
    return this.parsePow();
  }

  parsePow(): Expr {
    let l = this.parsePostfix();
    while (this.isOp('^')) {
      this.next();
      l = { k: 'bin', op: '^', l, r: this.parsePowOperand() };
    }
    return l;
  }

  parsePowOperand(): Expr {
    if (this.isOp('-')) { this.next(); return { k: 'un', op: '-', e: this.parsePowOperand() }; }
    if (this.isOp('+')) { this.next(); return this.parsePowOperand(); }
    return this.parsePostfix();
  }

  parsePostfix(): Expr {
    let e: Expr;
    if (this.isOp('.') || this.isOp('!')) {
      const bang = this.next().v === '!';
      const n = this.expectId();
      e = { k: 'member', obj: null, name: n.v, lname: n.lv, bang };
    } else {
      e = this.parsePrimary();
    }
    for (;;) {
      if (this.isOp('.')) {
        this.next();
        const n = this.next();
        if (n.t !== 'id') this.err('Expected: identifier', n);
        e = { k: 'member', obj: e, name: n.v, lname: n.lv };
      } else if (this.isOp('!') && this.peek(1).t === 'id') {
        this.next();
        const n = this.next();
        e = { k: 'member', obj: e, name: n.v, lname: n.lv, bang: true };
      } else if (this.isOp('(') && (e.k === 'id' || e.k === 'member' || e.k === 'call' || e.k === 'me')) {
        const parenPos = this.pos;
        const args = this.parseParenArgs();
        const c: any = { k: 'call', fn: e, args };
        c.parenPos = parenPos;
        e = c;
      } else return e;
    }
  }

  parsePrimary(): Expr {
    const t = this.peek();
    if (t.t === 'num') { this.next(); return { k: 'num', v: t.n!, suffix: t.suffix }; }
    if (t.t === 'str') { this.next(); return { k: 'str', v: t.v }; }
    if (t.t === 'date') { this.next(); return { k: 'date', v: t.v }; }
    if (t.t === 'op' && t.v === '(') {
      this.next();
      const e = this.parseExpr();
      this.expectOp(')');
      return { k: 'paren', e };
    }
    if (t.t === 'op' && t.v === '#') {
      // file number in function call position e.g. EOF(#1)
      this.next();
      return this.parsePrimary();
    }
    if (t.t === 'id') {
      if (!t.bracket) {
        switch (t.lv) {
          case 'true': case 'false': case 'nothing': case 'empty': case 'null':
            this.next();
            return { k: 'lit', v: t.lv as any };
          case 'me': this.next(); return { k: 'me' };
          case 'new': {
            this.next();
            let name = this.expectId().v;
            while (this.isOp('.')) { this.next(); name += '.' + this.expectId().v; }
            return { k: 'new', cls: name };
          }
          case 'typeof': {
            this.next();
            const e = this.parsePostfix();
            this.expectKw('is');
            let name = this.expectId().v;
            while (this.isOp('.')) { this.next(); name += '.' + this.expectId().v; }
            return { k: 'typeof', e, type: name };
          }
          case 'addressof': {
            this.next();
            const n = this.expectId();
            return { k: 'addressof', name: n.v };
          }
        }
      }
      this.next();
      return { k: 'id', name: t.v, lname: t.lv };
    }
    this.err(`Syntax error near '${t.v}'`);
  }
}

function suffixType(s: string): TypeRef {
  const map: Record<string, string> = { '%': 'integer', '&': 'long', '!': 'single', '#': 'double', '@': 'currency', $: 'string', '^': 'longlong' };
  const n = map[s] || 'variant';
  return { name: n, lname: n };
}

function collectLocals(block: Block, proc: ProcDecl) {
  for (const s of block.stmts) {
    switch (s.k) {
      case 'dim':
        for (const d of s.decls) {
          proc.locals.push(d);
          if (s.kind === 'static' || proc.isStatic) proc.staticLocals.add(d.lname);
        }
        break;
      case 'const':
        proc.localConsts.push(...s.items);
        break;
      case 'if':
        s.branches.forEach((b) => collectLocals(b.body, proc));
        if (s.else) collectLocals(s.else, proc);
        break;
      case 'select':
        s.cases.forEach((c) => collectLocals(c.body, proc));
        if (s.else) collectLocals(s.else, proc);
        break;
      case 'for': case 'foreach': case 'do': case 'while': case 'with':
        collectLocals(s.body, proc);
        break;
    }
  }
}

export function parseModule(src: string): ModuleAst {
  return new Parser(src).parseModule();
}
