/** VBA abstract syntax tree. Names are stored with their original spelling plus a lower-case key. */

export type Expr =
  | { k: 'num'; v: number; suffix?: string }
  | { k: 'str'; v: string }
  | { k: 'date'; v: string }
  | { k: 'lit'; v: 'true' | 'false' | 'nothing' | 'empty' | 'null' }
  | { k: 'me' }
  | { k: 'id'; name: string; lname: string }
  | { k: 'member'; obj: Expr | null; name: string; lname: string; bang?: boolean }
  | { k: 'call'; fn: Expr; args: Arg[] }
  | { k: 'bin'; op: string; l: Expr; r: Expr }
  | { k: 'un'; op: string; e: Expr }
  | { k: 'new'; cls: string }
  | { k: 'typeof'; e: Expr; type: string }
  | { k: 'paren'; e: Expr }
  | { k: 'addressof'; name: string };

export interface Arg { e: Expr | null; name?: string; lname?: string; byVal?: boolean }

export interface TypeRef { name: string; lname: string; fixedLen?: number; isNew?: boolean }

export interface Bound { lo: Expr | null; hi: Expr }

export interface VarDecl {
  name: string;
  lname: string;
  type: TypeRef | null;
  isArray: boolean;
  bounds: Bound[] | null; // null for dynamic arrays "()"
  withEvents?: boolean;
}

export interface Param {
  name: string;
  lname: string;
  byVal: boolean;
  optional: boolean;
  paramArray: boolean;
  isArray: boolean;
  type: TypeRef | null;
  def: Expr | null;
}

export type CaseTest = { k: 'val'; e: Expr } | { k: 'range'; lo: Expr; hi: Expr } | { k: 'is'; op: string; e: Expr };

export interface Block {
  stmts: Stmt[];
  labels: Map<string, number>;
}

export type Stmt = { line: number } & (
  | { k: 'dim'; kind: string; decls: VarDecl[] }
  | { k: 'const'; items: { name: string; lname: string; type: TypeRef | null; value: Expr }[] }
  | { k: 'redim'; preserve: boolean; items: { target: Expr; bounds: Bound[]; type: TypeRef | null }[] }
  | { k: 'assign'; target: Expr; value: Expr; set: boolean }
  | { k: 'call'; callee: Expr; args: Arg[]; explicit: boolean }
  | { k: 'if'; branches: { cond: Expr; body: Block }[]; else: Block | null }
  | { k: 'select'; expr: Expr; cases: { tests: CaseTest[]; body: Block }[]; else: Block | null }
  | { k: 'for'; v: Expr; from: Expr; to: Expr; step: Expr | null; body: Block }
  | { k: 'foreach'; v: Expr; coll: Expr; body: Block }
  | { k: 'do'; pre: { until: boolean; cond: Expr } | null; post: { until: boolean; cond: Expr } | null; body: Block }
  | { k: 'while'; cond: Expr; body: Block }
  | { k: 'with'; obj: Expr; body: Block }
  | { k: 'exit'; what: string }
  | { k: 'goto'; label: string }
  | { k: 'gosub'; label: string }
  | { k: 'return' }
  | { k: 'ongoto'; expr: Expr; labels: string[]; gosub: boolean }
  | { k: 'label'; name: string }
  | { k: 'onerror'; mode: 'resumenext' | 'goto0' | 'goto' | 'gotominus1'; label?: string }
  | { k: 'resume'; mode: 'next' | 'retry' | 'label'; label?: string }
  | { k: 'end' }
  | { k: 'stop' }
  | { k: 'erase'; targets: Expr[] }
  | { k: 'print'; file: Expr | null; items: { e: Expr | null; sep: string }[]; debug: boolean }
  | { k: 'write'; file: Expr; items: Expr[] }
  | { k: 'open'; path: Expr; mode: string; file: Expr; len: Expr | null }
  | { k: 'close'; files: Expr[] }
  | { k: 'lineinput'; file: Expr; target: Expr }
  | { k: 'input'; file: Expr; targets: Expr[] }
  | { k: 'name'; from: Expr; to: Expr }
  | { k: 'randomize'; seed: Expr | null }
  | { k: 'raiseevent'; name: string; lname: string; args: Arg[] }
  | { k: 'nop' }
);

export type ProcKind = 'sub' | 'function' | 'get' | 'let' | 'set';

export interface ProcDecl {
  kind: ProcKind;
  name: string;
  lname: string;
  params: Param[];
  returnType: TypeRef | null;
  returnsArray: boolean;
  body: Block;
  isStatic: boolean;
  visibility: 'public' | 'private' | 'friend';
  line: number;
  endLine: number;
  /** All local declarations (hoisted). */
  locals: VarDecl[];
  localConsts: { name: string; lname: string; type: TypeRef | null; value: Expr }[];
  staticLocals: Set<string>;
}

export interface TypeDecl { name: string; lname: string; fields: VarDecl[] }
export interface EnumDecl { name: string; lname: string; members: { name: string; lname: string; value: Expr | null }[] }
export interface DeclareDecl { name: string; lname: string; lib: string; alias: string | null; isFunction: boolean; params: Param[]; returnType: TypeRef | null }

export interface ModuleAst {
  options: { explicit: boolean; base: number; compareText: boolean; privateModule: boolean };
  vars: { decl: VarDecl; visibility: 'public' | 'private' }[];
  consts: { name: string; lname: string; type: TypeRef | null; value: Expr; visibility: 'public' | 'private' }[];
  procs: ProcDecl[];
  types: TypeDecl[];
  enums: EnumDecl[];
  declares: DeclareDecl[];
  /** Interfaces named by Implements (lower case). */
  implements?: string[];
}
