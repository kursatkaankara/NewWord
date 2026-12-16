/**
 * Base class for automation objects exposed to VBA (host objects like Range,
 * and built-in library objects like Collection or Dictionary).
 */
import { MISSING, VbRuntimeError, EMPTY } from './values';

export class Args {
  constructor(public pos: any[], public named: Map<string, any> | null, public params?: string[]) {}
  static empty = new Args([], null);
  /** Argument by position or (case-insensitive) parameter name; MISSING when absent. */
  get(i: number, def: any = MISSING): any {
    let v: any = undefined;
    if (this.named && this.params && this.params[i]) {
      const key = this.params[i].toLowerCase();
      if (this.named.has(key)) v = this.named.get(key);
    }
    if (v === undefined && i < this.pos.length) v = this.pos[i];
    if (v === undefined || v === MISSING) return def;
    return v;
  }
  has(i: number): boolean { return this.get(i) !== MISSING; }
  get length() { return Math.max(this.pos.length, this.named ? this.named.size : 0); }
}

export interface MemberSpec {
  params?: string[];
  get?: (this: any, a: Args) => any;
  set?: (this: any, v: any, a: Args) => void;
  call?: (this: any, a: Args) => any;
}

export type InvokeMode = 'get' | 'let' | 'set' | 'call';

const MEMBERS = Symbol('members');

export abstract class ComObject {
  abstract get className(): string;
  /** Lower-case name of the default member, if any (overridden through defineMembers). */
  get defaultMember(): string | null { return null; }

  $members(): Record<string, MemberSpec> {
    return (this as any)[MEMBERS] || {};
  }

  $has(name: string): boolean {
    return !!this.$members()[name.toLowerCase()];
  }

  $typeName(): string { return this.className; }

  $invoke(mode: InvokeMode, name: string, pos: any[] = [], named: Map<string, any> | null = null, value?: any): any {
    const lname = name.toLowerCase();
    const spec = this.$members()[lname];
    if (!spec) return this.$missingMember(mode, name, pos, named, value);
    const args = new Args(pos, named, spec.params);
    if (mode === 'let' || mode === 'set') {
      if (spec.set) { spec.set.call(this, value, args); return undefined; }
      if (spec.get) {
        // Obj.Prop(args) = v where Prop takes no parameters: the arguments go to Prop's default member
        const noParams = !spec.params || !spec.params.length;
        const target = spec.get.call(this, noParams ? Args.empty : args);
        if (target instanceof ComObject && target.defaultMember) return target.$invoke(mode, target.defaultMember, noParams ? pos : [], noParams ? named : null, value);
      }
      throw new VbRuntimeError(438);
    }
    if (spec.call) return spec.call.call(this, args);
    if (spec.get) {
      if ((!spec.params || !spec.params.length) && (pos.length || (named && named.size))) {
        const r = spec.get.call(this, Args.empty);
        if (r && typeof r.$invoke === 'function') {
          const dm = r.defaultMember;
          if (!dm) throw new VbRuntimeError(438);
          return r.$invoke('get', dm, pos, named);
        }
        throw new VbRuntimeError(450);
      }
      return spec.get.call(this, args);
    }
    throw new VbRuntimeError(438);
  }

  /** Hook for objects that accept dynamic member names. */
  $missingMember(_mode: InvokeMode, _name: string, _pos: any[], _named: Map<string, any> | null, _value?: any): any {
    throw new VbRuntimeError(438, `Object doesn't support this property or method (${this.className}.${_name})`);
  }

  $default(): any {
    if (!this.defaultMember) return this;
    const spec = this.$members()[this.defaultMember];
    if (spec?.get && (!spec.params || !spec.params.length || spec.params[0].startsWith('?'))) return spec.get.call(this, Args.empty);
    return this;
  }

  /** Items for For Each, or null if not enumerable. */
  $enum(): any[] | null { return null; }
}

/** Declare members on a ComObject subclass (inherits the parent's members). */
export function defineMembers(cls: any, members: Record<string, MemberSpec>, defaultMember?: string) {
  const parent = Object.getPrototypeOf(cls.prototype)[MEMBERS] || {};
  const own: Record<string, MemberSpec> = { ...parent };
  for (const [k, v] of Object.entries(members)) own[k.toLowerCase()] = v;
  Object.defineProperty(cls.prototype, MEMBERS, { value: own, writable: true, configurable: true });
  if (defaultMember) {
    const dm = defaultMember.toLowerCase();
    Object.defineProperty(cls.prototype, 'defaultMember', { get: () => dm, set: () => {}, configurable: true });
  }
}

/** Shorthand for a read-only property. */
export const ro = (get: (this: any, a: Args) => any, params?: string[]): MemberSpec => ({ get, params });
/** Read/write property. */
export const rw = (get: (this: any, a: Args) => any, set: (this: any, v: any, a: Args) => void, params?: string[]): MemberSpec => ({ get, set, params });
/** Method. */
export const method = (params: string[], call: (this: any, a: Args) => any): MemberSpec => ({ params, call });
/** A property that silently accepts any value (for Word options we do not model). */
export const dummy = (value: any = EMPTY): MemberSpec => {
  let v = value;
  return { get: () => v, set: (nv) => { v = nv; } };
};
