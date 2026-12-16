/**
 * Calling the Word object model from the user interface. Editing commands go through the
 * same objects macros use (Selection, Font, ParagraphFormat …), so a button and the
 * equivalent VBA statement behave the same.
 */
import { MISSING } from '../../core/vba/values';

function step(o: any, name: string, args: any[] = []): any {
  if (!o || typeof o.$invoke !== 'function') throw new Error(`Not an object at ${name}`);
  return o.$invoke('get', name, args);
}

/** Read a property path such as "Font.Bold". */
export function omGet(obj: any, path: string): any {
  let o = obj;
  for (const p of path.split('.')) o = step(o, p);
  return o;
}

/** Assign a property path such as "ParagraphFormat.Alignment". */
export function omLet(obj: any, path: string, value: any) {
  const parts = path.split('.');
  let o = obj;
  for (const p of parts.slice(0, -1)) o = step(o, p);
  o.$invoke('let', parts[parts.length - 1], [], null, value);
}

/** Call a method path such as "Range.ListFormat.ApplyBulletDefault" (named arguments as an object). */
export function omCall(obj: any, path: string, args: any[] = [], named?: Record<string, any>): any {
  const parts = path.split('.');
  let o = obj;
  for (const p of parts.slice(0, -1)) o = step(o, p);
  const nm = named ? new Map(Object.entries(named).map(([k, v]) => [k.toLowerCase(), v])) : null;
  return o.$invoke('call', parts[parts.length - 1], args.map((a) => (a === undefined ? MISSING : a)), nm);
}
