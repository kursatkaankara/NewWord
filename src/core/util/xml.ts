/** Small namespace-agnostic XML helpers on top of @xmldom/xmldom (works in Node and browsers). */
import { DOMParser as XDOMParser } from '@xmldom/xmldom';

export type XEl = Element;

export function parseXml(text: string): Document {
  // Strip a BOM and parse leniently.
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const parser = new XDOMParser({ onError: () => {} } as any);
  return parser.parseFromString(text, 'text/xml') as unknown as Document;
}

export function localName(n: Node): string {
  const anyN = n as any;
  return anyN.localName || String(anyN.nodeName || '').replace(/^.*:/, '');
}

export function elements(parent: Node | null | undefined, name?: string): XEl[] {
  const out: XEl[] = [];
  if (!parent) return out;
  for (let c = parent.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && (!name || localName(c) === name)) out.push(c as XEl);
  }
  return out;
}

export function child(parent: Node | null | undefined, name: string): XEl | null {
  if (!parent) return null;
  for (let c = parent.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && localName(c) === name) return c as XEl;
  }
  return null;
}

/** Descendant elements by local name (depth-first, document order). */
export function descendants(parent: Node | null | undefined, name: string): XEl[] {
  const out: XEl[] = [];
  const walk = (n: Node) => {
    for (let c = n.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1) {
        if (localName(c) === name) out.push(c as XEl);
        walk(c);
      }
    }
  };
  if (parent) walk(parent);
  return out;
}

/** Attribute by qualified name ("w:val") or by local name, ignoring the prefix. */
export function attr(el: XEl | null | undefined, name: string): string | null {
  if (!el) return null;
  const direct = el.getAttribute(name);
  if (direct !== null && direct !== '') return direct;
  const local = name.includes(':') ? name.split(':')[1] : name;
  const attrs = el.attributes;
  for (let i = 0; i < attrs.length; i++) {
    const a = attrs[i] as any;
    const ln = a.localName || String(a.name).replace(/^.*:/, '');
    if (ln === local) return a.value;
  }
  return direct;
}

export function textOf(el: Node | null | undefined): string {
  if (!el) return '';
  return (el as any).textContent || '';
}

export function esc(s: string): string {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    // strip characters not allowed in XML 1.0
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '');
}

/** On/off property value (w:b, w:i …): absent val means true. */
export function onOff(el: XEl | null): boolean | undefined {
  if (!el) return undefined;
  const v = attr(el, 'w:val');
  if (v === null || v === '') return true;
  return !(v === '0' || v === 'false' || v === 'off' || v === 'none');
}
