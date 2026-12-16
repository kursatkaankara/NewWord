import { Node as PMNode } from 'prosemirror-model';
import { WordDocument } from '../../src/core/model/document';

/** Compact text dump of a document for assertions: one line per paragraph. */
export function dump(wd: WordDocument, doc: PMNode = wd.doc): string[] {
  const out: string[] = [];
  const para = (p: PMNode, prefix: string) => {
    let t = '';
    p.forEach((n) => {
      if (n.isText) {
        const m = n.marks.map((x) => x.type.name === 'bold' ? (x.attrs.val ? 'B' : '') : x.type.name === 'italic' ? (x.attrs.val ? 'I' : '') : x.type.name === 'link' ? 'L' : '').join('');
        t += m ? `{${m}:${n.text}}` : n.text;
      } else if (n.type.name === 'page_break') t += '<PB>';
      else if (n.type.name === 'hard_break') t += '<BR>';
      else if (n.type.name === 'image') t += `<IMG${n.attrs.placeholder ? '?' : ''}>`;
      else if (n.type.name === 'field') t += `<F:${n.attrs.code.trim().split(/\s+/)[0]}=${n.attrs.result}>`;
      else if (n.type.name === 'footnote_ref') t += `<${n.attrs.kind === 'endnote' ? 'EN' : 'FN'}${n.attrs.id}>`;
    });
    const a = p.attrs;
    const tags = [a.styleId ? '@' + a.styleId : '', a.numId && a.numId !== '0' ? `#${a.numId}.${a.ilvl ?? 0}` : '', a.align ? '^' + a.align : ''].filter(Boolean).join(' ');
    out.push(prefix + (tags ? `[${tags}] ` : '') + t);
  };
  const walk = (c: PMNode, prefix: string) => c.forEach((b) => {
    if (b.type.name === 'paragraph') para(b, prefix);
    else if (b.type.name === 'table') {
      out.push(prefix + 'TABLE');
      b.forEach((row, _, ri) => row.forEach((cell, __, ci) => walk(cell, `${prefix}  |${ri}|${ci}| `)));
    }
  });
  walk(doc, '');
  return out;
}
