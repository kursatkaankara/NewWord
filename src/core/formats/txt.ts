/** Plain text (.txt) import/export with Word-like encoding handling. */
import { Node as PMNode } from 'prosemirror-model';
import { WordDocument, docFromText } from '../model/document';
import { ListCounter } from '../model/numbering';
import { decodeTextFile, encodeText, encodable } from './builder';

export function readTxt(bytes: Uint8Array): WordDocument {
  const { text, cp } = decodeTextFile(bytes, 1254);
  const wd = new WordDocument(docFromText(text));
  wd.sourceFormat = 'txt';
  (wd as any).textEncoding = cp;
  return wd;
}

/** Text of a block sequence the way Word writes it to a .txt file. */
export function plainText(wd: WordDocument, doc: PMNode = wd.doc, eol = '\r\n'): string {
  const counter = new ListCounter(wd.numbering);
  const lines: string[] = [];
  const inlineText = (p: PMNode): string => {
    let s = '';
    p.forEach((n) => {
      switch (n.type.name) {
        case 'text': if (!n.marks.some((m) => m.type.name === 'hidden' && m.attrs.val !== false)) s += n.text; break;
        case 'hard_break': s += eol; break;
        case 'page_break': s += '\f'; break;
        case 'field': s += n.attrs.result || ''; break;
        case 'footnote_ref': s += n.attrs.custom || ''; break;
        case 'image': break;
        default: break;
      }
    });
    return s;
  };
  const para = (p: PMNode): string => {
    let prefix = '';
    const numId = p.attrs.numId || (p.attrs.styleId ? wd.styles.resolvePara(p.attrs.styleId).numId : null);
    if (numId && numId !== '0') {
      const ilvl = p.attrs.ilvl ?? 0;
      const marker = counter.next(numId, ilvl);
      if (marker != null) {
        const lvl = wd.numbering.level(numId, ilvl);
        prefix = (lvl?.numFmt === 'bullet' ? '•' : marker) + (lvl?.suff === 'nothing' ? '' : lvl?.suff === 'space' ? ' ' : '\t');
      }
    }
    return prefix + inlineText(p);
  };
  const blockLines = (container: PMNode): string[] => {
    const out: string[] = [];
    container.forEach((b) => {
      if (b.type.name === 'paragraph') out.push(para(b));
      else if (b.type.name === 'table') {
        b.forEach((row) => {
          const cells: string[] = [];
          row.forEach((cell) => cells.push(blockLines(cell).join(' ')));
          out.push(cells.join('\t'));
        });
      }
    });
    return out;
  };
  lines.push(...blockLines(doc));
  return lines.join(eol) + eol;
}

/**
 * Save as plain text. `encoding` is a Windows code page (msoEncoding); by default the
 * document's original encoding, else windows-1254/1252 when every character fits, else UTF-8.
 */
export function writeTxt(wd: WordDocument, encoding?: number | null, lineBreaks = true): Uint8Array {
  const text = plainText(wd, wd.doc, lineBreaks ? '\r\n' : '\n');
  let cp = encoding || (wd as any).textEncoding || 0;
  if (!cp) cp = encodable(text, 1254) ? 1254 : 65001;
  if (cp === 65001) return encodeText(text, 65001, true);
  if (cp === 1200 || cp === 1201) return encodeText(text, cp, true);
  return encodeText(text, cp);
}
