/**
 * WordDocument: everything that makes up a Word document besides the main text flow
 * (styles, numbering, page setup, headers/footers, notes, properties, variables,
 * bookmarks and the VBA project).
 */
import { Node as PMNode } from 'prosemirror-model';
import { Transform } from 'prosemirror-transform';
import { schema } from './schema';
import { StyleSheet } from './styles';
import { Numbering } from './numbering';

export interface SectionProps {
  pageWidth: number; pageHeight: number; // twips
  marginTop: number; marginBottom: number; marginLeft: number; marginRight: number;
  header: number; footer: number; gutter: number;
  orientation: 'portrait' | 'landscape';
  titlePg: boolean;
  cols: number;
  type?: string;
  pgNumStart?: number | null;
}

export const PAGE_SIZES: Record<string, [number, number]> = {
  Letter: [12240, 15840], Legal: [12240, 20160], A4: [11906, 16838], A5: [8391, 11906], A3: [16838, 23811],
  B5: [10318, 14570], Executive: [10440, 15120], Tabloid: [15840, 24480],
};

export function defaultSection(paper: 'A4' | 'Letter' = 'A4'): SectionProps {
  const [w, h] = PAGE_SIZES[paper];
  return { pageWidth: w, pageHeight: h, marginTop: 1417, marginBottom: 1417, marginLeft: 1417, marginRight: 1417, header: 708, footer: 708, gutter: 0, orientation: 'portrait', titlePg: false, cols: 1 };
}

export interface VbaModule {
  name: string;
  type: 'standard' | 'class' | 'document' | 'form';
  code: string;
  streamName?: string;
}
export interface VbaProjectData {
  name: string;
  modules: VbaModule[];
  /** Original vbaProject.bin (or Macros storage as a CFB) — written back unchanged if not dirty. */
  raw: Uint8Array | null;
  dirty: boolean;
  references?: string[];
  locked?: boolean;
}

export interface CoreProps {
  title?: string; subject?: string; creator?: string; keywords?: string; description?: string;
  lastModifiedBy?: string; revision?: string; created?: string; modified?: string; category?: string;
  company?: string; manager?: string; template?: string; application?: string;
}

export interface Bookmark { name: string; from: number; to: number }

export type HeaderKind = 'default' | 'first' | 'even';

export interface DocSettings {
  evenAndOddHeaders: boolean;
  defaultTabStop: number; // twips
  trackRevisions: boolean;
  compatMode?: number;
}

export class WordDocument {
  doc: PMNode;
  styles: StyleSheet;
  numbering: Numbering;
  section: SectionProps;
  headers: Partial<Record<HeaderKind, PMNode>> = {};
  footers: Partial<Record<HeaderKind, PMNode>> = {};
  footnotes = new Map<string, PMNode>();
  endnotes = new Map<string, PMNode>();
  props: CoreProps = {};
  customProps = new Map<string, string | number | boolean>();
  variables = new Map<string, string>();
  bookmarks: Bookmark[] = [];
  vba: VbaProjectData | null = null;
  settings: DocSettings = { evenAndOddHeaders: false, defaultTabStop: 708, trackRevisions: false };
  /** Path on disk (if saved/opened from disk). */
  filePath: string | null = null;
  /** Format the document was loaded from (docx, docm, doc, rtf, …). */
  sourceFormat = 'docx';
  isTemplate = false;
  attachedTemplate = 'Normal.dotm';
  /** Warnings collected while importing (unsupported features). */
  warnings: string[] = [];
  /** Parts of the original package we do not understand, kept for round trips (path → bytes). */
  passthrough = new Map<string, { data: Uint8Array; contentType?: string; relType?: string }>();
  /** Raw vbaData.xml from a docm, kept for round trips. */
  vbaDataXml: string | null = null;

  constructor(doc?: PMNode, styles?: StyleSheet, numbering?: Numbering, section?: SectionProps) {
    this.doc = doc || emptyDoc();
    this.styles = styles || StyleSheet.createDefault();
    this.numbering = numbering || new Numbering();
    this.section = section || defaultSection(defaultPaper());
  }

  static blank(): WordDocument {
    return new WordDocument();
  }

  /** Replace the main story with `content`, pulling transient bookmark markers out into `bookmarks`. */
  setContentWithMarkers(content: PMNode) {
    const { doc, bookmarks } = extractBookmarkMarkers(content);
    this.doc = doc;
    this.bookmarks = bookmarks;
  }

  get name(): string {
    if (!this.filePath) return '';
    return this.filePath.split(/[\\/]/).pop() || '';
  }

  hasMacros(): boolean {
    return !!this.vba && this.vba.modules.some((m) => /\S/.test(stripAttributes(m.code)));
  }
}

export function stripAttributes(code: string): string {
  return code.split(/\r?\n/).filter((l) => !/^\s*Attribute\s+VB_/i.test(l)).join('\n');
}

function defaultPaper(): 'A4' | 'Letter' {
  try {
    const lang = (typeof navigator !== 'undefined' && navigator.language) || Intl.DateTimeFormat().resolvedOptions().locale || 'en-US';
    return /^en-(US|CA)|es-(MX|US)/i.test(lang) ? 'Letter' : 'A4';
  } catch {
    return 'A4';
  }
}

export function emptyDoc(): PMNode {
  return schema.node('doc', null, [schema.node('paragraph')]);
}

/** Builds a simple document from lines of text (useful for tests and plain text import). */
export function docFromText(text: string): PMNode {
  const paras = text.split(/\r\n|\r|\n/).map((line) => {
    const parts: PMNode[] = [];
    const segs = line.split('\f');
    segs.forEach((seg, i) => {
      if (i > 0) parts.push(schema.node('page_break'));
      if (seg) parts.push(schema.text(seg));
    });
    return schema.node('paragraph', null, parts);
  });
  return schema.node('doc', null, paras.length ? paras : [schema.node('paragraph')]);
}

/** Remove transient `bookmark` marker nodes and return their positions. */
export function extractBookmarkMarkers(content: PMNode): { doc: PMNode; bookmarks: Bookmark[] } {
  const markers: { name: string; kind: string; pos: number }[] = [];
  content.descendants((node, pos) => {
    if (node.type.name === 'bookmark') markers.push({ name: node.attrs.name, kind: node.attrs.kind, pos });
    return true;
  });
  if (!markers.length) return { doc: content, bookmarks: [] };
  const tr = new Transform(content);
  for (let i = markers.length - 1; i >= 0; i--) tr.delete(markers[i].pos, markers[i].pos + 1);
  const starts = new Map<string, number>();
  const bookmarks: Bookmark[] = [];
  for (const m of markers) {
    const p = tr.mapping.map(m.pos, -1);
    if (m.kind === 'start') starts.set(m.name, p);
    else if (starts.has(m.name)) {
      bookmarks.push({ name: m.name, from: starts.get(m.name)!, to: p });
      starts.delete(m.name);
    }
  }
  for (const [name, from] of starts) bookmarks.push({ name, from, to: from });
  return { doc: tr.doc, bookmarks };
}

/** Insert transient bookmark marker nodes (for exporters). */
export function insertBookmarkMarkers(doc: PMNode, bookmarks: Bookmark[]): PMNode {
  if (!bookmarks.length) return doc;
  const items: { pos: number; kind: 'start' | 'end'; name: string; order: number }[] = [];
  bookmarks.forEach((b, i) => {
    items.push({ pos: b.from, kind: 'start', name: b.name, order: i });
    items.push({ pos: b.to, kind: 'end', name: b.name, order: i });
  });
  // Insert from the end so earlier positions stay valid. At equal positions insert
  // end markers first so that start markers precede them.
  items.sort((a, b) => b.pos - a.pos || (a.kind === b.kind ? 0 : a.kind === 'end' ? -1 : 1));
  const tr = new Transform(doc);
  for (const it of items) {
    const pos = clampToTextblock(tr.doc, it.pos);
    if (pos == null) continue;
    try {
      tr.insert(pos, schema.node('bookmark', { name: it.name, kind: it.kind }));
    } catch {
      /* position not valid for inline content */
    }
  }
  return tr.doc;
}

export function clampToTextblock(doc: PMNode, pos: number): number | null {
  pos = Math.max(0, Math.min(pos, doc.content.size));
  const $p = doc.resolve(pos);
  if ($p.parent.isTextblock) return pos;
  // search forward then backward for the nearest textblock position
  for (let d = 1; d < 50; d++) {
    for (const p of [pos + d, pos - d]) {
      if (p < 0 || p > doc.content.size) continue;
      if (doc.resolve(p).parent.isTextblock) return p;
    }
  }
  return null;
}
