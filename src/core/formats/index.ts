/**
 * Every document format in one place: format detection (by content, then extension),
 * loading (with passwords for encrypted files), saving by WdSaveFormat number, and the
 * file-dialog filter lists for the UI.
 */
import * as CFB from 'cfb';
import { unzipSync, strToU8 } from 'fflate';
import { WordDocument } from '../model/document';
import type { FormatIO } from '../om/app';
import { readDocxFiles } from './docx/reader';
import { writeDocx } from './docx/writer';
import type { ZipFiles } from './docx/ooxml';
import { readDoc, writeDoc, isOle } from './doc';
import { readRtf, writeRtf } from './rtf';
import { readTxt, writeTxt } from './txt';
import { readHtml, writeHtml, readMht, writeMht, decodeHtmlBytes } from './html';
import { readOdt, readFlatOdt, writeOdt, isFlatOdt } from './odt';
import { readFlatOpc, writeFlatOpc, readWord2003Xml, writeWord2003Xml, isFlatOpc, isWord2003Xml } from './wordml';
import { decryptOoxml, PasswordRequiredError } from './crypto';
import { isPdf, readPdf } from './pdf';
import { fromUtf8 } from '../util/bytes';

export { PasswordRequiredError };

export type FormatKind =
  | 'docx' | 'doc' | 'rtf' | 'txt' | 'html' | 'mht' | 'xml2003' | 'flatopc' | 'odt' | 'fodt' | 'pdf' | 'encrypted';

const ext = (path?: string | null) => (/\.([A-Za-z0-9]+)$/.exec(path || '')?.[1] || '').toLowerCase();

/** Leading text of a byte stream (BOM and UTF-16 aware), for sniffing. */
function headText(bytes: Uint8Array, n = 8192): string {
  const b = bytes.subarray(0, n);
  if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(b.subarray(2));
  if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b.subarray(2));
  if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return new TextDecoder('utf-8').decode(b.subarray(3));
  return new TextDecoder('latin1').decode(b);
}

/** Detect a document's format from its bytes (the extension only breaks ties, as in Word). */
export function detectFormat(bytes: Uint8Array, path?: string | null): FormatKind {
  if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && (bytes[2] === 3 || bytes[2] === 5 || bytes[2] === 7)) {
    // ZIP: OpenDocument starts with an uncompressed "mimetype" entry
    const head = new TextDecoder('latin1').decode(bytes.subarray(30, 120));
    if (head.startsWith('mimetype') && /application\/vnd\.oasis\.opendocument/.test(head)) return 'odt';
    try {
      const names = Object.keys(unzipSync(bytes, { filter: (f) => f.name === 'mimetype' || f.name === '[Content_Types].xml' }));
      if (names.includes('mimetype') && !names.includes('[Content_Types].xml')) return 'odt';
    } catch { /* fall through */ }
    return 'docx';
  }
  if (isOle(bytes)) {
    try {
      const cfb = CFB.read(bytes, { type: 'array' } as any);
      if (CFB.find(cfb, 'EncryptionInfo') && CFB.find(cfb, 'EncryptedPackage')) return 'encrypted';
    } catch { /* treat as .doc */ }
    return 'doc';
  }
  if (isPdf(bytes)) return 'pdf';
  const t = headText(bytes);
  const lead = t.replace(/^[\s\u0000]+/, '');
  if (/^\{\\rtf/.test(lead)) return 'rtf';
  if (/^MIME-Version:/im.test(t.slice(0, 2000)) && /multipart\/related/i.test(t)) return 'mht';
  if (/^<\?xml|^<[A-Za-z]/.test(lead)) {
    if (isFlatOpc(t)) return 'flatopc';
    if (isWord2003Xml(t)) return 'xml2003';
    if (isFlatOdt(t)) return 'fodt';
    if (/<html[\s>]|<!doctype html|<head[\s>]|<body[\s>]|xmlns:w="urn:schemas-microsoft-com:office:word"/i.test(t)) return 'html';
  }
  if (/^<!doctype html|^<html[\s>]/i.test(lead)) return 'html';
  const e = ext(path);
  if (e === 'htm' || e === 'html') return 'html';
  if (e === 'mht' || e === 'mhtml') return 'mht';
  return 'txt';
}

const STRICT_NS: [RegExp, string][] = [
  [/http:\/\/purl\.oclc\.org\/ooxml\/wordprocessingml\/main/g, 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'],
  [/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships/g, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'],
  [/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/([A-Za-z]+)/g, 'http://schemas.openxmlformats.org/officeDocument/2006/$1'],
  [/http:\/\/purl\.oclc\.org\/ooxml\/drawingml\/([A-Za-z]+)/g, 'http://schemas.openxmlformats.org/drawingml/2006/$1'],
];

/** Strict Open XML (ISO 29500 strict) → transitional namespaces, so one reader handles both. */
export function strictToTransitional(files: ZipFiles): ZipFiles {
  const probe = files['_rels/.rels'] ? fromUtf8(files['_rels/.rels']) : '';
  if (!/purl\.oclc\.org\/ooxml/.test(probe)) return files;
  const out: ZipFiles = {};
  for (const [name, data] of Object.entries(files)) {
    if (/\.(xml|rels)$/i.test(name)) {
      let s = fromUtf8(data);
      for (const [re, to] of STRICT_NS) s = s.replace(re, to);
      out[name] = strToU8(s);
    } else out[name] = data;
  }
  return out;
}

export interface LoadOptions {
  password?: string;
  /** Synchronous PDF conversion supplied by the host (pdf.js itself is asynchronous). */
  pdfSync?: (bytes: Uint8Array, password?: string) => WordDocument;
}

function loadKnown(kind: FormatKind, bytes: Uint8Array, path: string | null, opts: LoadOptions): WordDocument {
  switch (kind) {
    case 'docx': {
      const wd = readDocxFiles(strictToTransitional(unzipSync(bytes)));
      if (ext(path) === 'dotx' || ext(path) === 'dotm') wd.isTemplate = true;
      return wd;
    }
    case 'odt': return readOdt(bytes);
    case 'encrypted': {
      if (opts.password == null) throw new PasswordRequiredError(false);
      const cfb = CFB.read(bytes, { type: 'array' } as any);
      const info = CFB.find(cfb, 'EncryptionInfo')!.content as unknown as Uint8Array;
      const pkg = CFB.find(cfb, 'EncryptedPackage')!.content as unknown as Uint8Array;
      const plain = decryptOoxml(Uint8Array.from(info), Uint8Array.from(pkg), opts.password);
      return loadKnown(detectFormat(plain, path), plain, path, { ...opts, password: undefined });
    }
    case 'doc': return readDoc(bytes, { password: opts.password });
    case 'rtf': return readRtf(bytes);
    case 'mht': return readMht(bytes);
    case 'flatopc': return readFlatOpc(bytes);
    case 'xml2003': return readWord2003Xml(bytes);
    case 'fodt': return readFlatOdt(fromUtf8(bytes));
    case 'html': {
      const dir = path ? path.replace(/[^\\/]*$/, '') : '';
      return readHtml(decodeHtmlBytes(bytes), { baseUrl: dir });
    }
    case 'pdf':
      if (opts.pdfSync) return opts.pdfSync(bytes, opts.password);
      throw new Error('PDF files are converted asynchronously (use loadDocumentAsync)');
    default: return readTxt(bytes);
  }
}

/** Load any supported document synchronously (PDF needs `pdfSync` or loadDocumentAsync). */
export function loadDocument(bytes: Uint8Array, path: string | null = null, opts: LoadOptions = {}): WordDocument {
  const wd = loadKnown(detectFormat(bytes, path), bytes, path, opts);
  if (path) wd.filePath = path;
  return wd;
}

/** Load any supported document, PDF included. */
export async function loadDocumentAsync(bytes: Uint8Array, path: string | null = null, opts: LoadOptions = {}): Promise<WordDocument> {
  const kind = detectFormat(bytes, path);
  const wd = kind === 'pdf' ? await readPdf(bytes, { password: opts.password }) : loadKnown(kind, bytes, path, opts);
  if (path) wd.filePath = path;
  return wd;
}

// ---------------------------------------------------------------- saving

/** WdSaveFormat numbers this program writes (17/18 PDF/XPS go through the host's printer). */
export const WD_SAVE = {
  doc: 0, dot: 1, txt: 2, txtLineBreaks: 3, dosText: 4, dosTextLineBreaks: 5, rtf: 6, unicodeText: 7,
  html: 8, mht: 9, filteredHtml: 10, xml: 11, docx: 12, docm: 13, dotx: 14, dotm: 15, document: 16,
  pdf: 17, xps: 18, flatXml: 19, flatXmlMacro: 20, flatXmlTemplate: 21, flatXmlTemplateMacro: 22, odt: 23, strict: 24,
} as const;

/** Encode a document in a WdSaveFormat. */
export function saveDocument(wd: WordDocument, fmt: number, encoding: number | null = null): Uint8Array {
  switch (fmt) {
    case 0: case 1: return writeDoc(wd);
    case 2: case 3: return writeTxt(wd, encoding, true);
    case 4: case 5: return writeTxt(wd, encoding ?? 437, true);
    case 7: return writeTxt(wd, encoding ?? 1200, true);
    case 6: return writeRtf(wd);
    case 8: return writeHtml(wd);
    case 10: return writeHtml(wd, { filtered: true });
    case 9: return writeMht(wd);
    case 11: return writeWord2003Xml(wd);
    case 13: return writeDocx(wd, 'docm');
    case 14: return writeDocx(wd, 'dotx');
    case 15: return writeDocx(wd, 'dotm');
    case 19: return writeFlatOpc(wd, 'docx');
    case 20: return writeFlatOpc(wd, 'docm');
    case 21: return writeFlatOpc(wd, 'dotx');
    case 22: return writeFlatOpc(wd, 'dotm');
    case 23: return writeOdt(wd, { template: wd.sourceFormat === 'ott' && wd.isTemplate });
    case 17: case 18: throw new Error('PDF/XPS export is done by the application (printing)');
    default: return writeDocx(wd, 'docx'); // 12, 16, 24 and unknown values
  }
}

/** WdSaveFormat a document is saved in by File > Save. */
export function formatOfDocument(wd: WordDocument): number {
  switch (wd.sourceFormat) {
    case 'doc': return 0;
    case 'dot': return 1;
    case 'txt': return (wd as any).textEncoding === 1200 || (wd as any).textEncoding === 1201 ? 7 : 2;
    case 'rtf': return 6;
    case 'html': case 'htm': return 8;
    case 'mht': case 'mhtml': return 9;
    case 'xml': {
      if ((wd as any).xmlFlavor !== 'flat') return 11;
      const f = (wd as any).flatFlavor as string | undefined;
      const macro = f === 'docm' || f === 'dotm' || !!wd.vba;
      return wd.isTemplate ? (macro ? 22 : 21) : macro ? 20 : 19;
    }
    case 'docm': return 13;
    case 'dotx': return 14;
    case 'dotm': return 15;
    case 'odt': case 'ott': case 'fodt': return 23;
    default: return 12; // docx, pdf (saved as a Word document)
  }
}

export const DEFAULT_EXTENSION: Record<number, string> = {
  0: 'doc', 1: 'dot', 2: 'txt', 3: 'txt', 4: 'txt', 5: 'txt', 6: 'rtf', 7: 'txt', 8: 'htm', 9: 'mht', 10: 'htm', 11: 'xml',
  12: 'docx', 13: 'docm', 14: 'dotx', 15: 'dotm', 16: 'docx', 17: 'pdf', 18: 'xps', 19: 'xml', 20: 'xml', 21: 'xml', 22: 'xml', 23: 'odt', 24: 'docx',
};

/** Save-as choices shown in the UI (in Word's order). */
export const SAVE_FORMATS: { fmt: number; ext: string[]; tr: string; en: string }[] = [
  { fmt: 12, ext: ['docx'], tr: 'Word Belgesi', en: 'Word Document' },
  { fmt: 13, ext: ['docm'], tr: 'Word Makro İçerebilen Belge', en: 'Word Macro-Enabled Document' },
  { fmt: 0, ext: ['doc'], tr: 'Word 97-2003 Belgesi', en: 'Word 97-2003 Document' },
  { fmt: 14, ext: ['dotx'], tr: 'Word Şablonu', en: 'Word Template' },
  { fmt: 15, ext: ['dotm'], tr: 'Word Makro İçerebilen Şablon', en: 'Word Macro-Enabled Template' },
  { fmt: 1, ext: ['dot'], tr: 'Word 97-2003 Şablonu', en: 'Word 97-2003 Template' },
  { fmt: 17, ext: ['pdf'], tr: 'PDF', en: 'PDF' },
  { fmt: 9, ext: ['mht', 'mhtml'], tr: 'Tek Dosya Web Sayfası', en: 'Single File Web Page' },
  { fmt: 8, ext: ['htm', 'html'], tr: 'Web Sayfası', en: 'Web Page' },
  { fmt: 10, ext: ['htm', 'html'], tr: 'Web Sayfası, Filtre Uygulanmış', en: 'Web Page, Filtered' },
  { fmt: 6, ext: ['rtf'], tr: 'Zengin Metin Biçimi', en: 'Rich Text Format' },
  { fmt: 2, ext: ['txt'], tr: 'Düz Metin', en: 'Plain Text' },
  { fmt: 19, ext: ['xml'], tr: 'Word XML Belgesi', en: 'Word XML Document' },
  { fmt: 11, ext: ['xml'], tr: 'Word 2003 XML Belgesi', en: 'Word 2003 XML Document' },
  { fmt: 24, ext: ['docx'], tr: 'Katı Open XML Belgesi', en: 'Strict Open XML Document' },
  { fmt: 23, ext: ['odt'], tr: 'OpenDocument Metni', en: 'OpenDocument Text' },
];

/** Extensions the Open dialog accepts (everything Word opens). */
export const OPEN_EXTENSIONS = ['docx', 'docm', 'dotx', 'dotm', 'doc', 'dot', 'rtf', 'txt', 'htm', 'html', 'mht', 'mhtml', 'xml', 'odt', 'ott', 'fodt', 'pdf', 'wbk', 'asd'];

export function openFilters(lang: 'tr' | 'en' = 'tr'): { name: string; extensions: string[] }[] {
  const tr = lang === 'tr';
  return [
    { name: tr ? 'Tüm Word Belgeleri' : 'All Word Documents', extensions: OPEN_EXTENSIONS },
    { name: tr ? 'Word Belgeleri' : 'Word Documents', extensions: ['docx', 'docm', 'doc'] },
    { name: tr ? 'Word Şablonları' : 'Word Templates', extensions: ['dotx', 'dotm', 'dot'] },
    { name: 'Rich Text Format', extensions: ['rtf'] },
    { name: tr ? 'Web Sayfaları' : 'Web Pages', extensions: ['htm', 'html', 'mht', 'mhtml'] },
    { name: 'XML', extensions: ['xml'] },
    { name: 'OpenDocument', extensions: ['odt', 'ott', 'fodt'] },
    { name: 'PDF', extensions: ['pdf'] },
    { name: tr ? 'Metin Dosyaları' : 'Text Files', extensions: ['txt'] },
    { name: tr ? 'Tüm Dosyalar' : 'All Files', extensions: ['*'] },
  ];
}

/** The object model's FormatIO over every format. */
export function createFormatIO(opts: Omit<LoadOptions, 'password'> = {}): FormatIO {
  return {
    load: (bytes, path, lo) => loadDocument(bytes, path, { ...opts, ...(lo || {}) }),
    save: (wd, fmt, encoding) => saveDocument(wd, fmt, encoding ?? null),
    formatOf: formatOfDocument,
  };
}

export const allFormatsIO: FormatIO = createFormatIO();
