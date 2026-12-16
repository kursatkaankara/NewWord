/**
 * Single-file XML formats Word opens and saves:
 *  - Flat OPC ("Word XML Document", pkg:package) — a DOCX package serialized as one XML file;
 *  - Word 2003 XML (w:wordDocument, WordprocessingML 2003).
 */
import { unzipSync, unzlibSync, strToU8 } from 'fflate';
import { XMLSerializer as XSer } from '@xmldom/xmldom';
import * as CFB from 'cfb';
import { WordDocument } from '../model/document';
import { Numbering, NumLevel } from '../model/numbering';
import { schema } from '../model/schema';
import { XEl, attr, child, elements, localName, textOf, parseXml, descendants, esc } from '../util/xml';
import { fromUtf8, fromBase64, toBase64, sniffImageType, extToMime, dataUrl } from '../util/bytes';
import { readDocxFiles, BodyParser, parseStyles } from './docx/reader';
import { writeDocx } from './docx/writer';
import { ZipFiles, parseParaProps, parseRunProps, parseSectPr } from './docx/ooxml';
import { readVbaProject, findVbaRoot } from '../vba/ovba';

// ------------------------------------------------------------------ Flat OPC

export function isFlatOpc(text: string): boolean {
  return /<pkg:package\b|<package\b[^>]*schemas\.microsoft\.com\/office\/2006\/xmlPackage/.test(text.slice(0, 4000));
}
export function isWord2003Xml(text: string): boolean {
  return /<w:wordDocument\b|schemas\.microsoft\.com\/office\/word\/2003\/wordml/.test(text.slice(0, 8000));
}

export function flatOpcToFiles(text: string): ZipFiles {
  const doc = parseXml(text);
  const files: ZipFiles = {};
  const overrides: string[] = [];
  const ser = new XSer();
  for (const part of descendants(doc, 'part')) {
    const name = (attr(part, 'pkg:name') || '').replace(/^\//, '');
    if (!name) continue;
    const ct = attr(part, 'pkg:contentType') || '';
    const xmlData = child(part, 'xmlData');
    const bin = child(part, 'binaryData');
    if (xmlData) {
      const root = elements(xmlData)[0];
      if (!root) continue;
      files[name] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ser.serializeToString(root as any));
    } else if (bin) {
      files[name] = fromBase64(textOf(bin));
    }
    if (ct) overrides.push(`<Override PartName="/${esc(name)}" ContentType="${esc(ct)}"/>`);
  }
  if (!files['[Content_Types].xml']) {
    files['[Content_Types].xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${overrides.join('')}</Types>`);
  }
  return files;
}

export function readFlatOpc(bytes: Uint8Array | string): WordDocument {
  const text = typeof bytes === 'string' ? bytes : fromUtf8(bytes);
  const wd = readDocxFiles(flatOpcToFiles(text));
  (wd as any).flatFlavor = wd.sourceFormat; // docx / docm / dotx / dotm by the main part's content type
  wd.sourceFormat = 'xml';
  (wd as any).xmlFlavor = 'flat';
  return wd;
}

/** Content type of each part from [Content_Types].xml. */
function contentTypes(files: ZipFiles): (path: string) => string {
  const ct = files['[Content_Types].xml'] ? parseXml(fromUtf8(files['[Content_Types].xml'])) : null;
  const defaults = new Map<string, string>();
  const over = new Map<string, string>();
  if (ct) {
    for (const d of descendants(ct, 'Default')) defaults.set((attr(d, 'Extension') || '').toLowerCase(), attr(d, 'ContentType') || '');
    for (const o of descendants(ct, 'Override')) over.set((attr(o, 'PartName') || '').replace(/^\//, ''), attr(o, 'ContentType') || '');
  }
  return (p) => over.get(p) || defaults.get(p.split('.').pop()!.toLowerCase()) || 'application/octet-stream';
}

export function writeFlatOpc(wd: WordDocument, flavor: 'docx' | 'docm' | 'dotx' | 'dotm' = 'docx'): Uint8Array {
  const files = unzipSync(writeDocx(wd, flavor));
  const ctOf = contentTypes(files);
  const parts: string[] = [];
  const names = Object.keys(files).filter((n) => n !== '[Content_Types].xml');
  // Word writes relationships first
  names.sort((a, b) => (a.endsWith('.rels') ? 0 : 1) - (b.endsWith('.rels') ? 0 : 1) || (a === '_rels/.rels' ? -1 : b === '_rels/.rels' ? 1 : 0));
  for (const name of names) {
    const ct = ctOf(name);
    const data = files[name];
    if (/xml$/i.test(ct) || /\.(xml|rels)$/i.test(name)) {
      const xml = fromUtf8(data).replace(/^\uFEFF?<\?xml[^>]*\?>\s*/, '');
      const pad = name.endsWith('.rels') ? ' pkg:padding="256"' : '';
      parts.push(`<pkg:part pkg:name="/${esc(name)}" pkg:contentType="${esc(ct)}"${pad}><pkg:xmlData>${xml}</pkg:xmlData></pkg:part>`);
    } else {
      const b64 = toBase64(data).replace(/.{76}/g, '$&\n');
      parts.push(`<pkg:part pkg:name="/${esc(name)}" pkg:contentType="${esc(ct)}" pkg:compression="store"><pkg:binaryData>${b64}</pkg:binaryData></pkg:part>`);
    }
  }
  const out = `<?xml version="1.0" standalone="yes"?>\n<?mso-application progid="Word.Document"?>\n<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">${parts.join('')}</pkg:package>`;
  return strToU8(out);
}

// ------------------------------------------------------------------ Word 2003 XML reader

const NFC: Record<number, string> = {
  0: 'decimal', 1: 'upperRoman', 2: 'lowerRoman', 3: 'upperLetter', 4: 'lowerLetter', 5: 'ordinal', 6: 'cardinalText', 7: 'ordinalText',
  22: 'decimalZero', 23: 'bullet', 47: 'none', 255: 'none',
};
export const nfcToNumFmt = (n: number) => NFC[n] || 'decimal';
export const numFmtToNfc = (f: string) => { for (const [k, v] of Object.entries(NFC)) if (v === f) return +k; return 0; };

function parseLists2003(lists: XEl | null): Numbering {
  const n = new Numbering();
  if (!lists) return n;
  for (const def of elements(lists, 'listDef')) {
    const id = attr(def, 'w:listDefId') || '0';
    const plt = attr(child(def, 'plt'), 'w:val') || '';
    const levels: NumLevel[] = elements(def, 'lvl').map((lvl) => {
      const pPr = parseParaProps(child(lvl, 'pPr'));
      const nfc = parseInt(attr(child(lvl, 'nfc'), 'w:val') || '0', 10);
      return {
        ilvl: parseInt(attr(lvl, 'w:ilvl') || '0', 10),
        start: parseInt(attr(child(lvl, 'start'), 'w:val') || '1', 10),
        numFmt: nfcToNumFmt(nfc),
        lvlText: attr(child(lvl, 'lvlText'), 'w:val') ?? '',
        jc: attr(child(lvl, 'lvlJc'), 'w:val') || 'left',
        indLeft: pPr.indLeft ?? undefined,
        hanging: pPr.indFirst != null && pPr.indFirst < 0 ? -pPr.indFirst : undefined,
        suff: (attr(child(lvl, 'suff'), 'w:val') as any) || 'tab',
        rPr: parseRunProps(child(lvl, 'rPr')),
      };
    });
    n.abstracts.set(id, { id, levels, multiLevelType: plt ? plt.charAt(0).toLowerCase() + plt.slice(1) : undefined });
  }
  for (const list of elements(lists, 'list')) {
    const id = attr(list, 'w:ilfo') || '0';
    const startOverrides: Record<number, number> = {};
    for (const o of elements(list, 'lvlOverride')) {
      const so = child(o, 'startOverride');
      if (so) startOverrides[parseInt(attr(o, 'w:ilvl') || '0', 10)] = parseInt(attr(so, 'w:val') || '1', 10);
    }
    n.nums.set(id, { id, abstractId: attr(child(list, 'ilst'), 'w:val') || '0', startOverrides });
  }
  return n;
}

/** The compressed OLE container inside an ActiveMime (editdata.mso) blob. */
export function extractActiveMime(data: Uint8Array): Uint8Array | null {
  if (fromUtf8(data.subarray(0, 10)) !== 'ActiveMime') return null;
  const offsets: number[] = [];
  if (data.length > 0x20) offsets.push((data[0x1e] | (data[0x1f] << 8)) + 46);
  offsets.push(0x32, 0x22a);
  for (const o of offsets) {
    if (o >= data.length) continue;
    try { return unzlibSync(data.subarray(o)); } catch { /* try next */ }
  }
  for (let i = 0; i < data.length - 2; i++) {
    if (data[i] !== 0x78) continue;
    try { return unzlibSync(data.subarray(i)); } catch { /* keep looking */ }
  }
  return null;
}

function vbaFromOle(ole: Uint8Array, wd: WordDocument) {
  try {
    const cfb = CFB.read(ole, { type: 'array' } as any);
    const root = findVbaRoot(cfb);
    if (root === null) return;
    wd.vba = readVbaProject(ole);
    if (root !== '') { wd.vba.raw = null; wd.vba.dirty = true; }
  } catch (e: any) {
    wd.warnings.push('VBA projesi okunamadı: ' + e.message);
  }
}

export function readWord2003Xml(bytes: Uint8Array | string): WordDocument {
  const text = typeof bytes === 'string' ? bytes : fromUtf8(bytes);
  const xml = parseXml(text);
  const root = xml.documentElement;
  const wd = new WordDocument();
  wd.sourceFormat = 'xml';
  (wd as any).xmlFlavor = '2003';
  const theme = { major: 'Times New Roman', minor: 'Times New Roman', colors: {} };
  const fonts = child(root, 'fonts');
  const df = child(fonts, 'defaultFonts');
  const defFont = attr(df, 'w:ascii') || 'Times New Roman';
  theme.major = theme.minor = defFont;

  const stylesEl = child(root, 'styles');
  if (stylesEl) {
    wd.styles = parseStyles({ documentElement: stylesEl } as any, theme);
    wd.styles.docDefaults.rPr = { font: defFont, size: 12, ...wd.styles.docDefaults.rPr };
    if (wd.styles.docDefaults.rPr.size === 10 && !child(stylesEl, 'docDefaults')) wd.styles.docDefaults.rPr.size = 12;
    // default paragraph style: w:default="on"
    for (const st of elements(stylesEl, 'style')) {
      if (attr(st, 'w:type') === 'paragraph' && attr(st, 'w:default') === 'on') {
        const s = wd.styles.get(attr(st, 'w:styleId'));
        if (s && s.name.toLowerCase() !== 'normal' && !wd.styles.find('Normal')) s.name = 'Normal';
      }
    }
    if (!wd.styles.find('Normal')) wd.styles.add({ id: 'Normal', name: 'Normal', type: 'paragraph', pPr: {}, rPr: {}, builtIn: true });
  }
  wd.numbering = parseLists2003(child(root, 'lists'));

  // document properties
  const dp = child(root, 'DocumentProperties');
  if (dp) {
    const g = (n: string) => { const e = child(dp, n); return e ? textOf(e) : undefined; };
    wd.props = {
      title: g('Title'), subject: g('Subject'), creator: g('Author'), keywords: g('Keywords'), description: g('Description'),
      lastModifiedBy: g('LastAuthor'), revision: g('Revision'), created: g('Created'), modified: g('LastSaved'), category: g('Category'),
      company: g('Company'), manager: g('Manager'), template: g('Template'),
    };
  }
  const cdp = child(root, 'CustomDocumentProperties');
  if (cdp) {
    for (const p of elements(cdp)) {
      const name = localName(p).replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
      const t = attr(p, 'dt:dt') || 'string';
      const v = textOf(p);
      wd.customProps.set(name, t === 'boolean' ? v === '1' || v === 'true' : /^(float|number|i4|int|r8)$/.test(t) ? Number(v) : v);
    }
  }
  const docPr = child(root, 'docPr');
  if (docPr) {
    for (const v of descendants(docPr, 'docVar')) wd.variables.set(attr(v, 'w:name') || '', attr(v, 'w:val') || '');
    const dts = attr(child(docPr, 'defaultTabStop'), 'w:val');
    if (dts) wd.settings.defaultTabStop = parseInt(dts, 10);
    wd.settings.evenAndOddHeaders = !!child(docPr, 'evenAndOddHeaders');
    wd.settings.trackRevisions = !!child(docPr, 'trackRevisions');
    const at = attr(child(docPr, 'attachedTemplate'), 'w:val');
    if (at) wd.attachedTemplate = at;
    if (attr(child(docPr, 'view'), 'w:val') === 'web') { /* web layout */ }
  }
  wd.isTemplate = attr(root, 'w:macrosPresent') === 'yes' && /dot/i.test(attr(child(docPr, 'documentKind'), 'w:val') || '') ? true : false;

  // images (w:binData) referenced by v:imagedata src
  const body = child(root, 'body');
  const parser = new BodyParser({}, '', new Map(), theme, wd);
  parser.wd2003Images = new Map();
  for (const b of descendants(body, 'binData')) {
    const name = attr(b, 'w:name') || '';
    const data = fromBase64(textOf(b));
    const ext = name.split('.').pop()!.toLowerCase();
    const mime = sniffImageType(data) || extToMime[ext] || 'application/octet-stream';
    parser.wd2003Images.set(name, { src: dataUrl(data, mime), mime });
  }
  const blocks = body ? parser.blocks(body) : [];
  const allSect = descendants(body, 'sectPr');
  const finalSect = allSect.filter((s) => localName(s.parentNode as XEl) !== 'pPr').pop() || allSect[allSect.length - 1] || null;
  const sec = parseSectPr(finalSect) as any;
  delete sec.headerRefs; delete sec.footerRefs;
  wd.section = sec;
  wd.setContentWithMarkers(schema.node('doc', null, blocks.length ? blocks : [schema.node('paragraph')]));

  // headers / footers live inside sectPr: w:hdr / w:ftr with w:type odd|even|first
  const kindOf = (t: string | null) => (t === 'even' ? 'even' : t === 'first' ? 'first' : 'default') as 'default' | 'even' | 'first';
  for (const s of [finalSect, ...allSect]) {
    if (!s) continue;
    for (const [tag, target] of [['hdr', wd.headers], ['ftr', wd.footers]] as const) {
      for (const h of elements(s, tag)) {
        const k = kindOf(attr(h, 'w:type'));
        if (target[k]) continue;
        const p = new BodyParser({}, '', new Map(), theme, wd);
        p.wd2003Images = parser.wd2003Images;
        const bl = p.blocks(h);
        const tmp = new WordDocument();
        tmp.setContentWithMarkers(schema.node('doc', null, bl.length ? bl : [schema.node('paragraph')]));
        target[k] = tmp.doc;
      }
    }
  }

  // macros: w:docSuppData/w:binData[@w:name='editdata.mso']
  const supp = child(root, 'docSuppData');
  for (const b of elements(supp, 'binData')) {
    if (!/editdata\.mso$/i.test(attr(b, 'w:name') || '')) continue;
    const ole = extractActiveMime(fromBase64(textOf(b)));
    if (ole) vbaFromOle(ole, wd);
  }
  return wd;
}

// ------------------------------------------------------------------ Word 2003 XML writer

/** Word 2003 XML writer: converts our own WordprocessingML 2006 output to the 2003 vocabulary. */
export function writeWord2003Xml(wd: WordDocument): Uint8Array {
  const files = unzipSync(writeDocx(wd, 'docx'));
  const get = (p: string) => (files[p] ? fromUtf8(files[p]) : '');
  const docXml = parseXml(get('word/document.xml'));
  const rels = parseXml(get('word/_rels/document.xml.rels') || '<Relationships/>');
  const relMap = new Map<string, string>();
  for (const r of descendants(rels, 'Relationship')) relMap.set(attr(r, 'Id') || '', attr(r, 'Target') || '');
  const out: string[] = [];
  let binCount = 1;

  const imageXml = (rid: string, wPt: number, hPt: number) => {
    const target = relMap.get(rid);
    const data = target ? files['word/' + target.replace(/^\//, '')] : undefined;
    if (!data) return '';
    const ext = (target!.split('.').pop() || 'png').toLowerCase();
    const name = `wordml://${String(binCount++).padStart(8, '0')}.${ext}`;
    return `<w:pict><w:binData w:name="${name}">${toBase64(data)}</w:binData><v:shape id="_x0000_i10${binCount}" type="#_x0000_t75" style="width:${wPt}pt;height:${hPt}pt"><v:imagedata src="${name}" o:title=""/></v:shape></w:pict>`;
  };

  // Element-by-element conversion of the 2006 markup.
  const conv = (el: XEl): string => {
    const ln = localName(el);
    const prefix = (el as any).prefix || 'w';
    if (prefix !== 'w') {
      if (ln === 'AlternateContent') { const f = child(el, 'Fallback') || child(el, 'Choice'); return f ? elements(f).map(conv).join('') : ''; }
      return '';
    }
    switch (ln) {
      case 'drawing': {
        const ext = descendants(el, 'extent')[0];
        const blip = descendants(el, 'blip')[0];
        if (!blip) return '';
        const w = parseInt(attr(ext, 'cx') || '0', 10) / 12700, h = parseInt(attr(ext, 'cy') || '0', 10) / 12700;
        return imageXml(attr(blip, 'r:embed') || '', Math.round(w * 10) / 10, Math.round(h * 10) / 10);
      }
      case 'hyperlink': {
        const rid = attr(el, 'r:id');
        const anchor = attr(el, 'w:anchor');
        const dest = rid ? relMap.get(rid) : null;
        return `<w:hlink${dest ? ` w:dest="${esc(dest)}"` : ''}${anchor ? ` w:bookmark="${esc(anchor)}"` : ''}>${elements(el).map(conv).join('')}</w:hlink>`;
      }
      case 'bookmarkStart':
        return `<aml:annotation aml:id="${esc(attr(el, 'w:id') || '0')}" w:type="Word.Bookmark.Start" w:name="${esc(attr(el, 'w:name') || '')}"/>`;
      case 'bookmarkEnd':
        return `<aml:annotation aml:id="${esc(attr(el, 'w:id') || '0')}" w:type="Word.Bookmark.End"/>`;
      case 'numPr': {
        const ilvl = attr(child(el, 'ilvl'), 'w:val') || '0';
        const numId = attr(child(el, 'numId'), 'w:val') || '0';
        return `<w:listPr><w:ilvl w:val="${esc(ilvl)}"/><w:ilfo w:val="${esc(numId)}"/></w:listPr>`;
      }
      case 'footnoteReference': case 'endnoteReference': {
        const isFoot = ln === 'footnoteReference';
        const note = (isFoot ? wd.footnotes : wd.endnotes).get(attr(el, 'w:id') || '');
        const notesXml = parseXml(get(isFoot ? 'word/footnotes.xml' : 'word/endnotes.xml') || '<x/>');
        const tag = isFoot ? 'footnote' : 'endnote';
        const n = elements(notesXml.documentElement, tag).find((f) => attr(f, 'w:id') === attr(el, 'w:id'));
        if (!note && !n) return '';
        return `<w:${tag}>${n ? elements(n).map(conv).join('') : ''}</w:${tag}>`;
      }
      case 'headerReference': case 'footerReference': {
        const target = relMap.get(attr(el, 'r:id') || '');
        if (!target) return '';
        const x = parseXml(get('word/' + target));
        const type = attr(el, 'w:type') === 'even' ? 'even' : attr(el, 'w:type') === 'first' ? 'first' : 'odd';
        const tag = ln === 'headerReference' ? 'hdr' : 'ftr';
        return `<w:${tag} w:type="${type}">${elements(x.documentElement).map(conv).join('')}</w:${tag}>`;
      }
      // 2006-only elements without a 2003 equivalent
      case 'tblLook': case 'lang': case 'rtlGutter': case 'contextualSpacing': case 'qFormat': case 'uiPriority': case 'unhideWhenUsed':
      case 'rsid': case 'link': case 'locked': case 'docDefaults': case 'latentStyles': case 'cnfStyle': case 'proofErr': case 'lastRenderedPageBreak':
        return '';
    }
    const name2003: Record<string, string> = { szCs: 'sz-cs', bCs: 'b-cs', iCs: 'i-cs' };
    const tag = name2003[ln] || ln;
    const attrs: string[] = [];
    for (let i = 0; i < el.attributes.length; i++) {
      const a = el.attributes[i] as any;
      if (!/^w:/.test(a.name)) continue;
      let v = a.value;
      if (ln === 'rFonts' && /Theme$/.test(a.name)) continue;
      if (a.name === 'w:val' && (v === 'true' || v === '1') && /^(b|i|u?strike|caps|smallCaps|vanish|keepNext|keepLines|pageBreakBefore)$/.test(ln)) v = 'on';
      if (a.name === 'w:val' && (v === 'false' || v === '0') && /^(b|i|u?strike|caps|smallCaps|vanish|keepNext|keepLines|pageBreakBefore)$/.test(ln)) v = 'off';
      attrs.push(`${a.name.replace(/^w:hAnsi$/, 'w:h-ansi')}="${esc(v)}"`);
    }
    const kids = elements(el).map(conv).join('');
    let inner = kids;
    if (!kids) {
      let t = '';
      for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 3 || c.nodeType === 4) t += c.nodeValue;
      inner = esc(t);
    }
    return inner ? `<w:${tag}${attrs.length ? ' ' + attrs.join(' ') : ''}>${inner}</w:${tag}>` : `<w:${tag}${attrs.length ? ' ' + attrs.join(' ') : ''}/>`;
  };

  const styleXml = parseXml(get('word/styles.xml') || '<w:styles/>');
  const stylesOut = elements(styleXml.documentElement, 'style').map(conv).join('');

  // lists
  const lists: string[] = [];
  for (const abs of wd.numbering.abstracts.values()) {
    const lv = abs.levels.map((l) => {
      const ind = l.indLeft != null ? `<w:pPr><w:ind w:left="${l.indLeft}"${l.hanging ? ` w:hanging="${l.hanging}"` : ''}/></w:pPr>` : '';
      const rpr = l.rPr?.font ? `<w:rPr><w:rFonts w:ascii="${esc(l.rPr.font)}" w:h-ansi="${esc(l.rPr.font)}" w:hint="default"/></w:rPr>` : '';
      return `<w:lvl w:ilvl="${l.ilvl}"><w:start w:val="${l.start}"/><w:nfc w:val="${numFmtToNfc(l.numFmt)}"/><w:lvlText w:val="${esc(l.lvlText)}"/><w:lvlJc w:val="${esc(l.jc || 'left')}"/>${ind}${rpr}</w:lvl>`;
    }).join('');
    const plt = abs.multiLevelType ? abs.multiLevelType.charAt(0).toUpperCase() + abs.multiLevelType.slice(1) : 'HybridMultilevel';
    lists.push(`<w:listDef w:listDefId="${esc(abs.id)}"><w:plt w:val="${plt}"/>${lv}</w:listDef>`);
  }
  for (const num of wd.numbering.nums.values()) {
    const ov = Object.entries(num.startOverrides).map(([l, v]) => `<w:lvlOverride w:ilvl="${l}"><w:startOverride w:val="${v}"/></w:lvlOverride>`).join('');
    lists.push(`<w:list w:ilfo="${esc(num.id)}"><w:ilst w:val="${esc(num.abstractId)}"/>${ov}</w:list>`);
  }

  const p = wd.props;
  const prop = (tag: string, v?: string) => (v ? `<o:${tag}>${esc(v)}</o:${tag}>` : '');
  const docProps = `<o:DocumentProperties>${prop('Title', p.title)}${prop('Subject', p.subject)}${prop('Author', p.creator)}${prop('Keywords', p.keywords)}${prop('Description', p.description)}${prop('LastAuthor', p.lastModifiedBy)}${prop('Revision', p.revision)}${prop('Created', p.created)}${prop('LastSaved', p.modified)}${prop('Category', p.category)}${prop('Manager', p.manager)}${prop('Company', p.company)}<o:Version>16</o:Version></o:DocumentProperties>`;
  const custom = [...wd.customProps].map(([k, v]) => {
    const tag = k.replace(/[^A-Za-z0-9_.-]/g, (c) => `_x${c.charCodeAt(0).toString(16).padStart(4, '0')}_`).replace(/^([^A-Za-z_])/, '_$1');
    const t = typeof v === 'boolean' ? 'boolean' : typeof v === 'number' ? (Number.isInteger(v) ? 'float' : 'float') : 'string';
    return `<o:${tag} dt:dt="${t}">${esc(typeof v === 'boolean' ? (v ? '1' : '0') : String(v))}</o:${tag}>`;
  }).join('');
  const vars = [...wd.variables].map(([k, v]) => `<w:docVar w:name="${esc(k)}" w:val="${esc(v)}"/>`).join('');

  const body = child(docXml.documentElement, 'body');
  const bodyKids = elements(body);
  const finalSect = bodyKids.find((e) => localName(e) === 'sectPr');
  const bodyXml = bodyKids.filter((e) => e !== finalSect).map(conv).join('') + (finalSect ? conv(finalSect) : '');

  out.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<?mso-application progid="Word.Document"?>\n');
  out.push('<w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:sl="http://schemas.microsoft.com/schemaLibrary/2003/core" xmlns:aml="http://schemas.microsoft.com/aml/2001/core" xmlns:wx="http://schemas.microsoft.com/office/word/2003/auxHint" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:dt="uuid:C2F41010-65B3-11d1-A29F-00AA00C14882" w:macrosPresent="no" w:embeddedObjPresent="no" w:ocxPresent="no" xml:space="preserve">');
  out.push(docProps);
  if (custom) out.push(`<o:CustomDocumentProperties>${custom}</o:CustomDocumentProperties>`);
  const dd = wd.styles.docDefaults.rPr;
  out.push(`<w:fonts><w:defaultFonts w:ascii="${esc(dd.font || 'Times New Roman')}" w:fareast="${esc(dd.font || 'Times New Roman')}" w:h-ansi="${esc(dd.font || 'Times New Roman')}" w:cs="${esc(dd.font || 'Times New Roman')}"/></w:fonts>`);
  if (lists.length) out.push(`<w:lists>${lists.join('')}</w:lists>`);
  out.push(`<w:styles><w:versionOfBuiltInStylenames w:val="7"/>${stylesOut}</w:styles>`);
  out.push(`<w:docPr><w:view w:val="print"/><w:defaultTabStop w:val="${wd.settings.defaultTabStop}"/>${wd.settings.evenAndOddHeaders ? '<w:evenAndOddHeaders/>' : ''}${wd.settings.trackRevisions ? '<w:trackRevisions/>' : ''}${vars ? `<w:docVars>${vars}</w:docVars>` : ''}</w:docPr>`);
  out.push(`<w:body><wx:sect>${bodyXml}</wx:sect></w:body></w:wordDocument>`);
  return strToU8(out.join(''));
}

export function readWordXml(bytes: Uint8Array): WordDocument {
  const text = fromUtf8(bytes);
  if (isFlatOpc(text)) return readFlatOpc(text);
  if (isWord2003Xml(text)) return readWord2003Xml(text);
  throw new Error('Tanınmayan XML belgesi');
}

