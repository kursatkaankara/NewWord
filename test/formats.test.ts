import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'fs';
import { readDocx } from '../src/core/formats/docx/reader';
import { readTxt, writeTxt, plainText } from '../src/core/formats/txt';
import { readWordXml, writeFlatOpc, writeWord2003Xml, readFlatOpc } from '../src/core/formats/wordml';
import { decodeTextFile, encodeText } from '../src/core/formats/builder';
import { readRtf, writeRtf } from '../src/core/formats/rtf';
import { readHtml, writeHtml, readMht, writeMht, parseHtml } from '../src/core/formats/html';
import { DocBuilder, schema } from '../src/core/formats/builder';
import { readOdt, writeOdt } from '../src/core/formats/odt';
import { unzipSync, zipSync } from 'fflate';
import { detectFormat, loadDocument, loadDocumentAsync, saveDocument, formatOfDocument, allFormatsIO, DEFAULT_EXTENSION } from '../src/core/formats/index';
import { readPdf } from '../src/core/formats/pdf';
import { WordApp } from '../src/core/om/app';
import { ListCounter } from '../src/core/model/numbering';
import { readDoc, writeDoc } from '../src/core/formats/doc';
import { decryptOoxml, PasswordRequiredError } from '../src/core/formats/crypto';
import { writeDocx } from '../src/core/formats/docx/writer';
import * as CFB from 'cfb';
import { WordDocument } from '../src/core/model/document';
import { dump } from './helpers/dump';

const FX = __dirname + '/fixtures/';
const OUT = __dirname + '/output/';
mkdirSync(OUT, { recursive: true });

/** Checks shared by every importer of the sample document. */
function checkSample(wd: WordDocument, opts: { lists?: boolean; bookmarks?: boolean; headers?: boolean; bold?: boolean } = {}) {
  const t = wd.doc.textContent;
  expect(t).toContain('Başlık Bir');
  expect(t).toContain('ğüşıöçĞÜŞİÖÇ');
  expect(t).toContain('İkinci sayfa metni.');
  let tables = 0;
  wd.doc.forEach((n) => { if (n.type.name === 'table') tables++; });
  expect(tables).toBe(1);
  const lines = dump(wd);
  expect(lines.filter((l) => l.includes('H2')).length).toBeGreaterThanOrEqual(3);
  if (opts.bold !== false) {
    let bold = '';
    wd.doc.descendants((n) => {
      if (!n.isText) return;
      const cs = n.marks.find((m) => m.type.name === 'cstyle');
      const byStyle = cs && wd.styles.chain(cs.attrs.val).some((s) => s.rPr.bold);
      if (n.marks.some((m) => m.type.name === 'bold' && m.attrs.val) || byStyle) bold += n.text;
    });
    expect(bold).toContain('kalın');
  }
  if (opts.lists !== false) {
    const listParas = lines.filter((l) => /#\d+\.\d/.test(l) || false);
    let n = 0;
    wd.doc.forEach((p) => { const pp = wd.styles.resolvePara(p.attrs.styleId); if ((p.attrs.numId && p.attrs.numId !== '0') || (pp.numId && pp.numId !== '0')) n++; });
    expect(Math.max(n, listParas.length)).toBe(5);
  }
  if (opts.bookmarks !== false) {
    const bm = wd.bookmarks.find((b) => b.name === 'AdSoyad');
    expect(bm).toBeTruthy();
    expect(wd.doc.textBetween(bm!.from, bm!.to)).toBe('[isim]');
  }
  if (opts.headers !== false) {
    expect(wd.headers.default?.textContent).toBe('Üst bilgi metni');
    expect(wd.footers.default?.textContent).toBe('Alt bilgi metni');
  }
  expect(wd.props.title).toBe('Test Belgesi');
}

describe('text encodings', () => {
  it('detects BOMs, UTF-16 without BOM, UTF-8 and Turkish code page', () => {
    expect(decodeTextFile(new Uint8Array([0xef, 0xbb, 0xbf, 0x41])).text).toBe('A');
    expect(decodeTextFile(encodeText('Çay', 1200, true)).text).toBe('Çay');
    expect(decodeTextFile(encodeText('Hello world, ğüş', 1200, false))).toEqual({ text: 'Hello world, ğüş', cp: 1200 });
    expect(decodeTextFile(new TextEncoder().encode('İstanbul'))).toEqual({ text: 'İstanbul', cp: 65001 });
    const tr = encodeText('Işık ğüşİ şöyle', 1254);
    expect(decodeTextFile(tr)).toEqual({ text: 'Işık ğüşİ şöyle', cp: 1254 });
    expect(decodeTextFile(encodeText('café', 1252), 1252).text).toBe('café');
  });
});

describe('plain text', () => {
  it('reads lines and page breaks', () => {
    const wd = readTxt(new TextEncoder().encode('Bir\r\nİki\fÜç\nDört'));
    expect(dump(wd)).toEqual(['Bir', 'İki<PB>Üç', 'Dört']);
  });
  it('writes list numbers, tables and keeps the encoding', () => {
    const wd = readDocx(readFileSync(FX + 'sample.docx'));
    const text = plainText(wd);
    expect(text).toContain('•\tBirinci madde');
    expect(text).toContain('1.\tBir\r\n2.\tİki');
    expect(text).toContain('H11\tH12\tH13');
    const bytes = writeTxt(wd);
    writeFileSync(OUT + 'sample.txt', bytes);
    expect(decodeTextFile(bytes).cp).toBe(1254);
    const utf8 = writeTxt(wd, 65001);
    expect([...utf8.subarray(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    const round = readTxt(utf8);
    expect(round.doc.textContent).toContain('ğüşıöçĞÜŞİÖÇ');
  });
});

describe('Word XML', () => {
  it('reads Word 2003 XML (WordprocessingML 2003)', () => {
    const wd = readWordXml(readFileSync(FX + 'sample2003.xml'));
    checkSample(wd);
    expect(wd.sourceFormat).toBe('xml');
  });
  it('round-trips Flat OPC', () => {
    const wd = readDocx(readFileSync(FX + 'sample.docx'));
    const bytes = writeFlatOpc(wd);
    writeFileSync(OUT + 'sample-flat.xml', bytes);
    const back = readFlatOpc(bytes);
    checkSample(back);
    expect(back.variables.get('Musteri')).toBe('ACME');
  });
  it('writes Word 2003 XML that reads back', () => {
    const wd = readDocx(readFileSync(FX + 'sample.docx'));
    const bytes = writeWord2003Xml(wd);
    writeFileSync(OUT + 'sample-2003.xml', bytes);
    const back = readWordXml(bytes);
    checkSample(back);
    expect(back.variables.get('Musteri')).toBe('ACME');
  });
  it('keeps macros through Flat OPC (docm)', () => {
    const wd = readDocx(readFileSync(FX + 'poi/SimpleMacro.docm'));
    const back = readFlatOpc(writeFlatOpc(wd, 'docm'));
    expect(back.vba?.modules.map((m) => m.name)).toEqual(wd.vba?.modules.map((m) => m.name));
  });
});

describe('RTF', () => {
  it('reads RTF written by LibreOffice', () => {
    const wd = readRtf(readFileSync(FX + 'sample.rtf'));
    checkSample(wd);
    expect(wd.variables.get('Musteri')).toBe('ACME');
    let red = '';
    wd.doc.descendants((n) => { if (n.isText && n.marks.some((m) => m.type.name === 'color' && m.attrs.val === 'FF0000')) red += n.text; });
    expect(red).toBe('kırmızı');
    expect(dump(wd)).toContain('[@Normal ^center] Ortalanmış paragraf');
    expect(wd.styles.get('Heading1')?.rPr.bold).toBe(true);
  });
  it('round-trips DOCX content through RTF', () => {
    const wd = readDocx(readFileSync(FX + 'sample.docx'));
    const bytes = writeRtf(wd);
    writeFileSync(OUT + 'sample-out.rtf', bytes);
    const back = readRtf(bytes);
    checkSample(back);
    expect(back.variables.get('Musteri')).toBe('ACME');
    const strip = (l: string[]) => l.map((x) => x.replace(/\[[^\]]*\] /, ''));
    expect(strip(dump(back))).toEqual(strip(dump(wd)));
    expect(dump(back)[4]).toMatch(/^\[@ListBullet #\d+\.0\] Birinci madde$/);
  });
  it('handles merged cells, nested tables, fields, notes and pictures', () => {
    const rtf = String.raw`{\rtf1\ansi\ansicpg1254\deff0{\fonttbl{\f0\froman\fcharset162 Times New Roman;}{\f1\fnil\fcharset2 Symbol;}}
{\colortbl;\red255\green0\blue0;}
\pard Sat\'fdr {\field{\*\fldinst { HYPERLINK "https://example.com" }}{\fldrslt {\ul\cf1 link}}} ve {\field{\*\fldinst DOCVARIABLE x}{\fldrslt de\'f0er}} son.\par
\trowd\clvmgf\cellx2000\cellx4000\pard\intbl A\cell B\cell\row
\trowd\clvmrg\cellx2000\cellx4000\pard\intbl\cell C\par
\pard\intbl\itap2 N1\nestcell N2\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables\par}
\pard\intbl\itap1 after\cell\row
\pard Not{\super\chftn}{\footnote\pard\plain{\super\chftn} Dipnot metni.}\par
{\pict\pngblip\picwgoal200\pichgoal100 89504e470d0a1a0a0000000d4948445200000001000000010806000000}\par
\pard\ls1 {\listtext \'b7\tab}madde\par}`;
    const wd = readRtf(new TextEncoder().encode(rtf));
    const lines = dump(wd);
    expect(lines[0]).toBe('[@Normal] Satır {L:link} ve <F:DOCVARIABLE=değer> son.');
    const t = wd.doc.child(1);
    expect(t.type.name).toBe('table');
    expect(t.child(0).child(0).attrs.rowspan).toBe(2);
    expect(t.child(1).childCount).toBe(1);
    let nested = 0;
    t.descendants((n) => { if (n.type.name === 'table') nested++; });
    expect(nested).toBe(1);
    expect(lines.some((l) => l.includes('<FN1>'))).toBe(true);
    expect(wd.footnotes.get('1')?.textContent).toBe(' Dipnot metni.');
    expect(lines.some((l) => l.includes('<IMG>'))).toBe(true);
    expect(lines[lines.length - 1]).toContain('madde');
    const back = readRtf(writeRtf(wd));
    expect(dump(back).slice(0, 1)).toEqual(lines.slice(0, 1));
    expect(back.doc.child(1).child(0).child(0).attrs.rowspan).toBe(2);
    expect(back.footnotes.size).toBe(1);
  });
});

/** A 2×1 red/blue PNG. */
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAEElEQVR4nGP4z8DwHwyBDAAz9wX7LsJhfwAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));

function noteAndImageDoc(): WordDocument {
  const wd = new WordDocument();
  const b = new DocBuilder();
  b.text('Resim: ');
  b.image('data:image/png;base64,' + btoa(String.fromCharCode(...PNG)), 30, 15, { contentType: 'image/png' });
  b.text(' ve not');
  const nb = new DocBuilder();
  nb.text('Dipnot içeriği');
  nb.endPara({ styleId: 'FootnoteText' });
  wd.footnotes.set('1', nb.finish());
  b.footnoteRef('1', 'footnote');
  b.endPara();
  wd.doc = b.finish();
  return wd;
}

describe('HTML and MHT', () => {
  it('parses tolerant HTML with conditional comments', () => {
    const root = parseHtml('<p>a<b>b<p>c<![if !supportLists]>x<![endif]><table><tr><td>1<td>2</table>');
    const ps = root.children.filter((c) => typeof c !== 'string' && c.tag === 'p');
    expect(ps.length).toBe(2);
  });
  it('reads HTML written by LibreOffice', () => {
    const wd = readHtml(readFileSync(FX + 'sample.html'));
    checkSample(wd, { bookmarks: false, headers: false });
    const lines = dump(wd);
    expect(lines).toContain('[@ListParagraph #1.0] Birinci madde');
    expect(lines).toContain('[@ListParagraph #2.0] Bir');
    expect(lines).toContain('[^center] Ortalanmış paragraf');
    expect(wd.numbering.level(wd.doc.child(4).attrs.numId, 0)?.numFmt).toBe('bullet');
  });
  it('reads plain web HTML', () => {
    const html = `<html><head><meta charset="utf-8"><title>Web</title><style>.k{font-weight:bold} p.c{text-align:center}</style></head>
      <body><h1>Başlık</h1><p class=c>Orta <span class=k>kalın</span> <a href="https://example.com">bağ</a></p>
      <ol start=3><li>üç<ul><li>iç</li></ul></li><li>dört</li></ol><pre>a  b
c</pre><table border=1><tr><th>A</th><td rowspan=2>B</td></tr><tr><td colspan=1>C</td></tr></table></body></html>`;
    const wd = readHtml(html);
    const lines = dump(wd);
    expect(lines[0]).toBe('[@Heading1] Başlık');
    expect(lines[1]).toBe('[^center] Orta {B:kalın} {L:bağ}');
    expect(lines[2]).toMatch(/^\[@ListParagraph #(\d+)\.0\] üç$/);
    expect(lines[3]).toMatch(/^\[@ListParagraph #\d+\.1\] iç$/);
    expect(lines[4]).toMatch(/^\[@ListParagraph #\d+\.0\] dört$/);
    const numId = wd.doc.child(2).attrs.numId;
    expect(wd.numbering.nums.get(numId)?.startOverrides[0] ?? wd.numbering.level(numId, 0)?.start).toBe(3);
    expect(lines).toContain('[@HTMLPreformatted] a  b');
    expect(lines).toContain('[@HTMLPreformatted] c');
    let table: any = null;
    wd.doc.forEach((n) => { if (n.type.name === 'table') table = n; });
    expect(table).toBeTruthy();
    expect(table.child(0).child(1).attrs.rowspan).toBe(2);
    expect(wd.props.title).toBe('Web');
  });
  it('round-trips DOCX content through Word HTML', () => {
    const wd = readDocx(readFileSync(FX + 'sample.docx'));
    const bytes = writeHtml(wd);
    writeFileSync(OUT + 'sample-out.html', bytes);
    const html = new TextDecoder().decode(bytes);
    expect(html).toContain('mso-list:');
    expect(html).toContain('<![if !supportLists]>');
    const back = readHtml(bytes);
    checkSample(back, { headers: false });
    expect(back.variables.get('Musteri')).toBe('ACME');
    const strip = (l: string[]) => l.map((x) => x.replace(/\[[^\]]*\] /, ''));
    expect(strip(dump(back))).toEqual(strip(dump(wd)));
    expect(dump(back)[4]).toMatch(/^\[@ListBullet #\d+\.0\] Birinci madde$/);
  });
  it('keeps images and footnotes through HTML', () => {
    const wd = noteAndImageDoc();
    const back = readHtml(writeHtml(wd));
    expect(dump(back)[0]).toBe('Resim: <IMG> ve not<FN1>');
    expect(back.footnotes.get('1')?.textContent).toBe('Dipnot içeriği');
    let img: any = null;
    back.doc.descendants((n) => { if (n.type.name === 'image') img = n.attrs; });
    expect(img.width).toBeCloseTo(30, 0);
    expect(img.src.startsWith('data:image/png')).toBe(true);
  });
  it('round-trips MHT (single file web page) with images', () => {
    const wd = noteAndImageDoc();
    wd.props.title = 'MHT testi';
    const bytes = writeMht(wd);
    writeFileSync(OUT + 'note-image.mht', bytes);
    const text = new TextDecoder().decode(bytes);
    expect(text).toMatch(/Content-Type: multipart\/related/);
    expect(text).toMatch(/Content-Location: [^\r\n]*image001\.png/);
    const back = readMht(bytes);
    expect(back.sourceFormat).toBe('mht');
    expect(dump(back)[0]).toBe('Resim: <IMG> ve not<FN1>');
    let src = '';
    back.doc.descendants((n) => { if (n.type.name === 'image') src = n.attrs.src; });
    expect(src.startsWith('data:image/png;base64,')).toBe(true);
    expect(back.props.title).toBe('MHT testi');
    const docx = readMht(writeMht(readDocx(readFileSync(FX + 'sample.docx'))));
    checkSample(docx, { headers: false });
  });
});

describe('OpenDocument', () => {
  it('reads ODT written by LibreOffice', () => {
    const wd = readOdt(readFileSync(FX + 'sample.odt'));
    checkSample(wd);
    expect(wd.variables.get('Musteri')).toBe('ACME');
    const lines = dump(wd);
    expect(lines).toContain('[@ListBullet] Birinci madde');
    expect(lines).toContain('[@ListNumber] Bir');
    expect(lines).toContain('[@Heading1] Başlık Bir');
    expect(lines).toContain('[^center] Ortalanmış paragraf');
    expect(wd.styles.get('Heading1')?.rPr.bold).toBe(true);
    let red = '';
    wd.doc.descendants((n) => { if (n.isText && n.marks.some((m) => m.type.name === 'color' && m.attrs.val === 'FF0000')) red += n.text; });
    expect(red).toBe('kırmızı');
    // Word: 1440 twips to the body, 720 to the header
    expect(wd.section.header).toBe(720);
    expect(wd.section.pageWidth).toBe(12240);
    let pb = false;
    wd.doc.forEach((p) => { if (p.textContent === 'İkinci sayfa metni.') pb = !!p.attrs.pageBreakBefore; });
    expect(pb).toBe(true);
  });
  it('reads flat ODT (.fodt)', () => {
    const wd = readOdt(readFileSync(FX + 'sample.fodt'));
    checkSample(wd);
    expect(wd.sourceFormat).toBe('fodt');
  });
  it('round-trips DOCX content through ODT', () => {
    const wd = readDocx(readFileSync(FX + 'sample.docx'));
    const bytes = writeOdt(wd);
    writeFileSync(OUT + 'sample-out.odt', bytes);
    const files = unzipSync(bytes);
    expect(new TextDecoder().decode(files['mimetype'])).toBe('application/vnd.oasis.opendocument.text');
    // the mimetype entry is first and stored uncompressed
    expect(new TextDecoder().decode(bytes.slice(30, 38))).toBe('mimetype');
    expect(bytes[8]).toBe(0);
    const back = readOdt(bytes);
    checkSample(back);
    expect(back.variables.get('Musteri')).toBe('ACME');
    const norm = (l: string[]) => l.map((x) => x.replace(/<PB>/g, ''));
    expect(norm(dump(back))).toEqual(norm(dump(wd)));
    expect(back.section.marginTop).toBe(wd.section.marginTop);
    expect(back.section.header).toBe(wd.section.header);
  });
  it('keeps notes, images, nested lists, merged cells and fields', () => {
    const wd = noteAndImageDoc();
    const b = new DocBuilder();
    const numId = wd.numbering.createList('number');
    b.text('Bir'); b.endPara({ numId, ilvl: 0 });
    b.text('Bir-a'); b.endPara({ numId, ilvl: 1 });
    b.text('İki'); b.endPara({ numId, ilvl: 0 });
    b.text('ara'); b.endPara({});
    b.text('Üç'); b.endPara({ numId, ilvl: 0 });
    b.startTable({ borders: true });
    b.startRow(); b.startCell({ colspan: 2 }); b.text('AB'); b.endPara(); b.endCell(); b.startCell({ rowspan: 2 }); b.text('C'); b.endPara(); b.endCell(); b.endRow();
    b.startRow(); b.startCell(); b.text('D'); b.endPara(); b.endCell(); b.startCell(); b.text('E'); b.endPara(); b.endCell(); b.endRow();
    b.endTable();
    b.text('Sayfa '); b.field('PAGE', '1'); b.text('  iki  boşluk\tsekme'); b.endPara();
    const extra = b.finish();
    const content: any[] = [];
    wd.doc.forEach((n) => content.push(n));
    extra.forEach((n) => content.push(n));
    wd.doc = schema.nodes.doc.create(null, content);
    const back = readOdt(writeOdt(wd));
    const lines = dump(back);
    expect(lines[0]).toBe('Resim: <IMG> ve not<FN1>');
    expect(back.footnotes.get('1')?.textContent).toBe('Dipnot içeriği');
    expect(lines[1]).toMatch(/^\[#(\d+)\.0\] Bir$/);
    expect(lines[2]).toMatch(/^\[#\d+\.1\] Bir-a$/);
    expect(lines[3]).toMatch(/^\[#\d+\.0\] İki$/);
    expect(lines[4]).toBe('ara');
    expect(lines[5]).toMatch(/^\[#\d+\.0\] Üç$/);
    // "Üç" continues the list: it is number 3
    const ids = [1, 3, 5].map((i) => back.doc.child(i).attrs.numId);
    const counter = new ListCounter(back.numbering);
    const marks = [1, 2, 3, 4, 5].map((i) => { const p = back.doc.child(i); return p.attrs.numId ? counter.next(p.attrs.numId, p.attrs.ilvl) : null; });
    expect(marks).toEqual(['1.', 'a.', '2.', null, '3.']);
    void ids;
    let table: any = null;
    back.doc.forEach((n) => { if (n.type.name === 'table') table = n; });
    expect(table.child(0).child(0).attrs.colspan).toBe(2);
    expect(table.child(0).child(1).attrs.rowspan).toBe(2);
    expect(table.attrs.borders).toBe(true);
    expect(lines).toContain('Sayfa <F:PAGE=1>  iki  boşluk\tsekme');
  });
  it('reads Word macros that LibreOffice kept in an ODT', () => {
    const wd = readOdt(readFileSync(FX + 'SimpleMacro-lo.odt'));
    expect(wd.vba).toBeTruthy();
    const m = wd.vba!.modules.find((x) => x.name === 'Module1')!;
    expect(m.type).toBe('standard');
    expect(m.code).toContain('Attribute VB_Name = "Module1"');
    expect(m.code).toContain('Sub TestMacro()');
    expect(m.code).not.toContain('VBASupport');
    expect(wd.vba!.modules.find((x) => x.name === 'ThisDocument')?.type).toBe('document');
  });
  it('keeps macros through ODT', () => {
    const wd = readDocx(readFileSync(FX + 'poi/SimpleMacro.docm'));
    const back = readOdt(writeOdt(wd));
    const orig = wd.vba!.modules.find((x) => x.name === 'Module1')!;
    const got = back.vba!.modules.find((x) => x.name === 'Module1')!;
    const body = (c: string) => c.split('\n').filter((l) => !/^Attribute /.test(l)).join('\n').trim();
    expect(body(got.code)).toBe(body(orig.code));
  });
});

describe('Word 97-2003 (.doc)', () => {
  const doc = (name: string, password?: string) => readDoc(readFileSync(FX + name), { password });
  it('reads a .doc written by LibreOffice', () => {
    const wd = doc('sample.doc');
    checkSample(wd);
    expect(dump(wd)).toContain('[@ListBullet] Birinci madde');
    expect(wd.styles.get('Heading1')?.rPr.bold).toBe(true);
  });
  it('reads headers, footers, Unicode text and page breaks written by Word', () => {
    const wd = doc('poi/HeaderFooterUnicode.doc');
    expect(wd.headers.default?.textContent).toBe('This is a simple header, with a € euro symbol in it.');
    expect(wd.footers.default?.textContent).toBe('The footer, with Molière, has Unicode in it.');
    const lines = dump(wd);
    expect(lines).toContain('\tEUR - €');
    expect(lines).toContain('[@Heading1] \tMolière');
    expect(lines.some((l) => l.includes('<PB>'))).toBe(true);
    expect(wd.props.creator).toBe('Nick Burch');
  });
  it('reads lists with levels, bullets and numbers', () => {
    const wd = doc('poi/Lists.doc');
    const counter = new ListCounter(wd.numbering);
    const marks: string[] = [];
    wd.doc.forEach((p) => { if (p.attrs.numId) marks.push(`${counter.next(p.attrs.numId, p.attrs.ilvl ?? 0)}|${p.textContent}`); });
    expect(marks).toContain('1.|Ordered list 1');
    expect(marks).toContain('3.|OL 3');
    expect(marks).toContain('2.2.|OL 2.2');
    expect(marks).toContain('2.2.1.|OL 2.2.1');
    expect(wd.numbering.level('1', 0)?.numFmt).toBe('bullet');
    expect(wd.numbering.level('5', 2)?.lvlText).toBe('%1.%2.%3.');
  });
  it('reads fonts, sizes, colours and document properties', () => {
    const wd = doc('poi/SampleDoc.doc');
    let blue = '';
    wd.doc.descendants((n) => { if (n.isText && n.marks.some((m) => m.type.name === 'font' && m.attrs.val === 'Arial Black') && n.marks.some((m) => m.type.name === 'size' && m.attrs.val === 16)) blue += n.text; });
    expect(blue).toContain('It’s also in blue');
    expect(wd.props).toMatchObject({ title: 'Test Document', subject: 'This is a sample document', keywords: 'Testing Sample' });
    expect(wd.section.pageWidth).toBe(11907);
  });
  it('reads tables and pictures', () => {
    const t = doc('poi/simple-table.doc');
    const lines = dump(t);
    expect(lines).toContain('TABLE');
    expect(lines).toContain('  |1|2| Cell 2,3');
    expect(lines[lines.length - 1]).toBe('This text is below the table.');
    const im = doc('poi/two_images.doc');
    const types: string[] = [];
    im.doc.descendants((n) => { if (n.type.name === 'image') types.push(n.attrs.contentType); });
    expect(types).toEqual(['image/jpeg', 'image/png']);
  });
  it('reads the VBA project of a .doc and keeps it when saved as .docm', () => {
    const wd = doc('poi/SimpleMacro.doc');
    expect(wd.vba?.modules.map((m) => m.name).sort()).toEqual(['Module1', 'ThisDocument']);
    expect(wd.vba?.raw).toBeTruthy();
    const back = readDocx(writeDocx(wd, 'docm'));
    expect(back.vba?.modules.find((m) => m.name === 'Module1')?.code).toBe(wd.vba!.modules.find((m) => m.name === 'Module1')!.code);
  });
  it('opens RC4-encrypted .doc files with the password', () => {
    expect(() => doc('encrypted-rc4.doc')).toThrow(PasswordRequiredError);
    try { doc('encrypted-rc4.doc', 'yanlış'); throw new Error('no error'); } catch (e: any) { expect(e).toBeInstanceOf(PasswordRequiredError); expect(e.wrongPassword).toBe(true); }
    checkSample(doc('encrypted-rc4.doc', 'gizli'));
  });
  it('saves .doc as RTF content that reads back', () => {
    const wd = readDocx(readFileSync(FX + 'sample.docx'));
    const bytes = writeDoc(wd);
    expect(new TextDecoder().decode(bytes.slice(0, 5))).toBe('{\\rtf');
    checkSample(readRtf(bytes));
  });
});

describe('Word 6.0 / Word 95 (.doc)', () => {
  const doc = (name: string) => readDoc(readFileSync(FX + name));
  it('reads text, character formatting and the document kind', () => {
    const wd = doc('poi/Word95.doc');
    expect(wd.sourceFormat).toBe('doc');
    expect(dump(wd)).toEqual([
      'The quick brown fox jumps over the lazy dog', '',
      'Paragraph 2', '',
      'Paragraph 3. Has some RED text and some {B:BLUE BOLD} text in it.', '',
      'Last (4th) paragraph.',
    ]);
    const colors: Record<string, string> = {};
    wd.doc.descendants((n) => { const c = n.isText && n.marks.find((m) => m.type.name === 'color'); if (c) colors[n.text!] = c.attrs.val; });
    expect(colors).toEqual({ RED: 'FF0000', 'BLUE BOLD': '0000FF' });
    expect(doc('poi/Word6.doc').doc.textContent).toBe('The quick brown fox jumps over the lazy dog');
  });
  it('decodes 8-bit text with the code page of its font and reads tables', () => {
    const wd = doc('poi/word95err.doc');
    const lines = dump(wd);
    expect(lines[0]).toBe('[^center] {B:Компания Аскат М}');
    expect(lines).toContain('TABLE');
    expect(lines).toContain('  |1|2| {B:Тип бутылки}');
    expect(lines).toContain('  |2|0| {BI:Алиготе}{I:, белое п/с}');
    expect(wd.section.marginTop).toBe(567);
  });
  it('reads sections, page setup, paragraph formatting and header/footer stories', () => {
    const s = doc('poi/Word6_sections.doc');
    const breaks: any[] = [];
    s.doc.forEach((p) => { if (p.attrs.sectPr) breaks.push(p.attrs.sectPr); });
    expect(breaks.length).toBe(2);
    expect([s.section.pageWidth, s.section.pageHeight]).toEqual([11906, 16838]);
    const wd = doc('poi/Word6_sections2.doc');
    const lines = dump(wd);
    expect(lines).toContain('[^center] {B:STATEMENT  OF  INSOLVENCY  PRACTICE  10  (SCOTLAND)}');
    expect(lines.some((l) => l.startsWith('[^justify] 2\tThis statement applies to Scotland only.'))).toBe(true);
    let field = '';
    wd.footers.default?.descendants((n) => { if (n.type.name === 'field') field = n.attrs.code; });
    expect(field).toMatch(/^FILENAME/);
  });
  it('opens through format detection like any .doc', () => {
    const bytes = readFileSync(FX + 'poi/Word95.doc');
    expect(detectFormat(bytes, 'x.doc')).toBe('doc');
    expect(loadDocument(bytes, 'x.doc').doc.textContent).toContain('Last (4th) paragraph.');
  });
});

describe('encrypted OOXML', () => {
  const open = (name: string, pw: string) => {
    const cfb = CFB.read(readFileSync(FX + name), { type: 'buffer' });
    const get = (n: string) => new Uint8Array(CFB.find(cfb, n)!.content as any);
    return decryptOoxml(get('EncryptionInfo'), get('EncryptedPackage'), pw);
  };
  it('decrypts ECMA-376 standard encryption (AES-128)', () => {
    checkSample(readDocx(open('encrypted-standard.docx', 'gizli')));
    expect(() => open('encrypted-standard.docx', 'yanlış')).toThrow(PasswordRequiredError);
  });
  it('decrypts agile encryption (AES-256, SHA-512)', () => {
    checkSample(readDocx(open('encrypted-agile.docx', 'gizli')));
    expect(() => open('encrypted-agile.docx', 'yanlış')).toThrow(PasswordRequiredError);
  });
});

describe('format detection and FormatIO', () => {
  const fx = (n: string) => new Uint8Array(readFileSync(FX + n));
  it('detects every format by content', () => {
    expect(detectFormat(fx('sample.docx'))).toBe('docx');
    expect(detectFormat(fx('sample.doc'))).toBe('doc');
    expect(detectFormat(fx('sample.rtf'))).toBe('rtf');
    expect(detectFormat(fx('sample.odt'))).toBe('odt');
    expect(detectFormat(fx('sample.fodt'))).toBe('fodt');
    expect(detectFormat(fx('sample.html'))).toBe('html');
    expect(detectFormat(fx('sample2003.xml'))).toBe('xml2003');
    expect(detectFormat(fx('sample.pdf'))).toBe('pdf');
    expect(detectFormat(fx('encrypted-agile.docx'))).toBe('encrypted');
    expect(detectFormat(fx('encrypted-rc4.doc'))).toBe('doc');
    const wd = readDocx(fx('sample.docx'));
    expect(detectFormat(saveDocument(wd, 19))).toBe('flatopc');
    expect(detectFormat(saveDocument(wd, 9))).toBe('mht');
    expect(detectFormat(saveDocument(wd, 7))).toBe('txt');
    // an RTF file named .doc (what we write for .doc) is still RTF
    expect(detectFormat(saveDocument(wd, 0), 'x.doc')).toBe('rtf');
    expect(detectFormat(new TextEncoder().encode('just text'), 'a.txt')).toBe('txt');
  });
  it('round-trips the sample through every writable format', () => {
    const wd = readDocx(fx('sample.docx'));
    for (const fmt of [0, 1, 2, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 19, 20, 21, 22, 23, 24]) {
      const bytes = saveDocument(wd, fmt);
      const back = loadDocument(bytes, 'x.' + DEFAULT_EXTENSION[fmt]);
      const text = plainText(back);
      expect(text, `format ${fmt}`).toContain('Normal metin');
      expect(text, `format ${fmt}`).toContain('Türkçe karakterler: ğüşıöçĞÜŞİÖÇ');
      if (![2, 7].includes(fmt)) expect(dump(back).some((l) => l.includes('{B:kalın')), `format ${fmt}`).toBe(true);
    }
    expect(formatOfDocument(loadDocument(saveDocument(wd, 13)))).toBe(13);
    expect(formatOfDocument(loadDocument(saveDocument(wd, 20)))).toBe(20);
    expect(formatOfDocument(loadDocument(saveDocument(wd, 23)))).toBe(23);
  });
  it('opens strict Open XML packages', () => {
    const files = unzipSync(fx('sample.docx'));
    const strict: Record<string, Uint8Array> = {};
    for (const [n, d] of Object.entries(files)) {
      strict[n] = /\.(xml|rels)$/.test(n) ? new TextEncoder().encode(new TextDecoder().decode(d)
        .replace(/http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main/g, 'http://purl.oclc.org/ooxml/wordprocessingml/main')
        .replace(/http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships/g, 'http://purl.oclc.org/ooxml/officeDocument/relationships')) : d;
    }
    checkSample(loadDocument(zipSync(strict), 'strict.docx'));
  });
  it('asks for passwords, also when a macro opens an encrypted file', () => {
    expect(() => loadDocument(fx('encrypted-agile.docx'))).toThrow(PasswordRequiredError);
    checkSample(loadDocument(fx('encrypted-agile.docx'), null, { password: 'gizli' }));
    checkSample(loadDocument(fx('encrypted-standard.docx'), null, { password: 'gizli' }));
    const asked: string[] = [];
    const host = {
      msgBox: () => 1, inputBox: () => '',
      readFile: (p: string) => new Uint8Array(readFileSync(p)), fileExists: () => true,
      askPassword: (name: string, wrong: boolean) => { asked.push(name + (wrong ? ':wrong' : '')); return asked.length === 1 ? 'yanlış' : 'gizli'; },
      debugPrint: () => {},
    };
    const app = new WordApp(host, { lang: 'en', io: allFormatsIO });
    const out: string[] = [];
    (app.host as any).debugPrint = (t: string) => out.push(t.trim());
    const wd = new WordDocument();
    wd.vba = { name: 'Project', modules: [{ name: 'Module1', type: 'standard', code: `
Sub Test()
  Dim d As Document
  Set d = Documents.Open("${FX}encrypted-rc4.doc", PasswordDocument:="gizli")
  Debug.Print d.Paragraphs.Count > 3
  Set d = Documents.Open("${FX}encrypted-agile.docx")
  Debug.Print InStr(d.Content.Text, "Normal metin") > 0
  On Error Resume Next
  Set d = Documents.Open("${FX}encrypted-standard.docx", PasswordDocument:="yanlış")
  Debug.Print Err.Number
End Sub` }], raw: null, dirty: true };
    app.addDocument(wd, { fireEvents: false });
    (app.host as any).askPassword = (name: string, wrong: boolean) => { asked.push(name + (wrong ? ':wrong' : '')); return asked.length === 1 ? 'yanlış' : asked.length === 2 ? 'gizli' : null; };
    app.runMacro('Test');
    expect(out).toEqual(['True', 'True', '5408']);
    expect(asked).toEqual(['encrypted-agile.docx', 'encrypted-agile.docx:wrong', 'encrypted-standard.docx:wrong']);
  });
});

describe('PDF', () => {
  const fx = (n: string) => new Uint8Array(readFileSync(FX + n));
  it('reflows a PDF into paragraphs, headings, lists, a table, header and footer', async () => {
    const wd = await loadDocumentAsync(fx('sample.pdf'), 'sample.pdf');
    const d = dump(wd);
    expect(wd.sourceFormat).toBe('pdf');
    expect(d[0]).toMatch(/^\[@Heading\d\] \{B:Başlık Bir\}$/);
    expect(d).toContain('Normal metin {B:kalın }ve {I:italik }ve kırmızı. Türkçe karakterler: ğüşıöçĞÜŞİÖÇ.');
    expect(d).toContain('[^center] Ortalanmış paragraf');
    expect(d.filter((l) => /^\[#\d+\.0\] (Birinci|İkinci|Üçüncü) madde$/.test(l))).toHaveLength(3);
    expect(d.filter((l) => /^\[#\d+\.0\] (Bir|İki)$/.test(l))).toHaveLength(2);
    expect(d).toContain('  |1|2| H23');
    const second = wd.doc.content.content.find((n) => n.textContent === 'İkinci sayfa metni.');
    expect(second?.attrs.pageBreakBefore).toBe(true);
    expect(dump(wd, wd.headers.default!)).toEqual(['Üst bilgi metni']);
    expect(dump(wd, wd.footers.default!)).toEqual(['Alt bilgi metni']);
    let red = false;
    wd.doc.descendants((n) => { if (n.isText && n.text === 'kırmızı' && n.marks.some((m) => m.type.name === 'color' && m.attrs.val === 'FF0000')) red = true; });
    expect(red).toBe(true);
    expect(wd.props.title).toBe('Test Belgesi');
    expect(wd.section.pageWidth).toBe(12240);
    // a converted PDF is saved as a Word document
    expect(formatOfDocument(wd)).toBe(12);
    checkSample(readDocx(writeDocx(wd)), { lists: false, bookmarks: false, headers: false, bold: true });
  });
  it('joins paragraphs across pages and turns page numbers into PAGE fields', async () => {
    const wd = await readPdf(fx('multipage.pdf'));
    const d = dump(wd);
    const body = d.filter((l) => l.includes('Bu paragraf'));
    expect(body).toHaveLength(14);
    expect(body.every((l) => l.startsWith('[^justify] '))).toBe(true);
    expect(d.filter((l) => l.includes('<IMG>'))).toEqual(['[^center] <IMG>']);
    expect(dump(wd, wd.footers.default!)).toEqual(['[^center] <F:PAGE=1>']);
    expect(dump(wd, wd.headers.default!)).toEqual(['Rapor Başlığı']);
    let img: any = null;
    wd.doc.descendants((n) => { if (n.type.name === 'image') img = n.attrs; });
    expect(img.src).toMatch(/^data:image\/png;base64,/);
    expect(Math.round(img.width)).toBe(144);
  });
  it('opens password protected PDFs', async () => {
    await expect(loadDocumentAsync(fx('encrypted.pdf'))).rejects.toThrow(PasswordRequiredError);
    await expect(loadDocumentAsync(fx('encrypted.pdf'), null, { password: 'yanlış' })).rejects.toMatchObject({ wrongPassword: true });
    const wd = await loadDocumentAsync(fx('encrypted.pdf'), null, { password: 'gizli' });
    expect(plainText(wd)).toContain('Ortalanmış paragraf');
  });
});
