import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'fs';
import { readDocx } from '../src/core/formats/docx/reader';
import { readTxt, writeTxt, plainText } from '../src/core/formats/txt';
import { readWordXml, writeFlatOpc, writeWord2003Xml, readFlatOpc } from '../src/core/formats/wordml';
import { decodeTextFile, encodeText } from '../src/core/formats/builder';
import { readRtf, writeRtf } from '../src/core/formats/rtf';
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
