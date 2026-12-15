import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'fs';
import { execFileSync } from 'child_process';
import { readDocx } from '../src/core/formats/docx/reader';
import { writeDocx } from '../src/core/formats/docx/writer';
import { readVbaProject, writeVbaProject, compress, decompress } from '../src/core/vba/ovba';

const FX = __dirname + '/fixtures/';
const OUT = __dirname + '/output/';
mkdirSync(OUT, { recursive: true });

function hasSoffice() { try { execFileSync('which', ['soffice']); return true; } catch { return false; } }

describe('docx reader', () => {
  const wd = readDocx(readFileSync(FX + 'sample.docx'));
  it('reads text, styles and formatting', () => {
    const t = wd.doc.textContent;
    expect(t).toContain('Başlık Bir');
    expect(t).toContain('ğüşıöçĞÜŞİÖÇ');
    const first = wd.doc.child(0);
    expect(wd.styles.get(first.attrs.styleId)?.name.toLowerCase()).toBe('heading 1');
    let boldText = '';
    wd.doc.descendants((n) => { if (n.isText && n.marks.some((m) => m.type.name === 'bold' && m.attrs.val)) boldText += n.text; });
    expect(boldText).toBe('kalın');
  });
  it('reads lists, tables, bookmarks, header/footer, variables', () => {
    const listParas: any[] = [];
    wd.doc.forEach((n) => { const p = wd.styles.resolvePara(n.attrs.styleId); if (n.attrs.numId || p.numId) listParas.push(n); });
    expect(listParas.length).toBe(5);
    let tables = 0;
    wd.doc.forEach((n) => { if (n.type.name === 'table') tables++; });
    expect(tables).toBe(1);
    expect(wd.bookmarks.map((b) => b.name)).toContain('AdSoyad');
    const bm = wd.bookmarks.find((b) => b.name === 'AdSoyad')!;
    expect(wd.doc.textBetween(bm.from, bm.to)).toBe('[isim]');
    expect(wd.headers.default?.textContent).toBe('Üst bilgi metni');
    expect(wd.footers.default?.textContent).toBe('Alt bilgi metni');
    expect(wd.variables.get('Musteri')).toBe('ACME');
    expect(wd.props.title).toBe('Test Belgesi');
    let pb = 0; wd.doc.descendants((n) => { if (n.type.name === 'page_break') pb++; });
    expect(pb).toBe(1);
  });
  it('round-trips through the writer', () => {
    const bytes = writeDocx(wd, 'docx');
    writeFileSync(OUT + 'roundtrip.docx', bytes);
    const back = readDocx(bytes);
    expect(back.doc.textContent).toBe(wd.doc.textContent);
    expect(back.bookmarks).toEqual(wd.bookmarks);
    expect(back.variables.get('Musteri')).toBe('ACME');
    expect(back.headers.default?.textContent).toBe('Üst bilgi metni');
    expect(back.doc.toJSON()).toEqual(wd.doc.toJSON());
  });
  it('writes files LibreOffice and python-docx can open', () => {
    if (!hasSoffice()) return;
    execFileSync('soffice', ['--headless', '--convert-to', 'txt:Text (encoded):UTF8', '--outdir', OUT, OUT + 'roundtrip.docx'], { stdio: 'ignore' });
    const txt = readFileSync(OUT + 'roundtrip.txt', 'utf8');
    expect(txt).toContain('Türkçe karakterler: ğüşıöçĞÜŞİÖÇ');
    expect(txt).toContain('H23');
    const py = execFileSync('python3', ['-c', `import docx,sys; d=docx.Document(sys.argv[1]); print(len(d.paragraphs), len(d.tables), d.tables[0].cell(1,2).text)`, OUT + 'roundtrip.docx']).toString();
    expect(py.trim()).toMatch(/^\d+ 1 H23$/);
  }, 60000);
});

describe('VBA projects', () => {
  it('compression round trip', () => {
    const src = new TextEncoder().encode('Attribute VB_Name = "Module1"\r\nSub Hello()\r\n    MsgBox "Hello"\r\nEnd Sub\r\n'.repeat(300));
    expect(Array.from(decompress(compress(src)))).toEqual(Array.from(src));
    const rnd = Uint8Array.from({ length: 9000 }, (_, i) => (i * 7919) % 251);
    expect(Array.from(decompress(compress(rnd)))).toEqual(Array.from(rnd));
  });
  it('reads macros from a real Word .docm', () => {
    const wd = readDocx(readFileSync(FX + 'poi/SimpleMacro.docm'));
    expect(wd.vba?.modules.map((m) => m.name)).toEqual(['ThisDocument', 'Module1']);
    expect(wd.vba?.modules[1].code).toContain('ActiveDocument.Paragraphs(1).Range.Text');
  });
  it('writes a vbaProject.bin that olevba can read', () => {
    const proj = { name: 'Project', raw: null, dirty: true, modules: [
      { name: 'ThisDocument', type: 'document' as const, code: '' },
      { name: 'Modül1', type: 'standard' as const, code: 'Sub Merhaba()\n    MsgBox "Merhaba dünya ğış"\nEnd Sub' },
    ] };
    const bin = writeVbaProject(proj, { codepage: 1254 });
    writeFileSync(OUT + 'vbaProject.bin', bin);
    const back = readVbaProject(bin);
    expect(back.modules[1].name).toBe('Modül1');
    expect(back.modules[1].code).toContain('MsgBox "Merhaba dünya ğış"');
    try {
      const out = execFileSync('olevba', ['--decode', OUT + 'vbaProject.bin']).toString();
      expect(out).toContain('Sub Merhaba()');
    } catch (e: any) {
      if (!String(e.message).includes('ENOENT')) throw e;
    }
  });
  it('saves docm with modified macros', () => {
    const wd = readDocx(readFileSync(FX + 'poi/SimpleMacro.docm'));
    wd.vba!.modules[1].code = 'Attribute VB_Name = "Module1"\nSub TestMacro()\n    MsgBox "changed"\nEnd Sub\n';
    wd.vba!.dirty = true;
    const bytes = writeDocx(wd, 'docm');
    writeFileSync(OUT + 'macro.docm', bytes);
    const back = readDocx(bytes);
    expect(back.sourceFormat).toBe('docm');
    expect(back.vba!.modules.find((m) => m.name === 'Module1')!.code).toContain('MsgBox "changed"');
    try {
      const out = execFileSync('olevba', [OUT + 'macro.docm']).toString();
      expect(out).toContain('MsgBox "changed"');
    } catch (e: any) {
      if (!String(e.message).includes('ENOENT')) throw e;
    }
  });
});
