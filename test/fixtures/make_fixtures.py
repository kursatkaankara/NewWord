"""Generates the test fixtures (run: python3 test/fixtures/make_fixtures.py).
Requires python-docx; LibreOffice (soffice) converts the result to .doc/.rtf/.odt/.html."""
import os, subprocess, shutil
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

here = os.path.dirname(os.path.abspath(__file__))
d = Document()
d.core_properties.title = 'Test Belgesi'
d.core_properties.author = 'NewWord'
d.add_heading('Başlık Bir', level=1)
p = d.add_paragraph('Normal metin ')
r = p.add_run('kalın'); r.bold = True
p.add_run(' ve ')
r = p.add_run('italik'); r.italic = True
p.add_run(' ve ')
r = p.add_run('kırmızı'); r.font.color.rgb = RGBColor(0xFF, 0, 0); r.font.size = Pt(14)
p.add_run('. Türkçe karakterler: ğüşıöçĞÜŞİÖÇ.')
c = d.add_paragraph('Ortalanmış paragraf'); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
d.add_heading('İkinci Başlık', level=2)
for t in ['Birinci madde', 'İkinci madde', 'Üçüncü madde']:
    d.add_paragraph(t, style='List Bullet')
for t in ['Bir', 'İki']:
    d.add_paragraph(t, style='List Number')
table = d.add_table(rows=2, cols=3)
table.style = 'Table Grid'
for i in range(2):
    for j in range(3):
        table.cell(i, j).text = f'H{i+1}{j+1}'
# bookmark around a word
p = d.add_paragraph('Ad: ')
start = OxmlElement('w:bookmarkStart'); start.set(qn('w:id'), '0'); start.set(qn('w:name'), 'AdSoyad')
end = OxmlElement('w:bookmarkEnd'); end.set(qn('w:id'), '0')
p._p.append(start)
run = p.add_run('[isim]')
p._p.append(end)
p = d.add_paragraph('Sayfa sonu öncesi')
p.add_run().add_break(WD_BREAK.PAGE)
d.add_paragraph('İkinci sayfa metni.')
sec = d.sections[0]
sec.header.paragraphs[0].text = 'Üst bilgi metni'
sec.footer.paragraphs[0].text = 'Alt bilgi metni'
# document variable
settings = d.settings.element
dv = OxmlElement('w:docVars'); v = OxmlElement('w:docVar'); v.set(qn('w:name'), 'Musteri'); v.set(qn('w:val'), 'ACME'); dv.append(v); settings.append(dv)
out = os.path.join(here, 'sample.docx')
d.save(out)
print('wrote', out)
if shutil.which('soffice'):
    for fmt, ext in [('doc:MS Word 97', 'doc'), ('rtf', 'rtf'), ('odt', 'odt'), ('html:XHTML Writer File:UTF8', 'html')]:
        subprocess.run(['soffice', '--headless', '--convert-to', fmt, '--outdir', here, out], check=False, capture_output=True)
    print(os.listdir(here))
