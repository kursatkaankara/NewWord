/**
 * The menu bar (shared by the main process, which builds the native macOS menu, and the
 * renderer, which runs the commands). Commands are plain strings dispatched to the renderer.
 */
export type Lang = 'tr' | 'en';

export interface MenuDef {
  tr?: string; en?: string;
  cmd?: string;
  role?: string;
  accel?: string;
  sep?: boolean;
  items?: MenuDef[];
}

export function menuLabel(d: MenuDef, lang: Lang): string { return (lang === 'tr' ? d.tr : d.en) ?? d.en ?? d.tr ?? ''; }

const SEP: MenuDef = { sep: true };

export const MAIN_MENU: MenuDef[] = [
  {
    tr: 'Dosya', en: 'File', items: [
      { tr: 'Yeni Belge', en: 'New Document', cmd: 'file.new', accel: 'CmdOrCtrl+N' },
      { tr: 'Şablondan Yeni…', en: 'New from Template…', cmd: 'file.newFromTemplate', accel: 'CmdOrCtrl+Shift+P' },
      { tr: 'Aç…', en: 'Open…', cmd: 'file.open', accel: 'CmdOrCtrl+O' },
      SEP,
      { tr: 'Kapat', en: 'Close', cmd: 'file.close', accel: 'CmdOrCtrl+W' },
      { tr: 'Kaydet', en: 'Save', cmd: 'file.save', accel: 'CmdOrCtrl+S' },
      { tr: 'Farklı Kaydet…', en: 'Save As…', cmd: 'file.saveAs', accel: 'CmdOrCtrl+Shift+S' },
      { tr: 'PDF Olarak Dışa Aktar…', en: 'Export as PDF…', cmd: 'file.exportPdf' },
      SEP,
      { tr: 'Belge Özellikleri…', en: 'Properties…', cmd: 'file.properties' },
      SEP,
      { tr: 'Sayfa Yapısı…', en: 'Page Setup…', cmd: 'layout.pageSetup' },
      { tr: 'Yazdır…', en: 'Print…', cmd: 'file.print', accel: 'CmdOrCtrl+P' },
    ],
  },
  {
    tr: 'Düzen', en: 'Edit', items: [
      { tr: 'Geri Al', en: 'Undo', cmd: 'edit.undo', accel: 'CmdOrCtrl+Z' },
      { tr: 'Yinele', en: 'Redo', cmd: 'edit.redo', accel: 'CmdOrCtrl+Y' },
      SEP,
      { tr: 'Kes', en: 'Cut', role: 'cut', accel: 'CmdOrCtrl+X' },
      { tr: 'Kopyala', en: 'Copy', role: 'copy', accel: 'CmdOrCtrl+C' },
      { tr: 'Yapıştır', en: 'Paste', role: 'paste', accel: 'CmdOrCtrl+V' },
      { tr: 'Yalnızca Metni Yapıştır', en: 'Paste Text Only', cmd: 'edit.pasteText', accel: 'CmdOrCtrl+Shift+V' },
      { tr: 'Biçimi Kopyala', en: 'Copy Formatting', cmd: 'edit.copyFormat', accel: 'CmdOrCtrl+Shift+C' },
      { tr: 'Tümünü Seç', en: 'Select All', role: 'selectAll', accel: 'CmdOrCtrl+A' },
      SEP,
      { tr: 'Bul…', en: 'Find…', cmd: 'edit.find', accel: 'CmdOrCtrl+F' },
      { tr: 'Değiştir…', en: 'Replace…', cmd: 'edit.replace', accel: 'CmdOrCtrl+H' },
      { tr: 'Git…', en: 'Go To…', cmd: 'edit.goto', accel: 'CmdOrCtrl+G' },
    ],
  },
  {
    tr: 'Görünüm', en: 'View', items: [
      { tr: 'Baskı Düzeni', en: 'Print Layout', cmd: 'view.print' },
      { tr: 'Taslak', en: 'Draft', cmd: 'view.draft' },
      { tr: 'Web Düzeni', en: 'Web Layout', cmd: 'view.web' },
      SEP,
      { tr: 'Biçimlendirme İşaretlerini Göster', en: 'Show Formatting Marks', cmd: 'view.marks', accel: 'CmdOrCtrl+8' },
      { tr: 'Gezinti Bölmesi', en: 'Navigation Pane', cmd: 'view.nav' },
      { tr: 'Üstbilgi ve Altbilgi', en: 'Header and Footer', cmd: 'insert.header' },
      SEP,
      { tr: 'Yakınlaştır', en: 'Zoom In', cmd: 'view.zoomIn', accel: 'CmdOrCtrl+=' },
      { tr: 'Uzaklaştır', en: 'Zoom Out', cmd: 'view.zoomOut', accel: 'CmdOrCtrl+-' },
      { tr: '%100', en: '100%', cmd: 'view.zoom100', accel: 'CmdOrCtrl+0' },
      SEP,
      { tr: 'Tam Ekran', en: 'Full Screen', role: 'togglefullscreen' },
    ],
  },
  {
    tr: 'Ekle', en: 'Insert', items: [
      { tr: 'Sayfa Sonu', en: 'Page Break', cmd: 'insert.pageBreak', accel: 'CmdOrCtrl+Enter' },
      { tr: 'Bölüm Sonu (Sonraki Sayfa)', en: 'Section Break (Next Page)', cmd: 'insert.sectionBreak' },
      SEP,
      { tr: 'Tablo…', en: 'Table…', cmd: 'insert.table' },
      { tr: 'Resim…', en: 'Picture…', cmd: 'insert.image' },
      { tr: 'Köprü…', en: 'Hyperlink…', cmd: 'insert.link', accel: 'CmdOrCtrl+K' },
      { tr: 'Yer İşareti…', en: 'Bookmark…', cmd: 'insert.bookmark' },
      SEP,
      { tr: 'Sayfa Numarası', en: 'Page Number', cmd: 'insert.pageNumber' },
      { tr: 'Tarih ve Saat…', en: 'Date and Time…', cmd: 'insert.date' },
      { tr: 'Alan…', en: 'Field…', cmd: 'insert.field' },
      { tr: 'Simge…', en: 'Symbol…', cmd: 'insert.symbol' },
      SEP,
      { tr: 'Dipnot', en: 'Footnote', cmd: 'insert.footnote', accel: 'CmdOrCtrl+Alt+F' },
      { tr: 'Son Not', en: 'Endnote', cmd: 'insert.endnote', accel: 'CmdOrCtrl+Alt+E' },
      { tr: 'İçindekiler', en: 'Table of Contents', cmd: 'insert.toc' },
      { tr: 'Dosyadan Metin…', en: 'Text from File…', cmd: 'insert.file' },
    ],
  },
  {
    tr: 'Biçim', en: 'Format', items: [
      { tr: 'Yazı Tipi…', en: 'Font…', cmd: 'format.font', accel: 'CmdOrCtrl+D' },
      { tr: 'Paragraf…', en: 'Paragraph…', cmd: 'format.paragraph', accel: 'CmdOrCtrl+Alt+M' },
      { tr: 'Madde İşaretleri ve Numaralandırma', en: 'Bullets and Numbering', cmd: 'format.bullets' },
      { tr: 'Stiller…', en: 'Styles…', cmd: 'format.styles' },
      SEP,
      { tr: 'Kalın', en: 'Bold', cmd: 'format.bold', accel: 'CmdOrCtrl+B' },
      { tr: 'İtalik', en: 'Italic', cmd: 'format.italic', accel: 'CmdOrCtrl+I' },
      { tr: 'Altı Çizili', en: 'Underline', cmd: 'format.underline', accel: 'CmdOrCtrl+U' },
      { tr: 'Üstsimge', en: 'Superscript', cmd: 'format.superscript', accel: 'CmdOrCtrl+Shift+=' },
      { tr: 'Altsimge', en: 'Subscript', cmd: 'format.subscript', accel: 'CmdOrCtrl+Alt+=' },
      { tr: 'Biçimi Temizle', en: 'Clear Formatting', cmd: 'format.clear', accel: 'Ctrl+Space' },
      SEP,
      { tr: 'Sola Hizala', en: 'Align Left', cmd: 'format.alignLeft', accel: 'CmdOrCtrl+L' },
      { tr: 'Ortala', en: 'Center', cmd: 'format.alignCenter', accel: 'CmdOrCtrl+E' },
      { tr: 'Sağa Hizala', en: 'Align Right', cmd: 'format.alignRight', accel: 'CmdOrCtrl+R' },
      { tr: 'İki Yana Yasla', en: 'Justify', cmd: 'format.alignJustify', accel: 'CmdOrCtrl+J' },
      SEP,
      { tr: 'Girintiyi Artır', en: 'Increase Indent', cmd: 'format.indent', accel: 'CmdOrCtrl+Alt+]' },
      { tr: 'Girintiyi Azalt', en: 'Decrease Indent', cmd: 'format.outdent', accel: 'CmdOrCtrl+Alt+[' },
    ],
  },
  {
    tr: 'Araçlar', en: 'Tools', items: [
      { tr: 'Sözcük Sayımı…', en: 'Word Count…', cmd: 'tools.wordCount', accel: 'CmdOrCtrl+Shift+G' },
      SEP,
      { tr: 'Makrolar…', en: 'Macros…', cmd: 'tools.macros', accel: 'Alt+F8' },
      { tr: 'Visual Basic Düzenleyicisi', en: 'Visual Basic Editor', cmd: 'tools.vbe', accel: 'Alt+F11' },
      { tr: 'Şablonlar ve Eklentiler…', en: 'Templates and Add-ins…', cmd: 'tools.templates' },
      { tr: 'Makro Güvenliği…', en: 'Macro Security…', cmd: 'tools.trust' },
      SEP,
      { tr: 'Seçenekler…', en: 'Options…', cmd: 'tools.options' },
    ],
  },
  {
    tr: 'Pencere', en: 'Window', role: 'windowMenu', items: [
      { tr: 'Simge Durumuna Küçült', en: 'Minimize', role: 'minimize', accel: 'CmdOrCtrl+M' },
      { tr: 'Yakınlaştır', en: 'Zoom', role: 'zoom' },
      SEP,
      { tr: 'Sonraki Belge', en: 'Next Document', cmd: 'window.next', accel: 'CmdOrCtrl+`' },
    ],
  },
  {
    tr: 'Yardım', en: 'Help', role: 'help', items: [
      { tr: 'NewWord Hakkında', en: 'About NewWord', cmd: 'help.about' },
      { tr: 'Makro Uyumluluğu', en: 'Macro Compatibility', cmd: 'help.compat' },
    ],
  },
];
