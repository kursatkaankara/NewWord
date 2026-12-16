/** The ribbon (Word's tabbed toolbar): Home, Insert, Layout, References, Review, View, Developer. */
import { t, getLang } from './i18n';
import { icon } from './icons';
import type { UI } from './ui';
import { BUILTIN_LOCAL_NAMES } from '../../core/model/styles';

export interface RibbonState {
  hasDoc: boolean;
  font?: string; size?: number; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; sup?: boolean; sub?: boolean;
  align?: string; styleId?: string; list?: 'bullet' | 'number' | null; marks?: boolean; mode?: string; nav?: boolean; canUndo?: boolean;
}

export const FONTS = ['Aptos', 'Calibri', 'Calibri Light', 'Cambria', 'Arial', 'Arial Black', 'Avenir', 'Avenir Next', 'Baskerville', 'Book Antiqua', 'Century Gothic',
  'Comic Sans MS', 'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Didot', 'Franklin Gothic', 'Futura', 'Garamond', 'Georgia', 'Gill Sans', 'Helvetica',
  'Helvetica Neue', 'Hoefler Text', 'Impact', 'Lucida Grande', 'Menlo', 'Monaco', 'Optima', 'Palatino', 'Palatino Linotype', 'Rockwell', 'Segoe UI', 'Symbol',
  'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana', 'Wingdings'];
export const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const COLORS = ['000000', '404040', '7F7F7F', 'BFBFBF', 'FFFFFF', 'C00000', 'FF0000', 'FFC000', 'FFFF00', '92D050', '00B050', '00B0F0', '0070C0', '002060', '7030A0',
  '1F3864', '2F5496', 'C55A11', '833C0B', '375623', '806000', '44546A', '5B9BD5', 'ED7D31', '70AD47'];
const HIGHLIGHTS: [string, string][] = [['yellow', '#ffff00'], ['green', '#00ff00'], ['cyan', '#00ffff'], ['magenta', '#ff00ff'], ['blue', '#0000ff'], ['red', '#ff0000'],
  ['darkBlue', '#000080'], ['darkCyan', '#008080'], ['darkGreen', '#008000'], ['darkMagenta', '#800080'], ['darkRed', '#800000'], ['darkYellow', '#808000'],
  ['darkGray', '#808080'], ['lightGray', '#c0c0c0'], ['black', '#000000']];

type Item = HTMLElement;

export class Ribbon {
  el: HTMLElement;
  private tabs = new Map<string, HTMLElement>();
  private panels = new Map<string, HTMLElement>();
  private current = 'home';
  private toggles: { el: HTMLElement; test: (s: RibbonState) => boolean }[] = [];
  private fontInput!: HTMLInputElement;
  private sizeInput!: HTMLInputElement;
  private gallery!: HTMLElement;
  private lastStyles = '';
  private popup: HTMLElement | null = null;
  private lastColor = 'FF0000';
  private lastHighlight = 'yellow';

  constructor(private ui: UI) {
    this.el = document.createElement('div');
    this.el.className = 'ribbon';
    const tabBar = document.createElement('div');
    tabBar.className = 'ribbon-tabs';
    const body = document.createElement('div');
    body.className = 'ribbon-body';
    this.el.append(tabBar, body);

    const fileTab = document.createElement('button');
    fileTab.className = 'rtab file-tab';
    fileTab.textContent = t('tab.file');
    fileTab.addEventListener('mousedown', (e) => { e.preventDefault(); this.fileMenu(fileTab); });
    tabBar.append(fileTab);

    const defs: [string, () => HTMLElement[]][] = [
      ['home', () => this.home()], ['insert', () => this.insert()], ['layout', () => this.layout()], ['references', () => this.references()],
      ['review', () => this.review()], ['view', () => this.view()], ['developer', () => this.developer()],
    ];
    for (const [id, build] of defs) {
      const b = document.createElement('button');
      b.className = 'rtab';
      b.textContent = t('tab.' + id);
      b.addEventListener('mousedown', (e) => { e.preventDefault(); this.select(id); });
      tabBar.append(b);
      this.tabs.set(id, b);
      const panel = document.createElement('div');
      panel.className = 'ribbon-panel';
      panel.append(...build());
      body.append(panel);
      this.panels.set(id, panel);
    }
    this.select('home');
    // keep the editor's selection: ribbon buttons never take the focus
    this.el.addEventListener('mousedown', (e) => {
      const tgt = e.target as HTMLElement;
      if (tgt.closest('input, select, textarea')) return;
      e.preventDefault();
    });
    this.el.addEventListener('click', (e) => {
      const b = (e.target as HTMLElement).closest('[data-cmd]') as HTMLElement | null;
      if (b && !b.classList.contains('disabled')) { this.closePopup(); this.ui.command(b.dataset.cmd!); }
    });
    document.addEventListener('mousedown', (e) => { if (this.popup && !this.popup.contains(e.target as Node) && !(e.target as HTMLElement).closest('.rdrop')) this.closePopup(); });
    window.addEventListener('blur', () => this.closePopup());
  }

  select(id: string) {
    this.current = id;
    for (const [k, b] of this.tabs) b.classList.toggle('active', k === id);
    for (const [k, p] of this.panels) p.hidden = k !== id;
  }

  // ------------------------------------------------------------------ building blocks

  private group(labelKey: string, ...items: (Item | Item[])[]): HTMLElement {
    const g = document.createElement('div');
    g.className = 'rgroup';
    const body = document.createElement('div');
    body.className = 'rgroup-items';
    for (const it of items) Array.isArray(it) ? body.append(...it) : body.append(it);
    const label = document.createElement('div');
    label.className = 'rgroup-label';
    label.textContent = t(labelKey);
    g.append(body, label);
    return g;
  }

  private big(cmd: string, ic: string, labelKey: string, toggle?: (s: RibbonState) => boolean): Item {
    const b = document.createElement('button');
    b.className = 'rbig';
    b.dataset.cmd = cmd;
    b.innerHTML = `${icon(ic, 28)}<span>${t(labelKey)}</span>`;
    b.title = t(labelKey);
    if (toggle) this.toggles.push({ el: b, test: toggle });
    return b;
  }

  private small(cmd: string, ic: string, labelKey: string, withLabel = false, toggle?: (s: RibbonState) => boolean): Item {
    const b = document.createElement('button');
    b.className = 'rsmall' + (withLabel ? ' labeled' : '');
    b.dataset.cmd = cmd;
    b.innerHTML = icon(ic, 16) + (withLabel ? `<span>${t(labelKey)}</span>` : '');
    b.title = t(labelKey);
    if (toggle) this.toggles.push({ el: b, test: toggle });
    return b;
  }

  private letter(cmd: string, html: string, labelKey: string, toggle: (s: RibbonState) => boolean): Item {
    const b = document.createElement('button');
    b.className = 'rsmall rletter';
    b.dataset.cmd = cmd;
    b.innerHTML = html;
    b.title = t(labelKey);
    this.toggles.push({ el: b, test: toggle });
    return b;
  }

  private col(...items: Item[]): Item {
    const c = document.createElement('div');
    c.className = 'rcol';
    c.append(...items);
    return c;
  }
  private row(...items: Item[]): Item {
    const c = document.createElement('div');
    c.className = 'rrow';
    c.append(...items);
    return c;
  }

  /** A button that opens a drop-down (menu, palette, grid…). */
  private drop(ic: string, labelKey: string, build: () => HTMLElement, big = false, withLabel = false): Item {
    const b = document.createElement('button');
    b.className = (big ? 'rbig' : 'rsmall' + (withLabel ? ' labeled' : '')) + ' rdrop';
    b.innerHTML = big ? `${icon(ic, 28)}<span>${t(labelKey)} ▾</span>` : `${icon(ic, 16)}${withLabel ? `<span>${t(labelKey)}</span>` : ''}<span class="caret">▾</span>`;
    b.title = t(labelKey);
    b.addEventListener('mousedown', (e) => { e.preventDefault(); e.stopPropagation(); this.openPopup(b, build()); });
    return b;
  }

  private menu(items: ([string, string] | null)[]): HTMLElement {
    const m = document.createElement('div');
    m.className = 'rmenu';
    for (const it of items) {
      if (!it) { m.append(Object.assign(document.createElement('hr'))); continue; }
      const [label, cmd] = it;
      const b = document.createElement('button');
      b.dataset.cmd = cmd;
      b.textContent = label;
      m.append(b);
    }
    return m;
  }

  openPopup(anchor: HTMLElement, content: HTMLElement) {
    this.closePopup();
    const p = document.createElement('div');
    p.className = 'rpopup';
    p.append(content);
    document.body.append(p);
    const r = anchor.getBoundingClientRect();
    p.style.left = `${Math.min(r.left, window.innerWidth - p.offsetWidth - 8)}px`;
    p.style.top = `${r.bottom + 2}px`;
    p.addEventListener('mousedown', (e) => { if (!(e.target as HTMLElement).closest('input')) e.preventDefault(); });
    p.addEventListener('click', (e) => {
      const b = (e.target as HTMLElement).closest('[data-cmd]') as HTMLElement | null;
      if (b) { this.closePopup(); this.ui.command(b.dataset.cmd!); }
    });
    this.popup = p;
  }
  closePopup() { this.popup?.remove(); this.popup = null; }

  private palette(prefix: string, colors: string[], auto?: string): HTMLElement {
    const box = document.createElement('div');
    box.className = 'rpalette';
    if (auto) {
      const a = document.createElement('button');
      a.className = 'pal-auto';
      a.dataset.cmd = `${prefix}:${auto}`;
      a.textContent = auto === 'auto' ? (getLang() === 'tr' ? 'Otomatik' : 'Automatic') : (getLang() === 'tr' ? 'Renk Yok' : 'No Color');
      box.append(a);
    }
    const grid = document.createElement('div');
    grid.className = 'pal-grid';
    for (const c of colors) {
      const b = document.createElement('button');
      b.className = 'swatch';
      b.style.background = '#' + c;
      b.dataset.cmd = `${prefix}:${c}`;
      b.title = '#' + c;
      grid.append(b);
    }
    box.append(grid);
    return box;
  }

  // ------------------------------------------------------------------ tabs

  private fileMenu(anchor: HTMLElement) {
    const tr = getLang() === 'tr';
    this.openPopup(anchor, this.menu([
      [tr ? 'Yeni Belge' : 'New Document', 'file.new'], [tr ? 'Şablondan Yeni…' : 'New from Template…', 'file.newFromTemplate'], [tr ? 'Aç…' : 'Open…', 'file.open'], null,
      [tr ? 'Kaydet' : 'Save', 'file.save'], [tr ? 'Farklı Kaydet…' : 'Save As…', 'file.saveAs'], [tr ? 'PDF Olarak Dışa Aktar…' : 'Export as PDF…', 'file.exportPdf'], null,
      [tr ? 'Yazdır…' : 'Print…', 'file.print'], [tr ? 'Belge Özellikleri…' : 'Properties…', 'file.properties'], null,
      [tr ? 'Kapat' : 'Close', 'file.close'], [tr ? 'Seçenekler…' : 'Options…', 'tools.options'],
    ]));
  }

  private home(): HTMLElement[] {
    const tr = getLang() === 'tr';
    const fontInput = document.createElement('input');
    fontInput.className = 'rfont';
    fontInput.setAttribute('list', 'nw-fonts');
    fontInput.title = t('font');
    const dl = document.createElement('datalist');
    dl.id = 'nw-fonts';
    for (const f of FONTS) { const o = document.createElement('option'); o.value = f; dl.append(o); }
    document.body.append(dl);
    fontInput.addEventListener('change', () => { this.ui.command('format.fontName:' + fontInput.value); this.ui.active?.focus(); });
    fontInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') { (e.target as HTMLInputElement).blur(); } });
    this.fontInput = fontInput;
    const sizeInput = document.createElement('input');
    sizeInput.className = 'rsize';
    sizeInput.setAttribute('list', 'nw-sizes');
    sizeInput.title = t('size');
    const sl = document.createElement('datalist');
    sl.id = 'nw-sizes';
    for (const s of SIZES) { const o = document.createElement('option'); o.value = String(s); sl.append(o); }
    document.body.append(sl);
    sizeInput.addEventListener('change', () => { this.ui.command('format.fontSize:' + sizeInput.value.replace(',', '.')); this.ui.active?.focus(); });
    sizeInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') (e.target as HTMLInputElement).blur(); });
    this.sizeInput = sizeInput;

    const colorBtn = document.createElement('div');
    colorBtn.className = 'rsplit';
    const cMain = document.createElement('button');
    cMain.className = 'rsmall';
    cMain.title = t('btn.color');
    cMain.innerHTML = `<span class="color-a">A<i style="background:#${this.lastColor}"></i></span>`;
    cMain.addEventListener('click', () => this.ui.command('format.color:' + this.lastColor));
    const cDrop = document.createElement('button');
    cDrop.className = 'rsmall rdrop caret-only';
    cDrop.innerHTML = '▾';
    cDrop.addEventListener('mousedown', (e) => {
      e.preventDefault(); e.stopPropagation();
      const pal = this.palette('format.color', COLORS, 'auto');
      pal.addEventListener('click', (ev) => { const c = (ev.target as HTMLElement).closest('[data-cmd]') as HTMLElement | null; if (c) { const v = c.dataset.cmd!.split(':')[1]; if (v !== 'auto') { this.lastColor = v; (cMain.querySelector('i') as HTMLElement).style.background = '#' + v; } } }, true);
      this.openPopup(cDrop, pal);
    });
    colorBtn.append(cMain, cDrop);

    const hlBtn = document.createElement('div');
    hlBtn.className = 'rsplit';
    const hMain = document.createElement('button');
    hMain.className = 'rsmall';
    hMain.title = t('btn.highlight');
    hMain.innerHTML = `${icon('highlight', 16)}<i class="hl-bar" style="background:#ffff00"></i>`;
    hMain.addEventListener('click', () => this.ui.command('format.highlight:' + this.lastHighlight));
    const hDrop = document.createElement('button');
    hDrop.className = 'rsmall rdrop caret-only';
    hDrop.innerHTML = '▾';
    hDrop.addEventListener('mousedown', (e) => {
      e.preventDefault(); e.stopPropagation();
      const box = document.createElement('div');
      box.className = 'rpalette';
      const grid = document.createElement('div');
      grid.className = 'pal-grid';
      for (const [name, css] of HIGHLIGHTS) {
        const b = document.createElement('button');
        b.className = 'swatch';
        b.style.background = css;
        b.dataset.cmd = 'format.highlight:' + name;
        b.addEventListener('click', () => { this.lastHighlight = name; (hMain.querySelector('.hl-bar') as HTMLElement).style.background = css; });
        grid.append(b);
      }
      const none = document.createElement('button');
      none.className = 'pal-auto';
      none.dataset.cmd = 'format.highlight:none';
      none.textContent = getLang() === 'tr' ? 'Renk Yok' : 'No Color';
      box.append(grid, none);
      this.openPopup(hDrop, box);
    });
    hlBtn.append(hMain, hDrop);

    const lineSpacing = this.drop('lineSpacing', 'btn.lineSpacing', () => this.menu([
      ['1,0', 'format.lineSpacing:1'], ['1,15', 'format.lineSpacing:1.15'], ['1,5', 'format.lineSpacing:1.5'], ['2,0', 'format.lineSpacing:2'], ['2,5', 'format.lineSpacing:2.5'], ['3,0', 'format.lineSpacing:3'], null,
      [getLang() === 'tr' ? 'Paragraftan Önce Boşluk Ekle/Kaldır' : 'Toggle Space Before Paragraph', 'format.toggleSpaceBefore'],
      [getLang() === 'tr' ? 'Paragraftan Sonra Boşluk Ekle/Kaldır' : 'Toggle Space After Paragraph', 'format.toggleSpaceAfter'], null,
      [getLang() === 'tr' ? 'Satır Aralığı Seçenekleri…' : 'Line Spacing Options…', 'format.paragraph'],
    ]));

    const gallery = document.createElement('div');
    gallery.className = 'rgallery';
    this.gallery = gallery;
    const styleMore = document.createElement('button');
    styleMore.className = 'rsmall gallery-more';
    styleMore.dataset.cmd = 'format.styles';
    styleMore.title = t('btn.styles');
    styleMore.innerHTML = icon('styles', 16);

    return [
      this.group('grp.clipboard', this.big('edit.paste', 'paste', 'btn.paste'), this.col(this.small('edit.cut', 'cut', 'btn.cut', true), this.small('edit.copy', 'copy', 'btn.copy', true), this.small('edit.copyFormat', 'painter', 'btn.formatPainter', true))),
      this.group('grp.font',
        this.col(
          this.row(fontInput, sizeInput, this.small('format.grow', 'grow', 'btn.grow'), this.small('format.shrink', 'shrink', 'btn.shrink'), this.small('format.clear', 'clear', 'btn.clear')),
          this.row(
            this.letter('format.bold', `<b>${tr ? 'K' : 'B'}</b>`, 'btn.bold', (s) => !!s.bold),
            this.letter('format.italic', `<i style="font-family:Georgia">${tr ? 'T' : 'I'}</i>`, 'btn.italic', (s) => !!s.italic),
            this.letter('format.underline', `<u>${tr ? 'A' : 'U'}</u>`, 'btn.underline', (s) => !!s.underline),
            this.letter('format.strike', '<s>abc</s>', 'btn.strike', (s) => !!s.strike),
            this.letter('format.subscript', 'x<sub>2</sub>', 'btn.sub', (s) => !!s.sub),
            this.letter('format.superscript', 'x<sup>2</sup>', 'btn.sup', (s) => !!s.sup),
            hlBtn, colorBtn,
          ),
        )),
      this.group('grp.paragraph',
        this.col(
          this.row(this.small('format.bullets', 'bullets', 'btn.bullets', false, (s) => s.list === 'bullet'), this.small('format.numbering', 'numbering', 'btn.numbering', false, (s) => s.list === 'number'),
            this.small('format.multilevel', 'multilevel', 'btn.multilevel'), this.small('format.outdent', 'outdent', 'btn.outdent'), this.small('format.indent', 'indent', 'btn.indent'),
            this.small('view.marks', 'pilcrow', 'btn.marks', false, (s) => !!s.marks)),
          this.row(this.small('format.alignLeft', 'alignLeft', 'btn.alignLeft', false, (s) => s.align === 'left' || s.align === 'start'), this.small('format.alignCenter', 'center', 'btn.center', false, (s) => s.align === 'center'),
            this.small('format.alignRight', 'alignRight', 'btn.alignRight', false, (s) => s.align === 'right' || s.align === 'end'), this.small('format.alignJustify', 'justify', 'btn.justify', false, (s) => s.align === 'justify' || s.align === 'both'),
            lineSpacing, this.drop('shading', 'btn.shading', () => this.palette('format.shading', COLORS, 'none'))),
        )),
      this.group('grp.styles', gallery, styleMore),
      this.group('grp.editing', this.col(this.small('edit.find', 'find', 'btn.find', true), this.small('edit.replace', 'replace', 'btn.replace', true), this.small('edit.selectAll', 'select', 'btn.selectAll', true))),
    ];
  }

  private tableGrid(): HTMLElement {
    const box = document.createElement('div');
    box.className = 'table-grid';
    const label = document.createElement('div');
    label.className = 'tg-label';
    label.textContent = t('btn.table');
    const grid = document.createElement('div');
    grid.className = 'tg-cells';
    const R = 8, C = 10;
    for (let r = 1; r <= R; r++) for (let c = 1; c <= C; c++) {
      const cell = document.createElement('div');
      cell.className = 'tg-cell';
      cell.dataset.r = String(r); cell.dataset.c = String(c);
      cell.dataset.cmd = `insert.tableGrid:${r}x${c}`;
      grid.append(cell);
    }
    grid.addEventListener('mouseover', (e) => {
      const tgt = (e.target as HTMLElement).closest('.tg-cell') as HTMLElement | null;
      if (!tgt) return;
      const r = +tgt.dataset.r!, c = +tgt.dataset.c!;
      for (const x of Array.from(grid.children) as HTMLElement[]) x.classList.toggle('on', +x.dataset.r! <= r && +x.dataset.c! <= c);
      label.textContent = `${c}x${r} ${t('btn.table')}`;
    });
    const more = this.menu([[getLang() === 'tr' ? 'Tablo Ekle…' : 'Insert Table…', 'insert.table']]);
    box.append(label, grid, more);
    return box;
  }

  private insert(): HTMLElement[] {
    const tr = getLang() === 'tr';
    return [
      this.group('grp.pages', this.big('insert.blankPage', 'page', 'btn.blankPage'), this.big('insert.pageBreak', 'pageBreak', 'btn.pageBreak')),
      this.group('grp.tables', this.drop('table', 'btn.table', () => this.tableGrid(), true)),
      this.group('grp.illustrations', this.big('insert.image', 'picture', 'btn.picture')),
      this.group('grp.links', this.big('insert.link', 'link', 'btn.link'), this.big('insert.bookmark', 'bookmark', 'btn.bookmark')),
      this.group('grp.headerFooter', this.big('insert.header', 'header', 'btn.header'), this.big('insert.footer', 'footer', 'btn.footer'),
        this.drop('pageNumber', 'btn.pageNumber', () => this.menu([
          [tr ? 'Sayfanın Üstü (ortada)' : 'Top of Page (center)', 'insert.pageNumber:header-center'], [tr ? 'Sayfanın Altı (ortada)' : 'Bottom of Page (center)', 'insert.pageNumber:footer-center'],
          [tr ? 'Sayfanın Altı (sağda)' : 'Bottom of Page (right)', 'insert.pageNumber:footer-right'], [tr ? 'Geçerli Konum' : 'Current Position', 'insert.pageNumber:here'],
          [tr ? '"Sayfa X / Y" (altta)' : '"Page X of Y" (bottom)', 'insert.pageNumber:footer-xofy'],
        ]), true)),
      this.group('grp.text', this.col(this.small('insert.date', 'date', 'btn.date', true), this.small('insert.field', 'field', 'btn.field', true), this.small('insert.file', 'file', 'btn.textFromFile', true))),
      this.group('grp.symbols', this.big('insert.symbol', 'symbol', 'btn.symbol')),
    ];
  }

  private layout(): HTMLElement[] {
    const tr = getLang() === 'tr';
    return [
      this.group('grp.pageSetup',
        this.drop('margins', 'btn.margins', () => this.menu([
          [`${t('margins.normal')} — 2,5 cm`, 'layout.margins:normal'], [`${t('margins.narrow')} — 1,27 cm`, 'layout.margins:narrow'], [`${t('margins.moderate')} — 2,54 / 1,91 cm`, 'layout.margins:moderate'],
          [`${t('margins.wide')} — 2,54 / 5,08 cm`, 'layout.margins:wide'], [`${t('margins.office')} — 2,54 / 3,17 cm`, 'layout.margins:office'], null, [tr ? 'Özel Kenar Boşlukları…' : 'Custom Margins…', 'layout.pageSetup'],
        ]), true),
        this.drop('orientation', 'btn.orientation', () => this.menu([[t('btn.portrait'), 'layout.orientation:portrait'], [t('btn.landscape'), 'layout.orientation:landscape']]), true),
        this.drop('size', 'btn.size', () => this.menu([['A4 (21 × 29,7 cm)', 'layout.size:A4'], ['Letter (21,59 × 27,94 cm)', 'layout.size:Letter'], ['Legal (21,59 × 35,56 cm)', 'layout.size:Legal'],
          ['A5 (14,8 × 21 cm)', 'layout.size:A5'], ['A3 (29,7 × 42 cm)', 'layout.size:A3'], ['B5 (18,2 × 25,7 cm)', 'layout.size:B5'], ['Executive', 'layout.size:Executive'], null, [tr ? 'Diğer Kağıt Boyutları…' : 'More Paper Sizes…', 'layout.pageSetup']]), true),
        this.drop('breaks', 'btn.breaks', () => this.menu([[tr ? 'Sayfa' : 'Page', 'insert.pageBreak'], [tr ? 'Sütun' : 'Column', 'insert.columnBreak'], [tr ? 'Metin Kaydırma' : 'Text Wrapping', 'insert.lineBreak'], null,
          [tr ? 'Bölüm Sonu: Sonraki Sayfa' : 'Section Break: Next Page', 'insert.sectionBreak'], [tr ? 'Bölüm Sonu: Sürekli' : 'Section Break: Continuous', 'insert.sectionBreak:continuous']]), true),
        this.big('layout.pageSetup', 'margins', 'btn.pageSetup')),
      this.group('grp.indent', this.col(this.small('format.indent', 'indent', 'btn.indent', true), this.small('format.outdent', 'outdent', 'btn.outdent', true))),
      this.group('grp.spacing', this.col(this.small('format.toggleSpaceBefore', 'lineSpacing', 'para.before', true), this.small('format.toggleSpaceAfter', 'lineSpacing', 'para.after', true), this.small('format.paragraph', 'lineSpacing', 'para.title', true))),
    ];
  }

  private references(): HTMLElement[] {
    return [
      this.group('grp.toc', this.big('insert.toc', 'toc', 'btn.toc'), this.small('fields.updateToc', 'refresh', 'btn.updateToc', true)),
      this.group('grp.footnotes', this.big('insert.footnote', 'footnote', 'btn.footnote'), this.small('insert.endnote', 'endnote', 'btn.endnote', true)),
      this.group('grp.fields', this.big('fields.update', 'refresh', 'btn.updateFields')),
    ];
  }

  private review(): HTMLElement[] {
    const tr = getLang() === 'tr';
    return [
      this.group('grp.proofing', this.big('tools.wordCount', 'wordCount', 'btn.wordCount')),
      this.group('grp.language', this.drop('language', 'btn.language', () => this.menu([[tr ? 'Arayüz: Türkçe' : 'Interface: Turkish', 'tools.lang:tr'], [tr ? 'Arayüz: İngilizce' : 'Interface: English', 'tools.lang:en']]), true)),
      this.group('btn.properties', this.big('file.properties', 'props', 'btn.properties')),
    ];
  }

  private view(): HTMLElement[] {
    return [
      this.group('grp.views', this.big('view.print', 'printLayout', 'btn.printLayout', (s) => s.mode === 'print'), this.big('view.web', 'web', 'btn.webLayout', (s) => s.mode === 'web'), this.big('view.draft', 'draft', 'btn.draft', (s) => s.mode === 'draft')),
      this.group('grp.show', this.col(this.small('view.nav', 'nav', 'btn.nav', true, (s) => !!s.nav), this.small('view.marks', 'pilcrow', 'btn.marks', true, (s) => !!s.marks))),
      this.group('grp.zoom', this.big('view.zoomDialog', 'zoom', 'btn.zoom'), this.big('view.zoom100', 'find', 'btn.zoom100'), this.col(this.small('view.onePage', 'onePage', 'btn.onePage', true), this.small('view.pageWidth', 'pageWidth', 'btn.pageWidth', true))),
      this.group('grp.macros', this.big('tools.macros', 'macros', 'btn.macros')),
    ];
  }

  private developer(): HTMLElement[] {
    return [
      this.group('grp.code', this.big('tools.vbe', 'vbe', 'btn.vbe'), this.big('tools.macros', 'macros', 'btn.macros'), this.small('tools.trust', 'shield', 'btn.macroSecurity', true)),
      this.group('grp.templates', this.big('tools.templates', 'template', 'btn.docTemplate')),
    ];
  }

  // ------------------------------------------------------------------ state

  update(s: RibbonState) {
    for (const tg of this.toggles) tg.el.classList.toggle('on', s.hasDoc && tg.test(s));
    for (const b of Array.from(this.el.querySelectorAll('[data-cmd]')) as HTMLElement[]) {
      const needsDoc = !/^(file\.(new|open|newFromTemplate)|tools\.(options|trust|lang)|help\.)/.test(b.dataset.cmd!);
      b.classList.toggle('disabled', needsDoc && !s.hasDoc);
    }
    if (document.activeElement !== this.fontInput) this.fontInput.value = s.font ?? '';
    if (document.activeElement !== this.sizeInput) this.sizeInput.value = s.size != null ? String(s.size).replace('.', getLang() === 'tr' ? ',' : '.') : '';
    this.updateGallery(s);
  }

  private updateGallery(s: RibbonState) {
    const v = this.ui.active;
    const gal = this.gallery;
    if (!v) { gal.innerHTML = ''; this.lastStyles = ''; return; }
    const styles = v.ctx.wd.styles;
    const quick = [...styles.styles.values()].filter((x) => (x.type === 'paragraph' || x.type === 'character') && x.quick && !x.hidden)
      .sort((a, b) => (a.uiPriority ?? 99) - (b.uiPriority ?? 99)).slice(0, 14);
    const list = quick.length ? quick : [...styles.styles.values()].filter((x) => x.type === 'paragraph').slice(0, 10);
    const key = v.id + '|' + list.map((x) => x.id).join(',') + '|' + v.css.length;
    if (key !== this.lastStyles) {
      this.lastStyles = key;
      gal.innerHTML = '';
      gal.className = `rgallery ${v.scopeClass}`;
      for (const st of list) {
        const b = document.createElement('button');
        b.className = 'gal-item';
        b.dataset.cmd = 'style:' + st.id;
        b.dataset.sid = st.id;
        const local = BUILTIN_LOCAL_NAMES[st.name.toLowerCase()];
        const label = local ? local[getLang()] : st.name;
        const prev = document.createElement(st.type === 'paragraph' ? 'p' : 'span');
        if (st.type === 'paragraph') prev.setAttribute('data-style', st.id);
        else prev.setAttribute('data-cstyle', st.id);
        prev.textContent = 'AaBbÇç';
        const box = document.createElement('div');
        box.className = 'gal-prev';
        box.append(prev);
        const cap = document.createElement('small');
        cap.textContent = label;
        b.title = label;
        b.append(box, cap);
        gal.append(b);
      }
    }
    for (const b of Array.from(gal.children) as HTMLElement[]) b.classList.toggle('on', b.dataset.sid === s.styleId);
  }
}
