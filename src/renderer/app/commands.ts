/**
 * Menu, ribbon and keyboard commands. Formatting goes through the Word object model
 * (Selection.Font.Bold = wdToggle …) so buttons behave exactly like the same VBA code.
 */
import * as fs from 'node:fs';
import * as path from 'node:path';
import { TextSelection } from 'prosemirror-state';
import { undo, redo } from 'prosemirror-history';
import { addRowBefore, addRowAfter, addColumnBefore, addColumnAfter, deleteRow, deleteColumn, deleteTable, mergeCells, splitCell } from 'prosemirror-tables';
import { undo as cmUndo, redo as cmRedo } from '@codemirror/commands';
import { schema } from '../../core/model/schema';
import { PAGE_SIZES } from '../../core/model/document';
import { effectiveNum } from '../../core/om/collections';
import { omGet, omLet, omCall } from './omx';
import { send, sendSync } from './ipc';
import { t, getLang } from './i18n';
import type { UI } from './ui';
import type { DocView } from './docview';

const HIGHLIGHT_INDEX: Record<string, number> = {
  none: 0, black: 1, blue: 2, cyan: 3, green: 4, magenta: 5, red: 6, yellow: 7, white: 8, darkBlue: 9, darkCyan: 10, darkGreen: 11,
  darkMagenta: 12, darkRed: 13, darkYellow: 14, lightGray: 16, darkGray: 15,
};
const MARGINS: Record<string, [number, number, number, number]> = { // top, bottom, left, right (twips)
  normal: [1417, 1417, 1417, 1417], narrow: [720, 720, 720, 720], moderate: [1440, 1440, 1080, 1080], wide: [1440, 1440, 2880, 2880], office: [1440, 1440, 1800, 1800],
};
const WD_TOGGLE = 9999998;

const hexToWdColor = (hex: string) => { const n = parseInt(hex, 16); return ((n >> 16) & 255) + (((n >> 8) & 255) << 8) + ((n & 255) << 16); };

export function runCommand(ui: UI, full: string) {
  const i = full.indexOf(':');
  const cmd = i < 0 ? full : full.slice(0, i);
  const arg = i < 0 ? '' : full.slice(i + 1);
  const v = ui.active;
  const app = ui.app;
  const sel = () => omGet(app.appObj, 'Selection');
  const doc = () => app.docObj(v!.ctx);
  const need = () => { if (!v) throw new Error('no document'); return v; };

  switch (cmd) {
    // ---------------------------------------------------------------- file
    case 'file.new': ui.newDocument(); return;
    case 'file.newFromTemplate': ui.newFromTemplate(); return;
    case 'file.open': ui.openDialog(); return;
    case 'file.save': ui.save(); return;
    case 'file.saveAs': ui.saveAs(); return;
    case 'file.exportPdf': ui.exportPdfDialog(); return;
    case 'file.print': ui.printDocument(); return;
    case 'file.close': if (ui.vbe.isOpen) ui.vbe.close(); else ui.close(); return;
    case 'file.properties': need(); ui.dialogs.properties(v!); return;

    // ---------------------------------------------------------------- edit
    case 'edit.undo': case 'edit.redo': {
      const redoing = cmd === 'edit.redo';
      if (ui.vbe.isOpen && ui.vbe.editor) { (redoing ? cmRedo : cmUndo)(ui.vbe.editor); return; }
      const ae = document.activeElement as HTMLElement | null;
      if (ae && (ae.tagName === 'INPUT' || ae.tagName === 'TEXTAREA')) { document.execCommand(redoing ? 'redo' : 'undo'); return; }
      if (!v) return;
      (redoing ? redo : undo)(v.view.state, v.view.dispatch);
      v.focus();
      return;
    }
    case 'edit.cut': case 'edit.copy': case 'edit.paste': v?.focus(); send('edit-role', cmd.slice(5)); return;
    case 'edit.pasteText': {
      need();
      const text = sendSync<{ text: string }>('clipboard:read')?.text ?? '';
      if (text) (v!.view as any).pasteText ? (v!.view as any).pasteText(text) : v!.view.dispatch(v!.view.state.tr.insertText(text));
      return;
    }
    case 'edit.selectAll': need(); omCall(sel(), 'WholeStory'); v!.focus(); return;
    case 'edit.copyFormat': {
      need();
      omCall(sel(), 'CopyFormat');
      document.body.classList.add('painting');
      const dom = v!.view.dom;
      const done = () => {
        dom.removeEventListener('mouseup', done);
        setTimeout(() => {
          document.body.classList.remove('painting');
          ui.runSafely(() => omCall(omGet(app.appObj, 'Selection'), 'PasteFormat'));
          ui.scheduleRibbon();
        }, 0);
      };
      dom.addEventListener('mouseup', done);
      return;
    }
    case 'edit.find': need(); ui.dialogs.findReplace(v!, false); return;
    case 'edit.replace': need(); ui.dialogs.findReplace(v!, true); return;
    case 'edit.goto': need(); ui.dialogs.goTo(v!); return;
    case 'goto.bookmark': {
      need();
      const b = v!.ctx.wd.bookmarks.find((x) => x.name.toLowerCase() === arg.toLowerCase());
      if (b) { v!.view.dispatch(v!.view.state.tr.setSelection(TextSelection.create(v!.view.state.doc, b.from, b.to)).scrollIntoView()); v!.focus(); }
      return;
    }

    // ---------------------------------------------------------------- view
    case 'view.print': case 'view.web': case 'view.draft':
      need(); v!.setMode(cmd.slice(5) as any); ui.updateAll(); return;
    case 'view.marks': need(); v!.setShowMarks(!v!.showMarks); ui.scheduleRibbon(); return;
    case 'view.nav': ui.toggleNav(); return;
    case 'view.zoomIn': need(); ui.setZoom(Math.min(5, Math.round((v!.zoom + 0.1) * 10) / 10)); return;
    case 'view.zoomOut': need(); ui.setZoom(Math.max(0.1, Math.round((v!.zoom - 0.1) * 10) / 10)); return;
    case 'view.zoom100': ui.setZoom(1); return;
    case 'view.zoomDialog': need(); ui.dialogs.zoom(v!); return;
    case 'view.onePage': need(); v!.fitZoom('page'); ui.updateStatus(); return;
    case 'view.pageWidth': need(); v!.fitZoom('width'); ui.updateStatus(); return;

    // ---------------------------------------------------------------- insert
    case 'insert.pageBreak': need(); omCall(sel(), 'InsertBreak', [7]); return;
    case 'insert.columnBreak': need(); omCall(sel(), 'InsertBreak', [8]); return;
    case 'insert.lineBreak': need(); omCall(sel(), 'InsertBreak', [11]); return;
    case 'insert.sectionBreak': need(); omCall(sel(), 'InsertBreak', [arg === 'continuous' ? 3 : 2]); v!.applyStyles(true); return;
    case 'insert.blankPage': need(); omCall(sel(), 'InsertBreak', [7]); omCall(sel(), 'InsertBreak', [7]); omCall(sel(), 'MoveLeft', [1, 1]); return;
    case 'insert.table': need(); ui.dialogs.insertTable(v!); return;
    case 'insert.tableGrid': {
      need();
      const [r, c] = arg.split('x').map(Number);
      insertTable(ui, v!, r, c);
      return;
    }
    case 'insert.image': need(); insertImage(ui, v!); return;
    case 'insert.link': need(); ui.dialogs.hyperlink(v!); return;
    case 'insert.bookmark': need(); ui.dialogs.bookmark(v!); return;
    case 'insert.header': need(); ui.dialogs.headerFooter(v!, 'header', v!.currentPage()); return;
    case 'insert.footer': need(); ui.dialogs.headerFooter(v!, 'footer', v!.currentPage()); return;
    case 'insert.pageNumber': need(); insertPageNumber(ui, v!, arg || 'footer-center'); return;
    case 'insert.date': need(); ui.dialogs.dateTime(v!); return;
    case 'insert.field': need(); ui.dialogs.field(v!); return;
    case 'insert.symbol': need(); ui.dialogs.symbol(v!); return;
    case 'insert.footnote': case 'insert.endnote': {
      need();
      const coll = cmd === 'insert.footnote' ? 'Footnotes' : 'Endnotes';
      const note = omCall(doc(), `${coll}.Add`, [omGet(sel(), 'Range')]);
      v!.notesChanged();
      const id = findLastNoteId(v!, cmd === 'insert.footnote' ? 'footnote' : 'endnote');
      void note;
      if (id) ui.dialogs.noteEditor(v!, cmd === 'insert.footnote' ? 'footnote' : 'endnote', id);
      return;
    }
    case 'insert.toc': need(); insertToc(ui, v!); return;
    case 'insert.file': {
      need();
      const files = sendSync<string[] | null>('file-dialog', { kind: 'open', title: t('btn.textFromFile') });
      if (files?.length) omCall(sel(), 'InsertFile', [files[0]]);
      return;
    }

    // ---------------------------------------------------------------- character formatting
    case 'format.bold': need(); omLet(sel(), 'Font.Bold', WD_TOGGLE); return;
    case 'format.italic': need(); omLet(sel(), 'Font.Italic', WD_TOGGLE); return;
    case 'format.underline': { need(); const u = omGet(sel(), 'Font.Underline'); omLet(sel(), 'Font.Underline', u && u !== 9999999 ? 0 : 1); return; }
    case 'format.strike': need(); omLet(sel(), 'Font.StrikeThrough', WD_TOGGLE); return;
    case 'format.superscript': need(); omLet(sel(), 'Font.Superscript', WD_TOGGLE); return;
    case 'format.subscript': need(); omLet(sel(), 'Font.Subscript', WD_TOGGLE); return;
    case 'format.grow': need(); omCall(sel(), 'Font.Grow'); return;
    case 'format.shrink': need(); omCall(sel(), 'Font.Shrink'); return;
    case 'format.clear': need(); omCall(sel(), 'ClearFormatting'); return;
    case 'format.fontName': need(); if (arg.trim()) omLet(sel(), 'Font.Name', arg.trim()); v!.focus(); return;
    case 'format.fontSize': { need(); const n = parseFloat(arg); if (n >= 1 && n <= 1638) omLet(sel(), 'Font.Size', Math.round(n * 2) / 2); v!.focus(); return; }
    case 'format.color': need(); omLet(sel(), 'Font.Color', arg === 'auto' ? -16777216 : hexToWdColor(arg)); return;
    case 'format.highlight': need(); omLet(sel(), 'Range.HighlightColorIndex', HIGHLIGHT_INDEX[arg] ?? 7); return;
    case 'format.shading': {
      need();
      const color = arg === 'none' ? -16777216 : hexToWdColor(arg);
      if (v!.view.state.selection.empty) omLet(sel(), 'ParagraphFormat.Shading.BackgroundPatternColor', color);
      else omLet(sel(), 'Range.Shading.BackgroundPatternColor', color);
      return;
    }
    case 'format.font': need(); ui.dialogs.font(v!); return;
    case 'style': need(); applyStyle(ui, v!, arg); return;
    case 'format.styles': need(); ui.dialogs.styles(v!); return;

    // ---------------------------------------------------------------- paragraph formatting
    case 'format.alignLeft': need(); omLet(sel(), 'ParagraphFormat.Alignment', 0); return;
    case 'format.alignCenter': need(); omLet(sel(), 'ParagraphFormat.Alignment', 1); return;
    case 'format.alignRight': need(); omLet(sel(), 'ParagraphFormat.Alignment', 2); return;
    case 'format.alignJustify': need(); omLet(sel(), 'ParagraphFormat.Alignment', 3); return;
    case 'format.indent': case 'format.outdent': {
      need();
      const inList = !!effectiveNum(v!.ctx.wd, v!.view.state.selection.$from.parent).numId;
      if (inList) omCall(sel(), `Range.ListFormat.${cmd === 'format.indent' ? 'ListIndent' : 'ListOutdent'}`);
      else omCall(sel(), `Paragraphs.${cmd === 'format.indent' ? 'Indent' : 'Outdent'}`);
      return;
    }
    case 'format.bullets': case 'format.numbering': {
      need();
      const para = v!.view.state.selection.$from.parent;
      const num = effectiveNum(v!.ctx.wd, para);
      const isBullet = num.numId ? v!.ctx.wd.numbering.isBullet(num.numId, num.ilvl) : null;
      const want = cmd === 'format.bullets';
      if (num.numId && isBullet === want) omCall(sel(), 'Range.ListFormat.RemoveNumbers');
      else omCall(sel(), `Range.ListFormat.${want ? 'ApplyBulletDefault' : 'ApplyNumberDefault'}`);
      return;
    }
    case 'format.multilevel': need(); omCall(sel(), 'Range.ListFormat.ApplyOutlineNumberDefault'); return;
    case 'format.lineSpacing': {
      need();
      const n = parseFloat(arg);
      omLet(sel(), 'ParagraphFormat.LineSpacingRule', 5); // wdLineSpaceMultiple
      omLet(sel(), 'ParagraphFormat.LineSpacing', 12 * n);
      return;
    }
    case 'format.toggleSpaceBefore': { need(); const cur = omGet(sel(), 'ParagraphFormat.SpaceBefore'); omLet(sel(), 'ParagraphFormat.SpaceBefore', cur > 0 ? 0 : 12); return; }
    case 'format.toggleSpaceAfter': { need(); const cur = omGet(sel(), 'ParagraphFormat.SpaceAfter'); omLet(sel(), 'ParagraphFormat.SpaceAfter', cur > 0 ? 0 : 8); return; }
    case 'format.paragraph': need(); ui.dialogs.paragraph(v!); return;

    // ---------------------------------------------------------------- page layout
    case 'layout.pageSetup': need(); ui.dialogs.pageSetup(v!); return;
    case 'layout.margins': {
      need();
      const m = MARGINS[arg];
      if (!m) return;
      const sec = v!.ctx.wd.section;
      [sec.marginTop, sec.marginBottom, sec.marginLeft, sec.marginRight] = m;
      pageChanged(ui, v!);
      return;
    }
    case 'layout.orientation': {
      need();
      const sec = v!.ctx.wd.section;
      const land = arg === 'landscape';
      if ((sec.pageWidth > sec.pageHeight) !== land) {
        [sec.pageWidth, sec.pageHeight] = [sec.pageHeight, sec.pageWidth];
        [sec.marginTop, sec.marginBottom, sec.marginLeft, sec.marginRight] = [sec.marginLeft, sec.marginRight, sec.marginTop, sec.marginBottom];
      }
      sec.orientation = land ? 'landscape' : 'portrait';
      pageChanged(ui, v!);
      return;
    }
    case 'layout.size': {
      need();
      const sz = PAGE_SIZES[arg];
      if (!sz) return;
      const sec = v!.ctx.wd.section;
      const land = sec.pageWidth > sec.pageHeight;
      [sec.pageWidth, sec.pageHeight] = land ? [sz[1], sz[0]] : sz;
      pageChanged(ui, v!);
      return;
    }

    // ---------------------------------------------------------------- references
    case 'fields.update': need(); omCall(doc(), 'Fields.Update'); v!.redrawPages(); return;
    case 'fields.updateToc': need(); insertToc(ui, v!, true); return;

    // ---------------------------------------------------------------- tools
    case 'tools.wordCount': need(); ui.dialogs.wordCount(v!); return;
    case 'tools.macros': ui.dialogs.macros(); return;
    case 'tools.vbe': ui.vbe.open(); return;
    case 'tools.templates': need(); ui.dialogs.templates(v!); return;
    case 'tools.trust': ui.dialogs.trust(); return;
    case 'tools.options': ui.dialogs.options(); return;
    case 'tools.lang': ui.setLanguage(arg === 'en' ? 'en' : 'tr'); return;
    case 'window.next': {
      const order = app.windowOrder();
      if (order.length > 1) app.activate(order[order.length - 1]);
      return;
    }
    case 'help.about': ui.dialogs.message(t('about', ui.info.version), 'info', 'NewWord'); return;
    case 'help.compat': ui.dialogs.message(t('compat.text'), 'info', t('compat.title')); return;

    // ---------------------------------------------------------------- tables (context menu)
    case 'table.rowAbove': need(); addRowBefore(v!.view.state, v!.view.dispatch); return;
    case 'table.rowBelow': need(); addRowAfter(v!.view.state, v!.view.dispatch); return;
    case 'table.colLeft': need(); addColumnBefore(v!.view.state, v!.view.dispatch); return;
    case 'table.colRight': need(); addColumnAfter(v!.view.state, v!.view.dispatch); return;
    case 'table.deleteRow': need(); deleteRow(v!.view.state, v!.view.dispatch); return;
    case 'table.deleteCol': need(); deleteColumn(v!.view.state, v!.view.dispatch); return;
    case 'table.delete': need(); deleteTable(v!.view.state, v!.view.dispatch); return;
    case 'table.merge': need(); mergeCells(v!.view.state, v!.view.dispatch); return;
    case 'table.split': need(); splitCell(v!.view.state, v!.view.dispatch); return;
    case 'link.remove': {
      need();
      const { from, to, $from } = v!.view.state.selection;
      let a = from, b = to;
      if (from === to) {
        // the whole link around the cursor
        const link = $from.marks().find((m) => m.type === schema.marks.link);
        if (!link) return;
        const start = $from.start();
        a = from; b = from;
        while (a > start && v!.view.state.doc.rangeHasMark(a - 1, a, schema.marks.link)) a--;
        while (b < $from.end() && v!.view.state.doc.rangeHasMark(b, b + 1, schema.marks.link)) b++;
      }
      v!.view.dispatch(v!.view.state.tr.removeMark(a, b, schema.marks.link));
      return;
    }
    default:
      console.warn('Unknown command', full);
  }
}

function pageChanged(ui: UI, v: DocView) {
  v.ctx.saved = false;
  v.applyStyles(true);
  ui.windowChanged(v.ctx);
}

function applyStyle(ui: UI, v: DocView, id: string) {
  const st = v.ctx.wd.styles.get(id);
  if (!st) return;
  omLet(omGet(ui.app.appObj, 'Selection'), 'Style', st.name);
}

export function insertTable(ui: UI, v: DocView, rows: number, cols: number) {
  const sel = omGet(ui.app.appObj, 'Selection');
  omCall(ui.app.docObj(v.ctx), 'Tables.Add', [omGet(sel, 'Range'), Math.max(1, rows), Math.max(1, cols)], { DefaultTableBehavior: 1 });
  v.focus();
}

function insertImage(ui: UI, v: DocView) {
  const files = sendSync<string[] | null>('file-dialog', { kind: 'open', title: t('btn.picture'), nativeFilters: [{ name: getLang() === 'tr' ? 'Resimler' : 'Pictures', extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'svg', 'webp', 'tif', 'tiff', 'emf', 'wmf'] }] });
  if (!files?.length) return;
  const p = files[0];
  const ext = path.extname(p).slice(1).toLowerCase();
  const mime = ({ jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf' } as any)[ext] || 'image/png';
  const data = fs.readFileSync(p);
  const src = `data:${mime};base64,${data.toString('base64')}`;
  const img = new Image();
  const insert = (wPx: number, hPx: number) => {
    const sec = v.ctx.wd.section;
    const maxPt = (sec.pageWidth - sec.marginLeft - sec.marginRight) / 20;
    let w = wPx * 0.75, h = hPx * 0.75;
    if (w > maxPt) { h = (h * maxPt) / w; w = maxPt; }
    const node = schema.nodes.image.create({ src, width: Math.round(w * 100) / 100, height: Math.round(h * 100) / 100, name: path.basename(p), contentType: mime });
    v.view.dispatch(v.view.state.tr.replaceSelectionWith(node).scrollIntoView());
    v.focus();
  };
  img.onload = () => insert(img.naturalWidth || 200, img.naturalHeight || 150);
  img.onerror = () => insert(200, 150);
  img.src = src;
}

function insertPageNumber(ui: UI, v: DocView, where: string) {
  const field = (code: string) => schema.nodes.field.create({ code, result: '1' });
  if (where === 'here') {
    v.view.dispatch(v.view.state.tr.replaceSelectionWith(field('PAGE')).scrollIntoView());
    return;
  }
  const [kind, pos] = where.split('-') as ['header' | 'footer', string];
  const tr = getLang() === 'tr';
  const content = pos === 'xofy'
    ? [schema.text(tr ? 'Sayfa ' : 'Page '), field('PAGE'), schema.text(tr ? ' / ' : ' of '), field('NUMPAGES')]
    : [field('PAGE')];
  const align = pos === 'right' ? 'right' : 'center';
  const styleId = v.ctx.wd.styles.find(kind === 'header' ? 'header' : 'footer')?.id ?? null;
  const para = schema.nodes.paragraph.create({ align, styleId }, content);
  const story = v.ctx.story(`${kind}:default`);
  story.transact((trf) => {
    const d = trf.doc;
    const empty = d.childCount === 1 && d.firstChild!.content.size === 0;
    if (empty) trf.replaceWith(0, d.content.size, para);
    else trf.insert(d.content.size, para);
  });
  v.redrawPages();
}

function findLastNoteId(v: DocView, kind: 'footnote' | 'endnote'): string | null {
  const { from } = v.view.state.selection;
  let best: string | null = null, bestDist = Infinity;
  v.view.state.doc.descendants((n, pos) => {
    if (n.type.name === 'footnote_ref' && (n.attrs.kind === 'endnote') === (kind === 'endnote')) {
      const d = Math.abs(pos - from);
      if (d < bestDist) { bestDist = d; best = n.attrs.id; }
    }
    return true;
  });
  return best;
}

/** Table of contents from the Heading 1–3 paragraphs (text with page numbers). */
function insertToc(ui: UI, v: DocView, updateOnly = false) {
  const wd = v.ctx.wd;
  const state = v.view.state;
  const headings: { level: number; text: string; pos: number }[] = [];
  state.doc.forEach((n, pos) => {
    if (n.type !== schema.nodes.paragraph) return;
    const pp: any = wd.styles.resolvePara(n.attrs.styleId);
    const st = wd.styles.get(n.attrs.styleId);
    const m = /^heading\s*([1-9])$/i.exec(st?.name ?? '') ;
    const lvl = m ? +m[1] : pp.outlineLvl != null && pp.outlineLvl < 9 ? pp.outlineLvl + 1 : 0;
    if (lvl >= 1 && lvl <= 3 && n.textContent.trim()) headings.push({ level: lvl, text: n.textContent.trim(), pos });
  });
  const tocIds = [1, 2, 3].map((l) => wd.styles.ensure(`toc ${l}`)?.id ?? null);
  // an existing table of contents: the run of TOC-styled paragraphs
  let tocFrom = -1, tocTo = -1;
  state.doc.forEach((n, pos) => {
    const isToc = n.type === schema.nodes.paragraph && (tocIds.includes(n.attrs.styleId) || n.attrs.styleId === 'TOCHeading');
    if (isToc && tocFrom < 0) tocFrom = pos;
    if (isToc && tocFrom >= 0 && (tocTo < 0 || tocTo === pos)) tocTo = pos + n.nodeSize;
  });
  if (updateOnly && tocFrom < 0) return;
  if (!headings.length) { ui.dialogs.message(t('toc.empty'), 'info'); return; }
  const tocHeading = wd.styles.find('TOC Heading')?.id ?? wd.styles.find('heading 1')?.id ?? null;
  const paras = [schema.nodes.paragraph.create({ styleId: tocHeading === wd.styles.find('heading 1')?.id ? 'TOCHeading' : tocHeading }, schema.text(t('toc.title')))];
  if (!wd.styles.get('TOCHeading') && paras[0].attrs.styleId === 'TOCHeading') {
    const h1 = wd.styles.find('heading 1');
    wd.styles.styles.set('TOCHeading', { id: 'TOCHeading', name: 'TOC Heading', type: 'paragraph', basedOn: h1?.id ?? null, next: wd.styles.defaultParagraphStyleId(), pPr: { outlineLvl: 9 } as any, rPr: {}, builtIn: true, quick: false });
  }
  for (const h of headings) {
    const page = v.layoutInfo.pageOf(h.pos + 1);
    paras.push(schema.nodes.paragraph.create({ styleId: tocIds[h.level - 1] }, schema.text(`${h.text}\t${page}`)));
  }
  const tr = state.tr;
  if (tocFrom >= 0) tr.replaceWith(tocFrom, tocTo, paras);
  else {
    // before the top-level block holding the cursor
    const $f = state.selection.$from;
    tr.insert($f.depth >= 1 ? $f.before(1) : 0, paras);
  }
  v.view.dispatch(tr.scrollIntoView());
  v.applyStyles(true);
}
