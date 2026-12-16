/**
 * WordprocessingML writer (.docx / .docm / .dotx / .dotm).
 * Element order follows the ECMA-376 schema sequences, which Word enforces.
 */
import { Node as PMNode, Mark } from 'prosemirror-model';
import { TableMap } from 'prosemirror-tables';
import { zipSync } from 'fflate';
import { WordDocument, insertBookmarkMarkers, SectionProps } from '../../model/document';
import { RunProps, ParaProps, StyleDef } from '../../model/styles';
import { ParaAttrs } from '../../model/schema';
import { esc } from '../../util/xml';
import { utf8, parseDataUrl, mimeToExt, imageSize } from '../../util/bytes';
import { REL } from './ooxml';
import { writeVbaProject } from '../../vba/ovba';

export type DocxFormat = 'docx' | 'docm' | 'dotx' | 'dotm';

const MAIN_CT: Record<DocxFormat, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  docm: 'application/vnd.ms-word.document.macroEnabled.main+xml',
  dotx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
  dotm: 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
};

const NSDECL = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

interface RelEntry { id: string; type: string; target: string; external?: boolean }

class PartWriter {
  rels: RelEntry[] = [];
  private n = 0;
  constructor(public ctx: PackageContext, prefix = 'rId') { this.prefix = prefix; }
  prefix: string;
  addRel(type: string, target: string, external = false): string {
    const existing = this.rels.find((r) => r.type === type && r.target === target && !!r.external === external);
    if (existing) return existing.id;
    const id = `${this.prefix}${++this.n}`;
    this.rels.push({ id, type, target, external });
    return id;
  }
  relsXml(): string {
    return XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      this.rels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${esc(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('') +
      '</Relationships>';
  }
}

class PackageContext {
  files: Record<string, Uint8Array> = {};
  overrides: Record<string, string> = {};
  defaults: Record<string, string> = { rels: 'application/vnd.openxmlformats-package.relationships+xml', xml: 'application/xml' };
  imageCount = 0;
  drawingId = 0;
  mediaBySrc = new Map<string, string>();
  constructor(public wd: WordDocument) {}
  add(path: string, content: string | Uint8Array, contentType?: string) {
    this.files[path] = typeof content === 'string' ? utf8(content) : content;
    if (contentType) this.overrides['/' + path] = contentType;
  }
  media(src: string): { path: string; ext: string } | null {
    if (this.mediaBySrc.has(src)) { const p = this.mediaBySrc.get(src)!; return { path: p, ext: p.split('.').pop()! }; }
    const parsed = parseDataUrl(src);
    if (!parsed) return null;
    const ext = mimeToExt(parsed.mime);
    const path = `word/media/image${++this.imageCount}.${ext}`;
    this.files[path] = parsed.data;
    this.defaults[ext] = parsed.mime;
    this.mediaBySrc.set(src, path);
    return { path, ext };
  }
}

// ------------------------------------------------------------------ properties

function onOffXml(tag: string, v: boolean | undefined | null): string {
  if (v === undefined || v === null) return '';
  return v ? `<w:${tag}/>` : `<w:${tag} w:val="0"/>`;
}

export function rPrXml(r: RunProps, cstyle?: string | null): string {
  let s = '';
  if (cstyle) s += `<w:rStyle w:val="${esc(cstyle)}"/>`;
  if (r.font) s += `<w:rFonts w:ascii="${esc(r.font)}" w:hAnsi="${esc(r.font)}" w:cs="${esc(r.font)}" w:eastAsia="${esc(r.font)}"/>`;
  s += onOffXml('b', r.bold);
  s += onOffXml('i', r.italic);
  s += onOffXml('caps', r.caps);
  s += onOffXml('smallCaps', r.smallCaps);
  s += onOffXml('strike', r.strike);
  s += onOffXml('dstrike', r.dstrike);
  s += onOffXml('vanish', r.hidden);
  if (r.color) s += `<w:color w:val="${r.color === 'auto' ? 'auto' : esc(r.color)}"/>`;
  if (r.spacing) s += `<w:spacing w:val="${Math.round(r.spacing)}"/>`;
  if (r.size) s += `<w:sz w:val="${Math.round(r.size * 2)}"/><w:szCs w:val="${Math.round(r.size * 2)}"/>`;
  if (r.highlight) s += `<w:highlight w:val="${esc(r.highlight)}"/>`;
  if (r.underline) s += `<w:u w:val="${esc(r.underline)}"/>`;
  if (r.shade) s += `<w:shd w:val="clear" w:color="auto" w:fill="${esc(r.shade)}"/>`;
  if (r.vertAlign) s += `<w:vertAlign w:val="${esc(r.vertAlign)}"/>`;
  return s;
}

function marksToRunProps(marks: readonly Mark[]): { r: RunProps; cstyle: string | null } {
  const r: RunProps = {};
  let cstyle: string | null = null;
  for (const m of marks) {
    const v = m.attrs.val;
    switch (m.type.name) {
      case 'bold': r.bold = v !== false; break;
      case 'italic': r.italic = v !== false; break;
      case 'underline': r.underline = v || 'single'; break;
      case 'strike': r.strike = v !== false; break;
      case 'dstrike': r.dstrike = v !== false; break;
      case 'vertAlign': r.vertAlign = v; break;
      case 'font': r.font = v; break;
      case 'size': r.size = v; break;
      case 'color': r.color = v; break;
      case 'highlight': r.highlight = v; break;
      case 'shade': r.shade = v; break;
      case 'caps': r.caps = v !== false; break;
      case 'smallCaps': r.smallCaps = v !== false; break;
      case 'hidden': r.hidden = v !== false; break;
      case 'spacing': r.spacing = v; break;
      case 'cstyle': cstyle = v; break;
    }
  }
  return { r, cstyle };
}

export function pPrXml(p: Partial<ParaAttrs> & ParaProps, styleId: string | null, sectXml = ''): string {
  let s = '';
  if (styleId) s += `<w:pStyle w:val="${esc(styleId)}"/>`;
  s += onOffXml('keepNext', p.keepNext);
  s += onOffXml('keepLines', p.keepLines);
  s += onOffXml('pageBreakBefore', p.pageBreakBefore);
  if (p.numId != null) s += `<w:numPr><w:ilvl w:val="${p.ilvl || 0}"/><w:numId w:val="${esc(String(p.numId))}"/></w:numPr>`;
  if (p.shading) s += `<w:shd w:val="clear" w:color="auto" w:fill="${esc(p.shading)}"/>`;
  const extra = (p as any).extra || {};
  const tabs = (p as any).tabs || extra.tabs;
  if (tabs && tabs.length) s += '<w:tabs>' + tabs.filter((t: any) => t.pos != null).map((t: any) => `<w:tab w:val="${esc(t.val || 'left')}"${t.leader ? ` w:leader="${esc(t.leader)}"` : ''} w:pos="${t.pos}"/>`).join('') + '</w:tabs>';
  if (p.spBefore != null || p.spAfter != null || p.line != null) {
    s += '<w:spacing' + (p.spBefore != null ? ` w:before="${Math.round(p.spBefore)}"` : '') + (p.spAfter != null ? ` w:after="${Math.round(p.spAfter)}"` : '') +
      (p.line != null ? ` w:line="${Math.round(p.line)}" w:lineRule="${p.lineRule || 'auto'}"` : '') + '/>';
  }
  if (p.indLeft != null || p.indRight != null || p.indFirst != null) {
    s += '<w:ind' + (p.indLeft != null ? ` w:left="${Math.round(p.indLeft)}"` : '') + (p.indRight != null ? ` w:right="${Math.round(p.indRight)}"` : '') +
      (p.indFirst != null ? (p.indFirst < 0 ? ` w:hanging="${Math.round(-p.indFirst)}"` : ` w:firstLine="${Math.round(p.indFirst)}"`) : '') + '/>';
  }
  const cs = (p as any).contextualSpacing ?? extra.contextualSpacing;
  if (cs) s += '<w:contextualSpacing/>';
  if (p.align) s += `<w:jc w:val="${p.align === 'justify' ? 'both' : p.align}"/>`;
  const ol = (p as any).outlineLvl ?? extra.outlineLvl;
  if (ol != null) s += `<w:outlineLvl w:val="${ol}"/>`;
  s += sectXml;
  return s;
}

export function sectPrXml(sec: SectionProps, headerRefs: string = ''): string {
  return `<w:sectPr>${headerRefs}` +
    (sec.type && sec.type !== 'nextPage' ? `<w:type w:val="${esc(sec.type)}"/>` : '') +
    `<w:pgSz w:w="${sec.pageWidth}" w:h="${sec.pageHeight}"${sec.orientation === 'landscape' ? ' w:orient="landscape"' : ''}/>` +
    `<w:pgMar w:top="${sec.marginTop}" w:right="${sec.marginRight}" w:bottom="${sec.marginBottom}" w:left="${sec.marginLeft}" w:header="${sec.header}" w:footer="${sec.footer}" w:gutter="${sec.gutter || 0}"/>` +
    (sec.pgNumStart != null ? `<w:pgNumType w:start="${sec.pgNumStart}"/>` : '') +
    `<w:cols w:space="708"${sec.cols > 1 ? ` w:num="${sec.cols}"` : ''}/>` +
    (sec.titlePg ? '<w:titlePg/>' : '') +
    '<w:docGrid w:linePitch="360"/></w:sectPr>';
}

// ------------------------------------------------------------------ body

class BodyWriter {
  bmIds = new Map<string, number>();
  bmCounter = 0;
  constructor(private ctx: PackageContext, private part: PartWriter) {}

  blocks(doc: PMNode): string {
    let s = '';
    doc.forEach((n) => { s += this.block(n); });
    return s;
  }

  block(n: PMNode): string {
    if (n.type.name === 'paragraph') return this.paragraph(n);
    if (n.type.name === 'table') return this.table(n);
    return '';
  }

  paragraph(p: PMNode): string {
    const a = p.attrs as ParaAttrs;
    const sect = a.sectPr ? sectPrXml({ ...this.ctx.wd.section, ...a.sectPr }) : '';
    const ppr = pPrXml(a as any, a.styleId, sect);
    return `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}${this.inlines(p)}</w:p>`;
  }

  inlines(p: PMNode): string {
    let s = '';
    let linkOpen: Mark | null = null;
    p.forEach((child) => {
      const link = child.marks.find((m) => m.type.name === 'link') || null;
      if (linkOpen && (!link || !link.eq(linkOpen))) { s += '</w:hyperlink>'; linkOpen = null; }
      if (link && !linkOpen) {
        linkOpen = link;
        const href: string = link.attrs.href || '';
        if (link.attrs.anchor || href.startsWith('#')) s += `<w:hyperlink w:anchor="${esc(link.attrs.anchor || href.slice(1))}" w:history="1">`;
        else s += `<w:hyperlink r:id="${this.part.addRel(REL.hyperlink, href, true)}" w:history="1">`;
      }
      s += this.inline(child, !!link);
    });
    if (linkOpen) s += '</w:hyperlink>';
    return s;
  }

  rpr(marks: readonly Mark[], inLink: boolean): string {
    const { r, cstyle } = marksToRunProps(marks);
    const x = rPrXml(r, cstyle || (inLink && !r.color ? 'Hyperlink' : null));
    return x ? `<w:rPr>${x}</w:rPr>` : '';
  }

  inline(n: PMNode, inLink: boolean): string {
    const rpr = this.rpr(n.marks, inLink);
    switch (n.type.name) {
      case 'text': {
        const parts = n.text!.split(/(\t|‑|­)/);
        let inner = '';
        for (const part of parts) {
          if (!part) continue;
          if (part === '\t') inner += '<w:tab/>';
          else if (part === '‑') inner += '<w:noBreakHyphen/>';
          else if (part === '­') inner += '<w:softHyphen/>';
          else inner += `<w:t xml:space="preserve">${esc(part)}</w:t>`;
        }
        return `<w:r>${rpr}${inner}</w:r>`;
      }
      case 'hard_break': return `<w:r>${rpr}<w:br/></w:r>`;
      case 'page_break': return `<w:r>${rpr}<w:br w:type="${n.attrs.kind === 'column' ? 'column' : 'page'}"/></w:r>`;
      case 'field': {
        const code = String(n.attrs.code || '').trim();
        return `<w:r>${rpr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rpr}<w:instrText xml:space="preserve"> ${esc(code)} </w:instrText></w:r>` +
          `<w:r>${rpr}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${rpr}<w:t xml:space="preserve">${esc(n.attrs.result || (/^(PAGE|NUMPAGES|SECTIONPAGES)\b/i.test(code) ? '1' : ''))}</w:t></w:r><w:r>${rpr}<w:fldChar w:fldCharType="end"/></w:r>`;
      }
      case 'footnote_ref': {
        const tag = n.attrs.kind === 'endnote' ? 'endnoteReference' : 'footnoteReference';
        const style = n.attrs.kind === 'endnote' ? 'EndnoteReference' : 'FootnoteReference';
        return `<w:r><w:rPr><w:rStyle w:val="${style}"/></w:rPr><w:${tag} w:id="${esc(n.attrs.id)}"/></w:r>`;
      }
      case 'bookmark': {
        const name = n.attrs.name;
        if (n.attrs.kind === 'start') {
          const id = this.bmCounter++;
          this.bmIds.set(name, id);
          return `<w:bookmarkStart w:id="${id}" w:name="${esc(name)}"/>`;
        }
        const id = this.bmIds.get(name);
        return id === undefined ? '' : `<w:bookmarkEnd w:id="${id}"/>`;
      }
      case 'image': return this.image(n, rpr);
    }
    return '';
  }

  image(n: PMNode, rpr: string): string {
    const media = this.ctx.media(n.attrs.src);
    if (!media) return '';
    const rid = this.part.addRel(REL.image, media.path.replace(/^word\//, ''));
    let w = n.attrs.width, h = n.attrs.height;
    if (!w || !h) {
      const parsed = parseDataUrl(n.attrs.src);
      const sz = parsed ? imageSize(parsed.data) : null;
      w = w || (sz ? sz.w * 0.75 : 144);
      h = h || (sz ? sz.h * 0.75 : 108);
    }
    const cx = Math.round(w * 12700), cy = Math.round(h * 12700);
    const id = ++this.ctx.drawingId;
    return `<w:r>${rpr}<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
      `<wp:docPr id="${id}" name="Picture ${id}" descr="${esc(n.attrs.alt || '')}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${esc(media.path.split('/').pop()!)}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }

  table(t: PMNode): string {
    const map = TableMap.get(t);
    const sec = this.ctx.wd.section;
    const avail = sec.pageWidth - sec.marginLeft - sec.marginRight;
    const colW: number[] = new Array(map.width).fill(0);
    // derive grid column widths from cell colwidth attributes
    for (let r = 0; r < map.height; r++) {
      for (let c = 0; c < map.width; c++) {
        const pos = map.map[r * map.width + c];
        const cell = t.nodeAt(pos)!;
        const cw: number[] | null = cell.attrs.colwidth;
        const k = c - map.colCount(pos);
        if (cw && cw[k] && !colW[c]) colW[c] = Math.round(cw[k] * 15);
      }
    }
    const def = Math.floor(avail / map.width);
    for (let c = 0; c < map.width; c++) if (!colW[c]) colW[c] = def;
    const style = t.attrs.styleId;
    let s = '<w:tbl><w:tblPr>';
    if (style) s += `<w:tblStyle w:val="${esc(style)}"/>`;
    s += t.attrs.widthTw ? `<w:tblW w:w="${t.attrs.widthTw}" w:type="dxa"/>` : '<w:tblW w:w="0" w:type="auto"/>';
    if (t.attrs.align) s += `<w:jc w:val="${t.attrs.align}"/>`;
    if (t.attrs.indTw) s += `<w:tblInd w:w="${t.attrs.indTw}" w:type="dxa"/>`;
    if (t.attrs.borders) {
      const b = (side: string) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
      s += `<w:tblBorders>${b('top')}${b('left')}${b('bottom')}${b('right')}${b('insideH')}${b('insideV')}</w:tblBorders>`;
    }
    s += '<w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>';
    s += '<w:tblGrid>' + colW.map((w) => `<w:gridCol w:w="${w}"/>`).join('') + '</w:tblGrid>';
    for (let r = 0; r < map.height; r++) {
      s += '<w:tr>';
      for (let c = 0; c < map.width; c++) {
        const pos = map.map[r * map.width + c];
        if (c > 0 && map.map[r * map.width + c - 1] === pos) continue; // inside a colspan
        const cell = t.nodeAt(pos)!;
        const span = cell.attrs.colspan || 1;
        let width = 0;
        for (let k = 0; k < span; k++) width += colW[c + k] || 0;
        const continued = r > 0 && map.map[(r - 1) * map.width + c] === pos;
        let tcPr = `<w:tcW w:w="${width}" w:type="dxa"/>`;
        if (span > 1) tcPr += `<w:gridSpan w:val="${span}"/>`;
        if (continued) tcPr += '<w:vMerge/>';
        else if ((cell.attrs.rowspan || 1) > 1) tcPr += '<w:vMerge w:val="restart"/>';
        if (cell.attrs.background) tcPr += `<w:shd w:val="clear" w:color="auto" w:fill="${esc(String(cell.attrs.background).replace('#', ''))}"/>`;
        if (cell.attrs.valign) tcPr += `<w:vAlign w:val="${cell.attrs.valign}"/>`;
        s += `<w:tc><w:tcPr>${tcPr}</w:tcPr>`;
        if (continued) s += '<w:p/>';
        else {
          let inner = '';
          cell.forEach((b) => { inner += this.block(b); });
          if (!inner.endsWith('</w:p>')) inner += '<w:p/>';
          s += inner;
        }
        s += '</w:tc>';
      }
      s += '</w:tr>';
    }
    return s + '</w:tbl>';
  }
}

// ------------------------------------------------------------------ parts

function stylesXml(wd: WordDocument): string {
  const ss = wd.styles;
  let s = XML_HEAD + `<w:styles ${NSDECL}>`;
  s += `<w:docDefaults><w:rPrDefault><w:rPr>${rPrXml(ss.docDefaults.rPr)}<w:lang w:val="tr-TR" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>` +
    `<w:pPrDefault><w:pPr>${pPrXml(ss.docDefaults.pPr as any, null)}</w:pPr></w:pPrDefault></w:docDefaults>`;
  const defaults = new Set<string>();
  const normalId = ss.defaultParagraphStyleId();
  for (const st of ss.styles.values()) {
    if (st.raw && st.type === 'table') { s += st.raw; continue; }
    let isDefault = false;
    if (st.type === 'paragraph' && st.id === normalId) isDefault = true;
    if (st.type === 'character' && st.name.toLowerCase() === 'default paragraph font') isDefault = true;
    if (st.type === 'table' && /^(normal table|table normal)$/i.test(st.name)) isDefault = true;
    if (isDefault && defaults.has(st.type)) isDefault = false;
    if (isDefault) defaults.add(st.type);
    s += styleXml(st, isDefault);
  }
  return s + '</w:styles>';
}

function styleXml(st: StyleDef, isDefault: boolean): string {
  let s = `<w:style w:type="${st.type}"${isDefault ? ' w:default="1"' : ''} w:styleId="${esc(st.id)}"${st.builtIn === false ? ' w:customStyle="1"' : ''}>`;
  s += `<w:name w:val="${esc(st.name)}"/>`;
  if (st.basedOn) s += `<w:basedOn w:val="${esc(st.basedOn)}"/>`;
  if (st.next) s += `<w:next w:val="${esc(st.next)}"/>`;
  if (st.link) s += `<w:link w:val="${esc(st.link)}"/>`;
  if (st.uiPriority != null && st.uiPriority !== 99) s += `<w:uiPriority w:val="${st.uiPriority}"/>`;
  if (st.hidden) s += '<w:semiHidden/><w:unhideWhenUsed/>';
  if (st.quick) s += '<w:qFormat/>';
  const ppr = pPrXml(st.pPr as any, null);
  if (ppr && st.type !== 'character') s += `<w:pPr>${ppr}</w:pPr>`;
  const rpr = rPrXml(st.rPr);
  if (rpr) s += `<w:rPr>${rpr}</w:rPr>`;
  if (st.type === 'table') s += '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>';
  return s + '</w:style>';
}

function numberingXml(wd: WordDocument): string {
  let s = XML_HEAD + `<w:numbering ${NSDECL}>`;
  for (const a of wd.numbering.abstracts.values()) {
    s += `<w:abstractNum w:abstractNumId="${esc(a.id)}"><w:multiLevelType w:val="${a.multiLevelType || 'hybridMultilevel'}"/>`;
    for (const l of a.levels) {
      s += `<w:lvl w:ilvl="${l.ilvl}"><w:start w:val="${l.start}"/><w:numFmt w:val="${esc(l.numFmt)}"/>`;
      if (l.suff && l.suff !== 'tab') s += `<w:suff w:val="${l.suff}"/>`;
      s += `<w:lvlText w:val="${esc(l.lvlText)}"/><w:lvlJc w:val="${l.jc || 'left'}"/>`;
      if (l.indLeft != null || l.hanging != null) s += `<w:pPr><w:ind w:left="${l.indLeft ?? 720}" w:hanging="${l.hanging ?? 360}"/></w:pPr>`;
      const rpr = l.rPr ? rPrXml(l.rPr) : '';
      if (rpr) s += `<w:rPr>${rpr}</w:rPr>`;
      s += '</w:lvl>';
    }
    s += '</w:abstractNum>';
  }
  for (const n of wd.numbering.nums.values()) {
    s += `<w:num w:numId="${esc(n.id)}"><w:abstractNumId w:val="${esc(n.abstractId)}"/>`;
    for (const [lvl, start] of Object.entries(n.startOverrides)) s += `<w:lvlOverride w:ilvl="${lvl}"><w:startOverride w:val="${start}"/></w:lvlOverride>`;
    s += '</w:num>';
  }
  return s + '</w:numbering>';
}

function settingsXml(wd: WordDocument, hasNotes: boolean, templateRid: string | null): string {
  let s = XML_HEAD + `<w:settings ${NSDECL}><w:zoom w:percent="100"/>`;
  if (wd.settings.trackRevisions) s += '<w:trackRevisions/>';
  s += `<w:defaultTabStop w:val="${wd.settings.defaultTabStop}"/>`;
  if (wd.settings.evenAndOddHeaders) s += '<w:evenAndOddHeaders/>';
  s += '<w:characterSpacingControl w:val="doNotCompress"/>';
  if (templateRid) s = s.replace('<w:zoom', `<w:attachedTemplate r:id="${templateRid}"/><w:zoom`);
  if (hasNotes) s += '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>';
  s += '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';
  if (wd.variables.size) {
    s += '<w:docVars>';
    for (const [k, v] of wd.variables) s += `<w:docVar w:name="${esc(k)}" w:val="${esc(v)}"/>`;
    s += '</w:docVars>';
  }
  return s + '</w:settings>';
}

function coreXml(wd: WordDocument): string {
  const p = wd.props;
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const el = (tag: string, v?: string) => (v ? `<${tag}>${esc(v)}</${tag}>` : '');
  return XML_HEAD + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    el('dc:title', p.title) + el('dc:subject', p.subject) + el('dc:creator', p.creator) + el('cp:keywords', p.keywords) + el('dc:description', p.description) +
    el('cp:lastModifiedBy', p.lastModifiedBy) + `<cp:revision>${esc(String((parseInt(p.revision || '0', 10) || 0) + 1))}</cp:revision>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${esc(p.created || now)}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>` +
    el('cp:category', p.category) + '</cp:coreProperties>';
}

function appXml(wd: WordDocument): string {
  const p = wd.props;
  return XML_HEAD + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    `<Template>${esc(p.template || 'Normal.dotm')}</Template><Application>NewWord</Application>` +
    (p.company ? `<Company>${esc(p.company)}</Company>` : '') + (p.manager ? `<Manager>${esc(p.manager)}</Manager>` : '') +
    '<DocSecurity>0</DocSecurity><AppVersion>16.0000</AppVersion></Properties>';
}

function customXml(wd: WordDocument): string {
  let s = XML_HEAD + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">';
  let pid = 2;
  for (const [k, v] of wd.customProps) {
    const val = typeof v === 'boolean' ? `<vt:bool>${v}</vt:bool>` : typeof v === 'number' ? (Number.isInteger(v) ? `<vt:i4>${v}</vt:i4>` : `<vt:r8>${v}</vt:r8>`) : `<vt:lpwstr>${esc(String(v))}</vt:lpwstr>`;
    s += `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid++}" name="${esc(k)}">${val}</property>`;
  }
  return s + '</Properties>';
}

function notesXml(ctx: PackageContext, part: PartWriter, tag: 'footnote' | 'endnote', notes: Map<string, PMNode>): string {
  const root = tag === 'footnote' ? 'footnotes' : 'endnotes';
  let s = XML_HEAD + `<w:${root} ${NSDECL}>` +
    `<w:${tag} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:${tag}>` +
    `<w:${tag} w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:${tag}>`;
  const bw = new BodyWriter(ctx, part);
  for (const [id, doc] of notes) {
    if (id === '-1' || id === '0') continue;
    let body = bw.blocks(doc);
    const refStyle = tag === 'footnote' ? 'FootnoteReference' : 'EndnoteReference';
    body = body.replace(/^<w:p>(<w:pPr>.*?<\/w:pPr>)?/, (m, ppr) => `<w:p>${ppr || ''}<w:r><w:rPr><w:rStyle w:val="${refStyle}"/></w:rPr><w:${tag}Ref/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>`);
    s += `<w:${tag} w:id="${esc(id)}">${body}</w:${tag}>`;
  }
  return s + `</w:${root}>`;
}

export function writeDocx(wd: WordDocument, format: DocxFormat = 'docx'): Uint8Array {
  const ctx = new PackageContext(wd);
  const docPart = new PartWriter(ctx);
  const rootRels = new PartWriter(ctx);
  const macro = format === 'docm' || format === 'dotm';

  rootRels.addRel(REL.officeDocument, 'word/document.xml');
  rootRels.addRel(REL.coreProps, 'docProps/core.xml');
  rootRels.addRel(REL.extProps, 'docProps/app.xml');
  ctx.add('docProps/core.xml', coreXml(wd), 'application/vnd.openxmlformats-package.core-properties+xml');
  ctx.add('docProps/app.xml', appXml(wd), 'application/vnd.openxmlformats-officedocument.extended-properties+xml');
  if (wd.customProps.size) {
    rootRels.addRel(REL.customProps, 'docProps/custom.xml');
    ctx.add('docProps/custom.xml', customXml(wd), 'application/vnd.openxmlformats-officedocument.custom-properties+xml');
  }

  docPart.addRel(REL.styles, 'styles.xml');
  ctx.add('word/styles.xml', stylesXml(wd), 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml');
  docPart.addRel(REL.settings, 'settings.xml');
  if (wd.numbering.nums.size) {
    docPart.addRel(REL.numbering, 'numbering.xml');
    ctx.add('word/numbering.xml', numberingXml(wd), 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
  }

  // headers / footers
  let refs = '';
  let hfCount = 0;
  for (const kind of ['header', 'footer'] as const) {
    const store = kind === 'header' ? wd.headers : wd.footers;
    for (const type of ['default', 'first', 'even'] as const) {
      const d = store[type];
      if (!d) continue;
      const name = `${kind}${++hfCount}.xml`;
      const part = new PartWriter(ctx);
      const bw = new BodyWriter(ctx, part);
      const tag = kind === 'header' ? 'hdr' : 'ftr';
      ctx.add(`word/${name}`, XML_HEAD + `<w:${tag} ${NSDECL}>${bw.blocks(d)}</w:${tag}>`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`);
      if (part.rels.length) ctx.add(`word/_rels/${name}.rels`, part.relsXml());
      const rid = docPart.addRel(kind === 'header' ? REL.header : REL.footer, name);
      refs += `<w:${kind}Reference w:type="${type}" r:id="${rid}"/>`;
    }
  }
  // order: all headerReference elements precede footerReference elements (already ensured)

  const hasNotes = wd.footnotes.size > 0 || wd.endnotes.size > 0;
  if (hasNotes) {
    for (const [tag, notes, rel] of [['footnote', wd.footnotes, REL.footnotes], ['endnote', wd.endnotes, REL.endnotes]] as const) {
      const part = new PartWriter(ctx);
      const file = tag === 'footnote' ? 'footnotes.xml' : 'endnotes.xml';
      ctx.add(`word/${file}`, notesXml(ctx, part, tag, notes), `application/vnd.openxmlformats-officedocument.wordprocessingml.${tag}s+xml`);
      if (part.rels.length) ctx.add(`word/_rels/${file}.rels`, part.relsXml());
      docPart.addRel(rel, file);
    }
  }

  // main body
  const body = insertBookmarkMarkers(wd.doc, wd.bookmarks);
  const bw = new BodyWriter(ctx, docPart);
  const bodyXml = bw.blocks(body);
  const docXml = XML_HEAD + `<w:document ${NSDECL}><w:body>${bodyXml}${sectPrXml(wd.section, refs)}</w:body></w:document>`;
  ctx.add('word/document.xml', docXml, MAIN_CT[format]);

  // settings (after body so attached template rel id is known)
  let templateRid: string | null = null;
  const settingsPart = new PartWriter(ctx);
  if (wd.attachedTemplate && /[\\/]/.test(wd.attachedTemplate)) {
    templateRid = settingsPart.addRel(REL.attachedTemplate, 'file:///' + wd.attachedTemplate.replace(/^\/+/, ''), true);
  }
  ctx.add('word/settings.xml', settingsXml(wd, hasNotes, templateRid), 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml');
  if (settingsPart.rels.length) ctx.add('word/_rels/settings.xml.rels', settingsPart.relsXml());

  // VBA
  if (macro && wd.vba && wd.vba.modules.length) {
    const bin = !wd.vba.dirty && wd.vba.raw ? wd.vba.raw : writeVbaProject(wd.vba, { base: wd.vba.raw && wd.sourceFormat !== 'doc' ? wd.vba.raw : null });
    ctx.defaults['bin'] = 'application/vnd.ms-office.vbaProject';
    ctx.add('word/vbaProject.bin', bin);
    docPart.addRel(REL.vbaProject, 'vbaProject.bin');
    if (wd.vbaDataXml) {
      ctx.add('word/vbaData.xml', wd.vbaDataXml, 'application/vnd.ms-word.vbaData+xml');
      const vp = new PartWriter(ctx);
      vp.addRel(REL.wordVbaData, 'vbaData.xml');
      ctx.add('word/_rels/vbaProject.bin.rels', vp.relsXml());
    }
  }

  ctx.add('word/_rels/document.xml.rels', docPart.relsXml());
  ctx.add('_rels/.rels', rootRels.relsXml());

  let ct = XML_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">';
  for (const [ext, type] of Object.entries(ctx.defaults)) ct += `<Default Extension="${ext}" ContentType="${type}"/>`;
  for (const [part, type] of Object.entries(ctx.overrides)) ct += `<Override PartName="${part}" ContentType="${type}"/>`;
  ct += '</Types>';
  const files: Record<string, Uint8Array> = { '[Content_Types].xml': utf8(ct), ...ctx.files };
  return zipSync(files, { level: 6 });
}
