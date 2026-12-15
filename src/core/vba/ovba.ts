/**
 * MS-OVBA: reading and writing VBA projects (vbaProject.bin / the Macros storage of .doc files).
 */
import * as CFB from 'cfb';
import { VbaModule, VbaProjectData } from '../model/document';
import { decodeText, utf8 } from '../util/bytes';

// ---------------------------------------------------------------- compression

export function decompress(data: Uint8Array, offset = 0): Uint8Array {
  if (data[offset] !== 0x01) throw new Error('Invalid VBA compressed container signature');
  const out: number[] = [];
  let pos = offset + 1;
  while (pos < data.length - 1) {
    const header = data[pos] | (data[pos + 1] << 8);
    const chunkSize = (header & 0x0fff) + 3;
    const compressed = (header >> 15) & 1;
    const chunkEnd = Math.min(pos + chunkSize, data.length);
    pos += 2;
    const chunkStartOut = out.length;
    if (!compressed) {
      for (let i = 0; i < 4096 && pos < data.length; i++) out.push(data[pos++]);
      continue;
    }
    while (pos < chunkEnd) {
      const flags = data[pos++];
      for (let bit = 0; bit < 8 && pos < chunkEnd; bit++) {
        if (((flags >> bit) & 1) === 0) {
          out.push(data[pos++]);
        } else {
          const token = data[pos] | (data[pos + 1] << 8);
          pos += 2;
          const diff = out.length - chunkStartOut;
          const bitCount = Math.max(Math.ceil(Math.log2(diff)), 4);
          const lengthMask = 0xffff >> bitCount;
          const length = (token & lengthMask) + 3;
          const offset2 = (token >> (16 - bitCount)) + 1;
          const src = out.length - offset2;
          for (let i = 0; i < length; i++) out.push(out[src + i]);
        }
      }
    }
    pos = chunkEnd;
  }
  return Uint8Array.from(out);
}

export function compress(data: Uint8Array): Uint8Array {
  const out: number[] = [0x01];
  let chunkStart = 0;
  if (data.length === 0) return Uint8Array.from(out);
  while (chunkStart < data.length) {
    const chunkEndIn = Math.min(chunkStart + 4096, data.length);
    const headerPos = out.length;
    out.push(0, 0);
    let pos = chunkStart;
    while (pos < chunkEndIn) {
      const flagPos = out.length;
      out.push(0);
      let flags = 0;
      for (let bit = 0; bit < 8 && pos < chunkEndIn; bit++) {
        const diff = pos - chunkStart;
        const bitCount = Math.max(Math.ceil(Math.log2(diff || 1)), 4);
        const maxLen = (0xffff >> bitCount) + 3;
        const maxOff = 1 << bitCount;
        let bestLen = 0, bestOff = 0;
        if (diff > 0) {
          const lim = Math.max(chunkStart, pos - maxOff);
          for (let cand = pos - 1; cand >= lim; cand--) {
            let len = 0;
            while (len < maxLen && pos + len < chunkEndIn && data[cand + len] === data[pos + len]) len++;
            if (len > bestLen) { bestLen = len; bestOff = pos - cand; if (len === maxLen) break; }
          }
        }
        if (bestLen >= 3) {
          const token = ((bestOff - 1) << (16 - bitCount)) | (bestLen - 3);
          out.push(token & 0xff, (token >> 8) & 0xff);
          flags |= 1 << bit;
          pos += bestLen;
        } else {
          out.push(data[pos++]);
        }
      }
      out[flagPos] = flags;
    }
    let chunkSize = out.length - headerPos;
    if (chunkSize > 4098) {
      // fall back to a raw chunk (only possible for a full 4096-byte chunk)
      out.length = headerPos;
      out.push(0xff, 0x3f);
      for (let i = chunkStart; i < chunkStart + 4096; i++) out.push(data[i] ?? 0);
    } else {
      const header = 0xb000 | (chunkSize - 3);
      out[headerPos] = header & 0xff;
      out[headerPos + 1] = (header >> 8) & 0xff;
    }
    chunkStart = chunkEndIn;
  }
  return Uint8Array.from(out);
}

// ---------------------------------------------------------------- reading

const CODEPAGES: Record<number, string> = {
  874: 'windows-874', 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 1200: 'utf-16le', 1250: 'windows-1250',
  1251: 'windows-1251', 1252: 'windows-1252', 1253: 'windows-1253', 1254: 'windows-1254', 1255: 'windows-1255',
  1256: 'windows-1256', 1257: 'windows-1257', 1258: 'windows-1258', 10000: 'macintosh', 10007: 'x-mac-cyrillic', 65001: 'utf-8',
};
export const codepageName = (cp: number) => CODEPAGES[cp] || 'windows-1252';

function encodeCodepage(s: string, cp: number): Uint8Array {
  // TextEncoder only does UTF-8: encode single-byte codepages via a reverse table.
  if (cp === 65001) return utf8(s);
  const name = codepageName(cp);
  const table = new Map<string, number>();
  try {
    const dec = new TextDecoder(name as any);
    for (let b = 0; b < 256; b++) table.set(dec.decode(Uint8Array.of(b)), b);
  } catch { /* ignore */ }
  const out: number[] = [];
  for (const ch of s) {
    const code = ch.charCodeAt(0);
    if (code < 0x80) out.push(code);
    else if (table.has(ch)) out.push(table.get(ch)!);
    else out.push(0x3f); // '?'
  }
  return Uint8Array.from(out);
}

interface DirInfo {
  codepage: number;
  projectName: string;
  modules: { name: string; streamName: string; offset: number; procedural: boolean }[];
  references: string[];
}

export function parseDir(dir: Uint8Array): DirInfo {
  const dv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
  let pos = 0;
  const info: DirInfo = { codepage: 1252, projectName: 'Project', modules: [], references: [] };
  let cur: DirInfo['modules'][0] | null = null;
  const str = (start: number, len: number) => decodeText(dir.subarray(start, start + len), codepageName(info.codepage));
  while (pos + 6 <= dir.length) {
    const id = dv.getUint16(pos, true);
    const size = dv.getUint32(pos + 2, true);
    pos += 6;
    if (id === 0x0009) { pos += 6; continue; } // PROJECTVERSION: size field is 4 but data is 6 bytes
    const start = pos;
    pos += size;
    switch (id) {
      case 0x0003: info.codepage = dv.getUint16(start, true); break;
      case 0x0004: info.projectName = str(start, size); break;
      case 0x0016: info.references.push(str(start, size)); break;
      case 0x0019: cur = { name: str(start, size), streamName: '', offset: 0, procedural: true }; info.modules.push(cur); break;
      case 0x0047: if (cur) cur.name = decodeText(dir.subarray(start, start + size), 'utf-16le'); break;
      case 0x001a: if (cur) cur.streamName = str(start, size); break;
      case 0x0032: if (cur && size) cur.streamName = decodeText(dir.subarray(start, start + size), 'utf-16le'); break;
      case 0x0031: if (cur) cur.offset = dv.getUint32(start, true); break;
      case 0x0021: if (cur) cur.procedural = true; break;
      case 0x0022: if (cur) cur.procedural = false; break;
      case 0x0010: pos = dir.length; break;
    }
  }
  return info;
}

function findEntry(cfb: CFB.CFB$Container, path: string): CFB.CFB$Entry | null {
  const want = path.toLowerCase();
  for (let i = 0; i < cfb.FullPaths.length; i++) {
    const fp = cfb.FullPaths[i].toLowerCase().replace(/^root entry\//, '').replace(/\/$/, '');
    if (fp === want) return cfb.FileIndex[i];
  }
  return null;
}

function contentOf(e: CFB.CFB$Entry | null): Uint8Array | null {
  if (!e || !e.content) return null;
  const c: any = e.content;
  return c instanceof Uint8Array ? c : Uint8Array.from(c);
}

/** Locate the VBA project root inside a compound file ('' for vbaProject.bin, 'Macros/' for .doc). */
export function findVbaRoot(cfb: CFB.CFB$Container): string | null {
  for (const root of ['', 'Macros/', '_VBA_PROJECT_CUR/']) if (findEntry(cfb, root + 'VBA/dir')) return root;
  for (const fp of cfb.FullPaths) {
    const m = /^(?:root entry\/)?(.*\/)?vba\/dir$/i.exec(fp);
    if (m) return m[1] || '';
  }
  return null;
}

export function readVbaProjectFromCfb(cfb: CFB.CFB$Container, root: string, raw: Uint8Array | null): VbaProjectData {
  const dirRaw = contentOf(findEntry(cfb, root + 'VBA/dir'));
  if (!dirRaw) throw new Error('VBA dir stream missing');
  const info = parseDir(decompress(dirRaw));
  const projText = contentOf(findEntry(cfb, root + 'PROJECT'));
  const kinds = new Map<string, VbaModule['type']>();
  let locked = false;
  if (projText) {
    const text = decodeText(projText, codepageName(info.codepage));
    for (const line of text.split(/\r?\n/)) {
      const m = /^(Document|Module|Class|BaseClass)=([^/\r\n]+)/.exec(line);
      if (m) kinds.set(m[2].trim().toLowerCase(), m[1] === 'Document' ? 'document' : m[1] === 'Module' ? 'standard' : m[1] === 'Class' ? 'class' : 'form');
      const dpb = /^DPB="([0-9A-F]+)"/i.exec(line);
      if (dpb && dpb[1].length > 16) locked = true;
    }
  }
  const modules: VbaModule[] = [];
  for (const m of info.modules) {
    const stream = contentOf(findEntry(cfb, root + 'VBA/' + (m.streamName || m.name)));
    let code = '';
    if (stream) {
      try {
        code = decodeText(decompress(stream, m.offset), codepageName(info.codepage));
      } catch {
        code = '';
      }
    }
    const type = kinds.get(m.name.toLowerCase()) || (m.procedural ? 'standard' : 'class');
    modules.push({ name: m.name, type, code: code.replace(/\r\n/g, '\n').replace(/\r/g, '\n'), streamName: m.streamName || m.name });
  }
  return { name: info.projectName, modules, raw, dirty: false, references: info.references, locked };
}

export function readVbaProject(bin: Uint8Array): VbaProjectData {
  const cfb = CFB.read(bin, { type: 'array' } as any);
  const root = findVbaRoot(cfb);
  if (root === null) throw new Error('No VBA project found');
  return readVbaProjectFromCfb(cfb, root, bin);
}

// ---------------------------------------------------------------- code helpers

/** Split VBA source into its hidden `Attribute` header and the visible code. */
export function splitAttributes(code: string): { attrs: string[]; body: string } {
  const lines = code.replace(/\r\n?/g, '\n').split('\n');
  const attrs: string[] = [];
  const body: string[] = [];
  let inHeader = true;
  for (const l of lines) {
    if (/^\s*Attribute\s+VB_/i.test(l)) { attrs.push(l); continue; }
    if (inHeader && /^\s*(VERSION\s+\d|BEGIN\b|END\s*$|\s+MultiUse\s*=)/i.test(l) && attrs.length === 0) { attrs.push(l); continue; }
    inHeader = false;
    body.push(l);
  }
  while (body.length && body[body.length - 1] === '') body.pop();
  return { attrs, body: body.join('\n') };
}

export function defaultAttributes(name: string, type: VbaModule['type']): string[] {
  const n = `Attribute VB_Name = "${name}"`;
  if (type === 'standard') return [n];
  if (type === 'document') return [n, 'Attribute VB_Base = "1Normal.ThisDocument"', 'Attribute VB_GlobalNameSpace = False', 'Attribute VB_Creatable = False', 'Attribute VB_PredeclaredId = True', 'Attribute VB_Exposed = True', 'Attribute VB_TemplateDerived = True', 'Attribute VB_Customizable = True'];
  return [n, 'Attribute VB_GlobalNameSpace = False', 'Attribute VB_Creatable = False', `Attribute VB_PredeclaredId = ${type === 'form' ? 'True' : 'False'}`, 'Attribute VB_Exposed = False'];
}

export function withAttributes(name: string, type: VbaModule['type'], body: string, existing?: string[]): string {
  let attrs = existing && existing.length ? existing.slice() : defaultAttributes(name, type);
  attrs = attrs.map((a) => (/^\s*Attribute\s+VB_Name\s*=/i.test(a) ? `Attribute VB_Name = "${name}"` : a));
  return attrs.join('\n') + '\n' + body.replace(/\r\n?/g, '\n');
}

// ---------------------------------------------------------------- writing

function u16(n: number) { return [n & 0xff, (n >> 8) & 0xff]; }
function u32(n: number) { return [n & 0xff, (n >> 8) & 0xff, (n >> 16) & 0xff, (n >>> 24) & 0xff]; }
function utf16(s: string): number[] { const o: number[] = []; for (let i = 0; i < s.length; i++) o.push(...u16(s.charCodeAt(i))); return o; }

function rec(out: number[], id: number, data: number[] | Uint8Array) {
  out.push(...u16(id), ...u32(data.length), ...Array.from(data));
}

/** Simple "data encryption" from MS-OVBA 2.4.3 used for CMG/DPB/GC. */
export function ovbaEncrypt(data: number[], projectId: string): string {
  let projKey = 0;
  for (const ch of projectId) projKey = (projKey + ch.charCodeAt(0)) & 0xff;
  const seed = Math.floor(Math.random() * 256);
  const versionEnc = seed ^ 2;
  const projKeyEnc = seed ^ projKey;
  const out = [seed, versionEnc, projKeyEnc];
  let unencrypted1 = projKey;
  let encrypted1 = projKeyEnc;
  let encrypted2 = versionEnc;
  const push = (byte: number) => {
    const enc = byte ^ ((encrypted2 + unencrypted1) & 0xff);
    out.push(enc);
    encrypted2 = encrypted1;
    encrypted1 = enc;
    unencrypted1 = byte;
  };
  const ignoredLength = (seed & 6) / 2;
  for (let i = 0; i < ignoredLength; i++) push(Math.floor(Math.random() * 256));
  for (const b of u32(data.length)) push(b);
  for (const b of data) push(b);
  return out.map((b) => b.toString(16).toUpperCase().padStart(2, '0')).join('');
}

export function ovbaDecrypt(hex: string): number[] {
  const bytes = hex.match(/../g)!.map((h) => parseInt(h, 16));
  const seed = bytes[0];
  const projKey = bytes[2] ^ seed;
  let unencrypted1 = projKey, encrypted1 = bytes[2], encrypted2 = bytes[1];
  const ignoredLength = (seed & 6) / 2;
  let i = 3;
  const next = () => {
    const enc = bytes[i++];
    const b = enc ^ ((encrypted2 + unencrypted1) & 0xff);
    encrypted2 = encrypted1; encrypted1 = enc; unencrypted1 = b;
    return b;
  };
  for (let k = 0; k < ignoredLength; k++) next();
  const len = next() | (next() << 8) | (next() << 16) | (next() << 24);
  const out: number[] = [];
  for (let k = 0; k < len; k++) out.push(next());
  return out;
}

function newGuid(): string {
  const h = () => Math.floor(Math.random() * 16).toString(16).toUpperCase();
  const s = (n: number) => Array.from({ length: n }, h).join('');
  return `{${s(8)}-${s(4)}-${s(4)}-${s(4)}-${s(12)}}`;
}

const STDOLE_LIBID = '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation';

/**
 * Build a vbaProject.bin. If `base` (an existing compound file) is given, its other
 * storages (UserForm designers etc.) are preserved and only the code parts are replaced.
 */
export function writeVbaProject(project: VbaProjectData, opts: { codepage?: number; root?: string; base?: Uint8Array | null } = {}): Uint8Array {
  const codepage = opts.codepage ?? 1252;
  const root = opts.root ?? '';
  const enc = (s: string) => encodeCodepage(s, codepage);
  let cfb: CFB.CFB$Container;
  if (opts.base) {
    cfb = CFB.read(opts.base, { type: 'array' } as any);
    // drop compiled / cache streams and old module streams; keep everything else
    const toDelete: string[] = [];
    for (const fp of cfb.FullPaths) {
      const rel = fp.replace(/^Root Entry\//, '');
      if (!rel.toLowerCase().startsWith((root + 'VBA/').toLowerCase())) continue;
      const leaf = rel.slice((root + 'VBA/').length);
      if (!leaf || leaf.endsWith('/')) continue;
      toDelete.push(fp);
    }
    for (const fp of toDelete) CFB.utils.cfb_del(cfb, fp);
  } else {
    cfb = CFB.utils.cfb_new();
  }

  const projectId = newGuid();
  const name = (project.name || 'Project').replace(/[^A-Za-z0-9_]/g, '_') || 'Project';

  // dir stream
  const d: number[] = [];
  rec(d, 0x0001, u32(1)); // SysKind Win32
  rec(d, 0x0002, u32(0x0409));
  rec(d, 0x0014, u32(0x0409));
  rec(d, 0x0003, u16(codepage));
  rec(d, 0x0004, enc(name));
  rec(d, 0x0005, []); rec(d, 0x0040, []);
  rec(d, 0x0006, []); rec(d, 0x003d, []);
  rec(d, 0x0007, u32(0));
  rec(d, 0x0008, u32(0));
  d.push(...u16(0x0009), ...u32(4), ...u32(1), ...u16(0)); // version 1.0
  rec(d, 0x000c, []); rec(d, 0x003c, []);
  // reference to stdole
  rec(d, 0x0016, enc('stdole'));
  rec(d, 0x003e, utf16('stdole'));
  const libid = enc(STDOLE_LIBID);
  rec(d, 0x000d, [...u32(libid.length), ...libid, ...u32(0), ...u16(0)]);
  rec(d, 0x000f, u16(project.modules.length));
  rec(d, 0x0013, u16(0xffff));
  const streamNames = new Set<string>();
  for (const m of project.modules) {
    let stream = m.name;
    while (streamNames.has(stream.toLowerCase())) stream += '_';
    streamNames.add(stream.toLowerCase());
    m.streamName = stream;
    rec(d, 0x0019, enc(m.name));
    rec(d, 0x0047, utf16(m.name));
    rec(d, 0x001a, enc(stream));
    rec(d, 0x0032, utf16(stream));
    rec(d, 0x001c, []); rec(d, 0x0048, []);
    rec(d, 0x0031, u32(0));
    rec(d, 0x001e, u32(0));
    rec(d, 0x002c, u16(0xffff));
    rec(d, m.type === 'standard' ? 0x0021 : 0x0022, []);
    rec(d, 0x002b, []);
  }
  d.push(...u16(0x0010), ...u32(0));

  const put = (path: string, data: Uint8Array) => {
    const full = root + path;
    const existing = findEntry(cfb, full);
    if (existing) CFB.utils.cfb_del(cfb, 'Root Entry/' + full);
    CFB.utils.cfb_add(cfb, full, data as any);
  };
  put('VBA/dir', compress(Uint8Array.from(d)));
  put('VBA/_VBA_PROJECT', Uint8Array.from([0xcc, 0x61, 0xff, 0xff, 0x00, 0x00, 0x00]));
  for (const m of project.modules) {
    const { attrs, body } = splitAttributes(m.code);
    const src = withAttributes(m.name, m.type, body, attrs).replace(/\n/g, '\r\n') + '\r\n';
    put('VBA/' + m.streamName!, compress(enc(src)));
  }

  // PROJECT stream
  const lines: string[] = [`ID="${projectId}"`];
  for (const m of project.modules) {
    if (m.type === 'document') lines.push(`Document=${m.name}/&H00000000`);
    else if (m.type === 'standard') lines.push(`Module=${m.name}`);
    else if (m.type === 'class') lines.push(`Class=${m.name}`);
    else lines.push(`BaseClass=${m.name}`);
  }
  lines.push(`Name="${name}"`, 'HelpContextID="0"', 'VersionCompatible32="393222000"');
  lines.push(`CMG="${ovbaEncrypt([0, 0, 0, 0], projectId)}"`);
  lines.push(`DPB="${ovbaEncrypt([0], projectId)}"`);
  lines.push(`GC="${ovbaEncrypt([0xff], projectId)}"`);
  lines.push('', '[Host Extender Info]', '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000', '', '[Workspace]');
  for (const m of project.modules) lines.push(`${m.name}=0, 0, 0, 0, C`);
  put('PROJECT', enc(lines.join('\r\n') + '\r\n'));
  // PROJECTwm: module name map (MBCS name, NUL, UTF-16 name, NUL NUL), terminated by NUL NUL
  const wm: number[] = [];
  for (const m of project.modules) wm.push(...enc(m.name), 0, ...utf16(m.name), 0, 0);
  wm.push(0, 0);
  put('PROJECTwm', Uint8Array.from(wm));

  const out = CFB.write(cfb, { type: 'array', fileType: 'cfb' } as any) as any;
  return out instanceof Uint8Array ? out : Uint8Array.from(out);
}
