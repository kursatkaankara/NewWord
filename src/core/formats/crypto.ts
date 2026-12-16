/**
 * Password-protected Office files:
 *  - OOXML (docx/docm/dotx/dotm) in an OLE container: ECMA-376 Standard (AES-ECB, SHA-1)
 *    and Agile (AES-CBC, SHA-1/SHA-256/SHA-384/SHA-512) encryption.
 *  - Word 97-2003 binary files: RC4 (Office 97/2000) and RC4 CryptoAPI encryption.
 */
import { createHash, createDecipheriv } from 'crypto';

export class PasswordRequiredError extends Error {
  constructor(public wrongPassword = false) {
    super(wrongPassword ? 'Wrong password' : 'This document is password protected');
    this.name = 'PasswordRequiredError';
  }
}

const u32 = (b: Uint8Array, o: number) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
const le32 = (n: number) => Uint8Array.of(n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff);
function cat(...parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((a, p) => a + p.length, 0));
  let o = 0;
  for (const p of parts) { out.set(p, o); o += p.length; }
  return out;
}
const utf16le = (s: string) => { const b = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { b[2 * i] = s.charCodeAt(i) & 0xff; b[2 * i + 1] = s.charCodeAt(i) >> 8; } return b; };
function hash(alg: string, ...parts: Uint8Array[]): Uint8Array {
  const h = createHash(alg);
  for (const p of parts) h.update(p);
  return new Uint8Array(h.digest());
}
const eq = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((x, i) => x === b[i]);

function aes(mode: 'ecb' | 'cbc', key: Uint8Array, iv: Uint8Array | null, data: Uint8Array): Uint8Array {
  const d = createDecipheriv(`aes-${key.length * 8}-${mode}`, key, mode === 'ecb' ? null : iv);
  d.setAutoPadding(false);
  return cat(new Uint8Array(d.update(data)), new Uint8Array(d.final()));
}

/** RC4 (not available from OpenSSL 3 without the legacy provider). */
export function rc4(key: Uint8Array): (data: Uint8Array) => Uint8Array {
  const s = new Uint8Array(256);
  for (let i = 0; i < 256; i++) s[i] = i;
  for (let i = 0, j = 0; i < 256; i++) { j = (j + s[i] + key[i % key.length]) & 0xff; const t = s[i]; s[i] = s[j]; s[j] = t; }
  let i = 0, j = 0;
  return (data: Uint8Array) => {
    const out = new Uint8Array(data.length);
    for (let k = 0; k < data.length; k++) {
      i = (i + 1) & 0xff; j = (j + s[i]) & 0xff;
      const t = s[i]; s[i] = s[j]; s[j] = t;
      out[k] = data[k] ^ s[(s[i] + s[j]) & 0xff];
    }
    return out;
  };
}

// ================================================================== OOXML

const HASH_NAMES: Record<string, string> = { SHA1: 'sha1', 'SHA-1': 'sha1', SHA256: 'sha256', 'SHA-256': 'sha256', SHA384: 'sha384', 'SHA-384': 'sha384', SHA512: 'sha512', 'SHA-512': 'sha512', MD5: 'md5' };

function xmlAttrs(xml: string, tag: string): Record<string, string> | null {
  const m = new RegExp(`<(?:\\w+:)?${tag}\\b([^>]*)>`).exec(xml);
  if (!m) return null;
  const o: Record<string, string> = {};
  for (const a of m[1].matchAll(/([\w:]+)="([^"]*)"/g)) o[a[1].replace(/^\w+:/, '')] = a[2];
  return o;
}
const b64 = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

/** Decrypt an ECMA-376 encrypted package. `info` and `pkg` are the EncryptionInfo and EncryptedPackage streams. */
export function decryptOoxml(info: Uint8Array, pkg: Uint8Array, password: string): Uint8Array {
  const major = info[0] | (info[1] << 8), minor = info[2] | (info[3] << 8);
  const size = u32(pkg, 0) + u32(pkg, 4) * 0x100000000;
  if (major === 4 && minor === 4) {
    const xml = new TextDecoder().decode(info.subarray(8));
    const kd = xmlAttrs(xml, 'keyData')!;
    const ke = xmlAttrs(xml, 'encryptedKey')!;
    if (!kd || !ke) throw new Error('Unsupported encryption');
    const alg = HASH_NAMES[ke.hashAlgorithm] || 'sha512';
    const pwSalt = b64(ke.saltValue);
    const spin = +ke.spinCount;
    const keyBytes = +ke.keyBits / 8;
    let h = hash(alg, pwSalt, utf16le(password));
    for (let i = 0; i < spin; i++) h = hash(alg, le32(i), h);
    const derive = (block: number[]) => {
      const k = hash(alg, h, Uint8Array.from(block));
      if (k.length >= keyBytes) return k.subarray(0, keyBytes);
      const out = new Uint8Array(keyBytes).fill(0x36); out.set(k); return out;
    };
    const blockSize = +ke.blockSize || 16;
    const iv = (salt: Uint8Array) => { const o = new Uint8Array(blockSize).fill(0x36); o.set(salt.subarray(0, blockSize)); return o; };
    const pad = (d: Uint8Array) => { const n = Math.ceil(d.length / blockSize) * blockSize; if (n === d.length) return d; const o = new Uint8Array(n); o.set(d); return o; };
    const verifierInput = aes('cbc', derive([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]), iv(pwSalt), pad(b64(ke.encryptedVerifierHashInput)));
    const verifierHash = aes('cbc', derive([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]), iv(pwSalt), pad(b64(ke.encryptedVerifierHashValue)));
    const calc = hash(alg, verifierInput.subarray(0, pwSalt.length));
    if (!eq(calc, verifierHash.subarray(0, calc.length))) throw new PasswordRequiredError(true);
    const secret = aes('cbc', derive([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]), iv(pwSalt), pad(b64(ke.encryptedKeyValue))).subarray(0, +kd.keyBits / 8);
    const dataAlg = HASH_NAMES[kd.hashAlgorithm] || 'sha1';
    const dataSalt = b64(kd.saltValue);
    const dataBlock = +kd.blockSize || 16;
    const out = new Uint8Array(Math.ceil((pkg.length - 8) / dataBlock) * dataBlock);
    for (let off = 8, seg = 0; off < pkg.length; off += 4096, seg++) {
      const chunk = pkg.subarray(off, Math.min(pkg.length, off + 4096));
      const segIv = hash(dataAlg, dataSalt, le32(seg)).subarray(0, dataBlock);
      const padded = chunk.length % dataBlock ? cat(chunk, new Uint8Array(dataBlock - (chunk.length % dataBlock))) : chunk;
      out.set(aes('cbc', secret, segIv, padded), off - 8);
    }
    return out.subarray(0, size);
  }
  if ((major === 3 || major === 4) && minor === 2) {
    const flags = u32(info, 4);
    if (!(flags & 0x20)) throw new Error('Unsupported encryption (not AES)');
    const headerSize = u32(info, 8);
    const hdr = 12;
    const keyBits = u32(info, hdr + 16) || 128;
    const v = hdr + headerSize;
    const saltSize = u32(info, v);
    const salt = info.subarray(v + 4, v + 4 + saltSize);
    const encVerifier = info.subarray(v + 4 + saltSize, v + 20 + saltSize);
    const hashSize = u32(info, v + 20 + saltSize);
    const encHash = info.subarray(v + 24 + saltSize, v + 24 + saltSize + 32);
    let h = hash('sha1', salt, utf16le(password));
    for (let i = 0; i < 50000; i++) h = hash('sha1', le32(i), h);
    const hf = hash('sha1', h, le32(0));
    const buf1 = new Uint8Array(64).fill(0x36), buf2 = new Uint8Array(64).fill(0x5c);
    for (let i = 0; i < hf.length; i++) { buf1[i] ^= hf[i]; buf2[i] ^= hf[i]; }
    const key = cat(hash('sha1', buf1), hash('sha1', buf2)).subarray(0, keyBits / 8);
    const verifier = aes('ecb', key, null, encVerifier);
    const vh = aes('ecb', key, null, encHash).subarray(0, hashSize);
    if (!eq(hash('sha1', verifier), vh)) throw new PasswordRequiredError(true);
    const body = pkg.subarray(8);
    const data = aes('ecb', key, null, body.length % 16 ? cat(body, new Uint8Array(16 - (body.length % 16))) : body);
    return data.subarray(0, size);
  }
  throw new Error(`Unsupported encryption version ${major}.${minor}`);
}

// ================================================================== Word 97-2003

export interface DocDecryptor { decrypt(data: Uint8Array, skip?: number): Uint8Array; headerLength: number }

/** Key schedule of a binary Word file from the encryption header at the start of its table stream. */
export function docDecryptor(table: Uint8Array, password: string): DocDecryptor {
  const major = table[0] | (table[1] << 8), minor = table[2] | (table[3] << 8);
  if (major === 1 && minor === 1) {
    const salt = table.subarray(4, 20);
    const encVerifier = table.subarray(20, 36);
    const encHash = table.subarray(36, 52);
    const h0 = hash('md5', utf16le(password.slice(0, 255))).subarray(0, 5);
    const parts: Uint8Array[] = [];
    for (let i = 0; i < 16; i++) parts.push(h0, salt);
    const h1 = hash('md5', cat(...parts)).subarray(0, 5);
    const keyFor = (block: number) => hash('md5', h1, le32(block));
    const s = rc4(keyFor(0));
    const verifier = s(encVerifier);
    const vh = s(encHash);
    if (!eq(hash('md5', verifier), vh)) throw new PasswordRequiredError(true);
    return { headerLength: 52, decrypt: (d, skip) => blockRc4(d, keyFor, skip) };
  }
  if ((major === 2 || major === 3 || major === 4) && minor === 2) {
    const flags = u32(table, 4);
    if (!(flags & 0x04)) throw new Error('Unsupported encryption');
    const headerSize = u32(table, 8);
    const hdr = 12;
    let keyBits = u32(table, hdr + 16);
    if (!keyBits) keyBits = 40;
    const v = hdr + headerSize;
    const saltSize = u32(table, v);
    const salt = table.subarray(v + 4, v + 4 + saltSize);
    const encVerifier = table.subarray(v + 4 + saltSize, v + 20 + saltSize);
    const hashSize = u32(table, v + 20 + saltSize);
    const encHash = table.subarray(v + 24 + saltSize, v + 24 + saltSize + hashSize);
    const h0 = hash('sha1', salt, utf16le(password));
    const keyFor = (block: number) => {
      const k = hash('sha1', h0, le32(block)).subarray(0, keyBits / 8);
      if (keyBits === 40) { const o = new Uint8Array(16); o.set(k); return o; }
      return k;
    };
    const s = rc4(keyFor(0));
    const verifier = s(encVerifier);
    const vh = s(encHash);
    if (!eq(hash('sha1', verifier), vh)) throw new PasswordRequiredError(true);
    return { headerLength: v + 24 + saltSize + hashSize, decrypt: (d, skip) => blockRc4(d, keyFor, skip) };
  }
  throw new Error(`Unsupported encryption version ${major}.${minor}`);
}

/** RC4 in 512-byte blocks, each with its own key; the first `skip` bytes are left as they are. */
function blockRc4(data: Uint8Array, keyFor: (block: number) => Uint8Array, skip = 0): Uint8Array {
  const out = new Uint8Array(data.length);
  for (let off = 0, block = 0; off < data.length; off += 512, block++) {
    const chunk = data.subarray(off, Math.min(data.length, off + 512));
    out.set(rc4(keyFor(block))(chunk), off);
  }
  out.set(data.subarray(0, skip), 0);
  return out;
}
