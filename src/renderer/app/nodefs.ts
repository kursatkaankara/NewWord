/** The VBA file system (Open/Print #/Dir/Kill/FileCopy, FileSystemObject) backed by Node's fs. */
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import type { FileSystem } from '../../core/vba/interpreter';

let cwd = os.homedir();

export function setCwd(dir: string) { cwd = dir; }
/** Paths of Windows macros use backslashes; on macOS they become slashes. */
const norm = (p: string) => (process.platform === 'win32' ? p : p.replace(/\\/g, '/'));
export const resolvePath = (p: string) => path.resolve(cwd, norm(p));

export const nodeFs: FileSystem = {
  readFile: (p) => new Uint8Array(fs.readFileSync(resolvePath(p))),
  writeFile: (p, data) => fs.writeFileSync(resolvePath(p), data),
  exists: (p) => fs.existsSync(resolvePath(p)),
  isDir: (p) => { try { return fs.statSync(resolvePath(p)).isDirectory(); } catch { return false; } },
  readDir: (p) => fs.readdirSync(resolvePath(p)),
  mkdir: (p) => fs.mkdirSync(resolvePath(p)),
  rmdir: (p) => fs.rmdirSync(resolvePath(p)),
  unlink: (p) => fs.unlinkSync(resolvePath(p)),
  rename: (a, b) => fs.renameSync(resolvePath(a), resolvePath(b)),
  copyFile: (a, b) => fs.copyFileSync(resolvePath(a), resolvePath(b)),
  stat: (p) => { const s = fs.statSync(resolvePath(p)); return { size: s.size, mtime: s.mtime, isDir: s.isDirectory() }; },
  cwd: () => cwd,
  chdir: (p) => { const r = resolvePath(p); if (!fs.existsSync(r)) throw new Error('Path not found'); cwd = r; },
  tempDir: () => os.tmpdir(),
  homeDir: () => os.homedir(),
};
