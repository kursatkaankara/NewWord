// Build script: bundles the Electron main process and the renderer pages with esbuild
// and copies the static files (HTML, CSS, icons) to dist/.
//   node scripts/build.mjs           one-off build
//   node scripts/build.mjs --watch   rebuild on change
//   node scripts/build.mjs --prod    minified build
import * as esbuild from 'esbuild';
import { cpSync, mkdirSync, rmSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const watch = process.argv.includes('--watch');
const prod = process.argv.includes('--prod');
const out = join(root, 'dist');

rmSync(out, { recursive: true, force: true });
mkdirSync(join(out, 'renderer'), { recursive: true });

const common = {
  bundle: true,
  sourcemap: prod ? false : 'linked',
  minify: prod,
  logLevel: 'info',
  target: 'es2022',
  // pdf.js uses top-level await in its worker module; it is imported dynamically
  supported: { 'top-level-await': true },
  define: { 'process.env.NODE_ENV': JSON.stringify(prod ? 'production' : 'development') },
};

const builds = [
  // main process
  { ...common, entryPoints: [join(root, 'electron/main.ts')], outfile: join(out, 'main/main.js'), platform: 'node', format: 'cjs', external: ['electron'] },
  // renderer pages run with nodeIntegration (the macro engine needs synchronous IPC);
  // iife keeps their top-level names out of the window's global scope
  { ...common, entryPoints: [join(root, 'src/renderer/app/index.ts')], outfile: join(out, 'renderer/app.js'), platform: 'node', format: 'iife', external: ['electron'] },
  { ...common, entryPoints: [join(root, 'src/renderer/form/index.ts')], outfile: join(out, 'renderer/form.js'), platform: 'node', format: 'iife', external: ['electron'] },
  { ...common, entryPoints: [join(root, 'src/renderer/prompt/index.ts')], outfile: join(out, 'renderer/prompt.js'), platform: 'node', format: 'iife', external: ['electron'] },
];

function copyStatic() {
  const src = join(root, 'src/renderer');
  for (const f of readdirSync(src)) {
    if (/\.(html|css|svg|png)$/.test(f)) cpSync(join(src, f), join(out, 'renderer', f));
  }
  // ProseMirror / CodeMirror base styles
  const pm = join(root, 'node_modules/prosemirror-view/style/prosemirror.css');
  if (existsSync(pm)) cpSync(pm, join(out, 'renderer/prosemirror.css'));
  const tables = join(root, 'node_modules/prosemirror-tables/style/tables.css');
  if (existsSync(tables)) cpSync(tables, join(out, 'renderer/tables.css'));
  if (existsSync(join(root, 'build/icon.png'))) cpSync(join(root, 'build/icon.png'), join(out, 'renderer/icon.png'));
}

copyStatic();
if (watch) {
  for (const b of builds) {
    const ctx = await esbuild.context(b);
    await ctx.watch();
  }
  console.log('watching…');
} else {
  await Promise.all(builds.map((b) => esbuild.build(b)));
}
