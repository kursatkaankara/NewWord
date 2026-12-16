/**
 * The Visual Basic Editor: project explorer (Normal, templates, open documents), a code
 * editor per module, the Immediate window, Run Sub (F5) and Debug from error boxes.
 */
import { EditorView as CMView, keymap as cmKeymap, lineNumbers, highlightActiveLine, highlightActiveLineGutter, drawSelection, Decoration as CMDeco, DecorationSet as CMDecoSet } from '@codemirror/view';
import { EditorState as CMState, StateEffect, StateField } from '@codemirror/state';
import { defaultKeymap, history as cmHistory, historyKeymap, indentWithTab } from '@codemirror/commands';
import { StreamLanguage, syntaxHighlighting, defaultHighlightStyle, indentUnit, bracketMatching } from '@codemirror/language';
import { vb } from '@codemirror/legacy-modes/mode/vb';
import type { WordDocument } from '../../core/model/document';
import type { DocContext } from '../../core/om/story';
import { MacroError } from '../../core/vba/interpreter';
import { t, getLang } from './i18n';
import { icon } from './icons';
import { sendSync } from './ipc';
import type { UI } from './ui';

interface Current { wd: WordDocument; module: string; header: string[]; type: string }

const setErrorLine = StateEffect.define<number | null>();
const errorLineField = StateField.define<CMDecoSet>({
  create: () => CMDeco.none,
  update(deco, tr) {
    deco = deco.map(tr.changes);
    for (const e of tr.effects) {
      if (e.is(setErrorLine)) {
        if (e.value == null || e.value < 1 || e.value > tr.state.doc.lines) deco = CMDeco.none;
        else deco = CMDeco.set([CMDeco.line({ class: 'cm-error-line' }).range(tr.state.doc.line(e.value).from)]);
      }
    }
    if (tr.docChanged) deco = CMDeco.none;
    return deco;
  },
  provide: (f) => CMView.decorations.from(f),
});

function splitHeader(code: string): { header: string[]; body: string } {
  const lines = code.split(/\r\n|\r|\n/);
  let i = 0;
  while (i < lines.length && /^(Attribute\s|VERSION\s|BEGIN\b|\s+MultiUse\b|END\s*$)/i.test(lines[i])) i++;
  return { header: lines.slice(0, i), body: lines.slice(i).join('\n') };
}

export class Vbe {
  el: HTMLElement;
  private tree: HTMLElement;
  private codeHost: HTMLElement;
  private titleEl: HTMLElement;
  private note: HTMLElement;
  private immOut: HTMLElement;
  private immIn: HTMLInputElement;
  editor: CMView | null = null;
  isOpen = false;
  private current: Current | null = null;
  private saveTimer: any = null;
  private immediateText = '';
  private ctx: DocContext | null = null;

  constructor(private ui: UI) {
    const el = document.createElement('div');
    el.className = 'vbe';
    el.hidden = true;
    el.innerHTML = `
      <div class="vbe-toolbar">
        <button data-act="back">${icon('word', 16)} ${t('vbe.back')}</button>
        <span class="sep"></span>
        <button data-act="module">${icon('module', 16)} ${t('vbe.insertModule')}</button>
        <button data-act="class">${icon('classMod', 16)} ${t('vbe.insertClass')}</button>
        <button data-act="remove">${icon('close', 14)} ${t('vbe.remove')}</button>
        <span class="sep"></span>
        <button data-act="run" class="run">${icon('play', 14)} ${t('vbe.runSub')}</button>
        <button data-act="reset">${icon('stop', 14)} ${t('vbe.reset')}</button>
        <span class="vbe-title"></span>
      </div>
      <div class="vbe-main">
        <div class="vbe-tree-wrap"><div class="vbe-pane-title">${t('project')}</div><div class="vbe-tree"></div></div>
        <div class="vbe-right">
          <div class="vbe-note" hidden></div>
          <div class="vbe-code"></div>
          <div class="vbe-imm">
            <div class="vbe-pane-title">${t('immediate')}</div>
            <pre class="vbe-imm-out"></pre>
            <input class="vbe-imm-in" spellcheck="false" placeholder="? ActiveDocument.Name">
          </div>
        </div>
      </div>`;
    document.body.append(el);
    this.el = el;
    this.tree = el.querySelector('.vbe-tree')!;
    this.codeHost = el.querySelector('.vbe-code')!;
    this.titleEl = el.querySelector('.vbe-title')!;
    this.note = el.querySelector('.vbe-note')!;
    this.immOut = el.querySelector('.vbe-imm-out')!;
    this.immIn = el.querySelector('.vbe-imm-in')!;
    el.querySelector('.vbe-toolbar')!.addEventListener('click', (e) => {
      const b = (e.target as HTMLElement).closest('[data-act]') as HTMLElement | null;
      if (b) this.action(b.dataset.act!);
    });
    const history: string[] = [];
    let hi = 0;
    this.immIn.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        const line = this.immIn.value;
        if (!line.trim()) return;
        history.push(line); hi = history.length;
        this.print(line.startsWith('?') ? line : '› ' + line);
        this.immIn.value = '';
        this.flushSave();
        this.ui.runSafely(() => this.ui.app.runImmediate(this.ctx ?? this.ui.app.active, line));
        this.ui.updateAll();
      } else if (e.key === 'ArrowUp') { if (hi > 0) { hi--; this.immIn.value = history[hi]; } e.preventDefault(); }
      else if (e.key === 'ArrowDown') { if (hi < history.length) { hi++; this.immIn.value = history[hi] ?? ''; } e.preventDefault(); }
    });
    el.addEventListener('keydown', (e) => {
      if (e.key === 'F5') { e.preventDefault(); this.runCurrent(); }
      else if (e.altKey && e.key === 'F11') { e.preventDefault(); this.close(); }
    });
  }

  // ------------------------------------------------------------------ open / close

  open(ctx?: DocContext) {
    this.ctx = ctx ?? this.ui.app.active;
    this.isOpen = true;
    this.el.hidden = false;
    this.immOut.textContent = this.immediateText;
    this.renderTree();
    if (!this.current || !this.findModule(this.current.wd, this.current.module)) {
      const wd = this.ctx?.wd ?? this.ui.app.normal!;
      const vba = wd.vba ?? this.ui.app.normal?.vba;
      const first = vba?.modules.find((m) => m.type === 'standard') ?? vba?.modules[0];
      if (first) this.openModule(wd.vba ? wd : this.ui.app.normal!, first.name);
      else this.showEmpty();
    }
    requestAnimationFrame(() => this.editor?.focus());
  }

  close() {
    this.flushSave();
    this.isOpen = false;
    this.el.hidden = true;
    this.ui.active?.focus();
  }

  private action(a: string) {
    const wd = this.current?.wd ?? this.ctx?.wd ?? this.ui.app.normal!;
    switch (a) {
      case 'back': this.close(); break;
      case 'module': case 'class': {
        this.flushSave();
        const name = this.ui.app.addModule(wd, a === 'class' ? 'class' : 'standard');
        this.renderTree();
        this.openModule(wd, name);
        break;
      }
      case 'remove': {
        const c = this.current;
        if (!c || c.type === 'document') break;
        if (sendSync<number>('msgbox', getLang() === 'tr' ? `${c.module} kaldırılsın mı? (Dışarı aktarılmadan silinir.)` : `Remove ${c.module}? (It is deleted without export.)`, 4 + 32, 'Microsoft Visual Basic') !== 6) break;
        this.current = null;
        this.ui.app.removeModule(c.wd, c.module);
        this.renderTree();
        this.open(this.ctx ?? undefined);
        break;
      }
      case 'run': this.runCurrent(); break;
      case 'reset': this.flushSave(); this.ui.app.invalidateMacros(); this.print(getLang() === 'tr' ? '(proje sıfırlandı)' : '(project reset)'); break;
    }
  }

  // ------------------------------------------------------------------ project explorer

  private projects(): { wd: WordDocument; label: string; ctx: DocContext | null }[] {
    const app = this.ui.app;
    const out: { wd: WordDocument; label: string; ctx: DocContext | null }[] = [];
    for (const c of [...app.docs].reverse()) out.push({ wd: c.wd, label: `${c.wd.vba?.name || 'Project'} (${app.docObj(c).name})`, ctx: c });
    for (const [p, wd] of app.templates) out.push({ wd, label: `${wd.vba?.name || 'TemplateProject'} (${p.split(/[\\/]/).pop()})`, ctx: null });
    if (app.normal) out.push({ wd: app.normal, label: `${app.normal.vba?.name || 'Normal'} (Normal.dotm)`, ctx: null });
    return out;
  }

  renderTree() {
    const tree = this.tree;
    tree.innerHTML = '';
    for (const p of this.projects()) {
      const proj = document.createElement('div');
      proj.className = 'vt-project';
      const head = document.createElement('div');
      head.className = 'vt-item vt-head';
      head.innerHTML = `${icon('folder', 14)}<span></span>`;
      head.querySelector('span')!.textContent = p.label;
      head.addEventListener('click', () => { this.ctx = p.ctx ?? this.ctx; proj.classList.toggle('collapsed'); });
      proj.append(head);
      const mods = p.wd.vba?.modules ?? [];
      const groups: [string, string, string][] = [['document', 'vbe.objects', 'word'], ['form', 'vbe.forms', 'form'], ['standard', 'vbe.modules', 'module'], ['class', 'vbe.classModules', 'classMod']];
      for (const [type, label, ic] of groups) {
        const list = mods.filter((m) => m.type === type);
        if (!list.length) continue;
        const g = document.createElement('div');
        g.className = 'vt-group';
        g.innerHTML = `<div class="vt-item vt-glabel">${icon('folder', 13)}<span>${t(label)}</span></div>`;
        for (const m of list) {
          const it = document.createElement('div');
          it.className = 'vt-item vt-module';
          if (this.current && this.current.wd === p.wd && this.current.module === m.name) it.classList.add('on');
          it.innerHTML = `${icon(ic, 13)}<span></span>`;
          it.querySelector('span')!.textContent = m.name;
          it.addEventListener('click', () => { if (p.ctx) this.ctx = p.ctx; this.openModule(p.wd, m.name); });
          g.append(it);
        }
        proj.append(g);
      }
      if (!mods.length) {
        const e = document.createElement('div');
        e.className = 'vt-item vt-empty';
        e.textContent = t('vbe.noProject');
        e.addEventListener('click', () => { this.current = { wd: p.wd, module: '', header: [], type: '' }; if (p.ctx) this.ctx = p.ctx; });
        proj.append(e);
      }
      tree.append(proj);
    }
  }

  private findModule(wd: WordDocument, name: string) { return wd.vba?.modules.find((m) => m.name.toLowerCase() === name.toLowerCase()) ?? null; }

  private showEmpty() {
    this.editor?.destroy();
    this.editor = null;
    this.codeHost.innerHTML = `<div class="vbe-empty">${t('vbe.noProject')}</div>`;
    this.titleEl.textContent = '';
    this.note.hidden = true;
  }

  openModule(wd: WordDocument, name: string, line?: number) {
    this.flushSave();
    const m = this.findModule(wd, name);
    if (!m) return;
    const { header, body } = splitHeader(m.code);
    this.current = { wd, module: m.name, header, type: m.type };
    this.titleEl.textContent = `${wd === this.ui.app.normal ? 'Normal' : wd.vba?.name || 'Project'} - ${m.name} (${t('vbe.title').includes('Visual') ? 'Code' : 'Kod'})`;
    this.note.hidden = m.type !== 'form';
    this.note.textContent = t('vbe.formNote');
    this.editor?.destroy();
    this.codeHost.innerHTML = '';
    this.editor = new CMView({
      parent: this.codeHost,
      state: CMState.create({
        doc: body,
        extensions: [
          lineNumbers(), highlightActiveLineGutter(), highlightActiveLine(), drawSelection(), bracketMatching(),
          cmHistory(), indentUnit.of('    '), StreamLanguage.define(vb), syntaxHighlighting(defaultHighlightStyle),
          cmKeymap.of([indentWithTab, ...defaultKeymap, ...historyKeymap]), errorLineField,
          CMView.updateListener.of((u) => { if (u.docChanged) this.scheduleSave(); }),
          CMView.theme({ '&': { height: '100%' }, '.cm-scroller': { fontFamily: 'Menlo, Consolas, "Courier New", monospace', fontSize: '12.5px' } }),
        ],
      }),
    });
    this.renderTree();
    if (line) this.gotoLine(line, true);
  }

  private gotoLine(line: number, error = false) {
    const ed = this.editor;
    if (!ed) return;
    const n = Math.max(1, Math.min(line, ed.state.doc.lines));
    const l = ed.state.doc.line(n);
    ed.dispatch({ selection: { anchor: l.from }, scrollIntoView: true, effects: error ? setErrorLine.of(n) : [] });
    ed.focus();
  }

  // ------------------------------------------------------------------ saving

  private scheduleSave() {
    clearTimeout(this.saveTimer);
    this.saveTimer = setTimeout(() => this.flushSave(), 500);
  }
  flushSave() {
    clearTimeout(this.saveTimer);
    this.saveTimer = null;
    const c = this.current;
    if (!c || !this.editor || !c.module) return;
    const body = this.editor.state.doc.toString().replace(/\r?\n/g, '\r\n');
    const code = (c.header.length ? c.header.join('\r\n') + '\r\n' : '') + body;
    try { this.ui.app.updateModuleCode(c.wd, c.module, code); } catch (e) { console.error(e); }
  }

  // ------------------------------------------------------------------ running & debugging

  print(text: string) {
    this.immediateText += text + '\n';
    if (this.immediateText.length > 200000) this.immediateText = this.immediateText.slice(-150000);
    if (this.isOpen) { this.immOut.textContent = this.immediateText; this.immOut.scrollTop = this.immOut.scrollHeight; }
  }

  /** F5: run the parameterless Sub around the cursor. */
  runCurrent() {
    this.flushSave();
    const c = this.current;
    const ed = this.editor;
    if (!c || !ed) { this.ui.dialogs.macros(); return; }
    const lineNo = ed.state.doc.lineAt(ed.state.selection.main.head).number;
    let name: string | null = null;
    for (let i = lineNo; i >= 1; i--) {
      const text = ed.state.doc.line(i).text;
      if (/^\s*End\s+(Sub|Function|Property)\b/i.test(text) && i !== lineNo) break;
      const m = /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?Sub\s+([\p{L}_][\p{L}\p{N}_]*)\s*\(\s*\)/iu.exec(text);
      if (m) { name = m[1]; break; }
    }
    if (!name) { this.ui.dialogs.macros(); return; }
    const project = c.wd === this.ui.app.normal ? (c.wd.vba?.name || 'Normal') : c.wd.vba?.name || 'Project';
    const ctx = this.ctx && this.ui.app.docs.includes(this.ctx) ? this.ctx : this.ui.app.active;
    this.ui.runMacro(`${project}.${c.module}.${name}`, ctx);
  }

  /** Debug from an error box: open the module and mark the line. */
  showError(err: MacroError, ctx: DocContext | null) {
    const i = err.info;
    const candidates: WordDocument[] = [];
    if (ctx) candidates.push(ctx.wd);
    for (const wd of this.ui.app.templates.values()) candidates.push(wd);
    if (this.ui.app.normal) candidates.push(this.ui.app.normal);
    for (const wd of candidates) {
      const m = this.findModule(wd, i.module);
      if (!m) continue;
      const hdr = splitHeader(m.code).header.length;
      this.openModule(wd, m.name, Math.max(1, i.line - hdr));
      return;
    }
  }

  gotoProc(fullName: string) {
    const parts = fullName.split('.');
    const proc = parts.pop()!;
    const modName = parts.pop();
    for (const p of this.projects()) {
      for (const m of p.wd.vba?.modules ?? []) {
        if (modName && m.name.toLowerCase() !== modName.toLowerCase()) continue;
        const { body } = splitHeader(m.code);
        const lines = body.split('\n');
        const idx = lines.findIndex((l) => new RegExp(`^\\s*(?:(?:Public|Private)\\s+)?(?:Sub|Function)\\s+${proc}\\b`, 'i').test(l));
        if (idx >= 0) { if (p.ctx) this.ctx = p.ctx; this.openModule(p.wd, m.name, idx + 1); return; }
      }
    }
  }

  /** "Create" in the Macros dialog: a new empty Sub in the first standard module. */
  createMacro(wd: WordDocument, name: string) {
    this.flushSave();
    const app = this.ui.app;
    const vba = app.ensureProject(wd);
    let mod = vba.modules.find((m) => m.type === 'standard');
    if (!mod) { const n = app.addModule(wd, 'standard', 'NewMacros'); mod = vba.modules.find((m) => m.name === n)!; }
    const code = mod.code.replace(/\s*$/, '') + `\r\n\r\nSub ${name}()\r\n'\r\n' ${name} ${getLang() === 'tr' ? 'Makrosu' : 'Macro'}\r\n'\r\n\r\nEnd Sub\r\n`;
    app.updateModuleCode(wd, mod.name, code);
    this.open(this.ui.app.docs.find((c) => c.wd === wd) ?? this.ctx ?? undefined);
    const lines = splitHeader(code).body.split('\n');
    this.openModule(wd, mod.name, lines.length - 2);
  }

  deleteProc(wd: WordDocument, moduleName: string, procName: string) {
    const m = this.findModule(wd, moduleName);
    if (!m) return;
    const re = new RegExp(`(^|\\r?\\n)[ \\t]*(?:(?:Public|Private)\\s+)?Sub\\s+${procName}\\b[\\s\\S]*?\\r?\\n[ \\t]*End\\s+Sub[^\\r\\n]*`, 'i');
    const code = m.code.replace(re, '$1');
    this.ui.app.updateModuleCode(wd, m.name, code);
    if (this.current?.wd === wd && this.current.module === m.name) this.openModule(wd, m.name);
  }
}
