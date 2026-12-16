/**
 * The services the Word object model asks of the application (WordAppHost), implemented
 * for the Electron renderer. Calls that must block a running macro (MsgBox, InputBox,
 * file dialogs, modal UserForms) use synchronous IPC to the main process.
 */
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import { spawn } from 'node:child_process';
import type { WordAppHost, FileDialogRequest } from '../../core/om/app';
import type { DocContext } from '../../core/om/story';
import type { UserFormBase } from '../../core/om/userform';
import { MacroError } from '../../core/vba/interpreter';
import { VbRuntimeError } from '../../core/vba/values';
import { writeDocx } from '../../core/formats/docx/writer';
import { sendSync, send, on } from './ipc';
import { nodeFs, resolvePath } from './nodefs';
import { t } from './i18n';
import type { UI } from './ui';

export function createHost(ui: UI): WordAppHost {
  let lastInterruptCheck = 0;
  return {
    msgBox: (prompt, buttons, title) => { ui.flushStatus(); return sendSync<number>('msgbox', String(prompt), buttons, title) ?? 1; },
    inputBox: (prompt, title, def) => sendSync<string | null>('prompt', { kind: 'input', prompt: String(prompt), title, def: String(def ?? ''), lang: ui.lang }),
    debugPrint: (text) => ui.vbe.print(text),
    fs: nodeFs,
    readFile: (p) => new Uint8Array(fs.readFileSync(p)),
    writeFile: (p, data) => fs.writeFileSync(p, data),
    fileExists: (p) => fs.existsSync(p),
    resolvePath: (p) => resolvePath(p),
    environ: (name) => {
      const v = process.env[name] ?? process.env[name.toUpperCase()];
      if (v != null) return v;
      const n = name.toUpperCase();
      if (n === 'USERNAME') return os.userInfo().username;
      if (n === 'USERPROFILE') return os.homedir();
      if (n === 'TEMP' || n === 'TMP') return os.tmpdir();
      if (n === 'COMPUTERNAME') return os.hostname();
      return '';
    },
    userName: () => ui.settings.userName || ui.info.userName || t('untitled'),
    getClipboardText: () => sendSync<{ text: string }>('clipboard:read')?.text ?? '',
    setClipboardText: (text) => { sendSync('clipboard:write', { text }); },
    openUrl: (url) => send('open-url', url),
    statusBar: (text) => ui.setStatusText(text),
    print: (ctx) => ui.printDocument(ctx, true),
    exportPdf: (ctx, p) => ui.exportPdf(ctx, p),
    fileDialog: (req: FileDialogRequest) => sendSync<string[] | null>('file-dialog', req),
    confirmSave: (_ctx, name) => sendSync('confirm-save', name) ?? 'cancel',
    askPassword: (fileName, wrong) => sendSync<string | null>('prompt', {
      kind: 'password', lang: ui.lang, title: ui.lang === 'tr' ? 'Parola' : 'Password', def: '',
      prompt: (wrong ? (ui.lang === 'tr' ? 'Parola yanlış. ' : 'The password is incorrect. ') : '') + (ui.lang === 'tr' ? `"${fileName}" belgesi parola korumalı. Açmak için parolayı girin:` : `"${fileName}" is protected. Enter the password to open it:`),
    }),
    documentOpened: (ctx) => ui.documentOpened(ctx),
    documentClosed: (ctx) => ui.documentClosed(ctx),
    documentActivated: (ctx) => ui.documentActivated(ctx),
    documentSaved: (ctx) => ui.documentSaved(ctx),
    windowChanged: (ctx) => ui.windowChanged(ctx),
    allowMacros: (ctx) => ui.allowMacros(ctx),
    reportMacroError: (err, ctx) => ui.reportMacroError(err, ctx),
    showUserForm: (form, modal) => showForm(ui, form, modal),
    hideUserForm: (form) => { sendSync('form:update', form.id, form.takeUpdates()); ui.modeless.delete(form.id); },
    checkInterrupt: () => {
      const now = Date.now();
      if (now - lastInterruptCheck < 150) return false;
      lastInterruptCheck = now;
      if (!sendSync<boolean>('interrupt:check')) return false;
      // like Word: "Code execution has been interrupted" [Continue] [End]
      const r = sendSync<number>('msgbox', ui.lang === 'tr' ? 'Kod yürütme kesildi.\n\nDevam etmek için Evet\'i, makroyu sonlandırmak için Hayır\'ı seçin.' : 'Code execution has been interrupted.\n\nChoose Yes to continue or No to end the macro.', 4 + 48, 'Microsoft Visual Basic');
      return r !== 6;
    },
    macroStateChanged: (running) => ui.macroStateChanged(running),
    beep: () => send('beep'),
    // SharedArrayBuffer/Atomics.wait are not available in a renderer that is not cross-origin
    // isolated: the main process answers the synchronous message after the delay
    sleep: (ms) => { if (ms > 0) sendSync('sleep', Math.min(ms, 600000)); },
    shell: (cmd, _style) => {
      const child = spawn(cmd, { shell: true, detached: true, stdio: 'ignore' });
      child.unref();
      return child.pid ?? 0;
    },
    refresh: () => ui.refreshDuringMacro(),
    setTimer: (ms, fn) => { setTimeout(() => ui.runSafely(fn), Math.max(0, ms)); },
    quit: () => send('quit'),
    createObject: () => null,
    saveNormal: (normal) => {
      try {
        fs.mkdirSync(path.dirname(ui.normalPath), { recursive: true });
        fs.writeFileSync(ui.normalPath, writeDocx(normal, 'dotm'));
      } catch (e) { console.error('Normal.dotm', e); }
    },
    appPath: ui.info.appPath,
    startupPath: path.join(ui.info.userData, 'Startup'),
    osVersion: ui.info.osVersion,
  };
}

/**
 * Show a UserForm in its own window. A modal form runs an event loop here: wait for the
 * next user event (the macro stays blocked inside Show, as in VBA), run its event procedure,
 * send the controls that changed back to the window, until the form is hidden or unloaded.
 */
function showForm(ui: UI, form: UserFormBase, modal: boolean) {
  sendSync('form:open', form.state(), modal);
  if (!modal) { ui.modeless.set(form.id, form); return; }
  try {
    while (form.visible) {
      const ev = sendSync<any>('form:wait', form.id);
      if (!ev || ev.closed) { if (form.visible) form.visible = false; break; }
      try {
        form.uiEvent(ev);
      } finally {
        const u = form.takeUpdates();
        if (form.visible || u.closed) sendSync('form:update', form.id, u);
      }
    }
  } finally {
    sendSync('form:close', form.id);
  }
}

/** Events of modeless forms arrive asynchronously. */
export function listenModelessForms(ui: UI) {
  on('form:event', (id: number, ev: any) => {
    const form = ui.modeless.get(id);
    if (!form) return;
    if (ev.closed) { ui.modeless.delete(id); form.visible = false; return; }
    ui.runSafely(() => {
      const ctx = ui.app.currentCtx();
      if (form.interp && ctx) ui.app.runIn(form.interp, ctx, () => form.uiEvent(ev));
      else form.uiEvent(ev);
    });
    const u = form.takeUpdates();
    sendSync('form:update', id, u);
    if (u.closed) ui.modeless.delete(id);
  });
}

export function describeError(e: any): { number: number; description: string } {
  if (e instanceof MacroError) return { number: e.info.number, description: e.info.description };
  if (e instanceof VbRuntimeError) return { number: e.number, description: e.description ?? '' };
  return { number: 0, description: String(e?.message ?? e) };
}
