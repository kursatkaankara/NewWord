/** The InputBox / password window (blocking for the macro that asked). */
import { ipcRenderer } from 'electron';

interface PromptReq { kind: 'input' | 'password'; prompt: string; title: string; def: string; lang?: 'tr' | 'en'; wrong?: boolean }

function start() {
  const req = ipcRenderer.sendSync('prompt:get') as PromptReq | null;
  if (!req) { ipcRenderer.send('prompt:done', null); return; }
  const tr = req.lang === 'tr';
  document.title = !req.title || req.title === 'Microsoft Word' ? 'NewWord' : req.title;
  const msg = document.querySelector('.msg') as HTMLElement;
  const input = document.getElementById('value') as HTMLInputElement;
  const ok = document.getElementById('ok') as HTMLButtonElement;
  const cancel = document.getElementById('cancel') as HTMLButtonElement;
  msg.textContent = req.prompt.replace(/\r\n|\r/g, '\n');
  ok.textContent = tr ? 'Tamam' : 'OK';
  cancel.textContent = tr ? 'İptal' : 'Cancel';
  if (req.kind === 'password') input.type = 'password';
  input.value = req.def ?? '';
  let done = false;
  const finish = (v: string | null) => { if (done) return; done = true; ipcRenderer.send('prompt:done', v); };
  ok.addEventListener('click', () => finish(input.value));
  cancel.addEventListener('click', () => finish(null));
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); finish(input.value); }
    else if (e.key === 'Escape') { e.preventDefault(); finish(null); }
  });
  requestAnimationFrame(() => {
    input.focus();
    input.select();
    ipcRenderer.send('prompt:resize', document.querySelector('.wrap')!.getBoundingClientRect().height);
  });
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
else start();
