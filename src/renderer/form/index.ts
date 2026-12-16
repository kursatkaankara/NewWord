/**
 * A UserForm window. The form object lives in the document window (where the macro runs);
 * this window draws its controls, sends user events (Click, Change, KeyPress, …) and applies
 * the changes that the event handlers made.
 */
import { ipcRenderer } from 'electron';
import type { ControlState, FormState, FormUpdate, UiEvent } from '../../core/om/userform';
import type { FontDesign } from '../../core/vba/forms';

const PX = 4 / 3;
const px = (pt: number) => `${Math.round(pt * PX * 100) / 100}px`;

const SYS: Record<number, string> = {
  0: '#c8c8c8', 1: '#000000', 2: '#99b4d1', 3: '#bfcddb', 4: '#f0f0f0', 5: '#ffffff', 6: '#646464', 7: '#000000', 8: '#000000',
  9: '#000000', 10: '#b4b4b4', 11: '#f4f7fc', 12: '#ababab', 13: '#0078d7', 14: '#ffffff', 15: '#f0f0f0', 16: '#a0a0a0',
  17: '#6d6d6d', 18: '#000000', 19: '#000000', 20: '#ffffff', 21: '#696969', 22: '#e3e3e3', 23: '#000000', 24: '#ffffe1',
};
function color(c: string | null | undefined): string | null {
  if (!c) return null;
  if (c.startsWith('sys:')) return SYS[+c.slice(4)] ?? null;
  return c;
}
function fontCss(f: FontDesign | null | undefined): string {
  if (!f) return '';
  const fam = `"${f.name}", Tahoma, "Segoe UI", Geneva, sans-serif`;
  const deco = [f.underline ? 'underline' : '', f.strike ? 'line-through' : ''].filter(Boolean).join(' ') || 'none';
  return `font-family:${fam};font-size:${f.size || 8}pt;font-weight:${f.bold ? 700 : 400};font-style:${f.italic ? 'italic' : 'normal'};text-decoration:${deco};`;
}

let state: FormState | null = null;
const formEl = document.getElementById('form')!;
const byName = new Map<string, { el: HTMLElement; c: ControlState; focusEl: HTMLElement }>();
/** Events sent whose update has not come back yet (text typed meanwhile must not be overwritten). */
let inflight = 0;
/** Word does not fire Enter for the control that has the focus when the form appears. */
let started = false;

function send(ev: UiEvent) {
  inflight++;
  ipcRenderer.send('form:event', ev);
}

// ------------------------------------------------------------------ rendering

function renderAll() {
  if (!state) return;
  document.title = state.caption || ' ';
  document.body.style.background = color(state.back) ?? '#f0f0f0';
  if (state.fore) document.body.style.color = color(state.fore) ?? '';
  document.body.style.cssText += fontCss(state.font);
  formEl.innerHTML = '';
  byName.clear();
  for (const c of sorted(state.controls)) formEl.append(render(c));
}

function sorted(cs: ControlState[]) { return cs.slice(); }

function baseBox(c: ControlState, cls: string, tag = 'div'): HTMLElement {
  const el = document.createElement(tag);
  el.className = `c ${cls}`;
  el.dataset.name = c.name;
  el.style.cssText = `left:${px(c.left)};top:${px(c.top)};width:${px(Math.max(0, c.width))};height:${px(Math.max(0, c.height))};` + fontCss(c.font);
  const fore = color(c.fore);
  if (fore) el.style.color = fore;
  if (!c.visible) el.style.display = 'none';
  if (!c.enabled) el.classList.add('disabled');
  if (c.tip) el.title = c.tip;
  return el;
}

function applyLook(el: HTMLElement, c: ControlState, defaultBack: string | null, opaque = true) {
  const back = color(c.back);
  if (c.backStyle === 0 && !['TextBox', 'ListBox', 'ComboBox'].includes(c.type)) el.style.background = 'transparent';
  else if (back) el.style.background = back;
  else if (defaultBack && opaque) el.style.background = defaultBack;
  const fx = ({ 1: 'fx-raised', 2: 'fx-sunken', 3: 'fx-etched', 6: 'fx-bump' } as Record<number, string>)[c.specialEffect];
  if (c.borderStyle === 1) { el.classList.add('bordered'); const bc = color(c.borderColor); if (bc) el.style.borderColor = bc; }
  else if (fx && !['TextBox', 'ListBox', 'ComboBox', 'CommandButton', 'ToggleButton', 'CheckBox', 'OptionButton'].includes(c.type)) el.classList.add(fx);
}

function alignCss(a: number): string { return a === 2 ? 'center' : a === 3 ? 'right' : 'left'; }

function tabbable(el: HTMLElement, c: ControlState) {
  el.tabIndex = c.tabStop && c.enabled && c.visible ? Math.max(0, c.tabIndex) + 1 : -1;
}

function focusEvents(el: HTMLElement, c: ControlState, onExit?: () => void) {
  el.addEventListener('focus', () => { if (started) send({ control: c.name, event: 'Enter' }); });
  el.addEventListener('blur', () => { onExit?.(); send({ control: c.name, event: 'Exit' }); });
  el.addEventListener('keydown', (e) => {
    const shift = (e.shiftKey ? 1 : 0) | (e.ctrlKey || e.metaKey ? 2 : 0) | (e.altKey ? 4 : 0);
    if (!['Shift', 'Control', 'Alt', 'Meta'].includes(e.key)) send({ control: c.name, event: 'KeyDown', key: e.keyCode, shift });
  });
  el.addEventListener('keypress', (e) => { if (e.key.length === 1 || e.key === 'Enter') send({ control: c.name, event: 'KeyPress', key: e.key === 'Enter' ? 13 : e.key.charCodeAt(0) }); });
}

function picture(c: ControlState): HTMLElement | null {
  if (!c.picture) return null;
  const img = document.createElement('img');
  img.src = c.picture;
  img.draggable = false;
  return img;
}

function render(c: ControlState): HTMLElement {
  let el: HTMLElement;
  let focusEl: HTMLElement;
  switch (c.type) {
    case 'Label': {
      el = baseBox(c, 'lbl' + (c.wordWrap === false ? ' nowrap' : ''));
      applyLook(el, c, null, false);
      el.style.textAlign = alignCss(c.align || 1);
      const p = picture(c);
      if (p) el.append(p);
      el.append(document.createTextNode(c.caption));
      el.addEventListener('click', () => c.enabled && send({ control: c.name, event: 'Click' }));
      el.addEventListener('dblclick', () => c.enabled && send({ control: c.name, event: 'DblClick' }));
      focusEl = el;
      break;
    }
    case 'CommandButton': {
      el = baseBox(c, 'btn' + (c.isDefault ? ' default' : ''), 'button');
      applyLook(el, c, null);
      const p = picture(c);
      if (p) el.append(p);
      if (c.caption) el.append(document.createTextNode(c.caption));
      (el as HTMLButtonElement).disabled = !c.enabled;
      el.addEventListener('click', () => c.enabled && send({ control: c.name, event: 'Click' }));
      el.addEventListener('dblclick', () => c.enabled && send({ control: c.name, event: 'DblClick' }));
      tabbable(el, c);
      focusEvents(el, c);
      focusEl = el;
      break;
    }
    case 'TextBox': {
      const multi = c.multiLine;
      el = baseBox(c, 'txt' + (multi && c.wordWrap === false ? ' nowrap' : ''), multi ? 'textarea' : 'input');
      const inp = el as HTMLInputElement | HTMLTextAreaElement;
      if (!multi && c.passwordChar) (inp as HTMLInputElement).type = 'password';
      inp.value = c.value == null ? '' : String(c.value);
      if (c.maxLength > 0) inp.maxLength = c.maxLength;
      inp.readOnly = c.locked;
      inp.disabled = !c.enabled;
      inp.spellcheck = false;
      inp.style.textAlign = alignCss(c.align || 1);
      const back = color(c.back);
      if (back && c.backStyle !== 0) inp.style.background = back;
      if (c.borderStyle === 0 && c.specialEffect === 0) inp.style.border = 'none';
      let atFocus = inp.value;
      inp.addEventListener('focus', () => { atFocus = inp.value; });
      inp.addEventListener('input', () => send({ control: c.name, event: 'Change', value: inp.value }));
      tabbable(el, c);
      focusEvents(el, c, () => { if (inp.value !== atFocus) send({ control: c.name, event: 'AfterUpdate' }); });
      el.addEventListener('dblclick', () => send({ control: c.name, event: 'DblClick' }));
      focusEl = el;
      break;
    }
    case 'ListBox': {
      el = baseBox(c, 'lst');
      const back = color(c.back);
      if (back) el.style.background = back;
      const cols = Math.max(1, c.columnCount === -1 ? (c.list[0]?.length ?? 1) : c.columnCount || 1);
      const multi = c.multiSelect !== 0;
      const sel = c.selected.slice();
      c.list.forEach((row, i) => {
        const r = document.createElement('div');
        const isSel = multi ? !!sel[i] : i === c.listIndex;
        r.className = 'row' + (isSel ? ' sel' : '');
        if (c.style === 1) { const cb = document.createElement('input'); cb.type = multi ? 'checkbox' : 'radio'; cb.checked = isSel; cb.tabIndex = -1; r.append(cb); }
        for (let k = 0; k < cols; k++) { const s = document.createElement('span'); s.textContent = row[k] ?? ''; r.append(s); }
        r.addEventListener('mousedown', (e) => {
          if (!c.enabled || c.locked) return;
          if (multi) {
            if (c.multiSelect === 2 && !(e.metaKey || e.ctrlKey || e.shiftKey)) { for (let j = 0; j < sel.length; j++) sel[j] = false; sel[i] = true; }
            else sel[i] = !sel[i];
            send({ control: c.name, event: 'Click', selected: c.list.map((_, j) => !!sel[j]), listIndex: i });
          } else if (i !== c.listIndex) send({ control: c.name, event: 'Click', listIndex: i });
        });
        r.addEventListener('dblclick', () => c.enabled && send({ control: c.name, event: 'DblClick' }));
        el.append(r);
      });
      el.addEventListener('keydown', (e) => {
        if (multi || !c.list.length) return;
        let i = c.listIndex;
        if (e.key === 'ArrowDown') i = Math.min(c.list.length - 1, i + 1);
        else if (e.key === 'ArrowUp') i = Math.max(0, i - 1);
        else if (e.key === 'Home') i = 0;
        else if (e.key === 'End') i = c.list.length - 1;
        else return;
        e.preventDefault();
        if (i !== c.listIndex) send({ control: c.name, event: 'Click', listIndex: i });
      });
      tabbable(el, c);
      focusEvents(el, c);
      requestAnimationFrame(() => { const s = el.querySelector('.row.sel') as HTMLElement | null; if (s && (s.offsetTop < el.scrollTop || s.offsetTop + s.offsetHeight > el.scrollTop + el.clientHeight)) el.scrollTop = s.offsetTop - 2; });
      focusEl = el;
      break;
    }
    case 'ComboBox': {
      el = baseBox(c, 'cmb');
      const back = color(c.back);
      if (back) el.style.background = back;
      if (c.style === 2) {
        const s = document.createElement('select');
        if (c.listIndex < 0) { const o = document.createElement('option'); o.value = '-1'; o.textContent = ''; s.append(o); }
        c.list.forEach((row, i) => { const o = document.createElement('option'); o.value = String(i); o.textContent = row[0] ?? ''; s.append(o); });
        s.value = String(c.listIndex);
        s.disabled = !c.enabled || c.locked;
        s.addEventListener('change', () => send({ control: c.name, event: 'Change', listIndex: +s.value }));
        el.append(s);
        focusEl = s;
      } else {
        const inp = document.createElement('input');
        const dl = document.createElement('datalist');
        dl.id = `dl-${c.name}`;
        for (const row of c.list) { const o = document.createElement('option'); o.value = row[0] ?? ''; dl.append(o); }
        inp.setAttribute('list', dl.id);
        inp.value = c.text ?? (c.value == null ? '' : String(c.value));
        inp.readOnly = c.locked;
        inp.disabled = !c.enabled;
        inp.spellcheck = false;
        inp.addEventListener('input', () => send({ control: c.name, event: 'Change', value: inp.value }));
        el.append(inp, dl);
        focusEl = inp;
      }
      tabbable(focusEl, c);
      focusEvents(focusEl, c);
      break;
    }
    case 'CheckBox': case 'OptionButton': {
      el = baseBox(c, 'chk' + (c.align === 1 && false ? ' right' : ''), 'label');
      applyLook(el, c, null, false);
      const inp = document.createElement('input');
      inp.type = c.type === 'CheckBox' ? 'checkbox' : 'radio';
      inp.checked = c.value === true || c.value === -1;
      inp.indeterminate = c.value == null;
      inp.disabled = !c.enabled;
      const cap = document.createElement('span');
      cap.textContent = c.caption;
      el.append(inp, cap);
      inp.addEventListener('click', (e) => {
        if (c.locked) { e.preventDefault(); return; }
        if (c.type === 'OptionButton') { if (c.value === true) return; send({ control: c.name, event: 'Click', value: true }); }
        else send({ control: c.name, event: 'Click', value: inp.checked });
      });
      el.addEventListener('dblclick', () => send({ control: c.name, event: 'DblClick' }));
      tabbable(inp, c);
      focusEvents(inp, c);
      focusEl = inp;
      break;
    }
    case 'ToggleButton': {
      const on = c.value === true || c.value === -1;
      el = baseBox(c, 'tgl' + (on ? ' on' : ''), 'button');
      applyLook(el, c, null);
      el.append(document.createTextNode(c.caption));
      (el as HTMLButtonElement).disabled = !c.enabled;
      el.addEventListener('click', () => !c.locked && send({ control: c.name, event: 'Click', value: !on }));
      tabbable(el, c);
      focusEvents(el, c);
      focusEl = el;
      break;
    }
    case 'Frame': {
      el = baseBox(c, 'frame');
      el.style.overflow = 'visible';
      applyLook(el, c, color(state?.back ?? null) ?? '#f0f0f0');
      if (c.caption) { const cap = document.createElement('div'); cap.className = 'cap'; cap.textContent = c.caption; el.append(cap); }
      const inner = document.createElement('div');
      inner.className = 'inner';
      for (const ch of c.children) inner.append(render(ch));
      el.append(inner);
      el.addEventListener('click', (e) => { if (e.target === el || e.target === inner) send({ control: c.name, event: 'Click' }); });
      focusEl = el;
      break;
    }
    case 'MultiPage': case 'TabStrip': {
      el = baseBox(c, 'mp');
      const tabs = document.createElement('div');
      tabs.className = 'tabs';
      const body = document.createElement('div');
      body.className = 'mp-body';
      const sel = Math.max(0, Number(c.value) || 0);
      const captions = c.type === 'MultiPage' ? c.children.map((p) => p.caption || p.name) : c.list.map((r) => r[0] ?? '');
      captions.forEach((cap, i) => {
        const t = document.createElement('div');
        t.className = 'tab' + (i === sel ? ' on' : '');
        t.textContent = cap;
        t.addEventListener('mousedown', () => { if (c.enabled && i !== sel) send({ control: c.name, event: 'Change', value: i }); });
        tabs.append(t);
      });
      if (c.type === 'MultiPage') {
        const page = c.children[sel];
        if (page) {
          const inner = document.createElement('div');
          inner.className = 'page-inner';
          const pb = color(page.back);
          if (pb) inner.style.background = pb;
          for (const ch of page.children) inner.append(render(ch));
          body.append(inner);
        }
      } else {
        body.style.background = 'transparent';
      }
      el.append(tabs, body);
      focusEl = el;
      break;
    }
    case 'ScrollBar': {
      const vertical = c.orientation === 0 || (c.orientation === -1 && c.height > c.width);
      el = baseBox(c, 'sb' + (vertical ? ' v' : ''));
      const dec = document.createElement('button'); dec.textContent = vertical ? '▲' : '◀';
      const inc = document.createElement('button'); inc.textContent = vertical ? '▼' : '▶';
      const range = document.createElement('input');
      range.type = 'range';
      const lo = Math.min(c.min, c.max), hi = Math.max(c.min, c.max);
      range.min = String(lo); range.max = String(hi); range.step = '1';
      range.value = String(Number(c.value) || 0);
      range.disabled = !c.enabled;
      const size = px(Math.min(c.width, c.height));
      dec.style.width = inc.style.width = vertical ? '100%' : size;
      dec.style.height = inc.style.height = vertical ? size : '100%';
      const setV = (v: number) => send({ control: c.name, event: 'Change', value: Math.max(lo, Math.min(hi, v)) });
      range.addEventListener('input', () => setV(+range.value));
      dec.addEventListener('click', () => setV((Number(c.value) || 0) - (c.smallChange || 1) * (c.min <= c.max ? 1 : -1)));
      inc.addEventListener('click', () => setV((Number(c.value) || 0) + (c.smallChange || 1) * (c.min <= c.max ? 1 : -1)));
      el.append(dec, range, inc);
      tabbable(range, c);
      focusEvents(range, c);
      focusEl = range;
      break;
    }
    case 'SpinButton': {
      const vertical = c.orientation === 0 || (c.orientation === -1 && c.height >= c.width);
      el = baseBox(c, 'spin' + (vertical ? '' : ' h'));
      const up = document.createElement('button'); up.textContent = vertical ? '▲' : '▶';
      const down = document.createElement('button'); down.textContent = vertical ? '▼' : '◀';
      up.disabled = down.disabled = !c.enabled;
      let timer: any = null;
      const hold = (event: 'SpinUp' | 'SpinDown') => {
        send({ control: c.name, event });
        let delay = 400;
        const rep = () => { send({ control: c.name, event }); delay = 60; timer = setTimeout(rep, delay); };
        timer = setTimeout(rep, delay);
      };
      const stop = () => { clearTimeout(timer); timer = null; };
      up.addEventListener('mousedown', () => hold('SpinUp'));
      down.addEventListener('mousedown', () => hold('SpinDown'));
      for (const b of [up, down]) { b.addEventListener('mouseup', stop); b.addEventListener('mouseleave', stop); b.tabIndex = -1; }
      el.append(up, down);
      tabbable(el, c);
      el.addEventListener('keydown', (e) => {
        if (e.key === 'ArrowUp' || e.key === 'ArrowRight') { e.preventDefault(); send({ control: c.name, event: 'SpinUp' }); }
        else if (e.key === 'ArrowDown' || e.key === 'ArrowLeft') { e.preventDefault(); send({ control: c.name, event: 'SpinDown' }); }
      });
      focusEl = el;
      break;
    }
    case 'Image': {
      el = baseBox(c, 'img');
      applyLook(el, c, null, false);
      if (c.picture) el.style.backgroundImage = `url("${c.picture}")`;
      el.addEventListener('click', () => send({ control: c.name, event: 'Click' }));
      el.addEventListener('dblclick', () => send({ control: c.name, event: 'DblClick' }));
      focusEl = el;
      break;
    }
    default: {
      el = baseBox(c, 'lbl');
      el.style.border = '1px dashed #999';
      el.textContent = c.caption || c.name;
      focusEl = el;
    }
  }
  byName.set(c.name.toLowerCase(), { el, c, focusEl });
  return el;
}

// ------------------------------------------------------------------ updates from the form object

function apply(u: FormUpdate & { replace?: boolean }) {
  inflight = Math.max(0, inflight - 1);
  if (!state) return;
  if (u.form) {
    state.caption = u.form.caption; state.width = u.form.width; state.height = u.form.height; state.back = u.form.back;
    document.title = u.form.caption || ' ';
    document.body.style.background = color(u.form.back) ?? '#f0f0f0';
  }
  const active = document.activeElement as HTMLElement | null;
  const activeName = active?.closest('[data-name]')?.getAttribute('data-name')?.toLowerCase() ?? null;
  if (u.replace) {
    state.controls = u.controls;
    const sel = active instanceof HTMLInputElement || active instanceof HTMLTextAreaElement ? [active.selectionStart, active.selectionEnd] : null;
    renderAll();
    if (activeName && !u.focus) restoreFocus(activeName, sel);
  } else {
    for (const c of u.controls) updateControl(c, activeName);
  }
  if (u.focus) {
    const f = byName.get(u.focus.toLowerCase());
    if (f && document.activeElement !== f.focusEl) f.focusEl.focus();
  }
}

function restoreFocus(name: string, sel: (number | null)[] | null) {
  const f = byName.get(name);
  if (!f) return;
  f.focusEl.focus();
  if (sel && (f.focusEl instanceof HTMLInputElement || f.focusEl instanceof HTMLTextAreaElement)) {
    try { f.focusEl.setSelectionRange(sel[0], sel[1]); } catch { /* not a text input */ }
  }
}

function updateControl(c: ControlState, activeName: string | null) {
  const key = c.name.toLowerCase();
  const cur = byName.get(key);
  if (!cur) return;
  const isActive = activeName === key;
  // a text box being typed in: update in place so the caret stays
  if (isActive && (c.type === 'TextBox' || (c.type === 'ComboBox' && c.style !== 2))) {
    const inp = cur.focusEl as HTMLInputElement | HTMLTextAreaElement;
    const sameShape = cur.c.left === c.left && cur.c.top === c.top && cur.c.width === c.width && cur.c.height === c.height && cur.c.visible === c.visible && cur.c.enabled === c.enabled && cur.c.multiLine === c.multiLine;
    if (sameShape) {
      const v = c.type === 'ComboBox' ? (c.text ?? String(c.value ?? '')) : (c.value == null ? '' : String(c.value));
      if (inflight === 0 && inp.value !== v) { inp.value = v; inp.setSelectionRange(v.length, v.length); }
      inp.readOnly = c.locked;
      const fore = color(c.fore); cur.el.style.color = fore ?? '';
      const back = color(c.back); if (back && c.type === 'TextBox') inp.style.background = back;
      cur.c = c;
      return;
    }
  }
  const sel = isActive && (cur.focusEl instanceof HTMLInputElement || cur.focusEl instanceof HTMLTextAreaElement) ? [cur.focusEl.selectionStart, cur.focusEl.selectionEnd] : null;
  const scroll = cur.el.scrollTop;
  // drop the old entries of a container's children
  const dropChildren = (cs: ControlState[]) => { for (const ch of cs) { byName.delete(ch.name.toLowerCase()); dropChildren(ch.children); } };
  dropChildren(cur.c.children);
  const el = render(c);
  cur.el.replaceWith(el);
  el.scrollTop = scroll;
  if (isActive) restoreFocus(key, sel);
}

// ------------------------------------------------------------------ keyboard: Default / Cancel buttons

document.addEventListener('keydown', (e) => {
  if (!state) return;
  const all = [...byName.values()];
  if (e.key === 'Enter') {
    const t = e.target as HTMLElement;
    if (t instanceof HTMLTextAreaElement) return;
    if (t instanceof HTMLButtonElement) return; // the button's own click
    const def = all.find((x) => x.c.type === 'CommandButton' && x.c.isDefault && x.c.enabled && x.c.visible);
    if (def) { e.preventDefault(); send({ control: def.c.name, event: 'Click' }); }
  } else if (e.key === 'Escape') {
    const cancel = all.find((x) => x.c.type === 'CommandButton' && x.c.isCancel && x.c.enabled && x.c.visible);
    if (cancel) { e.preventDefault(); send({ control: cancel.c.name, event: 'Click' }); }
  }
});
formEl.addEventListener('click', (e) => { if (e.target === formEl) send({ control: null, event: 'Click' }); });
formEl.addEventListener('dblclick', (e) => { if (e.target === formEl) send({ control: null, event: 'DblClick' }); });

ipcRenderer.on('form:apply', (_e, u: FormUpdate) => apply(u));

function start() {
  state = ipcRenderer.sendSync('form:get-state') as FormState | null;
  renderAll();
  // first control in tab order gets the focus, as in Word
  const first = [...byName.values()].filter((x) => x.focusEl.tabIndex > 0).sort((a, b) => a.focusEl.tabIndex - b.focusEl.tabIndex)[0];
  first?.focusEl.focus({ preventScroll: true });
  started = true;
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
else start();
