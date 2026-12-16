/** Thin wrapper around Electron's ipcRenderer (the renderer runs with nodeIntegration). */
import type { IpcRenderer } from 'electron';

let ipc: IpcRenderer | null = null;
try {
  // eslint-disable-next-line @typescript-eslint/no-var-requires
  ipc = require('electron').ipcRenderer as IpcRenderer;
} catch { ipc = null; }

export const hasIpc = () => !!ipc;
export function sendSync<T = any>(channel: string, ...args: any[]): T { return ipc ? ipc.sendSync(channel, ...args) : (undefined as any); }
export function send(channel: string, ...args: any[]) { ipc?.send(channel, ...args); }
export function on(channel: string, fn: (...args: any[]) => void) { ipc?.on(channel, (_e, ...args) => fn(...args)); }

export interface AppInfo {
  lang: 'tr' | 'en'; userData: string; documents: string; home: string; temp: string; appPath: string; version: string;
  platform: string; userName: string; osVersion: string; isPackaged: boolean;
}
export function appInfo(): AppInfo {
  const i = sendSync<AppInfo>('app:info');
  if (i) return i;
  return { lang: 'tr', userData: '.', documents: '.', home: '.', temp: '/tmp', appPath: '.', version: '0.1.0', platform: 'darwin', userName: '', osVersion: '', isPackaged: false };
}
