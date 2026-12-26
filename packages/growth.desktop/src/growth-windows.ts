/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { randomUUID } from 'node:crypto';
import type { BrowserWindow, IpcMainInvokeEvent } from 'electron';

const prefix = 'mokrew-growth-';

/** Each workbench document owns its reservations and the views it mounted. */
export function installGrowthWindows(owner: BrowserWindow, allowed: (event: IpcMainInvokeEvent) => boolean, headless: boolean) {
  const contents = owner.webContents;
  const pending = new Map<string, { expires: number; consumed: boolean }>();
  const children = new Set<BrowserWindow>();

  contents.ipc.handle('mokrew/growth-window', event => {
    if (!allowed(event)) throw new Error('窗口身份无效');
    const now = Date.now();
    for (const [name, reservation] of pending) if (reservation.expires <= now) pending.delete(name);
    const name = prefix + randomUUID();
    pending.set(name, { expires: now + 5000, consumed: false });
    return name;
  });

  function open({ frameName, url, features, postBody }: Electron.HandlerDetails): Electron.WindowOpenHandlerResponse | undefined {
    if (!frameName.startsWith(prefix)) return;
    const reservation = pending.get(frameName);
    if (!reservation || reservation.consumed || reservation.expires <= Date.now()
      || url !== 'about:blank' || features || postBody) return { action: 'deny' };
    reservation.consumed = true;
    return { action: 'allow', overrideBrowserWindowOptions: {
      width: 960, height: 720, minWidth: 320, minHeight: 240, show: !headless,
      webPreferences: { nodeIntegration: false, contextIsolation: true, sandbox: true },
    } };
  }

  function attach(child: BrowserWindow, { frameName, url }: Electron.DidCreateWindowDetails) {
    if (!frameName.startsWith(prefix)) return false;
    const reservation = pending.get(frameName);
    pending.delete(frameName);
    if (!reservation?.consumed || url !== 'about:blank') {
      child.destroy();
      return true;
    }
    children.add(child);
    child.once('closed', () => children.delete(child));
    child.webContents.on('will-navigate', event => event.preventDefault());
    child.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
    return true;
  }

  function reset() {
    pending.clear();
    for (const child of children) if (!child.isDestroyed()) child.destroy();
    children.clear();
  }
  contents.on('did-start-navigation', event => { if (event.isMainFrame && !event.isSameDocument) reset() });
  contents.on('render-process-gone', reset);
  owner.once('closed', reset);
  return { open, attach };
}
