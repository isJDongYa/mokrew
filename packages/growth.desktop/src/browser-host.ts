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
import { record } from './values.js';
import { session, WebContentsView } from 'electron';
import type { BrowserWindow, Rectangle } from 'electron';
import type { BrowserHost, EmbeddedPage } from '@mokrew/contracts/environment';

const partition = 'persist:mokrew-browser';
const permitted = (url: string) => url === 'about:blank' || /^https?:\/\//iu.test(url);

export class DesktopBrowser implements BrowserHost {
  private readonly pages = new Map<string, WebContentsView>();
  private selected: string | undefined;
  private window: BrowserWindow | undefined;

  bind(window: BrowserWindow): void {
    this.window = window;
    window.webContents.on('did-start-loading', () => this.hide());
    window.once('closed', () => { this.selected = undefined; this.window = undefined });
    const profile = session.fromPartition(partition);
    profile.setPermissionRequestHandler((_contents, _permission, respond) => respond(false));
    profile.setPermissionCheckHandler(() => false);
  }

  create(id: string, url: string, events: Parameters<BrowserHost['create']>[2]): EmbeddedPage {
    const view = new WebContentsView({ webPreferences: {
      partition, sandbox: true, contextIsolation: true, nodeIntegration: false, backgroundThrottling: false,
    } });
    view.setBounds({ x: 0, y: 0, width: 1024, height: 768 });
    const contents = view.webContents;
    let inputSurface: Promise<void> | undefined;
    this.pages.set(id, view);
    const changed = () => events.changed(contents.getTitle(), contents.getURL());
    contents.on('did-navigate', () => { inputSurface = undefined; changed() });
    contents.on('did-navigate-in-page', (_event, _url, isMainFrame) => { if (isMainFrame) changed() });
    contents.on('page-title-updated', changed);
    contents.on('will-frame-navigate', event => {
      if (event.isMainFrame && !permitted(event.url)) event.preventDefault();
    });
    contents.on('will-redirect', event => {
      if (event.isMainFrame && !permitted(event.url)) event.preventDefault();
    });
    contents.setWindowOpenHandler(({ url, disposition }) => {
      if (disposition !== 'other' && permitted(url)) void contents.loadURL(url).catch(() => undefined);
      return { action: 'deny' };
    });
    contents.once('destroyed', () => {
      this.hide(id);
      this.pages.delete(id);
      events.closed();
    });
    void contents.loadURL(url).catch(() => undefined);
    return {
      command: async (method, params) => {
        if (contents.isDestroyed()) throw new Error('浏览器页面已关闭');
        if (!contents.debugger.isAttached()) contents.debugger.attach('1.3');
        if (method.startsWith('Input.') && (this.selected !== id || !this.window?.isVisible())) {
          // Chromium needs a composited frame before it can hit-test a page opened in the background.
          inputSurface ??= contents.debugger.sendCommand('Page.captureScreenshot', {
            format: 'png', fromSurface: true, clip: { x: 0, y: 0, width: 1, height: 1, scale: 1 },
          }).then(() => {}, (error: unknown) => { inputSurface = undefined; throw error });
          await inputSurface;
        }
        const reply: unknown = await contents.debugger.sendCommand(method, params);
        if (!record(reply)) throw new Error('浏览器返回了无效的调试消息');
        return reply;
      },
      close: () => { if (!contents.isDestroyed()) contents.close({ waitForBeforeUnload: false }) },
    };
  }

  present(id: string, area: Rectangle): void {
    const window = this.window;
    const view = this.pages.get(id);
    if (!window || window.isDestroyed() || !view || view.webContents.isDestroyed()) return;
    const { width, height } = window.getContentBounds();
    const zoom = window.webContents.getZoomFactor();
    const left = Math.max(0, Math.floor(area.x * zoom));
    const top = Math.max(0, Math.floor(area.y * zoom));
    const right = Math.min(width, Math.ceil((area.x + area.width) * zoom));
    const bottom = Math.min(height, Math.ceil((area.y + area.height) * zoom));
    if (right <= left || bottom <= top) { this.hide(id); return }
    if (this.selected !== id) {
      this.hide();
      this.selected = id;
      window.contentView.addChildView(view);
    }
    view.setBounds({ x: left, y: top, width: right - left, height: bottom - top });
  }

  hide(id?: string): void {
    if (!this.selected || (id && this.selected !== id)) return;
    const window = this.window;
    const view = this.pages.get(this.selected);
    this.selected = undefined;
    if (window && !window.isDestroyed() && view) window.contentView.removeChildView(view);
  }
}
