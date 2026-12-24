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
import type { BrowserHost, EmbeddedPage } from '@mokrew/contracts/environment';
import { record, string } from '@mokrew/contracts/schema';
import type { RuntimeChannel } from './runtime-channel.js';

type PageEvents = Parameters<BrowserHost['create']>[2];
type DesktopHost = { channel: RuntimeChannel; token: string; pages: Map<string, PageEvents> };

export class LinkedBrowserHost implements BrowserHost {
  private host: DesktopHost | undefined;

  available(): boolean { return this.host?.channel.active === true }
  token(): string | undefined { return this.available() ? this.host?.token : undefined }

  attach(channel: RuntimeChannel): string {
    if (this.available()) throw new Error('运行端已连接一个桌面浏览器宿主');
    const host: DesktopHost = { channel, token: randomUUID(), pages: new Map<string, PageEvents>() };
    this.host = host;
    void channel.closed.then(() => {
      if (this.host === host) this.host = undefined;
      for (const events of host.pages.values()) events.closed();
      host.pages.clear();
    });
    return host.token;
  }

  private remove(host: DesktopHost, id: string): void {
    const events = host.pages.get(id);
    if (host.pages.delete(id)) events?.closed();
  }

  event(channel: RuntimeChannel, method: string, args: Record<string, unknown>): void {
    const host = this.host;
    if (!host || host.channel !== channel) throw new Error('浏览器宿主身份无效');
    const id = string(args.id, '页面 ID');
    if (method === 'browser.closed') this.remove(host, id);
    else if (method === 'browser.changed') host.pages.get(id)?.changed(String(args.title ?? ''), String(args.url ?? ''));
    else throw new Error('未知桌面浏览器事件');
  }

  create(id: string, url: string, events: PageEvents): EmbeddedPage {
    const host = this.host;
    if (!host || !host.channel.active) throw new Error('桌面浏览器宿主已断开');
    host.pages.set(id, events);
    const created = host.channel.call('browser.create', { id, url });
    void created.catch(() => this.remove(host, id));
    return {
      command: async (method, params) => {
        await created;
        return host.channel.call('browser.command', { id, method, params }).then(record);
      },
      close: () => {
        this.remove(host, id);
        void host.channel.call('browser.close', { id }).catch(() => {});
      },
    };
  }
}

export function desktopBrowserCommands(browser: BrowserHost, channel: () => RuntimeChannel) {
  const pages = new Map<string, EmbeddedPage>();
  return {
    async handle(method: string, args: Record<string, unknown>): Promise<unknown> {
      const id = string(args.id, '页面 ID');
      if (method === 'browser.create') {
        if (pages.has(id)) throw new Error('桌面浏览器页面已经存在');
        const url = string(args.url, '页面地址');
        if (url !== 'about:blank' && !/^https?:\/\//iu.test(url)) throw new Error('浏览器页面地址无效');
        const link = channel();
        pages.set(id, browser.create(id, url, {
          changed: (title, address) => { void link.call('browser.changed', { id, title, url: address }).catch(() => {}) },
          closed: () => {
            pages.delete(id);
            void link.call('browser.closed', { id }).catch(() => {});
          },
        }));
        return;
      }
      if (method === 'browser.close') { pages.get(id)?.close(); pages.delete(id); return }
      const page = pages.get(id);
      if (method !== 'browser.command' || !page) throw new Error('桌面浏览器页面不可用');
      return page.command(string(args.method, '页面操作'), record(args.params));
    },
    dispose(): void {
      for (const page of pages.values()) page.close();
      pages.clear();
    },
  };
}
