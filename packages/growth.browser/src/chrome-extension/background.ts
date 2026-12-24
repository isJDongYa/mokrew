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
import { hosts } from './native-host.js';
import { isDecision, isEnvelope, isRequest } from './protocol.js';
import type { Command, ExtensionInventory, Prompt, Scope, Selection } from './protocol.js';

type Pending = Prompt & { url: string; resolve(choice: Selection): void; reject(error: Error): void };
const ports = new Map<string, chrome.runtime.Port>();
const requests = new Map<string, Pending>();

async function inventory(): Promise<ExtensionInventory> {
  const [windows, tabs, groups, targets] = await Promise.all([
    chrome.windows.getAll({ windowTypes: ['normal', 'popup'] }),
    chrome.tabs.query({}),
    chrome.tabGroups.query({}),
    chrome.debugger.getTargets(),
  ]);
  const targetByTab = new Map<number, string>();
  for (const target of targets) {
    if (target.type === 'page' && target.tabId !== undefined) targetByTab.set(target.tabId, target.id);
  }
  return {
    windows: windows.flatMap(({ incognito, id, focused }) => incognito || id === undefined ? [] : [{ id, focused }]),
    tabs: tabs.flatMap(({ id, windowId, groupId, index, active, incognito }) => {
      if (incognito || id === undefined) return [];
      const target = targetByTab.get(id);
      return target === undefined ? [] : [{ id, windowId, groupId, index, active, target }];
    }),
    groups: groups.filter(group => windows.some(window => window.id === group.windowId && !window.incognito)),
  };
}

async function share(kind: Scope, title: string) {
  const state = await inventory();
  const tabs = await chrome.tabs.query({});
  const titles = new Map(tabs.map(tab => [tab.id, tab.title || tab.url]));
  const windowTitles = new Map(tabs.filter(tab => tab.active).map(tab => [tab.windowId, tab.title || tab.url]));
  const prefix = kind === 'window' ? 'Window' : kind === 'group' ? 'Group' : 'Tab';
  const candidates = kind === 'window' ? state.windows.filter(window => state.tabs.some(tab => tab.windowId === window.id))
    : kind === 'group' ? state.groups : state.tabs;
  const options = candidates.map(item => ({ id: item.id, label: (kind === 'window' ? windowTitles.get(item.id)
    : kind === 'group' ? ('title' in item ? item.title : undefined) : titles.get(item.id)) || prefix + ' ' + item.id }));
  if (!options.length) throw new Error('No shareable browser resources are open');
  const token = crypto.randomUUID();
  const url = chrome.runtime.getURL('share.html') + '?request=' + token;
  let expiry: ReturnType<typeof setTimeout> | undefined;
  let tab: number | undefined;
  try {
    return await new Promise<Selection>((resolve, reject) => {
      expiry = setTimeout(() => reject(new Error('Chrome sharing request expired')), 70000);
      requests.set(token, { url, kind, title, options, resolve, reject });
      chrome.tabs.create({ url }).then(created => { tab = created.id; }, reject);
    });
  } finally {
    clearTimeout(expiry);
    requests.delete(token);
    if (tab !== undefined) {
      const current = await chrome.tabs.get(tab).catch(() => undefined);
      if (current?.url === url) await chrome.tabs.remove(tab).catch(() => {});
    }
  }
}

chrome.runtime.onMessage.addListener((message: unknown, sender, reply) => {
  if (!isDecision(message)) return;
  const request = requests.get(message.request);
  if (!request || sender.id !== chrome.runtime.id || sender.url !== request.url) return;
  if (message.action === 'list') reply({ title: request.title, kind: request.kind, options: request.options });
  if (message.action === 'allow' && request.options.some(item => item.id === message.id)) {
    request.resolve({ id: message.id, kind: request.kind });
    reply({ ok: true });
  }
  if (message.action === 'deny') { request.reject(new Error('Chrome sharing was denied')); reply({ ok: true }); }
});

async function handle({ method, params }: Command) {
  switch (method) {
    case 'inventory': return inventory();
    case 'share': return share(params.kind, params.title);
    case 'window.focus': return chrome.windows.update(params.windowId, { focused: true, state: 'normal' });
    case 'window.close': await chrome.windows.remove(params.windowId); return null;
    case 'tab.create': return chrome.tabs.create({ windowId: params.windowId, url: params.url });
    case 'tab.focus': {
      const tab = await chrome.tabs.update(params.tabId, { active: true });
      if (tab) await chrome.windows.update(tab.windowId, { focused: true });
      return tab;
    }
    case 'tab.move': return chrome.tabs.move(params.tabId, { windowId: params.windowId, index: params.index });
    case 'tab.close': await chrome.tabs.remove(params.tabId); return null;
    case 'group.create': {
      const id = await chrome.tabs.group({ tabIds: params.tabIds, createProperties: { windowId: params.windowId } });
      try { return await chrome.tabGroups.update(id, params.properties); }
      catch (error) { await chrome.tabs.ungroup(params.tabIds).catch(() => {}); throw error; }
    }
    case 'group.update': return chrome.tabGroups.update(params.groupId, params.properties);
    case 'group.add': return chrome.tabs.group({ groupId: params.groupId, tabIds: params.tabIds });
    case 'group.move': return chrome.tabGroups.move(params.groupId, { index: params.index });
    case 'group.ungroup': await chrome.tabs.ungroup(params.tabIds); return null;
    default: throw new Error('Unsupported Chrome operation');
  }
}

function connect() {
  for (const name of hosts) {
    if (ports.has(name)) continue;
    const port = chrome.runtime.connectNative(name);
    ports.set(name, port);
    port.onDisconnect.addListener(() => { void chrome.runtime.lastError; ports.delete(name); });
    port.onMessage.addListener(async (message: unknown) => {
      if (!isEnvelope(message)) return;
      let result: { result: Awaited<ReturnType<typeof handle>> } | { error: string };
      try {
        if (!isRequest(message)) throw new Error('Invalid Chrome operation');
        result = { result: await handle(message) };
      }
      catch (error) { result = { error: error instanceof Error ? error.message : String(error) }; }
      if (ports.get(name) === port) port.postMessage({ id: message.id, ...result });
    });
  }
}

function start() {
  connect();
  void chrome.alarms.create('mokrew-reconnect', { periodInMinutes: 0.5 });
}
chrome.runtime.onInstalled.addListener(start);
chrome.runtime.onStartup.addListener(start);
chrome.action.onClicked.addListener(start);
chrome.alarms.onAlarm.addListener(alarm => { if (alarm.name === 'mokrew-reconnect') connect(); });
