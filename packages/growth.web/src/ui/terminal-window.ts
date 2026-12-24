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
import { optionalField } from '@mokrew/contracts/field-values';
import { requiredElement } from '@mokrew/workbench/ui/elements';
import { readActionReply, readRuntimeConnection } from '@mokrew/contracts/action-results';
import { readSnapshot } from '@mokrew/workbench/action-results';
import { defaultAppearance, readAppearance, readTypography } from '@mokrew/contracts/appearance';
import { eventReader, newerThan } from '@mokrew/contracts/entries';
import { say } from '@mokrew/workbench/workbench-ui';
import type { Label } from '@mokrew/workbench/workbench-ui';
import { createTerminalView } from './hosted-views.js';
import { installTypography } from './typography.js';
import { displayTheme, systemDark } from './theme.js';

export async function showTerminalWindow(id: string): Promise<void> {
  const host = requiredElement('workbench');
  const notice = requiredElement('notice');
  // The normal activity rail and dock grid would share the terminal's height.
  host.replaceChildren();
  requiredElement('status').hidden = true;
  host.dataset.terminalWindow = '';
  host.hidden = false;
  const life = new AbortController();
  window.addEventListener('pagehide', () => life.abort(), { once: true });
  const desktop = await window.mokrew?.connection();
  const scope = desktop?.scope ?? sessionStorage.getItem('mokrew-ssh-scope');
  const token = desktop?.token || sessionStorage.getItem('mokrew-token');
  const base: Record<string, string> = { 'x-mokrew-entry': desktop ? 'desktop' : 'web' };
  if (scope) base['x-mokrew-client-scope'] = scope;
  if (token) base.authorization = 'Bearer ' + token;
  else base['x-mokrew-web-origin'] = location.origin;
  const headers = { ...base };
  const request = async (action: string, args: Record<string, unknown> = {}, local = false) => {
    const response = await fetch('/api/action', { method: 'POST', credentials: 'omit', signal: life.signal,
      headers: { ...(local ? base : headers), 'content-type': 'application/json' }, body: JSON.stringify({ action, args }) });
    const value: unknown = await response.json();
    const reply = readActionReply(value);
    if (!response.ok) throw new Error(reply.error ?? String(response.status));
    return reply.result;
  };
  const target = scope && (await request('runtime.ssh.status').then(readRuntimeConnection).catch(() => undefined))?.target;
  if (target) headers['x-mokrew-target'] = target.route;
  const state = await request('runtime.snapshot').then(readSnapshot);
  const terminal = state.terminals.find(item => item.id === id && item.presentation !== 'external');
  if (!terminal) throw new Error(say(document.documentElement.lang, 'noTerminals'));
  let panel: ReturnType<typeof createTerminalView> | undefined;
  let refreshing: Promise<void> | undefined;
  const alert = (error: unknown) => {
    if (!life.signal.aborted) notice.textContent = error instanceof Error ? error.message : String(error);
  };
  const app = {
    state, theme: displayTheme(defaultAppearance.theme), fonts: readTypography(undefined), language: defaultAppearance.language,
    api: (action: string, args?: Record<string, unknown>) => request(action, args), alert,
    act: (run: () => void | Promise<unknown>) => { void Promise.resolve().then(run).catch(alert) },
    tr: (label: Label, values?: Record<string, string | number>) => say(app.language, label, values),
    storage: (key: string) => 'mokrew-terminal-window:' + id + key,
    savedLocation: () => undefined, rememberLocation: () => {},
    openTerminalWindow: () => true,
    refresh: (): Promise<void> => refreshing ??= read().finally(() => { refreshing = undefined }),
  };
  const present = async () => {
    const preferences = readAppearance(app.state.settings);
    app.theme = displayTheme(preferences.theme);
    app.language = preferences.language;
    app.fonts = target ? readTypography(await request('settings.get', { key: 'appearance' }, true)) : preferences;
    document.documentElement.dataset.theme = app.theme;
    document.documentElement.lang = app.language;
    installTypography(app.fonts);
    panel?.update?.();
  };
  async function read(): Promise<void> {
    app.state = await request('runtime.snapshot').then(readSnapshot);
    await present();
  }
  await present();
  systemDark.addEventListener('change', () => app.act(present), { signal: life.signal });
  document.title = app.tr('terminalWindow') + ' · Mokrew';
  panel = createTerminalView(app, { name: app.tr('terminal'), type: 'terminal', ...optionalField('sessionId', terminal.sessionId),
    ...optionalField('homeWorkspaceId', terminal.homeWorkspaceId) }, host, id);
  if (panel.header) host.prepend(panel.header);
  let pending: number | undefined;
  const trigger = () => {
    if (pending !== undefined) return;
    pending = window.setTimeout(() => { pending = undefined; app.act(app.refresh) }, 42);
  };
  life.signal.addEventListener('abort', () => { window.clearTimeout(pending); panel?.dispose?.() }, { once: true });
  const follow = async (local = false) => {
    try {
      const response = await fetch('/api/events', { headers: local ? base : headers, signal: life.signal });
      if (!response.ok || !response.body) throw new Error(app.tr('eventConnectionFailed'));
      const reader = response.body.getReader();
      const consume = eventReader(cursor => { if (local || newerThan(cursor, app.state.cursor)) trigger() });
      try { for (;;) { const { value, done } = await reader.read(); if (done) break; consume(value) } }
      finally { reader.releaseLock() }
    } catch (error) { alert(error) }
  };
  void follow();
  if (target) void follow(true);
}
