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
import { createDevicePanel } from './device-panel.js';
import { choice, finite, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { errorText } from '@mokrew/contracts/schema';
import type { RuntimeConnection, RuntimeMode, SshPrompt } from '@mokrew/contracts/server';
import type { Label } from '@mokrew/workbench/workbench-ui';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

const readRuntimeStatus = reader(shape({
  mode: optional(choice('desktop', 'tui', 'persistent')), url: optional(text), directory: optional(text),
  pid: optional(finite), connections: optional(finite), activeTurns: optional(finite),
}), 'runtime.status');

const modes: Record<RuntimeMode, Label> = {
  desktop: 'runtimeDesktopOwned', tui: 'runtimeTuiOwned', persistent: 'runtimePersistent',
};

export function createRuntimePanel(app: Workbench, body: HTMLElement): Panel {
  const controller = new AbortController();
  const signal = controller.signal;
  const address = new URL('/', location.href);
  const link = element('a', '', address.href);
  link.href = address.href;
  link.target = '_blank';
  link.rel = 'noopener';
  const copy = textButton(app.tr('copyRuntimeLink'), () => app.act(() => navigator.clipboard.writeText(address.href)), 'copy');
  const local = element('span', '', app.tr('connecting'));
  const current = element('span', '', app.tr('runtimeLocal'));
  const currentActions = element('div', 'runtime-actions');
  const disconnect = button(app.tr('sshDisconnect'), () => app.act(() => app.selectRuntime('disconnect')), undefined, 'text-button');
  disconnect.hidden = true;
  currentActions.append(current, disconnect);
  const addressActions = element('div', 'runtime-actions');
  addressActions.append(link, copy);
  for (const [name, value] of [
    ['runtimeConnection', currentActions], ['runtimeLocalService', local], ['runtimeAddress', addressActions],
  ] as const) {
    const row = element('div', 'setting-row');
    row.append(element('span', '', app.tr(name)), value);
    body.append(row);
  }
  void app.api('runtime.status', {}, signal, false, true).then(readRuntimeStatus).then(state => {
    local.textContent = app.tr(state.mode ? modes[state.mode] : 'connected');
  }).catch((error: unknown) => { if (!signal.aborted) local.textContent = errorText(error) });

  const form = element('form', 'runtime-ssh-form');
  form.hidden = true;
  const host = input(app.tr('sshHostHint'));
  host.setAttribute('aria-label', app.tr('sshHost'));
  host.spellcheck = false;
  host.autocomplete = 'off';
  host.required = true;
  const saved = element('datalist');
  saved.id = 'runtime-saved-ssh-hosts';
  host.setAttribute('list', saved.id);
  const connect = element('button', 'primary-button', app.tr('connect'));
  connect.type = 'submit';
  const cancel = button(app.tr('cancel'), () => app.act(async () => {
    if (state?.attempt) draw(await app.ssh('cancel', { id: state.attempt.id }, signal));
  }), undefined, 'text-button');
  cancel.hidden = true;
  const actions = element('div', 'runtime-actions');
  actions.append(connect, cancel);
  form.append(field(app.tr('sshHost'), host), saved, actions);
  const prompt = element('div', 'runtime-ssh-prompt');
  const feedback = element('p', 'runtime-ssh-feedback');
  feedback.setAttribute('role', 'status');
  body.append(form, feedback, prompt);
  createDevicePanel(app,body,signal);

  let state: RuntimeConnection | undefined;
  let busy = false;
  let polling = false;
  let switching = false;
  let promptId: string | undefined;
  let hosts = '';
  let inputError = '';

  function showPrompt(challenge?: SshPrompt, attempt?: string): void {
    if (challenge?.id === promptId) return;
    promptId = challenge?.id;
    prompt.replaceChildren();
    if (!challenge || !attempt) return;
    const message = element('pre', '', challenge.text);
    const controls = element('form', 'runtime-actions');
    const answer = input(app.tr('sshAnswer'), '', 'password');
    answer.autocomplete = 'off';
    if (challenge.kind === 'secret') controls.append(field(app.tr('sshAnswer'), answer));
    const submit = element('button', 'primary-button', app.tr(challenge.kind === 'confirm' ? 'sshTrust' : 'connect'));
    submit.type = 'submit';
    controls.append(submit);
    controls.addEventListener('submit', event => {
      event.preventDefault();
      const response = challenge.kind === 'confirm' ? 'yes' : challenge.kind === 'notice' ? '' : answer.value;
      answer.value = '';
      submit.disabled = true;
      void app.ssh('answer', { id: attempt, prompt: challenge.id, response }, signal).then(draw).catch((error: unknown) => {
        if (!signal.aborted) {
          feedback.textContent = inputError = errorText(error);
          submit.disabled = false;
        }
      });
    });
    prompt.append(message, controls);
    (challenge.kind === 'secret' ? answer : submit).focus();
  }

  function controls(): void {
    const connecting = state?.attempt?.state === 'connecting';
    host.disabled = !state?.available || connecting || busy || switching;
    connect.disabled = host.disabled || !host.value.trim();
    connect.textContent = state?.target && !state.target.online && host.value.trim() === state.target.host
      ? app.tr('sshReconnect') : app.tr('connect');
    cancel.hidden = !connecting || switching;
    disconnect.disabled = switching;
  }

  function draw(next: RuntimeConnection): void {
    if (signal.aborted) return;
    state = next;
    form.hidden = false;
    const { target, attempt } = next;
    current.textContent = target ? app.tr(target.online ? 'runtimeRemote' : 'runtimeRemoteOffline', { host: target.host })
      : app.tr('runtimeLocal');
    disconnect.hidden = !target;
    if (!host.value && target) host.value = target.host;
    const list = JSON.stringify(next.hosts);
    if (list !== hosts) {
      hosts = list;
      saved.replaceChildren(...next.hosts.map(value => {
        const option = element('option');
        option.value = value;
        return option;
      }));
    }
    feedback.textContent = !next.available ? app.tr('sshUnavailable') : inputError || (attempt?.error
      ?? (attempt?.state === 'connecting' ? app.tr('sshConnecting', { host: attempt.host }) : !target?.online ? target?.error ?? '' : ''));
    showPrompt(attempt?.prompt, attempt?.id);
    controls();
  }

  host.addEventListener('input', () => { inputError = ''; controls() });
  form.addEventListener('submit', event => {
    event.preventDefault();
    if (connect.disabled) return;
    busy = true;
    inputError = '';
    const value = host.value.trim();
    feedback.textContent = app.tr('sshConnecting', { host: value });
    controls();
    void app.ssh('connect', { host: value }).then(next => {
      if (signal.aborted && next.attempt) return app.ssh('cancel', { id: next.attempt.id }).then(() => {});
      draw(next);
      return undefined;
    }).catch((error: unknown) => { if (!signal.aborted) feedback.textContent = inputError = errorText(error) })
      .finally(() => { busy = false; controls() });
  });

  async function refresh(): Promise<void> {
    if (polling || busy || switching || signal.aborted) return;
    polling = true;
    try {
      const next = await app.ssh('status', {}, signal);
      draw(next);
      if (next.attempt?.state === 'ready') {
        switching = true;
        controls();
        await app.selectRuntime('use', { id: next.attempt.id });
      }
    } catch (error) {
      if (!signal.aborted && (state || errorText(error) !== '运行端不支持 SSH 连接管理')) feedback.textContent = errorText(error);
      if (switching) switching = false;
      controls();
    } finally { polling = false }
  }
  void refresh();
  const timer = window.setInterval(() => { void refresh() }, 350);
  return { key: 'runtime', dispose: () => {
    controller.abort();
    window.clearInterval(timer);
    if (!switching && state?.attempt) void app.ssh('cancel', { id: state.attempt.id }).catch(() => {});
  } };
}
