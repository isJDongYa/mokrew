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
import { reader, shape, text } from '@mokrew/contracts/response-checks';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

const readExtensionPath = reader(shape({path: text}), 'browser.extension.install');

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

export function createExternalBrowsersPanel(app: Workbench, host: HTMLElement): Panel {
  const rows = (app.state?.externalBrowsers ?? []).map(browser => {
    const section = element('section', 'external-browser-row');
    section.dataset.externalBrowser = browser.id;
    const heading = element('div', 'external-browser-heading');
    const status = element('span', 'external-browser-status muted');
    status.setAttribute('role', 'status');
    heading.append(element('h3', '', browser.name), status);
    const setup = element('div', 'external-browser-setup');
    const instructions = element('p', 'muted', app.tr('externalBrowserSetup', {
      browser: browser.name, version: browser.minimumVersion,
    }));
    const settings = input(app.tr('externalBrowserSetupAddress'), browser.settingsUrl);
    settings.readOnly = true;
    settings.addEventListener('focus', () => settings.select());
    const settingsRow = element('div', 'external-browser-settings');
    const copy = button(app.tr('copy'), () => app.act(async () => {
      settings.select();
      if (navigator.clipboard) {
        await navigator.clipboard.writeText(browser.settingsUrl);
        app.alert(app.tr('copied'));
      }
    }), 'copy');
    settingsRow.append(settings, copy);
    setup.append(instructions, settingsRow);

    const message = element('p', 'external-browser-error danger');
    message.setAttribute('role', 'alert');
    const actions = element('div', 'external-browser-actions');
    const advanced = element('details', 'external-browser-manual');
    advanced.append(element('summary', '', app.tr('externalManualAddress')));
    const form = element('form');
    const address = input(app.tr('externalDebugAddress'), browser.address ?? 'http://127.0.0.1:9222', 'url');
    address.required = true;
    const submit = element('button', 'flat-button', app.tr('connect'));
    submit.type = 'submit';
    form.append(field(app.tr('externalDebugAddress'), address), submit);
    advanced.append(form);

    let serial = 0;
    let starting = false;
    let stopping = false;
    let request: AbortController | undefined;
    const connect = button(app.tr('externalConnectBrowser', { browser: browser.name }), () => start(), undefined, 'primary-button');
    const reconnect = button(app.tr('externalReconnect'), () => start(undefined, true), undefined, 'flat-button');
    const disconnect = button(app.tr('externalDisconnect'), () => stop(), undefined, 'flat-button');
    const cancel = button(app.tr('cancel'), () => stop(), undefined, 'flat-button');
    const extensionPath = input(app.tr('externalExtensionPath'));
    extensionPath.readOnly = true;
    const extensionSetup = field(app.tr('externalExtensionPath'), extensionPath);
    extensionSetup.hidden = true;
    const extensionHint = element('p', 'muted', app.tr('externalExtensionLoad'));
    extensionHint.hidden = true;
    const install = button(app.tr('externalExtensionInstall'), () => app.act(async () => {
      const result = readExtensionPath(await app.api('browser.extension.install'));
      extensionPath.value = result.path;
      extensionSetup.hidden = extensionHint.hidden = false;
      extensionPath.focus(); extensionPath.select();
    }), undefined, 'flat-button');
    actions.append(connect, reconnect, disconnect, cancel, install);
    section.append(heading, setup, actions, extensionSetup, extensionHint, advanced, message);
    host.append(section);
    form.addEventListener('submit', event => { event.preventDefault(); start(address.value.trim()) });

    function update(): void {
      const state = app.state?.externalBrowsers?.find(entry => entry.id === browser.id);
      const current = state?.status;
      const connecting = (starting || current === 'connecting') && !stopping;
      const connected = current === 'connected' && !starting && !stopping;
      status.dataset.state = connecting ? 'connecting' : connected ? 'connected' : 'disconnected';
      status.textContent = app.tr(connecting ? 'externalAwaitingApproval' : connected
        ? state?.extension ? 'externalExtensionConnected' : 'externalConnected'
        : state?.available === false ? 'externalUnavailable' : 'externalDisconnected');
      connect.hidden = advanced.hidden = connecting || connected;
      cancel.hidden = !connecting;
      reconnect.hidden = disconnect.hidden = !connected;
      setup.hidden = connected;
      connect.disabled = submit.disabled = stopping;
    }
    function start(manualAddress?: string, retry = false): void {
      if (starting || stopping) return;
      const attempt = ++serial;
      const controller = request = new AbortController();
      starting = true;
      message.textContent = '';
      update();
      app.act(async () => {
        try {
          await app.api('browser.external.connect', { browser: browser.id, address: manualAddress, reconnect: retry }, controller.signal);
          await app.refresh();
        } catch (error) {
          if (attempt === serial) message.textContent = errorMessage(error);
        } finally {
          if (attempt === serial) { request = undefined; starting = false; update() }
        }
      });
    }
    function stop(): void {
      serial += 1;
      request?.abort();
      request = undefined;
      starting = false;
      stopping = true;
      message.textContent = '';
      update();
      app.act(async () => {
        try {
          await app.api('browser.external.disconnect', { browser: browser.id });
          await app.refresh();
        } catch (error) { message.textContent = errorMessage(error) }
        finally { stopping = false; update() }
      });
    }
    return update;
  });
  return { key: '', update() { for (const update of rows) update() } };
}
