import { toolOwnerArgs, toolOwnerKey } from '@mokrew/workbench/workbench';
import type { ToolOwner } from '@mokrew/workbench/workbench';
import { button, element, field, input } from './dom.js';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

type BrowserTab = { id: string; title: string; url: string };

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
    const tabs = button(app.tr('externalShareTab'), () => app.showExternalTabs(browser.id), undefined, 'flat-button');
    actions.append(connect, tabs, reconnect, disconnect, cancel);
    section.append(heading, setup, actions, advanced, message);
    host.append(section);
    form.addEventListener('submit', event => { event.preventDefault(); start(address.value.trim()) });

    function update(): void {
      const current = app.state?.externalBrowsers?.find(entry => entry.id === browser.id)?.status;
      const connecting = (starting || current === 'connecting') && !stopping;
      const connected = current === 'connected' && !starting && !stopping;
      status.dataset.state = connecting ? 'connecting' : connected ? 'connected' : 'disconnected';
      status.textContent = app.tr(connecting ? 'externalAwaitingApproval' : connected ? 'externalConnected' : 'externalDisconnected');
      connect.hidden = advanced.hidden = connecting || connected;
      cancel.hidden = !connecting;
      tabs.hidden = reconnect.hidden = disconnect.hidden = !connected;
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

export function openExternalTabs(app: Workbench, anchor: HTMLButtonElement, owner: ToolOwner, onClose: () => void, browserId?: string) {
  const scope = toolOwnerArgs(owner);
  const key = toolOwnerKey(owner);
  const panel = element('div', 'menu form-popover external-tabs-panel');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', app.tr('externalTabs'));
  const content = element('div', 'external-tabs-content');
  panel.append(content);
  const name = owner.sessionId ? app.session(owner.sessionId)?.name
    : app.state?.workspaces.find(item => item.id === owner.homeWorkspaceId)?.name;
  content.append(element('strong', 'external-tabs-caption', name ?? app.tr('externalTabs')));
  const linked = element('div', 'external-linked-tabs');
  const providers = element('div', 'external-tab-providers');
  const status = element('p', 'external-tabs-message muted');
  status.setAttribute('role', 'status');
  const targets = element('div', 'browser-connection-targets');
  const settings = button(app.tr('externalManage'), () => app.openManagement('external-browsers'), undefined, 'flat-button');
  content.append(linked, providers, status, targets, settings);
  let pending: AbortController | undefined;
  let ticket: string | undefined;
  let choiceBrowser: string | undefined;
  let closed = false;
  let stamp = '';

  function release(id?: string): void {
    if (id) void app.api('browser.external.cancel', { ...scope, ticket: id }).catch(() => undefined);
  }
  function clearChoice(): void {
    pending?.abort();
    pending = undefined;
    release(ticket);
    ticket = choiceBrowser = undefined;
    targets.replaceChildren();
    status.textContent = '';
    status.classList.remove('danger');
  }
  function update(): void {
    if (closed) return;
    if (toolOwnerKey(app.toolOwner) !== key) { app.popups.close(); return }
    const connections = (app.state?.externalBrowsers ?? []).filter(item => item.status === 'connected');
    const pages = (app.state?.browser ?? []).filter(page => page.externalBrowser && toolOwnerKey(page) === key);
    if (choiceBrowser && !connections.some(item => item.id === choiceBrowser)) clearChoice();
    const next = JSON.stringify([connections.map(item => item.id), pages]);
    if (next === stamp) return;
    stamp = next;
    linked.replaceChildren(...pages.map(page => {
      const row = element('div', 'external-linked-tab');
      row.dataset.externalPageId = page.id;
      const title = button(page.title || page.url, () => app.act(() => app.api('browser.focus', { ...scope, id: page.id })), undefined, 'flat-button');
      title.title = page.url;
      const detach = button(app.tr('externalUnshareTab'), () => app.act(async () => {
        await app.api('browser.close', { ...scope, id: page.id, keepTab: true });
        await app.refresh();
      }), 'unlink');
      row.append(title, detach);
      return row;
    }));
    providers.replaceChildren(...connections.map(browser => button(app.tr('externalShareFrom', { browser: browser.name }),
      () => { void choose(browser.id) }, undefined, 'flat-button')));
    if (!connections.length && !pages.length) status.textContent = app.tr('externalConnectFirst');
    else if (!choiceBrowser && !pending && !status.classList.contains('danger')) status.textContent = '';
  }
  async function choose(browser: string): Promise<void> {
    clearChoice();
    choiceBrowser = browser;
    const request = pending = new AbortController();
    status.textContent = app.tr('externalLoadingTabs');
    try {
      const result = await app.api<{ ticket?: string; targets: BrowserTab[] }>('browser.external.tabs', { ...scope, browser }, request.signal);
      if (closed || pending !== request) { release(result.ticket); return }
      ticket = result.ticket;
      status.textContent = app.tr(result.targets.length ? 'externalChooseTab' : 'externalNoTabs');
      targets.replaceChildren(...result.targets.map(tab => {
        const item = button(tab.title || tab.url, () => { void attach(tab.id) }, undefined, 'flat-button browser-connection-tab');
        if (tab.title && tab.title !== tab.url) item.append(element('small', 'muted', tab.url));
        return item;
      }));
      targets.querySelector('button')?.focus();
    } catch (error) {
      if (!request.signal.aborted) { status.textContent = errorMessage(error); status.classList.add('danger') }
    } finally { if (pending === request) pending = undefined }
  }
  async function attach(id: string): Promise<void> {
    if (!ticket || pending) return;
    const request = pending = new AbortController();
    targets.inert = true;
    try {
      await app.api('browser.external.attach', { ...scope, ticket, id }, request.signal);
      if (closed || pending !== request) return;
      clearChoice();
      await app.refresh();
    } catch (error) {
      if (!request.signal.aborted) {
        clearChoice();
        status.textContent = errorMessage(error);
        status.classList.add('danger');
      }
    } finally {
      if (pending === request) pending = undefined;
      targets.inert = false;
    }
  }
  anchor.setAttribute('aria-expanded', 'true');
  update();
  app.popups.open(anchor, panel, true, false, 'right', () => {
    closed = true;
    clearChoice();
    anchor.setAttribute('aria-expanded', 'false');
    onClose();
  });
  if (browserId && !closed) void choose(browserId);
  return { update, close: () => { if (!closed) app.popups.close(true) } };
}
