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
import { isObject, optionalField } from '@mokrew/contracts/field-values';
import { errorText, type ToolCall } from '@mokrew/contracts/schema';
import type { ViewClient, ViewContext, ViewSurface } from '@mokrew/growth/sdk';
import { button, element, syncChildren } from '@mokrew/workbench/ui/elements';
import type { Tab } from '@mokrew/workbench/workbench';
import type { Workbench } from './web.js';

export function growthView(app: Workbench, resource?: string) {
  if (!resource) return;
  const entry = app.state?.extensions.entries.find(item => resource.startsWith(item.id + '/'));
  const view = entry?.views.find(item => entry.id + '/' + item.id === resource);
  return entry && view ? { ...view, growth: entry.id, evidence: entry.evidence } : undefined;
}

function isClient(client: unknown): client is ViewClient {
  return isObject(client) && typeof client.mount === 'function';
}

export function growthSurface(tab: Tab, app: Workbench): ViewSurface {
  if (tab.type === 'growth-editor') return 'editor';
  const requested = growthView(app, tab.resource)?.surface;
  return requested === 'bottom' || requested === 'sidebar' ? requested : 'panel';
}

// The window may be owned by a different document. The action and release
// identity always belong to the workbench that opened the view.
export function mountGrowth(app: Workbench, host: HTMLElement, tab: Tab, surface: ViewSurface,
  result?: ViewContext['result']) {
  const view = growthView(app, tab.resource);
  if (!view || (view.surface === 'message') !== (surface === 'message')) {
    host.textContent = app.tr('resourceUnavailable');
    return () => {};
  }
  const { growth, evidence, module, id } = view;
  if (module && app.routedRuntime) {
    host.textContent = app.tr('growthRemoteView');
    return () => {};
  }
  const controller = new AbortController();
  const { signal } = controller;
  const tree = app.state?.tree;
  const boot = app.state?.cursor.boot;
  const panel = host.ownerDocument.createElement('div');
  panel.className = 'panel growth-module';
  panel.dataset.growth = growth;
  panel.dataset.view = id;
  panel.dataset.surface = surface;
  host.append(panel);
  const check = () => {
    signal.throwIfAborted();
    if (tree !== app.state?.tree || boot !== app.state?.cursor.boot || growthView(app, tab.resource)?.evidence !== evidence) {
      throw new Error(app.tr('resourceUnavailable'));
    }
  };
  const invoke = async (input: unknown, action = id) => {
    check();
    const reply = await app.api('growth.invoke', { growth, action, input, evidence }, signal);
    check();
    return reply;
  };
  let dispose: (() => void) | undefined;
  const failure = (error: unknown) => { if (!signal.aborted) panel.textContent = errorText(error) };
  if (module) {
    app.act(async () => {
      try {
        const url = '/_ui/' + module + '/index.js?v=' + evidence;
        const client: unknown = await import(url);
        check();
        if (!isClient(client)) throw new Error(app.tr('growthMissingMount'));
        const cleanup = await client.mount(panel, Object.freeze({
          signal, surface, language: app.language, invoke,
          ...optionalField('path', tab.path), ...optionalField('workspace', tab.workspaceId),
          ...optionalField('readOnly', tab.readOnly), ...optionalField('result', result),
        }));
        if (typeof cleanup === 'function') {
          if (signal.aborted) cleanup();
          else dispose = cleanup;
        }
      } catch (error) { failure(error) }
    });
  } else {
    const body = element('pre');
    const reload = button(app.tr('reload'), () => app.act(load), 'refresh-cw');
    async function load() {
      if (reload.disabled) return;
      reload.disabled = true;
      try {
        const value = await invoke({});
        body.textContent = typeof value === 'string' ? value : JSON.stringify(value, null, 2);
      } catch (error) { if (!signal.aborted) body.textContent = errorText(error) }
      finally { reload.disabled = false }
    }
    panel.append(reload, body);
    app.act(load);
  }
  return () => {
    if (signal.aborted) return;
    controller.abort();
    try { dispose?.() } catch (error) { app.alert(error) }
    panel.remove();
  };
}

// Only the runtime can attach a view reference. Model text and returned values
// never select a module. Old receipts cannot run a replacement package.
export function messageCards(app: Workbench, parent: HTMLElement) {
  const cards = new Map<string, { node: HTMLElement; dispose: () => void }>();
  return {
    update(calls: ToolCall[], workspaceId?: string) {
      const used = new Set<string>();
      const rows: HTMLElement[] = [];
      for (const [index, call] of calls.entries()) {
        const result = call.completion ?? call.result;
        const ref = result?.summary?.growthView;
        if (!result?.ok || !isObject(ref) || typeof ref.id !== 'string' || typeof ref.view !== 'string') continue;
        const resource = ref.id + '/' + ref.view;
        const view = growthView(app, resource);
        if (app.routedRuntime || !view?.module || view.surface !== 'message' || ref.evidence !== view.evidence) continue;
        const key = JSON.stringify([index, call.id, resource, view.evidence, app.state?.cursor.boot, app.language, workspaceId]);
        used.add(key);
        let card = cards.get(key);
        if (!card) {
          const node = element('section', 'growth-card');
          node.append(element('strong', 'growth-card-title', view.label));
          const tab = { type: 'growth', resource, name: view.label, ...optionalField('workspaceId', workspaceId) };
          const dispose = mountGrowth(app, node, tab, 'message', structuredClone({ text: result.text, value: result.value }));
          card = { node, dispose };
          cards.set(key, card);
        }
        rows.push(card.node);
      }
      for (const [key, card] of cards) if (!used.has(key)) {
        card.dispose();
        cards.delete(key);
      }
      syncChildren(parent, rows);
    },
    dispose() {
      for (const card of cards.values()) card.dispose();
      cards.clear();
    },
  };
}
