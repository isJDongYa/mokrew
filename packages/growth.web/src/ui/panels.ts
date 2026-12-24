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
import { readTemplate } from '@mokrew/contracts/action-results';
import { optionalField, isObject } from '@mokrew/contracts/field-values';
import { parentDirectory } from '@mokrew/contracts/file-observation';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { invoke, fileInspection } from '@mokrew/workbench/ui/panel-tools';
import type { TemplateSummary, ToolResult } from '@mokrew/contracts/schema';
import { say } from '@mokrew/workbench/workbench-ui';
import type { Tab } from '@mokrew/workbench/workbench';
import { archivedSessionTreeRows, tabKey, toolOwnerKey } from '@mokrew/workbench/workbench';
import { eventElement, button, element, icon, input } from '@mokrew/workbench/ui/elements';
import type { Anchor, MenuAction } from '@mokrew/workbench/ui/elements';
import { createEditorPanel } from './editor.js';
import { createFilePanel, createSearchPanel } from './explorer.js';
import { createApprovalsPanel } from './approvals-panel.js';
import { skillPanel } from './skills-panel.js';
import { createBrowserView, createTerminalView } from './hosted-views.js';
import { createImageView, unsupportedFile } from './image-view.js';
import type { Workbench } from './web.js';

import type { WordTabPosition } from '@mokrew/contracts/desktop-bridge';
export type { WordTabPosition } from '@mokrew/contracts/desktop-bridge';
function viewClient(value: unknown): value is import('@mokrew/growth/sdk').ViewClient {
  return isObject(value) && typeof value.mount==='function';
}

export interface Panel {
  wordWindowPosition?: (target:Tab) => WordTabPosition | undefined;
  wordWindowChanged?: () => void;
  key: string;
  header?: HTMLElement;
  headerAction?: HTMLButtonElement;
  update?: () => void;
  preserveDockLayout?: () => (() => void) | undefined;
  pendingWordExit?: (() => Promise<'ready'|'draft'|'composing'>) | undefined;
  preserveCloseSelection?: (() => (() => void) | undefined) | undefined;
  saveWordTab?: (asCopy: boolean) => Promise<boolean>;
  exportWordTabImages?: ((tab:Tab) => void) | undefined;
  inspectWordTab?: ((page: 'properties' | 'history') => void) | undefined;
  wordTemplateChoice?: () => MenuAction;
  restoreViewport?: () => void;
  restoreLayoutFocus?: () => void;
  preserveViewport?: () => (() => void) | undefined;
  flushEdits?: (reason?: 'close' | 'workspace' | 'tab') => Promise<void>;
  dispose?: () => void;
  refreshFiles?: (paths: Set<string>) => Promise<void>;
  reveal?: () => void;
  selectPage?: (id: string) => void;
  runSheetAction?: (action: import('@mokrew/contracts/workbook-window').SheetTabAction) => Promise<void>;
  fileTabActions?: () => import('@mokrew/workbench/ui/elements').MenuAction[];
}

function script(url: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const entry = element('script');
    entry.src = url;
    entry.addEventListener('load', () => resolve(), { once: true });
    entry.addEventListener('error', () => reject(new Error(say(document.documentElement.lang, 'loadComponent', { url }))), { once: true });
    document.head.append(entry);
  });
}
interface ModuleLoader {
  (ids: string[], loaded: (...modules: unknown[]) => void, failed: (error: unknown) => void): void;
  config(options: { paths: Record<string, string> }): void;
}
declare global {
  interface Window { require?: ModuleLoader }
}
let moduleLoader: Promise<ModuleLoader> | undefined;
export async function vendorModules(ids: string[]): Promise<unknown[]> {
  const require = await (moduleLoader ??= script('/vendor/monaco/vs/loader.js').then(() => {
    const require = window.require;
    if (typeof require !== 'function' || typeof require.config !== 'function') throw new Error(say(document.documentElement.lang, 'loadEditor'));
    require.config({ paths: { vs: new URL('/vendor/monaco/vs', location.origin).href } });
    return require;
  }));
  return new Promise((resolve, reject) => require(ids, (...modules) => resolve(modules), reject));
}

function archivedPanel(app: Workbench, host: HTMLElement): Panel {
  const body = element('div', 'panel library-panel archive-panel');
  host.append(body);
  let stamp = '';

  function confirm(id: string, name: string, action: 'restore' | 'delete'): void {
    if (host.querySelector('.archive-confirmation')) return;
    const restore = action === 'restore';
    const title = app.tr(restore ? 'restoreArchivedSession' : 'deleteArchivedSession', { name });
    const dialog = element('dialog', 'archive-confirmation');
    dialog.setAttribute('aria-label', title);
    const dismiss = () => { dialog.close(); dialog.remove() };
    const actions = element('div', 'actions');
    const cancel = button(app.tr('cancel'), dismiss, undefined, 'flat-button');
    cancel.autofocus = true;
    const accept = button(app.tr(action), () => {
      if (!dialog.open) return;
      dismiss();
      app.act(async () => {
        await app.api('session.archive.' + action, { id });
        await app.refresh();
        if (restore) app.openSession(id);
      });
    }, undefined, restore ? 'primary-button' : 'danger-button');
    actions.append(cancel, accept);
    dialog.append(element('h2', '', title), actions);
    dialog.addEventListener('cancel', event => { event.preventDefault(); dismiss() });
    host.append(dialog);
    dialog.showModal();
  }

  const update = () => {
    const rows = app.state ? archivedSessionTreeRows(app.state.workspaces, app.state.sessions, new Set<string>()) : [];
    const next = JSON.stringify([app.language, rows.map(row => row.kind === 'workspace'
      ? [row.key, row.workspace?.name] : [row.key, row.session.name, row.session.archive?.at])]);
    if (next === stamp) return;
    stamp = next;
    body.replaceChildren();
    if (!rows.length) {
      body.append(element('p', 'setting-empty', app.tr('archiveEmpty')));
      return;
    }
    const clock = new Intl.DateTimeFormat(app.language, {
      year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
    });
    let group: HTMLUListElement | undefined;
    for (const row of rows) {
      if (row.kind === 'workspace') {
        const section = element('section', 'archive-group');
        group = element('ul', 'archive-items');
        group.setAttribute('role', 'list');
        section.append(element('h3', 'archive-group-heading', row.workspace?.name ?? app.tr('unassignedWorkspace')), group);
        body.append(section);
        continue;
      }
      const { id, name, archive } = row.session;
      const entry = element('li', 'archive-entry');
      entry.dataset.archiveSession = id;
      const details = element('div', 'archive-entry-details');
      const label = element('span', 'archive-name', name);
      label.id = 'archive-session-' + id;
      details.append(label);
      const at = archive?.at ?? '';
      const archivedAt = Date.parse(at);
      if (Number.isFinite(archivedAt)) {
        const time = element('time', 'archive-time', clock.format(archivedAt));
        time.dateTime = at;
        details.append(time);
      }
      const actions = element('div', 'actions archive-actions');
      const restore = button(app.tr('restore'), () => confirm(id, name, 'restore'), undefined, 'archive-restore');
      const remove = button(app.tr('archiveDelete'), () => confirm(id, name, 'delete'), undefined, 'archive-delete danger');
      for (const control of [restore, remove]) {
        control.setAttribute('aria-describedby', label.id);
        control.setAttribute('aria-haspopup', 'dialog');
        actions.append(control);
      }
      entry.append(details, actions);
      group?.append(entry);
    }
  };
  return { key: '', update };
}

let promptVersionListId = 0;

export function templatesPanel(app: Workbench, host: HTMLElement, beforeOpen?: () => void): Panel {
  const body = element('div', 'file-panel prompt-panel');
  const toolbar = element('div', 'panel-toolbar prompt-toolbar');
  const searchField = element('label', 'tool-field prompt-search');
  const search = input(app.tr('searchPromptFiles'), '', 'search');
  search.autocomplete = 'off';
  searchField.append(icon('search'), search);
  const add = button(app.tr('addTemplate'), event => create(eventElement(event)), 'plus', 'window-action');
  toolbar.append(searchField, add);
  const rows = element('div', 'file-list');
  const collapsed = new Set<string>();
  const collapsedMatches = new Set<string>();
  body.append(toolbar, rows);
  host.append(body);

  function open(path: string, readOnly: boolean): void {
    const owner = app.toolOwner;
    beforeOpen?.();
    app.act(() => app.openPath(path, undefined, undefined, owner, readOnly));
  }
  function create(anchor: Anchor, item?: TemplateSummary): void {
    app.form(anchor, [
      ...(item ? [] : [
        { id: 'name', label: app.tr('promptDirectoryName') },
        { id: 'category', label: app.tr('templateCategory') },
      ]),
      { id: 'language', label: app.tr('language'), value: item ? '' : app.language },
      { id: 'body', type: 'textarea', label: app.tr('systemPrompt') },
    ], async fields => {
      if (item && (!fields.language || item.variants?.some(variant => variant.language?.toLowerCase() === fields.language?.trim().toLowerCase()))) {
        throw new Error(app.tr('duplicatePromptLanguage'));
      }
      const saved = readTemplate(await app.api('template.save', {
        id: item?.id ?? crypto.randomUUID(), name: fields.name,
        category: fields.category?.trim() || undefined, language: fields.language?.trim(), body: fields.body,
        createLanguageOnly: Boolean(item),
      }));
      await app.refresh();
      if (saved.path) open(saved.path, false);
    });
  }
  let stamp = '';
  let activeQuery = '';
  function update(): void {
    const templates = app.state?.templates ?? [];
    const normalize = (text: string) => text.normalize('NFKC').toLocaleLowerCase(app.language);
    const query = normalize(search.value).trim();
    const next = JSON.stringify([app.language, templates, query]);
    if (stamp === next) return;
    stamp = next;
    // A collapsed prompt still participates in language-file search.
    app.observeFiles(host, templates.flatMap(item => {
      const variant = item.source === 'user' && item.variants?.[0];
      return variant ? [{ kind: 'directory' as const, path: parentDirectory(variant.path) }] : [];
    }));
    if (query !== activeQuery) {
      activeQuery = query;
      collapsedMatches.clear();
      rows.scrollTop = 0;
    }
    const searchLabel = app.tr('searchPromptFiles');
    search.placeholder = searchLabel;
    search.setAttribute('aria-label', searchLabel);
    add.dataset.hint = app.tr('addTemplate');
    add.setAttribute('aria-label', app.tr('addTemplate'));
    const terms = query.split(/\s+/u).filter(Boolean);
    const matches = (text: string) => terms.every(term => text.includes(term));
    const languageNames = new Intl.DisplayNames([app.language], { type: 'language' });
    const folded = query ? collapsedMatches : collapsed;
    rows.replaceChildren();
    for (const source of ['bundled', 'user'] as const) {
      const items = templates.filter(item => (item.source ?? 'user') === source)
        .sort((a, b) => a.directoryName.localeCompare(b.directoryName, app.language));
      const section = element('section', 'prompt-group');
      section.append(element('h3', 'prompt-group-heading', app.tr(source === 'bundled' ? 'bundledPrompts' : 'customPrompts')));
      for (const item of items) {
        const title = item.directoryName;
        const directory = normalize(title + ' ' + item.category);
        const showDirectory = matches(directory);
        const variants = (item.variants ?? []).map(variant => ({ variant,
          label: variant.language ? languageNames.of(variant.language) ?? variant.language : app.tr('unknownPromptLanguage'),
        })).filter(({ variant, label }) => showDirectory
          || matches(directory + ' ' + normalize([label, variant.language, variant.name].join(' '))));
        if (!showDirectory && !variants.length) continue;
        const row = element('div', 'prompt-entry');
        row.dataset.promptId = item.id;
        const versions = element('ul', 'prompt-versions');
        versions.id = 'prompt-versions-' + ++promptVersionListId;
        versions.setAttribute('role', 'list');
        const toggle = button(title, () => {
          if (!folded.delete(item.id)) folded.add(item.id);
          showVersions();
        }, undefined, 'file-row prompt-directory-toggle');
        function showVersions(): void {
          versions.hidden = folded.has(item.id);
          toggle.setAttribute('aria-expanded', String(!versions.hidden));
        }
        toggle.title = title;
        toggle.setAttribute('aria-controls', versions.id);
        const disclosure = element('span', 'file-disclosure');
        disclosure.dataset.expandable = '';
        disclosure.setAttribute('aria-hidden', 'true');
        const folder = element('span', 'icon file-folder');
        folder.setAttribute('aria-hidden', 'true');
        toggle.replaceChildren(disclosure, folder, element('strong', 'prompt-directory-name', title));
        showVersions();
        const line = element('div', 'prompt-directory-row');
        line.append(toggle);
        if (source === 'user') line.append(button(app.tr('more'), event => {
          const anchor = eventElement(event);
          app.popups.menu(anchor, [
            { label: app.tr('addPromptLanguage'), run: () => create(anchor, item) },
            { label: app.tr('delete') + ' ' + title, danger: true, run: () => app.act(async () => {
              await app.api('template.remove', { id: item.id, version: item.entryVersion });
              await app.refresh();
            }) },
          ]);
        }, 'ellipsis', 'window-action'));
        for (const { variant, label } of variants) {
          const control = button(label + ' · ' + variant.name, () => open(variant.path, source === 'bundled'), undefined, 'prompt-language-row');
          control.title = variant.name;
          control.replaceChildren(icon('file-text'), element('span', 'prompt-language-name', label),
            element('span', 'prompt-language-detail', variant.language ?? variant.name));
          const entry = element('li');
          entry.append(control);
          versions.append(entry);
        }
        if (!variants.length) versions.append(element('li', 'navigator-feedback', app.tr('none')));
        row.append(line, versions);
        section.append(row);
      }
      if (section.childElementCount === 1) {
        if (query || source === 'bundled') continue;
        section.append(element('div', 'navigator-feedback', app.tr('none')));
      }
      rows.append(section);
    }
    if (query && !rows.childElementCount) {
      const empty = element('div', 'navigator-feedback', app.tr('noMatchingTemplates'));
      empty.setAttribute('role', 'status');
      rows.append(empty);
    }
  }
  search.addEventListener('input', update);
  return { key: '', update, dispose: () => app.observeFiles(host, []) };
}

function emptySessionTool(app: Workbench, host: HTMLElement): Panel {
  host.append(element('div', 'editor-empty muted', app.tr('selectCurrentSession')));
  return { key: '' };
}

function createWorkspaceFilePanel(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const key = tabKey(tab);
  const draft = app.editorBuffer(key);
  if (!tab.resource) throw new Error(app.tr('resourceUnavailable'));
  const path = tab.resource;
  app.observeFiles(host, [{ kind: 'file', path }]);
  let panel: Panel | undefined;
  let disposed = false;
  let pending = Promise.resolve();
  const open = async () => {
    let result: ToolResult;
    try { result = await invoke(app, 'file_inspect', { path, preview: true }, tab.workspaceId) }
    catch (error) {
      if (disposed) return;
      panel?.dispose?.();
      panel = undefined;
      const missing = error instanceof Error && 'code' in error && (error.code === 'ENOENT' || error.code === 'ENOTDIR');
      host.replaceChildren(element('div', 'editor-empty muted', missing ? app.tr('fileMissingOnDisk')
        : error instanceof Error ? error.message : String(error)));
      return;
    }
    if (disposed) return;
    const file = fileInspection(result);
    panel?.dispose?.();
    panel = undefined;
    host.replaceChildren();
    switch (file.kind) {
      case 'document':
        await app.openDetectedDocument(tab, () => !disposed);
        break;
      case 'image': {
        if (!file.base64) { host.append(unsupportedFile(app, tab.name)); break }
        const bytes = decodeBase64(file.base64);
        const image = new Blob([bytes], { type: file.mime });
        panel = createImageView(app, tab, host, async () => image);
        break;
      }
      case 'text':
        panel = createEditorPanel(app, tab, host);
        break;
      case 'unsupported':
        host.append(unsupportedFile(app, tab.name));
        break;
    }
  };
  if (draft && draft.original !== draft.text) panel = createEditorPanel(app, tab, host);
  else { pending = Promise.resolve().then(open); app.act(() => pending) }
  return {
    key,
    update: () => panel?.update?.(),
    reveal: () => panel?.reveal?.(),
    refreshFiles: async paths => {
      if (!paths.has(path)) return;
      pending = pending.catch(() => undefined).then(async () => {
        if (disposed) return;
        if (panel?.refreshFiles) await panel.refreshFiles(paths);
        else await open();
      });
      await pending;
    },
    dispose: () => { disposed = true; app.observeFiles(host, []); panel?.dispose?.() },
  };
}

export function createPanel(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  switch (tab.type) {
    case 'growth': {
      if (!tab.resource) {
        const list = element('div', 'panel library-panel');
        let stamp = '';
        const update = () => {
          const views = (app.state?.extensions.entries ?? []).flatMap(entry => entry.views.map(view =>
            ({ id: entry.id + '/' + view.id, label: view.label })));
          const next = JSON.stringify(views);
          if (stamp === next) return;
          stamp = next;
          list.replaceChildren(...views.map(view => button(view.label,
            () => app.open({ type: 'growth', resource: view.id, name: view.label }), undefined, 'library-link')));
        };
        host.append(list);
        update();
        return { key: '', update };
      }
      const [growth, action] = tab.resource?.split('/') ?? [];
      const entry = app.state?.extensions.entries.find(item => item.id === growth);
      const view = entry?.views.find(item => item.id === action);
      if (view?.module && entry) {
        const lifetime = new AbortController();
        const panel = element('div', 'panel growth-module');
        host.append(panel);
        let dispose: (() => void) | undefined;
        const { signal } = lifetime;
        app.act(async () => {
          try {
            const url = '/_ui/' + view.module + '/index.js?v=' + entry.evidence;
            const client:unknown = await import(url);
            signal.throwIfAborted();
            if (!viewClient(client)) throw new Error('Growth UI 缺少 mount');
            const cleanup = await client.mount(panel, Object.freeze({
              signal, language: app.language, ...optionalField('path', tab.path), ...optionalField('workspace', tab.workspaceId), ...optionalField('readOnly', tab.readOnly),
              invoke: (input: unknown, operation = action) => app.api('growth.invoke',
                { growth, action: operation, input, evidence: entry.evidence }, signal),
            }));
            if (typeof cleanup === 'function') {
              if (signal.aborted) cleanup(); else dispose = cleanup;
            }
          } catch (error) {
            if (!signal.aborted) panel.textContent = error instanceof Error ? error.message : String(error);
          }
        });
        return { key: '', dispose() { lifetime.abort(); dispose?.() } };
      }
      const body = element('pre', 'panel');
      const load = () => app.act(async () => {
        try {
          const result = await app.api('growth.invoke', { growth, action });
          body.textContent = typeof result === 'string' ? result : JSON.stringify(result, null, 2);
        } catch (error) { body.textContent = error instanceof Error ? error.message : String(error) }
      });
      host.append(button(app.tr('reload'), load, 'refresh-cw'), body);
      load();
      return { key: '' };
    }
    case 'files': return createFilePanel(app, tab, host);
    case 'search': return createSearchPanel(app, tab, host);
    case 'approvals': return createApprovalsPanel(app, tab, host);
    case 'terminal': return tab.sessionId || tab.homeWorkspaceId ? createTerminalView(app, tab, host) : emptySessionTool(app, host);
    case 'browser': return toolOwnerKey(tab) ? createBrowserView(app, tab, host) : emptySessionTool(app, host);
    case 'archived': return archivedPanel(app, host);
    case 'templates': return templatesPanel(app, host);
    case 'skills': return skillPanel(app, host);
    case 'editor': return createWorkspaceFilePanel(app, tab, host);
    case 'editor-empty': {
      const body = element('div', 'editor-empty');
      const open = button(app.tr('editorOpenFromTree'), () => app.openFiles(), undefined, 'editor-empty-action');
      open.replaceChildren(icon('file-code-2'), app.tr('editorEmpty'));
      body.append(open);
      host.append(body);
      return { key: '' };
    }
    case 'document': {
      const unavailable = () => {
        const panel = element('div', 'unsupported-file');
        const message = app.language === 'en' ? 'The editor for this document is not installed.' : '未安装此文档的编辑器。';
        panel.append(icon('file-warning'), element('strong', '', message), element('span', 'muted', tab.name));
        host.replaceChildren(panel);
      };
      if (app.documents) return app.documents.createDocumentView(app, tab, host, unavailable);
      unavailable();
      return { key: tabKey(tab) };
    }
    case 'image': {
      const resource = tab.resource;
      if (!resource) {
        host.textContent = app.tr('resourceUnavailable');
        return { key: tabKey(tab) };
      }
      return createImageView(app, tab, host, signal => app.resourceBlob(resource, signal));
    }
    default: host.textContent = tab.name; return { key: '' };
  }
}
