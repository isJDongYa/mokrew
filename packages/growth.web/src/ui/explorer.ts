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
import { optionalField, isObject, strings } from '@mokrew/contracts/field-values';
import { parentDirectory } from '@mokrew/contracts/file-observation';
import type { FileSearchReport, Workspace } from '@mokrew/contracts/schema';
import type { Label } from '@mokrew/workbench/workbench-ui';
import { tabKey } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, input, syncChildren, updateIconButton } from '@mokrew/workbench/ui/elements';
import type { Anchor } from '@mokrew/workbench/ui/elements';
import { loadFileIcons } from './explorer-icons.js';
import { highlightSearch, searchHitRow, workspacePathLabel } from './file-search-hit.js';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { hasDocumentEditor, loadDocumentClient } from '@mokrew/workbench/ui/document-modules';
import { invoke, fileEntries, filePath, replaceReport, searchReport, type FileEntry } from '@mokrew/workbench/ui/panel-tools';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';
import { referenceTransfer } from './reference-picker.js';


export function workspacePicker(app: Workbench, tab: Tab, fieldLabel: Label, changed: () => void) {
  const head = element('div', 'navigator-head');
  const label = element('label', 'workspace-picker');
  const select = element('select');
  select.setAttribute('aria-label', app.tr(fieldLabel));
  label.append(select, icon('chevron-down'));
  head.append(label);
  const key = app.storage(':scope:' + tabKey(tab));
  let chosen = localStorage.getItem(key) ?? tab.workspaceId ?? app.state?.selectedWorkspaceId;
  let stamp = '';
  select.addEventListener('change', () => {
    chosen = select.value;
    localStorage.setItem(key, chosen);
    changed();
  });
  return {
    head,
    select(id: string) { chosen = id },
    update(): Workspace | undefined {
      const workspaces = app.state?.workspaces ?? [];
      const next = JSON.stringify(workspaces.map(({ id, name, path }) => [id, name, path]));
      if (next !== stamp) {
        stamp = next;
        select.replaceChildren(...workspaces.map(workspace => {
          const option = new Option(workspace.name, workspace.id);
          option.title = workspace.path ?? app.tr('workspaceUnavailable');
          return option;
        }));
        if (!workspaces.length) select.add(new Option(app.tr('chooseWorkspace'), ''));
        select.disabled = !workspaces.length;
      }
      const current = workspaces.find(workspace => workspace.id === chosen)
        ?? workspaces.find(workspace => workspace.path) ?? workspaces[0];
      if (current && chosen !== current.id) chosen = current.id;
      if (chosen && localStorage.getItem(key) !== chosen) localStorage.setItem(key, chosen);
      select.value = current?.id ?? '';
      select.title = current?.path ?? '';
      return current;
    },
  };
}

export function createFilePanel(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const body = element('div', 'file-panel');
  const list = element('div', 'file-list');
  const picker = workspacePicker(app, tab, 'filesWorkspace', () => app.act(load));
  body.append(picker.head, list);
  host.append(body);
  list.tabIndex = 0;
  list.setAttribute('aria-label', app.tr('files'));
  let current: Workspace | undefined;
  let generation = 0;
  let expanded = new Set<string>();
  let scrollKey: string | undefined;
  let outlineKey = '';
  const branches = new Map<string, { target: HTMLElement; indent: number; revision?: number }>();
  const nodes = new WeakMap<HTMLElement, { entry: FileEntry; showChildren: () => Promise<void> }>();
  list.addEventListener('scroll', () => { if (scrollKey) localStorage.setItem(scrollKey, String(list.scrollTop)) }, { passive: true });

  const perform = (workspace: Workspace, name: string, params: Record<string, unknown>) => invoke(app, name, params, workspace.id);
  function observations(): void {
    for (const [path, branch] of branches) if (!list.contains(branch.target)) branches.delete(path);
    app.observeFiles(host, [...branches].flatMap(([path, branch]) =>
      branch.target.closest('.file-tree[hidden]') ? [] : [{ kind: 'directory', path }]));
  }
  const create = (anchor: Anchor, workspace: Workspace, folder: boolean, at?: string, format?: 'docx' | 'xlsx' | 'pptx' | 'pdf') =>
    app.form(anchor, [{ id: 'path', label: app.tr('path'), ...(at && { value: at + '/' }) }], async values => {
      const owner = app.toolOwner;
      const name = values.path?.trim();
      if (!name) throw new Error(app.tr('path'));
      const path = format && !name.toLowerCase().endsWith('.' + format) ? name + '.' + format : name;
      const native = !folder && /\.(docx|xlsx|pptx|pdf)$/iu.exec(path)?.[1]?.toLowerCase();
      if (native && !hasDocumentEditor(native)) throw new Error('未安装文档编辑器 ' + native);
      const report = await invoke(app, folder ? 'file_mkdir' : native ? 'document_create' : 'file_write',
        folder || native ? { path } : { path, content: '', mode: 'create' }, workspace.id);
      if (!folder) await app.openPath(filePath(report), workspace.id, undefined, owner);
    });
  function treeActions(anchor: Anchor, workspace: Workspace, at?: string) {
    return [
      { label: app.tr('createFile'), icon: 'file-plus', run: () => create(anchor, workspace, false, at) },
      { format: 'docx', label: officeLabel(app, ['新建 Word 文档', 'New Word document']), icon: 'file-text', run: () => create(anchor, workspace, false, at, 'docx') },
      { format: 'xlsx', label: officeLabel(app, ['新建 Excel 工作簿', 'New Excel workbook']), icon: 'table-2', run: () => create(anchor, workspace, false, at, 'xlsx') },
      { format: 'pptx', label: officeLabel(app, ['新建演示文稿', 'New presentation']), icon: 'presentation', run: () => create(anchor, workspace, false, at, 'pptx') },
      { format: 'pdf', label: officeLabel(app, ['新建 PDF', 'New PDF']), icon: 'file-text', run: () => create(anchor, workspace, false, at, 'pdf') },
      { label: app.tr('createFolder'), icon: 'folder-plus', run: () => create(anchor, workspace, true, at) },
      { format: 'pdf', label: officeLabel(app, ['图像转 PDF', 'Images to PDF']), icon: 'file-image',
        run: () => {
          const owner = app.toolOwner;
          app.act(async () => {
            const { openPdfScanComposer } = await loadDocumentClient('pdf');
            if (current?.id === workspace.id) openPdfScanComposer(app, workspace.id, owner);
          });
        } },
      { label: app.tr('reload'), icon: 'refresh-cw', run: () => app.act(load) },
    ].filter(item => !item.format || hasDocumentEditor(item.format));
  }
  list.addEventListener('contextmenu', event => {
    if (!current?.path || event.target instanceof Element && event.target.closest('.file-row')) return;
    event.preventDefault();
    const anchor = cursor(event);
    app.popups.menu(anchor, treeActions(anchor, current));
  });
  list.addEventListener('keydown', event => {
    if (event.target !== list || !current?.path || (event.key !== 'ContextMenu' && !(event.shiftKey && event.key === 'F10'))) return;
    event.preventDefault();
    app.popups.menu(list, treeActions(list, current));
  });

  async function directoryEntries(workspace: Workspace, path: string, request: number): Promise<FileEntry[]> {
    const entries: FileEntry[] = [];
    let cursor: string | undefined;
    do {
      const report = await invoke(app, 'file_list', { path, cursor }, workspace.id);
      entries.push(...fileEntries(report));
      const next = report.summary?.nextCursor;
      cursor = typeof next === 'string' ? next : undefined;
    } while (cursor && request === generation);
    return entries;
  }

  async function rows(workspace: Workspace, path: string, target: HTMLElement, indent: number, request: number): Promise<void> {
    if (request !== generation || !list.contains(target)) return;
    const branch = { target, indent, ...optionalField('revision', app.fileRevision('directory', path)) };
    branches.set(path, branch);
    observations();
    const live = () => request === generation && branches.get(path) === branch;
    const value = await directoryEntries(workspace, path, request).catch((error: unknown) => {
      if (live()) {
        target.replaceChildren(element('p', 'navigator-feedback', error instanceof Error ? error.message : String(error)));
        observations();
      }
      return undefined;
    });
    if (!value || !live()) return;
    const fileIcon = await loadFileIcons();
    if (!live()) return;
    value.sort((a, b) => Number(b.kind === 'directory') - Number(a.kind === 'directory')
      || a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
    const activePath = activeFilePath();
    const focused = document.activeElement instanceof HTMLElement && target.contains(document.activeElement) ? document.activeElement : undefined;
    const position = list.scrollTop;
    const known = new Map<string, HTMLElement>();
    for (const child of target.children) {
      if (!(child instanceof HTMLElement)) continue;
      const node = nodes.get(child);
      if (node) known.set(node.entry.path, child);
    }
    const next: HTMLElement[] = [];
    const opened: (() => Promise<void>)[] = [];
    for (const entry of value) {
      const existing = known.get(entry.path);
      const prior = existing && nodes.get(existing);
      if (existing && prior && prior.entry.kind === entry.kind && prior.entry.name === entry.name) {
        next.push(existing);
        if (entry.kind === 'directory') opened.push(prior.showChildren);
        continue;
      }
      const segment = element('div', 'file-node');
      const directory = entry.kind === 'directory';
      const children = element('div', 'file-tree');
      const disclosure = element('span', 'file-disclosure');
      disclosure.setAttribute('aria-hidden', 'true');
      disclosure.toggleAttribute('data-expandable', directory);
      const glyph = directory ? element('span', 'icon file-folder') : fileIcon(entry.name);
      glyph.setAttribute('aria-hidden', 'true');
      let loaded = false;
      let loading = false;
      const row = button(entry.name, () => app.act(async () => {
        if (!directory) { await app.openPath(entry.path, workspace.id); return }
        if (expanded.has(entry.path)) expanded.delete(entry.path);
        else expanded.add(entry.path);
        localStorage.setItem(outlineKey, JSON.stringify([...expanded]));
        await showChildren();
        observations();
      }), undefined, 'file-row');
      row.dataset.path = entry.path;
      const reference = { kind: directory ? 'directory' as const : 'file' as const, path: entry.path, workspaceId: workspace.id, name: entry.name };
      row.draggable = true;
      row.addEventListener('dragstart', event => {
        if (!event.dataTransfer) return;
        event.dataTransfer.effectAllowed = 'copy';
        event.dataTransfer.setData(referenceTransfer, JSON.stringify([reference]));
      });
      row.title = entry.path;
      if (entry.path === activePath) row.setAttribute('aria-current', 'true');
      row.style.paddingInlineStart = (8 + indent * 14) + 'px';
      row.replaceChildren(disclosure, glyph, element('span', 'file-name', entry.name));
      async function showChildren() {
        const open = expanded.has(entry.path);
        children.hidden = !open;
        row.setAttribute('aria-expanded', String(open));
        if (!open || loaded || loading) return;
        loading = true;
        try {
          await rows(workspace, entry.path, children, indent + 1, request);
          if (request !== generation) return;
          loaded = true;
          disclosure.toggleAttribute('data-expandable', children.childElementCount > 0);
        }
        finally { loading = false }
      }
      const menu = (anchor: Anchor) => app.popups.menu(anchor, [
        { label: app.tr(directory ? (children.hidden ? 'expandFolder' : 'collapseFolder') : 'open', { name: entry.name }),
          run: () => row.click() },
        { label: app.tr('copyPath'), run: () => app.act(() => navigator.clipboard.writeText(entry.path)) },
        { label: app.tr('addToConversation'), icon: 'link', run: () => app.act(() => app.addConversationReferences([reference])) },
        { label: app.tr('rename'), run: () => app.form(anchor, [{ id: 'to', label: app.tr('path'), value: entry.path }],
          params => perform(workspace, 'file_move', { path: entry.path, to: params.to })) },
        ...(directory ? treeActions(anchor, workspace, entry.path) : []),
        { label: app.tr('moveToTrash'), danger: true, separated: true,
          run: () => app.popups.menu(anchor, [
            { label: app.tr('moveNamedFileToTrash', { name: entry.name }), danger: true,
              run: () => app.act(() => perform(workspace, 'file_delete', { path: entry.path, recursive: directory })) },
            { label: app.tr('cancel'), run: () => {} },
          ]) },
      ]);
      row.addEventListener('contextmenu', event => { event.preventDefault(); menu(cursor(event)) });
      row.addEventListener('keydown', event => {
        if (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10') { event.preventDefault(); menu(row) }
      });
      children.hidden = true;
      segment.append(row, children);
      nodes.set(segment, { entry, showChildren });
      next.push(segment);
      if (directory) opened.push(showChildren);
    }
    if (!next.length && indent === 0) next.push(element('p', 'navigator-feedback', app.tr('emptyFolder')));
    syncChildren(target, next);
    observations();
    selectOpenFile();
    if (focused?.isConnected && document.activeElement !== focused && document.activeElement === document.body) focused.focus({ preventScroll: true });
    list.scrollTop = position;
    await Promise.all(opened.map(open => open()));
  }

  function activeFilePath(): string | undefined {
    const file = app.activeEditorFile();
    return file?.path ?? (file?.type === 'editor' ? file.resource : undefined);
  }
  function selectOpenFile(): void {
    const selected = activeFilePath();
    for (const row of list.querySelectorAll<HTMLElement>('.file-row')) {
      if (row.dataset.path === selected) row.setAttribute('aria-current', 'true');
      else row.removeAttribute('aria-current');
    }
  }
  async function load(reference = app.takeDirectoryReference()): Promise<void> {
    if (reference?.workspaceId) picker.select(reference.workspaceId);
    const value = current = picker.update();
    const request = ++generation;
    scrollKey = undefined;
    branches.clear();
    list.replaceChildren();
    if (!value?.path) {
      observations();
      list.append(element('p', 'navigator-feedback', app.tr(value ? 'workspaceUnavailable' : 'chooseWorkspace')));
      return;
    }
    outlineKey = app.storage(':file-tree:' + tabKey(tab) + ':' + value.id);
    const position = Number(localStorage.getItem(outlineKey + ':scroll')) || 0;
    try {
      const saved:unknown=JSON.parse(localStorage.getItem(outlineKey) ?? '[]');
      expanded=new Set(strings(saved)?saved:[]);
    }
    catch { expanded = new Set<string>() }
    if (reference && reference.workspaceId === value.id && reference.path.startsWith(value.path)) {
      let path = reference.path;
      while (path.length > value.path.length && /[\\/]/u.test(path.slice(value.path.length))) {
        expanded.add(path);
        path = parentDirectory(path);
      }
    }
    const tree = element('div', 'file-tree');
    list.append(tree);
    await rows(value, value.path, tree, 0, request);
    if (request === generation) {
      scrollKey = outlineKey + ':scroll';
      list.scrollTop = position;
      [...list.querySelectorAll<HTMLElement>('.file-row')].find(row => row.dataset.path === reference?.path)?.scrollIntoView({ block: 'nearest' });
    }
  }
  const update = () => {
    const reference = app.takeDirectoryReference();
    if (reference) { app.act(() => load(reference)); return }
    const value = picker.update();
    if (value?.id !== current?.id || value?.path !== current?.path) { app.act(load); return }
    selectOpenFile();
    if (!value?.path || !host.isConnected) return;
    const changed = [...branches].filter(([path, branch]) => !branch.target.closest('.file-tree[hidden]')
      && app.fileRevision('directory', path) !== undefined && app.fileRevision('directory', path) !== branch.revision);
    const request = generation;
    for (const [path, branch] of changed) app.act(() => rows(value, path, branch.target, branch.indent, request));
  };
  app.act(load);
  return { key: '', update, dispose: () => { generation += 1; app.observeFiles(host, []) } };
}

interface SearchInput { query: string; replacement: string; include: string; exclude: string; expanded: boolean }
const searchFields = (host: HTMLFormElement, ...controls: HTMLElement[]) => {
  const row = element('div', 'search-fields-row');
  row.append(...controls);
  host.append(row);
  return row;
};

export function createSearchPanel(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const key = app.storage(':search-input:' + tabKey(tab));
  const initial: SearchInput = { query: '', replacement: '', include: '', exclude: '', expanded: false };
  try {
    const saved:unknown=JSON.parse(localStorage.getItem(key) ?? '{}');
    if(isObject(saved)){
      for(const field of ['query','replacement','include','exclude'] as const)
        if(typeof saved[field]==='string')initial[field]=saved[field];
      if(typeof saved.expanded==='boolean')initial.expanded=saved.expanded;
    }
  } catch { /* use empty fields */ }
  const body = element('div', 'search-panel');
  const form = element('form', 'search-form');
  form.setAttribute('role', 'search');
  const query = input(app.tr('searchContents'), initial.query, 'search');
  const replacement = input(app.tr('replaceWith'), initial.replacement);
  const include = input(app.tr('includePaths'), initial.include);
  const exclude = input(app.tr('excludePaths'), initial.exclude);
  for (const control of [query, replacement, include, exclude]) {
    control.autocomplete = 'off';
    control.spellcheck = false;
  }
  let expanded = initial.expanded;
  const disclose = button(app.tr('expandReplace'), () => {
    expanded = !expanded; displayReplace(); remember(); showResults();
  }, 'chevron-right', 'search-action');
  const replace = button(app.tr('replaceAll'), () => replaceAll(), 'arrow-right-left', 'search-action');
  searchFields(form, disclose, query).classList.add('search-query');
  const replaceRow = searchFields(form, replacement, replace);
  replaceRow.id = 'replace-' + crypto.randomUUID();
  disclose.setAttribute('aria-controls', replaceRow.id);
  form.append(include, exclude);
  const feedback = element('p', 'navigator-feedback');
  feedback.setAttribute('role', 'status');
  const results = element('div', 'search-results');
  const resultList = element('ul', 'search-result-list');
  resultList.setAttribute('aria-label', app.tr('searchResults'));
  results.append(feedback, resultList);
  const picker = workspacePicker(app, tab, 'searchWorkspace', () => schedule(0));
  body.append(picker.head, form, results);
  host.append(body);
  let current: Workspace | undefined;
  let visible: FileSearchReport | undefined;
  let searchTimer: number | undefined;
  let generation = 0;
  let disposed = false;
  let replacing = false;
  let notice = '';
  let observedRevision: number | undefined;

  function remember(): void {
    localStorage.setItem(key, JSON.stringify({ query: query.value, replacement: replacement.value,
      include: include.value, exclude: exclude.value, expanded }));
  }
  function displayReplace(): void {
    replaceRow.hidden = !expanded;
    disclose.setAttribute('aria-expanded', String(expanded));
    updateIconButton(disclose, app.tr(expanded ? 'collapseReplace' : 'expandReplace'), expanded ? 'chevron-down' : 'chevron-right');
  }
  function updateReplaceAction(): void {
    replace.disabled = replacing || !visible?.count;
    replace.setAttribute('aria-busy', String(replacing));
  }
  function showResults(): void {
    const scroll = results.scrollTop;
    resultList.replaceChildren();
    const value = visible;
    updateReplaceAction();
    if (!value) return;
    feedback.textContent = [
      notice,
      value.count ? app.tr('searchCount', { count: value.count, files: value.paths.length }) : app.tr('noMatch'),
      value.rows > value.hits.length ? app.tr('searchLimited', { shown: value.hits.length, rows: value.rows }) : '',
    ].filter(Boolean).join(' · ');
    const workspace = current;
    const match = query.value.trim();
    const matcher = highlightSearch(match, true);
    const preview = expanded && replacement.value ? replacement.value : undefined;
    const hits = [...value.hits].sort((a, b) => a.path.localeCompare(b.path) || a.line - b.line || a.column - b.column);
    for (const hit of hits) {
      const item = element('li');
      const position = app.tr('editorPosition', { line: hit.line, column: hit.column });
      item.append(searchHitRow(hit, workspacePathLabel(hit.path, workspace?.path), position, matcher,
        () => app.act(() => app.openPath(hit.path, workspace?.id, hit)), { ...(preview !== undefined && { preview }) }));
      resultList.append(item);
    }
    results.scrollTop = scroll;
  }
  const args = (workspace: Workspace) => ({
    path: workspace.path, query: query.value.trim(), include: include.value.trim(), exclude: exclude.value.trim(),
  });
  function schedule(ms: number, message = '', keepResults = false): void {
    if (searchTimer !== undefined) clearTimeout(searchTimer);
    const index = ++generation;
    const workspace = current = picker.update();
    const watching = workspace?.path && query.value.trim() ? workspace.path : undefined;
    app.observeFiles(host, watching ? [{ kind: 'tree', path: watching }] : []);
    observedRevision = watching ? app.fileRevision('tree', watching) : undefined;
    if (!keepResults) visible = undefined;
    notice = message;
    showResults();
    feedback.textContent = message;
    if (!workspace?.path) {
      feedback.textContent = app.tr(workspace ? 'workspaceUnavailable' : 'chooseWorkspace');
      return;
    }
    const params = args(workspace);
    if (!params.query) return;
    feedback.textContent = message || app.tr('searching');
    searchTimer = window.setTimeout(() => app.act(async () => {
      try {
        const value = searchReport(await invoke(app, 'file_search', params, workspace.id));
        if (index !== generation) return;
        visible = value;
        showResults();
      } catch (error) {
        if (index === generation) feedback.textContent = error instanceof Error ? error.message : String(error);
      }
    }), ms);
  }
  function replaceAll(): void {
    const source = visible;
    const workspace = current;
    const request = generation;
    if (replacing || !expanded || !source?.count || !workspace?.path) return;
    const params = { ...args(workspace), replacement: replacement.value, version: source.version };
    app.act(async () => {
      if (replacing) throw new Error(app.tr('replacing'));
      if (disposed || request !== generation || !expanded || params.replacement !== replacement.value) {
        throw new Error(app.tr('replaceChanged'));
      }
      const dirty = app.dirtyFile(source.paths);
      if (dirty) throw new Error(app.tr('replaceDirty', { name: dirty }));
      replacing = true;
      updateReplaceAction();
      try {
        const report = replaceReport(await invoke(app, 'file_replace_all', params, workspace.id));
        const message = app.tr('replaceSummary', { count: report.count, files: report.paths.length });
        if (!disposed && current?.id === workspace.id) schedule(0, message);
        else app.alert(message);
      } finally { replacing = false; updateReplaceAction() }
    });
  }
  for (const field of [query, include, exclude]) field.addEventListener('input', () => { remember(); schedule(220) });
  replacement.addEventListener('input', () => { remember(); showResults() });
  form.addEventListener('submit', event => { event.preventDefault(); schedule(0) });
  form.addEventListener('keydown', event => {
    if (event.key !== 'Enter' || event.isComposing || event.keyCode === 229 || !(event.target instanceof HTMLInputElement)) return;
    event.preventDefault();
    form.requestSubmit();
  });
  displayReplace();
  schedule(0);
  return { key: '', update: () => {
    const selected = picker.update();
    if (selected?.id !== current?.id || selected?.path !== current?.path) { schedule(0); return }
    if (!host.isConnected || !selected?.path || replacing || !query.value.trim()) return;
    const revision = app.fileRevision('tree', selected.path);
    if (revision !== undefined && revision !== observedRevision) schedule(180, notice, true);
  }, dispose: () => {
    disposed = true;
    generation += 1;
    app.observeFiles(host, []);
    if (searchTimer !== undefined) clearTimeout(searchTimer);
  } };
}
