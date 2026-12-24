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
import { readWordPreference } from './word-values.js';
import { optionalField, isList, records } from '@mokrew/contracts/field-values';
import type { WordMenuEntry } from './word-native-menu.js';
import { button, element, field, icon, input, resourceIcon } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const historyKey = (app: Workbench, workspace?: string) => app.storage(':word-open:' + (workspace ?? ''));
const historyLimit = 30;

interface RecentFile { path: string; size?: number; modifiedAt?: string }

function savedFiles(app: Workbench, workspace?: string): RecentFile[] {
  if (!app.localRuntime) return [];
  try {
    const saved: unknown = readWordPreference(historyKey(app, workspace));
    if (!isList(saved)) return [];
    const files: RecentFile[] = [];
    for (const entry of records(saved.slice(0, historyLimit))) {
      if (typeof entry?.path !== 'string' || !entry.path) continue;
      const size = typeof entry.size === 'number' && Number.isSafeInteger(entry.size) && entry.size >= 0 ? entry.size : undefined;
      const modifiedAt = typeof entry.modifiedAt === 'string' && Number.isFinite(Date.parse(entry.modifiedAt))
        ? entry.modifiedAt : undefined;
      files.push({ path: entry.path, ...optionalField('size', size), ...optionalField('modifiedAt', modifiedAt) });
    }
    return files;
  } catch { return [] }
}

export function rememberWordDocument(app: Workbench, workspace: string | undefined, path: string, file?: RecentFile): void {
  if (!app.localRuntime || !path) return;
  const files = savedFiles(app, workspace);
  const previous = files.findIndex(item => item.path === path);
  const { size, modifiedAt } = file ?? files[previous] ?? {};
  if (previous === 0 && files[0]?.size === size && files[0]?.modifiedAt === modifiedAt) return;
  if (previous >= 0) files.splice(previous, 1);
  files.unshift({ path, ...optionalField('size', size), ...optionalField('modifiedAt', modifiedAt) });
  try { localStorage.setItem(historyKey(app, workspace), JSON.stringify(files.slice(0, historyLimit))) }
  catch { /* Open tabs are still available without persistent storage. */ }
}

export function wordRecentDocuments(app: Workbench, workspace?: string): (RecentFile & { name: string })[] {
  const active = app.activeEditorFile();
  const saved = new Map(savedFiles(app, workspace).map(file => [file.path, file]));
  const paths = new Set<string>();
  if (active?.workspaceId === workspace && active?.localFile) paths.add(active.localFile);
  for (const path of saved.keys()) paths.add(path);
  for (const tab of app.openDocumentTabs()) {
    if (tab.workspaceId === workspace && tab.localFile) paths.add(tab.localFile);
  }
  return [...paths].slice(0, historyLimit).map(path => ({ ...saved.get(path), path, name: path.split(/[\\/]/u).pop() || path }));
}

// Keep parent directory names visible for identically named drafts. The
// complete path remains available in the accessible name and hover text.
export function wordFolderCaption(path:string):string {
  const folder=path.replaceAll('\\','/').split('/').slice(0,-1);
  return folder.length>2?'… / '+folder.slice(-2).join(' / '):folder.join('/')||'/';
}

function fileSize(size: number): string {
  if (size < 1024) return size + ' B';
  if (size < 1024 ** 2) return (size / 1024).toFixed(2) + ' KB';
  return (size / 1024 ** 2).toFixed(2) + ' MB';
}

// Only advertise formats handled by the local document engines. "All files"
// still goes through Workbench.openPath for inspection and editor selection.
const formats = [
  { id: 'word', title: ['文字', 'Word'], extensions: ['doc', 'docx', 'docm', 'dotx', 'dotm'] },
  { id: 'sheet', title: ['表格', 'Spreadsheet'], extensions: ['xlsx', 'xlsm', 'xltx', 'xltm'] },
  { id: 'slides', title: ['演示', 'Presentation'], extensions: ['ppt', 'pptx', 'pptm', 'potx', 'potm', 'ppsx', 'ppsm'] },
  { id: 'pdf', title: ['PDF', 'PDF'], extensions: ['pdf'] },
] as const;

function matches(name: string, type: string): boolean {
  const lower = name.toLowerCase();
  return type === 'all' || formats.some(format => (type === 'common' || format.id === type)
    && format.extensions.some(extension => lower.endsWith('.' + extension)));
}

function fileTypes(app: Workbench): HTMLSelectElement {
  const type = element('select');
  type.setAttribute('aria-label', officeLabel(app, ['文件类型', 'File type']));
  type.add(new Option(officeLabel(app, ['常用文件（文字、表格、演示、PDF）', 'Office documents and PDFs']), 'common'));
  for (const format of formats) {
    type.add(new Option(officeLabel(app, format.title) + ' (' + format.extensions.join(', ') + ')', format.id));
  }
  type.add(new Option(officeLabel(app, ['所有文件', 'All files']), 'all'));
  return type;
}

// The native menu only receives leaf names. The row actions retain the exact
// workspace document or local path, even for two files with identical names.
export function wordDocumentMenus(app: Workbench, workspace: string|undefined, active: string,
  open: (path:string)=>Promise<void>): WordMenuEntry[] {
  const files = officeLabel(app,['文件','File']);
  const section = officeLabel(app,['工作区','Workspace']);
  const word = (item:{name:string}) => /\.do[ct][xm]$/iu.test(item.name);
  const tabs = app.openDocumentTabs().filter(tab=>tab.workspaceId===workspace && word(tab));
  const recent = wordRecentDocuments(app,workspace).filter(word).slice(0,2);
  const items: WordMenuEntry[] = recent.map(({name,path},index)=>({
    section:files,label:(index+1)+' '+name,separated:index===0,
    run:()=>app.act(async()=>{
      const existing=app.openDocumentTabs().find(tab=>tab.workspaceId===workspace && tab.localFile===path);
      if (existing) { if(existing.resource!==active)app.open(existing); return }
      try { await open(path) }
      catch (error) {
        if (!(error instanceof Error && 'code' in error && (error.code==='ENOENT'||error.code==='ENOTDIR'))) throw error;
        app.alert(officeLabel(app,['文件已移走或无法读取。','The file has moved or is no longer accessible.']));
      }
    }),
  }));
  const names=new Set<string>();
  for (const tab of tabs) {
    const leaf=tab.name.replace(/[\u0000-\u001f\u007f]/gu,' ').slice(0,150);
    let label=leaf;
    for(let n=2;names.has(label);n++)label=leaf+' ('+n+')';
    names.add(label);
    items.push({section,label,checked:tab.resource===active,run:()=>{if(tab.resource!==active)app.open(tab)}});
  }
  return items;
}

export function openWordDocument(app: Workbench, workspace: string | undefined,
  open: (path: string) => Promise<void>, cancelled: () => void): void {
  if (document.querySelector('.path-picker[open]')) return;
  app.popups.closeAll();
  const recent = wordRecentDocuments(app, workspace);
  const title = officeLabel(app, ['打开文件', 'Open file']);
  const accept = officeLabel(app, ['打开', 'Open']);
  const typeLabel = officeLabel(app, ['文件类型', 'File type']);
  const filenameLabel = officeLabel(app, ['文件名称', 'File name']);
  const dialog = element('dialog', 'path-picker word-open-document');
  dialog.setAttribute('aria-label', title);
  const header = element('header', 'path-picker-header');
  const heading = element('h2', 'path-picker-title');
  heading.append(icon('folder-open'), element('span', '', title));
  const search = input(officeLabel(app, ['搜索最近文件', 'Search recent files']), '', 'search');
  search.autocomplete = 'off';
  header.append(heading, search, button(app.tr('close'), dismiss, 'x', 'path-picker-icon'));
  const sidebar = element('aside', 'word-open-places');
  const recentButton = button(officeLabel(app, ['最近', 'Recent']), () => {
    search.value = '';
    render();
    search.focus();
  }, undefined, 'path-picker-place');
  recentButton.setAttribute('aria-current', 'location');
  recentButton.prepend(icon('clock'));
  const browseButton = button(officeLabel(app, ['浏览', 'Browse']), () => browse(), undefined, 'path-picker-place');
  browseButton.prepend(icon('folder-open'));
  sidebar.append(recentButton, browseButton);
  const folders = new Set<string>();
  for (const { path, name } of recent) {
    const folder = path.slice(0, -name.length);
    if (!folder || folders.has(folder)) continue;
    if (!folders.size) sidebar.append(element('h3', 'menu-label', officeLabel(app, ['最近目录', 'Recent folders'])));
    folders.add(folder);
    const label = folder.slice(0, -1).split(/[\\/]/u).pop() || folder;
    const place = button(label, () => browse(path), undefined, 'path-picker-place');
    place.title = folder;
    place.replaceChildren(icon('folder'), element('span', '', label));
    sidebar.append(place);
  }
  const main = element('div', 'path-picker-main');
  const categories = element('div', 'word-open-categories');
  categories.setAttribute('role', 'group');
  categories.setAttribute('aria-label', typeLabel);
  const labels = element('div', 'word-open-columns');
  labels.append(element('span', '', officeLabel(app, ['名称', 'Name'])), element('span', '', officeLabel(app, ['路径', 'Path'])),
    element('span', '', officeLabel(app, ['修改时间', 'Modified'])), element('span', '', officeLabel(app, ['大小', 'Size'])));
  const stamp = new Intl.DateTimeFormat(app.language, {
    year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hour12: false,
  });
  const list = element('div', 'path-picker-list');
  const error = element('div', 'path-picker-error');
  error.setAttribute('role', 'alert');
  error.hidden = true;
  const footer = element('footer', 'word-open-fields');
  const filename = input(filenameLabel);
  filename.autocomplete = 'off';
  const type = fileTypes(app);
  const actions = element('div', 'path-picker-actions');
  const confirm = button(accept, () => { void choose() }, undefined, 'path-picker-action path-picker-accept');
  actions.append(button(app.tr('cancel'), dismiss, undefined, 'path-picker-action'), confirm);
  footer.append(field(filenameLabel, filename), field(typeLabel, type), actions);
  main.append(categories, labels, list, error, footer);
  dialog.append(header, sidebar, main);
  let category = 'word';
  let selected: string | undefined;
  let opening = false;

  function dismiss(): void {
    if (opening) return;
    dialog.close();
    dialog.remove();
    cancelled();
  }
  function target(): string | undefined {
    const value = filename.value.trim();
    if (!value || !matches(value, type.value)) return;
    if (selected) return selected;
    if (/^(?:[A-Za-z]:[\\/]|\/|\\\\)/u.test(value)) return value;
    const candidates = recent.filter(item => item.name === value);
    if (candidates.length === 1) return candidates[0]?.path;
    return undefined;
  }
  function sync(): void {
    confirm.disabled = opening || !target();
    error.hidden = true;
    for (const row of list.querySelectorAll('button')) {
      row.setAttribute('aria-pressed', String(row.dataset.path === selected));
    }
  }
  async function choose(): Promise<void> {
    const path = target();
    if (opening || !path) return;
    opening = true;
    dialog.setAttribute('aria-busy', 'true');
    error.hidden = true;
    try {
      await open(path);
      dialog.close();
      dialog.remove();
    } catch (failure) {
      error.textContent = failure instanceof Error ? failure.message : String(failure);
      error.hidden = false;
    } finally {
      dialog.removeAttribute('aria-busy');
      opening = false;
    }
  }
  function browse(folderHint?: string): void {
    if (opening) return;
    const filter = fileTypes(app);
    filter.value = type.value === 'common' && category !== 'all' ? category : type.value;
    // Tab switches affect the recent list, never the last folder accepted in Browse.
    // workspace.browse resolves the parent and falls back if it has disappeared.
    const lastBrowse = app.localRuntime ? historyKey(app, workspace) + ':browse' : undefined;
    let path = recent[0]?.path;
    if (lastBrowse) {
      try { path = localStorage.getItem(lastBrowse) || path }
      catch { /* Current document remains a useful fallback. */ }
    }
    dialog.close();
    dialog.remove();
    openPathPicker(app, {
      kind: 'file', ...optionalField('workspace', workspace), title, ...optionalField('path', folderHint ?? path), accept,
      extra: field(typeLabel, filter), accepts: name => matches(name, filter.value),
      confirm: async ([file]) => {
        await open(file);
        if (!lastBrowse || app.activeEditorFile()?.localFile !== file) return;
        try { localStorage.setItem(lastBrowse, file) }
        catch { /* Access to preferences is optional. */ }
      },
      cancelled,
    });
  }
  function render(): void {
    const needle = search.value.trim().toLowerCase();
    list.replaceChildren();
    selected = undefined;
    filename.value = '';
    for (const { name, path, size, modifiedAt } of recent) {
      if (!matches(name, category) || !matches(name, type.value) || !path.toLowerCase().includes(needle)) continue;
      const row = button(name, event => {
        selected = path;
        filename.value = name;
        sync();
        if (event.detail === 2) void choose();
      }, undefined, 'path-picker-row word-open-columns');
      row.dataset.path = row.title = path;
      const title = element('span');
      title.append(resourceIcon(name), element('span', '', name));
      const modified = element('time', 'muted', modifiedAt ? stamp.format(new Date(modifiedAt)) : '—');
      if (modifiedAt) modified.dateTime = modifiedAt;
      const bytes = element('span', 'muted', size !== undefined ? fileSize(size) : '—');
      if (size !== undefined) bytes.dataset.bytes = String(size);
      row.replaceChildren(title, element('span', 'word-open-path muted', path.slice(0, -name.length)), modified, bytes);
      list.append(row);
    }
    if (!list.childElementCount) list.append(element('div', 'menu-label', officeLabel(app, ['无最近文件', 'No recent files'])));
    for (const item of categories.querySelectorAll('button')) item.setAttribute('aria-pressed', String(item.dataset.format === category));
    sync();
  }
  for (const group of [{ id: 'all', title: ['全部', 'All'] as const }, ...formats]) {
    const item = button(officeLabel(app, group.title), () => {
      category = group.id;
      if (type.value !== 'common' && type.value !== 'all') type.value = 'common';
      render();
    });
    item.dataset.format = group.id;
    categories.append(item);
  }
  type.addEventListener('change', () => {
    category = type.value === 'common' ? 'all' : type.value;
    render();
  });
  filename.addEventListener('input', () => { selected = undefined; sync() });
  filename.addEventListener('keydown', event => {
    if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); void choose() }
  });
  search.addEventListener('input', render);
  search.addEventListener('keydown', event => {
    if (event.isComposing) return;
    const first = list.querySelector('button');
    if (event.key === 'ArrowDown') first?.focus();
    if (event.key === 'Enter') { first?.click(); void choose() }
  });
  list.addEventListener('keydown', event => {
    if (!(event.target instanceof HTMLButtonElement) || event.isComposing) return;
    const row = event.target;
    if (event.key === 'ArrowDown') {if (row.nextElementSibling instanceof HTMLElement) row.nextElementSibling.focus()}
    else if (event.key === 'ArrowUp') (row.previousElementSibling instanceof HTMLElement ? row.previousElementSibling : search).focus();
    else if (event.key === 'Enter') { row.click(); void choose() }
    else return;
    event.preventDefault();
  });
  dialog.addEventListener('cancel', event => { event.preventDefault(); dismiss() });
  render();
  document.body.append(dialog);
  dialog.showModal();
  search.focus();
}
