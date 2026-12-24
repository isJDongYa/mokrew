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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { toolOwnerKey, toolOwnerArgs, type Tab } from '@mokrew/workbench/workbench';
import { button, element, icon, resourceIcon, type Anchor, type MenuAction } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { createDocumentFile } from '@mokrew/workbench/ui/panel-tools';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from '@mokrew/growth.web/ui/web';

import type { SheetTabAction } from '@mokrew/contracts/workbook-window';
import { canOpenDocument } from '@mokrew/workbench/ui/document-modules';

// Keep path history within the same runtime, editor owner and local workspace.
function recentKey(app: Workbench, tab: Tab): string {
  return app.storage(':recent-workbooks:' + JSON.stringify([toolOwnerKey(tab), tab.workspaceId]));
}

function recentFiles(app: Workbench, tab: Tab): string[] {
  try {
    const saved: unknown = JSON.parse(localStorage.getItem(recentKey(app, tab)) ?? '[]');
    if (isList(saved)) return saved.filter((path: unknown): path is string =>
      typeof path === 'string' && canOpenDocument(path, 'xlsx')).slice(0, 20);
  } catch { /* Browsing local files still works without persistent history. */ }
  return [];
}

export function rememberWorkbook(app: Workbench, tab: Tab): void {
  if (tab.readOnly || !tab.localFile) return;
  const paths = [tab.localFile, ...recentFiles(app, tab).filter(path => path !== tab.localFile)].slice(0, 20);
  try { localStorage.setItem(recentKey(app, tab), JSON.stringify(paths)) } catch { /* Optional preference. */ }
}

function sheetMenu(app: Workbench, anchor: Anchor, body: HTMLElement): void {
  body.setAttribute('role', 'menu');
  body.addEventListener('keydown', event => {
    if (event.key === 'ArrowLeft' && body.classList.contains('sheet-file-panel')) {
      event.preventDefault();
      app.popups.close(true);
      return;
    }
    if (!['ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) return;
    event.preventDefault();
    const entries = [...body.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
    const index = entries.findIndex(item=>item===document.activeElement);
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? entries.length - 1
      : (index + (event.key === 'ArrowDown' ? 1 : -1) + entries.length) % entries.length;
    entries[next]?.focus();
  });
  if (anchor instanceof HTMLElement) anchor.setAttribute('aria-expanded', 'true');
  app.popups.open(anchor, body, true, false, 'bottom', () => {
    if (anchor instanceof HTMLElement) anchor.setAttribute('aria-expanded', 'false');
  });
}

function command(app: Workbench, action: MenuAction): HTMLButtonElement {
  const item = button(action.label, () => { app.popups.closeAll(); action.run() });
  item.setAttribute('role', 'menuitem');
  item.disabled = !!action.disabled;
  if (action.icon) item.prepend(icon(action.icon));
  return item;
}

export function chooseWorkbook(app: Workbench, tab: Tab, locate = false): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  openPathPicker(app, {
    kind: 'file', ...optionalField('workspace', tab.workspaceId), ...optionalField('path', locate ? tab.path : undefined),
    title: locate ? local('打开文件位置', 'Open file location') : local('打开文件', 'Open file'),
    accept: local('打开', 'Open'),
    confirm: async ([path]) => app.openPath(path, tab.workspaceId, undefined, tab),
  });
}

export function newWorkbook(app: Workbench, tab: Tab): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  let created: string | undefined;
  openPathPicker(app, {
    kind: 'save', ...optionalField('workspace', tab.workspaceId), ...optionalField('path', tab.path),
    title: local('新建空白工作簿', 'New blank workbook'), accept: local('新建', 'New'),
    name: local('工作簿1.xlsx', 'Book1.xlsx'),
    confirm: async ([name]) => {
      const path = /\.xlsx$/iu.test(name) ? name : name + '.xlsx';
      created = await createDocumentFile(app, { path }, tab.workspaceId);
    },
    accepted: async () => { if (created) await app.openPath(created, tab.workspaceId, undefined, tab) },
  });
}

export function showSheetFiles(app: Workbench, tab: Tab, anchor: HTMLElement, actions: MenuAction[]): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const panel = element('div', 'menu sheet-file-panel');
  panel.setAttribute('aria-label', local('文件', 'File'));
  const rail = element('div', 'sheet-file-commands');
  const back = button(local('返回', 'Back'), () => app.popups.close(true), 'arrow-left');
  back.setAttribute('role', 'menuitem');
  const open = () => chooseWorkbook(app, tab);
  const openCommand = command(app, { label: local('打开', 'Open'), icon: 'folder-open', run: open });
  openCommand.setAttribute('aria-current', 'page');
  rail.append(back, command(app, { label: local('新建', 'New'), icon: 'file-plus', run: () => newWorkbook(app, tab) }), openCommand);
  for (const action of actions) {
    if (action.separated) rail.append(element('hr', 'menu-separator'));
    rail.append(command(app, action));
  }
  const content = element('section', 'sheet-file-open');
  content.append(element('h2', '', local('打开', 'Open')),
    command(app, { label: local('打开文件', 'Open file'), icon: 'folder-open', run: open }),
    element('h3', '', local('最近文档', 'Recent documents')));
  const recent = element('div', 'sheet-file-recent');
  for (const path of recentFiles(app, tab)) {
    const name = path.split(/[\\/]/u).at(-1)??path;
    const entry = command(app, { label: name, run: () => app.act(() => app.openPath(path, tab.workspaceId, undefined, tab)) });
    entry.title = path;
    const copy = element('span');
    copy.append(element('strong', '', name), element('small', '', path));
    entry.replaceChildren(resourceIcon(name), copy);
    recent.append(entry);
  }
  if (!recent.childElementCount) recent.append(element('p', '', local('暂无最近文档', 'No recent documents')));
  content.append(recent);
  panel.append(rail, content);
  sheetMenu(app, anchor, panel);
}

export function showSheetTabMenu(app: Workbench, tab: Tab, anchor: Anchor, options: {
  pinned: boolean; togglePin(): void;
  run(action: SheetTabAction): void; openWindow(): void;
  close(which: 'self' | 'others' | 'right' | 'all'): void;
  others: boolean; right: boolean;
}): void {
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const panel = element('div', 'menu sheet-file-tab-menu');
  panel.setAttribute('aria-label', tab.name);
  const row = (...actions: MenuAction[]) => {
    const group = element('div', 'sheet-tab-commands');
    group.append(...actions.map(action => command(app, action)));
    panel.append(group);
  };
  const separator = () => panel.append(element('hr', 'menu-separator'));
  row({ label: app.tr('save'), icon: 'save', run: () => options.run('save') },
    { label: app.tr('saveAs'), run: () => options.run('saveAs') });
  separator();
  row({ label: local('打开文件位置', 'Open file location'), icon: 'folder-open', disabled: !tab.path, run: () => app.act(async()=>{
    if(app.localRuntime&&tab.resource&&window.mokrew?.revealWorkbook&&await window.mokrew.revealWorkbook({
      id:tab.resource,...optionalField('workspace', tab.workspaceId),...toolOwnerArgs(tab),
    }))return;
    chooseWorkbook(app,tab,true);
  }) });
  row({ label: local('输出为 PDF', 'Export PDF'), icon: 'file-down', run: () => options.run('pdf') },
    { label: local('输出为图片', 'Export image'), run: () => options.run('image') });
  separator();
  row({ label: local('历史版本', 'Version history'), icon: 'history', run: () => options.run('versions') });
  row({ label: local('属性', 'Properties'), icon: 'info', run: () => options.run('properties') });
  separator();
  row({ label: options.pinned ? local('取消固定标签', 'Unpin tab') : local('固定标签', 'Pin tab'), icon: 'pin', run: options.togglePin });
  row({ label: local('在新的工作区中打开', 'Open in new workspace'), icon: 'panels-top-left',
    disabled: !app.localRuntime || !window.mokrew?.sheetWindow, run: options.openWindow });
  row({ label: app.tr('close'), icon: 'x', run: () => options.close('self') });
  row({ label: local('关闭其他', 'Close others'), disabled: !options.others, run: () => options.close('others') },
    { label: local('右侧', 'To right'), disabled: !options.right, run: () => options.close('right') },
    { label: local('全部', 'All'), run: () => options.close('all') });
  sheetMenu(app, anchor, panel);
}
