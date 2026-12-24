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
import { finite, flag, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { SheetSelection } from './sheet-workbench.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Anchor } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Fields = Record<string, unknown>;
type RevisionRow = { id: string; batch: string; kind: string; author: string; dateTime: string;
  sheet?: string; sourceSheet?: string; historicalSheetId?: number; reference?: string; before?: string; after?: string;
  action?: string; depth: number; reviewed: boolean; rejected: boolean; restored: boolean;
  navigate?: { sheet: string; start: string; end: string } };
type History = {
  total: number; items: RevisionRow[]; users: { id: number; guid: string; name: string; dateTime: string }[];
  issueCount?: number; sheetFilter?: string; cellFilter?: string;
};

const readHistory = reader(shape<History>({
  total: finite, issueCount: optional(finite), sheetFilter: optional(text), cellFilter: optional(text),
  users: list(shape({ id: finite, guid: text, name: text, dateTime: text })),
  items: list(shape<RevisionRow>({
    id: text, batch: text, kind: text, author: text, dateTime: text, sheet: optional(text),
    sourceSheet: optional(text), historicalSheetId: optional(finite), reference: optional(text),
    before: optional(text), after: optional(text), action: optional(text), depth: finite,
    reviewed: flag, rejected: flag, restored: flag,
    navigate: optional(shape({ sheet: text, start: text, end: text })),
  })),
}), 'workbook revision history');

export function openSheetRevisionHistory(app: Workbench, anchor: Anchor, selection: SheetSelection | undefined,
  read: (fields: Fields, signal: AbortSignal) => Promise<unknown>, locate: (sheet: string, start: string, end: string) => void): void {
  const local = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
  const title = local('工作簿修订历史', 'Workbook revision history');
  const kinds: Record<string, string> = {
    rcc: local('单元格更改', 'Cell change'), rrc: local('行列更改', 'Row or column change'),
    rm: local('移动单元格', 'Move cells'), ris: local('插入工作表', 'Insert sheet'), rsnm: local('工作表重命名', 'Rename sheet'),
    rfmt: local('修改格式', 'Change format'), raf: local('自动套用格式', 'Apply autoformat'),
    rcmt: local('批注修订', 'Comment revision'), rdn: local('名称修订', 'Defined name revision'),
    rcft: local('合并冲突', 'Merge conflict'), rqt: local('查询表修订', 'Query table revision'),
    rcv: local('视图修订', 'Custom view revision'),
  };
  const actions: Record<string, string> = {
    insertRow: local('插入行', 'Insert row'), insertCol: local('插入列', 'Insert column'),
    deleteRow: local('删除行', 'Delete row'), deleteCol: local('删除列', 'Delete column'),
    add: local('添加', 'Add'), delete: local('删除', 'Delete'), modify: local('修改', 'Modify'),
  };
  const panel = element('section', 'menu form-popover sheet-revision-history');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', title);
  const head = element('header', 'sheet-revision-header');
  head.append(element('strong', '', title), button(app.tr('close'), () => app.popups.close(true), 'x'));
  const controls = element('div', 'sheet-revision-controls');
  const all = button(local('整个工作簿', 'Whole workbook'), () => filter(false));
  const cell = button(local('当前单元格', 'Current cell') + (selection ? ' · ' + selection.cell : ''), () => filter(true));
  cell.disabled = !selection;
  controls.append(all, cell);
  const rows = element('div', 'sheet-revision-rows');
  const messages = element('div', 'sheet-revision-status muted');
  messages.setAttribute('role', 'status');
  const navigation = element('div', 'sheet-revision-navigation');
  const previous = button(app.tr('previousPage'), () => refresh(Math.max(0, offset - size)), 'chevron-left');
  const next = button(app.tr('nextPage'), () => refresh(offset + size), 'chevron-right');
  navigation.append(previous, messages, next);
  const users = element('details', 'sheet-revision-users');
  const userHeading = element('summary', '', local('共享用户', 'Shared users'));
  const userList = element('ul');
  users.append(userHeading, userList);
  panel.append(head, controls, rows, users, navigation);
  let controller: AbortController | undefined;
  let scoped = false;
  let offset = 0;
  const size = 18;

  function filter(value: boolean) {
    scoped = value;
    all.setAttribute('aria-pressed', String(!value));
    cell.setAttribute('aria-pressed', String(value));
    refresh(0);
  }
  function paint(item: RevisionRow) {
    const article = element('article', 'sheet-revision-record');
    article.dataset.revision = item.id;
    article.dataset.revisionBatch = item.batch;
    article.dataset.revisionKind = item.kind;
    if (item.depth > 0) article.classList.add('nested-revision');
    const label = actions[item.action ?? ''] ?? kinds[item.kind] ?? item.kind;
    const author = [item.author, item.dateTime].filter(Boolean).join(' · ');
    const line = element('div', 'sheet-revision-record-title');
    line.append(element('strong', '', label), element('span', 'muted', author));
    article.append(line);
    const location = [item.sheet ?? (item.historicalSheetId !== undefined ? '#' + item.historicalSheetId : undefined), item.reference]
      .filter(Boolean).join('!');
    if (item.navigate) {
      const destination = item.navigate;
      article.append(button(location, () => { app.popups.close(); locate(destination.sheet, destination.start, destination.end) },
        undefined, 'sheet-revision-location'));
    } else if (location) article.append(element('span', 'sheet-revision-location muted', location));
    if (item.before !== undefined || item.after !== undefined) {
      const values = element('div', 'sheet-revision-values');
      const blank = local('空值', 'Blank');
      values.append(element('span', 'old-value', item.before ?? blank), element('span', 'muted', '→'),
        element('span', 'new-value', item.after ?? blank));
      article.append(values);
    }
    const marks = [
      item.reviewed && local('已审阅', 'Reviewed'),
      item.rejected && local('因撤销产生', 'From rejection'),
      item.restored && local('撤销已恢复', 'Rejection restored'),
    ].filter(Boolean);
    if (marks.length) article.append(element('div', 'muted', marks.join(' · ')));
    return article;
  }
  function refresh(start: number) {
    controller?.abort();
    controller = new AbortController();
    const { signal } = controller;
    previous.disabled = next.disabled = true;
    messages.textContent = local('正在读取修订', 'Reading revisions');
    void read({ view: 'revisionHistory', offset: start, size,
      ...(scoped && selection ? { sheet: selection.sheet, cell: selection.cell } : {}) }, signal).then(payload => {
      if (signal.aborted) return;
      const result = readHistory(payload);
      offset = start;
      rows.replaceChildren(...result.items.map(paint));
      rows.style.blockSize = Math.max(78, Math.min(360, result.items.length * 68)) + 'px';
      rows.scrollTop = 0;
      if (!result.total) rows.append(element('p', 'muted', local('此范围没有已保存的修订', 'No saved revisions in this scope')));
      previous.disabled = !start;
      next.disabled = start + size >= result.total;
      messages.textContent = result.total ? (start + 1) + '–' + Math.min(result.total, start + size) + ' / ' + result.total : '0';
      if (result.issueCount) messages.textContent += ' · ' + local('部分修订部件无法读取', 'Some revision parts could not be read');
      users.hidden = !result.users.length;
      userList.replaceChildren(...result.users.map(user => element('li', '', user.name + ' · ' + user.dateTime)));
    }).catch(() => {
      if (!signal.aborted) messages.textContent = local('无法读取工作簿修订历史', 'Unable to read revision history');
    });
  }
  app.popups.open(anchor, panel, true, false, 'bottom', () => controller?.abort());
  filter(false);
}
