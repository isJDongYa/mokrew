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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { SheetSelection } from './sheet-workbench.js';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { sheetRange, sheetColumn } from '@mokrew/document/sheet-layout';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';

type Page = 'calculation' | 'series' | 'backup';
type Options = {
  calculation: Fields; target?: SheetSelection; signal: AbortSignal; versions(): void;
  valid(): boolean;
};

function savedSeries(key: string): string[][] {
  try {
    const entries: unknown = JSON.parse(localStorage.getItem(key) ?? '[]');
    if (isList(entries)) return entries.filter((entry): entry is string[] =>
      isList(entry) && entry.length > 1 && entry.every(value => typeof value === 'string'));
  } catch { /* Start with an empty list when there are no readable local settings. */ }
  return [];
}

export function openSheetPreferences(tools: OfficeTools, options: Options): void {
  const { calculation, target, signal } = options;
  if (signal.aborted || document.querySelector('.sheet-preferences[open]')) return;
  const t = (zh: string, en: string) => tools.label([zh, en]);
  const title = t('表格偏好设置', 'Spreadsheet preferences');
  const dialog = element('dialog', 'sheet-settings sheet-preferences');
  dialog.setAttribute('aria-label', title);
  const sections = element('div', 'sheet-pref-tabs');
  const controls = element('div', 'sheet-pref-body');
  const message = element('div', 'sheet-pref-error');
  message.setAttribute('role', 'alert');
  const footer = element('div', 'sheet-settings-actions');
  const close = () => {
    signal.removeEventListener('abort', close);
    dialog.close();
    dialog.remove();
  };
  const cancel = button(tools.app.tr('cancel'), close);
  const accept = button(tools.app.tr('confirm'), () => tools.app.act(apply), undefined, 'primary-button');
  let saving = false;

  const mode = element('select');
  const modeTitle = t('计算方式', 'Calculation mode');
  mode.setAttribute('aria-label', modeTitle);
  mode.append(new Option(t('自动', 'Automatic'), 'auto'),
    new Option(t('自动（数据表除外）', 'Automatic except data tables'), 'autoNoTable'),
    new Option(t('手动', 'Manual'), 'manual'));
  const initialMode = String(calculation.mode || 'auto');
  mode.value = initialMode;
  const recalc = input(t('确认时重新计算工作簿', 'Recalculate on confirmation'), '', 'checkbox');
  const calc = element('div', 'sheet-local-body');
  calc.append(field(modeTitle, mode), field(recalc.placeholder, recalc),
    element('small', 'muted', t('计算方式仅影响当前工作簿，随工作簿保存。', 'Calculation mode is saved with this workbook.')));

  const series = element('div', 'sheet-local-body');
  const seriesKey = tools.app.storage(':sheet-custom-lists');
  const lists = savedSeries(seriesKey);
  const choose = element('select');
  const chooseTitle = t('已保存的序列', 'Saved lists');
  choose.setAttribute('aria-label', chooseTitle);
  const values = element('textarea');
  const caption = t('序列项，每行一项', 'List entries, one per line');
  values.setAttribute('aria-label', caption);
  values.rows = 5;
  const fill = input(t('填充当前选区', 'Fill current selection') + (target ? ' · ' + target.range : ''), '', 'checkbox');
  const area = target && sheetRange(target.range);
  const canFill = !!(target && area && target.writable !== false && !target.visibleRange && (target.ranges?.length ?? 1) <= 1
    && (area.start.row === area.end.row || area.start.column === area.end.column));
  fill.disabled = !canFill;
  const remove = button(t('删除序列', 'Delete list'), () => {
    if (choose.value === '') return;
    lists.splice(Number(choose.value), 1);
    refreshLists();
  });
  function refreshLists() {
    choose.replaceChildren(new Option(t('新建序列', 'New list'), ''));
    lists.forEach((list, index) => choose.append(new Option(list.join('、'), String(index))));
    values.value = '';
    remove.disabled = true;
  }
  refreshLists();
  choose.onchange = () => {
    remove.disabled = choose.value === '';
    values.value = remove.disabled ? '' : itemAt(lists, Number(choose.value)).join('\n');
  };
  series.append(field(chooseTitle, choose), field(caption, values), remove, field(fill.placeholder, fill),
    element('small', 'muted', t('序列保存在本机。选中单行或单列后，可循环填入并覆盖选区内容。',
      'Lists are stored locally. Select one row or column to replace its contents with a repeating list.')));

  const backups = element('div', 'sheet-local-body');
  backups.append(element('p', '', t('本机备份保留上次保存前的版本。恢复时另存为副本。',
    'Local backup retains the version before the last save. Restore it as a separate copy.')),
    textButton(t('查看本机备份', 'View local backups'), () => {
      if (!options.valid()) { message.textContent = changed(); return }
      options.versions();
    }, 'history'));
  const panes: Record<Page, HTMLElement> = { calculation: calc, series, backup: backups };
  function select(key: Page) {
    for (const [id, pane] of Object.entries(panes)) pane.hidden = key !== id;
    for (const item of sections.querySelectorAll('button')) item.setAttribute('aria-pressed', String(item.dataset.page === key));
  }
  for (const [id, label, glyph] of [['calculation', t('重新计算', 'Calculation'), 'calculator'],
    ['series', t('自定义序列', 'Custom lists'), 'list-ordered'], ['backup', t('备份', 'Backup'), 'archive-restore']] as const) {
    const command = textButton(label, () => select(id), glyph);
    command.dataset.page = id;
    sections.append(command);
    controls.append(panes[id]);
  }
  select('calculation');
  const changed = () => t('工作簿已变化，请重新打开偏好设置。', 'The workbook changed. Reopen preferences.');
  async function apply() {
    if (saving) return;
    if (!options.valid()) { message.textContent = changed(); return }
    const entries = values.value.split(/\r?\n/u).map(value => value.trim()).filter(Boolean);
    if ((entries.length || fill.checked || choose.value !== '') && entries.length < 2) {
      select('series');
      message.textContent = t('请至少输入两项。', 'Enter at least two list items.');
      return;
    }
    const commands: Fields[] = [];
    if (mode.value !== initialMode) commands.push({ kind: 'workbook.setCalculation', mode: mode.value });
    if (fill.checked && canFill && area && target) {
      const rows = area.end.row - area.start.row + 1, columns = area.end.column - area.start.column + 1;
      if (rows * columns > 10000) {
        select('series');
        message.textContent = t('单次填充最多 10000 格。', 'Fill at most 10,000 cells at a time.');
        return;
      }
      const values = Array.from({ length: rows }, (_, r) =>
        Array.from({ length: columns }, (_, c) => entries[(r + c) % entries.length]));
      commands.push({ kind: 'sheet.setRange', sheet: target.sheet, startCell: sheetColumn(area.start.column) + area.start.row, values });
    }
    if (recalc.checked) commands.push({ kind: 'workbook.recalculate' });
    const next = [...lists];
    if (entries.length) next[choose.value === '' ? lists.length : Number(choose.value)] = entries;
    saving = dialog.inert = true;
    try {
      if (commands.length) await tools.dispatch(commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands });
      if (JSON.stringify(next) !== JSON.stringify(savedSeries(seriesKey))) localStorage.setItem(seriesKey, JSON.stringify(next));
      close();
    } catch (error) { message.textContent = error instanceof Error ? error.message : String(error) }
    finally { saving = dialog.inert = false }
  }
  footer.append(cancel, accept);
  dialog.append(element('h3', '', title), sections, controls, message, footer);
  dialog.addEventListener('cancel', event => { event.preventDefault(); if (!saving) close() });
  signal.addEventListener('abort', close, { once: true });
  document.body.append(dialog);
  dialog.showModal();
}
