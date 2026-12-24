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
import { list, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { ConversationReference } from '@mokrew/contracts/references';
import { button, element, icon, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';

const readSkillList = reader(list(shape({id: text, name: text, description: text})), 'skill.list');

export const referenceTransfer = 'application/x-mokrew-reference';

export function openSkillReferencePicker(app: Workbench, anchor: HTMLElement, select: (value: ConversationReference) => Promise<void>): void {
  if (document.querySelector('.skill-reference-picker[open]')) return;
  app.popups.closeAll();
  const dialog = element('dialog', 'path-picker skill-reference-picker');
  dialog.setAttribute('aria-label', app.tr('chooseSkillReference'));
  const heading = element('header', 'path-picker-header');
  heading.append(element('h2', 'path-picker-title', app.tr('chooseSkillReference')),
    button(app.tr('close'), () => dialog.close(), 'x', 'path-picker-icon'));
  const toolbar = element('div', 'path-picker-toolbar');
  const search = input(app.tr('searchSkillReferences'), '', 'search');
  search.setAttribute('aria-label', app.tr('searchSkillReferences'));
  toolbar.append(icon('search'), search);
  const error = element('p', 'path-picker-error');
  error.setAttribute('role', 'alert');
  error.hidden = true;
  const list = element('div', 'path-picker-list skill-reference-list');
  let skills: { id: string; name: string; description: string }[] = [];
  const loading = new AbortController();
  const normalize = (text: string) => text.normalize('NFKC').toLocaleLowerCase();
  function render(): void {
    const query = normalize(search.value.trim());
    const matches = skills.filter(item => normalize([item.id, item.name, item.description].join('\n')).includes(query));
    list.replaceChildren(...matches.map(item => {
      const row = button(item.name, () => app.act(async () => {
        if (list.inert) return;
        list.inert = true;
        error.hidden = true;
        try { await select({ kind: 'skill', id: item.id }); dialog.close() }
        catch (failure) {
          error.textContent = failure instanceof Error ? failure.message : String(failure);
          error.hidden = false;
        }
        finally { list.inert = false }
      }), undefined, 'path-picker-entry');
      row.dataset.skillReference = item.id;
      row.replaceChildren(icon('book-open'), element('span', '', item.name), element('span', 'muted', item.description));
      return row;
    }));
    if (!matches.length) list.append(element('p', 'navigator-feedback', app.tr('noMatch')));
  }
  search.addEventListener('input', render);
  search.addEventListener('keydown', event => {
    const first = list.querySelector('button');
    if (event.key === 'ArrowDown') { event.preventDefault(); first?.focus() }
    if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); first?.click() }
  });
  list.addEventListener('keydown', event => {
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
    const buttons = [...list.querySelectorAll('button')];
    const index = buttons.findIndex(item => item === event.target) + (event.key === 'ArrowDown' ? 1 : -1);
    event.preventDefault();
    if (index < 0) search.focus();
    else buttons[Math.min(index, buttons.length - 1)]?.focus();
  });
  dialog.append(heading, toolbar, error, list);
  dialog.addEventListener('close', () => { loading.abort(); dialog.remove(); if (anchor.isConnected) anchor.focus({ preventScroll: true }) });
  document.body.append(dialog);
  render();
  dialog.showModal();
  search.focus();
  void app.api('skill.list', {}, loading.signal).then(readSkillList).then(result => {
    if (loading.signal.aborted) return;
    skills = result;
    render();
  }).catch((error: unknown) => { if (!loading.signal.aborted) app.alert(error) });
}
