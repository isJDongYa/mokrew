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
import { errorText } from '@mokrew/contracts/schema';
import { extent } from '@mokrew/workbench/workbench';
import { occupiedDocks } from '@mokrew/workbench/window-layout';
import type { WindowLayout } from '@mokrew/workbench/window-layout';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';

export function createLayoutSettings(app: Workbench, host: HTMLElement): void {
  const toolbar = element('div', 'layout-toolbar');
  const add = textButton(app.tr('saveCurrentLayout'), () => editName(), 'plus', 'flat-button');
  const editor = element('div', 'layout-name-editor');
  const feedback = element('p', 'layout-feedback');
  feedback.setAttribute('role', 'status');
  const list = element('ul', 'layout-list');
  toolbar.append(add);
  host.append(toolbar, editor, feedback, list);

  function perform(action: () => void, message: string): void {
    try {
      action();
      feedback.textContent = message;
    } catch (error) { feedback.textContent = errorText(error) }
  }

  function editName(original?: string, anchor = add): void {
    feedback.textContent = '';
    const form = element('form', 'layout-name-form');
    const label = app.tr('layoutName');
    const name = input(label, original);
    const submit = element('button', 'primary-button', app.tr('save'));
    submit.type = 'submit';
    const cancel = () => { editor.replaceChildren(); anchor.focus() };
    form.append(field(label, name), submit, button(app.tr('cancel'), cancel, undefined, 'flat-button'));
    form.addEventListener('submit', event => {
      event.preventDefault();
      const value = name.value.trim();
      perform(() => {
        app.saveLayoutPreset(value, original);
        editor.replaceChildren();
        renderList();
        add.focus();
      }, app.tr('layoutSaved', { name: value }));
    });
    form.addEventListener('keydown', event => {
      if (event.key !== 'Escape' || event.isComposing) return;
      event.preventDefault();
      event.stopPropagation();
      cancel();
    });
    editor.replaceChildren(form);
    name.focus();
    if (original) name.select();
  }

  function row(layout: WindowLayout, preset?: string): HTMLElement {
    const name = preset ?? app.tr('defaultDockLayout');
    const line = element('li', 'layout-row');
    const preview = element('div', 'layout-preview');
    const docks = occupiedDocks(layout);
    const labels = docks.map(dock => app.tr('dockNumber', { number: dock.id }) + ' · ' + app.windowLabel(dock.window));
    preview.title = labels.join('\n');
    preview.setAttribute('role', 'img');
    preview.setAttribute('aria-label', labels.join(', ') || app.tr('showWorkbenchWindow'));
    for (const { id, rect } of docks) {
      const cell = element('span', 'layout-preview-dock', String(id));
      const percentage = (value: number) => (value / extent * 100) + '%';
      Object.assign(cell.style, {
        left: percentage(rect.x), top: percentage(rect.y), width: percentage(rect.width), height: percentage(rect.height),
      });
      preview.append(cell);
    }
    const actions = element('div', 'layout-row-actions');
    const apply = button(app.tr(preset === undefined ? 'restoreDefaultLayout' : 'applyLayout'), () => {
      perform(() => app.applyLayoutPreset(preset), app.tr('layoutApplied', { name }));
    }, undefined, 'flat-button');
    if (preset !== undefined) apply.setAttribute('aria-label', app.tr('applyNamedLayout', { name }));
    actions.append(apply);
    if (preset !== undefined) {
      const more = button(app.tr('layoutActions', { name }), () => app.popups.menu(more, [
        { label: app.tr('rename'), icon: 'pencil', run: () => editName(preset, more) },
        { label: app.tr('updateLayoutPreset'), icon: 'refresh-cw', run: () => perform(() => {
          app.updateLayoutPreset(preset);
          renderList();
          add.focus();
        }, app.tr('layoutSaved', { name })) },
        { label: app.tr('removeLayoutPreset'), icon: 'trash-2', danger: true, separated: true, run: () => perform(() => {
          app.deleteLayoutPreset(preset);
          renderList();
          add.focus();
        }, app.tr('layoutRemoved', { name })) },
      ]), 'ellipsis');
      more.setAttribute('aria-haspopup', 'menu');
      actions.append(more);
    }
    line.append(preview, element('strong', 'layout-row-name', name), actions);
    return line;
  }

  function renderList(): void {
    list.replaceChildren(row(app.defaultLayout()), ...app.layoutPresets().map(preset => row(preset.layout, preset.name)));
  }
  renderList();
}
