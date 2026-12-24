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
import { isTemplateSummary } from '@mokrew/workbench/action-results';
import { list, reader } from '@mokrew/contracts/response-checks';
import { button, element, icon, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';

const readTemplates = reader(list(isTemplateSummary), 'templates');

interface TemplatePickerOptions {
  anchor: HTMLElement;
  selected?: string;
  select: (id: string | null) => void | Promise<void>;
}

const normalized = (value: string) => value.normalize('NFKC').toLocaleLowerCase();
const unique = (items: string[]) => [...new Set(items)].sort((a, b) => a.localeCompare(b));

export function openTemplatePicker(app: Workbench, options: TemplatePickerOptions): void {
  if (document.querySelector('.template-picker[open]')) return;
  app.popups.closeAll();
  const dialog = element('dialog', 'path-picker template-picker');
  dialog.setAttribute('aria-label', app.tr('chooseTemplate'));
  const header = element('header', 'path-picker-header');
  const title = element('h2', 'path-picker-title');
  title.append(icon('file-text'), element('span', '', app.tr('chooseTemplate')));
  const close = button(app.tr('close'), () => dialog.close(), 'x', 'path-picker-icon');
  header.append(title, close);

  const toolbar = element('div', 'path-picker-toolbar');
  const search = input(app.tr('searchTemplates'));
  search.setAttribute('aria-label', app.tr('searchTemplates'));
  search.autocomplete = 'off';
  toolbar.append(icon('search'), search);

  const body = element('div', 'path-picker-body template-picker-body');
  const categories = element('nav', 'path-picker-locations template-categories');
  categories.setAttribute('aria-label', app.tr('templateCategory'));
  const results = element('div', 'template-results');
  const tags = element('div', 'template-filters');
  tags.setAttribute('role', 'group');
  tags.setAttribute('aria-label', app.tr('templateTags'));
  const list = element('div', 'path-picker-list template-list');
  const status = element('span', 'muted template-count');
  status.setAttribute('role', 'status');
  results.append(tags, list);
  body.append(categories, results);

  const footer = element('footer', 'path-picker-footer template-footer');
  const useDefault = button(app.tr('defaultSystemPrompt'), () => { void choose(null) }, undefined, 'template-default');
  if (!options.selected) useDefault.setAttribute('aria-current', 'true');
  const problem = element('span', 'template-problem');
  problem.setAttribute('role', 'alert');
  footer.append(useDefault, problem, status);
  dialog.append(header, toolbar, body, footer);

  const request = new AbortController();
  let templates = app.state?.templates ?? [];
  let category: string | undefined;
  const activeTags = new Set<string>();
  let choosing = false;

  async function choose(id: string | null): Promise<void> {
    if (choosing) return;
    choosing = true;
    problem.textContent = '';
    try {
      await options.select(id);
      if (dialog.open) dialog.close();
    } catch (error) {
      problem.textContent = error instanceof Error ? error.message : String(error);
    } finally { choosing = false }
  }

  function renderCategories(): void {
    const names = unique(templates.map(item => item.category));
    if (category && !names.includes(category)) category = undefined;
    categories.replaceChildren(...[undefined, ...names].map(name => {
      const control = button(name ?? app.tr('allTemplateCategories'), () => {
        category = name;
        for (const entry of categories.querySelectorAll('button')) entry.removeAttribute('aria-current');
        control.setAttribute('aria-current', 'location');
        renderResults();
      }, undefined, 'path-picker-place');
      if (name === category) control.setAttribute('aria-current', 'location');
      return control;
    }));
  }

  function renderTags(): void {
    const known = new Map<string, string>();
    for (const label of unique(templates.flatMap(item => item.tags))) {
      if (!known.has(normalized(label))) known.set(normalized(label), label);
    }
    for (const label of activeTags) if (!known.has(label)) activeTags.delete(label);
    tags.hidden = known.size === 0;
    tags.replaceChildren(...[...known].map(([key, label]) => {
      const chip = button(label, () => {
        if (activeTags.has(key)) activeTags.delete(key);
        else activeTags.add(key);
        chip.setAttribute('aria-pressed', String(activeTags.has(key)));
        renderResults();
      }, undefined, 'template-tag-filter');
      chip.setAttribute('aria-pressed', String(activeTags.has(key)));
      return chip;
    }));
  }

  function renderResults(): void {
    const terms = normalized(search.value).trim().split(/\s+/u).filter(Boolean);
    const matching = templates.filter(item => {
      if (category && item.category !== category) return false;
      const labels = new Set(item.tags.map(normalized));
      if ([...activeTags].some(tag => !labels.has(tag))) return false;
      const searchable = normalized([item.directoryName, item.name, item.purpose, item.category, ...item.tags].join(' '));
      return terms.every(term => searchable.includes(term));
    });
    status.textContent = String(matching.length) + ' / ' + String(templates.length);
    list.replaceChildren();
    if (!matching.length) {
      list.append(element('p', 'muted template-empty', app.tr('noMatchingTemplates')));
      return;
    }
    for (const item of matching) {
      const row = button(item.directoryName, () => { void choose(item.id) }, undefined, 'path-picker-row template-row');
      row.dataset.templateId = item.id;
      const detail = element('span', 'template-row-detail');
      const headline = element('span', 'template-row-name', item.directoryName);
      if (!category) headline.append(element('span', 'template-row-category', item.category));
      detail.append(headline);
      if (item.purpose) detail.append(element('span', 'muted template-row-purpose', item.purpose));
      if (item.tags.length) {
        const labels = element('span', 'template-row-tags');
        labels.append(...item.tags.map(label => element('span', 'template-row-tag', label)));
        detail.append(labels);
      }
      row.replaceChildren(icon('file-text'), detail);
      if (item.id === options.selected) {
        row.setAttribute('aria-current', 'true');
        row.append(icon('check'));
      }
      list.append(row);
    }
  }

  search.addEventListener('input', renderResults);
  search.addEventListener('keydown', event => {
    if (event.isComposing || event.key !== 'ArrowDown') return;
    const first = list.querySelector<HTMLButtonElement>('button');
    if (first) {
      event.preventDefault();
      first.focus();
    }
  });
  list.addEventListener('keydown', event => {
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
    const rows = [...list.querySelectorAll('button')];
    const index = rows.findIndex(item => item === document.activeElement);
    const next = event.key === 'ArrowUp' ? rows[index - 1] ?? search : rows[index + 1];
    if (next) {
      event.preventDefault();
      next.focus();
    }
  });
  dialog.addEventListener('close', () => {
    request.abort();
    dialog.remove();
    if (options.anchor.isConnected) options.anchor.focus({ preventScroll: true });
  }, { once: true });
  renderCategories();
  renderTags();
  renderResults();
  document.body.append(dialog);
  dialog.showModal();
  search.focus();
  void app.api('template.list', {}, request.signal).then(readTemplates).then(items => {
    if (!dialog.open) return;
    templates = items;
    renderCategories();
    renderTags();
    renderResults();
  }).catch((error: unknown) => {
    if (!request.signal.aborted) problem.textContent = error instanceof Error ? error.message : String(error);
  });
}
