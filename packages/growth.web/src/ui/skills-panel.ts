import type { Skill, SkillEntry } from '@mokrew/growth.skills/skills';
import { button, element, icon, resourceIcon } from './dom.js';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

export function skillPanel(app: Workbench, host: HTMLElement, beforeOpen?: () => void): Panel {
  const body = element('div', 'file-panel skill-panel');
  const rows = element('div', 'file-list skill-list');
  const message = element('div', 'navigator-feedback');
  message.setAttribute('role', 'status');
  body.append(message, rows);
  host.append(body);
  const lifecycle = new AbortController();
  let load: AbortController | undefined;
  let loaded = false;
  const refresh = button(app.tr('reload'), () => { void update(true) }, 'refresh-cw', 'window-action');

  function open(skill: Skill, path: string): void {
    const owner = app.toolOwner;
    beforeOpen?.();
    app.act(() => app.openPath(path, undefined, undefined, owner, skill.scope === 'bundled'));
  }

  function branch(skill: Skill, directory: string | undefined, trigger: HTMLButtonElement, children: HTMLElement,
    populate: (entries: SkillEntry[]) => void, signal: AbortSignal): void {
    children.id = 'echo-skill-files-' + crypto.randomUUID();
    children.hidden = true;
    trigger.setAttribute('aria-expanded', 'false');
    trigger.setAttribute('aria-controls', children.id);
    let pending = false;
    let scanned = false;
    trigger.addEventListener('click', () => {
      const show = children.hidden;
      children.hidden = !show;
      trigger.setAttribute('aria-expanded', String(show));
      if (!show || scanned || pending) return;
      pending = true;
      children.replaceChildren(element('div', 'skill-files-message muted', app.tr('loadingSkills')));
      void app.api<SkillEntry[]>('skill.files', { id: skill.id, directory }, signal).then(entries => {
        if (signal.aborted) return;
        scanned = true;
        children.replaceChildren();
        if (entries.length) populate(entries);
        else children.append(element('div', 'skill-files-message muted', app.tr('pickerEmpty')));
      }).catch(error => {
        if (!signal.aborted) children.replaceChildren(element('div', 'skill-files-message danger',
          error instanceof Error ? error.message : String(error)));
      }).finally(() => { pending = false });
    });
  }

  function fileEntry(skill: Skill, entry: SkillEntry, depth: number, signal: AbortSignal): HTMLElement {
    const row = element('div', 'skill-file');
    row.dataset.skillFile = entry.relativePath;
    const directory = entry.kind === 'directory';
    const control = button(entry.name, () => { if (!directory) open(skill, entry.path) }, undefined, 'file-row skill-file-row');
    control.style.setProperty('--depth', String(depth));
    control.title = entry.path;
    const disclosure = element('span', 'file-disclosure');
    disclosure.setAttribute('aria-hidden', 'true');
    if (directory) disclosure.dataset.expandable = '';
    control.replaceChildren(disclosure, directory ? icon('folder') : resourceIcon(entry.name), element('span', 'file-name', entry.name));
    row.append(control);
    if (directory) {
      const children = element('div', 'skill-files');
      row.append(children);
      branch(skill, entry.relativePath, control, children,
        entries => children.append(...entries.map(entry => fileEntry(skill, entry, depth + 1, signal))), signal);
    }
    return row;
  }

  function skillEntry(skill: Skill, signal: AbortSignal): HTMLElement {
    const row = element('section', 'skill-entry');
    row.dataset.skill = skill.id;
    const line = element('div', 'skill-entry-line');
    const title = button(skill.name, () => open(skill, skill.path), undefined, 'skill-entry-open');
    title.title = skill.path;
    const copy = element('span', 'skill-entry-copy');
    copy.append(element('strong', 'skill-entry-name', skill.name));
    if (skill.description) copy.append(element('span', 'skill-entry-description muted', skill.description));
    title.replaceChildren(icon('book-open'), copy);
    const disclosure = button(app.tr('skillFiles') + ' · ' + skill.name, () => {}, 'chevron-right', 'skill-entry-disclosure');
    const children = element('div', 'skill-files');
    line.append(disclosure, title);
    row.append(line, children);
    branch(skill, undefined, disclosure, children,
      entries => children.append(...entries.map(entry => fileEntry(skill, entry, 1, signal))), signal);
    return row;
  }

  async function update(force = false): Promise<void> {
    if ((loaded && !force) || !app.state) return;
    loaded = true;
    load?.abort();
    const request = load = new AbortController();
    const signal = AbortSignal.any([lifecycle.signal, request.signal]);
    refresh.disabled = true;
    message.classList.remove('danger');
    message.hidden = false;
    message.textContent = app.tr('loadingSkills');
    try {
      const catalog = await app.api<Skill[]>('skill.list', { scope: 'global' }, signal);
      if (signal.aborted) return;
      rows.replaceChildren(...catalog.map(skill => skillEntry(skill, signal)));
      message.textContent = catalog.length ? '' : app.tr('noGlobalSkills');
      message.hidden = Boolean(catalog.length);
    } catch (error) {
      if (signal.aborted) return;
      message.classList.add('danger');
      message.textContent = error instanceof Error ? error.message : String(error);
    } finally {
      if (!signal.aborted) refresh.disabled = false;
    }
  }

  return { key: '', headerAction: refresh, update: () => { void update() }, dispose: () => lifecycle.abort() };
}
