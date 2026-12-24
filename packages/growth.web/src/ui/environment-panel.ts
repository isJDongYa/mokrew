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
import { optionalField } from '@mokrew/contracts/field-values';
import { choice, finite, flag, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { EnvironmentGroup, EnvironmentReport, ProgramKind, ProgramSource } from '@mokrew/contracts/programs';
import type { Label } from '@mokrew/workbench/workbench-ui';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

const readEnvironment = reader(shape({
  host: shape({name: text, platform: text, arch: text}), workspaceId: optional(text), revision: finite,
  generation: finite,
  groups: list(shape({
    kind: choice('chrome', 'node', 'shell', 'qpdf', 'verapdf'),
    preference: optional(shape({path: text, scope: choice('workspace', 'runtime')})),
    programs: list(shape({
      registered: optional(flag), path: text,
      source: choice('path', 'system', 'environment', 'runtime', 'manual'), version: optional(text),
      shell: optional(choice('posix', 'cmd', 'powershell')), isolated: optional(flag),
      nodeCommand: optional(flag), problem: optional(choice('missing', 'notExecutable', 'unrecognized')),
      active: finite,
    })),
  })),
}), 'environment');

const kinds: Record<ProgramKind, string> = { node: 'Node.js', shell: 'Shell', chrome: 'Chrome / Chromium', qpdf: 'QPDF', verapdf:'veraPDF' };
const sources: Record<ProgramSource, Label> = {
  path: 'environmentSourcePath', system: 'environmentSourceSystem', environment: 'environmentSourceEnv',
  runtime: 'environmentSourceRuntime', manual: 'environmentSourceManual',
};

export function createEnvironmentPanel(app: Workbench, host: HTMLElement): Panel {
  const controls = element('div', 'environment-controls');
  const machine = element('div', 'environment-host muted');
  const scope = element('select', 'environment-scope');
  scope.setAttribute('aria-label', app.tr('environmentScope'));
  scope.addEventListener('change', () => { void load('list') });
  const detect = textButton(app.tr('environmentRefresh'), () => { void load('refresh') }, 'refresh-cw', 'flat-button');
  controls.append(machine, scope, detect);
  const message = element('div', 'environment-feedback muted');
  message.setAttribute('role', 'status');
  const catalog = element('div', 'environment-rows');
  host.append(controls, message, catalog);

  type Action = 'list' | 'refresh' | 'register' | 'default' | 'remove';
  let report: EnvironmentReport | undefined;
  let request: AbortController | undefined;
  let scopeStamp = '';
  let observedBoot = app.state?.cursor.boot;
  let disposed = false;

  function render(value: EnvironmentReport): void {
    const { name, platform, arch } = value.host;
    machine.textContent = [name, platform, arch].filter(Boolean).join(' · ');
    const previous = document.activeElement instanceof HTMLElement ? document.activeElement : null;
    const key = catalog.contains(previous) ? previous?.dataset.environmentControl : undefined;
    catalog.replaceChildren(...value.groups.map(group));
    if (key) catalog.querySelector<HTMLElement>('[data-environment-control="' + CSS.escape(key) + '"]')?.focus({ preventScroll: true });
  }

  function control(label: Label, action: () => void, key: string, glyph?: string): HTMLButtonElement {
    const item = button(app.tr(label), action, glyph, 'flat-button');
    item.dataset.environmentControl = key;
    return item;
  }

  function group(data: EnvironmentGroup): HTMLElement {
    const { kind, preference, programs } = data;
    const section = element('section', 'environment-row');
    section.dataset.programKind = kind;
    const header = element('div', 'environment-heading');
    header.append(element('h3', '', kinds[kind]));
    const defaultScope = scope.value ? 'workspace' : 'runtime';
    const localDefault = preference?.scope === defaultScope;
    const canSet = !scope.value || kind !== 'chrome' && kind !== 'qpdf' && kind !== 'verapdf';
    if (canSet && localDefault) header.append(control(scope.value ? 'environmentInherit' : 'environmentAuto',
      () => { void save('default', kind, null) }, kind + '-auto'));
    header.append(control('environmentFindProgram', () => openPathPicker(app, {
      kind: 'file', title: app.tr('environmentFindProgram') + ' · ' + kinds[kind], accept: app.tr('environmentRegister'),
      ...optionalField('workspace', scope.value || undefined),
      confirm: ([path]) => save('register', kind, path, true),
      accepted: () => catalog.querySelector<HTMLElement>('[data-environment-control="' + kind + '-add"]')?.focus(),
    }), kind + '-add'));
    section.append(header);
    if (!programs.length) section.append(element('div', 'environment-program muted', app.tr('environmentMissing')));
    for (const program of programs) {
      const row = element('div', 'environment-program');
      row.dataset.programPath = program.path;
      const details = element('div', 'environment-details');
      const path = element('div', 'environment-path', program.path);
      path.title = program.path;
      const isDefault = preference?.path === program.path;
      const metadata = [program.problem ? app.tr('environmentInvalid') : program.version ?? app.tr('environmentNoVersion'),
        app.tr(sources[program.source]),
        program.isolated ? app.tr('environmentIsolated') : undefined,
        isDefault ? app.tr(localDefault ? 'environmentDefault' : 'environmentRuntime') : undefined,
        program.active ? app.tr('environmentProcessCount', { count: program.active }) : undefined,
      ].filter(Boolean);
      details.append(path, element('div', 'environment-path-meta muted', metadata.join(' · ')));
      const actions = element('div', 'environment-actions');
      if (canSet && !program.problem && (!isDefault || !localDefault)) {
        actions.append(control('environmentSetDefault', () => { void save('default', kind, program.path) }, kind + '-default-' + program.path));
      }
      if (program.registered) actions.append(control('environmentRemoveProgram',
        () => { void save('remove', kind, program.path) }, kind + '-remove-' + program.path, 'trash-2'));
      row.append(details, actions);
      section.append(row);
    }
    return section;
  }

  function save(action: 'register' | 'default' | 'remove', kind: ProgramKind, path: string | null | undefined, propagate = false): Promise<void> {
    return load(action, { kind, path, revision: report?.revision }, propagate);
  }
  async function load(action: Action, params: Record<string, unknown> = {}, propagate = false): Promise<void> {
    if (disposed) return;
    request?.abort();
    const token = request = new AbortController();
    const signal = token.signal;
    const mutation = action !== 'list' && action !== 'refresh';
    const showProgress = action !== 'list' || !report;
    if (showProgress) message.textContent = app.tr('environmentReading');
    message.classList.remove('danger');
    scope.disabled = mutation;
    detect.disabled = true;
    catalog.setAttribute('aria-busy', 'true');
    catalog.inert = true;
    let succeeded = false;
    try {
      const value = readEnvironment(await app.api('environment.' + action, { workspace: scope.value || undefined, ...params }, signal));
      if (signal.aborted) return;
      report = value;
      catalog.inert = false;
      render(value);
      if (showProgress) message.textContent = mutation ? app.tr('environmentSaved') : '';
      succeeded = true;
    } catch (error) {
      if (signal.aborted) return;
      message.textContent = error instanceof Error ? error.message : String(error);
      message.classList.add('danger');
      if (propagate) throw error;
    } finally {
      if (request === token) {
        request = undefined;
        scope.disabled = false;
        detect.disabled = false;
        catalog.inert = false;
        catalog.setAttribute('aria-busy', 'false');
      }
      if (succeeded) update();
    }
  }
  function update(): void {
    if (disposed) return;
    const workspaces = app.state?.workspaces ?? [];
    const stamp = JSON.stringify(workspaces.map(item => [item.id, item.name]));
    if (stamp !== scopeStamp) {
      scopeStamp = stamp;
      const selected = scope.value;
      scope.replaceChildren(new Option(app.tr('environmentRuntime'), ''), ...workspaces.map(item => new Option(item.name, item.id)));
      if (workspaces.some(item => item.id === selected)) scope.value = selected;
    }
    const boot = app.state?.cursor.boot;
    if (observedBoot !== boot || (report && (report.workspaceId ?? '') !== scope.value)) {
      observedBoot = boot;
      report = undefined;
      catalog.replaceChildren();
      void load('list');
      return;
    }
    const state = app.state?.environment;
    if (report && state && !request && (state.revision > report.revision || state.generation > report.generation)) void load('list');
  }
  update();
  if (!request) void load('list');
  return { key: '', update, dispose() { disposed = true; request?.abort() } };
}
