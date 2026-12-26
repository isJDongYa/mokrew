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
import { tableKeys, itemAt } from '@mokrew/contracts/field-values';
import { readProvider, readProviderCatalog } from '@mokrew/contracts/action-results';
import { flag, isObject, list, reader, shape, text } from '@mokrew/contracts/response-checks';
import { defaultAppearance, defaultTypography, fontSizeLimits } from '@mokrew/contracts/appearance';
import type { Appearance, FontSizeSetting, TypographyPreferences } from '@mokrew/contracts/appearance';
import { readContextWindowLimit } from '@mokrew/contracts/context-window';
import { contextWindowOptions } from './context-window.js';
import { errorText, providerModels } from '@mokrew/contracts/schema';
import type { Model } from '@mokrew/contracts/schema';
import type { CustomModelConfig, ProviderCatalog, ProviderPreset } from '@mokrew/contracts/model-providers';
import { browserSearchEngines } from '@mokrew/contracts/browser-search';
import { languages } from '@mokrew/workbench/workbench-ui';
import type { Label } from '@mokrew/workbench/workbench-ui';
import { eventElement, button, element, field, icon, input, textButton } from '@mokrew/workbench/ui/elements';
import { modelMediaEditor } from './model-media.js';
import { createLicensePanel } from './license-panel.js';
import { createGrowthManager } from './growth-manager.js';
import { createEnvironmentPanel } from './environment-panel.js';
import { createLayoutSettings } from './layout-settings.js';
import { createExternalBrowsersPanel } from './browser-connection.js';
import { createExternalTerminalSettings } from './external-terminal-settings.js';
import { createComputerPanel } from './computer-panel.js';
import { createMcpSettings } from './mcp-settings.js';
import { createRuntimePanel } from './runtime-panel.js';
import { templatesPanel } from './panels.js';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

const readModelId = reader(shape({modelId: text}), 'provider.check');
const readCatalog = reader(list(shape({name: text, description: text, parameters: isObject, readOnly: flag})), 'tool.catalog');

export type SettingsSection = 'general' | 'browser' | 'providers';
export type ManagementPage = 'home' | 'settings' | 'provider' | 'mcp' | 'library' | 'tools' | 'environment' | 'external-browsers'
  | 'external-terminals' | 'computer' | 'runtime' | 'layout' | 'growths' | 'about';
export type Preferences = Pick<Appearance, 'theme' | 'language'>;
type State = NonNullable<Workbench['state']>;
type Provider = State['providers'][number];
const sections = [
  { id: 'general', label: 'general' },
  { id: 'browser', label: 'browser' },
  { id: 'providers', label: 'modelProviders' },
] as const satisfies { id: SettingsSection; label: Label }[];

export function createManagement(app: Workbench, dismiss: () => void) {
  const root = element('section', 'management');
  root.setAttribute('role', 'dialog');
  root.setAttribute('aria-modal', 'true');
  root.tabIndex = -1;
  const shell = element('div', 'management-shell');
  const header = element('header', 'management-header');
  const back = button(app.tr('back'), () => {
    if (page === 'provider') show('settings', 'providers', 'provider-' + providerId);
    else show('home', undefined, 'module-' + page);
  }, 'arrow-left');
  const title = element('h2');
  title.tabIndex = -1;
  const close = button(app.tr('closeManagement'), dismiss, 'x');
  header.append(back, title, close);
  const body = element('div', 'management-body');
  shell.append(header, body);
  root.append(shell);
  const narrowSettings = matchMedia('(max-width: 470px)');
  const settingsOrientation = () => narrowSettings.matches ? 'horizontal' : 'vertical';
  const syncOrientation = () => shell.querySelector('.settings-tabs')?.setAttribute('aria-orientation', settingsOrientation());
  narrowSettings.addEventListener('change', syncOrientation);
  let page: ManagementPage = 'home';
  const sectionKey = app.storage(':management-section');
  const remembered = sessionStorage.getItem(sectionKey);
  let section: SettingsSection = sections.find(item => item.id === remembered)?.id ?? 'general';
  let providerId = '';
  let providerFilter = '';
  let providerCatalog: ProviderCatalog | undefined;
  let preference = app.preferences();
  let savedMessage = '';
  let update: (() => void) | undefined;
  let children: Panel[] = [];
  const updatePage = () => update?.();
  root.addEventListener('keydown', event => {
    if (event.target instanceof Element && event.target.closest('.provider-form')) return;
    if (event.key === 'Escape' && !event.defaultPrevented) { event.preventDefault(); dismiss(); return }
    if (event.key !== 'Tab') return;
    const range = Array.from(root.querySelectorAll<HTMLElement>('button, a[href], input, select, textarea, [tabindex="0"]'))
      .filter(node => node.tabIndex >= 0 && !node.matches(':disabled') && node.getClientRects().length);
    const first = range[0];
    const last = range.at(-1);
    if (event.shiftKey && (document.activeElement === first || document.activeElement === title)) {
      event.preventDefault(); last?.focus();
    } else if (!event.shiftKey && document.activeElement === last) { event.preventDefault(); first?.focus() }
  });

  function focus(id?: string): void {
    const target = id ? body.querySelector<HTMLElement>('[data-management-focus="' + CSS.escape(id) + '"]') : null;
    (target && !target.matches(':disabled') ? target : title).focus({ preventScroll: true });
  }
  function show(next: ManagementPage, selected?: SettingsSection, restore?: string): void {
    app.popups.closeAll();
    page = next;
    section = selected ?? section;
    if (next === 'settings') sessionStorage.setItem(sectionKey, section);
    for (const child of children) child.dispose?.();
    children = [];
    body.replaceChildren();
    body.scrollTop = 0;
    body.className = 'management-body management-' + next;
    update = undefined;
    const provider = app.state?.providers.find(item => item.id === providerId);
    const name = next === 'provider' ? provider?.name ?? app.tr('modelProviders') : app.tr(({
      home: 'management', settings: 'settings', mcp: 'mcpServer', library: 'templateLibrary', tools: 'toolCatalog', environment: 'environment',
      'external-browsers': 'externalBrowsers', 'external-terminals': 'externalTerminals', computer: 'computerUse', runtime: 'runtimeConnection',
      layout: 'dockLayouts', growths: 'growthManager', about: 'aboutMokrew',
    } as const)[next]);
    title.textContent = name;
    back.hidden = next === 'home';
    const backLabel = app.tr(next === 'provider' ? 'backToProviders' : 'backToManagement');
    back.dataset.hint = backLabel;
    back.setAttribute('aria-label', backLabel);
    close.dataset.hint = app.tr('closeManagement');
    close.setAttribute('aria-label', app.tr('closeManagement'));
    root.setAttribute('aria-label', name);
    switch (next) {
      case 'home': home(); break;
      case 'layout': createLayoutSettings(app, body); break;
      case 'runtime': children.push(createRuntimePanel(app, body)); break;
      case 'settings': settings(); break;
      case 'provider': providerDetail(); break;
      case 'mcp': {
        const panel = createMcpSettings(app, body, dismiss);
        children.push(panel);
        update = panel.update;
        break;
      }
      case 'library': library(); break;
      case 'tools': tools(); break;
      case 'about': children.push(createLicensePanel(app,body)); break;
      case 'growths': {
        const panel = createGrowthManager(app, body, dismiss);
        children.push(panel);
        update = panel.update;
        break;
      }
      case 'environment': {
        const panel = createEnvironmentPanel(app, body);
        children.push(panel);
        update = panel.update;
        break;
      }
      case 'external-browsers': {
        const panel = createExternalBrowsersPanel(app, body);
        children.push(panel);
        update = panel.update;
        break;
      }
      case 'external-terminals': {
        const panel = createExternalTerminalSettings(app, body);
        children.push(panel);
        update = panel.update;
        break;
      }
      case 'computer': children.push(createComputerPanel(app, body)); break;
    }
    updatePage();
    if (root.isConnected) focus(restore);
  }
  function home(): void {
    children.push(app.account.mount(body));
    const modules = [
      { id: 'layout', title: 'dockLayouts', detail: 'managementLayouts', glyph: 'panels-top-left' },
      { id: 'settings', title: 'settings', detail: 'managementSettings', glyph: 'cog' },
      { id: 'runtime', title: 'runtimeConnection', detail: 'managementRuntime', glyph: 'server' },
      { id: 'growths', title: 'growthManager', detail: 'managementGrowths', glyph: 'blocks' },
      { id: 'environment', title: 'environment', detail: 'managementEnvironment', glyph: 'square-terminal' },
      { id: 'external-browsers', title: 'externalBrowsers', detail: 'managementExternalBrowsers', glyph: 'external-link' },
      { id: 'external-terminals', title: 'externalTerminals', detail: 'managementExternalTerminals', glyph: 'square-terminal' },
      { id: 'computer', title: 'computerUse', detail: 'managementComputerUse', glyph: 'monitor' },
      { id: 'mcp', title: 'mcpServer', detail: 'managementMcp', glyph: 'cable' },
      { id: 'library', title: 'templateLibrary', detail: 'managementLibrary', glyph: 'book-open' },
      { id: 'tools', title: 'toolCatalog', detail: 'managementToolCatalog', glyph: 'wrench' },
      { id: 'about', title: 'aboutMokrew', detail: 'aboutLicensing', glyph: 'info' },
    ] as const;
    for (const module of modules) {
      if (module.id === 'growths' && !app.state?.available.actions.includes('growth.list')) continue;
      if (module.id === 'environment' && !app.state?.available.actions.includes('environment.list')) continue;
      if (module.id === 'external-browsers' && !app.state?.available.actions.includes('browser.external.connect')) continue;
      if (module.id === 'external-terminals' && !app.state?.available.actions.includes('terminal.external.status')) continue;
      if (module.id === 'computer' && !app.state?.available.actions.includes('computer.status')) continue;
      const row = button(app.tr(module.title), () => show(module.id), undefined, 'management-module');
      row.dataset.managementFocus = 'module-' + module.id;
      const emblem = element('span', 'management-module-icon');
      emblem.append(icon(module.glyph));
      const text = element('span', 'management-module-copy');
      text.append(element('strong', '', app.tr(module.title)), element('small', '', app.tr(module.detail)));
      row.replaceChildren(emblem, text, icon('chevron-right'));
      body.append(row);
    }
    if (app.state?.extensions.entries.some(entry => entry.views.some(view => view.surface !== 'message'))
      || app.state?.extensions.errors.length) {
      body.append(textButton(app.tr('extensions'), event => {
        const views = app.state?.extensions.entries.flatMap(growth => growth.views.filter(view => view.surface !== 'message').map(view => ({
          label: view.label, run: () => { dismiss(); app.open({ type: 'growth', name: view.label, resource: growth.id + '/' + view.id }) },
        }))) ?? [];
        const errors = (app.state?.extensions.errors ?? []).map(message => ({ label: message, disabled: true, run: () => {} }));
        app.popups.menu(eventElement(event), [...views, ...errors]);
      }, 'puzzle'));
    }
  }
  function settings(): void {
    for (const entry of app.state?.extensions.entries ?? []) for (const view of entry.views) {
      if (view.placement === 'settings') body.append(textButton(view.label, () => {
        dismiss(); app.open({ type: 'growth', resource: entry.id + '/' + view.id, name: view.label });
      }, 'puzzle'));
    }
    const nav = element('nav', 'settings-tabs');
    nav.setAttribute('aria-label', app.tr('settingsCategory'));
    nav.setAttribute('role', 'tablist');
    nav.setAttribute('aria-orientation', settingsOrientation());
    const pane = element('section', 'settings-content');
    pane.dataset.section = section;
    pane.id = 'management-settings-content';
    pane.setAttribute('role', 'tabpanel');
    for (const [index, row] of sections.entries()) {
      const control = button(app.tr(row.label), () => show('settings', row.id, row.id));
      control.dataset.managementFocus = row.id;
      control.id = 'management-settings-' + row.id;
      control.setAttribute('role', 'tab');
      control.setAttribute('aria-controls', pane.id);
      control.setAttribute('aria-selected', String(row.id === section));
      control.tabIndex = row.id === section ? 0 : -1;
      control.addEventListener('keydown', event => {
        const previous = narrowSettings.matches ? 'ArrowLeft' : 'ArrowUp';
        const next = narrowSettings.matches ? 'ArrowRight' : 'ArrowDown';
        const positions: Record<string, number> = { [previous]: index - 1, [next]: index + 1, Home: 0, End: sections.length - 1 };
        const position = positions[event.key];
        if (position === undefined) return;
        event.preventDefault();
        const selected = itemAt(sections, (position + sections.length) % sections.length).id;
        show('settings', selected, selected);
      });
      nav.append(control);
    }
    pane.setAttribute('aria-labelledby', 'management-settings-' + section);
    const layout = element('div', 'settings-layout');
    layout.append(nav, pane);
    body.append(layout);
    switch (section) {
      case 'general': general(pane); break;
      case 'browser': browserSettings(pane); break;
      case 'providers': providers(pane); break;
    }
  }
  function runtimeChoice(label: Label, key: 'browserSearchEngine' | 'contextWindowLimit', options: HTMLOptionElement[], current: () => string) {
    const select = element('select');
    select.setAttribute('aria-label', app.tr(label));
    select.append(...options);
    const row = element('label', 'setting-row');
    row.append(element('span', '', app.tr(label)), select);
    const syncChoice = () => { if (!select.disabled) select.value = current() };
    select.addEventListener('change', () => app.act(async () => {
      select.disabled = true;
      try {
        await app.api('settings.set', { values: { [key]: select.value } });
        await app.refresh();
      } finally {
        select.disabled = false;
        syncChoice();
      }
    }));
    return { row, syncChoice };
  }
  function browserSettings(pane: HTMLElement): void {
    const choice = runtimeChoice('browserSearchEngine', 'browserSearchEngine',
      Object.entries(browserSearchEngines).map(([id, engine]) => new Option(engine.name, id)), () => app.searchEngine);
    pane.append(choice.row, element('p', 'muted', app.tr('browserSearchEngineScope')));
    update = choice.syncChoice;
  }
  function general(pane: HTMLElement): void {
    pane.append(element('h3', 'management-section-title', app.tr('appearance')));
    const language = element('select');
    language.setAttribute('aria-label', app.tr('language'));
    language.append(...languages().map(item => new Option(item.name, item.code)));
    language.addEventListener('change', () => { preference.language = language.value; sync() });
    const locale = element('label', 'setting-row');
    locale.append(element('span', '', app.tr('language')), language);
    const appearance = element('div', 'setting-row');
    const theme = element('div', 'theme-options');
    theme.setAttribute('role', 'group');
    theme.setAttribute('aria-label', app.tr('theme'));
    const themes = (['dark', 'light', 'system'] as const).map(choice => ({
      choice, option: textButton(app.tr(choice), () => { preference.theme = choice; sync() },
        { dark: 'moon', light: 'sun', system: 'monitor' }[choice]),
    }));
    theme.append(...themes.map(item => item.option));
    appearance.append(element('span', '', app.tr('theme')), theme);
    pane.append(locale, appearance);
    const workspace = element('select');
    const original = app.state?.defaultWorkspaceId;
    if (app.localRuntime) {
      workspace.setAttribute('aria-label', app.tr('defaultWorkspace'));
      for (const item of app.state?.workspaces ?? []) {
        if (item.path || item.id === original) {
          const option = new Option(item.path ? item.name + ' · ' + item.path : item.name, item.id);
          option.disabled = !item.path;
          workspace.add(option);
        }
      }
      workspace.value = original ?? '';
      workspace.addEventListener('change', () => sync());
      const row = element('label', 'setting-row');
      row.append(element('span', '', app.tr('defaultWorkspace')), workspace);
      pane.append(element('h3', 'management-section-title', app.tr('workspace')), row);
    }
    const syncTypography = typographySettings(pane);
    const footer = element('footer', 'management-footer');
    const feedback = element('span', 'spacer', savedMessage);
    feedback.setAttribute('role', 'status');
    const reset = button(app.tr('restoreDefaults'), () => {
      preference = { language: defaultAppearance.language, theme: defaultAppearance.theme };
      workspace.value = original ?? '';
      sync();
    }, undefined, 'flat-button');
    const save = button(app.tr('save'), () => {
      save.disabled = true;
      app.act(async () => {
        try {
          if (app.localRuntime && workspace.value !== original) {
            const path = app.state?.workspaces.find(item => item.id === workspace.value)?.path;
            if (!path) throw new Error(app.tr('workspaceUnavailable'));
            await app.api('workspace.add', { path, makeDefault: true });
          }
          await app.savePreferences(app.preferences(), preference);
          await app.refresh();
          savedMessage = app.tr('preferencesSaved');
          show('settings', 'general', 'preferences-save');
        } finally { sync() }
      });
    }, undefined, 'primary-button');
    save.dataset.managementFocus = 'preferences-save';
    footer.append(feedback, reset, save);
    body.append(footer);
    function sync() {
      const current = app.preferences();
      for (const choice of themes) choice.option.setAttribute('aria-pressed', String(preference.theme === choice.choice));
      language.value = preference.language;
      save.disabled = preference.language === current.language && preference.theme === current.theme
        && (!app.localRuntime || workspace.value === original);
      if (!save.disabled) feedback.textContent = savedMessage = '';
    }
    update = syncTypography;
    sync();
  }
  function typographySettings(pane: HTMLElement): () => void {
    const change = (patch: Partial<TypographyPreferences>) => app.act(() => app.applyTypography(patch));
    const heading = element('div', 'settings-font-heading');
    const reset = button(app.tr('resetTypography'), () => change(defaultTypography), undefined, 'flat-button');
    heading.append(element('h3', 'management-section-title', app.tr('typography')), reset);
    pane.append(heading);
    const sizes = [
      ['uiSize', 'interfaceFontSize'], ['conversationSize', 'conversationFont'],
      ['editorSize', 'editorFontSize'], ['terminalSize', 'terminalFontSize'],
    ] as const satisfies readonly (readonly [FontSizeSetting, Label])[];
    const steppers = sizes.map(([key, label]) => {
      const caption = app.tr(label);
      const row = element('div', 'setting-row');
      const stepper = element('div', 'settings-stepper');
      stepper.dataset.fontSize = key;
      stepper.setAttribute('role', 'group');
      stepper.setAttribute('aria-label', caption);
      const [min, max] = fontSizeLimits[key];
      const less = button(app.tr('smallerText', { name: caption }), () => change({ [key]: Math.max(min, app.fonts[key] - 1) }), 'minus');
      const more = button(app.tr('largerText', { name: caption }), () => change({ [key]: Math.min(max, app.fonts[key] + 1) }), 'plus');
      const pixels = element('output');
      stepper.append(less, pixels, more);
      row.append(element('span', '', caption), stepper);
      pane.append(row);
      return { key, min, max, less, more, pixels };
    });
    const select = element('select');
    select.setAttribute('aria-label', app.tr('editorFontFamily'));
    select.append(new Option('Fira Code Retina', 'fira'), new Option(app.tr('sarasaFixed'), 'sarasa'));
    select.addEventListener('change', () => change({ editorFont: select.value === 'sarasa' ? 'sarasa' : 'fira' }));
    const family = element('label', 'setting-row');
    family.append(element('span', '', app.tr('editorFontFamily')), select);
    const ligatures = element('input');
    ligatures.type = 'checkbox';
    ligatures.addEventListener('change', () => change({ editorLigatures: ligatures.checked }));
    const ligatureRow = element('label', 'setting-row setting-checkbox');
    ligatureRow.append(element('span', '', app.tr('editorLigatures')), ligatures);
    const preview = element('figure', 'typography-preview');
    preview.append(element('figcaption', '', app.tr('fontPreview')),
      element('p', 'typography-preview-reading', '中英文混排 · English and Chinese'),
      element('pre', 'typography-preview-editor', 'items.map(n => n + 1)'),
      element('pre', 'typography-preview-terminal', '┌──────────┐\n│中文  OK  │\n└──────────┘'));
    pane.append(family, ligatureRow, preview);
    return () => {
      const fonts = app.fonts;
      for (const { key, min, max, less, more, pixels } of steppers) {
        pixels.value = fonts[key] + ' px';
        less.disabled = fonts[key] <= min;
        more.disabled = fonts[key] >= max;
      }
      select.value = fonts.editorFont;
      ligatures.checked = fonts.editorLigatures;
      preview.dataset.ligatures = String(fonts.editorLigatures);
      reset.disabled = tableKeys(defaultTypography)
        .every(key => fonts[key] === defaultTypography[key]);
    };
  }
  function providerFeedback(node: HTMLElement, text = '', failed = false): void {
    node.textContent = text;
    node.hidden = !text;
    node.classList.toggle('danger', failed);
    node.setAttribute('role', failed ? 'alert' : 'status');
  }
  async function testProvider(values: Record<string, unknown>, feedback: HTMLElement): Promise<void> {
    try {
      const reply = readModelId(await app.api('provider.check', values));
      providerFeedback(feedback, app.tr('connectionTested') + ' · ' + reply.modelId);
    } catch (error) { providerFeedback(feedback, errorText(error), true) }
  }
  function providerForm(anchor: HTMLElement, title: string, fields: HTMLElement[], values: () => Record<string, unknown>, accept: Label = 'save'): void {
    if (body.querySelector('.provider-form[open]')) return;
    app.popups.closeAll();
    const formId = crypto.randomUUID();
    const panel = element('dialog', 'provider-form');
    const heading = element('h3', 'provider-form-title', title);
    heading.id = 'provider-form-' + formId;
    panel.setAttribute('aria-labelledby', heading.id);
    panel.setAttribute('closedby', 'any');
    const form = element('form');
    const connected = element('fieldset', 'provider-form-fields');
    connected.append(...fields);
    const feedback = element('p', 'provider-feedback');
    providerFeedback(feedback);
    const test = button(app.tr('testConnection'), () => { void submit(true) }, undefined, 'flat-button');
    const go = element('button', 'primary-button', app.tr(accept));
    go.type = 'submit';
    const actions = element('div', 'provider-form-actions');
    actions.append(button(app.tr('cancel'), () => panel.close(), undefined, 'flat-button'), test, go);
    form.append(connected, feedback, actions);
    panel.append(heading, form);
    panel.addEventListener('close', () => {
      if (!panel.isConnected) return;
      panel.remove();
      if (anchor.isConnected) anchor.focus({ preventScroll: true });
      else focus();
    }, { once: true });
    form.addEventListener('input', () => providerFeedback(feedback));
    form.addEventListener('submit', event => {
      event.preventDefault();
      void submit(false);
    });
    const firstField = connected.querySelector<HTMLElement>('label:not([hidden]) > :is(input, select)');
    if (firstField) firstField.autofocus = true;
    body.append(panel);
    panel.showModal();
    async function submit(testing: boolean): Promise<void> {
      if (go.disabled || !form.reportValidity()) return;
      const fields = values();
      const draft = { ...fields, id: fields.id ?? formId };
      connected.disabled = go.disabled = test.disabled = true;
      providerFeedback(feedback);
      try {
        if (testing) await testProvider(draft, feedback);
        else {
          const result = readProvider(await app.api('provider.set', draft));
          await app.refresh();
          if (panel.open && panel.isConnected) {
            panel.close();
            providerId = result.id;
            show('provider');
          }
        }
      } catch (error) { providerFeedback(feedback, errorText(error), true) }
      finally { connected.disabled = go.disabled = test.disabled = false }
    }
  }
  function keyField() {
    const key = input(app.tr('keyOptional'), '', 'password');
    key.autocomplete = 'new-password';
    key.removeAttribute('aria-label');
    return key;
  }
  function providerModelEditor(initial: readonly Model[] = []) {
    const editor = element('div', 'provider-model-editor');
    const header = element('div', 'provider-model-editor-header');
    const list = element('div', 'provider-model-edit-list');
    const rows: { id: HTMLInputElement; levels: HTMLInputElement; remove: HTMLButtonElement }[] = [];
    const add = textButton(app.tr('addProviderModel'), () => {
      appendRow().focus();
      updateRemoveButtons();
    }, 'plus', 'flat-button');
    header.append(element('h4', '', app.tr('providerModels')), add);
    editor.append(header, element('p', 'provider-model-hint', app.tr('customThinkingHint')), list);
    function updateRemoveButtons(): void {
      for (const row of rows) row.remove.disabled = rows.length === 1;
    }
    function appendRow(model?: Model): HTMLInputElement {
      const row = element('div', 'provider-model-edit-row');
      const id = input('', model?.id);
      id.required = true;
      id.spellcheck = false;
      id.autocomplete = 'off';
      id.removeAttribute('aria-label');
      const levels = input('low, high', model?.thinking.levels?.join(', '));
      levels.name = 'levels';
      levels.removeAttribute('aria-label');
      levels.spellcheck = false;
      levels.autocomplete = 'off';
      const remove = button(app.tr('removeProviderModel'), () => {
        const index = rows.findIndex(entry => entry.id === id);
        rows.splice(index, 1);
        row.remove();
        updateRemoveButtons();
        (rows[index]?.id ?? add).focus();
      }, 'x', 'provider-model-remove');
      rows.push({ id, levels, remove });
      row.append(field(app.tr('modelId'), id), field(app.tr('thinkingLevel'), levels), remove);
      list.append(row);
      return id;
    }
    for (const model of initial) appendRow(model);
    if (!rows.length) appendRow();
    updateRemoveButtons();
    return { editor, values: (): CustomModelConfig[] => rows.map(row => ({ id: row.id.value, levels: row.levels.value.split(',') })) };
  }
  function editProvider(anchor: HTMLElement, catalog: ProviderCatalog, initial?: Provider): void {
    const name = input('', initial?.name);
    name.required = true;
    const url = input('', initial?.url, 'url');
    url.required = true;
    const protocol = element('select');
    protocol.required = true;
    protocol.add(new Option(app.tr('chooseProtocol'), ''));
    for (const option of catalog.protocols) protocol.add(new Option(option.name, option.id));
    protocol.value = initial?.protocol ?? '';
    const key = keyField();
    const models = initial ? undefined : providerModelEditor();
    const credentials = field(app.tr('apiKey'), key);
    const layout: HTMLElement[] = [field(app.tr('name'), name), field(app.tr('protocol'), protocol), field(app.tr('apiUrl'), url), credentials];
    if (models) layout.push(models.editor);
    function showKey() {
      credentials.hidden = Boolean(initial && url.value.trim() === initial.url && protocol.value === initial.protocol);
    }
    url.addEventListener('input', showKey);
    protocol.addEventListener('input', showKey);
    showKey();
    providerForm(anchor, app.tr(initial ? 'edit' : 'addCustomProvider'), layout, () => ({
      id: initial?.id, name: name.value, url: url.value, protocol: protocol.value,
      key: credentials.hidden ? undefined : key.value, customModels: models?.values(),
    }), initial ? 'save' : 'connectProvider');
  }
  function connectBuiltin(anchor: HTMLElement, preset: ProviderPreset): void {
    const url = input('', '', 'url');
    const key = keyField();
    const modelId = input('');
    const fields: HTMLLabelElement[] = [];
    if (!preset.url) {
      url.required = true;
      url.placeholder = preset.urlExample ?? '';
      fields.push(field(app.tr('apiUrl'), url));
    }
    fields.push(field(app.tr('apiKey'), key));
    if (!preset.models.length) {
      modelId.required = true;
      fields.push(field(app.tr('modelId'), modelId));
    }
    providerForm(anchor, preset.name + ' · ' + app.tr('connectProvider'), fields, () => ({
      presetId: preset.id, url: preset.url ? undefined : url.value, key: key.value,
      modelId: preset.models.length ? undefined : modelId.value,
    }), 'connectProvider');
  }
  async function loadProviderCatalog(): Promise<ProviderCatalog> {
    return providerCatalog ??= readProviderCatalog(await app.api('provider.catalog', {}));
  }
  function withProviderCatalog(anchor: HTMLElement, open: (anchor: HTMLElement, catalog: ProviderCatalog) => void): void {
    app.act(async () => {
      const catalog = await loadProviderCatalog();
      if (anchor.isConnected) open(anchor, catalog);
    });
  }
  function chooseProvider(item: Provider): HTMLButtonElement {
    const active = item.id === app.state?.activeProviderId;
    const select = button(app.tr(active ? 'activeProvider' : 'useProvider'), () => {
      if (!active) app.act(async () => { await app.api('provider.use', { id: item.id }); await app.refresh() });
    }, undefined, 'flat-button provider-use');
    select.dataset.managementFocus = 'use-provider-' + item.id;
    select.setAttribute('aria-pressed', String(active));
    return select;
  }
  function providers(pane: HTMLElement): void {
    const windowChoice = runtimeChoice('contextWindowLimit', 'contextWindowLimit',
      contextWindowOptions(app.tr('modelDefaultWindow')),
      () => readContextWindowLimit(app.state?.settings));
    const search = input(app.tr('filterProviders'), providerFilter, 'search');
    search.autocomplete = 'off';
    const controls = element('div', 'management-controls');
    controls.append(search,
      textButton(app.tr('addCustomProvider'), event => withProviderCatalog(eventElement(event), editProvider), 'plus', 'flat-button'));
    const connected = element('section', 'provider-list-group');
    const unconnected = element('section', 'provider-list-group');
    const configuredRows = element('div', 'management-list');
    const presetRows = element('div', 'management-list');
    connected.setAttribute('aria-label', app.tr('connectedProviders'));
    unconnected.setAttribute('aria-label', app.tr('unconnectedProviders'));
    connected.append(element('h3', 'management-section-title', app.tr('connectedProviders')), configuredRows);
    unconnected.append(element('h3', 'management-section-title', app.tr('unconnectedProviders')), presetRows);
    pane.append(windowChoice.row, controls, connected, unconnected);
    let stamp = '';
    function draw() {
      const items = app.state?.providers ?? [];
      const active = app.state?.activeProviderId;
      const next = JSON.stringify([items, active, providerFilter, providerCatalog]);
      if (next === stamp) return;
      stamp = next;
      const match = providerFilter.trim().toLowerCase();
      const filtered = items.filter(item => [item.id, item.name, item.protocol, item.url].some(value => value.toLowerCase().includes(match)));
      const focusId = document.activeElement instanceof HTMLElement && configuredRows.contains(document.activeElement)
        ? document.activeElement.dataset.managementFocus : undefined;
      configuredRows.replaceChildren(...filtered.map(item => {
        const row = element('div', 'provider-connection-row');
        const detail = button(item.name, () => { providerId = item.id; show('provider') }, undefined, 'management-list-link');
        detail.dataset.managementFocus = 'provider-' + item.id;
        const count = element('span', 'provider-model-count', app.tr('modelCount', { count: providerModels(item).length }));
        detail.replaceChildren(element('strong', '', item.name), count);
        row.append(detail, chooseProvider(item));
        return row;
      }));
      if (!filtered.length) configuredRows.append(element('p', 'setting-empty', app.tr(match ? 'noMatch' : 'noProviders')));

      const used = new Set(items.map(item => item.presetId));
      const urls = new Set(items.map(item => item.protocol + ' ' + item.url));
      const presets = (providerCatalog?.presets ?? []).filter(preset => !used.has(preset.id)
        && !(preset.url && urls.has(preset.protocol + ' ' + new URL(preset.url).href))
        && [preset.name, preset.id, preset.url ?? ''].some(value => value.toLowerCase().includes(match)));
      presetRows.replaceChildren(...presets.map(preset => {
        const row = button(preset.name + ' · ' + app.tr('connectProvider'), event => connectBuiltin(eventElement(event), preset),
          undefined, 'management-list-link provider-preset');
        row.dataset.presetId = preset.id;
        row.replaceChildren(element('strong', '', preset.name), element('span', 'setting-detail', app.tr('connectProvider')));
        return row;
      }));
      if (providerCatalog && !presets.length) presetRows.append(element('p', 'setting-empty', app.tr(match ? 'noMatch' : 'none')));
      if (focusId) focus(focusId);
    }
    search.addEventListener('input', () => { providerFilter = search.value; draw() });
    update = () => { windowChoice.syncChoice(); draw() };
    if (!providerCatalog) app.act(async () => { await loadProviderCatalog(); if (pane.isConnected) draw() });
  }
  function providerDetail(): void {
    const info = element('dl', 'provider-facts');
    const feedback = element('p', 'provider-feedback');
    providerFeedback(feedback);
    const header = element('div', 'provider-key-row');
    const credential = element('div', 'provider-key-field');
    const masked = element('span', 'provider-credential');
    credential.append(element('small', '', app.tr('apiKey')), masked);
    const test = button(app.tr('testConnection'), () => app.act(async () => {
      test.disabled = true;
      providerFeedback(feedback);
      try { await testProvider({ id: providerId }, feedback) } finally { test.disabled = false }
    }), undefined, 'flat-button');
    const edit = button(app.tr('edit'), event => withProviderCatalog(eventElement(event), (anchor, catalog) => {
      const initial = app.state?.providers.find(item => item.id === providerId);
      if (initial) editProvider(anchor, catalog, initial);
    }), 'pencil-line', 'flat-button');
    const replaceKey = button(app.tr('replaceKey'), event => {
      const id = providerId;
      const key = keyField();
      providerForm(eventElement(event), app.tr('replaceKey'), [field(app.tr('apiKey'), key)], () => ({ id, key: key.value }));
    }, undefined, 'flat-button');
    const selection = element('div', 'provider-selection');
    header.append(credential, edit, replaceKey, test, selection);
    const models = element('div', 'management-list provider-models');
    const controls = element('div', 'management-controls');
    const manual = textButton(app.tr('manualModel'), event => app.form(eventElement(event), [{ id: 'modelId', label: app.tr('modelId') }],
      async values => { await app.api('model.add', { provider: providerId, modelId: values.modelId }); await app.refresh() }),
    'plus', 'flat-button');
    const editModels = textButton(app.tr('editProviderModels'), event => {
      const current = app.state?.providers.find(item => item.id === providerId);
      if (!current) return;
      const editor = providerModelEditor(providerModels(current));
      providerForm(eventElement(event), app.tr('editProviderModels'), [editor.editor],
        () => ({ id: current.id, customModels: editor.values() }));
    }, 'pencil-line', 'flat-button');
    controls.append(element('h3', 'management-section-title spacer', app.tr('providerModels')), manual, editModels);
    body.append(header, feedback, info, controls, models);
    let stamp = '';
    update = () => {
      const value = app.state?.providers.find(item => item.id === providerId);
      const selected = app.state?.defaultModel;
      const active = app.state?.activeProviderId === providerId;
      const next = JSON.stringify([value, selected, active, app.state?.mediaModels]);
      if (!value || next === stamp) return;
      stamp = next;
      title.textContent = value.name;
      manual.hidden = !value.presetId;
      editModels.hidden = Boolean(value.presetId);
      masked.textContent = value.hasKey ? '••••••••' : app.tr('unauthenticated');
      masked.title = value.hasKey ? app.tr('configured') : '';
      selection.replaceChildren(chooseProvider(value));
      info.replaceChildren();
      for (const [label, text] of [[app.tr('protocol'), value.protocol], [app.tr('apiUrl'), value.url]] as const) {
        const row = element('div', 'setting-row');
        row.append(element('dt', '', label), element('dd', '', text));
        info.append(row);
      }
      const items = providerModels(value);
      models.replaceChildren(...items.map(model => {
        const row = element('div', 'setting-row setting-entry');
        const label = element('span', '', model.label);
        if (model.label !== model.id) label.append(element('small', 'provider-model-id', model.id));
        if (value.modelSource === 'custom') {
          label.append(element('small', 'provider-model-id', model.thinking.levels?.join(' · ') || 'default'));
        }
        const action = !active ? undefined : selected?.providerId === value.id && selected.modelId === model.id
          ? element('span', 'setting-detail', app.tr('globalDefaultModel'))
          : button(app.tr('setDefaultModel'), () => app.act(async () => {
            await app.api('model.use', { provider: value.id, modelId: model.id, currentProvider: true });
            await app.refresh();
          }), undefined, 'flat-button');
        const routes = app.state?.mediaModels;
        const dedicated = (['image', 'audio'] as const).filter(k => routes?.[k]?.providerId === value.id && routes[k]?.modelId === model.id);
        if (dedicated.length) label.append(element('small', 'provider-model-id', dedicated.map(k =>
          app.tr(k === 'image' ? 'imageGenerate' : 'audioGenerate')).join(' · ')));
        const edit = button(app.language === 'en-US' ? 'Media' : '多模态', event => {
          modelMediaEditor(app, body, eventElement(event), value.id, value.protocol, model);
        }, undefined, 'flat-button');
        row.append(label, edit);
        if (action) row.append(action);
        return row;
      }));
      if (!items.length) models.append(element('p', 'setting-empty', app.tr('none')));
    };
  }
  function library(): void {
    const templates = element('section');
    body.append(templates);
    children = [templatesPanel(app, templates, dismiss)];
    update = () => { for (const child of children) child.update?.() };
  }
  function tools(): void {
    const controller = new AbortController();
    const list = element('div', 'setting-list');
    body.append(list);
    children.push({ key: 'tools', dispose: () => controller.abort() });
    const session = app.toolOwner.sessionId;
    void app.api('tool.catalog', { session }, controller.signal).then(readCatalog).then(entries => {
      if (controller.signal.aborted) return;
      list.replaceChildren(...entries.map(entry => {
        const details = element('details', 'tool-raw');
        details.append(element('summary', '', entry.name), element('p', '', entry.description),
          element('pre', 'tool-parameters', JSON.stringify(entry.parameters, null, 2)));
        return details;
      }));
      if (!entries.length) list.textContent = app.tr('none');
    }).catch((error: unknown) => { if (!controller.signal.aborted) list.textContent = errorText(error) });
  }
  return { root, show, update: updatePage, dispose: () => {
    narrowSettings.removeEventListener('change', syncOrientation);
    for (const child of children) child.dispose?.();
    root.remove();
  } };
}
