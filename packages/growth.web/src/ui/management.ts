import { errorText, providerModels } from '@mokrew/contracts/schema';
import type { ProviderCatalog } from '@mokrew/contracts/model-providers';
import { browserSearchEngines } from '@mokrew/contracts/browser-search';
import { languages } from '@mokrew/workbench/workbench-ui';
import type { Label } from '@mokrew/workbench/workbench-ui';
import { button, element, field, icon, input, textButton } from './dom.js';
import type { Anchor } from './dom.js';
import { createEnvironmentPanel } from './environment-panel.js';
import { createExternalBrowsersPanel } from './browser-connection.js';
import { createComputerPanel } from './computer-panel.js';
import { invoke, output, templatesPanel } from './panels.js';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

export type SettingsSection = 'general' | 'browser' | 'providers';
export type ManagementPage = 'home' | 'settings' | 'provider' | 'mcp' | 'library' | 'environment' | 'external-browsers' | 'computer';
export interface Preferences { theme: 'dark' | 'light'; language: string; conversationSize: number }
export const defaultPreferences: Preferences = { theme: 'dark', language: 'zh-CN', conversationSize: 13 };
type State = NonNullable<Workbench['state']>;
type Provider = State['providers'][number];
type Server = State['mcpServers'][number];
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
  let preference = app.preferences();
  let savedMessage = '';
  let update: (() => void) | undefined;
  let children: Panel[] = [];
  const mcpResults = new Map<string, { key: string; content: string; failed?: boolean }>();
  const updatePage = () => update?.();
  root.addEventListener('keydown', event => {
    if (event.key === 'Escape' && !event.defaultPrevented) { event.preventDefault(); dismiss(); return }
    if (event.key !== 'Tab') return;
    const range = Array.from(root.querySelectorAll<HTMLElement>('button, input, select, [tabindex="0"]'))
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
    const name = next === 'provider' ? provider?.name ?? app.tr('modelProviders') : app.tr({
      home: 'management', settings: 'settings', mcp: 'mcpServer', library: 'templateLibrary', environment: 'environment',
      'external-browsers': 'externalBrowsers', computer: 'computerUse',
    }[next] as Label);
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
      case 'settings': settings(); break;
      case 'provider': providerDetail(); break;
      case 'mcp': services(); break;
      case 'library': library(); break;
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
      case 'computer': children.push(createComputerPanel(app, body)); break;
    }
    updatePage();
    if (root.isConnected) focus(restore);
  }
  function home(): void {
    const modules = [
      { id: 'settings', title: 'settings', detail: 'managementSettings', glyph: 'cog' },
      { id: 'environment', title: 'environment', detail: 'managementEnvironment', glyph: 'square-terminal' },
      { id: 'external-browsers', title: 'externalBrowsers', detail: 'managementExternalBrowsers', glyph: 'external-link' },
      { id: 'computer', title: 'computerUse', detail: 'managementComputerUse', glyph: 'monitor' },
      { id: 'mcp', title: 'mcpServer', detail: 'managementMcp', glyph: 'cable' },
      { id: 'library', title: 'templateLibrary', detail: 'managementLibrary', glyph: 'book-open' },
    ] as const;
    for (const module of modules) {
      if (module.id === 'environment' && !app.state?.available.actions.includes('environment.list')) continue;
      if (module.id === 'external-browsers' && !app.state?.available.actions.includes('browser.external.connect')) continue;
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
    if (app.state?.extensions.entries.length || app.state?.extensions.errors.length) {
      body.append(textButton(app.tr('extensions'), event => {
        const views = app.state?.extensions.entries.flatMap(growth => growth.views.map(view => ({
          label: view.label, run: () => { dismiss(); app.open({ type: 'growth', name: view.label, resource: growth.id + '/' + view.id }) },
        }))) ?? [];
        const errors = (app.state?.extensions.errors ?? []).map(message => ({ label: message, disabled: true, run: () => {} }));
        app.popups.menu(event.currentTarget as HTMLElement, [...views, ...errors]);
      }, 'puzzle'));
    }
  }
  function settings(): void {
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
        const position = ({ [previous]: index - 1, [next]: index + 1, Home: 0, End: sections.length - 1 } as Record<string, number>)[event.key];
        if (position === undefined) return;
        event.preventDefault();
        const selected = sections[(position + sections.length) % sections.length]!.id;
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
  function browserSettings(pane: HTMLElement): void {
    const select = element('select');
    select.append(...Object.entries(browserSearchEngines).map(([id, engine]) => new Option(engine.name, id)));
    const label = element('label', 'setting-row');
    label.append(element('span', '', app.tr('browserSearchEngine')), select);
    pane.append(label);
    update = () => { if (!select.disabled) select.value = app.searchEngine };
    select.addEventListener('change', () => app.act(async () => {
      select.disabled = true;
      try {
        await app.api('settings.set', { values: { browserSearchEngine: select.value } });
        await app.refresh();
      } finally {
        select.disabled = false;
        select.value = app.searchEngine;
      }
    }));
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
    const themes = (['dark', 'light'] as const).map(choice => ({
      choice, option: textButton(app.tr(choice), () => { preference.theme = choice; sync() }, choice === 'dark' ? 'moon' : 'sun'),
    }));
    theme.append(...themes.map(item => item.option));
    appearance.append(element('span', '', app.tr('theme')), theme);
    const sizing = element('div', 'setting-row');
    const size = element('div', 'settings-stepper');
    size.setAttribute('role', 'group');
    size.setAttribute('aria-label', app.tr('conversationFont'));
    const less = button(app.tr('smallerText'), () => { preference.conversationSize -= 1; sync() }, 'minus');
    const more = button(app.tr('largerText'), () => { preference.conversationSize += 1; sync() }, 'plus');
    const pixels = element('output');
    size.append(less, pixels, more);
    sizing.append(element('span', '', app.tr('conversationFont')), size);
    pane.append(locale, appearance, sizing);
    const footer = element('footer', 'management-footer');
    const feedback = element('span', 'spacer', savedMessage);
    feedback.setAttribute('role', 'status');
    const reset = button(app.tr('restoreDefaults'), () => { preference = { ...defaultPreferences }; sync() }, undefined, 'flat-button');
    const save = button(app.tr('save'), () => {
      app.applyPreferences(preference);
      savedMessage = app.tr('preferencesSaved');
      show('settings', 'general', 'preferences-save');
    }, undefined, 'primary-button');
    save.dataset.managementFocus = 'preferences-save';
    footer.append(feedback, reset, save);
    body.append(footer);
    function sync() {
      const current = app.preferences();
      for (const choice of themes) choice.option.setAttribute('aria-pressed', String(preference.theme === choice.choice));
      language.value = preference.language;
      pixels.value = String(preference.conversationSize);
      less.disabled = preference.conversationSize <= 12;
      more.disabled = preference.conversationSize >= 20;
      save.disabled = preference.language === current.language && preference.theme === current.theme
        && preference.conversationSize === current.conversationSize;
      if (!save.disabled) feedback.textContent = savedMessage = '';
    }
    sync();
  }
  function providerFeedback(node: HTMLElement, text = '', failed = false): void {
    node.textContent = text;
    node.hidden = !text;
    node.classList.toggle('danger', failed);
    node.setAttribute('role', failed ? 'alert' : 'status');
  }
  async function testProvider(values: Record<string, unknown>, feedback: HTMLElement): Promise<void> {
    try {
      const reply = await app.api<{ modelId: string }>('provider.check', values);
      providerFeedback(feedback, app.tr('connectionTested') + ' · ' + reply.modelId);
    } catch (error) { providerFeedback(feedback, errorText(error), true) }
  }
  function providerForm(anchor: Anchor, title: string, fields: HTMLElement[], values: () => Record<string, unknown>): void {
    const formId = crypto.randomUUID();
    const form = element('form');
    const connected = element('fieldset', 'provider-form-fields');
    connected.append(...fields);
    const feedback = element('p', 'provider-feedback');
    providerFeedback(feedback);
    const test = button(app.tr('testConnection'), () => { void submit(true) }, undefined, 'flat-button');
    const go = element('button', 'primary-button', app.tr('save'));
    go.type = 'submit';
    const actions = element('div', 'provider-form-actions');
    actions.append(button(app.tr('cancel'), () => app.popups.close(true), undefined, 'flat-button'), test, go);
    form.append(connected, feedback, actions);
    const panel = element('div', 'menu form-popover provider-form');
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', title);
    panel.append(form);
    app.popups.open(anchor, panel);
    connected.querySelector<HTMLElement>('label:not([hidden]) > :is(input, select)')?.focus({ preventScroll: true });
    form.addEventListener('input', () => providerFeedback(feedback));
    form.addEventListener('submit', event => {
      event.preventDefault();
      void submit(false);
    });
    async function submit(testing: boolean): Promise<void> {
      if (go.disabled || !form.reportValidity()) return;
      const fields = values();
      const draft = { ...fields, id: fields.id ?? formId };
      connected.disabled = go.disabled = test.disabled = true;
      providerFeedback(feedback);
      try {
        if (testing) await testProvider(draft, feedback);
        else {
          const result = await app.api<Provider>('provider.set', { ...draft, refreshModels: false });
          await app.refresh();
          if (panel.isConnected) { providerId = result.id; show('provider') }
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
  function editProvider(anchor: Anchor, catalog: ProviderCatalog, initial?: Provider): void {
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
    const modelId = input('');
    modelId.required = true;
    const credentials = field(app.tr('apiKey'), key);
    const layout = [field(app.tr('name'), name), field(app.tr('protocol'), protocol), field(app.tr('apiUrl'), url), credentials];
    if (!initial) layout.push(field(app.tr('modelId'), modelId));
    function showKey() {
      credentials.hidden = Boolean(initial && url.value.trim() === initial.url && protocol.value === initial.protocol);
    }
    url.addEventListener('input', showKey);
    protocol.addEventListener('input', showKey);
    showKey();
    providerForm(anchor, app.tr(initial ? 'edit' : 'addCustomProvider'), layout, () => ({
      id: initial?.id, name: name.value, url: url.value, protocol: protocol.value,
      key: credentials.hidden ? undefined : key.value, modelId: initial ? undefined : modelId.value,
    }));
  }
  function addBuiltinProvider(anchor: Anchor, catalog: ProviderCatalog): void {
    const provider = element('select');
    provider.required = true;
    provider.add(new Option(app.tr('chooseProvider'), ''));
    for (const [group, label] of [['domestic', 'domesticProviders'], ['international', 'internationalProviders'], ['local', 'localProviders']] as const) {
      const choices = element('optgroup');
      choices.label = app.tr(label);
      for (const item of catalog.presets.filter(item => item.group === group)) choices.append(new Option(item.name, item.id));
      if (choices.children.length) provider.append(choices);
    }
    const url = input('', '', 'url');
    const key = keyField();
    const modelId = input('');
    const address = field(app.tr('apiUrl'), url);
    const credentials = field(app.tr('apiKey'), key);
    const model = field(app.tr('modelId'), modelId);
    function sync() {
      const preset = catalog.presets.find(item => item.id === provider.value);
      url.disabled = address.hidden = !preset || Boolean(preset.url);
      url.required = !url.disabled;
      url.placeholder = preset?.urlExample ?? '';
      url.value = key.value = modelId.value = '';
      credentials.hidden = !preset;
      modelId.disabled = model.hidden = !preset || Boolean(preset.modelIds.length);
      modelId.required = !modelId.disabled;
    }
    provider.addEventListener('input', sync);
    sync();
    providerForm(anchor, app.tr('addBuiltinProvider'), [field(app.tr('chooseProvider'), provider), address, credentials, model], () => ({
      presetId: provider.value, url: url.disabled ? undefined : url.value, key: key.value,
      modelId: modelId.disabled ? undefined : modelId.value,
    }));
  }
  function withProviderCatalog(anchor: HTMLElement, open: (anchor: Anchor, catalog: ProviderCatalog) => void): void {
    app.act(async () => {
      const catalog = await app.api<ProviderCatalog>('provider.catalog', {});
      if (anchor.isConnected) open(anchor, catalog);
    });
  }
  function providers(pane: HTMLElement): void {
    const search = input(app.tr('filterProviders'), providerFilter, 'search');
    search.autocomplete = 'off';
    const controls = element('div', 'management-controls');
    controls.append(search,
      textButton(app.tr('addBuiltinProvider'), event => withProviderCatalog(event.currentTarget as HTMLElement, addBuiltinProvider), 'plus', 'flat-button'),
      textButton(app.tr('addCustomProvider'), event => withProviderCatalog(event.currentTarget as HTMLElement, editProvider), 'plus', 'flat-button'));
    const rows = element('div', 'management-list');
    pane.append(controls, rows);
    let stamp = '';
    function draw() {
      const items = app.state?.providers ?? [];
      const next = JSON.stringify([items, providerFilter]);
      if (next === stamp) return;
      stamp = next;
      const match = providerFilter.trim().toLowerCase();
      const filtered = items.filter(item => [item.id, item.name, item.protocol, item.url].some(value => value.toLowerCase().includes(match)));
      rows.replaceChildren(...filtered.map(item => {
        const row = button(item.name, () => { providerId = item.id; show('provider') }, undefined, 'management-list-link');
        row.dataset.managementFocus = 'provider-' + item.id;
        if (item.id === providerId) row.setAttribute('aria-current', 'true');
        const count = element('span', 'provider-model-count', app.tr('modelCount', { count: providerModels(item).length }));
        row.replaceChildren(element('strong', '', item.name), count);
        return row;
      }));
      if (!filtered.length) rows.append(element('p', 'setting-empty', app.tr(items.length ? 'noMatch' : 'noProviders')));
    }
    search.addEventListener('input', () => { providerFilter = search.value; draw() });
    update = draw;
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
    const edit = button(app.tr('edit'), event => withProviderCatalog(event.currentTarget as HTMLElement, (anchor, catalog) => {
      const initial = app.state?.providers.find(item => item.id === providerId);
      if (initial) editProvider(anchor, catalog, initial);
    }), 'pencil-line', 'flat-button');
    const replaceKey = button(app.tr('replaceKey'), event => {
      const id = providerId;
      const key = keyField();
      providerForm(event.currentTarget as HTMLElement, app.tr('replaceKey'), [field(app.tr('apiKey'), key)], () => ({ id, key: key.value }));
    }, undefined, 'flat-button');
    header.append(credential, edit, replaceKey, test);
    const models = element('div', 'management-list provider-models');
    const controls = element('div', 'management-controls');
    controls.append(element('h3', 'management-section-title spacer', app.tr('providerModels')),
      textButton(app.tr('manualModel'), event => app.form(event.currentTarget as HTMLElement, [{ id: 'modelId', label: app.tr('modelId') }],
        async values => { await app.api('model.add', { provider: providerId, modelId: values.modelId }); await app.refresh() }),
      'plus', 'flat-button'));
    body.append(header, feedback, info, controls, models);
    let stamp = '';
    update = () => {
      const value = app.state?.providers.find(item => item.id === providerId);
      const selected = app.state?.defaultModel;
      const next = JSON.stringify([value, selected]);
      if (!value || next === stamp) return;
      stamp = next;
      title.textContent = value.name;
      masked.textContent = value.hasKey ? '••••••••' : app.tr('unauthenticated');
      masked.title = value.hasKey ? app.tr('configured') : '';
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
        const action = selected?.providerId === value.id && selected.modelId === model.id
          ? element('span', 'setting-detail', app.tr('globalDefaultModel'))
          : button(app.tr('setDefaultModel'), () => app.act(async () => {
            await app.api('model.use', { provider: value.id, modelId: model.id });
            await app.refresh();
          }), undefined, 'flat-button');
        row.append(label, action);
        return row;
      }));
      if (!items.length) models.append(element('p', 'setting-empty', app.tr('none')));
    };
  }
  function services(): void {
    const rows = element('div', 'management-list');
    function edit(anchor: Anchor, entry?: Server) {
      app.form(anchor, [
        { id: 'id', label: 'ID', value: entry?.id }, { id: 'url', label: app.tr('url'), value: entry?.url, type: 'url' },
        { id: 'token', label: app.tr('token'), type: 'password' },
        { id: 'version', label: app.tr('protocolVersion'), value: entry?.version ?? '2026-07-28' },
      ], async values => {
        await app.api('mcp.configure', { ...values, id: entry?.id ?? values.id, token: values.token || undefined, version: values.version || undefined });
        if (entry) mcpResults.delete(entry.id);
        await app.refresh();
        if (page === 'mcp') draw();
      });
    }
    body.append(textButton(app.tr('addMcpServer'), event => edit(event.currentTarget as HTMLElement), 'plus', 'flat-button'), rows);
    function draw(): void {
      const items = app.state?.mcpServers ?? [];
      rows.replaceChildren(...items.map(entry => {
        const key = JSON.stringify(entry);
        const row = element('div', 'setting-row setting-entry');
        const text = element('div', 'setting-text');
        text.append(element('span', '', entry.id), element('span', 'setting-detail', entry.url));
        const status = element('span', 'setting-detail');
        status.setAttribute('role', 'status');
        const showState = () => {
          const result = mcpResults.get(entry.id);
          status.textContent = result?.key === key ? result.content : '';
          status.classList.toggle('danger', Boolean(result?.failed));
        };
        showState();
        text.append(status);
        const test = button(app.tr('testMcp'), () => app.act(async () => {
          test.disabled = true;
          try {
            const value = output<{ tools?: unknown[]; nextCursor?: string }>(await invoke(app, 'mcp_tool_list', { server: entry.id }));
            const content = value.nextCursor ? app.tr('connectionTested') : app.tr('mcpTools', { count: value.tools?.length ?? 0 });
            mcpResults.set(entry.id, { key, content });
          } catch (error) {
            mcpResults.set(entry.id, { key, content: error instanceof Error ? error.message : String(error), failed: true });
          } finally { showState(); test.disabled = false }
        }), 'activity');
        const actions = element('div', 'setting-actions');
        actions.append(test, button(app.tr('edit'), event => edit(event.currentTarget as HTMLElement, entry), 'pencil-line'),
          button(app.tr('delete'), event => {
            app.popups.menu(event.currentTarget as HTMLElement, [
              { label: app.tr('delete') + ' ' + entry.id, danger: true, run: () => app.act(async () => {
                await app.api('mcp.configure', { id: entry.id, remove: true }); mcpResults.delete(entry.id); await app.refresh();
              }) },
              { label: app.tr('cancel'), run: () => {} },
            ]);
          }, 'trash-2'));
        row.append(text, actions);
        return row;
      }));
      if (!items.length) rows.append(element('p', 'setting-empty', app.tr('none')));
    }
    let stamp = '';
    update = () => {
      const next = JSON.stringify(app.state?.mcpServers ?? []);
      if (stamp !== next) { stamp = next; draw() }
    };
  }
  function library(): void {
    const templates = element('section');
    body.append(templates);
    children = [templatesPanel(app, templates)];
    update = () => { for (const child of children) child.update?.() };
  }
  return { root, show, update: updatePage, dispose: () => {
    narrowSettings.removeEventListener('change', syncOrientation);
    for (const child of children) child.dispose?.();
    root.remove();
  } };
}
