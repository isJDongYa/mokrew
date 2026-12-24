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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { readProvider, readProviderCatalog } from '@mokrew/contracts/action-results';
import { contextWindowLimit, readContextWindowLimit } from '@mokrew/contracts/context-window';
import type { ProviderCatalog } from '@mokrew/contracts/model-providers';
import { errorText, providerModels } from '@mokrew/contracts/schema';
import { languages } from '@mokrew/workbench/workbench-ui';
import type { Snapshot } from '@mokrew/workbench/workbench-ui';
import { button, element, field, icon, input, textButton, updateIconButton } from '@mokrew/workbench/ui/elements';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { contextWindowOptions } from './context-window.js';
import type { Preferences } from './management.js';
import type { Workbench } from './web.js';

const steps = [
  { id: 'language', icon: 'languages', title: 'setupLanguage', hint: 'setupLanguageHint' },
  { id: 'account', icon: 'user-round', title: 'account', hint: 'setupAccountHint' },
  { id: 'theme', icon: 'palette', title: 'setupTheme', hint: 'setupThemeHint' },
  { id: 'model', icon: 'brain-circuit', title: 'setupModel', hint: 'setupModelHint' },
  { id: 'workspace', icon: 'folder-open', title: 'setupWorkspace', hint: 'setupWorkspaceHint' },
] as const;

// Only keep public provider data between pages. Switching providers, going back
// or skipping discards the password field along with the rest of the form.
function modelSetup(app: Workbench, state: Snapshot) {
  const providers = [...state.providers];
  let active = state.activeProviderId;
  let selected = state.defaultModel?.modelId;
  let savedLimit = readContextWindowLimit(state.settings);
  let catalog: ProviderCatalog | undefined;
  return async (host: HTMLElement) => {
    catalog ??= readProviderCatalog(await app.api('provider.catalog'));
    const presets = catalog.presets.filter(preset => !providers.some(item => item.presetId === preset.id));
    const provider = element('select');
    provider.name = 'provider';
    provider.add(new Option(app.tr('chooseProvider'), ''));
    for (const item of providers) provider.add(new Option(item.name + ' · ' + app.tr('configured'), 'saved:' + item.id));
    for (const item of presets) provider.add(new Option(item.name, 'preset:' + item.id));
    if (active) provider.value = 'saved:' + active;
    const limit = element('select');
    limit.name = 'contextWindowLimit';
    limit.append(...contextWindowOptions(app.tr('modelDefaultWindow')));
    limit.value = savedLimit;
    const controls = element('div', 'setup-fields setup-model-settings');
    controls.append(field(app.tr('setupProvider'), provider), field(app.tr('contextWindowLimit'), limit));
    const fields = element('div', 'setup-fields');
    host.append(controls, fields);
    let save: (() => Promise<void>) | undefined;
    function update() {
      fields.replaceChildren();
      save = undefined;
      const existing = providers.find(item => 'saved:' + item.id === provider.value);
      const preset = presets.find(item => 'preset:' + item.id === provider.value);
      const models = existing ? providerModels(existing) : preset?.models;
      if (!models) return;
      const url = input(preset?.urlExample ?? '', '', 'url');
      url.removeAttribute('aria-label');
      if (preset && !preset.url) {
        url.required = true;
        fields.append(field(app.tr('apiUrl'), url));
      }
      const model = models.length ? element('select') : input('');
      model.name = 'model';
      model.required = true;
      model.removeAttribute('aria-label');
      if (model instanceof HTMLSelectElement) {
        for (const item of models) model.add(new Option(item.label || item.id, item.id));
        if (existing && existing.id === active && selected !== undefined && models.some(item => item.id === selected)) model.value = selected;
      }
      fields.append(field(app.tr(models.length ? 'model' : 'modelId'), model));
      const key = input(app.tr('keyOptional'), '', 'password');
      key.autocomplete = 'new-password';
      key.removeAttribute('aria-label');
      if (preset) fields.append(field(app.tr('apiKey'), key));
      let saved = existing;
      const id = crypto.randomUUID();
      save = async () => {
        const modelId = model.value.trim();
        if (!saved && preset) {
          saved = readProvider(await app.api('provider.set', { id, presetId: preset.id,
            url: preset.url ? undefined : url.value.trim(), modelId, key: key.value }));
          key.value = '';
          providers.push(saved);
        }
        if (!saved || saved.id === active && modelId === selected) return;
        await app.api('model.use', { provider: saved.id, modelId });
        active = saved.id;
        selected = modelId;
      };
    }
    provider.addEventListener('change', update);
    update();
    return async () => {
      await save?.();
      const chosen = contextWindowLimit(limit.value);
      if (chosen === savedLimit) return;
      await app.api('settings.set', { values: { contextWindowLimit: chosen } });
      savedLimit = chosen;
    };
  };
}

import type { OnboardingWindow } from '@mokrew/contracts/desktop-bridge';
export type { OnboardingWindow } from '@mokrew/contracts/desktop-bridge';

export async function showOnboarding(app: Workbench, state: Snapshot, preview: (preferences: Preferences) => void,
  guide: OnboardingWindow): Promise<void> {
  const initial = app.preferences();
  const draft = { ...initial };
  const home = state.workspaces.find(item => item.id === state.defaultWorkspaceId);
  let folder = home?.path;
  const setupModel = modelSetup(app, state);
  const root = element('main', 'onboarding');
  const close = button('', () => window.close(), 'x', 'setup-close');
  const side = element('aside', 'setup-side');
  const logo = element('img', 'setup-logo');
  logo.src = '/mokrew-wordmark.svg';
  logo.alt = 'Mokrew';
  const list = element('ol', 'setup-steps');
  side.append(logo, list);
  const form = element('form', 'setup-page');
  const scroll = element('div', 'setup-scroll');
  const progress = element('p', 'setup-progress');
  const title = element('h1');
  title.id = 'setup-title';
  title.tabIndex = -1;
  root.setAttribute('aria-labelledby', title.id);
  const hint = element('p', 'setup-hint');
  const controls = element('div', 'setup-controls');
  const error = element('p', 'setup-error');
  error.setAttribute('role', 'alert');
  scroll.append(progress, title, hint, controls, error);
  const footer = element('footer', 'setup-actions');
  const back = textButton('', () => move('back'), 'arrow-left', 'setup-back');
  const skip = button('', () => move('skip'), undefined, 'setup-skip');
  const next = element('button', 'setup-next primary-button');
  next.type = 'submit';
  footer.append(back, skip, next);
  form.append(scroll, footer);
  root.append(side, form, close);
  const done = Promise.withResolvers<void>();
  let index = 0;
  let dispose: (() => void) | undefined;
  let saveModel: (() => Promise<void>) | undefined;

  function labels() {
    updateIconButton(close, app.tr('close'), 'x');
    const step = itemAt(steps, index);
    list.replaceChildren(...steps.map((item, position) => {
      const row = element('li');
      const mark = element('span', 'setup-step-icon');
      mark.append(icon(position < index ? 'check' : item.icon));
      const label = item.id === 'account' ? 'setupAccountStep' : item.id === 'workspace' ? 'defaultWorkspace' : item.id;
      row.append(mark, element('span', '', app.tr(label)));
      if (position === index) row.setAttribute('aria-current', 'step');
      if (position < index) row.className = 'passed';
      return row;
    }));
    progress.textContent = app.tr('setupProgress', { step: index + 1, total: steps.length });
    title.textContent = app.tr(step.title);
    hint.textContent = app.tr(step.hint);
    back.hidden = !index;
    back.replaceChildren(icon('arrow-left'), app.tr('setupBack'));
    back.setAttribute('aria-label', app.tr('setupBack'));
    skip.textContent = app.tr('setupSkip');
    skip.setAttribute('aria-label', skip.textContent);
    next.replaceChildren(app.tr(step.id === 'workspace' ? 'setupFinish' : 'setupNext'), icon('arrow-right'));
  }

  function choices(key: 'language' | 'theme', host: HTMLElement) {
    const group = element('div', 'setup-choices');
    group.setAttribute('role', 'group');
    group.setAttribute('aria-labelledby', title.id);
    const options = key === 'language' ? languages().sort((a, b) => Number(b.code === 'zh-CN') - Number(a.code === 'zh-CN'))
      : (['light', 'dark', 'system'] as const).map(code => ({ code, name: app.tr(code) }));
    for (const { code, name } of options) {
      const choice = button(name, () => {
        if (key === 'language') draft.language = code;
        else if (code === 'light' || code === 'dark' || code === 'system') draft.theme = code;
        preview(draft);
        if (key === 'language') labels();
        for (const node of group.children) node.setAttribute('aria-pressed', String(node === choice));
      }, undefined, 'setup-choice');
      choice.dataset.value = code;
      choice.setAttribute('aria-pressed', String(code === draft[key]));
      const sample = element('span', 'setup-sample');
      sample.setAttribute('aria-hidden', 'true');
      if (key === 'language') {
        choice.lang = code;
        sample.textContent = code.startsWith('zh') ? '文' : 'Aa';
      } else {
        for (const theme of code === 'system' ? ['light', 'dark'] : [code]) {
          const screen = element('span', 'setup-mini ' + theme);
          screen.append(element('span'), element('span'), element('span'));
          sample.append(screen);
        }
      }
      choice.replaceChildren(sample, element('span', 'setup-choice-name', name), element('span', 'setup-radio'));
      group.append(choice);
    }
    host.append(group);
  }

  function workspace(host: HTMLElement) {
    const card = element('div', 'setup-folder');
    const info = element('div');
    const name = element('strong');
    const path = element('p');
    const update = () => {
      name.textContent = folder?.split(/[\\/]/u).at(-1) || home?.name || app.tr('setupDefaultFolder');
      path.textContent = folder ?? app.tr('setupDefaultFolder');
    };
    update();
    info.append(name, path);
    card.append(icon('folder-open'), info);
    const choose = textButton(app.tr('setupFolder'), () => openPathPicker(app, {
      kind: 'directory', title: app.tr('pickerWorkspace'), accept: app.tr('pickerFolderAccept'),
      ...optionalField('workspace', home?.id), ...optionalField('initialDirectory', folder),
      async confirm([value]) { folder = value; update() },
    }), 'folder', 'flat-button');
    choose.setAttribute('aria-haspopup', 'dialog');
    host.append(card, choose);
  }

  function draw() {
    dispose?.();
    dispose = saveModel = undefined;
    const step = itemAt(steps, index);
    root.dataset.step = step.id;
    labels();
    const page = element('div', 'setup-fields');
    controls.replaceChildren(page);
    error.textContent = '';
    switch (step.id) {
      case 'language':
      case 'theme': choices(step.id, page); break;
      case 'account': dispose = app.account.mount(page, true).dispose; break;
      case 'model':
        void setupModel(page).then(save => { if (page.isConnected) saveModel = save })
          .catch((reason: unknown) => { if (page.isConnected) report(reason) });
        break;
      case 'workspace': workspace(page); break;
    }
    scroll.scrollTop = 0;
    title.focus({ preventScroll: true });
  }

  function report(reason: unknown) {
    error.textContent = errorText(reason);
    error.scrollIntoView({ block: 'nearest' });
  }

  async function move(direction: 'next' | 'back' | 'skip') {
    if (form.inert) return;
    form.inert = true;
    error.textContent = '';
    const step = itemAt(steps, index).id;
    try {
      if (direction === 'skip') {
        if (step === 'language') draft.language = initial.language;
        if (step === 'theme') draft.theme = initial.theme;
        preview(draft);
        if (step === 'account') await app.account.skipLogin();
      }
      if (direction === 'next' && step === 'model') await saveModel?.();
      if (step === 'workspace' && direction !== 'back') {
        if (direction === 'next' && folder && folder !== home?.path) {
          await app.api('workspace.add', { path: folder, makeDefault: true });
        }
        await app.savePreferences(initial, draft);
        await guide.complete();
        done.resolve();
        return;
      }
      index += direction === 'back' ? -1 : 1;
      form.inert = false;
      draw();
    } catch (reason) { report(reason) }
    finally { form.inert = false }
  }

  form.addEventListener('submit', event => { event.preventDefault(); void move('next') });
  document.body.append(root);
  try {
    draw();
    await guide.ready();
    await done.promise;
  } finally {
    dispose?.();
    root.remove();
  }
}
