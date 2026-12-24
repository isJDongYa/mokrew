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
import { selectedModel } from '@mokrew/contracts/schema';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readSuggestions = reader(list(shape({text: text, reason: text})), 'model.reviewText');

type Suggestion = { text: string; reason: string };

export function openSelectionReview(app: Workbench, options: {
  session?: string;
  text: string;
  lifetime: AbortSignal;
  canWrite?: () => boolean;
  replace?: (translation: string) => Promise<void>;
}): void {
  const { text, session, lifetime } = options;
  if (!text.trim() || lifetime.aborted) return;
  const dialog = element('dialog', 'office-selection-review');
  const label = (chinese: string, english: string) => officeLabel(app, [chinese, english]);
  const title = label('校对与翻译', 'Proofread and translate');
  const pane = element('aside', 'office-side office-properties office-review-assistance');
  dialog.setAttribute('aria-label',label('所选文字的翻译建议','Translate selected text'));
  pane.setAttribute('aria-label', title);
  const heading = element('div', 'office-side-title');
  heading.append(element('strong', '', title), button(label('关闭建议', 'Close suggestions'), () => dialog.close(), 'x'));
  const body = element('div', 'office-side-content office-assistance-content');
  const settings = element('div', 'office-assistance-settings');
  const mode = element('select');
  mode.setAttribute('aria-label', label('审阅类型', 'Review task'));
  mode.append(new Option(label('校对', 'Proofread'), 'proofread'), new Option(label('翻译', 'Translate'), 'translate'));
  const language = element('select');
  language.setAttribute('aria-label', label('目标语言', 'Target language'));
  for (const [tag, native] of [
    ['zh-CN', '简体中文'], ['zh-TW', '繁體中文'], ['en', 'English'], ['ja', '日本語'], ['ko', '한국어'],
    ['de', 'Deutsch'], ['es', 'Español'], ['fr', 'Français'], ['it', 'Italiano'], ['pt', 'Português'], ['ar', 'العربية'],
  ]) language.add(new Option(native, tag));
  language.value = app.language.startsWith('zh') ? 'zh-CN' : 'en';
  const model = element('div', 'muted office-assistance-model');
  const source = element('p', 'office-assistance-source');
  const results = element('div', 'office-assistance-results');
  const status = element('p', 'muted office-assistance-status');
  status.setAttribute('role', 'status');
  const request = textButton(label('请求建议', 'Request suggestions'), () => { void suggest() }, 'sparkles');
  const apply = textButton(label('替换所选文字', 'Replace selected text'), () => app.act(insert), 'file-pen-line');
  settings.append(mode, language);
  body.append(model, settings, element('strong', '', label('选区原文', 'Selected source')), source, request, status, results, apply);
  pane.append(heading, body);

  let pending: AbortController | undefined;
  let choices: Suggestion[] = [];
  let selected = -1;
  let writing = false;

  function clearRequest(): void {
    pending?.abort();
    pending = undefined;
    choices = [];
    selected = -1;
    status.textContent = '';
    results.replaceChildren();
  }
  function update(): void {
    const selection = app.state && selectedModel(app.state, app.state.sessions.find(item => item.id === session)?.model);
    const provider = selection && app.state?.providers.find(item => item.id === selection.providerId);
    model.textContent = selection ? (provider?.name || selection.providerId) + ' · ' + selection.modelId
      : label('请先配置模型', 'Configure a model to request suggestions');
    const translation = mode.value === 'translate';
    language.hidden = !translation;
    request.disabled = !selection || text.length > 4_000 || Boolean(pending) || writing;
    apply.hidden = !options.replace || !choices.length;
    apply.disabled = writing || selected < 0 || !options.canWrite?.();
  }

  function renderChoices(): void {
    const caption = mode.value === 'translate' ? label('译文建议', 'Translations') : label('校对建议', 'Proofreading suggestions');
    const rows = choices.map((entry, index) => {
      const row = textButton(entry.text, () => {
        selected = index;
        for (const choice of results.querySelectorAll<HTMLElement>('[data-office-suggestion]')) {
          choice.setAttribute('aria-pressed', String(choice === row));
        }
        update();
      }, 'check', 'office-assistance-choice');
      row.dataset.officeSuggestion = String(index);
      row.setAttribute('aria-pressed', String(index === selected));
      if (entry.reason) row.append(element('small', 'muted', entry.reason));
      return row;
    });
    results.replaceChildren(...(rows.length ? [element('strong', '', caption), ...rows] : []));
  }
  async function suggest(): Promise<void> {
    if (request.disabled || lifetime.aborted || !dialog.open) return;
    clearRequest();
    const controller = new AbortController();
    pending = controller;
    status.textContent = label('正在获取建议…', 'Getting suggestions…');
    update();
    try {
      const values = readSuggestions(await app.api('model.reviewText',
        { session, action: mode.value, language: language.value, text }, controller.signal));
      if (pending !== controller || lifetime.aborted || !dialog.open) return;
      choices = values;
      selected = choices.length ? 0 : -1;
      status.textContent = choices.length ? '' : label('当前选区无需修改', 'No changes suggested for this selection');
      renderChoices();
    } catch (error) {
      if (pending === controller) status.textContent = error instanceof Error ? error.message : String(error);
    } finally {
      if (pending === controller) { pending = undefined; update() }
    }
  }

  async function insert(): Promise<void> {
    const suggestion = choices[selected];
    if (lifetime.aborted || !dialog.open || !options.replace || !suggestion || writing || !options.canWrite?.()) return;
    writing = true;
    update();
    try {
      await options.replace(suggestion.text);
      if (dialog.open) status.textContent = label('已替换所选文字', 'Replaced selected text');
    } finally { writing = false; update() }
  }

  mode.addEventListener('change', () => { clearRequest(); update() });
  language.addEventListener('change', () => { clearRequest(); update() });
  const binding = new AbortController();
  dialog.addEventListener('close', () => {
    binding.abort();
    clearRequest();
    dialog.remove();
  }, {once:true});
  lifetime.addEventListener('abort', () => dialog.close(), {signal:binding.signal});
  dialog.append(pane);
  document.body.append(dialog);
  mode.value = 'translate';
  source.textContent = text;
  if (text.length > 4_000) status.textContent = label('选区最多 4000 个字符', 'Select up to 4,000 characters');
  update();
  dialog.showModal();
}
