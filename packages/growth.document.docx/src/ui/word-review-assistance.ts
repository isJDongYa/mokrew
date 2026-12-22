import { selectedModel } from '@mokrew/contracts/schema';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type WordReviewSource = { text: string; revision: number };
type Suggestion = { text: string; reason: string };

export function createWordReviewAssistance(app: Workbench, session: string | undefined, options: {
  changed: () => void;
  canWrite: (revision: number) => boolean;
  replaceTranslation?: (translation: string) => Promise<void>;
}) {
  const label = (chinese: string, english: string) => officeLabel(app, [chinese, english]);
  const title = label('校对与翻译', 'Proofread and translate');
  const pane = element('aside', 'office-side office-properties word-review-assistance');
  pane.hidden = true;
  pane.setAttribute('aria-label', title);
  const heading = element('div', 'office-side-title');
  heading.append(element('strong', '', title), button(label('关闭建议', 'Close suggestions'), close, 'x'));
  const body = element('div', 'office-side-content word-assistance-content');
  const settings = element('div', 'word-assistance-settings');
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
  const model = element('div', 'muted word-assistance-model');
  const source = element('p', 'word-assistance-source');
  const results = element('div', 'word-assistance-results');
  const status = element('p', 'muted word-assistance-status');
  status.setAttribute('role', 'status');
  const request = textButton(label('请求建议', 'Request suggestions'), () => { void suggest() }, 'sparkles');
  const apply = textButton(label('替换所选文字', 'Replace selected text'), () => app.act(insert), 'file-pen-line');
  settings.append(mode, language);
  body.append(model, settings, element('strong', '', label('选区原文', 'Selected source')), source, request, status, results, apply);
  pane.append(heading, body);

  let current: WordReviewSource | undefined;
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
    request.disabled = !selection || !current || !current.text.trim() || current.text.length > 4_000 || Boolean(pending) || writing;
    apply.hidden = !options.replaceTranslation || !choices.length;
    apply.disabled = writing || selected < 0 || !current || !options.canWrite(current.revision);
  }

  function close(): void {
    clearRequest();
    current = undefined;
    pane.hidden = true;
    options.changed();
  }
  function open(value?: WordReviewSource, initialTask?: 'proofread' | 'translate'): void {
    clearRequest();
    if (initialTask) mode.value = initialTask;
    current = value;
    source.textContent = value?.text || label('请选择正文文字', 'Select text in the document');
    pane.hidden = false;
    if (value && value.text.length > 4_000) status.textContent = label('选区最多 4000 个字符', 'Select up to 4,000 characters');
    options.changed();
    update();
  }
  function renderChoices(): void {
    const caption = mode.value === 'translate' ? label('译文建议', 'Translations') : label('校对建议', 'Proofreading suggestions');
    const rows = choices.map((entry, index) => {
      const row = textButton(entry.text, () => {
        selected = index;
        for (const choice of results.querySelectorAll<HTMLElement>('[data-word-suggestion]')) {
          choice.setAttribute('aria-pressed', String(choice === row));
        }
        update();
      }, 'check', 'word-assistance-choice');
      row.dataset.wordSuggestion = String(index);
      row.setAttribute('aria-pressed', String(index === selected));
      if (entry.reason) row.append(element('small', 'muted', entry.reason));
      return row;
    });
    results.replaceChildren(...(rows.length ? [element('strong', '', caption), ...rows] : []));
  }
  async function suggest(): Promise<void> {
    if (request.disabled || !current) return;
    clearRequest();
    const controller = new AbortController();
    pending = controller;
    status.textContent = label('正在获取建议…', 'Getting suggestions…');
    update();
    try {
      const values = await app.api<Suggestion[]>('model.reviewText',
        { session, action: mode.value, language: language.value, text: current.text }, controller.signal);
      if (pending !== controller) return;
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
    const selection = current;
    if (!selection || !options.replaceTranslation || !suggestion || writing || !options.canWrite(selection.revision)) return;
    writing = true;
    update();
    try {
      await options.replaceTranslation(suggestion.text);
      if (current === selection) status.textContent = label('已替换所选文字', 'Replaced selected text');
    } finally { writing = false; update() }
  }

  mode.addEventListener('change', () => { clearRequest(); update() });
  language.addEventListener('change', () => { clearRequest(); update() });
  return { pane, open, update, dispose: clearRequest };
}
