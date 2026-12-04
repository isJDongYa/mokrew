import { officeLabel, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

type WordRange = { start: number; end: number; word: string };
type AutoCorrectRule = { word: string; replacement: string };
export type WordProofing = {
  canSuggest: boolean;
  suggest(anchor: HTMLElement): void;
  configure(anchor: HTMLElement): void;
};

const wordToken = /\p{L}[\p{L}\p{M}\p{N}]*(?:['’\-]\p{L}[\p{L}\p{M}\p{N}]*)*/gu;
const isWord = (word: string) => word.length > 0 && word.length <= 128
  && Array.from(word.matchAll(wordToken)).some(match => word === match[0]);

export function wordProofingLanguage(value: string): string {
  try { return Intl.getCanonicalLocales(value || navigator.language)[0] ?? 'en-US' }
  catch { return 'en-US' }
}

export function wordProofingLocale(paragraph: Fields | undefined, offset: number, fallback: string): string {
  const runs = records(paragraph?.runs);
  let cursor = 0;
  const run = runs.find(item => {
    cursor += stringValue(item.text).length;
    return offset < cursor;
  }) ?? runs.at(-1);
  return stringValue(run?.language || fallback);
}

export function wordProofingRange(text: string, start: number, end: number): WordRange | undefined {
  for (const match of text.matchAll(wordToken)) {
    const from = match.index;
    const to = from + match[0].length;
    if (from > start) break;
    if (match[0].length > 128) continue;
    if (start === end ? from <= start && start <= to : from === start && to === end) {
      return { start: from, end: to, word: match[0] };
    }
  }
  return undefined;
}

function rules(key: string): AutoCorrectRule[] {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem(key) ?? '[]');
    return records(stored).map(item => ({
      word: stringValue(item.word), replacement: stringValue(item.replacement),
    })).filter(rule => isWord(rule.word) && rule.replacement.length > 0);
  } catch {
    return [];
  }
}

function ruleKey(app: Workbench, language: string): string {
  return app.storage(':word-autocorrect:' + wordProofingLanguage(language));
}

export function openWordAutoCorrect(app: Workbench, anchor: HTMLElement, language: string): void {
  const key = ruleKey(app, language);
  const current = wordProofingLanguage(language);
  const label = (chinese: string, english: string) => officeLabel(app, [chinese, english]);
  const edit = (rule?: AutoCorrectRule) => app.form(anchor, [
    { id: 'word', label: label('原词', 'Original word'), value: rule?.word },
    { id: 'replacement', label: label('更正为', 'Replace with'), value: rule?.replacement },
  ], (form) => {
    const word = (form.word ?? '').trim().normalize('NFC');
    const replacement = (form.replacement ?? '').trim();
    if (!isWord(word) || !replacement || replacement.length > 256 || /[\r\n\u0000-\u001f]/u.test(replacement)) {
      throw new Error(label('请输入一个原词和有效的更正文字', 'Enter one original word and valid replacement text'));
    }
    const next = rules(key).filter(item => item.word !== word && item.word !== rule?.word);
    localStorage.setItem(key, JSON.stringify([...next, { word, replacement }]));
  }, app.tr('save'));
  app.popups.menu(anchor, [
    { label: label('添加规则', 'Add rule'), icon: 'plus', run: () => edit() },
    ...rules(key).map(rule => ({
      label: rule.word + ' → ' + rule.replacement, run: () => edit(rule),
      children: [
        { label: label('修改规则', 'Edit rule'), icon: 'pencil', run: () => edit(rule) },
        { label: label('移除规则', 'Remove rule'), icon: 'trash-2', run: () =>
          localStorage.setItem(key, JSON.stringify(rules(key).filter(item => item.word !== rule.word))) },
      ],
    })),
  ], { caption: label('自动更正', 'AutoCorrect') + ' · ' + current });
}

export function correctWordOnInput(app: Workbench, editor: HTMLTextAreaElement, event: InputEvent,
  languageAt: (offset: number) => string): void {
  if (event.inputType !== 'insertText' || !event.data || !/^[\p{Zs}\p{P}]$/u.test(event.data)
    || /^[\p{Pd}'’]$/u.test(event.data)) return;
  const caret = editor.selectionStart;
  if (caret !== editor.selectionEnd || caret < event.data.length) return;
  const end = caret - event.data.length;
  if (editor.value.slice(end, caret) !== event.data) return;
  const word = wordProofingRange(editor.value, end, end);
  if (!word || word.end !== end) return;
  const rule = rules(ruleKey(app, languageAt(word.start))).find(rule => rule.word === word.word.normalize('NFC'));
  if (rule) editor.setRangeText(rule.replacement, word.start, word.end, 'preserve');
}
