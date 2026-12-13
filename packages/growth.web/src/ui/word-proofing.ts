import { object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { wordFragmentEnd, wordFragmentStart, wordTextPoint } from './word/render/word-paragraph-flow.js';

type WordRange = { start: number; end: number; word: string };
type WordSpellingTarget = WordRange & { paragraphId: string };
type GrammarIssue = { start: number; length: number; description: string; suggestions: string[] };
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

export function wordSpellingIgnores() {
  const words=new Set<string>();
  const occurrences=new Set<string>();
  const key=(language:string,word:string)=>language+'\u0000'+word.normalize('NFC');
  const at=(language:string,word:string,paragraph:string,start:number)=>key(language,word)+'\u0000'+paragraph+'\u0000'+start;
  return {
    has:(language:string,word:string,paragraph:string,start:number)=>
      words.has(key(language,word)) || occurrences.has(at(language,word,paragraph,start)),
    once:(language:string,target:WordSpellingTarget)=>occurrences.add(at(language,target.word,target.paragraphId,target.start)),
    all:(language:string,word:string)=>words.add(key(language,word)),
    clear:()=>{ words.clear(); occurrences.clear() },
    get count(){ return words.size+occurrences.size },
  };
}

export function mountWordSpelling(root: HTMLElement, signal: AbortSignal, getParagraph: (id: string) => Fields | undefined,
  fallbackLanguage: () => string, cached: Map<string, string[] | null>, flags: Fields, ignored:ReturnType<typeof wordSpellingIgnores>) {
  const desktop = window.mokrew;
  if (!desktop?.checkSpelling || !CSS.highlights) return;
  const check = desktop.checkSpelling;
  const name = 'word-spelling-error';
  const highlight = new Highlight();
  const grammar = flags.hideGrammaticalErrors === true ? undefined : mountWordGrammar(signal, getParagraph, fallbackLanguage);
  const pending = new Map<string, Promise<void>>();
  let timer = 0;
  let sequence = 0;
  const key = (locale: string, word: string) => locale + '\u0000' + word;
  function pick(block: Fields, offset: number, word: string) {
    const locale = wordProofingLanguage(wordProofingLocale(block, offset, fallbackLanguage()));
    let cursor = 0;
    const run = records(block.runs).find(run => {
      cursor += stringValue(run.text).length;
      return offset < cursor;
    });
    if (run?.noProof === true || object(run?.style).noProof === true || ignored.has(locale,word,stringValue(block.id),offset)) return;
    return { locale, key: key(locale, word) };
  }
  async function paint(ticket: number) {
    const viewport = root.getBoundingClientRect();
    if (!viewport.height || !viewport.width) return;
    const visible = [...root.querySelectorAll<HTMLElement>('.office-page:not([hidden])')].filter(page => {
      const rect = page.getBoundingClientRect();
      return rect.bottom > viewport.top && rect.top < viewport.bottom;
    });
    grammar?.paint(visible);
    if (flags.hideSpellingErrors === true) return;
    const words = new Map<string, Set<string>>();
    const marks = visible.flatMap(page => [...page.querySelectorAll<HTMLElement>('p[data-word-paper-text]')].flatMap(node => {
      const block = getParagraph(node.dataset.paragraph ?? '');
      if (!block || node.closest('.word-page-story, .word-page-notes, [data-word-control-id], .word-text-box')) return [];
      const fragment = { start: wordFragmentStart(node), end: wordFragmentEnd(node) };
      return [...stringValue(block.text).matchAll(wordToken)].flatMap(match => {
        const start = match.index, end = start + match[0].length;
        if (start < fragment.start || end > fragment.end || match[0].length > 128) return [];
        const term = pick(block, start, match[0]);
        if (!term) return [];
        if (!cached.has(term.key) && !pending.has(term.key)) {
          const batch = words.get(term.locale) ?? new Set();
          batch.add(match[0]);
          words.set(term.locale, batch);
        }
        return [{ node, start, end, word: match[0], key: term.key }];
      });
    }));
    for (const [locale, batch] of words) {
      const unique = [...batch];
      for (let index = 0; index < unique.length; index += 96) {
        const page = unique.slice(index, index + 96);
        const task = check(page, locale).then(results => {
          const suggestions = new Map(results.map(item => [item.word, item.suggestions]));
          for (const word of page) cached.set(key(locale, word), suggestions.get(word) ?? null);
        }).catch(() => {}).finally(() => {
          for (const word of page) pending.delete(key(locale, word));
        });
        for (const word of page) pending.set(key(locale, word), task);
      }
    }
    await Promise.all(new Set(marks.flatMap(mark => pending.get(mark.key) ?? [])));
    if (signal.aborted || ticket !== sequence || !root.getBoundingClientRect().height) return;
    highlight.clear();
    for (const { node, start, end, word, key } of marks) {
      if (!node.isConnected || !Array.isArray(cached.get(key))) continue;
      const first = wordTextPoint(node, start), last = wordTextPoint(node, end);
      const range = new Range();
      range.setStart(first.node, first.offset);
      range.setEnd(last.node, last.offset);
      if (range.toString() === word) highlight.add(range);
    }
    CSS.highlights.set(name, highlight);
  }
  const refresh = () => {
    window.clearTimeout(timer);
    const ticket = ++sequence;
    timer = window.setTimeout(() => void paint(ticket), 220);
  };
  const observer = new ResizeObserver(refresh);
  observer.observe(root);
  root.addEventListener('scroll', refresh, { signal, passive: true });
  signal.addEventListener('abort', () => {
    window.clearTimeout(timer);
    observer.disconnect();
    if (CSS.highlights.get(name) === highlight) CSS.highlights.delete(name);
  }, { once: true });
  refresh();
  return { refresh, grammar: grammar?.choices, choices(target: WordSpellingTarget) {
    const block = getParagraph(target.paragraphId);
    const term = block && pick(block, target.start, target.word);
    return term ? cached.get(term.key) : undefined;
  } };
}

function mountWordGrammar(signal: AbortSignal, getParagraph: (id: string) => Fields | undefined, fallbackLanguage: () => string) {
  const check = window.mokrew?.checkWordGrammar;
  if (!check) return;
  const name = 'word-grammar-error';
  const highlight = new Highlight();
  const cache = new Map<string, Promise<GrammarIssue[]>>();
  let sequence = 0;
  const key = (value: string, locale: string) => locale + '\u0000' + value;
  function sample(id: string) {
    const block = getParagraph(id);
    const value = stringValue(block?.text);
    if (!value.trim() || value.length > 3_000 || records(block?.runs).some(item => item.noProof === true || item.field
      || item.revision || item.contentControl || item.math || item.drawing)) return;
    const locale = wordProofingLanguage(wordProofingLocale(block, 0, fallbackLanguage()));
    return { value, locale, key: key(value, locale) };
  }
  let drawn = new Map<string, { source: string; issues: GrammarIssue[] }>();
  signal.addEventListener('abort', () => {
    if (CSS.highlights.get(name) === highlight) CSS.highlights.delete(name);
  }, { once: true });
  return {
    async paint(pages: HTMLElement[]) {
      const ticket = ++sequence;
      const needed = new Map<string, Map<string, string>>();
      const paragraphs = pages.flatMap(page => [...page.querySelectorAll<HTMLElement>('p[data-word-paper-text]')]
        .flatMap(node => {
          if (node.closest('.word-page-story, .word-page-notes, [data-word-control-id], .word-text-box')) return [];
          const id = node.dataset.paragraph!;
          const data = sample(id);
          if (!data) return [];
          if (!cache.has(data.key)) {
            const group = needed.get(data.locale) ?? new Map();
            group.set(data.key, data.value);
            needed.set(data.locale, group);
          }
          return [{ node, id, data }];
        }));
      for (const [locale, group] of needed) {
        const requests = [...group];
        for (let index = 0; index < requests.length; index += 24) {
          const batch = requests.slice(index, index + 24);
          const pending = check(batch.map(([, value]) => value), locale).catch(() => [] as GrammarIssue[][]);
          for (const [index, [id]] of batch.entries()) cache.set(id, pending.then(results => results[index] ?? []));
        }
      }
      const result = await Promise.all(paragraphs.map(async item => ({ ...item, issues: await cache.get(item.data.key) ?? [] })));
      if (signal.aborted || ticket !== sequence) return;
      for (const stored of cache.keys()) {
        if (cache.size <= 160) break;
        cache.delete(stored);
      }
      drawn = new Map();
      highlight.clear();
      for (const { node, id, data, issues } of result) {
        if (!node.isConnected || sample(id)?.key !== data.key || !issues.length) continue;
        drawn.set(id, { source: data.key, issues });
        for (const { start, length } of issues) {
          const end = start + length;
          if (length <= 0 || start < wordFragmentStart(node) || end > wordFragmentEnd(node)) continue;
          const first = wordTextPoint(node, start), last = wordTextPoint(node, end);
          const range = new Range();
          range.setStart(first.node, first.offset);
          range.setEnd(last.node, last.offset);
          if (range.toString() === data.value.slice(start, end)) highlight.add(range);
        }
      }
      CSS.highlights.set(name, highlight);
    },
    choices(paragraphId: string, offset: number) {
      const current = sample(paragraphId);
      const saved = drawn.get(paragraphId);
      if (!current || !saved || saved.source !== current.key) return;
      const issue = saved.issues.find(({ start, length }) => start <= offset && offset < start + length);
      if (!issue) return;
      const { start, length, description, suggestions } = issue;
      return { candidate: { paragraphId, start, end: start + length, word: current.value.slice(start, start + length) },
        description, suggestions };
    },
  };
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

export function wordCorrection(app:Workbench, value:string, end:number, delimiter:string, languageAt:(offset:number)=>string) {
  if (!/^[\p{Zs}\p{P}]$/u.test(delimiter) || /^[\p{Pd}'’]$/u.test(delimiter)) return;
  const word=wordProofingRange(value,end,end);
  if (!word || word.end!==end) return;
  const rule=rules(ruleKey(app,languageAt(word.start))).find(item=>item.word===word.word.normalize('NFC'));
  if (rule && rule.replacement!==word.word) return {start:word.start,end:word.end,replacement:rule.replacement};
}

export function correctWordOnInput(app: Workbench, editor: HTMLTextAreaElement, event: InputEvent,
  languageAt: (offset: number) => string): void {
  if (event.inputType !== 'insertText' || !event.data) return;
  const caret = editor.selectionStart;
  if (caret !== editor.selectionEnd || caret < event.data.length) return;
  const end = caret - event.data.length;
  if (editor.value.slice(end, caret) !== event.data) return;
  const rule=wordCorrection(app,editor.value,end,event.data,languageAt);
  if (rule) editor.setRangeText(rule.replacement,rule.start,rule.end,'preserve');
}
