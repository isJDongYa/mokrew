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
import { wordLocalChecks, type WordCheck } from './word-proofing-rules.js';
import type { WordPaperRange } from './word-paper-input.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, isList, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { wordFragmentEnd, wordFragmentStart, wordTextPoint } from './word/render/word-paragraph-flow.js';

type WordRange = { start: number; end: number; word: string };
export type WordSpellingTarget = WordRange & { paragraphId: string };
type GrammarIssue = { start: number; length: number; description: string; suggestions: string[] };
type AutoCorrectRule = { word: string; replacement: string };
export type WordProofing = {
  live: ReturnType<typeof wordLiveSpelling>;
  canSuggest: boolean;
  scan(anchor: HTMLElement, mode?:WordCheck): void;
  language(anchor: HTMLElement): void;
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

const dictionaryEvent = 'word-dictionary-update';

export function wordSpellingIgnores(app: Workbench) {
  const prefix=app.storage(':word-dictionary:');
  const dictionaries=new Map<string,Set<string>>();
  function dictionary(locale:string) {
    const saved=dictionaries.get(locale);
    if(saved) return saved;
    const values=new Set<string>();
    try {
      const data:unknown=JSON.parse(localStorage.getItem(prefix+locale)??'[]');
      if(isList(data)) for(const word of data)
        if(typeof word==='string'&&isWord(word)) values.add(word.normalize('NFC'));
    } catch { /* Spell checking also works without local storage. */ }
    dictionaries.set(locale,values);
    return values;
  }
  function update(locale:string,word:string,add:boolean) {
    const value=word.trim().normalize('NFC');
    if(!isWord(value)) throw new Error(officeLabel(app,['请填写一个单词','Enter one word']));
    const next=new Set(dictionary(locale));
    if(add) next.add(value);
    else next.delete(value);
    if(next.size) localStorage.setItem(prefix+locale,JSON.stringify([...next]));
    else localStorage.removeItem(prefix+locale);
    dictionaries.set(locale,next);
    window.dispatchEvent(new Event(dictionaryEvent));
  }

  const words=new Set<string>();
  const occurrences=new Set<string>();
  const key=(language:string,word:string,kind:WordCheck)=>[kind,language,word.normalize('NFC')].join('\0');
  const at=(language:string,word:string,paragraph:string,start:number,kind:WordCheck)=>[key(language,word,kind),paragraph,start].join('\0');
  return {
    dictionary, update, invalidate:()=>dictionaries.clear(),
    has:(language:string,word:string,paragraph:string,start:number,kind:WordCheck='spelling')=>
      (kind==='spelling' && dictionary(language).has(word.normalize('NFC'))) ||
      words.has(key(language,word,kind)) || occurrences.has(at(language,word,paragraph,start,kind)),
    once:(language:string,target:WordSpellingTarget,kind:WordCheck='spelling')=>occurrences.add(at(language,target.word,target.paragraphId,target.start,kind)),
    all:(language:string,word:string,kind:WordCheck='spelling')=>words.add(key(language,word,kind)),
    unignoreAll:(language:string,word:string,kind:WordCheck='spelling')=>words.delete(key(language,word,kind)),
    unignoreOnce:(language:string,target:WordSpellingTarget,kind:WordCheck='spelling')=>occurrences.delete(at(language,target.word,target.paragraphId,target.start,kind)),
    clear:()=>{ words.clear(); occurrences.clear() },
    get count(){ return words.size+occurrences.size },
  };
}

export function mountWordSpelling(root: HTMLElement, signal: AbortSignal, getParagraph: (id: string) => Fields | undefined,
  fallbackLanguage: () => string, cached: Map<string, string[] | null>, flags: Fields, ignored:ReturnType<typeof wordSpellingIgnores>,
  live: ReturnType<typeof wordLiveSpelling>, missingDictionary:(locale:string)=>boolean) {
  const desktop = window.mokrew;
  if (!desktop?.checkSpelling || !CSS.highlights) return;
  const check = desktop.checkSpelling;
  const name='word-spelling-error',skippedName='word-spelling-ignored';
  const highlight=new Highlight(),skipped=new Highlight();
  function clear() {
    highlight.clear();skipped.clear();
    if (CSS.highlights.get(name)===highlight)CSS.highlights.delete(name);
    if (CSS.highlights.get(skippedName)===skipped)CSS.highlights.delete(skippedName);
  }
  const grammar = flags.hideGrammaticalErrors === true ? undefined : mountWordGrammar(signal, getParagraph, fallbackLanguage);
  const pending = new Map<string, Promise<void>>();
  let timer = 0;
  let sequence = 0;
  const key = (locale: string, word: string) => locale + '\u0000' + word;
  function pick(block: Fields, offset: number, word: string, includeSkipped=false) {
    const locale = wordProofingLanguage(wordProofingLocale(block, offset, fallbackLanguage()));
    let cursor = 0;
    const run = records(block.runs).find(run => {
      cursor += stringValue(run.text).length;
      return offset < cursor;
    });
    if (missingDictionary(locale) || run?.noProof === true || object(run?.style).noProof === true || ignored.dictionary(locale).has(word.normalize('NFC'))) return;
    const skip=ignored.has(locale,word,stringValue(block.id),offset);
    if(skip&&!includeSkipped)return;
    return { locale, skip,key: key(locale, word) };
  }
  async function paint(ticket: number) {
    const viewport = root.getBoundingClientRect();
    if (!viewport.height || !viewport.width) return;
    const visible = [...root.querySelectorAll<HTMLElement>('.office-page:not([hidden])')].filter(page => {
      const rect = page.getBoundingClientRect();
      return rect.bottom > viewport.top && rect.top < viewport.bottom;
    });
    grammar?.paint(visible);
    const display=live.settings();
    if (flags.hideSpellingErrors === true || !display.enabled) {clear();return}
    const words = new Map<string, Set<string>>();
    const marks = visible.flatMap(page => [...page.querySelectorAll<HTMLElement>('p[data-word-paper-text]')].flatMap(node => {
      const block = getParagraph(node.dataset.paragraph ?? '');
      if (!block || node.closest('.word-page-story, .word-page-notes, [data-word-control-id], .word-text-box')) return [];
      const fragment = { start: wordFragmentStart(node), end: wordFragmentEnd(node) };
      return [...stringValue(block.text).matchAll(wordToken)].flatMap(match => {
        const start = match.index, end = start + match[0].length;
        if (start < fragment.start || end > fragment.end || match[0].length > 128) return [];
        const term = pick(block, start, match[0],display.showIgnored);
        if (!term) return [];
        if (!cached.has(term.key) && !pending.has(term.key)) {
          const batch = words.get(term.locale) ?? new Set<string>();
          batch.add(match[0]);
          words.set(term.locale, batch);
        }
        return [{ node, start, end, word: match[0], key: term.key,skip:term.skip }];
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
    highlight.clear();skipped.clear();
    for (const { node, start, end, word, key,skip } of marks) {
      if (!node.isConnected || !isList(cached.get(key))) continue;
      const first = wordTextPoint(node, start), last = wordTextPoint(node, end);
      const range = new Range();
      range.setStart(first.node, first.offset);
      range.setEnd(last.node, last.offset);
      if (range.toString() === word) (skip?skipped:highlight).add(range);
    }
    CSS.highlights.set(name, highlight);
    if(skipped.size)CSS.highlights.set(skippedName,skipped);
    else if(CSS.highlights.get(skippedName)===skipped)CSS.highlights.delete(skippedName);
  }
  const refresh = () => {
    window.clearTimeout(timer);
    const ticket = ++sequence;
    timer = window.setTimeout(() => void paint(ticket), 220);
  };
  const dictionaryChanged=()=>{ ignored.invalidate();refresh() };
  window.addEventListener(dictionaryEvent,dictionaryChanged,{signal});
  window.addEventListener('storage',event=>{
    if (!event.key || event.key.includes(':word-dictionary:')) dictionaryChanged();
  },{signal});
  ignored.invalidate();
  const observer = new ResizeObserver(refresh);
  observer.observe(root);
  root.addEventListener('scroll', refresh, { signal, passive: true });
  signal.addEventListener('abort', () => {
    window.clearTimeout(timer);
    observer.disconnect();
    clear();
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
          const id = node.dataset.paragraph;
          if(!id)return [];
          const data = sample(id);
          if (!data) return [];
          if (!cache.has(data.key)) {
            const group = needed.get(data.locale) ?? new Map<string,string>();
            group.set(data.key, data.value);
            needed.set(data.locale, group);
          }
          return [{ node, id, data }];
        }));
      for (const [locale, group] of needed) {
        const requests = [...group];
        for (let index = 0; index < requests.length; index += 24) {
          const batch = requests.slice(index, index + 24);
          const pending = check(batch.map(([, value]) => value), locale).catch(() => []);
          for (const [index, [id]] of batch.entries()) cache.set(id, pending.then(results => results[index] ?? []));
        }
      }
      const result = await Promise.all(paragraphs.map(async item => ({ ...item, issues: await cache.get(item.data.key) ?? [] })));
      if (signal.aborted || ticket !== sequence) return;
      for (const stored of cache.keys()) {
        if (cache.size <= 160) break;
        cache.delete(stored);
      }
      drawn = new Map<string, { source: string; issues: GrammarIssue[]; }>();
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
    { id: 'word', label: label('原词', 'Original word'), ...optionalField('value', rule?.word) },
    { id: 'replacement', label: label('更正为', 'Replace with'), ...optionalField('value', rule?.replacement) },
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
  return undefined;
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

type SpellingIssue = WordSpellingTarget & { reason?:string; language: string; suggestions: string[]; text: string };
export function openWordSpelling(app: Workbench, anchor: HTMLElement, word: Fields,
  ignored: ReturnType<typeof wordSpellingIgnores>, refresh: () => void,
  current: () => boolean, locate: (issue: WordSpellingTarget) => void,
  correct: (targets: WordSpellingTarget[], replacement: string) => Promise<void>,
  restoreSelection: () => void, mode:WordCheck='spelling', range?:WordPaperRange) {
  const local = (zh: string, en: string) => officeLabel(app, [zh,en]);
  const desktop = window.mokrew;
  const panel = element('div','menu word-spelling-dialog');
  panel.setAttribute('role','dialog');
  const spelling=mode==='spelling';
  const title = spelling ? local('拼写检查','Spelling') : mode==='grammar' ? local('语法检查','Grammar check') : local('格式检查','Formatting check');
  const scope=element('select');
  scope.setAttribute('aria-label',local('检查范围','Check scope'));
  if (range && (range.start.paragraphId!==range.end.paragraphId || range.start.offset!==range.end.offset))
    scope.add(new Option(local('所选文字','Selection'),'selection'));
  scope.add(new Option(local('全文','Entire document'),'document'));
  scope.hidden=scope.options.length===1;
  panel.setAttribute('aria-label',title);
  const header = element('header');
  header.append(element('strong','',title), button(local('关闭','Close'),()=>app.popups.close(true),'x'));
  const language = element('select');
  language.setAttribute('aria-label',local('词典语言','Dictionary language'));
  language.add(new Option(local('使用原稿语言','Document languages'), ''));
  const excerpt = element('p');
  const output = element('output');
  output.setAttribute('aria-live','polite');
  const entry = input(local('更改为','Change to'));
  entry.spellcheck = false;
  entry.maxLength = 128;
  const choices = element('select');
  choices.setAttribute('aria-label',local('更改建议','Suggestions'));
  choices.size = 4;
  choices.onchange = () => { entry.value = choices.value; enable() };
  const name = (issue: SpellingIssue) => [issue.language,issue.word].join('\0');
  const issues: SpellingIssue[] = [];
  const stack: (() => void)[] = [];
  let index = 0, ticket = 0, busy = false;
  const actions=element('footer');
  const next = (all: boolean) => {
    const issue = issues[index];
    if (!issue || !current()) return;
    const here = index;
    if (all) {
      ignored.all(issue.language,issue.word,mode);
      stack.push(() => {ignored.unignoreAll(issue.language,issue.word,mode);index=here});
    } else {
      ignored.once(issue.language,issue,mode);
      stack.push(() => {ignored.unignoreOnce(issue.language,issue,mode);index=here});
    }
    refresh();
    render();
  };
  const change = (all: boolean, remove=false) => {
    const issue = issues[index];
    if (!issue || busy || !current()) return;
    const matches=all ? issues.filter(item=>name(item)===name(issue)&&!ignored.has(item.language,item.word,item.paragraphId,item.start,mode)) : [issue];
    busy=true;
    enable();
    app.act(async()=>{
      try {
        await correct(matches,remove ? '' : entry.value);
        if (panel.isConnected) app.popups.close();
      } finally { busy=false; enable() }
    });
  };
  const once=button(local('忽略','Ignore'),()=>next(false),undefined,'flat-button');
  const every=button(local('全部忽略','Ignore all'),()=>next(true),undefined,'flat-button');
  const undo=button(local('撤销忽略','Undo ignore'),()=>{stack.pop()?.();refresh();render()},'undo','flat-button');
  const changeOne=button(local('更改','Change'),()=>change(false),undefined,'primary-button');
  const changeAll=button(local('全部更改','Change all'),()=>change(true),undefined,'flat-button');
  const remove=button(local('删除','Delete'),()=>change(false,true),'trash-2','flat-button');
  const add=button(local('添加到词典','Add to dictionary'),()=>{
    const item=issues[index];
    if(!item || !current() || busy) return;
    app.act(async()=>{ignored.update(item.language,item.word,true);lastAdded=item.language;render()});
  },undefined,'flat-button');
  const custom=button(local('自定义词典','Custom dictionary'),()=>editDictionary(),undefined,'flat-button');
  actions.append(once,every,undo);
  if (spelling) actions.append(add,custom,remove);
  actions.append(changeOne,changeAll);
  function editDictionary() {
    const pane=element('section','word-dictionary');
    const locale=element('select');
    locale.setAttribute('aria-label',local('自定义词典语言','Custom dictionary language'));
    const tag=lastAdded||language.value||issues[index]?.language||lastLocale||wordProofingLanguage(stringValue(object(word.defaultLanguage).language));
    for (const key of new Set([tag,...Array.from(language.options,o=>o.value).filter(Boolean)]))
      locale.add(new Option(key,key));
    const list=element('select');
    list.size=6;
    list.setAttribute('aria-label',local('词典中的单词','Dictionary words'));
    const value=input(local('添加单词','Add word'));
    value.maxLength=128; value.spellcheck=false;
    const create=button(local('新增单词','Add word'),()=>update(true),'plus','flat-button');
    const drop=button(local('移除单词','Remove word'),()=>update(false),'trash-2','flat-button');
    const back=button(local('返回拼写检查','Back to spelling'),()=>{
      pane.remove();
      for(const child of body) child.hidden=false;
      void scan();
    },'arrow-left','flat-button');
    const updateButtons=()=>{
      const candidate=value.value.trim().normalize('NFC');
      create.disabled=!isWord(candidate)||ignored.dictionary(locale.value).has(candidate);
      drop.disabled=!list.value;
    };
    function fill(){
      list.replaceChildren();
      for(const term of [...ignored.dictionary(locale.value)].sort((a,b)=>a.localeCompare(b))) list.add(new Option(term,term));
      list.selectedIndex=list.options.length?0:-1;
      value.value='';
      updateButtons();
    }
    function update(insert:boolean) {
      app.act(async()=>{
        ignored.update(locale.value,insert?value.value:list.value,insert);
        fill();
      });
    }
    value.oninput=updateButtons;
    list.onchange=updateButtons;
    locale.onchange=fill;
    const bar=element('footer');
    bar.append(create,drop,back);
    pane.append(element('strong','',local('自定义词典','Custom dictionary')),locale,list,value,bar);
    const body=[...panel.children].filter((child): child is HTMLElement=>child instanceof HTMLElement && child!==header);
    for(const child of body) child.hidden=true;
    panel.append(pane);
    fill();
    value.focus();
  }
  let lastLocale='',lastAdded='';
  entry.oninput=()=>enable();
  function enable() {
    const issue=issues[index];
    const off=busy||!issue||!current();
    once.disabled=every.disabled=entry.disabled=remove.disabled=add.disabled=off;
    custom.disabled=busy||!current();
    choices.disabled=off||!choices.options.length;
    undo.disabled=busy||!stack.length||!current();
    language.disabled=scope.disabled=busy;
    changeAll.disabled=changeOne.disabled=off||!(mode==='spacing'?entry.value:entry.value.trim())||entry.value===issue?.word;
  }
  const unavailable=new Set<string>();
  function render() {
    while(index<issues.length) {
      const candidate=itemAt(issues, index);
      if(!ignored.has(candidate.language,candidate.word,candidate.paragraphId,candidate.start,mode)) break;
      index++;
    }
    const item=issues[index];
    excerpt.replaceChildren();
    choices.replaceChildren();
    entry.value='';
    if (item) {
      lastLocale=item.language;
      output.textContent=item.language+' · '+(item.reason??local('单词不在词典中','Not in dictionary'))+' · '+(index+1)+' / '+issues.length;
      excerpt.append(item.text.slice(Math.max(0,item.start-75),item.start),element('mark','',item.word),item.text.slice(item.end,item.end+75));
      for (const value of item.suggestions) choices.add(new Option(value,value));
      choices.selectedIndex=choices.options.length ? 0 : -1;
      entry.value=choices.value;
      if (!item.suggestions.length) output.textContent+=' · '+local('没有更改建议','No suggestions');
      locate(item);
    } else output.textContent=unavailable.size
      ? local('部分文字未检查','Some text was not checked') : local('检查完毕','Check complete');
    if(unavailable.size) output.textContent+=' · '+local('无本机词典','No local dictionary')+' '+[...unavailable].join(', ');
    enable();
  }
  panel.append(header);
  if(!scope.hidden) panel.append(scope);
  if (spelling) panel.append(language);
  panel.append(output,excerpt,field(local('更改为','Change to'),entry),choices,actions);
  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>{
    ticket++;
    if (current()) restoreSelection();
  });

  async function scan() {
    const sequence=++ticket;
    const active=()=>panel.isConnected && sequence===ticket && current();
    issues.length=stack.length=index=0;
    unavailable.clear();
    busy=true;
    enable();
    output.textContent=spelling?local('正在使用本机词典检查…','Checking local dictionaries…'):local('正在检查本地规则…','Checking local rules…');
    try {
      if(spelling&&!desktop?.checkSpelling) throw new Error(local('本机拼写服务不可用','Local spell checker unavailable'));
      const available=spelling?await desktop?.wordDictionaries?.():undefined;
      if(!active())return;
      if (language.options.length===1) for(const tag of available??[]) language.add(new Option(tag,tag));
      const fallback=stringValue(object(word.defaultLanguage).language);
      const languages=new Map<string,string>();
      const supported=available && new Set(available.map(tag=>tag.split('-')[0]?.toLowerCase()));
      const batches=new Map<string,Set<string>>();
      const pending:SpellingIssue[]=[];
      const selected=scope.value==='selection'?range:undefined;
      let inside=!selected;
      function visit(blocks:Fields[]) {
        for (const block of blocks) {
          if(block.type!=='paragraph'){
            for (const row of records(block.rows)) for (const cell of records(row.cells)) visit(records(cell.blocks));
            continue;
          }
          const paragraphId=stringValue(block.id),text=stringValue(block.text);
          if (selected?.start.paragraphId===paragraphId) inside=true;
          if (!inside) continue;
          const from=selected?.start.paragraphId===paragraphId ? selected.start.offset : 0;
          const to=selected?.end.paragraphId===paragraphId ? selected.end.offset : text.length;
          if (selected?.end.paragraphId===paragraphId) inside=false;
          let cursor=0;
          const runs=records(block.runs).map(run=>{
            const start=cursor;
            cursor+=stringValue(run.text).length;
            return {start,end:cursor,locale:stringValue(run.language)||fallback,
              skip:run.noProof||object(run.style).noProof||run.revision||run.reviewMarkers||run.field||run.math||run.contentControl||run.drawing};
          });
          if (mode!=='spelling') {
            const language=wordProofingLanguage(wordProofingLocale(block,0,fallback));
            for (const {start,length,reason,suggestions} of wordLocalChecks(text,language,mode)) {
              const end=start+length;
              if(start<from||end>to||runs.some(r=>r.end>start&&r.start<end&&r.skip)) continue;
              issues.push({text,paragraphId,start,end,language,suggestions,reason:officeLabel(app,reason),word:text.slice(start,end)});
            }
            continue;
          }
          let pos=0;
          for(const match of text.matchAll(wordToken)) {
            const value=match[0],start=match.index,end=start+value.length;
            while(pos<runs.length&&itemAt(runs, pos).end<=start) pos++;
            const first=runs[pos];
            if(start<from||end>to||value.length>128||!first||first.skip||first.end<end&&runs.some(r=>r.end>start&&r.start<end&&(r.skip||r.locale!==first.locale)))continue;
            const locale=language.value || languages.get(first.locale) || wordProofingLanguage(first.locale);
            languages.set(first.locale,locale);
            if(ignored.has(locale,value,paragraphId,start))continue;
            if(supported&&!supported.has(locale.split('-')[0]?.toLowerCase())){
              unavailable.add(locale);continue;
            }
            const group=batches.get(locale)??new Set<string>();
            group.add(value);
            batches.set(locale,group);
            pending.push({text,paragraphId,word:value,start,end,language:locale,suggestions:[]});
          }
        }
      }
      visit(records(word.blocks));
      if (!spelling||!desktop?.checkSpelling) { render(); return }
      const suggestions=new Map<string,string[]>();
      for(const [locale,words] of batches) {
        const unique=[...words];
        for(let offset=0;offset<unique.length;offset+=96){
          if(!active()) return;
          for(const item of await desktop.checkSpelling(unique.slice(offset,offset+96),locale))
            suggestions.set(locale+'\0'+item.word,item.suggestions);
        }
      }
      if(!active())return;
      for(const candidate of pending) {
        const found=suggestions.get(name(candidate));
        if(found) issues.push({...candidate,suggestions:found});
      }
      render();
    } catch(error) {
      if(active())output.textContent=error instanceof Error ? error.message : String(error);
    } finally {
      if(panel.isConnected&&sequence===ticket) {busy=false;enable()}
    }
  }
  scope.onchange=language.onchange=()=>{void scan()};
  void scan();
  return {
    valid:()=>panel.isConnected && current(),
    dismiss:()=>{ if(panel.isConnected)app.popups.close() },
  };
}

// These preferences only control live marks. A manual review remains usable,
// and hiding the status-bar switch never changes the document or dictionary.
export function wordLiveSpelling(app:Workbench,changed:()=>void) {
  const key=app.storage(':word-spelling-display');
  const label=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const typed=label('输入时拼写检查','Check spelling as you type');
  const skipped=label('显示拼写忽略单词','Show ignored spelling errors');
  const available=!!window.mokrew?.checkSpelling && !!CSS.highlights;
  const settings=()=>{
    const saved=localStorage.getItem(key);
    return {enabled:available&&saved!=='off'&&saved!=='off-show',showIgnored:saved==='show'||saved==='off-show'};
  };
  const apply=(active:boolean,show:boolean)=>{
    localStorage.setItem(key,active?(show?'show':'on'):(show?'off-show':'off'));
    window.dispatchEvent(new Event('word-spelling-display'));
  };
  function configure(owner:HTMLElement,back:()=>void) {
    const panel=element('dialog','word-settings word-spelling-settings');
    const title=label('拼写检查选项','Spelling options');
    panel.setAttribute('aria-label',title);
    panel.append(element('h2','',title));
    const option=(caption:string,value:boolean)=>{
      const entry=input(caption,'','checkbox');entry.checked=value;
      const row=element('label');
      row.append(entry,element('span','',caption));
      panel.append(row);
      return entry;
    };
    const current=settings();
    const on=option(typed,current.enabled),show=option(skipped,current.showIgnored);
    const controls=element('div','word-settings-footer');
    const accept=button(label('确定','OK'),()=>{
      apply(on.checked,show.checked);panel.close();
    },undefined,'primary-button');
    controls.append(button(label('取消','Cancel'),()=>panel.close()),accept);
    panel.append(controls);
    panel.onclose=()=>{panel.remove();back()};
    (owner.closest('.document-pane')??document.body).append(panel);
    panel.showModal();on.focus();
  }
  const toggle=()=>{
    const {enabled,showIgnored}=settings();
    if(available)apply(!enabled,showIgnored);
  };
  return {settings,available,toggle,
    listen(signal:AbortSignal){
      window.addEventListener('word-spelling-display',changed,{signal});
      window.addEventListener('storage',event=>{if(event.key===key||event.key===null)changed()},{signal});
    },
    menu(owner:HTMLElement,back:()=>void) {
      const {enabled,showIgnored}=settings();
      app.popups.menu(owner,[
        {label:typed,checked:enabled,checkbox:true,run:toggle},
        {label:skipped,checked:showIgnored,checkbox:true,run:()=>apply(enabled,!showIgnored)},
        {label:label('选项…','Options…'),run:()=>configure(owner,back)},
      ],{word:true,preserveFocus:true,onClose:back});
    },
  };
}
