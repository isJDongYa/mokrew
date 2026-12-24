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
import { optionalField, itemAt, object as obj, stringValue as text } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordCheck } from './word-proofing-rules.js';
import { button, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Tab } from '@mokrew/workbench/workbench';
import type { WordEditingContext } from './word-editing.js';
import type { createWordClipboard } from './word-clipboard-editing.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import { type WordSpellingTarget, openWordSpelling, wordSpellingIgnores, wordLiveSpelling, mountWordSpelling,
  openWordAutoCorrect, wordProofingLanguage, wordProofingLocale, wordProofingRange, correctWordOnInput } from './word-proofing.js';

const ignoredSpellings = new WeakMap<Tab, ReturnType<typeof wordSpellingIgnores>>();

export function createWordProofing(context: WordEditingContext, selection: ReturnType<typeof createWordClipboard>['selection'], input: { readonly composing: boolean }) {
  const { app, lifetime, tab, wordTarget, wordEditable, currentWordRange, place } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  const ignored = ignoredSpellings.get(tab) ?? wordSpellingIgnores(app);
  const cache = new Map<string, string[] | null>();
  let dictionaries:Promise<string[]>|undefined;
  let dictionaryTags:Set<string>|undefined;
  function loadDictionaries(){
    return dictionaries ??= window.mokrew?.wordDictionaries?.().then(tags=>{
      dictionaryTags=new Set(tags.map(tag=>itemAt(tag.split('-'), 0).toLowerCase()));
      if (!lifetime.aborted) wordSpelling?.refresh();
      return tags;
    }).catch(()=>{dictionaries=undefined;return []});
  }
  const missingDictionary=(locale:string)=>!!dictionaryTags && !dictionaryTags.has(itemAt(locale.split('-'), 0).toLowerCase());
  const dictionaryNotice=(language:string)=>local(['本机没有此语言的词典','No local dictionary for this language'])+' · '+language;
  let proofingPanel:ReturnType<typeof openWordSpelling> | undefined;
  function checkPanel() {
    if (proofingPanel && !proofingPanel.valid()) {
      proofingPanel.dismiss();
      proofingPanel = undefined;
    }
  }
  lifetime.addEventListener('abort', checkPanel, { once: true });
  let wordSpelling: ReturnType<typeof mountWordSpelling>;
  const live = wordLiveSpelling(app, () => {
    if (context.document?.format !== 'docx') return;
    wordSpelling?.refresh();
    context.refreshStatus();
  });
  live.listen(lifetime);

  const defaultWordLocale = () => text(obj(context.model.defaultLanguage).language);
  function selectedWordLocale(): string {
    return wordProofingLocale(wordTarget.paragraph, wordTarget.start ?? 0, defaultWordLocale());
  }
  function scanWordSpelling(anchor: HTMLElement, mode?:WordCheck): void {
    if (context.document?.format !== 'docx' || !wordEditable() || input.composing
      || obj(obj(context.model.settings).documentProtection).enforcement || ((!mode || mode==='spelling') && !window.mokrew?.checkSpelling)) return;
    const previous = currentWordRange();
    const revision = context.document.revision;
    const valid = () => !lifetime.aborted && wordEditable() && context.document?.revision === revision;
    proofingPanel = openWordSpelling(app, anchor, context.model, ignored, refreshIgnored, valid,
      target => place(wordParagraphSelection(target.paragraphId,target.start,target.end), true),
      async (matches, replacement) => {
        if (!valid() || !matches.length) return;
        const first=itemAt(matches, 0);
        const before=wordParagraphSelection(first.paragraphId,first.start,first.end);
        const after=wordParagraphSelection(first.paragraphId,first.start,first.start+replacement.length);
        await context.write({command:{kind:'word.replaceFoundRanges',replacement,ranges:matches.map(target=>({
          paragraphId:target.paragraphId,startOffset:target.start,endOffset:target.end,expected:target.word,
        }))}},{before,after});
      },
      () => {
        if (previous) place(previous,true);
      }, mode, mode ? previous : undefined);
  }
  function wordSuggestionTarget() {
    const range = selection();
    if (!range || range.joins) return undefined;
    const candidate = wordProofingRange(text(wordTarget.paragraph?.text), range.startOffset, range.endOffset);
    return candidate ? { paragraphId: range.paragraphId, ...candidate } : undefined;
  }
  // The dictionary result belongs to the displayed revision. Keep an
  // ownership flag only while this exact, non-nested menu is open.
  let wordSuggestionsOpen = false;
  function refreshIgnored() {
    if (ignored.count) ignoredSpellings.set(tab,ignored);
    else ignoredSpellings.delete(tab);
    wordSpelling?.refresh();
  }
  function spellingIgnoreActions(candidate:WordSpellingTarget,language:string,disabled:boolean):MenuAction[] {
    const ignore=(scope:'once'|'all'|'clear')=>{
      if (scope==='clear') ignored.clear();
      else if (scope==='once') ignored.once(language,candidate);
      else ignored.all(language,candidate.word);
      refreshIgnored();
    };
    return [
      { label:local(['忽略一次','Ignore once']), separated:true,disabled,run:()=>ignore('once') },
      { label:local(['全文忽略','Ignore all in document']),disabled,run:()=>ignore('all') },
      { label:local(['恢复本文档拼写检查','Reset ignored words in this document']),disabled:!ignored.count,run:()=>ignore('clear') },
    ];
  }
  function spellingMenu(candidate: WordSpellingTarget, paragraph: Parameters<typeof wordProofingLocale>[0]): MenuAction[] {
    const language = wordProofingLanguage(wordProofingLocale(paragraph, candidate.start, defaultWordLocale()));
    if (missingDictionary(language)) return [{ label:dictionaryNotice(language), disabled:true, run:()=>{} }];
    const choices = wordSpelling?.choices(candidate);
    return choices ? [{ label:local(['拼写建议','Spelling suggestions']), icon:'spell-check', run:()=>{},
      children:[
        ...choices.map(replacement => ({ label:replacement, run:()=>app.act(()=>replaceWordSuggestion(candidate,replacement)) })),
        ...spellingIgnoreActions(candidate,language,false),
      ] }] : [];
  }
  async function showWordSuggestions(anchor: HTMLElement): Promise<void> {
    const candidate = wordSuggestionTarget();
    if (!candidate) return;
    const language = wordProofingLanguage(wordProofingLocale(wordTarget.paragraph, candidate.start, defaultWordLocale()));
    const location=anchor.getBoundingClientRect();
    const revision=context.document?.revision;
    await loadDictionaries();
    const missing=missingDictionary(language);
    const offline=!window.mokrew?.wordSuggestions || (window.mokrew.wordDictionaries && !dictionaryTags);
    const choices = missing || offline ? [] : wordSpelling?.choices(candidate)
      ?? await window.mokrew?.wordSuggestions?.(candidate.word, language) ?? [];
    const current = wordSuggestionTarget();
    if (lifetime.aborted || revision!==context.document?.revision || current?.paragraphId !== candidate.paragraphId
      || current.start !== candidate.start || current.word !== candidate.word) return;
    const reason=offline ? local(['本机拼写服务不可用','Local spell checker unavailable']) :
      missing ? dictionaryNotice(language) :
      local(['没有拼写建议','No spelling suggestions']);
    app.popups.menu(location,[
      ...(choices.length ? choices.map(replacement => ({
        label: replacement, run: () => app.act(() => replaceWordSuggestion(candidate,replacement)),
      })) : [{label:reason,disabled:true,run:()=>{}}]),
      { label:ignored.dictionary(language).has(candidate.word.normalize('NFC'))
        ? local(['从自定义词典移除','Remove from custom dictionary']) : local(['添加到词典','Add to dictionary']),
        run:()=>ignored.update(language,candidate.word,!ignored.dictionary(language).has(candidate.word.normalize('NFC'))) },
      ...spellingIgnoreActions(candidate,language,!!offline||missing),
      { label:local(['校对语言','Proofing language'])+' · '+language, separated:true,run:()=>wordLanguage.click() },
      { label:local(['自动更正','AutoCorrect'])+' · '+language,run:()=>openWordAutoCorrect(app,anchor,language) },
    ],{ caption:candidate.word+' · '+language, onClose:()=>{wordSuggestionsOpen=false} });
    wordSuggestionsOpen=true;
  }
  function replaceWordSuggestion(candidate: WordSpellingTarget, replacement: string) {
    const before = wordParagraphSelection(candidate.paragraphId, candidate.start, candidate.end);
    const after = wordParagraphSelection(candidate.paragraphId, candidate.start, candidate.start + replacement.length);
    return context.write({ command: {
      kind: 'word.replaceFoundRanges', ranges: [{ paragraphId: candidate.paragraphId,
        startOffset: candidate.start, endOffset: candidate.end, expected: candidate.word }], replacement,
    } }, { before, after });
  }
  function chooseWordLanguage(anchor:HTMLElement) {
    const paragraph = wordTarget.paragraph;
    const id = text(paragraph?.id);
    const selection=wordTarget.revisionRange,revision=context.document?.revision;
    if (!id || !wordEditable() || input.composing ||
        selection && selection.start.paragraphId!==selection.end.paragraphId) return;
    const length = text(paragraph?.text).length;
    const start = wordTarget.start ?? 0;
    const end = wordTarget.end ?? length;
    const before=currentWordRange();
    app.form(anchor, [{ id: 'locale', label: local(['语言标签', 'Language tag']),
      value: selectedWordLocale() }], ({ locale }) => {
      if(lifetime.aborted||!wordEditable()||context.document?.revision!==revision)
        throw new Error(local(['文稿已更改，请重新选择文字。','Document changed. Select the text again.']));
      return context.write({command:{
        kind:'word.setRunFormat',paragraphId:id,startOffset:start===end?0:start,
        endOffset:start===end?length:end, format:optionalField("language",locale?.trim()),
      }},before?{before,after:before}:undefined);
    });
  }
  const wordLanguage=button(local(['校对语言', 'Proofing language']),
    event=>{if(event.currentTarget instanceof HTMLElement)chooseWordLanguage(event.currentTarget)},undefined,'word-proofing-status');
  function syncWordLanguage(): void {
    wordLanguage.hidden = context.document?.format !== 'docx';
    if (wordLanguage.hidden) return;
    const current = selectedWordLocale();
    const range=wordTarget.revisionRange;
    wordLanguage.disabled = !wordEditable() || !text(wordTarget.paragraph?.text)
      || !!range&&range.start.paragraphId!==range.end.paragraphId;
    wordLanguage.textContent = current || local(['校对语言', 'Proofing language']);
  }

  function mount(signal: AbortSignal) {
    void loadDictionaries();
    const flags = obj(obj(context.model.settings).flags);
    wordSpelling = mountWordSpelling(context.documentRoot, signal,
      id => context.paragraphs.wordNodes.get(id), defaultWordLocale, cache, flags, ignored, live, missingDictionary);
    signal.addEventListener('abort', () => { wordSpelling = undefined }, { once: true });
  }
  return {
    live, mount, checkPanel, control: wordLanguage, sync: syncWordLanguage, language: chooseWordLanguage, scan: scanWordSpelling,
    get active() { return wordSpelling },
    get suggestionsOpen() { return wordSuggestionsOpen },
    get canSuggest() { return !!wordSuggestionTarget() },
    suggest: showWordSuggestions, spellingMenu, replace: replaceWordSuggestion,
    configure: (anchor: HTMLElement) => openWordAutoCorrect(app, anchor, selectedWordLocale()),
    correct(block: Parameters<typeof wordProofingLocale>[0], editor: Parameters<typeof correctWordOnInput>[1],
        event: Parameters<typeof correctWordOnInput>[2]) {
      correctWordOnInput(app, editor, event, offset => wordProofingLocale(block, offset, defaultWordLocale()));
    },
  };
}
