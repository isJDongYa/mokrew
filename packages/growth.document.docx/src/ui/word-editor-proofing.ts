import { object as obj, stringValue as text } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { button } from '@mokrew/workbench/ui/elements';
import type { Tab } from '@mokrew/workbench/workbench';
import type { WordEditingContext } from './word-editing.js';
import type { createWordClipboard } from './word-clipboard-editing.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import { openWordSpelling, wordSpellingIgnores, wordLiveSpelling, mountWordSpelling,
  openWordAutoCorrect, wordProofingLanguage, wordProofingLocale, wordProofingRange, correctWordOnInput } from './word-proofing.js';

const ignoredSpellings = new WeakMap<Tab, ReturnType<typeof wordSpellingIgnores>>();

export function createWordProofing(context: WordEditingContext, selection: ReturnType<typeof createWordClipboard>['selection'], input: { readonly composing: boolean }) {
  const { app, lifetime, tab, wordTarget, wordEditable, currentWordRange, place } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  const ignored = ignoredSpellings.get(tab) ?? wordSpellingIgnores(app);
  const cache = new Map<string, string[] | null>();
  let dictionaries: Promise<string[]> | undefined;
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
  function scanWordSpelling(anchor: HTMLElement): void {
    if (context.document?.format !== 'docx' || !wordEditable() || input.composing
      || obj(obj(context.model.settings).documentProtection).enforcement || !window.mokrew?.checkSpelling) return;
    const previous = currentWordRange();
    const revision = context.document.revision;
    const valid = () => !lifetime.aborted && wordEditable() && context.document?.revision === revision;
    openWordSpelling(app, anchor, context.model, ignored, () => wordSpelling?.refresh(), valid,
      target => place(wordParagraphSelection(target.paragraphId,target.start,target.end), true),
      async (matches, replacement) => {
        if (!valid() || !matches.length) return;
        const first=matches[0]!;
        const before=wordParagraphSelection(first.paragraphId,first.start,first.end);
        const after=wordParagraphSelection(first.paragraphId,first.start,first.start+replacement.length);
        await context.write({command:{kind:'word.replaceFoundRanges',replacement,ranges:matches.map(target=>({
          paragraphId:target.paragraphId,startOffset:target.start,endOffset:target.end,expected:target.word,
        }))}},{before,after});
      },
      () => {
        if (previous) place(previous,true);
      });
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
  async function showWordSuggestions(anchor: HTMLElement): Promise<void> {
    const candidate = wordSuggestionTarget();
    if (!candidate) return;
    const language = wordProofingLanguage(wordProofingLocale(wordTarget.paragraph, candidate.start, defaultWordLocale()));
    const location=anchor.getBoundingClientRect();
    const revision=context.document?.revision;
    const languages=await (dictionaries ??= window.mokrew?.wordDictionaries?.())?.catch(()=>{ dictionaries=undefined; return undefined });
    const base=language.split('-')[0]!.toLowerCase();
    const missing=languages && !languages.some(tag=>tag.split('-')[0]?.toLowerCase()===base);
    const offline=!window.mokrew?.wordSuggestions || (window.mokrew.wordDictionaries && !languages);
    const choices = missing || offline ? [] : wordSpelling?.choices(candidate)
      ?? await window.mokrew?.wordSuggestions?.(candidate.word, language) ?? [];
    const current = wordSuggestionTarget();
    if (lifetime.aborted || revision!==context.document?.revision || current?.paragraphId !== candidate.paragraphId
      || current.start !== candidate.start || current.word !== candidate.word) return;
    const reason=offline ? local(['本机拼写服务不可用','Local spell checker unavailable']) :
      missing ? local(['本机没有此语言的词典','No local dictionary for this language'])+' · '+language :
      local(['没有拼写建议','No spelling suggestions']);
    const ignore=(scope:'once'|'all'|'clear')=>{
      if (scope==='clear') ignored.clear();
      else if (scope==='once') ignored.once(language,candidate);
      else ignored.all(language,candidate.word);
      if (ignored.count) ignoredSpellings.set(tab,ignored);
      else ignoredSpellings.delete(tab);
      wordSpelling?.refresh();
    };
    app.popups.menu(location,[
      ...(choices.length ? choices.map(replacement => ({
        label: replacement, run: () => app.act(() => replaceWordSuggestion(candidate,replacement)),
      })) : [{label:reason,disabled:true,run:()=>{}}]),
      { label:ignored.dictionary(language).has(candidate.word.normalize('NFC'))
        ? local(['从自定义词典移除','Remove from custom dictionary']) : local(['添加到词典','Add to dictionary']),
        run:()=>ignored.update(language,candidate.word,!ignored.dictionary(language).has(candidate.word.normalize('NFC'))) },
      { label:local(['忽略一次','Ignore once']), separated:true,disabled:!!offline||!!missing,run:()=>ignore('once') },
      { label:local(['全文忽略','Ignore all in document']),disabled:!!offline||!!missing,run:()=>ignore('all') },
      { label:local(['恢复本文档拼写检查','Reset ignored words in this document']),disabled:!ignored.count,run:()=>ignore('clear') },
      { label:local(['校对语言','Proofing language'])+' · '+language, separated:true,run:()=>wordLanguage.click() },
      { label:local(['自动更正','AutoCorrect'])+' · '+language,run:()=>openWordAutoCorrect(app,anchor,language) },
    ],{ caption:candidate.word+' · '+language, onClose:()=>{wordSuggestionsOpen=false} });
    wordSuggestionsOpen=true;
  }
  function replaceWordSuggestion(candidate: { paragraphId: string; start: number; end: number; word: string }, replacement: string) {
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
        endOffset:start===end?length:end, format:{language:locale?.trim()},
      }},before?{before,after:before}:undefined);
    });
  }
  const wordLanguage=button(local(['校对语言', 'Proofing language']),
    event=>chooseWordLanguage(event.currentTarget as HTMLElement),undefined,'word-proofing-status');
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
    const flags = obj(obj(context.model.settings).flags);
    wordSpelling = mountWordSpelling(context.documentRoot, signal,
      id => context.paragraphs.wordNodes.get(id), defaultWordLocale, cache, flags, ignored, live);
    signal.addEventListener('abort', () => { wordSpelling = undefined }, { once: true });
  }
  return {
    live, mount, control: wordLanguage, sync: syncWordLanguage, language: chooseWordLanguage, scan: scanWordSpelling,
    get active() { return wordSpelling },
    get suggestionsOpen() { return wordSuggestionsOpen },
    get canSuggest() { return !!wordSuggestionTarget() },
    suggest: showWordSuggestions, replace: replaceWordSuggestion,
    configure: (anchor: HTMLElement) => openWordAutoCorrect(app, anchor, selectedWordLocale()),
    correct(block: Parameters<typeof wordProofingLocale>[0], editor: Parameters<typeof correctWordOnInput>[1],
        event: Parameters<typeof correctWordOnInput>[2]) {
      correctWordOnInput(app, editor, event, offset => wordProofingLocale(block, offset, defaultWordLocale()));
    },
  };
}
