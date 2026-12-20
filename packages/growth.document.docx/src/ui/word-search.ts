import { selectMatch } from '@mokrew/document/ui/document-search';
import { numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordSelection } from './word-workbench.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { wordPageWindow } from './word-page-window.js';
import { findWordText, revealWordOutline } from './word-reading-tools.js';
import { openWordAdvancedFind, wordFindFormatting, wordFindMatches, type WordFindGroup, type WordFindHit, type WordFindState } from './word-advanced-find.js';
import { isWordTextEditable, wordRangePermission } from './word-format-controls.js';
import { wordGoToPanel, type WordLocation } from './word-go-to.js';
import { wordFragmentEnd, wordSourceOffset, wordTextPoint } from './word/render/word-paragraph-flow.js';

type SearchCursor = Pick<Range, 'endContainer' | 'endOffset'> & {
  word?:{page:number; paragraph:string; offset:number};
};

interface WordSearchHost {
  app: Workbench;
  host: HTMLElement;
  documentRoot: HTMLElement;
  signal: AbortSignal;
  tools: OfficeTools;
  wordTarget: WordSelection;
  wordNodes: ReadonlyMap<string,Fields>;
  word(): Fields;
  revision(): number | undefined;
  editingStory(): object | undefined;
  navigationFind(): WordFindState | undefined;
  refreshNavigation(): void;
  wordEditable(): boolean;
  currentWordRange(): WordHistorySelection | undefined;
  place(range: WordHistorySelection): void;
  stream(): ReturnType<typeof wordPageWindow> | undefined;
  page(): number;
  papers(): HTMLElement[];
  openPage(page:number): void;
  selectComment(id:string): void;
  visibleWordAnchor(rect:DOMRect): DOMRect | undefined;
  found(text:string): void;
  edit(command: Fields): Promise<void>;
}

export function createWordSearch(context:WordSearchHost) {
  const { app, host, documentRoot, signal, tools, wordTarget, wordNodes, wordEditable,
    currentWordRange, openPage, visibleWordAnchor } = context;
  const local = (caption:Caption) => officeLabel(app, caption);
  const caret = (paragraphId:string,offset:number) => {
    context.place({ start: { paragraphId, offset }, end: { paragraphId, offset } });
  };
  let wordSearchHighlight: Highlight | undefined;
  let wordSearchMatches: Highlight | undefined;
  let wordSearchHits: WordFindHit[] = [];
  let wordSearchFrame = 0;
  let wordSearchDialog: HTMLDialogElement | undefined;
  let wordLastFind: WordFindState | undefined;
  const wordLocations = new Map<string,string>();
  // A result temporarily takes the paper selection. Keep the user's original search
  // bounds and start position when switching between the two search surfaces.
  let navOrigin: { revision: number; range?: WordHistorySelection; story?: typeof wordFindStory; format?: Fields } | undefined;
  let wordFindStory: { name: string; page: string; note?: string } | undefined;
  let lastMatch: SearchCursor | undefined;
  let lastQuery = '';

  const wordFindOutline = element('div', 'word-find-outline');
  wordFindOutline.setAttribute('aria-hidden', 'true');
  wordFindOutline.contentEditable = 'false';
  function locateWordFindEnd({ source, offset }: WordFindHit['first'], end: boolean): HTMLElement | undefined {
    return source.nodes.find(node => offset < wordFragmentEnd(node) || end && offset === wordFragmentEnd(node)) ?? source.nodes.at(-1);
  }
  function wordFindRange(hit: WordFindHit): Range | undefined {
    const start = locateWordFindEnd(hit.first, false);
    const end = locateWordFindEnd(hit.last, true);
    if (!start || !end || !documentRoot.contains(start) || !documentRoot.contains(end)) return;
    const a = wordTextPoint(start, hit.first.offset);
    const b = wordTextPoint(end, hit.last.offset);
    const range = window.document.createRange();
    range.setStart(a.node, a.offset);
    range.setEnd(b.node, b.offset);
    return range;
  }
  function refreshWordSearch(): void {
    if (wordSearchFrame || (!wordSearchHits.length && !wordSearchHighlight)) return;
    wordSearchFrame = requestAnimationFrame(() => {
      wordSearchFrame = 0;
      if (wordSearchHits.length && (!wordSearchMatches || context.stream()?.windowed)) {
        const matches = new Highlight();
        for (const hit of wordSearchHits) {
          const range = wordFindRange(hit);
          if (range) matches.add(range);
        }
        CSS.highlights.set('echo-word-find-all', wordSearchMatches = matches);
      }
      const range = wordSearchHighlight?.values().next().value;
      if (!(range instanceof Range) || !documentRoot.contains(range.commonAncestorContainer)) { wordFindOutline.remove(); return }
      const parts = [...range.getClientRects()].filter(box => box.width > 1 && box.height > 1)
        .flatMap(box => {
          const clipped = visibleWordAnchor(box);
          if (!clipped?.width) return [];
          const part = element('span');
          Object.assign(part.style, { left: clipped.left + 'px', top: clipped.top + 'px',
            width: clipped.width + 'px', height: clipped.height + 'px' });
          return [part];
        });
      wordFindOutline.replaceChildren(...parts);
      if (parts.length) {
        if (!wordFindOutline.isConnected) documentRoot.append(wordFindOutline);
      } else wordFindOutline.remove();
    });
  }
  function selectWordSearchRange(range: Range): void {
    CSS.highlights.set('echo-word-find', wordSearchHighlight = new Highlight(range));
    refreshWordSearch();
  }
  documentRoot.addEventListener('scroll', refreshWordSearch, { signal, passive: true });
  window.addEventListener('resize', refreshWordSearch, { signal });
  function clearWordSearch(): void {
    if (wordSearchHighlight && CSS.highlights.get('echo-word-find') === wordSearchHighlight) CSS.highlights.delete('echo-word-find');
    if (wordSearchMatches && CSS.highlights.get('echo-word-find-all') === wordSearchMatches) CSS.highlights.delete('echo-word-find-all');
    wordSearchHighlight = undefined;
    wordSearchMatches = undefined;
    wordSearchHits = [];
    window.cancelAnimationFrame(wordSearchFrame);
    wordSearchFrame = 0;
    wordFindOutline.remove();
  }
  function dismissWordSearch(keepSelection = false): void {
    const hit = wordSearchHighlight?.values().next().value;
    const selection = window.getSelection();
    if (!keepSelection && hit && selection?.rangeCount) {
      const range = selection.getRangeAt(0);
      if (range.startContainer === hit.startContainer && range.startOffset === hit.startOffset
        && range.endContainer === hit.endContainer && range.endOffset === hit.endOffset) selection.collapseToEnd();
    }
    clearWordSearch();
    lastMatch = undefined;
    lastQuery = '';
    context.found('');
  }
  function findWordPage(query: string, previous?: SearchCursor): Range | undefined {
    const stream = context.stream();
    const roots=stream?.roots(true) ?? [documentRoot];
    if(previous?.word && !previous.endContainer.isConnected){
      const {page,paragraph,offset}=previous.word;
      const source=roots[page-1]?.querySelector<HTMLElement>('p[data-paragraph="'+CSS.escape(paragraph)+'"]');
      if(source){
        const point=wordTextPoint(source,offset);
        previous={endContainer:point.node,endOffset:point.offset};
      }
    }
    return findWordText(roots, query, previous, paragraph => {
      const page = stream?.pageOf(paragraph) ?? number(Number(paragraph.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage));
      if (page) openPage(page);
      revealWordOutline(paragraph, documentRoot);
    });
  }
  function next(query:string) {
    const range = findWordPage(query, lastQuery === query ? lastMatch : undefined);
    lastQuery = query;
    lastMatch = range && { endContainer: range.endContainer, endOffset: range.endOffset };
    const stream = context.stream();
    if(stream?.windowed && lastMatch){
      const p=lastMatch.endContainer.parentElement?.closest<HTMLElement>('p[data-paragraph]');
      const page=stream.pageOf(p);
      if(page && p?.dataset.paragraph)lastMatch.word={page,paragraph:p.dataset.paragraph,
        offset:wordSourceOffset(p,{node:lastMatch.endContainer,offset:lastMatch.endOffset})};
    }
    context.found(range?.toString() ?? '');
    clearWordSearch();
    if (range) {
      selectWordSearchRange(range);
      selectMatch(range);
    } else app.alert(app.tr('noMatch'));
  }
  const wordFindRuns = (paragraph?: Fields) => list(paragraph?.runs).map(run => ({ text: text(run.text), format: { ...run, ...obj(run.style) } }));
  function captureWordFindStory(target: EventTarget | null): void {
    if (!(target instanceof Element) || !documentRoot.contains(target)) return;
    const story = target.closest<HTMLElement>('.word-page-story, .word-note-entry');
    const page = story?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage;
    const note = story?.querySelector<HTMLElement>('[data-word-note-back]')?.dataset.wordNoteBack;
    wordFindStory = story && page ? {
      name: note?.split(':', 1)[0] || story.dataset.wordStory || (story.tagName === 'HEADER' ? 'header' : 'footer'), page, note,
    } : undefined;
  }
  documentRoot.addEventListener('pointerdown', event => {
    navOrigin = undefined;
    captureWordFindStory(event.target);
  }, { signal });
  // A keyboard or assistive selection can move from a header into body
  // text without generating a pointerdown or moving focus outside the paper.
  function syncWordSearchSelection() {
    const selected = window.getSelection();
    const parent = selected?.focusNode?.parentElement;
    if (selected && !selected.isCollapsed && parent && documentRoot.contains(parent)) {
      captureWordFindStory(parent);
      navOrigin = undefined;
    }
  }
  function searchOrigin() {
    const revision = context.revision() ?? -1;
    if (navOrigin?.revision !== revision) navOrigin = {
      revision, range: currentWordRange(), story: wordFindStory,
      format: wordFindFormatting(wordFindRuns(wordTarget.paragraph), wordTarget.start ?? 0, wordTarget.end ?? 0),
    };
    return navOrigin;
  }
  documentRoot.addEventListener('focusin', event => {
    if (event.target !== documentRoot) captureWordFindStory(event.target);
  }, { signal });
  function wordSearchSource(state?: WordFindState,live=false): Parameters<typeof openWordAdvancedFind>[3] {
    const origin = live ? undefined : state && state === context.navigationFind() ? searchOrigin()
      : { range:currentWordRange(), story:wordFindStory,
        format:wordFindFormatting(wordFindRuns(wordTarget.paragraph),wordTarget.start??0,wordTarget.end??0) };
    const capturedSelection = origin ? origin.range : currentWordRange();
    const storyName = (selectedStory: typeof wordFindStory) => selectedStory?.name === 'header' ? local(['页眉','Header']) : selectedStory?.name === 'footer'
      ? local(['页脚','Footer']) : selectedStory?.name === 'footnote' ? local(['脚注','Footnote'])
      : selectedStory?.name === 'endnote' ? local(['尾注','Endnote']) : local(['正文','Main text']);
    const selectedFormat = origin ? origin.format : wordFindFormatting(wordFindRuns(wordTarget.paragraph), wordTarget.start ?? 0, wordTarget.end ?? 0);
    return {
      revision:()=>context.revision() ?? -1,
      state, hasSelection: Boolean(capturedSelection && (capturedSelection.start.paragraphId !== capturedSelection.end.paragraphId || capturedSelection.start.offset !== capturedSelection.end.offset)),
      story: storyName(origin ? origin.story : wordFindStory),
      format: selectedFormat,
      search(query, currentStory, options) {
        const position = live ? searchOrigin() : origin;
        const selectedStory = position ? position.story : wordFindStory;
        const storyCaption = storyName(selectedStory);
        const groups: WordFindGroup[] = [];
        if ((currentStory || options.selection) && selectedStory) {
          const page = '.office-page[data-document-page="' + CSS.escape(selectedStory.page) + '"]';
          const story = selectedStory.note
            ? '.word-note-entry:has([data-word-note-back="' + CSS.escape(selectedStory.note) + '"])'
            : page + ' .word-page-story[data-word-story="' + CSS.escape(selectedStory.name) + '"]';
          const paragraphs = [...documentRoot.querySelectorAll<HTMLElement>(story + ' p')].map(node => ({
            nodes: [node], id: node.dataset.paragraph, text: node.textContent || '', runs:wordFindRuns(wordNodes.get(node.dataset.paragraph ?? '')),
          }));
          groups.push({ story: storyCaption, paragraphs });
        } else {
          let lastContainer = '';
          const rendered = new Map<string, WordFindGroup['paragraphs'][number]>();
          for (const root of context.stream()?.roots(true) ?? [documentRoot]) for (const node of root.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
            if (node.closest('[data-word-repeated-header], .word-page-story, .word-page-notes')) continue;
            const id = node.dataset.paragraph!;
            const retained = rendered.get(id);
            if (retained) { retained.nodes.push(node); continue }
            const model = wordNodes.get(id);
            if (!model) continue;
            const container = node.closest<HTMLElement>('[data-word-cell]')?.dataset.wordCell || 'body';
            if (container !== lastContainer) {
              lastContainer = container;
              groups.push({ story: local(['正文','Main text']), paragraphs: [] });
            }
            const runs = wordFindRuns(model);
            const paragraph = { id, text: text(model.text), nodes: [node], runs,
              editable: wordEditable() && context.word().trackChanges !== true && isWordTextEditable(list(model.runs)) };
            rendered.set(id, paragraph);
            groups.at(-1)!.paragraphs.push(paragraph);
          }
        }
        clearWordSearch();
        let matches = wordFindMatches(groups, query, options);
        const selection = position ? position.range : capturedSelection;
        if (options.selection && !selection) matches = [];
        const order = new Map(groups.flatMap(group=>group.paragraphs).map((p,i)=>[p.id,i]));
        const protection = obj(obj(context.word().settings).documentProtection);
        if (protection.enforcement === true) {
          const permitted = wordRangePermission(context.word());
          for (const hit of matches) {
            const r=hit.replace;
            if (r && !permitted?.(r.paragraphId,r.startOffset,r.endOffset)) delete hit.replace;
          }
        }
        let wrapAt=-1;
        if (selection) {
          const begin = order.get(selection.start.paragraphId), end = order.get(selection.end.paragraphId);
          if (options.selection) matches = matches.filter(hit=>{
            const a = order.get(hit.first.source.id)!, b = order.get(hit.last.source.id)!;
            return begin !== undefined && end !== undefined && (a > begin || a === begin && hit.first.offset >= selection.start.offset)
              && (b < end || b === end && hit.last.offset <= selection.end.offset);
          });
          if (state && state.direction !== 'all') {
            const focus = selection.backward ? selection.start : selection.end;
            const at = order.get(focus.paragraphId);
            if (at !== undefined) {
              const up=state.direction==='up';
              const split = matches.findIndex(hit=>{
                const point=up?hit.last:hit.first;
                const n=order.get(point.source.id);
                return n!==undefined && (n>at || n===at && (up?point.offset>focus.offset:point.offset>=focus.offset));
              });
              const count=split<0?matches.length:split;
              wrapAt=up?count:matches.length-count;
              if (split > 0) matches = [...matches.slice(split),...matches.slice(0,split)];
            }
          }
        }
        if (state?.direction === 'up') matches.reverse();
        wordSearchHits = matches;
        refreshWordSearch();
        return { revision: context.revision() ?? -1, matches, wrapAt };
      },
      clear: clearWordSearch,
      select(hit: WordFindHit) {
        const start = locateWordFindEnd(hit.first, false);
        const end = locateWordFindEnd(hit.last, true);
        const page = start && (context.stream()?.pageOf(start) ?? Number(start.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage));
        const last = end && context.stream()?.pageOf(end);
        if (page) {
          context.stream()?.holdRange(page, last || page);
          openPage(page);
        }
        const range = wordFindRange(hit);
        if (!range) return;
        selectWordSearchRange(range);
        selectMatch(range);
      },
      async replace(revision, ranges, replacement) {
        if (context.revision() !== revision || !wordEditable()) {
          throw new Error(local(['文档已更改，请重新预览。', 'The document changed. Preview the replacements again.']));
        }
        const protection = obj(obj(context.word().settings).documentProtection);
        if (protection.enforcement === true && protection.edit === 'readOnly') {
          // Let the normal range guard validate every write. Apply right to left within
          // each paragraph so earlier matches keep their original UTF-16 offsets.
          const commands = [...ranges].sort((a,b)=>b.endOffset-a.endOffset).map(r=>{
            if (text(wordNodes.get(r.paragraphId)?.text).slice(r.startOffset,r.endOffset)!==r.expected)
              throw new Error(local(['原文已变更，请重新预览。','Preview the changed text again.']));
            return {kind:'word.editTextSelection',paragraphId:r.paragraphId,startOffset:r.startOffset,endOffset:r.endOffset,text:replacement};
          });
          await context.edit({kind:'document.batch',commands});
          return;
        }
        await context.edit({ kind: 'word.replaceFoundRanges', ranges, replacement });
      },
    };
  }
  function advancedWordSearch(replace: boolean, compact = false, startAtLocation = false): void {
    const originalRevision = context.revision();
    if (originalRevision === undefined || signal.aborted) return;
    wordSearchDialog?.close();
    // The non-modal finder owns its own surface. A retained overflow group
    // would keep a backdrop over the document and the quick access buttons.
    app.popups.closeAll();
    const originalRange = currentWordRange();
    const originalStory = context.editingStory();
    const fromNav = context.navigationFind();
    if (!fromNav) syncWordSearchSelection();
    const state: WordFindState = fromNav ?? (compact && wordLastFind ? {
      ...wordLastFind,index:-1,options:wordLastFind.options && {...wordLastFind.options,format:undefined,selection:false},
      scope:wordFindStory?'current':'main',
    } : {query:'',index:-1,scope:wordFindStory?'current':'main',direction:'all'});
    if (compact && !fromNav) {
      // Opening the ribbon finder on selected text uses the document's spelling,
      // even when the last search matched it case-insensitively.
      if (!startAtLocation && originalRange && !originalRange.collected?.length) {
        const {start,end} = originalRange;
        if (start.paragraphId === end.paragraphId && end.offset > start.offset) {
          const selected = text(wordNodes.get(start.paragraphId)?.text).slice(start.offset,end.offset);
          if (selected.trim() && selected.length <= 1024) state.query = selected;
        }
      }
      wordLastFind=state;
    }
    const source = wordSearchSource(state);
    let replacementRevision: number | undefined;
    let destination: {point:WordLocation; revision:number} | undefined;
    const dialog = openWordAdvancedFind(app, host, replace, {
      ...source,compact,startAtLocation,
      locate:()=>wordGoToPanel(tools,()=>{
        const previous = destination && destination.revision===context.revision() ? destination.point : undefined;
        const point = currentWordRange()?.start;
        return {word:context.word(),pages:context.papers(),current:previous??{
          id:point?.paragraphId??text(wordTarget.paragraph?.id),offset:point?.offset??0,page:context.page(),
        }};
      },target=>{
        const revision = context.revision();
        if (revision === undefined || signal.aborted) return;
        destination={point:target,revision};
        context.stream()?.holdRange(target.page,target.page);
        caret(target.id,target.offset);
        if (target.comment) context.selectComment(target.comment);
      }, wordLocations),
      async replace(revision, ranges, value) {
        await source.replace(revision, ranges, value);
        replacementRevision = context.revision();
      },
    });
    wordSearchDialog = dialog;
    const place = () => {
      if (!dialog.open) return;
      const bodyTop = documentRoot.getBoundingClientRect().top;
      const origin = dialog.offsetParent?.getBoundingClientRect().top ?? 0;
      dialog.style.top = Math.max(8, Math.round(bodyTop - origin) + 6) + 'px';
    };
    const observer = new ResizeObserver(place);
    observer.observe(documentRoot);
    // Native 'close' fires in a later task. Restore the range as soon as
    // close() clears 'open', before a new mouse/keyboard selection can arrive.
    const closed = new MutationObserver(() => {
      if (dialog.open) return;
      closed.disconnect();
      observer.disconnect();
      if (wordSearchDialog !== dialog) return;
      wordSearchDialog = undefined;
      // A command palette opened in the same task owns the next keystroke.
      const focus = window.document.activeElement;
      const moved = focus && !dialog.contains(focus) && !documentRoot.contains(focus) &&
        focus.closest('.overlay-layer,dialog[open],input,textarea,select,[contenteditable=true]');
      // Switching from Replace to Find focuses its input. Rebuild the selected
      // result from the new document offsets, never from the pre-edit DOM.
      const hit = compact && replacementRevision !== undefined && context.revision() === replacementRevision
        ? wordSearchHits[state.index] : undefined;
      dismissWordSearch(Boolean(moved || hit));
      if (moved || signal.aborted) return;
      if (fromNav && context.navigationFind()) context.refreshNavigation();
      else if (context.editingStory() === originalStory) {
        if (hit?.first.source.id && hit.last.source.id) {
          context.place({
            start: {paragraphId:hit.first.source.id,offset:hit.first.offset},
            end: {paragraphId:hit.last.source.id,offset:hit.last.offset},
          });
        } else if (destination && destination.revision === context.revision()) {
          const {id,offset}=destination.point;
          caret(id,offset);
        } else if (context.revision() === originalRevision && originalRange) context.place(originalRange);
      }
    });
    closed.observe(dialog, { attributes:true, attributeFilter:['open'] });
    place();
  }

  signal.addEventListener('abort', () => {
    wordSearchDialog?.close();
    clearWordSearch();
  }, { once:true });
  return {
    next,
    advanced: advancedWordSearch,
    source: (state:WordFindState) => wordSearchSource(state,true),
    get open() { return Boolean(wordSearchDialog?.open); },
    get highlighted() { return Boolean(wordSearchHighlight); },
    close() { wordSearchDialog?.close(); },
    clear: clearWordSearch,
    dismiss: dismissWordSearch,
    invalidate() { lastMatch = undefined; clearWordSearch(); },
    changeStory(region?:HTMLElement) {
      wordSearchDialog?.close();
      navOrigin = undefined;
      wordFindStory = undefined;
      if (region) captureWordFindStory(region);
    },
  };
}
