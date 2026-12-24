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
import { wordFragmentStart } from './word/render/word-paragraph-flow.js';
import type { WordViewportAnchor } from './word-edit-mode.js';
import { wordFontMetricsId } from './word-typography.js';
import { countWordText, countWordParagraph, countWordBody, wordOutlineFlow } from './word-reading-tools.js';
import { createWordPaperReports } from './word-paper-reports.js';
import { initialDocxExtent, docxLayoutProfiles } from '@mokrew/docx-shared/reflow';
import { mountWordPages } from './word-pages.js';
import { wordReadingOrder } from './word-reading-order.js';
import { hiddenWordPaperBlocks, mountWordPaperFolds, wordPaperHeadingRanges } from './word-paper-fold.js';
import { emptyWordBoxFlows, wordTextBoxFlows } from './word-text-box.js';
import { layoutWordTabs } from './word/render/word-tabs.js';
import { paintWordDropCaps } from './word/render/word-typography-layout.js';
import { renderWordPages } from './word-paper-renderer.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import { optionalField, itemAt, object as obj, records as list, stringValue as text, solidColor as color, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { element } from '@mokrew/workbench/ui/elements';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import type { WordPaperFocus } from './word-selection-target.js';
import type { createWordFieldController } from './word-field-controller.js';
import type { createWordOutlineTools } from './word-outline-tools.js';
import type { createWordNavigation } from './word-navigation.js';
import type { createWordPairedView } from './word-paired-view.js';
import { wordPageImage, type createWordBlockRenderer, type WordRender } from './word-block-renderer.js';
import type { WordPageTransfer } from './word/render/word-continuation.js';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';
import type { DocxLayoutProfile } from '@mokrew/docx-shared/reflow';

type PaginationHost = {
  savedWord: string;
  wordFocus: WordPaperFocus;
  wordPageStatus: HTMLElement;
  wordStatusTools: HTMLElement;
  pageTools: HTMLElement;
  readonly layout: 'web' | 'pages' | 'outline';
  readonly fields: ReturnType<typeof createWordFieldController>;
  readonly outline: ReturnType<typeof createWordOutlineTools>;
  readonly blocks: ReturnType<typeof createWordBlockRenderer>;
  readonly nav: ReturnType<typeof createWordNavigation>;
  readonly pair: ReturnType<typeof createWordPairedView>;
  showingMarks(): boolean;
  flushWordRibbon(): void;
  content(): void;
  preserveEquationFocus(): (() => void) | undefined;
  refreshRulers(): void;
  refreshStatus(): void;
  restore(anchor: { id: string; offset: number; top: number }): void;
  wordCountStatus: HTMLElement;
  readonly blockingTool: boolean;
  readonly ribbonPaints: number;
  invalidateText(): void;
  refreshRibbon(sameRun?: boolean): void;
};

export function wordPrintSurface(host: HTMLElement) {
  const surface = element('div', 'document-body office-print-measure');
  surface.style.width = '1640px';
  surface.setAttribute('aria-hidden', 'true');
  host.append(surface);
  return surface;
}

export function createWordPagination(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>, ops: PaginationHost) {
  const { app, documentRoot, wordTarget, wordEditable, currentWordRange, wordSurface, scheduleRibbon, lifetime } = context;
  const { wordNodes } = context.paragraphs;
  const { savedWord, wordFocus, wordPageStatus, wordStatusTools, pageTools, flushWordRibbon, content, wordCountStatus } = ops;
  const { id } = context.scope;
  const local = (caption: Caption) => officeLabel(app, caption);
  const collapsedHeadings = new Set<string>();
  const foldedPaperHeadings = new Set<string>();
  const seededCollapse = new Set<string>();
  let wordPapers: HTMLElement[] = [];
  let webLayout = false;
  const wordReflowCache = {};
  let wordLayoutProfile: DocxLayoutProfile = docxLayoutProfiles.standard;
  let fontEpoch=0,provisionalFontEpoch=0;
  // A measurement made during a load is provisional. Identical advances
  // for a probe string do not prove the same breaks in notes or table rows.
  let measuredDuringFontLoad=false;
  // The first read-only pass may end at an authored page boundary. A jump,
  // printing and idle continuation all consume the same pending pass, once.
  let firstWordPass=true;
  let wordPrefix:{revision:number;pages:number;resume:(reason:'idle'|'jump'|'print',target?:number)=>void}|undefined;
  type ResumePapers={prefix:HTMLElement[];cursor:NonNullable<WordPageTransfer['resume']>;target?:number};
  let resumeCause:'idle'|'jump'|'print'|undefined;
  let wordPage = Math.max(1, Number(localStorage.getItem(savedWord)) || 1);
  // Keep navigation and virtualization anchored to the viewport. In edit mode
  // the caret can be on the next sheet while the previous footer is visible.
  function paintWordPageStatus(): void {
    const label = local(['第 ', 'Page ']) + (wordFocus.page?.index ?? wordPage) + ' / ' +
      (wordPrefix ? local(['排版中，已排 ', 'Paginating, laid out '])+wordPrefix.pages : wordPapers.length);
    if (wordPageStatus.textContent !== label) wordPageStatus.textContent = label;
    ops.refreshStatus();
  }

  let continuation: ResumePapers | undefined;
  const wordReports = createWordPaperReports({
    root: documentRoot,
    revision: () => lifetime.aborted ? undefined : context.document?.revision,
    prefix: () => wordPrefix,
    provisional: () => measuredDuringFontLoad,
    screen: () => wordEditing.typing.events.composing || !documentRoot.isConnected || context.previewing
      ? undefined : { pages: wordPapers, roots: context.targets?.stream?.roots() ?? wordPapers },
    environment: () => ({ review: context.review.mode, layout: ops.layout, marks: ops.showingMarks(),
      fontEpoch, profile: wordLayoutProfile, ...optionalField('typography', context.typography) }),
    readingRange: () => wordEditable() ? undefined : wordSurface.visibleTextRange(),
    send: fields => context.read(fields),
  });
  function updateReadingSelection() {
    if (context.document && !wordEditable()) wordReports.schedule();
  }
  documentRoot.addEventListener('pointerup', updateReadingSelection, { signal: lifetime });
  documentRoot.addEventListener('keyup', updateReadingSelection, { signal: lifetime });

  const refreshWordFontMetrics = () => {
    if (lifetime.aborted || !context.document || !context.typography || !documentRoot.isConnected) return;
    if (wordEditing.typing.events.composing) {
      documentRoot.addEventListener('compositionend',refreshWordFontMetrics,{once:true,signal:lifetime});
      return;
    }
    if (window.document.fonts.status!=='loaded') return;
    const before=wordFontMetricsId(context.typography);
    if (before===wordFontMetricsId(context.typography,true) && !measuredDuringFontLoad) return;
    // Replace a provisional prefix with a fresh prefix at the same revision.
    // Do not promote it to a full layout on a font notification alone.
    if (wordPrefix) firstWordPass=true;
    wordReports.invalidate();
    context.typography.availability.clear();
    fontEpoch++;
    // The page identity always changes. A completed face replacement only
    // invalidates block measurements that declared the changed family.
    if(measuredDuringFontLoad)provisionalFontEpoch++;
    const restore = ops.preserveEquationFocus();
    // Font completion may replace a paper after the original selection was
    // restored. Keep only a live text range owned by this editor.
    const active = documentRoot.ownerDocument.activeElement;
    const live = documentRoot.ownerDocument.getSelection();
    if (!restore && wordEditable() && !wordTarget.cellRange && live?.rangeCount &&
        (active === documentRoot || (active?.matches('[data-word-paper-text]') && documentRoot.contains(active))) &&
        documentRoot.contains(live.anchorNode) && documentRoot.contains(live.focusNode)) {
      wordEditing.edits.selection ??= currentWordRange();
    }
    content();
    restore?.();
    wordReports.schedule();
  };
  window.document.fonts.addEventListener('loadingdone', refreshWordFontMetrics,{signal:lifetime});
  window.addEventListener('focus',refreshWordFontMetrics,{signal:lifetime});

  function renderWordPapers(word: Fields, viewport: HTMLElement, markup: boolean, printing = false, deferredImages = false,
    hiddenBlocks?: ReadonlySet<number>, transfer?:WordPageTransfer,
    peer?: { typography: OfficeTypography; url: (resource: string) => Promise<string> }): HTMLElement[] {
    for (const face of (peer?.typography ?? context.typography)?.faces ?? []) window.document.fonts.add(face);
    const pages = renderWordPages(word, viewport, ops.blocks, {
      markup, printing, deferredImages, ...optionalField('hiddenBlocks', hiddenBlocks), ...optionalField('transfer', transfer), editable: !printing && wordEditable(),
      profile: wordLayoutProfile, ...optionalField('typography', peer?.typography),
      picture: context.images.picture, pictureUrl: peer?.url ?? context.images.url,
      ...(!printing && viewport===documentRoot ? {reflow:{cache:wordReflowCache,
        view:{viewId:id,editable:wordEditable(),markup,reviewMode:context.review.projection,wordLayout:ops.layout,wordFieldCodes:ops.fields.codes,wordIndexMarks:ops.fields.indexMarks,deferredImages,showHidden:ops.showingMarks(),
          pixelRatio:window.devicePixelRatio,locale:navigator.language,workbenchTheme:window.document.documentElement.dataset.theme,
          fontEpoch:provisionalFontEpoch,fontFiles:context.typography?.fontKey,fontFamilies:[...(context.typography?.families??[])]}}} : {}),
    });
    for (const page of pages) addWordPageBackground(page, word, peer?.url);
    return pages;
  }

  function addWordPageBackground(page: HTMLElement, word: Fields, peerUrl?: (resource: string) => Promise<string>): void {
    const background = obj(word.pageBackgroundImage);
    const resource = text(background.resourceId);
    if (!resource) return;
    const surface = background.tile === true ? element('span') : peerUrl ? wordPageImage(resource) : context.images.picture(resource);
    surface.classList.add('word-page-background-image');
    surface.setAttribute('aria-hidden', 'true');
    if (surface instanceof HTMLImageElement) surface.alt = '';
    else void (peerUrl ?? context.images.url)(resource).then(url => {
      surface.style.backgroundImage = 'url(' + JSON.stringify(url) + ')';
    }).catch(() => {});
    page.prepend(surface);
  }

  function mountWebSplit(viewport: HTMLElement, signal: AbortSignal): boolean {
    if (!webLayout || signal.aborted) return false;
    mountWordFlow(viewport, renderWordFlow(context.model, 'web', true), signal);
    return true;
  }

  function mountWordFlow(viewport: HTMLElement, page: HTMLElement, signal: AbortSignal) {
    viewport.append(page);
    let width = 0;
    const observer = new ResizeObserver(([entry]) => {
      if (signal.aborted || !entry || entry.contentRect.width === width) return;
      width = entry.contentRect.width;
      layoutWordTabs(page);
    });
    observer.observe(page);
    signal.addEventListener('abort', () => observer.disconnect(), { once: true });
  }
  function renderWordFlow(word: Fields, mode: 'web' | 'outline', mirror = false): HTMLElement {
    const page = element('article', 'office-page word-flow');
    page.dataset.wordLayout = mode;
    const background = color(word.pageBackground);
    if (background) page.style.backgroundColor = background;
    addWordPageBackground(page, word);
    const render: WordRender = { word, markup: context.review.mode === 'markup', printing: mirror, deferredImages: false, webLayout: mode === 'web',
      floats: new Map<string, import('./word/render/word-floating-layout.js').WordFloatingFrame>(), textBoxFlows: wordTextBoxFlows(list(word.blocks)) };
    const blocks = list(word.blocks).flatMap(block => block.type === 'alt-chunk' && list(block.blocks).length
      ? list(block.blocks).map(child => ({ ...child, wordAltChunkPath: block.partPath })) : [block]);
    if (mode === 'outline') for (const block of blocks) {
      const id = text(block.id);
      if (!id || seededCollapse.has(id) || typeof block.outlineLevel !== 'number') continue;
      seededCollapse.add(id);
      if (obj(block.paragraphFormat).collapsed === true) collapsedHeadings.add(id);
    }
    const painted = ops.blocks(blocks, render);
    const initials = paintWordDropCaps(painted);
    const lines = painted.filter(line => !initials.has(line));
    page.append(mode === 'outline' ? wordOutlineFlow(lines,collapsedHeadings,context.document?.mode==='edit'?{
      label:level=>local(['选中第 '+level+' 级章节','Select level '+level+' chapter']),
      select:(id,body)=>{
        const last=Array.from(body.querySelectorAll<HTMLElement>('p[data-paragraph]')).at(-1);
        const end=last?.dataset.paragraph??id;
        // Keep the focus on the heading so move and level commands still
        // operate on this chapter when its last paragraph is body text.
        context.place({start:{paragraphId:id,offset:0},end:{paragraphId:end,offset:text(wordNodes.get(end)?.text).length},backward:true},true);
        flushWordRibbon();
      },
    }:undefined) : fragmentOf(lines));
    if (!mirror && context.document?.mode==='edit') {
      page.dataset.documentPage='1';
      if (mode==='outline') ops.outline.paint(page);
    }
    for (const type of ['footnote', 'endnote'] as const) {
      const notes = new Map(list(word[type + 's']).map(note => [text(note.id), note]));
      const registered = new Map<string, number>();
      const collection = element('section', 'word-flow-notes');
      collection.setAttribute('aria-label', local(type === 'footnote' ? ['脚注', 'Footnotes'] : ['尾注', 'Endnotes']));
      for (const reference of page.querySelectorAll<HTMLAnchorElement>(`[data-word-note-ref^="${type}:"]`)) {
        const key = reference.dataset.wordNoteRef;
        if(!key)continue;
        const note = notes.get(key.slice(type.length + 1));
        if (!note) continue;
        let index = registered.get(key);
        if (index === undefined) {
          index = registered.size + 1;
          registered.set(key, index);
          const entry = element('div', 'word-note-entry');
          const backlink = element('a', 'word-note-back', String(index));
          backlink.dataset.wordNoteBack = key;
          const contents = element('div', 'word-note-content');
          contents.append(...ops.blocks(list(note.blocks), render, true));
          if (!contents.childNodes.length) contents.append(element('p', '', text(note.text)));
          entry.append(backlink, contents);
          collection.append(entry);
        }
        reference.textContent = String(index);
        reference.setAttribute('href', '#');
      }
      if (collection.childNodes.length) page.append(collection);
    }
    return page;
  }

  function fragmentOf(nodes: HTMLElement[]): DocumentFragment {
    const fragment = window.document.createDocumentFragment();
    fragment.append(...nodes);
    return fragment;
  }

  function mount(signal: AbortSignal, editable: boolean, flowMode?: 'web' | 'outline') {
    const word = context.model;
    webLayout = flowMode === 'web';
    const continued = continuation;
    continuation = undefined;
    wordPapers = [];
    wordPrefix = undefined;
    measuredDuringFontLoad = false;
    const foldRanges = flowMode ? undefined : wordPaperHeadingRanges(word);
    const foldedBlocks = foldRanges && foldedPaperHeadings.size ? hiddenWordPaperBlocks(foldRanges, foldedPaperHeadings) : undefined;
    const initial=firstWordPass && !editable && !flowMode && wordPage===1 && !foldedBlocks;
    const boundary=initial ? initialDocxExtent(word) : undefined;
    firstWordPass=false;
    const limited=boundary===undefined?word:{...word,blocks:list(word.blocks).slice(0,boundary),
      sections:list(word.sections).map(section=>({...section,endBlockIndex:boundary}))};
    const loading = window.document.fonts.status==='loading';
    // A hard break can avoid measuring the tail entirely. A long flowing
    // section has to be measured, but its placement can yield to navigation.
    // Never publish the provisional prefix as a complete page count.
    const yieldFlow=initial && boundary===undefined && !loading && !foldRanges?.size && list(word.blocks).length>=80
      && list(word.sections).length===1 && !list(word.fields).length && !list(word.endnotes).length
      && !list(word.revisions).length && !context.previewing;
    let cursor:WordPageTransfer['resume'];
    const paint=(transfer?:WordPageTransfer)=>renderWordPapers(limited,documentRoot,context.review.mode==='markup',
      false,!editable,foldedBlocks,transfer);
    const layout=()=>{
      if (flowMode) return [renderWordFlow(word,flowMode)];
      if ((!yieldFlow && !continued) || !context.document) return paint();
      const environment=()=>JSON.stringify([ops.layout,context.review.mode,context.review.projection,ops.fields.codes,ops.fields.indexMarks,
        ops.showingMarks(),fontEpoch,wordFontMetricsId(context.typography),navigator.language]);
      const after=continued ? continued.target : 3;
      try {
        const suffix=paint({revision:context.document.revision,environment,
          ...optionalField('resume', continued?.cursor),...optionalField('after', after),pause:true,receive:state=>{ cursor=state }});
        return continued ? [...continued.prefix,...suffix] : suffix;
      } catch(error) {
        if (!continued || obj(error).code!=='docx-checkpoint-stale') throw error;
        // A changed device or font set requires a complete new layout.
        return paint();
      }
    };
    const pages=layout();
    if (resumeCause) {
      if (pages[0]) pages[0].dataset.wordResumed=resumeCause;
      resumeCause=undefined;
    }
    if ((boundary!==undefined || cursor) && context.document) {
      const revision=context.document.revision;
      const resume=(reason:'idle'|'jump'|'print',target?:number)=>{
        if (signal.aborted || lifetime.aborted || context.document?.revision!==revision || wordPrefix?.resume!==resume) return;
        wordPrefix=undefined;
        resumeCause=reason;
        // For parked pages the owner is a detached fragment. Only keep
        // mounted prefix papers when synchronously continuing this view.
        const active=cursor && !context.targets?.stream?.windowed && !measuredDuringFontLoad;
        continuation = active && cursor ? { prefix: pages, cursor, ...optionalField('target', target && target <= 100 ? target : undefined) } : undefined;
        content();
      };
      wordPrefix={revision,pages:pages.length,resume};
      itemAt(pages, 0).dataset.wordLaidOutBlocks=String(boundary??cursor?.state.next.block);
      // A blocked transport must not prevent local navigation.
      const fallback=window.setTimeout(()=>resume('idle'),1000);
      signal.addEventListener('abort',()=>window.clearTimeout(fallback),{once:true});
    }
    if (foldRanges?.size) mountWordPaperFolds(pages, foldRanges, foldedPaperHeadings, local, (heading, node) => {
      if (wordEditing.typing.events.composing || !node.isConnected) return;
      const range = currentWordRange();
      const restoreButton = window.document.activeElement?.matches('[data-word-paper-heading-toggle]');
      ops.restore({ id: heading, offset: 0, top: node.getBoundingClientRect().top - documentRoot.getBoundingClientRect().top });
      if (!foldedPaperHeadings.delete(heading)) foldedPaperHeadings.add(heading);
      content();
      if (restoreButton) {
        documentRoot.querySelector<HTMLElement>('[data-word-paper-heading-toggle="' + CSS.escape(heading) + '"]')?.focus({ preventScroll: true });
      } else if (range) {
        documentRoot.focus({ preventScroll: true });
        if (!context.place(range)) context.place(wordParagraphSelection(heading, 0, 0));
      }
    });
    wordPapers = flowMode ? [] : pages;
    if (!flowMode && (loading || window.document.fonts.status==='loading')) {
      measuredDuringFontLoad=true;
      wordReports.invalidate();
      void window.document.fonts.ready.then(()=>{
        if (!signal.aborted && measuredDuringFontLoad && wordPapers===pages) refreshWordFontMetrics();
      });
    }
    wordReports.schedule();
    wordSurface.mountNotes(pages, word);
    const noteTarget = wordReadingOrder(pages, id, local, wordEditable());
    for (const region of pages.flatMap(page => [...page.querySelectorAll<HTMLElement>('[data-word-story]')])) {
      const header = region.dataset.wordStory === 'header';
      if (!wordEditable()) region.setAttribute('role', header ? 'doc-pageheader' : 'doc-pagefooter');
      region.setAttribute('aria-label', local(wordEditable() ? (header ? ['编辑页眉', 'Edit header'] : ['编辑页脚', 'Edit footer'])
        : (header ? ['页眉', 'Header'] : ['页脚', 'Footer'])));
    }
    const pagesView = !flowMode ? mountWordPages(app, documentRoot, pageTools, pages, {
      initial: wordPage, signal, modeKey: savedWord + ':mode',
      ...optionalField('paperZoomToolbar', editable ? wordStatusTools : undefined),
      papers: pages.map(page => ({
        width: parseFloat(page.style.inlineSize), height: parseFloat(page.style.minBlockSize), ...optionalField('label', page.dataset.pageLabel),
      })),
      select: index => {
        const changed = wordPage !== index;
        wordPage = index;
        localStorage.setItem(savedWord, String(index));
        context.targets?.stream?.select(index);
        ops.nav.select(index);
        // A reveal can dispatch a delayed scroll after paperSelection.selectWord. Only
        // switch back to the reading position when the viewport moves on.
        if (wordFocus.page && (wordFocus.page.scrollTop !== documentRoot.scrollTop
          || wordPapers[wordFocus.page.index - 1]?.closest('[hidden]'))) delete wordFocus.page;
        // Opening a dialog clears the DOM selection, but the caret may still
        // belong to another section on this same page.
        const sectionAtPage = (editable && wordSurface.sectionAt(wordSurface.focusElement())) || (wordFocus.page && wordFocus.section)
          || pages[index - 1]?.dataset.section || undefined;
    if (sectionAtPage!==undefined) wordFocus.section=sectionAtPage;
    else delete wordFocus.section;
        paintWordPageStatus();
        ops.refreshRulers();
        if (changed) scheduleRibbon();
      },
    }) : undefined;
    if (flowMode) {
      wordPageStatus.textContent = local(flowMode === 'web' ? ['网页布局', 'Web layout'] : ['大纲视图', 'Outline view']);
      mountWordFlow(documentRoot, itemAt(pages, 0), signal);
    }
    setWordBodyCount(countWordBody(word));
    ops.pair.setPrimaryPages(pagesView);
    let openPage = pagesView?.jump;
    if (wordPrefix && pagesView) {
      const pending=wordPrefix;
      const jump=(target:number)=>{
        if (target<=pages.length) return pagesView.jump(target);
        pending.resume('jump',target);
        if (signal.aborted) context.openPage(target);
      };
      openPage=jump;
      const indicator=pageTools.querySelector<HTMLElement>('.pdf-total');
      if (indicator) indicator.textContent='/ …';
      const field=pageTools.querySelector<HTMLInputElement>('input[type=number]');
      field?.removeAttribute('max');
      field?.addEventListener('change',event=>{
        if (!(Number(field.value)>pages.length))return;
        event.stopImmediatePropagation();
        jump(Number(field.value));
      },{capture:true,signal});
    }
    return { pages, noteTarget, pagesView, foldedBlocks, openPage };
  }

  let wordBodyWords = 0;
  function setWordBodyCount(count: number, selection = '', whole = false): void {
    wordBodyWords = count;
    const label = selection ? local(['字数 ', 'Words ']) + (whole ? count : countWordText(selection)) + '/' + count
      : local(['正文词数 ', 'Body words ']) + count;
    if (wordCountStatus.textContent !== label) wordCountStatus.textContent = label;
  }

  // The AST remains authoritative. A text-only projection can retain the
  // existing shaped runs when their entire formatting tree still matches.
  // Avoid invalidating layout for every table in a large editable root.
  function patchWordRunText(paragraph:HTMLElement, rendered:HTMLElement):boolean {
    const edits:{node:Text;value:string}[]=[];
    function compare(old:Node,next:Node):boolean {
      if (old instanceof Text && next instanceof Text) {
        if (old.data!==next.data) edits.push({node:old,value:next.data});
        return true;
      }
      if (!(old instanceof HTMLSpanElement && next instanceof HTMLSpanElement) ||
          old.attributes.length!==next.attributes.length || old.childNodes.length!==next.childNodes.length) return false;
      for (const attr of old.attributes) if (next.getAttribute(attr.name)!==attr.value) return false;
      for (let i=0;i<old.childNodes.length;i++) if (!compare(itemAt(old.childNodes, i),itemAt(next.childNodes, i))) return false;
      return true;
    }
    if (paragraph.childNodes.length!==rendered.childNodes.length) return false;
    for (let i=0;i<paragraph.childNodes.length;i++) {
      const child=itemAt(paragraph.childNodes, i);
      if (!(child instanceof HTMLElement && child.classList.contains('word-run')) ||
          !compare(child,itemAt(rendered.childNodes, i)))return false;
    }
    for (const {node,value} of edits) node.data=value;
    return true;
  }
  function repaintWordText(paragraphId: string): boolean {
    const wordTargets = context.targets;
    if (!wordEditable() || !wordTargets || !wordEditing.edits.selection || wordEditing.typing.events.composing
      || ops.pair.paired() || context.inStory || ops.fields.design.active || ops.blockingTool) return false;
    const word = context.model;
    if (word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true
      || list(word.fields).some(field => !ops.fields.isWordPageField(field)) || list(word.comments).length || list(word.revisions).length
      || list(word.bookmarks).some(item => item.startParagraphId === paragraphId || item.endParagraphId === paragraphId)
      || documentRoot.querySelector('[data-word-float-plane], .word-column-guide')) return false;
    const block = list(word.blocks).find(item => item.id === paragraphId);
    const previous = wordNodes.get(paragraphId);
    const matches = wordTargets?.fragments?.get(paragraphId) ??
      documentRoot.querySelectorAll<HTMLElement>('p[data-paragraph="' + CSS.escape(paragraphId) + '"]');
    const paragraph = matches[0];
    const isPlain = (value: Fields | undefined) => value?.type === 'paragraph' && !value.numberingId
      && typeof value.outlineLevel !== 'number' && !value.parentContentControlId && text(value.text)
      && !/[\t\r\n\f\v]/u.test(text(value.text))
      && list(value.runs).every(run => !run.field && !run.break && !run.noteReference && !run.revision && !run.contentControl
        && !run.math && !run.ruby && !run.image && !run.resourceId && !run.href);
    if (!block || !previous || !isPlain(block) || !isPlain(previous) || matches.length !== 1
      || !paragraph?.matches(':is(.office-page, .word-column) > p[data-word-paper-text]')
      || paragraph.querySelector('a, [data-word-inline-length], [data-word-control-run]')
      || paragraph.matches('[data-word-vertical-flow], [data-word-drop-cap], [data-word-continues], [data-word-fragment-start]')) return false;
    const page = paragraph.closest<HTMLElement>('.office-page');
    if (!page || page.hidden) return false;
    const numberOnPaper = Number(page.dataset.documentPage);
    const bounds = paragraph.getBoundingClientRect();
    const width = paragraph.scrollWidth;
    const [rendered] = ops.blocks([{ ...block, wordPageLayout: previous.wordPageLayout }],
      { word, markup: true, printing: false, deferredImages: false, floats: new Map<string, import('./word/render/word-floating-layout.js').WordFloatingFrame>(), textBoxFlows: emptyWordBoxFlows });
    if (!rendered) return false;
    // Keep the existing paragraph node so page, navigation and selection indices still refer to it.
    // Full pagination handles edits that change its footprint or cross a semantic boundary.
    if (paragraph.lang !== rendered.lang) paragraph.lang = rendered.lang;
    if (paragraph.style.lineBreak !== rendered.style.lineBreak) paragraph.style.lineBreak = rendered.style.lineBreak;
    if (paragraph.style.overflowWrap !== rendered.style.overflowWrap) paragraph.style.overflowWrap = rendered.style.overflowWrap;
    const reusedRun = patchWordRunText(paragraph,rendered);
    if (!reusedRun) paragraph.replaceChildren(...rendered.childNodes);
    const sameWordRun = reusedRun && list(block.runs).length===1 && paragraphId===wordTarget.paragraph?.id
      && wordTarget.start===wordTarget.end && !wordTarget.listRange && !wordTarget.cellRange
      && wordEditing.edits.selection.start.paragraphId===wordEditing.edits.selection.end.paragraphId
      && wordEditing.edits.selection.start.offset===wordEditing.edits.selection.end.offset;
    const measured = paragraph.getBoundingClientRect();
    if (measured.height !== bounds.height || measured.width !== bounds.width || paragraph.scrollWidth > width) return false;

    ops.invalidateText();
    setWordBodyCount(wordBodyWords + countWordParagraph(block) - countWordParagraph(previous));
    ops.nav.invalidate(numberOnPaper);
    wordEditing.proofing.active?.refresh();
    const paints = ops.ribbonPaints;
    wordTargets.place(wordEditing.edits.selection, true);
    wordReports.schedule();
    wordEditing.edits.selection = undefined;
    if (ops.ribbonPaints === paints) ops.refreshRibbon(sameWordRun);
    return true;
  }

  function wordViewportAnchor(): WordViewportAnchor | undefined {
    const viewport = documentRoot.getBoundingClientRect();
    for (const paragraph of documentRoot.querySelectorAll<HTMLElement>('[data-paragraph]')) {
      if (paragraph.closest('[hidden], [data-word-repeated-header], .word-page-story, .word-page-notes')) continue;
      const box = paragraph.getBoundingClientRect();
      if (!box.height || box.bottom <= viewport.top + 8 || box.top >= viewport.bottom) continue;
      const id = paragraph.dataset.paragraph;
      if (id) return { id, offset: wordFragmentStart(paragraph), top: box.top - viewport.top };
    }
    return undefined;
  }

  return {
    anchor: wordViewportAnchor, repaintWordText,
    updateCount: (selection: string, whole: boolean) => setWordBodyCount(wordBodyWords, selection, whole),
    mount, mountWebSplit, renderWordPapers, paintWordPageStatus, reports: wordReports,
    get pages() { return wordPapers },
    get page() { return wordPage },
    get prefix() { return wordPrefix },
    get folded() { return foldedPaperHeadings.size > 0 },
    get profile() { return wordLayoutProfile },
    get desktopBreaks() { return wordLayoutProfile === docxLayoutProfiles.desktop },
    toggleBreaks() {
      wordReports.invalidate();
      wordLayoutProfile = wordLayoutProfile === docxLayoutProfiles.standard ? docxLayoutProfiles.desktop : docxLayoutProfiles.standard;
    },
  };
}
