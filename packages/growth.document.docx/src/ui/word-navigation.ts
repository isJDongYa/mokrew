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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { optionalField, itemAt, numeric as number, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { chapterMoves } from '@mokrew/docx-shared/chapter-move';
import { bookmarkActions } from './word-bookmark-controls.js';
import { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { navigationItem } from '@mokrew/document/ui/office-workbench';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordFindState } from './word-advanced-find.js';
import { wordHeadingTree, type WordHeading } from './word-heading-tree.js';
import { wordNavigationFind } from './word-navigation-find.js';
import type { WordPaperRange } from './word-paper-input.js';
import { revealWordOutline, wordReaderThumbnails } from './word-reading-tools.js';
import { wordCell, wordCellRange, type WordCellRange } from './word-table-selection.js';
import { wordTextPoint } from './word/render/word-paragraph-flow.js';

interface WordNavigationHost {
  app: Workbench;
  host: HTMLElement;
  navigation: HTMLElement;
  navContent: HTMLElement;
  documentRoot: HTMLElement;
  savedWord: string;
  documentName(): string;
  paragraphId(): string;
  wordEditable(): boolean;
  currentWordRange(): WordPaperRange | undefined;
  edit(command: WordCommand<'word.moveChapter' | 'word.insertSectionBreak' | 'word.deleteSectionBreak' | 'word.deleteSection' | 'word.renameBookmark' | 'word.deleteBookmark'>, preserve?: WordPaperRange): Promise<void>;
  selectWordCells(cell: HTMLTableCellElement, range: WordCellRange): void;
  placeWordRange(range: WordPaperRange): void;
  searchOpen(): boolean;
  searchSource(state: WordFindState): Parameters<typeof wordNavigationFind>[3];
  advancedWordSearch(replace: boolean): void;
  dismissWordSearch(): void;
  focusMissingReference(field: HTMLElement): void;
  followWordLink(link: HTMLAnchorElement): void;
}
interface NavigationView {
  word: Fields;
  wordPage: number;
  wordSection?: string;
  signal: AbortSignal;
  editing: boolean;
  current(): boolean;
  bodyParagraphs: ReadonlyMap<string, readonly HTMLElement[]>;
  pages: HTMLElement[];
  roots: Parameters<typeof wordReaderThumbnails>[1];
  pictureUrl: Parameters<typeof wordReaderThumbnails>[5];
  jump?(page: number): void;
  pageOf(node?: HTMLElement): number;
  holdRange(from: number, to: number): void;
  fragmentAt(id: string, offset: number, end?: boolean): HTMLElement | undefined;
  jumpToParagraph(node: HTMLElement): void;
  noteTarget(link: HTMLAnchorElement): HTMLElement | undefined;
}

// Scroll, expansion and search survive repagination. DOM references and the
// revision used to confirm edits belong only to the current projection.
export function createWordNavigation(options: WordNavigationHost) {
  const { app, host, navigation, navContent, documentRoot, savedWord, wordEditable, currentWordRange, selectWordCells,
    placeWordRange, searchOpen, searchSource, advancedWordSearch, dismissWordSearch, focusMissingReference, followWordLink } = options;
  const local = (caption: Caption) => officeLabel(app, caption);
  type WordNavMode = 'outline' | 'pages' | 'sections' | 'bookmarks' | 'find';
  const wordNavigationKey=savedWord+':nav-position';
  let wordNavSide:'left'|'right'=localStorage.getItem(wordNavigationKey)==='right'?'right':'left';
  const savedNavMode=localStorage.getItem(savedWord+':nav-pane');
  let wordNavMode: WordNavMode = savedNavMode==='pages'||savedNavMode==='sections'||savedNavMode==='bookmarks'||savedNavMode==='find'
    ? savedNavMode : 'outline';
  const collapsedNavigationHeadings = new Set<string>();
  let refreshNavFind: (()=>void) | undefined;
  const navFindState: WordFindState = { query:'', index:-1, direction:'all', scope:'main' };
  const navScroll = new Map<WordNavMode,number>();

  let mounted: { openBookmark(name: string): void; select(page: number): void; invalidate?(page: number): void } | undefined;
  function mount(view: NavigationView) {
    const { word, wordPage, wordSection, signal, bodyParagraphs, pages, pictureUrl, pageOf, fragmentAt, jumpToParagraph, noteTarget } = view;
    const web = pages[0]?.dataset.wordLayout === 'web';
    const canEdit = () => !signal.aborted && view.current() && wordEditable()
      && word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true;
    const canEditNavigation = canEdit();
    const commit = async (command: WordCommand<'word.moveChapter' | 'word.insertSectionBreak' | 'word.deleteSectionBreak' | 'word.deleteSection' | 'word.renameBookmark' | 'word.deleteBookmark'>, range?: WordPaperRange) => {
      if (canEdit()) await options.edit(command, range);
    };
    let thumbs: ReturnType<typeof wordReaderThumbnails> | undefined;
    let markHeadingPage: ((page: number) => void) | undefined;
    const bookmarks = list(word.bookmarks).filter(item => item.shadowedBy===undefined && bodyParagraphs.has(text(item.startParagraphId)));
    const jumpToBookmark = (bookmark: Fields) => {
      const source = fragmentAt(text(bookmark.startParagraphId), number(bookmark.startOffset));
      if (!source) return;
      const endBlock = fragmentAt(text(bookmark.endParagraphId), number(bookmark.endOffset), true);
      view.holdRange(pageOf(source), pageOf(endBlock ?? source));
      jumpToParagraph(source);
      if (bookmark.columns && endBlock) {
        const first = wordCell(source);
        const cells = wordCellRange(first,wordCell(endBlock),true);
        if (first && cells) { selectWordCells(first,cells); return }
      }
      const start = wordTextPoint(source, number(bookmark.startOffset));
      const end = endBlock ? wordTextPoint(endBlock, number(bookmark.endOffset)) : start;
      const range = window.document.createRange();
      range.setStart(start.node, start.offset);
      range.setEnd(end.node, end.offset);
      const selection = window.getSelection();
      selection?.removeAllRanges();
      selection?.addRange(range);
    };
    const openBookmark = (name: string) => {
      const bookmark = bookmarks.find(item => text(item.name).toLowerCase() === name.toLowerCase());
      if (bookmark) jumpToBookmark(bookmark);
    };
    const outline = list(word.outline).flatMap(entry => {
      const node = bodyParagraphs.get(text(entry.paragraphId))?.[0];
      return node ? [{ entry, node }] : [];
    });
    const headings = element('div', 'word-navigation-headings');
    if (outline.length) {
      const moves = chapterMoves(word);
      const plan = (source: WordHeading, destination: WordHeading, side: 'before'|'after') => {
        const result = moves.plan(source.id, destination.id, side);
        return 'command' in result ? result.command : undefined;
      };
      const rows = outline.map(({ entry, node }) => {
        const id = text(entry.paragraphId), title = text(entry.text);
        const control = navigationItem(title, String(pageOf(node)), () => {
          view.jump?.(pageOf(node));
          revealWordOutline(node, documentRoot);
          node.scrollIntoView({ block: 'nearest' });
          tree.select(id);
        });
        return { id, title, level: Math.max(0, number(entry.level)), page: pageOf(node), control };
      });
      const tree = wordHeadingTree(rows, collapsedNavigationHeadings, local, signal, canEditNavigation ? {
        available: heading => moves.available(heading.id),
        accepts: (source, target, side) => Boolean(plan(source, target, side)),
        commit: (source, target, side) => {
          const command = plan(source, target, side);
          if (!command || !canEdit()) return;
          const modal = element('dialog', 'editor-close-dialog word-heading-move-dialog');
          const caption = local(['重排标题和内容', 'Reorder heading and its contents']);
          const message = side === 'before'
            ? local([`将“${source.title}”及其内容移到“${target.title}”之前。`, `Move “${source.title}” and its contents before “${target.title}”.`])
            : local([`将“${source.title}”及其内容移到“${target.title}”之后。`, `Move “${source.title}” and its contents after “${target.title}”.`]);
          modal.setAttribute('aria-label', caption);
          const actions = element('div', 'actions');
          actions.append(button(app.tr('cancel'), () => modal.close(), undefined, 'flat-button'),
            button(app.tr('confirm'), () => {
              modal.close();
              if (!canEdit()) return;
              const range = currentWordRange();
              app.act(() => commit(command, range));
            }, undefined, 'primary-button'));
          modal.append(element('header', '', caption), element('p', '', message), actions);
          host.append(modal);
          modal.addEventListener('close', () => modal.remove(), { once: true });
          signal.addEventListener('abort', () => modal.remove(), { once: true });
          modal.showModal();
        },
      } : undefined);
      headings.append(tree.tree);
      markHeadingPage = page => tree.select(rows.findLast(heading => heading.page <= page)?.id ?? itemAt(rows, 0).id);
      if (web) {
        const positions = new Map(list(word.blocks).map((block, index) => [text(block.id), index]));
        const at = positions.get(options.paragraphId()) ?? 0;
        tree.select(rows.findLast(heading => (positions.get(heading.id) ?? Infinity) <= at)?.id ?? itemAt(rows, 0).id);
      } else markHeadingPage(wordPage);
    }
    const namedBookmarks = bookmarks.filter(item => !text(item.name).startsWith('_'));
    if (namedBookmarks.length) headings.append(element('div', 'office-word-nav-caption', local(['书签', 'Bookmarks'])));
    for (const bookmark of namedBookmarks) {
      const row = navigationItem(text(bookmark.name), String(pageOf(fragmentAt(text(bookmark.startParagraphId), number(bookmark.startOffset)))), () => jumpToBookmark(bookmark));
      row.dataset.wordBookmark = text(bookmark.name);
      headings.append(row);
    }

    if (view.jump) {
      thumbs = wordReaderThumbnails(pages, view.roots, view.jump,
        (page, label) => local(['缩略图  ', 'Thumbnail ']) + label + (label === String(page) ? '' : ' · ' + page),
        signal, pictureUrl);
      thumbs.select(wordPage);
    }
    if (thumbs || web) {
      const types = element('div', 'word-navigation-tabs');
      const sectionPane = element('div','word-navigation-sections');
      const sections = list(word.sections);
      const sectionRows:HTMLButtonElement[]=[];
      let activeSection=Math.max(0,sections.findIndex(s=>s.id===wordSection));
      const navTools=element('div','word-nav-actions');
      for(const direction of [-1,1]) {
        const control=button(local(direction<0?['上一节','Previous section']:['下一节','Next section']),
          ()=>sectionRows[activeSection+direction]?.click(),direction<0?'chevron-up':'chevron-down');
        navTools.append(control);
      }
      if (canEditNavigation) {
        navTools.append(button(local(['插入分节符','Insert section break']),()=>{
          const at=currentWordRange()?.start;
          if (at) app.act(()=>commit({kind:'word.insertSectionBreak',paragraphId:at.paragraphId,offset:at.offset,sectionStart:'nextPage'}));
        },'plus'),button(local(['删除分节符','Delete section break']),event=>{
          const section=sections[activeSection], next=sections[activeSection+1];
          if (!next || !section) {app.alert(local(['末节没有后续分节符。','The last section has no following break.'])); return}
          const layout=obj(next.pageLayout);
          if (!(event.currentTarget instanceof HTMLElement)) return;
          app.popups.menu(event.currentTarget,[{
            label:local(['合并后使用下一节版式','Merge using following layout'])+' · '+number(layout.width)+' × '+number(layout.height)+' pt',
            run:()=>app.act(()=>commit({kind:'word.deleteSectionBreak',sectionId:text(section.id)})),
          }]);
        },'trash-2'));
      }
      const deleteSection=button(local(['删除本节','Delete section']),event=>{
        const section=sections[activeSection];
        if (!section || !canEditNavigation || activeSection<1) return;
        if (!(event.currentTarget instanceof HTMLElement)) return;
        app.popups.menu(event.currentTarget,[{
          label:local(['删除第 '+(activeSection+1)+' 节及其正文','Delete section '+(activeSection+1)+' and its contents']),
          run:()=>app.act(()=>commit({kind:'word.deleteSection',sectionId:text(section.id)})),
        },{label:local(['取消','Cancel']),run:()=>{}}]);
      },'trash-2');
      if (canEditNavigation) navTools.append(deleteSection);
      const refreshSectionActions=()=>{
        const [previous,next,,merge]=navTools.querySelectorAll('button');
        if (previous) previous.disabled=activeSection<=0;
        if (next) next.disabled=activeSection>=sections.length-1;
        if (merge) merge.disabled=activeSection>=sections.length-1;
        deleteSection.disabled=activeSection<=0;
      };
      refreshSectionActions();
      sectionPane.append(navTools);
      for (const [i,section] of sections.entries()) {
        const first = list(word.blocks).slice(number(section.startBlockIndex),number(section.endBlockIndex))
          .map(block=>bodyParagraphs.get(text(block.id))?.[0]).find(Boolean);
        const row = navigationItem(local(['第 ' + (i+1) + ' 节','Section ' + (i+1)]),first ? String(pageOf(first)) : '',()=>{
          if (!first) return;
          jumpToParagraph(first);
          if(!first.dataset.paragraph)return;
            const point = {paragraphId:first.dataset.paragraph,offset:0};
          placeWordRange({start:point,end:point});
          activeSection=i;
          refreshSectionActions();
          for (const other of sectionRows) other.setAttribute('aria-pressed',String(other===row));
        });
        row.disabled=!first;
        row.setAttribute('aria-pressed',String(activeSection===i));
        sectionRows.push(row);
        sectionPane.append(row);
      }
      const bookmarkTools = canEditNavigation ? new OfficeTools<WordCommand<'word.renameBookmark'|'word.deleteBookmark'>>(app, commit) : undefined;
      const bookmarkPane = element('div','word-navigation-bookmarks');
      if (!namedBookmarks.length) bookmarkPane.append(element('p','',local(['没有书签','No bookmarks'])));
      for (const bookmark of namedBookmarks) {
        const row = navigationItem(text(bookmark.name),String(pageOf(fragmentAt(text(bookmark.startParagraphId),number(bookmark.startOffset)))),()=>jumpToBookmark(bookmark));
        const actions=element('div','word-nav-actions');
        actions.append(row);
        if (bookmarkTools) actions.append(...bookmarkActions(bookmarkTools, word, () => bookmark));
        bookmarkPane.append(actions);
      }
      const tabs = new Map<WordNavMode,{button: HTMLButtonElement; pane: HTMLElement}>();
      const showTab = (mode: WordNavMode, initial = false) => {
        if (!initial) navScroll.set(wordNavMode,navigation.scrollTop);
        if (mode !== 'find' && wordNavMode === 'find' && !searchOpen()) dismissWordSearch();
        wordNavMode = mode;
        for (const [name,tab] of tabs) {
          tab.pane.hidden = name !== mode;
          tab.button.setAttribute('aria-pressed',String(name === mode));
        }
        if (mode === 'find' && !searchOpen() && !navigation.hidden) refreshNavFind?.();
        localStorage.setItem(savedWord + ':nav-pane', mode);
        navigation.scrollTop = navScroll.get(mode) ?? 0;
      };
      const findPane = wordNavigationFind(local,options.documentName(),navFindState,searchSource(navFindState),advancedWordSearch,()=>showTab('outline'));
      refreshNavFind = findPane.refresh;
      navContent.append(types);
      const add = (id: WordNavMode, title: Caption, pane: HTMLElement) => {
        const tab = button(local(title),()=>showTab(id));
        tab.dataset.wordNavTab = id;
        tabs.set(id,{button:tab,pane});
        types.append(tab);
        navContent.append(pane);
      };
      add('outline',['标题','Headings'],headings);
      add('sections',['章节','Sections'],sectionPane);
      add('bookmarks',['书签','Bookmarks'],bookmarkPane);
      add('find',['查找','Find'],findPane.panel);
      if (thumbs) add('pages',['缩略图','Thumbnails'],thumbs.rail);
      const mode = tabs.has(wordNavMode) ? wordNavMode : 'outline';
      showTab(thumbs && !headings.childElementCount && mode === 'outline' ? 'pages' : mode,true);
    } else navContent.append(headings);
    documentRoot.addEventListener('click', event => {
      if (event.target instanceof Element) {
        const missing=event.target.closest<HTMLElement>('[data-word-missing-reference]');
        if (missing && (!wordEditable() || (navigator.platform.startsWith('Mac') ? event.metaKey : event.ctrlKey))) {
          event.preventDefault();
          const panel=element('div','menu word-missing-reference');
          const message=element('span','',missing.title);
          message.setAttribute('role','alert');
          const close=button(local(['返回原域','Return to field']),()=>app.popups.close());
          panel.append(message,close);
          app.popups.open(missing.getBoundingClientRect(),panel,true,false,'bottom',()=>focusMissingReference(missing));
          close.focus({preventScroll:true});
          return;
        }
        const hyperlink = event.target.closest<HTMLAnchorElement>('a.office-word-link[href]');
        if (hyperlink) {
          const editing = view.editing;
          const explicit = navigator.platform.startsWith('Mac') ? event.metaKey : event.ctrlKey;
          if (editing || hyperlink.dataset.wordBookmarkRef) {
            event.preventDefault();
            if (!editing || explicit) followWordLink(hyperlink);
          }
          return;
        }
      }
      const link = event.target instanceof Element ? event.target.closest<HTMLAnchorElement>('a[data-word-note-ref], a[data-word-note-back]') : undefined;
      const target = link && noteTarget(link);
      if (!target) return;
      event.preventDefault();
      const page = pageOf(target);
      view.jump?.(page);
      revealWordOutline(target, documentRoot);
      target.scrollIntoView({ block: 'nearest' });
      target.focus({ preventScroll: true });
    }, { signal: signal });

    mounted = { openBookmark, select(page) { thumbs?.select(page); markHeadingPage?.(page) }, ...optionalField('invalidate', thumbs?.invalidate) };
    const current = mounted;
    signal.addEventListener('abort', () => {
      if (mounted === current) { mounted = undefined; refreshNavFind = undefined }
    }, { once: true });
  }

  return {
    mount, find: navFindState,
    get mode() { return wordNavMode },
    get side() { return wordNavSide },
    set side(position: 'left'|'right') {
      wordNavSide = position;
      localStorage.setItem(wordNavigationKey, position);
    },
    remember() { navScroll.set(wordNavMode, navigation.scrollTop) },
    refreshSearch() { refreshNavFind?.() },
    openBookmark(name: string) { mounted?.openBookmark(name) },
    select(page: number) { mounted?.select(page) },
    invalidate(page: number) { mounted?.invalidate?.(page) },
  };
}
