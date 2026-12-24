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
import { wordDrawingGrid } from './word-drawing-grid.js';
import { wordMediaActions } from './word-media-actions.js';
import { openWordOutput } from './word-output-actions.js';
import { plainWordSelection, showWordCount } from './word-reading-tools.js';
import { sampleWordColor } from './word-color-sample.js';
import { bindWordPen } from './word-draw-tools.js';
import { wordFloatingWrapPreview } from './word-floating-wrap-preview.js';
import { wordGoTo } from './word-go-to.js';
import { adjacentWordNote, currentWordFootnote } from './word-note-tools.js';
import { clipWordPaper } from './word-picture.js';
import { wordStylePane } from './word-style-pane.js';
import { wordTableCells } from './word-table-selection.js';
import { wordFloatingPlacement } from './word/render/word-floating-layout.js';
import { paintWordParagraphBorders, prepareWordParagraphSurface } from './word/render/word-paragraph-surface.js';
import { wordNoteParagraphId, wordParagraphSelection } from './word-paragraphs.js';
import { optionalField, stringValue as text } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import type { WordWorkbench } from './word-workbench.js';
import type { createWordNavigation } from './word-navigation.js';
import type { wordGroupSelection } from './word-grouping.js';

type WordWorkspaceHost = {
  view: OfficeView;
  navigation: HTMLElement;
  properties: HTMLElement;
  workspace: HTMLElement;
  officeRibbon: ReturnType<typeof createOfficeRibbon>;
  wordPreferenceKey: string;
  readonly nav: ReturnType<typeof createWordNavigation>;
  readonly grouping: ReturnType<typeof wordGroupSelection>;
  readonly objectsSelected: boolean;
  canRestoreWordOutline(id: string): boolean;
  selectObjects(): void;
  toggleBox(mode: 'objects' | 'cells'): void;
  goto(): void;
  fieldSource: OfficeView['file'];
  exportPdf(): Promise<void>;
  openDocument(path: string): Promise<void>;
  importPdf?: () => void;
  syncDisplay(): void;
  syncRibbon(): void;
};

export function createWordWorkspace(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>, ops: WordWorkspaceHost) {
  const { view, navigation, properties, workspace, wordPreferenceKey, officeRibbon, syncDisplay, syncRibbon } = ops;
  const { tools, show, toggle } = view;
  const { app, documentRoot, host, ribbon, currentWordRange, wordTarget, wordSurface, wordEditable } = context;
  const { wordNoteParagraphs } = context.paragraphs;
  const local = (caption: Caption) => officeLabel(app, caption);
  const wrapPreview = wordFloatingWrapPreview();
  const paperPen = bindWordPen(documentRoot,ribbon,context.lifetime,()=>wordEditable() && !context.model.trackChanges,
    () => officeRibbon.activate('review',true), command=>app.act(()=>tools.dispatch(command)));
  const drawingGrid = wordDrawingGrid(host, tools, syncRibbon);
  const stylesPane = wordStylePane(tools,workspace,wordPreferenceKey+':style-pane');

  // A successful picker transfers focus to the next tab. At that point the
  // browser selection belongs to the picker and the target offsets alone
  // cannot recover the anchor, focus or direction of the original range.
  let pickerRange: (() => ReturnType<typeof currentWordRange>) | undefined;
  function rangeOnLeave() {
    return pickerRange?.() ?? currentWordRange();
  }
  function wordFileReturn(switching = false) {
    const range = currentWordRange(), revision = context.document?.revision;
    const cells = wordTarget.cellRange, owner = context.document?.id, interaction = wordEditing.typing.interaction;
    const tableId = text(wordTarget.table?.id), cellId = text(wordTarget.cell?.id);
    const held = () => {
      if (context.document?.id === owner && context.document?.revision === revision &&
          wordEditing.typing.interaction === interaction) return range;
      return undefined;
    };
    if (switching) pickerRange = range && !cells ? held : undefined;
    return () => {
      if (pickerRange === held) pickerRange = undefined;
      if (context.lifetime.aborted || !wordEditable() || context.document?.id !== owner || context.document?.revision !== revision) return;
      if (cells && tableId && cellId) {
        // A form may move DOM focus to the ribbon. Its cancelled operation
        // still belongs to the original grid, unless the user moved elsewhere.
        if (wordEditing.typing.interaction !== interaction || !documentRoot.isConnected || !documentRoot.getClientRects().length) return;
        const grid = wordTableCells(documentRoot,tableId);
        const active = grid.find(item=>item.dataset.wordCell===cellId);
        if (active && [cells.startCellId,cells.endCellId].every(id=>grid.some(item=>item.dataset.wordCell===id)))
          context.selection.selectWordCells(active,cells);
      } else if (range) context.place(range, true);
    };
  }

  function openWordCount(anchor:HTMLElement) {
    const input = window.document.activeElement;
    const selection = input instanceof HTMLTextAreaElement && documentRoot.contains(input) && input.matches('.document-inline-input')
      ? input.value.slice(input.selectionStart, input.selectionEnd)
      : wordTarget.cellRange && wordTarget.table ? context.selection.selectedCellText(wordTarget.table)
      : plainWordSelection(documentRoot, window.getSelection());
    const live=window.getSelection();
    const pageOf=(node?:Node|null)=>Number(node?.parentElement?.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage) || 1;
    const pages=selection ? Math.abs(pageOf(live?.focusNode)-pageOf(live?.anchorNode))+1 : context.pagination.pages.length;
    showWordCount(tools, anchor, selection, context.model, pages, selection ? wordSurface.read()?.parts : undefined,wordFileReturn());
  }
  function locateWordTarget(anchor:HTMLElement) {
    const original=currentWordRange(), revision=context.document?.revision;
    const point = original?.start;
    const valid=()=>!context.lifetime.aborted && wordEditable() && context.document?.revision===revision;
    wordGoTo(tools,anchor,context.model,context.pagination.pages,
      {id:point?.paragraphId??text(wordTarget.paragraph?.id),offset:point?.offset??0,page:context.pagination.page},target=>{
        if(!valid()) return;
        context.targets?.stream?.holdRange(target.page,target.page);
        context.place(wordParagraphSelection(target.id,target.offset,target.offset),true);
        if (target.comment) context.selectComment(target.comment);
      },()=>{ if(original && valid()) context.place(original,true) });
  }
  let footnoteOrigin:{paragraphId:string;offset:number}|undefined;
  function showWordFootnote(){
    const current=currentWordRange()?.start??{paragraphId:text(wordTarget.paragraph?.id),offset:wordTarget.start??0};
    const note=wordNoteParagraphs.get(current.paragraphId);
    const fromNote=note?.noteType==='footnote';
    const ref=currentWordFootnote(context.pagination.pages,current,fromNote?note.noteId:undefined,footnoteOrigin);
    const entry=ref && wordNoteParagraphId('footnote',ref.key.slice('footnote:'.length),0);
    if(!ref || !entry || !wordNoteParagraphs.has(entry)){
      app.alert(local(['当前文稿没有可定位的脚注。','No footnotes are available in this document.']));
      return;
    }
    const {paragraphId,offset}=ref;
    footnoteOrigin=fromNote?undefined:{paragraphId,offset};
    context.targets?.stream?.holdRange(ref.page,ref.page);
    context.place(fromNote?wordParagraphSelection(paragraphId,offset,offset):wordParagraphSelection(entry,0,0),true);
  }
  function stepWordNote(type:'footnote'|'endnote',direction:-1|1){
    const position=currentWordRange()?.start ?? {paragraphId:text(wordTarget.paragraph?.id),offset:wordTarget.start??0};
    const note=wordNoteParagraphs.get(position.paragraphId);
    const key=note && note.noteType+':'+note.noteId;
    const pages=context.pagination.pages.length ? context.pagination.pages : [documentRoot];
    const target=adjacentWordNote(pages,type,direction,position,key);
    app.popups.closeAll();
    if(!target){
      app.alert(local(direction<0?['已到第一条注释。','No previous note.']:['已到最后一条注释。','No next note.']));
      return;
    }
    const id=wordNoteParagraphId(type,target.id,0);
    context.targets?.stream?.holdRange(target.page,target.page);
    if(target.reference && wordEditable()){
      const {paragraphId,offset}=target.reference;
      context.place(wordParagraphSelection(paragraphId,offset,offset),true);
    }else if(wordEditable() && wordNoteParagraphs.has(id)) {
      context.place(wordParagraphSelection(id,0,0),true);
    }else{
      target.back.tabIndex=0;
      target.back.focus({preventScroll:true});
    }
    target.back.scrollIntoView({block:'nearest'});
  }

  const wordView: WordWorkbench = {
    ...view,
    wordStyles: stylesPane,
    canRestoreWordOutline: ops.canRestoreWordOutline,
    selectFieldSource: ops.fieldSource,
    openWordBookmark:name=>ops.nav.openBookmark(name),
    wordLinkLocation:()=>({...optionalField('path', context.document?.path),...optionalField('workspace', context.tab.workspaceId)}),
    wordGoTo:ops.goto, wordStepNote:stepWordNote,
    wordNavigationPosition:()=>show('navigation')?ops.nav.side:'hidden',
    wordDockNavigation:position=>{
      if (position!=='hidden') {
        ops.nav.side = position;
      }
      if (show('navigation')!==(position!=='hidden')) toggle('navigation');
      else { syncDisplay(); syncRibbon() }
    },
    wordNavigationPane:mode=>{
      if (!show('navigation')) toggle('navigation');
      navigation.querySelector<HTMLButtonElement>('[data-word-nav-tab="'+mode+'"]')?.click();
    },
    ...wordMediaActions(context, tools, wordEditing, wordFileReturn, syncRibbon),
    wordDocumentOutput: (anchor, mode) => openWordOutput(context, tools, anchor, mode, ops.openDocument),
    ...optionalField('wordImportPdf', ops.importPdf),
    ...optionalField('wordExportPdf', window.mokrew?.wordPrintPdf ? ()=>app.act(ops.exportPdf) : undefined),
    wordSectionNavigation:()=>{
      if (show('navigation') && ops.nav.mode==='sections') {toggle('navigation'); return}
      wordView.wordNavigationPane?.('sections');
    },
    wordEditArt:anchor=>officeRibbon.openFormAt('word-text-box','Edit WordArt text',anchor),
    wordSwitchTab:id=>{
      app.popups.closeAll();
      if(id==='tools' && officeRibbon.current()==='developer') {
        const restore=wordFileReturn();
        officeRibbon.closeTransient('developer');
        officeRibbon.activate(id,false,restore);
        return;
      }
      if(id==='reference')officeRibbon.closeTransient('mailings');
      officeRibbon.activate(id,true);
    },
    wordPen: paperPen,
    ...(window.mokrew?.wordClip ? {
      pickWordColor: (apply,release) => {
        const id=context.document?.id,revision=context.document?.revision;
        sampleWordColor(documentRoot,context.lifetime,tools,()=>wordEditable()&&context.document?.id===id&&
          context.document?.revision===revision&&!!documentRoot.getClientRects().length,apply,release);
      },
      wordClip: target=>clipWordPaper(documentRoot,context.lifetime,tools,target)
    } : {}),
    wordTaskPane(name) {
      const range=currentWordRange();
      if (name!=='styles') stylesPane.close();
      if (name==='styles') {
        if (show('properties')) toggle('properties');
        stylesPane.toggle();
      } else if (name==='objects') {
        wordView.wordObjects?.toggle();
      } else {
        if (wordView.wordObjects?.active()) wordView.wordObjects.toggle();
        toggle('properties');
      }
      if (range && wordEditable()) context.place(range,true);
    },
    wordFullScreen:()=>app.act(async()=>{
      const owner=window.document;
      app.popups.closeAll();
      if(owner.fullscreenElement===host){await owner.exitFullscreen();return}
      const selected = currentWordRange();
      const top = documentRoot.scrollTop, left = documentRoot.scrollLeft;
      const revision = context.document?.revision;
      await host.requestFullscreen();
      if (context.lifetime.aborted || owner.fullscreenElement !== host) return;
      const controller = new AbortController();
      const signal = controller.signal;
      const overlay = element('div');
      overlay.dataset.wordFullOverlays = '';
      const reveal = (on: boolean) => {
        const focused = owner.activeElement;
        const hidingFocus = on ? focused === toggle : focused?.closest('.document-ribbon')?.parentElement === host;
        host.dataset.wordFullScreen = on ? 'ribbon' : 'paper';
        toggle.setAttribute('aria-expanded', String(on));
        // Hiding a focused ribbon control would send subsequent keys to the document body.
        if (hidingFocus) documentRoot.focus({preventScroll:true});
      };
      const toggle = button(local(['全屏工具栏（F10）','Full-screen ribbon (F10)']),
        () => reveal(host.dataset.wordFullScreen !== 'ribbon'), 'chevron-down', 'word-full-trigger');
      toggle.addEventListener('pointerenter', () => reveal(true), {signal});
      host.append(toggle, overlay);
      reveal(false);context.refreshMenu();
      const restore = () => {
        if (owner.fullscreenElement === host && !context.lifetime.aborted) return;
        controller.abort();
        context.lifetime.removeEventListener('abort', restore);
        if (overlay.childElementCount) app.popups.closeAll();
        overlay.remove();
        toggle.remove();
        delete host.dataset.wordFullScreen;
        context.refreshMenu();
        const current = currentWordRange();
        const changed = revision !== context.document?.revision || current && JSON.stringify(current) !== JSON.stringify(selected);
        requestAnimationFrame(() => {
          if (context.lifetime.aborted || owner.fullscreenElement === host) return;
          const target = current ?? (!changed ? selected : undefined);
          if (target) context.place(target,true);
          if (!changed) documentRoot.scrollTo(left,top);
        });
      };
      owner.addEventListener('keydown',event=>{
        if (owner.fullscreenElement !== host || event.shiftKey || event.isComposing || event.defaultPrevented ||
          host.querySelector('dialog[open]') || overlay.querySelector('[role=menu], [role=dialog]')) return;
        if (event.key === 'F10') {
          event.preventDefault();
          reveal(host.dataset.wordFullScreen !== 'ribbon');
        } else if (event.key === 'Escape' && event.target === owner.body && !documentRoot.hasAttribute('data-word-pen')) {
          event.preventDefault();
          app.act(()=>owner.exitFullscreen());
        }
      },{signal});
      documentRoot.addEventListener('pointerdown', () => reveal(false), {signal});
      owner.addEventListener('fullscreenchange', restore, {signal});
      context.lifetime.addEventListener('abort', restore, {once:true});
    }),
    selectWordTablePart: scope => context.selection.table.selectWordTablePart(scope),
    holdWordColorTarget: () => context.selection.preview.holdWordColorTarget(),
    previewWordFont: (format, paragraph) => context.selection.preview.previewWordFont(format, paragraph),
    get wordTypography() { return context.typography },
    previewWordWrap: (drawingId, wrap) => {
      if (!wrap || !wordEditable()) { wrapPreview.clear(); return }
      const frame = documentRoot.querySelector<HTMLElement>('[data-word-picture="' + CSS.escape(drawingId) + '"]');
      const current = frame && wordFloatingPlacement(frame);
      if (frame && current) wrapPreview.paint(frame, { x: current.x, y: current.y, wrap });
    },
    previewWordBackground: color => {
      documentRoot.classList.toggle('word-background-preview',!!color);
      documentRoot.style.setProperty('--word-background-preview',color ?? '');
    },
    previewWordParagraphSurface: (ids, format) => {
      documentRoot.querySelectorAll('.word-paragraph-surface-preview').forEach(node => node.remove());
      if (!format || !wordEditable()) return;
      const viewport = documentRoot.getBoundingClientRect();
      const targets = new Set(ids);
      for (const paragraph of documentRoot.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
        if (!targets.has(paragraph.dataset.paragraph ?? '')) continue;
        const bounds = paragraph.getBoundingClientRect();
        if (!bounds.height || bounds.bottom < viewport.top || bounds.top > viewport.bottom) continue;
        const shell = element('div', 'word-paragraph-surface-preview');
        shell.setAttribute('aria-hidden', 'true');
        const surface = element('p');
        prepareWordParagraphSurface(surface, format);
        shell.append(surface);
        paintWordParagraphBorders(shell);
        Object.assign(shell.style, { left: bounds.left + 'px', top: bounds.top + 'px', width: bounds.width + 'px', height: bounds.height + 'px' });
        if (format.shading) shell.dataset.wordShadePreview = '';
        documentRoot.append(shell);
      }
    },

    wordObjects: {
      drawingGrid,
      arrangement: () => ops.grouping.homeArrangement(),
      active: () => ops.objectsSelected && !properties.hidden,
      boxActive: () => ops.grouping.boxActive(),
      toggleBox: () => ops.toggleBox('objects'),
      toggleCells: () => ops.toggleBox('cells'),
      toggle: ops.selectObjects,
    },

  };

  return { wordView, drawingGrid, stylesPane, locateWordTarget, showWordFootnote, openWordCount, wordFileReturn, rangeOnLeave, wrapPreview };
}
