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
import type { WordTools } from './word-tools.js';
import type { WordRunPatch } from '../engine/docxRuntime/wordCommandInputs.js';
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { linkWordPicture } from './word-link-dialog.js';
import { object as obj, records as list, numeric as number, stringValue as text } from '@mokrew/contracts/field-values';
import type { SelectionHost } from './word-paper-selection.js';
import type { wordSelectionTarget } from './word-selection-target.js';
import type { wordTableNavigation } from './word-table-navigation.js';
import type { WordWorkbench } from './word-workbench.js';
import type { wordPictureCrop } from './word-picture.js';
import type { createWordEquationEditor } from './word-equation-editor.js';
import type { createWordPageEditor } from './word-page-editor.js';
import { wordSelectionDialogs, type WordClipboardTarget, type WordQuickSelection } from './word-context-menu.js';
import { wordLogicalRevisions } from '@mokrew/docx-shared/revision-selection';
import { clearDiagramNode } from './word-diagram.js';
import { wordFloatingPositionCommand } from './word-floating-move.js';
import { lastWordFormat, wordFormattingTarget, wordRangeAllowed, wordRunFormatting } from './word-format-controls.js';
import { wordPageStoryTarget } from './word-page-story.js';
import { wordPaperSelection, type WordHistorySelection, type WordPaperInput } from './word-paper-input.js';
import { moveWordPaperBoundary } from './word-paper-navigation.js';
import { wordFloatingPlacement } from './word/render/word-floating-layout.js';
import { wordFragmentEnd, wordFragmentStart, wordSourceOffset } from './word/render/word-paragraph-flow.js';
import { wordParagraphSelection } from './word-paragraphs.js';

export interface WordKeyActions {
  readonly view: WordWorkbench;
  readonly markup: boolean;
  readonly typing: WordRunPatch | undefined;
  readonly cropping: { frame: HTMLElement; editor: NonNullable<ReturnType<typeof wordPictureCrop>> } | undefined;
  readonly equations: Pick<ReturnType<typeof createWordEquationEditor>, 'move' | 'editSlot' | 'switchView' | 'discardDraft'>;
  readonly storyEditor: Pick<ReturnType<typeof createWordPageEditor>, 'enter'>;
  readonly boxActive: boolean;
  selectAll(): void;
  cancelCrop(): void;
  applyCrop(): void;
  editBox(target: EventTarget | null): boolean;
  editParagraph(paragraph: HTMLElement, text?: string): void;
  input(value: WordPaperInput): void;
  print(action: 'print' | 'preview'): Promise<void>;
  target(range: WordHistorySelection): WordClipboardTarget | undefined;
  paste(selection: WordQuickSelection, target: WordClipboardTarget, special: boolean): Promise<void>;
  joined(): WordQuickSelection['parts'] | undefined;
  quickTools(selection: WordQuickSelection): WordTools;
  closeFind(): boolean;
  clearCopy(): void;
  closeStory(): void;
  navigate(): void;
}

export function bindWordPaperKeys(host: SelectionHost, selection: ReturnType<typeof wordSelectionTarget>,
  table: ReturnType<typeof wordTableNavigation>, inputTarget: (target: EventTarget | null) => HTMLElement | undefined) {
  const { documentRoot, app, tools, wordEditable, wordTarget, paragraphs: { wordNodes }, surface: wordSurface,
    keys, syncRibbon, command } = host;
  const { selectWord } = selection;
  function wordFloatingDrawingKey(event: KeyboardEvent, object: HTMLElement): boolean {
    const anchor = object.dataset.wordFloatingAnchor;
    if (!anchor || event.defaultPrevented || (event.target !== object && event.target !== documentRoot)
      || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return false;
    if (event.key === 'Escape') return host.place(wordParagraphSelection(anchor, 0, 0), true) ?? false;
    if (documentRoot.hasAttribute('data-word-floating-moving')
      || !object.matches(':is([data-word-picture],[data-word-native-shape],[data-word-text-box],[data-word-canvas],[data-word-vml-move]):not([data-word-connector])')) return false;
    const word = host.model;
    if (word.trackChanges === true || obj(obj(word.settings).documentProtection).enforcement === true) return false;
    const position = wordFloatingPlacement(object);
    const page = object.closest<HTMLElement>('.office-page');
    if (!position || !page) return false;
    const x = event.key === 'ArrowLeft' ? -1 : event.key === 'ArrowRight' ? 1 : 0;
    const y = event.key === 'ArrowUp' ? -1 : event.key === 'ArrowDown' ? 1 : 0;
    if (!x && !y) return false;
    const nextX = position.x + x * 4 / 3;
    const nextY = position.y + y * 4 / 3;
    const withinPage = x ? nextX >= 0 && nextX <= page.offsetWidth - position.width
      : nextY >= 0 && nextY <= page.offsetHeight - position.height;
    if (withinPage && !event.repeat) command({ command: wordFloatingPositionCommand(object, position, x ? { x: nextX } : { y: nextY }) });
    return true;
  }

  function shortcut(event: KeyboardEvent): boolean {
    const mac = navigator.platform.startsWith('Mac');
    const primary = mac ? event.metaKey : event.ctrlKey;
    if (!primary) return false;
    const exclusive = !(mac ? event.ctrlKey : event.metaKey);
    if (exclusive && !event.altKey && !event.shiftKey && ['1','5','2'].includes(event.key)) {
      const selected=wordSurface.read('caret');
      if (!selected) return true;
      const {start,end}=selected.range;
      const word=host.model, first=wordNodes.get(start.paragraphId);
      const {aligned,paragraphCommand}=wordFormattingTarget(list(word.blocks),first,selected.range,start.offset,end.offset);
      if (!aligned.length || start.paragraphId!==end.paragraphId && aligned.length<selected.parts.length
        || !wordRangeAllowed(word,selected.parts)) return true;
      event.preventDefault();
      event.stopPropagation();
      const update=paragraphCommand({lineRule:'auto',lineSpacing:event.key==='5'?1.5:Number(event.key)});
      if (!event.repeat && update) app.act(()=>tools.dispatch(update));
      return true;
    }
    {
      const key=event.code || 'Key'+event.key.toUpperCase();
      if(exclusive && event.shiftKey && !event.altKey
          && (key==='KeyE'||key==='Digit7') && keys.markup){
        const word=host.model;
        if(obj(obj(word.settings).documentProtection).enforcement)return true;
        const ids=wordLogicalRevisions(list(word.revisions)).map(r=>text(r.id));
        if(key==='Digit7'&&!ids.length)return true;
        event.preventDefault();
        event.stopPropagation();
        if(!event.repeat)app.act(()=>tools.dispatch(key==='KeyE'
          ?{kind:'word.setTrackChanges',enabled:!word.trackChanges}
          :{kind:'word.resolveRevisions',scope:{ids},resolution:'accept'}));
        return true;
      }
      if(exclusive && !event.shiftKey && key==='KeyP') {
        event.preventDefault();
        event.stopPropagation();
        if (!event.repeat) app.act(()=>keys.print(event.altKey?'preview':'print'));
        return true;
      }
      if(exclusive && !event.shiftKey && !event.altKey && event.key==='Enter') {
        const selected=wordSurface.read('caret');
        const word=host.model,start=selected?.range.start,end=selected?.range.end;
        if(selected && start && end && start.paragraphId===end.paragraphId && start.offset===end.offset
          && !word.trackChanges && !obj(obj(word.settings).documentProtection).enforcement && wordRangeAllowed(word,selected.parts)
          && list(word.blocks).some(p=>p.type==='paragraph'&&p.id===start.paragraphId&&!p.parentContentControlId)){
          event.preventDefault();
          event.stopPropagation();
          if(!event.repeat)app.act(()=>tools.dispatch({kind:'word.insertHardBreak',breakType:'page',
            paragraphId:start.paragraphId,offset:start.offset}));
          return true;
        }
      }
      const special=!event.shiftKey && key==='KeyV' && (mac ? event.ctrlKey && !event.altKey : event.altKey && !event.metaKey);
      const plain=event.shiftKey && key==='KeyV' && (mac ? event.altKey && !event.ctrlKey : !event.altKey && !event.metaKey);
      if (plain || special) {
        const selected=wordSurface.read('caret');
        const at=selected && keys.target(selected.range);
        if (selected && at) {
          event.preventDefault();
          event.stopPropagation();
          if (event.repeat) return true;
          host.formatBar?.();
          app.act(() => keys.paste(selected, at, special));
          return true;
        }
      }
      if (exclusive && !event.shiftKey &&
          (event.altKey ? key==='KeyM' : key==='KeyD'||key==='KeyK')) {
        const paragraph = key === 'KeyM';
        const selected = wordSurface.read(paragraph ? 'caret' : undefined);
        const dialog = selected && wordEditable() && wordSelectionDialogs(
          selected, keys.quickTools(selected), keys.view, host.model, wordNodes, documentRoot, paragraph,
        ).find(item => item.shortcut?.endsWith(key.slice(-1)));
        if (dialog) {
          event.preventDefault();
          event.stopPropagation();
          if (!event.repeat) { host.formatBar?.(); dialog.run?.() }
          return true;
        }
      }
    }
    const strikeKey=event.shiftKey && event.key.toLowerCase()==='x';
    const scriptKey=event.code==='Equal'||event.key==='='||event.shiftKey && event.key==='+';
    if (exclusive && !event.altKey && (strikeKey || scriptKey || !event.shiftKey && ['b', 'i', 'u'].includes(event.key.toLowerCase()))) {
      const selected = wordSurface.read('caret');
      if (!selected) return true;
      const collapsed = selected.range.start.paragraphId === selected.range.end.paragraphId
        && selected.range.start.offset === selected.range.end.offset;
      const parts = keys.joined() ?? selected.parts;
      const formatting = wordRunFormatting(parts, collapsed ? keys.typing ?? {} : undefined, wordRangeAllowed(host.model,parts));
      const key = event.key.toLowerCase();
      event.preventDefault();
      event.stopPropagation();
      if (event.repeat || !formatting.canFormat) return true;
      const position=event.shiftKey?'superscript':'subscript';
      if (scriptKey) lastWordFormat(tools).script=position;
      const changes = strikeKey ? formatting.patch({strike:!formatting.formats.every(r=>r.strike || r.doubleStrike), doubleStrike:false})
        : scriptKey ? formatting.patch({verticalAlign:formatting.uniform('verticalAlign') && formatting.format.verticalAlign===position?'baseline':position})
        : key === 'u' ? formatting.toggleUnderline() : formatting.toggle(key === 'b' ? 'bold' : 'italic');
      if (changes) app.act(() => tools.dispatch(changes));
      return true;
    }
    return false;
  }

  function objectKey(event: KeyboardEvent, object: HTMLElement): boolean {
    if (object.dataset.wordPicture && event.code==='KeyK' && !event.altKey && !event.shiftKey
      && (navigator.platform.startsWith('Mac') ? event.metaKey && !event.ctrlKey : event.ctrlKey && !event.metaKey)) {
      event.preventDefault();
      event.stopPropagation();
      const picture=host.wordPictures.get(object.dataset.wordPicture);
      if (picture && !event.repeat) linkWordPicture(keys.view,object,host.model,wordTarget,picture,wordEditable());
      return true;
    }
    if (object.dataset.wordDiagramNode && ['Escape', 'Delete', 'Backspace'].includes(event.key)) {
      event.preventDefault();
      event.stopPropagation();
      if (event.key === 'Escape') {
        clearDiagramNode(object);
        object.focus({ preventScroll: true });
        selectWord(object);
        syncRibbon();
      }
      return true;
    }
    if (wordFloatingDrawingKey(event, object)) {
      event.preventDefault();
      event.stopPropagation();
      return true;
    }
    const drawingId = object.dataset.wordPicture ?? object.dataset.wordGraphic;
    const mathId = event.target === object ? object.querySelector('math[data-word-math]')?.getAttribute('data-word-math') : undefined;
    if (mathId && (event.key === 'Delete' || event.key === 'Backspace')) {
      event.preventDefault();
      event.stopPropagation();
      const wordParagraph = object.closest<HTMLElement>('[data-paragraph]');
      const paragraphId = wordParagraph?.dataset.paragraph;
      const offset = wordParagraph && object.parentNode
        ? wordSourceOffset(wordParagraph, { node: object.parentNode, offset: Array.from(object.parentNode.childNodes).findIndex(child => child === object) }) : 0;
      const caret = paragraphId ? wordParagraphSelection(paragraphId, offset, offset) : undefined;
      const edit: WordCommand<'word.deleteMath'> = { kind: 'word.deleteMath', mathId };
      if (caret) app.act(() => host.applySelection(edit, caret, caret));
      else command({ command: edit });
      return true;
    }
    if (drawingId && (event.key === 'Delete' || event.key === 'Backspace') && host.model.trackChanges !== true) {
      event.preventDefault();
      event.stopPropagation();
      command({ command: { kind: 'word.deleteDrawing', drawingId } });
      return true;
    }
    const exitGraphic = event.key === 'Escape' && object.matches('[data-word-chart],[data-word-diagram],[data-word-embedded-object]');
    if (event.key === 'ArrowLeft' || event.key === 'ArrowRight' || exitGraphic) {
      const right = event.key !== 'ArrowLeft';
      const paragraph = object.closest<HTMLElement>('[data-paragraph]');
      const anchor = object.dataset.wordFloatingAnchor;
      if (paragraph?.hasAttribute('data-word-paper-text')) {
        event.preventDefault();
        documentRoot.focus({ preventScroll: true });
        const range = window.document.createRange();
        if (right) range.setStartAfter(object); else range.setStartBefore(object);
        range.collapse(true);
        const selection = window.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(range);
        selectWord(paragraph, selection);
        return true;
      }
      if (anchor) {
        event.preventDefault();
        const offset = right ? text(wordNodes.get(anchor)?.text).length : 0;
        host.place(wordParagraphSelection(anchor, offset, offset), true);
        return true;
      }
      if (object.matches('[data-word-text-box],[data-word-chart],[data-word-diagram],[data-word-embedded-object]')) {
        // A paragraph containing just an inline drawing may have no editable text of its own.
        event.preventDefault();
        const cell = object.closest('[data-word-cell]');
        const candidates = [...documentRoot.querySelectorAll<HTMLElement>('p[data-word-paper-text][data-paragraph]')]
          .filter(p => p.closest('[data-word-cell]') === cell &&
            !p.closest('.word-page-story,.word-page-notes,[data-word-graphic],[data-word-repeated-header],[hidden]'));
        const next = (right ? candidates : candidates.reverse()).find(p =>
          !p.contains(object) && !!(object.compareDocumentPosition(p) & (right ? Node.DOCUMENT_POSITION_FOLLOWING : Node.DOCUMENT_POSITION_PRECEDING)));
        const destination = next ?? (exitGraphic ? candidates.at(-1) : undefined);
        if (destination?.dataset.paragraph) {
          const offset = next && right ? wordFragmentStart(destination) : wordFragmentEnd(destination);
          host.place(wordParagraphSelection(destination.dataset.paragraph,offset,offset),true);
        } else if (exitGraphic) {
          object.removeAttribute('data-selected');
          documentRoot.focus({ preventScroll: true });
          selectWord(object.closest<HTMLElement>('[data-paragraph]') ?? undefined);
        }
        return true;
      }
    }
    return false;
  }

  function navigation(event: KeyboardEvent): boolean {
    // Locating a hit moves focus out of the modeless Find window and back
    // to the page. Escape still dismisses Find before exiting the story.
    if (event.key === 'Escape' && !event.defaultPrevented && (event.target === documentRoot ||
        event.target instanceof HTMLElement && !!event.target.closest('[data-paragraph]')) && keys.closeFind()) {
      event.preventDefault();
      event.stopPropagation();
      return true;
    }
    if (event.target === documentRoot && event.key === 'Escape') {
      if (wordEditable() && !event.defaultPrevented && !host.story && !wordTarget.cellRange
          && !host.drawing && !keys.cropping && !keys.boxActive) {
        const range=wordPaperSelection(documentRoot);
        if (range && (range.start.paragraphId!==range.end.paragraphId || range.start.offset!==range.end.offset)) {
          event.preventDefault();
          host.formatBar?.();
          keys.clearCopy();
          const focus=range.backward?range.start:range.end;
          host.place({start:focus,end:focus},true);
          return true;
        }
      }
      if (host.story) {
        event.preventDefault();
        keys.closeStory();
        return true;
      }
      const frame = wordSurface.bodyParagraph(window.getSelection()?.focusNode ?? null)?.closest<HTMLElement>('[data-word-text-edit]');
      if (frame) {
        event.preventDefault();
        window.getSelection()?.removeAllRanges();
        frame.focus({ preventScroll: true });
        selectWord(frame);
        return true;
      }
    }
    if (event.target === documentRoot && /^(Arrow|Home|End|Page|Tab)/u.test(event.key)) {
      keys.navigate();
      const next = wordEditable() ? moveWordPaperBoundary(documentRoot, event) : undefined;
      if (next) {
        selectWord(next, window.getSelection());
        return true;
      }
      if (wordEditable() && event.shiftKey && !event.altKey && !event.ctrlKey && !event.metaKey
        && (event.key === 'ArrowLeft' || event.key === 'ArrowRight')) {
        const selection = window.getSelection();
        if (selection && wordPaperSelection(documentRoot)) {
          const direction=event.key === 'ArrowLeft' ? 'left' : 'right';
          const {anchorNode,anchorOffset,focusNode,focusOffset}=selection;
          if (anchorNode && focusNode && wordSurface.bodyParagraph(anchorNode)!==wordSurface.bodyParagraph(focusNode)) {
            // Blink can reverse an existing backward range across editable
            // blocks. Move only its active end and retain the user's anchor.
            selection.collapse(focusNode,focusOffset);
            selection.modify('move',direction,'character');
            selection.setBaseAndExtent(anchorNode,anchorOffset,selection.focusNode??focusNode,
              selection.focusNode?selection.focusOffset:focusOffset);
          } else selection.modify('extend',direction,'character');
          event.preventDefault();
          return true;
        }
      }
      if (event.shiftKey && /^(Arrow|Home|End|Page)/u.test(event.key)) {
        const selection = window.getSelection();
        if (selection?.direction === 'none' && !selection.isCollapsed && selection.anchorNode && selection.focusNode && wordPaperSelection(documentRoot)) {
          selection.setBaseAndExtent(selection.anchorNode, selection.anchorOffset, selection.focusNode, selection.focusOffset);
        }
      }
    }
    if (event.key === 'F2' && keys.editBox(event.target)) {
      event.preventDefault();
      return true;
    }
    if (event.key === 'F2' && event.target === documentRoot) {
      const paragraph = wordSurface.bodyParagraph(window.getSelection()?.focusNode ?? null);
      if (paragraph?.hasAttribute('data-inline-editable')) {
        event.preventDefault();
        keys.editParagraph(paragraph);
        return true;
      }
    }
    if (event.key === 'Escape' && host.brush) {
      host.stopBrush();
      event.preventDefault();
      return true;
    }
    return false;
  }

  documentRoot.addEventListener('keydown', event => {
    if (host.file?.format !== 'docx' || event.isComposing || host.composing || event.keyCode === 229) return;
    const pictureCrop = keys.cropping;
    if (event.target===documentRoot && wordEditable() && !host.story && !event.defaultPrevented
        && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey && event.key.toLowerCase()==='a') {
      event.preventDefault();
      event.stopPropagation();
      keys.selectAll();
      return;
    }
    // Crop owns Enter before the ordinary picture-selection handler can consume it.
    if (pictureCrop && (event.key === 'Escape' || event.key === 'Enter')
      && (event.target === documentRoot || event.target instanceof Node && pictureCrop.frame.contains(event.target))) {
      event.preventDefault();
      event.stopPropagation();
      if (event.key === 'Escape' && pictureCrop.editor.cancelDrag()) return;
      if (event.key === 'Escape' && pictureCrop.editor.ratio) { keys.cancelCrop(); return }
      keys.applyCrop();
      return;
    }
    if (keys.equations.move(event)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (table.wordTableSelectionKey(event)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    const selectedObject = ':is([data-word-picture],[data-word-graphic],[data-word-equation-ordinal])[data-selected],[data-word-vml-move]:focus';
    const object = event.target instanceof Element && (event.target.closest<HTMLElement>(selectedObject)
      ?? (event.target === documentRoot && window.getSelection()?.isCollapsed ? documentRoot.querySelector<HTMLElement>(selectedObject) : null));
    if (object && !pictureCrop && object.hasAttribute('data-word-text-box')
      && (event.key === 'Enter' || event.key === 'F2') && !event.defaultPrevented
      && (event.target === object || event.target === documentRoot)
      && !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey && keys.editBox(object)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (event.key === 'Enter' && !event.ctrlKey && !event.metaKey && !event.altKey
      && event.target instanceof HTMLElement && event.target.isContentEditable
      && (event.target === documentRoot || event.target.hasAttribute('data-word-paper-text'))) {
      const range = wordPaperSelection(documentRoot);
      if (range) {
        event.preventDefault();
        event.stopPropagation();
        keys.input({ type: event.shiftKey ? 'insertLineBreak' : 'insertParagraph', text: '', range });
        return;
      }
    }
    if (!object && event.target === documentRoot && !event.defaultPrevented && wordEditable() && shortcut(event)) return;
    if (wordEditable() && (event.key === 'Enter' || event.key === ' ')
      && event.target instanceof HTMLElement && event.target.matches('[data-word-picture][role="group"]')) {
      event.preventDefault();
      selectWord(event.target);
      return;
    }
    if (object && !pictureCrop && wordEditable() && objectKey(event, object)) return;
    if (wordEditable() && event.target === documentRoot
      && !event.altKey && !event.metaKey && !event.ctrlKey && !event.shiftKey
      && (event.key === 'Backspace' || event.key === 'Delete')) {
      const range = wordPaperSelection(documentRoot);
      if (range) {
        event.preventDefault();
        event.stopPropagation();
        keys.input({ type: event.key === 'Backspace' ? 'deleteContentBackward' : 'deleteContentForward', text: '', range });
        return;
      }
    }
    if (navigation(event)) return;
    if (table.cellKey(event)) return;
    if (event.target === documentRoot && event.key === 'Tab' && !event.ctrlKey && !event.metaKey && !event.altKey
      && wordEditable() && !wordTarget.table) {
      const range = wordPaperSelection(documentRoot);
      if (range) {
        const { start, end } = range;
        const block = wordNodes.get(start.paragraphId);
        if (start.paragraphId === end.paragraphId && start.offset === 0 && end.offset === 0 && block?.numberingId) {
          const word = host.model;
          if (word.trackChanges !== true && obj(obj(word.settings).documentProtection).enforcement !== true) {
            const numbering = list(obj(word.numbering).instances).find(item => item.id === block.numberingId);
            const delta = event.shiftKey ? -1 : 1;
            if (list(numbering?.levels).some(level => level.index === number(block.numberingLevel) + delta)) {
              event.preventDefault();
              command({ command: { kind: 'word.editList', action: 'level', delta, startParagraphId: start.paragraphId, endParagraphId: end.paragraphId } });
              return;
            }
          }
        }
        if (!event.shiftKey) {
          event.preventDefault();
          keys.input({ type: 'insertText', text: '\t', range });
          return;
        }
      }
    }
    if (['Enter', 'Escape'].includes(event.key) && event.target instanceof HTMLElement && event.target.matches('.word-equation-linear')) {
      event.preventDefault();
      const address = host.equationAt(event.target);
      if (!address) return;
      if (event.key === 'Escape') keys.equations.discardDraft(address);
      else app.act(() => keys.equations.switchView(false, address));
      return;
    }
    if (event.key === 'Enter' && event.target instanceof HTMLElement && event.target.hasAttribute('data-word-equation-ordinal')) {
      event.preventDefault();
      selectWord(event.target);
      syncRibbon();
      host.activate('equation');
      return;
    }
    if (event.key === 'Enter' && keys.equations.editSlot(event.target)) { event.preventDefault(); return }
    const target = event.key === 'Enter' && event.target instanceof HTMLElement && wordPageStoryTarget(event.target);
    if (target) {
      event.preventDefault();
      keys.storyEditor.enter(event.target, target);
      return;
    }
    const paragraph = inputTarget(event.target);
    if (!paragraph || event.target !== paragraph || event.ctrlKey || event.metaKey || event.altKey) return;
    const starting = Array.from(event.key).length === 1;
    if (event.key !== 'F2' && (!starting || documentRoot.isContentEditable)) return;
    event.preventDefault();
    keys.editParagraph(paragraph, starting ? event.key : undefined);
  }, { signal: host.signal });
}
