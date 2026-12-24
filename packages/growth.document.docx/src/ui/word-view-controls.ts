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
import { optionalField, object as obj, records as list, type Fields } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordEditorHost } from './word-editor.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { createWordPairedView } from './word-paired-view.js';
import type { createWordComments } from './word-comments.js';
import type { createWordReview } from './word-review.js';

export type WordLayout = 'pages' | 'web' | 'outline';

interface Actions {
  range(): WordHistorySelection | undefined;
  visible(): WordHistorySelection | undefined;
  editable(): boolean;
  place(range: WordHistorySelection): boolean | undefined;
  remember(): void;
  sync(): void;
  tone(): string;
  readonly comments: ReturnType<typeof createWordComments>;
  readonly pair: ReturnType<typeof createWordPairedView>;
  readonly review: ReturnType<typeof createWordReview>;
  side(): string;
  fold(): boolean;
  toggleBreaks(): boolean;
  report(): void;
  refreshTools(): void;
  compare(): void;
  print(): Promise<void>;
}

export function wordViewControls(shell: WordEditorHost, ops: Actions) {
  const { app, host, tab, documentRoot, officeRibbon, workspace, inspector, properties, navigation, status,
    actions, bar, sourceStatus, scope: { id }, content, syncDisplay, controls, lifetime } = shell;
  const { toggle, show } = shell.view;
  const local = (caption: Caption) => officeLabel(app, caption);
  const wordPageStatus = element('span', 'word-page-status');
  const wordCountStatus = element('span', 'word-count-status');
  const wordDirtyStatus = element('span', 'word-dirty-status');
  const wordStatusTools = element('div', 'word-status-tools');
  wordDirtyStatus.setAttribute('role', 'status');
  sourceStatus.before(wordPageStatus, wordCountStatus, shell.fontWarning, wordDirtyStatus);
  bar.insertBefore(wordStatusTools, actions);
  const savedWord = app.storage(':document-word-page:' + id);
  let wordTitle: {original:string;shown:string}|undefined;
  const wordLayoutKey = savedWord + ':layout';
  const wordLayoutPreference = localStorage.getItem(wordLayoutKey);
  let wordLayout: WordLayout = wordLayoutPreference === 'web' || wordLayoutPreference === 'outline' ? wordLayoutPreference : 'pages';
  const wordToneKey = savedWord + ':paper-tone';
  let wordPaperTone = (localStorage.getItem(wordToneKey) ?? ops.tone()) === 'warm';
  let writing:{scrollTop:number;scrollLeft:number;ribbon:{current:string;folded:boolean};range?:WordHistorySelection}|undefined;
  const writingExit=button(local(['退出写作模式','Exit focus mode']),endWriting,undefined,'flat-button word-writing-exit');
  writingExit.hidden=true;
  const tempRibbon=button(local(['暂显功能区 F10','Show ribbon F10']),toggleWritingRibbon,undefined,'flat-button word-writing-tools');
  tempRibbon.hidden=true;
  status.insertBefore(writingExit,wordDirtyStatus);

  const writingReveal=button(local(['显示写作工具栏','Show focus mode ribbon']),toggleWritingRibbon,'chevron-down','word-writing-reveal');
  writingReveal.addEventListener('pointermove',event=>{
    if (writing && !event.buttons && host.dataset.wordWriting==='paper') toggleWritingRibbon();
  });
  host.append(writingReveal);
  status.insertBefore(tempRibbon,writingExit);
  function focusWritingCaret() {
    if(!writing||shell.disposed)return;
    const range=ops.range()??writing.range;
    if (!range||!ops.place(range)) documentRoot.focus({preventScroll:true});
  }
  function beginWriting() {
    if (writing) {endWriting();return}
    if (!ops.editable()) return;
    writing={scrollTop:documentRoot.scrollTop,scrollLeft:documentRoot.scrollLeft,ribbon:officeRibbon.snapshot(),...optionalField('range', ops.range())};
    host.dataset.wordWriting='paper';
    ops.sync();
    writingExit.hidden=tempRibbon.hidden=false;
    focusWritingCaret();
  }
  function toggleWritingRibbon() {
    if (!writing) return;
    const reveal=host.dataset.wordWriting==='paper';
    host.dataset.wordWriting=reveal?'ribbon':'paper';
    if (reveal) officeRibbon.activate('home');
    tempRibbon.setAttribute('aria-pressed',String(reveal));
    focusWritingCaret();
  }
  function endWriting() {
    if (!writing) return;
    const prior=writing;
    delete host.dataset.wordWriting;
    writingExit.hidden=tempRibbon.hidden=true;
    tempRibbon.removeAttribute('aria-pressed');
    writing=undefined;
    ops.sync();
    officeRibbon.restore(prior.ribbon);
    requestAnimationFrame(()=>{
      if (shell.disposed || writing) return;
      if (ops.editable()) {
        const target=ops.range()??prior.range;
        if (!target||!ops.place(target)) documentRoot.focus({preventScroll:true});
      }
      documentRoot.scrollTo(prior.scrollLeft,prior.scrollTop);
    });
  }
  host.addEventListener('keydown',event=>{
    if (!writing ||event.isComposing||event.defaultPrevented||host.querySelector('dialog[open]')||
        host.ownerDocument.querySelector('.menu[role=menu],.form-popover,.office-command-search')||
        event.target instanceof Element && event.target.closest('input,textarea,select,[role=menu]')) return;
    if (event.key==='F10'&&!event.shiftKey || event.key==='Escape') {
      event.preventDefault();event.stopPropagation();
      if (event.key==='F10'||host.dataset.wordWriting==='ribbon') toggleWritingRibbon();
      else endWriting();
    }
  },{capture:true,signal:lifetime});
  let pairButton: HTMLButtonElement | undefined;
  const wordPrintButton = button(app.tr('printPreview'), () => app.act(ops.print), 'printer');
  const wordNavigation = button(local(['文档导航', 'Document navigation']), () => toggle('navigation'), 'panel-left');
  const setWordLayout = (layout: WordLayout) => {
    const range = ops.visible();
    ops.remember();
    wordLayout = wordLayout === layout ? 'pages' : layout;
    localStorage.setItem(wordLayoutKey, wordLayout);
    controls(); content();
    (layout === 'web' ? wordWebLayout : wordOutlineLayout).focus({ preventScroll: true });
    if (range) ops.place(range);
  };
  const wordWebLayout = button(local(['网页布局', 'Web layout']), () => setWordLayout('web'), 'globe');
  const wordOutlineLayout = button(local(['大纲视图', 'Outline view']), () => setWordLayout('outline'), 'list-tree');
  const toggleWordBreakRules = () => {
    const range = ops.visible();
    if (!ops.toggleBreaks()) return;
    controls();
    content();
    if (range) ops.place(range);
    ops.report();
  };
  const wordTone = button(local(['护眼色', 'Paper tint']), () => {
    wordPaperTone = !wordPaperTone;
    localStorage.setItem(wordToneKey, wordPaperTone ? 'warm' : 'original');
    syncDisplay();
  }, 'sun');
  const wordCommentsButton = button(local(['批注窗格', 'Comments pane']), () => ops.comments.toggle(), 'message-square');
  const wordCompareButton = button(local(['比对 DOCX', 'Compare DOCX']), () => ops.compare(), 'files');

  function layoutPanels(showPropertiesWidth: (visible: boolean) => void) {
    const edit = shell.document?.mode === 'edit';
    workspace.toggleAttribute('data-word-nav-right',ops.side()==='right');
    navigation.hidden = !show('navigation');
    wordNavigation.setAttribute('aria-pressed', String(show('navigation')));
    (pairButton ??= ops.pair.button()).setAttribute('aria-pressed',String(ops.pair.paired()));
    wordWebLayout.setAttribute('aria-pressed', String(wordLayout === 'web'));
    wordOutlineLayout.setAttribute('aria-pressed', String(wordLayout === 'outline'));
    if (app.activeEditorFile()?.resource===id && host.isConnected) {
      app.publishWordTabs(tab);
      const owner=host.ownerDocument;
      const shown=tab.name+' · mokrew';
      wordTitle={original:wordTitle?.original??owner.title,shown};
      if (owner.title!==shown) owner.title=shown;
    }
    wordTone.setAttribute('aria-pressed', String(wordPaperTone));
    workspace.dataset.wordPaperTone = wordPaperTone ? 'warm' : 'original';
    wordCommentsButton.setAttribute('aria-pressed', String(ops.comments.open));
    properties.hidden = !edit || !show('properties') || ops.comments.open;
    const foldedProperties = ops.fold();
    properties.toggleAttribute('data-word-properties-collapsed', foldedProperties);
    inspector.hidden = foldedProperties;
    showPropertiesWidth(!properties.hidden && !foldedProperties);

    workspace.toggleAttribute('data-word-table-gridlines', edit && show('grid'));
    workspace.toggleAttribute('data-word-field-shading', edit && show('fieldShading'));
    ops.refreshTools();
  }

  return {
    wordStatusTools, wordPageStatus, wordCountStatus, wordDirtyStatus, savedWord,
    beginWriting, endWriting, toggleWordBreakRules, layoutPanels, toggleTint: () => wordTone.click(),
    get writing() { return Boolean(writing) },
    get layout() { return wordLayout },
    get warm() { return wordPaperTone },
    restoreLayout(content: Fields) {
      if (wordLayoutPreference) return;
      const sourceView = obj(obj(obj(content.word).settings).view).mode;
      if (sourceView === 'web' || sourceView === 'outline') wordLayout = sourceView;
    },
    readingTools() {
      const { snapshot } = shell;
      return [wordNavigation, wordWebLayout, wordOutlineLayout, wordTone, (pairButton ??= ops.pair.button()), wordPrintButton, wordCompareButton, ...(list(obj(snapshot.word).comments).length ? [wordCommentsButton] : []),
        ...(list(obj(snapshot.word).revisions).length || list(obj(snapshot.word).comments).length ? [ops.review.modeButton()] : [])];
    },
    dispose() {
      if (wordTitle && host.ownerDocument.title === wordTitle.shown) host.ownerDocument.title = wordTitle.original;
    },
  };
}
