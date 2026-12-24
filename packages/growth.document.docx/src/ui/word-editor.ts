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
import { readPositions, readPreview, readWordAsset } from './word-action-results.js';
import { wordValues } from './word-values.js';
import { wordViewRevisions } from './word-view-revisions.js';
import { wordFontStatus } from './word-typography.js';
import { wordFinalNotice } from './word-final.js';
import { wordWindowState, wordViewRanges } from './word-window-state.js';
import { wordConversationAnchor, revealWordAnchor } from './word-conversation.js';
import { wordFileCommands } from './word-file-commands.js';
import { createWordFileSession } from './word-file-session.js';
import { wordMergeActions } from './word-merge-actions.js';
import { wordTemplateMenu } from './word-template-menu.js';
import { wordPreferences } from './word-preferences.js';
import { wordMenuCommands } from './word-ribbon-menu.js';
import { wordRibbon } from './office-word.js';
import { createWordBlockRenderer } from './word-block-renderer.js';
import { createWordComments } from './word-comments.js';
import { mountWordControlHandoff } from './word-control-handoff.js';
import { createWordDrawingTools } from './word-drawing-tools.js';
import { createWordEditMode, type WordViewportAnchor } from './word-edit-mode.js';
import { createWordEditing, type WordEditingContext } from './word-editing.js';
import { createWordEquationEditor } from './word-equation-editor.js';
import { createWordFieldController } from './word-field-controller.js';
import { wordMarkOptions } from './word-formatting-marks.js';
import { mountWordPropertyFold, renderWordInspector } from './word-inspector.js';
import { createWordMailMerge } from './word-mail-merge.js';
import { createWordNavigation } from './word-navigation.js';
import { renderWordObjects } from './word-object-pane.js';
import { createWordOutlineTools } from './word-outline-tools.js';
import { createWordPageEditor, type WordPageStoryEdit } from './word-page-editor.js';
import { mountWordPageTargets } from './word-page-targets.js';
import { createWordPagination } from './word-pagination.js';
import { createWordPairedView } from './word-paired-view.js';
import { wordPaperControls } from './word-paper-controls.js';
import { wordPaperSelection, type WordHistorySelection } from './word-paper-input.js';
import { trackWordCaretOnResize } from './word-paper-navigation.js';
import { reserveSelectionBand } from './word-paper-selection-band.js';
import { mountWordPaperSelection } from './word-paper-selection.js';
import { mountWordPaperTools } from './word-paper-tools.js';
import { createWordParagraphLayout } from './word-paragraph-layout.js';
import { wordBoxParagraphId, wordParagraphSelection, type WordParagraphIndex } from './word-paragraphs.js';
import { showWordSelectionSlides, wordSelectionSlides } from './word-presentation-preview.js';
import { createWordPrinter } from './word-printer.js';
import { wordQuickAccess, wordQuickActions } from './word-quick-access.js';
import { createWordReview, resolvedWordRange } from './word-review.js';
import { createWordSearch } from './word-search.js';
import { createWordSelectionCommands } from './word-selection-commands.js';
import { createWordSelectionSurface } from './word-selection-surface.js';
import { type WordPaperFocus } from './word-selection-target.js';
import { installWordStatusMenu } from './word-status.js';
import { createWordWindowCommands } from './word-window-commands.js';
import { type WordSelection } from './word-workbench.js';
import { createWordWorkspace } from './word-workspace.js';
import { wordRevisionMembers } from '@mokrew/docx-shared/revision-selection';
import type { createPrintPreviews } from '@mokrew/document/ui/office-print';
import type { OfficeDisplay, OfficeView } from '@mokrew/document/ui/office-workbench';
import type { Caption } from '@mokrew/workbench/ui/values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import { toolOwnerArgs } from '@mokrew/workbench/workbench';
import { optionalField, isList, itemAt, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';

import { wordViewControls, type WordLayout } from './word-view-controls.js';
type WindowActions = Parameters<typeof createWordWindowCommands>[2];
export type WordEditorHost = Pick<WordEditingContext, 'app' | 'host' | 'tab' | 'documentRoot' | 'ribbon' | 'scope' | 'lifetime'
  | 'images' | 'pending' | 'read' | 'paintSignal' | 'scheduleRibbon'> &
  Pick<WindowActions, 'officeRibbon' | 'undo' | 'redo' | 'fileCommands'> & {
    view: OfficeView;
    printPreviews: ReturnType<typeof createPrintPreviews>;
    readonly document: NonNullable<WordEditingContext['document']> & { cursor: number; docxRecovery?: { source?: string } } | undefined;
    readonly snapshot: Fields;
    readonly disposed: boolean;
    readonly switchingMode: boolean;
    readonly ribbonPaints: number;
    bar: HTMLElement;
    mode: HTMLButtonElement;
    center: HTMLElement;
    ruler: HTMLElement;
    navigation: HTMLElement;
    navContent: HTMLElement;
    properties: HTMLElement;
    propertiesTitle: HTMLElement;
    inspector: HTMLElement;
    reading: HTMLElement;
    workspace: HTMLElement;
    status: HTMLElement;
    actions: HTMLElement;
    sourceStatus: HTMLElement;
    fontWarning: HTMLButtonElement;
    controls(): void;
    content(): void;
    syncDisplay(): void;
    syncRibbon(): void;
    flushWordRibbon(): void;
    refreshWordSelection(sameRun?: boolean): void;
    renderInspector(): void;
    command(data: Fields): void;
    applyCommand(data: Fields, options?: {
      word?: { before?: WordHistorySelection; after?: WordHistorySelection };
      prepareWord?: Parameters<WordEditingContext['enqueue']>[0];
    }): Promise<void>;
    reload: WordEditingContext['reload'];
    commitInput(wait?: boolean): Promise<void> | undefined;
    referenceAction(target: Element, separated?: boolean): MenuAction | undefined;
    quickSave: HTMLButtonElement;
    shortcutPrefix: string;
    saveCurrentAs(): void;
    switchDocumentMode(): Promise<void>;
    importPdf?: (render: (word: Fields, viewport: HTMLElement) => HTMLElement[]) => void;
    readOfficeFile(path: string, extensions: readonly string[]): Promise<import('@mokrew/document/ui/office-workbench').OfficeFile>;
    fieldSource: OfficeView['file'];
    panelReady(id: string): Promise<void> | undefined;
    found(value: string): void;
    openPage: ((page: number) => void) | undefined;
  };

export function createWordEditor(shell: WordEditorHost) {
  const { app, scope, tab, host, documentRoot, ribbon, lifetime, officeRibbon, undo, redo,
    printPreviews, view, bar, mode, center, ruler, navigation, navContent, properties, propertiesTitle,
    inspector, reading, workspace, status, actions, fontWarning, content, syncDisplay, syncRibbon, scheduleRibbon, flushWordRibbon, refreshWordSelection,
    renderInspector, command, applyCommand, commitInput, referenceAction,
    fileCommands } = shell;
  const { tools, pageTools, show, toggle } = view;
  const { id } = scope;
  const local = (caption: Caption) => officeLabel(app, caption);

  let drawing: ReturnType<typeof createWordDrawingTools>;
  let wordNav: ReturnType<typeof createWordNavigation>;
  let wordSearch: ReturnType<typeof createWordSearch>;
  let wordPageEditor: ReturnType<typeof createWordPageEditor>;
  let wordViewportToRestore: WordViewportAnchor | undefined;
  let wordMode: ReturnType<typeof createWordEditMode>;
  let wordTargets: ReturnType<typeof mountWordPageTargets> | undefined;

  const { rememberWordRange, recoverWordRange } = wordViewRanges(app.storage(':word-view-range:' + id));
  let paperTools: ReturnType<typeof mountWordPaperTools> | undefined;
  let wordActions: ReturnType<typeof createWordSelectionCommands>;
  const wordPreferenceKey=app.storage(':docx-view:'+(tab.path||id));
  let markFilter:ReturnType<typeof wordMarkOptions>|undefined;
  const wordMarks=()=>markFilter??=wordMarkOptions(wordPreferenceKey+':word-mark-kinds',()=>show('marks'),enabled=>{
    if (show('marks')!==enabled) toggle('marks');
    else { paperTools?.refreshMarks?.(); syncRibbon() }
  });
  let pagination: ReturnType<typeof createWordPagination>;
  let wordFields: ReturnType<typeof createWordFieldController>;
  const wordFocus: WordPaperFocus = {};
  let paperSelection: ReturnType<typeof mountWordPaperSelection>;
  const wordTarget: WordSelection = {};
  let wordObjectInspector = false;
  // Keep the last focused MathML term while the ribbon owns keyboard focus.
  documentRoot.addEventListener('focusin',event=>{
    if (!(event.target instanceof Element)) return;
    const term=event.target.closest('[data-word-math-slot][tabindex]');
    if (term) {
      wordFocus.term=term;
      paperSelection.selectWord(term);
    } else if (event.target.matches('[data-word-equation-ordinal]')) delete wordFocus.term;
  }, { signal: lifetime });
  let markupSelection: { revision: number; range: WordHistorySelection } | undefined;
  let equations: ReturnType<typeof createWordEquationEditor>;
  let wordBlocks: ReturnType<typeof createWordBlockRenderer>;
  let wordMailMerge: ReturnType<typeof createWordMailMerge> | undefined;
  let wordReview: ReturnType<typeof createWordReview>;
  const wordFormsProtected = () => {
    const protection = obj(obj(obj(shell.snapshot.word).settings).documentProtection);
    return protection.enforcement === true && protection.edit === 'forms';
  };
  const finalProperty = () => shell.document?.format==='docx' ?
    list(obj(obj(shell.snapshot.wordPackage).properties).custom).find(entry=>text(entry.name).toLowerCase()==='_markasfinal') : undefined;
  const wordFinal = () => ['true','1'].includes(String(finalProperty()?.value).toLowerCase());
  const wordEditable = () => shell.document?.format === 'docx' && shell.document.mode === 'edit' && !wordFinal() && wordReview.mode === 'markup'
    && !wordMailMerge?.previewing && !wordFormsProtected();

  let wordComments: ReturnType<typeof createWordComments>;

  let wordPair: ReturnType<typeof createWordPairedView>;
  const paragraphs: WordParagraphIndex = {
    wordNodes: new Map<string, Fields>(), wordControlParagraphs: new Map<string, Fields>(), wordTextBoxParagraphs: new Map<string, { drawingId: string; index: number; }>(),
    wordPageStoryParagraphs: new Map<string, { target: import('./word-page-story.js').WordPageStory; index: number; }>(), wordNoteParagraphs: new Map<string, { noteType: "footnote" | "endnote"; noteId: string; paragraph: number; }>(),
  };
  const { wordNodes, wordControlParagraphs, wordTextBoxParagraphs, wordPageStoryParagraphs, wordNoteParagraphs } = paragraphs;
  let wordStoryEdit: (WordPageStoryEdit & { bodyRange?: WordHistorySelection; bodyScroll: { left: number; top: number } }) | undefined;
  let wordBodyRange: WordHistorySelection | undefined;
  const wordPictures = new Map<string, Fields>();
  const originalPictures = new Map<string, { width:number; height:number; rotation:number }>();
  const wordGraphics = new Map<string, Fields>();
  let wordStatus: ReturnType<typeof installWordStatusMenu>;
  let wordWorkspace: ReturnType<typeof createWordWorkspace>;
  let paragraphLayout: ReturnType<typeof createWordParagraphLayout>;
  let beforeContents:WordHistorySelection|undefined;
  let outlineTools: ReturnType<typeof createWordOutlineTools>;
  let wordWebEditing = false;
  let wordWindowCommands: ReturnType<typeof createWordWindowCommands>;

  function currentWordRange(): WordHistorySelection | undefined {
    if (!wordEditable() || wordTarget.picture || wordTarget.attachment || wordTarget.chart || wordTarget.diagram || wordTarget.shape) return undefined;
    const range = wordPaperSelection(documentRoot) ?? wordSurface.visibleTextRange();
    if (wordTarget.textBox && !wordTextBoxParagraphs.has(text(wordTarget.paragraph?.id))) return;
    if (range) return wordActions.activeWordRanges()?.captured ?? range;
    if (wordTarget.revisionRange) return { ...wordTarget.revisionRange, ...optionalField('backward', wordTarget.backward) };
    const id = text(wordTarget.paragraph?.id);
    if (id) return wordParagraphSelection(id,wordTarget.start ?? 0,wordTarget.end ?? 0);
    return undefined;
  }
  async function commitInlineWordInput(): Promise<void> {
    commitInput();
    await Promise.resolve().then(() => shell.pending);
  }
  function locateWordReview(id?: string, members?: string[], resolvedIndex?: number): void {
    const revision = list(obj(shell.snapshot.word).revisions).find(item => item.id === id);
    const hits = members ?? (revision ? wordRevisionMembers(revision).map(member => text(member.id)) : []);
    if (id && !wordTargets?.locate(hits)) return;
    if (!id) documentRoot.querySelector('[data-word-revision-located]')?.removeAttribute('data-word-revision-located');
    wordReview.select(id, resolvedIndex);
    // The highlighted change and the Accept/Reject commands must switch
    // together. A later animation frame can replace a button during a click.
    scheduleRibbon();
    flushWordRibbon();
  }
  function toggleOutline() {
    switchWordEditLayout(outlineTools.enabled() ? 'pages' : 'outline');
  }
  function switchWordEditLayout(layout:WordLayout) {
    if (shell.document?.format!=='docx' || shell.document.mode!=='edit' || wordEditing.typing.events.composing || wordStoryEdit) return;
    const range = currentWordRange();
    wordViewportToRestore = pagination.anchor();
    if (outlineTools.enabled() !== (layout === 'outline')) outlineTools.toggle();
    wordWebEditing = layout === 'web';
    content();
    if (range) wordTargets?.place(range,true);
    syncRibbon();
    officeRibbon.activate(outlineTools.enabled()?'word-outline':'view');
  }
  function closeWordPageStory(): void {
    wordEditing?.clipboard.closeResult();
    const previous = wordStoryEdit;
    wordStoryEdit = undefined;
    wordBodyRange = undefined;
    wordSearch.changeStory();
    wordEditing.typing.navigate();
    content();
    // Restore the old viewport first. Edits made in a story can move the
    // body selection to another page, so reveal its current position last.
    if (previous) documentRoot.scrollTo(previous.bodyScroll);
    if (previous?.bodyRange) wordTargets?.place(previous.bodyRange, true);
  }

  const preferences = wordPreferences(app);
  const controls = wordViewControls(shell, {
    range: currentWordRange, editable: wordEditable, tone: preferences.tone,
    place: range => wordTargets?.place(range, true),
    visible: () => wordSurface.visibleTextRange(),
    remember: () => { wordViewportToRestore = pagination.anchor() },
    sync: () => wordWindowCommands.sync(),
    get comments() { return wordComments },
    get pair() { return wordPair },
    get review() { return wordReview },
    side: () => wordNav.side,
    fold: () => wordFold.sync(),
    toggleBreaks() {
      if (wordEditing.typing.events.composing || wordStoryEdit) return false;
      wordViewportToRestore = pagination.anchor();
      pagination.toggleBreaks();
      return true;
    },
    report: () => pagination.reports.schedule(),
    refreshTools() { paperTools?.refreshRulers?.(); paperTools?.refreshMarks?.() },
    compare: () => files.chooseWordComparison(),
    print: () => printWordDocument(),
  });
  const { savedWord, wordCountStatus, wordPageStatus, wordDirtyStatus, wordStatusTools, beginWriting, toggleWordBreakRules } = controls;
  const wordSurface = createWordSelectionSurface(documentRoot, paragraphs, wordEditable);
  const revisions = wordViewRevisions(shell, {
    get editing() { return wordEditing },
    get mailMerge() { return wordMailMerge },
    get review() { return wordReview },
    target: wordTarget, editable: wordEditable, recover: recoverWordRange,
    restoreLayout: content => controls.restoreLayout(content),
  });
  const wordSession: WordEditingContext = {
    formatBar: undefined,
    tab, ribbon, stopPlacement: () => drawing.cancelBox(),
    scope,
    get paintSignal() { return shell.paintSignal },
    get pagination() { return pagination },
    get targets() { return wordTargets },
    get typography() { return revisions.typography },
    get images() { return shell.images },
    get package() { return obj(shell.snapshot.wordPackage) },
    openPage: page => shell.openPage?.(page),
    commitInline: commitInlineWordInput,
    refreshStatus: () => { wordStatus?.refresh(); scheduleRibbon() },
    app, host, documentRoot, lifetime: lifetime, paragraphs, wordSurface, wordTarget,
    wordEditable, currentWordRange, read: shell.read,
    get inStory() { return Boolean(wordStoryEdit) },
    get review() { return wordReview },
    get markupRevision() { return revisions.markupRevision },
    get previewing() { return Boolean(wordMailMerge?.previewing) },
    graphics: wordGraphics, pictures: wordPictures, remember: rememberWordRange, locateReview: locateWordReview,
    finalizedProperty: () => wordFinal() ? text(finalProperty()?.name) : undefined,
    selectComment: id => wordComments.select(id),
    chooseGroup: frame => drawing.grouping.choose(frame, false),
    activateDrawing(tab) { flushWordRibbon(); officeRibbon.activate(tab) },
    get pending() { return shell.pending },
    formsProtected: wordFormsProtected, overtype: () => wordStatus.overtype(), scheduleRibbon,
    history: direction => command({direction}),
    positions: revision => app.api('document.status', {...scope, wordFromRevision: revision}).then(readPositions),
    reload: movement => shell.reload(movement),
    enqueue: prepareWord => applyCommand({}, { prepareWord }),
    get model() { return obj(shell.snapshot.word) },
    get document() { return shell.document },
    get selection() { return paperSelection },
    place: (range, reveal) => wordTargets?.place(range, reveal) ?? false,
    refreshMenu: () => wordWindowCommands?.sync(true),
    write: (edit, selection) => applyCommand(edit, { ...optionalField('word', selection) }),
  };
  const wordEditing = createWordEditing(wordSession, applyCommand);
  drawing = createWordDrawingTools(wordSession, wordEditing, {
    officeRibbon, syncRibbon,
    updateObjects() { if (wordObjectInspector && !properties.hidden) renderInspector() },
    leaveParagraph: () => paragraphLayout.leave(),
    clearBorder: () => paperTools?.clearBorder?.(),
  });
  const holdWordRefresh = mountWordControlHandoff(wordSession, wordEditing, properties, flushWordRibbon);
  wordMode = createWordEditMode(wordSession, wordEditing, {
    mode, anchor: () => pagination.anchor(),
    get bodyRange() { return wordStoryEdit?.bodyRange },
    leaveStory(anchor) { wordViewportToRestore = anchor; wordStoryEdit = undefined },
  });
  pagination = createWordPagination(wordSession, wordEditing, {
    savedWord, wordFocus, wordPageStatus, wordStatusTools, pageTools, flushWordRibbon, content, wordCountStatus,
    preserveEquationFocus: () => equations.preserveFocus(),
    get blockingTool() { return !!(drawing.placing || drawing.crop || drawing.borderMode || drawing.grouping.boxActive()) },
    get ribbonPaints() { return shell.ribbonPaints },
    invalidateText() {
      wordSearch.invalidate();
      shell.found('');
      wordActions.copySelection.clear();
      paperTools?.refreshMarks?.();
      wordMode.restored();
    },
    refreshRibbon: refreshWordSelection,
    get layout() { return controls.layout },
    get fields() { return wordFields },
    get outline() { return outlineTools },
    get blocks() { return wordBlocks },
    get nav() { return wordNav },
    get pair() { return wordPair },
    showingMarks: () => show('marks'),
    refreshRulers: () => paperTools?.refreshRulers?.(),
    refreshStatus: () => wordStatus?.refresh(),
    restore: anchor => { wordViewportToRestore = anchor },
  });
  const printWordDocument = createWordPrinter(wordSession, printPreviews, {
    input: wordEditing.typing.events, showingCodes: () => wordFields.codes || wordFields.indexMarks,
    restoreFile: () => wordWorkspace.wordFileReturn(),
  });
  wordFields = createWordFieldController(wordSession, {
    wordFocus, content, syncRibbon,
    focusMissingReference: field => wordActions.focusMissingReference(field),
  });
  const files = createWordFileSession(shell, wordDirtyStatus, wordEditable, switching => wordWorkspace.wordFileReturn(switching));
  const { encryptCopy, wordDetails, chooseWordComparison } = files;
  wordWorkspace = createWordWorkspace(wordSession, wordEditing, {
    view, navigation, properties, workspace, wordPreferenceKey, officeRibbon, syncDisplay, syncRibbon,
    canRestoreWordOutline(id) {
      const ids = obj(shell.snapshot.wordEditHints).restorableBodyOutlines;
      return !wordSession.inStory && isList(ids) && ids.includes(id);
    },
    get nav() { return wordNav },
    grouping: drawing.grouping,
    get objectsSelected() { return wordObjectInspector },
    selectObjects() {
      if (wordComments.open) wordComments.toggle();
      if (wordObjectInspector && show('properties')) { toggle('properties'); return }
      wordObjectInspector = true;
      if (!show('properties')) toggle('properties');
      else { renderInspector(); syncRibbon() }
    },
    toggleBox: drawing.toggleBox,
    goto: () => wordSearch.advanced(false, true, true),
    openDocument: files.openLocalWordDocument,
    ...optionalField('importPdf', shell.importPdf && (() => shell.importPdf?.((word, viewport) => pagination.renderWordPapers(word, viewport, false, true, true)))),
    fieldSource: shell.fieldSource,
    exportPdf: () => printWordDocument(undefined, 'pdf'),
  });
  const wordView = wordWorkspace.wordView;
  const templates = wordTemplateMenu(wordSession, () => wordWorkspace.wordFileReturn(true));
  const canMarkFinal = () => !tab.readOnly && wordReview.mode === 'markup' && !wordMailMerge?.previewing && !wordFormsProtected();
  const final = wordFinalNotice(shell, canMarkFinal, wordFinal, finalProperty);
  const fileMenu = wordFileCommands(shell, files, {
    workspace: wordWorkspace, print: printWordDocument, templates, preferences,
    editable: wordEditable, finalized: wordFinal, canMarkFinal, finalPrompt: final.prompt,
    get reviewCaption() { return wordReview.caption },
  });
  wordActions = createWordSelectionCommands(wordSession, wordEditing, {
    menuCommands: () => { flushWordRibbon(); return wordMenuCommands(app, officeRibbon.commands) },
    wordView, restoreFile: () => wordWorkspace.wordFileReturn(), reading, navigation, properties, pen: drawing.pen, reference: referenceAction,
    settleFields: wordFields.settle, crop: drawing.startCrop, closeStory: closeWordPageStory,
    resource: resource => app.api('document.resource', { ...scope, resource }, shell.paintSignal).then(readWordAsset),
    get signal() { return shell.paintSignal },
    statusAnchor: fontWarning,
    get equations() { return equations },
    get comments() { return wordComments },
    get previewBorder() { return drawing.preview },
    get pageEditor() { return wordPageEditor },
    get cropping() { return Boolean(drawing.crop) },
    openProperties() {
      if (wordComments.open) wordComments.toggle();
      wordObjectInspector = false;
      if (!show('properties')) toggle('properties');
      else { renderInspector(); syncRibbon() }
    },
  });
  const { focusMissingReference, followWordLink, editWordTextBox,
    prepareWordQuickAction, wordQuickTools, showWordFormatBar } = wordActions;
  actions.prepend(wordEditing.typing.recovery);
  status.insertBefore(wordEditing.proofing.control, wordDirtyStatus);
  const wordFold = mountWordPropertyFold(propertiesTitle, inspector, local, () => {
    const range = currentWordRange();
    syncDisplay();
    if (range) wordTargets?.place(range, false);
  });
  wordSearch = createWordSearch({
    app, host, documentRoot, signal: lifetime, tools, wordTarget, wordNodes, wordEditable,
    currentWordRange, visibleWordAnchor: wordSurface.visibleAnchor,
    word: () => obj(shell.snapshot.word), revision: () => shell.document?.revision, editingStory: () => wordStoryEdit,
    navigationFind: () => wordNav.mode === 'find' && !navigation.hidden ? wordNav.find : undefined,
    refreshNavigation: () => wordNav.refreshSearch(),
    place: range => wordTargets?.place(range, true),
    stream: () => wordTargets?.stream, page: () => pagination.page, papers: () => pagination.pages,
    openPage: page => shell.openPage?.(page), selectComment: id => wordComments.select(id),
    found: shell.found, edit: command => applyCommand({ command }),
  });
  wordPageEditor = createWordPageEditor({
    app, host, documentRoot, wordView, currentWordRange, wordEditable, wordFocusElement: wordSurface.focusElement,
    word: () => obj(shell.snapshot.word), editing: () => wordStoryEdit, pages: () => pagination.pages,
    page: () => pagination.page, section: () => wordFocus.section,
    paragraphIndex: id => wordPageStoryParagraphs.get(id)?.index,
    register(id,block,target,index) {
      wordNodes.set(id, { ...block, id });
      wordPageStoryParagraphs.set(id, { target, index });
    },
    select: (id,offset) => { wordEditing.edits.selection = wordParagraphSelection(id,offset,offset); },
    enter(region, editing, id, offset) {
      wordSearch.changeStory(region);
      wordEditing.typing.current = undefined;
      wordStoryEdit = { ...editing,
        ...optionalField('bodyRange', wordStoryEdit?.bodyRange ?? wordBodyRange ?? currentWordRange()),
        bodyScroll: wordStoryEdit?.bodyScroll ?? { top: documentRoot.scrollTop, left: documentRoot.scrollLeft } };
      wordEditing.edits.selection = wordParagraphSelection(id, offset, offset);
      content();
      syncRibbon();
      officeRibbon.activate('story');
    },
    openPage: page => shell.openPage?.(page),
    close: closeWordPageStory,
    edit: command => applyCommand({ command }),
    layout() { syncRibbon(); paragraphLayout.startStory(); },
  });
  wordNav = createWordNavigation({
    documentName:()=>shell.document?.name ?? '', paragraphId:()=>text(wordTarget.paragraph?.id),
    app, host, navigation, navContent, documentRoot, savedWord, wordEditable, currentWordRange,
    selectWordCells: (cell, range) => paperSelection.selectWordCells(cell, range),
    edit: (command, range) => applyCommand({ command }, { ...optionalField('word', range && { before: range, after: range }) }),
    placeWordRange: range => wordTargets?.place(range, true),
    searchOpen: () => wordSearch.open, searchSource: wordSearch.source,
    advancedWordSearch: wordSearch.advanced, dismissWordSearch: wordSearch.dismiss, focusMissingReference, followWordLink,
  });
  officeRibbon.attachWord(wordQuickAccess, wordQuickActions(shell, files, printWordDocument), () => wordWorkspace.wordFileReturn());
  paperSelection = mountWordPaperSelection({
    extend: event => wordActions.copySelection.extend(event, ranges => !!wordActions.collectedWordTarget(ranges, true)),
    keys: {
      joined: () => wordActions.activeWordRanges()?.parts,
      view: wordView,
      get markup() { return wordReview.mode === 'markup' },
      get typing() { return wordEditing.typing.current?.format },
      get cropping() { return drawing.crop },
      get equations() { return equations },
      get storyEditor() { return wordPageEditor },
      get boxActive() { return drawing.grouping.boxActive() },
      selectAll: () => wordActions.selectWordScope('all'),
      cancelCrop: () => drawing.closeCrop(),
      applyCrop: drawing.applyCrop,
      editBox: editWordTextBox,
      editParagraph: wordEditing.paragraph.edit,
      input: wordEditing.typing.input,
      print: action => printWordDocument(undefined, action),
      target: wordEditing.clipboard.selection,
      async paste(selected, at, special) {
        if (special) await wordEditing.clipboard.special(documentRoot, false, selected, selected.anchor());
        else if (await prepareWordQuickAction(selected)) await wordEditing.clipboard.paste('plain', undefined, at, selected.range);
      },
      quickTools: wordQuickTools,
      closeFind() {
        if (!wordSearch?.open) return false;
        wordSearch.close();
        return true;
      },
      clearCopy: () => wordActions.copySelection.clear(),
      closeStory: closeWordPageStory,
      navigate() { wordEditing.typing.navigate() },
    },
    revealPage(page) { if (page !== pagination.page) shell.openPage?.(page) },
    panel: host, groupMembers: () => drawing.grouping.ids(),
    app, documentRoot, signal: lifetime, paragraphs, wordTarget, wordCarets: wordEditing.paragraph.carets,
    wordPictures, wordGraphics, originalPictures, surface: wordSurface, focus: wordFocus,
    get file() { return shell.document },
    get model() { return obj(shell.snapshot.word) },
    get pages() { return pagination.pages },
    get review() { return wordReview },
    get story() { return Boolean(wordStoryEdit) },
    get composing() { return wordEditing.typing.events.composing },
    get restoring() { return Boolean(shell.switchingMode && wordMode.restoring) },
    get brush() { return wordEditing.painter.current },
    wordEditable, schedulePaperPositions: pagination.reports.schedule, paintWordPageStatus: pagination.paintWordPageStatus, scheduleRibbon, syncRibbon,
    equationAt: node => equations.address(node),
    updateCount: pagination.updateCount,
    placePictureTools: drawing.placePictureTools, syncWordLanguage: wordEditing.proofing.sync, refreshRulers: () => paperTools?.refreshRulers?.(),
    refreshSelection: refreshWordSelection,
    beginPointer(story, element) {
      wordEditing.typing.navigate();
      if (story && !wordStoryEdit) wordBodyRange = currentWordRange();
      if (drawing.crop && !drawing.crop.frame.contains(element)) drawing.closeCrop();
    },
    rememberMode: wordMode.remember,
    place: wordSession.place,
    prepareWordQuickAction, stopBrush: () => wordEditing.painter.set(),
    applySelection: (command, before, after) => applyCommand({ command }, { word: { before, after } }),
    activate: tab => officeRibbon.activate(tab),
    local, tools, command, pen: drawing.pen,
    get borderPreview() { return drawing.preview },
    get formatBar() { return wordSession.formatBar },
    set formatBar(close) { wordSession.formatBar = close },
    get drawing() { return Boolean(drawing.placing || drawing.borderMode || wordEditing.painter.current) },
    get interaction() { return wordEditing.typing.interaction },
    get typography() { return revisions.typography },
    currentWordRange, refine: (cursor, range) => wordEditing.edits.history.refine(cursor, range),
    canTransfer: range => Boolean(wordEditing.clipboard.selection(range)),
    pasteText: (data, target, before) => wordEditing.clipboard.paste('source', data, {
      paragraphId: target.paragraphId, startOffset: target.offset, endOffset: target.offset,
    }, before),
    flushWordRibbon, showWordFormatBar,
  });
  equations = createWordEquationEditor({
    app, tools, documentRoot, wordNodes, word: () => obj(shell.snapshot.word), wordEditable, applyCommand,
    selection: () => wordFocus.equation, term: () => wordFocus.term,
    place: range => Boolean(wordTargets?.place(range, true)),
    page: page => { if (page !== pagination.page) shell.openPage?.(page) },
    select: paperSelection.selectWord, refresh: () => content(),
    activate: () => { syncRibbon(); officeRibbon.activate('equation') },
  });
  wordReview = createWordReview(app, app.storage(':word-review:' + id), documentRoot, value => app.act(async () => {
    commitInput();
    await shell.pending;
    if (!shell.document || shell.document.format !== 'docx') return;
    const revision = shell.document.revision;
    const range = wordPaperSelection(documentRoot) ?? wordSurface.visibleTextRange();
    const textAt = (point: WordHistorySelection['start']) => wordNodes.get(point.paragraphId)?.text;
    const ends = range && [textAt(range.start), textAt(range.end)];
    if (wordReview.mode === 'markup') markupSelection = range && { revision, range };
    wordViewportToRestore = pagination.anchor();
    wordReview.setMode(value);
    await shell.reload();
    if (shell.document.revision !== revision) return;
    if (value === 'markup' && markupSelection?.revision === revision) {
      wordTargets?.place(markupSelection.range, true);
      markupSelection = undefined;
    } else if (range && ends && ends[0] === textAt(range.start) && ends[1] === textAt(range.end)) {
      wordTargets?.place(range, true);
    }
  }), scheduleRibbon, (revisionId, resolution) => app.act(async () => {
    const revision = list(obj(shell.snapshot.word).revisions).find(item => item.id === revisionId);
    if (!revision || !wordReview.visible(revision)) return;
    const range = resolvedWordRange(wordNodes.get(text(revision.paragraphId)), revisionId, resolution);
    await applyCommand({ command: { kind: 'word.resolveRevision', revisionId, resolution } }, { ...optionalField('word', range ? {
      before: wordParagraphSelection(range.paragraphId, range.start, range.end),
      after: wordParagraphSelection(range.paragraphId, range.start, range.after),
    } : undefined) });
  }));
  wordBlocks = createWordBlockRenderer({
    app,
    settings: () => ({
      editing: shell.document?.mode === 'edit', pages: controls.layout === 'pages', ...optionalField('wordTypography', revisions.typography), wordLayoutProfile: pagination.profile,
      wordFieldCodes: wordFields.codes, wordIndexMarks: wordFields.indexMarks, wordDesignMode: wordFields.design.active, ...optionalField('previewing', wordMailMerge?.previewing), marks: show('marks'),
    }),
    signal: () => shell.paintSignal,
    picture: shell.images.picture,
    editor: {
      documentRoot, wordReview, wordEditable, formsProtected: wordFormsProtected,
      index: { wordNodes, wordTextBoxParagraphs, wordPictures, wordGraphics, wordControlParagraphs },
      applyCommand, command, selectWord: paperSelection.selectWord, syncRibbon, activateDiagram: () => officeRibbon.activate('word-diagram'),
      clipboardStyles: wordEditing.clipboard.styles, controls: wordPaperControls(wordSession, { view: wordView, design: wordFields.design }),
      boxParagraphId: wordBoxParagraphId,
      selectedPicture: () => text(wordTarget.picture?.drawingId), crop: drawing.startCrop,
      view: wordView, anchorParagraphAt: drawing.anchorAt,
      math: equations.render,
    },
  });
  wordComments = createWordComments(app, documentRoot, {
    visible: wordReview.commentVisible,
    editable: () => {
      const protection = obj(obj(obj(shell.snapshot.word).settings).documentProtection);
      return wordEditable() && (protection.enforcement !== true || protection.edit === 'comments' || protection.edit === 'trackedChanges');
    },
    changeVisibility: () => { syncDisplay(); scheduleRibbon(); },
    write: native => applyCommand({ command: native }),
  });
  workspace.append(wordComments.pane);
  wordPair = createWordPairedView(app,center,documentRoot,savedWord+':second-view',tab,{
    mountWebSplit: (viewport,signal) => pagination.mountWebSplit(viewport,signal),
    render: (viewport,other) => pagination.renderWordPapers(other ?? obj(shell.snapshot.word),viewport,other ? true : wordReview.mode === 'markup',true,true),
    async readOther(other,signal) {
      if(other.resource)await shell.panelReady(other.resource);
      const value = await app.api('document.preview',{
        id:other.resource,workspace:other.workspaceId,...toolOwnerArgs(other),view:'workbench',
      },signal).then(readPreview);
      return obj(value.content.word);
    },
    readAsset: (resource, signal, other) => app.api('document.resource',other
      ? {id:other.resource,workspace:other.workspaceId,...toolOwnerArgs(other),resource}
      : {...scope,resource},signal).then(readWordAsset),
    place: (paragraph,offset) => {
      if (wordEditable()) wordTargets?.place(wordParagraphSelection(paragraph,offset,offset),true);
    },
    history:direction=>command({direction}),
    editableText: wordEditing.paragraph.editableText,
    replaceText: wordEditing.paragraph.replaceText,
    prepare: commitInlineWordInput,
    paragraphTarget: () => {
      const range = currentWordRange();
      if (shell.disposed || !shell.document || !wordEditable() || !range) return;
      return JSON.stringify([shell.document.id,shell.document.revision,range.start.paragraphId,range.start.offset,
        range.end.paragraphId,range.end.offset,wordTarget.cellRange]);
    },
    available: () => shell.document?.format === 'docx',
    changed: () => { syncDisplay(); scheduleRibbon() },
  });
  wordStatus = installWordStatusMenu(app,bar,wordPageStatus,wordCountStatus,()=>{
    const page=pagination.pages[(wordFocus.page?.index??pagination.page)-1];
    return {
      ...optionalField('page', page),sections:list(obj(shell.snapshot.word).sections).map(s=>text(s.id)),
      ...optionalField('section', wordFocus.page?wordSurface.sectionAt(wordSurface.focusElement())??page?.dataset.wordSection:page?.dataset.wordSection),
      track:obj(shell.snapshot.word).trackChanges===true,
      // The session mode advances before load replaces the previous pages.
      // Keep status rows in sync with the visible mode until controls refreshes both.
      enabled:shell.document?.format==='docx' && mode.dataset.selected==='true' && !wordPageStatus.hidden,
    };
  },anchor=>{
    const target=anchor.dataset.wordStatus;
    if(target==='number')wordWorkspace.locateWordTarget(anchor);
    else wordView.wordNavigationPane?.(target==='section'?'sections':'outline');
  },wordWorkspace.openWordCount,wordWorkspace.wordFileReturn,wordEditing.proofing.live);
  wordMailMerge = createWordMailMerge(wordView,
    wordMergeActions(wordSession, shell.readOfficeFile, projected => printWordDocument(projected)));
  paragraphLayout = createWordParagraphLayout(host, documentRoot, tools, lifetime, activate => {
    syncRibbon();
    if (activate) officeRibbon.activate('paragraph-layout');
  }, id => {
    const at = wordParagraphSelection(id, 0, 0);
    wordTargets?.place(at, true);
    const next = documentRoot.querySelector<HTMLElement>('p[data-paragraph="' + CSS.escape(id) + '"]');
    if (next) {
      next.scrollIntoView({block:'nearest'});
      paperSelection.selectWord(next, window.getSelection());
      flushWordRibbon();
    }
  }, (paragraph, grip) => {
    if (!shell.disposed && shell.document?.format === 'docx') reserveSelectionBand(paragraph, grip);
  }, wordMarks);
  outlineTools = createWordOutlineTools(documentRoot, tools, toggleOutline, anchor=>{
    const tables=list(obj(shell.snapshot.word).contentsTables);
    const visit=(table:Fields)=>{
      const first=text(wordValues(table.paragraphIds)[0]);
      if (!first) return;
      beforeContents=currentWordRange();
      toggleOutline();
      if (wordNodes.has(first)) wordTargets?.place(wordParagraphSelection(first,0,0),true);
      syncRibbon();
      officeRibbon.activate('reference');
      documentRoot.querySelector<HTMLElement>('[data-paragraph="'+CSS.escape(first)+'"]')?.scrollIntoView({block:'center'});
    };
    if (!tables.length) { app.alert(local(['请先在引用页插入目录。','Insert a table of contents on the References tab.']));return }
    if (tables.length===1) {visit(itemAt(tables, 0));return}
    app.popups.menu(anchor,tables.map((table,i)=>({label:local(['目录 ','Contents '])+(i+1)+' · '+text(table.instruction),run:()=>visit(table)})));
  });
  wordWindowCommands = createWordWindowCommands(wordSession, wordEditing, {
    drawing, wordPair, files, wordVersions: files.wordVersions,
    wordView, wordSearch, wordReview, wordPageEditor, stylesPane: wordWorkspace.stylesPane, officeRibbon, undo, redo,
    fileCommands, wordTemplateChoice: templates.choice, properties: wordDetails('properties'), encryptCopy,
    selectAll: () => wordActions.selectWordScope('all'), compare: chooseWordComparison,
    closeStory: closeWordPageStory, showFootnote: wordWorkspace.showWordFootnote,
    flush: flushWordRibbon, syncRibbon,
    status: {
      layout: switchWordEditLayout, writing: beginWriting, full: () => wordView.wordFullScreen?.(),
      tone: () => { controls.toggleTint(); syncRibbon() },
      read: () => ({
        mode: wordWebEditing ? 'web' : outlineTools.enabled() ? 'outline' : 'pages',
        warm: controls.warm, focus: controls.writing, fullscreen: window.document.fullscreenElement === host,
        inStory: Boolean(wordStoryEdit),
      }),
    },
  });

  function beforeToggle(area: OfficeDisplay) {
    const closingWordInspector = area === 'properties' && shell.document?.format === 'docx' && show(area);
    const reflowHidden = area==='marks' && shell.document?.format==='docx' && wordEditable()
      && !!documentRoot.querySelector('[data-word-hidden-run]');
    if (reflowHidden && wordEditing.typing.events.composing) return false;
    const keepDrawingSelection = closingWordInspector && wordObjectInspector && drawing.grouping.ids().length > 0;
    let wordRange = (closingWordInspector && !keepDrawingSelection) || reflowHidden ? currentWordRange() : undefined;
    if (closingWordInspector && wordObjectInspector) {
      drawing.grouping.cancelBox();
      inspector.replaceChildren();
      if (!keepDrawingSelection && !wordRange && wordTarget.paragraph?.id) {
        const id=text(wordTarget.paragraph.id);
        wordRange=wordParagraphSelection(id,0,0);
      }
    }
    if (closingWordInspector) wordObjectInspector = false;

    return {
      refresh(visible: boolean) {
        if (area === 'navigation' && shell.document?.format === 'docx' && wordNav.mode === 'find') {
          if (visible) wordNav.refreshSearch();
          else if (!wordSearch.open) wordSearch.dismiss();
        }
        if (reflowHidden) {
          wordViewportToRestore = pagination.anchor();
          content();
        }

      },
      restore() {
        if (keepDrawingSelection) drawing.grouping.focusSelection();
        else if (wordRange) wordTargets?.place(wordRange, true);
      },
    };
  }
  function tabs() {
    const paperRange = wordEditable() ? currentWordRange() : undefined;
    if (paperRange) {
      const section = wordSurface.sectionAt(wordSurface.focusElement());
      if (section!==undefined) wordFocus.section = section;
    }
    const insertionPoint = paperRange && paperRange.start.paragraphId === wordTarget.paragraph?.id
      && paperRange.start.paragraphId === paperRange.end.paragraphId && paperRange.start.offset === paperRange.end.offset;
    const wordRibbonTarget = insertionPoint ? { ...wordTarget, typingFormat: wordEditing.typing.current?.paragraphId === paperRange.start.paragraphId
      && wordEditing.typing.current.offset === paperRange.start.offset ? wordEditing.typing.current.format : {} } : wordTarget;
    const tabs = wordRibbon(wordView, wordEditing, wordSession, {
      wordFocus, wordPageEditor, grouping: drawing.grouping, outlineTools, paragraphLayout, wordStatusTools,
      writing: controls.writing, web: wordWebEditing, tinted: controls.warm,
      drawing: Boolean(drawing.borderMode || drawing.placing),
      usingDesktopBreaks: pagination.desktopBreaks,
      ...optionalField('back', beforeContents), clearBack() { beforeContents = undefined },
      toggleOutline, beginWriting, toggleWordBreakRules, switchWordEditLayout, locateWordTarget: wordWorkspace.locateWordTarget,
      toggleTint() { controls.toggleTint(); syncRibbon() },
      finalPrompt: final.prompt, syncRibbon, fieldView: wordFields,
    }, wordSearch.advanced, obj(shell.snapshot.word), wordWebEditing ? {...wordRibbonTarget, webLayout:true} : wordRibbonTarget, wordFocus.section, wordReview, wordComments,
      wordPageEditor.open, locateWordReview, {compare:chooseWordComparison, protect:wordDetails('protection')}, equations.ribbon(wordFocus.equation), wordPair, wordMailMerge, {
        count: wordWorkspace.openWordCount,
        select: wordActions.selectWordScope,
        ...optionalField('formatting', wordActions.activeWordRanges()?.parts),
        copy: wordActions.copySelection.open, collected: wordActions.copySelection.summary(),
        presentation: anchor => {
          const selection = currentWordRange();
          showWordSelectionSlides(tools, anchor, selection ? wordSelectionSlides(list(obj(shell.snapshot.word).blocks), selection) : []);
        },
      }, { ...optionalField('active', drawing.crop?.drawingId), ...optionalField('sizes', drawing.crop?.editor.sizes), originals:originalPictures,
        start: drawing.startCrop, apply: drawing.applyCrop, cancel: () => {
          const frame = drawing.crop?.frame;
          drawing.closeCrop();
          if (frame?.isConnected && frame.hasAttribute('data-selected')) frame.focus({preventScroll:true});
        } },
      drawing.placeTextBox, paperSelection.preview.previewWordColor, { pen:drawing.pen, ...optionalField('mode',drawing.borderMode),
        toggle: mode => drawing.setBorder(drawing.borderMode === mode ? undefined : mode), preview: drawing.preview },wordMarks(),wordPageEditor.numbers);
    wordReview.renderPane(workspace, center, list(obj(shell.snapshot.word).revisions), locateWordReview, wordComments.balloonAnchors);
    return tabs;
  }
  function propertiesPanel(property: (caption: Caption, value: string, parent?: HTMLElement) => void) {
    const active = window.document.activeElement;
    const focusInInspector = active instanceof HTMLElement && inspector.contains(active);
    const anchorOption = focusInInspector && active instanceof HTMLInputElement ? active.dataset.wordAnchorOption : undefined;
    if (!shell.document || properties.hidden || focusInInspector && !anchorOption
      && (shell.document.format !== 'docx' || !wordObjectInspector || active.matches('input,select,textarea'))) return;
    const heading = propertiesTitle.querySelector('span');
    if (heading) heading.textContent = local(shell.document.format === 'docx' && wordObjectInspector ? ['选择窗格', 'Selection pane']
      : ['属性', 'Properties']);
    if (shell.document.format === 'docx' && wordObjectInspector) {
      const revision = shell.document.revision;
      renderWordObjects({
        inspector, documentRoot, wordTarget, grouping: drawing.grouping, wordPictures, wordGraphics, selectWord: paperSelection.selectWord,
        word: obj(shell.snapshot.word), editable: wordEditable(), currentWordRange, tools,
        apply: async (command, range) => {
          if (shell.disposed || shell.document?.revision !== revision || !wordEditable()) return;
          await applyCommand({ command }, { ...optionalField('word', range && { before: range, after: range }) });
        },
      });
      return;
    }
    inspector.replaceChildren();
    property(['文件', 'File'], shell.document.name);
    if (shell.document.format === 'docx') {
      const revision = shell.document.revision;
      renderWordInspector({
        inspector, documentRoot, wordTarget, wordView, paragraphs, wordPage: pagination.page, property,
        word: obj(shell.snapshot.word), wordPackage: obj(shell.snapshot.wordPackage),
        ...optionalField('range', currentWordRange()), ...optionalField('typing', wordEditing.typing.current?.format), editable: wordEditable(),
        current: () => !shell.disposed && shell.document?.revision === revision && wordEditable(),
        restore: range => wordTargets?.place(range, true), startWordPictureCrop: drawing.startCrop, previewWordColor: paperSelection.preview.previewWordColor,
        apply: (command, range) => applyCommand({ command }, { ...optionalField('word', range && { before: range, after: range }) }),
        prepareProperties: async () => {
          await commitInput(true);
          await shell.pending;
          if (!shell.disposed && shell.document?.format === 'docx' && shell.paintSignal && wordEditable()) {
            return { name: shell.document.name, wordPackage: obj(shell.snapshot.wordPackage), word: obj(shell.snapshot.word), signal: shell.paintSignal };
          }
          return undefined;
        },
      });
      if (anchorOption) inspector.querySelector<HTMLInputElement>('[data-word-anchor-option="'+CSS.escape(anchorOption)+'"]')?.focus({preventScroll:true});
    }
  }

  function beforeReset() {
    wordStatusTools.replaceChildren();
    const wordViewport = wordViewportToRestore ?? pagination.anchor();
    if (shell.document?.format === 'docx') {
      wordEditing.typing.events.cancel();
      paperSelection.preview.previewWordFont();
      wordWorkspace.wrapPreview.clear();
      paperSelection.clearWordInactiveSelection();
    }
    wordTargets = undefined;
    delete wordFocus.field;
    delete wordFocus.control;
    wordViewportToRestore = undefined;
    wordSearch.invalidate();
    if (!navigation.hidden && navContent.childElementCount) wordNav.remember();

    return wordViewport;
  }

  function mount(signal: AbortSignal, editable: boolean, wordViewport?: WordViewportAnchor) {
    const source = shell.document;
    if (!source) return;
    paperTools = undefined;
    wordActions?.copySelection.clear();
    wordSession.formatBar?.();
    drawing?.closeCrop(false);
    const groupedObjects = drawing?.grouping.ids() ?? [], groupedMembers = drawing?.grouping.childIds() ?? [];
    const resumeChildFocus = groupedMembers.length && window.document.activeElement?.hasAttribute('data-word-group-selected');
    const resumeGroupTab = groupedObjects.length && officeRibbon.snapshot().current==='word-shapes';
    drawing?.grouping.clear();

    wordNodes.clear();
    wordTextBoxParagraphs.clear();
    wordControlParagraphs.clear();
    wordPageStoryParagraphs.clear();
    wordNoteParagraphs.clear();
    wordPictures.clear();
    wordGraphics.clear();
    delete wordFocus.page;
    wordPair.setPrimaryPages();
    documentRoot.toggleAttribute('data-word-paper-editor', shell.document?.format === 'docx' && wordEditable());
    if (documentRoot.hasAttribute('data-word-paper-editor')) {
      documentRoot.contentEditable = 'true';
      documentRoot.spellcheck = false;
      trackWordCaretOnResize(documentRoot, signal);
    } else {
      documentRoot.removeAttribute('contenteditable');
      documentRoot.removeAttribute('spellcheck');
    }
    const word = obj(shell.snapshot.word);
    const flowMode = editable ? (outlineTools.enabled() ? 'outline' : wordWebEditing ? 'web' : undefined)
      : controls.layout !== 'pages' ? controls.layout : undefined;
    documentRoot.setAttribute('role', 'document');
    documentRoot.setAttribute('aria-label', source.name);
    documentRoot.dataset.wordReviewMode = wordReview.displayMode;
    paperTools = mountWordPaperTools(wordSession, wordEditing, {
      signal, editable, ruler, center, officeRibbon, wordActions, wordTablePen: drawing.pen,
      snap: wordWorkspace.drawingGrid.snap, marks: wordMarks(), anchorAt: drawing.anchorAt, syncRibbon, exitBorderMode: drawing.setBorder,
      get borderMode() { return drawing.borderMode },
      get section() { return wordFocus.section },
      get story() { return wordStoryEdit },
      get drawing() { return Boolean(drawing.placing || drawing.crop) },
      showingMarks: () => show('marks'),
    });
    const prior = { ...wordTarget };
    const { pages, pagesView, noteTarget, foldedBlocks, openPage: jump } = pagination.mount(signal, editable, flowMode);
    shell.openPage = jump;
    wordPageEditor.mount(pages);
    wordTargets = mountWordPageTargets(wordSession, wordEditing, {
      signal, pages, ...optionalField('pagesView', pagesView), editable, flow: Boolean(flowMode), ...optionalField('section', wordFocus.section),
      nav: wordNav, comments: wordComments, copies: wordActions.copySelection, tools: paperTools,
      partial: Boolean(pagination.prefix), pictureUrl:shell.images.url, noteTarget,
      read: (resource, signal) => app.api('document.resource', { ...scope, resource, revision: shell.document?.revision }, signal).then(readWordAsset),
      compose: surface => pagination.renderWordPapers(word, surface, wordReview.mode === 'markup', false, true, foldedBlocks),
    });
    wordTargets.restore({ prior, grouping: drawing.grouping, groupedObjects, groupedMembers, ...optionalField('wordViewport', wordViewport), restoreWordSelection: wordMode.restoring });
    if (wordEditable()) {
      wordWindowCommands.mount(wordStatusTools);
      wordEditing.proofing.mount(signal);
    }
    wordMode.restored();

    wordPair.rebuild();
    return () => {
      if (resumeGroupTab && drawing.grouping.ids().length) officeRibbon.activate('word-shapes');
      if (resumeChildFocus && drawing.grouping.childIds().length && window.document.activeElement === window.document.body)
        documentRoot.querySelector<HTMLElement>('[data-word-group-selected]')?.focus({ preventScroll: true });
    };
  }

  async function flushEdits(reason?: 'close' | 'workspace' | 'tab') {
    if (reason) wordActions.stopReading();
    // A submitted paragraph stays in the document queue after the tab leaves.
    if (reason === 'tab' && !wordPair.pending && !wordPair.composing && wordEditing.paragraph.submitted === shell.pending &&
        !equations.changed && !wordEditing.typing.events.composing) return;
    await commitInput(true);
    await equations.commit();
    await shell.pending;
  }

  return {
    beforeToggle, tabs, propertiesPanel, beforeReset, mount, holdWordRefresh,
    handlesShortcut: wordWindowCommands.handlesShortcut, ownsHistoryTarget: wordWindowCommands.ownsHistoryTarget,
    prepareRibbon() {
      wordWindowCommands.sync();
      wordEditing.proofing.checkPanel();
      if (!wordEditable()) wordWorkspace.stylesPane.close();
    },
    hideRibbon() { paragraphLayout.update(); wordReview.hidePane() },
    controls,
    dispose() {
      controls.dispose();
      revisions.dispose();
      pagination.reports.invalidate(true);
      wordPair?.stop();
      wordSession.formatBar?.();
      wordEditing?.clipboard.closeResult();
      drawing?.closeCrop(false);
      wordActions?.copySelection.clear();
      if (wordEditing?.proofing.suggestionsOpen) app.popups.close();
    },
    files: { ...files, ...fileMenu }, templates, flushEdits,
    final,
    fonts: () => wordFontStatus(documentRoot, revisions.typography),
    editing: wordEditing, finalized: wordFinal,
    equations, search: wordSearch, revisions,
    pagination, mode: wordMode, pair: wordPair, status: wordStatus,
    print: printWordDocument, menu: wordActions.openMenu,
    paperRange: () => wordPaperSelection(documentRoot),
    references: {
      capture: (target: Element) => wordConversationAnchor(target, documentRoot, wordTarget, wordReview.projection),
      reveal(anchor: Parameters<typeof revealWordAnchor>[0]) {
        const node = revealWordAnchor(anchor, documentRoot, shell.openPage);
        if (!node) return false;
        if (wordEditable()) paperSelection.selectWord(node, window.getSelection());
        return true;
      },
    },
    windowState: wordWindowState(shell, {
      get layout() { return controls.layout },
      editable: wordEditable, composing: () => wordEditing.typing.events.composing || wordPair.composing,
      get pendingWindow() { return wordPair.pending },
      equationChanged: () => equations.changed,
      remember: revision => rememberWordRange(revision, wordWorkspace.rangeOnLeave()),
      range: visibleFallback => wordEditable()
        ? wordPaperSelection(documentRoot) ?? (visibleFallback ? wordSurface.visibleTextRange() : undefined)
        : wordSurface.visibleTextRange(),
      place: (range, focus) => wordTargets?.place(range, focus),
    }),

  };
}
