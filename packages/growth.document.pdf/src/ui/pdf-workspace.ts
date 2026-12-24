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
import { projectedPdfEdit, pdfOperation, type PdfEdit } from './pdf-edit.js';
import { readDocumentAsset } from '@mokrew/document/ui/document-results';
import { choice, finite, flag, optional, reader, shape, text as isText } from '@mokrew/contracts/response-checks';
import type { mountPdfFormFields } from './pdf-form-controls.js';
import { element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { createPdfActivity, type ActivityControls } from './pdf-activity.js';
import { createPdfWindow, type WindowControls } from './pdf-window.js';
import { PdfWorkQueue, pdfWorkFor, type PdfWork } from './pdf-work-queue.js';
import { createPdfProjection, type ProjectionPane } from './pdf-projection.js';
import type { mountPdfReader } from './pdf-reader.js';
import { createPdfEditHistory } from './pdf-edit-history.js';
import type { PdfSelection } from './pdf-selection.js';
import { setOptionalField, optionalField, itemAt, object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Tab } from '@mokrew/workbench/workbench';
import type { OutputHost } from '@mokrew/document/ui/document-output';
import type { OfficeView, OfficeFile } from '@mokrew/document/ui/office-workbench';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import { createPdfInspector, type InspectorPane } from './pdf-inspector.js';
import type { PdfPageDestination } from './pdf-page-organization.js';
import { createPdfFileCommands, type FileServices } from './pdf-file-commands.js';
import { createPdfContentEditing } from './pdf-content-editing.js';
import { createPdfTools } from './pdf-tools.js';
import { createPdfTransfers } from './pdf-transfers.js';
import { createPdfOutput } from './pdf-output.js';
import { pdfRibbon } from './office-pdf.js';
import { createPdfTextClipboard } from './pdf-text-clipboard.js';
import { createPdfObjectEditing } from './pdf-object-editing.js';
import { showPdfFillPlacement } from './pdf-fill-placement.js';
import { showPdfRegionText } from './pdf-ocr-panel.js';
import { pdfReviewAnnotations } from './pdf-review-panel.js';
import { createPdfSearch } from './pdf-search.js';
import { showPdfSignatureAppearance } from './pdf-signature-appearance.js';
import { showPdfTextBlockLayout } from './pdf-text-block-layout.js';
import { openPdfScanComposer } from './pdf-scan-composer.js';
import { createPdfNavigation } from './pdf-navigation.js';

const readPdfStatus = reader(shape<PdfDocument>({
  id: isText, version: isText, cursor: finite, revision: finite, astRevision: optional(finite),
  name: isText, mode: choice('read', 'edit'), format: isText, path: optional(isText), dirty: flag,
  pdfSourceChange: optional(choice('modified', 'replaced', 'companion-missing', 'companion-changed')),
}), 'document.status');

type PdfDocument = {
  id:string; version:string; cursor:number; revision:number; astRevision?:number;
  name:string; mode:'read' | 'edit'; format:string; path?:string; dirty:boolean;
  pdfSourceChange?: 'modified' | 'replaced' | 'companion-missing' | 'companion-changed';
};
type Preview<T> = (fields:Fields, signal?:AbortSignal) => Promise<{document:T; content:Fields}>;
type WorkspaceHost = Omit<OutputHost, 'document'> & {
  readonly document?: PdfDocument | undefined;
  tab: Tab;
  view: OfficeView<PdfEdit>;
  host: HTMLElement;
  documentRoot: HTMLElement;
  ribbon: HTMLElement;
  find: HTMLInputElement;
  scope: Fields & {session?:string; workspace?:string};
  referenceAction(target:Element, separated?:boolean): MenuAction | undefined;
  apply(edit:PdfEdit, destination?:PdfPageDestination): Promise<void>;
  officePages(file:OfficeFile, signal:AbortSignal): Promise<{input:Fields; details:string}>;
  found(query:string): void;
  syncRibbon(): void;
  scheduleRibbon(): void;
  refresh(): void;
};

export type PdfSession = WorkspaceHost & Pick<ReturnType<typeof createOfficeRibbon>, 'activate'|'commandControl'|'runCommand'> & {
  draftDirty: boolean;
  page: number;
  selection: PdfSelection;
  reader: ReturnType<typeof mountPdfReader>;
  selectionStatus: HTMLElement;
  localFile: boolean;
  choose: OfficeView['file'];
  focusPage(page:number): void;
  openPage(page:number): void;
  selectedPages(): number[];
  pageCaption(page:number): string;
  restorePosition(target:PdfSelection): void;
  select(target:PdfSelection): void;
  reveal(): void;
  showReviewAnnotation(item:Fields): void;
  fillField: Parameters<typeof mountPdfFormFields>[3];
  commit(): Promise<void> | undefined;
  status(signal:AbortSignal): Promise<PdfDocument>;
  read(fields: Fields, signal?: AbortSignal, work?: PdfWork): ReturnType<Preview<PdfDocument>>;
};
type Panes<T> = Omit<Parameters<typeof createPdfNavigation>[1], 'resource'> & InspectorPane & ProjectionPane & WindowControls & ActivityControls & FileServices & {preview: Preview<T>};
export type PdfEditing = {
  navigation: ReturnType<typeof createPdfNavigation>;
  edits: ReturnType<typeof createPdfEditHistory>;
  inspector: ReturnType<typeof createPdfInspector>;
  find: ReturnType<typeof createPdfSearch>;
  clipboard: ReturnType<typeof createPdfTextClipboard>;
  files: ReturnType<typeof createPdfFileCommands>;
  tools: ReturnType<typeof createPdfTools>;
  content: ReturnType<typeof createPdfContentEditing>;
  objects: ReturnType<typeof createPdfObjectEditing>;
  output: ReturnType<typeof createPdfOutput>;
};

export function createPdfWorkspace<T extends PdfDocument>(context: WorkspaceHost, pane: Panes<T>) {
  const {app, host, documentRoot, ribbon, view, tab, syncRibbon, scope} = context;
  const savedPage = app.storage(':document-page:' + tab.resource);
  const page = Math.max(1, Math.floor(Number(localStorage.getItem(savedPage))) || 1);
  const queue = new PdfWorkQueue();
  const read = (fields: Fields = {page:session.page, view:'workbench'}, signal?:AbortSignal, work?:PdfWork) =>
    queue.run(work ?? pdfWorkFor(fields), typeof fields.page==='number' ? fields.page : undefined, signal,
      cancellation => pane.preview({
        ...(inspector.hidden && !fields.print && (!fields.view || fields.view === 'workbench') ? {hideReview:true} : {}),
        ...(session.document ? pdfNavigation.preview(session.document.mode === 'read') : {}),
        ...fields,
      }, cancellation));
  function focusPage(value:number) {
    if (value !== session.page) localStorage.setItem(savedPage, String(value));
    session.page = value;
    queue.focus(value);
  }
  const expanded = new Set<string>();
  function showReviewAnnotation(annotation: Fields) {
    const page = number(annotation.pageNumber);
    if (!page) return;
    const byRef = new Map(list(session.snapshot.annotationIndex).map(item => [text(item.ref), item]));
    const visited = new Set<string>();
    let replyTo = text(annotation.inReplyToRef);
    while (replyTo && !visited.has(replyTo)) {
      visited.add(replyTo);
      const parent = byRef.get(replyTo);
      if (!parent) break;
      expanded.add(text(parent.id));
      replyTo = text(parent.inReplyToRef);
    }
    session.selection = {page, annotation};
    if (inspector.hidden && !['Redact','Widget','Link'].includes(text(annotation.subtype))) session.reader?.jump(page);
    else session.reader?.showAnnotation(annotation);
    syncRibbon();
  }
  const {activate, commandControl, runCommand} = pane.officeRibbon;
  const fillField: PdfSession['fillField'] = (fieldName, value, selectedIndexes) =>
    context.apply({operation:'setFormFieldValue', fieldName, value, ...(selectedIndexes ? {selectedIndexes} : {})});
  const session: PdfSession = Object.assign(context, {
    activate, commandControl, runCommand, choose: view.file,
    reveal() { if (!view.show('properties')) view.toggle('properties'); else context.refresh() },
    fillField,
    read, page, focusPage, showReviewAnnotation, localFile: Boolean(tab.localFile),
    selection: {page}, reader: undefined, draftDirty: false,
    selectionStatus: element('span', 'pdf-selection-status'),
    selectedPages: () => pdfNavigation.pages.selected(),
    pageCaption: (page:number) => pdfNavigation.pages.caption(page),
    status: (signal:AbortSignal) => app.api('document.status', scope, signal).then(readPdfStatus),
    openPage: (page:number) => session.reader?.jump(page),
    restorePosition(target:PdfSelection) {
      focusPage(target.page);
      session.selection = target;
    },
    select(target:PdfSelection) { session.selection = target; syncRibbon() },
    commit: () => session.reader?.commitTextEdit(),
  });
  const local = (caption: Caption) => officeLabel(app, caption);
  const pdfNavigation = createPdfNavigation(session, {
    ...pane, resource: (resource,revision,signal) => app.api('document.resource', {...scope,resource,revision}, signal).then(readDocumentAsset),
  });
  const pdfTransfers = createPdfTransfers(session);
  const pdfOutput = createPdfOutput(session);
  const pdfClipboard = createPdfTextClipboard(session, pdfOutput);
  const pdfFind = createPdfSearch(session);
  const files = createPdfFileCommands(session, pane, pdfOutput, pdfNavigation.pages);
  const content = createPdfContentEditing(session);
  const tools = createPdfTools(session);
  const { mode } = tools;
  const pdfObjects = createPdfObjectEditing(session, mode);

  const edits = createPdfEditHistory(session, pdfNavigation.pages);
  const inspector = createPdfInspector(session, pane, {
    tools, edits, content, expanded, objects: pdfObjects, output: pdfOutput,
  });

  pane.workspace.append(pdfFind.root);
  const editing: PdfEditing = {
    navigation: pdfNavigation, edits, inspector, find: pdfFind, files, tools, content, objects: pdfObjects, output: pdfOutput,
    clipboard: pdfClipboard,
  };
  const activity = createPdfActivity(session, pane, editing);
  const mount = createPdfProjection(session, pane, editing, activity);
  const window = createPdfWindow(session, pane, editing, tabs, mount);

  function tabs() {
    return pdfRibbon(view, session.snapshot, session.selection, pdfOutput.exportData, session.reader?.annotations(session.page), session.reader?.openView, {
      ...((session.reader && obj(session.snapshot.pdfAccess).annotate!==false) && { draw: (mode,finish,selection,calibration)=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        session.reader?.drawAnnotation(mode,finish,selection,undefined,undefined,undefined,undefined,calibration);
      }) }),
      ...optionalField('placeText', session.reader && (() => app.act(() => session.reader?.beginTextPlacement()))),
      ...((session.reader && obj(session.snapshot.pdfAccess).copy!==false && obj(session.snapshot.pdfAccess).modify!==false
        && !session.snapshot.pdfCertifiedAnnotationsOnly && !session.snapshot.pdfLegacyPageReorderOnly) && { eraseArea: () => app.act(pdfOutput.eraseArea) }),
      ...((session.reader && obj(session.snapshot.pdfAccess).assemble !== false) && { cropPage: () => app.act(() => session.reader?.beginPageCrop(pdfNavigation.pages.selected(),
        tools.applyEdits)) }),
      ...((session.reader && obj(session.snapshot.pdfAccess).annotate !== false) && { markupText: tools.startMarkup }),
      continuous:tools.continuous,
      setContinuous:tools.repeat,
      repeatAction:tools.repeatAction,
      ...optionalField('markupMode', session.reader?.markupMode),
      ...optionalField('drawingMode', session.reader?.drawingMode),
      ...optionalField('drawingPlacement', session.reader?.drawingPlacement),
      preserveTextSelection: () => {
        const owner=session.document?.id, page=session.selection.page;
        const release=session.reader?.holdNativeTextSelection();
        if (!release) return;
        documentRoot.focus({preventScroll:true});
        return () => {
          release();
          queueMicrotask(() => {
            if (session.document?.id===owner && session.page===page && host.isConnected) session.reader?.restoreNativeTextSelection(true);
          });
        };
      },
      previewTextFormat:async(edit,cancel)=>{
        if (!edit) {session.reader?.showTextFormatPreview();return}
        const page=number(edit.pageNumber ?? list(edit.edits)[0]?.pageNumber);
        const owner=session.document;
        const reader=session.reader;
        if (!page || !owner || !reader) return;
        const result=await session.read({view:'text-format-preview',edit:{...edit,pageNumber:page}},cancel);
        cancel?.throwIfAborted();
        if (reader===session.reader && owner.revision===session.document?.revision && owner.revision===result.document.revision) {
          reader.showTextFormatPreview(page,text(result.content.image));
        }
      },
      previewReplacementFont:content.measure,
      ...((session.reader && obj(session.snapshot.pdfAccess).form !== false) && { placeField: (label,setup)=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        mode.filling=false;
        session.reader?.refreshTool();
        session.reader?.beginPagePlacement('widget-area',label,setup);
      }) }),
      ...((obj(session.snapshot.pdfAccess).assemble!==false && session.snapshot.pdfLegacyPageReorderOnly!==true) && { deletePage: (anchor,page)=>pdfNavigation.pages.confirmDeletion(anchor,[page]) }),
      duplicatePage:page=>session.apply({operation:'duplicatePage',pageNumber:page,position:page+1},page+1),
      runCommand:session.runCommand,
      insertAnnotation:launch=>{
        const origin=ribbon.querySelector<HTMLElement>('[data-office-tab][aria-selected="true"]')?.dataset.officeTab;
        session.activate('comment',false,()=>{
          setOptionalField(mode, 'annotationOrigin', origin);
          launch();
        });
      },
      organizePages:()=>app.act(async()=>{
        // The compact ribbon opens this command in a modal group. Release
        // its pointer and focus capture before selecting a thumbnail.
        const owner=session.document?.id;
        app.popups.closeAll();
        await session.reader?.commitTextEdit();
        await session.pending;
        if (owner && session.document?.id===owner) pdfNavigation.pages.openGrid();
      }),
      selectedPages:()=>pdfNavigation.pages.organizing ? pdfNavigation.pages.selected():[],
      pageSample:(page,signal)=>session.reader?.pageSample(page,signal),
      ...((obj(session.snapshot.pdfAccess).assemble!==false) && { reversePages: pdfNavigation.pages.reverse }),
      ...pdfTransfers(),
      pageViewRotation:()=>session.reader?.location().rotation ?? 0,
      linkToolActive:mode.linkEditing,filling:mode.filling,
      textOnly:mode.textOnly,
      ...((session.reader && obj(session.snapshot.pdfAccess).modify!==false) && { selectTextOnly: enabled=>app.act(async()=>{
        const selected=session.document;
        await session.reader?.commitTextEdit();
        await session.pending;
        if (session.lifetime.aborted||!selected||session.document?.id!==selected.id||session.document.mode!=='edit')return;
        mode.textOnly=enabled;
        mode.linkEditing=false;
        session.select({page: session.page});
        session.reader?.refreshTool();
        tools.syncStatus();
      }) }),
      ...((session.reader && obj(session.snapshot.pdfAccess).annotate!==false) && { linkTool: ()=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        tools.linkEditing(!mode.linkEditing);
      }) }),
      ...((session.reader && obj(session.snapshot.pdfAccess).annotate!==false) && { placeLink: setup=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        tools.linkEditing(true);
        session.reader?.beginPagePlacement('link-area',['新链接','New link'],setup);
      }) }),
      ...((session.reader && obj(session.snapshot.pdfAccess).annotate!==false) && { placeAnnotation: (area,label,setup,preview,shape)=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        session.reader?.beginPagePlacement(area==='caret'?'caret-point':area?'annotation-area':'annotation-point',label,setup,preview,shape);
      }) }),
      ...((session.reader && obj(session.snapshot.pdfAccess).annotate!==false) && { placeFreeText: ()=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        session.reader?.beginPagePlacement('annotation-area',['文本框批注','Text box annotation'],placement=>session.reader?.openNewFreeText(placement));
      }) }),
      ...((session.reader && obj(session.snapshot.pdfAccess).modify!==false) && { placeImage: file=>content.placeImage(file) }),
      holdRibbonMenu: tools.holdMenu,
      ...((session.reader && obj(session.snapshot.pdfAccess).modify!==false) && { placeSignatureAppearance: async appearance=>{
        if (typeof appearance!=='string') return content.placeImage(appearance,true);
        const signal=session.signal;
        if (signal) showPdfSignatureAppearance(app,appearance,signal,file=>content.placeImage(file,true));
      } }),
      ...((session.reader && obj(session.snapshot.pdfAccess).modify!==false) && { replaceImage: pdfObjects.replaceImage }),
      ...((session.reader && obj(session.snapshot.pdfAccess).modify!==false) && { vectorEdit: {...session.reader.vectorEdit(),toggle:()=>
        session.reader?.toggleVectorEdit((pageNumber,target,points)=>session.apply(pdfOperation({operation:'setVectorVertices',pageNumber,target,points})))} }),
      ...((session.reader && obj(session.snapshot.pdfAccess).modify!==false) && { cropImage: pdfObjects.cropImage }),
      ...((session.reader && obj(session.snapshot.pdfAccess).annotate!==false) && { eraseInkPath: strategy=>session.reader?.startInkEraser(strategy,edits=>
        app.act(()=>tools.applyEdits(edits))) }),
      ...((session.reader && obj(session.snapshot.pdfAccess).modify!==false && typeof navigator.clipboard?.read==='function') && { pasteImage: content.pasteImage }),
      addPlacedAnnotation:tools.addAnnotation,
      ...optionalField('previewDecoration', session.signal && {
        signal:session.signal,
        async inspect(edit,page,signal) {
          const revision=session.document?.revision;
          const result=await session.read({view:edit.operation==='setPageLabelRange'?'page-label-draft':'page-decoration-draft',page,edit},signal);
          signal.throwIfAborted();
          if (result.document.revision!==revision || session.document?.revision!==revision) {
            throw new Error(local(['PDF 已变化，请重新预览装饰。','The PDF changed. Preview the decoration again.']));
          }
          return edit.operation==='setPageLabelRange' ? {...result.content,revision} : result.content;
        },
        async decorations(role,signal){
          const revision=session.document?.revision;
          const result=await session.read({view:'page-decorations',role},signal);
          signal.throwIfAborted();
          if(result.document.revision!==revision||session.document?.revision!==revision)
            throw new Error(local(['PDF 已变化，请重新选择页面装饰。','The PDF changed. Select the decoration again.']));
          return {...result.content,revision};
        },
        async commit(edit:Fields,revision:number,signal:AbortSignal) {
          const live = await session.status(signal);
          signal.throwIfAborted();
          if (live.revision!==revision || session.document?.revision!==revision || session.document.mode!=='edit') {
            throw new Error(edit.operation==='setPageLabelRange'
              ? local(['PDF 已修改，请重新预览页标签。','The PDF changed. Preview the page labels again.'])
              : local(['PDF 已变化，请重新选择页面装饰。','The PDF changed. Select the decoration again.']));
          }
          // apply captures this revision synchronously. The session checks it again at dispatch.
          await session.apply(projectedPdfEdit(edit));
        },
      }),
      ...(((session.selection.textBlocks?.length ?? 0)>1) && { textBlockActions: {
        style: (selection,style)=>content.editBlocks(selection,style),
        remove:content.confirmDelete,
      } }),
      ...optionalField('openObjects', session.reader && (() => inspector.open('objects'))),
      ...(session.selection.selectedText && { translateSelection: content.translate }),
      ...pdfClipboard.commands(),
      findReplace:pdfFind.replace,
      ...optionalField('textBrush', tools.brush),
      ...optionalField('brushSource', tools.brushLabel()),
      cancelBrush:tools.stopBrush,
      copyTextStyle:async(target,continuous)=>{
        const sourceText=text(session.selection.text?.text).slice(number(target.start),number(target.end)).trim().slice(0,32);
        const revision=session.document?.revision;
        const {content,document:source}=await session.read({view:'text-style-source',command:target},session.signal);
        if (session.document?.mode!=='edit' || source.revision!==revision || session.document.revision!==revision) return;
        tools.sample(source.revision,content,continuous ? sourceText || text(content.family) || 'PDF' : undefined);
        syncRibbon();
      },
      reflowTextBlock:(target,initial)=>showPdfTextBlockLayout(view.tools,target,initial,session.lifetime,
        async(command,signal)=>{
          const {content,document:source}=await session.read({view:'text-block-layout',edit:command},signal);
          return {plan:content,revision:source.revision};
        },async(command,revision)=>{
          if (session.document?.mode!=='edit' || session.document.revision!==revision) {
            throw new Error(local(['PDF 已变动，请重新预览排版','The PDF changed. Preview the layout again.']));
          }
          await session.apply(pdfOperation(command));
        }),
      openMedia: () => files.media(),
      generateContents: files.contents,
      ...optionalField('tableReview', pdfOutput.tableReview()),
      ...pdfOutput.production.tools(),
      ...pdfOutput.copies,
      ...(!(obj(session.snapshot.pdfAccess).copy === false) && { previewOffice: files.convert }),
      open: () => inspector.open('review'),
      hideReview:inspector.hidden,toggleReview:inspector.toggleReview,
      ...((session.reader && session.snapshot.pdfCertifiedAnnotationsOnly!==true && obj(session.snapshot.pdfAccess).annotate!==false) && { selectAnnotations: ()=>app.act(async()=>{
        await session.reader?.commitTextEdit();await session.pending;
        inspector.open('review');session.reader?.beginAnnotationBatch();
      }) }),
      openForm: () => app.act(async () => {
        await session.reader?.commitTextEdit();
        const selected=session.selection.page===session.page ? text(session.selection.fieldWidgets?.at(-1)?.widget.id ?? obj(session.selection.field?.widget).id) : '';
        const focus=selected || mode.widgetFocus;
        mode.filling = true;
        mode.returnToFill=false;
        session.select({page: session.page});
        inspector.open('properties');
        if (focus) session.reader?.focusFormWidget(focus,session.page);
      }),
      fieldProperties:pdfObjects.fieldProperties,
      beforeFormData:pdfOutput.commit,
      ...(!(obj(session.snapshot.pdfAccess).copy === false) && { extractPicture: pdfOutput.extractPicture }),
      placeFill:date=>app.act(async()=>{
        await pdfOutput.commit();
        mode.filling=true;mode.returnToFill=false;session.select({page: session.page});
        session.reader?.refreshTool();
        const owner=session.document;
        session.reader?.beginPagePlacement('fill-point',date?['填写日期','Fill date']:['按位置填写','Fill by position'],placement=>{
          showPdfFillPlacement(app,placement,session.snapshot,date,async edit=>{
            if(!owner||session.document?.id!==owner.id||session.document.revision!==owner.revision||placement.signal.aborted)
              throw new Error(local(['请重新选择填写位置。','Select the position again.']));
            await session.apply(edit);
          });
        });
      }),
      printQueue:impose=>app.act(()=>files.print(impose)),
      designForm: () => app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        if(mode.filling)mode.returnToFill=true;
        mode.filling = false;
        session.select({page: session.page});
        inspector.open('properties');
      }),
      signatures: files.signatures,
      protection: files.protection,
      openOcr: () => inspector.open('ocr'),
      ...(!(obj(session.snapshot.pdfAccess).copy===false) && { capturePage: pdfOutput.capturePage }),
      ...(!(obj(session.snapshot.pdfAccess).copy===false) && { regionText: anchor=>{
        const reader=session.reader,signal=session.signal,revision=session.document?.revision;
        if(!reader||!signal||revision===undefined)return;
        const label=anchor.getAttribute('aria-label');
        const restore=()=>{
          if(signal.aborted||session.reader!==reader||!host.isConnected||host.closest('[hidden]'))return;
          const command=label&&ribbon.querySelector<HTMLElement>('button[aria-label="'+CSS.escape(label)+'"]:not(:disabled)');
          const owner=command&&command.closest('[data-office-group="compact"]')?.querySelector<HTMLElement>('.office-group-trigger');
          const target=owner||command||anchor;
          (target.getClientRects().length?target:documentRoot).focus({preventScroll:true});
        };
        reader.selectOcrRegion((page,region)=>{
          showPdfRegionText(app,page,signal,()=>{reader.clearOcrRegion();restore()},async live=>{
            const result=await session.read({view:'ocr',page,region,extractRegion:true},live);
            if(result.document.revision!==revision || session.document?.revision!==revision)
              throw new Error(local(['文档已修改，请重新选取。','The document changed. Select again.']));
            return {text:text(result.content.text),nativeCount:number(result.content.nativeCount),imageCount:number(result.content.imageCount),
              recognized:list(result.content.recognized).map(row=>({text:text(row.text),confidence:number(row.confidence)}))};
          },async live=>revision===(await session.status(live)).revision);
        },restore);
      } }),
      editOcr: (page, blockRef, value) => content.prepareOcr({ page, blockRef, text: value }, session.document?.revision ?? -1),
      openScan: () => inspector.open('scan'),
      compare: files.compare,
      composeScan: () => openPdfScanComposer(app, session.scope.workspace, tab),
      ...(!(obj(session.snapshot.pdfAccess).copy===false) && { scanCopy: () => app.act(pdfOutput.scanCopy) }),
      ...(!(obj(session.snapshot.pdfAccess).copy===false) && { extractText: () => pdfOutput.extractText(pdfNavigation.pages.selected()) }),
      exportPageText: () => {
        const pages = pdfNavigation.pages.selected();
        return pdfOutput.exportData('text', { pageNumbers: pages.length ? pages : [session.page] });
      },
      next: () => {
        const items=pdfReviewAnnotations(list(session.snapshot.annotationIndex),inspector.author,inspector.display);
        if (!items.length) return;
        const index = items.findIndex(item => item.id === session.selection.annotation?.id);
        showReviewAnnotation(itemAt(items, (index + 1) % items.length));
      },
      hasNext: pdfReviewAnnotations(list(session.snapshot.annotationIndex),inspector.author,inspector.display).length>0,
      ...(inspector.reviewing && { filteredAuthor: inspector.author }),
      export: onlySelected => {
        if(onlySelected==='filtered'){
          const items=inspector.reviewing&&inspector.author
            ?pdfReviewAnnotations(list(session.snapshot.annotationIndex),inspector.author,inspector.display):[];
          if(!items.length)throw new Error(local(['请在批注列表中筛选有结果的作者。','Choose an author with matching annotations.']));
          return pdfOutput.exportData('annotation-data',{scope:'filtered',author:inspector.author,query:inspector.display.query,
            pageNumbers:[...new Set(items.map(item=>number(item.pageNumber)))],annotationIds:items.map(item=>item.id),includeThreads:true});
        }
        if (onlySelected==='all') return pdfOutput.exportData('annotation-data', { scope:'all',
          pageNumbers:Array.from({length:number(session.snapshot.pageCount)},(_,index)=>index+1),
        });
        if (onlySelected && inspector.selected.size>1) {
          const annotations=list(session.snapshot.annotationIndex).filter(item=>inspector.selected.has(text(item.id)));
          if (annotations.length) return pdfOutput.exportData('annotation-data',{
            pageNumbers:[...new Set(annotations.map(item=>number(item.pageNumber)))],annotationIds:annotations.map(item=>item.id),
          });
        }
        const chosen = session.selection.annotation;
        if (onlySelected && chosen?.id) return pdfOutput.exportData('annotation-data', { pageNumbers: [number(chosen.pageNumber) || session.page], annotationIds: [chosen.id] });
        const pages = pdfNavigation.pages.selected();
        return pdfOutput.exportData('annotation-data', { pageNumbers: pages.length ? pages : [session.page] });
      },
    });
  }
  return {
    edits, window, read, activity, commit: session.commit,
    print: files.print, download: files.download, fileActions: files.fileActions,
    renderInspector: inspector.render,
    async flush() { await session.commit(); await session.pending },
    reset(signal:AbortSignal) {
      pdfFind.refresh(signal);
      pdfNavigation.clear();
      session.reader = undefined;
    },
    find: pdfFind,
    holdRefresh: tools.holdRefresh, refreshTool: tools.refreshTool,
  };
}
