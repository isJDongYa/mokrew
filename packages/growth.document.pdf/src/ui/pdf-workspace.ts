import { createPdfEditHistory } from './pdf-edit-history.js';
import type { PdfSelection } from './pdf-selection.js';
import { object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Tab } from '@mokrew/workbench/workbench';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import type { PdfReviewDisplay } from './pdf-review-panel.js';
import type { OrganizationHost } from './pdf-page-organization.js';
import { createPdfFileCommands } from './pdf-file-commands.js';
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

export type PdfSession = OrganizationHost & Parameters<typeof createPdfTransfers>[0]
  & Parameters<typeof createPdfOutput>[0] & Parameters<typeof createPdfTextClipboard>[0]
  & Parameters<typeof createPdfObjectEditing>[0] & Parameters<typeof createPdfSearch>[0] & {
    tab: Tab;
    view: OfficeView;
    ribbon: HTMLElement;
    selectionStatus: HTMLElement;
    scope: Fields & { session?: string; workspace?: string };
    activate: ReturnType<typeof createOfficeRibbon>['activate'];
    syncRibbon(): void;
    scheduleRibbon(): void;
    restorePosition(target: PdfSelection): void;
    showReviewAnnotation(item: Fields): void;
    showInspector(review: boolean | 'ocr' | 'scan'): void;
    showObjects(): void;
    print(impose?: boolean): Promise<void>;
    compare(): void;
    previewOffice(format: 'docx' | 'pptx' | 'xlsx', anchor: HTMLElement): void;
    toggleReview(): Promise<void>;
    readonly reviewVisible: boolean;
    readonly reviewAuthor: string;
    readonly hideReview: boolean;
    reviewDisplay: PdfReviewDisplay;
    selectedAnnotations: Set<string>;
  };

export function createPdfWorkspace(session: PdfSession, pane: Parameters<typeof createPdfNavigation>[1]) {
  const { app, host, documentRoot, ribbon, view, tab, syncRibbon, showReviewAnnotation } = session;
  const local = (caption: Caption) => officeLabel(app, caption);
  const pdfNavigation = createPdfNavigation(session, pane);
  const pdfTransfers = createPdfTransfers(session);
  const pdfOutput = createPdfOutput(session);
  const pdfClipboard = createPdfTextClipboard(session, pdfOutput);
  const pdfFind = createPdfSearch(session);
  const files = createPdfFileCommands(session);
  const content = createPdfContentEditing(session);
  const tools = createPdfTools(session);
  const { mode } = tools;
  const pdfObjects = createPdfObjectEditing(session, mode);

  function tabs() {
    return pdfRibbon(view, session.snapshot, session.selection, pdfOutput.exportData, session.reader?.annotations(session.page), session.reader?.openView, {
      draw: session.reader && obj(session.snapshot.pdfAccess).annotate!==false ? (mode,finish,selection,calibration)=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        session.reader?.drawAnnotation(mode,finish,selection,undefined,undefined,undefined,undefined,calibration);
      }) : undefined,
      placeText: session.reader && (() => app.act(() => session.reader?.beginTextPlacement())),
      eraseArea: session.reader && obj(session.snapshot.pdfAccess).copy!==false && obj(session.snapshot.pdfAccess).modify!==false
        && !session.snapshot.pdfCertifiedAnnotationsOnly && !session.snapshot.pdfLegacyPageReorderOnly ? () => app.act(pdfOutput.eraseArea) : undefined,
      cropPage: session.reader && obj(session.snapshot.pdfAccess).assemble !== false ? () => app.act(() => session.reader?.beginPageCrop(pdfNavigation.pages.selected(),
        tools.applyEdits)) : undefined,
      markupText: session.reader && obj(session.snapshot.pdfAccess).annotate !== false ? tools.startMarkup : undefined,
      continuous:tools.continuous,
      setContinuous:tools.repeat,
      repeatAction:tools.repeatAction,
      markupMode: session.reader?.markupMode,
      drawingMode:session.reader?.drawingMode,
      drawingPlacement:session.reader?.drawingPlacement,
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
      placeField: session.reader && obj(session.snapshot.pdfAccess).form !== false ? (label,setup)=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        mode.filling=false;
        session.reader?.refreshTool();
        session.reader?.beginPagePlacement('widget-area',label,setup);
      }) : undefined,
      deletePage: obj(session.snapshot.pdfAccess).assemble!==false && session.snapshot.pdfLegacyPageReorderOnly!==true
        ? (anchor,page)=>pdfNavigation.pages.confirmDeletion(anchor,[page]) : undefined,
      duplicatePage:page=>session.apply({operation:'duplicatePage',pageNumber:page,position:page+1},page+1),
      runCommand:session.runCommand,
      insertAnnotation:launch=>{
        const origin=ribbon.querySelector<HTMLElement>('[data-office-tab][aria-selected="true"]')?.dataset.officeTab;
        session.activate('comment',false,()=>{
          mode.annotationOrigin=origin;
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
      reversePages:obj(session.snapshot.pdfAccess).assemble!==false ? pdfNavigation.pages.reverse : undefined,
      ...pdfTransfers(),
      pageViewRotation:()=>session.reader?.location().rotation ?? 0,
      linkToolActive:mode.linkEditing,filling:mode.filling,
      textOnly:mode.textOnly,
      selectTextOnly:session.reader && obj(session.snapshot.pdfAccess).modify!==false ? enabled=>app.act(async()=>{
        const selected=session.document;
        await session.reader?.commitTextEdit();
        await session.pending;
        if (session.lifetime.aborted||!selected||session.document?.id!==selected.id||session.document.mode!=='edit')return;
        mode.textOnly=enabled;
        mode.linkEditing=false;
        session.select({page: session.page});
        session.reader?.refreshTool();
        tools.syncStatus();
      }):undefined,
      linkTool:session.reader && obj(session.snapshot.pdfAccess).annotate!==false ? ()=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        tools.linkEditing(!mode.linkEditing);
      }) : undefined,
      placeLink:session.reader && obj(session.snapshot.pdfAccess).annotate!==false ? setup=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        tools.linkEditing(true);
        session.reader?.beginPagePlacement('link-area',['新链接','New link'],setup);
      }) : undefined,
      placeAnnotation:session.reader && obj(session.snapshot.pdfAccess).annotate!==false ? (area,label,setup,preview,shape)=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        session.reader?.beginPagePlacement(area==='caret'?'caret-point':area?'annotation-area':'annotation-point',label,setup,preview,shape);
      }) : undefined,
      placeFreeText:session.reader && obj(session.snapshot.pdfAccess).annotate!==false ? ()=>app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        session.reader?.beginPagePlacement('annotation-area',['文本框批注','Text box annotation'],placement=>session.reader?.openNewFreeText(placement));
      }) : undefined,
      placeImage:session.reader && obj(session.snapshot.pdfAccess).modify!==false ? file=>content.placeImage(file) : undefined,
      holdRibbonMenu: tools.holdMenu,
      placeSignatureAppearance:session.reader && obj(session.snapshot.pdfAccess).modify!==false ? async appearance=>{
        if (typeof appearance!=='string') return content.placeImage(appearance,true);
        const signal=session.signal;
        if (signal) showPdfSignatureAppearance(app,appearance,signal,file=>content.placeImage(file,true));
      } : undefined,
      replaceImage:session.reader && obj(session.snapshot.pdfAccess).modify!==false ? pdfObjects.replaceImage : undefined,
      vectorEdit:session.reader && obj(session.snapshot.pdfAccess).modify!==false ? {...session.reader.vectorEdit(),toggle:()=>
        session.reader?.toggleVectorEdit((pageNumber,target,points)=>session.apply({operation:'setVectorVertices',pageNumber,target,points}))} : undefined,
      cropImage:session.reader && obj(session.snapshot.pdfAccess).modify!==false ? pdfObjects.cropImage : undefined,
      eraseInkPath:session.reader && obj(session.snapshot.pdfAccess).annotate!==false ? strategy=>session.reader?.startInkEraser(strategy,edits=>
        app.act(()=>tools.applyEdits(edits))) : undefined,
      pasteImage:session.reader && obj(session.snapshot.pdfAccess).modify!==false && typeof navigator.clipboard?.read==='function'
        ? content.pasteImage : undefined,
      addPlacedAnnotation:tools.addAnnotation,
      previewDecoration: session.signal && {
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
        async commit(edit,revision,signal) {
          const live = await session.status(signal);
          signal.throwIfAborted();
          if (live.revision!==revision || session.document?.revision!==revision || session.document.mode!=='edit') {
            throw new Error(edit.operation==='setPageLabelRange'
              ? local(['PDF 已修改，请重新预览页标签。','The PDF changed. Preview the page labels again.'])
              : local(['PDF 已变化，请重新选择页面装饰。','The PDF changed. Select the decoration again.']));
          }
          // apply captures this revision synchronously. The session checks it again at dispatch.
          await session.apply(edit);
        },
      },
      textBlockActions:(session.selection.textBlocks?.length ?? 0)>1 ? {
        style: (selection,style)=>content.editBlocks(selection,style),
        remove:content.confirmDelete,
      } : undefined,
      openObjects:session.reader && session.showObjects,
      translateSelection: session.selection.selectedText ? content.translate : undefined,
      ...pdfClipboard.commands(),
      findReplace:pdfFind.replace,
      textBrush:tools.brush,
      brushSource:tools.brushLabel(),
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
          await session.apply(command);
        }),
      openMedia: () => files.media(),
      generateContents: files.contents,
      tableReview: pdfOutput.tableReview(),
      ...pdfOutput.production.tools(),
      ...pdfOutput.copies,
      previewOffice: obj(session.snapshot.pdfAccess).copy === false ? undefined : session.previewOffice,
      open: () => session.showInspector(true),
      hideReview:session.hideReview,toggleReview:session.toggleReview,
      selectAnnotations:session.reader && session.snapshot.pdfCertifiedAnnotationsOnly!==true && obj(session.snapshot.pdfAccess).annotate!==false ? ()=>app.act(async()=>{
        await session.reader?.commitTextEdit();await session.pending;
        session.showInspector(true);session.reader?.beginAnnotationBatch();
      }) : undefined,
      openForm: () => app.act(async () => {
        await session.reader?.commitTextEdit();
        const selected=session.selection.page===session.page ? text(session.selection.fieldWidgets?.at(-1)?.widget.id ?? obj(session.selection.field?.widget).id) : '';
        const focus=selected || mode.widgetFocus;
        mode.filling = true;
        mode.returnToFill=false;
        session.select({page: session.page});
        session.showInspector(false);
        if (focus) session.reader?.focusFormWidget(focus,session.page);
      }),
      fieldProperties:pdfObjects.fieldProperties,
      beforeFormData:pdfOutput.commit,
      extractPicture: obj(session.snapshot.pdfAccess).copy === false ? undefined : pdfOutput.extractPicture,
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
      printQueue:impose=>app.act(()=>session.print(impose)),
      designForm: () => app.act(async()=>{
        await session.reader?.commitTextEdit();
        await session.pending;
        if(mode.filling)mode.returnToFill=true;
        mode.filling = false;
        session.select({page: session.page});
        session.showInspector(false);
      }),
      signatures: files.signatures,
      protection: files.protection,
      openOcr: () => session.showInspector('ocr'),
      capturePage:obj(session.snapshot.pdfAccess).copy===false?undefined:pdfOutput.capturePage,
      regionText:obj(session.snapshot.pdfAccess).copy===false?undefined:anchor=>{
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
      },
      editOcr: (page, blockRef, value) => content.prepareOcr({ page, blockRef, text: value }, session.document?.revision ?? -1),
      openScan: () => session.showInspector('scan'),
      compare: session.compare,
      composeScan: () => openPdfScanComposer(app, session.scope.workspace, tab),
      scanCopy:obj(session.snapshot.pdfAccess).copy===false ? undefined : () => app.act(pdfOutput.scanCopy),
      extractText:obj(session.snapshot.pdfAccess).copy===false ? undefined : () => pdfOutput.extractText(pdfNavigation.pages.selected()),
      exportPageText: () => {
        const pages = pdfNavigation.pages.selected();
        return pdfOutput.exportData('text', { pageNumbers: pages.length ? pages : [session.page] });
      },
      next: () => {
        const items=pdfReviewAnnotations(list(session.snapshot.annotationIndex),session.reviewAuthor,session.reviewDisplay);
        if (!items.length) return;
        const index = items.findIndex(item => item.id === session.selection.annotation?.id);
        showReviewAnnotation(items[(index + 1) % items.length]!);
      },
      hasNext: pdfReviewAnnotations(list(session.snapshot.annotationIndex),session.reviewAuthor,session.reviewDisplay).length>0,
      filteredAuthor:session.reviewVisible?session.reviewAuthor:undefined,
      export: onlySelected => {
        if(onlySelected==='filtered'){
          const items=session.reviewVisible&&session.reviewAuthor
            ?pdfReviewAnnotations(list(session.snapshot.annotationIndex),session.reviewAuthor,session.reviewDisplay):[];
          if(!items.length)throw new Error(local(['请在批注列表中筛选有结果的作者。','Choose an author with matching annotations.']));
          return pdfOutput.exportData('annotation-data',{scope:'filtered',author:session.reviewAuthor,query:session.reviewDisplay.query,
            pageNumbers:[...new Set(items.map(item=>number(item.pageNumber)))],annotationIds:items.map(item=>item.id),includeThreads:true});
        }
        if (onlySelected==='all') return pdfOutput.exportData('annotation-data', { scope:'all',
          pageNumbers:Array.from({length:number(session.snapshot.pageCount)},(_,index)=>index+1),
        });
        if (onlySelected && session.selectedAnnotations.size>1) {
          const annotations=list(session.snapshot.annotationIndex).filter(item=>session.selectedAnnotations.has(text(item.id)));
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
    edits: createPdfEditHistory(session, pdfNavigation.pages),
    navigation: pdfNavigation, output: pdfOutput, clipboard: pdfClipboard, find: pdfFind, objects: pdfObjects,
    content, files, tools, tabs,
  };
}
