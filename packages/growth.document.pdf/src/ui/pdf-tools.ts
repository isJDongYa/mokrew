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
import { pdfOperation } from './pdf-edit.js';
import { itemAt, records as list, numeric as number, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { pdfSelectionCaption } from './pdf-selection.js';
import { openPdfHelp } from './pdf-local-help.js';
import type { PdfSelection } from './pdf-selection.js';
import type { PdfCanvasTool } from './pdf-reader.js';
import type { PdfTextMarkup } from './pdf-text-markup.js';
import type { PdfSession } from './pdf-workspace.js';

export function createPdfTools(session: PdfSession) {
  const { app, documentRoot, host, ribbon, selectionStatus, syncRibbon, scheduleRibbon, showReviewAnnotation } = session;
  const local = (caption: Caption) => officeLabel(app, caption);
  const mode: {
    filling:boolean; returnToFill:boolean; linkEditing:boolean; textOnly:boolean;
    annotationOrigin?:string; widgetFocus?:string;
  } = {
    filling: false, returnToFill: false, linkEditing: false, textOnly: false,
  };
  function setPdfLinkEditing(active:boolean): void {
    mode.linkEditing=active;
    session.select({page: session.page});
    session.reader?.refreshTool();
  }
  let pdfTextBrush: { revision: number; style: Fields; label?:string } | undefined;
  function brushLabel(){
    return session.document?.mode==='edit' && pdfTextBrush && pdfTextBrush.revision===session.document.revision ? pdfTextBrush.label : undefined;
  }
  function stopPdfBrush(){
    pdfTextBrush=undefined;
    delete documentRoot.dataset.pdfFormatBrush;
    syncRibbon();
  }
  async function applyEdits(edits: Fields[]) {
    if (edits.length) await session.apply(edits.length === 1 ? pdfOperation(itemAt(edits, 0)) : {operation: 'batch', edits: edits.map(pdfOperation)});
  }
  function applyPdfBrush(value:PdfSelection){
    const sampled=pdfTextBrush;
    if (!sampled?.label || !brushLabel() || !value.selectedText || documentRoot.dataset.pdfTool!=='content')return;
    const ranges=value.textStyleRanges ?? (value.text && value.textRange ? [{text:value.text,...value.textRange}] : []);
    if (!ranges.length || ranges.some(run=>!run.text.editTarget || run.text.ocrBlock || run.end<=run.start)) return;
    const edits=ranges.map(run=>({operation:'setTextStyle',pageNumber:value.page,target:run.text.editTarget,
      start:run.start,end:run.end,style:sampled.style}));
    app.act(async()=>{
      await applyEdits(edits);
      if (session.document && !session.lifetime.aborted && sampled===pdfTextBrush && documentRoot.dataset.pdfTool==='content') {
        sampled.revision=session.document.revision;
        syncRibbon();
      }
    });
  }
  let repeatPdfComments=false;
  let pdfDrawingGeneration=0;
  function setPdfRepeat(enabled:boolean) {
    repeatPdfComments=enabled;
    pdfDrawingGeneration++;
    session.reader?.refreshTool();
    scheduleRibbon();
  }
  function repeatPdfAction(restart:()=>void) {
    const generation=pdfDrawingGeneration,owner=session.document?.id;
    return ()=>{
      if (repeatPdfComments && generation===pdfDrawingGeneration && !session.lifetime.aborted && owner===session.document?.id
        && session.document?.mode==='edit' && documentRoot.dataset.pdfTool==='annotation'
        && !documentRoot.hasAttribute('data-pdf-drawing') && !session.reader?.markupMode()) restart();
    };
  }
  function startPdfMarkup(kind:PdfTextMarkup) {
    const resume=repeatPdfAction(()=>startPdfMarkup(kind));
    app.act(()=>session.reader?.beginTextMarkup(kind,edits=>app.act(async()=>{
      await applyEdits(edits);
      resume();
    }),scheduleRibbon));
  }
  let pdfRibbonMenu: {reader:typeof session.reader; refresh:boolean}|undefined;
  function pdfToolForTab(tab: string|undefined): PdfCanvasTool {
    if (tab==='forms') return mode.filling || session.snapshot.pdfCertifiedFill ? 'fill' : 'form';
    if (tab==='comment') return 'annotation';
    if (tab==='protect') return 'redaction';
    if (tab==='edit' && mode.linkEditing) return 'link';
    return tab==='edit' || tab==='picture' ? 'content' : 'general';
  }
  function syncPdfSelectionStatus(): void {
    const caption = session.document?.mode === 'edit' ? pdfSelectionCaption(session.selection) : undefined;
    const sample=brushLabel();
    documentRoot.toggleAttribute('data-pdf-format-brush',Boolean(sample));
    const textOnly=mode.textOnly&&session.document?.format==='pdf'&&session.document.mode==='edit'&&documentRoot.dataset.pdfTool==='content';
    selectionStatus.hidden = !caption && !sample && !textOnly;
    selectionStatus.textContent = sample ? local(['格式刷 · '+sample+' · 拖选文字，Esc 退出','Format painter · '+sample+' · Drag text, Esc to exit'])
      : textOnly ? local(['仅可选择文字','Text selection only']) : caption ? local(caption) : '';
    if (session.selection.path) {
      const {streamObjectNumber,streamGenerationNumber,startOperatorIndex,operatorIndex}=session.selection.path;
      selectionStatus.dataset.pathSource=[streamObjectNumber,streamGenerationNumber,startOperatorIndex,operatorIndex].join(':');
      selectionStatus.title=local(['内容流','Content stream'])+' '+streamObjectNumber+' '+streamGenerationNumber+' · '
        +local(['操作符','Operators'])+' '+startOperatorIndex+'–'+operatorIndex;
    } else {
      delete selectionStatus.dataset.pathSource;
      selectionStatus.removeAttribute('title');
    }
  }
  async function addPlacedPdfAnnotation(edit:Fields):Promise<void> {
    const page=number(edit.pageNumber);
    const revision=session.document?.revision;
    const previous=await session.read({page},session.lifetime);
    if (session.document?.revision!==revision || previous.document.revision!==revision) {
      throw new Error(local(['PDF 已变化，请重新放置批注。','The PDF changed. Place the annotation again.']));
    }
    const before=new Set(list(list(previous.content.pages)[0]?.annotations).map(item=>item.id));
    const repeat=repeatPdfComments && edit.operation==='addShapeAnnotation';
    await session.apply(pdfOperation(edit));
    if (repeat) return;
    if (session.lifetime.aborted) return;
    const {content}=await session.read({page},session.lifetime);
    const created=list(list(content.pages)[0]?.annotations).find(item=>!before.has(item.id));
    if (created) showReviewAnnotation({...created,pageNumber:page});
  }
  window.addEventListener('keydown',event=>{
    if (event.key==='F1' && host.offsetWidth && session.signal) {
      openPdfHelp(event,ribbon,app,session.signal);
      return;
    }
    if (event.key==='Escape' && !event.isComposing && host.offsetWidth && brushLabel()
      && !window.document.querySelector('dialog[open],.form-popover,.menu')) {
      event.preventDefault();
      event.stopImmediatePropagation();
      stopPdfBrush();
      return;
    }
    if(event.key==='Escape' && !event.isComposing && repeatPdfComments && host.offsetWidth
      && !window.document.querySelector('dialog[open],.form-popover,.menu'))setPdfRepeat(false);
  },{signal:session.lifetime,capture:true});

  function refreshTool() {
    session.reader?.refreshTool();
    if (mode.textOnly) syncPdfSelectionStatus();
    if (repeatPdfComments && documentRoot.dataset.pdfTool!=='annotation')setPdfRepeat(false);
    if (pdfTextBrush?.label && documentRoot.dataset.pdfTool!=='content')stopPdfBrush();
  }
  function holdMenu() {
    const hold = pdfRibbonMenu = {reader: session.reader, refresh: false};
    return () => {
      if (pdfRibbonMenu !== hold) return;
      pdfRibbonMenu = undefined;
      if (hold.refresh && !session.lifetime.aborted && session.reader === hold.reader) scheduleRibbon();
    };
  }
  function holdRefresh() {
    if (!pdfRibbonMenu || pdfRibbonMenu.reader !== session.reader) return false;
    pdfRibbonMenu.refresh = true;
    return true;
  }
  return {
    mode, applyEdits, toolForTab: pdfToolForTab, linkEditing: setPdfLinkEditing, refreshTool, holdMenu, holdRefresh,
    syncStatus: syncPdfSelectionStatus, brushLabel, stopBrush: stopPdfBrush, applyBrush: applyPdfBrush,
    get brush() { return pdfTextBrush?.revision === session.document?.revision ? pdfTextBrush?.style : undefined },
    sample(revision: number, style: Fields, label?: string) {
      pdfTextBrush = {revision, style: {...style, fitOriginal:true}, ...(label !== undefined && { label })};
    },
    get continuous() { return repeatPdfComments },
    repeat: setPdfRepeat, repeatAction: repeatPdfAction, startMarkup: startPdfMarkup, addAnnotation: addPlacedPdfAnnotation,
  };
}
