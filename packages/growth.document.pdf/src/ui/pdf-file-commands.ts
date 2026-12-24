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
import { projectedPdfEdit } from './pdf-edit.js';
import { readProtection, readComparison } from './pdf-responses.js';
import { readDocumentAsset } from '@mokrew/document/ui/document-results';
import { reader, shape, text as isText } from '@mokrew/contracts/response-checks';
import { blurOfficeInput } from '@mokrew/document/ui/office-workbench';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { openPdfComparison } from './pdf-compare-dialog.js';
import { openPdfPrintLayout } from './pdf-print-layout.js';
import { openPdfConversion } from './pdf-page-output.js';
import type { createPdfNavigation } from './pdf-navigation.js';
import type { createPdfOutput } from './pdf-output.js';
import { optionalField, isList, object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openPdfProtection } from './pdf-protection.js';
import { showPdfSpecialAnnotations } from './office-pdf-catalog.js';
import { showPdfSignatures } from './pdf-signatures.js';
import { openPdfSigning } from './pdf-signing.js';

import type { PdfSession } from './pdf-workspace.js';

const readFile = reader(shape({id: isText, format: isText}), 'document.open');
const readSavedPath = reader(shape({path: isText}), 'document.save');

export type FileServices = {
  printPreviews: Parameters<typeof openPdfPrintLayout>[1];
  previewClients(signal:AbortSignal): Parameters<typeof openPdfConversion>[3];
};

export function createPdfFileCommands(session: PdfSession, services:FileServices,
    output:ReturnType<typeof createPdfOutput>, pages:ReturnType<typeof createPdfNavigation>['pages']) {
  const { app, tab, scope, lifetime } = session;
  const local = (caption: Caption) => officeLabel(app, caption);
  function openPdfSpecialAnnotations(activatedAnnotation?: string) {
    const lifetime = session.signal;
    const canRead = obj(session.snapshot.pdfAccess).copy !== false;
    const annotations=list(session.snapshot.annotationIndex).filter(annotation=>!activatedAnnotation || annotation.id===activatedAnnotation);
    showPdfSpecialAnnotations(app, annotations, canRead
      ? (resource, signal) => app.api('document.resource', { ...session.scope, resource }, signal).then(readDocumentAsset) : undefined, lifetime,
    async (annotationId,assetRef,signal,modelElapsed) =>
      (await session.read({view:'model-preview',annotationId,assetRef,modelElapsed},signal)).content,
    session.document?.mode==='edit' && session.snapshot.pdfCertifiedAnnotationsOnly!==true && session.snapshot.pdfLegacyPageReorderOnly!==true
      ? (annotationId,pageNumber,speed)=>session.apply({operation:'setModelAnimationSpeed',annotationId,pageNumber,speed})
      : undefined,{
        ...(canRead ? { read: async (annotationId,page,viewRef,signal)=>
          (await session.read({view:'rich-media-view',annotationId,page,viewRef},signal)).content } : {}),
        ...(session.document?.mode==='edit' && session.snapshot.pdfCertifiedAnnotationsOnly!==true && session.snapshot.pdfLegacyPageReorderOnly!==true ? { setInitial: (annotationId,pageNumber,viewRef)=>session.apply({operation:'setRichMediaInitialView',annotationId,pageNumber,viewRef}) } : {}),
        ...(session.document?.mode==='edit' && session.snapshot.pdfCertifiedAnnotationsOnly!==true && session.snapshot.pdfLegacyPageReorderOnly!==true ? { setClassicPlacement: (annotationId,pageNumber,style)=>session.apply({operation:'setClassic3dPlacement',annotationId,pageNumber,style}) } : {}),
        ...(session.document?.mode==='edit' && session.snapshot.pdfCertifiedAnnotationsOnly!==true && session.snapshot.pdfLegacyPageReorderOnly!==true ? { setClassicNodeVisibility: (annotationId,pageNumber,nodeName,visible)=>session.apply({operation:'setClassic3dNodeVisibility',annotationId,pageNumber,nodeName,visible}) } : {}),
      },activatedAnnotation);
  }
  function generatePdfContents(anchor:HTMLElement) {
    const total=number(session.snapshot.pageCount), state=session.document, signal=session.signal;
    if(!total || !state || !signal) return;
    const at=anchor.getBoundingClientRect();
    const assertCurrent=(revision:unknown)=>{
      signal.throwIfAborted();
      if(session.document?.revision!==state.revision || revision!==state.revision) {
        throw new Error(local(['PDF 已修改，请重新生成目录。','The PDF changed. Generate the contents again.']));
      }
    };
    app.act(async()=>{
      const found=await session.read({view:'contents-plan',action:'inspect'},signal);
      assertCurrent(found.document.revision);
      const current=found.content;
      const pages=isList(current.pages)?current.pages.map(Number):[];
      const apply=async(action:'add'|'update'|'remove',params:Fields={})=>{
        assertCurrent(found.document.revision);
        const planned=await session.read({view:'contents-plan',action,...params,language:local(['zh','en'])},signal);
        assertCurrent(planned.document.revision);
        await session.apply(projectedPdfEdit(obj(planned.content.edit)),number(planned.content.page));
      };
      const form=()=>app.form(at,[
        {id:'title',label:local(['目录标题','Contents title']),value:text(current.title)||local(['目录','Contents'])},
        {id:'position',label:local(['插入前页码','Insert before page']),type:'number',value:String(pages[0]??1)},
        {id:'levels',label:local(['书签层级','Bookmark levels']),value:current.topLevel?'top':'all',options:[
          {value:'all',label:local(['全部层级','All levels'])},{value:'top',label:local(['仅一级书签','Top level only'])},
        ]},
      ],async ({title='',position='1',levels})=>{
        await apply(pages.length?'update':'add',{title,position:Number(position),topLevel:levels==='top'});
      });
      if(!pages.length){ form(); return }
      const range=pages.join(', ');
      app.popups.menu(at,[
        {label:local(['更新目录','Update contents']),icon:'refresh-cw',run:form},
        {label:local(['删除目录页 '+range,'Remove contents pages '+range]),icon:'trash-2',danger:true,
          run:()=>app.popups.menu(at,[{label:local(['确认删除目录页 '+range,'Confirm removal of contents pages '+range]),
            danger:true,run:()=>app.act(()=>apply('remove'))}])},
      ],{caption:local(['已生成目录页 '+range,'Generated contents pages '+range])});
    });
  }
  let inspectingPdfSignatures = false;

  // This is also available from File, without changing the current editing tool.
  async function protectPdf(): Promise<void> {
    const active = session.signal;
    if (!session.document || !active || active.aborted) return;
    const result = await session.read({ view: 'security', policy:true, revision:session.document.revision }, active);
    const state = readProtection(result.content);
    openPdfProtection(app, session.scope, result.document, state, active, path => app.openPath(path, tab.workspaceId, undefined, tab));
  }

  async function inspectPdfSignatures(): Promise<void> {
    const signal = session.signal;
    if (!signal || inspectingPdfSignatures || window.document.querySelector('.pdf-signatures-dialog[open]')) return;
    inspectingPdfSignatures = true;
    try {
      const result = await session.read({ view: 'signatures' }, signal);
      signal.throwIfAborted();
      showPdfSignatures(app, result.document.name, result.content, signal, () =>
        openPdfSigning(app, session.scope, result.document, signal, path => app.openPath(path, tab.workspaceId, undefined, tab)),
        (reference,signedRevision,page,revisionSignal) =>
          session.read({view:'signed-revision',reference,signedRevision,page,revision:result.document.revision},revisionSignal).then(result=>result.content));
    } finally { inspectingPdfSignatures = false }
  }

  function convert(format: 'docx' | 'pptx' | 'xlsx', anchor: HTMLElement) {
    const source = pages.outputSource();
    if (source) openPdfConversion(source, format, anchor, services.previewClients(source.signal));
  }

  let comparison: ReturnType<typeof openPdfComparison> | undefined;
  lifetime.addEventListener('abort', () => comparison?.dispose(), {once:true});
  function compare() {
    let reference: {id:string; format:string} | undefined;
    openPathPicker(app, {
      kind: 'file', title: local(['选择对照 PDF', 'Choose PDF to compare']), ...optionalField('workspace', scope.workspace), accept: app.tr('confirm'),
      confirm: async ([path]) => {
        const invalid = local(['请选择 PDF 文档', 'Choose a PDF document']);
        if (!/\.pdf$/iu.test(path)) throw new Error(invalid);
        const file = readFile(await app.api('document.open', { ...scope, path, editor: session.localFile }, lifetime));
        if (file.format !== 'pdf') throw new Error(invalid);
        reference = file;
      },
      accepted: () => {
        if (!reference || lifetime.aborted) return;
        const referenceId = reference.id;
        comparison?.dispose();
        comparison = openPdfComparison(app, session.page, async (leftPage, rightPage, signal, align, pairIndex) => {
          const result = await session.read({view:'compare-pdf', referenceId, leftPage, rightPage, align, pairIndex}, signal);
          return readComparison(result.content);
        });
      },
    });
  }

  async function print(impose=false) {
    const {printPreviews} = services;
    const source = session.document;
    if (!source || !session.reader || printPreviews.visible) return;
    const allowed = () => obj(session.snapshot.pdfAccess).print !== false;
    const restricted = () => app.alert(local(['当前 PDF 权限不允许打印。', 'The current PDF permissions restrict printing.']));
    if (!allowed()) { restricted(); return }
    if (source.mode === 'edit') await output.commit();
    const {document, reader, snapshot} = session;
    if (lifetime.aborted || document?.id !== source.id || !reader || printPreviews.visible) return;
    if (!allowed()) { restricted(); return }
    const selected = session.selectedPages();
    await openPdfPrintLayout(app, printPreviews, document.name, snapshot,
      (page, comments, signal, forms, area) => reader.image(page, true, signal, comments, forms, area),
      { key: document.id, tab, impose, selectedPages: selected.length ? selected : [reader.location().page] });
  }

  async function newCopy() {
    blurOfficeInput(session.host);
    await output.commit();
    const {document:source, signal} = session;
    if (!source || !signal || signal.aborted) return;
    const label=local(['新建副本','Create a copy']);
    const suffix=source.dirty?local(['（含未保存修改）',' including unsaved edits']):'';
    let created='';
    openPathPicker(app,{
      kind:'save',title:label,accept:app.tr('save'),...optionalField('workspace', scope.workspace),
      name:source.name.replace(/\.pdf$/iu,'')+'-copy.pdf',...optionalField('path', source.path),
      notice:local(['从 '+source.name+' 的当前修订 '+source.revision+suffix+' 新建副本。原标签及其修改保留。',
        'Copy '+source.name+' revision '+source.revision+suffix+'. The original tab keeps its edits.']),
      confirm:async([path])=>{
        const result=readSavedPath(await app.api('document.save',{...scope,path,copy:'pdf-revision',revision:source.revision},signal));
        created=result.path;
      },
      accepted:()=>app.openPath(created,tab.workspaceId,undefined,tab),
    });
  }

  function fileActions() {
    return [
      { label:local(['新建副本','Create a copy']), icon:'copy', run:()=>app.act(newCopy) },
      { label:local(['导出全文纯文本','Export full text']), icon:'file-text', run:()=>app.act(()=>output.exportData('text')) },
      { label:local(['文档定稿','Finalize document']), icon:'file-check', run:()=>app.act(output.production.finalize) },
    ];
  }

  function download() {
    const source = session.document;
    if (source) return {name:source.name, request:{...scope,revision:source.revision}};
    return undefined;
  }

  return {
    media: openPdfSpecialAnnotations, contents: generatePdfContents, protection: protectPdf, signatures: inspectPdfSignatures,
    compare, convert, fileActions, print, download,
  };
}
