import { object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openPdfProtection } from './pdf-protection.js';
import { showPdfSpecialAnnotations } from './office-pdf-catalog.js';
import { showPdfSignatures } from './pdf-signatures.js';
import { openPdfSigning } from './pdf-signing.js';

import type { PdfSession } from './pdf-workspace.js';

export function createPdfFileCommands(session: PdfSession) {
  const { app, tab } = session;
  const local = (caption: Caption) => officeLabel(app, caption);
  function openPdfSpecialAnnotations(activatedAnnotation?: string) {
    const lifetime = session.signal;
    const canRead = obj(session.snapshot.pdfAccess).copy !== false;
    const annotations=list(session.snapshot.annotationIndex).filter(annotation=>!activatedAnnotation || annotation.id===activatedAnnotation);
    showPdfSpecialAnnotations(app, annotations, canRead
      ? (resource, signal) => app.api('document.resource', { ...session.scope, resource }, signal) : undefined, lifetime,
    async (annotationId,assetRef,signal,modelElapsed) =>
      (await session.read({view:'model-preview',annotationId,assetRef,modelElapsed},signal)).content,
    session.document?.mode==='edit' && session.snapshot.pdfCertifiedAnnotationsOnly!==true && session.snapshot.pdfLegacyPageReorderOnly!==true
      ? (annotationId,pageNumber,speed)=>session.apply({operation:'setModelAnimationSpeed',annotationId,pageNumber,speed})
      : undefined,{
        read:canRead ? async (annotationId,page,viewRef,signal)=>
          (await session.read({view:'rich-media-view',annotationId,page,viewRef},signal)).content : undefined,
        setInitial:session.document?.mode==='edit' && session.snapshot.pdfCertifiedAnnotationsOnly!==true && session.snapshot.pdfLegacyPageReorderOnly!==true
          ? (annotationId,pageNumber,viewRef)=>session.apply({operation:'setRichMediaInitialView',annotationId,pageNumber,viewRef}) : undefined,
        setClassicPlacement:session.document?.mode==='edit' && session.snapshot.pdfCertifiedAnnotationsOnly!==true && session.snapshot.pdfLegacyPageReorderOnly!==true
          ? (annotationId,pageNumber,style)=>session.apply({operation:'setClassic3dPlacement',annotationId,pageNumber,style}) : undefined,
        setClassicNodeVisibility:session.document?.mode==='edit' && session.snapshot.pdfCertifiedAnnotationsOnly!==true && session.snapshot.pdfLegacyPageReorderOnly!==true
          ? (annotationId,pageNumber,nodeName,visible)=>session.apply({operation:'setClassic3dNodeVisibility',annotationId,pageNumber,nodeName,visible}) : undefined,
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
      const pages=Array.isArray(current.pages)?current.pages.map(Number):[];
      const apply=async(action:'add'|'update'|'remove',params:Fields={})=>{
        assertCurrent(found.document.revision);
        const planned=await session.read({view:'contents-plan',action,...params,language:local(['zh','en'])},signal);
        assertCurrent(planned.document.revision);
        await session.apply(obj(planned.content.edit),number(planned.content.page));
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
    const state = result.content as Parameters<typeof openPdfProtection>[3];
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

  return { media: openPdfSpecialAnnotations, contents: generatePdfContents, protection: protectPdf, signatures: inspectPdfSignatures };
}
