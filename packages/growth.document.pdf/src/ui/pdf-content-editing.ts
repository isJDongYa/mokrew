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
import { pdfOperation, type PdfPlacement } from './pdf-edit.js';
import { isBox } from '@mokrew/contracts/pdf-values';
import { optionalField, object as obj, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { pdfNativeEditNotice } from './pdf-inline-text.js';
import { element } from '@mokrew/workbench/ui/elements';
import { encodeBase64 } from '@mokrew/workbench/ui/values';
import { openSelectionReview } from '@mokrew/document/ui/office-selection-review';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import type { PdfSelection } from './pdf-selection.js';
import type { PdfSession } from './pdf-workspace.js';

export function createPdfContentEditing(session: PdfSession) {
  const { app } = session;
  const local = (caption: Caption) => officeLabel(app, caption);
  async function editPdfTextBlocks(selection:PdfSelection, style?:Fields, revision=session.document?.revision): Promise<void> {
    const ids=new Set(selection.textBlocks?.map(block=>block.id));
    const stillSelected=()=>session.document?.mode==='edit' && session.document.revision===revision
      && session.selection.page===selection.page && session.selection.textBlocks?.length===ids.size
      && session.selection.textBlocks.every(block=>ids.has(block.id));
    const changed=()=>new Error(local(['PDF 文字块选区已变化，请重新选择。','The PDF text block selection changed. Select the blocks again.']));
    if (!ids.size || !stillSelected()) throw changed();
    const result=await session.read({page:selection.page},session.signal);
    if (result.document.revision!==revision || !stillSelected()) throw changed();
    const runs=list(list(result.content.pages)[0]?.textItems).filter(run=>ids.has(run.textBlockId) && text(run.text));
    if (new Set(runs.map(run=>run.textBlockId)).size!==ids.size || runs.length>1000
      || runs.some(run=>!Object.keys(obj(run.editTarget)).length || pdfNativeEditNotice(run))) {
      throw new Error(local(['无法安全修改所选文字块。','The selected PDF text blocks cannot be changed safely.']));
    }
    const edits=runs.map(run=>style ? {operation:'setTextStyle',pageNumber:selection.page,target:run.editTarget,
      start:0,end:text(run.text).length,style} : {operation:'replaceText',pageNumber:selection.page,target:run.editTarget,text:''});
    if (edits.length) await session.apply({operation:'batch',edits:edits.map(pdfOperation)});
  }
  function confirmPdfBlockDelete(anchor:HTMLElement,selection:PdfSelection):void {
    const count=selection.textBlocks?.length ?? 0;
    if (!count) return;
    const revision=session.document?.revision;
    const label=count===1 ? local(['删除文字块','Delete text block']) : local(['删除 '+count+' 个文字块','Delete '+count+' text blocks']);
    app.popups.menu(anchor.getBoundingClientRect(),[{label,icon:'trash-2',
      danger:true,run:()=>app.act(()=>editPdfTextBlocks(selection,undefined,revision))}]);
  }
  async function placePdfImage(file:Pick<OfficeFile,'mime'|'base64'>,signatureAppearance=false):Promise<void> {
    const signal=session.signal;
    const reader=session.reader;
    if (!signal || !reader) return;
    const img=element('img','pdf-image-placement-ghost');
    img.alt='';
    img.setAttribute('aria-hidden','true');
    img.src='data:'+file.mime+';base64,'+file.base64;
    await img.decode();
    await reader.commitTextEdit();
    await session.pending;
    if (signal.aborted || session.reader!==reader) return;
    if (signatureAppearance) {session.activate('edit');reader.refreshTool()}
    const pageBox=list(session.snapshot.pageSizes)[session.page-1]?.cropBox;
    const [left,bottom,right,top]=isBox(pageBox) ? pageBox : [0,0,612,792] as const;
    const ratio=Math.min(180/img.naturalWidth,(right-left)*.7/img.naturalWidth,(top-bottom)*.7/img.naturalHeight);
    const width=img.naturalWidth*ratio,height=img.naturalHeight*ratio;
    const caption:Caption=signatureAppearance ? ['待放置签名外观','Signature appearance placement'] : ['待放置图片','Image placement'];
    reader.beginPagePlacement('image-point',caption,placement=>{
      const [x,y,maxX,maxY]=placement.box;
      const apply=(position:PdfPlacement)=>session.apply({operation:'addImage',pageNumber:placement.page,...position,
        mimeType:file.mime,dataBase64:file.base64});
      if (signatureAppearance) {reader.stageSignatureAppearance(placement,img.src,apply);return}
      app.act(async()=>{
        try { await apply({x,y,width:maxX-x,height:maxY-y}) }
        finally { placement.anchor.remove() }
      });
    },{width,height,element:img,resizable:!signatureAppearance});
  }

  async function pastePdfImage():Promise<void> {
    const signal=session.signal;
    if (!signal || signal.aborted) return;
    let items: ClipboardItems;
    try { items=await navigator.clipboard.read() }
    catch (error) {
      if (signal.aborted) return;
      if (error instanceof DOMException && error.name==='NotAllowedError') {
        throw new Error(local(['无法读取剪贴板，请允许访问或从文件选择图片。','Allow clipboard access or choose an image from a file.']));
      }
      throw error;
    }
    if (signal.aborted) return;
    for (const item of items) {
      const mime=item.types.find(type=>type==='image/png' || type==='image/jpeg');
      if (!mime) continue;
      const blob=await item.getType(mime);
      if (blob.size>20*1024*1024) throw new Error(local(['插入的文件不能超过 20 MiB','Inserted files must be at most 20 MiB']));
      const bytes=new Uint8Array(await blob.arrayBuffer());
      if (!signal.aborted) await placePdfImage({mime,base64:encodeBase64(bytes)});
      return;
    }
    throw new Error(local(['剪贴板中没有 PNG 或 JPEG 图片。','The clipboard has no PNG or JPEG image.']));
  }

  async function measurePdfReplacement(edit:Fields,cancel:AbortSignal) {
    const revision=session.document?.revision;
    const response=await session.read({view:'text-font-replacement',edit},cancel);
    if (response.document.revision!==revision || session.document?.revision!==revision) {
      throw new Error(local(['PDF 已修改，请重新选择文字。','The PDF changed. Select the text again.']));
    }
    return {width:number(response.content.width),available:number(response.content.available),fits:response.content.fits===true};
  }
  async function preparePdfOcrCommand(parameters: Fields, revision: number, signal?: AbortSignal): Promise<Fields> {
    const prepared = await session.read({ view: 'ocr-block-prepare', ...parameters }, signal);
    const state = await session.status(signal ?? session.lifetime);
    if (revision !== state.revision || revision !== prepared.document.revision || revision !== session.document?.revision) {
      throw new Error(local(['PDF 已修改，请重新选择文字', 'The PDF changed. Select the text again.']));
    }
    return obj(prepared.content.edit);
  }

  function translatePdfSelection(): void {
    if (!session.document || !session.selection.selectedText) return;
    const range=session.selection.textRange;
    const target=obj(session.selection.text?.editTarget);
    const original=text(session.selection.text?.text);
    const selected=range ? original.slice(range.start,range.end) : window.getSelection()?.toString() ?? '';
    const pageNumber=session.selection.page;
    const replace=range && Object.keys(target).length ? async (translation:string) => {
      await session.apply(pdfOperation({operation:'replaceText',target,pageNumber,
        replacements:[{...range,text:translation}]}));
    } : undefined;
    const {id:source,revision}=session.document;
    openSelectionReview(app,{
      text:selected,...optionalField('session', session.scope.session),lifetime:session.lifetime,...(replace !== undefined && { replace }),
      canWrite:()=>session.document?.id===source && session.document.mode==='edit' && session.document.revision===revision,
    });
  }

  return { editBlocks: editPdfTextBlocks, confirmDelete: confirmPdfBlockDelete, placeImage: placePdfImage,
    pasteImage: pastePdfImage, measure: measurePdfReplacement, prepareOcr: preparePdfOcrCommand, translate: translatePdfSelection };
}
