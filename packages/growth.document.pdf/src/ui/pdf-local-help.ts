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
import {button,element} from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTab } from '@mokrew/document/ui/office-ribbon';
import { officeGroupTrigger } from '@mokrew/document/ui/office-ribbon';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type {Workbench} from '@mokrew/growth.web/ui/web';

const usage=new Map<string,Caption>([
  ['Place text on page',[
    '打开可编辑 PDF，在页面单击或拖出文本区域，再输入文字。点到框外提交。保存后文字写入页面正文。字体缺字时请先改用可用字体。',
    'In an editable PDF, click or drag on the page and type. Click outside to commit. Saving writes page text. Choose a different font if a glyph is missing.']],
  ['Erase area',[
    '在允许修改和复制的 PDF 上拖出选区，取边缘颜色或手动选色，确认后添加实色矩形。原文和图片仍可提取。保密内容请改用「保护」中的遮盖工具。',
    'Drag a region in a PDF allowing changes and copying. Sample its edges or pick a colour, then confirm to add a solid rectangle. Text and images remain recoverable. Use Protect for redaction.']],
  ['Crop on page',[
    '在允许组织页面的 PDF 上拖框，用边缘或数字调节，确认目标页码再应用。多页按各自原裁剪框等比例调整。框外内容仍会保留，关闭前可撤销。',
    'In a PDF allowing page assembly, drag a box. Adjust edges or margins, check the page numbers and apply. Margins scale to each original crop box. Hidden content remains. Undo before closing.']],
  ['Capture page region',[
    '打开允许复制的 PDF，拖选同一页上的区域。预览后复制或保存 PNG，分辨率为 144 dpi。图片包含该区域内可见的批注和表单，不修改原件。',
    'Open a PDF that permits copying. Drag within one page, preview, then copy or save the 144 dpi PNG. It includes visible comments and forms. The source stays unchanged.']],
  ['Extract region text',[
    '拖选页面区域。优先读取可提取的正文，扫描图像需要本机文字识别能力。检查预览和低置信度内容，再复制文字。不会向页面写入文字层。',
    'Drag over a page region. Extractable text takes priority. Scans need local recognition. Review uncertain text before copying. The page receives no new text layer.']],
  ['Correct scan',[
    '选择扫描页，在预览中校正方向、颜色或对比度。检查小字和线条后再导出。扫描结果是图像，无法保留原来的矢量编辑能力。',
    'Choose scanned pages and check orientation, colour and contrast in the preview. Review fine lines before export. Raster output loses vector editing.']],
  ['Mark area for redaction',[
    '在可修改 PDF 中拖出敏感区域。标记仅供复核，保存标记仍会保留原文。应用遮盖并检查输出副本，搜索原词，并检查批注、附件及元数据。',
    'Drag over sensitive content in an editable PDF. Marks alone retain the original. Apply redactions and inspect the output copy. Search for original terms and check comments, attachments and metadata.']],
  ['Preview text conversion to Word',[
    '从允许提取的 PDF 选择页码，检查转换预览后下载 DOCX。按段落可续排，保留位置时请检查栅格化提示。纯图像页需要先识别文字。',
    'Select pages from a PDF permitting extraction. Review before downloading DOCX. Paragraphs can reflow. Check rasterization notices in fixed layout. Image-only pages need text recognition.']],
  ['Export text from selected pages',[
    '选定允许提取的页面，选择文字来源和顺序，检查后下载 UTF-8 文本。TXT 不含图片或原版式。无文字层的扫描页需要先识别。',
    'Choose pages allowing extraction, the text source and order, then review and download UTF-8 text. TXT has no images or layout. Scans need a text layer.']],
  ['Fast Web View',[
    '仅适用于允许完整重写的 PDF。先保存更改，再下载独立的快速查看副本。Mokrew 会校验副本并确认首页可以独立读取。保留原签名时不可重写。',
    'Save changes before downloading a separate optimized PDF. The file must allow a full rewrite. Mokrew verifies the copy and checks that the first page can be read independently. Signed originals cannot be rewritten while preserving their signatures.']],
]);

export function markPdfHelp(app:Workbench,tabs:OfficeTab[]):OfficeTab[] {
  const suffix=officeLabel(app,[' · F1 离线帮助',' · F1 Offline help']);
  for(const tab of tabs)for(const group of tab.groups)for(const root of group.controls) {
    for(const control of [root,...root.querySelectorAll<HTMLElement>('[data-office-command-id]')]){
      const id=control.dataset.officeCommandId;
      if (!id || !usage.has(id) || !control.dataset.hint || control.dataset.pdfHelp || control.matches(':disabled'))continue;
      control.dataset.pdfHelp=id;
      control.dataset.hint+=suffix;
      control.setAttribute('aria-keyshortcuts','F1');
    }
  }
  return tabs;
}

export function openPdfHelp(event:KeyboardEvent,ribbon:HTMLElement,app:Workbench,signal:AbortSignal):void {
  if (event.defaultPrevented||event.isComposing||event.metaKey||event.ctrlKey||event.altKey||event.shiftKey||signal.aborted)return;
  if (document.querySelector('dialog[open],.form-popover'))return;
  const active=document.activeElement;
  const anchor=ribbon.querySelector<HTMLElement>('[data-pdf-help]:hover')??
    document.querySelector<HTMLElement>('.office-group-popup [data-pdf-help]:hover')??
    (active instanceof HTMLElement && active.matches('[data-pdf-help]') ? active : undefined);
  const text=usage.get(anchor?.dataset.pdfHelp??'');
  if(!anchor||!text||!anchor.isConnected||anchor.matches(':disabled'))return;
  event.preventDefault();
  event.stopImmediatePropagation();
  const restore=officeGroupTrigger(anchor)??anchor;
  app.popups.closeAll();
  const title=officeLabel(app,['PDF 离线帮助','Offline PDF help']);
  const dialog=element('dialog','pdf-scan-preview pdf-local-help');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  const close=()=>dialog.close();
  header.append(element('strong','',title),button(officeLabel(app,['关闭','Close']),close,'x'));
  const body=element('div');
  body.append(element('strong','',anchor.getAttribute('aria-label')??''),element('p','',officeLabel(app,text)));
  dialog.append(header,body);
  dialog.addEventListener('close',()=>{
    dialog.remove();
    signal.removeEventListener('abort',close);
    if(!signal.aborted && restore.isConnected)restore.focus({preventScroll:true});
  },{once:true});
  signal.addEventListener('abort',close,{once:true});
  document.body.append(dialog);
  dialog.showModal();
}
