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
import { button, element, field } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type PdfImageFit='preserve'|'contain'|'cover';

export function showPdfImageReplacement(app:Workbench,anchor:HTMLElement,file:OfficeFile,filename:string,page:number,
  signal:AbortSignal,preview:(fit:PdfImageFit,signal:AbortSignal)=>Promise<string>,apply:(fit:PdfImageFit)=>Promise<void>):void {
  if (signal.aborted) return;
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('替换选中的图片实例','Replace the selected image instance');
  const dialog=element('dialog','pdf-scan-preview pdf-image-replacement');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  const close=button(local('取消','Cancel'),()=>dialog.close(),'x');
  header.append(element('strong','',title),close);
  const controls=element('div','pdf-image-replacement-controls');
  const location=element('p','muted',filename+' · '+local('第 '+page+' 页','Page '+page)+' · '+file.name);
  const mode=element('select');
  const fitLabel=local('替换适配','Replacement fit');
  mode.setAttribute('aria-label',fitLabel);
  mode.append(new Option(local('保留原位置、尺寸和裁剪','Keep placement, dimensions and crop'),'preserve'),
    new Option(local('完整适应可见范围','Fit the full image'),'contain'),new Option(local('填满可见范围','Fill the visible bounds'),'cover'));
  const status=element('div','muted');
  status.setAttribute('role','status');
  controls.append(location,field(fitLabel,mode),status);
  const paper=element('img','pdf-image-replacement-preview');
  paper.alt=local('替换后页面预览','Page preview after replacement');
  paper.hidden=true;
  let rendering:AbortController|undefined;
  let ready:PdfImageFit|undefined;
  let applying=false;
  const confirm=button(local('应用图片替换','Apply image replacement'),()=>app.act(async()=>{
    if (!ready || ready!==mode.value || applying) return;
    close.disabled=mode.disabled=confirm.disabled=applying=true;
    try { await apply(ready);dialog.close() }
    catch (error) {
      status.textContent=error instanceof Error ? error.message : String(error);
      close.disabled=mode.disabled=confirm.disabled=applying=false;
    }
  }),undefined,'primary-button');
  const footer=element('footer','pdf-clean-copy-footer');
  footer.append(confirm);
  dialog.append(header,controls,paper,footer);
  function remove():void {
    rendering?.abort();
    signal.removeEventListener('abort',remove);
    dialog.remove();
    if (!signal.aborted && anchor.isConnected) anchor.focus({preventScroll:true});
  }
  function refresh():void {
    rendering?.abort();
    const controller=rendering=new AbortController();
    const cancel=AbortSignal.any([controller.signal,signal]);
    const fit=mode.value;
    if(fit!=='preserve' && fit!=='contain' && fit!=='cover')return;
    ready=undefined;
    confirm.disabled=paper.hidden=true;
    status.textContent=local('正在生成页面预览…','Rendering the page preview…');
    dialog.setAttribute('aria-busy','true');
    app.act(async()=>{
      try {
        const base64=await preview(fit,cancel);
        cancel.throwIfAborted();
        paper.src='data:image/png;base64,'+base64;
        await paper.decode();
        cancel.throwIfAborted();
        ready=fit;
        confirm.disabled=paper.hidden=false;
        status.textContent=local('预览仅作用于此页中选中的图片实例。','The preview applies to the selected image instance on this page.');
      } catch (error) {
        if (!cancel.aborted) status.textContent=error instanceof Error ? error.message : String(error);
      } finally { if (!cancel.aborted) dialog.removeAttribute('aria-busy') }
    });
  }
  signal.addEventListener('abort',remove,{once:true});
  dialog.addEventListener('close',remove,{once:true});
  dialog.addEventListener('cancel',event=>{if(applying)event.preventDefault()});
  mode.addEventListener('change',refresh);
  document.body.append(dialog);
  dialog.showModal();
  mode.focus();
  refresh();
}
