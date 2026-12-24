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
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function showPdfSignatureAppearance(app:Workbench,kind:'draw'|'type',signal:AbortSignal,
  place:(file:{mime:string;base64:string})=>Promise<void>):void {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const dialog=element('dialog','pdf-scan-preview pdf-signature-appearance');
  const label=local('签名外观','Signature appearance');
  dialog.setAttribute('aria-label',label);
  const width=600,height=168;
  const canvas=element('canvas');
  canvas.width=width;
  canvas.height=height;
  canvas.setAttribute('aria-label',local('手写签名画板','Handwritten signature canvas'));
  const context=canvas.getContext('2d');
  if (!context || signal.aborted) return;
  const entry=input(local('签名文字','Signature text'));
  entry.maxLength=120;
  const status=element('p','muted',local('确认后在 PDF 页上定位并调整外观。','Choose a placement and adjust the appearance on the PDF page.'));
  let pointer:number|undefined;
  let ready=false;
  const use=button(local('在页上预览','Preview on the page'),()=>app.act(async()=>{
    if (!ready) return;
    const base64=canvas.toDataURL('image/png').split(',')[1];
    if(!base64)throw new Error('无法导出签名图像。');
    dialog.close();
    await place({mime:'image/png',base64});
  }),'signature','primary-button');
  const accept=(available:boolean)=>{ready=available;use.disabled=!ready};
  const clear=button(local('清除','Clear'),()=>{context.clearRect(0,0,width,height);accept(false)},'eraser');
  const cancel=button(local('取消','Cancel'),()=>dialog.close(),'x');
  const header=element('header');
  header.append(element('strong','',label),cancel);
  const footer=element('footer');
  footer.append(...(kind==='draw'?[clear]:[]),use);
  function point(event:PointerEvent) {
    const bounds=canvas.getBoundingClientRect();
    return {x:(event.clientX-bounds.left)/bounds.width*width,y:(event.clientY-bounds.top)/bounds.height*height};
  }
  if (kind==='draw') {
    context.lineCap='round';context.lineJoin='round';context.lineWidth=4;context.strokeStyle='#222f46';
    canvas.addEventListener('pointerdown',event=>{
      if (event.button!==0 || pointer!==undefined) return;
      event.preventDefault();
      pointer=event.pointerId;canvas.setPointerCapture(pointer);
      const {x,y}=point(event);context.beginPath();context.moveTo(x,y);
    });
    canvas.addEventListener('pointermove',event=>{
      if (pointer!==event.pointerId) return;
      const {x,y}=point(event);context.lineTo(x,y);context.stroke();accept(true);
    });
    for (const type of ['pointerup','pointercancel','lostpointercapture']) canvas.addEventListener(type,()=>{pointer=undefined});
  } else {
    entry.addEventListener('input',()=>{
      context.clearRect(0,0,width,height);
      const value=entry.value.trim();
      context.font='italic 74px Georgia, serif';context.fillStyle='#222f46';context.textBaseline='middle';
      context.direction='ltr';context.fillText(value,22,height/2,width-44);accept(Boolean(value));
    });
    canvas.setAttribute('aria-hidden','true');
  }
  accept(false);
  const close=()=>dialog.close();
  dialog.addEventListener('close',()=>{signal.removeEventListener('abort',close);dialog.remove()},{once:true});
  signal.addEventListener('abort',close,{once:true});
  dialog.append(header,status,...(kind==='type'?[entry]:[]),canvas,footer);
  document.body.append(dialog);
  dialog.showModal();
  if (kind==='type') entry.focus();
}
