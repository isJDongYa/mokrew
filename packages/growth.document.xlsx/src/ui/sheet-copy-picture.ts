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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { exportOfficeObjectImage } from '@mokrew/document/ui/office-object-image';
import {renderSheetCamera,type SheetCameraPage} from './sheet-camera.js';

export type PictureChoice={print:boolean;bitmap:boolean};
type Message=(zh:string,en:string)=>string;

export async function choosePicture(t:Message,signal?:AbortSignal):Promise<PictureChoice|undefined>{
  if (signal?.aborted) return;
  const dialog=element('dialog','worksheet-paste-special sheet-copy-picture');
  const title=t('复制图片','Copy picture');
  dialog.setAttribute('aria-label',title);
  const form=element('form');
  const group=(label:string,key:string,items:readonly [string,string][])=>{
    const set=element('fieldset');
    set.append(element('legend','',label));
    for (const [value,caption] of items){
      const container=element('label'),input=element('input');
      input.type='radio';input.name=key;input.value=value;input.checked=value===itemAt(items, 0)[0];
      container.append(input,caption);set.append(container);
    }
    return set;
  };
  const appearance=group(t('外观','Appearance'),'appearance',[
    ['screen',t('如屏幕所示','As shown on screen')],['print',t('如打印效果','As shown when printed')],
  ]);
  const format=group(t('格式','Format'),'format',[
    ['picture',t('图片','Picture')],['bitmap',t('位图','Bitmap')],
  ]);
  const print=()=>new FormData(form).get('appearance')==='print';
  appearance.addEventListener('change',()=>{
    format.disabled=print();
    const picture=format.querySelector<HTMLInputElement>('input[value=picture]');
  if (format.disabled && picture) picture.checked=true;
  });
  const actions=element('div','actions');
  const cancel=button(t('取消','Cancel'),()=>dialog.close(),undefined,'flat-button');
  const ok=button(t('确定','OK'),()=>form.requestSubmit(),undefined,'primary-button');
  actions.append(cancel,ok);
  form.append(element('strong','',title),appearance,format,actions);
  dialog.append(form);
  return new Promise(resolve=>{
    let options:PictureChoice|undefined;
    const abort=()=>dialog.close();
    signal?.addEventListener('abort',abort,{once:true});
    form.addEventListener('submit',event=>{
      event.preventDefault();
      options={print:print(),bitmap:new FormData(form).get('format')==='bitmap'};
      dialog.close();
    });
    dialog.addEventListener('close',()=>{
      signal?.removeEventListener('abort',abort);
      dialog.remove();resolve(options);
    },{once:true});
    document.body.append(dialog);dialog.showModal();
  });
}

// Use the worksheet's rendered glyph positions. Cells that require clipping,
// overlapping shapes, rotation or rich text stay in the original painted layer.
async function pictureSvg(source:HTMLElement,frame:HTMLElement,page:SheetCameraPage,png:Blob):Promise<Blob>{
  const ns='http://www.w3.org/2000/svg';
  const svg=document.createElementNS(ns,'svg');
  const bounds=source.getBoundingClientRect();
  svg.setAttribute('width',String(page.width));svg.setAttribute('height',String(page.height));
  svg.setAttribute('viewBox','0 0 '+bounds.width+' '+bounds.height);
  const image=document.createElementNS(ns,'image');
  image.setAttribute('width',String(bounds.width));image.setAttribute('height',String(bounds.height));
  svg.append(image);
  const hide:HTMLElement[]=[];
  if (!page.cameraDrawings.length && !page.monochrome && !page.rightToLeft) {
    for (const line of source.querySelectorAll<HTMLElement>('.worksheet-cell-line')) {
      if (!line.textContent?.trim() || line.querySelector('.worksheet-cell-run,ruby')) continue;
      const block=line.closest<HTMLElement>('.worksheet-cell-text');
      if(!block)continue;
      if (!new DOMMatrix(getComputedStyle(block).transform).isIdentity) continue;
      const style=getComputedStyle(line);
      if (style.direction!=='ltr'||style.visibility!=='visible'||style.writingMode!=='horizontal-tb') continue;
      const range=document.createRange();
      range.selectNodeContents(line);
      const rect=range.getBoundingClientRect(),cell=line.closest('td')?.getBoundingClientRect();
      if (!cell||rect.width<=0||rect.left<cell.left||rect.right>cell.right||rect.top<cell.top||rect.bottom>cell.bottom) continue;
      const text=document.createElementNS(ns,'text');
      text.textContent=line.textContent;
      text.setAttribute('x',String(rect.left-bounds.left));
      text.setAttribute('y',String((rect.top+rect.bottom)/2-bounds.top));
      text.setAttribute('dominant-baseline','central');
      text.setAttribute('fill',style.color);
      text.setAttribute('textLength',String(rect.width));
      text.setAttribute('lengthAdjust','spacingAndGlyphs');
      text.style.whiteSpace='pre';
      for (const field of ['font-family','font-size','font-style','font-weight','letter-spacing']) {
        text.style.setProperty(field,style.getPropertyValue(field));
      }
      text.style.textDecoration=getComputedStyle(block).textDecoration;
      svg.append(text);
      hide.push(line);
    }
  }
  if (hide.length) {
    for (const line of hide) line.style.visibility='hidden';
    png=await exportOfficeObjectImage(source,frame);
  }
  const uri=await new Promise<string>((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>resolve(String(reader.result));
    reader.onerror=()=>reject(reader.error);
    reader.readAsDataURL(png);
  });
  image.setAttribute('href',uri);
  return new Blob([new XMLSerializer().serializeToString(svg)],{type:'image/svg+xml'});
}

export async function worksheetPicture(page:SheetCameraPage,pictureUrl:(id:string)=>Promise<string>,signal:AbortSignal,bitmap:boolean) {
  const source=await renderSheetCamera(page,pictureUrl);
  const frame=element('div');
  frame.setAttribute('aria-hidden','true');
  Object.assign(frame.style,{position:'fixed',left:'-10000px',top:'0',width:page.width+'px',height:page.height+'px',pointerEvents:'none'});
  frame.append(source);document.body.append(frame);
  try {
    await document.fonts.ready;
    signal.throwIfAborted();
    const png=await exportOfficeObjectImage(source,frame);
    const types:Record<string,Blob>={'image/png':png};
    if (!bitmap && ClipboardItem.supports?.('image/svg+xml')) types['image/svg+xml']=await pictureSvg(source,frame,page,png);
    signal.throwIfAborted();
    return types;
  } finally { frame.remove() }
}
