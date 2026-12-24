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
import { type PdfPlacement } from './pdf-edit.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

type Label=(caption:Caption)=>string;
type Fields=Record<string,unknown>;

export function pdfImageDimensions(placement:Fields,unit:number,label:Label,
  apply:(next:PdfPlacement)=>void) {
  const root=element('div','pdf-image-dimensions');
  const precise=(value:number)=>String(Number(value.toFixed(5)));
  function measurement(caption:Caption,short:Caption,name:'width'|'height') {
    const entry=input(label(caption),precise(Number(placement[name])*unit),'number');
    entry.step='any';
    entry.min=precise(.01*unit);
    const wrapper=element('label','',label(short));
    wrapper.append(entry,' pt');
    root.append(wrapper);
    return entry;
  }
  const width=measurement(['图片宽度（pt）','Image width (pt)'],['宽','W'],'width');
  const height=measurement(['图片高度（pt）','Image height (pt)'],['高','H'],'height');
  const lock=button(label(['锁定比例','Lock ratio']),()=>{
    const enabled=lock.getAttribute('aria-pressed')!=='true';
    if(enabled && width.valueAsNumber>0 && height.valueAsNumber>0) ratio=width.valueAsNumber/height.valueAsNumber;
    lock.setAttribute('aria-pressed',String(enabled));
  });
  let ratio=Number(placement.width)/Number(placement.height);
  lock.setAttribute('aria-pressed','true');
  const save=button(label(['应用尺寸','Apply size']),()=>{
    if(!width.value || !width.reportValidity() || !height.value || !height.reportValidity())return;
    const { x, y } = placement;
    if (typeof x !== 'number' || typeof y !== 'number') throw new TypeError('Missing PDF image position');
    apply({...placement,x,y,width:width.valueAsNumber/unit,height:height.valueAsNumber/unit});
  });
  const valid=()=>{save.disabled=!width.validity.valid || !height.validity.valid ||
    !width.value || !height.value || (width.value===width.defaultValue && height.value===height.defaultValue)};
  for(const entry of [width,height]){
    entry.defaultValue=entry.value;
    entry.required=true;
    entry.addEventListener('input',()=>{
      if(lock.getAttribute('aria-pressed')==='true' && entry.valueAsNumber>0){
        if(entry===width)height.value=precise(entry.valueAsNumber/ratio);
        else width.value=precise(entry.valueAsNumber*ratio);
      }
      valid();
    });
    entry.addEventListener('keydown',event=>{
      if(!event.isComposing && event.key==='Enter'){event.preventDefault();save.click()}
    });
  }
  valid();
  root.append(lock,save);
  return root;
}

// Place the toolbar in the upright page, including when the image or view is rotated.
export function mountPdfImageTools(stage:HTMLElement,frame:HTMLElement,signal:AbortSignal,label:Label,
  actions:{crop?:()=>void;replace?:(anchor:HTMLElement)=>void;exit:()=>void}):void {
  const root=element('div','pdf-image-quick');
  root.setAttribute('role','toolbar');
  root.setAttribute('aria-label',label(['图片快捷工具','Image shortcuts']));
  if(actions.crop) root.append(button(label(['裁剪','Crop']),actions.crop));
  if(actions.replace)root.append(button(label(['替换','Replace']),e=>{if(e.currentTarget instanceof HTMLElement)actions.replace?.(e.currentTarget)}));
  root.append(button(label(['退出','Exit']),actions.exit));
  for(const event of ['pointerdown','pointerup','click','dblclick'])root.addEventListener(event,e=>e.stopPropagation());
  stage.append(root);
  function locate() {
    const page=stage.getBoundingClientRect();
    const grips=Array.from(frame.querySelectorAll('.pdf-image-transform-handle,.pdf-image-rotate-handle'),el=>el.getBoundingClientRect());
    if(!grips.length)return;
    const left=Math.min(...grips.map(b=>b.left))-page.left;
    const right=Math.max(...grips.map(b=>b.right))-page.left;
    const top=Math.min(...grips.map(b=>b.top))-page.top;
    const bottom=Math.max(...grips.map(b=>b.bottom))-page.top;
    const width=root.offsetWidth,height=root.offsetHeight,gap=11;
    const bound=(n:number,max:number)=>Math.max(3,Math.min(n,max-3));
    const x=bound(left,page.width-width),y=bound(top,page.height-height);
    const positions=[[right+gap,y],[left-gap-width,y],[x,bottom+gap],[x,top-gap-height],
      [page.width-width-4,4],[4,4],[4,page.height-height-4],[page.width-width-4,page.height-height-4]];
    const position=positions.find(([a=0,b=0])=>a>=0 && b>=0 && a+width<=page.width && b+height<=page.height &&
      grips.every(g=>g.left-page.x>a+width+6 || g.right-page.x<a-6 || g.top-page.y>b+height+6 || g.bottom-page.y<b-6));
    root.style.visibility=position?'visible':'hidden';
    if(position) { root.style.left=position[0]+'px';root.style.top=position[1]+'px' }
  }
  const observer=new ResizeObserver(locate);
  observer.observe(stage);
  observer.observe(root);
  const motion=new MutationObserver(locate);
  motion.observe(frame,{subtree:true,attributes:true,attributeFilter:['style']});
  signal.addEventListener('abort',()=>{observer.disconnect();motion.disconnect();root.remove()},{once:true});
  locate();
}
