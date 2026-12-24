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
import { wordCanvasContext } from './word-dom.js';
import { findBackground, pictureCorrection, sharpenPicture } from '@mokrew/document/drawing/picture-effects';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { Caption } from '@mokrew/workbench/ui/values';

export const corrections={
  remove:['移除背景','Remove background'],removeMany:['批量移除背景','Remove backgrounds'],
  straighten:['矫正','Straighten'],sharpen:['锐化','Sharpen'],
} satisfies Record<string,Caption>;
export type Correction=keyof typeof corrections;
const zoom=(image:HTMLImageElement,scale=1)=>{
  const canvas=element('canvas');
  canvas.width=Math.max(1,Math.round(image.naturalWidth*scale));canvas.height=Math.max(1,Math.round(image.naturalHeight*scale));
  const context=wordCanvasContext(canvas);
  context.drawImage(image,0,0,canvas.width,canvas.height);
  return context;
};
function replacement(id:string,base64:string){
  return {kind:'word.replaceImage',drawingId:id,fileName:'image-'+id+'.png',mimeType:'image/png',base64};
}

export function retouchPicture(tools:OfficeTools,action:Correction,image:HTMLImageElement,drawingId:string,amount:number,auto:boolean){
  const g=zoom(image),{width,height}=g.canvas;
  let message='';
  if(action==='straighten'){
    const sample=zoom(image,Math.min(1,640/Math.max(width,height)));
    const degrees=auto?pictureCorrection(sample.getImageData(0,0,sample.canvas.width,sample.canvas.height)):amount;
    if(!degrees)throw new Error(tools.label(['未检测到倾斜，可手动指定角度。','No skew found. Set the angle manually.']));
    const angle=degrees*Math.PI/180,c=Math.abs(Math.cos(angle)),s=Math.abs(Math.sin(angle));
    const scale=Math.min(width/(c*width+s*height),height/(s*width+c*height));
    g.clearRect(0,0,width,height);g.translate(width/2,height/2);g.rotate(angle);g.scale(scale,scale);
    g.imageSmoothingQuality='high';g.drawImage(image,-width/2,-height/2);
    message=degrees+'° · '+tools.label(['透明补边','Transparent margins']);
  }else{
    const pixels=g.getImageData(0,0,width,height);
    if(action==='sharpen'){
      sharpenPicture(pixels,amount);
      message=tools.label(['锐化强度 ','Sharpening '])+amount+'%';
    }else{
      const {mask,remaining,removed}=findBackground(pixels,amount);
      if(!remaining||!removed)throw new Error(tools.label(['无法分离背景，请调节容差或取消勾选。','Cannot separate background. Adjust tolerance or uncheck this picture.']));
      for(let i=0;i<mask.length;++i)if(mask[i]===1)pixels.data[i*4+3]=0;
      message=tools.label(['移除背景像素 ','Background pixels removed '])+removed;
    }
    g.putImageData(pixels,0,0);
  }
  const url=g.canvas.toDataURL(),base64=url.split(',')[1];
  if(!base64)throw new Error(tools.label(['图片处理失败','Unable to process picture']));
  return {commands:[replacement(drawingId,base64)],image:url,size:width+' × '+height+' px · '+message};
}

export function comparePictures(tools:OfficeTools,parent:HTMLDialogElement,original:string,preview:string){
  const compare=element('dialog','word-settings word-picture-compare');
  const label=tools.label(['原图与预览','Original and preview']);
  compare.setAttribute('aria-label',label);
  const grid=element('div','word-compare-panes');
  const panes=[original,preview].map((url,i)=>{
    const panel=element('div'),viewport=element('div','word-compare-view');
    const image=element('img');image.src=url;image.alt=tools.label(i?['预览','Preview']:['原图','Original']);
    viewport.append(image);panel.append(element('h2','',image.alt),viewport);grid.append(panel);return viewport;
  });
  const actual=element('input');actual.type='checkbox';
  const scale=element('label');scale.append(actual,' 100%');
  actual.onchange=()=>grid.toggleAttribute('data-original-size',actual.checked);
  for(const pane of panes)pane.onscroll=()=>{
    if(actual.checked)for(const other of panes)if(other!==pane){
      other.scrollLeft=pane.scrollLeft;other.scrollTop=pane.scrollTop;
    }
  };
  const footer=element('div','word-settings-footer');
  const close=()=>compare.close();
  footer.append(scale,button(tools.label(['返回','Back']),close));
  compare.append(grid,footer);document.body.append(compare);
  parent.addEventListener('close',close,{once:true});
  compare.onclose=()=>{parent.removeEventListener('close',close);compare.remove()};
  compare.showModal();
}

// Convert the pointer through the picture transform and its native source crop.
// Sampling the displayed surface would include shadows, selection UI and paper.
export function pickTransparentColor(tools:OfficeTools,picture:Fields,image:HTMLImageElement|null,life:AbortSignal,valid:()=>boolean){
  const frame=image?.closest<HTMLElement>('[data-word-picture]');
  const surface=image?.parentElement;
  if(!image||!frame||!surface||life.aborted||!valid()||!image.complete||!image.naturalWidth)return;
  const id=stringValue(picture.drawingId),crop=object(picture.crop);
  const g=zoom(image),w=g.canvas.width,h=g.canvas.height,pixels=g.getImageData(0,0,w,h);
  const controller=new AbortController(),{signal}=controller,stop=()=>controller.abort();
  const tip=element('div','word-color-sample',tools.label(['在图片中选择透明色，Esc 取消','Choose a transparent color in this picture. Esc cancels.']));
  tip.setAttribute('role','status');document.body.append(tip);
  frame.dataset.wordPickTransparent='';
  const watch=new MutationObserver(()=>{if(!valid()||!frame.hasAttribute('data-selected'))stop()});
  watch.observe(frame,{attributes:true,attributeFilter:['data-selected']});
  life.addEventListener('abort',stop,{once:true});
  signal.addEventListener('abort',()=>{
    watch.disconnect();life.removeEventListener('abort',stop);
    delete frame.dataset.wordPickTransparent;tip.remove();
  });
  window.addEventListener('blur',stop,{signal});
  window.addEventListener('pointercancel',stop,{signal});
  window.addEventListener('keydown',event=>{
    if(event.key==='Escape'){event.preventDefault();event.stopImmediatePropagation()}
    stop();
  },{signal,capture:true});
  const sample=(event:PointerEvent,commit:boolean)=>{
    if(!valid()||!frame.isConnected){stop();return}
    if(event.button>0||!(event.target instanceof Element)||!frame.contains(event.target)){
      if(commit)stop();
      return;
    }
    const box=frame.getBoundingClientRect();
    const point=new DOMPoint(event.clientX-box.left-box.width/2,event.clientY-box.top-box.height/2);
    const local=point.matrixTransform(new DOMMatrix(getComputedStyle(surface).transform).inverse());
    const pixel=(v:number,total:number,start:number,end:number)=>Math.floor((start+v*(100-start-end))*total/100);
    const x=pixel(local.x/box.width+.5,w,numeric(crop.left),numeric(crop.right));
    const y=pixel(local.y/box.height+.5,h,numeric(crop.top),numeric(crop.bottom));
    if(x<0||x>=w||y<0||y>=h){if(commit)stop();return}
    event.preventDefault();event.stopImmediatePropagation();
    const offset=4*(y*w+x),data=pixels.data,[r,green,b,alpha]=data.slice(offset,offset+4);
    if (r===undefined || green===undefined || b===undefined || alpha===undefined) return;
      const color='#'+[r,green,b].map(c=>c.toString(16).padStart(2,'0')).join('').toUpperCase();
    tip.textContent=color;tip.style.setProperty('--word-picked',color);
    tip.style.left=Math.min(innerWidth-tip.offsetWidth-6,event.clientX+16)+'px';
    tip.style.top=Math.min(innerHeight-tip.offsetHeight-6,event.clientY+18)+'px';
    if(!commit)return;
    stop();if(!alpha)return;
    for(let i=0;i<data.length;i+=4)if(data[i]===r&&data[i+1]===green&&data[i+2]===b)data[i+3]=0;
    g.putImageData(pixels,0,0);
    const bytes=g.canvas.toDataURL().split(',')[1];
    if(bytes&&valid())tools.app.act(()=>tools.dispatch(replacement(id,bytes)));
  };
  window.addEventListener('pointermove',event=>sample(event,false),{signal,capture:true});
  window.addEventListener('pointerdown',event=>sample(event,true),{signal,capture:true});
}
