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
import { reader } from '@mokrew/contracts/response-checks';
import { isBox } from '@mokrew/contracts/pdf-values';
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

type Point={x:number;y:number};
type Box=[number,number,number,number];
type Project=(x:number,y:number)=>Point;
type Offset={dx:number;dy:number};

const readBox=reader(isBox,'PDF text bounds');
export function pdfGroupBox(blocks:readonly Fields[]):Box {
  const boxes=blocks.map(item=>readBox(item.bounds));
  return [Math.min(...boxes.map(b=>b[0])),Math.min(...boxes.map(b=>b[1])),
    Math.max(...boxes.map(b=>b[2])),Math.max(...boxes.map(b=>b[3]))];
}

// Align the visible edges. Invert the page and view rotations before writing
// each translation to its own content block in the shared AST transaction.
function plan(blocks:readonly Fields[],mode:string,toScreen:Project,fromScreen:Project) {
  const vertical=mode==='vertical'||mode==='bottom';
  const spans=blocks.map((item,index)=>{
    const [l,b,r,t]=readBox(item.bounds);
    const a=toScreen(l,b),z=toScreen(r,t);
    const first=vertical?a.y:a.x,last=vertical?z.y:z.x;
    return {index,start:Math.min(first,last),end:Math.max(first,last)};
  });
  const low=Math.min(...spans.map(s=>s.start)),high=Math.max(...spans.map(s=>s.end));
  const origin=fromScreen(0,0);
  const shifts:Offset[]=[];
  const spacing=mode==='vertical'||mode==='horizontal';
  const gap=(high-low-spans.reduce((sum,span)=>sum+span.end-span.start,0))/(spans.length-1);
  let cursor=low;
  for(const {index,start,end} of spans.sort((a,b)=>a.start-b.start)) {
    const displacement=spacing ? cursor-start : mode==='bottom'?high-end : mode==='center'?(low+high-start-end)/2:low-start;
    const point=fromScreen(vertical?0:displacement,vertical?displacement:0);
    shifts[index]={dx:point.x-origin.x,dy:point.y-origin.y};
    cursor+=end-start+gap;
  }
  return shifts;
}

export function mountPdfGroupTools(stage:HTMLElement,frame:HTMLElement,signal:AbortSignal,blocks:readonly Fields[],local:(s:Caption)=>string,
  toScreen:Project,fromScreen:Project,apply:(shifts:Offset[])=>void) {
  const strip=element('div','pdf-text-group-tools');
  strip.setAttribute('role','toolbar');
  const scope=local(['以选区外框为准，旋转和调宽需单选','Relative to selection bounds. Select one block to rotate or resize.']);
  strip.setAttribute('aria-label',scope);
  const title=element('span','',local(['选区外框','Selection']));
  title.title=scope;
  strip.append(title);
  const choices:[string,Caption,string][]=[
    ['left',['文字块左对齐','Align blocks left'],'align-left'],
    ['center',['文字块水平居中','Center blocks horizontally'],'align-center'],
    ['bottom',['文字块底部对齐','Align block bottoms'],'arrow-down-to-line'],
    ['horizontal',['文字块水平等距','Equal horizontal gaps'],'move-horizontal'],
    ['vertical',['文字块垂直等距','Equal vertical gaps'],'move-vertical'],
  ];
  for (const [mode,caption,glyph] of choices) {
    const distribute=mode==='vertical'||mode==='horizontal';
    const control=button(local(caption),()=>{
      if(signal.aborted)return;
      const offsets=plan(blocks,mode,toScreen,fromScreen);
      if(offsets.some(d=>Math.abs(d.dx)+Math.abs(d.dy)>.001))apply(offsets);
    },glyph);
    control.disabled=distribute && blocks.length<3;
    control.title=control.disabled?local(['等距分布至少需要三个文字块','Select three or more blocks for distribution']):local(caption)+' · '+scope;
    strip.append(control);
  }
  for (const type of ['pointerdown','pointerup','click'])strip.addEventListener(type,event=>event.stopPropagation());
  stage.append(strip);
  const position=()=>{
    const page=stage.getBoundingClientRect();
    const edge=frame.querySelector('.pdf-text-block-transform-outline')?.getBoundingClientRect();
    if(!edge)return;
    const w=strip.offsetWidth,h=strip.offsetHeight;
    const clamp=(n:number,max:number)=>Math.max(4,Math.min(max-4,n));
    const x=clamp(edge.left-page.left,page.width-w);
    const y=clamp(edge.top-page.top,page.height-h);
    const options:[number,number][]=[[x,edge.top-page.top-h-23],[x,edge.bottom-page.top+15],
      [edge.right-page.left+12,y],[edge.left-page.left-w-12,y]];
    const occupied=Array.from(stage.querySelectorAll('.pdf-text span,.pdf-text-block-transform-handle'),n=>n.getBoundingClientRect());
    let score=Infinity,best=[x,edge.bottom-page.top+15];
    for(const [left,top] of options) {
      if(left<0 || top<0 || left+w>page.width || top+h>page.height)continue;
      const overlaps=occupied.filter(r=>r.left<page.left+left+w && r.right>page.left+left
        && r.top<page.top+top+h && r.bottom>page.top+top).length;
      if(overlaps<score){score=overlaps;best=[left,top]}
      if(!score)break;
    }
    strip.style.left=clamp(itemAt(best, 0),page.width-w)+'px';
    strip.style.top=clamp(itemAt(best, 1),page.height-h)+'px';
  };
  const observer=new ResizeObserver(position);
  observer.observe(stage);
  observer.observe(strip);
  signal.addEventListener('abort',()=>{observer.disconnect();strip.remove()},{once:true});
  position();
}
