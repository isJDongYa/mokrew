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
import { button, element } from '@mokrew/workbench/ui/elements';

export type SplitSourceRow={ref:string;text:string};
type Label=(zh:string,en:string)=>string;

// Count separators outside quoted fields only. Prefer a stable number of
// columns across nonblank rows, with punctuation ahead of embedded spaces.
export function detectSeparator(source:SplitSourceRow[]) {
  const rows=source.filter(row=>row.text.trim()).map(({text})=>{
    const counts=new Map<string,number>();
    let quoted=false;
    for(const character of text) {
      if(character==='"')quoted=!quoted;
      else if(!quoted)counts.set(character,(counts.get(character)??0)+1);
    }
    return counts;
  });
  let best='',score=0;
  for(const sep of ['\t',',',';','|','，','；','、',':','：','/','_','-',' ']){
    const frequencies=new Map<number,number>();
    let hits=0,most=0;
    for(const row of rows){
      const count=row.get(sep)??0;
      if(!count)continue;
      hits++;
      const n=(frequencies.get(count)??0)+1;
      frequencies.set(count,n);
      most=Math.max(most,n);
    }
    const grade=most*2+hits;
    if(grade>score){best=sep;score=grade}
  }
  return best;
}

// Widths follow the engine's Unicode code point offsets. A fixed cell pitch
// keeps non-Latin characters and supplementary characters aligned to the ruler.
export function fixedWidthPreview(target:HTMLElement,rows:SplitSourceRow[],cuts:number[],
    onChange:(next:number[])=>void,t:Label){
  const grid=element('div','sheet-split-grid');
  const ruler=element('div','sheet-split-ruler');
  const pitch=15;
  const length=Math.max(1,Math.floor((target.clientWidth-1)/pitch)-1,...cuts,...rows.map(row=>Array.from(row.text).length));
  grid.style.width=(length+1)*pitch+'px';
  grid.style.minWidth='100%';
  grid.style.setProperty('--split-pitch',pitch+'px');
  grid.append(ruler);
  // Paint only the visible portion of wide columns. A source cell can have
  // 32,767 characters, so allocating one element per character per row is costly.
  const entries=rows.map(row=>{
    const line=element('div','sheet-split-line');
    line.title=row.ref;
    grid.append(line);
    return {line,chars:Array.from(row.text)};
  });
  const marks=element('div','sheet-split-marks');
  grid.append(marks);
  target.replaceChildren(grid);
  function paint(){
    const start=Math.max(0,Math.floor(target.scrollLeft/pitch)-1);
    const count=Math.ceil((target.clientWidth||495)/pitch)+3;
    const end=Math.min(length,start+count);
    const pixels=start*pitch+'px';
    ruler.style.paddingInlineStart=pixels;
    ruler.replaceChildren();
    for(let i=start;i<end;i++){
      const tick=element('span','',i>0&&i%5===0?String(i):'');
      tick.dataset.tick=String(i);
      ruler.append(tick);
    }
    for(const {line,chars} of entries){
      line.style.paddingInlineStart=pixels;
      line.replaceChildren(...chars.slice(start,end).map(c=>element('span','',c)));
    }
    marks.replaceChildren();
    for(const at of cuts){
      if(at<start||at>end)continue;
      const mark=button(t('分列线 ','Break ')+at,()=>{});
      mark.textContent='';
      mark.dataset.splitBreak=String(at);
      mark.style.left=at*pitch+'px';
      mark.title=t('拖动调整，双击删除','Drag to move, double-click to delete');
      mark.onkeydown=event=>{
        const del=event.key==='Backspace'||event.key==='Delete';
        if(!del&&event.key!=='ArrowRight'&&event.key!=='ArrowLeft')return;
        event.preventDefault();
        const next=at+(event.key==='ArrowRight'?1:-1);
        if(del||next>0&&next<=length&&!cuts.includes(next))move(at,del?0:next);
      };
      marks.append(mark);
    }
  }
  const move=(from:number,to:number)=>{
    const next=cuts.filter(n=>n!==from);
    if(to&&!next.includes(to))next.push(to);
    onChange(next.sort((a,b)=>a-b));
  };
  const offset=(e:PointerEvent)=>Math.max(1,Math.min(length,Math.round((e.clientX-grid.getBoundingClientRect().left)/pitch)));
  let drag:{from:number;mark:HTMLElement}|undefined;
  grid.onpointerdown=e=>{
    if(e.button!==0)return;
    if(!(e.target instanceof Element))return;
      const mark=e.target.closest<HTMLElement>('[data-split-break]');
    if(mark) {
      drag={from:Number(mark.dataset.splitBreak),mark};
      mark.setPointerCapture(e.pointerId);
    }else move(0,offset(e));
  };
  grid.onpointermove=e=>{
    if(drag)drag.mark.style.left=offset(e)*pitch+'px';
  };
  grid.onpointerup=e=>{
    if(!drag)return;
    const {from}=drag;
    drag=undefined;
    const to=offset(e);
    if(to!==from)move(from,to);
  };
  grid.onpointercancel=()=>{drag=undefined;paint()};
  grid.ondblclick=e=>{
    if(!(e.target instanceof Element))return;
      const mark=e.target.closest<HTMLElement>('[data-split-break]');
    if(mark)move(Number(mark.dataset.splitBreak),0);
  };
  target.onscroll=paint;
  paint();
}
