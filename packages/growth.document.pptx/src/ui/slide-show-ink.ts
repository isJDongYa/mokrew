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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { SlideInkBrush, SlideStroke } from './slide-ink.js';
import type { Caption } from '@mokrew/workbench/ui/values';

export type ShowTool = { label: string; disabled?: boolean; run?: () => void; children?: () => ShowTool[]; split?: boolean; selected?: boolean; color?: string };
type Mode = 'pen'|'watercolor'|'highlighter'|'eraser'|'line'|'rectangle'|'ellipse'|'focus'|'spot'|'magnifier';
type Cursor = 'automatic'|'visible'|'hidden';
type Edit = {index: number; before: SlideStroke[]; after: SlideStroke[]};
type Journal = {strokes: SlideStroke[]; undo: Edit[]; redo: Edit[]};

export function showPens(stage: HTMLElement, local:(caption: Caption)=>string, slide:()=>string, initial: string, refresh:()=>void, initialLaser?:string) {
  const pages = new Map<string, Journal>();
  const page = (id=slide()) => {
    const current=pages.get(id);
    if (current) return current;
    const data:Journal={strokes:[],undo:[],redo:[]};
    pages.set(id,data);
    return data;
  };
  let mode:Mode|undefined;
  let cursor:Cursor='visible';
  let hideTimer:number|undefined;
  let color=/^#[0-9a-f]{6}$/iu.test(initial) ? initial.toUpperCase() : '#D42D42';
  let customColor=false;
  let laser=initialLaser && /^#[0-9a-f]{6}$/iu.test(initialLaser) ? initialLaser.toUpperCase() : '#F23645';
  let radius=100, dim=.65;
  let zoom=2, diameter=240;
  const moving=()=> {
    window.clearTimeout(hideTimer);
    stage.classList.toggle('office-show-no-cursor',cursor==='hidden');
    if (cursor==='automatic') hideTimer=window.setTimeout(()=>stage.classList.add('office-show-no-cursor'),2200);
  };
  stage.addEventListener('pointermove',moving);
  const use=(next?:Mode)=>{ mode=next; moving(); refresh() };
  function apply(edit:Edit) {
    const data=page();
    data.strokes.splice(edit.index,edit.before.length,...edit.after);
    data.undo.push(edit);
    data.redo.length=0;
    refresh();
  }
  function change(redo:boolean) {
    const data=page();
    const edit=(redo?data.redo:data.undo).pop();
    if (!edit) return;
    const {index,before,after}=edit;
    data.strokes.splice(index,redo?before.length:after.length,...(redo?after:before));
    (redo?data.undo:data.redo).push(edit);
    refresh();
  }
  function erase(layer: SVGSVGElement, event:PointerEvent) {
    const data=page();
    if (layer.style.visibility==='hidden') return;
    for (let i=data.strokes.length-1;i>=0;i--) {
      const mark=layer.children[i];
      if (!(mark instanceof SVGGeometryElement)) continue;
      const inverse=mark.getScreenCTM()?.inverse();
      if (!inverse) continue;
      for (const [dx,dy] of [[0,0],[3,0],[-3,0],[0,3],[0,-3]] as const) {
        const point=new DOMPoint(event.clientX+dx,event.clientY+dy).matrixTransform(inverse);
        if (mark.isPointInStroke(point) || mark.hasAttribute('data-slide-pressure-ink') && mark.isPointInFill(point)) {
          apply({index:i,before:[itemAt(data.strokes, i)],after:[]});
          return;
        }
      }
    }
  }
  const tone=()=>mode==='highlighter'&&!customColor ? '#FFDD14' : color;
  function brush():SlideInkBrush {
    if (mode==='watercolor') return {color,width:6,highlighter:true,transparency:40};
    if (mode==='highlighter') return {color:tone(),width:14,highlighter:true};
    const outline=mode==='line'||mode==='rectangle'||mode==='ellipse'?mode:undefined;
    return {color,width:2.5,...optionalField('outline', outline)};
  }
  const choice=(label:Caption,key?:Mode):ShowTool=>({label:local(label),run:()=>use(key),selected:mode===key});
  function palette(selected:string,update:(v:string)=>void) {
    const colors:[Caption,string][]=[
      [['红色','Red'],'#F23645'],[['橙色','Orange'],'#F57922'],[['黄色','Yellow'],'#FFDD14'],
      [['绿色','Green'],'#1CA56B'],[['蓝色','Blue'],'#1264DC'],[['紫色','Purple'],'#773FBA'],
      [['白色','White'],'#FFFFFF'],[['黑色','Black'],'#000000'],
    ];
    return colors.map(([label,color])=>({label:local(label),color,selected:color===selected,run:()=>{ update(color);refresh() }}));
  }
  function menu():ShowTool[] {
    const cursors:[Caption,Cursor][]=[[['自动隐藏','Auto-hide'],'automatic'],[['始终可见','Always visible'],'visible'],[['始终隐藏','Always hidden'],'hidden']];
    return [
      choice(['箭头','Arrow']),choice(['圆珠笔','Ballpoint pen'],'pen'),choice(['水彩笔','Watercolor'],'watercolor'),
      choice(['荧光笔','Highlighter'],'highlighter'),
      {label:local(['绘制形状','Draw shape']),children:()=>[
        choice(['直线','Line'],'line'),choice(['矩形','Rectangle'],'rectangle'),choice(['椭圆','Ellipse'],'ellipse')]},
      {label:local(['墨迹颜色','Ink color']),color:tone(),children:()=>palette(tone(),value=>{color=value;customColor=true})},
      {...choice(['橡皮擦','Eraser'],'eraser'),split:true},
      {label:local(['擦除全部墨迹','Erase all ink on this slide']),disabled:!page().strokes.length,
        run:()=>apply({index:0,before:[...page().strokes],after:[]})},
      {label:local(['箭头选项','Arrow options']),split:true,children:()=>cursors.map(([label,value])=>({
        label:local(label),selected:value===cursor,run:()=>{cursor=value;moving()},
      }))},
    ];
  }
  function focusMenu():ShowTool[] {
    return [
      choice(['激光笔','Laser pointer'],'focus'),
      {label:local(['激光笔颜色','Laser color']),color:laser,children:()=>palette(laser,value=>{laser=value;mode='focus'})},
      {...choice(['聚光灯','Spotlight'],'spot'),split:true},
      {label:local(['遮罩','Mask']),children:()=>[.35,.65,.85].map(value=>({label:Math.round(value*100)+'%',selected:dim===value,
        run:()=>{dim=value;use('spot')}}))},
      {label:local(['聚光灯尺寸','Spotlight size']),children:()=>[60,100,160].map(value=>({label:String(value*2)+' px',selected:radius===value,
        run:()=>{radius=value;use('spot')}}))},
      {...choice(['放大镜','Magnifier'],'magnifier'),split:true},
      {label:local(['放大倍数','Magnification']),children:()=>[1.5,2,3,4].map(value=>({label:value+'×',selected:zoom===value,
        run:()=>{zoom=value;use('magnifier')}}))},
      {label:local(['放大镜尺寸','Magnifier size']),children:()=>[160,240,320].map(value=>({label:value+' px',selected:diameter===value,
        run:()=>{diameter=value;use('magnifier')}}))},
    ];
  }
  function focusMarker(marker:HTMLElement) {
    marker.hidden=true;
    marker.classList.toggle('office-show-spot',mode==='spot');
    marker.classList.toggle('office-show-lens',mode==='magnifier');
    marker.style.setProperty('--lens-size',diameter+'px');
    marker.replaceChildren();
    marker.style.setProperty('--laser',laser);
    marker.style.setProperty('--spot-diameter',radius*2+'px');
    marker.style.setProperty('--spot-dim',String(dim));
  }
  // Mirror only the slide itself, never the presenter window or its notes.
  // Image and path geometry stays in slide units until the final local zoom.
  function moveFocus(marker: HTMLElement,surface: HTMLElement,x:number,y:number) {
    if (mode!=='magnifier') return;
    const existing = marker.firstElementChild;
    const copy = existing instanceof HTMLElement ? existing : surface.ownerDocument.importNode(surface, true);
    if (copy !== existing) {
      copy.inert=true;
      copy.classList.add('office-show-lens-copy');
      copy.querySelector('.office-slide-focus-marker')?.remove();
      // An inert audio or video can still play. Snapshot its pixels instead.
      copy.querySelectorAll('audio').forEach(audio=>audio.remove());
      const originals=surface.querySelectorAll<HTMLVideoElement|HTMLCanvasElement>('video,canvas');
      copy.querySelectorAll<HTMLVideoElement | HTMLCanvasElement>('video,canvas').forEach((item,i)=>{
        const canvas=marker.ownerDocument.createElement('canvas');
        canvas.className=item.className;
        canvas.style.cssText=item.style.cssText;
        const source=itemAt(originals, i);
        canvas.width='videoWidth' in source?source.videoWidth:source.width;
        canvas.height='videoHeight' in source?source.videoHeight:source.height;
        if(canvas.width && canvas.height) canvas.getContext('2d')?.drawImage(source,0,0);
        item.replaceWith(canvas);
      });
      // All local SVG fragment references still resolve to the source IDs.
      copy.querySelectorAll('[id]').forEach(node=>node.removeAttribute('id'));
      copy.removeAttribute('id');
      marker.append(copy);
    }
    copy.style.transform='scale('+zoom+') translate('+(-100*x)+'%, '+(-100*y)+'%)';
  }
  const tool=()=>mode==='focus'||mode==='spot'||mode==='magnifier' ? 'focus' : mode==='eraser' ? 'eraser' : mode ? 'pen' : undefined;
  return {menu,focusMenu,focusMarker,moveFocus,change,tool,brush,erase,
    toggle:(next:Mode)=>use(mode===next ? undefined : next),
    escape:()=>{if(!mode)return false;use();return true},
    page,hasMarks:()=>[...pages.values()].some(item=>item.strokes.length>0),
    add:(stroke:SlideStroke)=>apply({index:page().strokes.length,before:[],after:[stroke]}),
    dispose(){stage.removeEventListener('pointermove',moving);window.clearTimeout(hideTimer)},
  };
}

type LaserPoint = { last: boolean; timeMs?: number; x?: number; y?: number };
export function playSlideLaserRecording(surface:HTMLElement,points:readonly LaserPoint[],width:number,height:number,
  color:string,signal:AbortSignal) {
  if (!points.length || signal.aborted || width<=0 || height<=0) return;
  const dot=surface.ownerDocument.createElement('div');
  dot.className='office-slide-focus-marker office-slide-recorded-laser';
  dot.setAttribute('aria-hidden','true');
  dot.style.setProperty('--laser',/^#[0-9a-f]{6}$/iu.test(color)?color:'#F23645');
  dot.hidden=true;
  surface.append(dot);
  const start=performance.now();
  let i=0,timer:number|undefined;
  function advance(){
    if (signal.aborted) return;
    const elapsed=performance.now()-start;
    while (i<points.length){
      const point=itemAt(points, i);
      const {timeMs,x,y}=point;
      if (typeof timeMs!=='number' || !Number.isFinite(timeMs)) {dot.remove();return}
      if (timeMs>elapsed) {
        timer=window.setTimeout(advance,Math.min(2_147_483_647,Math.ceil(timeMs-elapsed)));
        return;
      }
      dot.hidden=point.last===true || typeof x!=='number' || typeof y!=='number';
      if (typeof x==='number' && typeof y==='number'){
        dot.style.left=x*100/width+'%';
        dot.style.top=y*100/height+'%';
      }
      i++;
    }
    dot.remove();
  }
  signal.addEventListener('abort',()=>{window.clearTimeout(timer);dot.remove()},{once:true});
  advance();
}
