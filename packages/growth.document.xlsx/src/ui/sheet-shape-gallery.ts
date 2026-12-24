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
import { choice, reader } from '@mokrew/contracts/response-checks';
import type { SheetTools } from './sheet-workbench.js';
import { itemAt, type Fields } from '@mokrew/contracts/field-values';
import { splitTool } from './sheet-style-actions.js';
import { renderWordArt } from '@mokrew/document/ui/word-art';
import { sheetAddress,sheetColumn } from '@mokrew/document/sheet-layout';
import { worksheetShapeGroups, worksheetWordArt, type ShapeTile } from '@mokrew/xlsx-shared/worksheet-shapes';
import { button, element } from '@mokrew/workbench/ui/elements';

import { shapePreview } from './sheet-shape-preview.js';

type Host=()=>HTMLElement|undefined;
type Tool='shape'|'text'|'art'|'control';
const placements=new WeakMap<HTMLElement,AbortController>();

export function openShapeGallery(tools:SheetTools,anchor:HTMLElement,onChoose:(item:ShapeTile)=>void,change=false) {
  const pane=element('div','menu sheet-shape-gallery');
  pane.setAttribute('role','dialog');
  pane.setAttribute('aria-label',tools.label(['形状','Shapes']));
  const choices:HTMLButtonElement[]=[];
  if(!change)pane.append(element('strong','',tools.label(['预设','Presets'])));
  for(const group of worksheetShapeGroups) {
    const grid=element('div','sheet-shape-grid');
    for (const tile of group.items) {
      if (change && (tile.marker || tile.geometry.endsWith('extBox'))) continue;
      const label=tools.label([tile.label,tile.english]);
      const option=button(label,()=>{tools.app.popups.close();onChoose(tile)},undefined,'flat-button');
      option.dataset.preset=tile.geometry;
      option.dataset.tile=String(tile.index);
      option.title=label;
      option.replaceChildren(shapePreview(tile.geometry,24,21,{marker:tile.marker}));
      choices.push(option);grid.append(option);
    }
    if (grid.childElementCount) pane.append(element('strong','',tools.label(group.caption)),grid);
  }
  pane.onkeydown=e=>{
    const index=choices.findIndex(item=>item===document.activeElement);
    if (index<0) return;
    const columns=getComputedStyle(itemAt(choices,index).parentElement??itemAt(choices,index)).gridTemplateColumns.split(' ').length;
    const steps:Record<string,number>={ArrowRight:1,ArrowLeft:-1,ArrowUp:-columns,ArrowDown:columns};
    const step=steps[e.key];
    if (!step) return;
    e.preventDefault();e.stopPropagation();choices[index+step]?.focus();
  };
  tools.app.popups.open(anchor.getBoundingClientRect(),pane);
  choices[0]?.focus();
}

export function shapeTools(tools:SheetTools,sheetId:string|undefined,grid:Host,disabled:boolean,properties?: (anchor:HTMLElement)=>void) {
  function place(kind:Tool,tile?:ShapeTile,preset?:string,caption?:string) {
    const surface=grid();
    if (!surface || !sheetId) return;
    placements.get(surface)?.abort();
    const events=new AbortController(),opts={signal:events.signal,capture:true};
    placements.set(surface,events);
    const preview=element('div','sheet-shape-placement');
    if (tile) preview.append(shapePreview(tile.geometry,140,90,{marker:tile.marker}));
    surface.classList.add('is-placing-shape');
    surface.focus({preventScroll:true});
    let start:{x:number;y:number;ref:string;box:DOMRect;scale:number}|undefined;
    const points:{x:number;y:number}[]=[];
    const observer=new MutationObserver(()=>{if (!surface.isConnected) events.abort()});
    observer.observe(document.body,{childList:true,subtree:true});
    events.signal.onabort=()=>{observer.disconnect();surface.classList.remove('is-placing-shape');preview.remove()};
    window.addEventListener('keydown',e=>{
      if (e.key==='Escape') {e.stopImmediatePropagation();e.preventDefault();events.abort()}
    },opts);
    const underlyingCell=(x:number,y:number)=>document.elementsFromPoint(x,y).find((node):node is HTMLElement=>
      node instanceof HTMLElement && node.matches('td[data-cell]') && surface.contains(node));
    const placementCell=(x:number,y:number)=>{
      const target=document.elementFromPoint(x,y);
      if(kind==='control' && preset==='radio' && target?.closest('.worksheet-native-control[data-form-type=group]'))
        return underlyingCell(x,y);
      return target?.closest<HTMLElement>('td[data-cell]');
    };
    window.addEventListener('pointerdown',e=>{
      const td=placementCell(e.clientX,e.clientY);
      if (!td||!surface.contains(td)||e.button!==0) {events.abort();return}
      e.preventDefault();e.stopImmediatePropagation();
      const box=td.getBoundingClientRect();
      if(!td.dataset.cell)return;
      start={x:e.clientX,y:e.clientY,box,ref:td.dataset.cell,scale:box.width/Math.max(1,td.offsetWidth)};
      points.push(start);
      document.body.append(preview);
    },opts);
    window.addEventListener('pointermove',e=>{
      if (!start) return;
      e.stopImmediatePropagation();
      const p=points.at(-1);
      if(!p)return;
      if (points.length<1023 && Math.hypot(e.clientX-p.x,e.clientY-p.y)>4) points.push({x:e.clientX,y:e.clientY});
      Object.assign(preview.style,{left:Math.min(start.x,e.clientX)+'px',top:Math.min(start.y,e.clientY)+'px',
        width:Math.abs(e.clientX-start.x)+'px',height:Math.abs(e.clientY-start.y)+'px'});
    },opts);
    window.addEventListener('pointerup',e=>{
      if (!start) return;
      e.preventDefault();e.stopImmediatePropagation();events.abort();
      const dx=e.clientX-start.x,dy=e.clientY-start.y;
      const atX=Math.min(start.x,e.clientX),atY=Math.min(start.y,e.clientY);
      const td=placementCell(atX,atY);
      const location=sheetAddress(td?.dataset.cell??start.ref);
      if (!location) return;
      const rect=td?.getBoundingClientRect()??start.box;
      const scale=start.scale;
      const marker=(cell:typeof location,box:DOMRect,x:number,y:number)=>({...cell,
        columnOffset:Math.max(0,Math.round((x-box.left)/scale)),rowOffset:Math.max(0,Math.round((y-box.top)/scale))});
      const from=marker(location,rect,atX,atY);
      const click=Math.hypot(dx,dy)<5;
      const width=click?(kind==='shape'?154:264):Math.max(2,Math.round(Math.abs(dx)/scale));
      const height=click?(kind==='shape'?78:92):Math.max(2,Math.round(Math.abs(dy)/scale));
      const anchor={kind:'oneCell' as const,from,width,height};
      if(kind==='control'&&caption) {
        // A form control is stored with two native cell markers. Capture
        // both on the same screen ruler, including zoom and font density.
        const right=atX+Math.max(2,Math.abs(dx)),bottom=atY+Math.max(2,Math.abs(dy));
        const end=click?undefined:underlyingCell(right,bottom);
        const cell=end?.dataset.cell && sheetAddress(end.dataset.cell);
        const bounds=end && cell ? {kind:'twoCell' as const,from,to:marker(cell,end.getBoundingClientRect(),right,bottom)} : anchor;
        const used=new Set(Array.from(surface.querySelectorAll<HTMLElement>('[data-drawing-name]'),n=>n.dataset.drawingName));
        let name=caption;
        for(let i=2;used.has(name);i++) name=caption+' '+i;
        tools.app.act(()=>tools.dispatch({kind:'sheet.addFormControl',sheetId,controlType:reader(choice('checkbox','label','group','button','radio','list','combo','scroll','spin'))(preset),name,
          cell:sheetColumn(location.column)+location.row,...(click?{}:{anchor:bounds})}));
        return;
      }
      const wordArt=kind==='art',box=kind==='text' || tile?.geometry==='textBox' || tile?.geometry==='verticalTextBox';
      const description=tile ? tools.label([tile.label,tile.english]) : tools.label(wordArt?['艺术字','WordArt']:['文本框','Text box']);
      const used=new Set(Array.from(surface.querySelectorAll<HTMLElement>('[data-drawing-name]'),n=>n.dataset.drawingName));
      let name=description;
      for(let i=2;used.has(name);i++) name=description+' '+i;
      const insert=(props:Fields)=>tools.dispatch({kind:wordArt?'sheet.addWordArt':box?'sheet.addTextBox':'sheet.addShape',sheetId,name,anchor,...props});
      if (wordArt||box) {
        const title=tools.label(wordArt?['艺术字正文','WordArt text']:['文本框内容','Text box contents']);
        tools.app.form(rect,[{id:'text',label:title,type:wordArt?'text':'textarea',value:''}],
          ({text})=>insert({text,...(wordArt?{preset}:{vertical:tile?.geometry==='verticalTextBox'})}));
      } else if (tile) {
        const details:Fields={geometry:tile.geometry,fill:'#bfdbec'};
        if (tile.marker) details.marker=tile.marker;
        if ((tile.geometry==='freeform'||tile.geometry==='scribble')&&!click && points.length>2) {
          const xs=points.map(p=>p.x),ys=points.map(p=>p.y);
          const x0=Math.min(...xs),y0=Math.min(...ys);
          const w=Math.max(1,Math.max(...xs)-x0),h=Math.max(1,Math.max(...ys)-y0);
          details.points=points.map(p=>({x:(p.x-x0)*100/w,y:(p.y-y0)*100/h}));
        }
        tools.app.act(()=>insert(details));
      }
    },opts);
  }
  const controls=([
    ['label','标签','Label'],['group','分组框','Group box'],['button','按钮','Button'],['checkbox','复选框','Checkbox'],
    ['radio','选项按钮','Option button'],['list','列表框','List box'],['combo','组合框','Combo box'],
    ['scroll','滚动条','Scroll bar'],['spin','微调项','Spin button'],
  ] as const).map(([type,zh,en])=>{
    const label=tools.label([zh,en]);
    return {label,disabled,run:()=>place('control',undefined,type,label)};
  });
  controls.push({label:tools.label(['窗体属性','Form properties']),disabled:!properties,run:()=>properties?.(forms)});
  const forms:HTMLButtonElement=tools.menu(['窗体控件','Form controls'],'panel-top',controls,false,'position');
  return {forms,shapes:[
    tools.action(['形状','Shapes'],'shapes',anchor=>openShapeGallery(tools,anchor,tile=>place('shape',tile)),{disabled}),
    tools.menu(['文本框','Text box'],'text-cursor-input',[
      {label:tools.label(['横向文本框','Horizontal text box']),disabled,run:()=>place('text')},
      {label:tools.label(['竖向文本框','Vertical text box']),disabled,run:()=>place('text',
        worksheetShapeGroups.flatMap(g=>g.items).find(t=>t.geometry==='verticalTextBox'))},
    ],false,'position'),
    splitTool(tools.action(['艺术字','WordArt'],'type',()=>place('art',undefined,worksheetWordArt[0]),{disabled}),
      tools.action(['艺术字样式','WordArt styles'],'chevron-down',anchor=>{
      const gallery=element('div','menu sheet-art-gallery');
      const labels='上弧 下弧 波形 反向波形 双波形 圆形 按钮 三角形 倒三角形 上尖角 下尖角 内环 外环 上弯 下弯 膨胀 收缩 向右渐缩 向左渐缩 左斜 右斜 上阶梯 下阶梯'.split(' ');
      worksheetWordArt.forEach((name,i)=>{
        const b=button(tools.label([itemAt(labels, i),name]),()=>{tools.app.popups.close();place('art',undefined,name)},undefined,'flat-button');
        const visual=renderWordArt({wordArtPreset:name,paragraphs:[{runs:[{text:'Art',fontSize:14,color:'#3679ad',bold:true}]}]},62,38)
          ??element('span','','A');
        b.replaceChildren(visual,element('small','',tools.label([itemAt(labels, i),name])));gallery.append(b);
      });
      tools.app.popups.open(anchor.getBoundingClientRect(),gallery);
    },{disabled,compact:true}))
  ]};
}
