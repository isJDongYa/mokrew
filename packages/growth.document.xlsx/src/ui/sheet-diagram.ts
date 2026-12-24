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
import { readSheetLayout } from './sheet-grid-results.js';
import type { SheetSelection } from './sheet-workbench.js';
import {sheetAxes,sheetRange} from '@mokrew/document/sheet-layout';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { optionalField, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import {localPanel,selectField} from './sheet-local-panels.js';

type Vertex={text:string;geometry:string;x:number;y:number;parent?:Vertex};
const width=112,height=44;
export function diagramTool(tools:OfficeTools,mind:boolean,sheet:Fields,selected:()=>SheetSelection|undefined,disabled:boolean){
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const name=t(mind?'思维导图':'流程图',mind?'Mind map':'Flowchart');
  return tools.action([name,name],mind?'network':'workflow',a=>{
    const selection=selected();
    if(!selection)return;
    const target=input(t('起始单元格','Start cell'),selection.cell);
    const nodes:Vertex[]=[];
    let active:Vertex|undefined;
    const canvas=element('div','sheet-diagram-board');
    const lines=element('canvas');lines.width=460;lines.height=300;
    const context=lines.getContext('2d');
    if(!context)return;
    const shape=selectField(t('节点类型','Node type'),mind?
      [['roundRect',t('主题','Topic')],['ellipse',t('圆形','Ellipse')],['rect',t('矩形','Rectangle')]]:
      [['flowChartProcess',t('过程','Process')],['flowChartDecision',t('决策','Decision')],['flowChartTerminator',t('开始或结束','Start or end')]]);
    const text=input(t('节点文字','Node label'));
    const links=()=>nodes.flatMap(n=>{
      if(!n.parent)return [];
      const v=n.parent,reverse=n.x<v.x;
      return [{x:v.x+(reverse?0:width),y:v.y+height/2,toX:n.x+(reverse?width:0),toY:n.y+height/2}];
    });
    const p=localPanel(tools,a,name,t('插入','Insert'),async()=>{
      const origin=sheetRange(target.value.trim());
      if(!origin||origin.sheet||!nodes.length)throw new Error(t('请添加节点并选择放置位置','Add a node and choose a starting cell'));
      const axes=sheetAxes(readSheetLayout(sheet.layout) ?? {});
      function place(x:number,y:number,w:number,h:number){
        if (!origin) throw new Error('Invalid worksheet diagram origin');
        const px=axes.columns.offset(origin.start.column)+x,py=axes.rows.offset(origin.start.row)+y;
        if(px+w>axes.columns.total||py+h>axes.rows.total)throw new Error(t('请在边界内放置','Place the diagram within the sheet'));
        const column=axes.columns.at(px),row=axes.rows.at(py);
        return {kind:'oneCell',from:{row,column,columnOffset:px-axes.columns.offset(column),rowOffset:py-axes.rows.offset(row)},width:w,height:h};
      }
      const base={kind:'sheet.addShape',sheetId:selection.sheet};
      const commands:Fields[]=links().map(({x,y,toX,toY},i)=>({...base,name:name+' · '+t('连接线','Link')+(i+1),
        geometry:'straightConnector1',marker:mind?'line':'arrow',flipV:toY<y,flipH:toX<x,
        anchor:place(Math.min(x,toX),Math.min(y,toY),Math.max(1,Math.abs(toX-x)),Math.max(1,Math.abs(toY-y)))}));
      nodes.forEach((n,i)=>commands.push({...base,name:name+' '+(i+1),geometry:n.geometry,text:n.text,
        fill:n.parent?'#E2F1FF':'#BCE8D8',anchor:place(n.x,n.y,width,height)}));
      await tools.dispatch({kind:'document.batch',commands});p.close();
    });
    p.panel.classList.add('sheet-diagram');
    const paint=()=>{
      context.clearRect(0,0,460,300);context.strokeStyle='#66879c';context.lineWidth=2;
      for(const {x,y,toX,toY} of links()){
        context.beginPath();context.moveTo(x,y);context.lineTo(toX,toY);context.stroke();
      }
    };
    function render(){
      canvas.replaceChildren(lines);
      paint();
      for(const n of nodes){
        const node=button(n.text,()=>{},undefined,'sheet-diagram-node');
        node.textContent=n.text;node.dataset.geometry=n.geometry;
        node.setAttribute('aria-pressed',String(n===active));
        const pos=()=>{node.style.left=n.x+'px';node.style.top=n.y+'px'};
        pos();
        node.onpointerdown=e=>{
          active=n;text.value=n.text;shape.value=n.geometry;
          canvas.querySelectorAll('button').forEach(b=>b.setAttribute('aria-pressed',String(b===node)));
          const dx=e.clientX-n.x,dy=e.clientY-n.y;
          node.setPointerCapture(e.pointerId);
          node.onpointermove=m=>{
            if(!node.hasPointerCapture(m.pointerId))return;
            n.x=Math.round(Math.max(0,Math.min(460-width,m.clientX-dx)));
            n.y=Math.round(Math.max(0,Math.min(300-height,m.clientY-dy)));
            pos();paint();
          };
        };
        node.ondblclick=()=>text.select();
        canvas.append(node);
      }
      p.action.disabled=!active;remove.disabled=text.disabled=!active;
    }
    const add=button(t('添加节点','Add node'),()=>{
      const index=nodes.length;
      if(index>=24)return;
      const parent=active;
      active={text:t(mind?'主题':'步骤',mind?'Topic ':'Step ')+(index+1),geometry:shape.value,...optionalField('parent', parent),
        x:index%3*152+16,y:18+Math.floor(index/3)%4*68};
      text.value=active.text;
      nodes.push(active);render();text.select();
    });
    const remove=button(t('移除节点','Remove node'),()=>{
      if(!active)return;
      for (const child of nodes) if (child.parent === active) {
      if (active.parent) child.parent = active.parent; else delete child.parent;
    }
      nodes.splice(nodes.indexOf(active),1);active=active.parent??nodes.at(-1);text.value=active?.text??'';render();
    });
    text.oninput=()=>{if(active){active.text=text.value;render()}};
    shape.onchange=()=>{if(active){active.geometry=shape.value;render()}};
    const toolbar=element('div','sheet-settings-actions');toolbar.append(add,remove,shape);
    p.body.append(toolbar,canvas,field(text.placeholder,text),field(target.placeholder,target));
    p.status.textContent=t('可拖动节点，选中后添加子节点。','Drag nodes to move them. Select a parent before adding a node.');
    render();p.open();
  },{disabled});
}
