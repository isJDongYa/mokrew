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
import { object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import {shapePreview} from './sheet-shape-preview.js';

type Vertex={x:number;y:number};
const rect=[{x:0,y:0},{x:100,y:0},{x:100,y:100},{x:0,y:100}];
const percent=(v:number)=>Math.max(0,Math.min(100,Math.round(v*100)/100));

function polygon(tree:Fields):Vertex[]{
  const points=records(records(object(tree.custom).paths)[0]?.points);
  if(points.length)return points.map(p=>({x:Number(p.x),y:Number(p.y)}));
  if(!tree.shape||tree.shape==='rect')return rect.map(p=>({...p}));
  const shape=shapePreview(stringValue(tree.shape),100,100,tree);
  const path=shape.querySelector('path');
  if(!path)return rect.map(p=>({...p}));
  const d=path.getAttribute('d')??'';
  if(!/[^0-9MZL,. +\-]/iu.test(d)){
    const simple=Array.from(d.matchAll(/([\d.]+)[,\s]+([\d.]+)/gu),m=>({x:percent(Number(m[1])),y:percent(Number(m[2]))}));
    if(simple.length>=2)return simple;
  }
  const length=path.getTotalLength();
  return Array.from({length:20},(_,i)=>{
    const p=path.getPointAtLength(length*i/20);
    return {x:percent(p.x),y:percent(p.y)};
  });
}

export function editDrawingVertices(tools:OfficeTools,anchor:HTMLElement,tree:Fields,apply:(vertices:Vertex[])=>Promise<unknown>){
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  let points=polygon(tree);
  const format=()=>points.map(p=>p.x+','+p.y).join('\n');
  const parse=(value:string)=>{
    const lines=value.trim().split(/\n/u);
    if(lines.length<2||lines.length>1024)return;
    const vertices:Vertex[]=[];
    for(const line of lines){
      const pair=line.split(/[,，]/u);
      if(pair.length!==2||pair.some(s=>!s.trim()||!Number.isFinite(+s)||+s<0||+s>100))return;
      vertices.push({x:Number(pair[0]),y:Number(pair[1])});
    }
    return vertices;
  };
  tools.app.form(anchor,[{id:'points',label:label('顶点坐标（百分比，每行 x,y）','Vertices in percent, one x,y pair per line'),type:'textarea',value:format()}],
    values=>{
      const vertices=parse(values.points??'');
      if(!vertices)throw new Error(label('请提供 2 至 1024 个顶点，坐标须在 0 至 100 之间','Enter 2–1024 vertices with coordinates between 0 and 100'));
      return apply(vertices);
    },label('完成','Done'),form=>{
      const entry=form.querySelector('textarea');
      if (!entry) throw new Error('Missing XLSX vertices input');
      const pane=element('div','sheet-vertex-editor');
      const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');
      const path=document.createElementNS(svg.namespaceURI,'polygon');
      svg.setAttribute('viewBox','0 0 100 100');svg.setAttribute('preserveAspectRatio','none');svg.append(path);
      path.setAttribute('vector-effect','non-scaling-stroke');
      pane.append(svg);form.prepend(pane);
      const draw=()=>path.setAttribute('points',points.map(p=>p.x+','+p.y).join(' '));
      const render=()=>{
        pane.replaceChildren(svg);draw();
        points.forEach((p,i)=>{
          const handle=button(label('顶点 ','Vertex ')+(i+1),()=>{},undefined,'sheet-vertex');
          handle.replaceChildren();pane.append(handle);
          const move=(x:number,y:number)=>{
            p.x=percent(x);p.y=percent(y);handle.style.left=p.x+'%';handle.style.top=p.y+'%';
            handle.setAttribute('aria-description',p.x+', '+p.y);
          };
          const update=(x:number,y:number)=>{move(x,y);draw();entry.value=format()};
          move(p.x,p.y);
          handle.onpointerdown=e=>{
            if(e.button!==0)return;
            e.preventDefault();handle.setPointerCapture(e.pointerId);
            const bounds=pane.getBoundingClientRect();
            handle.onpointermove=event=>{
              if(handle.hasPointerCapture(event.pointerId))update((event.clientX-bounds.left)*100/bounds.width,(event.clientY-bounds.top)*100/bounds.height);
            };
            handle.onlostpointercapture=()=>{handle.onpointermove=null};
          };
          handle.onkeydown=e=>{
            if(!['ArrowLeft','ArrowRight','ArrowUp','ArrowDown'].includes(e.key))return;
            e.preventDefault();e.stopPropagation();
            const step=e.shiftKey?10:1;
            update(p.x+(e.key==='ArrowLeft'?-step:e.key==='ArrowRight'?step:0),p.y+(e.key==='ArrowUp'?-step:e.key==='ArrowDown'?step:0));
          };
        });
      };
      render();
      entry.oninput=()=>{const next=parse(entry.value);pane.hidden=!next;if(next){points=next;render()}};
      return undefined;
    });
}
