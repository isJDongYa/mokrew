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
import type { SheetTools } from './sheet-workbench.js';
import {borderStyles,borderLineSample} from './sheet-border-styles.js';
import {sheetAddress,sheetColumn,sheetLimits} from '@mokrew/document/sheet-layout';
import { element, type MenuAction } from '@mokrew/workbench/ui/elements';
import { itemAt, records, solidColor, type Fields } from '@mokrew/contracts/field-values';

import {standardColors} from './sheet-format-pickers.js';
import {styleRanges,borderPreset} from './sheet-style-actions.js';

type Mode='frame'|'grid'|'erase';
type Edge='left'|'right'|'top'|'bottom';
type Hit={column:number;row:number;side:Edge;box:DOMRect;distance:number};
const jobs=new WeakMap<HTMLElement,AbortController>();
const pens=new WeakMap<SheetTools['app'],{color:string;style:string}>();
export function borderDrawingMenu(tools:SheetTools,sheet:string|undefined,grid:()=>HTMLElement|undefined,locked:boolean,theme:Fields = {}):MenuAction[]{
  const root=grid();
  if(!root||!sheet)return [];
  const pen=pens.get(tools.app)??{color:'#000000',style:'thin'};
  pens.set(tools.app,pen);
  const arm=(mode:Mode)=>{
    jobs.get(root)?.abort();
    const events=new AbortController(),opts={signal:events.signal,capture:true};
    jobs.set(root,events);
    const preview=element('div','worksheet-border-trace');
    root.dataset.borderTool=mode;
    const clear=()=>{preview.remove();delete root.dataset.borderTool;jobs.delete(root)};
    const observer=new MutationObserver(()=>{if(!root.isConnected||root.hidden)events.abort()});
    observer.observe(root.ownerDocument.body,{childList:true,subtree:true});
    events.signal.onabort=()=>{observer.disconnect();clear()};
    const hit=(e:PointerEvent):Hit|undefined=>{
      const cell=document.elementFromPoint(e.clientX,e.clientY)?.closest<HTMLElement>('td[data-cell]');
      if(!cell||!root.contains(cell))return;
      const addr=sheetAddress(cell.dataset.cell??'');
      if(!addr)return;
      const box=cell.getBoundingClientRect();
      const dist={left:e.clientX-box.left,right:box.right-e.clientX,top:e.clientY-box.top,bottom:box.bottom-e.clientY};
      const sides:Edge[]=['left','right','top','bottom'];
      const side=itemAt(sides.sort((a,b)=>dist[a]-dist[b]), 0);
      return {...addr,side,box,distance:dist[side]};
    };
    const color=mode==='erase'?'var(--worksheet-paper, white)':pen.color;
    const stroke=mode==='erase'?{style:'none'}:{style:pen.style,color:{kind:'rgb',rgb:'FF'+pen.color.slice(1).toUpperCase()}};
    const rect=(a:Hit,b:Hit)=>{
      const vertical=a.side==='left'||a.side==='right';
      const trace=mode!=='grid'&&(mode==='erase'||a.distance<=4||a.row===b.row&&a.column===b.column);
      const x=vertical?a.box[a.side]:Math.min(a.box.left,b.box.left);
      const y=vertical?Math.min(a.box.top,b.box.top):a.box[a.side];
      Object.assign(preview.style,{left:(trace?x:Math.min(a.box.left,b.box.left))+'px',top:(trace?y:Math.min(a.box.top,b.box.top))+'px',
        borderColor:color,width:(trace&&vertical?0:Math.max(a.box.right,b.box.right)-Math.min(a.box.left,b.box.left))+'px',
        height:(trace&&!vertical?0:Math.max(a.box.bottom,b.box.bottom)-Math.min(a.box.top,b.box.top))+'px'});
      preview.replaceChildren();
      preview.dataset.pen=mode;
      if(mode==='grid' && !trace){
        const left=Math.min(a.box.left,b.box.left),top=Math.min(a.box.top,b.box.top);
        const right=Math.max(a.box.right,b.box.right),bottom=Math.max(a.box.bottom,b.box.bottom);
        const xs=new Set<number>(),ys=new Set<number>();
        for(const cell of root.querySelectorAll<HTMLElement>('td[data-cell]')){
          const box=cell.getBoundingClientRect();
          if(box.right<=left||box.bottom<=top||box.left>=right||box.top>=bottom)continue;
          if(box.right<right-0.5)xs.add(box.right-left-1);
          if(box.bottom<bottom-0.5)ys.add(box.bottom-top-1);
        }
        for(const [positions,vertical] of [[xs,true],[ys,false]] as const){
          for(const at of positions){
            const line=element('span','worksheet-border-stroke');
            Object.assign(line.style,vertical?{left:at+'px',top:0,width:'1px',height:'100%'}:{top:at+'px',left:0,height:'1px',width:'100%'});
            line.style.backgroundColor=color;
            preview.append(line);
          }
        }
      }
      const range=(x:number,y:number,u:number,v:number)=>sheetColumn(Math.min(x,u))+Math.min(y,v)+':'+sheetColumn(Math.max(x,u))+Math.max(y,v);
      if(!trace){
        const area=range(a.column,a.row,b.column,b.row);
        return styleRanges({sheet,range:area},{rangeBorder:borderPreset(mode==='grid'?'all':'outside',stroke)});
      }
      const edge=(col:number,row:number,side:Edge)=>({kind:'sheet.setRangeStyle' as const,sheetId:sheet,
        range:range(col,row,vertical?col:b.column,vertical?b.row:row),style:{border:{[side]:stroke}}});
      const patch=edge(a.column,a.row,a.side);
      const other=vertical?(a.side==='right'?a.column+1:a.column-1):(a.side==='bottom'?a.row+1:a.row-1);
      if(other<1||other>(vertical?sheetLimits.columns:sheetLimits.rows))return patch;
      return {kind:'document.batch' as const,commands:[patch,edge(vertical?other:a.column,vertical?a.row:other,
        ({left:'right',right:'left',top:'bottom',bottom:'top'} as const)[a.side])]};
    };
    let from:Hit|undefined;
    window.addEventListener('keydown',e=>{
      if(e.key==='Escape'){e.stopImmediatePropagation();e.preventDefault();events.abort()}
    },opts);
    window.addEventListener('pointerdown',e=>{
      from=hit(e);
      if(!from||e.button!==0){events.abort();return}
      e.stopImmediatePropagation();e.preventDefault();
      document.body.append(preview);rect(from,from);
    },opts);
    window.addEventListener('pointermove',e=>{
      if(!from)return;
      e.stopImmediatePropagation();const to=hit(e);
      if(to)rect(from,to);
    },opts);
    window.addEventListener('pointercancel',()=>events.abort(),opts);
    window.addEventListener('pointerup',e=>{
      if(!from)return;
      e.stopImmediatePropagation();e.preventDefault();
      const to=hit(e),command=to&&rect(from,to);
      from=undefined;preview.remove();
      if(command)tools.app.act(async()=>{
        await tools.dispatch(command);
        const next=grid();
        if(next&&next!==root&&next.isConnected)borderDrawingMenu(tools,sheet,grid,locked,theme)[mode==='grid'?1:mode==='erase'?2:0]?.run();
      });
    },opts);
  };
  const palette = records(theme.palette).filter(item=>Number(item.index)<10);
  const choose=(color:string):MenuAction=>({
    label:color,swatch:color,checked:color.toLowerCase()===pen.color.toLowerCase(),run:()=>{pen.color=color;arm('frame')},
  });
  const swatches=[palette,...Array.from({length:5},(_,i)=>palette.map(item=>records(item.variants)[i]))]
    .flatMap(row=>row.map(item=>item&&solidColor(item.color)).filter((c):c is string=>!!c));
  const {swatch: _swatch, ...automatic} = choose('#000000');
  const colors:MenuAction[]=[
    {...automatic,label:tools.label(['自动','Automatic'])},
    ...(swatches.length?[{label:tools.label(['主题颜色','Theme colors']),disabled:true,run:()=>{}},...swatches.map(choose)]:[]),
    {label:tools.label(['标准色','Standard colors']),disabled:true,run:()=>{}},
    ...standardColors.map(color=>choose('#'+color)),
  ];
  return [
    ...([['frame','绘制边框','Draw border'],['grid','绘制边框网格','Draw border grid'],['erase','擦除边框','Erase border']] as const)
      .map(([mode,cn,en])=>({label:tools.label([cn,en]),disabled:locked,run:()=>arm(mode)})),
    {label:tools.label(['线条颜色','Line color']),disabled:locked,run:()=>{},children:[
      ...colors, {label:tools.label(['其他颜色…','More colors…']),run:()=>tools.app.form(new DOMRect(innerWidth/2-150,120,0,0),[
        {id:'color',type:'color',label:tools.label(['笔色','Pen color']),value:pen.color},
      ],v=>{if(v.color)pen.color=v.color;arm('frame')})},
    ]},
    {label:tools.label(['线条样式','Line style']),disabled:locked,run:()=>{},children:borderStyles.slice(1).map(([style,caption])=>({
      label:tools.label(caption),leadingSample:()=>borderLineSample(style),checked:pen.style===style,
      run:()=>{pen.style=style;arm('frame')},
    }))},
  ];
}
