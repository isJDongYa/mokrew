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
import type { SheetSelection } from './sheet-workbench.js';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { element, button, field, input } from '@mokrew/workbench/ui/elements';
import { numeric, object, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { innerEdges, outerEdges } from './sheet-style-actions.js';

type Local=(label:Caption)=>string;
export function numberCategories(local:Local,code:HTMLInputElement) {
  const panel=element('div','sheet-number-categories');
  const categories=element('select');
  const options=element('div','sheet-number-options');
  const list:Caption[]=[['常规','General'],['数值','Number'],['货币','Currency'],['会计专用','Accounting'],
    ['日期','Date'],['时间','Time'],['百分比','Percentage'],['分数','Fraction'],['科学记数','Scientific'],
    ['文本','Text'],['特殊','Special'],['自定义','Custom']];
  categories.size=list.length;
  categories.setAttribute('aria-label',local(['分类','Category']));
  list.forEach((caption,i)=>categories.add(new Option(local(caption),String(i))));
  const digits=input('',String(code.value.match(/\.(0+)/u)?.[1]?.length??2),'number');
  digits.min='0'; digits.max='30';
  const symbol=element('select');
  for (const mark of ['¥','$','€','£','HK$','₩','']) symbol.add(new Option(mark||local(['无符号','None']),mark));
  const negative=element('select');
  for (const mark of ['-1234','(1234)','[Red]-1234','[Red](1234)']) negative.add(new Option(mark,mark));
  const types=element('select');
  const group=input('','','checkbox');
  group.checked=code.value.includes(',');
  const templates:Record<number,string[]>={4:['yyyy-mm-dd','yyyy/m/d','yyyy"年"m"月"d"日"','m/d','d-mmm-yy'],
    5:['hh:mm:ss','h:mm','h:mm AM/PM','[h]:mm:ss'],7:['# ?/?','# ??/??','# ?/2','# ?/4','# ?/8'],
    10:['000000','00000','000-0000-0000']};
  let writing=false;
  const update=()=>{
    const i=categories.selectedIndex;
    if (i===11||!digits.validity.valid) return;
    const places=Number(digits.value);
    const n=((group.checked||[2,3].includes(i))?'#,##0':'0')+(places?'.'+'0'.repeat(places):'');
    const amount=(i===2||i===3?'"'+symbol.value+'"':'')+n;
    const negativeSection=negative.selectedIndex?';'+negative.value.replace('1234',amount):'';
    writing=true;
    code.value=templates[i]?types.value:i===0?'General':i===9?'@':i===8?n+'E+00':i===6?n+'%':
      i===3?'_("' +symbol.value+'"* '+n+'_);_("'+symbol.value+'"* ('+n+');_("-"_);_(@_)':amount+negativeSection;
    code.dispatchEvent(new Event('input'));
    writing=false;
  };
  const set=()=>{
    const i=categories.selectedIndex;
    options.replaceChildren();
    if ([1,2,3,6,8].includes(i)) options.append(field(local(['小数位数','Decimal places']),digits));
    if (i===1) options.append(field(local(['使用千位分隔符','Thousands separator']),group));
    if ([2,3].includes(i)) options.append(field(local(['货币符号','Currency symbol']),symbol));
    if ([1,2].includes(i)) options.append(field(local(['负数','Negative numbers']),negative));
    if (templates[i]) {
      types.replaceChildren(...templates[i].map(mark=>new Option(mark,mark)));
      if (templates[i].includes(code.value)) types.value=code.value;
      types.size=templates[i].length;
      options.append(field(local(['类型','Type']),types));
    }
    if (i===11) options.append(element('p','muted',local(['在下方直接编辑格式代码','Edit the format code below'])));
  };
  categories.addEventListener('change',()=>{set();update()});
  options.addEventListener('input',update);
  code.addEventListener('input',()=>{ if (!writing) { categories.selectedIndex=11; set() } });
  const raw=code.value;
  categories.selectedIndex=raw==='General'?0:raw==='@'?9:raw.includes('%')?6:/E\+0/iu.test(raw)?8:
    /^[0#,]+(\.0+)?$/u.test(raw)?1:raw.startsWith('_(')?3:/[¥$€£₩]/u.test(raw)?2:
    Number(Object.keys(templates).find(key=>templates[Number(key)]?.includes(raw))??11);
  set();
  panel.append(categories,options);
  return panel;
}

export function angleDial(local:Local,style:Fields,commit:(reader:()=>void)=>void,change:Fields) {
  const box=element('div','sheet-angle');
  const current=numeric(style.textRotation);
  const angle=input('',String(current===255?0:current>90?90-current:current),'number');
  angle.min='-90'; angle.max='90';
  const stacked=input('','','checkbox');
  stacked.checked=current===255;
  const dial=element('div','sheet-angle-dial');
  const label=element('span','',local(['文本','Text']));
  dial.append(label);
  const draw=()=>{
    angle.disabled=stacked.checked;
    label.style.writingMode=stacked.checked?'vertical-rl':'horizontal-tb';
    label.style.transform=stacked.checked?'':'rotate('+-Number(angle.value)+'deg)';
  };
  const move=(event:PointerEvent)=>{
    const rect=dial.getBoundingClientRect();
    const rad=Math.atan2(rect.y+rect.height/2-event.clientY,event.clientX-rect.x-8);
    angle.value=String(Math.max(-90,Math.min(90,Math.round(rad*180/Math.PI))));
    stacked.checked=false;
    draw();
  };
  dial.onpointerdown=e=>{dial.setPointerCapture(e.pointerId);move(e)};
  dial.onpointermove=e=>{if (dial.hasPointerCapture(e.pointerId)) move(e)};
  angle.oninput=stacked.onchange=draw;
  draw();
  box.append(dial,field(local(['度数','Degrees']),angle),field(local(['竖排','Stacked']),stacked));
  commit(()=>{
    const value=stacked.checked?255:Number(angle.value)<0?90-Number(angle.value):Number(angle.value);
    if (value!==current) change.textRotation=value;
  });
  return box;
}

export function borderDiagram(local:Local,selection:SheetSelection,line:HTMLSelectElement,ink:HTMLInputElement,change:Fields,commit:(reader:()=>void)=>void,readEdges?:()=>Promise<Fields[]>) {
  const box=element('div','sheet-border-editor');
  const diagram=element('div','sheet-border-diagram');
  const actions=element('div','sheet-border-actions');
  const bounds=sheetRange(selection.range);
  const inside=innerEdges.filter((_,i)=>bounds && (i?bounds.start.column!==bounds.end.column:bounds.start.row!==bounds.end.row));
  const sides=[...outerEdges,...inside,'diagonalUp','diagonalDown'];
  const labels:Record<string,Caption>={top:['上','Top'],bottom:['下','Bottom'],left:['左','Left'],right:['右','Right'],
    horizontal:['内部水平','Inside horizontal'],vertical:['内部垂直','Inside vertical'],diagonalUp:['斜上','Diagonal up'],diagonalDown:['斜下','Diagonal down']};
  const drafts=new Map<string,{style:string;hex:string}>();
  const initial=new Map<string,string>();
  const pen=()=>({style:line.value,hex:ink.value});
  const asRule=({style,hex}:{style:string;hex:string})=>style==='none'?'':(
    style==='medium'?'2':style==='thick'||style==='double'?'3':'1')+'px '+
    (['dashed','dotted','double'].includes(style)?style:'solid')+' '+hex;
  const read=(style:Fields,side:string)=>{
    if (side.startsWith('diagonal')) {
      const diagonal=object(style.diagonalBorder);
      return diagonal[side==='diagonalUp'?'up':'down']?
        asRule({style:stringValue(diagonal.style),hex:stringValue(diagonal.color)}):'';
    }
    const edge=stringValue(style['border'+side.charAt(0).toUpperCase()+side.slice(1)]);
    return edge.startsWith('0px')?'':edge;
  };
  for (const side of sides) initial.set(side,selection.mixedStyles?.includes('border')?'mixed':read(selection.style??{},side));
  const refresh=()=>{
    for (const control of box.querySelectorAll<HTMLButtonElement>('button[data-edge]')) {
      const side=control.dataset.edge;
      if(!side)continue;
      const value=drafts.get(side);
      const rule=value?asRule(value):initial.get(side);
      control.style.setProperty('--rule',rule==='mixed'?'2px dashed #90949c':rule||'1px dotted var(--line)');
      control.setAttribute('aria-pressed',rule==='mixed'?'mixed':String(Boolean(rule)));
      control.dataset.hint=local(labels[side]??[side,side])+(rule==='mixed'?local(['（混合）',' (mixed)']):'');
    }
  };
  // Inspect shared edges only on the border page. Always overlay the user's strokes on the snapshot.
  if (readEdges && bounds) box.addEventListener('preview',()=>{
    box.setAttribute('aria-busy','true');
    void readEdges().then(cells=>{
      const {start,end}=bounds;
      const styles=new Map(cells.map(item=>[stringValue(item.ref),object(item.style)]));
      const at=(row:number,column:number)=>styles.get(sheetColumn(column)+row)??{};
      initial.clear();
      const include=(side:string,stroke:string)=>{
        if (!initial.has(side)) initial.set(side,stroke);
        else if (initial.get(side)!==stroke) initial.set(side,'mixed');
      };
      for (let r=start.row;r<=end.row;r++) for (let c=start.column;c<=end.column;c++) {
        const style=at(r,c);
        if (r===start.row) include('top',read(style,'top'));
        if (r===end.row) include('bottom',read(style,'bottom'));
        else include('horizontal',read(style,'bottom')||read(at(r+1,c),'top'));
        if (c===start.column) include('left',read(style,'left'));
        if (c===end.column) include('right',read(style,'right'));
        else include('vertical',read(style,'right')||read(at(r,c+1),'left'));
        include('diagonalUp',read(style,'diagonalUp'));
        include('diagonalDown',read(style,'diagonalDown'));
      }
      refresh();
    }).catch(()=>{ /* Keep the selection summary if the page was closed. */ })
      .finally(()=>box.setAttribute('aria-busy','false'));
  },{once:true});
  const preset=(id:string,name:Caption,edges:string[])=>{
    const item=button(local(name),()=>{
      for (const edge of edges) drafts.set(edge,id==='none'?{style:'none',hex:''}:pen());
      refresh();
    });
    item.dataset.preset=id;
    actions.append(item);
  };
  const keys=element('div','sheet-border-keys');
  for (const side of sides) {
    const toggle=()=>{
      const current=drafts.get(side);
      const previous=current?asRule(current):initial.get(side);
      const paint=pen();
      drafts.set(side,previous?.toLowerCase()===asRule(paint).toLowerCase()?{style:'none',hex:''}:paint);
      refresh();
    };
    for (const parent of [diagram,keys]){
      const control=button(local(labels[side]??[side,side]),toggle);
      control.dataset.edge=side;
      parent.append(control);
    }
  }
  preset('none',['无','None'],sides);
  preset('outside',['外边框','Outside'],outerEdges);
  if (inside.length) preset('inside',['内部','Inside'],inside);
  box.append(actions,diagram,keys);
  refresh();
  commit(()=>{
    const border:Fields={};
    const diagonal:Fields={};
    for (const [edge,{style,hex}] of drafts) {
      const stroke=style==='none'?{style}:{style,color:{kind:'rgb',rgb:'FF'+hex.slice(1).toUpperCase()}};
      if (!edge.startsWith('diagonal')) border[edge]=stroke;
      else {
        diagonal[edge]=style!=='none';
        if (style!=='none') diagonal.diagonal=stroke;
      }
    }
    if (Object.keys(border).length) change.rangeBorder=border;
    if (Object.keys(diagonal).length) change.border=diagonal;
  });
  return box;
}
