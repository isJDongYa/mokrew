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
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, stringValue, isObject } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
export const sheetFontSizes=[8,9,10,11,12,14,16,18,20,22,24,26,28,36,48,72] as const;

export type StyleCommand = (patch: Fields|null)=>Fields|undefined;

export function stepSize(tools:OfficeTools, style:Fields, command:StyleCommand, up:boolean) {
  const size=numeric(style.fontSize) || Number(style.fontSize) || 11;
  const sizes=[1,...sheetFontSizes,409];
  const next=(up?sizes:sizes.reverse()).find(value=>up ? value>size : value<size);
  const control=tools.command(up?['增大字号','Grow font']:['减小字号','Shrink font'],up?'zoom-in':'zoom-out',
    next ? command({font:{size:next}}) : undefined,{compact:true});
  control.replaceChildren(element('b','sheet-size-step',up?'A⁺':'A⁻'));
  return control;
}

// Change only the mantissa. Quoted currency, conditions, dates, and text sections stay intact.
export function changePrecision(code:string, delta:number, raw:string) {
  const current=Number(raw);
  if (!code || /^general$/iu.test(code)) {
    const n=Number.isFinite(current)?String(current).split('.')[1]?.split('e')[0]?.length??0:0;
    code=n?'0.'+'0'.repeat(n):'0';
  }
  let changed=false;
  const result=code.replace(/"(?:[^"]|"")*"|\\.|\[[^\]]*\]|[0#][0#,]*(?:\.[0#?]+)?/gu,token=>{
    if (!/^[0#]/u.test(token)) return token;
    const [base,decimals='']=token.split('.');
    const digits=Math.max(0,Math.min(30,decimals.length+delta));
    changed ||= digits!==decimals.length;
    return (base??'')+(digits?'.'+'0'.repeat(digits):'');
  });
  return changed ? result : undefined;
}

export function moneyFormat(sign:string,accounting:boolean){
  const currency=sign?'"'+sign+'"':'';
  return accounting?'_('+currency+'* #,##0.00_);_('+currency+'* (#,##0.00);_('+currency+'* "-"??_);_(@_)':
    currency+'#,##0.00;[Red]-'+currency+'#,##0.00';
}

export function numberActions(tools:OfficeTools,selection:SheetSelection|undefined,command:StyleCommand) {
  const code=stringValue(selection?.style?.numberFormat);
  const shortcut=(label:Caption,text:string,format:string|undefined)=>{
    // A name-box jump can beat the next ribbon repaint after committing
    // a formula. Resolve the destination from the active selection on click.
    const change=()=>format ? command({numberFormat:format}):undefined;
    const action=tools.action(label,'hash',()=>{
      const update=change();
      if (update) tools.app.act(()=>tools.dispatch(update));
    },{compact:true,disabled:!change()});
    action.replaceChildren(element('b','sheet-number-symbol',text));
    return action;
  };
  const key=tools.app.storage(':sheet:money');
  const current=localStorage.getItem(key)==='accounting';
  const use=(accounting:boolean)=>{
    const update=command({numberFormat:moneyFormat('¥',accounting)});
    if (!update) return;
    localStorage.setItem(key,accounting?'accounting':'currency');
    tools.app.act(()=>tools.dispatch(update));
  };
  const main=tools.action(current?['会计专用','Accounting']:['货币','Currency'],current?'calculator':'coins',
    ()=>use(current),{compact:true,disabled:!command({})});
  main.dataset.moneyMode=current?'accounting':'currency';
  const money=splitTool(main,tools.menu(['货币和会计格式','Currency and accounting'],'chevron-down',[
    {label:tools.label(['货币','Currency']),icon:'coins',run:()=>use(false),disabled:main.disabled},
    {label:tools.label(['会计专用','Accounting']),icon:'calculator',run:()=>use(true),disabled:main.disabled},
  ],true,'position'));
  return [money,shortcut(['百分比','Percent style'],'%','0%'),
    shortcut(['千分位','Comma style'],',',moneyFormat('',true)),
    shortcut(['增加小数位','Increase decimal'],'.0→',changePrecision(code,1,selection?.value??'')),
    shortcut(['减少小数位','Decrease decimal'],'←.0',changePrecision(code,-1,selection?.value??''))];
}

export function splitTool(main:HTMLElement, arrow:HTMLElement) {
  const split=element('div','sheet-split');
  arrow.classList.add('sheet-split-arrow');
  split.append(main,arrow);
  return split;
}

export const outerEdges=['top','bottom','left','right'];
export const innerEdges=['horizontal','vertical'];
export function borderPreset(preset:string,pen:Fields={style:'thin'}):Fields {
  if(preset==='thickOutside')return borderPreset('outside',{...pen,style:'thick'});
  if(preset==='table')return {...borderPreset('inside',pen),...borderPreset('thickOutside',pen)};
  const sides=preset==='outside'?outerEdges:preset==='inside'?innerEdges:
    preset==='all'||preset==='none'?[...outerEdges,...innerEdges]:[preset];
  return Object.fromEntries(sides.map(side=>[side,preset==='none'?{style:'none'}:pen]));
}

// A range border is represented by perimeter strips and shared interior edges.
// Never extend the edit into an adjacent cell outside the requested selection.
export function styleRanges(selection:Pick<SheetSelection,'sheet'|'range'|'ranges'>, style:Fields|null):Fields|undefined {
  const commands:Fields[]=[];
  const {rangeBorder,...rest}=style??{};
  for (const range of selection.ranges??[selection.range]) {
    const set=(reference:string,value:Fields|null)=>commands.push({kind:'sheet.setRangeStyle',sheetId:selection.sheet,range:reference,style:value});
    if (!rangeBorder || Object.keys(rest).length) set(range,style===null?null:rest);
    if (!isObject(rangeBorder)) continue;
    const bounds=sheetRange(range);
    if (!bounds) continue;
    const {start:{row:a,column:x},end:{row:b,column:y}}=bounds;
    const strips=new Map<string,Fields>();
    const edge=(name:string,paint:unknown,left=x,top=a,right=y,bottom=b)=>{
      if (left>right||top>bottom) return;
      const ref=sheetColumn(left)+top+(left===right&&top===bottom?'':':'+sheetColumn(right)+bottom);
      const patch=strips.get(ref)??{};
      patch[name]=paint;
      strips.set(ref,patch);
    };
    for (const [side,paint] of Object.entries(rangeBorder)) {
      if (side==='horizontal') { edge('bottom',paint,x,a,y,b-1); edge('top',paint,x,a+1) }
      else if (side==='vertical') { edge('right',paint,x,a,y-1); edge('left',paint,x+1) }
      else edge(side,paint,side==='right'?y:x,side==='bottom'?b:a,side==='left'?x:y,side==='top'?a:b);
    }
    for (const [ref,border] of strips) set(ref,{border});
  }
  return commands.length>1 ? {kind:'document.batch',commands} : commands[0];
}

export function borderControl(tools:OfficeTools,command:StyleCommand,storage:string,mixed:boolean,extra:MenuAction[]=[]) {
  const key=storage+':range-border';
  const choices:[string, Caption][]=[
    ['none',['无框线','No borders']],
    ['all',['▦ 所有框线','▦ All borders']],['outside',['□ 外侧框线','□ Outside borders']],
    ['thickOutside',['粗匣框线','Thick box border']],['table',['全表框线','Table borders']],
    ['bottom',['⊔ 下框线','Bottom border']],
    ['top',['上框线','Top border']],['left',['左框线','Left border']],['right',['右框线','Right border']],
    ['inside',['┼ 内部框线','┼ Inside borders']],
  ];
  const apply=(id:string)=>{
    const patch=command({rangeBorder:borderPreset(id)});
    if (!patch) return;
    localStorage.setItem(key,id);
    tools.app.act(()=>tools.dispatch(patch));
  };
  const selected=choices.find(([id])=>id===localStorage.getItem(key))??itemAt(choices, 1);
  const main=tools.action(['边框','Borders'],'grid-2x2',()=>apply(selected[0]),{disabled:!command({}),compact:true});
  main.dataset.hint=tools.label(selected[1]);
  main.dataset.borderPreset=selected[0];
  const mark=element('span','sheet-border-sample');
  mark.setAttribute('aria-hidden','true');
  for(const edge of outerEdges) {
    const on=['all','outside','thickOutside','table',edge].includes(selected[0]);
    mark.style.setProperty('border-'+edge,on?(['table','thickOutside'].includes(selected[0])?'2px solid':'1px solid'):'1px dotted');
  }
  if(['all','inside','table'].includes(selected[0]))mark.dataset.interior='';
  main.replaceChildren(mark);
  if (mixed) main.setAttribute('aria-pressed','mixed');
  const arrow=tools.menu(['边框预设','Border presets'],'chevron-down',[...choices.map(([id,label])=>({
    label:tools.label(label),icon:selected[0]===id?'check':undefined,run:()=>apply(id),
  })),...extra],true,'position');
  arrow.disabled=main.disabled;
  return splitTool(main,arrow);
}
