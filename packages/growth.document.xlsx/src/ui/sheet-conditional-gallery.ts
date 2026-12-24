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
import { itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import {sheetConditionalIcon} from './sheet-conditional-icons.js';

export type VisualKind='dataBar'|'colorScale'|'iconSet';
const color=(hex:string)=>({kind:'rgb',rgb:'FF'+hex.replace('#','').toUpperCase()});
const barColors=['5278C4','66A75C','D65B4B','E3B337','4387DF','AE3778'];
const red='F8696B',yellow='FFEB84',green='63BE7B',blue='5A8AC6',white='FFFFFF';
export const scales=[
  [red,yellow,green],[green,yellow,red],[red,white,green],[green,white,red],[red,white,blue],[blue,white,red],
  [red,white],[white,red],[white,green],[green,white],[yellow,green],[green,yellow],
];
export const iconGroups=[
  ['3Arrows','3ArrowsGray','4Arrows','4ArrowsGray','5Arrows','5ArrowsGray'],
  ['3TrafficLights1','3TrafficLights2','3Signs','4TrafficLights','4RedToBlack'],
  ['3Symbols','3Symbols2','3Flags'],['4Rating','5Rating','5Quarters'],
];

export function makeBar(hex:string,gradient=true){
  return {kind:'dataBar',thresholds:[{type:'min'},{type:'max'}],color:color(hex),gradient};
}
export function makeScale(colors:string[]){
  return {kind:'colorScale',thresholds:colors.length===3?[{type:'min'},{type:'percentile',value:'50'},{type:'max'}]:
    [{type:'min'},{type:'max'}],colors:colors.map(color)};
}
export function makeIcons(iconSet:string){
  const n=Number(iconSet[0]);
  return {kind:'iconSet',iconSet,thresholds:Array.from({length:n},(_,i)=>({type:'percent',value:String(Math.round(i*100/n))}))};
}

function css(value:unknown){
  const hex=stringValue(object(value).rgb);
  return /^[0-9a-f]{6,8}$/iu.test(hex)?'#'+hex.slice(-6):'#5278c4';
}
export function conditionalSample(visual:Fields){
  const sample=element('span','sheet-rule-sample');
  sample.setAttribute('aria-hidden','true');
  sample.dataset.kind=String(visual.kind);
  if(visual.kind==='iconSet'){
    const name=stringValue(visual.iconSet),count=Number(name[0]);
    for(let i=count-1;i>=0;i--){
      const icon=sheetConditionalIcon(document,name,i,count,1);
      if(icon)sample.append(icon);
    }
  }else if(visual.kind==='dataBar'){
    const fill=css(visual.color);
    for(const width of [54,97,38,70,92]){
      const part=element('i');
      part.style.width=width+'%';
      part.style.background=visual.gradient===false?fill:'linear-gradient(90deg,'+fill+',white)';
      sample.append(part);
    }
  }else {
    const colors=records(visual.colors).map(css);
    if(colors.length>=2)sample.style.background='linear-gradient(to top,'+colors.join(',')+')';
  }
  return sample;
}

export function conditionalGallery(tools:OfficeTools,anchor:HTMLElement,kind:VisualKind,title:string,
  choose:(visual:Fields)=>Promise<void>,custom:()=>void) {
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const panel=element('div','menu sheet-rule-gallery');
  panel.dataset.kind=kind;panel.setAttribute('role','dialog');panel.setAttribute('aria-label',title);
  const group=(name:string,items:Fields[])=>{
    const box=element('div','sheet-rule-group');
    box.setAttribute('role','group');box.setAttribute('aria-label',name);
    for(const [i,visual] of items.entries()){
      const caption=kind==='iconSet'?String(visual.iconSet):name+' '+(i+1);
      const control=button(caption,()=>{
        tools.app.popups.closeAll();tools.app.act(()=>choose(visual));
      });
      control.dataset.hint=caption;
      control.replaceChildren(conditionalSample(visual));box.append(control);
    }
    panel.append(element('strong','',name),box);
  };
  if(kind==='dataBar'){
    group(t('渐变填充','Gradient fill'),barColors.map(c=>makeBar(c)));
    group(t('实心填充','Solid fill'),barColors.map(c=>makeBar(c,false)));
  }else if(kind==='colorScale'){
    group(title,scales.map(makeScale));
  }else {
    const sections=[t('方向','Directional'),t('形状','Shapes'),t('标记','Indicators'),t('等级','Ratings')];
    for(const [i,icons] of iconGroups.entries())group(itemAt(sections, i),icons.map(makeIcons));
  }
  panel.append(button(t('其他规则…','More rules…'),()=>{tools.app.popups.closeAll();custom()}));
  // Selection-style refreshes may replace the ribbon control while the chooser is open.
  tools.app.popups.open(anchor.getBoundingClientRect(),panel);
  panel.querySelector('button')?.focus();
}
