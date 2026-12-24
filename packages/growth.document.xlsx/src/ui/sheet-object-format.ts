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
declare global {
  interface Window {
    EyeDropper?: new () => { open(): Promise<{ sRGBHex: string }> };
  }
}

import type { SheetWorkbench } from './sheet-workbench.js';
import { element, button, input, field } from '@mokrew/workbench/ui/elements';
import {sheetFormatPicker} from './sheet-format-pickers.js';
import { fontSizes, typefaces } from '@mokrew/document/ui/office-workbench';
import { optionalField, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Edit=(v:Fields)=>void;
export function objectFonts(tools:OfficeTools,paragraphs:Fields[],range:Fields,disabled:boolean,edit:Edit){
  let offset=0;
  const runs=paragraphs.flatMap(p=>{
    const parts=records(p.runs).filter(r=>{
      const start=offset;
      offset+=stringValue(r.text).length;
      return range.start===undefined||offset>Number(range.start)&&start<Number(range.end);
    });
    offset++;
    return parts;
  });
  const mixed=(k:string)=>new Set(runs.map(r=>r[k])).size>1;
  const font=String(runs[0]?.fontFamily??'Arial'),size=String(runs[0]?.fontSize??13.5);
  const face=(value:string)=>({label:value,value,paint:{fontFamily:value}});
  const points=(value:string)=>({label:value,value,paint:{fontSize:Number(value)}});
  const family=sheetFormatPicker(tools,{caption:['对象字体','Object font'],value:font,mixed:mixed('fontFamily'),
    choices:[...new Set([font,...typefaces.map(([v])=>v)])].map(face),
    parse:raw=>raw.trim()&&raw.trim().length<=128?face(raw.trim()):undefined,...optionalField('apply', disabled?undefined:(value:string)=>edit({font:value}))});
  const sizes=sheetFormatPicker(tools,{caption:['对象字号','Object font size'],value:size,mixed:mixed('fontSize'),
    choices:[...new Set([size,...fontSizes.map(([v])=>v)])].sort((a,b)=>Number(a)-Number(b)).map(points),
    parse:raw=>Number(raw)>=1&&Number(raw)<=4000?points(raw):undefined,...optionalField('apply', disabled?undefined:(value:string)=>edit({size:Number(value)}))});
  return [family,sizes];
}

export function effectMenu(tools:OfficeTools,text:boolean,disabled:boolean,edit:Edit,picture=false,preview?:(value:Fields)=>(active:boolean)=>void){
  const name=picture?tools.label(['图片效果','Picture effects']):text?tools.label(['文字效果','Text effects']):tools.label(['形状效果','Shape effects']);
  const change=(patch:Fields)=>({run:()=>edit(patch),...optionalField('preview', preview?.(patch))});
  const menu=button(name,()=>{
    const choices=([['outerShdw','阴影','Shadow'],['reflection','倒影','Reflection'],['glow','发光','Glow'],
      ['softEdge','柔化边缘','Soft edges']] as const).filter(([kind])=>!text||kind!=='softEdge');
    tools.app.popups.menu(menu,[
      {label:tools.label(['清除效果','Clear effects']),...change({effect:{kind:'clear'},...(!text?{rotation3d:'none'}:{})})},
      ...choices.map(([kind,zh,en])=>({label:tools.label([zh,en]),run:()=>edit({effect:{kind}}),
        children:[...[3,6,12].map(amount=>({label:amount+' px',...change({effect:{kind,amount,color:'#255E91'}})})),
          {label:tools.label(['更多设置…','More settings…']),run:()=>tools.app.form(menu,[
            {id:'amount',type:'number',label:tools.label(['半径或距离','Radius or distance']),value:'8'},
            ...(kind==='glow'||kind==='outerShdw'?[{id:'color',type:'color',label:tools.label(['颜色','Color']),value:'#266687'}]:[]),
          ],v=>edit({effect:{kind,color:v.color,amount:Number(v.amount)}}))}]})),
      {label:tools.label(['三维旋转','3D rotation']),run:()=>{},children:([
        ['none','无旋转'],['isometricTopUp','等轴测上方'],['perspectiveLeft','透视向左'],['perspectiveRight','透视向右'],['obliqueTopLeft','斜轴测左上']
      ] as const).map(([rotation3d,cn])=>({label:tools.label([cn,rotation3d]),...change({rotation3d})}))},
    ]);
  },'sparkles','office-action');
  menu.append(element('span','office-action-label',name));menu.disabled=disabled;
  menu.setAttribute('aria-haspopup','menu');
  if(picture){menu.dataset.officeCommand=name;menu.dataset.officeCommandId='Picture effects'}
  return menu;
}
const swatches=['#121212','#ffffff','#525252','#e44739','#c96918','#eabb08','#4b955c','#20989b','#4876c9','#824eae','#ec8c99','#7191aa'];
export function objectPaint(tools:OfficeTools,run:Fields,outline:boolean,disabled:boolean,edit:Edit,file:SheetWorkbench['file']){
  const l=(zh:string,en:string)=>tools.label([zh,en]);
  return tools.action(outline?['文字轮廓','Text outline']:['文字填充','Text fill'],outline?'pen-line':'paint-bucket',anchor=>{
    const panel=element('div','menu form-popover sheet-letter-paint');
    const colors=element('div','sheet-letter-colors');
    const selected=stringValue(outline?run.outline:run.color)||'#204680';
    const color=input(l('更多颜色','More colors'),selected,'color');
    const end=input(l('第二颜色','Second color'),'#f2c64c','color');
    const size=input(l('粗细 (pt)','Width (pt)'),String(Number(run.outlineWidth??2)*.75),'number');
    size.min='0.075';size.max='37.5';size.step='any';
    const style=element('select');
    const type=outline?l('虚线','Dash'):l('填充类型','Fill type');
    style.setAttribute('aria-label',type);
    const entries:readonly [string,string][]=outline?[['solid','实线'],['dash','虚线'],['dot','点线'],['lgDash','长划线'],['dashDot','点划线']]:
      [['solid','纯色'],['gradient','渐变'],['pattern','图案'],['image','图片'],['tile','纹理']];
    for(const [v,name] of entries)style.append(new Option(l(name,v),v));
    if(outline)style.value=stringValue(run.outlineDash)||'solid';
    const angle=input(l('角度','Angle'),'90','number');
    angle.min='0';angle.max='359';
    const pattern=element('select');
    for(const [v,cn] of [['ltDnDiag','下斜线'],['ltUpDiag','上斜线'],['diagCross','斜网格'],['smGrid','小网格'],['pct50','半色调'],['wave','波纹']] as const)
      pattern.append(new Option(l(cn,v),v));
    const gradient=field(angle.placeholder,angle),secondary=field(end.placeholder,end),hatch=field(l('图案','Pattern'),pattern);
    const sample=element('div','sheet-letter-sample',stringValue(run.text).slice(0,24)||'Abc');
    const finish=(v:Fields)=>{tools.app.popups.close();edit(v)};
    const more=button(l('更多设置','More settings'),()=>details.open=!details.open);
    const details=element('details');
    const apply=button(l('确定','OK'),()=>{
      if(outline&&size.reportValidity())finish({outline:{width:Number(size.value)/.75,dash:style.value,color:color.value}});
      if(outline)return;
      if(style.value==='solid')return finish({color:color.value});
      if(style.value==='image'||style.value==='tile'){
        tools.app.popups.close();
        file(['选择本机图片','Choose a local picture'],anchor,['jpg','jpeg','png','gif'],async f=>{
          edit({paint:{kind:'image',tile:style.value==='tile',mimeType:f.mime,dataBase64:f.base64}});
        });
        return;
      }
      if(angle.reportValidity())finish({paint:{kind:style.value,color:color.value,end:end.value,angle:Number(angle.value),pattern:pattern.value}});
    },undefined,'primary-button');
    function update(){
      secondary.hidden=!['gradient','pattern'].includes(style.value);
      gradient.hidden=style.value!=='gradient';hatch.hidden=style.value!=='pattern';
      sample.style.color=outline?stringValue(run.color)||'#888':color.value;
      if(outline)sample.style.webkitTextStroke=Number(size.value)+'pt '+color.value;
      apply.textContent=['image','tile'].includes(style.value)?l('选择本机图片…','Choose picture…'):l('确定','OK');
    }
    for(const hex of swatches){
      const b=button(hex,()=>{color.value=hex;update()});b.style.backgroundColor=hex;b.replaceChildren();colors.append(b);
    }
    const dropper=window.EyeDropper;
    const pick=button(l('取色器','Eyedropper'),()=>tools.app.act(async()=>{
      if(!dropper)return;
      try{color.value=(await new dropper().open()).sRGBHex;update()}catch(e){if(!(e instanceof DOMException&&e.name==='AbortError'))throw e}
    }),'pipette');
    pick.disabled=!dropper;
    const no=button(outline?l('无轮廓','No outline'):l('无填充','No fill'),()=>finish(outline?{outline:null}:{color:'none'}));
    const footer=element('div','actions');
    footer.append(no,button(tools.app.tr('cancel'),()=>tools.app.popups.close()),apply);
    details.append(element('summary','',l('颜色值','Color value')),field(color.placeholder,color),pick);
    details.open=true;
    panel.append(colors,field(type,style),...(outline?[field(size.placeholder,size)]:[secondary,gradient,hatch]),more,details,sample,footer);
    // A selected shape can refresh the ribbon while the colour dialog is open.
    panel.oninput=update;update();tools.app.popups.open(anchor.getBoundingClientRect(),panel);
  },{disabled});
}
