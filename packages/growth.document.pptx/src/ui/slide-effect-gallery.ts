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
import type { SlideCommand } from './slide-command.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { formatSlideTextSelection, type SlideTextOffsets } from './slide-inline-text.js';
import { mountSlideTextScene, paintSlideTextEffects } from './slide-text-effects.js';
import { mountPptxDrawingShapeEffects } from './pptx-picture-shape-effects.js';
import { mountPptxDrawing3d } from './pptx-drawing-3d.js';
import { slideWordArt } from './slide-word-art.js';

type Option = {label:Caption; type:string; settings:Fields};
type Group = {title:Caption; choices:Option[]};
const option=(type:string,label:Caption,settings:Fields):Option=>({type,label,settings});
const shadow=(label:Caption,type:string,direction:number,distance:number,radius:number)=>
  option(type,label,{direction,distance,radius,color:'#152747',opacity:65});
const reflect=(label:Caption,distance:number,opacity:number,extent:number)=>
  option('reflection',label,{radius:.5,distance,opacity,extent});
const glow=(label:Caption,color:string,radius:number)=>option('glow',label,{radius,color,opacity:80});
const rotate=(label:Caption,perspective:boolean,x:number,y:number)=>option('rotation',label,
  {camera:perspective?'perspectiveFront':'orthographicFront',x,y,z:0,fieldOfView:45});

function groups(text:boolean):Group[] {
  const common:Group[]=[
    {title:['阴影','Shadow'],choices:[
      shadow(['右下外阴影','Outside bottom right'],'outerShdw',45,5,4),
      shadow(['左上外阴影','Outside top left'],'outerShdw',225,8,3),
      shadow(['上侧内阴影','Inside top'],'innerShdw',90,3,3),
      shadow(['右侧内阴影','Inside right'],'innerShdw',180,4,2),
    ]},
    {title:['倒影','Reflection'],choices:[
      reflect(['紧贴半倒影','Tight half'],0,65,50),reflect(['间隔浅倒影','Offset faint'],4,38,35),reflect(['完整倒影','Full'],8,75,96),
    ]},
    {title:['发光','Glow'],choices:[
      glow(['蓝色小光晕','Small blue'],'#157FCE',4),glow(['琥珀色光晕','Amber'],'#ED8E16',8),glow(['紫色大光晕','Large purple'],'#9644CE',14),
    ]},
  ];
  if (!text) common.push({title:['柔化边缘','Soft edges'],choices:[1,3,6,10].map(radius=>
    option('softEdge',[radius+' 磅',radius+' pt'],{radius}))});
  common.push({title:['三维旋转','3D rotation'],choices:[
    rotate(['正交左转','Orthographic left'],false,0,28),rotate(['正交上倾','Orthographic above'],false,26,0),
    rotate(['左上透视','Perspective above left'],true,22,32),rotate(['右侧透视','Perspective right'],true,0,-38),
  ]});
  if (text) common.push({title:['转换','Transform'],choices:[
    option('warp',['无转换','None'],{preset:'textNoShape'}),
    option('warp',['跟随上弧','Arch up'],{preset:'textArchUp'}),
    option('warp',['跟随下弧','Arch down'],{preset:'textArchDown'}),
    option('warp',['波浪弯曲','Wave'],{preset:'textWave1'}),
    option('warp',['鼓起弯曲','Inflate'],{preset:'textInflate'}),
  ]});
  return common;
}

function appearance({type,settings}:Option) {
  if (type==='reflection') return {...settings,type,startOpacity:settings.opacity,endPosition:settings.extent,scaleY:-100,fadeDirection:90};
  return {...settings,type,transparency:100-numeric(settings.opacity)};
}
function rotation(settings:Fields) {
  return {preset:settings.camera,latitude:settings.x,longitude:settings.y,revolution:settings.z,
    fieldOfView:settings.fieldOfView,zoom:100};
}
function modified(shape:Fields,text:boolean,choice:Option,range?:SlideTextOffsets) {
  const {type,settings}=choice;
  if (!text) {
    if (type==='rotation') {
      const source=object(shape.appearance3d),scene=object(source.scene);
      const {preset,fieldOfView,zoom,...angles}=rotation(settings);
      return {...shape,appearance3d:{...source,scene:{...scene,camera:{preset,fieldOfView,zoom,rotation:angles}}}};
    }
    return {...shape,effects:[...records(shape.effects).filter(row=>row.type!==type),appearance(choice)]};
  }
  const body=object(shape.textBody);
  if (type==='warp' || type==='rotation') {
    const properties={...object(body.properties),[type==='warp'?'textWarp':'textRotation3d']:settings};
    return {...shape,textBody:{...body,properties}};
  }
  const paragraphs=records(body.paragraphs);
  const prepare = formatSlideTextSelection(paragraphs,{previewEffect:true},range);
  const styled=prepare.map(paragraph=>({...paragraph,runs:records(paragraph.runs).map(run=>{
    if(!run.previewEffect) return run;
    const current=records(run.textEffects ?? object(paragraph.defaultRunProperties).textEffects);
    return {...run,textEffects:[...current.filter(row=>row.type!==type),appearance(choice)]};
  })}));
  return {...shape,textBody:{...body,paragraphs:styled}};
}

function thumbnail(text:boolean,choice:Option) {
  const sample=element('span','pptx-effect-sample');
  const bounds={width:44*12700,height:26*12700};
  const points=(n:number)=>n+'px';
  if (text) {
    const glyph=element('span','pptx-effect-letter','Aa');
    if (choice.type==='warp') {
      const warp=slideWordArt({text:'Aa'},{textWarp:choice.settings},
        [{text:'Aa',runs:[{text:'Aa',fontSize:18,bold:true}]}],bounds,()=>'Arial','#1685AD',async()=>'',()=>{});
      sample.append(warp??glyph);
    } else if (choice.type==='rotation') {
      mountSlideTextScene(sample,glyph,{textRotation3d:choice.settings},26,points);
    } else {
      paintSlideTextEffects(glyph,{textEffects:[appearance(choice)],fontSize:20},points);
      sample.append(glyph);
    }
  } else {
    const ns='http://www.w3.org/2000/svg';
    const svg=document.createElementNS(ns,'svg');
    svg.setAttribute('viewBox','0 0 44 26');
    const box=document.createElementNS(ns,'rect');
    box.setAttribute('width','44');box.setAttribute('height','26');box.setAttribute('fill','#2184B2');box.setAttribute('rx','4');
    svg.append(document.createElementNS(ns,'defs'),box);
    sample.append(svg);
    if(choice.type==='rotation') mountPptxDrawing3d(sample,svg,modified({bounds},false,choice),points);
    else mountPptxDrawingShapeEffects(sample,svg,[appearance(choice)],bounds,points);
  }
  return sample;
}

export function effectGallery(tools:OfficeTools<SlideCommand>,shape:Fields, text:boolean, range:SlideTextOffsets|undefined,
  edit:(kind:string,fields:Fields)=>SlideCommand|undefined, format:(style:Fields)=>SlideCommand|undefined,
  preview:(candidate:Fields)=>void|(()=>void)) {
  const title:Caption=text?['文字效果预设','Text effect presets']:['形状效果预设','Shape effect presets'];
  const plan=({type,settings}:Option)=>{
    if(type==='rotation' && object(shape.locks).noRot) return;
    if(text) {
      if(type==='warp' || type==='rotation') {
        return edit('setTextBoxProperties',{properties:{[type==='warp'?'textWarp':'textRotation3d']:settings}});
      }
      return format({textEffect:{kind:type,settings}});
    }
    if(type==='rotation') return edit('setObject3d',{aspect:'rotation',settings:rotation(settings)});
    if(shape.canEditShapeEffects===true) return edit('setShapeEffect',{effect:type,settings});
    return undefined;
  };
  const trigger=tools.action(title,'sparkles',anchor=>{
    const panel=element('div','menu pptx-effect-presets');
    const tabs=element('div','pptx-effect-categories');
    const choices=element('div','pptx-effect-choices');
    panel.setAttribute('role','dialog');panel.setAttribute('aria-label',tools.label(title));
    tabs.setAttribute('role','tablist');tabs.setAttribute('aria-orientation','vertical');
    choices.setAttribute('role','tabpanel');
    let undo:void|(()=>void),active:HTMLButtonElement|undefined;
    const clear=()=>{undo?.();undo=undefined};
    for (const group of groups(text)) {
      const label=tools.label(group.title);
      const tab=button(label,()=>show(),undefined,'pptx-effect-tab');
      tab.setAttribute('role','tab');
      tabs.append(tab);
      function show() {
        if(active===tab) return;
        clear();
        active?.setAttribute('aria-selected','false');
        active=tab;tab.setAttribute('aria-selected','true');
        choices.replaceChildren();choices.setAttribute('aria-label',label);
        for(const choice of group.choices) {
          const command=plan(choice);
          const label=tools.label(choice.label);
          const tile=button(label,()=>{
            clear();tools.app.popups.close();
            if(command) tools.app.act(()=>tools.dispatch(command));
          },undefined,'pptx-effect-tile');
          tile.disabled=!command;
          tile.dataset.slideEffect=choice.type;
          tile.replaceChildren(thumbnail(text,choice),element('span','',label));
          const start=()=>{
            clear();
            if(command) undo=preview(modified(shape,text,choice,range));
          };
          tile.addEventListener('pointerenter',start);tile.addEventListener('pointerleave',clear);
          tile.addEventListener('focus',()=>{if(tile.matches(':focus-visible'))start()});
          tile.addEventListener('blur',clear);
          choices.append(tile);
        }
      }
      tab.addEventListener('pointerenter',show);tab.addEventListener('focus',show);
      if(!active) show();
    }
    panel.append(tabs,choices);
    tools.app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',clear);
  },{compact:true,disabled:Boolean(object(shape.locks).noSelect)});
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
}
