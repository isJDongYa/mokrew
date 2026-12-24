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
import { pptxEffectPresets,pptxNumericLabel,pptxNumberEffect } from '@mokrew/pptx-shared/pptx-timeline';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import { effectCaption, recentAnimationKeys, rememberAnimation } from './slide-animation-pane.js';
import { motionPresetPath,motionPresets,type MotionSample } from './slide-motion-presets.js';
import type { MotionDrawing } from './slide-motion-path.js';
import { stringValue, itemAt, records, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

function thumbnail(motion:MotionSample) {
  const svg=<K extends keyof SVGElementTagNameMap>(name:K,attributes:Record<string,string>)=>{
    const node=document.createElementNS('http://www.w3.org/2000/svg',name);
    for(const [key,value] of Object.entries(attributes))node.setAttribute(key,value);
    return node;
  };
  const xs=motion.points.map(p=>p[0]),ys=motion.points.map(p=>p[1]);
  const x=(Math.max(...xs)+Math.min(...xs))/2;
  const y=(Math.max(...ys)+Math.min(...ys))/2;
  const canvas=svg('svg',{viewBox:'-17 -17 34 34','aria-hidden':'true'});
  const points=motion.points.map(([a,b])=>[(a-x)*24,(b-y)*24] as const);
  const trace='M '+points.map(([a,b])=>a+' '+b).join(' L ')+(motion.closed?' Z':'');
  canvas.append(svg('path',{d:trace,stroke:'currentColor',fill:'none','stroke-width':'1.2'}));
  const [sx,sy]=itemAt(points, 0);
  const [ex,ey]=itemAt(points, points.length - 1);
  const [px,py]=itemAt(points, points.length - 2);
  canvas.append(svg('circle',{cx:String(sx),cy:String(sy),r:'2.7',fill:'#219849'}),
    svg('path',{d:'M0 0 L-5 -2.6 L-5 2.6 Z',fill:'#de4545',
      transform:'translate('+ex+' '+ey+') rotate('+Math.atan2(ey-py,ex-px)*180/Math.PI+')'}));
  return canvas;
}

const groupNames:readonly Caption[]=[['基本型','Basic'],['细微型','Subtle'],['温和型','Moderate'],['华丽型','Exciting']];
type Card={group?:number;id:string;label:Caption;tone:string;motion?:MotionSample;drawing?:MotionDrawing;disabled?:boolean};
export function animationGallery(tools:OfficeTools<SlideCommand>,slide:Fields|undefined,shapeId:string,width:number,height:number,
  preview:(effect:Fields)=>void,current:()=>Fields,draw:(drawing:MotionDrawing,id:string)=>void,outline:boolean,text:string) {
  const local=tools.label.bind(tools);
  const title:Caption=['效果库','Animation gallery'];
  const trigger=tools.action(title,'chevron-down',anchor=>{
    const panel=element('div','menu office-anim-gallery');
    panel.setAttribute('aria-label',local(title));
    const close=tools.app.popups.dialog(anchor.getBoundingClientRect(),panel,()=>{
      if(anchor.isConnected&&document.activeElement===document.body)anchor.focus({preventScroll:true});
    });
    const initial=records(slide?.animations);
    const effects:Card[]=[pptxNumberEffect,...pptxEffectPresets].map(entry=>({
      id:entry.key,label:effectCaption(entry),tone:entry.presetClass,group:entry.group,
      disabled:entry.key==='count-up'?!pptxNumericLabel(text):entry.textOnly === true && !text.trim(),
    }));
    const paths:Card[]=motionPresets.map(motion=>({id:'path-'+motion.id,label:motion.label,tone:'path',motion}));
    const drawing=(drawing:MotionDrawing,label:Caption):Card=>({id:'draw-'+drawing,label,drawing,tone:'draw',
      disabled:drawing==='outline'&&!outline});
    function select(card:Card) {
      close();
      if(card.drawing) {draw(card.drawing,shapeId);return}
      tools.app.act(async()=>{
        const preset=card.motion?'motion-path':card.id;
        const params=card.motion?{motionPath:motionPresetPath(card.motion,width,height),durationMs:2000}:{};
        await tools.dispatch({kind:'presentation.addAnimation',slideId:stringValue(slide?.id),shapeId,preset,trigger:'onClick',...params});
        rememberAnimation(tools.app,card.id);
        const latest=current();
        const added=records(latest.animations).findLast(item=>item.targetShapeId===shapeId&&item.preset===preset&&
          !initial.some(old=>old.id===item.id));
        if(added&&latest.id===slide?.id)preview(added);
      });
    }
    const group=(caption:Caption,cards:Card[],key:string)=>{
      if(!cards.length)return;
      const name=local(caption);
      const section=element('section');
      section.dataset.effectGroup=key;
      const grid=element('div','office-anim-tiles');
      grid.setAttribute('role','group');
      grid.setAttribute('aria-label',name);
      const expand=cards.length>7;
      const heading=button(name,()=>{if(expand)expanded(heading.ariaExpanded!=='true')},undefined,'office-anim-heading');
      heading.replaceChildren(name);
      if(!expand)heading.tabIndex=-1;
      function expanded(value:boolean) {
        heading.ariaExpanded=String(value);
        heading.replaceChildren(name,icon(value?'chevron-up':'chevron-down'));
        grid.classList.toggle('office-anim-short',!value);
      }
      if(expand)expanded(false);
      let prior:number|undefined;
      for(const card of cards) {
        if(expand&&card.group!==undefined&&card.group!==prior){
          prior=card.group;
          grid.append(element('strong','office-anim-category',local(itemAt(groupNames, prior))));
        }
        const label=local(card.label);
        const node=button(label,()=>select(card),undefined,'office-anim-tile');
        node.dataset.animationKey=card.id;
        node.dataset.tone=card.tone;
        node.title=label;
        node.disabled=!!card.disabled;
        node.replaceChildren(card.motion?thumbnail(card.motion):icon(card.drawing?'pen-line':'star'),element('span','',label));
        grid.append(node);
      }
      section.append(expand?heading:element('strong','office-anim-heading',name),grid);
      panel.append(section);
    };
    group(['最近使用','Recently used'],recentAnimationKeys(tools.app).flatMap(id=>[...effects,...paths].filter(c=>c.id===id)),'recent');
    for(const [id,label] of [['entr',['进入','Entrance']],['emph',['强调','Emphasis']],['exit',['退出','Exit']]] as const) {
      group(label,effects.filter(card=>card.tone===id),id);
    }
    group(['动作路径 · 基本','Motion paths · Basic'],paths.filter(card=>card.motion?.group==='basic'),'basic');
    group(['动作路径 · 直线和曲线','Motion paths · Lines and curves'],paths.filter(card=>card.motion?.group==='lines'),'lines');
    group(['动作路径 · 特殊','Motion paths · Special'],paths.filter(card=>card.motion?.group==='special'),'special');
    group(['绘制自定义路径','Draw custom path'],[
      drawing('line',['直线','Line']),drawing('curve',['曲线','Curve']),drawing('polygon',['任意多边形','Freeform']),
      drawing('freehand',['自由曲线','Scribble']),drawing('outline',['沿自选图形轮廓','Follow shape outline']),
    ],'draw');
    panel.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({preventScroll:true});
  },{disabled:!shapeId,compact:true});
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
}
