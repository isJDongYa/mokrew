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
import { omitUndefined, object, numeric, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import { flag, openWordSettings, opt, unit, wordLauncher } from './word-settings.js';

const washed=(style:Fields)=>style.brightness===70&&style.contrast===-70;

function pictureFilter(style:Fields) {
  const filters: string[]=[];
  if(style.threshold!=null) {
    // Shift the chosen luminance cut-off to .5 before the hard contrast step.
    const threshold=numeric(style.threshold)/100;
    filters.push('grayscale(1)',threshold>=.5?'brightness('+(.5/threshold)+')':
      'invert(1) brightness('+(.5/(1-threshold))+') invert(1)','contrast(65536)');
  } else if(style.grayscale) filters.push('grayscale(1)');
  const brightness=numeric(style.brightness)/100;
  if(!washed(style)&&style.contrast) filters.push('contrast('+(1+numeric(style.contrast)/100)+')');
  if(brightness>0) filters.push('invert(1) brightness('+(1-brightness)+') invert(1)');
  else if(brightness<0) filters.push('brightness('+(1+brightness)+')');
  return filters.join(' ');
}

export function paintPictureStyle(surface:HTMLElement,style:Fields) {
  const width=numeric(style.borderWidth), image=surface.querySelector('img');
  if (image) {
    image.style.opacity=style.transparency ? String((100-numeric(style.transparency))/100) : '';
    image.style.filter=pictureFilter(style);
  }
  const css=surface.style;
  css.border=width>0?width+'pt solid #'+stringValue(style.borderColor):'';
  css.boxSizing='border-box';
  const effects: string[]=[];
  if (style.effect==='shadow'||style.effect==='both') {
    const rotation=style.rotateShadow===false?Number(css.transform.match(/rotate\(([-.0-9]+)deg/)?.[1]??0):0;
    const angle=(numeric(style.shadowAngle??45)-rotation)*Math.PI/180;
    const d=numeric(style.shadowDistance??Math.sqrt(18));
    effects.push('drop-shadow('+d*Math.cos(angle)+'pt '+d*Math.sin(angle)+'pt '+numeric(style.shadowBlur??4)/2+'pt rgb(0 0 0 / 35%))');
  }
  if (style.effect==='glow'||style.effect==='both') {
    effects.push('drop-shadow(0 0 '+numeric(style.glowRadius??6)/2+'pt #'+stringValue(style.glowColor??'6495ED')+'A6)');
  }
  css.filter=effects.join(' ');
  surface.toggleAttribute('data-word-reflection',style.reflection!=null);
  css.setProperty('-webkit-box-reflect',style.reflection==null?'':'below '+numeric(style.reflection)+'pt '+
    'linear-gradient(to top,rgb(0 0 0 / '+numeric(style.reflectionOpacity??45)+'%),transparent '+numeric(style.reflectionLength??55)+'%)');
  const soft=numeric(style.softEdge);
  const stops='transparent,#000 '+soft+'pt,#000 calc(100% - '+soft+'pt),transparent';
  css.maskImage=soft?'linear-gradient(to bottom,'+stops+'),linear-gradient(to right,'+stops+')':'';
  css.maskComposite=soft?'intersect':'';
}

// Project the picture, its hit area and its controls together. The in-plane
// rotation stays on the inner surface so it can still be edited separately.
export function pictureCamera(picture:Fields) {
  const lens=object(object(picture.pictureStyle).camera);
  if (!lens.preset) return '';
  const distance=2*Math.max(numeric(picture.width),numeric(picture.height));
  return (lens.preset==='perspectiveFront'?'perspective('+distance+'pt) ':'')+
    'rotateX('+numeric(lens.latitude)+'deg) rotateY('+numeric(lens.longitude)+'deg) rotateZ('+numeric(lens.revolution)+'deg)';
}

export function pictureStyleMenus(tools:OfficeTools,picture:Fields,readOnly:boolean,transparent?:()=>void) {
  const style=object(picture.pictureStyle);
  const option=(caption:Caption,changes:Fields,checked?:boolean):MenuAction=>omitUndefined({
    ...tools.item(caption,readOnly?undefined:{kind:'word.setImageProperties',drawingId:picture.drawingId,pictureStyle:changes}),checked,
  });
  const branch=(caption:Caption,children:MenuAction[]):MenuAction=>({label:tools.label(caption),run:()=>{},children});
  const wash=washed(style),tone=wash?{brightness:0,contrast:0}:{};
  const color=tools.menu(['图片颜色','Picture color'],'palette',readOnly?[]:[
    option(['自动','Automatic'],{grayscale:false,...tone},!wash&&!style.grayscale&&style.threshold==null),
    option(['灰度','Grayscale'],{grayscale:true,...tone},!wash&&!!style.grayscale),
    option(['黑白','Black and white'],{threshold:50,...tone},!wash&&style.threshold!=null),
    option(['冲蚀','Washout'],{brightness:70,contrast:-70,grayscale:false},wash),
    {label:tools.label(['设置透明色','Set transparent color']),disabled:!transparent,run:()=>transparent?.(),separated:true},
  ]);
  const line=tools.menu(['图片边框','Picture border'],'square',readOnly?[]:[
    option(['无边框','No border'],{borderWidth:0},!style.borderWidth),
    branch(['线条颜色','Line color'],([
      ['黑色','Black','000000'],['蓝色','Blue','3277BF'],['红色','Red','B3261E'],['绿色','Green','218653'],['白色','White','FFFFFF'],
    ] as const).map(([zh,en,borderColor])=>option([zh,en],{borderColor,borderWidth:style.borderWidth||1},style.borderColor===borderColor))),
    branch(['粗细','Weight'],[.5,1,1.5,2,3,4.5,6].map(borderWidth=>option([borderWidth+' 磅',borderWidth+' pt'],
      {borderWidth,borderColor:style.borderColor||'40576A'},style.borderWidth===borderWidth))),
    {label:tools.label(['其他线条…','More lines…']),run:()=>openWordPictureStyle(tools,picture,line)},
  ]);
  const camera=object(style.camera);
  const effects=tools.menu(['图片效果','Picture effects'],'sparkles',readOnly?[]:[
    branch(['阴影','Shadow'],[
      option(['无阴影','No shadow'],{effect:'none',preserveGlow:true},style.shadowAngle==null),
      ...([['右下','Bottom right',45],['左下','Bottom left',135],['左上','Top left',225],['右上','Top right',315]] as const)
        .map(([zh,en,shadowAngle])=>option([zh,en],{effect:'shadow',shadowAngle,rotateShadow:true,preserveGlow:true},style.shadowAngle===shadowAngle)),
    ]),
    branch(['倒影','Reflection'],[option(['无倒影','No reflection'],{reflection:null},style.reflection==null),
      ...[0,4,8].map(reflection=>option(['下方 '+reflection+' 磅','Below '+reflection+' pt'],{reflection},style.reflection===reflection))]),
    branch(['发光','Glow'],[
      option(['无发光','No glow'],{effect:'none',preserveShadow:true},style.glowRadius==null),
      ...([['蓝色','Blue','3277BF'],['橙色','Orange','E78224']] as const).flatMap(([zh,en,glowColor])=>
        [6,12,18].map(glowRadius=>option([zh+' '+glowRadius+' 磅',en+' '+glowRadius+' pt'],{effect:'glow',glowColor,glowRadius,preserveShadow:true},
          style.glowColor===glowColor&&style.glowRadius===glowRadius))),
    ]),
    branch(['柔化边缘','Soft edges'],[option(['无柔化边缘','No soft edges'],{softEdge:0},!style.softEdge),
      ...[1,2.5,5,10,25].map(softEdge=>option([softEdge+' 磅',softEdge+' pt'],{softEdge},style.softEdge===softEdge))]),
    branch(['三维旋转','3-D rotation'],[
      option(['无旋转','No rotation'],{camera:null},!camera.preset),
      ...([['平行','Parallel','orthographicFront'],['透视','Perspective','perspectiveFront']] as const)
        .flatMap(([zh,en,preset])=>[-30,30,45].map(longitude=>option([zh+' '+longitude+'°',en+' '+longitude+'°'],
          {camera:{preset,longitude}},camera.preset===preset&&camera.longitude===longitude))),
    ]),
    {label:tools.label(['更多设置…','More settings…']),separated:true,run:()=>openWordPictureStyle(tools,picture,effects,true)},
  ]);
  const launcher=wordLauncher(tools,['图片样式设置','Picture style settings'],
    anchor=>openWordPictureStyle(tools,picture,anchor),!readOnly&&!!picture.inParagraph);
  return {color,line,effects,launcher};
}

const title=['图片样式','Picture style'] as const;
export function pictureStyleTool(tools:OfficeTools,picture:Fields,readOnly:boolean) {
  return tools.action(title,'paintbrush',anchor=>openWordPictureStyle(tools,picture,anchor),{disabled:readOnly||!picture.inParagraph});
}

export function openWordPictureStyle(tools:OfficeTools,picture:Fields,anchor:HTMLElement,effects=false) {
  const original=object(picture.pictureStyle);
  const id=stringValue(picture.drawingId);
  const pane=anchor.closest('.document-pane')??document;
  const frame=pane.querySelector<HTMLElement>('[data-word-picture="'+CSS.escape(id)+'"][data-selected] .word-picture-surface');
  const preview=frame?.cloneNode(true);
  const style=(d:Record<string,string>)=>({borderWidth:Number(d.borderWidth),borderColor:(d.borderColor ?? '').slice(1).toUpperCase(),effect:d.effect,
    shadowAngle:Number(d.shadowAngle),shadowBlur:Number(d.shadowBlur),shadowDistance:Number(d.shadowDistance),rotateShadow:d.rotateShadow==='true',
    glowRadius:Number(d.glowRadius),glowColor:(d.glowColor ?? '').slice(1).toUpperCase(),softEdge:Number(d.softEdge),
    reflection:d.reflect==='true'?Number(d.reflection):null,reflectionLength:Number(d.reflectionLength),reflectionOpacity:Number(d.reflectionOpacity),
    threshold:d.grayscale==='true'?undefined:original.threshold,
    grayscale:d.grayscale==='true',brightness:Number(d.brightness),contrast:Number(d.contrast),transparency:Number(d.transparency)});
  openWordSettings(tools,anchor,title,[
    {name:['填充与线条','Fill and line'],fields:[
      unit('borderWidth',['边框宽度（磅）','Border width (pt)'],numeric(original.borderWidth),0,96),
      {key:'borderColor',title:['边框颜色','Border color'],value:'#'+(original.borderColor||'40576A'),type:'color'},
    ]},
    {name:['效果','Effects'],initial:effects,fields:[
      ...(original.camera?[{key:'orientation',title:['三维旋转','3-D rotation'] as const,
        value:tools.label(object(original.camera).preset==='perspectiveFront'?['透视','Perspective']:['平行','Parallel'])+' '+
          stringValue(object(original.camera).longitude)+'°',disabled:()=>true}]:[]),
      {key:'effect',title:['效果','Effect'],value:original.effect??'none',options:opt(['none','无','None'],['shadow','外阴影','Outer shadow'],['glow','发光','Glow'],['both','阴影和发光','Shadow and glow'])},
      {...unit('shadowAngle',['阴影方向（°）','Direction (°)'],original.shadowAngle??45,0,359.999),visible:d=>d.effect==='shadow'||d.effect==='both'},
      {...unit('shadowDistance',['阴影距离（磅）','Distance (pt)'],original.shadowDistance??4,0,96),visible:d=>d.effect==='shadow'||d.effect==='both'},
      {...unit('shadowBlur',['阴影模糊（磅）','Blur (pt)'],original.shadowBlur??4,0,96),visible:d=>d.effect==='shadow'||d.effect==='both'},
      {...flag('rotateShadow',['阴影随图片旋转','Rotate shadow with picture'],original.rotateShadow!==false),visible:d=>d.effect==='shadow'||d.effect==='both'},
      {...unit('glowRadius',['发光半径（磅）','Glow radius (pt)'],original.glowRadius??6,0,96),visible:d=>d.effect==='glow'||d.effect==='both'},
      {key:'glowColor',title:['发光颜色','Glow color'],type:'color',value:'#'+(original.glowColor||'6495ED'),visible:d=>d.effect==='glow'||d.effect==='both'},
      unit('softEdge',['柔化边缘（磅）','Soft edges (pt)'],numeric(original.softEdge),0,96),
      flag('reflect',['下方倒影','Reflection below'],original.reflection!=null),
      {...unit('reflection',['倒影距离（磅）','Reflection distance (pt)'],original.reflection??4,0,96),visible:d=>d.reflect==='true'},
      {...unit('reflectionLength',['倒影长度（%）','Reflection length (%)'],original.reflectionLength??55,0,100),visible:d=>d.reflect==='true'},
      {...unit('reflectionOpacity',['倒影不透明度（%）','Reflection opacity (%)'],original.reflectionOpacity??45,0,100),visible:d=>d.reflect==='true'},
    ]},
    {name:['图片','Picture'],fields:[
      {...unit('transparency',['透明度（%）','Transparency (%)'],numeric(original.transparency),0,100),step:.001},
      flag('grayscale',['灰度','Grayscale'],!!original.grayscale),
      unit('brightness',['亮度（%）','Brightness (%)'],numeric(original.brightness),-100,100),
      unit('contrast',['对比度（%）','Contrast (%)'],numeric(original.contrast),-100,100),
    ]},
  ],(d,dirty)=>{
    if (!dirty.size) return;
    if (dirty.has('borderColor')&&!Number(d.borderWidth)) throw new Error(tools.label(['请先指定边框宽度','Set a border width first']));
    if (dirty.has('borderColor')||dirty.has('borderWidth')) {dirty.add('borderColor');dirty.add('borderWidth')}
    if (dirty.has('brightness')||dirty.has('contrast')) {dirty.add('brightness');dirty.add('contrast')}
    for(const keys of [['effect','shadowAngle','shadowDistance','shadowBlur','rotateShadow','glowRadius','glowColor'],
      ['reflect','reflection','reflectionLength','reflectionOpacity']])
      if(keys.some(key=>dirty.has(key))) for(const key of keys) dirty.add(key);
    return {kind:'word.setImageProperties',drawingId:id,pictureStyle:Object.fromEntries(Object.entries(style(d)).filter(([key])=>dirty.has(key)))};
  },(node,d)=>{
    if (!(preview instanceof HTMLElement)) return;
    Object.assign(preview.style,{display:'block',position:'relative',inset:'auto',margin:'6px auto',height:'90px',
      aspectRatio:numeric(picture.width)+'/'+numeric(picture.height),maxWidth:'90%'});
    node.replaceChildren(preview);
    paintPictureStyle(preview,style(d));
    if (frame) paintPictureStyle(frame,style(d));
  },()=>{if(frame?.isConnected) paintPictureStyle(frame,original)});
}
