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
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordRibbonCommand, WordTools } from './word-tools.js';
import { predefinedWordPageBorder } from './word-page-art-borders.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { itemAt, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { changes, flag, openWordSettings, opt, unit, type Field, type Values } from './word-settings.js';

const sides = ['top','left','bottom','right'] as const;
const titles = {top:['上','Top'],left:['左','Left'],bottom:['下','Bottom'],right:['右','Right']} as const;
const textGaps = {top:1,left:4,bottom:1,right:4};
const widths = [.25,.5,.75,1,1.5,2.25,3,4.5,6];
const lineTypes = opt(['single','实线','Solid'],['double','双线','Double'],['dashed','虚线','Dashed'],
  ['dotted','点线','Dotted'],['thick','粗线','Thick']);
const styles = opt(['none','无','None'],['box','方框','Box'],['custom','自定义','Custom']);
const colorValue=(value:unknown,fallback='#000000')=>{
  const color=stringValue(value).replace(/^#/u,'');
  return /^[\da-f]{6}$/iu.test(color)?'#'+color:fallback;
};

function strokeFields(prefix:string,edges:Fields,enabled:boolean) {
  const active=sides.filter(side=>edges[side] && !['nil','none'].includes(stringValue(object(edges[side]).style)));
  const first=object(edges[active[0]??'top']);
  const name=(key:string)=>prefix+key;
  const mode=active.length===4?'box':active.length?'custom':'none';
  const fields:Field[]=[
    {key:name('mode'),title:['设置','Setting'],value:mode,options:styles,link:d=>{
      const setting=d[name('mode')];
      return setting==='custom'?{}:Object.fromEntries(sides.map(side=>[name(side),String(setting==='box')]));
    }},
    {key:name('style'),title:['线型','Style'],value:first.style??'single',options:lineTypes},
    {key:name('color'),title:['颜色','Color'],type:'color',value:colorValue(first.resolvedColor??first.color)},
    {key:name('width'),title:['宽度','Width'],value:first.size??.5,options:widths.map(w=>[String(w),[w+' 磅',w+' pt']])},
    ...sides.map(side=>({
      ...flag(name(side),titles[side],active.includes(side)),link:(d:Values)=>{
        const count=sides.filter(s=>d[name(s)]==='true').length;
        return {[name('mode')]:count===4?'box':count?'custom':'none'};
      },
    })),
  ];
  if(!enabled)for(const field of fields)field.disabled=()=>true;
  return fields;
}

export function openWordBorders(tools:WordTools,owner:HTMLElement,sections:Fields[],sectionId:string,layout:Fields,
  paragraph:Fields,format?: (data:Fields)=>WordRibbonCommand|undefined,flags:Fields={}) {
  const page=object(layout.pageBorders),edges=object(page.edges);
  const shade=object(paragraph.shading);
  const paragraphScope=(key:string):Field=>({key,title:['应用于','Apply to'],options:opt(['paragraph','当前段落','Current paragraph']),
    value:'paragraph',disabled:()=>true});
  const shading:Field[]=[
    paragraphScope('shadingScope'),
    {key:'pattern',title:['图案','Pattern'],value:shade.pattern??'clear',options:opt(['clear','纯色背景','Clear'],
      ['pct25','25% 网点','25%'],['pct50','50% 网点','50%'],['diagStripe','斜线','Diagonal stripes'],['nil','无底纹','No shading'])},
    {key:'fill',title:['填充','Fill'],value:colorValue(shade.fill,'#ffffff'),type:'color'},
    {key:'ink',title:['图案色','Pattern color'],value:colorValue(shade.color),type:'color'},
  ];
  if(!format)for(const field of shading)field.disabled=()=>true;
  const offset=page.offsetFrom??'text';
  const firstEdge=object(edges[sides.find(side=>edges[side])??'top']);
  const sourceArt=predefinedWordPageBorder(stringValue(firstEdge.style),'top')?stringValue(firstEdge.style):'';
  const artStyles=opt(['','无','None'],['stars','星星','Stars'],['apples','苹果','Apples'],['hearts','心形','Hearts'],
    ['snowflakes','雪花','Snowflakes'],['mapleLeaf','枫叶','Maple leaf'],['chainLink','链条','Chain link'],
    ['classicalWave','波浪','Classical wave'],['flowersDaisies','雏菊','Daisies'],['checkered','棋盘格','Checkered'],
    ['basicBlackDots','圆点','Dots'],['doubleDiamonds','菱形','Double diamonds'],['trees','树木','Trees']);
  if(sourceArt&&!artStyles.some(([value])=>value===sourceArt))artStyles.push([sourceArt,[sourceArt,sourceArt]]);
  const options:Field[]=[
    ...sides.map(side=>({...unit('gap'+side,titles[side],object(edges[side]).space??(offset==='page'?24:textGaps[side]),0,31),step:1})),
    {key:'offset',title:['度量依据','Measure from'],value:offset,options:opt(['text','文字','Text'],['page','页边','Page edge']),
      link:d=>Object.fromEntries(sides.map(s=>['gap'+s,String(d.offset==='page'?24:textGaps[s])]))},
    flag('front',['总在前面显示','Always display in front'],page.zOrder!=='back'),
    flag('surroundHeader',['环绕页眉','Surround header'],!flags.bordersDoNotSurroundHeader,d=>d.offset==='page'),
    flag('surroundFooter',['环绕页脚','Surround footer'],!flags.bordersDoNotSurroundFooter,d=>d.offset==='page'),
    flag('alignEdges',['对齐段落和表格边界','Align paragraph and table edges'],!!flags.alignBordersAndEdges,d=>d.offset==='page'),
  ];
  const display=page.display==='firstPage'||page.display==='notFirstPage'?page.display:
    sections.length>1&&Object.keys(edges).length?'section':'all';
  openWordSettings(tools,owner,['边框和底纹','Borders and shading'],[
    {name:['边框','Borders'],fields:[paragraphScope('paragraphScope'),...strokeFields('p',object(paragraph.borders),!!format)]},
    {name:['页面边框','Page border'],initial:true,fields:[
      ...strokeFields('b',edges,true).map(f=>['bstyle','bwidth','bcolor'].includes(f.key)?
        {...f,disabled:(d:Values)=>!!d.art,...(sourceArt&&f.key==='bstyle'?{value:'single'}:{}),...(sourceArt&&f.key==='bwidth'?{value:.5}:{})}:f),
      {key:'art',title:['艺术型','Art'],options:artStyles,value:sourceArt,
        link:(d):Values=>d.art&&d.bmode==='none'?{bmode:'box',btop:'true',bleft:'true',bright:'true',bbottom:'true'}:{}},
      {...unit('artSize',['艺术边框宽度（磅）','Art width (pt)'],sourceArt?firstEdge.sizeValue:12,1,31),step:1,visible:d=>!!d.art},
      {key:'scope',title:['应用于','Apply to'],value:display,options:opt(['all','整篇文档','Whole document'],
        ['section','本节','This section'],['firstPage','本节 - 只有首页','This section – first page only'],
        ['notFirstPage','本节 - 除首页外所有页','This section – all except first page'])},
    ],options:{name:['选项…','Options…'],fields:options}},
    {name:['底纹','Shading'],fields:shading},
  ],(d,dirty)=>{
    const commands: WordDocumentEditCommand[]=[];
    const changed=(prefix:string)=>[...dirty].some(key=>key.startsWith(prefix));
    // Only touch edited sides, retaining heterogeneous source widths, colors and unrecognized edge metadata.
    const paint=(prefix:string,source:Fields,all:boolean)=>{
      const result:Fields={};
      for(const side of sides){
        const key=prefix+side;
        const previous=object(source[side]);
        const has=!!source[side] && !['nil','none'].includes(stringValue(previous.style));
        if(d[key]!=='true'){
          if(all||dirty.has(key))result[side]=prefix==='b'?null:{style:'nil'};
          continue;
        }
        if (prefix==='b' && d.art) {
          result[side]={style:d.art,size:Number(d.artSize),space:Number(d['gap'+side]),color:d.bcolor};
          continue;
        }
        if(!all&&!dirty.has(key)&&!dirty.has('gap'+side)&&!['style','color','width'].some(f=>dirty.has(prefix+f)))continue;
        const prop=(field:string,original:unknown)=>has&&!(prefix==='b'&&dirty.has('art'))&&!dirty.has(prefix+field)&&original!==undefined?original:d[prefix+field];
        result[side]={style:prop('style',previous.style),size:Number(prop('width',previous.size)),
          color:colorValue(prop('color',previous.color)),space:prefix==='b'?Number(d['gap'+side]):Number(previous.space??2)};
      }
      return result;
    };
    const pageFlags:Fields={};
    if (dirty.has('surroundHeader')) pageFlags.bordersDoNotSurroundHeader=d.surroundHeader!=='true';
    if (dirty.has('surroundFooter')) pageFlags.bordersDoNotSurroundFooter=d.surroundFooter!=='true';
    if (dirty.has('alignEdges')) pageFlags.alignBordersAndEdges=d.alignEdges==='true';
    if (Object.keys(pageFlags).length) commands.push({kind:'word.setSectionLayout',sectionId,...pageFlags});
    if(changed('b')||changed('art')||changed('gap')||dirty.has('offset')||dirty.has('front')||dirty.has('scope')){
      const entire=d.scope==='all';
      const targets=entire?sections:sections.filter(s=>s.id===sectionId);
      const patch=paint('b',edges,(entire&&sections.length>1)||dirty.has('art')||dirty.has('front')||dirty.has('scope')||dirty.has('offset'));
      const clear=d.bmode==='none';
      for(const section of targets){
        if(clear && !object(section.pageLayout).pageBorders)continue;
        if(!clear&&!Object.keys(patch).length)continue;
        commands.push({kind:'word.setSectionPageBorders',sectionId:stringValue(section.id),borders:clear?null:{
          display:entire||d.scope==='section'?'allPages':stringValue(d.scope),offsetFrom:stringValue(d.offset),zOrder:d.front==='true'?'front':'back',edges:patch,
        }});
      }
    }
    const props:Fields={};
    const paragraphPatch=paint('p',object(paragraph.borders),false);
    if(Object.keys(paragraphPatch).length)props.borders=paragraphPatch;
    if(shading.some(field=>dirty.has(field.key)))props.shading=d.pattern==='nil'?{pattern:'nil'}:{pattern:d.pattern,fill:d.fill,color:d.ink};
    const change=Object.keys(props).length?format?.(props):undefined;
    if(change?.kind==='word.setTypingFormat'||change?.kind==='word.insertLineBreak')return change;
    if(change?.kind==='document.batch')commands.push(...change.commands);
    else if(change)commands.push(change);
    return commands.length?changes(commands):undefined;
  },(node,d)=>preview(tools,node,d));
}

function preview(tools:WordTools,node:HTMLElement,values:Values,surface?:string,shading=false) {
  const form=node.closest('form');
  if(!form)return;
  const current=Array.from(form.querySelectorAll('.word-settings-tabs [role=tab]')).findIndex(
    tab=>tab.getAttribute('aria-selected')==='true');
  const prefix=surface??(current===1?'b':'p');
  const fill=surface?shading:current===2;
  if(!node.childElementCount) {
    node.classList.add('word-border-preview');
    const sample=element('div','word-border-sample',tools.label(['示例文字','Sample text']));
    node.append(sample);
    for(const side of sides){
      const name:Caption=[titles[side][0]+'边框',titles[side][1]+' border'];
      const control=button(tools.label(name),()=>{
        const field=form.elements.namedItem(node.dataset.prefix+side);
        if(field instanceof HTMLInputElement)field.click();
      });
      control.dataset.side=side;
      control.textContent=tools.label(name);
      node.append(control);
    }
  }
  node.dataset.prefix=prefix;
  const sample=node.firstElementChild;
  if(!(sample instanceof HTMLElement))return;
  sample.style.backgroundColor=fill&&values.pattern!=='nil'?(values.fill ?? ''):'';
  sample.dataset.surface=prefix;
  sample.style.width=surface==='text'?'fit-content':'';
  sample.style.color=sample.style.backgroundColor?'#222':'';
  const art=!surface&&current===1&&values.art?values.art:'';
  sample.style.backgroundImage=art?sides.filter(side=>values['b'+side]==='true').map(side=>
    'url("'+predefinedWordPageBorder(art,side)+'")').join(','):'';
  const activeSides=sides.filter(side=>values['b'+side]==='true');
  sample.style.backgroundPosition=art?activeSides.map(s=>s+' center').join(','):'';
  sample.style.backgroundRepeat=art?activeSides.map(s=>s==='left'||s==='right'?'repeat-y':'repeat-x').join(','):'';
  sample.style.backgroundSize=art?activeSides.map(()=>Math.min(24,Number(values.artSize))+'px').join(','):'';
  for(const side of sides){
    const control=node.querySelector<HTMLButtonElement>('[data-side='+side+']');
    if(!control)continue;
    control.hidden=fill||surface==='text';
    const input=form.elements.namedItem(prefix+side);
    control.disabled=!(input instanceof HTMLInputElement) || input.disabled;
    const enabled=values[prefix+side]==='true';
    control.setAttribute('aria-pressed',String(enabled));
    const style=values[prefix+'style'];
    const stroke=style==='thick'||style==='single'?'solid':style;
    const width=Math.max(style==='double'?3:1,Number(values[prefix+'width'])*(style==='thick'?3:2));
    sample.style.setProperty('border-'+side,enabled&&art?'1px solid transparent':enabled?width+'px '+stroke+' '+values[prefix+'color']:'1px dashed #bbc1c6');
  }
}

export type SurfaceTarget = {
  id:'paragraph'|'text'|'table'|'cell';name:Caption;source:Fields;apply:(patch:Fields)=>WordRibbonCommand|undefined;
};

// Retain one independent draft per target. A scope change is a view operation,
// so confirming a different target cannot commit stale edges from the old one.
export function openWordSurfaceBorders(tools:WordTools,owner:HTMLElement,targets:SurfaceTarget[],
  initial:SurfaceTarget['id'],restore?:()=>void) {
  if(!targets.length)return;
  const scope=targets.some(t=>t.id===initial)?initial:itemAt(targets, 0).id;
  const picker=(key:string,other:string):Field=>({key,title:['应用于','Apply to'],value:scope,
    options:targets.map(t=>[t.id,t.name] as const),link:d=>({[other]:d[key] ?? ''})});
  const controls:Field[]=[picker('surface','shadeSurface')],fills:Field[]=[picker('shadeSurface','surface')];
  for(const {id,source} of targets){
    const visible=(d:Values)=>d.surface===id;
    for (const spec of strokeFields(id,object(source.borders),true)){
      const key=spec.key.slice(id.length);
      if(id==='text'&&key==='mode')spec.options=styles.filter(([value])=>value!=='custom');
      controls.push({...spec,visible:d=>visible(d)&&!(id==='text'&&spec.type==='check')});
    }
    const shade=object(source.shading);
    fills.push({key:id+'pattern',title:['图案','Pattern'],options:opt(['nil','无底纹','None'],['clear','纯色背景','Clear'],
      ['pct25','25% 网点','25%'],['pct50','50% 网点','50%']),value:shade.pattern??'nil',visible},
      {key:id+'fill',title:['填充','Fill'],type:'color',value:colorValue(shade.fill,'#ffffff'),visible,
        link:d=>({[id+'pattern']:d[id+'pattern']==='nil'?'clear':d[id+'pattern'] ?? ''})},
      {key:id+'ink',title:['图案色','Pattern color'],type:'color',value:colorValue(shade.color),visible});
  }
  openWordSettings(tools,owner,['边框和底纹','Borders and shading'],[
    {name:['边框','Borders'],fields:controls},{name:['底纹','Shading'],fields:fills},
  ],(draft,dirty)=>{
    const target=targets.find(t=>t.id===draft.surface);
    if(!target)return;
    const id=target.id,props:Fields={},borders:Fields={},was=object(target.source.borders);
    const edited=(name:string)=>dirty.has(id+name);
    const whole=edited('mode')&&draft[id+'mode']!=='custom';
    for(const side of sides){
      const old=object(was[side]),on=draft[id+side]==='true';
      if(!whole&&!edited(side)&&!(on&&['style','width','color'].some(edited)))continue;
      borders[side]=on?{style:edited('style')||!old.style||['nil','none'].includes(String(old.style))?draft[id+'style']:old.style,
        size:Number(edited('width')?draft[id+'width']:old.size??draft[id+'width']),
        color:edited('color')?draft[id+'color']:colorValue(old.color,draft[id+'color']),
        space:Number(old.space??2)}:{style:'nil'};
    }
    if(Object.keys(borders).length)props.borders=borders;
    if(['fill','pattern','ink'].some(edited))props.shading=draft[id+'pattern']==='nil'?{pattern:'nil'}:
      {pattern:draft[id+'pattern'],fill:draft[id+'fill'],color:draft[id+'ink']};
    if(Object.keys(props).length)return target.apply(props);
    return undefined;
  },(node,d)=>{
    const id=d.surface;
    const current=Number(node.closest('form')?.querySelectorAll('.word-settings-tabs [role=tab]')[1]?.ariaSelected==='true');
    preview(tools,node,{...d,fill:d[id+'fill'] ?? '',pattern:d[id+'pattern'] ?? ''},id,!!current);
  },restore);
}
