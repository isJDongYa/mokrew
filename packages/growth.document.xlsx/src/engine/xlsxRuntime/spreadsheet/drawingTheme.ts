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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { drawingThemeColor } from './theme.js';

type Element = { kind:'element'; name:{namespaceUri:string;localName:string}; children:{kind:string;value?:string}[] };
type Typeface = {latin:string;eastAsian:string;complexScript:string;scripts:Record<string,string>};
export type DrawingTheme = {model: {colors:Readonly<Record<string,{rgb:string}>>;fonts: {major:Typeface;minor:Typeface};partPath:string};
  matrix?:Element; fontScheme?:boolean};
const namespaces=new Set(['http://schemas.openxmlformats.org/drawingml/2006/main','http://purl.oclc.org/ooxml/drawingml/main']);
const elements=(owner?:Element):Element[]=>owner?(childOoxmlElements(owner,undefined,undefined) as Element[]).filter(c=>namespaces.has(c.name.namespaceUri)):[];
const child=(owner:Element|undefined,key:string)=>elements(owner).find(n=>n.name.localName===key);
const attr=(owner:Element|undefined,key:string):string|undefined=>getOoxmlAttribute(owner,'',key);
const number=(owner:Element|undefined,key:string,fallback:number)=>Number(attr(owner,key)??fallback);
const flag=(node:Element|undefined,key:string,fallback=false)=>['true','1','on'].includes(attr(node,key)??String(fallback));
const paintNames=new Set(['solidFill','gradFill','pattFill','blipFill','grpFill','noFill']);
const fill=(owner?:Element)=>elements(owner).find(n=>paintNames.has(n.name.localName));
const end=(node?:Element)=>node&&({type:attr(node,'type')??'none',width:attr(node,'w')??'med',length:attr(node,'len')??'med'});
const percentage=(raw?:string)=>raw?.endsWith('%')?Number(raw.slice(0,-1))*1000:Number(raw??0);

// Keep explicit source attributes separate from the effective defaults. In
// particular a Transitional bodyPr does not declare defaults for rot or spcFirstLastPara.
export function textBodyStyle(body?:Element){
  if(!body)return;
  const strict=body.name.namespaceUri==='http://purl.oclc.org/ooxml/drawingml/main';
  const values={
    vertOverflow:attr(body,'vertOverflow')??'overflow',horzOverflow:attr(body,'horzOverflow')??'overflow',
    vert:attr(body,'vert')??'horz',wrap:attr(body,'wrap')??'square',anchor:attr(body,'anchor')??'t',
    lIns:number(body,'lIns',91440),tIns:number(body,'tIns',45720),rIns:number(body,'rIns',91440),bIns:number(body,'bIns',45720),
    numCol:number(body,'numCol',1),spcCol:number(body,'spcCol',0),
    rtlCol:flag(body,'rtlCol'),fromWordArt:flag(body,'fromWordArt'),anchorCtr:flag(body,'anchorCtr'),
    forceAA:flag(body,'forceAA'),upright:flag(body,'upright'),compatLnSpc:flag(body,'compatLnSpc'),
    ...(strict||attr(body,'rot')!==undefined?{rot:number(body,'rot',0)}:{}),
    ...(strict||attr(body,'spcFirstLastPara')!==undefined?{spcFirstLastPara:flag(body,'spcFirstLastPara')}:{})
  };
  return values;
}

function typeface(theme:DrawingTheme|undefined,ref:string|undefined){
  if(!ref||ref==='none')return;
  const token=/^\+(mj|mn)-(lt|ea|cs)$/u.exec(ref);
  if(!token&&ref!=='major'&&ref!=='minor')return ref;
  const family=token?(token[1]==='mj'?'major':'minor'):ref==='major'?'major':'minor';
  const font=theme?.fontScheme?theme.model.fonts[family]:undefined;
  return token?.[2]==='ea'?font?.eastAsian||font?.scripts.Hans:token?.[2]==='cs'?font?.complexScript:font?.latin||undefined;
}

export function resolveShapeStyle(properties:Element|undefined,style:Element|undefined,theme?:DrawingTheme) {
  const missing=new Set<string>();
  const color=(parent?:Element,placeholder?:ReturnType<typeof drawingThemeColor>)=>{
    const value=drawingThemeColor(parent as OoxmlXmlElement,theme?.model,placeholder);
    if(value?.unresolved)missing.add(value.unresolved);
    return value;
  };
  function ref(key:string){
    const node=child(style,key);
    if(!node)return;
    if(!theme)missing.add('theme');
    return {idx:attr(node,'idx'),color:color(node)};
  }
  const references={fill:ref('fillRef'),line:ref('lnRef'),effect:ref('effectRef'),font:ref('fontRef')};
  function matrix(key:string,value?:string){
    const index=Number(value);
    if(!Number.isSafeInteger(index)||index<1||index===1000&&key==='fillStyleLst')return;
    const background=key==='fillStyleLst'&&index>1000;
    const group=background?'bgFillStyleLst':key;
    const entry=elements(child(theme?.matrix,group))[index-(background?1001:1)];
    if(!entry&&theme)missing.add(group);
    return entry;
  }
  const direct=fill(properties);
  const paint=direct??matrix('fillStyleLst',references.fill?.idx);
  const placeholder=direct?undefined:references.fill?.color;
  const inlineLine=child(properties,'ln'),baseLine=matrix('lnStyleLst',references.line?.idx);
  const directStroke=fill(inlineLine),line=directStroke??fill(baseLine);
  const lineAttribute=(key:string)=>attr(inlineLine,key)??attr(baseLine,key);
  const part=(key:string)=>child(inlineLine,key)??child(baseLine,key);
  const strokeColor=line?.name.localName==='solidFill'?color(line,directStroke?undefined:references.line?.color):undefined;
  const stops=elements(child(paint,'gsLst')).filter(n=>n.name.localName==='gs').map(n=>({
    position:percentage(attr(n,'pos')),color:color(n,placeholder)}));
  const path=child(paint,'path'),linear=child(paint,'lin');
  const fillColor=paint?.name.localName==='solidFill'?color(paint,placeholder):stops[0]?.color;
  const localEffects=child(properties,'effectLst')??child(properties,'effectDag');
  const effectSource=localEffects??child(matrix('effectStyleLst',references.effect?.idx),'effectLst');
  const effects=elements(effectSource).map(n=>{
    const kind=n.name.localName;
    const tint=color(n,localEffects?undefined:references.effect?.color);
    return {kind,amount:number(n,['outerShdw','innerShdw','reflection'].includes(kind)?'dist':'rad',38100)/9525,
      ...(tint?.rgb&&{color:tint.rgb,opacity:tint.opacity}),angle:number(n,'dir',0)/60000,blur:number(n,'blurRad',0)/9525};
  });
  const family=typeface(theme,references.font?.idx);
  if(theme&&references.font&&references.font.idx!=='none'&&!family)missing.add('font');
  const fmt={
    themePart:theme?.model.partPath,references,
    fill:paint&&{kind:paint.name.localName,source:direct?'local':'theme',color:fillColor,
      ...(stops.length&&{stops}),...(linear&&{angle:number(linear,'ang',0)/60000,scaled:flag(linear,'scaled',true)}),
      ...(path&&{path:attr(path,'path')??'shape'})},
    line:(inlineLine||baseLine)&&{source:inlineLine?'local':'theme',kind:line?.name.localName,color:strokeColor,
      width:lineAttribute('w')===undefined?undefined:Number(lineAttribute('w'))/9525,
      alignment:lineAttribute('algn')??'ctr',dash:attr(part('prstDash'),'val'),
      head:end(part('headEnd')),tail:end(part('tailEnd'))},
    effects,fontFamily:family,missing:[] as string[],
  };
  function run(properties?:Element,defaults?:Element){
    const font=attr(child(properties,'latin'),'typeface')??attr(child(defaults,'latin'),'typeface')??references.font?.idx;
    const fontFamily=typeface(theme,font);
    if(font&&font!=='none'&&!fontFamily)missing.add(theme?'font':'theme');
    const local=fill(properties)??fill(defaults);
    const tint=local?color(local):references.font?.color;
    return {fontFamily,color:tint?.rgb,opacity:tint?.opacity,noProof:flag(properties,'noProof',flag(defaults,'noProof'))};
  }
  return {fmt,run,finish(){fmt.missing=[...missing];return fmt}};
}
