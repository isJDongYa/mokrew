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
import { optionalField } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns, childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { diagramColor, paint } from './wordDiagramDrawing.js';

type Xml = NonNullable<Parameters<typeof paint>[0]>;
type Palette = Record<string,string>;
type Shadow = { blur:number; distance:number; direction:number; color:string };
const main = new Set<string>([ns.drawingml,ns.strictDrawingml]);
const kids=(node?:Xml):Xml[]=>node?childOoxmlElements(node,undefined,undefined):[];
const children=(parent:Xml|undefined,key:string)=>kids(parent).filter(n=>main.has(n.name.namespaceUri)&&n.name.localName===key);
const child=(parent:Xml|undefined,key:string)=>children(parent,key)[0];
const attr=(node:Xml|undefined,key:string):string|undefined=>getOoxmlAttribute(node,undefined,key);
const number=(source:string|undefined,max:number)=>{
  if(source===undefined||!/^\d+$/u.test(source))return;
  const n=Number(source);
  if(Number.isSafeInteger(n)&&n<=max)return n;
  return undefined;
};
function shadow(effects:Xml|undefined,palette:Palette):Shadow|undefined {
  const outer=child(effects,'outerShdw');
  if(!outer)return;
  const color=diagramColor(kids(outer).find(e=>main.has(e.name.namespaceUri)),palette);
  if(!color)return;
  return {color,blur:number(attr(outer,'blurRad'),2147483647)??0,
    distance:number(attr(outer,'dist'),2147483647)??0,direction:number(attr(outer,'dir'),21599999)??0};
}

export function readThemeFormats(scheme:Xml,palette:Palette) {
  const paintOf=(host:Xml)=>{
    const spec=child(host,'solidFill');
    // A placeholder's actual color belongs to the individual style reference.
    if(attr(child(spec,'schemeClr'),'val')==='phClr')return;
    return paint(host,palette);
  };
  const lines=children(child(scheme,'lnStyleLst'),'ln').slice(0,256).map(ln=>({
    width:number(attr(ln,'w'),20116800),color:paintOf(ln),
  }));
  const shadows=children(child(scheme,'effectStyleLst'),'effectStyle').slice(0,256).map(s=>shadow(child(s,'effectLst'),palette));
  return {name:attr(scheme,'name'),lines,shadows};
}
export type ThemeFormats=ReturnType<typeof readThemeFormats>;

export function shapeStyleReferences(shape:Xml|undefined,properties:Xml|undefined,palette:Palette={},formats?:ThemeFormats) {
  const style=kids(shape).find(n=>n.name.localName==='style'&&n.name.namespaceUri===shape?.name.namespaceUri);
  const reference=(key:string)=>{
    const node=child(style,key);
    const index=number(attr(node,'idx'),256)??0;
    return {index,color:index?diagramColor(kids(node).find(n=>main.has(n.name.namespaceUri)),palette):undefined};
  };
  const fill=reference('fillRef'),line=reference('lnRef'),effects=reference('effectRef');
  const inherited=formats?.lines[line.index-1];
  const own=child(properties,'effectLst');
  const outer=own?shadow(own,palette):child(properties,'effectDag')?undefined:formats?.shadows[effects.index-1];
  return {...optionalField('fill', fill.color),...optionalField('stroke',inherited?.color??line.color),...optionalField('strokeWidth',inherited?.width),
    ...(effects.index&&!own&&!child(properties,'effectDag')?{themeEffectIndex:effects.index}:{}),
    ...(outer?{outerShadow:outer}:{})};
}
