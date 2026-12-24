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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { DrawingNode as Node } from '../ast/drawingExtensions.js';

const dgm14='http://schemas.microsoft.com/office/drawing/2010/diagram';
const numbering='http://schemas.microsoft.com/office/drawing/2016/11/diagram';
const style='http://schemas.microsoft.com/office/drawing/2016/12/diagram';
const children=(node:Node|undefined,ns:string,name?:string):Node[]=>node ? childOoxmlElements(node,ns,name) as Node[] : [];
const attr=(node:Node|undefined,name:string):string|undefined=>node && getOoxmlAttribute(node,'',name);
const flag=(value?:string)=>value==='true'||value==='1';
const single=(nodes:Node[])=>nodes.length===1 ? nodes[0] : undefined;
const optional=(node:Node|undefined,key:string,field=key)=>{
  const value=attr(node,key);
  return value===undefined ? {} : {[field]:value};
};

export function diagramExtensions(owner:Node, readColor:(node:Node)=>string|undefined) {
  const ns=owner.name.namespaceUri;
  const a=ns!==OOXML_NAMESPACE.diagram ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const entries=children(owner,ns,'extLst').flatMap(list=>children(list,a,'ext'));
  if (!entries.length) return;
  const marker=(uri:string,name:string,id?:string)=>single(entries.flatMap(ext=>{
    const key=attr(ext,'uri')?.replace(/^\{|\}$/gu,'').toUpperCase();
    return key && (!id||id===key) ? children(ext,uri,name) : [];
  }));
  const identity=marker(dgm14,'cNvPr','E40237B7-FDA0-4F09-8148-C483321AD2D9');
  const recolor=marker(dgm14,'recolorImg','C62137D5-CB1D-491B-B009-E17868A290BF');
  const auto=marker(numbering,'autoBuNodeInfoLst');
  const styles=marker(style,'lstStyle'), format=marker(style,'spPr');
  if (!identity&&!recolor&&!auto&&!styles&&!format) return;
  const autoNumber=children(auto,numbering,'autoBuNodeInfo').flatMap(info=>{
    const level=Number(attr(info,'lvl')),transition=attr(info,'ptType');
    const props=single(children(info,numbering,'buPr')),bullet=single(children(props,a));
    if (!Number.isSafeInteger(level)||level<0||level>0xffffffff||!transition||!['parTrans','sibTrans'].includes(transition)
        || !bullet || !['buNone','buAutoNum','buChar','buBlip'].includes(bullet.name.localName)) return [];
    return [Object.freeze({level,transition,bullet:bullet.name.localName,...optional(props,'prefix'),
      leadZeros:flag(attr(props,'leadZeros')),...optional(bullet,'type'),...optional(bullet,'startAt'),...optional(bullet,'char')})];
  });
  const paragraph=(node?:Node)=>{
    const run=single(children(node,a,'defRPr'));
    return {...optional(node,'algn'),...optional(node,'marL'),...optional(node,'indent'),...optional(run,'sz'),
      ...optional(run,'b'),...optional(run,'i')};
  };
  const defaults=paragraph(single(children(styles,a,'defPPr')));
  const listStyle=children(styles,a).flatMap(node=>{
    const digit=/^lvl([1-9])pPr$/u.exec(node.name.localName)?.[1];
    return !digit ? [] : [Object.freeze({level:Number(digit)-1,...defaults,...paragraph(node)})];
  });
  const fill=single(children(format,a,'solidFill'));
  const color=single(children(fill,a));
  return Object.freeze({
    ...(identity ? {identity:Object.freeze({id:attr(identity,'id'),name:attr(identity,'name'),...optional(identity,'descr')})} : {}),
    ...(recolor ? {recolorImages:flag(attr(recolor,'val'))} : {}),
    ...(auto ? {autoNumber:Object.freeze(autoNumber)} : {}),
    ...(styles ? {defaultStyle:Object.freeze(defaults),listStyle:Object.freeze(listStyle)} : {}),
    ...(format ? {shapeStyle:Object.freeze({...optional(format,'bwMode'),...(color ? {fill:readColor(color)} : {}),
      children:Object.freeze(children(format,a).map(item=>item.name.localName))})} : {}),
  });
}

// The image references belong to the cached presentation points, not their
// current position in the semantic list. Never modify the shared image bytes.
export function diagramTints(data:Node, colors:Node|undefined, readColor:(node:Node)=>string|undefined) {
  const ns=data.name.namespaceUri;
  const palette=new Map(children(colors,ns,'styleLbl').map(label=>[attr(label,'name'),single(children(label,ns,'fillClrLst'))]));
  const tints=new Map<string,string>();
  for (const point of children(single(children(data,ns,'ptLst')),ns,'pt')) {
    const id=attr(point,'modelId'),props=single(children(point,ns,'prSet'));
    const list=palette.get(attr(props,'presStyleLbl'));
    const choices=list?.children.filter(el=>el.kind==='element')??[];
    const index=Number(attr(props,'presStyleIdx')??0);
    if (!id||!Number.isSafeInteger(index)||index<0||!choices.length) continue;
    const selected=choices[index%choices.length],color=selected && readColor(selected);
    if (color && /^#[a-f0-9]{6}$/iu.test(color)) tints.set(id,color);
  }
  return tints;
}
