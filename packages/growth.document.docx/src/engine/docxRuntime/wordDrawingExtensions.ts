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
import { itemAt } from '@mokrew/contracts/field-values';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import type {NativeElement as Element} from './ast/wordNodes.js';
import {modelNamespace,modelTiming} from './wordModel3d.js';
import {drawingKeywords} from './wordDrawingTypes.js';

import type { Flag, Part, Member, Extension } from './ast/drawingExtensions.js';
type Target = {extension:Extension; parent:Element; node:Element};
const tags = {
  isCanvas:'{42C33886-CC25-47F2-ACA8-312CCD89CECE}',
  shadowObscured:'{53640926-AAD7-44D8-BBD7-CCE9431645EC}',
};
const a14=ns.drawing2010;
const children=(node?:Element)=>node?.children.filter((n):n is Element=>n.kind==='element')??[];
const is=(n:Element,uri:string,name:string)=>n.name.namespaceUri===uri && n.name.localName===name;
function one(parent:Element|undefined,uri:string,name:string) {
  const found=children(parent).filter(n=>is(n,uri,name));
  if(found.length===1)return found[0];
  return undefined;
}
const value=(n:Element,key:string):string|undefined=>getOoxmlAttribute(n,'',key);
const clean=(n:Element,allowed:string[])=>n.attributes.every(({name})=>
  name.namespaceUri==='http://www.w3.org/2000/xmlns/' || name.namespaceUri==='' && allowed.includes(name.localName)) &&
  !n.children.some(c=>c.kind==='text' && c.value.trim());

// MS-ODRAWXML 2.3.1.10 and 2.3.1.12. Neither the local name alone nor
// an extension URI on an unrelated parent identifies one of these flags.
function flag(parent:Element|undefined,uri:string,kind:Flag):Target[] {
  const list=one(parent,uri,'extLst');
  if(!list)return [];
  const carriers=children(list).filter(n=>is(n,uri,'ext') && value(n,'uri')?.toUpperCase()===tags[kind]);
  const node=carriers[0],marker=one(node,a14,kind);
  if(!node||carriers.length!==1||!marker||children(node).length!==1||children(marker).length ||
      !clean(marker,['val']) || !clean(node,['uri']))return [];
  const raw=value(marker,'val')?.trim()??(kind==='shadowObscured'?'false':'');
  if(!['true','false','1','0'].includes(raw))return [];
  return [{parent:list,node,extension:{kind,value:raw==='true'||raw==='1'}}];
}

export function gvmlRelationship(rel?:{type:string;targetMode?:string}) {
  return rel?.targetMode==='Internal' && rel.type==='http://schemas.openxmlformats.org/officeDocument/2006/customXml';
}

// A GVML content part is a direct group member. In particular it cannot
// borrow the relationship of a nested graphic or a Word ink fallback.
function validTransform(transform:Element) {
  let index=-1;
  for(const n of children(transform)){
    const name=n.name.localName;
    const ordinal=['off','ext'].indexOf(name);
    if(ordinal<=index||![ns.drawingml,ns.strictDrawingml].some(uri=>uri===n.name.namespaceUri)||children(n).length)return false;
    const extent=name==='ext';
    for(const key of extent?['cx','cy']:['x','y']){
      const v=value(n,key)?.trim();
      if(!v || !/^[+-]?\d+$/u.test(v) || Number(v) < (extent?0:-27273042329600) || Number(v)>27273042316900)return false;
    }
    index=ordinal;
  }
  return true;
}

export function gvmlPart(node:Element):Part|undefined {
  if(!is(node,a14,'contentPart'))return;
  const relationshipId=getOoxmlAttribute(node,ns.relationshipAttributes,'id');
  const bwMode=value(node,'bwMode');
  if(!relationshipId || bwMode!==undefined && !drawingKeywords.get('BlackWhiteMode')?.has(bwMode))return;
  let cursor=-1,name:string|undefined;
  for(const child of children(node)){
    const index=['nvContentPartPr','xfrm','extLst'].indexOf(child.name.localName);
    if(index<=cursor||child.name.namespaceUri!==a14)return;
    cursor=index;
    if(index===0){
      const [id,locks,...extra]=children(child);
      if(!id||!is(id,a14,'cNvPr')||!/^\d+$/u.test(value(id,'id')??'')||value(id,'name')===undefined||
         Number(value(id,'id'))>4294967295||locks&&!is(locks,a14,'cNvContentPartPr')||extra.length)return;
      name=value(id,'name');
    }else if(index===1 && !validTransform(child))return;
  }
  return {kind:'contentPart',relationshipId,...(bwMode?{bwMode}:{}),...(name?{name}:{})};
}

const sketch='http://schemas.microsoft.com/office/drawing/2018/sketchyshapes';
const classification='http://schemas.microsoft.com/office/drawing/2020/classificationShape';
const hyperlink='http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor';
const uint=(raw:string)=>/^(?:[+]?\d+|-0+)$/u.test(raw.trim()) && Number(raw)<=4294967295;

function sketchProperties(root:Element,uri:string):Pick<Member,'value'|'preset'|'sd'|'seed'>|undefined {
  const sd=value(root,'sd');
  if (!clean(root,['sd']) || sd!==undefined && !uint(sd)) return;
  const result:Pick<Member,'value'|'preset'|'sd'|'seed'>=sd!==undefined?{sd}:{};
  let rank=-1;
  for (const item of children(root)) {
    if (is(item,uri,'prstGeom') && rank<0) {
      const preset=value(item,'prst'), list=children(item);
      if (!preset || !drawingKeywords.get('ShapeType')?.has(preset) || !clean(item,['prst']) ||
         list.length && (list.length!==1 || !is(itemAt(list, 0),uri,'avLst') || !clean(itemAt(list, 0),[]) || children(list[0]).length)) return;
      result.preset=preset;
      rank=0;
    } else if (is(item,sketch,'type') && rank<1) {
      const [choice,...more]=children(item);
      if (!clean(item,[]) || more.length || choice && (choice.name.namespaceUri!==sketch ||
         !['lineSketchNone','lineSketchCurved','lineSketchFreehand','lineSketchScribble'].includes(choice.name.localName) ||
         !clean(choice,[]) || children(choice).length)) return;
      if (choice) result.value=choice.name.localName;
      rank=1;
    } else if (is(item,sketch,'seed') && rank<2) {
      const text=item.children.map(n=>n.kind==='text'?n.value:'').join('');
      if (children(item).length || !uint(text) || item.attributes.some(a=>a.name.namespaceUri!==ns.xmlns)) return;
      result.seed=text;
      rank=2;
    } else return;
  }
  return result;
}

// Expose only individually addressable, direct members. An unknown child
// may have its own resources, so its carrier stays intact.
function memberProperties(root:Element,uri:string):Target[] {
  const result:Target[]=[];
  const seen=new Set<number>(),repeated=new Set<number>();
  const many=(parent:Element|undefined,tag:string)=>children(parent).filter(n=>is(n,uri,tag));
  for (const shape of many(root,'sp')) {
    const props=one(shape,uri,'nvSpPr');
    const named=one(props,uri,'cNvPr'), locks=one(one(props,uri,'cNvSpPr'),uri,'spLocks');
    const memberId=named && value(named,'id');
    if (!memberId || !uint(memberId)) continue;
    if (seen.has(Number(memberId))) repeated.add(Number(memberId));
    seen.add(Number(memberId));
    if (locks && ['true','1'].includes(value(locks,'noSelect')?.trim()??'')) continue;
    const entries:Target[]=[];
    const scan=(host:Element|undefined,nsName:string,kind:Member['kind'])=>{
      const parent=one(host,uri,'extLst');
      if (!parent) return;
      for(const node of many(parent,'ext')){
        const item=one(node,nsName,kind),identifier=value(node,'uri');
        if (!item || !identifier?.trim() || !clean(node,['uri']) || children(node).length!==1) continue;
        const extension:Member={kind,memberId,uri:identifier};
        if (kind==='classification') {
          const outcome=value(item,'classificationOutcomeType');
          if (children(item).length || !clean(item,['classificationOutcomeType']) ||
              outcome!==undefined && !['none','hdr','ftr','watermark'].includes(outcome)) continue;
          if (outcome!==undefined) extension.value=outcome;
        } else if (kind==='hlinkClr') {
          const color=value(item,'val');
          const rel=uri===ns.strictDrawingml?ns.strictRelationshipAttributes:ns.relationshipAttributes;
          const id=getOoxmlAttribute(host,rel,'id');
          if (!id || children(item).length || !clean(item,['val']) || color!=='hlink' && color!=='tx') continue;
          extension.value=color; extension.relationshipId=id;
        } else {
          const details=sketchProperties(item,uri);
          if (!details) continue;
          Object.assign(extension,details);
        }
        entries.push({parent,node,extension});
      }
    };
    scan(named,classification,'classification');
    scan(one(shape,uri,'spPr'),sketch,'lineSketchStyleProps');
    const body=one(one(shape,uri,'txSp'),uri,'txBody');
    for (const p of many(body,'p')) for (const run of many(p,'r'))
      scan(one(one(run,uri,'rPr'),uri,'hlinkClick'),hyperlink,'hlinkClr');
    const kinds=new Set(entries.map(t=>t.extension.kind));
    for (const kind of kinds) {
      const matches=entries.filter(t=>t.extension.kind===kind);
      if (matches.length===1) result.push(itemAt(matches, 0));
    }
  }
  return result.filter(t=>'memberId' in t.extension && !repeated.has(Number(t.extension.memberId)));
}

function targets(placement:Element,validPart:(id:string)=>boolean):Target[] {
  const strict=placement.name.namespaceUri===ns.strictWordprocessingDrawing;
  if(!strict && placement.name.namespaceUri!==ns.wordprocessingDrawing)return [];
  const uri=strict?ns.strictDrawingml:ns.drawingml;
  const data=one(one(placement,uri,'graphic'),uri,'graphicData');
  const [root,...others]=children(data);
  if(!data||!root||others.length||value(data,'uri')!==root.name.namespaceUri)return [];
  const picture=strict?ns.strictPicture:ns.picture;
  if(is(root,picture,'pic'))return flag(one(root,picture,'spPr'),uri,'shadowObscured');
  if (is(root,modelNamespace,'model3d')) {
    const lock=one(one(placement,placement.name.namespaceUri,'cNvGraphicFramePr'),uri,'graphicFrameLocks');
    if (lock && ['true','1'].includes(value(lock,'noSelect')??'')) return [];
    const time=modelTiming(root,uri);
    return time?[time]:[];
  }
  if(!is(root,uri,'grpSp'))return [];
  const found=flag(root,uri,'isCanvas').concat(memberProperties(root,uri));
  const parts=children(root).filter(n=>is(n,a14,'contentPart'));
  const counts=new Map<string,number>();
  for(const node of parts){
    const id=getOoxmlAttribute(node,ns.relationshipAttributes,'id');
    if(id)counts.set(id,(counts.get(id)??0)+1);
  }
  for(const node of parts){
    const extension=gvmlPart(node);
    const locks=one(one(one(node,a14,'nvContentPartPr'),a14,'cNvContentPartPr'),a14,'cpLocks');
    if(locks && ['true','1'].includes(value(locks,'noSelect')??''))continue;
    if(extension && counts.get(extension.relationshipId)===1 && validPart(extension.relationshipId))
      found.push({parent:root,node,extension});
  }
  return found;
}

export function drawingExtensions(placement:Element|undefined,validPart:(id:string)=>boolean) {
  if(!placement)return;
  const found=targets(placement,validPart);
  if(found.length)return found.map(t=>t.extension);
  return undefined;
}

export function removeDrawingExtension(placement:Element,request:Extension,validPart:(id:string)=>boolean) {
  const supplied=new Map(Object.entries(request ?? {}));
  const target=targets(placement,validPart).find(({extension})=>request && typeof request==='object' &&
    supplied.size===Object.keys(extension).length &&
    Object.entries(extension).every(([key,expected])=>supplied.has(key)&&supplied.get(key)===expected));
  if(!target)throw new Error('图形扩展已更改，或不属于所选对象');
  // Keep the relationship and payload. They may be owned by another shape.
  target.parent.children.splice(target.parent.children.indexOf(target.node),1);
}
