import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import type {NativeElement as Element} from './editor/native/wordNodes.js';
import {drawingKeywords} from './wordDrawingTypes.js';

type Flag = 'isCanvas' | 'shadowObscured';
type Part = {kind:'contentPart'; relationshipId:string; bwMode?:string; name?:string};
type Extension = {kind:Flag;value:boolean}|Part;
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

function targets(placement:Element,validPart:(id:string)=>boolean):Target[] {
  const strict=placement.name.namespaceUri===ns.strictWordprocessingDrawing;
  if(!strict && placement.name.namespaceUri!==ns.wordprocessingDrawing)return [];
  const uri=strict?ns.strictDrawingml:ns.drawingml;
  const data=one(one(placement,uri,'graphic'),uri,'graphicData');
  const [root,...others]=children(data);
  if(!data||!root||others.length||value(data,'uri')!==root.name.namespaceUri)return [];
  const picture=strict?ns.strictPicture:ns.picture;
  if(is(root,picture,'pic'))return flag(one(root,picture,'spPr'),uri,'shadowObscured');
  if(!is(root,uri,'grpSp'))return [];
  const found=flag(root,uri,'isCanvas');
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
}

export function removeDrawingExtension(placement:Element,request:Extension,validPart:(id:string)=>boolean) {
  const target=targets(placement,validPart).find(({extension:e})=>e.kind===request?.kind && (
    e.kind==='contentPart' && request.kind==='contentPart'?e.relationshipId===request.relationshipId&&e.bwMode===request.bwMode&&e.name===request.name:
    e.kind!=='contentPart' && request.kind!=='contentPart' && e.value===request.value));
  if(!target)throw new Error('图形扩展已更改，或不属于所选对象');
  // Keep the relationship and payload. They may be owned by another shape.
  target.parent.children.splice(target.parent.children.indexOf(target.node),1);
}
