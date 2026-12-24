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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { nextDocumentGuid, nextDocumentIdentifierBytes } from './wordIdentifiers.js';

type Name = {namespaceUri:string;localName:string};
type Attribute = {name:Name;value:string};
type Node = {kind:string;value?:string;name?:Name;children?:Node[];attributes?:Attribute[]};
const drawing = new Set<string>([ns.wordprocessingDrawing,ns.strictWordprocessingDrawing]);
const word = new Set<string>([ns.wordprocessingml,ns.strictWordprocessingml]);
const placement = (node:Node)=>!!node.name && drawing.has(node.name.namespaceUri) &&
  (node.name.localName==='anchor'||node.name.localName==='inline');

export function drawingIdentity(node:Node, name:Name) {
  if(name.namespaceUri===ns.word2010Drawing)
    return (name.localName==='anchorId'||name.localName==='editId') && placement(node);
  return name.namespaceUri===ns.word2010 && name.localName==='anchorId' && !!node.name &&
    word.has(node.name.namespaceUri) && (node.name.localName==='pict'||node.name.localName==='object');
}

// Reserve from the same transaction-wide pool as paragraph IDs. Unknown
// extension attributes with the same local name belong to their own schema.
export function reidentifyWordDrawing(node:Node) {
  for(const attr of node.attributes??[]) if(drawingIdentity(node,attr.name))
    attr.value=nextDocumentIdentifierBytes(4).toString('hex').toUpperCase();
}

export function forgetPlacementEdit(node:Node) {
  if(placement(node)&&node.attributes) node.attributes=node.attributes.filter(a=>
    a.name.namespaceUri!==ns.word2010Drawing||a.name.localName!=='editId');
}

const native=(node:Node,key:string)=>node.attributes?.find(a=>a.name.namespaceUri===ns.word2010&&a.name.localName===key);
export const hasTextVersion=(node:Node)=>!!native(node,'textId') && !!native(node,'paraId');

function paragraphText(node:Node) {
  let text='';
  function extract(node:Node) {
    if(node.name&&word.has(node.name.namespaceUri)){
      switch(node.name.localName){
        case 'pPr':case 'rPr':case 'del':case 'moveFrom':case 'txbxContent':case 'drawing':case 'pict':case 'object': return;
        case 'tc':case 'p':text+='\u0000'+node.name.localName;break;
        case 'tab':text+='\t';return;
        case 'br':case 'cr':text+='\n';return;
        case 'softHyphen':text+='\u00ad';return;
        case 'noBreakHyphen':text+='\u2011';return;
        case 'sym':text+='\u0000'+node.attributes?.find(a=>a.name.localName==='char')?.value;return;
        case 't':
          for(const item of node.children??[])if(item.value)text+=item.value;
          return;
      }
    }
    for(const child of node.children??[])if(child.kind==='element')extract(child);
  }
  extract(node);
  return text;
}

export function advanceWordTextVersion(node:Node,peer?:Node) {
  const stamp=native(node,'textId');
  if (!stamp) return;
  const copy=peer && native(peer,'textId');
  const next=nextDocumentIdentifierBytes(4).toString('hex').toUpperCase();
  if (copy && copy.value===stamp.value) copy.value=next;
  stamp.value=next;
}

export function updateWordTextVersion(source:Node,draft:Node) {
  const stamp=native(draft,'textId');
  if(stamp && native(draft,'paraId') && stamp.value===native(source,'textId')?.value &&
      paragraphText(source)!==paragraphText(draft))
    advanceWordTextVersion(draft);
}

function stamped(node:Node, visit:(key:string,item:Node)=>void) {
  if(placement(node)){
    const stamp=node.attributes?.find(a=>a.name.namespaceUri===ns.word2010Drawing&&a.name.localName==='editId');
    if(stamp){
      const properties=node.children?.find(n=>n.name?.namespaceUri===node.name?.namespaceUri&&n.name?.localName==='docPr');
      const id=properties?.attributes?.find(a=>!a.name.namespaceUri&&a.name.localName==='id')?.value;
      if(id)visit('d/'+id+'/'+stamp.value.toUpperCase(),node);
    }
  }else if(node.name && ['p','tr'].includes(node.name.localName) && word.has(node.name.namespaceUri) && hasTextVersion(node)){
    const paraId = native(node,'paraId'), textId = native(node,'textId');
    if (paraId && textId) visit(node.name.localName+'/'+paraId.value.toUpperCase()+'/'+textId.value.toUpperCase(),node);
  }
  for(const child of node.children??[]) if(child.kind==='element')stamped(child,visit);
}

// Text inside a nested story has its own editing history. Updating that
// story alone leaves the drawing's edit stamp intact.
const shape=(item:Node)=>JSON.stringify(item,(_key,value:unknown)=>{
  if (value && typeof value==='object' && 'name' in value) {
    const name=value.name;
    if (name && typeof name==='object' && 'localName' in name && name.localName==='txbxContent'
        && 'namespaceUri' in name && typeof name.namespaceUri==='string' && word.has(name.namespaceUri)) return 'txbxContent';
  }
  return value;
});
const originalStamps=new WeakMap<Node,Map<string,Node>>();
export function reconcileWordNativeVersions(source:Node,draft:Node) {
  let originals=originalStamps.get(source);
  if(!originals){
    const map=new Map<string,Node>();
    stamped(source,(key,node)=>map.set(key,node));
    originals=map;
    originalStamps.set(source,map);
  }
  if(originals.size)stamped(draft,(key,node)=>{
    const original=originals.get(key);
    if(!original||original===node)return;
    if(!key.startsWith('d/'))updateWordTextVersion(original,node);
    else if(shape(original)!==shape(node))forgetPlacementEdit(node);
  });
}

const main=new Set<string>([ns.drawingml,ns.strictDrawingml]);
const pictures=new Set<string>([ns.picture,ns.strictPicture]);
const identifiers=new Set<string>([...drawing,...pictures,...main,ns.wordprocessingGroup,ns.wordprocessingShape,ns.word2010]);
const a16='http://schemas.microsoft.com/office/drawing/2014/main';
const a15='http://schemas.microsoft.com/office/drawing/2012/main';
const guid=/^\{[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}\}$/iu;
const plain=(node:Node,key:string)=>node.attributes?.find(a=>!a.name.namespaceUri&&a.name.localName===key);

// A copied range can contain a connector before its two endpoints. Allocate
// the copied objects first and resolve references across the entire range.
// An endpoint outside the range is not an alias for a newly allocated ID.
export function remapCopiedDrawingExtensions(roots:Node[]) {
  const owners=new Map<string,string>();
  const references:Attribute[]=[];
  function visit(node:Node,fallback=false) {
    const name=node.name;
    if (!name)return;
    // Only a freestanding raster preview has no dependent VML shape links.
    if (fallback && name.namespaceUri===ns.vml && name.localName==='shape' &&
        !node.attributes?.some(a=>a.name.namespaceUri===ns.officeVml && a.name.localName==='spid')) {
      const elements=node.children?.filter(child=>child.kind==='element');
      const id=plain(node,'id');
      if(id&&elements?.length===1&&elements[0]?.name?.namespaceUri===ns.vml&&elements[0].name.localName==='imagedata')
        id.value='preview_'+nextDocumentIdentifierBytes(16).toString('hex');
    }
    const nonvisual=identifiers.has(name.namespaceUri) && (name.localName==='cNvPr' || name.localName==='docPr');
    const signature=pictures.has(name.namespaceUri) && name.localName==='cNvPicPr';
    if (nonvisual||signature) {
      for(const list of node.children??[]){
        if(list.name?.localName!=='extLst'||!main.has(list.name.namespaceUri))continue;
        for(const ext of list.children??[]){
          if(ext.name?.namespaceUri!==list.name.namespaceUri||ext.name.localName!=='ext')continue;
          for(const value of ext.children??[]){
            const key=value.name?.localName;
            if(signature && value.name?.namespaceUri===a15&&key==='signatureLine'&&
                plain(ext,'uri')?.value.toUpperCase()==='{F385189D-CB6C-4498-A905-10932F83BE7A}') {
              const id=plain(value,'id');
              if(id && guid.test(id.value))id.value=nextDocumentGuid();
            }
            if(signature && value.name?.namespaceUri===a15 && key==='objectPr') {
              const id=plain(value,'objectId');
              if(id?.value)id.value=nextDocumentGuid();
            }
            if(!nonvisual||value.name?.namespaceUri!==a16)continue;
            if(key==='creationId'){
              const id=plain(value,'id');
              if(!id||!guid.test(id.value))continue;
              const old=id.value.toUpperCase();
              if(owners.has(old))throw new Error('复制范围包含重复的绘图对象创建标识 '+old);
              id.value=nextDocumentGuid();
              owners.set(old,id.value);
            }else if(key==='cxnDERefs'||key==='predDERef'){
              for(const label of key==='cxnDERefs'?['st','end']:['pred']){
                const ref=plain(value,label);
                if(ref)references.push(ref);
              }
            }
          }
        }
      }
    }
    // Never interpret a foreign extension payload as an additional object.
    if(name.localName==='extLst' && main.has(name.namespaceUri))return;
    const preview=fallback || name.namespaceUri===ns.markupCompatibility && name.localName==='Fallback';
    for(const child of node.children??[])if(child.kind==='element')visit(child,preview);
  }
  for(const root of roots)visit(root);
  for(const ref of references)ref.value=owners.get(ref.value.toUpperCase())??ref.value;
}
