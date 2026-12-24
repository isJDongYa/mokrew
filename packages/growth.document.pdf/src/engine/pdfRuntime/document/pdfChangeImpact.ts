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
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { pdfBoxCoordinates } from '@mokrew/document/pdf/document/pdfPageTree';
import { imageImpact } from './pdfImageImpact.js';
import type { createPdfDocumentAst } from './pdfDocumentAst.js';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';

type Ast=ReturnType<typeof createPdfDocumentAst>;
type Ref={objectNumber:number;generationNumber:number};
type Change={kind:string;objectNumber?:number;generationNumber?:number};

const key=(ref:Ref)=>objectKey(ref.objectNumber,ref.generationNumber);

// Walk incoming references to the first page boundary. Continuing via a page's
// parent would invalidate every sibling when just one content stream changed.
export function pdfAffectedPages(before:Ast,after:Ast,changes:Change[],command?:Parameters<typeof imageImpact>[2]) {
  const roots=changes.flatMap(change=>change.objectNumber===undefined ? [] :
    [objectKey(change.objectNumber,change.generationNumber??0)]);
  const ids=new Set<string>();
  const index=(ast:Ast)=>{
    const pages=new Map<string,{id:string;page:number;bounds:readonly number[]}>();
    for (const [i,page] of ast.pages.entries()) pages.set(key(page.pageRef),{id:page.meta.nodeId,page:i+1,bounds:Object.freeze([...page.cropBox])});
    const affected=new Set(roots);
    for (const id of affected) {
      const page=pages.get(id);
      if (page) {
        ids.add(page.id);
        continue;
      }
      const references=ast.model.objectReferences.incoming.get(id);
      for(const edge of references ?? []) if(edge.fromKey) affected.add(edge.fromKey);
    }
    return new Map([...pages.values()].map(p=>[p.id,p]));
  };
  const prior=index(before),current=index(after);
  for(const [id,page] of prior) if(current.get(id)?.page!==page.page) ids.add(id);
  for(const [id,page] of current) if(prior.get(id)?.page!==page.page) ids.add(id);
  return Object.freeze([...ids].map(pageId=>{
    const from=prior.get(pageId),to=current.get(pageId);
    const image=ids.size===1 && from && to && command && 'pageNumber' in command && from.page===command.pageNumber && to.page===from.page
      ? imageImpact(before,after,command) : undefined;
    return Object.freeze({pageId,before:from?.page,after:to?.page,
      region:image ?? Object.freeze({space:'user',extent:'crop',before:from?.bounds,after:to?.bounds})});
  }));
}

// Keep the immediate edges on both sides, including removed resource bindings.
// The parent receipt supplies documentId and previousRevision/revision. Never
// include object values, passwords or stream bytes in the change receipt.
export function pdfChangeLinks(before:Ast,after:Ast,changes:(Change & {nodeId:string})[]) {
  const graph=(ast:Ast,change:Change & {nodeId:string},present:boolean)=>{
    if (!present) return undefined;
    if (change.objectNumber===undefined) return Object.freeze({nodeId:change.nodeId});
    const id=objectKey(change.objectNumber,change.generationNumber??0);
    if(!ast.objectNodes.has(id)) return undefined;
    const edges=(incoming:boolean)=>{
      const {incoming:parents,outgoing:children}=ast.model.objectReferences;
      return Object.freeze(((incoming?parents:children).get(id)??[]).map(edge=>Object.freeze({
        ref:incoming?edge.fromKey:edge.toKey, path:Object.freeze([...edge.path]),
      })));
    };
    return Object.freeze({nodeId:change.nodeId,incoming:edges(true),outgoing:edges(false)});
  };
  return Object.freeze(changes.map(change=>Object.freeze({nodeId:change.nodeId,kind:change.kind,
    before:graph(before,change,change.kind!=='insert-operation'),after:graph(after,change,change.kind!=='remove-operation')})));
}

type Address={documentId:string;revision:number;nodeId:string;page:number};
export type PageOrigin={source:Address;kind:'copy'|'import'|'replace';target:string};
const address=(ast:Ast,page:number):Address=>Object.freeze({
  documentId:ast.documentId,revision:ast.revision,page,nodeId:itemAt(ast.pages, page-1).meta.nodeId,
});

function partition(rect:readonly number[],pieces:readonly (readonly number[])[]) {
  if(pieces.length<2 || pieces.length>16) return false;
  const area=(r:readonly number[])=>(itemAt(r, 2)-itemAt(r, 0))*(itemAt(r, 3)-itemAt(r, 1));
  let covered=0;
  for(const [i,r] of pieces.entries()) {
    if (itemAt(r, 0)<itemAt(rect, 0) || itemAt(r, 1)<itemAt(rect, 1) || itemAt(r, 2)>itemAt(rect, 2) || itemAt(r, 3)>itemAt(rect, 3) || !(area(r)>0)) return false;
    for(const s of pieces.slice(0,i)) {
      if(itemAt(r, 0)<itemAt(s, 2) && itemAt(s, 0)<itemAt(r, 2) && itemAt(r, 1)<itemAt(s, 3) && itemAt(s, 1)<itemAt(r, 3)) return false;
    }
    covered+=area(r);
  }
  return Math.abs(area(rect)-covered)<.00001;
}

// Keep native rectangles for re-cropping. Only the intersection is clickable on each piece.
function splitLinks(ast:Ast,page:number,crop:readonly number[]) {
  const {model}=ast;
  const list=model.resolve(model.getPages()[page-1]?.dict.entries.Annots);
  if(!Array.isArray(list))return [];
  return list.flatMap((ref,index)=>{
    const link=model.resolve(ref);
    if(!isPdfDict(link)||pdfNameValue(link.entries.Subtype)!=='Link')return [];
    const rect=model.resolve(link.entries.Rect);
    if(!Array.isArray(rect)||rect.length!==4||!rect.every((x): x is number=>typeof x==='number'&&Number.isFinite(x)))return [];
    const [x0,y0,x1,y1]=pdfBoxCoordinates(rect);
    const [left,bottom,right,top]=pdfBoxCoordinates(crop);
    const visible=[Math.max(left,Math.min(x0,x1)),Math.max(bottom,Math.min(y0,y1)),
      Math.min(right,Math.max(x0,x1)),Math.min(top,Math.max(y0,y1))];
    if(itemAt(visible, 0)>=itemAt(visible, 2)||itemAt(visible, 1)>=itemAt(visible, 3))return [];
    return [Object.freeze({id:isPdfRef(ref)?key(ref):'direct:'+index,rect:Object.freeze(visible),clipped:visible.some((x,i)=>x!==rect[i])})];
  });
}

// Capture the exact page chosen at each step. Resolve the final positions only
// after all edits have succeeded, so a later reorder cannot retarget a copy.
export function pageLineage(base:Ast) {
  const stitched=new Map<string,string>();
  const origins=new Map<string,PageOrigin>();
  return {
    step(before:Ast,after:Ast,command:import('../pdfTypes.js').Pdf2DocumentEditCommand,imports?:PageOrigin[]) {
      if(command.kind==='pdf.duplicatePage') {
        const source=address(before,command.pageNumber);
        const target=itemAt(after.pages, command.position-1).meta.nodeId;
        origins.set(target,{source:origins.get(source.nodeId)?.source??source,kind:'copy',target});
      } else if(command.kind==='pdf.stitchPages' && command.pageNumbers?.length) {
        const target=address(before,itemAt(command.pageNumbers, 0)).nodeId;
        for(const number of command.pageNumbers){
          const source=address(before,number).nodeId;
          for(const [id,next] of stitched)if(next===source)stitched.set(id,target);
          stitched.set(source,target);
        }
      } else if(command.kind==='pdf.importPages') {
        for (const entry of imports??[]) origins.set(entry.target,{...entry,source:Object.freeze({...entry.source})});
      }
    },
    finish(after:Ast) {
      const prior=new Map<string,Address>(),current=new Map<string,Address>();
      for(let i=0;i<base.pages.length;i++) prior.set(itemAt(base.pages, i).meta.nodeId,address(base,i+1));
      for(let i=0;i<after.pages.length;i++) current.set(itemAt(after.pages, i).meta.nodeId,address(after,i+1));
      const relations:{kind:string;from?:Address;to?:Address;previous?:Address;cropBox?:readonly number[];visibleLinks?:readonly unknown[]}[]=[];
      const copies=new Map<string,Address[]>();
      for(const [id,entry] of origins) {
        const to=current.get(id);
        if(!to) continue;
        if(entry.kind==='copy' && prior.has(entry.source.nodeId) && entry.source.documentId===base.documentId) {
          const group=copies.get(entry.source.nodeId)??[];
          group.push(to);
          copies.set(entry.source.nodeId,group);
        } else relations.push({kind:entry.kind,from:entry.source,to,...optionalField('previous', prior.get(id))});
      }
      for(const [id,from] of prior) {
        const target=stitched.get(id);
        if(target&&current.has(target)){
          relations.push({kind:'stitch',from,...optionalField('to', current.get(target))});
          continue;
        }
        const to=current.get(id);
        const children=copies.get(id)??[];
        const destinations=to?[to,...children]:children;
        const pieces=destinations.map(target=>itemAt(after.pages, target.page-1).cropBox);
        if(partition(itemAt(base.pages, from.page-1).cropBox,pieces)) {
          for(const [index,target] of destinations.entries()) {
            relations.push({kind:'split',from,to:target,cropBox:Object.freeze([...itemAt(pieces, index)]),
              visibleLinks:Object.freeze(splitLinks(after,target.page,itemAt(pieces, index)))});
          }
        } else {
          for(const target of children) relations.push({kind:'copy',from,to:target});
          if(!to) relations.push({kind:'delete',from});
          else if(from.page!==to.page && !origins.has(id)) relations.push({kind:'move',from,to});
        }
      }
      for(const [id,to] of current) if(!prior.has(id) && !origins.has(id)) relations.push({kind:'insert',to});
      return Object.freeze(relations.map(relation=>Object.freeze(relation)));
    },
  };
}
