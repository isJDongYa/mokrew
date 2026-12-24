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
import { pdfBoxCoordinates } from '@mokrew/document/pdf/document/pdfPageTree';
import { readPdfAstContentStream, type createPdfDocumentAst } from './pdfDocumentAst.js';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';

type Ast=ReturnType<typeof createPdfDocumentAst>;
type ImageCommand=import('../editing/pdfDocumentCommand.js').PdfReplayCommand;
type Rect=readonly [number,number,number,number];
function matrixValues(value:readonly unknown[]):value is readonly [number,number,number,number,number,number] {
  return value.length===6 && value.every(Number.isFinite);
}
function rectangle(value:readonly unknown[]):value is Rect {
  return value.length===4 && value.every(Number.isFinite);
}
type Impact={before:Rect;after:Rect;page:number;paddingPixels:number};
const transitions=new WeakMap<object,{previous:WeakRef<object>;change:Impact}>();

// Restrict local damage to the editor's isolated q cm [re W n] [gs] Do Q
// sequences. A preceding graphics state or another stream can change the
// effective matrix. In that case keep the normal page invalidation.
function visibleImage(ast:Ast,pageNumber:number,index:number) {
  const page=ast.pages[pageNumber-1];
  if(!page || page.dict.entries.Group)return;
  const value=page.dict.entries.Contents;
  const contents=ast.model.resolve(value);
  const ref=Array.isArray(contents) && contents.length===1 ? contents[0] : value;
  if(!isPdfRef(ref) || (Array.isArray(contents) && contents.length!==1))return;
  const nodes=readPdfAstContentStream(ast,ref)?.nodes;
  if(!nodes || nodes[index-1]?.operator!=='q' || nodes[index]?.operator!=='cm')return;
  let depth=0;
  for(let i=0;i<index-1;i++){
    const name=itemAt(nodes, i).operator;
    if(name==='q')depth++;
    else if(name==='Q'){if(--depth<0)return;}
    else if(depth===0 && ['cm','W','W*','gs'].includes(name))return;
  }
  if(depth!==0)return;
  const transform=nodes[index].operands;
  if(!matrixValues(transform))return;
  const [a,b,c,d,e,f]=transform;
  let j=index+1;
  let clip:readonly unknown[]=[0,0,1,1];
  if(nodes[j]?.operator==='re' && nodes[j+1]?.operator==='W' && nodes[j+2]?.operator==='n'){
    clip=itemAt(nodes,j).operands;
    j+=3;
  }
  if(nodes[j]?.operator==='gs')j++;
  if(!rectangle(clip) || !['Do','BI'].includes(nodes[j]?.operator??'') || nodes[j+1]?.operator!=='Q')return;
  const [x,y,w,h]=clip;
  if(w<=0 || h<=0)return;
  const u=[Math.max(0,x),Math.min(1,x+w)], v=[Math.max(0,y),Math.min(1,y+h)];
  const xs=u.flatMap(i=>v.map(k=>a*i+c*k+e)),ys=u.flatMap(i=>v.map(k=>b*i+d*k+f));
  const [l,bottom,r,top]=pdfBoxCoordinates(page.cropBox);
  const box=[Math.max(l,Math.min(...xs)),Math.max(bottom,Math.min(...ys)),
    Math.min(r,Math.max(...xs)),Math.min(top,Math.max(...ys))];
  if(rectangle(box)&&box[0]<box[2]&&box[1]<box[3])return Object.freeze(box);
  return undefined;
}

export function imageImpact(before:Ast,after:Ast,command?:ImageCommand) {
  if(!command || (command.kind!=='pdf.setImagePlacement' && command.kind!=='pdf.replaceImageOccurrence'
      && command.kind!=='pdf.setImageCrop' && command.kind!=='pdf.setImageOpacity')) return;
  if ('nested' in command.target && command.target.nested) return;
  const index=command.target.transformOperatorIndex;
  if(index===undefined || !Number.isSafeInteger(index) || index<1)return;
  const page=command.pageNumber;
  if (page===undefined) return;
  const old=visibleImage(before,page,index),next=visibleImage(after,page,index);
  if(!old || !next)return;
  const change={page,before:old,after:next,paddingPixels:2};
  transitions.set(after,{previous:new WeakRef(before),change});
  return Object.freeze({space:'user',extent:'image',before:old,after:next,paddingPixels:change.paddingPixels});
}

// A detached tile can cross one proven transition. The stored transform
// already includes the tile offset, page rotation, crop, zoom and user unit.
// Expand after transforming so the sampling margin stays in device pixels.
export function unchangedImageTile(before:object,after:object,page:number,matrix:readonly number[],width:number,height:number) {
  const match=transitions.get(after);
  if(!matrixValues(matrix) || !match || match.previous.deref()!==before)return false;
  const {change}=match;
  if(change.page!==page)return true;
  const [a,b,c,d,e,f]=matrix,pad=change.paddingPixels;
  return [change.before,change.after].every(([l,bottom,r,top])=>{
    const xs=[l,r].flatMap(x=>[bottom,top].map(y=>a*x+c*y+e));
    const ys=[l,r].flatMap(x=>[bottom,top].map(y=>b*x+d*y+f));
    return Math.max(...xs)+pad<=0 || Math.min(...xs)-pad>=width
      || Math.max(...ys)+pad<=0 || Math.min(...ys)-pad>=height;
  });
}
