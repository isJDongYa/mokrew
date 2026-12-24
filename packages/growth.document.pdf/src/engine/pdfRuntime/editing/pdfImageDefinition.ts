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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import {readPdfDocumentContentStreamAst} from '../document/pdfDocumentContentAst.js';
import {isPdfDict,isPdfRef,isPdfStream,objectKey} from '@mokrew/document/pdf/syntax/pdfValues';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { maxPdfObjectNumber, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import {addPdfImageObjects,pdfImportedImage} from './pdfImageReplacement.js';
import type {PdfDocumentModel} from '../document/pdfDocumentModel.js';

type Ref={kind:'ref';objectNumber:number;generationNumber:number};
type ObjectChange={ref:Ref;value:PdfValue};

function unsafe():never {
  throw new Error('无法完整确认 PDF 图片定义的引用范围，请改用单个实例替换');
}

// For a definition edit the caller must have reviewed every invocation. Walk
// physical Do nodes including unpainted layers, and reject non-page consumers.
export function pdfImageDefinitionUses(model:PdfDocumentModel, ref:Ref) {
  const uses:string[]=[];
  const target=objectKey(ref.objectNumber,ref.generationNumber);
  const guard=new Set<string>();
  let steps=0;
  const verified=new Set<string>();
  function checkIncoming(key:string,depth:number,role:'resource'|'dictionary'|'xobjects'='resource') {
    if (depth>32 || guard.has(key)) unsafe();
    const checked=role+'/'+key;
    if (verified.has(checked)) return;
    guard.add(key);
    const edges=model.objectReferences.incoming.get(key)??[];
    if (!edges.length) unsafe();
    for (const edge of edges) {
      if (!edge.fromKey) unsafe();
      const path=[...edge.path];
      const owner=model.objects.get(edge.fromKey)?.value;
      if (role==='resource') {
        if (!path.pop()) unsafe();
        if (!path.length && isPdfDict(owner)) {
          checkIncoming(edge.fromKey,depth+1,'xobjects');
          continue;
        }
      }
      if (role!=='dictionary') {
        if (path.pop()!=='XObject') unsafe();
        if (!path.length && isPdfDict(owner)) {
          checkIncoming(edge.fromKey,depth+1,'dictionary');
          continue;
        }
      }
      if (path.length!==1 || path[0]!=='Resources') unsafe();
      if (isPdfStream(owner) && pdfNameValue(owner.dict.entries.Subtype)==='Form') checkIncoming(edge.fromKey,depth+1);
      else if (!isPdfDict(owner) || !['Page','Pages'].includes(pdfNameValue(owner.entries.Type)??'')) unsafe();
    }
    guard.delete(key);
    verified.add(checked);
  }
  checkIncoming(target,0);
  function walk(source:unknown, resources:unknown, prefix:string, depth:number) {
    if (depth>16 || !isPdfRef(source) || !isPdfDict(resources)) unsafe();
    const stream=model.resolve(source);
    if (!isPdfStream(stream) || stream.dict.entries.F!==undefined) unsafe();
    const tree=readPdfDocumentContentStreamAst(model,stream,{ref:source});
    if (tree.opaque || (steps+=tree.nodes.length+1)>2_000_000) unsafe();
    const xobjects=model.resolve((resources).entries.XObject);
    for (const node of tree.nodes) {
      if (node.operator!=='Do') continue;
      const name=pdfNameValue(node.operands[0]);
      if (!isPdfDict(xobjects) || !name || !node.meta?.nodeId || node.operandError) unsafe();
      const resource=xobjects.entries[name];
      if (!isPdfRef(resource)) unsafe();
      const value=model.resolve(resource);
      if (!isPdfStream(value)) unsafe();
      const instanceKey=prefix+'/'+node.meta.nodeId;
      if (resource.objectNumber===ref.objectNumber && resource.generationNumber===ref.generationNumber) {
        uses.push(instanceKey);
      } else if (pdfNameValue(value.dict.entries.Subtype)==='Form') {
        walk(resource,model.resolve(value.dict.entries.Resources)??resources,instanceKey,depth+1);
      }
    }
  }
  for (const page of model.getPages()) {
    const raw=page.dict.entries.Contents;
    const contents=model.resolve(raw);
    const streams=Array.isArray(contents)?contents:raw===undefined?[]:[raw];
    streams.forEach((source,index)=>walk(source,page.resources,page.pageNumber+'/'+index,0));
  }
  return uses.sort();
}

export function planPdfImageDefinition(model:PdfDocumentModel,command: {
  objectNumber:number;
  generationNumber:number;
  expectedInstances:string[];
  dataBase64:string;
  mimeType:'image/jpeg'|'image/png';
}) {
  const {objectNumber,generationNumber,expectedInstances}=command;
  if (typeof objectNumber!=='number' || !Number.isSafeInteger(objectNumber) || objectNumber<1 ||
    typeof generationNumber!=='number' || !Number.isSafeInteger(generationNumber) || generationNumber<0 ||
    !Array.isArray(expectedInstances) || !expectedInstances.length || expectedInstances.length>10000 ||
    expectedInstances.some(id=>typeof id!=='string' || id.length>4096)) unsafe();
  const ref:Ref={kind:'ref',objectNumber,generationNumber};
  const source=model.resolve(ref);
  if (!isPdfStream(source) || pdfNameValue(source.dict.entries.Subtype)!=='Image') unsafe();
  // Unknown image dictionary keys can carry semantic or external references.
  const supported=new Set(['Type','Subtype','Width','Height','BitsPerComponent','ColorSpace','Filter','DecodeParms',
    'Length','Decode','SMask','Mask','Interpolate','Intent','Name']);
  if (Object.keys(source.dict.entries).some(k=>!supported.has(k))) unsafe();
  const actual=pdfImageDefinitionUses(model,ref);
  const approved=[...expectedInstances].sort();
  if (actual.length!==approved.length || actual.some((key,i)=>key!==approved[i]))
    throw new Error('PDF 图片定义的实例清单已变化或不完整，请重新查询每页的 objects');
  const image=pdfImportedImage(command);
  const objects:ObjectChange[]=[];
  let next=maxPdfObjectNumber(model);
  const imageRef=addPdfImageObjects(image,()=>pdfRef(++next),(id:Ref,value:PdfValue)=>objects.push({ref:id,value}),source,model);
  const replacement=objects.find(item=>item.ref===imageRef);
  if (!replacement || !isPdfStream(replacement.value)) unsafe();
  replacement.ref=ref;
  if (!isPdfStream(replacement.value)) throw new TypeError('Expected PDF replacement image stream');
  const entries=replacement.value.dict.entries;
  for (const key of ['Interpolate','Intent','Name']) {
    if (source.dict.entries[key]!==undefined) entries[key]=source.dict.entries[key];
  }
  return {objects,contentStreams:[]};
}
