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
import { isList } from '@mokrew/contracts/field-values';
import {countPdfSignatures} from './pdfSignatureEditingPolicy.js';
import {extractPdfAcroFormFields} from '../document/pdfAcroformStructure.js';
import {createPdfAnnotationSnapshot} from '../document/pdfAnnotationStructure.js';
import {resolvePdfArray} from './pdfSessionMutationValues.js';
import {previewPdfDocumentAstCommand} from './pdfDocumentSession.js';
import type {createPdfDocumentAst} from '../document/pdfDocumentAst.js';

type Ast=ReturnType<typeof createPdfDocumentAst>;
type Plan=Record<string,unknown>;
const supported=new Set(['Text','FreeText','Line','Square','Circle','Polygon','PolyLine','Highlight',
  'Underline','Squiggly','StrikeOut','Stamp','Caret','Ink']);

export function pdfFinalizationInventory(ast:Ast,signal?:AbortSignal){
  const {model}=ast;
  const signed=countPdfSignatures(model)>0;
  const fields=(extractPdfAcroFormFields(model)).filter(field=>field.terminal).map(field=>{
    const widgets=field.widgets??[];
    return {id:field.id,name:field.name,type:field.type,pages:widgets.map(widget=>widget.pageNumber),
      readOnly:!!((field.flags??0)&1),signatureStatus:field.signatureStatus,
      selectable:!signed&&field.type!=='Sig'&&!!widgets.length&&widgets.every(w=>w.ref&&w.pageNumber)&&
        !(field.type==='Tx'&&((field.flags??0)&8192))};
  });
  const annotations: { id:string; page:number; subtype:string; locked:boolean; selectable:boolean }[]=[];
  for(const page of model.getPages()){
    signal?.throwIfAborted();
    let at=0;
    for(const value of resolvePdfArray(model,page.dict.entries.Annots)){
      const item=createPdfAnnotationSnapshot(model,value,
        {pageNumber:page.pageNumber,pageRef:page.pageRef,fallbackIdIndex:at+1},undefined);
      if(!item)continue;
      at++;
      if(item.subtype==='Widget'||item.subtype==='Popup')continue;
      const locked='flags' in item&&!!((Number(item.flags)||0)&(64|128|512));
      annotations.push({id:String(item.id),page:page.pageNumber,subtype:String(item.subtype),
        locked,selectable:!signed&&supported.has(item.subtype)&&!locked});
    }
  }
  return {documentId:ast.documentId,revision:ast.revision,digest:ast.source.digest,signed,fields,annotations};
}

function selection(raw:unknown,allowed:{id:string;selectable:boolean}[]){
  const available=new Set(allowed.filter(item=>item.selectable).map(item=>item.id));
  if(!isList(raw)||raw.length>1000||new Set(raw).size!==raw.length||
      raw.some(id=>typeof id!=='string'||!available.has(id)))throw new Error('选择中含不可固化或已失效的对象。');
  return raw;
}

// Unselected fields and annotations remain interactive. Signature widgets are
// never painted over or deleted. Signed files may only be copied byte-for-byte.
export function preparePdfFinalization(ast:Ast,plan:Plan,environment:import('../pdfTypes.js').PdfEnvironment | undefined,signal?:AbortSignal){
  const before=pdfFinalizationInventory(ast,signal);
  if(plan.documentId!==before.documentId||plan.revision!==before.revision||plan.digest!==before.digest)
    throw new Error('定稿来源已变更，请重新预检。');
  const fieldIds=selection(plan.fieldIds,before.fields);
  const annotationIds=selection(plan.annotationIds,before.annotations);
  if(before.signed){
    if(plan.policy!=='preserve-signatures'||fieldIds.length||annotationIds.length||
        ast.pendingObjects.size||ast.contentStreams.size)
      throw new Error('已签名文档仅可保留原有文件字节，不能固化字段或批注。');
    return {draft:ast,report:{policy:'preserve-signatures',before,after:before}};
  }
  if(plan.policy!=='flatten'||!(fieldIds.length+annotationIds.length))
    throw new Error('请明确选择要在定稿副本中固化的字段或批注。');
  const selected=new Set(annotationIds);
  const pages=new Map<number,string[]>();
  for(const item of before.annotations)if(selected.has(item.id)){
    const ids=pages.get(item.page) ?? [];
    ids.push(item.id);
    pages.set(item.page,ids);
  }
  const edits:Plan[]=[];
  for(const [pageNumber,ids]of pages)edits.push({operation:'flattenAnnotations',pageNumber,annotationIds:ids});
  if(fieldIds.length)edits.push({operation:'flattenFields',fieldIds});
  const draft=previewPdfDocumentAstCommand(ast,{operation:'batch',edits},environment);
  signal?.throwIfAborted();
  const after=pdfFinalizationInventory(draft,signal);
  if(after.signed||after.fields.length!==before.fields.length-fieldIds.length||
     after.annotations.length!==before.annotations.length-annotationIds.length||
     after.fields.some(field=>fieldIds.includes(field.id))||after.annotations.some(item=>selected.has(item.id)))
    throw new Error('固化结果与已确认的选择不符，未写出副本。');
  return {draft,report:{policy:'flatten',before,after}};
}

export function verifyPdfFinalization(expected:ReturnType<typeof pdfFinalizationInventory>,reopened:Ast,signal?:AbortSignal){
  const actual=pdfFinalizationInventory(reopened,signal);
  const inventory=(items:typeof actual)=>JSON.stringify({
    signed:items.signed,
    fields:items.fields.map(({name,type,pages,readOnly,signatureStatus})=>({name,type,pages,readOnly,signatureStatus})),
    annotations:items.annotations.map(({page,subtype,locked})=>({page,subtype,locked})),
  });
  if(inventory(expected)!==inventory(actual))
    throw new Error('重开核验发现字段、批注或签名状态改变，未写出定稿副本。');
}
