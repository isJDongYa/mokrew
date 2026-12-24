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
import {isDeepStrictEqual} from 'node:util';
import {pdfNameValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {isPdfDict,isPdfRef,isPdfStream,objectKey} from '@mokrew/document/pdf/syntax/pdfValues';
import {pdfStructureStringValue} from './pdfDocumentStructureHelpers.js';
import type {PdfDocumentModel} from './pdfDocumentModel.js';

type Field = {name:string;key:string;page:number;states:string[]};
function ref(value:unknown) {
  if(!isPdfRef(value))return;
  const {objectNumber,generationNumber}=value;
  return objectKey(objectNumber,generationNumber);
}
function dict(value:unknown) {return isPdfDict(value)?(value).entries:undefined}

// A signed widget may only switch between appearances already in the certified
// revision. Restrict this writer to unambiguous, top-level checkboxes. A shared
// widget, an action or a redesign needs a different proof of permitted changes.
export function certifiedCheckboxes(model:PdfDocumentModel) {
  const formRef=model.catalog.entries.AcroForm;
  const form=dict(model.resolve(formRef));
  if(!form || form.XFA!==undefined || form.CO!==undefined || form.NeedAppearances===true || !isList(form.Fields))return [];
  const formOwner=ref(formRef)??ref(model.trailer.entries.Root);
  if(!formOwner)return [];
  const pages=new Map<string,number>();
  for(const page of model.getPages()){
    const id=ref(page.pageRef);
    if(id && isList(page.dict.entries.Annots))pages.set(id,page.pageNumber);
  }
  const result:Field[]=[];
  const counts=new Map<string,number>();
  for(const raw of form.Fields){
    const key=ref(raw);
    const item=dict(model.resolve(raw));
    if(!item)continue;
    const title=pdfStructureStringValue(model.resolve(item.T));
    if(!title)continue;
    counts.set(title,(counts.get(title)??0)+1);
    if(!key || pdfNameValue(item.Subtype)!=='Widget' || pdfNameValue(item.FT)!=='Btn' ||
        ['A','AA','Lock','Parent','Kids','Opt','OC'].some(name=>item[name]!==undefined))continue;
    const flags=item.Ff??0,annotationFlags=item.F??0;
    if(typeof flags!=='number' || !Number.isSafeInteger(flags) || (flags&~6) ||
       typeof annotationFlags!=='number' || !Number.isSafeInteger(annotationFlags) || (annotationFlags&~4))continue;
    const incoming=(model.objectReferences.incoming.get(key)??[]);
    const page=incoming.find(e=>e.fromKey && pages.has(e.fromKey) && e.path.length===2 && e.path[0]==='Annots')?.fromKey;
    const ownerPath=ref(formRef)?'Fields':'AcroForm.Fields';
    if(!page || item.P!==undefined && ref(item.P)!==page || incoming.length!==2 ||
       !incoming.some(e=>e.fromKey===formOwner && e.path.slice(0,-1).join('.')===ownerPath))continue;
    const appearance=dict(model.resolve(item.AP));
    const normal=dict(model.resolve(appearance?.N));
    const state=pdfNameValue(item.V);
    if(!normal || !state || state!==pdfNameValue(item.AS) || !Object.hasOwn(normal,state) || !Object.hasOwn(normal,'Off'))continue;
    const states=Object.keys(normal);
    if(states.length!==2 || states.some(name=>{
      const stream=model.resolve(normal[name]);
      return !name || !isPdfStream(stream) || pdfNameValue(stream.dict.entries.Subtype)!=='Form';
    }))continue;
    const pageNumber=pages.get(page);
    if(pageNumber!==undefined)result.push({name:title,key,page:pageNumber,states});
  }
  return result.filter(field=>counts.get(field.name)===1);
}

export function certifiedFillPages(before:PdfDocumentModel,after:PdfDocumentModel,changed:Set<string>) {
  const fields=new Map(certifiedCheckboxes(before).map(field=>[field.key,field]));
  const pages=new Set<number>();
  for(const key of changed){
    const field=fields.get(key);
    const old=dict(before.objects.get(key)?.value);
    const current=dict(after.objects.get(key)?.value);
    if(!field || !old || !current)return;
    const {V,AS,...rest}=current;
    const state=pdfNameValue(V);
    if(!state || state!==pdfNameValue(AS) || !field.states.includes(state) ||
       !isDeepStrictEqual({...rest,V:old.V,AS:old.AS},old))return;
    pages.add(field.page);
  }
  return [...pages];
}
