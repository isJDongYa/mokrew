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
import { shape, finite, optional, text, flag } from '@mokrew/contracts/response-checks';
import { object, isList } from '@mokrew/contracts/field-values';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import { nonNativeChoices } from './pdfTextSource.js';
import type { createPdfDocumentAst } from './pdfDocumentAst.js';
import { inspectPdfVectorTarget } from '../editing/pdfPageVectorEditing.js';
import { validatePdfFormInstanceTarget } from '../editing/pdfFormObjectEditing.js';
import { isImageTarget, validatePdfImageOccurrenceCommand } from '../editing/pdfImagePlacementEditing.js';

type Tree=ReturnType<typeof createPdfDocumentAst>;
type Fields=Record<string,unknown>;
type Choice={edit:Fields;required:string[]};
type Hint={actions:Choice[];reason?:string;constraints?:Fields;alternatives?:unknown[]};
const vectorTarget = shape({
  streamObjectNumber: finite, streamGenerationNumber: finite, startOperatorIndex: finite,
  operatorIndex: finite, start: finite, end: finite, nodeId: optional(text), clip: optional(flag),
});
const denied=(reason:string):Hint=>({reason,actions:[]});

// Targets are hints for the editor, never an authorization decision. Do not
// create a staged revision or consume a new node ID while answering a read.
export function pdfEditHints(ast:Tree,scope:string,readOnly:boolean,fields:readonly import('../pdfTypes.js').PdfFormFieldSnapshot[]) {
  const identity={documentId:ast.documentId,revision:ast.revision};
  const counts=new Map<unknown,number>();
  if (scope==='fields') for (const field of fields) if (field.terminal) counts.set(field.name,(counts.get(field.name)??0)+1);
  return (entry:Fields):Hint=>{
    if (readOnly) return denied('read-only');
    if (entry.reason==='continued-stream') return denied('continued-stream');
    const pageNumber=Number(entry.page);
    const base=scope==='fields'?identity:{...identity,pageNumber,pageId:entry.pageId};
    const choice=(operation:string,attributes:Fields,required:string[]=[]):Choice=>
      ({edit:{operation,...base,...attributes},required});
    const transform=(target:unknown)=>choice('transformPageObjects',{members:[{type:entry.type,target}]},['pageTransform']);
    if (scope==='fields') {
      if (entry.masked) return denied('sensitive-field');
      if (!entry.terminal) return denied('field-group');
      if (!entry.handle || !entry.name || counts.get(entry.name)!==1) return denied('ambiguous-field');
      const flags=Number(entry.flags);
      if (flags&1) return denied('field-read-only');
      if (!['Tx','Ch','Btn'].includes(String(entry.type)) || entry.type==='Btn' && flags&65536) return denied('unsupported-field');
      return {actions:[choice('setFormFieldValue',{fieldName:entry.name,objectHandle:entry.handle},['value'])],
        constraints:{required:!!(flags&2),type:entry.type,maxLength:entry.maxLength,choices:entry.options}};
    }
    if (!pdfPageAt(ast.pages,pageNumber)) return denied('missing-page');
    if (scope==='annotations') {
      const data=object(entry.annotation);
      if (!entry.handle || !data.id || data.subtype==='Widget') return denied('use-field-or-structure');
      const flags=Number(data.flags);
      if (flags&64) return denied('annotation-read-only');
      if (flags&128) return denied('annotation-locked');
      const anchor={annotationId:data.id,objectHandle:entry.handle};
      const actions=[choice('setAnnotationFlags',anchor,['flags'])];
      if (isList(data.rect)&&data.rect.length===4) actions.push(choice('moveAnnotation',anchor,['x','y']));
      return {actions,constraints:{contentsLocked:!!(flags&512),flags}};
    }
    if (scope==='text' || scope==='text-sources') {
      if (!entry.editTarget) {
        const reason=String(entry.reason??'no-native-target');
        return {...denied(reason),alternatives:nonNativeChoices(reason,base,entry.userRect)};
      }
      return {actions:[choice('replaceText',{target:entry.editTarget},['text'])],
        constraints:{legalOffsets:entry.legalOffsets,unit:'UTF-16'}};
    }
    const item=object(entry.item);
    const source=object(item.source);
    if (source?.formPath) {
      if(entry.type!=='form')return denied('nested-form-content');
      return {actions:[choice('transformFormInstance',{target:source},['pageTransform'])],
        constraints:{occurrenceId:entry.occurrenceId,scope:'instance'}};
    }
    try {
      if (entry.type==='image') {
        const target=item.editTarget ?? item.replacementTarget;
        if (!target) return denied('no-image-instance');
        const anchor={imageName:item.name,target};
        const actions=[choice('replaceImageOccurrence',anchor,['mimeType','dataBase64'])];
        if (item.editTarget) {
          if (typeof item.name!=='string' || !isImageTarget(target)) return denied('no-image-instance');
          validatePdfImageOccurrenceCommand(ast.model,pdfPageAt(ast.pages,pageNumber),{kind:'pdf.deleteImage',pageNumber,imageName:item.name,target});
          actions.push(choice('deleteImage',anchor),choice('setImageCrop',anchor,['left','right','top','bottom']),
            choice('setImageOpacity',anchor,['opacity']));
          if (item.editablePlacement) actions.push(choice('setImagePlacement',anchor,['x','y','width','height']),transform(target));
        }
        return {actions,constraints:{occurrenceId:entry.occurrenceId,scope:'instance'}};
      }
      if (!source?.nodeId) return denied('no-native-target');
      const anchor={target:source};
      if (entry.type==='path') {
        if (!vectorTarget(source)) return denied('no-native-target');
        const {independent,vertices}=inspectPdfVectorTarget(ast.model,{pageNumber,target:source});
        const actions=[choice('deleteVectorPath',anchor),choice('setVectorOutline',anchor,['strokeColor','strokeWidth'])];
        actions.push(transform(source));
        if(vertices)actions.push(choice('setVectorVertices',anchor,['points']));
        if (independent) actions.push(choice('moveVectorShape',anchor,['dx','dy']));
        return {actions,constraints:{independent,occurrenceId:entry.occurrenceId,...(!independent?{moveDenied:'not-isolated-path'}:{})}};
      }
      if (entry.type==='form') {
        validatePdfFormInstanceTarget(ast.model,{pageNumber,...anchor});
        return {actions:[choice('deleteFormInstance',anchor),transform(source)],constraints:{occurrenceId:entry.occurrenceId,scope:'instance'}};
      }
    } catch {
      return denied('ambiguous-or-shared-source');
    }
    return denied('unsupported-object');
  };
}
