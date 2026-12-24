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
import {isDeepStrictEqual} from 'node:util';
import {isPdfDict} from '@mokrew/document/pdf/syntax/pdfValues';
import {pdfNameValue,resolvePdfValue} from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import {decodePdfTextString} from '@mokrew/document/pdf/syntax/pdfTextString';
import { pdfExtensionDeclarations } from './pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type {PdfDocumentModel} from './pdfDocumentModel.js';

// Adobe Supplement, 1.7 extension 3, Table 10.17. This property list
// describes a pagination artifact, independent of StructElem /A.
export function pdfBatesPropertyList(properties:unknown,objects:PdfDocumentModel['objects']) {
    if (!isPdfDict(properties)) return;
    const {entries}=properties;
    const read=(key:string)=>resolvePdfValue(objects,entries[key]);
    const subtype=pdfNameValue(read('Subtype'));
    const type=pdfNameValue(read('Type'));
    if(subtype!=='BatesN' && type!=='BatesN') return;
    if(subtype!=='BatesN' || type!=='Pagination') return {error:'pdf-bates.pagination'};
    const value=read('Contents');
    if(value==null) return {format:'absent',numbers:[]};
    const items=Array.isArray(value)?value.map(v=>resolvePdfValue(objects,v)):[value];
    if(!items.length || items.some(v=>typeof v!=='string')) return {error:'pdf-bates.contents'};
    return {format:Array.isArray(value)?'array':'string',numbers:items.map(v=>decodePdfTextString(v))};
}
export function pdfBatesDeclared(model:PdfDocumentModel) {
    return effectivePdfVersion(model)==='1.7' && pdfExtensionDeclarations(model).some(e=>
        e.prefix==='ADBE' && e.baseVersion==='1.7' && [3,5,8].includes(e.level) && e.versionMatches);
}

type Op={nodeId?:string;operator:string;operands:readonly unknown[]};
export function checkPdfBatesChanges(model:PdfDocumentModel,after:readonly Op[],before:()=>readonly Op[]) {
    let originals:Map<string|undefined,Op>|undefined;
    for (const [operatorIndex,op] of after.entries()) {
        if (op.operator!=='BDC'||pdfNameValue(op.operands[0])!=='Artifact') continue;
        const record=pdfBatesPropertyList(op.operands[1],model.objects);
        if(!record) continue;
        const code=record.error??(!pdfBatesDeclared(model)?'pdf-bates.version':undefined);
        if(!code) continue;
        originals??=new Map(before().map(node=>[node.nodeId,node]));
        const previous=op.nodeId && originals.get(op.nodeId);
        if(previous && previous.operator===op.operator && isDeepStrictEqual(previous.operands,op.operands)) continue;
        throw Object.assign(new Error('PDF 分页制品的编号、类型或扩展声明无效。'),{code,operatorIndex});
    }
}
