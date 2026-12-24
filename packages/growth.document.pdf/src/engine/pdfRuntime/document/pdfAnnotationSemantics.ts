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
import { pdfNameValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef, type PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfExtensionDeclarations } from './pdfDocumentHeader.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type Entries = Record<string, PdfValue>;
const styledBorders=new Set(['Circle','Ink','Line','Polygon','PolyLine','Square','Widget','Link','FreeText']);

// Keep both declarations in the AST. The projection and the paint/flatten
// paths must agree even for /BS << >> with its implicit width.
export type BorderDocument = PdfDocumentModel | (Pick<PdfDocumentModel,'objects'> & {version:string | null});
export function usePdfBorderStyle(model: BorderDocument,entries:Entries) {
    const type=pdfNameValue(resolvePdfValue(model.objects,entries.Subtype));
    if (!type || !styledBorders.has(type) || !isPdfDict(resolvePdfValue(model.objects,entries.BS))) return false;
    if (type==='FreeText' || type==='Link') {
        const version='version' in model ? model.version : effectivePdfVersion(model);
        return Number(version)>=(type==='FreeText'?1.7:1.2);
    }
    return true;
}

export function pdfMarkupData(model:PdfDocumentModel,raw:PdfValue | undefined) {
    const dict=model.resolve(raw);
    if (dict==null) return;
    const entries=isPdfDict(dict)?dict.entries:undefined;
    const subtype=pdfNameValue(model.resolve(entries?.Subtype)) ?? undefined;
    const type=pdfNameValue(model.resolve(entries?.Type)) ?? undefined;
    const version=Number(effectivePdfVersion(model));
    const reject=(reason:string)=>({subtype,valid:false,reason});
    if (!entries || type!=='ExData') return reject('type');
    if (version<1.7) return reject('version');
    if (subtype==='Markup3D') {
        const target=model.resolve(entries['3DA']);
        if (!(typeof target==='string' || isPdfDict(target) && pdfNameValue(model.resolve(target.entries.Subtype))==='3D'))
            return reject('3DA');
        if (!isPdfDict(model.resolve(entries['3DV']))) return reject('3DV');
    } else if (subtype==='MarkupGeo' || subtype==='3DM') {
        if (version<2 && !pdfExtensionDeclarations(model).some(x=>x.prefix==='ADBE' &&
            x.level != null && [3,5,8].includes(x.level) && x.versionMatches && x.revisionMatches!==false)) return reject('extension');
        if (subtype==='3DM' && (!isPdfRef(entries.M3DREF) || !isPdfDict(model.resolve(entries.M3DREF))))
            return reject('M3DREF');
    } else return reject('subtype');
    return {subtype,valid:true};
}

const review=new Set(['Accepted','Rejected','Cancelled','Completed','None']);
const marked=new Set(['Marked','Unmarked']);
export function pdfReviewState(state:string|undefined,model:string|undefined) {
    if (!model) return state===undefined?{}:{invalidState:true};
    const values=model==='Marked'?marked:model==='Review'?review:undefined;
    if (!values || state!=null && !values.has(state)) return {invalidState:true};
    return {state:state??(model==='Marked'?'Unmarked':'None')};
}
