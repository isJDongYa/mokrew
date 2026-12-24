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
import { pdfNumericValue, pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isDeepStrictEqual } from 'node:util';
import { isPdfDict, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { isPdfDocumentTimestamp } from './pdfSignatureMembers.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

type Detail = {
    owner: {kind:'ref';objectNumber:number;generationNumber:number};
    path: readonly string[];
    code: 'pdf-field.invalid-context'|'pdf-field.preserve-only';
    context: string;
};
type Observation = {detail: Detail; value: unknown};
const findings = new WeakMap<PdfDocumentModel,ReadonlyMap<string,Observation>>();

// Only classify keys with a known owner. An identically named private entry
// in another dictionary carries no information about its intended meaning.
export function restrictedPdfFields(model:PdfDocumentModel) {
    const existing=findings.get(model);
    if (existing) return existing;
    const results=new Map<string,Observation>();
    for (const [id,object] of model.objects) {
        const node=object.value;
        const stream=isPdfStream(node);
        const entries=stream ? node.dict.entries : isPdfDict(node) ? node.entries : undefined;
        if (!entries) continue;
        const subtype=pdfNameValue(entries.Subtype);
        const type=pdfNameValue(entries.Type);
        const field=pdfNameValue(entries.FT);
        const check=(context:string,keys:readonly string[],path:string[]=[],invalid=false)=>{
            let dict=entries;
            for (const part of path) {
                if (!isPdfDict(dict[part])) return;
                dict=dict[part].entries;
            }
            for (const key of keys) {
                if (!Object.hasOwn(dict,key) || dict[key]==null) continue;
                const owner={kind:'ref' as const,objectNumber:object.objectNumber,generationNumber:object.generationNumber};
                const detail:Detail={owner,path:[...path,key],context,
                    code:invalid?'pdf-field.invalid-context':'pdf-field.preserve-only'};
                // A preserved disallowed font slot must not permit replacing
                // its program by mutating only the referenced stream.
                const value=key==='FontFile' && invalid ? {slot:dict[key],target:model.resolve(dict[key])}:dict[key];
                results.set(JSON.stringify(detail),{detail,value});
            }
        };
        if (field==='Btn' || field==='Sig') {
            const radio=field==='Btn' && ((pdfNumericValue(model.resolve(entries.Ff)) ?? 0)&0x18000)===0x8000;
            check(field,radio?['RV','DS']:['Q','RV','DS']);
        }
        if (type==='Annot' || entries.Rect!=null) {
            if (subtype==='Popup') check('Popup',['AP','AS'],[],true);
            if (subtype==='Polygon') check('Polygon',['LE']);
            if (subtype==='PolyLine') check('PolyLine',['BE']);
            if (subtype==='Link') check('Link',['Path']);
        }
        if (pdfNameValue(entries.S)==='Launch') check('Launch',['Mac','Unix']);
        if (type==='OCG') check('CreatorInfo',['SubType'],['Usage','CreatorInfo']);
        if (type==='Sig') check('SigQ',['V'],['Prop_Build','SigQ']);
        if (isPdfDocumentTimestamp(entries)) check('DocTimeStamp',
            ['Cert','Reference','Changes','R','Prop_AuthTime','Prop_AuthType'],[],true);
        if (subtype==='CIDFontType0' || subtype==='CIDFontType2') {
            check(subtype,subtype==='CIDFontType0'?['ToUnicode','CIDToGIDMap']:['ToUnicode']);
        }
        if (stream && pdfNameValue(entries.Filter)==='CCITTFaxDecode')
            check('CCITTFaxDecode',['Blackls1'],['DecodeParms']);
        if (!stream && type!=='FontDescriptor') continue;
        for (const edge of model.objectReferences.incoming.get(id) ?? []) {
            const owner=edge.fromKey ? model.objects.get(edge.fromKey)?.value : undefined;
            if (!isPdfDict(owner)) continue;
            const parent=owner.entries;
            const role=edge.path[0];
            if (stream && pdfNameValue(parent.Type)==='FontDescriptor') {
                if (role==='FontFile') check(role,['Subtype']);
                if (role==='FontFile2') check(role,['Length2','Length3','Subtype']);
                if (role==='FontFile3') {
                    if (subtype==='OpenType') check(subtype,['Length2','Length3']);
                    if (subtype==='Type1C' || subtype==='CIDFontType0C')
                        check(subtype,['Length1','Length2','Length3'],[],true);
                }
            } else if (role==='FD' && pdfNameValue(parent.Type)==='FontDescriptor') {
                check('CIDFontMetrics',['CharSet']);
            } else if (role==='FontDescriptor' && pdfNameValue(parent.Type)==='Font') {
                const font=pdfNameValue(parent.Subtype);
                if (font==='TrueType' || font==='CIDFontType0' || font==='CIDFontType2')
                    check(font,['FontFile'],[],true);
            }
        }
    }
    findings.set(model,results);
    return results;
}

// A legacy entry may stay in the untouched source, or be removed explicitly.
// A new revision cannot introduce it, change its value or give it a new role.
export function checkPdfFieldPublication(model:PdfDocumentModel,previous?:PdfDocumentModel) {
    const prior=previous && restrictedPdfFields(previous);
    for (const [id,entry] of restrictedPdfFields(model)) {
        if (prior?.has(id) && isDeepStrictEqual(entry.value,prior.get(id)?.value)) continue;
        const detail=entry.detail;
        throw Object.assign(new Error('PDF '+detail.context+' 不支持写入 /'+detail.path.join('/')),
            {code:detail.code,detail});
    }
}
