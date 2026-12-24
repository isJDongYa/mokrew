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
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import {inspectPdfPrintResource,type PdfPrintResource} from '../document/pdfPrintResourceFields.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { pdfStructureRefKey } from '../document/pdfDocumentStructureHelpers.js';
import { extractPdfLogicalStructure } from '../document/pdfLogicalStructure.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfImageColorSpace } from '../color/pdfColorspaces.js';
import { pdfColorComponentCount } from '../color/pdfColorComponents.js';
import { createPdfImageEncodingContext } from '../content/pdfStreamContexts.js';
import { isPdfImageBitsPerComponent } from './pdfImageSamples.js';

type Problem = { field: string; reason: string };
type Role = 'image' | 'stencil' | 'softMask';

function findParents(model:PdfDocumentModel,stream:import('@mokrew/document/pdf/syntax/pdfValues').PdfStreamValue) {
    const parents:{edge:'Mask'|'SMask';entries:PdfDictValue['entries']}[]=[];
    for (const {value} of model.objects.values()) {
        if (!isPdfStream(value) || stream===value) continue;
        const entries=value.dict.entries;
        if (pdfNameValue(model.resolve(entries.Subtype))!=='Image') continue;
        for (const edge of ['Mask','SMask'] as const) {
            if (model.resolve(entries[edge])===stream) parents.push({edge,entries});
        }
    }
    return parents;
}

function structureOwners(model:PdfDocumentModel,owner:PdfPrintResource['owner'],key:PdfValue | undefined) {
    const structure: {
        elements: {ref?:string; kids?:{kind:string;ref?:string}[]}[];
        parentTree?: {entries:{key:number;valueType:string;elementRefs?:string[]}[]};
    } | null | undefined = extractPdfLogicalStructure(model);
    const id=pdfStructureRefKey(owner);
    const owners=structure?.elements?.filter(e=>
        e.kids?.some(kid=>kid.kind==='object' && kid.ref===id)).map(e=>e.ref)??[];
    const slots=structure?.parentTree?.entries.filter(row=>row.key===key)??[];
    const paired=owners.length===1 && slots.length===1 && slots[0]?.valueType==='ref'
        && owners[0]!=null && slots[0]?.elementRefs?.[0]===owners[0];
    return {owners,paired};
}

// An image's role depends on the referring edge as well as its own dictionary.
// Inspect the current model so a parent or ParentTree edit cannot leave stale results.
export function inspectPdfImageFields(model:PdfDocumentModel,owner:unknown) {
    const resolve=(v:PdfValue | undefined)=>model.resolve(v);
    const stream=isPdfRef(owner) ? resolve(owner) : undefined;
    if (!isPdfRef(owner) || !isPdfStream(stream) || pdfNameValue(resolve(stream.dict.entries.Subtype))!=='Image')
        throw new TypeError('Expected an indirect image XObject');
    const fields=stream.dict.entries;
    const read=(key:string)=>resolve(fields[key]);
    const version=Number(effectivePdfVersion(model));
    const parents=findParents(model,stream);
    const soft=parents.some(p=>p.edge==='SMask');
    const stencil=read('ImageMask')===true;
    const role:Role=soft?'softMask':stencil?'stencil':'image';
    const issues:Problem[]=[];
    const ignored:string[]=[];
    const fail=(field:string,reason:string)=>issues.push({field,reason});
    const numbers=(a:PdfValue | undefined): a is PdfValue[] =>Array.isArray(a) && a.every(v=>Number.isFinite(resolve(v)));
    const supplied=(key:string)=>fields[key]!=null;
    const context=createPdfImageEncodingContext(model.objects,undefined,undefined);
    const filters=[context.imageFilters(stream.dict)].flat().map(f=>pdfNameValue(resolve(f)));
    const jpx=filters.includes('JPXDecode');

    if (read('ImageMask')!=null && typeof read('ImageMask')!=='boolean') fail('ImageMask','type');
    if (parents.some(p=>p.edge==='Mask') && !stencil) fail('ImageMask','required-stencil');
    if (soft && stencil) fail('ImageMask','soft-stencil');
    for (const key of ['Width','Height']) {
        const size=read(key);
        if (typeof size!=='number' || !Number.isSafeInteger(size) || size<=0) fail(key,'dimension');
        if (soft && supplied('Matte') && parents.some(p=>p.edge==='SMask' && resolve(p.entries[key])!==size))
            fail(key,'matte-size');
    }

    const bits=read('BitsPerComponent');
    if (bits==null) {
        if (!stencil && !jpx) fail('BitsPerComponent','missing-required');
    } else if (typeof bits!=='number' || !Number.isInteger(bits)) fail('BitsPerComponent','type');
    else if (jpx && !stencil) ignored.push('BitsPerComponent');
    else if (!isPdfImageBitsPerComponent(bits) || (bits===16 && version<1.5)) fail('BitsPerComponent','depth');
    else if ((stencil || filters.some(f=>typeof f==='string' && ['CCITTFaxDecode','JBIG2Decode'].includes(f))) && bits!==1)
        fail('BitsPerComponent','single-bit');
    else if (filters.some(f=>typeof f==='string' && ['RunLengthDecode','DCTDecode'].includes(f)) && bits!==8)
        fail('BitsPerComponent','byte-depth');

    const raw=read('ColorSpace');
    const space=raw==null || stencil ? null : resolvePdfImageColorSpace(context.colorContext,raw);
    const channels=stencil?1:space?pdfColorComponentCount(space):undefined;
    if (stencil && supplied('ColorSpace')) fail('ColorSpace','stencil');
    else if (!stencil && raw==null && !jpx) fail('ColorSpace','missing-required');
    else if (raw!=null && (!space || (isPdfName(raw) && !['DeviceRGB','DeviceGray','DeviceCMYK'].includes(raw.value))))
        fail('ColorSpace','space');
    else if (soft && raw!=null && space?.kind!=='DeviceGray') fail('ColorSpace','soft-gray');

    const decode=read('Decode');
    if (decode!=null) {
        if (!numbers(decode)) fail('Decode','numbers');
        else if (jpx && !stencil) ignored.push('Decode');
        else if (channels && decode.length!==2*channels) fail('Decode','components');
        else if (stencil && ![[1,0],[0,1]].some(pair=>pair.every((v,i)=>v===resolve(decode[i]))))
            fail('Decode','polarity');
    }
    const intent=read('Intent');
    if (intent!=null && !isPdfName(intent)) fail('Intent','type');
    else if (intent && (stencil || soft)) ignored.push('Intent');
    const opi=read('OPI');
    if (opi!=null && !isPdfDict(opi)) fail('OPI','type');
    else if (opi && stencil) ignored.push('OPI');

    const mask=read('Mask');
    const embedded=read('SMaskInData');
    const alpha=read('SMask');
    if (supplied('Mask')) {
        if (stencil || soft) fail('Mask','stencil');
        else if (version<1.3) fail('Mask','version');
        else if (Array.isArray(mask)) {
            if (!channels || mask.length!==2*channels) fail('Mask','components');
            else if (mask.some((v,i)=>{
                const value=resolve(v);
                const previous=i%2===1 ? resolve(mask[i-1]) : undefined;
                return typeof value!=='number' || !Number.isSafeInteger(value) || value<0
                    || typeof bits==='number' && !jpx && value>=2**bits
                    || typeof previous==='number' && value<previous;
            })) fail('Mask','range');
        } else if (!isPdfRef(fields.Mask) || !isPdfStream(mask) || pdfNameValue(resolve(mask.dict.entries.Subtype))!=='Image'
            || resolve(mask.dict.entries.ImageMask)!==true) fail('Mask','invalid-stencil');
        if (alpha || (jpx && typeof embedded==='number' && embedded>0)) ignored.push('Mask');
    }
    if (supplied('SMask')) {
        if (version<1.4) fail('SMask','version');
        else if (soft || (jpx && typeof embedded==='number' && embedded>0)) fail('SMask','conflicting-alpha');
        else if (!isPdfRef(fields.SMask) || !isPdfStream(alpha) || pdfNameValue(resolve(alpha.dict.entries.Subtype))!=='Image'
            || resolve(alpha.dict.entries.ImageMask)===true || alpha===stream) fail('SMask','invalid-alpha');
    }
    const key=read('StructParent');
    const {owners,paired}=structureOwners(model,owner,key);
    if (key!=null && (typeof key!=='number' || !Number.isSafeInteger(key) || key<0)) fail('StructParent','type');
    else if (owners.length && key==null) fail('StructParent','missing-required');
    else if (key!=null && !paired) fail('StructParent','structure-link');
    const proxy=opi && !stencil && isPdfDict(opi)?inspectPdfPrintResource(model,{kind:'opi',owner}):undefined;
    return {version,role,channels,ignored,owners,paired,...(proxy?{proxy}:{}),
        intent:role==='image' && isPdfName(intent) ? intent.value : undefined,opi:opi && !stencil?Object.keys(isPdfDict(opi) ? opi.entries : {}):undefined,
        deprecated:opi && version>=2 ? ['OPI']:[],issues};
}

export function checkPdfImageFields(model:PdfDocumentModel,owners:readonly unknown[]) {
    for (const owner of owners) {
        const [detail]=inspectPdfImageFields(model,owner).issues;
        if (detail) throw Object.assign(new Error('Invalid PDF image field /'+detail.field),
            {code:'pdf-image.'+detail.reason,detail:{owner,...detail}});
    }
}
