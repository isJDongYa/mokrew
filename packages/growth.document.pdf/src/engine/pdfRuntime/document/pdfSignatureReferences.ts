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
import { type PdfRefValue, type PdfValue, isPdfDict,isPdfName,isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { PdfObjectParser } from '@mokrew/document/pdf/syntax/objectParser/pdfObjectParser';

type Problem={field:string;reason:string};
type Context={
    resolve:(v:PdfValue | undefined)=>PdfValue | undefined;
    version:number;
    bytes:Buffer;
    root?:PdfRefValue;
    source?:{startOffset:number;endOffset:number};
    fdf?:boolean;
    extendedDigests?:boolean;
};
const name=(v:PdfValue | undefined)=>isPdfName(v)?v.value:undefined;

// DigestValue is a legacy object digest, distinct from the signature's CMS
// messageDigest. Verify its declared file location without asserting trust.
export function inspectPdfSignatureReference(context:Context,dictionary:PdfValue | undefined) {
    const {resolve,version,bytes,root,fdf,extendedDigests}=context;
    const issues:Problem[]=[];
    const fail=(field:string,reason:string)=>issues.push({field,reason});
    const e = isPdfDict(dictionary) ? dictionary.entries : {};
    const get=(k:string)=>resolve(e[k]);
    const method=name(get('TransformMethod'));
    const kind=get('Type');
    if (!isPdfDict(dictionary)) fail('Reference','type');
    if (kind!=null && name(kind)!=='SigRef') fail('Type','signature-reference');
    if (!method) fail('TransformMethod',e.TransformMethod==null?'missing-required':'type');
    else if (fdf ? method!=='Identity' : method==='Identity') fail('TransformMethod','container');
    if (fdf && (!isPdfRef(e.Data) || e.Data.objectNumber!==root?.objectNumber ||
        e.Data.generationNumber!==root?.generationNumber || !isPdfDict(get('Data'))))
        fail('Data',e.Data==null?'missing-required':'catalog');
    const digest=name(get('DigestMethod'));
    if (e.DigestMethod!=null) {
        if (!digest) fail('DigestMethod','type');
        else if (['SHA3-256','SHA3-384','SHA3-512','SHAKE256'].includes(digest)) {
            if (!extendedDigests || version<2) fail('DigestMethod','extension');
        } else if (!['MD5','SHA1'].includes(digest) && !(version>=2 && ['SHA256','SHA384','SHA512','RIPEMD160'].includes(digest)))
            fail('DigestMethod','version');
    }
    const mdp=method==='DocMDP'||method==='FieldMDP';
    const value=get('DigestValue');
    const location=get('DigestLocation');
    if (value==null) {
        if (version===1.5 && !fdf) fail('DigestValue','missing-required');
    } else if (typeof value!=='string') fail('DigestValue','type');
    let located=false;
    if (location==null) {
        if (version===1.5 && mdp) fail('DigestLocation','missing-required');
    } else if (!Array.isArray(location) || location.length!==2 || !location.every((n): n is number => typeof n === 'number' && Number.isSafeInteger(n) && n >= 0))
        fail('DigestLocation','pair');
    else {
        const [offset,length]=location;
        if (offset === undefined || !length || length>4096 || offset+length>bytes.length || context.source &&
            (offset<context.source.startOffset || offset+length>context.source.endOffset)) fail('DigestLocation','bounds');
        else if (typeof value==='string') {
            const text=bytes.toString('latin1',offset,offset+length);
            try {
                const parser=new PdfObjectParser(text,0,{maxDepth:1});
                located=(text[0]==='<' || text[0]==='(') && parser.readValue()===value && parser.position()===length;
            } catch { located=false; }
            if (!located) fail('DigestLocation','value-span');
        }
    }
    const digestMethod=digest??(version<2?'MD5':extendedDigests?'SHA256':undefined);
    return {method,digestMethod,located,legacy:version>=2 || Boolean(fdf && version>=1.7),
        valueLength:typeof value==='string'?value.length:undefined,issues};
}
