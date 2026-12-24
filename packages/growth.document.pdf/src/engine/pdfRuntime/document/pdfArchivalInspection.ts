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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { PdfAnnotationSnapshot } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { extractPdfMetadata } from './pdfMetadataStructure.js';
import { extractPdfLogicalStructure } from './pdfLogicalStructure.js';
import { collectPdfAttachmentContexts, collectPdfFileAttachmentAnnotationContexts } from './pdfAttachmentStructure.js';
import { extractPdfNamedDestinations } from './pdfDestinationStructure.js';
import { extractPdfPageAnnotations } from './pdfAnnotationStructure.js';
import { pdfDeclaredProfileChecks } from './pdfProfileChecks.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfStream, type PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';

type TaggedElement = {
    id:string; parentRef?:string; treeParentId?:string; mismatchedParent?:boolean; kids:{kind:string}[];
};
type Check = { code:string; passed:boolean|null; objects?:string[] };
type ProfileFile = { id:string; filename:string; contentType?:string; relationship?:string; embedded:boolean };

function inspectEmbeddedFiles(document:PdfDocumentModel, part:number, checks:Check[], signal?:AbortSignal) {
    const files:ProfileFile[]=[];
    const malformed:string[]=[], unknown:string[]=[], prohibited:string[]=[];
    const seen=new Set<PdfDictValue>();
    const contexts=[...collectPdfAttachmentContexts(document), ...collectPdfFileAttachmentAnnotationContexts(document)];
    for(const file of contexts) {
        signal?.throwIfAborted();
        if (!file.embedded || seen.has(file.fileSpec)) continue;
        seen.add(file.fileSpec);
        const {id,filename,contentType,fileSpec,embedded}=file;
        const relationship=pdfNameValue(document.resolve(fileSpec.entries.AFRelationship)) ?? undefined;
        files.push(omitUndefined({id,filename,contentType,relationship,embedded:true}));
        if (part>=3 && !relationship) malformed.push(id);
        if (part===1) prohibited.push(id);
        if (part===2) {
            // A PDF header can disprove a claimed file type. It cannot establish archival conformance.
            try {
                const bytes=decodePdfEmbeddedStreamData(document.objects,embedded.stream,{limits:{maxDecodedBytes:8*1024*1024}});
                if (!bytes.subarray(0,8).toString('latin1').startsWith('%PDF-')) prohibited.push(id);
                else unknown.push(id);
            } catch { unknown.push(id); }
        }
    }
    if (part<3) checks.push({code:'pdfa-embedded-file-type',passed:prohibited.length?false:unknown.length?null:true,
        objects:[...prohibited,...unknown]});
    else checks.push({code:'pdfa-file-relationship',passed:!malformed.length,objects:malformed});
    return files;
}

export function inspectArchivalStructure(document:PdfDocumentModel,label:string,signal?:AbortSignal) {
    const part=Number(label[6]);
    const checks:Check[]=[];
    const declared=extractPdfMetadata(document).declarations.find(d=>d.family==='PDF/A');
    const version=document.header.version??'';
    const idMatches=declared?.label===label && (part!==4 || 'revision' in declared && declared.revision==='2020');
    checks.push({code:'pdfa-identification',passed:idMatches,objects:declared?.label?[declared.label]:[]});
    if (part===4) {
        const override=pdfNameValue(document.resolve(document.catalog.entries.Version));
        checks.push({code:'pdfa4-version',passed:document.header.span?.startOffset===0 && /^2\.\d$/u.test(version)
            && (!override || /^2\.\d$/u.test(override)),objects:[version,...(override?[override]:[])]});
    }
    if (label.endsWith('a')) {
        const logical=extractPdfLogicalStructure(document);
        const elements:TaggedElement[]=logical?.elements??[];
        const marked=document.resolve(document.catalog.entries.MarkInfo);
        const root=document.resolve(document.catalog.entries.StructTreeRoot);
        checks.push({code:'pdfa-structure-tree',passed:isPdfDict(root)&&elements.length>0});
        checks.push({code:'pdfa-marked',passed:isPdfDict(marked)&&document.resolve(marked.entries.Marked)===true});
        const broken=elements.filter(item=>item.mismatchedParent || item.kids.some(kid=>kid.kind==='unresolved'));
        checks.push({code:'pdfa-structure-links',passed:elements.length>0&&!broken.length,
            objects:broken.map(e=>[e.id,e.parentRef,e.treeParentId].filter(Boolean).join(' → '))});
    }
    if (label==='PDF/A-4e' || label==='PDF/A-4f') {
        const annotations=label.endsWith('e')?extractPdfPageAnnotations(document,extractPdfNamedDestinations(document)):new Map<number, PdfAnnotationSnapshot[]>();
        checks.push(...pdfDeclaredProfileChecks(document,[{label}],undefined,annotations));
    }
    const files=inspectEmbeddedFiles(document,part,checks,signal);
    return {part,checks,files,declared,version};
}

// These are the permitted families for a page transparency group's blending space.
// Check the profile stream too, so a dangling ICCBased reference never qualifies.
export function hasArchivalGroupSpace(document:PdfDocumentModel,rawGroup:unknown) {
    const group=document.resolve(rawGroup);
    if (!isPdfDict(group) || pdfNameValue(document.resolve(group.entries.S))!=='Transparency') return false;
    const space=document.resolve(group.entries.CS);
    if (!Array.isArray(space)) return ['DeviceGray','DeviceRGB','DeviceCMYK'].includes(pdfNameValue(space)??'');
    const family=pdfNameValue(document.resolve(space[0]));
    const params=document.resolve(space[1]);
    if (family==='CalGray'||family==='CalRGB') return isPdfDict(params);
    if (family!=='ICCBased' || !isPdfStream(params)) return false;
    try {
        const data=decodePdfEmbeddedStreamData(document.objects,params,{limits:{maxDecodedBytes:16*1024*1024}});
        const components=document.resolve(params.dict.entries.N);
        const channels=new Map([['GRAY',1],['RGB ',3],['CMYK',4]]);
        return data.length>=128 && data.readUInt32BE(0)>=128 && data.readUInt32BE(0)<=data.length
            && data.toString('ascii',36,40)==='acsp' && typeof components==='number'
            && channels.get(data.toString('ascii',16,20))===components;
    } catch { return false; }
}
