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
import type { PdfAnnotationSnapshot } from '../pdfTypes.js';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { extractPdfLogicalStructure } from './pdfLogicalStructure.js';
import { pdfDeclaredProfileChecks } from './pdfProfileChecks.js';
import { isStandardPdfStructureRole } from './pdfStructureRoles.js';
import { inspectPdfStructureHierarchy } from './pdfStructureHierarchy.js';
import { inspectPdfSourceProfiles } from './pdfPrintContent.js';
import { inspectPdfPrintProfile, supportsPdfPrintProfile } from './pdfPrintProfileInspection.js';
import { inspectPdfFontEmbedding } from './pdfProfileFontInspection.js';
import { inspectPdfPageTransparency } from './pdfPageTransparencyInspection.js';
import { extractPdfOutputIntents } from './pdfOutputIntentStructure.js';
import { hasArchivalGroupSpace, inspectArchivalStructure } from './pdfArchivalInspection.js';

const archival = /^PDF\/A-(?:1[ab]|2[abu]|3[abu]|4[ef]?)$/u;
const accessibility = new Set(['PDF/UA-1','PDF/UA-2']);

export async function inspectSelectedPdfProfile(document: PdfDocumentModel, label: string, signal: AbortSignal | undefined) {
    if(label==='source-icc')return inspectPdfSourceProfiles(document,signal);
    if (typeof label !== 'string' || !archival.test(label) && !accessibility.has(label) && !supportsPdfPrintProfile(label)) {
        throw new TypeError('Choose a supported PDF/A, PDF/UA, or PDF/X inspection profile');
    }
    signal?.throwIfAborted();
    if (supportsPdfPrintProfile(label)) return inspectPdfPrintProfile(document,label,signal);
    if (archival.test(label)) {
        const { fonts, pagesWithUnreadableContent, mapping } = await inspectPdfFontEmbedding(document,signal,/[au]$/u.test(label));
        const missing = fonts.filter(font => !font.embedded);
        const checks: {code: string; passed: boolean | null; objects?: readonly unknown[]}[]=[{
            code:'pdfa-embedded-fonts', passed:missing.length ? false : pagesWithUnreadableContent.length ? null : true,
        }];
        const {part,checks:rules,...archive}=inspectArchivalStructure(document,label,signal);
        checks.push(...rules);
        if (mapping) checks.push({code:'pdfa-text-mapping',
            passed:mapping.unmapped.length?false:mapping.unresolved || pagesWithUnreadableContent.length?null:true,
            objects:mapping.unmapped.slice(0,40).map(g=>[g.page,g.font,g.stream,g.operatorIndex,'<'+g.code+'>'].join(' · '))});
        const intents=extractPdfOutputIntents(document).filter(intent=>intent.subtype==='GTS_PDFA1' && intent.destinationOutputProfile?.validHeader);
        const transparent: { containsTransparency: boolean | null; reasons: string[]; unresolved?: boolean | undefined; page: number; }[]=[];
        const unready: number[]=[];
        const unknown: number[]=[];
        const invalid: number[]=[],unmanaged: string[]=[];
        for (const page of document.getPages()) {
            const intent=intents.find(i=>!i.pageNumber || part===4 && i.pageNumber===page.pageNumber);
            const result=inspectPdfPageTransparency(document,page,signal,(device,resource,ref)=>{
                if ((part!==2 && part!==3) || !device || resource) return;
                const space=intent?.destinationOutputProfile?.colorSpace?.trim();
                if (!space || device!=='DeviceGray' && device!=='Device'+space) unmanaged.push(
                    [page.pageNumber,ref,device].filter(Boolean).join(' · '));
            });
            transparent.push(result);
            if (result.containsTransparency===null) unknown.push(page.pageNumber);
            if (result.containsTransparency) {
                if (part===1) unready.push(page.pageNumber);
                else if (!hasArchivalGroupSpace(document,page.dict.entries.Group)) {
                    const group=document.resolve(page.dict.entries.Group);
                    if (!intent) unready.push(page.pageNumber);
                    if (isPdfDict(group) && group.entries.CS!==undefined) invalid.push(page.pageNumber);
                }
            }
            await new Promise(resolve=>setImmediate(resolve));
        }
        if (part===2||part===3) checks.push({code:'pdfa-image-device-space',passed:unmanaged.length?false:unknown.length?null:true,
            objects:unmanaged});
        if (invalid.length) checks.push({code:'pdfa-page-group-space',passed:false,objects:invalid.map(String)});
        const code=part===1?'pdfa1-transparency':part===4?'pdfa4-transparency-blending-space':'pdfa-transparency-blending-space';
        checks.push({code,passed:unready.length ? false : unknown.length ? null : true,
            objects:(unready.length ? unready : unknown).map(String)});
        return {label,fonts,pagesWithUnreadableContent,checks,transparencyPages:transparent,...archive,...(mapping?{mapping}:{})};
    }
    const logical = extractPdfLogicalStructure(document);
    const elements = logical?.elements ?? [];
    const hierarchy = label === 'PDF/UA-2' ? inspectPdfStructureHierarchy(logical) : undefined;
    let checks: ReturnType<typeof pdfDeclaredProfileChecks>;
    if (label === 'PDF/UA-2') checks = pdfDeclaredProfileChecks(document,[{label}],logical,new Map<number, PdfAnnotationSnapshot[]>());
    else {
        const invalid = elements.filter(tag => tag.effectiveRole?.cycle
            || !isStandardPdfStructureRole(tag.effectiveRole?.role ?? '','PDF1.7') || tag.namespace && tag.namespace.standard !== 'PDF1.7');
        const rankedHeadings = elements.filter(tag=>/^H[1-6]$/u.test(tag.effectiveRole?.role ?? ''));
        const genericHeadings = elements.filter(tag=>tag.effectiveRole?.role==='H');
        checks = [
            { label, code:'pdfua2-structure-tree', passed:elements.length > 0 },
            { label, code:'pdfua2-structure-types', passed:elements.length > 0 && !invalid.length, objects:invalid.map(tag=>tag.id) },
            { label, code:'pdfua1-heading-style', passed:!rankedHeadings.length || !genericHeadings.length,
                objects:rankedHeadings.length && genericHeadings.length ? [...rankedHeadings,...genericHeadings].map(tag=>tag.id) : [] },
        ];
    }
    const byRef = new Set(elements.map(tag=>tag.ref));
    const broken = elements.filter(tag=>tag.mismatchedParent || tag.kids.some(kid=>kid.kind==='unresolved'
        || kid.kind==='element' && kid.ref && !byRef.has(kid.ref)));
    checks.push({ label, code:'pdfua-structure-links', passed:elements.length > 0 && !broken.length, objects:broken.map(tag=>tag.id) });
    if (hierarchy) checks.push({ label, code:'pdfua2-structure-hierarchy', passed:hierarchy.passed===true });
    return { label, checks, elements:elements.map(tag=>({
        id:tag.id, ref:tag.ref, role:tag.effectiveRole?.role, title:tag.title, description:tag.alternateDescription,
    })), ...(hierarchy ? { hierarchy } : {}) };
}
