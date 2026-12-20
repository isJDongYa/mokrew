// @ts-nocheck
import { extractPdfLogicalStructure } from './pdfLogicalStructure.js';
import { pdfDeclaredProfileChecks } from './pdfProfileChecks.js';
import { isStandardPdfStructureRole } from './pdfStructureRoles.js';
import { inspectPdfStructureHierarchy } from './pdfStructureHierarchy.js';
import { inspectPdfPrintProfile, supportsPdfPrintProfile } from './pdfPrintProfileInspection.js';
import { inspectPdfFontEmbedding } from './pdfProfileFontInspection.js';
import { inspectPdfPageTransparency } from './pdfPageTransparencyInspection.js';
import { extractPdfOutputIntents } from './pdfOutputIntentStructure.js';
import { pdfDictFromValue, pdfDictValue, pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';

const archival = /^PDF\/A-(?:1[ab]|2[abu]|3[abu]|4[ef]?)$/u;
const accessibility = new Set(['PDF/UA-1','PDF/UA-2']);

export async function inspectSelectedPdfProfile(document, label, signal) {
    if (typeof label !== 'string' || !archival.test(label) && !accessibility.has(label) && !supportsPdfPrintProfile(label)) {
        throw new TypeError('Choose a supported PDF/A, PDF/UA, or PDF/X inspection profile');
    }
    signal?.throwIfAborted();
    if (supportsPdfPrintProfile(label)) return inspectPdfPrintProfile(document,label);
    if (archival.test(label)) {
        const { fonts, pagesWithUnreadableContent } = await inspectPdfFontEmbedding(document,signal);
        const missing = fonts.filter(font => !font.embedded);
        const checks=[{
            code:'pdfa-embedded-fonts', passed:missing.length ? false : pagesWithUnreadableContent.length ? null : true,
        }];
        if (!label.startsWith('PDF/A-4')) return { label,fonts,pagesWithUnreadableContent,checks };
        const intents=extractPdfOutputIntents(document).filter(intent=>intent.subtype==='GTS_PDFA1' && intent.destinationOutputProfile?.validHeader);
        const transparent=[];
        const unready=[];
        const unknown=[];
        const objects=document.objects;
        for (const page of document.getPages()) {
            const result=inspectPdfPageTransparency(document,page,signal);
            transparent.push(result);
            if (result.containsTransparency===null) unknown.push(page.pageNumber);
            if (result.containsTransparency) {
                const group=pdfDictFromValue(pdfDictValue(objects,page.dict,'Group'));
                const space=pdfDictValue(objects,group,'CS');
                const namedSpace=pdfNameValue(Array.isArray(space) ? space[0] : space);
                const hasBlendSpace=pdfNameValue(pdfDictValue(objects,group,'S'))==='Transparency' && Boolean(namedSpace);
                if (!hasBlendSpace && !intents.some(intent=>!intent.pageNumber || intent.pageNumber===page.pageNumber)) unready.push(page.pageNumber);
            }
            await new Promise(resolve=>setImmediate(resolve));
        }
        checks.push({code:'pdfa4-transparency-blending-space',passed:unready.length ? false : unknown.length ? null : true,
            objects:(unready.length ? unready : unknown).map(String)});
        return {label,fonts,pagesWithUnreadableContent,checks,transparencyPages:transparent};
    }
    const logical = extractPdfLogicalStructure(document);
    const elements = logical?.elements ?? [];
    const hierarchy = label === 'PDF/UA-2' ? inspectPdfStructureHierarchy(logical) : undefined;
    let checks;
    if (label === 'PDF/UA-2') checks = pdfDeclaredProfileChecks(document,[{label}],logical,new Map());
    else {
        const invalid = elements.filter(tag => tag.effectiveRole.cycle
            || !isStandardPdfStructureRole(tag.effectiveRole.role,'PDF1.7') || tag.namespace && tag.namespace.standard !== 'PDF1.7');
        const rankedHeadings = elements.filter(tag=>/^H[1-6]$/u.test(tag.effectiveRole.role));
        const genericHeadings = elements.filter(tag=>tag.effectiveRole.role==='H');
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
    if (hierarchy) checks.push({ label, code:'pdfua2-structure-hierarchy', passed:hierarchy.passed });
    return { label, checks, elements:elements.map(tag=>({
        id:tag.id, ref:tag.ref, role:tag.effectiveRole.role, title:tag.title, description:tag.alternateDescription,
    })), ...(hierarchy ? { hierarchy } : {}) };
}
