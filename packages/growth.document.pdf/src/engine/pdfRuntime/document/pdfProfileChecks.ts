import type { PdfLogicalStructureSnapshot } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfStructureResolvedDict } from './pdfDocumentStructureHelpers.js';
import { isStandardPdfStructureRole } from './pdfStructureRoles.js';

function requiredAppearance(annotation: Record<string, any>) {
    const rect = annotation.rect;
    return (!Array.isArray(rect) || rect[0] !== rect[2] || rect[1] !== rect[3]) && ['3D','RichMedia'].includes(annotation.subtype);
}

export function pdfDeclaredProfileChecks(document: PdfDocumentModel, declarations: any[], logicalStructure: PdfLogicalStructureSnapshot | undefined, pageAnnotations: Map<number, import('../pdfTypes.js').PdfAnnotationSnapshot[]>) {
    return declarations.flatMap(({ label }) => {
        if (label === 'PDF/A-4f') {
            const names = pdfStructureResolvedDict(document,document.catalog.entries.Names);
            const tree = pdfStructureResolvedDict(document,names?.entries.EmbeddedFiles);
            return [{ label, code:'pdfa4f-embedded-file-tree', passed:!!tree }];
        }
        if (label === 'PDF/A-4e') {
            const missing = [...pageAnnotations.values()].flatMap(items => items.filter((annotation: Record<string, any>) =>
                requiredAppearance(annotation) && !annotation.appearance?.normal?.length).map((item: Record<string, any>) => item.id));
            return [{ label, code:'pdfa4e-engineering-appearance', passed:missing.length === 0, objects:missing }];
        }
        if (label === 'PDF/UA-2') {
            const tags = logicalStructure?.elements ?? [];
            const invalidRoles = tags.filter(tag => {
                const { role, namespace, cycle, mappingIssue } = tag.effectiveRole as Record<string, any>;
                return cycle || mappingIssue || namespace?.standard !== 'MathML' && !isStandardPdfStructureRole(role,namespace?.standard);
            });
            const unnumberedHeadings = tags.filter(tag => tag.effectiveRole!.role === 'H');
            return [
                { label, code:'pdfua2-structure-tree', passed:tags.length > 0 },
                { label, code:'pdfua2-structure-types', passed:tags.length > 0 && !invalidRoles.length, objects:invalidRoles.map(tag=>tag.id),
                  ...(invalidRoles.length ? { diagnostics:invalidRoles.map(tag=>({
                      id:tag.id,role:tag.type,ref:tag.ref,reason:tag.effectiveRole!.mappingIssue ?? 'unrecognized-role',
                      path:tag.effectiveRole!.mappingPath,
                  })) } : {}) },
                { label, code:'pdfua2-numbered-headings', passed:tags.length > 0 && !unnumberedHeadings.length, objects:unnumberedHeadings.map(tag=>tag.id) },
            ];
        }
        return [];
    });
}
