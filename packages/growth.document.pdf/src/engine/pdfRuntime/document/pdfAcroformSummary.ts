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
import type { PdfAcroFormDefaultResourcesSnapshot, PdfAcroFormSnapshot, PdfFormFieldSnapshot } from '../pdfTypes.js';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureResolvedArray, pdfStructureResolvedDict, pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import { fieldRefId, refSnapshot } from './pdfAcroformStructure.js';
import { snapshotPdfLegacyXfa } from './pdfLegacyXfa.js';
function acroFormResourceNames(document: PdfDocumentModel, acroForm: PdfDictValue): PdfAcroFormDefaultResourcesSnapshot | undefined {
    const resources = pdfStructureResolvedDict(document, acroForm.entries.DR);
    if (!resources) {
        return undefined;
    }
    const snapshot: PdfAcroFormDefaultResourcesSnapshot = {};
    const font = pdfStructureResolvedDict(document, resources.entries.Font);
    const xObject = pdfStructureResolvedDict(document, resources.entries.XObject);
    const colorSpace = pdfStructureResolvedDict(document, resources.entries.ColorSpace);
    const pattern = pdfStructureResolvedDict(document, resources.entries.Pattern);
    if (font && Object.keys(font.entries).length > 0) {
        snapshot.fontNames = Object.keys(font.entries);
    }
    if (xObject && Object.keys(xObject.entries).length > 0) {
        snapshot.xObjectNames = Object.keys(xObject.entries);
    }
    if (colorSpace && Object.keys(colorSpace.entries).length > 0) {
        snapshot.colorSpaceNames = Object.keys(colorSpace.entries);
    }
    if (pattern && Object.keys(pattern.entries).length > 0) {
        snapshot.patternNames = Object.keys(pattern.entries);
    }
    return Object.keys(snapshot).length > 0 ? snapshot : undefined;
}
export function extractPdfAcroForm(document: PdfDocumentModel, fields: PdfFormFieldSnapshot[]): PdfAcroFormSnapshot | undefined {
    const acroForm = pdfStructureResolvedDict(document, document.catalog.entries.AcroForm);
    if (!acroForm) {
        return undefined;
    }
    const acroFormRef = isPdfRef(document.catalog.entries.AcroForm) ? refSnapshot(document.catalog.entries.AcroForm) : undefined;
    const defaultResources = acroFormResourceNames(document, acroForm);
    const quadding = pdfNumericValue(acroForm.entries.Q);
    const signatureFlags = pdfNumericValue(acroForm.entries.SigFlags);
    const calculationOrder = pdfStructureResolvedArray(document, acroForm.entries.CO).flatMap(entry => fieldRefId(entry) ?? []);
    const orderedFieldIds = new Set(calculationOrder);
    const calculations = fields.flatMap(field => {
        if (!field.terminal) return [];
        const action = field.additionalActions?.find(item=>item.event==='C')?.action;
        if (!action && !orderedFieldIds.has(field.id)) return [];
        const stored = field.value !== undefined && field.value !== null;
        return [{id:field.id,name:field.name ?? field.id,status:stored ? 'stored' : 'missing',
            ...(stored ? {value:field.value} : {}),...(action ? {action:action.type} : {})}];
    });
    const xfa = snapshotPdfLegacyXfa(document,acroForm.entries.XFA);
    const snapshot: PdfAcroFormSnapshot = {
        ...(acroFormRef ? { ref: acroFormRef } : {}),
        fieldRefs: pdfStructureResolvedArray(document, acroForm.entries.Fields).flatMap((entry) => {
            const id = fieldRefId(entry);
            return id ? [id] : [];
        }),
        calculationOrder,
        ...(calculations.length ? {calculations} : {}),
        ...(xfa ? {xfa} : {}),
        fieldCount:fields.length,
    };
    const needAppearances = acroForm.entries.NeedAppearances;
    const defaultAppearance = pdfStructureStringValue(acroForm.entries.DA);
    if (typeof needAppearances === 'boolean') {
        snapshot.needAppearances = needAppearances;
    }
    if (defaultAppearance) {
        snapshot.defaultAppearance = defaultAppearance;
    }
    if (typeof quadding === 'number') {
        snapshot.quadding = quadding;
    }
    if (typeof signatureFlags === 'number') {
        snapshot.signatureFlags = signatureFlags;
    }
    if (defaultResources) {
        snapshot.defaultResources = defaultResources;
    }
    return snapshot;
}
