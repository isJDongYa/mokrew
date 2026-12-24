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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfCapabilityIssue, PdfExtGStateSupportStatus, PdfPageModel, UnsupportedExtGStateResource } from '../../pdfTypes.js';
import type { PdfDocumentModel } from '../pdfDocumentModel.js';
import { pdfBlendModeFromValue, resolvePdfSoftMask, } from '../../graphics/pdfTransparency.js';
import { resolvePdfHalftone } from '../../graphics/pdfHalftones.js';
import { resolvePdfTransferFunction } from '../../graphics/pdfTransferFunctions.js';
import { unsupportedPdfPatternOrShadingResources } from '../../graphics/pdfShadingDiagnostics.js';
import { pdfDictFromValue, pdfDictValue, pdfNameValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfName, isPdfRef, } from '@mokrew/document/pdf/syntax/pdfValues';
import { addUniqueCapabilityIssue } from './pdfCapabilityIssues.js';
function numericUnitValue(value: unknown): boolean {
    return typeof value === 'number' && Number.isFinite(value) && value >= 0 && value <= 1;
}
function booleanValueOrUndefined(value: unknown): boolean | undefined {
    return typeof value === 'boolean' ? value : undefined;
}
function extGStateSupportStatus(document: PdfDocumentModel, state: unknown): PdfExtGStateSupportStatus {
    const dict = isPdfDict(state) ? state : undefined;
    if (!dict) {
        return 'unsupported';
    }
    for (const key of Object.keys(dict.entries)) {
        if (![
            'Type',
            'LW',
            'LC',
            'LJ',
            'ML',
            'D',
            'RI',
            'FL',
            'SM',
            'SA',
            'OP',
            'op',
            'OPM',
            'AIS',
            'TK',
            'ca',
            'CA',
            'BM',
            'SMask',
            'TR',
            'TR2',
            'BG',
            'BG2',
            'UCR',
            'UCR2',
            'HT',
            'Font',
            'UseBlackPtComp',
        ].includes(key)) {
            return 'unsupported';
        }
    }
    const type = pdfNameValue(dict.entries.Type);
    if (type && type !== 'ExtGState') {
        return 'unsupported';
    }
    const blendMode = pdfDictValue(document.objects, dict, 'BM');
    if (typeof blendMode !== 'undefined' && !pdfBlendModeFromValue(blendMode)) {
        return 'unsupported';
    }
    const softMask = pdfDictValue(document.objects, dict, 'SMask');
    if (typeof softMask !== 'undefined') {
        const softMaskSnapshot = resolvePdfSoftMask(document.objects, softMask);
        if (typeof softMaskSnapshot === 'undefined') {
            return 'unsupported';
        }
        if (softMaskSnapshot !== null) {
            if (!softMaskSnapshot.group) {
                return 'unsupported';
            }
        }
    }
    const alphaSource = pdfDictValue(document.objects, dict, 'AIS');
    if (typeof alphaSource !== 'undefined' && typeof alphaSource !== 'boolean') {
        return 'unsupported';
    }
    const strokeOverprint = booleanValueOrUndefined(pdfDictValue(document.objects, dict, 'OP'));
    const fillOverprint = booleanValueOrUndefined(pdfDictValue(document.objects, dict, 'op'));
    if ((typeof pdfDictValue(document.objects, dict, 'OP') !== 'undefined' && typeof strokeOverprint !== 'boolean')
        || (typeof pdfDictValue(document.objects, dict, 'op') !== 'undefined' && typeof fillOverprint !== 'boolean')) {
        return 'unsupported';
    }
    const overprintMode = pdfDictValue(document.objects, dict, 'OPM');
    if (typeof overprintMode !== 'undefined' && overprintMode !== 0 && overprintMode !== 1) {
        return 'unsupported';
    }
    const strokeAdjustment = pdfDictValue(document.objects, dict, 'SA');
    if (typeof strokeAdjustment !== 'undefined' && typeof strokeAdjustment !== 'boolean') {
        return 'unsupported';
    }
    const textKnockout = pdfDictValue(document.objects, dict, 'TK');
    if (typeof textKnockout !== 'undefined' && typeof textKnockout !== 'boolean') {
        return 'unsupported';
    }
    const transferFunctionValue = dict.entries[typeof dict.entries.TR2 === 'undefined' ? 'TR' : 'TR2'];
    if (typeof transferFunctionValue !== 'undefined' && !resolvePdfTransferFunction(document.objects, transferFunctionValue)) {
        return 'unsupported';
    }
    const blackGenerationValue = dict.entries[typeof dict.entries.BG2 === 'undefined' ? 'BG' : 'BG2'];
    if (typeof blackGenerationValue !== 'undefined' && !resolvePdfTransferFunction(document.objects, blackGenerationValue)) {
        return 'unsupported';
    }
    const undercolorRemovalValue = dict.entries[typeof dict.entries.UCR2 === 'undefined' ? 'UCR' : 'UCR2'];
    if (typeof undercolorRemovalValue !== 'undefined' && !resolvePdfTransferFunction(document.objects, undercolorRemovalValue)) {
        return 'unsupported';
    }
    const halftone = pdfDictValue(document.objects, dict, 'HT');
    if (typeof halftone !== 'undefined' && !resolvePdfHalftone(document.objects, halftone)) {
        return 'unsupported';
    }
    const font = pdfDictValue(document.objects, dict, 'Font');
    if (typeof font !== 'undefined') {
        if (!Array.isArray(font) || font.length < 2 || !isPdfName(font[0]) || typeof font[1] !== 'number') {
            return 'unsupported';
        }
    }
    const blackPointCompensation = pdfNameValue(pdfDictValue(document.objects, dict, 'UseBlackPtComp'));
    if (typeof pdfDictValue(document.objects, dict, 'UseBlackPtComp') !== 'undefined'
        && blackPointCompensation !== 'ON'
        && blackPointCompensation !== 'OFF'
        && blackPointCompensation !== 'Default') {
        return 'unsupported';
    }
    const fillAlpha = pdfDictValue(document.objects, dict, 'ca');
    const strokeAlpha = pdfDictValue(document.objects, dict, 'CA');
    return (typeof fillAlpha === 'undefined' || numericUnitValue(fillAlpha))
        && (typeof strokeAlpha === 'undefined' || numericUnitValue(strokeAlpha))
        ? 'supported'
        : 'unsupported';
}
function unsupportedExtGStateResources(document: PdfDocumentModel, extGState: unknown): UnsupportedExtGStateResource[] {
    const states = isPdfDict(extGState) ? extGState : undefined;
    if (!states) {
        return [{ name: 'ExtGState' }];
    }
    return Object.entries(states.entries).flatMap(([name, value]) => {
        const state = pdfDictValue(document.objects, states, name);
        return extGStateSupportStatus(document, state) === 'supported'
            ? []
            : [{
                    name,
                    ...(isPdfRef(value) ? { objectNumber: value.objectNumber } : {}),
                }];
    });
}
function analyzeFontResourceConformance(document: PdfDocumentModel, resources: unknown, pageNumber: number, issues: PdfCapabilityIssue[]): void {
    const resourceDict = isPdfDict(resources) ? resources : undefined;
    const fontResources = resourceDict
        ? pdfDictFromValue(pdfDictValue(document.objects, resourceDict, 'Font'))
        : null;
    if (!fontResources) {
        return;
    }
    for (const [name, value] of Object.entries(fontResources.entries)) {
        const font = pdfDictFromValue(resolvePdfValue(document.objects, value));
        if (!font) {
            continue;
        }
        const subtype = pdfNameValue(pdfDictValue(document.objects, font, 'Subtype'));
        const fontRef = isPdfRef(value) ? value : null;
        if (subtype === 'Type3') {
            const charProcs = pdfDictFromValue(pdfDictValue(document.objects, font, 'CharProcs'));
            if (!charProcs || Object.keys(charProcs.entries).length === 0) {
                addUniqueCapabilityIssue(issues, {
                    feature: 'font-glyph-outlines',
                    status: 'unsupported',
                    detail: `Type3 font resource ${name} has no CharProcs dictionary, so glyph outlines cannot be rendered by the native PDF 2.0 renderer.`,
                    pageNumber,
                    ...optionalField('objectNumber', fontRef?.objectNumber),
                });
            }
            continue;
        }
        if (subtype !== 'Type0') {
            continue;
        }
        const descendants = pdfDictValue(document.objects, font, 'DescendantFonts');
        if (Array.isArray(descendants) && descendants.length > 0) {
            continue;
        }
        const issue: PdfCapabilityIssue = {
            feature: 'font-type0-descendantfonts',
            status: 'unsupported',
            detail: 'Type0 font DescendantFonts must be a non-empty array in PDF 2.0; the native parser does not repair malformed descendant references.',
            pageNumber,
        };
        if (fontRef) {
            issue.objectNumber = fontRef.objectNumber;
        }
        addUniqueCapabilityIssue(issues, issue);
    }
}
export function analyzePdfPageResourceCapabilities(document: PdfDocumentModel, page: PdfPageModel, issues: PdfCapabilityIssue[]): void {
    const resources = page.resources;
    analyzeFontResourceConformance(document, resources, page.pageNumber, issues);
    const extGState = isPdfDict(resources) ? pdfDictValue(document.objects, resources, 'ExtGState') : undefined;
    for (const unsupported of typeof extGState === 'undefined' ? [] : unsupportedExtGStateResources(document, extGState)) {
        addUniqueCapabilityIssue(issues, {
            feature: 'graphics-state-transparency',
            status: 'unsupported',
            detail: `ExtGState resource ${unsupported.name} uses transparency parameters outside the modeled PDF 2.0 graphics-state subset.`,
            pageNumber: page.pageNumber,
            ...optionalField('objectNumber', unsupported.objectNumber),
        });
    }
    const resourceDict = isPdfDict(resources) ? resources : null;
    for (const unsupported of unsupportedPdfPatternOrShadingResources(document.objects, resourceDict)) {
        addUniqueCapabilityIssue(issues, {
            feature: 'page-shading-patterns',
            status: 'unsupported',
            detail: `${unsupported.kind} resource ${unsupported.name} uses a Pattern/Shading combination outside the supported native PDF 2.0 shading model.`,
            pageNumber: page.pageNumber,
            ...optionalField('objectNumber', unsupported.objectNumber),
        });
    }
}
