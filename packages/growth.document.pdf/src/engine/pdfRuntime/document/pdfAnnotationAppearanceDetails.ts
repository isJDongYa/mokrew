// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfAnnotationAppearanceDetails.mjs
import { pdfActiveMember } from './pdfFieldUse.js';
import { pdfNameValue, pdfNumberArray, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefKey, pdfStructureResolvedDict, pdfStructureResolvedValue, pdfStructureStringValue, } from './pdfDocumentStructureHelpers.js';
function refSnapshot(value) {
    return isPdfRef(value) ? pdfStructureRefKey(value) ?? undefined : undefined;
}
export function extractPdfAnnotationBorderStyle(document, value) {
    const borderStyle = pdfStructureResolvedDict(document, value);
    if (!borderStyle) {
        return undefined;
    }
    const raw=key=>pdfStructureResolvedValue(document,borderStyle.entries[key]);
    const width = pdfNumericValue(raw('W'));
    const style = pdfNameValue(raw('S')) ?? undefined;
    const dashPattern = pdfNumberArray(pdfActiveMember('border','D',raw)) ?? undefined;
    const snapshot = {};
    if (typeof width === 'number') {
        snapshot.width = width;
    }
    if (style) {
        snapshot.style = style;
    }
    if (dashPattern) {
        snapshot.dashPattern = dashPattern;
    }
    return Object.keys(snapshot).length > 0 ? snapshot : undefined;
}
export function extractPdfAnnotationBorderEffect(document, value) {
    const borderEffect = pdfStructureResolvedDict(document, value);
    if (!borderEffect) {
        return undefined;
    }
    const raw=key=>pdfStructureResolvedValue(document,borderEffect.entries[key]);
    const style = pdfNameValue(raw('S')) ?? undefined;
    const intensity = pdfNumericValue(pdfActiveMember('effect','I',raw));
    const snapshot = {};
    if (style) {
        snapshot.style = style;
    }
    if (typeof intensity === 'number') {
        snapshot.intensity = intensity;
    }
    return Object.keys(snapshot).length > 0 ? snapshot : undefined;
}
export function extractPdfAnnotationIconFit(document, value) {
    const fit = pdfStructureResolvedDict(document, value);
    if (!fit) return undefined;
    const resolve = key => pdfStructureResolvedValue(document, fit.entries[key]);
    const scaleWhen = pdfNameValue(resolve('SW'));
    const scaleType = pdfNameValue(resolve('S'));
    const alignment = pdfNumberArray(resolve('A'));
    return {
        scaleWhen: ['A', 'B', 'S', 'N'].includes(scaleWhen) ? scaleWhen : 'A',
        scaleType: scaleType === 'A' ? 'A' : 'P',
        alignment: alignment?.length === 2 ? alignment.map(value => Math.max(0, Math.min(1, value))) : [.5, .5],
        fitBounds: resolve('FB') === true,
    };
}
export function extractPdfAnnotationAppearanceCharacteristics(document, value) {
    const characteristics = pdfStructureResolvedDict(document, value);
    if (!characteristics) {
        return undefined;
    }
    const snapshot = {};
    const rotation = pdfNumericValue(characteristics.entries.R);
    const borderColor = pdfNumberArray(characteristics.entries.BC);
    const backgroundColor = pdfNumberArray(characteristics.entries.BG);
    const normalCaption = pdfStructureStringValue(characteristics.entries.CA);
    const rolloverCaption = pdfStructureStringValue(characteristics.entries.RC);
    const alternateCaption = pdfStructureStringValue(characteristics.entries.AC);
    const normalIconRef = refSnapshot(characteristics.entries.I);
    const rolloverIconRef = refSnapshot(characteristics.entries.RI);
    const alternateIconRef = refSnapshot(characteristics.entries.IX);
    const iconFit = extractPdfAnnotationIconFit(document, characteristics.entries.IF);
    if (typeof rotation === 'number') {
        snapshot.rotation = rotation;
    }
    if (borderColor) {
        snapshot.borderColor = borderColor;
    }
    if (backgroundColor) {
        snapshot.backgroundColor = backgroundColor;
    }
    if (normalCaption) {
        snapshot.normalCaption = normalCaption;
    }
    if (rolloverCaption) {
        snapshot.rolloverCaption = rolloverCaption;
    }
    if (alternateCaption) {
        snapshot.alternateCaption = alternateCaption;
    }
    if (normalIconRef) {
        snapshot.normalIconRef = normalIconRef;
    }
    if (rolloverIconRef) {
        snapshot.rolloverIconRef = rolloverIconRef;
    }
    if (alternateIconRef) {
        snapshot.alternateIconRef = alternateIconRef;
    }
    if (iconFit) snapshot.iconFit = iconFit;
    return Object.keys(snapshot).length > 0 ? snapshot : undefined;
}
