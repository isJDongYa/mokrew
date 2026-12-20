// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfAnnotationAppearanceResolver.mjs
import { pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumberArray, pdfNumericValue, pdfStreamFromValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { usePdfBorderStyle } from './pdfAnnotationSemantics.js';
import { isStandardPdfAnnotationSubtype } from './pdfAnnotationTypes.js';
export function pdfAnnotationIsVisible(annotation, usage = 'View', objects) {
    const flags = pdfNumericValue(objects ? pdfDictValue(objects, annotation, 'F') : annotation.entries.F) ?? 0;
    const subtype=pdfNameValue(objects ? pdfDictValue(objects,annotation,'Subtype') : annotation.entries.Subtype);
    return (flags & 2) === 0 && ((flags & 1) === 0 || isStandardPdfAnnotationSubtype(subtype))
        && (usage === 'Print' ? (flags & 4) !== 0 : (flags & 32) === 0);
}
export function pdfAnnotationSubtype(annotation) {
    return pdfNameValue(annotation.entries.Subtype);
}
export function pdfAnnotationIsWidget(annotation) {
    return pdfAnnotationSubtype(annotation) === 'Widget';
}
export function pdfAnnotationBorderWidth(document, annotation) {
    const borderStyle = pdfDictFromValue(resolvePdfValue(document.objects, annotation.entries.BS));
    const styleWidth = pdfNumericValue(pdfDictValue(document.objects, borderStyle, 'W'));
    if (usePdfBorderStyle(document,annotation.entries)) return Math.max(0, styleWidth ?? 1);
    const border = pdfDictValue(document.objects, annotation, 'Border');
    return Math.max(0, Array.isArray(border) ? pdfNumericValue(resolvePdfValue(document.objects, border[2])) ?? 1 : 1);
}
export function pdfAnnotationRequiresPaintedAppearance(document, annotation) {
    if (!pdfAnnotationIsVisible(annotation, 'View', document.objects)) {
        return false;
    }
    const subtype = pdfNameValue(pdfDictValue(document.objects, annotation, 'Subtype'));
    if (subtype === 'Popup') return false;
    return subtype !== 'Link'
        || pdfAnnotationBorderWidth(document, annotation) > 0;
}
export function pdfAnnotationAppearanceValue(objects,annotation,phase='N') {
    // A popup is shown by the viewer and cannot have an appearance stream of its own.
    if (pdfNameValue(pdfDictValue(objects, annotation, 'Subtype')) === 'Popup') return null;
    const appearance = pdfDictFromValue(resolvePdfValue(objects, annotation.entries.AP));
    const entry=appearance?.entries[phase] ?? appearance?.entries.N;
    const direct = pdfStreamFromValue(resolvePdfValue(objects, entry));
    if (direct) {
        return entry;
    }
    const states = pdfDictFromValue(resolvePdfValue(objects, entry));
    if (!states) {
        return null;
    }
    const stateName = pdfNameValue(pdfDictValue(objects, annotation, 'AS'));
    const matches=value=>Boolean(pdfStreamFromValue(resolvePdfValue(objects,value)));
    if (stateName) return matches(states.entries[stateName]) ? states.entries[stateName] : null;
    if (matches(states.entries.Off)) return states.entries.Off;
    const candidates=Object.values(states.entries).filter(matches);
    if (candidates.length===1) return candidates[0];
    return null;
}
export function normalPdfAnnotationAppearanceValue(objects,annotation) {
    return pdfAnnotationAppearanceValue(objects,annotation);
}
export function pdfAnnotationAppearanceStream(objects,annotation,phase) {
    return pdfStreamFromValue(resolvePdfValue(objects,pdfAnnotationAppearanceValue(objects,annotation,phase)));
}
export function normalPdfAnnotationAppearanceStream(objects, annotation) {
    return pdfAnnotationAppearanceStream(objects,annotation,'N');
}
export function pdfAnnotationHasNormalAppearance(objects, annotation) {
    return Boolean(normalPdfAnnotationAppearanceStream(objects, annotation));
}
function acroFormDict(document) {
    return pdfDictFromValue(resolvePdfValue(document.objects, document.catalog.entries.AcroForm));
}
function inheritedFieldValue(document, field, key) {
    const visited = new Set();
    while (field && !visited.has(field)) {
        if (typeof field.entries[key] !== 'undefined') return field.entries[key];
        visited.add(field);
        field = pdfDictFromValue(resolvePdfValue(document.objects, field.entries.Parent));
    }
}
function textWidgetHasGeneratedAppearanceInputs(document, annotation) {
    const fieldType = pdfNameValue(inheritedFieldValue(document, annotation, 'FT'));
    if (fieldType !== 'Tx') {
        return false;
    }
    const rect = pdfNumberArray(pdfDictValue(document.objects, annotation, 'Rect'));
    if (!rect || rect.length < 4) {
        return false;
    }
    const value = resolvePdfValue(document.objects, inheritedFieldValue(document, annotation, 'V'))
        ?? resolvePdfValue(document.objects, inheritedFieldValue(document, annotation, 'DV'));
    return typeof value === 'undefined'
        || typeof value === 'string'
        || typeof value === 'number'
        || typeof value === 'boolean';
}
function buttonWidgetHasGeneratedAppearanceInputs(document, annotation) {
    const fieldType = pdfNameValue(inheritedFieldValue(document, annotation, 'FT'));
    if (fieldType !== 'Btn') {
        return false;
    }
    const flags = pdfNumericValue(inheritedFieldValue(document, annotation, 'Ff')) ?? 0;
    const pushButton = (flags & 65536) !== 0;
    return !pushButton || Boolean(pdfPushButtonAppearanceIcon(document, annotation));
}
export function pdfPushButtonAppearanceIcon(document, annotation, phase = 'N') {
    const { objects } = document;
    if (pdfNameValue(resolvePdfValue(objects, inheritedFieldValue(document, annotation, 'FT'))) !== 'Btn') return;
    const flags = pdfNumericValue(resolvePdfValue(objects, inheritedFieldValue(document, annotation, 'Ff'))) ?? 0;
    if (!(flags & (1 << 16))) return;
    const characteristics = pdfDictFromValue(pdfDictValue(objects, annotation, 'MK'));
    if (pdfNumericValue(pdfDictValue(objects, characteristics, 'TP')) !== 1) return;
    const selected = phase === 'R' ? 'RI' : phase === 'D' ? 'IX' : 'I';
    for (const key of new Set([selected, 'I'])) {
        const value = characteristics.entries[key];
        const stream = pdfStreamFromValue(resolvePdfValue(objects, value));
        if (stream && pdfNameValue(pdfDictValue(objects, stream.dict, 'Subtype')) === 'Form') {
            return { characteristics, value, stream };
        }
    }
}
export function pdfGeneratedFreeTextInputs(document, annotation) {
    if (pdfAnnotationSubtype(annotation)!=='FreeText' || annotation.entries.AP || annotation.entries.RC
        || annotation.entries.RD || annotation.entries.CL || annotation.entries.Rotate || annotation.entries.Q) return;
    const values = Object.fromEntries(['Rect','Contents','DA','BS','C','IC','CA'].map(key=>
        [key,pdfDictValue(document.objects,annotation,key)]));
    const {Contents,DA,Rect}=values;
    if (typeof Contents!=='string' || !/^[\x09\x0a\x0d\x20-\x7e\xa0-\xff]{1,8192}$/u.test(Contents)
        || typeof DA!=='string' || DA.length>256 || !/^\/(?:Helv|Helvetica)\s+\d+(?:\.\d+)?\s+Tf(?:\s+[\d.]+){1,3}\s+(?:rg|g)\s*$/u.test(DA.trim())
        || !Array.isArray(Rect) || Rect.length!==4 || !Rect.every(Number.isFinite)
        || Rect[2]<=Rect[0] || Rect[3]<=Rect[1]) return;
    return values;
}

export function pdfAnnotationSupportsGeneratedAppearance(document, annotation, usage = 'View') {
    if (!pdfAnnotationIsVisible(annotation, usage, document.objects)) {
        return false;
    }
    const rect = pdfNumberArray(pdfDictValue(document.objects, annotation, 'Rect'));
    if (!rect || rect.length < 4) {
        return false;
    }
    if (pdfAnnotationIsWidget(annotation)) {
        return textWidgetHasGeneratedAppearanceInputs(document, annotation)
            || buttonWidgetHasGeneratedAppearanceInputs(document, annotation);
    }
    return pdfAnnotationSubtype(annotation) === 'Square' || Boolean(pdfGeneratedFreeTextInputs(document,annotation));
}
export function pdfAcroFormDefaultAppearance(document) {
    const value = acroFormDict(document)?.entries.DA;
    return typeof value === 'string' ? value : null;
}
export function pdfAcroFormDefaultResources(document) {
    const form = acroFormDict(document);
    return pdfDictFromValue(resolvePdfValue(document.objects, form?.entries.DR));
}
export function inheritedPdfFormFieldValue(document, field, key) {
    return inheritedFieldValue(document, field, key);
}
