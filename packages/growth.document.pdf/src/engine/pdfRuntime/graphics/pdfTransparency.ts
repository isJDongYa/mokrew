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
import type { PdfBlendMode, PdfRenderOpSnapshot, PdfSoftMaskSnapshot, PdfTransparencyGroupSnapshot } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue, pdfNumberArray, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { resolvePdfSoftMaskTransferFunction } from './pdfSoftMaskTransferFunctions.js';
const PDF_BLEND_MODES = new Set<string>([
    'Normal',
    'Compatible',
    'Multiply',
    'Screen',
    'Overlay',
    'Darken',
    'Lighten',
    'ColorDodge',
    'ColorBurn',
    'HardLight',
    'SoftLight',
    'Difference',
    'Exclusion',
    'Hue',
    'Saturation',
    'Color',
    'Luminosity',
]);
export function isPdfBlendMode(value: string): value is PdfBlendMode {
    return PDF_BLEND_MODES.has(value);
}
export function pdfBlendModeFromValue(value: PdfValue | undefined): PdfBlendMode | null {
    if (typeof value === 'undefined') {
        return null;
    }
    if (isPdfName(value)) {
        return isPdfBlendMode(value.value) ? value.value : null;
    }
    if (Array.isArray(value)) {
        for (const entry of value) {
            if (isPdfName(entry) && isPdfBlendMode(entry.value)) {
                return entry.value;
            }
        }
    }
    return null;
}
function refSnapshot(value: PdfRefValue | null): string | undefined {
    return value ? objectKey(value.objectNumber, value.generationNumber).replace(' ', ':') : undefined;
}
function colorSpaceName(value: PdfValue | undefined): string | undefined {
    const name = pdfNameValue(value);
    if (name) {
        return name;
    }
    if (Array.isArray(value)) {
        return pdfNameValue(value[0]) ?? undefined;
    }
    return undefined;
}
function transparencyGroupDict(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): PdfDictValue | null {
    const resolved = resolvePdfValue(objects, value);
    return isPdfDict(resolved) ? resolved : null;
}
export function resolvePdfTransparencyGroup(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined, fallbackBBox?: [number, number, number, number], sourceRef?: PdfRefValue | null): PdfTransparencyGroupSnapshot | null {
    const group = transparencyGroupDict(objects, value);
    if (!group || pdfNameValue(group.entries.S) !== 'Transparency') {
        return null;
    }
    const bbox = pdfNumberArray(group.entries.BBox) ?? fallbackBBox;
    return {
        ...(sourceRef ? { ...optionalField('ref', refSnapshot(sourceRef)) } : {}),
        ...(bbox && bbox.length >= 4 ? { bbox: [bbox[0] ?? 0, bbox[1] ?? 0, bbox[2] ?? 0, bbox[3] ?? 0] } : {}),
        ...(colorSpaceName(group.entries.CS) ? { ...optionalField('colorSpace', colorSpaceName(group.entries.CS)) } : {}),
        isolated: group.entries.I === true,
        knockout: group.entries.K === true,
    };
}
function groupFromSoftMaskSource(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined, resolveCommands?: (stream: PdfStreamValue) => PdfRenderOpSnapshot[]): PdfTransparencyGroupSnapshot | undefined {
    const sourceRef = isPdfRef(value) ? value : null;
    const resolved = resolvePdfValue(objects, value);
    const source = isPdfStream(resolved) ? resolved : null;
    if (!source) {
        return undefined;
    }
    const bbox = pdfNumberArray(source.dict.entries.BBox);
    const fallbackBBox: [number,number,number,number]|undefined = bbox && bbox.length >= 4
        ? [bbox[0] ?? 0, bbox[1] ?? 0, bbox[2] ?? 0, bbox[3] ?? 0]
        : undefined;
    const commands = resolveCommands?.(source);
    const group = resolvePdfTransparencyGroup(objects, source.dict.entries.Group, fallbackBBox, sourceRef) ?? {
        ...optionalField('ref', sourceRef ? refSnapshot(sourceRef) : undefined),
        ...(fallbackBBox ? { bbox: fallbackBBox } : {}),
        isolated: false,
        knockout: false,
    };
    return commands ? { ...group, commands } : group;
}
export function resolvePdfSoftMask(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined, resolveGroupCommands?: (stream: PdfStreamValue) => PdfRenderOpSnapshot[]): PdfSoftMaskSnapshot | null | undefined {
    if (typeof value === 'undefined') {
        return undefined;
    }
    if (pdfNameValue(value) === 'None') {
        return null;
    }
    const softMask = transparencyGroupDict(objects, value);
    const subtype = pdfNameValue(softMask?.entries.S);
    if (!softMask || (subtype !== 'Alpha' && subtype !== 'Luminosity')) {
        return undefined;
    }
    const group = groupFromSoftMaskSource(objects, softMask.entries.G, resolveGroupCommands);
    const backdropColor = pdfNumberArray(softMask.entries.BC) ?? undefined;
    const transferFunction = pdfNameValue(softMask.entries.TR) === 'Identity'
        ? { kind: 'identity' as const }
        : resolvePdfSoftMaskTransferFunction(objects, softMask.entries.TR);
    if (transferFunction === null) {
        return undefined;
    }
    return {
        subtype,
        ...(group ? { group } : {}),
        ...(backdropColor ? { backdropColor } : {}),
        ...(transferFunction ? { transferFunction } : {}),
    };
}
