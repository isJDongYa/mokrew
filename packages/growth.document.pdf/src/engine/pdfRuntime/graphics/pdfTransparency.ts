// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/graphics/pdfTransparency.mjs
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue, pdfNumberArray, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { resolvePdfSoftMaskTransferFunction } from './pdfSoftMaskTransferFunctions.js';
const PDF_BLEND_MODES = new Set([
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
export function isPdfBlendMode(value) {
    return PDF_BLEND_MODES.has(value);
}
export function pdfBlendModeFromValue(value) {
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
function refSnapshot(value) {
    return value ? objectKey(value.objectNumber, value.generationNumber).replace(' ', ':') : undefined;
}
function colorSpaceName(value) {
    const name = pdfNameValue(value);
    if (name) {
        return name;
    }
    if (Array.isArray(value)) {
        return pdfNameValue(value[0]) ?? undefined;
    }
    return undefined;
}
function transparencyGroupDict(objects, value) {
    const resolved = resolvePdfValue(objects, value);
    return isPdfDict(resolved) ? resolved : null;
}
export function resolvePdfTransparencyGroup(objects, value, fallbackBBox, sourceRef) {
    const group = transparencyGroupDict(objects, value);
    if (!group || pdfNameValue(group.entries.S) !== 'Transparency') {
        return null;
    }
    const bbox = pdfNumberArray(group.entries.BBox) ?? fallbackBBox;
    return {
        ...(sourceRef ? { ref: refSnapshot(sourceRef) } : {}),
        ...(bbox && bbox.length >= 4 ? { bbox: [bbox[0] ?? 0, bbox[1] ?? 0, bbox[2] ?? 0, bbox[3] ?? 0] } : {}),
        ...(colorSpaceName(group.entries.CS) ? { colorSpace: colorSpaceName(group.entries.CS) } : {}),
        isolated: group.entries.I === true,
        knockout: group.entries.K === true,
    };
}
function groupFromSoftMaskSource(objects, value, resolveCommands) {
    const sourceRef = isPdfRef(value) ? value : null;
    const resolved = resolvePdfValue(objects, value);
    const source = isPdfStream(resolved) ? resolved : null;
    if (!source) {
        return undefined;
    }
    const bbox = pdfNumberArray(source.dict.entries.BBox);
    const fallbackBBox = bbox && bbox.length >= 4
        ? [bbox[0] ?? 0, bbox[1] ?? 0, bbox[2] ?? 0, bbox[3] ?? 0]
        : undefined;
    const commands = resolveCommands?.(source);
    const group = resolvePdfTransparencyGroup(objects, source.dict.entries.Group, fallbackBBox, sourceRef) ?? {
        ...(sourceRef ? { ref: refSnapshot(sourceRef) } : {}),
        ...(fallbackBBox ? { bbox: fallbackBBox } : {}),
        isolated: false,
        knockout: false,
    };
    return commands ? { ...group, commands } : group;
}
export function resolvePdfSoftMask(objects, value, resolveGroupCommands) {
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
        ? { kind: 'identity' }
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
