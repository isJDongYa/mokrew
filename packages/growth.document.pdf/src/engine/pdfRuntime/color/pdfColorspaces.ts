// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/color/pdfColorspaces.mjs
import { colorFromAlternateComponents, colorFromRawOperands, } from './pdfColorConversion.js';
import { pdfDictFromValue as dictFromValue, pdfNumericValue as numericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfCieImageColorSpace } from './pdfCieColorspaces.js';
export { indexedColorToRgb } from './pdfColorConversion.js';
function dictValue(context, dict, key) {
    if (!dict) {
        return undefined;
    }
    return context.resolveValue(dict.entries[key]);
}
function colorSpaceName(value) {
    if (isPdfName(value)) {
        const aliases = {
            RGB: 'DeviceRGB',
            G: 'DeviceGray',
            CMYK: 'DeviceCMYK',
        };
        return aliases[value.value] ?? value.value;
    }
    if (Array.isArray(value) && isPdfName(value[0])) {
        return value[0].value;
    }
    return undefined;
}
function normalizeDeviceColorSpaceName(name) {
    if (name === 'DeviceRGB' || name === 'RGB')
        return 'DeviceRGB';
    if (name === 'DeviceGray' || name === 'G')
        return 'DeviceGray';
    if (name === 'DeviceCMYK' || name === 'CMYK')
        return 'DeviceCMYK';
    return null;
}
function resolvePdfDeviceColorSpace(context, value) {
    const resolved = typeof value === 'undefined' ? undefined : context.resolveValue(value);
    if (isPdfName(resolved)) {
        return normalizeDeviceColorSpaceName(resolved.value);
    }
    if (Array.isArray(resolved) && isPdfName(resolved[0])) {
        const kind = resolved[0].value;
        const direct = normalizeDeviceColorSpaceName(kind);
        if (direct) {
            return direct;
        }
    }
    return null;
}
function lookupBytes(context, value) {
    const resolved = typeof value === 'undefined' ? undefined : context.resolveValue(value);
    if (typeof resolved === 'string') {
        return Buffer.from(resolved, 'latin1');
    }
    if (isPdfStream(resolved)) {
        return context.decodeStream(resolved);
    }
    return Buffer.alloc(0);
}
export function pdfColorComponentCount(space) {
    if (space.kind === 'DeviceCMYK' || space.kind === 'ICCBased' || space.kind === 'DeviceN') {
        return space.components ?? space.colorantNames?.length ?? 4;
    }
    return ['DeviceRGB','CalRGB','Lab'].includes(space.kind) ? 3 : 1;
}
function baseColorRange(space, count) {
    if (space.kind === 'Lab') return [0, 100, ...space.range];
    if (space.kind === 'ICCBased') return space.range;
    return Array.from({ length: count }, () => [0, 1]).flat();
}
export function resolvePdfImageColorSpace(context, value, depth = 0) {
    if (depth > 16) return null;
    const resolved = typeof value === 'undefined' ? undefined : context.resolveValue(value);
    const direct = resolvePdfDeviceColorSpace(context, resolved);
    if (direct) {
        return context.proofSpace?.alternate.kind === direct ? context.proofSpace : { kind: direct };
    }
    const cie = resolvePdfCieImageColorSpace(context, resolved, (alternate) => resolvePdfImageColorSpace(context, alternate, depth + 1));
    if (cie) {
        return cie;
    }
    if (Array.isArray(resolved) && isPdfName(resolved[0]) && (resolved[0].value === 'Indexed' || resolved[0].value === 'I')) {
        const baseSpace = resolvePdfImageColorSpace(context, resolved[1], depth + 1);
        const highValue = numericValue(context.resolveValue(resolved[2]));
        if (!baseSpace || baseSpace.kind === 'Indexed' || !Number.isInteger(highValue) || highValue < 0 || highValue > 255) return null;
        const baseComponents = pdfColorComponentCount(baseSpace);
        const lookup = lookupBytes(context, resolved[3]);
        if (lookup.length < (highValue + 1) * baseComponents) return null;
        return {
            kind: 'Indexed',
            base: baseSpace.kind,
            baseSpace,
            baseComponents,
            baseRange: baseColorRange(baseSpace, baseComponents),
            highValue,
            lookup,
        };
    }
    return null;
}
export function resolvedColorSpaceName(context, value) {
    const resolved = resolvePdfImageColorSpace(context, value);
    if (!resolved) {
        return colorSpaceName(value);
    }
    return resolved.kind === 'Indexed' ? `Indexed/${resolved.base}` : resolved.kind;
}
function colorSpaceResourceValue(context, resources, name) {
    const colorSpaces = dictFromValue(dictValue(context, resources, 'ColorSpace'));
    const device = normalizeDeviceColorSpaceName(name);
    if (device) {
        const fallback = { kind: 'name', value: device };
        const defaultValue = dictValue(context, colorSpaces, 'Default' + device.slice(6));
        const replacement = resolvePdfImageColorSpace(context, defaultValue);
        const channels = pdfColorComponentCount({kind:device});
        return replacement && !['Indexed','Lab'].includes(replacement.kind) && pdfColorComponentCount(replacement) === channels
            ? defaultValue : fallback;
    }
    if (name === 'Pattern') return { kind: 'name', value: name };
    return colorSpaces ? dictValue(context, colorSpaces, name) : undefined;
}
export function resolvePdfPaintingColorSpace(context, resources, name) {
    const value = colorSpaceResourceValue(context, resources, name) ?? { kind: 'name', value: name };
    const resolved = context.resolveValue(value);
    if (isPdfName(resolved) && resolved.value === 'Pattern') {
        return { kind: 'Pattern', base: null };
    }
    if (Array.isArray(resolved) && isPdfName(resolved[0]) && resolved[0].value === 'Pattern') {
        return { kind: 'Pattern', base: resolvePdfImageColorSpace(context, resolved[1]) };
    }
    if (Array.isArray(resolved) && isPdfName(resolved[0]) && resolved[0].value === 'Separation') {
        return {
            kind: 'Separation',
            colorantName: isPdfName(resolved[1]) ? resolved[1].value : undefined,
            alternate: resolvePdfImageColorSpace(context, resolved[2]),
            tintTransform: resolved[3],
        };
    }
    if (Array.isArray(resolved) && isPdfName(resolved[0]) && resolved[0].value === 'DeviceN') {
        const names = context.resolveValue(resolved[1]);
        const colorantNames = Array.isArray(names)
            ? names.filter(isPdfName).map((entry) => entry.value)
            : [];
        return {
            kind: 'DeviceN',
            colorantNames,
            alternate: resolvePdfImageColorSpace(context, resolved[2]),
            tintTransform: resolved[3],
            attributes: dictFromValue(context.resolveValue(resolved[4])),
        };
    }
    return resolvePdfImageColorSpace(context, resolved);
}
export function colorFromOperandsForColorSpace(context, resources, colorSpaceNameValue, operands) {
    const numbers = operands.filter((entry) => typeof entry === 'number' && Number.isFinite(entry));
    const colorSpace = resolvePdfPaintingColorSpace(context, resources, colorSpaceNameValue);
    if (!colorSpace) {
        return colorFromRawOperands(operands);
    }
    return colorFromPdfPaintingSpace(context,colorSpace,numbers);
}
export function pdfSpaceUsesProfile(space) {
    return Boolean(space && (space.transform || pdfSpaceUsesProfile(space.alternate ?? space.baseSpace)));
}
export function colorFromPdfPaintingSpace(context, colorSpace, numbers) {
    if (colorSpace.kind === 'Pattern') {
        return colorFromAlternateComponents(colorSpace.base, numbers, context.renderingIntent);
    }
    if (colorSpace.kind === 'Separation') {
        const tint = numbers[numbers.length - 1] ?? 0;
        const transformed = context.evaluateFunction(colorSpace.tintTransform, [Math.min(1, Math.max(0, tint))]);
        return colorFromAlternateComponents(colorSpace.alternate, transformed ?? [tint], context.renderingIntent);
    }
    if (colorSpace.kind === 'DeviceN') {
        const tintCount = Math.max(1, colorSpace.colorantNames.length);
        const tints = numbers.slice(-tintCount).map(tint => Math.min(1, Math.max(0, tint)));
        const transformed = context.evaluateFunction(colorSpace.tintTransform, tints);
        return colorFromAlternateComponents(colorSpace.alternate, transformed ?? tints, context.renderingIntent);
    }
    return colorFromAlternateComponents(colorSpace, numbers.slice(-pdfColorComponentCount(colorSpace)), context.renderingIntent);
}
