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
import type {PdfValue} from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfColorContext, PdfColorDict, PdfDeviceColorSpaceName, PdfImageColorSpace, PdfPaintingColorSpace } from '../pdfTypes.js';
import { colorFromAlternateComponents, colorFromRawOperands, } from './pdfColorConversion.js';
import { pdfDictFromValue as dictFromValue, pdfNumericValue as numericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfColorComponentCount } from './pdfColorComponents.js';
import { resolvePdfCieImageColorSpace } from './pdfCieColorspaces.js';
export { indexedColorToRgb } from './pdfColorConversion.js';
function dictValue(context: PdfColorContext, dict: PdfColorDict | null | undefined, key: string): PdfValue | undefined {
    if (!dict) {
        return undefined;
    }
    return context.resolveValue(dict.entries[key]);
}
function colorSpaceName(value: PdfValue | undefined): string | undefined {
    if (isPdfName(value)) {
        const aliases: Record<string, string> = {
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
function normalizeDeviceColorSpaceName(name: string | undefined): PdfDeviceColorSpaceName | null {
    if (name === 'DeviceRGB' || name === 'RGB')
        return 'DeviceRGB';
    if (name === 'DeviceGray' || name === 'G')
        return 'DeviceGray';
    if (name === 'DeviceCMYK' || name === 'CMYK')
        return 'DeviceCMYK';
    return null;
}
function resolvePdfDeviceColorSpace(context: PdfColorContext, value: PdfValue | undefined): PdfDeviceColorSpaceName | null {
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
function lookupBytes(context: PdfColorContext, value: PdfValue | undefined): Buffer {
    const resolved = typeof value === 'undefined' ? undefined : context.resolveValue(value);
    if (typeof resolved === 'string') {
        return Buffer.from(resolved, 'latin1');
    }
    if (isPdfStream(resolved)) {
        return context.decodeStream(resolved);
    }
    return Buffer.alloc(0);
}
function baseColorRange(space: PdfImageColorSpace, count: number) {
    if (space.kind === 'Lab') return [0, 100, ...space.range];
    if (space.kind === 'ICCBased') return space.range;
    return Array.from({ length: count }, () => [0, 1]).flat();
}
export function resolvePdfImageColorSpace(context: PdfColorContext, value: PdfValue | undefined, depth = 0): PdfImageColorSpace | null {
    if (depth > 16) return null;
    const resolved = typeof value === 'undefined' ? undefined : context.resolveValue(value);
    const direct = resolvePdfDeviceColorSpace(context, resolved);
    if (direct) {
        const proof=context.proofSpace;
        return proof?.kind === 'ICCBased' && proof.alternate.kind === direct ? proof : { kind: direct };
    }
    const cie = resolvePdfCieImageColorSpace(context, resolved, (alternate) => resolvePdfImageColorSpace(context, alternate, depth + 1));
    if (cie) {
        return cie;
    }
    if (Array.isArray(resolved) && isPdfName(resolved[0]) && (resolved[0].value === 'Indexed' || resolved[0].value === 'I')) {
        const baseSpace = resolvePdfImageColorSpace(context, resolved[1], depth + 1);
        const highValue = numericValue(context.resolveValue(resolved[2]));
        if (!baseSpace || baseSpace.kind === 'Indexed' || highValue===null || !Number.isInteger(highValue) || highValue < 0 || highValue > 255) return null;
        const baseComponents = pdfColorComponentCount(baseSpace);
        const lookup = lookupBytes(context, resolved[3]);
        if (lookup.length < (highValue + 1) * baseComponents) return null;
        return {
            kind: 'Indexed',
            base: baseSpace.kind,
            baseSpace,
            baseComponents,
            baseRange: baseColorRange(baseSpace, baseComponents),
            highValue: highValue,
            lookup,
        };
    }
    return null;
}
export function resolvedColorSpaceName(context: PdfColorContext, value: PdfValue | undefined): string | undefined {
    const resolved = resolvePdfImageColorSpace(context, value);
    if (!resolved) {
        return colorSpaceName(value);
    }
    return resolved.kind === 'Indexed' ? `Indexed/${resolved.base}` : resolved.kind;
}
function colorSpaceResourceValue(context: PdfColorContext, resources: PdfColorDict, name: string): PdfValue | undefined {
    const colorSpaces = dictFromValue(dictValue(context, resources, 'ColorSpace'));
    const device = normalizeDeviceColorSpaceName(name);
    if (device) {
        const fallback = { kind: 'name' as const, value: device };
        const defaultValue = dictValue(context, colorSpaces, 'Default' + device.slice(6));
        const replacement = resolvePdfImageColorSpace(context, defaultValue);
        const channels = pdfColorComponentCount({kind:device});
        return replacement && !['Indexed','Lab'].includes(replacement.kind) && pdfColorComponentCount(replacement) === channels
            ? defaultValue : fallback;
    }
    if (name === 'Pattern') return { kind: 'name' as const, value: name };
    return colorSpaces ? dictValue(context, colorSpaces, name) : undefined;
}
export function resolvePdfPaintingColorSpace(context: PdfColorContext, resources: PdfColorDict, name: string): PdfPaintingColorSpace | null {
    const value = colorSpaceResourceValue(context, resources, name) ?? { kind: 'name' as const, value: name };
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
            ...((isPdfName(resolved[1])) && { colorantName: resolved[1].value }),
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
export function colorFromOperandsForColorSpace(context: PdfColorContext, resources: PdfColorDict, colorSpaceNameValue: string, operands: unknown[]): [number, number, number] | null {
    const numbers = operands.filter((entry):entry is number => typeof entry === 'number' && Number.isFinite(entry));
    const colorSpace = resolvePdfPaintingColorSpace(context, resources, colorSpaceNameValue);
    if (!colorSpace) {
        return colorFromRawOperands(operands);
    }
    return colorFromPdfPaintingSpace(context,colorSpace,numbers);
}
export function pdfSpaceUsesProfile(space: PdfPaintingColorSpace | null): boolean {
    if (!space) return false;
    switch (space.kind) {
        case 'ICCBased': return !!space.transform || pdfSpaceUsesProfile(space.alternate);
        case 'DeviceN':
        case 'Separation': return pdfSpaceUsesProfile(space.alternate);
        case 'Indexed': return pdfSpaceUsesProfile(space.baseSpace);
        default: return false;
    }
}
export function colorFromPdfPaintingSpace(context: PdfColorContext, colorSpace: PdfPaintingColorSpace, numbers: number[]) {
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
        const tints = numbers.slice(-tintCount).map((tint: number) => Math.min(1, Math.max(0, tint)));
        const transformed = context.evaluateFunction(colorSpace.tintTransform, tints);
        return colorFromAlternateComponents(colorSpace.alternate, transformed ?? tints, context.renderingIntent);
    }
    return colorFromAlternateComponents(colorSpace, numbers.slice(-pdfColorComponentCount(colorSpace)), context.renderingIntent);
}
