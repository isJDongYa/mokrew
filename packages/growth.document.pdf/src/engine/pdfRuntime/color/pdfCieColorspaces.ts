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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { PdfColorContext, PdfColorDict, PdfImageColorSpace } from '../pdfTypes.js';
import { pdfDictFromValue as dictFromValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, pdfStreamFromValue as streamFromResolved, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfColorComponentCount } from './pdfColorComponents.js';
import { transformPdfIccColor } from './pdfIccRuntime.js';
const decodedProfiles = new WeakMap<import('@mokrew/document/pdf/syntax/pdfValues').PdfStreamValue,Buffer | null>();
function dictValue(context: PdfColorContext, dict: PdfColorDict | null | undefined, key: string): unknown {
    const value=dict ? context.resolveValue(dict.entries[key]) : undefined;
    // A direct tuple may contain individually indirect components.
    return Array.isArray(value) && value.length<=32 ? value.map(n=>context.resolveValue(n)) : value;
}
function numberTuple3(value: unknown, fallback: [number, number, number]): [number, number, number] {
    const numbers = numberArray(value);
    return numbers && numbers.length >= 3
        ? [numbers[0] ?? fallback[0], numbers[1] ?? fallback[1], numbers[2] ?? fallback[2]]
        : fallback;
}
function numberTuple4(value: unknown, fallback: [number, number, number, number]): [number, number, number, number] {
    const numbers = numberArray(value);
    return numbers && numbers.length >= 4
        ? [numbers[0] ?? fallback[0], numbers[1] ?? fallback[1], numbers[2] ?? fallback[2], numbers[3] ?? fallback[3]]
        : fallback;
}
function defaultIccAlternate(components: number): PdfImageColorSpace | null {
    if (components === 1)
        return { kind: 'DeviceGray' };
    if (components === 3)
        return { kind: 'DeviceRGB' };
    if (components === 4)
        return { kind: 'DeviceCMYK' };
    return null;
}
function iccRange(value: unknown, components: number): number[] {
    const numbers = numberArray(value);
    return numbers && numbers.length >= components * 2
        ? numbers.slice(0, components * 2)
        : Array.from({ length: components }, () => [0, 1]).flat();
}
export function resolvePdfCieImageColorSpace(context: PdfColorContext, resolved: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined, resolveAlternate: (value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined) => PdfImageColorSpace | null): PdfImageColorSpace | null {
    if (!Array.isArray(resolved) || !isPdfName(resolved[0])) {
        return null;
    }
    if (resolved[0].value === 'Lab') {
        const params = dictFromValue(context.resolveValue(resolved[1]));
        return {
            kind: 'Lab',
            whitePoint: numberTuple3(dictValue(context, params, 'WhitePoint'), [1, 1, 1]),
            blackPoint: numberTuple3(dictValue(context, params, 'BlackPoint'), [0, 0, 0]),
            range: numberTuple4(dictValue(context, params, 'Range'), [-100, 100, -100, 100]),
        };
    }
    if (resolved[0].value === 'CalGray' || resolved[0].value === 'CalRGB') {
        const params = dictFromValue(context.resolveValue(resolved[1]));
        if (!params) return null;
        const kind = resolved[0].value;
        const points = {
            whitePoint: numberTuple3(dictValue(context, params, 'WhitePoint'), [0.95047, 1, 1.08883]),
            blackPoint: numberTuple3(dictValue(context, params, 'BlackPoint'), [0, 0, 0]),
        };
        const gamma = dictValue(context, params, 'Gamma');
        if (kind === 'CalGray') return { kind, ...points, gamma: Math.max(0.01, numericValue(gamma) ?? 1) };
        const matrix = numberArray(dictValue(context, params, 'Matrix'));
        return {
            kind, ...points,
            gamma: numberTuple3(gamma, [1, 1, 1]).map(value => Math.max(0.01, value)),
            matrix: matrix?.length === 9 ? matrix : [1, 0, 0, 0, 1, 0, 0, 0, 1],
        };
    }
    if (resolved[0].value !== 'ICCBased') {
        return null;
    }
    const profile = streamFromResolved(context.resolveValue(resolved[1]));
    const ref=isPdfRef(resolved[1])?resolved[1]:undefined;
    const parsedComponents = numericValue(dictValue(context,profile?.dict,'N'));
    let rejectedAlternate: PdfImageColorSpace['kind'] | undefined;
    const warn=(reason: string,alternate: PdfImageColorSpace | null)=>context.environmentBonds?.pdfColorFallback?.(omitUndefined({
        ref,reason,alternate:alternate?.kind,intent:context.renderingIntent,rejectedAlternate,
    }));
    if (!profile || parsedComponents==null || ![1, 3, 4].includes(parsedComponents)) {
        const alternate=profile?.dict.entries.Alternate ? resolveAlternate(profile.dict.entries.Alternate) : null;
        warn(profile?'invalid-components':'missing-profile',alternate);
        return alternate??null;
    }
    // The image samples still have N channels when its profile is unusable.
    // A mismatched fallback would reinterpret the same bytes with the wrong stride.
    let alternate: PdfImageColorSpace | null | undefined = resolveAlternate(profile?.dict.entries.Alternate);
    if (alternate && pdfColorComponentCount(alternate)!==parsedComponents) {
        rejectedAlternate=alternate.kind;
        alternate=undefined;
    }
    alternate ??= defaultIccAlternate(parsedComponents);
    let profileData=decodedProfiles.get(profile);
    if (profileData === undefined) {
        try {
            profileData=Buffer.from(context.decodeStream(profile));
        }
        catch {
            profileData=null;
        }
        decodedProfiles.set(profile,profileData);
    }
    const profileInfo = profileData && profileData.length >= 128 && profileData.toString('ascii',36,40)==='acsp'
        ? {
            version: `${profileData[8]}.${profileData.readUInt8(9)>>4}.${profileData.readUInt8(9)&15}`,
            colorSpace: profileData.toString('ascii',16,20).trim(),
            connectionSpace: profileData.toString('ascii',20,24).trim(),
            renderingIntent: profileData.readUInt8(67),
            byteLength: profileData.length,
        } : undefined;
    const matchingComponents = profileInfo?.colorSpace==='GRAY'?1:profileInfo?.colorSpace==='RGB'?3:profileInfo?.colorSpace==='CMYK'?4:undefined;
    const host=context.environmentBonds?.pdfColorHost===undefined ? context.environmentBonds : context.environmentBonds.pdfColorHost;
    const reason=profileData===null?'decode-failed':!profileInfo?'invalid-header':
        matchingComponents!==parsedComponents?'component-mismatch':!host?'no-color-runtime':undefined;
    if(reason)warn(reason,alternate);
    let rejected=false;
    const transform = reason || !profileData ? undefined : (values: number[],intent: string)=>{
        const color=transformPdfIccColor(host ?? undefined,profileData,parsedComponents,values,intent);
        if (!color && !rejected) { rejected=true;warn('transform-rejected',alternate); }
        return color;
    };
    return alternate
        ? {
            kind: 'ICCBased',
            components: parsedComponents,
            ...(reason ? {fallbackReason:reason} : {}),
            range: iccRange(profile?.dict.entries.Range, parsedComponents),
            alternate,
            ...(profileInfo ? { profile: profileInfo } : {}),
            ...(transform ? { transform } : {}),
        }
        : null;
}
