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
export const PDF_STREAM_DECODE_LIMITS = Object.freeze({
    maxFilterCount: 16,
    maxDecodedBytes: 256 * 1024 * 1024,
    maxExpansionRatio: 1_000,
    minimumExpansionBytes: 1024 * 1024,
});

export function pdfStreamOutputLimit(encodedLength:number, limits: {
    maxDecodedBytes:number; maxExpansionRatio:number; minimumExpansionBytes:number;
} = PDF_STREAM_DECODE_LIMITS) {
    const ratioMaximum = Math.max(limits.minimumExpansionBytes, Math.floor(encodedLength * limits.maxExpansionRatio));
    return {
        maximum: Math.min(limits.maxDecodedBytes, ratioMaximum),
        reason: limits.maxDecodedBytes <= ratioMaximum ? 'decoded bytes' : 'expansion ratio',
    };
}
