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
