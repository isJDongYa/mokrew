// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/functions/pdfFunctionHelpers.mjs
export function resolvePdfFunctionValue(context, value) {
    return typeof value === 'undefined' ? undefined : context.resolveValue(value);
}
export function pdfFunctionDictValue(context, dict, key) {
    return resolvePdfFunctionValue(context, dict.entries[key]);
}
export function decodePdfFunctionStream(context, stream) {
    return context.decodeStream(stream);
}
export function normalizePdfColorTriple(values) {
    const [red = 0, green = red, blue = green] = values;
    return [
        Math.max(0, Math.min(1, red)),
        Math.max(0, Math.min(1, green)),
        Math.max(0, Math.min(1, blue)),
    ];
}
export function readPdfSampleBits(data, bitOffset, bitsPerSample) {
    let value = 0;
    for (let bit = 0; bit < bitsPerSample; bit += 1) {
        const absoluteBit = bitOffset + bit;
        const byte = data[absoluteBit >> 3] ?? 0;
        value = value * 2 + ((byte >> (7 - (absoluteBit & 7))) & 1);
    }
    return value;
}
export function normalizeFunctionDomainOffset(value, domain) {
    const start = domain[0] ?? 0;
    const end = domain[1] ?? 1;
    if (end === start) {
        return 0;
    }
    return Math.max(0, Math.min(1, (value - start) / (end - start)));
}
export function clampPdfFunctionInputs(inputs, domain) {
    const inputCount = Math.max(1, Math.floor(domain.length / 2));
    const clamped = [];
    for (let index = 0; index < inputCount; index += 1) {
        const low = domain[index * 2] ?? 0;
        const high = domain[index * 2 + 1] ?? 1;
        const value = inputs[index] ?? 0;
        clamped.push(Math.max(Math.min(low, high), Math.min(Math.max(low, high), value)));
    }
    return clamped;
}
export function clampPdfFunctionOutputs(values, range) {
    if (range.length < 2) {
        return values;
    }
    const outputCount = Math.max(1, Math.floor(range.length / 2));
    const selected = values.slice(-outputCount);
    return selected.map((value, index) => {
        const low = range[index * 2] ?? 0;
        const high = range[index * 2 + 1] ?? 1;
        return Math.max(Math.min(low, high), Math.min(Math.max(low, high), value));
    });
}
