// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/filters/pdfLzwFilter.mjs
function readLzwCode(data, bitOffset, codeSize) {
    let code = 0;
    for (let bit = 0; bit < codeSize; bit += 1) {
        const absoluteBit = bitOffset + bit;
        const byte = data[absoluteBit >> 3];
        if (typeof byte !== 'number') {
            return null;
        }
        code = (code << 1) | ((byte >> (7 - (absoluteBit & 7))) & 1);
    }
    return code;
}
export function decodePdfLzw(data, earlyChange, maxOutputLength = Number.POSITIVE_INFINITY) {
    const clearCode = 256;
    const endOfDataCode = 257;
    const resetTable = () => Array.from({ length: 258 }, (_value, index) => (index < 256 ? Buffer.from([index]) : Buffer.alloc(0)));
    let table = resetTable();
    let codeSize = 9;
    let bitOffset = 0;
    let previous = null;
    const output = [];
    let outputLength = 0;
    const normalizedEarlyChange = earlyChange === 0 ? 0 : 1;
    while (bitOffset + codeSize <= data.length * 8) {
        const code = readLzwCode(data, bitOffset, codeSize);
        if (code === null) {
            break;
        }
        bitOffset += codeSize;
        if (code === clearCode) {
            table = resetTable();
            codeSize = 9;
            previous = null;
            continue;
        }
        if (code === endOfDataCode) return Buffer.concat(output, outputLength);
        let entry = table[code];
        if (!entry && code === table.length && previous) {
            entry = Buffer.concat([previous, previous.subarray(0, 1)]);
        }
        if (!entry) throw new Error('Invalid PDF LZWDecode dictionary code');
        outputLength += entry.length;
        if (outputLength > maxOutputLength) {
            throw new RangeError('PDF stream decoded bytes exceed the resource budget');
        }
        output.push(entry);
        if (previous && table.length < 4096) {
            table.push(Buffer.concat([previous, entry.subarray(0, 1)]));
            if (codeSize < 12 && table.length + normalizedEarlyChange >= (1 << codeSize)) {
                codeSize += 1;
            }
        }
        previous = entry;
    }
    throw new Error('Truncated PDF LZWDecode stream before end-of-data code');
}
