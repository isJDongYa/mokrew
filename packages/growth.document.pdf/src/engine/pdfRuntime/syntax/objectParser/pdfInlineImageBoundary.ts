import { isPdfName } from '../pdfValues.js';
import { isPdfDelimiter, isPdfWhitespace } from './pdfObjectParserChars.js';

function rawInlineImageLength(entries: Record<string, unknown>): number | undefined {
    const width = entries.Width ?? entries.W;
    const height = entries.Height ?? entries.H;
    const mask = (entries.ImageMask ?? entries.IM) === true;
    const bits = mask ? 1 : entries.BitsPerComponent ?? entries.BPC;
    const color = entries.ColorSpace ?? entries.CS;
    const descriptor = Array.isArray(color) ? color[0] : color;
    const colorName = isPdfName(descriptor) ? descriptor.value : '';
    const channels = mask || ['DeviceGray', 'G', 'Indexed', 'I'].includes(colorName) ? 1
        : ['DeviceRGB', 'RGB'].includes(colorName) ? 3 : ['DeviceCMYK', 'CMYK'].includes(colorName) ? 4 : 0;
    if (typeof width !== 'number' || typeof height !== 'number' || typeof bits !== 'number' ||
        !Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width <= 0 || height <= 0 ||
        ![1, 2, 4, 8, 16].includes(bits) || channels === 0) return undefined;
    const length = Math.ceil(width * channels * bits / 8) * height;
    return Number.isSafeInteger(length) ? length : undefined;
}

export function findPdfInlineImageBoundary(text: string, start: number, entries: Record<string, unknown>):
    { dataEnd: number; endOperator: number } | undefined {
    const hasEndOperatorAt = (position: number) => text.startsWith('EI', position) &&
        isPdfWhitespace(text[position - 1] ?? ' ') && isPdfDelimiter(text[position + 2] ?? ' ');
    const checkDataEnd = (dataEnd: number) => {
        if (dataEnd > text.length) return undefined;
        let endOperator = dataEnd;
        while (endOperator < text.length && isPdfWhitespace(text[endOperator]!)) endOperator++;
        return hasEndOperatorAt(endOperator) ? { dataEnd, endOperator } : undefined;
    };
    const filters = entries.Filter ?? entries.F;
    const first = Array.isArray(filters) ? filters[0] : filters;
    const filter = isPdfName(first) ? first.value : undefined;
    if (!filter) {
        const length = rawInlineImageLength(entries);
        if (length !== undefined) {
            const exact = checkDataEnd(start + length);
            if (exact) return exact;
        }
    }
    if (filter === 'AHx' || filter === 'ASCIIHexDecode' || filter === 'A85' || filter === 'ASCII85Decode') {
        const marker = filter === 'AHx' || filter === 'ASCIIHexDecode' ? '>' : '~>';
        const position = text.indexOf(marker, start);
        if (position >= 0) {
            const exact = checkDataEnd(position + marker.length);
            if (exact) return exact;
        }
    }
    if (filter === 'RL' || filter === 'RunLengthDecode') {
        for (let offset = start; offset < text.length;) {
            const header = text.charCodeAt(offset++);
            if (header === 128) {
                const exact = checkDataEnd(offset);
                if (exact) return exact;
                break;
            }
            offset += header < 128 ? header + 1 : 1;
        }
    }
    for (let position = text.indexOf('EI', start); position >= 0; position = text.indexOf('EI', position + 2)) {
        if (!hasEndOperatorAt(position)) continue;
        const dataEnd = position <= start ? start : text.slice(position - 2, position) === '\r\n' ? position - 2 : position - 1;
        return { dataEnd, endOperator: position };
    }
    return undefined;
}
