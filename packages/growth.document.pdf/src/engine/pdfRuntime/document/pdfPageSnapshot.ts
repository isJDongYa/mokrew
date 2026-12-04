// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfPageSnapshot.mjs
export function classifyPdfPage(hasText, imageCount) {
    if (hasText && imageCount > 0)
        return 'mixed';
    if (hasText)
        return 'text';
    if (imageCount > 0)
        return 'image-heavy';
    return 'empty';
}
export function composePdfPageText(textItems) {
    let output = '';
    let previous = null;
    for (const item of textItems) {
        if (!item.text) {
            continue;
        }
        if (previous) {
            const lineThreshold = Math.max(2, Math.min(previous.height || 0, item.height || 0) * 0.6);
            const differentLine = Number.isInteger(previous.readingLine) && Number.isInteger(item.readingLine)
                ? previous.readingLine!==item.readingLine : Math.abs(item.y-previous.y)>lineThreshold;
            if (differentLine) {
                output += '\n';
            }
        }
        output += item.text;
        previous = item;
    }
    return output.trim();
}
