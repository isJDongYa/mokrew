// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/syntax/objectParser/pdfObjectParserChars.mjs
export function isPdfWhitespace(char) {
    return char === '\x00' || char === '\t' || char === '\n' || char === '\f' || char === '\r' || char === ' ';
}
export function isPdfDelimiter(char) {
    return isPdfWhitespace(char) || ['(', ')', '<', '>', '[', ']', '{', '}', '/', '%'].includes(char);
}
