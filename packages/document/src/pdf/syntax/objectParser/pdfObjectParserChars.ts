export function isPdfWhitespace(char: string) {
    return char === '\x00' || char === '\t' || char === '\n' || char === '\f' || char === '\r' || char === ' ';
}
export function isPdfDelimiter(char: string) {
    return isPdfWhitespace(char) || ['(', ')', '<', '>', '[', ']', '{', '}', '/', '%'].includes(char);
}
