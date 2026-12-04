// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/wordIdentifiers.mjs
import { sha256Hex } from '@mokrew/document/metadata/sha256';

export function syntheticWordParagraphId(index) {
    if (!Number.isSafeInteger(index) || index < 0 || index > 0x0fff_ffff) {
        throw new RangeError(`DOCX paragraph index is outside the stable id range: ${index}`);
    }
    return `E${index.toString(16).toUpperCase().padStart(7, '0')}`;
}

export function syntheticWordStructuralId(partPath, kind, index) {
    if (typeof partPath !== 'string' || !partPath || typeof kind !== 'string' || !kind
        || !Number.isSafeInteger(index) || index < 0) {
        throw new TypeError('DOCX structural source identity is invalid');
    }
    return sha256Hex([
        'echo-ink-word-node-id', partPath, kind, String(index), '0',
    ].join('\u0000')).slice(0, 32);
}
export const MOKREW_WORD_ID_NAMESPACE = 'https://echo.ink/ns/word-identifiers/2026';
export function stableWordNodeId(kind, value) {
    return `word:${kind}:${value}`;
}
