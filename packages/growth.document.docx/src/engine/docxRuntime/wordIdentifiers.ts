// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/wordIdentifiers.mjs
import { OOXML_NAMESPACE, findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { sha256Hex } from '@mokrew/document/metadata/sha256';

// An ordinary non-BMP letter is not a symbol, even when its font is set
// explicitly. External edits that change the text invalidate the marker.
export function wordSupplementarySymbolMarker(node, text) {
    if (!node || text.length !== 2 || text.codePointAt(0) <= 0xffff) return undefined;
    const code = text.codePointAt(0).toString(16).toUpperCase();
    return node.attributes.find(({ name, value }) =>
        name.namespaceUri === OOXML_NAMESPACE.mokrewWordIdentifiers && name.localName === 'symbol' && value === code);
}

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
export function stableWordNodeId(kind, value) {
    return `word:${kind}:${value}`;
}

// A relationship names a part, not its individual placeholders. Index the
// unprojected source so retained MC branches also keep their relationship.
export function wordAltChunkTargets(root) {
    const groups = new Map();
    const targets = new Map();
    for (const element of findOoxmlElements(root, root.name.namespaceUri, 'altChunk')) {
        const id = getOoxmlAttribute(element, OOXML_NAMESPACE.relationshipAttributes, 'id')
            ?? getOoxmlAttribute(element, OOXML_NAMESPACE.strictRelationshipAttributes, 'id');
        if (!id) continue;
        if (!groups.has(id)) groups.set(id, []);
        groups.get(id).push(element);
    }
    for (const [relationshipId, elements] of groups) {
        const shared = elements.length > 1;
        elements.forEach((element, index) => {
            const id = shared ? `word:alt-chunk-occurrence:${index + 1}:${relationshipId}` : `word:alt-chunk:${relationshipId}`;
            targets.set(element, { element, id, relationshipId, shared });
        });
    }
    return targets;
}
