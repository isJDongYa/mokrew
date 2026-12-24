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
import type { StableWordNodeKind } from './wordTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE, findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { sha256Hex } from '@mokrew/document/metadata/sha256';

// An ordinary non-BMP letter is not a symbol, even when its font is set
// explicitly. External edits that change the text invalidate the marker.
export function wordSupplementarySymbolMarker(node: OoxmlXmlElement | undefined, text: string) {
    const point = text.codePointAt(0);
    if (!node || text.length !== 2 || point === undefined || point <= 0xffff) return undefined;
    const code = point.toString(16).toUpperCase();
    return node.attributes.find(({ name, value }) =>
        name.namespaceUri === OOXML_NAMESPACE.mokrewWordIdentifiers && name.localName === 'symbol' && value === code);
}

// MS-DOCX §§2.6.2.3–4 restrict paraId and textId to positive 31-bit
// integers. Synthetic paragraph addresses use the private structural
// namespace, just like table and cell addresses.
export function nativeWordIdentifier(value: string | undefined) {
    return value !== undefined && /^[0-7][\da-f]{7}$/iu.test(value) && value !== '00000000';
}

export function storedWordParagraphId(node: OoxmlXmlElement) {
    const id = getOoxmlAttribute(node, OOXML_NAMESPACE.word2010, 'paraId');
    if (id !== undefined) return id;
    const structural = getOoxmlAttribute(node, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id');
    return structural !== undefined && /^[\da-f]{8}$/iu.test(structural) ? structural : undefined;
}

export function syntheticWordParagraphId(index: number): string {
    if (!Number.isSafeInteger(index) || index < 0 || index > 0x0fff_ffff) {
        throw new RangeError(`DOCX paragraph index is outside the stable id range: ${index}`);
    }
    return `E${index.toString(16).toUpperCase().padStart(7, '0')}`;
}

// Part of the on-disk identity algorithm. A different domain separator
// would disconnect existing comments, selections and undo anchors.
export const wordIdentityDomain = 'echo-ink-word-node-id';

export function syntheticWordStructuralId(partPath: string, kind: string | undefined, index: number) {
    if (typeof partPath !== 'string' || !partPath || typeof kind !== 'string' || !kind
        || !Number.isSafeInteger(index) || index < 0) {
        throw new TypeError('DOCX structural source identity is invalid');
    }
    return sha256Hex([
        wordIdentityDomain, partPath, kind, String(index), '0',
    ].join('\u0000')).slice(0, 32);
}
export function stableWordNodeId(kind: StableWordNodeKind, value: string): string {
    return `word:${kind}:${value}`;
}

// A relationship names a part, not its individual placeholders. Index the
// unprojected source so retained MC branches also keep their relationship.
export function wordAltChunkTargets(root: OoxmlXmlElement) {
    const groups = new Map<string,OoxmlXmlElement[]>();
    const targets = new Map<OoxmlXmlElement,{element:OoxmlXmlElement;id:string;relationshipId:string;shared:boolean}>();
    for (const element of findOoxmlElements(root, root.name.namespaceUri, 'altChunk')) {
        const id = getOoxmlAttribute(element, OOXML_NAMESPACE.relationshipAttributes, 'id')
            ?? getOoxmlAttribute(element, OOXML_NAMESPACE.strictRelationshipAttributes, 'id');
        if (!id) continue;
        const group = groups.get(id);
        if (group) group.push(element);
        else groups.set(id, [element]);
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
