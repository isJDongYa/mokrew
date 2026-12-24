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
import type { WordAstContext } from '../../wordTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { posix } from 'node:path';
import {
  OOXML_NAMESPACE, cloneOoxmlNode, findOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute, visitOoxmlElements,
} from '@mokrew/document/opc/ooxml/index';
import { activeWordElements } from './wordDocumentEditor.part04.js';
import { ensureWordNotesPart, openWordNotesPart, requireWordNote, directWordChildrenInEngine, writeWordNotePart } from './wordDocumentEditor.part07.js';
import {
  directWordChild, ensurePartRelationship, findParent, isWord, partRelationshipById, removeNode,
} from './wordDocumentEditor.part09.js';

const relationNamespaces = new Set<string>([OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes]);
const officeVml = 'urn:schemas-microsoft-com:office:office';

export function convertWordNote(documentPart: string, context: WordAstContext, noteId: string, reverse: boolean) {
    const from = reverse ? 'endnote' : 'footnote';
    const to = reverse ? 'footnote' : 'endnote';
    const footnotes = openWordNotesPart(documentPart, context, from);
    if (!footnotes) throw new Error('DOCX footnotes part is unavailable');
    const old = requireWordNote(footnotes.root, context, from, noteId);
    const active = activeWordElements(context);
    const references = findOoxmlElements(context.body, context.wordNamespace, from + 'Reference')
        .filter(reference => getOoxmlAttribute(reference, context.wordNamespace, 'id') === noteId);
    if (!references.some(reference => active.has(reference))) throw new Error('DOCX footnote has no active body reference');
    const endnotes = ensureWordNotesPart(documentPart, context, to);
    const endnoteId = nextNoteId(endnotes.root, context, noteId, to);
    const moved = cloneOoxmlNode(old);
    rename(moved, to);
    setOoxmlAttribute(moved, ooxmlName(old.name.prefix, 'id', old.name.namespaceUri), endnoteId);
    preservePartContext(footnotes.root, moved);
    const copied = new Map<string,string>();
    const convertAttributes = (node: OoxmlXmlElement) => {
        for (const attribute of node.attributes) {
            const { namespaceUri, localName } = attribute.name;
            if (relationNamespaces.has(namespaceUri) || namespaceUri === officeVml && localName === 'relid') {
                if (!attribute.value) continue;
                const previous = attribute.value;
                if (!copied.has(previous)) {
                    const relationship = partRelationshipById(context.partChanges, footnotes.partPath, previous, true);
                    if (!relationship?.type || !relationship.target) throw new Error('DOCX footnote references an unavailable part relationship');
                    const external = relationship.targetMode === 'External';
                    const address = external || relationship.target.startsWith('/') ? relationship.target
                        : posix.join('/', posix.dirname(footnotes.partPath), relationship.target);
                    copied.set(previous, ensurePartRelationship(context.partChanges, endnotes.partPath, relationship.type, address,
                        external ? 'External' : 'Internal'));
                }
                attribute.value = copied.get(previous) ?? previous;
            }
        }
    };
    convertAttributes(moved);
    visitOoxmlElements(moved, node => {
        const name = node.name.localName;
        if (isWord(node, from + 'Ref')) rename(node, to + 'Ref');
        if (name === 'rStyle' || name === 'pStyle') patchStyle(node, context.wordNamespace, reverse);
        convertAttributes(node);
    });
    for (const marker of references) {
        rename(marker, to + 'Reference');
        setOoxmlAttribute(marker, ooxmlName(marker.name.prefix, 'id', marker.name.namespaceUri), endnoteId);
        const run = findParent(context.root, marker);
        const properties = run?.kind === 'element' && isWord(run, 'r') ? directWordChild(run, 'rPr') : undefined;
        const style = properties && directWordChild(properties, 'rStyle');
        if (style) patchStyle(style, context.wordNamespace, reverse);
    }
    removeNode(footnotes.root, old);
    endnotes.root.children.push(moved);
    writeWordNotePart(context, footnotes);
    writeWordNotePart(context, endnotes);
}

function nextNoteId(root: OoxmlXmlElement, context: WordAstContext, requested: string, type: string) {
    const occupied = new Set(directWordChildrenInEngine(root, type)
        .map(note => getOoxmlAttribute(note, context.wordNamespace, 'id')));
    if (!occupied.has(requested)) return requested;
    const largest = [...occupied].reduce((max, value) => {
        const id = Number(value);
        return Number.isSafeInteger(id) ? Math.max(id, max) : max;
    }, 0);
    if (largest >= 2_147_483_647) throw new Error('DOCX endnote identities have been exhausted');
    return String(largest + 1);
}

function rename(node: OoxmlXmlElement, localName: string) {
    const { prefix, namespaceUri } = node.name;
    node.name = ooxmlName(prefix, localName, namespaceUri);
}

function patchStyle(node: OoxmlXmlElement, namespace: string, reverse: boolean) {
    if (node.name.namespaceUri !== namespace) return;
    const attribute = node.attributes.find(item => item.name.namespaceUri === namespace && item.name.localName === 'val');
    const from = reverse ? 'Endnote' : 'Footnote';
    const to = reverse ? 'Footnote' : 'Endnote';
    for (const part of ['Text','Reference']) if (attribute?.value === from + part) attribute.value = to + part;
}

function preservePartContext(source: OoxmlXmlElement, target: OoxmlXmlElement) {
    for (const attribute of source.attributes) {
        const { namespaceUri, localName } = attribute.name;
        if (namespaceUri !== OOXML_NAMESPACE.xmlns && namespaceUri !== OOXML_NAMESPACE.markupCompatibility && namespaceUri !== OOXML_NAMESPACE.xml) continue;
        if (getOoxmlAttribute(target, namespaceUri, localName) === undefined) {
            setOoxmlAttribute(target, { ...attribute.name }, attribute.value);
        }
    }
}
