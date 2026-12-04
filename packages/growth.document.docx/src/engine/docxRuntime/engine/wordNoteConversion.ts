// @ts-nocheck
import { posix } from 'node:path';
import {
  OOXML_NAMESPACE, cloneOoxmlNode, findOoxmlElements, getOoxmlAttribute, ooxmlName, serializeOoxmlXml, setOoxmlAttribute, visitOoxmlElements,
} from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { activeWordElements } from './wordDocumentEditor.part04.js';
import { ensureWordNotesPart, openWordNotesPart, requireWordNote, directWordChildrenInEngine } from './wordDocumentEditor.part07.js';
import {
  directWordChild, ensurePartRelationship, findParent, isWord, partRelationshipById, removeNode,
} from './wordDocumentEditor.part09.js';

const relationNamespaces = new Set([OOXML_NAMESPACE.relationshipAttributes, OOXML_NAMESPACE.strictRelationshipAttributes]);
const officeVml = 'urn:schemas-microsoft-com:office:office';

export function convertWordFootnoteToEndnote(entries, documentPart, context, noteId) {
    const footnotes = openWordNotesPart(entries, documentPart, context, 'footnote');
    if (!footnotes) throw new Error('DOCX footnotes part is unavailable');
    const old = requireWordNote(footnotes.root, context, 'footnote', noteId);
    const active = activeWordElements(context);
    const references = findOoxmlElements(context.body, context.wordNamespace, 'footnoteReference')
        .filter(reference => getOoxmlAttribute(reference, context.wordNamespace, 'id') === noteId);
    if (!references.some(reference => active.has(reference))) throw new Error('DOCX footnote has no active body reference');
    const endnotes = ensureWordNotesPart(entries, documentPart, context, 'endnote');
    const endnoteId = nextEndnoteId(endnotes.root, context, noteId);
    const moved = cloneOoxmlNode(old);
    rename(moved, 'endnote');
    setOoxmlAttribute(moved, ooxmlName(old.name.prefix, 'id', old.name.namespaceUri), endnoteId);
    preservePartContext(footnotes.root, moved);
    const copied = new Map();
    const convertAttributes = node => {
        for (const attribute of node.attributes) {
            const { namespaceUri, localName } = attribute.name;
            if (relationNamespaces.has(namespaceUri) || namespaceUri === officeVml && localName === 'relid') {
                if (!attribute.value) continue;
                const previous = attribute.value;
                if (!copied.has(previous)) {
                    const relationship = partRelationshipById(entries, footnotes.partPath, previous, true);
                    if (!relationship?.type || !relationship.target) throw new Error('DOCX footnote references an unavailable part relationship');
                    const external = relationship.targetMode === 'External';
                    const address = external || relationship.target.startsWith('/') ? relationship.target
                        : posix.join('/', posix.dirname(footnotes.partPath), relationship.target);
                    copied.set(previous, ensurePartRelationship(entries, endnotes.partPath, relationship.type, address,
                        external ? 'External' : 'Internal'));
                }
                attribute.value = copied.get(previous);
            }
        }
    };
    convertAttributes(moved);
    visitOoxmlElements(moved, node => {
        const name = node.name.localName;
        if (isWord(node, 'footnoteRef')) rename(node, 'endnoteRef');
        if (name === 'rStyle' || name === 'pStyle') patchStyle(node, context.wordNamespace);
        convertAttributes(node);
    });
    for (const marker of references) {
        rename(marker, 'endnoteReference');
        setOoxmlAttribute(marker, ooxmlName(marker.name.prefix, 'id', marker.name.namespaceUri), endnoteId);
        const run = findParent(context.root, marker);
        const properties = run?.kind === 'element' && isWord(run, 'r') ? directWordChild(run, 'rPr') : undefined;
        const style = properties && directWordChild(properties, 'rStyle');
        if (style) patchStyle(style, context.wordNamespace);
    }
    removeNode(footnotes.root, old);
    endnotes.root.children.push(moved);
    writeArchiveText(entries, footnotes.partPath, serializeOoxmlXml(footnotes.document));
    writeArchiveText(entries, endnotes.partPath, serializeOoxmlXml(endnotes.document));
}

function nextEndnoteId(root, context, requested) {
    const occupied = new Set(directWordChildrenInEngine(root, 'endnote')
        .map(note => getOoxmlAttribute(note, context.wordNamespace, 'id')));
    if (!occupied.has(requested)) return requested;
    const largest = [...occupied].reduce((max, value) => {
        const id = Number(value);
        return Number.isSafeInteger(id) ? Math.max(id, max) : max;
    }, 0);
    if (largest >= 2_147_483_647) throw new Error('DOCX endnote identities have been exhausted');
    return String(largest + 1);
}

function rename(node, localName) {
    const { prefix, namespaceUri } = node.name;
    node.name = ooxmlName(prefix, localName, namespaceUri);
}

function patchStyle(node, namespace) {
    if (node.name.namespaceUri !== namespace) return;
    const attribute = node.attributes.find(item => item.name.namespaceUri === namespace && item.name.localName === 'val');
    if (attribute?.value === 'FootnoteText') attribute.value = 'EndnoteText';
    else if (attribute?.value === 'FootnoteReference') attribute.value = 'EndnoteReference';
}

function preservePartContext(source, target) {
    for (const attribute of source.attributes) {
        const { namespaceUri, localName } = attribute.name;
        if (namespaceUri !== OOXML_NAMESPACE.xmlns && namespaceUri !== OOXML_NAMESPACE.markupCompatibility && namespaceUri !== OOXML_NAMESPACE.xml) continue;
        if (getOoxmlAttribute(target, namespaceUri, localName) === undefined) {
            setOoxmlAttribute(target, { ...attribute.name }, attribute.value);
        }
    }
}
