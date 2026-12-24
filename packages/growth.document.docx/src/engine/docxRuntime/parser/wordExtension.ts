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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { OfficePackage, OfficeWordExtension, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE, childOoxmlElements, parseOoxmlXml, } from '@mokrew/document/opc/ooxml/index';
import { wordInfrastructureAst } from './wordInfrastructure.js';
const WORD_EXTENSION_EDITIONS = new Map<string, OfficeWordExtension['edition']>([
    [OOXML_NAMESPACE.word2010, '2010'],
    [OOXML_NAMESPACE.word2012, '2012'],
    [OOXML_NAMESPACE.word2015Symex, '2015'],
    [OOXML_NAMESPACE.word2016Cid, '2016'],
    [OOXML_NAMESPACE.word2018, '2018'],
    [OOXML_NAMESPACE.word2018Cid, '2018'],
    [OOXML_NAMESPACE.documentTasks, '2019'],
    [OOXML_NAMESPACE.word2020OEmbed, '2020'],
    [OOXML_NAMESPACE.word2020SdtDataHash, '2020'],
    [OOXML_NAMESPACE.word2023, '2023'],
    [OOXML_NAMESPACE.word2024SdtFormatLock, '2024'],
    [OOXML_NAMESPACE.word2026CommentEntityInfo, '2026'],
]);
type Conflict = {
    kind: 'customXml' | 'property' | 'inline'; action: 'insert' | 'delete'; id?: string;
    author?: string; parent?: string; boundary?: 'start' | 'end'; problem?: string; pair?: string;
};
type Extension = OfficeWordExtension & { conflict?: Conflict };
type Ranges = Map<string, {id:string;conflict:Conflict}>;
export function parseWordExtensions(pkg: OfficePackage): Extension[] {
    const output: Array<Extension & { order: number }> = [];
    for (const partPath of pkg.parts().filter((part) => part.toLowerCase().endsWith('.xml'))) {
        let document = pkg.peekXmlTree?.(partPath);
        if (!document) {
            const source = pkg.readText(partPath);
            if (!source || ![...WORD_EXTENSION_EDITIONS.keys()].some((namespace) => source.includes(namespace)))
                continue;
            document = pkg.readXmlPart?.(partPath)?.tree ?? parseOoxmlXml(source, partPath);
        }
        const roots = document.children.filter((node) => node.kind === 'element');
        let order = 0;
        const ranges: Ranges = new Map<string, { id: string; conflict: Conflict }>();
        const visit = (element: OoxmlXmlElement, parent?: OoxmlXmlElement, ancestor?: string) => {
            const parentName = parent?.name.localName;
            const edition = WORD_EXTENSION_EDITIONS.get(element.name.namespaceUri);
            if (edition) {
                const ast = wordInfrastructureAst(element);
                output.push({
                    id: `word:extension:${encodeURIComponent(partPath)}:${order}`,
                    edition,
                    namespaceUri: element.name.namespaceUri,
                    name: element.name.localName,
                    partPath,
                    ...(parentName ? { parentName } : {}),
                    semantic: wordExtensionSemantic(partPath, element),
                    attributes: ast.attributes,
                    ast,
                    order: order++,
                });
                const entry = itemAt(output, output.length - 1);
                classifyConflict(entry, parent, ancestor, ranges);
                if (entry.conflict?.kind === 'inline') ancestor = entry.id;
            }
            for (const child of childOoxmlElements(element))
                visit(child, element, ancestor);
        };
        for (const root of roots)
            visit(root);
        for (const entry of ranges.values()) entry.conflict.problem = 'missing-end';
    }
    return output
        .sort((left, right) => Number(left.edition) - Number(right.edition)
        || left.partPath.localeCompare(right.partPath) || left.order - right.order)
        .map(({ order: _order, ...extension }) => extension);
}
function wordExtensionSemantic(partPath: string, element: OoxmlXmlElement): OfficeWordExtension['semantic'] {
    const name = element.name.localName;
    if (element.name.namespaceUri === OOXML_NAMESPACE.documentTasks || /task/iu.test(name))
        return 'tasks';
    if (/comment|person/iu.test(name))
        return 'comments';
    if (/sdt|dataHash|repeatingSection/iu.test(name))
        return 'content-control';
    if (/symEx|contentPart|canvas|shape/iu.test(name))
        return 'drawing';
    if (/oembed/iu.test(name))
        return 'embedded-content';
    if (/dateUtc|revision|move/iu.test(name))
        return 'revision';
    if (/paraId|textId|durableId|docId/iu.test(name))
        return 'identity';
    if (partPath.endsWith('/settings.xml') || partPath === 'word/settings.xml')
        return 'settings';
    return 'other';
}

// Both inline and property conflicts use the same qualified name. Keep the
// two forms distinct without promoting conflicts to accepted review edits.
const conflictPropertyHosts = new Set(['rPr', 'trPr']);
const conflictContentHosts = new Set([
    'p', 'ins', 'del', 'moveFrom', 'moveTo', 'hyperlink', 'customXml', 'smartTag',
    'sdtContent', 'fldSimple', 'dir', 'bdo', 'conflictIns', 'conflictDel',
]);

function classifyConflict(entry: Extension, parent: OoxmlXmlElement | undefined, ancestor: string | undefined, ranges: Ranges) {
    if (entry.namespaceUri !== OOXML_NAMESPACE.word2010 || !parent) return;
    const tag = entry.name, host = parent.name.localName;
    const change = tag.match(/^conflict(Ins|Del)$/u);
    const boundary = tag.match(/^customXmlConflict(Ins|Del)Range(Start|End)$/u);
    if (!change && !boundary) return;
    const ns = parent.name.namespaceUri;
    const standard = ns === OOXML_NAMESPACE.wordprocessingml || ns === OOXML_NAMESPACE.strictWordprocessingml;
    const nested = ns === OOXML_NAMESPACE.word2010 && (host === 'conflictIns' || host === 'conflictDel');
    if (!standard && !nested) return;
    const source = (name: string) => entry.attributes.find((a) => a.name === name &&
        (a.namespaceUri === OOXML_NAMESPACE.wordprocessingml || a.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml))?.value;
    const kind = boundary ? 'customXml' : conflictPropertyHosts.has(host) ? 'property'
        : conflictContentHosts.has(host) ? 'inline' : undefined;
    if (!kind) return;
    entry.semantic = 'revision';
    const action = (change ?? boundary)?.[1] === 'Ins' ? 'insert' : 'delete';
    const id = source('id'), author = source('author');
    const conflict: Conflict = entry.conflict = { kind, action, ...optionalField('id', id), ...(author !== undefined ? { author } : {}),
        ...(ancestor ? { parent: ancestor } : {}) };
    if (!id || !/^-?[0-9]+$/u.test(id)) conflict.problem = 'missing-or-invalid-id';
    if (!boundary) return;
    conflict.boundary = boundary[2] === 'Start' ? 'start' : 'end';
    if (conflict.problem) return;
    const key = action + ':' + id;
    if (conflict.boundary === 'start') {
        if (ranges.has(key)) conflict.problem = 'duplicate-start';
        else ranges.set(key, {id:entry.id,conflict});
    } else {
        const start = ranges.get(key);
        if (!start) conflict.problem = 'missing-start';
        else {
            start.conflict.pair = entry.id;
            conflict.pair = start.id;
            ranges.delete(key);
        }
    }
}
