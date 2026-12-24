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
import type { WordMoveRange } from './wordTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

const namespaces = new Set<string>([OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.strictWordprocessingml]);

/** Range starts and ends can be inside different paragraphs in the same story. */
export function collectWordMoveRanges(root: OoxmlXmlElement) {
    type OpenRange = Omit<WordMoveRange,'end' | 'endIndex' | 'revisionIds'> & {duplicates:boolean};
    const active = { moveFrom: new Map<string, OpenRange>(), moveTo: new Map<string, OpenRange>() };
    const complete: WordMoveRange[] = [];
    let order = 0;
    function visit(parent: OoxmlXmlElement) {
        for (const node of parent.children) {
            if (node.kind !== 'element') continue;
            const index = order++;
            const local = namespaces.has(node.name.namespaceUri) && node.name.localName;
            const kind = local && (local.startsWith('moveFrom') ? 'moveFrom' : local.startsWith('moveTo') ? 'moveTo' : undefined);
            if (kind) {
                const id = getOoxmlAttribute(node, node.name.namespaceUri, 'id');
                if (local === kind + 'RangeStart') {
                    const name = getOoxmlAttribute(node, node.name.namespaceUri, 'name');
                    if (id && name) {
                        const duplicates = active[kind].has(id);
                        active[kind].set(id, { kind, name, rangeId: id, parent, start: node, startIndex: index, members: [], duplicates });
                    }
                } else if (local === kind + 'RangeEnd' && id) {
                    const range = active[kind].get(id);
                    if (range) {
                        active[kind].delete(id);
                        if (!range.duplicates) complete.push({
                            ...range, end: node, endParent: parent, endIndex: index,
                            revisionIds: range.members.map((member) => member.id),
                        });
                    }
                } else if (local === kind && id) {
                    for (const range of active[kind].values()) range.members.push({ id, node });
                }
            }
            visit(node);
        }
    }
    visit(root);
    return complete.sort((a, b) => a.startIndex - b.startIndex);
}

export function completeWordMovePairs(ranges: WordMoveRange[]) {
    const groups = new Map<string, WordMoveRange[]>();
    for (const range of ranges) {
        const group = groups.get(range.name) ?? [];
        group.push(range);
        groups.set(range.name, group);
    }
    const memberships = new Map<string,number>();
    for (const range of ranges) for (const id of new Set(range.revisionIds)) {
        memberships.set(id, (memberships.get(id) ?? 0) + 1);
    }
    const pairs: [WordMoveRange, WordMoveRange][] = [];
    for (const group of groups.values()) {
        const [first, second] = group;
        if (group.length === 2 && first && second && first.kind !== second.kind && first.endIndex < second.startIndex
            && group.every((range) => range.members.length && range.revisionIds.every((id: string) => memberships.get(id) === 1))) {
            pairs.push([first, second]);
        }
    }
    return pairs;
}
