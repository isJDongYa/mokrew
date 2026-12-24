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
import { isList } from '@mokrew/contracts/field-values';
import type { WordAstContext } from '../../wordTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { insertWordPropertyChild, validatedOoxmlColor, validatedShortToken } from './wordDocumentEditor.part06.js';
import { directWordChild, isWord, patchToggleChild, removeNode, wordAttribute, wordElement, wordName } from './wordDocumentEditor.part09.js';

const borderSides = ['top', 'left', 'bottom', 'right', 'between', 'bar'];

export function patchWordParagraphBorders(context: WordAstContext, properties: OoxmlXmlElement, patch: import('../../wordTypes.js').WordParagraphFormatEdit['borders']) {
    if (patch === undefined) return;
    const existing = directWordChild(properties, 'pBdr');
    if (patch === null) {
        if (existing) removeNode(properties, existing);
        return;
    }
    if (!patch || typeof patch !== 'object' || isList(patch) || Object.keys(patch).some(side => !borderSides.includes(side))) {
        throw new TypeError('DOCX paragraph borders must specify known sides');
    }
    const group = existing ?? wordElement(context, 'pBdr');
    for (const [side, border] of Object.entries(patch)) {
        const previous = directWordChild(group, side);
        if (border === null) {
            if (previous) removeNode(group, previous);
            continue;
        }
        if (!border || typeof border.style !== 'string') throw new TypeError('DOCX paragraph border requires a style');
        const target = previous ?? wordElement(context, side);
        const assign = (name: string, value: string | undefined) => setOoxmlAttribute(target, wordName(context, name), value);
        assign('val', validatedShortToken(border.style, 'paragraph border style'));
        if (border.color !== undefined) {
            assign('color', validatedOoxmlColor(border.color));
            for (const name of ['themeColor', 'themeTint', 'themeShade']) assign(name, undefined);
        }
        if (border.size !== undefined) {
            if (!Number.isFinite(border.size) || border.size < .25 || border.size > 12) throw new RangeError('DOCX paragraph line border requires 0.25 to 12 points');
            assign('sz', String(Math.round(border.size * 8)));
        }
        if (border.space !== undefined && side !== 'between') {
            if (!Number.isFinite(border.space) || border.space < 0 || border.space > 31) throw new RangeError('DOCX paragraph border spacing must be 0 to 31 points');
            assign('space', String(Math.round(border.space)));
        }
        if (previous) continue;
        const next = group.children.findIndex(child => child.kind === 'element' && child.name.namespaceUri === context.wordNamespace
            && borderSides.indexOf(child.name.localName) > borderSides.indexOf(side));
        group.children.splice(next < 0 ? group.children.length : next, 0, target);
    }
    if (!group.children.length && !group.attributes.length) {
        if (existing) removeNode(properties, existing);
    } else if (!existing) insertWordPropertyChild(context, properties, group);
}

export function patchWordParagraphDirection(context: WordAstContext, properties: OoxmlXmlElement, bidi: boolean | undefined | null) {
    if (bidi === undefined) return;
    if (bidi !== null && typeof bidi !== 'boolean') throw new TypeError('DOCX paragraph direction must be boolean');
    const existed = directWordChild(properties, 'bidi');
    patchToggleChild(context, properties, 'bidi', bidi);
    const added = !existed && directWordChild(properties, 'bidi');
    if (added) {
        removeNode(properties, added);
        insertWordPropertyChild(context, properties, added);
    }
}

export function setWordParagraphColumnBreak(context: WordAstContext, paragraph: OoxmlXmlElement, edge: string, enabled: boolean) {
    if (!['before', 'after'].includes(edge) || typeof enabled !== 'boolean') throw new TypeError('Invalid DOCX column break control');
    const fromStart = edge === 'before';
    const first = (values: OoxmlXmlElement[]) => fromStart ? values.find(node => wordVisibleTextLength(node)) : values.findLast(node => wordVisibleTextLength(node));
    function edgeBreak() {
        const run = first(childOoxmlElements(paragraph));
        if (!run || !isWord(run, 'r')) return undefined;
        const mark = first(childOoxmlElements(run));
        if (!mark || !isWord(mark, 'br') || getOoxmlAttribute(mark, context.wordNamespace, 'type') !== 'column') return undefined;
        return { run, mark };
    }
    const existing = edgeBreak();
    if (enabled === Boolean(existing)) return false;
    if (enabled) {
        const offset = fromStart ? 0 : wordVisibleTextLength(paragraph);
        const { before, after } = splitWordChildrenAtOffset(context, paragraph.children, offset);
        const mark = wordElement(context, 'br', [wordAttribute(context, 'type', 'column')]);
        paragraph.children = [...before, wordElement(context, 'r', [], [mark]), ...after];
    } else {
        let found = existing;
        while (found) {
            removeNode(found.run, found.mark);
            if (!childOoxmlElements(found.run).some(child => !isWord(child, 'rPr'))) removeNode(paragraph, found.run);
            found = edgeBreak();
        }
    }
    return true;
}
