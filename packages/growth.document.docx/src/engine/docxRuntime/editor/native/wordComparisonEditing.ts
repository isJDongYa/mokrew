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
import { optionalField } from '@mokrew/contracts/field-values';
import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements } from '@mokrew/document/opc/ooxml/index';
import { splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { requireParagraph, wordParagraphs, paragraphId } from './wordDocumentEditor.part04.js';
import {
    createEditableRunNode, createParagraph, deletedWordRun, nextNumericId, patchParagraphFormat, patchTrackedParagraphFormat,
    usedWordRevisionIds, validatedRevisionMetadata, wordRevisionElement, wordVisibleTextValue,
} from './wordDocumentEditor.part05.js';
import { ensureWordChild, findParent, isWord } from './wordDocumentEditor.part09.js';
import { writeWordTextSelectionEdit } from './wordTextSelection.js';
import { formatWordRunRange } from './runFormatting.js';

export function writeWordComparisonEdits(context: WordAstContext, edits: WordCommand<'word.applyComparisonEdits'>['edits'], trackChanges: boolean, { revisionAuthor, revisionDate }: WordCommand<'word.applyComparisonEdits'>) {
    const word = (name: string) => (node: OoxmlXmlNode): node is OoxmlXmlElement => node.kind === 'element' && isWord(node, name);
    const textOnly = (run: OoxmlXmlNode): run is OoxmlXmlElement => word('r')(run) && childOoxmlElements(run).every(node => word('rPr')(node) || word('t')(node));
    const permission = (node: OoxmlXmlElement) => word('permStart')(node) || word('permEnd')(node);
    const editableParagraph = (paragraph: OoxmlXmlElement,keepPermissions=false) => childOoxmlElements(paragraph).every(node =>
        word('pPr')(node) && !childOoxmlElements(node).some(word('sectPr')) || textOnly(node) || keepPermissions && permission(node));
    const date = trackChanges ? validatedRevisionMetadata({ ...optionalField('author', revisionAuthor), ...optionalField('date', revisionDate) }) : undefined;
    const ids = trackChanges ? usedWordRevisionIds(context) : undefined;
    const revision = (kind: 'ins'|'del', children: OoxmlXmlElement[] = []) => {
        if (!ids || !date) throw new Error('Tracked DOCX comparison requires revision metadata');
        const id = nextNumericId(ids, 0);
        ids.add(id);
        return wordRevisionElement(context, kind, id, date.author, date.date, children);
    };
    const paragraphIds = new Set(wordParagraphs(context).map((paragraph, index) => paragraphId(paragraph, index).toLowerCase()));
    let collisionId = 0x7F000000;
    const newId = (proposed: string) => {
        let id = proposed;
        while (paragraphIds.has(id.toLowerCase())) id = 'word:para:' + (collisionId++).toString(16).toUpperCase();
        paragraphIds.add(id.toLowerCase());
        return id;
    };
    const targets = edits.map(edit => {
        if (edit.kind === 'insert-paragraph' || edit.kind === 'move-paragraph') {
            const before = edit.beforeId ? requireParagraph(context, edit.beforeId) : undefined;
            const after = edit.afterId ? requireParagraph(context, edit.afterId) : undefined;
            if (!(before || after) || [before, after].some(paragraph => paragraph && findParent(context.body, paragraph) !== context.body)) {
                throw new Error('DOCX comparison paragraph changed location');
            }
            if (edit.kind === 'move-paragraph') {
                const paragraph = requireParagraph(context, edit.paragraphId);
                if (paragraph === before || paragraph === after || findParent(context.body, paragraph) !== context.body
                    || !editableParagraph(paragraph) || wordVisibleTextValue(paragraph) !== edit.expected)
                    throw new Error('DOCX comparison move target changed');
                return { edit, before, after, paragraph };
            }
            return { edit, before, after };
        }
        const paragraph = requireParagraph(context, edit.paragraphId);
        if (wordVisibleTextValue(paragraph) !== edit.expected) throw new Error('DOCX comparison text changed; compare the documents again');
        if (edit.kind === 'delete-paragraph' && (!editableParagraph(paragraph) || findParent(context.body, paragraph) !== context.body)) {
            throw new Error('DOCX comparison cannot remove this paragraph');
        }
        const retainsPermissions = edit.kind==='text' && !trackChanges && childOoxmlElements(paragraph)
            .some(permission);
        if (edit.kind === 'text' && !editableParagraph(paragraph,retainsPermissions)) {
            throw new Error('DOCX comparison cannot replace protected content in this paragraph');
        }
        return { edit, paragraph, retainsPermissions };
    });

    const markParagraph = (paragraph: OoxmlXmlElement, kind: 'ins'|'del') => {
        const properties = ensureWordChild(context, paragraph, 'pPr', 0);
        const paragraphMark = ensureWordChild(context, properties, 'rPr', properties.children.length);
        paragraphMark.children.push(revision(kind));
        const runs = childOoxmlElements(paragraph).filter(word('r'));
        const marked = kind === 'del' ? runs.map(run => deletedWordRun(context, run)) : runs;
        paragraph.children = [properties, ...(marked.length ? [revision(kind, marked)] : [])];
    };

    // Multiple spans can refer to the same original paragraph. Process them from the end of its source.
    const replacements = targets.flatMap(({edit, paragraph, retainsPermissions}) =>
        paragraph && (edit.kind === 'text' || edit.kind === 'run-format') ? [{edit, paragraph, retainsPermissions}] : [])
        .sort((a, b) => b.edit.start - a.edit.start);
    for (const { edit, paragraph, retainsPermissions } of replacements) {
        if (retainsPermissions && edit.kind === 'text') {
            // The regular text editor preserves boundary affinity, including
            // adjacent grants belonging to different editors.
            writeWordTextSelectionEdit(context,{kind:'word.editTextSelection',paragraphId:edit.paragraphId,
                startOffset:edit.start,endOffset:edit.end,
                ...(edit.runs.length ? {runs:edit.runs,styleMode:'source'} : {text:''})},paragraph);
            continue;
        }
        if (edit.kind === 'run-format') {
            formatWordRunRange(context, paragraph, {
                startOffset: edit.start, endOffset: edit.end, format: edit.format, ...optionalField('revisionAuthor', revisionAuthor), ...optionalField('revisionDate', revisionDate),
            }, trackChanges);
            continue;
        }
        if (edit.start < 0 || edit.end < edit.start || edit.end > wordVisibleTextLength(paragraph)) {
            throw new RangeError('DOCX comparison edit is outside its paragraph');
        }
        const prefix = splitWordChildrenAtOffset(context, paragraph.children, edit.start);
        const middle = splitWordChildrenAtOffset(context, prefix.after, edit.end - edit.start);
        const modified = edit.runs.map(run => createEditableRunNode(context, run));
        if (!middle.before.filter(item => item.kind === 'element').every(textOnly)) {
            throw new Error('DOCX comparison replacement overlaps protected content');
        }
        const deleted = trackChanges ? middle.before.filter(textOnly).map(run => deletedWordRun(context, run)) : [];
        paragraph.children = [...prefix.before, ...(deleted.length ? [revision('del', deleted)] : []),
            ...(trackChanges && modified.length ? [revision('ins', modified)] : modified), ...middle.after];
    }

    const insertedAfter = new Map<OoxmlXmlElement,OoxmlXmlElement>();
    for (const { edit, paragraph, before, after } of targets) {
        if (edit.kind === 'paragraph-format') {
            if (!paragraph) throw new Error('DOCX comparison paragraph changed');
            if (trackChanges) patchTrackedParagraphFormat(context, paragraph, edit.format, { ...optionalField('author', revisionAuthor), ...optionalField('date', revisionDate) });
            else patchParagraphFormat(context, paragraph, edit.format);
        } else if (edit.kind === 'insert-paragraph' || edit.kind === 'move-paragraph') {
            let created: OoxmlXmlElement;
            if (edit.kind === 'move-paragraph') {
                if (!paragraph) throw new Error('DOCX comparison move target changed');
                if (trackChanges) {
                    created = structuredClone(paragraph);
                    const attr = created.attributes.find(a => a.name.localName === 'paraId');
                    if (!attr) throw new Error('Tracked paragraph moves require a stable paragraph ID');
                    attr.value = newId(edit.paragraphId).split(':').at(-1) ?? '';
                    markParagraph(paragraph, 'del');
                } else {
                    const source = context.body.children.indexOf(paragraph);
                    if (source < 0) throw new Error('DOCX comparison duplicate move');
                    context.body.children.splice(source, 1);
                    created = paragraph;
                }
            } else created = createParagraph(context, edit.runs, edit.format, newId(edit.paragraphId));
            if (trackChanges) markParagraph(created, 'ins');
            const anchor = after && (insertedAfter.get(after) ?? after);
            const siblingIndex = before ? context.body.children.indexOf(before) : anchor ? context.body.children.indexOf(anchor) + 1 : -1;
            if (siblingIndex < 0 || !before && siblingIndex === 0) throw new Error('DOCX comparison insertion target changed');
            context.body.children.splice(siblingIndex, 0, created);
            if (!before && after) insertedAfter.set(after, created);
        }
    }
    for (const { edit, paragraph } of targets) {
        if (edit.kind !== 'delete-paragraph') continue;
        if (!paragraph) throw new Error('DOCX comparison paragraph changed');
        if (trackChanges) markParagraph(paragraph, 'del');
        else context.body.children.splice(context.body.children.indexOf(paragraph), 1);
    }
    if (!childOoxmlElements(context.body).some(node => word('p')(node) || word('tbl')(node))) {
        throw new Error('A DOCX comparison must retain a document body');
    }
}
