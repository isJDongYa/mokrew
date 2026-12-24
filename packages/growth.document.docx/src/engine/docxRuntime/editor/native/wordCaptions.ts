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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { wordFieldText, wordFieldValue } from '../../wordFieldNodes.js';
import { activeWordElements, requireParagraph, requireTable } from './wordDocumentEditor.part04.js';
import { createParagraph, nextNumericId } from './wordDocumentEditor.part05.js';
import { createRun } from './wordDocumentEditor.part06.js';
import { insertWordBookmark } from './wordDocumentEditor.part02.js';
import { fieldTargets, insertWordField } from './wordDocumentEditor.part03.js';
import {
  directWordChild, findAncestor, findParent, isWord, randomWordId, requireWordDrawing, wordAttribute, wordElement,
} from './wordDocumentEditor.part09.js';

export function writeWordCaption(context: WordAstContext, command: WordCommand<'word.writeCaption'>) {
    const reference = command.objectKind === 'table' ? requireTable(context, command.objectId)
        : ['equation', 'paragraph'].includes(command.objectKind) ? requireParagraph(context, command.objectId)
        : findAncestor(context.root, requireWordDrawing(context, command.objectId, (command.objectKind === 'chart' ? 'chart' : 'pic')),
            node => isWord(node, 'p'));
    if (!reference) throw new Error('DOCX caption requires a native document object');
    const parent = findParent(context.root, reference);
    if (!parent) throw new Error('The DOCX caption target became detached');
    const heading = createParagraph(context, [], { styleId: 'Caption' });
    if (!command.omitLabel) heading.children.push(createRun(context, { text: command.label + (command.omitSpace ? '' : ' ') }));
    heading.children.push(wordElement(context, 'fldSimple', [
        wordAttribute(context, 'instr', command.instruction),
    ], [createRun(context, { text: command.number })]));
    if (command.text) heading.children.push(createRun(context, { text: ' — ' + command.text }));
    bookmarkCaption(context, heading);
    const index = parent.children.indexOf(reference);
    parent.children.splice(index + (command.placement === 'before' ? 0 : 1), 0, heading);
}

export function writeWordCaptionReference(context: WordAstContext, command: WordCommand<'word.writeCaptionReference'>) {
    const caption = requireParagraph(context, command.sourceParagraphId);
    let bounds: CaptionBounds | undefined;
    if (command.sequenceOrdinal !== undefined) {
        const sequence = fieldTargets(caption, activeWordElements(context))[command.sequenceOrdinal];
        const simple = sequence?.kind === 'simple';
        const instruction = simple ? wordFieldValue(sequence.field, 'instr') : sequence?.instructionTexts.map(wordFieldText).join('');
        if (!sequence || sequence.preserveReason || sequence.kind==='complex' && sequence.hiddenByParent || instruction?.trim() !== command.sequenceInstruction)
            throw new Error('The referenced caption sequence changed');
        // Wrap the actual SEQ, including both controls in a complex field. A mark
        // inside the cached result would disappear on the next field refresh.
        const controlRun = (control: OoxmlXmlElement) => {
            const run = findParent(context.root, control);
            if (!run || !isWord(run, 'r') || run.children.some(node => node.kind === 'element' && node !== control && !isWord(node,'rPr')))
                throw new Error('Cannot isolate the caption sequence control');
            return run;
        };
        const start = caption.children.indexOf((simple ? sequence.field : controlRun(sequence.begin)));
        const end = caption.children.indexOf((simple ? sequence.field : controlRun(sequence.end)));
        if (start < 0 || end < start) throw new Error('Cannot isolate a nested caption sequence');
        bounds = { ...optionalField('start', command.includeLabel ? undefined : start), end };
    }
    if (command.descriptionStart !== undefined) bounds = { from:command.descriptionStart, to:command.descriptionStart+command.result.length };
    const name = command.bookmark ?? bookmarkCaption(context, caption, bounds);
    insertWordField(context, { ...command, kind:'word.insertField', representation: 'simple', instruction: 'REF ' + name + (command.hyperlink ? ' \\h' : ''), result: command.result });
}

type CaptionBounds = {from:number; to:number} | {start?:number; end:number};
function bookmarkCaption(context: WordAstContext, paragraph: OoxmlXmlElement, bounds?: CaptionBounds) {
    const existing = findOoxmlElements(context.root, context.wordNamespace, 'bookmarkStart');
    const allNames = new Set(existing.map(node => getOoxmlAttribute(node, context.wordNamespace, 'name')?.toLowerCase()));
    const ids = new Set([...existing, ...findOoxmlElements(context.root, context.wordNamespace, 'bookmarkEnd')]
        .map(node => getOoxmlAttribute(node, context.wordNamespace, 'id')));
    let name: string;
    do { name = '_RefCaption' + randomWordId(); } while (allNames.has(name.toLowerCase()));
    const id = nextNumericId(ids, 0);
    if (bounds && 'from' in bounds) {
        insertWordBookmark(context, {name,bookmarkId:id,startOffset:bounds.from,endOffset:bounds.to},paragraph);
        return name;
    }
    const start = wordElement(context, 'bookmarkStart', [wordAttribute(context, 'id', id), wordAttribute(context, 'name', name)]);
    const end = wordElement(context, 'bookmarkEnd', [wordAttribute(context, 'id', id)]);
    const properties = directWordChild(paragraph, 'pPr');
    paragraph.children.splice(bounds ? bounds.end + 1 : paragraph.children.length, 0, end);
    paragraph.children.splice(bounds?.start ?? (properties ? paragraph.children.indexOf(properties) + 1 : 0), 0, start);
    return name;
}
