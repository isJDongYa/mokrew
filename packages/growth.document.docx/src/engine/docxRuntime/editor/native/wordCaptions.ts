// @ts-nocheck
import { findOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { requireParagraph, requireTable } from './wordDocumentEditor.part04.js';
import { createParagraph, nextNumericId } from './wordDocumentEditor.part05.js';
import { createRun } from './wordDocumentEditor.part06.js';
import { insertWordField } from './wordDocumentEditor.part03.js';
import {
  directWordChild, findAncestor, findParent, isWord, randomWordId, requireWordDrawing, wordAttribute, wordElement,
} from './wordDocumentEditor.part09.js';

export function writeWordCaption(context, command) {
    const reference = command.objectKind === 'table' ? requireTable(context, command.objectId)
        : ['equation', 'paragraph'].includes(command.objectKind) ? requireParagraph(context, command.objectId)
        : findAncestor(context.root, requireWordDrawing(context, command.objectId, command.objectKind === 'chart' ? 'chart' : 'pic'),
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

export function writeWordCaptionReference(context, command) {
    const caption = requireParagraph(context, command.sourceParagraphId);
    const name = command.bookmark ?? bookmarkCaption(context, caption);
    insertWordField(context, { ...command, representation: 'simple', instruction: 'REF ' + name + ' \\h', result: command.result });
}

function bookmarkCaption(context, paragraph) {
    const existing = findOoxmlElements(context.root, context.wordNamespace, 'bookmarkStart');
    const allNames = new Set(existing.map(node => getOoxmlAttribute(node, context.wordNamespace, 'name')?.toLowerCase()));
    const ids = new Set([...existing, ...findOoxmlElements(context.root, context.wordNamespace, 'bookmarkEnd')]
        .map(node => getOoxmlAttribute(node, context.wordNamespace, 'id')));
    let name;
    do { name = '_RefCaption' + randomWordId(); } while (allNames.has(name.toLowerCase()));
    const id = nextNumericId(ids, 0);
    const start = wordElement(context, 'bookmarkStart', [wordAttribute(context, 'id', id), wordAttribute(context, 'name', name)]);
    const end = wordElement(context, 'bookmarkEnd', [wordAttribute(context, 'id', id)]);
    const properties = directWordChild(paragraph, 'pPr');
    paragraph.children.splice(properties ? paragraph.children.indexOf(properties) + 1 : 0, 0, start);
    paragraph.children.push(end);
    return name;
}
