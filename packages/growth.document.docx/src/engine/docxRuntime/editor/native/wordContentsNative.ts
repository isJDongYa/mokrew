// @ts-nocheck
import { OOXML_NAMESPACE, findOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { markLinkedFieldRefresh } from './wordLinkedFieldNative.js';
import { collectWordContentsGroups } from '../../wordContentsGroups.js';
import { createRun } from './wordDocumentEditor.part06.js';
import { activeWordElements, requireParagraph } from './wordDocumentEditor.part04.js';
import { nextNumericId, createParagraph } from './wordDocumentEditor.part05.js';
import { insertBodyBlock } from './wordDocumentEditor.part07.js';
import { fieldControlRun, fieldTextRun } from './wordDocumentEditor.part03.js';
import { ensureIgnorableNamespace, isWord, wordAttribute, wordElement, wordValElement, directWordChild,
  findParent, randomWordId } from './wordDocumentEditor.part09.js';

export function writeWordHeadingContents(context, command) {
    const existing = command.startParagraphId && requireParagraph(context, command.startParagraphId);
    const active = existing ? activeWordElements(context) : undefined;
    const group = existing && collectWordContentsGroups(context.body, active).find(item => item.start === existing);
    if (existing && (!group || group.locked || group.instruction !== (command.previousInstruction ?? command.instruction))) {
        throw new Error('DOCX table of contents changed before the update');
    }
    if (group && !hasReplaceableContentsBoundary(group)) throw new Error('This DOCX table of contents contains content outside its field boundaries');

    if (command.reference) markLinkedFieldRefresh(context, { ...command.reference, revisionDate: command.revisionDate });

    const knownBookmarks = findOoxmlElements(context.root, context.wordNamespace, 'bookmarkStart');
    const occupiedNames = new Set(knownBookmarks.map(node => getOoxmlAttribute(node, context.wordNamespace, 'name')?.toLowerCase()));
    const occupiedIds = new Set([...knownBookmarks, ...findOoxmlElements(context.root, context.wordNamespace, 'bookmarkEnd')]
        .map(node => getOoxmlAttribute(node, context.wordNamespace, 'id')));
    const paragraphUids = new Set(findOoxmlElements(context.root, context.wordNamespace, 'p').map(node =>
        getOoxmlAttribute(node, OOXML_NAMESPACE.word2010, 'paraId')?.toUpperCase()));
    ensureIgnorableNamespace(context.root, 'w14', OOXML_NAMESPACE.word2010);
    const idFor = () => {
        let id;
        do { id = randomWordId(); } while (paragraphUids.has(id));
        paragraphUids.add(id);
        return id;
    };
    const nameFor = (source) => {
        const attached = source.children.find(node => node.kind === 'element' && isWord(node, 'bookmarkStart')
            && /^_toc[a-z0-9_]+$/iu.test(getOoxmlAttribute(node, context.wordNamespace, 'name') ?? ''));
        if (attached) return getOoxmlAttribute(attached, context.wordNamespace, 'name');
        let name;
        do { name = '_Toc' + randomWordId(); } while (occupiedNames.has(name.toLowerCase()));
        occupiedNames.add(name.toLowerCase());
        const numericId = nextNumericId(occupiedIds, 0);
        occupiedIds.add(numericId);
        const start = wordElement(context, 'bookmarkStart', [wordAttribute(context, 'id', numericId), wordAttribute(context, 'name', name)]);
        const end = wordElement(context, 'bookmarkEnd', [wordAttribute(context, 'id', numericId)]);
        const props = directWordChild(source, 'pPr');
        source.children.splice(props ? source.children.indexOf(props) + 1 : 0, 0, start);
        source.children.push(end);
        return name;
    };

    const leader = ['none','dot','hyphen','underscore','middleDot'].includes(command.leader) ? command.leader : 'dot';
    const nodes = command.rows.map((row, index) => {
        const source = row.referenced ? undefined : requireParagraph(context, row.paragraphId);
        const name = source && nameFor(source);
        const pad = (row.level - 1) * 280;
        const properties = wordElement(context, 'pPr', [], [
            wordValElement(context, 'pStyle', 'TOC' + row.level),
            ...(command.alignRight === false ? [] : [wordElement(context, 'tabs', [], [wordElement(context, 'tab', [
                wordAttribute(context, 'val', 'right'), wordAttribute(context, 'leader', leader), wordAttribute(context, 'pos', String(command.tabStop)),
            ])])]),
            wordElement(context, 'spacing', [wordAttribute(context, 'after', '100')]),
            ...(pad ? [wordElement(context, 'ind', [wordAttribute(context, 'left', String(pad))])] : []),
            wordValElement(context, 'outlineLvl', '9'),
        ]);
        const runs = [createRun(context, { text: row.text })];
        if (row.page !== undefined) {
            runs.push(createRun(context, { text: command.alignRight === false ? ' ' : '\t' }));
            const value = createRun(context, { text: row.page });
            runs.push(name ? wordElement(context, 'fldSimple', [
                wordAttribute(context, 'instr', 'PAGEREF ' + name + (command.hyperlinks ? ' \\h' : '')),
            ], [value]) : value);
        }
        const contents = command.hyperlinks && name
            ? [wordElement(context, 'hyperlink', [wordAttribute(context, 'anchor', name), wordAttribute(context, 'history', '1')], runs)]
            : runs;
        const requestedId = index === 0 && group && getOoxmlAttribute(group.start, OOXML_NAMESPACE.word2010, 'paraId');
        return wordElement(context, 'p', [
            { name: ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), value: requestedId || idFor() },
        ], [properties, ...contents]);
    });
    const first = nodes[0];
    if (!first) throw new Error('DOCX table of contents has no matching headings');
    first.children.splice(1, 0, fieldControlRun(context, 'begin'), fieldTextRun(context, 'instrText', command.instruction),
        fieldControlRun(context, 'separate'));
    const end = wordElement(context, 'p', [
        { name: ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), value: idFor() },
    ], [
        wordElement(context, 'pPr', [], [wordElement(context, 'spacing', [
            wordAttribute(context, 'after', '0'), wordAttribute(context, 'before', '0'),
            wordAttribute(context, 'line', '20'), wordAttribute(context, 'lineRule', 'exact'),
        ])]),
        fieldControlRun(context, 'end'),
    ]);
    nodes.push(end);

    if (group) {
        const start = group.parent.children.indexOf(group.start);
        const length = group.parent.children.indexOf(group.end) - start + 1;
        group.parent.children.splice(start, length, ...nodes);
    } else {
        const content = wordElement(context, 'sdt', [], [
            wordElement(context, 'sdtPr', [], [wordElement(context, 'docPartObj', [], [
                wordValElement(context, 'docPartGallery', 'Table of Contents'), wordElement(context, 'docPartUnique'),
            ])]),
            wordElement(context, 'sdtContent', [], nodes),
        ]);
        if (command.afterParagraphId) {
            const insertion = requireParagraph(context, command.afterParagraphId);
            if (findParent(context.root, insertion) !== context.body) throw new Error('Place the table of contents directly in the DOCX document body');
        }
        insertBodyBlock(context, command.afterParagraphId, content);
        if (command.contentsPage) {
            // Keep the title and page boundaries outside the field. A refresh only replaces the result.
            const index=context.body.children.indexOf(content);
            const following=context.body.children.slice(index+1).find(n=>n.kind==='element'&&!isWord(n,'sectPr'));
            const classic=command.contentsPage==='classic';
            const title=createParagraph(context,[{text:'目录',bold:true,fontSize:classic?22:18}],
                {pageBreakBefore:true,alignment:classic?'center':'left',spaceAfter:18,keepNext:true});
            context.body.children.splice(index,0,title);
            if (!following || !isWord(following,'p') || !directWordChild(directWordChild(following,'pPr')??following,'pageBreakBefore')) {
                context.body.children.splice(index+2,0,createParagraph(context,[],{pageBreakBefore:true}));
            }
        }
    }
}

function hasReplaceableContentsBoundary(group) {
    const contains = (node, element) => node === element || node.kind === 'element' && node.children.some(child => contains(child, element));
    const visible = node => node.kind === 'element' && !isWord(node, 'pPr') || node.kind === 'text' && Boolean(node.value.trim());
    const first = group.start.children.findIndex(node => contains(node, group.begin));
    const last = group.end.children.findIndex(node => contains(node, group.close));
    if (first < 0 || last < 0 || group.start.children.slice(0, first).some(visible) || group.end.children.slice(last + 1).some(visible)) return false;
    const protectedNames = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'ins', 'del', 'moveFrom', 'moveTo',
        'sdt', 'drawing', 'pict', 'object', 'sectPr']);
    return group.paragraphs.every(paragraph => [...protectedNames].every(name =>
        !findOoxmlElements(paragraph, paragraph.name.namespaceUri, name).length));
}
