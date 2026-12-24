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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import type { OoxmlQualifiedName, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE, findOoxmlElements, getOoxmlAttribute, ooxmlName } from '@mokrew/document/opc/ooxml/index';
import { markLinkedFieldRefresh } from './wordLinkedFieldNative.js';
import { collectWordContentsGroups, contentsOwners, contentsTag } from '../../wordContentsGroups.js';
import { contentsRun, contentsTitle, contentsParagraph, previousContentsRows } from './wordContentsFormatting.js';
import { createRun } from './wordDocumentEditor.part06.js';
import { activeWordElements, requireParagraph } from './wordDocumentEditor.part04.js';
import { nextNumericId, createParagraph } from './wordDocumentEditor.part05.js';
import { insertBodyBlock } from './wordDocumentEditor.part07.js';
import { fieldControlRun, fieldTextRun } from './wordDocumentEditor.part03.js';
import { ensureIgnorableNamespace, isWord, wordAttribute, wordElement, wordValElement, directWordChild,
  findParent, randomWordId } from './wordDocumentEditor.part09.js';

export function writeWordHeadingContents(context: WordAstContext, command: WordCommand<'word.writeHeadingContents'>) {
    const existing = command.startParagraphId ? requireParagraph(context, command.startParagraphId) : undefined;
    const active = existing ? activeWordElements(context) : undefined;
    const group = existing && collectWordContentsGroups(context.body, active).find(item => item.start === existing);
    if (command.remove) return removeContents(context,command,existing,group);
    if (existing && (!group || group.locked || group.instruction !== (command.previousInstruction ?? command.instruction))) {
        throw new Error('DOCX table of contents changed before the update');
    }
    if (group && !hasReplaceableContentsBoundary(group)) throw new Error('This DOCX table of contents contains content outside its field boundaries');

    if (command.reference) markLinkedFieldRefresh(context, omitUndefined({ ...command.reference, revisionDate: command.revisionDate }));

    const knownBookmarks = findOoxmlElements(context.root, context.wordNamespace, 'bookmarkStart');
    const occupiedNames = new Set(knownBookmarks.map(node => getOoxmlAttribute(node, context.wordNamespace, 'name')?.toLowerCase()));
    const occupiedIds = new Set([...knownBookmarks, ...findOoxmlElements(context.root, context.wordNamespace, 'bookmarkEnd')]
        .map(node => getOoxmlAttribute(node, context.wordNamespace, 'id')));
    const paragraphUids = new Set<string | undefined>(findOoxmlElements(context.root, context.wordNamespace, 'p').map(node =>
        getOoxmlAttribute(node, OOXML_NAMESPACE.word2010, 'paraId')?.toUpperCase()));
    ensureIgnorableNamespace(context.root, 'w14', OOXML_NAMESPACE.word2010);
    const idFor = () => {
        let id: string;
        do { id = randomWordId(); } while (paragraphUids.has(id));
        paragraphUids.add(id);
        return id;
    };
    const nameFor = (source: OoxmlXmlElement) => {
        const attached = source.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && isWord(node, 'bookmarkStart')
            && /^_toc[a-z0-9_]+$/iu.test(getOoxmlAttribute(node, context.wordNamespace, 'name') ?? ''));
        if (attached) return getOoxmlAttribute(attached, context.wordNamespace, 'name');
        let name: string;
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

    if (!command.rows) throw new Error('Missing DOCX contents rows');
    const leader = command.leader && ['none','dot','hyphen','underscore','middleDot'].includes(command.leader) ? command.leader : 'dot';
    const previous = previousContentsRows(group);
    const nodes = command.rows.map((row, index) => {
        const source = row.referenced ? undefined : requireParagraph(context, row.paragraphId);
        const name = source && nameFor(source);
        const pad = (row.level - 1) * 280;
        const prior = previous(name, row.text);
        const defaults = wordElement(context, 'pPr', [], [
            wordValElement(context, 'pStyle', 'TOC' + row.level),
            ...(command.alignRight === false ? [] : [wordElement(context, 'tabs', [], [wordElement(context, 'tab', [
                wordAttribute(context, 'val', 'right'), wordAttribute(context, 'leader', leader), wordAttribute(context, 'pos', String(command.tabStop)),
            ])])]),
            wordElement(context, 'spacing', [wordAttribute(context, 'after', '100')]),
            ...(pad ? [wordElement(context, 'ind', [wordAttribute(context, 'left', String(pad))])] : []),
            wordValElement(context, 'outlineLvl', '9'),
        ]);
        const properties = contentsParagraph(context, defaults, prior, command.replaceTabs === true);
        const runs = contentsTitle(context, row.text, prior);
        if (row.page !== undefined) {
            runs.push(createRun(context, { text: command.alignRight === false ? ' ' : '\t' }));
            const value = contentsRun(context, row.page, prior?.page);
            if (name) {
                const instruction = 'PAGEREF ' + name + (command.hyperlinks ? ' \\h' : '');
                runs.push(fieldControlRun(context, 'begin'), fieldTextRun(context, 'instrText', instruction),
                    fieldControlRun(context, 'separate'), value, fieldControlRun(context, 'end'));
            } else runs.push(value);
        }
        const contents = command.hyperlinks && name
            ? [wordElement(context, 'hyperlink', [wordAttribute(context, 'anchor', name), wordAttribute(context, 'history', '1')], runs)]
            : runs;
        const previousId = index === 0 && group && group.start.attributes.find(({name}: { name: OoxmlQualifiedName }) =>
            name.namespaceUri === OOXML_NAMESPACE.word2010 && name.localName === 'paraId'
            || name.namespaceUri === OOXML_NAMESPACE.mokrewWordIdentifiers && name.localName === 'id');
        return wordElement(context, 'p', [
            previousId ? { ...previousId } : { name: ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), value: idFor() },
        ], [properties, ...contents]);
    });
    const first = nodes[0];
    if (!first) throw new Error('DOCX table of contents has no matching headings');
    if (!command.manual) {
        if (!command.instruction) throw new Error('Missing DOCX contents instruction');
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

    }
    if (group) {
        const start = group.parent.children.indexOf(group.start);
        const length = group.parent.children.indexOf(group.end) - start + 1;
        group.parent.children.splice(start, length, ...nodes);
    } else {
        const insertion=command.afterParagraphId?requireParagraph(context,command.afterParagraphId):undefined;
        if (insertion && findParent(context.root,insertion)!==context.body)
            throw new Error('Place the table of contents directly in the DOCX document body');
        const page=!!command.contentsPage;
        let tail=false;
        if (page) {
            // The title and page boundaries belong to the document part, not to
            // the TOC field. An update replaces only that field's own rows.
            const following=command.before?insertion:insertion&&context.body.children.slice(context.body.children.indexOf(insertion)+1)
              .find(n=>n.kind==='element'&&!isWord(n,'sectPr'));
            const classic=command.contentsPage==='classic';
            const title=createParagraph(context,[{text:command.english?'Contents':'目录',bold:true,fontSize:classic?22:18}],
                {pageBreakBefore:true,alignment:classic?'center':'left',spaceAfter:18,keepNext:true});
            nodes.unshift(title);
            const existing=following?.kind==='element' && isWord(following,'p') &&
              directWordChild(directWordChild(following,'pPr')??following,'pageBreakBefore');
            tail=!!following&&(!existing||['false','off','0'].includes(getOoxmlAttribute(existing,context.wordNamespace,'val') ?? ''));
            if(tail)nodes.push(createParagraph(context,[],{pageBreakBefore:true}));
        }
        const content = wordElement(context, 'sdt', [], [
            wordElement(context, 'sdtPr', [], [
                wordValElement(context,'tag',contentsTag(!!command.manual,page,tail)),
                wordElement(context, 'docPartObj', [], [
                    wordValElement(context, 'docPartGallery', 'Table of Contents'), wordElement(context, 'docPartUnique'),
                ]),
            ]),
            wordElement(context, 'sdtContent', [], nodes),
        ]);
        insertBodyBlock(context,command.afterParagraphId,content,command.before);
    }
}

function hasReplaceableContentsBoundary(group: ReturnType<typeof collectWordContentsGroups>[number]) {
    // A field delimiter may share the same run with ordinary text. Inspect
    // siblings at every depth, including the run itself, before replacing it.
    const cleanEdge = (node: OoxmlXmlNode, delimiter: OoxmlXmlElement, reverse: boolean) => {
        if (node === delimiter) return true;
        if (node.kind !== 'element') return false;
        for (const child of reverse ? [...node.children].reverse() : node.children) {
            if (child.kind === 'element' && (isWord(child, 'pPr') || isWord(child, 'rPr'))) continue;
            if (child.kind === 'text' && !child.value.trim()) continue;
            return cleanEdge(child, delimiter, reverse);
        }
        return false;
    };
    if (!cleanEdge(group.start, group.begin, false) || !cleanEdge(group.end, group.close, true)) return false;
    const protectedNames = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'ins', 'del', 'moveFrom', 'moveTo',
        'sdt', 'drawing', 'pict', 'object', 'sectPr', 'rPrChange', 'pPrChange', 'footnoteReference', 'endnoteReference', 'commentReference']);
    return group.paragraphs.every(paragraph => [...protectedNames].every(name =>
        !findOoxmlElements(paragraph, paragraph.name.namespaceUri, name).length));
}


function removeContents(context: WordAstContext,command: WordCommand<'word.writeHeadingContents'>,existing: OoxmlXmlElement|undefined,group: ReturnType<typeof collectWordContentsGroups>[number]|undefined) {
    if(!existing)throw new Error('请选择有效目录');
    const owner=contentsOwners(context.body).find(o=>o.rows[0]===existing&&o.manual===command.manual);
    if(owner?.locked)throw new Error('选中的目录已有其他内容或已锁定');
    if(command.manual&&!owner)throw new Error('手动目录已改变，请重新选择');
    if(!command.manual) {
        if(!group||group.locked||group.instruction!==command.previousInstruction||!hasReplaceableContentsBoundary(group))
            throw new Error('无法安全删除该目录。请检查域边界和锁定状态');
        if(owner&&(owner.rows.length!==group.paragraphs.length||owner.rows.some((p,i)=>p!==group.paragraphs[i])))
            throw new Error('目录域之外还有正文，未执行删除');
    }
    if(owner) {
        // Retain adjacent material when a user has since filled the empty
        // boundary, added a range marker or inserted another embedded object.
        const extra=owner.paragraphs.filter(p=>command.manual||!owner.rows.includes(p));
        for(const p of extra) {
            if(['bookmarkStart','bookmarkEnd','commentRangeStart','commentRangeEnd','ins','del','moveFrom','moveTo',
                'sdt','drawing','pict','object','sectPr','fldSimple','fldChar','footnoteReference','endnoteReference'].some(
                tag=>findOoxmlElements(p,context.wordNamespace,tag).length))
                throw new Error('目录页另含引用或其他对象，未执行删除');
        }
        if(owner.tail&&findOoxmlElements(itemAt(owner.paragraphs, owner.paragraphs.length - 1),context.wordNamespace,'r').length)
            throw new Error('目录后方已含正文，未执行删除');
        context.body.children.splice(context.body.children.indexOf(owner.control),1);
    } else {
        // For unmarked imported fields remove only the validated field span.
        // A table cell or nested control may depend on its last paragraph.
        if(!group||group.parent!==context.body)throw new Error('请先移除目录外层的内容控件或表格限制');
        const first=group.parent.children.indexOf(group.start),end=group.parent.children.indexOf(group.end);
        if(first<0||end<first)throw new Error('目录范围已失效');
        context.body.children.splice(first,end-first+1);
    }
    if(!context.body.children.some(node=>node.kind==='element'&&isWord(node,'p')))
        insertBodyBlock(context,undefined,createParagraph(context,[]));
}
