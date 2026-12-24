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
import { optionalField, itemAt, isList as isArrayValue } from '@mokrew/contracts/field-values';
import type {
  CommentsExtendedPart, CommentsIdsPart, DocumentTasksPart, WordAstContext, WordCommentTaskUserEdit,
  WordCommand, WordDocumentEditCommand, WordPartChanges,
} from '../../wordTypes.js';
import type {
  OoxmlDraftEntries, OoxmlXmlAttribute, OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode, OoxmlXmlParent,
} from '@mokrew/document/opc/ooxml/index';
import {wordFieldBookmark} from '@mokrew/docx-shared/field-syntax';
import { commentDurableId as normalizeDurableId } from '../../wordDurableId.js';
import { docxStage } from '../../diagnostics.js';
import { nextDocumentGuid, nextDocumentIdentifierBytes } from './wordIdentifiers.js';
import * as path from 'node:path';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { wordNamespaces } from './wordDocumentEditor.part01.js';
import { protectedComplexFieldBoundary, cloneWordElement, cloneOoxmlNode, wordVisibleTextLength, isMathRoot,
  isWordTextElement, removeWordCommentAnchors, findRelatedWordPart, validatedTextOffset,
  wordParagraphHasUnresolvedTextRevision, setFieldText } from './wordDocumentEditor.part03.js';
import {
  wordTrackChangesEnabled, wordParagraphs, requireParagraph, replaceEditableParagraphContent,
  replaceTrackedParagraphContent, assertWordNoteReferencesPreserved, assertWordDynamicBlocksPreserved,
  assertWordLastRenderedPageBreaksPreserved,
} from './wordDocumentEditor.part04.js';
import { commonTextAffixes, wordVisibleTextValue, isLowSurrogate, isHighSurrogate, patchParagraphFormat, nextNumericId, createParagraph } from './wordDocumentEditor.part05.js';
import { insertWordPropertyChild } from './wordDocumentEditor.part06.js';
import {
  ensurePartRelationship, ensureContentTypeOverride, ensureWordChild, directWordChild, wordElement,
  wordAttribute, wordName, attribute, ensureIgnorableNamespace, ensureNamespace, isWord, insertAfter,
  removeNode, findParent, visit, descendantElementsByLocalName, randomWordId,
} from './wordDocumentEditor.part09.js';

// Copying or deleting a tracked paragraph mark would duplicate its
// revision ID or resolve it silently. Require an explicit review action.
export function assertStableWordParagraphMark(paragraph: OoxmlXmlElement) {
    const props = directWordChild(paragraph, 'pPr');
    const mark = props && directWordChild(props, 'rPr');
    if (props && directWordChild(props, 'pPrChange') || mark &&
        ['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange'].some(name => directWordChild(mark, name)))
        throw new Error('Resolve Word paragraph mark revisions before changing paragraph boundaries');
}

function pasteWordParagraphs(context: WordAstContext, entries: OoxmlDraftEntries, partPath: string, command: Extract<WordDocumentEditCommand, { kind: 'word.pasteParagraphs' }>): void {
    if (command.fragment!==undefined || command.paragraphs.length === 0 || command.paragraphs.length > 10_000) {
        throw new TypeError('DOCX rich paste must contain between 1 and 10,000 paragraphs');
    }
    const paragraph = requireParagraph(context, command.paragraphId);
    const removalTargets = (command.removeParagraphIds ?? []).map((id) => requireParagraph(context, id));
    if (removalTargets.length > 10_000)
        throw new TypeError('DOCX rich paste removal exceeds 10,000 paragraphs');
    // A section break belongs to the paragraph mark after the retained
    // suffix. It must stay on that mark even if paste creates several lines.
    const targets = [paragraph, ...removalTargets];
    const endProps = directWordChild(targets.at(-1), 'pPr');
    const section = endProps && directWordChild(endProps, 'sectPr');
    if (command.paragraphs.length > 1 || removalTargets.length) targets.forEach(assertStableWordParagraphMark);
    if (removalTargets.length > 0) {
        if (removalTargets.some(target => wordParagraphHasUnresolvedTextRevision(context, target)))
            throw new Error('Resolve Word revisions before replacing paragraphs');
        if (targets.slice(0, -1).some(node => {
            const props = directWordChild(node, 'pPr');
            return props && directWordChild(props, 'sectPr');
        })) throw new Error('DOCX rich paste cannot cross a section break');
        const parent = findParent(context.root, paragraph);
        if (!parent || removalTargets.some((target) => findParent(context.root, target) !== parent)) {
            throw new Error('DOCX rich paste selection paragraphs must share one parent');
        }
        const startIndex = parent.children.indexOf(paragraph);
        const targetSet = new Set(removalTargets);
        let lastIndex = startIndex;
        for (const target of removalTargets) {
            const targetIndex = parent.children.indexOf(target);
            if (targetIndex <= lastIndex) {
                throw new Error('DOCX rich paste removal paragraphs must follow the selection start in document order');
            }
            const obstructed = parent.children.slice(lastIndex + 1, targetIndex).some((node) => node.kind === 'element' ? !targetSet.has(node) : Boolean(node.value.trim()));
            if (obstructed)
                throw new Error('DOCX rich paste selection cannot cross non-paragraph blocks');
            lastIndex = targetIndex;
        }
        for (const target of removalTargets)
            removeNode(context.root, target);
    }
    const first = command.paragraphs[0];
    if (!first)
        throw new TypeError('DOCX rich paste must contain content');
    const firstRuns = command.paragraphs.length === 1
        ? [...command.beforeRuns, ...first.runs, ...command.afterRuns]
        : [...command.beforeRuns, ...first.runs];
    const replacementRuns = command.paragraphs.flatMap((item, index) => [
        ...(index === 0 ? command.beforeRuns : []),
        ...item.runs,
        ...(index === command.paragraphs.length - 1 ? command.afterRuns : []),
    ]);
    assertWordNoteReferencesPreserved(context, [paragraph, ...removalTargets], replacementRuns);
    assertWordDynamicBlocksPreserved([paragraph, ...removalTargets], replacementRuns);
    assertWordLastRenderedPageBreaksPreserved([paragraph, ...removalTargets], replacementRuns);
    if (wordTrackChangesEnabled(context.partChanges, partPath)) {
        replaceTrackedParagraphContent(context, paragraph, firstRuns, {
            ...optionalField('author', command.revisionAuthor),
            ...optionalField('date', command.revisionDate),
        }, {
            noteReferencesValidated: true,
            dynamicBlocksValidated: true,
            lastRenderedPageBreaksValidated: true,
        });
    }
    else {
        replaceEditableParagraphContent(context, paragraph, firstRuns, {
            noteReferencesValidated: true,
            dynamicBlocksValidated: true,
            lastRenderedPageBreaksValidated: true,
        });
    }
    if (section && (removalTargets.length || command.paragraphs.length > 1))
        removeNode(endProps, section);
    const tailFormat = command.paragraphs.length > 1 && endProps && command.afterRuns.length
        && !command.paragraphs.at(-1)?.paragraphFormat ? cloneOoxmlNode(endProps) : undefined;
    if (first.paragraphFormat)
        patchParagraphFormat(context, paragraph, first.paragraphFormat);
    let previous = paragraph;
    for (let index = 1; index < command.paragraphs.length; index += 1) {
        const pasted = command.paragraphs[index];
        if (!pasted)
            continue;
        const runs = index === command.paragraphs.length - 1
            ? [...pasted.runs, ...command.afterRuns]
            : pasted.runs;
        const next = createParagraph(context, runs, pasted.paragraphFormat);
        insertAfter(context.root, previous, next);
        previous = next;
    }
    if (tailFormat) previous.children.unshift(tailFormat);
    if (section && (removalTargets.length || previous !== paragraph))
        insertWordPropertyChild(context, ensureWordChild(context, previous, 'pPr', 0), section);
}

function addWordComment(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.addComment' }>, clock: { now(): Date } | undefined): void {
    const parts = context.partChanges;
    let startParagraph = requireParagraph(context, command.startParagraphId);
    let endParagraph = requireParagraph(context, command.endParagraphId);
    const paragraphs = wordParagraphs(context);
    const startParagraphIndex = paragraphs.indexOf(startParagraph);
    const endParagraphIndex = paragraphs.indexOf(endParagraph);
    let start = validatedTextOffset(command.startOffset, wordVisibleTextLength(startParagraph), 'startOffset');
    let end = validatedTextOffset(command.endOffset, wordVisibleTextLength(endParagraph), 'endOffset');
    if (startParagraphIndex > endParagraphIndex
        || (startParagraphIndex === endParagraphIndex && start > end)) {
        [startParagraph, endParagraph] = [endParagraph, startParagraph];
        [start, end] = [end, start];
    }
    const commentText = command.text.trim();
    const author = command.author.trim();
    validateWordCommentTextAndAuthor(commentText, author, command.initials, command.date);
    const relatedPartPath = findRelatedWordPart(parts, documentPartPath, /\/comments$/u);
    const commentsPartPath = relatedPartPath ?? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml');
    const commentsDocument = parts.has(commentsPartPath)
        ? parts.read(commentsPartPath)
        : createReviewPart('w', 'comments', context.wordNamespace);
    const commentsRoot = commentsDocument.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    if (!commentsRoot)
        throw new Error(`DOCX comments root is missing: ${commentsPartPath}`);
    const existingIds = childOoxmlElements(commentsRoot)
        .filter((element) => wordNamespaces.has(element.name.namespaceUri) && element.name.localName === 'comment')
        .map((element) => Number(getOoxmlAttribute(element, context.wordNamespace, 'id')))
        .filter((value) => Number.isSafeInteger(value) && value >= 0);
    const id = String(existingIds.length > 0 ? Math.max(...existingIds) + 1 : 0);
    const commentContext = wordCommentContext(context, commentsDocument, commentsRoot);
    const commentParagraph = createWordCommentParagraph(commentContext, commentText);
    docxStage('object-allocated','comment');
    const comment = wordElement(commentContext, 'comment', [
        wordAttribute(commentContext, 'id', id),
        wordAttribute(commentContext, 'author', author),
        ...(command.initials ? [wordAttribute(commentContext, 'initials', command.initials)] : []),
        wordAttribute(commentContext, 'date', command.date ?? requireDocumentClock(clock).now().toISOString()),
    ], [commentParagraph]);
    commentsRoot.children.push(comment);
    parts.write(commentsPartPath, commentsDocument);
    const reference = wordElement(context, 'r', [], [
        wordElement(context, 'commentReference', [wordAttribute(context, 'id', id)]),
    ]);
    if (startParagraph === endParagraph && start === end) {
        // A point comment has a reference run, but no range boundaries.
        insertCommentBoundary(context, startParagraph, start, reference);
    } else {
        insertCommentBoundary(context, startParagraph, start, wordElement(context, 'commentRangeStart', [
            wordAttribute(context, 'id', id),
        ]));
        const rangeEndMarker = wordElement(context, 'commentRangeEnd', [wordAttribute(context, 'id', id)]);
        insertCommentBoundary(context, endParagraph, end, rangeEndMarker);
        const rangeEndIndex = endParagraph.children.indexOf(rangeEndMarker);
        endParagraph.children.splice(rangeEndIndex + 1, 0, reference);
    }
    if (!relatedPartPath) ensurePartRelationship(parts, documentPartPath, context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml
        ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/comments'
        : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
        path.posix.relative(path.posix.dirname(documentPartPath), commentsPartPath), undefined);
    ensureContentTypeOverride(parts, `/${commentsPartPath}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml');
    if (openCommentsIdsPart(parts, documentPartPath)) {
        ensureWordCommentDurableId(documentPartPath, context, id);
    }
}

function wordCommentContext(context: WordAstContext, document: OoxmlXmlDocument, root: OoxmlXmlElement) {
    const wordPrefix = root.name.prefix || 'w';
    if (!root.name.prefix) ensureNamespace(root, wordPrefix, root.name.namespaceUri);
    return { ...context, document, root, body: root, wordNamespace: root.name.namespaceUri, wordPrefix };
}

function createReviewPart(prefix: string, localName: string, namespace: string): OoxmlXmlDocument {
    const root = ooxmlElement(ooxmlName(prefix, localName, namespace));
    ensureNamespace(root, prefix, namespace);
    return { kind: 'document', children: [root] };
}

function insertWordBookmark(context: WordAstContext, command: WordCommand<'word.insertBookmark'> | { name: string; startOffset: number; endOffset: number; startParagraphId?: string; endParagraphId?: string; bookmarkId?: string }, localParagraph?: ReturnType<typeof requireParagraph>, reserved: OoxmlXmlElement[] = []) {
    let startParagraph = localParagraph ?? (command.startParagraphId && requireParagraph(context, command.startParagraphId));
    let endParagraph = localParagraph ?? (command.endParagraphId && requireParagraph(context, command.endParagraphId));
    if (!startParagraph || !endParagraph) throw new Error('Missing DOCX bookmark paragraph');
    const paragraphs = localParagraph ? [localParagraph] : wordParagraphs(context);
    const startParagraphIndex = paragraphs.indexOf(startParagraph);
    const endParagraphIndex = paragraphs.indexOf(endParagraph);
    let start = validatedTextOffset(command.startOffset, wordVisibleTextLength(startParagraph), 'startOffset');
    let end = validatedTextOffset(command.endOffset, wordVisibleTextLength(endParagraph), 'endOffset');
    if (startParagraphIndex > endParagraphIndex
        || (startParagraphIndex === endParagraphIndex && start > end)) {
        [startParagraph, endParagraph] = [endParagraph, startParagraph];
        [start, end] = [end, start];
    }
    const name = validatedWordBookmarkName(command.name);
    const bookmarkStarts = [context.root, ...reserved].flatMap(root => descendantElementsByLocalName(root, 'bookmarkStart'))
        .filter((element) => isWord(element, 'bookmarkStart'));
    if (bookmarkStarts.some((element) => (getOoxmlAttribute(element, context.wordNamespace, 'name') ?? '').toLowerCase() === name.toLowerCase())) {
        throw new Error(`DOCX bookmark name already exists: ${name}`);
    }
    const usedIds = new Set(bookmarkStarts
        .map((element) => getOoxmlAttribute(element, context.wordNamespace, 'id'))
        .filter(Boolean));
    const id = command.bookmarkId ?? nextNumericId(usedIds, 0);
    if (typeof id !== 'string' || !/^\d+$/u.test(id) || usedIds.has(id) || Number(id) > 2_147_483_647) {
        throw new TypeError('DOCX bookmark id is invalid or already in use');
    }
    const startMarker = wordElement(context, 'bookmarkStart', [
        wordAttribute(context, 'id', id),
        wordAttribute(context, 'name', name),
    ]);
    const endMarker = wordElement(context, 'bookmarkEnd', [wordAttribute(context, 'id', id)]);
    if (startParagraph === endParagraph && start === end) {
        insertCommentBoundary(context, startParagraph, start, startMarker);
        insertCommentBoundary(context, endParagraph, end, endMarker);
        return;
    }
    insertCommentBoundary(context, endParagraph, end, endMarker);
    insertCommentBoundary(context, startParagraph, start, startMarker);
}

function deleteWordBookmark(context: WordAstContext, bookmarkId: string, rename?: string) {
    const id = bookmarkId.trim();
    if (!/^\d+$/u.test(id))
        throw new TypeError('DOCX bookmark id must be a non-negative decimal number');
    const markers = descendantElementsByLocalName(context.root, 'bookmarkStart')
        .concat(descendantElementsByLocalName(context.root, 'bookmarkEnd'))
        .filter((element) => wordNamespaces.has(element.name.namespaceUri)
            && getOoxmlAttribute(element, context.wordNamespace, 'id') === id);
    const starts = markers.filter((element) => element.name.localName === 'bookmarkStart');
    const ends = markers.filter((element) => element.name.localName === 'bookmarkEnd');
    if (starts.length !== 1 || ends.length !== 1) {
        throw new Error(`DOCX bookmark range is missing or malformed: ${id}`);
    }
    if (rename !== undefined) {
        const name=validatedWordBookmarkName(rename);
        const ns=context.wordNamespace;
        const previous=getOoxmlAttribute(starts[0],ns,'name');
        const reference=(code: string)=>{
            const target=wordFieldBookmark(code);
            return target?.name.toLowerCase()===previous?.toLowerCase()?target:undefined;
        };
        setOoxmlAttribute(itemAt(starts, 0),wordName(context,'name'),name);
        for(const [kind,key] of [['hyperlink','anchor'],['fldSimple','instr']] as const) {
            for(const element of findOoxmlElements(context.root,ns,kind)) {
                const value=getOoxmlAttribute(element,ns,key);
                if (!value) continue;
                if (kind==='hyperlink' && element.attributes.some(a=>a.name.localName==='id' &&
                    ([OOXML_NAMESPACE.relationshipAttributes,OOXML_NAMESPACE.strictRelationshipAttributes]).some(uri => uri === a.name.namespaceUri))) continue;
                const target=kind==='hyperlink'
                    ? value.toLowerCase()===previous?.toLowerCase()?{start:0,end:value.length}:undefined
                    : reference(value);
                if (!target) continue;
                const next=value.slice(0,target.start)+name+value.slice(target.end);
                if(next!==value) setOoxmlAttribute(element,wordName(context,key),next);
            }
        }
        for (const p of findOoxmlElements(context.root,ns,'p')) {
            let parts: Extract<OoxmlXmlNode, {kind:'text'|'cdata'}>[]=[];
            const flush=()=>{
                const code=parts.map(n=>n.value).join('');
                const target=reference(code);
                let at=0;
                if (target) for (const part of parts) {
                    const end=at+part.value.length;
                    if (target.start<end && target.end>at)
                        part.value=(target.start>=at?part.value.slice(0,target.start-at)+name:'')+
                            part.value.slice(Math.max(0,target.end-at));
                    at=end;
                }
                parts=[];
            };
            // Generated TOCs put PAGEREF runs inside w:hyperlink. A field
            // instruction may itself be split across runs in an inline SDT.
            const visit=(parent: OoxmlXmlElement)=>{
                for(const item of childOoxmlElements(parent)) {
                    if(isWord(item,'instrText')) {
                        parts.push(...item.children.filter(n=>n.kind==='text'||n.kind==='cdata'));
                    } else if(isWord(item,'fldChar')||isWord(item,'p')||isWord(item,'fldSimple')||isWord(item,'t')) {
                        flush();
                    } else visit(item);
                }
            };
            visit(p);
            flush();
        }
        return;
    }
    for (const marker of markers)
        removeNode(context.root, marker);
}

function validatedWordBookmarkName(value: string) {
    const name = value.trim();
    if (!/^[\p{L}_][\p{L}\p{N}_]{0,39}$/u.test(name)) {
        throw new TypeError('DOCX bookmark name must contain 1 to 40 letters, digits, or underscores and cannot start with a digit');
    }
    return name;
}

// A comment's last paragraph owns the thread. Text shown by the editor uses
// the same newline for a paragraph boundary and for an inline break. Keep the
// source boundaries and replace only the changed text in the original runs.
function updateCommentText(context: WordAstContext, comment: OoxmlXmlParent, text: string) {
    const lines: OoxmlXmlElement[][] = [[]];
    const paragraphs = childOoxmlElements(comment);
    let anchored = false;
    let boundaries = '';
    const boundary = (value: string) => {
        boundaries += value;
        lines.push([]);
    };
    const unsafe = () => { throw new Error('DOCX comment contains a protected structure in the edited text'); };
    for (const [index, paragraph] of paragraphs.entries()) {
        if (!isWord(paragraph, 'p') || wordParagraphHasUnresolvedTextRevision(context, paragraph)) unsafe();
        assertStableWordParagraphMark(paragraph);
        if (index) boundary('\n');
        for (const run of childOoxmlElements(paragraph)) {
            if (isWord(run, 'pPr')) continue;
            if (isWord(run, 'bookmarkStart') || isWord(run, 'bookmarkEnd')) {
                anchored = true;
                itemAt(lines, lines.length - 1).push(run);
                continue;
            }
            if (!isWord(run, 'r')) unsafe();
            for (const node of childOoxmlElements(run)) {
                if (isWord(node, 'rPr') || isWord(node, 'annotationRef')) continue;
                if (isWord(node, 't')) itemAt(lines, lines.length - 1).push(node);
                else if (['br', 'cr', 'tab', 'softHyphen', 'noBreakHyphen'].some(name => isWord(node, name))) {
                    if (isWord(node, 'br') && (getOoxmlAttribute(node, context.wordNamespace, 'type') ?? 'textWrapping') !== 'textWrapping') unsafe();
                    boundary(wordVisibleTextValue(node));
                } else unsafe();
            }
        }
    }
    // An explicit replacement can collapse a plain discussion to one line.
    // Never infer which hard breaks to delete from a mixed multiline draft.
    const segments = text.split(/([\t\n\u00ad\u2011])/u);
    if (segments.filter((_: unknown, i: number) => i % 2).join('') !== boundaries) {
        if (anchored || (paragraphs.length > 1 && text.includes('\n'))) unsafe();
        return false;
    }
    for (const [index, nodes] of lines.entries()) {
        const before = nodes.map(wordVisibleTextValue).join('');
        const after = itemAt(segments, index * 2);
        if (before === after) continue;
        const {prefix, suffix} = commonTextAffixes(before, after);
        const end = before.length - suffix;
        let offset = 0;
        let inserted = false;
        for (const node of nodes) {
            if (!isWord(node, 't')) {
                if (prefix < offset && offset < end) unsafe();
                continue;
            }
            const value = wordVisibleTextValue(node);
            const next = offset + value.length;
            const insertion = prefix === end && !inserted && prefix <= next;
            if (insertion || (prefix < next && end > offset)) {
                const updated = value.slice(0, Math.max(0, prefix - offset))
                    + (inserted ? '' : after.slice(prefix, after.length - suffix))
                    + value.slice(Math.max(0, end - offset));
                setFieldText(node, updated, /^\s|\s$/u.test(updated) || getOoxmlAttribute(node, OOXML_NAMESPACE.xml, 'space') === 'preserve');
                inserted = true;
            }
            offset = next;
        }
        if (!inserted) unsafe();
    }
    return true;
}

function updateWordComment(documentPartPath: string, context: WordAstContext, command: WordCommand<'word.updateComment'>) {
    const parts = context.partChanges;
    const id = command.commentId.trim();
    if (!id)
        throw new TypeError('DOCX comment id must not be empty');
    const changedFields = (['text', 'author', 'initials', 'date'] as const)
        .filter((field) => command[field] !== undefined);
    if (changedFields.length === 0)
        throw new TypeError('DOCX comment update must contain at least one change');
    const commentsPartPath = findRelatedWordPart(parts, documentPartPath, /\/comments$/u)
        ?? (parts.has(path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml'))
            ? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml')
            : undefined);
    if (!commentsPartPath)
        throw new Error(`DOCX comment was not found: ${id}`);
    const commentsDocument = parts.read(commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    const comment = commentsRoot && childOoxmlElements(commentsRoot).find((node) => wordNamespaces.has(node.name.namespaceUri)
        && node.name.localName === 'comment'
        && getOoxmlAttribute(node, context.wordNamespace, 'id') === id);
    if (!commentsRoot || !comment)
        throw new Error(`DOCX comment was not found: ${id}`);
    const commentContext = wordCommentContext(context, commentsDocument, commentsRoot);
    const currentAuthor = getOoxmlAttribute(comment, commentContext.wordNamespace, 'author') ?? '';
    const currentInitials = getOoxmlAttribute(comment, commentContext.wordNamespace, 'initials');
    const currentDate = getOoxmlAttribute(comment, commentContext.wordNamespace, 'date');
    const nextText = command.text === undefined ? undefined : command.text.trim().replace(/\r\n?/gu, '\n');
    const nextAuthor = command.author === undefined ? currentAuthor : command.author.trim();
    const nextInitials = command.initials === undefined ? currentInitials : command.initials ?? undefined;
    const nextDate = command.date === undefined ? currentDate : command.date ?? undefined;
    validateWordCommentTextAndAuthor(nextText ?? 'preserved', nextAuthor, nextInitials, nextDate);
    if (nextText !== undefined && !updateCommentText(commentContext, comment, nextText)) {
        const paragraphId = ensureCommentParagraphIdentifier(commentsRoot, comment);
        const replacement = createWordCommentParagraph(commentContext, nextText);
        ensureNamespace(commentsRoot, 'w14', OOXML_NAMESPACE.word2010);
        setOoxmlAttribute(replacement, ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), paragraphId);
        comment.children = [replacement];
    }
    if (command.author !== undefined)
        setOoxmlAttribute(comment, wordName(commentContext, 'author'), nextAuthor);
    if (command.initials !== undefined)
        setOoxmlAttribute(comment, wordName(commentContext, 'initials'), nextInitials);
    if (command.date !== undefined)
        setOoxmlAttribute(comment, wordName(commentContext, 'date'), nextDate);
    parts.write(commentsPartPath, commentsDocument);
}

// Ownership is given by the last comment paragraph and its w15 parent,
// never by the comment's position, author, body anchor or durable id.
function wordCommentSelection(documentPartPath: string, context: WordAstContext, targets: readonly string[]) {
    const parts = context.partChanges;
    const ids = new Set(targets.map((id: string) => id.trim()));
    if (!ids.size || ids.has('')) throw new TypeError('DOCX comment id must not be empty');
    const commentsPartPath = findRelatedWordPart(parts, documentPartPath, /\/comments$/u)
        ?? (parts.has(path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml'))
            ? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml')
            : undefined);
    if (!commentsPartPath)
        throw new Error(`DOCX comment was not found: ${[...ids][0]}`);
    const commentsDocument = parts.read(commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    if (!commentsRoot)
        throw new Error(`DOCX comments root is missing: ${commentsPartPath}`);
    const extended = openCommentsExtended(parts, documentPartPath);
    const comments = new Map<string,OoxmlXmlElement>(), paragraphIdByCommentId = new Map<string,string>(), owners = new Map<string,string>();
    for (const comment of childOoxmlElements(commentsRoot, context.wordNamespace, 'comment')) {
        const id = getOoxmlAttribute(comment, context.wordNamespace, 'id');
        if (!id) continue;
        if (comments.has(id)) throw new Error('Ambiguous DOCX comment identifiers');
        comments.set(id, comment);
        const key = commentParagraphIdentifier(comment)?.toUpperCase();
        if (!key) continue;
        if (owners.has(key)) throw new Error('Ambiguous DOCX comment paragraph identifiers');
        owners.set(key, id);
        paragraphIdByCommentId.set(id, key);
    }
    for (const id of ids) {
        if (!comments.has(id)) throw new Error(`DOCX comment was not found: ${id}`);
    }
    const replies = new Map<string,string[]>(), extensions = new Map<string,OoxmlXmlElement>();
    const ns = OOXML_NAMESPACE.word2012;
    if (extended) {
        if (extended.root.name.namespaceUri !== ns) throw new Error('DOCX commentsEx root is missing');
        for (const entry of childOoxmlElements(extended.root, ns, 'commentEx')) {
            const id = owners.get(getOoxmlAttribute(entry, ns, 'paraId')?.toUpperCase() ?? '');
            if (!id) continue;
            if (extensions.has(id)) throw new Error('Ambiguous DOCX comment thread ownership');
            extensions.set(id, entry);
            const parent = owners.get(getOoxmlAttribute(entry, ns, 'paraIdParent')?.toUpperCase() ?? '');
            if (!parent) continue;
            const children = replies.get(parent) ?? [];
            children.push(id);
            replies.set(parent, children);
        }
    }
    for (const id of ids) {
        for (const reply of replies.get(id) ?? []) ids.add(reply);
    }
    return { commentsPartPath, commentsDocument, commentsRoot, extended, ids, comments, extensions, paragraphIdByCommentId };
}

function deleteWordComment(documentPartPath: string, context: WordAstContext, commentId: string | string[]): void {
    const parts = context.partChanges;
    // Table cells can contain both the thread anchor and mirrored reply anchors.
    // Resolve all IDs against the original part and remove the whole set once.
    const tableRemoval = isArrayValue(commentId);
    const { commentsPartPath, commentsDocument, commentsRoot, extended, ids: deletedIds, paragraphIdByCommentId } =
        wordCommentSelection(documentPartPath, context, tableRemoval ? commentId : [commentId]);
    if (tableRemoval) {
        visit(context.root, node => {
            if (node.name.namespaceUri === context.wordNamespace
                && ['commentRangeStart', 'commentRangeEnd', 'commentReference'].includes(node.name.localName)
                && deletedIds.has(getOoxmlAttribute(node, context.wordNamespace, 'id') ?? '')) {
                throw new Error('A DOCX comment crosses the deleted table boundary');
            }
        });
    }
    commentsRoot.children = commentsRoot.children.filter(node => !(node.kind === 'element'
        && wordNamespaces.has(node.name.namespaceUri)
        && node.name.localName === 'comment'
        && deletedIds.has(getOoxmlAttribute(node, context.wordNamespace, 'id') ?? '')));
    if (!tableRemoval) {
        for (const deletedId of deletedIds) removeWordCommentAnchors(context.document, context.wordNamespace, deletedId);
    }
    const deletedParagraphIds = new Set([...deletedIds].flatMap((deletedId) => {
        const paragraphId = paragraphIdByCommentId.get(deletedId);
        return paragraphId ? [paragraphId.toUpperCase()] : [];
    }));
    if (extended) {
        extended.root.children = extended.root.children.filter((node) => !(node.kind === 'element'
            && node.name.namespaceUri === OOXML_NAMESPACE.word2012 && node.name.localName === 'commentEx'
            && deletedParagraphIds.has((getOoxmlAttribute(node, OOXML_NAMESPACE.word2012, 'paraId') ?? '').toUpperCase())));
        parts.write(extended.partPath, extended.document);
    }
    deleteWordCommentTaskMetadata(documentPartPath, parts, deletedParagraphIds);
    parts.write(commentsPartPath, commentsDocument);
}

function replyWordComment(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.replyComment' }>, clock: { now(): Date } | undefined): void {
    const parts = context.partChanges;
    const parentId = command.commentId.trim();
    const text = command.text.trim();
    const author = command.author.trim();
    if (!parentId)
        throw new TypeError('DOCX parent comment id must not be empty');
    validateWordCommentTextAndAuthor(text, author, command.initials, command.date);
    const commentsPartPath = findRelatedWordPart(parts, documentPartPath, /\/comments$/u)
        ?? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml');
    if (!parts.has(commentsPartPath))
        throw new Error(`DOCX comment was not found: ${parentId}`);
    const commentsDocument = parts.read(commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    if (!commentsRoot)
        throw new Error(`DOCX comments root is missing: ${commentsPartPath}`);
    const comments = childOoxmlElements(commentsRoot).filter((node) => wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comment');
    const parent = comments.find((comment) => getOoxmlAttribute(comment, context.wordNamespace, 'id') === parentId);
    if (!parent)
        throw new Error(`DOCX comment was not found: ${parentId}`);
    const parentParagraphId = ensureCommentParagraphIdentifier(commentsRoot, parent);
    const usedIds = comments.map((comment) => Number(getOoxmlAttribute(comment, context.wordNamespace, 'id')))
        .filter((value) => Number.isSafeInteger(value) && value >= 0);
    const id = String(usedIds.length > 0 ? Math.max(...usedIds) + 1 : 0);
    const commentContext = wordCommentContext(context, commentsDocument, commentsRoot);
    const replyParagraph = createWordCommentParagraph(commentContext, text);
    const replyParagraphId = commentParagraphIdentifier(replyParagraph);
    if (!replyParagraphId)
        throw new Error('DOCX reply paragraph identifier was not generated');
    commentsRoot.children.push(wordElement(commentContext, 'comment', [
        wordAttribute(commentContext, 'id', id),
        wordAttribute(commentContext, 'author', author),
        ...(command.initials ? [wordAttribute(commentContext, 'initials', command.initials)] : []),
        wordAttribute(commentContext, 'date', command.date ?? requireDocumentClock(clock).now().toISOString()),
    ], [replyParagraph]));
    parts.write(commentsPartPath, commentsDocument);
    const extended = ensureCommentsExtended(parts, documentPartPath);
    ensureCommentExtension(extended.root, parentParagraphId);
    const replyExtension = ensureCommentExtension(extended.root, replyParagraphId);
    setOoxmlAttribute(replyExtension, ooxmlName('w15', 'paraIdParent', OOXML_NAMESPACE.word2012), parentParagraphId);
    parts.write(extended.partPath, extended.document);
    mirrorWordCommentAnchors(context, parentId, id);
    if (openCommentsIdsPart(parts, documentPartPath)) {
        ensureWordCommentDurableId(documentPartPath, context, id);
    }
}

function mirrorWordCommentAnchors(context: WordAstContext, parentId: string, replyId: string) {
    const isMarker = (node: OoxmlXmlElement, kind: string) => node.kind === 'element' && isWord(node, kind)
        && getOoxmlAttribute(node, context.wordNamespace, 'id') === parentId;
    const alias = (marker: OoxmlXmlNode) => {
        const copy = cloneOoxmlNode(marker);
        setOoxmlAttribute(copy, wordAttribute(context, 'id', replyId).name, replyId);
        return copy;
    };
    const visit = (parent: OoxmlXmlElement) => {
        parent.children = parent.children.flatMap((node) => {
            if (node.kind !== 'element') return [node];
            if (isMarker(node, 'commentRangeStart') || isMarker(node, 'commentRangeEnd') || isMarker(node, 'commentReference')) {
                return [node, alias(node)];
            }
            if (isWord(node, 'r')) {
                const reference = node.children.find((child) => child.kind==='element' && isMarker(child, 'commentReference'));
                if (reference && node.children.every((child) => child === reference || child.kind === 'element' && isWord(child, 'rPr'))) {
                    return [node, cloneWordElement(node, node.children.map((child) => child === reference ? alias(child) : cloneOoxmlNode(child)))];
                }
            }
            visit(node);
            return [node];
        });
    };
    visit(context.body);
}

function setWordCommentResolved(documentPartPath: string, context: WordAstContext, commentId: string, resolved: boolean): void {
    const parts = context.partChanges;
    const id = commentId.trim();
    const ns = OOXML_NAMESPACE.word2012;
    const { commentsPartPath, commentsDocument, commentsRoot, ids, comments, extensions, extended } =
        wordCommentSelection(documentPartPath, context, [id]);
    // The planner has already followed a reply id to its root. A remaining
    // parent reference here cannot identify an independent root safely.
    if (getOoxmlAttribute(extensions.get(id), ns, 'paraIdParent') !== undefined)
        throw new Error('Missing or ambiguous DOCX comment parent');
    let target = extended;
    let changed = false;
    for (const member of ids) {
        let extension = extensions.get(member);
        const current = getOoxmlAttribute(extension, ns, 'done')?.toLowerCase();
        if (current !== undefined && !['1', '0', 'true', 'false', 'on', 'off'].includes(current))
            throw new Error('Invalid DOCX comment resolution state');
        if (['1', 'true', 'on'].includes(current ?? '') === resolved) continue;
        if (!extension) {
            const comment = comments.get(member);
            if (!comment) throw new Error('Missing DOCX comment');
            const paragraphId = ensureCommentParagraphIdentifier(commentsRoot, comment);
            parts.write(commentsPartPath, commentsDocument);
            target ??= ensureCommentsExtended(parts, documentPartPath);
            extension = ensureCommentExtension(target.root, paragraphId);
        }
        const prefix = extension.attributes.find(a => a.name.namespaceUri === ns && a.name.localName === 'paraId')?.name.prefix;
        if (prefix === undefined) throw new Error('Missing DOCX comment paragraph identifier');
        setOoxmlAttribute(extension, ooxmlName(prefix, 'done', ns), resolved ? '1' : '0');
        changed = true;
    }
    if (changed && target) parts.write(target.partPath, target.document);
}

function validateWordCommentTextAndAuthor(text: string, author: string, initials: string | undefined, date: string | undefined): void {
    if (!text || text.length > 100_000) {
        throw new TypeError('DOCX comment text must contain between 1 and 100,000 characters');
    }
    if (!author || author.length > 255) {
        throw new TypeError('DOCX comment author must contain between 1 and 255 characters');
    }
    if (initials !== undefined && initials.length > 32) {
        throw new TypeError('DOCX comment initials must not exceed 32 characters');
    }
    if (date !== undefined && Number.isNaN(Date.parse(date))) {
        throw new TypeError('DOCX comment date must be an ISO-compatible date');
    }
}

function createWordCommentParagraph(context: WordAstContext, text: string): OoxmlXmlElement {
    return createParagraph(context, [
        {
            text: '',
            styleId: 'CommentReference',
            storyReferenceMark: { kind: 'annotation' },
        },
        { text },
    ], { styleId: 'CommentText' });
}

function commentParagraphIdentifier(comment: OoxmlXmlElement): string | undefined {
    const paragraph = findOoxmlElements(comment, comment.name.namespaceUri, 'p').at(-1)
        ?? (isWord(comment, 'p') ? comment : undefined);
    return getOoxmlAttribute(paragraph, OOXML_NAMESPACE.word2010, 'paraId');
}

function ensureCommentParagraphIdentifier(commentsRoot: OoxmlXmlElement, comment: OoxmlXmlElement): string {
    const paragraph = findOoxmlElements(comment, comment.name.namespaceUri, 'p').at(-1);
    if (!paragraph)
        throw new Error('DOCX comment paragraph is missing');
    const existing = getOoxmlAttribute(paragraph, OOXML_NAMESPACE.word2010, 'paraId');
    if (existing)
        return existing;
    const declared = getOoxmlAttribute(commentsRoot, OOXML_NAMESPACE.xmlns, 'w14');
    if (declared && declared !== OOXML_NAMESPACE.word2010) throw new Error('Ambiguous DOCX comment paragraph namespace');
    const id = randomWordId();
    ensureIgnorableNamespace(commentsRoot, 'w14', OOXML_NAMESPACE.word2010);
    setOoxmlAttribute(paragraph, ooxmlName('w14', 'paraId', OOXML_NAMESPACE.word2010), id);
    return id;
}

const commentsExtendedPart = {
    match: /\/commentsExtended$/u, fileName: 'commentsExtended.xml', localName: 'commentsEx', prefix: 'w15',
    namespace: OOXML_NAMESPACE.word2012,
    relationship: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml',
};
const commentsIdsPart = {
    match: /\/commentsIds$/u, fileName: 'commentsIds.xml', localName: 'commentsIds', prefix: 'w16cid',
    namespace: OOXML_NAMESPACE.word2016Cid,
    relationship: 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml',
};
const documentTasksPart = {
    match: /\/documenttasks$/u, fileName: 'tasks.xml', localName: 'Tasks', prefix: 't',
    namespace: OOXML_NAMESPACE.documentTasks,
    relationship: 'http://schemas.microsoft.com/office/2019/05/relationships/documenttasks',
    contentType: 'application/vnd.ms-office.documenttasks+xml',
};

type ReviewPartSpec = typeof commentsExtendedPart | typeof commentsIdsPart | typeof documentTasksPart;
function openWordReviewPart(documentPartPath: string, parts: WordPartChanges, spec: ReviewPartSpec, ensure: true): CommentsExtendedPart;
function openWordReviewPart(documentPartPath: string, parts: WordPartChanges, spec: ReviewPartSpec): CommentsExtendedPart|undefined;
function openWordReviewPart(documentPartPath: string, parts: WordPartChanges, spec: ReviewPartSpec, ensure = false) {
    const directory = path.posix.dirname(documentPartPath);
    const relatedPart = findRelatedWordPart(parts, documentPartPath, spec.match);
    const partPath = relatedPart ?? path.posix.join(directory, spec.fileName);
    const exists = parts.has(partPath);
    if (!exists && !ensure) return undefined;
    const document: OoxmlXmlDocument = exists ? parts.read(partPath) : createReviewPart(spec.prefix, spec.localName, spec.namespace);
    const root = document.children.find((node):node is OoxmlXmlElement => node.kind === 'element' && node.name.localName === spec.localName);
    if (!root) throw new Error(`DOCX ${spec.localName} root is missing: ${partPath}`);
    if (ensure) {
        if (!relatedPart) ensurePartRelationship(parts, documentPartPath, spec.relationship,
            path.posix.relative(directory, partPath), undefined);
        ensureContentTypeOverride(parts, `/${partPath}`, spec.contentType);
    }
    return { partPath, document, root };
}

function openCommentsExtended(parts: WordPartChanges, documentPartPath: string): CommentsExtendedPart | undefined {
    return openWordReviewPart(documentPartPath, parts, commentsExtendedPart);
}

function ensureCommentsExtended(parts: WordPartChanges, documentPartPath: string): CommentsExtendedPart {
    return openWordReviewPart(documentPartPath, parts, commentsExtendedPart, true);
}

function ensureCommentExtension(root: OoxmlXmlElement, paragraphId: string): OoxmlXmlElement {
    const ns = OOXML_NAMESPACE.word2012;
    const existing = childOoxmlElements(root, ns, 'commentEx').find(element =>
        getOoxmlAttribute(element, ns, 'paraId')?.toUpperCase() === paragraphId.toUpperCase());
    const declared = getOoxmlAttribute(root, OOXML_NAMESPACE.xmlns, 'w15');
    if (declared && declared !== ns) throw new Error('Ambiguous DOCX comments namespace');
    ensureNamespace(root, 'w15', OOXML_NAMESPACE.word2012);
    if (existing)
        return existing;
    const extension = ooxmlElement(ooxmlName('w15', 'commentEx', OOXML_NAMESPACE.word2012), [
        attribute(ooxmlName('w15', 'paraId', OOXML_NAMESPACE.word2012), paragraphId),
    ]);
    root.children.push(extension);
    return extension;
}

function createWordCommentTask(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.createCommentTask' }>, clock: { now(): Date } | undefined): void {
    const parts = context.partChanges;
    validateCommentTaskUser(command.actor, 'actor');
    validateCommentTaskTitle(command.title);
    validateCommentTaskSchedule(command.startDate, command.dueDate);
    validateCommentTaskPriority(command.priority);
    const assignees = validateCommentTaskUsers(command.assignees ?? []);
    const timestamp = commentTaskTimestamp(command.time, clock);
    const durableId = ensureWordCommentDurableId(documentPartPath, context, command.commentId);
    const signedCommentId = durableIdToSignedDecimal(durableId);
    const part = ensureDocumentTasksPart(parts, documentPartPath);
    const taskId = randomTaskGuid();
    const task = taskElement('Task', [taskAttribute('id', taskId)]);
    task.children.push(commentTaskAnchor(signedCommentId));
    const history = taskElement('History');
    task.children.push(history);
    history.children.push(commentTaskEvent(command.actor, timestamp, 'Create', undefined, signedCommentId));
    if (command.title !== undefined) {
        history.children.push(commentTaskEvent(command.actor, timestamp, 'SetTitle', [
            taskAttribute('title', command.title),
        ]));
    }
    for (const assignee of assignees) {
        history.children.push(commentTaskEvent(command.actor, timestamp, 'Assign', taskUserAttributes(assignee)));
    }
    if (command.startDate !== undefined || command.dueDate !== undefined) {
        history.children.push(commentTaskEvent(command.actor, timestamp, 'Schedule', [
            ...(command.startDate !== undefined ? [taskAttribute('startDate', command.startDate)] : []),
            ...(command.dueDate !== undefined ? [taskAttribute('dueDate', command.dueDate)] : []),
        ]));
    }
    if (command.priority !== undefined) {
        history.children.push(commentTaskEvent(command.actor, timestamp, 'Priority', [
            taskAttribute('value', String(command.priority)),
        ]));
    }
    part.root.children.push(task);
    parts.write(part.partPath, part.document);
}

function updateWordCommentTask(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.updateCommentTask' }>, clock: { now(): Date } | undefined): void {
    const parts = context.partChanges;
    validateCommentTaskUser(command.actor, 'actor');
    validateCommentTaskTitle(command.title);
    validateCommentTaskPriority(command.priority);
    validateCommentTaskProgress(command.percentComplete);
    const assignees = command.assignees === undefined
        ? undefined
        : validateCommentTaskUsers(command.assignees);
    const part = openDocumentTasksPart(parts, documentPartPath);
    if (!part)
        throw new Error(`DOCX comment task was not found: ${command.taskId}`);
    const task = findDocumentTask(part.root, command.taskId);
    if (!task)
        throw new Error(`DOCX comment task was not found: ${command.taskId}`);
    const history = directChildByLocalName(task, 'History');
    if (!history)
        throw new Error(`DOCX comment task history is missing: ${command.taskId}`);
    const current = evaluateDocumentTaskState(task);
    const nextStartDate = command.startDate === undefined
        ? current.startDate
        : command.startDate ?? undefined;
    const nextDueDate = command.dueDate === undefined
        ? current.dueDate
        : command.dueDate ?? undefined;
    if (command.startDate !== undefined || command.dueDate !== undefined) {
        validateCommentTaskSchedule(nextStartDate, nextDueDate);
    }
    const timestamp = commentTaskTimestamp(command.time, clock);
    let changed = false;
    const append = (name: string, attributes?: ReturnType<typeof taskAttribute>[]) => {
        history.children.push(commentTaskEvent(command.actor, timestamp, name, attributes));
        changed = true;
    };
    if (command.title !== undefined)
        append('SetTitle', [taskAttribute('title', command.title)]);
    if (assignees !== undefined) {
        append('UnassignAll');
        for (const assignee of assignees)
            append('Assign', taskUserAttributes(assignee));
    }
    if (command.startDate !== undefined || command.dueDate !== undefined) {
        append('Schedule', [
            ...(nextStartDate !== undefined ? [taskAttribute('startDate', nextStartDate)] : []),
            ...(nextDueDate !== undefined ? [taskAttribute('dueDate', nextDueDate)] : []),
        ]);
    }
    if (command.percentComplete !== undefined) {
        append('Progress', [taskAttribute('percentComplete', String(command.percentComplete))]);
    }
    if (command.priority !== undefined)
        append('Priority', [taskAttribute('value', String(command.priority))]);
    if (command.deleted !== undefined && command.deleted !== current.deleted) {
        append(command.deleted ? 'Delete' : 'Undelete');
    }
    if (!changed)
        throw new TypeError('DOCX comment task update must contain at least one change');
    parts.write(part.partPath, part.document);
}

function undoWordCommentTaskEvent(documentPartPath: string, context: WordAstContext, command: Extract<WordDocumentEditCommand, { kind: 'word.undoCommentTaskEvent' }>, clock: { now(): Date } | undefined): void {
    const parts = context.partChanges;
    validateCommentTaskUser(command.actor, 'actor');
    const part = openDocumentTasksPart(parts, documentPartPath);
    const task = part && findDocumentTask(part.root, command.taskId);
    if (!part || !task)
        throw new Error(`DOCX comment task was not found: ${command.taskId}`);
    const history = directChildByLocalName(task, 'History');
    if (!history)
        throw new Error(`DOCX comment task history is missing: ${command.taskId}`);
    const events = childOoxmlElements(history).filter(({ name }) => name.localName === 'Event');
    if (!events.some((event) => getOoxmlAttribute(event, undefined, 'id') === command.eventId)) {
        throw new Error(`DOCX comment task event was not found: ${command.eventId}`);
    }
    const undo = commentTaskEvent(command.actor, commentTaskTimestamp(command.time, clock), 'Undo', [
        taskAttribute('id', command.eventId),
    ]);
    history.children.push(undo);
    if (!validWordTaskHistory(history)) {
        history.children.pop();
        throw new Error('DOCX comment task undo would leave an invalid task history');
    }
    parts.write(part.partPath, part.document);
}

function ensureWordCommentDurableId(documentPartPath: string, context: WordAstContext, commentId: string): string {
    const parts = context.partChanges;
    const id = commentId.trim();
    if (!id)
        throw new TypeError('DOCX comment id must not be empty');
    const commentsPartPath = findRelatedWordPart(parts, documentPartPath, /\/comments$/u)
        ?? path.posix.join(path.posix.dirname(documentPartPath), 'comments.xml');
    if (!parts.has(commentsPartPath))
        throw new Error(`DOCX comment was not found: ${id}`);
    const commentsDocument = parts.read(commentsPartPath);
    const commentsRoot = commentsDocument.children.find((node): node is OoxmlXmlElement => node.kind === 'element' && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === 'comments');
    const comment = commentsRoot && childOoxmlElements(commentsRoot).find((node) => wordNamespaces.has(node.name.namespaceUri)
        && node.name.localName === 'comment'
        && getOoxmlAttribute(node, context.wordNamespace, 'id') === id);
    if (!commentsRoot || !comment)
        throw new Error(`DOCX comment was not found: ${id}`);
    const paragraphId = ensureCommentParagraphIdentifier(commentsRoot, comment).toUpperCase();
    parts.write(commentsPartPath, commentsDocument);
    const ids = ensureCommentsIdsPart(parts, documentPartPath);
    const ns = OOXML_NAMESPACE.word2016Cid;
    const rows = childOoxmlElements(ids.root, ns, 'commentId');
    const linked = rows.filter(node => getOoxmlAttribute(node, ns, 'paraId')?.toUpperCase() === paragraphId);
    if (linked.length > 1) throw new Error('Ambiguous DOCX comment ID mapping');
    const readId = (node: OoxmlXmlElement | undefined) => normalizeDurableId(getOoxmlAttribute(node, ns, 'durableId'));
    if (linked.length) {
        const existing = readId(linked[0]);
        if (!existing) throw new Error('Invalid DOCX comment durable identifier');
        if (rows.some(node => node !== linked[0] && readId(node) === existing))
            throw new Error('Ambiguous DOCX comment durable identifier');
        return existing;
    }
    const durableId = randomPositiveDurableId(new Set(rows.map(readId).filter(Boolean)));
    ids.root.children.push(ooxmlElement(ooxmlName('w16cid', 'commentId', ns), [
        attribute(ooxmlName('w16cid', 'paraId', ns), paragraphId),
        attribute(ooxmlName('w16cid', 'durableId', ns), durableId),
    ]));
    parts.write(ids.partPath, ids.document);
    return durableId;
}

function openCommentsIdsPart(parts: WordPartChanges, documentPartPath: string): CommentsIdsPart | undefined {
    return openWordReviewPart(documentPartPath, parts, commentsIdsPart);
}

function ensureCommentsIdsPart(parts: WordPartChanges, documentPartPath: string): CommentsIdsPart {
    return openWordReviewPart(documentPartPath, parts, commentsIdsPart, true);
}

function openDocumentTasksPart(parts: WordPartChanges, documentPartPath: string): DocumentTasksPart | undefined {
    return openWordReviewPart(documentPartPath, parts, documentTasksPart);
}

function ensureDocumentTasksPart(parts: WordPartChanges, documentPartPath: string): DocumentTasksPart {
    return openWordReviewPart(documentPartPath, parts, documentTasksPart, true);
}

function deleteWordCommentTaskMetadata(documentPartPath: string, parts: WordPartChanges, paragraphIds: ReadonlySet<string>): void {
    const commentsIds = openCommentsIdsPart(parts, documentPartPath);
    if (!commentsIds)
        return;
    const durableIds = new Set<string>();
    const removedParagraphs = new Set<string>();
    commentsIds.root.children = commentsIds.root.children.filter((node) => {
        if (node.kind !== 'element' || node.name.namespaceUri !== OOXML_NAMESPACE.word2016Cid || node.name.localName !== 'commentId')
            return true;
        const paragraphId = getOoxmlAttribute(node, OOXML_NAMESPACE.word2016Cid, 'paraId')?.toUpperCase();
        if (!paragraphId || !paragraphIds.has(paragraphId))
            return true;
        const durableId = normalizeDurableId(getOoxmlAttribute(node, OOXML_NAMESPACE.word2016Cid, 'durableId'));
        if (!durableId) throw new Error('Invalid DOCX comment durable identifier');
        if (removedParagraphs.has(paragraphId) || durableIds.has(durableId))
            throw new Error('Ambiguous DOCX comment ID mapping');
        removedParagraphs.add(paragraphId);
        durableIds.add(durableId);
        return false;
    });
    parts.write(commentsIds.partPath, commentsIds.document);
    if (durableIds.size === 0)
        return;
    for (const retained of childOoxmlElements(commentsIds.root, OOXML_NAMESPACE.word2016Cid, 'commentId')) {
        if (durableIds.has(normalizeDurableId(getOoxmlAttribute(retained, OOXML_NAMESPACE.word2016Cid, 'durableId')) ?? ''))
            throw new Error('Ambiguous DOCX comment durable identifier');
    }
    // Follow the relationship. A conventionally named unrelated part may
    // contain records from another owner and must not be pruned.
    const extraPath = findRelatedWordPart(parts, documentPartPath, /\/commentsExtensible$/u);
    if (extraPath && parts.has(extraPath)) {
        const extra = parts.read(extraPath);
        const ns = OOXML_NAMESPACE.word2018Cid;
        const root = childOoxmlElements(extra, ns, 'commentsExtensible')[0];
        if (!root) throw new Error('DOCX commentsExtensible root is missing');
        const retained = root.children.filter(node => node.kind !== 'element' || node.name.namespaceUri !== ns
            || node.name.localName !== 'commentExtensible'
            || !durableIds.has(normalizeDurableId(getOoxmlAttribute(node, ns, 'durableId')) ?? ''));
        if (retained.length !== root.children.length) {
            root.children = retained;
            parts.write(extraPath, extra);
        }
    }
    const tasks = openDocumentTasksPart(parts, documentPartPath);
    if (!tasks)
        return;
    tasks.root.children = tasks.root.children.filter((node) => {
        if (node.kind !== 'element' || node.name.namespaceUri !== OOXML_NAMESPACE.documentTasks || node.name.localName !== 'Task')
            return true;
        const anchor = currentDocumentTaskAnchor(node);
        return !anchor || !durableIds.has(signedDecimalToDurableId(anchor));
    });
    parts.write(tasks.partPath, tasks.document);
}

function findDocumentTask(root: OoxmlXmlElement, taskId: string): OoxmlXmlElement | undefined {
    return childOoxmlElements(root).find((element) => element.name.localName === 'Task'
        && getOoxmlAttribute(element, undefined, 'id') === taskId);
}

function directChildByLocalName(parent: OoxmlXmlElement, localName: string): OoxmlXmlElement | undefined {
    return childOoxmlElements(parent).find(({ name }) => name.localName === localName);
}

function evaluateDocumentTaskState(task: OoxmlXmlElement): {
  readonly startDate?: string;
  readonly dueDate?: string;
  readonly deleted: boolean;
} {
    const history = directChildByLocalName(task, 'History');
    const events = history
        ? childOoxmlElements(history).filter(({ name }) => name.localName === 'Event')
        : [];
    const undone = undoneDocumentTaskEventIds(events);
    let startDate: string | undefined;
    let dueDate: string | undefined;
    let deleted = false;
    for (const event of events) {
        const id = getOoxmlAttribute(event, undefined, 'id');
        if (!id || undone.has(id))
            continue;
        const action = childOoxmlElements(event).find(({ name }) => DOCUMENT_TASK_ACTIONS.has(name.localName));
        if (!action || action.name.localName === 'Undo')
            continue;
        if (action.name.localName === 'Create') {
            startDate = undefined;
            dueDate = undefined;
            deleted = false;
        }
        else if (action.name.localName === 'Schedule') {
            startDate = getOoxmlAttribute(action, undefined, 'startDate');
            dueDate = getOoxmlAttribute(action, undefined, 'dueDate');
        }
        else if (action.name.localName === 'Delete')
            deleted = true;
        else if (action.name.localName === 'Undelete')
            deleted = false;
    }
    return { ...optionalField('startDate', startDate), ...optionalField('dueDate', dueDate), deleted };
}

function undoneDocumentTaskEventIds(events: readonly OoxmlXmlElement[]): Set<string> {
    const undone = new Set<string>();
    for (let index = events.length - 1; index >= 0; index -= 1) {
        const event = itemAt(events, index);
        const id = getOoxmlAttribute(event, undefined, 'id');
        if (!id || undone.has(id))
            continue;
        const undo = childOoxmlElements(event).find(({ name }) => name.localName === 'Undo');
        const targetId = getOoxmlAttribute(undo, undefined, 'id');
        if (targetId)
            undone.add(targetId);
    }
    return undone;
}

function validWordTaskHistory(history: OoxmlXmlElement): boolean {
    const events = childOoxmlElements(history).filter(({ name }) => name.localName === 'Event');
    const undone = undoneDocumentTaskEventIds(events);
    const firstActiveAction = events.flatMap((event) => {
        const id = getOoxmlAttribute(event, undefined, 'id');
        if (!id || undone.has(id))
            return [];
        const action = childOoxmlElements(event).find(({ name }) => DOCUMENT_TASK_ACTIONS.has(name.localName));
        return action && action.name.localName !== 'Undo' ? [action.name.localName] : [];
    }).at(0);
    return firstActiveAction === 'Create';
}

function currentDocumentTaskAnchor(task: OoxmlXmlElement): string | undefined {
    const directAnchor = directChildByLocalName(task, 'Anchor');
    const direct = commentAnchorSignedId(directAnchor);
    if (direct)
        return direct;
    const history = directChildByLocalName(task, 'History');
    const events = history
        ? childOoxmlElements(history).filter(({ name }) => name.localName === 'Event')
        : [];
    const undone = undoneDocumentTaskEventIds(events);
    let current: string | undefined;
    for (const event of events) {
        const id = getOoxmlAttribute(event, undefined, 'id');
        if (!id || undone.has(id))
            continue;
        const anchor = childOoxmlElements(event).find(({ name }) => name.localName === 'Anchor');
        current = commentAnchorSignedId(anchor) ?? current;
    }
    return current;
}

function commentAnchorSignedId(anchor: OoxmlXmlElement | undefined): string | undefined {
    const comment = anchor && childOoxmlElements(anchor).find(({ name }) => name.localName === 'Comment');
    return getOoxmlAttribute(comment, undefined, 'id');
}

const DOCUMENT_TASK_ACTIONS = new Set([
    'Create', 'Assign', 'Unassign', 'UnassignAll', 'SetTitle', 'Schedule', 'Progress',
    'Priority', 'Delete', 'Undelete', 'Undo',
]);

function commentTaskEvent(actor: WordCommentTaskUserEdit, time: string, actionName: string, actionAttributes?: readonly OoxmlXmlAttribute[], signedCommentId?: string): OoxmlXmlElement {
    return taskElement('Event', [taskAttribute('id', randomTaskGuid()), taskAttribute('time', time)], [
        taskElement('Attribution', taskUserAttributes(actor)),
        ...(signedCommentId ? [commentTaskAnchor(signedCommentId)] : []),
        taskElement(actionName, actionAttributes ?? []),
    ]);
}

function commentTaskAnchor(signedCommentId: string): OoxmlXmlElement {
    return taskElement('Anchor', [], [taskElement('Comment', [taskAttribute('id', signedCommentId)])]);
}

function taskElement(localName: string, attributes: readonly OoxmlXmlAttribute[] = [], children: readonly OoxmlXmlNode[] = []): OoxmlXmlElement {
    return ooxmlElement(ooxmlName('t', localName, OOXML_NAMESPACE.documentTasks), [...attributes], [...children]);
}

function taskAttribute(localName: string, value: string): OoxmlXmlAttribute {
    return attribute(ooxmlName('', localName, ''), value);
}

function taskUserAttributes(user: WordCommentTaskUserEdit): OoxmlXmlAttribute[] {
    return [
        taskAttribute('userId', user.userId),
        taskAttribute('userName', user.userName),
        taskAttribute('userProvider', user.userProvider),
    ];
}

function validateCommentTaskUser(user: WordCommentTaskUserEdit, field: string): void {
    if (!user || typeof user !== 'object')
        throw new TypeError(`DOCX comment task ${field} is required`);
    for (const [name, value] of Object.entries({...user})) {
        if (typeof value !== 'string' || !value.trim() || value.length > 1_024) {
            throw new TypeError(`DOCX comment task ${field}.${name} must contain between 1 and 1,024 characters`);
        }
    }
}

function validateCommentTaskUsers(users: readonly WordCommentTaskUserEdit[]): WordCommentTaskUserEdit[] {
    const isList: boolean = isArrayValue(users);
    if (!isList || users.length > 1_000) {
        throw new TypeError('DOCX comment task assignees must be an array with at most 1,000 entries');
    }
    const unique = new Map<string, WordCommentTaskUserEdit>();
    for (const user of users) {
        validateCommentTaskUser(user, 'assignee');
        unique.set(`${user.userProvider}\u0000${user.userId}`, user);
    }
    return [...unique.values()];
}

function validateCommentTaskTitle(title: string | undefined): void {
    if (title !== undefined && (typeof title !== 'string' || title.length > 10_000)) {
        throw new TypeError('DOCX comment task title must not exceed 10,000 characters');
    }
}

function validateCommentTaskSchedule(startDate: string | undefined, dueDate: string | undefined): void {
    if (startDate !== undefined && Number.isNaN(Date.parse(startDate))) {
        throw new TypeError('DOCX comment task start date must be an ISO-compatible date');
    }
    if (dueDate !== undefined && Number.isNaN(Date.parse(dueDate))) {
        throw new TypeError('DOCX comment task due date must be an ISO-compatible date');
    }
    if (startDate !== undefined && dueDate !== undefined && Date.parse(dueDate) < Date.parse(startDate)) {
        throw new TypeError('DOCX comment task due date must not be earlier than the start date');
    }
}

function validateCommentTaskPriority(priority: number | undefined): void {
    if (priority !== undefined && (!Number.isInteger(priority) || priority < 0 || priority > 10)) {
        throw new TypeError('DOCX comment task priority must be an integer from 0 to 10');
    }
}

function validateCommentTaskProgress(progress: number | undefined): void {
    if (progress !== undefined && (!Number.isInteger(progress) || progress < 0 || progress > 100)) {
        throw new TypeError('DOCX comment task progress must be an integer from 0 to 100');
    }
}

function commentTaskTimestamp(value: string | undefined, clock: { now(): Date } | undefined): string {
    const timestamp = value ?? requireDocumentClock(clock).now().toISOString();
    if (typeof timestamp !== 'string' || !timestamp.trim() || Number.isNaN(Date.parse(timestamp))) {
        throw new TypeError('DOCX comment task time must be an ISO-compatible date');
    }
    return timestamp;
}

function requireDocumentClock(clock: { now(): Date } | undefined) {
    if (typeof clock?.now !== 'function') {
        throw new TypeError('DOCX generated timestamps require a Soil clock Bond endpoint');
    }
    return clock;
}

function randomTaskGuid(): string {
    return nextDocumentGuid();
}

function randomPositiveDurableId(used: ReadonlySet<string | undefined>): string {
    for (let attempt = 0; attempt < 1_000; attempt += 1) {
        const value = nextDocumentIdentifierBytes(4).readUInt32BE(0) & 0x7fffffff;
        if (value === 0 || value === 0x7fffffff)
            continue;
        const id = value.toString(16).toUpperCase().padStart(8, '0');
        if (!used.has(id))
            return id;
    }
    throw new Error('DOCX comment durable identifier space is exhausted');
}

function durableIdToSignedDecimal(durableId: string): string {
    return BigInt.asIntN(32, BigInt(`0x${durableId}`)).toString(10);
}

function signedDecimalToDurableId(value: string): string {
    if (!/^-?\d+$/u.test(value))
        return '';
    const parsed = BigInt(value);
    if (parsed < -2147483648n || parsed > 2147483647n)
        return '';
    return BigInt.asUintN(32, parsed).toString(16).toUpperCase().padStart(8, '0');
}

function insertCommentBoundary(context: WordAstContext, paragraph: OoxmlXmlElement, offset: number, marker: OoxmlXmlElement): void {
    const split = splitWordChildrenAtOffset(context, paragraph.children, offset);
    paragraph.children = [...split.before, marker, ...split.after];
}

function splitWordChildrenAtOffset(context: WordAstContext, children: readonly OoxmlXmlNode[], offset: number): Readonly<{ before: OoxmlXmlNode[]; after: OoxmlXmlNode[] }> {
    const protectedBoundary = protectedComplexFieldBoundary(context, children, offset);
    if (protectedBoundary !== undefined) {
        return {
            before: children.slice(0, protectedBoundary),
            after: children.slice(protectedBoundary),
        };
    }
    const before: OoxmlXmlNode[] = [];
    const after: OoxmlXmlNode[] = [];
    let remaining = offset;
    let boundaryReached = false;
    for (const child of children) {
        const length = wordVisibleTextLength(child);
        if (boundaryReached) {
            after.push(child);
            continue;
        }
        if (length === 0) {
            before.push(child);
            continue;
        }
        if (remaining === 0) {
            boundaryReached = true;
            after.push(child);
            continue;
        }
        if (remaining >= length) {
            before.push(child);
            remaining -= length;
            continue;
        }
        const split = splitWordNodeAtOffset(context, child, remaining);
        if (split.before)
            before.push(split.before);
        if (split.after)
            after.push(split.after);
        boundaryReached = true;
        remaining = 0;
    }
    if (remaining !== 0)
        throw new Error('DOCX comment boundary exceeds paragraph text');
    return { before, after };
}

function splitWordNodeAtOffset(context: WordAstContext, node: OoxmlXmlNode, offset: number): Readonly<{ before?: OoxmlXmlNode; after?: OoxmlXmlNode }> {
    const length = wordVisibleTextLength(node);
    if (offset <= 0)
        return { after: node };
    if (offset >= length)
        return { before: node };
    if (node.kind !== 'element')
        throw new Error('DOCX text boundary is not inside a Word element');
    if (isMathRoot(node)) {
        throw new Error('DOCX equations are atomic; update the equation instead of splitting it');
    }
    if (isWord(node, 'ruby')) {
        throw new Error('DOCX phonetic guides are atomic; update the ruby guide instead of splitting it');
    }
    if (isWord(node, 'fldSimple')) {
        throw new Error('DOCX field results are atomic; update the field instead of splitting its result');
    }
    if (isWordTextElement(node)) {
        const value = node.children.map((child) => child.kind === 'text' || child.kind === 'cdata' ? child.value : '').join('');
        if (isHighSurrogate(value.charCodeAt(offset - 1)) && isLowSurrogate(value.charCodeAt(offset))) {
            throw new Error('DOCX text cannot be split inside a Unicode character');
        }
        const textNode = (text: string) => {
            const element = cloneWordElement(node, [{ kind: 'text', value: text }]);
            if (/^\s|\s$/u.test(text)) setOoxmlAttribute(element, ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), 'preserve');
            return element;
        };
        return {
            before: textNode(value.slice(0, offset)),
            after: textNode(value.slice(offset)),
        };
    }
    const split = splitWordChildrenAtOffset(context, node.children, offset);
    if (isWord(node, 'r')) {
        const properties = node.children.find((child): child is OoxmlXmlElement => child.kind === 'element' && isWord(child, 'rPr'));
        if (properties && !split.after.some((child) => child.kind === 'element' && isWord(child, 'rPr'))) {
            split.after.unshift(cloneOoxmlNode(properties));
        }
    }
    return {
        ...(split.before.length > 0 ? { before: cloneWordElement(node, split.before) } : {}),
        ...(split.after.length > 0 ? { after: cloneWordElement(node, split.after) } : {}),
    };
}
export { pasteWordParagraphs, addWordComment, insertWordBookmark, deleteWordBookmark, validatedWordBookmarkName, updateWordComment, deleteWordComment, replyWordComment, setWordCommentResolved, validateWordCommentTextAndAuthor, createWordCommentParagraph, commentParagraphIdentifier, ensureCommentParagraphIdentifier, openCommentsExtended, ensureCommentsExtended, ensureCommentExtension, createWordCommentTask, updateWordCommentTask, undoWordCommentTaskEvent, ensureWordCommentDurableId, openCommentsIdsPart, ensureCommentsIdsPart, openDocumentTasksPart, ensureDocumentTasksPart, deleteWordCommentTaskMetadata, findDocumentTask, directChildByLocalName, evaluateDocumentTaskState, undoneDocumentTaskEventIds, validWordTaskHistory, currentDocumentTaskAnchor, commentAnchorSignedId, DOCUMENT_TASK_ACTIONS, commentTaskEvent, commentTaskAnchor, taskElement, taskAttribute, taskUserAttributes, validateCommentTaskUser, validateCommentTaskUsers, validateCommentTaskTitle, validateCommentTaskSchedule, validateCommentTaskPriority, validateCommentTaskProgress, commentTaskTimestamp, randomTaskGuid, normalizeDurableId, randomPositiveDurableId, durableIdToSignedDecimal, signedDecimalToDurableId, insertCommentBoundary, splitWordChildrenAtOffset, splitWordNodeAtOffset };
