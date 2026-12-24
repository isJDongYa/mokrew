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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlArchiveEntries, OoxmlPackageModel, OoxmlPackageRelationship, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import { xmlDateTime } from './xmlDateTime.js';
import { xlsxThreadPlaceholderId } from './comments.js';

export const XLSX_THREADED_COMMENTS_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
export const XLSX_THREADED_COMMENT_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
export const XLSX_PERSON_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/10/relationships/person';
export const XLSX_THREADED_COMMENTS_CONTENT_TYPE = 'application/vnd.ms-excel.threadedcomments+xml';
export const XLSX_PERSON_CONTENT_TYPE = 'application/vnd.ms-excel.person+xml';

function reviewTarget(entries: OoxmlArchiveEntries, model: OoxmlPackageModel, relationship: OoxmlPackageRelationship, type: string) {
    const path = relationship.resolvedTarget;
    if (relationship.targetMode !== 'Internal' || !path || !entries.has(path)
        || ooxmlContentTypeForPart(model.contentTypes, path)?.toLowerCase() !== type) {
        throw new Error('Invalid XLSX review relationship or content type: ' + relationship.id);
    }
    if (type === XLSX_THREADED_COMMENTS_CONTENT_TYPE) {
        const owners = model.relationshipSets.filter(set => set.relationships.some(rel =>
            rel.type === XLSX_THREADED_COMMENT_RELATIONSHIP && rel.resolvedTarget === path));
        if (owners.length !== 1) throw new Error('XLSX threaded comments cannot be shared between worksheets');
    }
    return path;
}

export function parseXlsxThreadedReview(entries: OoxmlArchiveEntries, context: {
    stableSheetId:string;
    workbookPart:string;
    worksheetPart:string;
    legacyComments?:readonly import('./spreadsheetTypes.js').XlsxWorksheetCommentModel[];
}) {
    const model = readXlsxPackageGraph(entries);
    const personRelationships = model.relationshipSets.find(({ sourcePart }) => sourcePart === context.workbookPart)?.relationships
        .filter(({ type }) => type === XLSX_PERSON_RELATIONSHIP) ?? [];
    if (personRelationships.length > 1)
        throw new Error('XLSX workbook has multiple persons relationships');
    const persons = personRelationships[0] ? parsePersons(entries, reviewTarget(entries, model, personRelationships[0], XLSX_PERSON_CONTENT_TYPE)) : [];
    const personById = new Map(persons.map((person) => [person.id.toUpperCase(), person]));
    const commentRelationships = model.relationshipSets.find(({ sourcePart }) => sourcePart === context.worksheetPart)?.relationships
        .filter(({ type }) => type === XLSX_THREADED_COMMENT_RELATIONSHIP) ?? [];
    if (commentRelationships.length > 1)
        throw new Error('XLSX worksheet has multiple threaded-comment relationships');
    if (!commentRelationships[0])
        return Object.freeze({ persons: Object.freeze(persons), comments: Object.freeze([]), conversations: Object.freeze([]) });
    const partPath = reviewTarget(entries, model, commentRelationships[0], XLSX_THREADED_COMMENTS_CONTENT_TYPE);
    const document = inspectXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== XLSX_THREADED_COMMENTS_NAMESPACE || root.name.localName !== 'ThreadedComments')
        throw new Error(`XLSX threaded-comments root is invalid: ${partPath}`);
    const ids = new Set<string>();
    reviewOrder(root, ['threadedComment','extLst'], 'threadedComment');
    const mentionIds = new Set<string>();
    const comments = childOoxmlElements(root, XLSX_THREADED_COMMENTS_NAMESPACE, 'threadedComment').map((element) => {
        const id = requiredGuid(element, 'id');
        if (ids.has(id.toUpperCase())) throw new Error(`Duplicate XLSX threaded comment id: ${id}`);
        ids.add(id.toUpperCase());
        const personId = requiredGuid(element, 'personId');
        const person = personById.get(personId.toUpperCase());
        if (!person) throw new Error(`XLSX threaded comment person does not exist: ${personId}`);
        const rawReference = getOoxmlAttribute(element, undefined, 'ref');
        const reference = rawReference ? formatXlsxCellReference(parseXlsxCellReference(rawReference)) : undefined;
        const parentId = optionalGuid(element, 'parentId');
        const createdAt = optionalDateTime(element, 'dT');
        reviewOrder(element,['text','mentions','extLst']);
        const text = decodeSpreadsheetText(elementText(firstOoxmlElement(element, XLSX_THREADED_COMMENTS_NAMESPACE, 'text')));
        const list = firstOoxmlElement(element, XLSX_THREADED_COMMENTS_NAMESPACE, 'mentions');
        const mentions: Readonly<{ id: string; personId: string; startIndex: number; length: number; }>[] = [];
        if (list) {
            reviewOrder(list,['mention'],'mention');
            for (const mention of childOoxmlElements(list, XLSX_THREADED_COMMENTS_NAMESPACE, 'mention')) {
                const personId = requiredGuid(mention, 'mentionpersonId');
                if (!personById.has(personId.toUpperCase())) throw new Error('XLSX mention person does not exist');
                const id = requiredGuid(mention,'mentionId');
                if (mentionIds.has(id.toUpperCase())) throw new Error('Duplicate XLSX mention id: '+id);
                mentionIds.add(id.toUpperCase());
                const startIndex = mentionOffset(mention,'startIndex');
                const length = mentionOffset(mention,'length');
                if (startIndex + length > text.length) throw new Error('XLSX mention exceeds comment text');
                mentions.push(Object.freeze({id, personId, startIndex, length}));
            }
        }
        return Object.freeze({
            id, personId, author: person,
            ...(reference ? { reference } : {}),
            ...(parentId ? { parentId } : {}),
            ...(createdAt ? { createdAt } : {}),
            done: booleanAttribute(element, 'done', false),
            text, ...(list && {mentions: Object.freeze(mentions)}),
            partPath,
            relationshipId: itemAt(commentRelationships, 0).id,
        });
    });
    if (!comments.length) throw new Error('XLSX threaded comments part is empty');
    for (const comment of comments) {
        if (comment.parentId && !ids.has(comment.parentId.toUpperCase()))
            throw new Error(`XLSX threaded comment parent does not exist: ${comment.parentId}`);
    }
    const children = new Map<string, typeof comments>();
    for (const comment of comments) {
        if (!comment.parentId) continue;
        const values = children.get(comment.parentId.toUpperCase()) ?? [];
        values.push(comment);
        children.set(comment.parentId.toUpperCase(), values);
    }
    const placements = new Map<string,string>();
    for (const note of context.legacyComments ?? []) {
        const thread = xlsxThreadPlaceholderId(note.author.name);
        if (thread && !placements.has(thread)) placements.set(thread, note.reference);
    }
    const seen = new Set<string>();
    const conversations = comments.filter(({ parentId }) => !parentId).map(rootComment => {
        const stack = [rootComment];
        const messages: Array<typeof rootComment> = [];
        while (stack.length) {
            const item = stack.pop();
            if (!item) break;
            seen.add(item.id.toUpperCase());
            messages.push(item);
            const replies = children.get(item.id.toUpperCase()) ?? [];
            for (let i = replies.length - 1; i >= 0; i--) stack.push(itemAt(replies, i));
        }
        return Object.freeze({ id: context.stableSheetId + ':conversation:' + rootComment.id,
            ...optionalField('reference', placements.get(rootComment.id.toUpperCase()) ?? rootComment.reference), done: rootComment.done,
            messages: Object.freeze(messages) });
    });
    if (seen.size !== comments.length) throw new Error('XLSX threaded comment parent cycle');
    return Object.freeze({ persons: Object.freeze(persons), comments: Object.freeze(comments), conversations: Object.freeze(conversations) });
}

function parsePersons(entries: OoxmlArchiveEntries, partPath: string) {
    const document = inspectXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== XLSX_THREADED_COMMENTS_NAMESPACE || root.name.localName !== 'personList')
        throw new Error(`XLSX persons root is invalid: ${partPath}`);
    const ids = new Set<string>();
    reviewOrder(root,['person','extLst'],'person');
    return childOoxmlElements(root, XLSX_THREADED_COMMENTS_NAMESPACE, 'person').map((element) => {
        reviewOrder(element,['extLst']);
        const id = requiredGuid(element, 'id');
        if (ids.has(id.toUpperCase())) throw new Error(`Duplicate XLSX person id: ${id}`);
        ids.add(id.toUpperCase());
        const userId = getOoxmlAttribute(element, '', 'userId');
        const providerId = getOoxmlAttribute(element, '', 'providerId');
        return Object.freeze({
            id, displayName: decodeSpreadsheetText(requiredText(element, 'displayName')), partPath,
            ...(userId !== undefined ? { userId:decodeSpreadsheetText(userId) } : {}),
            ...(providerId !== undefined ? { providerId:decodeSpreadsheetText(providerId) } : {}),
        });
    });
}
// MS-XLSX §5.23. Leave opaque foreign extension content untouched.
function reviewOrder(parent: OoxmlXmlElement,names: string[],repeated?: string) {
    let prior = -1;
    for (const child of childOoxmlElements(parent,XLSX_THREADED_COMMENTS_NAMESPACE)) {
        const key = child.name.localName;
        const index = names.indexOf(key);
        if (index < 0 || prior > index || (prior === index && key !== repeated))
            throw new Error('XLSX unexpected review child '+key+' in '+parent.name.localName);
        prior = index;
    }
}
function mentionOffset(element: OoxmlXmlElement,name: string) {
    const raw = getOoxmlAttribute(element,undefined,name)?.trim();
    if (!raw || !/^\+?\d+$/u.test(raw) || Number(raw) > 0xFFFF_FFFF)
        throw new Error('XLSX invalid mention '+name);
    return Number(raw);
}
function requiredGuid(element: OoxmlXmlElement, name: string) { const value = optionalGuid(element, name); if (!value) throw new Error(`XLSX threaded comment ${name} is required`); return value; }
function optionalGuid(element: OoxmlXmlElement, name: string) { const value = getOoxmlAttribute(element, undefined, name); if (value !== undefined && !/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/iu.test(value)) throw new Error(`XLSX threaded comment ${name} is not a GUID: ${value}`); return value; }
function requiredText(element: OoxmlXmlElement, name: string) { const value = getOoxmlAttribute(element, undefined, name); if (!value) throw new Error(`XLSX person ${name} is required`); return value; }
function optionalDateTime(element: OoxmlXmlElement, name: string): string | undefined { const value = getOoxmlAttribute(element, undefined, name); if (value !== undefined && !xmlDateTime(value)) throw new Error(`XLSX threaded comment ${name} is invalid: ${value}`); return value; }
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean { const value = getOoxmlAttribute(element, undefined, name); if (value === undefined) return fallback; if (['1', 'true'].includes(value)) return true; if (['0', 'false'].includes(value)) return false; throw new Error(`XLSX threaded comment ${name} is invalid: ${value}`); }
function elementText(element: OoxmlXmlElement | undefined): string { return element?.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('') ?? ''; }
