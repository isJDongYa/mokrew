// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/threadedComments.mjs
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { xlsxThreadPlaceholderId } from './comments.js';

export const XLSX_THREADED_COMMENTS_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
export const XLSX_THREADED_COMMENT_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
export const XLSX_PERSON_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/10/relationships/person';
export const XLSX_THREADED_COMMENTS_CONTENT_TYPE = 'application/vnd.ms-excel.threadedcomments+xml';
export const XLSX_PERSON_CONTENT_TYPE = 'application/vnd.ms-excel.person+xml';

export function parseXlsxThreadedReview(entries, context) {
    const model = parseOoxmlPackageModel(entries);
    const personRelationships = model.relationshipSets.find(({ sourcePart }) => sourcePart === context.workbookPart)?.relationships
        .filter(({ type }) => type === XLSX_PERSON_RELATIONSHIP) ?? [];
    if (personRelationships.length > 1)
        throw new Error('XLSX workbook has multiple persons relationships');
    const persons = personRelationships[0] ? parsePersons(entries, personRelationships[0].resolvedTarget) : [];
    const personById = new Map(persons.map((person) => [person.id.toUpperCase(), person]));
    const commentRelationships = model.relationshipSets.find(({ sourcePart }) => sourcePart === context.worksheetPart)?.relationships
        .filter(({ type }) => type === XLSX_THREADED_COMMENT_RELATIONSHIP) ?? [];
    if (commentRelationships.length > 1)
        throw new Error('XLSX worksheet has multiple threaded-comment relationships');
    if (!commentRelationships[0])
        return Object.freeze({ persons: Object.freeze(persons), comments: Object.freeze([]), conversations: Object.freeze([]) });
    const partPath = commentRelationships[0].resolvedTarget;
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== XLSX_THREADED_COMMENTS_NAMESPACE || root.name.localName !== 'ThreadedComments')
        throw new Error(`XLSX threaded-comments root is invalid: ${partPath}`);
    const ids = new Set();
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
        const textElement = firstOoxmlElement(element, XLSX_THREADED_COMMENTS_NAMESPACE, 'text');
        return Object.freeze({
            id, personId, author: person,
            ...(reference ? { reference } : {}),
            ...(parentId ? { parentId } : {}),
            ...(createdAt ? { createdAt } : {}),
            done: booleanAttribute(element, 'done', false),
            text: elementText(textElement),
            partPath,
            relationshipId: commentRelationships[0].id,
        });
    });
    for (const comment of comments) {
        if (comment.parentId && !ids.has(comment.parentId.toUpperCase()))
            throw new Error(`XLSX threaded comment parent does not exist: ${comment.parentId}`);
    }
    const children = new Map();
    for (const comment of comments) {
        if (!comment.parentId) continue;
        const values = children.get(comment.parentId.toUpperCase()) ?? [];
        values.push(comment);
        children.set(comment.parentId.toUpperCase(), values);
    }
    const placements = new Map((context.legacyComments ?? []).flatMap(note => {
        const thread = xlsxThreadPlaceholderId(note.author.name);
        return thread ? [[thread, note.reference]] : [];
    }));
    const seen = new Set();
    const conversations = comments.filter(({ parentId }) => !parentId).map(rootComment => {
        const stack = [rootComment];
        const messages = [];
        while (stack.length) {
            const item = stack.pop();
            seen.add(item.id.toUpperCase());
            messages.push(item);
            const replies = children.get(item.id.toUpperCase()) ?? [];
            for (let i = replies.length - 1; i >= 0; i--) stack.push(replies[i]);
        }
        return Object.freeze({ id: context.stableSheetId + ':conversation:' + rootComment.id,
            reference: placements.get(rootComment.id.toUpperCase()) ?? rootComment.reference, done: rootComment.done,
            messages: Object.freeze(messages) });
    });
    if (seen.size !== comments.length) throw new Error('XLSX threaded comment parent cycle');
    return Object.freeze({ persons: Object.freeze(persons), comments: Object.freeze(comments), conversations: Object.freeze(conversations) });
}

function parsePersons(entries, partPath) {
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== XLSX_THREADED_COMMENTS_NAMESPACE || root.name.localName !== 'personList')
        throw new Error(`XLSX persons root is invalid: ${partPath}`);
    const ids = new Set();
    return childOoxmlElements(root, XLSX_THREADED_COMMENTS_NAMESPACE, 'person').map((element) => {
        const id = requiredGuid(element, 'id');
        if (ids.has(id.toUpperCase())) throw new Error(`Duplicate XLSX person id: ${id}`);
        ids.add(id.toUpperCase());
        const userId = getOoxmlAttribute(element, '', 'userId');
        const providerId = getOoxmlAttribute(element, '', 'providerId');
        return Object.freeze({
            id, displayName: requiredText(element, 'displayName'), partPath,
            ...(userId !== undefined ? { userId } : {}),
            ...(providerId !== undefined ? { providerId } : {}),
        });
    });
}
function requiredGuid(element, name) { const value = optionalGuid(element, name); if (!value) throw new Error(`XLSX threaded comment ${name} is required`); return value; }
function optionalGuid(element, name) { const value = getOoxmlAttribute(element, undefined, name); if (value !== undefined && !/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/iu.test(value)) throw new Error(`XLSX threaded comment ${name} is not a GUID: ${value}`); return value; }
function requiredText(element, name) { const value = getOoxmlAttribute(element, undefined, name); if (!value) throw new Error(`XLSX person ${name} is required`); return value; }
function optionalDateTime(element, name) { const value = getOoxmlAttribute(element, undefined, name); if (value !== undefined && !Number.isFinite(Date.parse(value))) throw new Error(`XLSX threaded comment ${name} is invalid: ${value}`); return value; }
function booleanAttribute(element, name, fallback) { const value = getOoxmlAttribute(element, undefined, name); if (value === undefined) return fallback; if (['1', 'true', 'on'].includes(value)) return true; if (['0', 'false', 'off'].includes(value)) return false; throw new Error(`XLSX threaded comment ${name} is invalid: ${value}`); }
function elementText(element) { return element?.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('') ?? ''; }
