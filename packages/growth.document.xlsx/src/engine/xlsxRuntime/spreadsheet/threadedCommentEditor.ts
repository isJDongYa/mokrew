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
import { itemAt } from '@mokrew/contracts/field-values';
import type { XlsxWorksheetModel } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, cloneOoxmlNode, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { encodeSpreadsheetText, decodeSpreadsheetText } from './spreadsheetText.js';
import { xmlDateTime, xmlInstant } from './xmlDateTime.js';
import { inspectXlsxPackage } from './package.js';
import { XLSX_PERSON_CONTENT_TYPE, XLSX_PERSON_RELATIONSHIP, XLSX_THREADED_COMMENTS_CONTENT_TYPE, XLSX_THREADED_COMMENTS_NAMESPACE, XLSX_THREADED_COMMENT_RELATIONSHIP } from './threadedComments.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxDeleteCommentEdit, applyXlsxSetCommentEdit } from './commentEditor.js';
import { xlsxThreadPlaceholderId } from './comments.js';
import { newXlsxObjectIdentity } from './objectIdentity.js';

type AddThread = {
    sheetId:string; cell:string; parentId?:string; createdAt:string; done?:boolean; text:string;
    author:{displayName:string;userId:string;providerId:string};
};
type ThreadEdit = {sheetId:string;commentId:string};

export function applyXlsxAddThreadedCommentEdit(entries: Map<string, Uint8Array>, edit: AddThread) {
    validateEdit(edit);
    const before = snapshotXlsxPartState(entries);
    const context = reviewContext(entries, edit.sheetId);
    const review = { comments: context.model.threadedComments, conversations: context.model.reviewConversations };
    const reference = formatXlsxCellReference(parseXlsxCellReference(edit.cell));
    const conversation = review.conversations.find(item => item.reference === reference);
    const parent = edit.parentId && conversation?.messages.find(({ id }) => id.toUpperCase() === edit.parentId?.toUpperCase());
    if (edit.parentId && !parent) throw new Error(`XLSX threaded comment parent was not found at ${edit.cell}: ${edit.parentId}`);
    if (parent && conversation?.done) throw new Error('Reopen this worksheet thread to reply');
    if (!parent && conversation) throw new Error('A threaded comment already exists at this cell');
    if (!parent && context.model.comments.some(comment => comment.reference === reference)) {
        throw new Error('A legacy note already exists at this cell');
    }
    const personPart = ensurePersonsPart(entries, context);
    const personDocument = readXlsxPartTree(entries, personPart);
    const personRoot = personDocument.children.find((node) => node.kind === 'element');
    if (!personRoot) throw new Error('Missing XLSX threaded comment personRoot');
    let person = childOoxmlElements(personRoot, XLSX_THREADED_COMMENTS_NAMESPACE, 'person').find((element) => (
        decodeSpreadsheetText(getOoxmlAttribute(element, undefined, 'userId') ?? '') === edit.author.userId
        && decodeSpreadsheetText(getOoxmlAttribute(element, undefined, 'providerId') ?? '') === edit.author.providerId
    ));
    if (!person) {
        const personId = guidFor(`person\0${edit.author.providerId}\0${edit.author.userId}\0${edit.author.displayName}`);
        person = ooxmlElement(ooxmlName(personRoot.name.prefix, 'person', XLSX_THREADED_COMMENTS_NAMESPACE), [
            attribute('id', personId), attribute('displayName', encodeSpreadsheetText(edit.author.displayName)), attribute('userId', encodeSpreadsheetText(edit.author.userId)), attribute('providerId', encodeSpreadsheetText(edit.author.providerId)),
        ]);
        insertBeforeExtensions(personRoot, person);
        writeXlsxPartTree(entries, personPart, personDocument);
    }
    const personId = getOoxmlAttribute(person, undefined, 'id');
    const commentsPart = ensureThreadedCommentsPart(entries, context);
    const commentDocument = readXlsxPartTree(entries, commentsPart);
    const commentRoot = commentDocument.children.find((node) => node.kind === 'element');
    const commentId = newXlsxObjectIdentity(entries);
    if (!commentRoot) throw new Error('Missing XLSX threaded comment commentRoot');
    const prefix = commentRoot.name.prefix;
    const comment = ooxmlElement(ooxmlName(prefix, 'threadedComment', XLSX_THREADED_COMMENTS_NAMESPACE), [
        attribute('ref', reference), attribute('dT', new Date(xmlInstant(edit.createdAt)).toISOString()), attribute('personId', personId), attribute('id', commentId),
        ...(parent ? [attribute('parentId', parent.id)] : []), ...(edit.done === true ? [attribute('done', '1')] : []),
    ], [textElement(prefix, 'text', edit.text)]);
    insertBeforeExtensions(commentRoot, comment);
    writeXlsxPartTree(entries, commentsPart, commentDocument);
    if (!parent) {
        applyXlsxSetCommentEdit(entries, {
            sheetId: edit.sheetId, cell: reference, author: 'tc=' + commentId,
            text: { kind: 'plain', text: (edit.author.displayName + ': ' + edit.text).slice(0, 32767) },
        }, commentId);
    }
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

/** Copies a worksheet thread and its replies with distinct local identities. */
export function applyXlsxCopyThreadEdit(entries: Map<string, Uint8Array>, { source, sourceNote, destinationSheetId, destinationCell }: {
    source:XlsxWorksheetModel['reviewConversations'][number];
    sourceNote?:XlsxWorksheetModel['comments'][number];
    destinationSheetId:string; destinationCell:string;
}) {
    const original = itemAt(source.messages, 0);
    const sourcePart = original.partPath;
    const sourceXml = readXlsxPartTree(entries, sourcePart);
    const sourceRoot = sourceXml.children.find(node => node.kind === 'element');
    if (!sourceRoot) throw new Error('Missing XLSX threaded comment sourceRoot');
    const context = reviewContext(entries, destinationSheetId);
    const destinationPart = ensureThreadedCommentsPart(entries, context);
    const destinationXml = readXlsxPartTree(entries, destinationPart);
    const destinationRoot = destinationXml.children.find(node => node.kind === 'element');
    const reference = formatXlsxCellReference(parseXlsxCellReference(destinationCell));
    const ids = new Map(source.messages.map(message => [message.id.toUpperCase(), newXlsxObjectIdentity(entries)]));
    const attributeName = (name: string) => ooxmlName('', name, '');
    for (const item of childOoxmlElements(sourceRoot, XLSX_THREADED_COMMENTS_NAMESPACE, 'threadedComment')) {
        const id = ids.get(getOoxmlAttribute(item, undefined, 'id')?.toUpperCase() ?? '');
        if (!id) continue;
        const copied = cloneOoxmlNode(item);
        for (const { name,value } of sourceRoot.attributes) {
            if (name.namespaceUri !== OOXML_NAMESPACE.xmlns
                || getOoxmlAttribute(copied,name.namespaceUri,name.localName) !== undefined) continue;
            setOoxmlAttribute(copied,name,value);
        }
        const parent = getOoxmlAttribute(copied, undefined, 'parentId');
        setOoxmlAttribute(copied, attributeName('id'), id);
        setOoxmlAttribute(copied, attributeName('ref'), reference);
        if (parent) setOoxmlAttribute(copied, attributeName('parentId'), ids.get(parent.toUpperCase()));
        const list = childOoxmlElements(copied, XLSX_THREADED_COMMENTS_NAMESPACE, 'mentions')[0];
        if (list) for (const mention of childOoxmlElements(list, XLSX_THREADED_COMMENTS_NAMESPACE, 'mention')) {
            setOoxmlAttribute(mention, attributeName('mentionId'), newXlsxObjectIdentity(entries));
        }
        insertBeforeExtensions(destinationRoot, copied);
    }
    writeXlsxPartTree(entries, destinationPart, destinationXml);
    const placeholder = ids.get(original.id.toUpperCase());
    const preview = sourceNote?.text?.text ?? original.author.displayName + ': ' + original.text;
    applyXlsxSetCommentEdit(entries, { sheetId: destinationSheetId, cell: reference, author: 'tc=' + placeholder,
        text: { kind: 'plain', text: preview.slice(0,32767) } }, placeholder);
    parseXlsxWorksheetModel(entries, destinationSheetId);
}

export function applyXlsxSetThreadedCommentTextEdit(entries: Map<string, Uint8Array>,edit: ThreadEdit & {text:string}) {
    const before=snapshotXlsxPartState(entries);
    const context=reviewContext(entries,edit.sheetId);
    const target=context.model.threadedComments.find(m=>m.id.toUpperCase()===String(edit.commentId).toUpperCase());
    if(!target)throw new Error('The selected comment is no longer available');
    if(typeof edit.text!=='string'||!edit.text.trim()||edit.text.length>32767||/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(edit.text))
        throw new TypeError('Invalid comment text');
    if(target.text===edit.text)return Object.freeze([]);
    const document=readXlsxPartTree(entries,target.partPath);
    const root=document.children.find(node=>node.kind==='element');
    if (!root) throw new Error('Missing XLSX threaded comment root');
    const node=childOoxmlElements(root,XLSX_THREADED_COMMENTS_NAMESPACE,'threadedComment')
        .find(el=>getOoxmlAttribute(el,undefined,'id')===target.id);
        if (!node) throw new Error('Missing XLSX threaded comment node');
    const original=childOoxmlElements(node,XLSX_THREADED_COMMENTS_NAMESPACE,'text')[0];
    if(original)original.children=[{kind:'text',value:encodeSpreadsheetText(edit.text)}];
    else node.children.unshift(textElement(node.name.prefix,'text',edit.text));
    // Offsets in an existing mention list refer to the old message.
    node.children=node.children.filter(n=>n.kind!=='element'||n.name.namespaceUri!==XLSX_THREADED_COMMENTS_NAMESPACE||n.name.localName!=='mentions');
    writeXlsxPartTree(entries,target.partPath,document);
    if(!target.parentId){
        const legacy=context.model.comments.find(c=>xlsxThreadPlaceholderId(c.author.name)===target.id.toUpperCase());
        if(legacy)applyXlsxSetCommentEdit(entries,{sheetId:edit.sheetId,cell:legacy.reference,author:legacy.author.name,
            text:{kind:'plain',text:(target.author.displayName+': '+edit.text).slice(0,32767)}},target.id.toUpperCase());
    }
    parseXlsxWorksheetModel(entries,edit.sheetId);
    return Object.freeze(diffXlsxPartState(before,entries));
}
export function applyXlsxSetThreadedCommentDoneEdit(entries: Map<string, Uint8Array>, edit: ThreadEdit & {done:boolean}) {
    if (typeof edit.done !== 'boolean') throw new TypeError('XLSX threaded comment status must be a boolean');
    const before = snapshotXlsxPartState(entries);
    const context = reviewContext(entries, edit.sheetId);
    const review = { comments: context.model.threadedComments, conversations: context.model.reviewConversations };
    const target = review.comments.find(({ id, parentId }) => !parentId && id.toUpperCase() === String(edit.commentId).toUpperCase());
    if (!target) throw new Error(`XLSX threaded comment was not found: ${edit.commentId}`);
    if (target.done === edit.done) return Object.freeze([]);
    const document = readXlsxPartTree(entries, target.partPath);
    const root = document.children.find(node => node.kind === 'element');
    if (!root) throw new Error('Missing XLSX threaded comment root');
    const node = childOoxmlElements(root, XLSX_THREADED_COMMENTS_NAMESPACE, 'threadedComment')
        .find(element => getOoxmlAttribute(element, undefined, 'id') === target.id);
    if (!node) throw new Error('Missing XLSX threaded comment node');
    setOoxmlAttribute(node, ooxmlName('', 'done', ''), edit.done ? '1' : undefined);
    writeXlsxPartTree(entries, target.partPath, document);
    return Object.freeze(diffXlsxPartState(before, entries));
}

export function applyXlsxDeleteThreadedCommentEdit(entries: Map<string, Uint8Array>, edit: ThreadEdit & {deleteReplies?:boolean}) {
    const before = snapshotXlsxPartState(entries);
    const context = reviewContext(entries, edit.sheetId);
    const review = { comments: context.model.threadedComments, conversations: context.model.reviewConversations };
    const target = review.comments.find(({ id }) => id.toUpperCase() === String(edit.commentId).toUpperCase());
    if (!target) throw new Error(`XLSX threaded comment was not found: ${edit.commentId}`);
    const children = Map.groupBy(review.comments.filter(comment => comment.parentId), comment => comment.parentId?.toUpperCase());
    const removeIds = new Set([target.id.toUpperCase()]);
    for (const id of removeIds) {
        for (const child of children.get(id) ?? []) removeIds.add(child.id.toUpperCase());
    }
    if (removeIds.size > 1 && edit.deleteReplies !== true) throw new Error('XLSX threaded comment has replies; deleteReplies=true is required');
    const document = readXlsxPartTree(entries, target.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root) throw new Error('Missing XLSX threaded comment root');
    root.children = root.children.filter((node) => !(node.kind === 'element' && node.name.namespaceUri === XLSX_THREADED_COMMENTS_NAMESPACE
        && node.name.localName === 'threadedComment' && removeIds.has((getOoxmlAttribute(node, undefined, 'id') ?? '').toUpperCase())));
    if (childOoxmlElements(root, XLSX_THREADED_COMMENTS_NAMESPACE, 'threadedComment').length > 0)
        writeXlsxPartTree(entries, target.partPath, document);
    else {
        entries.delete(target.partPath);
        updateOoxmlRelationships(entries, context.sheet.partPath, { removeIds: [target.relationshipId] }, xlsxPartDrafts(entries));
        updateOoxmlContentTypes(entries, { overrides: { [target.partPath]: null }, cleanupOrphans: true }, xlsxPartDrafts(entries));
    }
    if (!target.parentId) {
        const existing = context.model.comments.find(comment => xlsxThreadPlaceholderId(comment.author.name) === target.id.toUpperCase());
        if (existing) {
            applyXlsxDeleteCommentEdit(entries, { sheetId: edit.sheetId, cell: existing.reference }, target.id.toUpperCase());
        }
    }
    compactPersons(entries, context);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}

function insertBeforeExtensions(root: OoxmlXmlElement | undefined, node: OoxmlXmlElement) {
    if (!root) throw new Error('Missing XLSX threaded comment root');
    const extension = root.children.findIndex(child => child.kind === 'element' && child.name.localName === 'extLst');
    root.children.splice(extension < 0 ? root.children.length : extension, 0, node);
}
function ensurePersonsPart(entries: Map<string, Uint8Array>, context: ReturnType<typeof reviewContext>) {
    const relationship = relationshipsFor(entries, context.inspection.parts.workbook).find(({ type }) => type === XLSX_PERSON_RELATIONSHIP);
    if (relationship) return relationship.resolvedTarget;
    const partPath = uniquePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.workbook), 'persons'), 'person', '.xml');
    writeXlsxTemplatePart(entries, partPath, rootXml('personList'));
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: XLSX_PERSON_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    updateOoxmlRelationships(entries, context.inspection.parts.workbook, { upsert: [{ id: allocateRelationshipId(relationshipsFor(entries, context.inspection.parts.workbook), 'rIdPersons'),
        type: XLSX_PERSON_RELATIONSHIP, target: relative(context.inspection.parts.workbook, partPath), targetMode: 'Internal' }] }, xlsxPartDrafts(entries));
    return partPath;
}
function ensureThreadedCommentsPart(entries: Map<string, Uint8Array>, context: ReturnType<typeof reviewContext>) {
    const relationship = relationshipsFor(entries, context.sheet.partPath).find(({ type }) => type === XLSX_THREADED_COMMENT_RELATIONSHIP);
    if (relationship) return relationship.resolvedTarget;
    const partPath = uniquePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.workbook), 'threadedComments'), 'threadedComment', '.xml');
    writeXlsxTemplatePart(entries, partPath, rootXml('ThreadedComments'));
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: XLSX_THREADED_COMMENTS_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    updateOoxmlRelationships(entries, context.sheet.partPath, { upsert: [{ id: allocateRelationshipId(relationshipsFor(entries, context.sheet.partPath), 'rIdThreadedComment'),
        type: XLSX_THREADED_COMMENT_RELATIONSHIP, target: relative(context.sheet.partPath, partPath), targetMode: 'Internal' }] }, xlsxPartDrafts(entries));
    return partPath;
}
function compactPersons(entries: Map<string, Uint8Array>, context: ReturnType<typeof reviewContext>) {
    const relationship = relationshipsFor(entries, context.inspection.parts.workbook).find(({ type }) => type === XLSX_PERSON_RELATIONSHIP);
    if (!relationship) return;
    const used = new Set<string>();
    for (const set of readXlsxPackageGraph(entries).relationshipSets) {
        for (const link of set.relationships.filter(({ type }) => type === XLSX_THREADED_COMMENT_RELATIONSHIP)) {
            const document = readXlsxPartTree(entries, link.resolvedTarget);
            const root = document.children.find((node) => node.kind === 'element');
            if (!root) throw new Error('Missing XLSX threaded comment root');
            for (const comment of childOoxmlElements(root, XLSX_THREADED_COMMENTS_NAMESPACE, 'threadedComment')) {
                used.add((getOoxmlAttribute(comment, undefined, 'personId') ?? '').toUpperCase());
                const mentions = childOoxmlElements(comment, XLSX_THREADED_COMMENTS_NAMESPACE, 'mentions')[0];
                if (!mentions) continue;
                for (const mention of childOoxmlElements(mentions, XLSX_THREADED_COMMENTS_NAMESPACE, 'mention')) {
                    used.add((getOoxmlAttribute(mention, undefined, 'mentionpersonId') ?? '').toUpperCase());
                }
            }
        }
    }
    if (used.size === 0) {
        entries.delete(relationship.resolvedTarget);
        updateOoxmlRelationships(entries, context.inspection.parts.workbook, { removeIds: [relationship.id] }, xlsxPartDrafts(entries));
        updateOoxmlContentTypes(entries, { overrides: { [relationship.resolvedTarget]: null }, cleanupOrphans: true }, xlsxPartDrafts(entries));
        return;
    }
    const document = readXlsxPartTree(entries, relationship.resolvedTarget);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root) throw new Error('Missing XLSX threaded comment root');
    root.children = root.children.filter((node) => node.kind !== 'element' || node.name.localName !== 'person'
        || used.has((getOoxmlAttribute(node, undefined, 'id') ?? '').toUpperCase()));
    writeXlsxPartTree(entries, relationship.resolvedTarget, document);
}
function reviewContext(entries: OoxmlArchiveEntries, sheetId: string) { const inspection = inspectXlsxPackage(entries); const workbook = parseXlsxWorkbookModel(entries); const sheet = workbook.sheets.find(({ id }: { id: string }) => id === sheetId); if (!sheet || sheet.kind !== 'worksheet') throw new Error(`XLSX editable worksheet was not found: ${sheetId}`); return { inspection, workbook, sheet, model: parseXlsxWorksheetModel(entries, sheetId) }; }
function validateEdit(edit: AddThread): void { formatXlsxCellReference(parseXlsxCellReference(edit.cell)); for (const [name, value, max] of [['displayName', edit.author?.displayName, 255], ['userId', edit.author?.userId, 1024], ['providerId', edit.author?.providerId, 255], ['text', edit.text, 32767]] as const) { if (typeof value !== 'string' || !value || value.length > max || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(value)) throw new TypeError(`XLSX threaded comment ${name} is invalid`); } if (!xmlDateTime(edit.createdAt)) throw new TypeError('XLSX threaded comment createdAt is invalid'); if (edit.parentId && !/^\{[0-9A-F-]{36}\}$/iu.test(edit.parentId)) throw new TypeError('XLSX threaded comment parentId is invalid'); }
function guidFor(value: string) { const hex = sha256Hex(value).slice(0, 32).toUpperCase(); return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-A${hex.slice(17, 20)}-${hex.slice(20)}}`; }
function rootXml(name: string) { return `<${name} xmlns="${XLSX_THREADED_COMMENTS_NAMESPACE}"/>`; }
function attribute(name: string, value: string | undefined) { return { name: ooxmlName('', name, ''), value: String(value) }; }
function textElement(prefix: string, name: string, value: string): OoxmlXmlElement { return ooxmlElement(ooxmlName(prefix, name, XLSX_THREADED_COMMENTS_NAMESPACE), [], [{ kind: 'text', value:encodeSpreadsheetText(value) }]); }
function relationshipsFor(entries: OoxmlArchiveEntries, sourcePart: string) { return readXlsxPackageGraph(entries).relationshipSets.find((set) => set.sourcePart === sourcePart)?.relationships ?? []; }
function allocateRelationshipId(relationships: readonly {id:string}[], prefix: string): string { const used = new Set(relationships.map(({ id }) => id)); let i = 1; while (used.has(`${prefix}${i}`)) i += 1; return `${prefix}${i}`; }
function uniquePart(entries: OoxmlArchiveEntries, directory: string, prefix: string, extension: string) { let i = 1; while (entries.has(path.posix.join(directory, `${prefix}${i}${extension}`))) i += 1; return path.posix.join(directory, `${prefix}${i}${extension}`); }
function relative(source: string, target: string) { return path.posix.relative(path.posix.dirname(source), target); }
