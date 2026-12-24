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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  CommentEditContext, XlsxCommentAnchorEdit, XlsxCommentAnchorPointEdit, XlsxCommentAnchorPointModel,
  XlsxDeleteCommentEdit, XlsxSetCommentEdit, XlsxWorksheetCommentModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { EXCEL_VML_NAMESPACE, OFFICE_VML_NAMESPACE, VML_NAMESPACE, findXlsxVmlNoteClients, validXlsxVmlAnchorSpan, xlsxThreadPlaceholderId } from './comments.js';
import { legacyIds } from './legacyDrawingIds.js';
import { selectedXlsxVmlShapes } from './legacyDrawingValidation.js';
import { inspectXlsxPackage } from './package.js';
import { createXlsxRichStringElement, validateXlsxRichStringEdit } from './richText.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { newXlsxObjectIdentity } from './objectIdentity.js';
const COMMENTS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const VML_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
type CommentLayoutEdit = Omit<XlsxSetCommentEdit,'text'|'author'>;
export function applyXlsxSetCommentLayoutEdit(entries: Map<string, Uint8Array>, edit: CommentLayoutEdit) {
    if (edit.reset===true) {
        const {from,to}=defaultAnchor(edit.cell);
        edit={...edit,anchor:{from,to}};
    }
    return editComment(entries, edit, undefined, true);
}
export function applyXlsxSetCommentEdit(entries: Map<string, Uint8Array>, edit: XlsxSetCommentEdit, threadId?: string): readonly string[] {
    return editComment(entries, edit, threadId, false);
}
function editComment(entries: Map<string, Uint8Array>, ...[edit, threadId, layoutOnly]:
    [XlsxSetCommentEdit, string | undefined, false] | [CommentLayoutEdit, undefined, true]): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveCommentContext(entries, edit.sheetId);
    const cell = formatXlsxCellReference(parseXlsxCellReference(edit.cell));
    const existing = context.model.comments.find(({ reference }) => reference === cell);
    assertNoteIdentity(edit.noteId, existing);
    const placeholder = existing && xlsxThreadPlaceholderId(existing.author.name);
    // A thread can own a VML box. Only its presentation is editable through
    // note layout commands. Orphaned compatibility text remains read-only.
    if (existing && placeholder !== threadId && !(layoutOnly && placeholder &&
        context.model.reviewConversations.some(thread => thread.reference === cell &&
            thread.messages[0]?.id.toUpperCase() === placeholder))) {
        throw new Error('This cell already contains a different type of worksheet annotation');
    }
    if (layoutOnly) {
        if (!existing) throw new Error('找不到要调整的工作表备注。');
        if (!edit.anchor && edit.visible === undefined) return Object.freeze([]);
    } else {
        if (xlsxThreadPlaceholderId(edit.author) !== threadId) throw new Error('Invalid worksheet note author');
        validateAuthor(edit.author);
        validateXlsxRichStringEdit(edit.text);
    }
    if (edit.visible !== undefined && typeof edit.visible !== 'boolean') {
        throw new TypeError('XLSX comment visible must be a boolean');
    }
    if (edit.anchor)
        validateAnchor(edit.anchor);
    const relationships = worksheetRelationships(entries, context.sheet.partPath);
    const commentsRelationshipType = `${context.inspection.profile.documentRelationships}/comments`;
    const vmlRelationshipType = `${context.inspection.profile.documentRelationships}/vmlDrawing`;
    const commentsRelationship = relationships.find(({ type }) => type === commentsRelationshipType);
    const legacyDrawing = context.model.legacyDrawingPartPath;
    const commentsPart = commentsRelationship?.resolvedTarget
        ?? allocatePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.workbook), 'comments'), 'comment', '.xml');
    // A text-only edit must not synthesize a legacyDrawing for a modern or
    // unboxed note. Strict packages cannot contain newly generated VML.
    const strict = context.inspection.profile.conformance === 'strict';
    const textOnly = !layoutOnly && !edit.anchor && edit.visible === undefined;
    if (strict && !textOnly) throw new Error('XLSX Strict comments do not support VML layout edits');
    if (!layoutOnly && (strict || (existing && textOnly))) {
        writeNoteText(entries, commentsPart, context.inspection.profile.spreadsheetml, cell, edit, threadId);
        if (!commentsRelationship) {
            updateOoxmlContentTypes(entries, { overrides: { [commentsPart]: COMMENTS_CONTENT_TYPE } }, xlsxPartDrafts(entries));
            updateOoxmlRelationships(entries, context.sheet.partPath, { upsert: [{
                id: allocateRelationshipId(relationships.map(({ id }) => id), 'rIdComments'),
                type: commentsRelationshipType, target: relativeTarget(context.sheet.partPath, commentsPart), targetMode:'Internal',
            }] }, xlsxPartDrafts(entries));
        }
        parseXlsxWorksheetModel(entries, edit.sheetId);
        return Object.freeze(diffXlsxPartState(before, entries));
    }
    const vmlPart = legacyDrawing
        ?? allocatePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.workbook), 'drawings'), 'vmlDrawing', '.vml');
    if (!layoutOnly) writeNoteText(entries, commentsPart, context.inspection.profile.spreadsheetml, cell, edit, threadId);
    const presentation = existing?.presentation;
    const anchor = layoutOnly && edit.anchor && presentation?.kind === 'vml-note'
        ? { ...edit.anchor, moveWithCells: edit.anchor.moveWithCells ?? presentation.moveWithCells,
            sizeWithCells: edit.anchor.sizeWithCells ?? presentation.sizeWithCells } : edit.anchor;
    const vmlDocument = entries.has(vmlPart)
        ? readXlsxPartTree(entries, vmlPart)
        : createVmlDocument(vmlPart);
    const vmlRoot = requiredVmlRoot(vmlDocument, vmlPart);
    let allocate: ReturnType<typeof legacyIds> | undefined;
    const nextId=()=> (allocate ??= legacyIds(entries,context.sheet.partPath,vmlPart,vmlRoot))();
    if (!legacyDrawing) {
        for (const existing of context.model.comments) {
            if (findVmlNoteShape(vmlRoot, existing.reference))
                continue;
            vmlRoot.children.push(createVmlNoteShape(vmlRoot, nextId(), existing.reference, defaultAnchor(existing.reference), existing.presentation.kind === 'vml-note' && existing.presentation.visible, existing.presentation.kind === 'vml-note' && existing.presentation.moveWithCells, existing.presentation.kind === 'vml-note' && existing.presentation.sizeWithCells));
        }
    }
    let shape = findVmlNoteShape(vmlRoot, cell);
    if (!shape) {
        shape = createVmlNoteShape(vmlRoot, nextId(), cell, anchor ?? defaultAnchor(cell), edit.visible ?? false, anchor?.moveWithCells ?? false, anchor?.sizeWithCells ?? false);
        vmlRoot.children.push(shape);
    }
    else {
        updateVmlNoteShape(shape, cell, anchor, edit.visible);
    }
    writeXlsxPartTree(entries, vmlPart, vmlDocument);
    updateOoxmlContentTypes(entries, {
        defaults: { vml: VML_CONTENT_TYPE },
        overrides: { [commentsPart]: COMMENTS_CONTENT_TYPE },
    }, xlsxPartDrafts(entries));
    const commentRelationshipId = commentsRelationship?.id ?? allocateRelationshipId(relationships.map(({ id }) => id), 'rIdComments');
    const worksheetDocument = readXlsxPartTree(entries, context.sheet.partPath);
    const worksheetRoot = requiredRoot(worksheetDocument, context.inspection.profile.spreadsheetml, 'worksheet', context.sheet.partPath);
    let legacyElement = firstOoxmlElement(worksheetRoot, context.inspection.profile.spreadsheetml, 'legacyDrawing');
    const legacyRelationshipId = legacyElement
        ? getOoxmlAttribute(legacyElement, context.inspection.profile.relationshipAttributes, 'id')
        : undefined;
    const vmlRelationshipId = legacyRelationshipId
        ?? allocateRelationshipId([...relationships.map(({ id }) => id), commentRelationshipId], 'rIdVmlComments');
    if (!legacyElement) {
        legacyElement = ensureWorksheetChild(worksheetRoot, context.inspection.profile.spreadsheetml, 'legacyDrawing');
    }
    const relationshipPrefix = ensureNamespace(worksheetRoot, 'r', context.inspection.profile.relationshipAttributes);
    setOoxmlAttribute(legacyElement, ooxmlName(relationshipPrefix, 'id', context.inspection.profile.relationshipAttributes), vmlRelationshipId);
    writeXlsxPartTree(entries, context.sheet.partPath, worksheetDocument);
    updateOoxmlRelationships(entries, context.sheet.partPath, {
        upsert: [
            {
                id: commentRelationshipId,
                type: commentsRelationshipType,
                target: relativeTarget(context.sheet.partPath, commentsPart),
                targetMode: 'Internal',
            },
            {
                id: vmlRelationshipId,
                type: vmlRelationshipType,
                target: relativeTarget(context.sheet.partPath, vmlPart),
                targetMode: 'Internal',
            },
        ],
    }, xlsxPartDrafts(entries));
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function writeNoteText(entries: Map<string, Uint8Array>, part: string, namespace: string, cell: string, edit: XlsxSetCommentEdit, threadId: string | undefined) {
    const document = entries.has(part) ? readXlsxPartTree(entries, part)
        : parseOoxmlXml(`<comments xmlns="${namespace}"><authors/><commentList/></comments>`, part);
    const root = requiredRoot(document, namespace, 'comments', part);
    const authors = firstOoxmlElement(root, namespace, 'authors');
    const list = firstOoxmlElement(root, namespace, 'commentList');
    if (!authors || !list) throw new Error('Missing XLSX comment list or authors');
    const authorElements = childOoxmlElements(authors, namespace, 'author');
    let authorId = authorElements.findIndex(author=>elementText(author)===edit.author);
    if (authorId < 0) {
        authorId = authorElements.length;
        authors.children.push(textElement(authors.name.prefix, 'author', namespace, edit.author));
    }
    let comment = childOoxmlElements(list, namespace, 'comment').find(item=>getOoxmlAttribute(item, undefined, 'ref')===cell);
    if (!comment) {
        comment = ooxmlElement(ooxmlName(list.name.prefix, 'comment', namespace));
        setOoxmlAttribute(comment, ooxmlName('', 'guid', ''), threadId ?? newXlsxObjectIdentity(entries));
        list.children.push(comment);
    }
    setOoxmlAttribute(comment, ooxmlName('', 'ref', ''), cell);
    setOoxmlAttribute(comment, ooxmlName('', 'authorId', ''), String(authorId));
    if (threadId) setOoxmlAttribute(comment, ooxmlName('', 'guid', ''), threadId);
    const oldText = childOoxmlElements(comment, namespace, 'text')[0];
    const text = createXlsxRichStringElement(comment.name.prefix, namespace, 'text', edit.text);
    if (oldText) comment.children.splice(comment.children.indexOf(oldText), 1, text);
    else comment.children.unshift(text);
    sortComments(list, namespace);
    compactCommentAuthors(authors, list, namespace);
    writeXlsxPartTree(entries, part, document);
}
export function applyXlsxDeleteCommentEdit(entries: Map<string, Uint8Array>, edit: XlsxDeleteCommentEdit, threadId?: string): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveCommentContext(entries, edit.sheetId);
    const cell = formatXlsxCellReference(parseXlsxCellReference(edit.cell));
    const existing = context.model.comments.find(({ reference }) => reference === cell);
    assertNoteIdentity(edit.noteId, existing);
    if (!existing || !context.model.commentsPartPath)
        return Object.freeze([]);
    if (xlsxThreadPlaceholderId(existing.author.name) !== threadId) {
        throw new Error('Use the threaded comment action to remove a comment thread');
    }
    const commentsPart = context.model.commentsPartPath;
    const document = readXlsxPartTree(entries, commentsPart);
    const root = requiredRoot(document, context.inspection.profile.spreadsheetml, 'comments', commentsPart);
    const authors = firstOoxmlElement(root, context.inspection.profile.spreadsheetml, 'authors');
    const commentList = firstOoxmlElement(root, context.inspection.profile.spreadsheetml, 'commentList');
    if (!authors || !commentList) throw new Error('Missing XLSX comment list or authors');
    const comment = childOoxmlElements(commentList, context.inspection.profile.spreadsheetml, 'comment')
        .find((candidate) => getOoxmlAttribute(candidate, undefined, 'ref') === cell);
        if (!comment) throw new Error('Missing XLSX comment');
    commentList.children.splice(commentList.children.indexOf(comment), 1);
    compactCommentAuthors(authors, commentList, context.inspection.profile.spreadsheetml);
    const remainingComments = childOoxmlElements(commentList, context.inspection.profile.spreadsheetml, 'comment');
    const relationships = worksheetRelationships(entries, context.sheet.partPath);
    const commentsRelationshipType = `${context.inspection.profile.documentRelationships}/comments`;
    const vmlRelationshipType = `${context.inspection.profile.documentRelationships}/vmlDrawing`;
    const commentsRelationship = relationships.find(({ type }) => type === commentsRelationshipType);
    const vmlRelationship = relationships.find(({ type, resolvedTarget }) => type === vmlRelationshipType && resolvedTarget === context.model.legacyDrawingPartPath);
    if (remainingComments.length > 0)
        writeXlsxPartTree(entries, commentsPart, document);
    else {
        entries.delete(commentsPart);
        updateOoxmlContentTypes(entries, { overrides: { [commentsPart]: null } }, xlsxPartDrafts(entries));
        if (commentsRelationship) {
            updateOoxmlRelationships(entries, context.sheet.partPath, { removeIds: [commentsRelationship.id] }, xlsxPartDrafts(entries));
        }
    }
    if (context.model.legacyDrawingPartPath) {
        const vmlPart = context.model.legacyDrawingPartPath;
        const vmlDocument = readXlsxPartTree(entries, vmlPart);
        const vmlRoot = requiredVmlRoot(vmlDocument, vmlPart);
        const shape = findVmlNoteShape(vmlRoot, cell);
        if (shape)
            removeDescendant(vmlRoot, shape);
        // Rectangles, groups, controls, extension branches and image links may
        // share a legacy part. Remove only an empty note drawing we own.
        const otherObjects = childOoxmlElements(vmlRoot).some(({name}) =>
            !(name.namespaceUri === OFFICE_VML_NAMESPACE && name.localName === 'shapelayout')
            && !(name.namespaceUri === VML_NAMESPACE && name.localName === 'shapetype'));
        const graph = readXlsxPackageGraph(entries);
        const shared = graph.relationshipSets.some(set => set.sourcePart === vmlPart ||
            set.relationships.some(link => link.resolvedTarget === vmlPart &&
                (set.sourcePart !== context.sheet.partPath || link.id !== vmlRelationship?.id)));
        if (otherObjects || shared)
            writeXlsxPartTree(entries, vmlPart, vmlDocument);
        else {
            entries.delete(vmlPart);
            if (graph.contentTypes.overrides['/' + vmlPart])
                updateOoxmlContentTypes(entries, { overrides: { [vmlPart]: null } }, xlsxPartDrafts(entries));
            if (vmlRelationship)
                updateOoxmlRelationships(entries, context.sheet.partPath, { removeIds: [vmlRelationship.id] }, xlsxPartDrafts(entries));
            removeLegacyDrawingReference(entries, context, vmlRelationship?.id);
            if (![...entries.keys()].some((partPath) => partPath.toLowerCase().endsWith('.vml'))) {
                updateOoxmlContentTypes(entries, { defaults: { vml: null } }, xlsxPartDrafts(entries));
            }
        }
    }
    removeEmptyRelationshipPart(entries, context.sheet.partPath);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function assertNoteIdentity(noteId: string | undefined, existing: XlsxWorksheetCommentModel | undefined) {
    if (noteId !== undefined && existing?.id !== noteId) {
        throw new Error(`XLSX legacy note was not found: ${noteId}`);
    }
}
function resolveCommentContext(entries: Map<string, Uint8Array>, sheetId: string): CommentEditContext {
    if (!sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose comments: ${sheet.name}`);
    return { inspection, sheet, model: parseXlsxWorksheetModel(entries, sheetId) };
}
function worksheetRelationships(entries: Map<string, Uint8Array>, worksheetPart: string) {
    return readXlsxPackageGraph(entries).relationshipSets.find(({ sourcePart }) => sourcePart === worksheetPart)?.relationships ?? [];
}
function compactCommentAuthors(authors: OoxmlXmlElement, commentList: OoxmlXmlElement, namespaceUri: string): void {
    const authorElements = childOoxmlElements(authors, namespaceUri, 'author');
    const used = new Set(childOoxmlElements(commentList, namespaceUri, 'comment')
        .map((comment) => Number(getOoxmlAttribute(comment, undefined, 'authorId'))));
    const mapping = new Map<number, number>();
    let next = 0;
    for (const [index, author] of authorElements.entries()) {
        if (!used.has(index))
            authors.children.splice(authors.children.indexOf(author), 1);
        else
            mapping.set(index, next++);
    }
    for (const comment of childOoxmlElements(commentList, namespaceUri, 'comment')) {
        const old = Number(getOoxmlAttribute(comment, undefined, 'authorId'));
        const replacement = mapping.get(old);
        if (replacement === undefined)
            throw new Error(`XLSX live comment author was removed: ${old}`);
        setOoxmlAttribute(comment, ooxmlName('', 'authorId', ''), String(replacement));
    }
}
function createVmlDocument(partPath: string): OoxmlXmlDocument {
    return parseOoxmlXml(`<xml xmlns:v="${VML_NAMESPACE}" xmlns:o="${OFFICE_VML_NAMESPACE}" xmlns:x="${EXCEL_VML_NAMESPACE}">
    <v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>
  </xml>`, partPath);
}
function createVmlNoteShape(root: OoxmlXmlElement, id: number, cell: string, anchor: XlsxCommentAnchorEdit, visible: boolean, moveWithCells: boolean, sizeWithCells: boolean): OoxmlXmlElement {
    const shapeId = '_x0000_s'+id;
    const vmlPrefix = ensureNamespace(root, 'v', VML_NAMESPACE);
    const officePrefix = ensureNamespace(root, 'o', OFFICE_VML_NAMESPACE);
    const excelPrefix = ensureNamespace(root, 'x', EXCEL_VML_NAMESPACE);
    if (!findOoxmlElements(root, VML_NAMESPACE, 'shapetype').some(type => getOoxmlAttribute(type, '', 'id') === '_x0000_t202')) {
        const template = createVmlDocument('comment-template.vml');
        const type = itemAt(findOoxmlElements(template, VML_NAMESPACE, 'shapetype'), 0);
        // Bind locally so a file using v/o for unrelated namespaces remains valid.
        setOoxmlAttribute(type, ooxmlName('xmlns', 'v', OOXML_NAMESPACE.xmlns), VML_NAMESPACE);
        setOoxmlAttribute(type, ooxmlName('xmlns', 'o', OOXML_NAMESPACE.xmlns), OFFICE_VML_NAMESPACE);
        root.children.push(type);
    }
    const shape = ooxmlElement(ooxmlName(vmlPrefix, 'shape', VML_NAMESPACE), [
        { name: ooxmlName('', 'id', ''), value: shapeId },
        { name: ooxmlName('', 'type', ''), value: '#_x0000_t202' },
        { name: ooxmlName('', 'style', ''), value: `position:absolute;margin-left:1pt;margin-top:1pt;width:108pt;height:59.25pt;z-index:1;visibility:${visible ? 'visible' : 'hidden'}` },
        { name: ooxmlName('', 'fillcolor', ''), value: '#ffffe1' },
        { name: ooxmlName(officePrefix, 'insetmode', OFFICE_VML_NAMESPACE), value: 'auto' },
    ]);
    shape.children.push(ooxmlElement(ooxmlName(vmlPrefix, 'textbox', VML_NAMESPACE), [
        { name: ooxmlName('', 'style', ''), value: 'mso-direction-alt:auto' },
    ], [ooxmlElement(ooxmlName('', 'div', ''), [{ name: ooxmlName('', 'style', ''), value: 'text-align:left' }])]));
    shape.children.push(createClientData(excelPrefix, cell, anchor, moveWithCells, sizeWithCells, visible));
    return shape;
}
function createClientData(prefix: string, cell: string, anchor: XlsxCommentAnchorEdit, moveWithCells: boolean, sizeWithCells: boolean, visible: boolean): OoxmlXmlElement {
    const reference = parseXlsxCellReference(cell);
    return ooxmlElement(ooxmlName(prefix, 'ClientData', EXCEL_VML_NAMESPACE), [
        { name: ooxmlName('', 'ObjectType', ''), value: 'Note' },
    ], [
        ...(moveWithCells ? [ooxmlElement(ooxmlName(prefix, 'MoveWithCells', EXCEL_VML_NAMESPACE))] : []),
        ...(sizeWithCells ? [ooxmlElement(ooxmlName(prefix, 'SizeWithCells', EXCEL_VML_NAMESPACE))] : []),
        textElement(prefix, 'Anchor', EXCEL_VML_NAMESPACE, serializeAnchor(anchor)),
        textElement(prefix, 'AutoFill', EXCEL_VML_NAMESPACE, 'False'),
        textElement(prefix, 'Row', EXCEL_VML_NAMESPACE, String(reference.row - 1)),
        textElement(prefix, 'Column', EXCEL_VML_NAMESPACE, String(reference.column - 1)),
        ...(visible ? [ooxmlElement(ooxmlName(prefix, 'Visible', EXCEL_VML_NAMESPACE))] : []),
    ]);
}
function updateVmlNoteShape(shape: OoxmlXmlElement, cell: string, anchor: XlsxCommentAnchorEdit | undefined, visible: boolean | undefined): void {
    if (visible !== undefined) {
        const style = getOoxmlAttribute(shape, undefined, 'style') ?? '';
        const next = /(?:^|;)\s*visibility\s*:/iu.test(style)
            ? style.replace(/((?:^|;)\s*visibility\s*:)\s*[^;]*/iu, `$1${visible ? 'visible' : 'hidden'}`)
            : `${style}${style && !style.endsWith(';') ? ';' : ''}visibility:${visible ? 'visible' : 'hidden'}`;
        setOoxmlAttribute(shape, ooxmlName('', 'style', ''), next);
    }
    const client = noteClientData(shape);
    if (!client) throw new Error('Missing XLSX note client data');
    const reference = parseXlsxCellReference(cell);
    if (visible !== undefined) setPresenceChild(client, 'Visible', visible);
    setChildText(client, 'Row', String(reference.row - 1));
    setChildText(client, 'Column', String(reference.column - 1));
    if (!anchor)
        return;
    setChildText(client, 'Anchor', serializeAnchor(anchor));
    setPresenceChild(client, 'MoveWithCells', anchor.moveWithCells ?? false);
    setPresenceChild(client, 'SizeWithCells', anchor.sizeWithCells ?? false);
}
function defaultAnchor(cell: string): XlsxCommentAnchorEdit {
    const reference = parseXlsxCellReference(cell);
    const fromColumn = Math.min(reference.column, 16_381);
    const fromRow = Math.min(1_048_571, Math.max(0, reference.row - 1));
    return Object.freeze({
        from: Object.freeze({ column: fromColumn, columnOffset: 15, row: fromRow, rowOffset: 2 }),
        to: Object.freeze({ column: Math.min(fromColumn + 3, 16_383), columnOffset: 31,
            row: Math.min(fromRow + 4, 1_048_575), rowOffset: 1 }),
        moveWithCells: false,
        sizeWithCells: false,
    });
}
function validateAnchor(anchor: XlsxCommentAnchorEdit): void {
    const from = validateAnchorPoint(anchor.from, 'from');
    const to = validateAnchorPoint(anchor.to, 'to');
    if (!validXlsxVmlAnchorSpan(from, to)) {
        throw new TypeError('XLSX comment anchor end must follow its start');
    }
    for (const [name, value] of [['moveWithCells', anchor.moveWithCells], ['sizeWithCells', anchor.sizeWithCells]]) {
        if (value !== undefined && typeof value !== 'boolean')
            throw new TypeError(`XLSX comment anchor ${name} must be boolean`);
    }
}
function validateAnchorPoint(point: XlsxCommentAnchorPointEdit, label: string): XlsxCommentAnchorPointModel {
    if (!point || typeof point !== 'object')
        throw new TypeError(`XLSX comment anchor ${label} is required`);
    for (const [name, value, maximum] of [
        ['column', point.column, 16_383], ['columnOffset', point.columnOffset, Number.MAX_SAFE_INTEGER],
        ['row', point.row, 1_048_575], ['rowOffset', point.rowOffset, Number.MAX_SAFE_INTEGER],
    ] as const) {
        if (!Number.isSafeInteger(value) || value < 0 || value > maximum) {
            throw new TypeError(`XLSX comment anchor ${label}.${name} is out of range`);
        }
    }
    return point;
}
function serializeAnchor(anchor: XlsxCommentAnchorEdit): string {
    return [
        anchor.from.column, anchor.from.columnOffset, anchor.from.row, anchor.from.rowOffset,
        anchor.to.column, anchor.to.columnOffset, anchor.to.row, anchor.to.rowOffset,
    ].join(', ');
}
function findVmlNoteShape(root: OoxmlXmlElement, cell: string): OoxmlXmlElement | undefined {
    const reference = parseXlsxCellReference(cell);
    return allVmlNoteShapes(root).find((shape) => {
        const client = noteClientData(shape);
        if (!client) return false;
        return Number(childText(client, 'Row')) === reference.row - 1
            && Number(childText(client, 'Column')) === reference.column - 1;
    });
}
function allVmlNoteShapes(root: OoxmlXmlElement): OoxmlXmlElement[] {
    return selectedXlsxVmlShapes(root).filter((shape) => Boolean(noteClientData(shape)));
}
function noteClientData(shape: OoxmlXmlElement): OoxmlXmlElement | undefined {
    return findXlsxVmlNoteClients(shape)[0];
}
function childText(parent: OoxmlXmlElement, localName: string): string | undefined {
    const child = childOoxmlElements(parent, parent.name.namespaceUri, localName)[0];
    return child ? elementText(child).trim() : undefined;
}
function setChildText(parent: OoxmlXmlElement, localName: string, value: string): void {
    const { prefix, namespaceUri } = parent.name;
    let child = childOoxmlElements(parent, namespaceUri, localName)[0];
    if (!child) {
        child = textElement(prefix, localName, namespaceUri, value);
        parent.children.push(child);
    }
    else
        child.children = [textNode(value)];
}
function setPresenceChild(parent: OoxmlXmlElement, localName: string, present: boolean): void {
    const { prefix, namespaceUri } = parent.name;
    const existing = childOoxmlElements(parent, namespaceUri, localName)[0];
    if (present && existing) existing.children = [];
    else if (present) {
        const anchor = childOoxmlElements(parent, namespaceUri, 'Anchor')[0];
        const index = anchor ? parent.children.indexOf(anchor) : 0;
        parent.children.splice(index, 0, ooxmlElement(ooxmlName(prefix, localName, namespaceUri)));
    }
    else if (!present && existing)
        parent.children.splice(parent.children.indexOf(existing), 1);
}
function removeLegacyDrawingReference(entries: Map<string, Uint8Array>, context: CommentEditContext, relationshipId: string | undefined): void {
    const document = readXlsxPartTree(entries, context.sheet.partPath);
    const root = requiredRoot(document, context.inspection.profile.spreadsheetml, 'worksheet', context.sheet.partPath);
    const legacy = firstOoxmlElement(root, context.inspection.profile.spreadsheetml, 'legacyDrawing');
    if (!legacy)
        return;
    const id = getOoxmlAttribute(legacy, context.inspection.profile.relationshipAttributes, 'id');
    if (relationshipId === undefined || id === relationshipId)
        root.children.splice(root.children.indexOf(legacy), 1);
    writeXlsxPartTree(entries, context.sheet.partPath, document);
}
function sortComments(commentList: OoxmlXmlElement, namespaceUri: string): void {
    const comments = childOoxmlElements(commentList, namespaceUri, 'comment');
    const sorted = [...comments].sort((left, right) => {
        const a = parseXlsxCellReference(getOoxmlAttribute(left, undefined, 'ref') ?? '');
        const b = parseXlsxCellReference(getOoxmlAttribute(right, undefined, 'ref') ?? '');
        return a.row - b.row || a.column - b.column;
    });
    if (comments.every((comment, index) => comment === sorted[index]))
        return;
    for (const comment of comments)
        commentList.children.splice(commentList.children.indexOf(comment), 1);
    commentList.children.push(...sorted);
}
function validateAuthor(author: string): void {
    if (typeof author !== 'string' || !author.trim() || author.length > 255
        || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(author)) {
        throw new TypeError('XLSX comment author must be 1 to 255 valid XML characters');
    }
}
function allocatePart(entries: Map<string, Uint8Array>, directory: string, stem: string, extension: string): string {
    let index = 1;
    while (entries.has(path.posix.join(directory, `${stem}${index}${extension}`)))
        index += 1;
    return path.posix.join(directory, `${stem}${index}${extension}`);
}
function allocateRelationshipId(existing: readonly string[], stem: string): string {
    const ids = new Set(existing);
    let index = 1;
    while (ids.has(`${stem}${index}`))
        index += 1;
    return `${stem}${index}`;
}
function relativeTarget(sourcePart: string, targetPart: string): string {
    return path.posix.relative(path.posix.dirname(sourcePart), targetPart);
}
function ensureWorksheetChild(root: OoxmlXmlElement, namespaceUri: string, localName: 'legacyDrawing'): OoxmlXmlElement {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing)
        return existing;
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const order = requireWorksheetChildOrder(localName);
    const insertion = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(insertion >= 0 ? insertion : root.children.length, 0, element);
    return element;
}
function ensureNamespace(root: OoxmlXmlElement, preferred: string, namespaceUri: string): string {
    const existing = root.attributes.find(({ name, value }) => name.prefix === 'xmlns' && name.namespaceUri === OOXML_NAMESPACE.xmlns
        && value === namespaceUri);
    if (existing)
        return existing.name.localName;
    let prefix = preferred;
    let suffix = 1;
    while (root.attributes.some(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns
        && name.localName === prefix))
        prefix = `${preferred}${suffix++}`;
    root.attributes.push({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: namespaceUri });
    return prefix;
}
function requiredRoot(document: OoxmlXmlDocument, namespaceUri: string, localName: string, partPath: string): OoxmlXmlElement {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return itemAt(roots, 0);
}
function requiredVmlRoot(document: OoxmlXmlDocument, partPath: string): OoxmlXmlElement {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.localName !== 'xml' || itemAt(roots, 0).name.namespaceUri !== '')
        throw new Error(`XLSX VML drawing root is invalid: ${partPath}`);
    return itemAt(roots, 0);
}
function textElement(prefix: string, localName: string, namespaceUri: string, text: string): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [], [textNode(text)]);
}
function textNode(value: string): OoxmlXmlNode {
    return { kind: 'text', value };
}
function elementText(element: OoxmlXmlElement): string {
    return element.children.map((node) => {
        if (node.kind === 'text' || node.kind === 'cdata')
            return node.value;
        return node.kind === 'element' ? elementText(node) : '';
    }).join('');
}
function removeDescendant(root: OoxmlXmlElement, target: OoxmlXmlElement): boolean {
    const direct = root.children.indexOf(target);
    if (direct >= 0) {
        root.children.splice(direct, 1);
        return true;
    }
    for (const child of childOoxmlElements(root))
        if (removeDescendant(child, target))
            return true;
    return false;
}
function removeEmptyRelationshipPart(entries: Map<string, Uint8Array>, sourcePart: string): void {
    const relationshipPart = path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
    if (!entries.has(relationshipPart))
        return;
    const set = readXlsxPackageGraph(entries).relationshipSets.find(({ relationshipPart: candidate }) => candidate === relationshipPart);
    if (set && set.relationships.length === 0)
        entries.delete(relationshipPart);
}
