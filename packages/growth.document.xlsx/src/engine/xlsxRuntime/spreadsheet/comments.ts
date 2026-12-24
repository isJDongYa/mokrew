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
import type {
  XlsxCommentAnchorModel, XlsxCommentAnchorPointModel, XlsxCommentPresentationModel,
  XlsxCommentsParseContext, XlsxWorksheetCommentsModel,
} from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement, OoxmlXmlParent } from '@mokrew/document/opc/ooxml/index';
import type { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, visitOoxmlElements, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { parseXlsxObjectAnchor, xlsxObjectFlag } from './objectAnchor.js';
import { xlsxLegacyDrawingRelationship, xlsxLegacyDrawingRoot } from './legacyDrawingValidation.js';
import { parseXlsxRichString } from './richText.js';
export const VML_NAMESPACE = 'urn:schemas-microsoft-com:vml';
export const OFFICE_VML_NAMESPACE = 'urn:schemas-microsoft-com:office:office';
export const EXCEL_VML_NAMESPACE = 'urn:schemas-microsoft-com:office:excel';
const LEGACY_EXCEL_VML_NAMESPACE = 'http://schemas.microsoft.com/office/excel/2006/main';
const COMMENTS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const MAX_COMMENTS_PER_SHEET = 100_000;

export function findXlsxVmlNoteClients(root: OoxmlXmlParent) {
    const clients: OoxmlXmlElement[] = [];
    visitOoxmlElements(root, (element) => {
        const { name } = element;
        if (name.localName === 'ClientData'
            && (name.namespaceUri === EXCEL_VML_NAMESPACE || name.namespaceUri === LEGACY_EXCEL_VML_NAMESPACE)
            && getOoxmlAttribute(element, undefined, 'ObjectType') === 'Note') {
            clients.push(element);
        }
    });
    return clients;
}

export function getXlsxVmlShapeId(shape: OoxmlXmlElement) {
    return getOoxmlAttribute(shape, OFFICE_VML_NAMESPACE, 'spid') || getOoxmlAttribute(shape, '', 'id');
}

export function xlsxThreadPlaceholderId(author: string) {
    return typeof author === 'string'
        ? /^tc=(\{[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\})$/iu.exec(author)?.[1]?.toUpperCase()
        : undefined;
}

export function parseXlsxWorksheetComments(entries: OoxmlArchiveEntries, context: XlsxCommentsParseContext): XlsxWorksheetCommentsModel {
    const packageModel = readXlsxPackageGraph(entries);
    const relationshipSet = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === context.worksheetPart);
    const commentRelationships = relationshipSet?.relationships.filter(({ type }) => type === `${context.documentRelationshipNamespace}/comments`) ?? [];
    if (commentRelationships.length > 1) {
        throw new Error(`XLSX worksheet has multiple comments relationships: ${context.worksheetPart}`);
    }
    const legacyRelationship = xlsxLegacyDrawingRelationship(entries, packageModel, context, relationshipSet?.relationships ?? []);
    const presentations = legacyRelationship
        ? parseVmlNotePresentations(entries, legacyRelationship.resolvedTarget)
        : new Map<string,XlsxCommentPresentationModel>();
    const commentsRelationship = commentRelationships[0];
    if (!commentsRelationship) {
        if (presentations.size > 0)
            throw new Error('XLSX VML Note shape has no corresponding comments part');
        return Object.freeze({
            authors: Object.freeze([]),
            comments: Object.freeze([]),
            ...(legacyRelationship ? { legacyDrawingPartPath: legacyRelationship.resolvedTarget } : {}),
        });
    }
    if (commentsRelationship.targetMode !== 'Internal' || !entries.has(commentsRelationship.resolvedTarget)) {
        throw new Error(`XLSX comments relationship target is invalid: ${commentsRelationship.resolvedTarget}`);
    }
    const declaredType = ooxmlContentTypeForPart(packageModel.contentTypes, commentsRelationship.resolvedTarget);
    if (declaredType !== COMMENTS_CONTENT_TYPE) {
        throw new Error(`XLSX comments content type is invalid: ${declaredType ?? '<missing>'}`);
    }
    const document = inspectXlsxPartTree(entries, commentsRelationship.resolvedTarget);
    const root = requiredRoot(document, context.spreadsheetNamespace, 'comments', commentsRelationship.resolvedTarget);
    const standardChildren = childOoxmlElements(root).filter(({ name }) => name.namespaceUri === context.spreadsheetNamespace);
    if (standardChildren.length < 2 || standardChildren.length > 3 || itemAt(standardChildren, 0).name.localName !== 'authors'
        || itemAt(standardChildren, 1).name.localName !== 'commentList'
        || standardChildren.slice(2).some(({ name }) => name.localName !== 'extLst')) {
        throw new Error('XLSX comments child order or grammar is invalid');
    }
    const authorElements = childOoxmlElements(itemAt(standardChildren, 0), context.spreadsheetNamespace, 'author');
    // Empty authors and commentList are legal together. Each actual
    // comment still needs a resolvable author index.
    if (authorElements.length !== childOoxmlElements(itemAt(standardChildren, 0), context.spreadsheetNamespace).length)
        throw new Error('Invalid XLSX authors child');
    const authorNames = authorElements.map(elementText);
    if (new Set(authorNames).size !== authorNames.length)
        throw new Error('XLSX comment author names must be unique');
    const authors = authorNames.map((name, index) => Object.freeze({
        id: `${context.stableSheetId}:comment-author:${index}`,
        index,
        name,
    }));
    const commentElements = childOoxmlElements(itemAt(standardChildren, 1), context.spreadsheetNamespace, 'comment');
    if (commentElements.length !== childOoxmlElements(itemAt(standardChildren, 1), context.spreadsheetNamespace).length)
        throw new Error('Invalid XLSX commentList child');
    if (commentElements.length > MAX_COMMENTS_PER_SHEET) {
        throw new RangeError(`XLSX worksheet comment count exceeds ${MAX_COMMENTS_PER_SHEET}`);
    }
    const seen = new Set<string>();
    const comments = commentElements.map((element) => {
        const rawReference = getOoxmlAttribute(element, undefined, 'ref');
        if (!rawReference)
            throw new Error('XLSX comment ref is required');
        const range = parseXlsxCellRangeReference(rawReference);
        if (range.startCell !== range.endCell)
            throw new Error(`XLSX comment must reference a single cell: ${range.reference}`);
        if (seen.has(range.startCell))
            throw new Error(`Duplicate XLSX comment cell reference: ${range.startCell}`);
        seen.add(range.startCell);
        const authorId = requiredUnsignedInteger(element, 'authorId');
        const author = authors[authorId];
        if (!author)
            throw new Error(`XLSX comment authorId is out of range: ${authorId}`);
        const texts = childOoxmlElements(element, context.spreadsheetNamespace, 'text');
        if (texts.length !== 1)
            throw new Error(`XLSX comment ${range.startCell} must contain exactly one text element`);
        const guid = getOoxmlAttribute(element, undefined, 'guid');
        if (guid !== undefined && !/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/iu.test(guid)) {
            throw new Error(`XLSX comment guid is invalid: ${guid}`);
        }
        const shapeId = optionalUnsignedInteger(element, 'shapeId');
        const children = childOoxmlElements(element, context.spreadsheetNamespace);
        if (children[0] !== texts[0] || children.length > 2 || (children[1] && children[1].name.localName !== 'commentPr'))
            throw new Error('Invalid XLSX comment child order: ' + range.startCell);
        const properties = children[1] && commentProperties(children[1]);
        return Object.freeze({
            id: `${context.stableSheetId}:comment:${guid?.toUpperCase() ?? range.startCell}`,
            reference: range.startCell,
            authorId,
            author,
            text: parseXlsxRichString(itemAt(texts, 0), context.spreadsheetNamespace, `${context.stableSheetId}:comment:${range.startCell}:text`),
            ...(guid !== undefined ? { guid } : {}),
            ...(shapeId !== undefined ? { shapeId } : {}),
            ...(properties && { properties }),
            presentation: presentations.get(range.startCell) ?? Object.freeze({ kind: 'missing' }),
        });
    });
    for (const reference of presentations.keys()) {
        if (!seen.has(reference))
            throw new Error(`XLSX VML Note shape has no corresponding comment: ${reference}`);
    }
    return Object.freeze({
        authors: Object.freeze(authors),
        comments: Object.freeze(comments),
        commentsPartPath: commentsRelationship.resolvedTarget,
        ...(legacyRelationship ? { legacyDrawingPartPath: legacyRelationship.resolvedTarget } : {}),
    });
}
function commentProperties(node: OoxmlXmlElement) {
    const textHAlign = getOoxmlAttribute(node, '', 'textHAlign') ?? 'left';
    const textVAlign = getOoxmlAttribute(node, '', 'textVAlign') ?? 'top';
    if (!['left','center','right','justify','distributed'].includes(textHAlign)
        || !['top','center','bottom','justify','distributed'].includes(textVAlign))
        throw new Error('Invalid XLSX commentPr alignment');
    const defaults = { locked:true, defaultSize:true, print:true, disabled:false, autoFill:true, autoLine:true,
        lockText:true, justLastX:false, autoScale:false, colHidden:false, rowHidden:false, uiObject:false };
    return Object.freeze({
        ...Object.fromEntries(Object.entries(defaults).map(([key, value]) => [key, xlsxObjectFlag(node, key, value)])),
        textHAlign, textVAlign,
        altText: getOoxmlAttribute(node, '', 'altText'),
        anchor: parseXlsxObjectAnchor(node),
    });
}

function parseVmlNotePresentations(entries: OoxmlArchiveEntries, partPath: string): Map<string, Extract<XlsxCommentPresentationModel, { kind: 'vml-note' }>> {
    const root = xlsxLegacyDrawingRoot(entries, partPath);
    const output = new Map<string, Extract<XlsxCommentPresentationModel, { kind: 'vml-note' }>>();
    const shapeIds = new Set<string>();
    if (!root) throw new Error('Missing XLSX worksheet comment root');
    for (const shape of findOoxmlElements(root, VML_NAMESPACE, 'shape')) {
        const shapeId = getXlsxVmlShapeId(shape);
        if (shapeId) {
            if (shapeIds.has(shapeId))
                throw new Error(`Duplicate XLSX VML shape id: ${shapeId}`);
            shapeIds.add(shapeId);
        }
        const clients = findXlsxVmlNoteClients(shape);
        if (clients.length === 0)
            continue;
        if (clients.length !== 1)
            throw new Error(`XLSX VML Note shape has duplicate ClientData: ${shapeId}`);
        const client = itemAt(clients, 0);
        const namespace = client.name.namespaceUri;
        const row = requiredChildUnsignedInteger(client, namespace, 'Row', 1_048_575);
        const column = requiredChildUnsignedInteger(client, namespace, 'Column', 16_383);
        const reference = formatXlsxCellReference({ row: row + 1, column: column + 1 });
        if (output.has(reference))
            throw new Error(`Duplicate XLSX VML Note shape for comment: ${reference}`);
        const anchor = parseVmlAnchor(client);
        output.set(reference, Object.freeze({
            kind: 'vml-note',
            ...(shapeId ? { shapeId } : {}),
            visible: vmlFlag(client, 'Visible'),
            moveWithCells: vmlFlag(client, 'MoveWithCells'),
            sizeWithCells: vmlFlag(client, 'SizeWithCells'),
            anchor,
        }));
    }
    return output;
}
// P4 §19.4.2.42, .59, .65. Absence and an empty element have opposite meanings.
function vmlFlag(client: OoxmlXmlParent, name: string) {
    const children = childOoxmlElements(client, (client as OoxmlXmlElement).name.namespaceUri, name);
    if (!children.length) return false;
    const raw = elementText(itemAt(children, 0));
    if (children.length === 1 && !childOoxmlElements(itemAt(children, 0)).length) {
        if (['', 'true', 'True', 't'].includes(raw)) return true;
        if (['false', 'False', 'f'].includes(raw)) return false;
    }
    throw new Error('Invalid XLSX VML ' + name + ': ' + raw);
}
export function validXlsxVmlAnchorSpan(from: XlsxCommentAnchorPointModel, to: XlsxCommentAnchorPointModel) {
    return (to.column > from.column || (to.column === from.column && to.columnOffset > from.columnOffset))
        && (to.row > from.row || (to.row === from.row && to.rowOffset > from.rowOffset));
}
function parseVmlAnchor(client: OoxmlXmlElement): XlsxCommentAnchorModel {
    const anchors = childOoxmlElements(client, client.name.namespaceUri, 'Anchor');
    if (anchors.length !== 1)
        throw new Error('XLSX VML Note must contain exactly one Anchor');
    const tokens = elementText(itemAt(anchors, 0)).split(',').map((token) => token.trim());
    if (tokens.length !== 8 || tokens.some((token) => !/^\d+$/u.test(token))) {
        throw new Error(`XLSX VML Note Anchor is invalid: ${elementText(itemAt(anchors, 0))}`);
    }
    const values = tokens.map(Number);
    const from = anchorPoint(itemAt(values, 0), itemAt(values, 1), itemAt(values, 2), itemAt(values, 3));
    const to = anchorPoint(itemAt(values, 4), itemAt(values, 5), itemAt(values, 6), itemAt(values, 7));
    if (!validXlsxVmlAnchorSpan(from, to)) {
        throw new Error('XLSX VML Note Anchor end must follow its start');
    }
    return Object.freeze({ from, to });
}
function anchorPoint(column: number, columnOffset: number, row: number, rowOffset: number): XlsxCommentAnchorPointModel {
    if (column > 16_383 || row > 1_048_575 || !Number.isSafeInteger(columnOffset) || !Number.isSafeInteger(rowOffset)) {
        throw new Error('XLSX VML Note Anchor coordinate is out of range');
    }
    return Object.freeze({ column, columnOffset, row, rowOffset });
}
function requiredChildUnsignedInteger(parent: OoxmlXmlElement, namespaceUri: string, localName: string, maximum: number): number {
    const children = childOoxmlElements(parent, namespaceUri, localName);
    if (children.length !== 1)
        throw new Error(`XLSX VML Note requires one ${localName}`);
    const raw = elementText(itemAt(children, 0)).trim();
    if (!/^\d+$/u.test(raw) || Number(raw) > maximum)
        throw new Error(`XLSX VML Note ${localName} is invalid: ${raw}`);
    return Number(raw);
}
function requiredUnsignedInteger(element: OoxmlXmlElement, name: string): number {
    const value = optionalUnsignedInteger(element, name);
    if (value === undefined)
        throw new Error(`XLSX comment ${name} is required`);
    return value;
}
function optionalUnsignedInteger(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw) || Number(raw) > 0xffffffff) {
        throw new Error(`XLSX comment ${name} is invalid: ${raw}`);
    }
    return Number(raw);
}
function requiredRoot(document: ReturnType<typeof parseOoxmlXml>, namespaceUri: string, localName: string, partPath: string): OoxmlXmlElement {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return itemAt(roots, 0);
}
function elementText(element: OoxmlXmlElement): string {
    return element.children.map((node) => {
        if (node.kind === 'text' || node.kind === 'cdata')
            return node.value;
        return node.kind === 'element' ? elementText(node) : '';
    }).join('');
}
