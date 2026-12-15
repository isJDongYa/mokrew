// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/comments.mjs
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, visitOoxmlElements, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { parseXlsxRichString } from './richText.js';
export const VML_NAMESPACE = 'urn:schemas-microsoft-com:vml';
export const OFFICE_VML_NAMESPACE = 'urn:schemas-microsoft-com:office:office';
export const EXCEL_VML_NAMESPACE = 'urn:schemas-microsoft-com:office:excel';
const LEGACY_EXCEL_VML_NAMESPACE = 'http://schemas.microsoft.com/office/excel/2006/main';
const COMMENTS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const MAX_COMMENTS_PER_SHEET = 100_000;

export function findXlsxVmlNoteClients(root) {
    const clients = [];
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

export function getXlsxVmlShapeId(shape) {
    return getOoxmlAttribute(shape, OFFICE_VML_NAMESPACE, 'spid') || getOoxmlAttribute(shape, '', 'id');
}

export function xlsxThreadPlaceholderId(author) {
    return typeof author === 'string'
        ? /^tc=(\{[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\})$/iu.exec(author)?.[1]?.toUpperCase()
        : undefined;
}

export function parseXlsxWorksheetComments(entries, context) {
    const packageModel = readXlsxPackageGraph(entries);
    const relationshipSet = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === context.worksheetPart);
    const commentRelationships = relationshipSet?.relationships.filter(({ type }) => type === `${context.documentRelationshipNamespace}/comments`) ?? [];
    if (commentRelationships.length > 1) {
        throw new Error(`XLSX worksheet has multiple comments relationships: ${context.worksheetPart}`);
    }
    const legacyDrawing = firstOoxmlElement(context.worksheetRoot, context.spreadsheetNamespace, 'legacyDrawing');
    const legacyRelationshipId = legacyDrawing
        ? getOoxmlAttribute(legacyDrawing, context.relationshipAttributeNamespace, 'id')
        : undefined;
    if (legacyDrawing && !legacyRelationshipId)
        throw new Error('XLSX legacyDrawing relationship id is required');
    const legacyRelationship = legacyRelationshipId
        ? relationshipSet?.relationships.find(({ id }) => id === legacyRelationshipId)
        : undefined;
    if (legacyRelationshipId && !legacyRelationship) {
        throw new Error(`XLSX legacyDrawing relationship is missing: ${legacyRelationshipId}`);
    }
    if (legacyRelationship) {
        if (legacyRelationship.type !== `${context.documentRelationshipNamespace}/vmlDrawing`) {
            throw new Error(`XLSX legacyDrawing relationship type is invalid: ${legacyRelationship.type}`);
        }
        if (legacyRelationship.targetMode !== 'Internal' || !entries.has(legacyRelationship.resolvedTarget)) {
            throw new Error(`XLSX legacyDrawing relationship target is invalid: ${legacyRelationship.resolvedTarget}`);
        }
    }
    const presentations = legacyRelationship
        ? parseVmlNotePresentations(entries, legacyRelationship.resolvedTarget)
        : new Map();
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
    if (standardChildren.length < 2 || standardChildren.length > 3 || standardChildren[0].name.localName !== 'authors'
        || standardChildren[1].name.localName !== 'commentList'
        || standardChildren.slice(2).some(({ name }) => name.localName !== 'extLst')) {
        throw new Error('XLSX comments child order or grammar is invalid');
    }
    const authorElements = childOoxmlElements(standardChildren[0], context.spreadsheetNamespace, 'author');
    if (authorElements.length === 0)
        throw new Error('XLSX comments authors must contain at least one author');
    const authorNames = authorElements.map(elementText);
    if (new Set(authorNames).size !== authorNames.length)
        throw new Error('XLSX comment author names must be unique');
    const authors = authorNames.map((name, index) => Object.freeze({
        id: `${context.stableSheetId}:comment-author:${index}`,
        index,
        name,
    }));
    const commentElements = childOoxmlElements(standardChildren[1], context.spreadsheetNamespace, 'comment');
    if (commentElements.length > MAX_COMMENTS_PER_SHEET) {
        throw new RangeError(`XLSX worksheet comment count exceeds ${MAX_COMMENTS_PER_SHEET}`);
    }
    const seen = new Set();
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
        const properties = children[1] && commentProperties(children[1], context.spreadsheetNamespace);
        return Object.freeze({
            id: `${context.stableSheetId}:comment:${guid?.toUpperCase() ?? range.startCell}`,
            reference: range.startCell,
            authorId,
            author,
            text: parseXlsxRichString(texts[0], context.spreadsheetNamespace, `${context.stableSheetId}:comment:${range.startCell}:text`),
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
// SpreadsheetML positions use DrawingML markers and EMUs. Keep them separate from
// the legacy VML box, whose offsets are fractions of a column or row.
function commentProperties(node, namespace) {
    const xdr = namespace === 'http://purl.oclc.org/ooxml/spreadsheetml/main'
        ? 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing'
        : 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const anchors = childOoxmlElements(node, namespace);
    if (anchors.length !== 1 || anchors[0].name.localName !== 'anchor')
        throw new Error('XLSX commentPr requires one anchor');
    const anchor = anchors[0];
    const markers = childOoxmlElements(anchor, xdr);
    if (markers.length !== 2 || markers[0].name.localName !== 'from' || markers[1].name.localName !== 'to')
        throw new Error('XLSX comment anchor requires from and to');
    const points = markers.map(marker => {
        const values = childOoxmlElements(marker, xdr);
        const data = ['col','colOff','row','rowOff'].map((name, index) => {
            const raw = values[index] && elementText(values[index]).trim();
            if (!raw || values[index].name.localName !== name)
                throw new Error('Invalid XLSX comment anchor ' + name);
            const measure = name.endsWith('Off') && /^(-?\d+(?:\.\d+)?)(mm|cm|in|pt|pc|pi)$/u.exec(raw);
            const units = {mm:36000, cm:360000, in:914400, pt:12700, pc:152400, pi:152400};
            const number = measure ? Math.round(Number(measure[1]) * units[measure[2]]) : Number(raw);
            if ((!measure && !/^[+-]?\d+$/u.test(raw)) || !Number.isSafeInteger(number)
                || number < -27273042329600 || number > 27273042316900)
                throw new Error('Invalid XLSX comment anchor ' + name);
            return number;
        });
        const [column,columnOffset,row,rowOffset] = data;
        if (values.length !== 4 || column < 0 || column > 16383 || row < 0 || row > 1048575)
            throw new Error('Invalid XLSX comment anchor cell');
        return Object.freeze({ column, columnOffset, row, rowOffset });
    });
    const flag = (element, name, fallback = false) => {
        const raw = getOoxmlAttribute(element, '', name);
        if (raw === undefined) return fallback;
        if (raw === '0' || raw === 'false') return false;
        if (raw === '1' || raw === 'true') return true;
        throw new Error('Invalid XLSX commentPr ' + name);
    };
    const textHAlign = getOoxmlAttribute(node, '', 'textHAlign') ?? 'left';
    const textVAlign = getOoxmlAttribute(node, '', 'textVAlign') ?? 'top';
    if (!['left','center','right','justify','distributed'].includes(textHAlign)
        || !['top','center','bottom','justify','distributed'].includes(textVAlign))
        throw new Error('Invalid XLSX commentPr alignment');
    const defaults = { locked:true, defaultSize:true, print:true, disabled:false, autoFill:true, autoLine:true,
        lockText:true, justLastX:false, autoScale:false, colHidden:false, rowHidden:false, uiObject:false };
    return Object.freeze({
        ...Object.fromEntries(Object.entries(defaults).map(([key, value]) => [key, flag(node, key, value)])),
        textHAlign, textVAlign,
        altText: getOoxmlAttribute(node, '', 'altText'),
        anchor: Object.freeze({ from:points[0], to:points[1], moveWithCells:flag(anchor, 'moveWithCells'),
            sizeWithCells:flag(anchor, 'sizeWithCells'), zOrder:optionalUnsignedInteger(anchor, 'z-order') ?? 0 }),
    });
}

function parseVmlNotePresentations(entries, partPath) {
    const document = inspectXlsxPartTree(entries, partPath);
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || roots[0].name.localName !== 'xml') {
        throw new Error(`XLSX VML drawing root is invalid: ${partPath}`);
    }
    const output = new Map();
    const shapeIds = new Set();
    for (const shape of findOoxmlElements(roots[0], VML_NAMESPACE, 'shape')) {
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
        const client = clients[0];
        const namespace = client.name.namespaceUri;
        const row = requiredChildUnsignedInteger(client, namespace, 'Row', 1_048_575);
        const column = requiredChildUnsignedInteger(client, namespace, 'Column', 16_383);
        const reference = formatXlsxCellReference({ row: row + 1, column: column + 1 });
        if (output.has(reference))
            throw new Error(`Duplicate XLSX VML Note shape for comment: ${reference}`);
        const anchor = parseVmlAnchor(client);
        const style = getOoxmlAttribute(shape, undefined, 'style') ?? '';
        const visibility = /(?:^|;)\s*visibility\s*:\s*([^;]+)/iu.exec(style)?.[1]?.trim().toLowerCase();
        output.set(reference, Object.freeze({
            kind: 'vml-note',
            ...(shapeId ? { shapeId } : {}),
            visible: visibility === 'visible',
            moveWithCells: childOoxmlElements(client, namespace, 'MoveWithCells').length === 1,
            sizeWithCells: childOoxmlElements(client, namespace, 'SizeWithCells').length === 1,
            anchor,
        }));
    }
    return output;
}
function parseVmlAnchor(client) {
    const anchors = childOoxmlElements(client, client.name.namespaceUri, 'Anchor');
    if (anchors.length !== 1)
        throw new Error('XLSX VML Note must contain exactly one Anchor');
    const tokens = elementText(anchors[0]).split(',').map((token) => token.trim());
    if (tokens.length !== 8 || tokens.some((token) => !/^\d+$/u.test(token))) {
        throw new Error(`XLSX VML Note Anchor is invalid: ${elementText(anchors[0])}`);
    }
    const values = tokens.map(Number);
    const from = anchorPoint(values[0], values[1], values[2], values[3]);
    const to = anchorPoint(values[4], values[5], values[6], values[7]);
    if (to.column < from.column || to.row < from.row
        || (to.column === from.column && to.row === from.row
            && to.columnOffset <= from.columnOffset && to.rowOffset <= from.rowOffset)) {
        throw new Error('XLSX VML Note Anchor end must follow its start');
    }
    return Object.freeze({ from, to });
}
function anchorPoint(column, columnOffset, row, rowOffset) {
    if (column > 16_383 || row > 1_048_575 || columnOffset > 1_023 || rowOffset > 255) {
        throw new Error('XLSX VML Note Anchor coordinate is out of range');
    }
    return Object.freeze({ column, columnOffset, row, rowOffset });
}
function requiredChildUnsignedInteger(parent, namespaceUri, localName, maximum) {
    const children = childOoxmlElements(parent, namespaceUri, localName);
    if (children.length !== 1)
        throw new Error(`XLSX VML Note requires one ${localName}`);
    const raw = elementText(children[0]).trim();
    if (!/^\d+$/u.test(raw) || Number(raw) > maximum)
        throw new Error(`XLSX VML Note ${localName} is invalid: ${raw}`);
    return Number(raw);
}
function requiredUnsignedInteger(element, name) {
    const value = optionalUnsignedInteger(element, name);
    if (value === undefined)
        throw new Error(`XLSX comment ${name} is required`);
    return value;
}
function optionalUnsignedInteger(element, name) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw) || Number(raw) > 0xffffffff) {
        throw new Error(`XLSX comment ${name} is invalid: ${raw}`);
    }
    return Number(raw);
}
function requiredRoot(document, namespaceUri, localName, partPath) {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || roots[0].name.namespaceUri !== namespaceUri || roots[0].name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return roots[0];
}
function elementText(element) {
    return element.children.map((node) => {
        if (node.kind === 'text' || node.kind === 'cdata')
            return node.value;
        return node.kind === 'element' ? elementText(node) : '';
    }).join('');
}
