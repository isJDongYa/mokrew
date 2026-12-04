// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/hyperlinkEditor.mjs
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { classifyXlsxHyperlinkTarget } from './hyperlink.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
export function applyXlsxSetHyperlinkEdit(entries, edit) {
    const before = new Map(entries);
    const context = resolveHyperlinkContext(entries, edit.sheetId);
    const range = parseXlsxCellRangeReference(edit.range);
    const target = normalizedOptionalLinkText(edit.target, 'target');
    const location = normalizedOptionalLinkText(edit.location, 'location');
    if (target === undefined && location === undefined) {
        throw new TypeError('XLSX hyperlink requires an external target or an internal location');
    }
    if (target !== undefined && classifyXlsxHyperlinkTarget(target).activation === 'blocked') {
        throw new TypeError(`XLSX hyperlink target uses a blocked or unsafe protocol: ${target}`);
    }
    const existing = context.model.hyperlinks.find(({ reference }) => reference === range.reference);
    const overlap = context.model.hyperlinks.find(({ reference }) => reference !== range.reference
        && rangesOverlap(parseXlsxCellRangeReference(reference), range));
    if (overlap)
        throw new Error(`XLSX hyperlink range overlaps ${overlap.reference}: ${range.reference}`);
    const packageModel = parseOoxmlPackageModel(entries);
    const relationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === context.sheet.partPath)?.relationships ?? [];
    const relationshipType = `${context.inspection.profile.documentRelationships}/hyperlink`;
    let relationshipId;
    if (target !== undefined) {
        relationshipId = relationships.find((relationship) => relationship.type === relationshipType
            && relationship.targetMode === 'External' && relationship.target === target)?.id;
        relationshipId ??= allocateRelationshipId(relationships.map(({ id }) => id));
    }
    const source = readArchiveText(entries, context.sheet.partPath);
    const document = parseOoxmlXml(source, context.sheet.partPath);
    const root = requiredWorksheetRoot(document, context.inspection.profile.spreadsheetml, context.sheet.partPath);
    const hyperlinks = ensureWorksheetChild(root, context.inspection.profile.spreadsheetml, 'hyperlinks');
    let element = childOoxmlElements(hyperlinks, context.inspection.profile.spreadsheetml, 'hyperlink')
        .find((candidate) => parseXlsxCellRangeReference(getOoxmlAttribute(candidate, undefined, 'ref') ?? '').reference === range.reference);
    if (!element) {
        element = ooxmlElement(ooxmlName(hyperlinks.name.prefix, 'hyperlink', context.inspection.profile.spreadsheetml));
        hyperlinks.children.push(element);
    }
    setOoxmlAttribute(element, ooxmlName('', 'ref', ''), range.reference);
    setOoxmlAttribute(element, ooxmlName('', 'location', ''), location);
    setOoxmlAttribute(element, ooxmlName('', 'tooltip', ''), nullableText(edit.tooltip, 'tooltip'));
    setOoxmlAttribute(element, ooxmlName('', 'display', ''), nullableText(edit.display, 'display'));
    if (relationshipId === undefined) {
        setOoxmlAttribute(element, ooxmlName('', 'id', context.inspection.profile.relationshipAttributes), undefined);
    }
    else {
        const prefix = ensureNamespace(root, 'r', context.inspection.profile.relationshipAttributes);
        setOoxmlAttribute(element, ooxmlName(prefix, 'id', context.inspection.profile.relationshipAttributes), relationshipId);
    }
    sortHyperlinks(hyperlinks, context.inspection.profile.spreadsheetml);
    writeArchiveText(entries, context.sheet.partPath, serializeOoxmlXml(document));
    const used = usedRelationshipIds(hyperlinks, context.inspection.profile.spreadsheetml, context.inspection.profile.relationshipAttributes);
    const removeIds = existing?.relationshipId && !used.has(existing.relationshipId)
        ? [existing.relationshipId]
        : [];
    updateOoxmlRelationships(entries, context.sheet.partPath, {
        ...(relationshipId && !relationships.some(({ id }) => id === relationshipId) ? {
            upsert: [{ id: relationshipId, type: relationshipType, target: target, targetMode: 'External' }],
        } : {}),
        ...(removeIds.length > 0 ? { removeIds } : {}),
    });
    removeEmptyRelationshipPart(entries, context.sheet.partPath);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(changedArchiveParts(before, entries));
}
export function applyXlsxDeleteHyperlinkEdit(entries, edit) {
    const before = new Map(entries);
    const context = resolveHyperlinkContext(entries, edit.sheetId);
    const range = parseXlsxCellRangeReference(edit.range);
    const existing = context.model.hyperlinks.find(({ reference }) => reference === range.reference);
    if (!existing)
        return Object.freeze([]);
    const source = readArchiveText(entries, context.sheet.partPath);
    const document = parseOoxmlXml(source, context.sheet.partPath);
    const root = requiredWorksheetRoot(document, context.inspection.profile.spreadsheetml, context.sheet.partPath);
    const hyperlinks = firstOoxmlElement(root, context.inspection.profile.spreadsheetml, 'hyperlinks');
    const element = childOoxmlElements(hyperlinks, context.inspection.profile.spreadsheetml, 'hyperlink')
        .find((candidate) => parseXlsxCellRangeReference(getOoxmlAttribute(candidate, undefined, 'ref') ?? '').reference === range.reference);
    hyperlinks.children.splice(hyperlinks.children.indexOf(element), 1);
    const remaining = childOoxmlElements(hyperlinks, context.inspection.profile.spreadsheetml, 'hyperlink');
    if (remaining.length === 0)
        root.children.splice(root.children.indexOf(hyperlinks), 1);
    writeArchiveText(entries, context.sheet.partPath, serializeOoxmlXml(document));
    if (existing.relationshipId && !usedRelationshipIds(hyperlinks, context.inspection.profile.spreadsheetml, context.inspection.profile.relationshipAttributes).has(existing.relationshipId)) {
        updateOoxmlRelationships(entries, context.sheet.partPath, { removeIds: [existing.relationshipId] });
    }
    removeEmptyRelationshipPart(entries, context.sheet.partPath);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(changedArchiveParts(before, entries));
}
function resolveHyperlinkContext(entries, sheetId) {
    if (!sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose hyperlinks: ${sheet.name}`);
    return { inspection, sheet, model: parseXlsxWorksheetModel(entries, sheetId) };
}
function normalizedOptionalLinkText(value, label) {
    if (value === null || value === undefined)
        return undefined;
    if (typeof value !== 'string')
        throw new TypeError(`XLSX hyperlink ${label} must be a string`);
    const normalized = value.trim();
    if (!normalized || /[\u0000-\u001F\u007F]/u.test(normalized)) {
        throw new TypeError(`XLSX hyperlink ${label} is invalid`);
    }
    return normalized;
}
function nullableText(value, label) {
    if (value === null || value === undefined)
        return undefined;
    if (typeof value !== 'string' || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(value)) {
        throw new TypeError(`XLSX hyperlink ${label} is invalid`);
    }
    return value;
}
function requiredWorksheetRoot(document, namespaceUri, partPath) {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || roots[0].name.namespaceUri !== namespaceUri || roots[0].name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${partPath}`);
    }
    return roots[0];
}
function ensureWorksheetChild(root, namespaceUri, localName) {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing)
        return existing;
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const order = xlsxWorksheetChildOrder(localName);
    const insertion = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(insertion >= 0 ? insertion : root.children.length, 0, element);
    return element;
}
function ensureNamespace(root, preferred, namespaceUri) {
    const existing = root.attributes.find(({ name, value }) => name.namespaceUri === OOXML_NAMESPACE.xmlns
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
function allocateRelationshipId(existing) {
    const ids = new Set(existing);
    let index = 1;
    while (ids.has(`rIdHyperlink${index}`))
        index += 1;
    return `rIdHyperlink${index}`;
}
function sortHyperlinks(container, namespaceUri) {
    const elements = childOoxmlElements(container, namespaceUri, 'hyperlink');
    const sorted = [...elements].sort((left, right) => {
        const a = parseXlsxCellRangeReference(getOoxmlAttribute(left, undefined, 'ref') ?? '');
        const b = parseXlsxCellRangeReference(getOoxmlAttribute(right, undefined, 'ref') ?? '');
        return a.start.row - b.start.row || a.start.column - b.start.column
            || a.end.row - b.end.row || a.end.column - b.end.column;
    });
    if (elements.every((element, index) => element === sorted[index]))
        return;
    for (const element of elements)
        container.children.splice(container.children.indexOf(element), 1);
    container.children.push(...sorted);
}
function usedRelationshipIds(container, spreadsheetNamespace, relationshipNamespace) {
    return new Set(childOoxmlElements(container, spreadsheetNamespace, 'hyperlink').flatMap((element) => {
        const id = getOoxmlAttribute(element, relationshipNamespace, 'id');
        return id ? [id] : [];
    }));
}
function removeEmptyRelationshipPart(entries, sourcePart) {
    const relationshipPart = path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
    if (!entries.has(relationshipPart))
        return;
    const set = parseOoxmlPackageModel(entries).relationshipSets.find(({ relationshipPart: candidate }) => candidate === relationshipPart);
    if (set && set.relationships.length === 0)
        entries.delete(relationshipPart);
}
function rangesOverlap(left, right) {
    return left.start.column <= right.end.column && left.end.column >= right.start.column
        && left.start.row <= right.end.row && left.end.row >= right.start.row;
}
function changedArchiveParts(before, after) {
    const paths = new Set([...before.keys(), ...after.keys()]);
    return [...paths].filter((partPath) => !sameBytes(before.get(partPath), after.get(partPath))).sort();
}
function sameBytes(left, right) {
    if (left === right)
        return true;
    if (!left || !right || left.byteLength !== right.byteLength)
        return false;
    for (let index = 0; index < left.byteLength; index += 1)
        if (left[index] !== right[index])
            return false;
    return true;
}
