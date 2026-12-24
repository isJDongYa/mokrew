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
import type { XlsxDeleteHyperlinkEdit, XlsxSetHyperlinkEdit, XlsxWorksheetModel } from './spreadsheetTypes.js';
import type { OoxmlRelationshipUpdate, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import type { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { classifyXlsxHyperlinkTarget } from './hyperlink.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
export function planXlsxSetHyperlink(model: Pick<XlsxWorksheetModel, 'hyperlinks'>, edit: XlsxSetHyperlinkEdit) {
    const range = parseXlsxCellRangeReference(edit.range);
    const target = normalizedOptionalLinkText(edit.target, 'target');
    const location = normalizedOptionalLinkText(edit.location, 'location');
    if (target === undefined && location === undefined) {
        throw new TypeError('XLSX hyperlink requires an external target or an internal location');
    }
    if (target !== undefined && classifyXlsxHyperlinkTarget(target).activation === 'blocked') {
        throw new TypeError(`XLSX hyperlink target uses a blocked or unsafe protocol: ${target}`);
    }
    const existing = model.hyperlinks.find(({ reference }) => reference === range.reference);
    const overlap = model.hyperlinks.find(({ reference }) => reference !== range.reference
        && rangesOverlap(parseXlsxCellRangeReference(reference), range));
    if (overlap)
        throw new Error(`XLSX hyperlink range overlaps ${overlap.reference}: ${range.reference}`);
    if (!existing && model.hyperlinks.length >= 100_000) throw new RangeError('XLSX worksheet hyperlink count exceeds 100000');
    return {existing, range, target, location, tooltip:nullableText(edit.tooltip,'tooltip'), display:nullableText(edit.display,'display')};
}
export function applyXlsxSetHyperlinkEdit(entries: Map<string, Uint8Array>, edit: XlsxSetHyperlinkEdit): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveHyperlinkContext(entries, edit.sheetId);
    const {existing,range,target,location,tooltip,display} = planXlsxSetHyperlink(context.model,edit);
    const packageModel = readXlsxPackageGraph(entries);
    const relationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === context.sheet.partPath)?.relationships ?? [];
    const relationshipType = `${context.inspection.profile.documentRelationships}/hyperlink`;
    let relationshipId: string | undefined;
    if (target !== undefined) {
        relationshipId = relationships.find((relationship) => relationship.type === relationshipType
            && relationship.targetMode === 'External' && relationship.target === target)?.id;
        relationshipId ??= allocateXlsxHyperlinkId(relationships.map(({ id }) => id));
    }
    const document = readXlsxPartTree(entries, context.sheet.partPath);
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
    setOoxmlAttribute(element, ooxmlName('', 'tooltip', ''), tooltip);
    setOoxmlAttribute(element, ooxmlName('', 'display', ''), display);
    if (relationshipId === undefined) {
        setOoxmlAttribute(element, ooxmlName('', 'id', context.inspection.profile.relationshipAttributes), undefined);
    }
    else {
        const prefix = ensureNamespace(root, 'r', context.inspection.profile.relationshipAttributes);
        setOoxmlAttribute(element, ooxmlName(prefix, 'id', context.inspection.profile.relationshipAttributes), relationshipId);
    }
    sortHyperlinks(hyperlinks, context.inspection.profile.spreadsheetml);
    writeXlsxPartTree(entries, context.sheet.partPath, document);
    const used = usedRelationshipIds(hyperlinks, context.inspection.profile.spreadsheetml, context.inspection.profile.relationshipAttributes);
    const removeIds = existing?.relationshipId && !used.has(existing.relationshipId)
        ? [existing.relationshipId]
        : [];
    updateOoxmlRelationships(entries, context.sheet.partPath, {
        ...(relationshipId && !relationships.some(({ id }) => id === relationshipId) ? {
            upsert: [{ id: relationshipId, type: relationshipType, target: target, targetMode: 'External' }],
        } : {}),
        ...(removeIds.length > 0 ? { removeIds } : {}),
    } as OoxmlRelationshipUpdate, xlsxPartDrafts(entries));
    removeEmptyRelationshipPart(entries, context.sheet.partPath);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
export function applyXlsxDeleteHyperlinkEdit(entries: Map<string, Uint8Array>, edit: XlsxDeleteHyperlinkEdit): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveHyperlinkContext(entries, edit.sheetId);
    const range = parseXlsxCellRangeReference(edit.range);
    const existing = context.model.hyperlinks.find(({ reference }) => reference === range.reference);
    if (!existing)
        return Object.freeze([]);
    const document = readXlsxPartTree(entries, context.sheet.partPath);
    const root = requiredWorksheetRoot(document, context.inspection.profile.spreadsheetml, context.sheet.partPath);
    const hyperlinks = firstOoxmlElement(root, context.inspection.profile.spreadsheetml, 'hyperlinks');
    if (!hyperlinks) throw new Error('Missing XLSX hyperlinks');
    const element = childOoxmlElements(hyperlinks, context.inspection.profile.spreadsheetml, 'hyperlink')
        .find((candidate) => parseXlsxCellRangeReference(getOoxmlAttribute(candidate, undefined, 'ref') ?? '').reference === range.reference);
    if (!element) throw new Error('Missing XLSX hyperlinks entry');
    hyperlinks.children.splice(hyperlinks.children.indexOf(element), 1);
    const remaining = childOoxmlElements(hyperlinks, context.inspection.profile.spreadsheetml, 'hyperlink');
    if (remaining.length === 0)
        root.children.splice(root.children.indexOf(hyperlinks), 1);
    writeXlsxPartTree(entries, context.sheet.partPath, document);
    if (existing.relationshipId && !usedRelationshipIds(hyperlinks, context.inspection.profile.spreadsheetml, context.inspection.profile.relationshipAttributes).has(existing.relationshipId)) {
        updateOoxmlRelationships(entries, context.sheet.partPath, { removeIds: [existing.relationshipId] }, xlsxPartDrafts(entries));
    }
    removeEmptyRelationshipPart(entries, context.sheet.partPath);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function resolveHyperlinkContext(entries: Map<string, Uint8Array>, sheetId: string) {
    if (!sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose hyperlinks: ${sheet.name}`);
    return { inspection, sheet, model: parseXlsxWorksheetModel(entries, sheetId) };
}
function normalizedOptionalLinkText(value: string | null | undefined, label: string): string | undefined {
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
function nullableText(value: string | null | undefined, label: string): string | undefined {
    if (value === null || value === undefined)
        return undefined;
    if (typeof value !== 'string' || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(value)) {
        throw new TypeError(`XLSX hyperlink ${label} is invalid`);
    }
    return value;
}
function requiredWorksheetRoot(document: ReturnType<typeof parseOoxmlXml>, namespaceUri: string, partPath: string): OoxmlXmlElement {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${partPath}`);
    }
    return itemAt(roots, 0);
}
function ensureWorksheetChild(root: OoxmlXmlElement, namespaceUri: string, localName: 'hyperlinks'): OoxmlXmlElement {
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
export function allocateXlsxHyperlinkId(existing: string[]) {
    const ids = new Set(existing);
    let index = 1;
    while (ids.has(`rIdHyperlink${index}`))
        index += 1;
    return `rIdHyperlink${index}`;
}
function sortHyperlinks(container: OoxmlXmlElement, namespaceUri: string): void {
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
function usedRelationshipIds(container: OoxmlXmlElement, spreadsheetNamespace: string, relationshipNamespace: string): ReadonlySet<string> {
    return new Set(childOoxmlElements(container, spreadsheetNamespace, 'hyperlink').flatMap((element) => {
        const id = getOoxmlAttribute(element, relationshipNamespace, 'id');
        return id ? [id] : [];
    }));
}
function removeEmptyRelationshipPart(entries: Map<string, Uint8Array>, sourcePart: string): void {
    const relationshipPart = path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
    if (!entries.has(relationshipPart))
        return;
    const set = readXlsxPackageGraph(entries).relationshipSets.find(({ relationshipPart: candidate }) => candidate === relationshipPart);
    if (set && set.relationships.length === 0)
        entries.delete(relationshipPart);
}
function rangesOverlap(left: ReturnType<typeof parseXlsxCellRangeReference>, right: ReturnType<typeof parseXlsxCellRangeReference>): boolean {
    return left.start.column <= right.end.column && left.end.column >= right.start.column
        && left.start.row <= right.end.row && left.end.row >= right.start.row;
}
