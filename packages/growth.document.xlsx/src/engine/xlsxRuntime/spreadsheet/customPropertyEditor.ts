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
import { isList } from './array.js';
import type { NormalizedCustomPropertyEdit, PlannedCustomProperty, XlsxSetWorksheetCustomPropertiesEdit } from './spreadsheetTypes.js';
import type { OoxmlPackageRelationship, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import type { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { firstOoxmlElement, ooxmlElement, ooxmlName, } from '@mokrew/document/opc/ooxml/xmlAst';
import { decodeXlsxCustomPropertyBase64, } from './customProperty.js';
import { inspectXlsxPackage } from './package.js';
import { deleteOwnedPartGraph } from './workbookEditor.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
export function applyXlsxSetWorksheetCustomPropertiesEdit(entries: Map<string, Uint8Array>, edit: XlsxSetWorksheetCustomPropertiesEdit): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet') {
        throw new Error(`XLSX ${sheet.kind} does not expose worksheet custom properties: ${sheet.name}`);
    }
    const worksheet = parseXlsxWorksheetModel(entries, edit.sheetId);
    const packageModel = readXlsxPackageGraph(entries);
    const worksheetRelationships = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === sheet.partPath)?.relationships ?? [];
    const normalized = normalizeEdit(edit, worksheet.customProperties);
    const incoming = new Map<string,number>();
    for (const { relationships } of packageModel.relationshipSets) {
        for (const relationship of relationships) {
            if (relationship.targetMode !== 'Internal') continue;
            const target = splitTargetSuffix(relationship.resolvedTarget);
            incoming.set(target, (incoming.get(target) ?? 0) + 1);
        }
    }
    const planned = planProperties(entries, normalized, worksheet.customProperties, worksheetRelationships, sheet.partPath, incoming);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = requiredWorksheetRoot(document, inspection.profile.spreadsheetml, sheet.partPath);
    const existingContainer = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'customProperties');
    if (existingContainer)
        root.children.splice(root.children.indexOf(existingContainer), 1);
    if (planned.length > 0) {
        const relationshipPrefix = ensureNamespace(root, 'r', inspection.profile.relationshipAttributes);
        const container = ooxmlElement(ooxmlName(root.name.prefix, 'customProperties', inspection.profile.spreadsheetml));
        container.children = planned.map((property) => ooxmlElement(ooxmlName(container.name.prefix, 'customPr', inspection.profile.spreadsheetml), [
            { name: ooxmlName('', 'name', ''), value: property.name },
            {
                name: ooxmlName(relationshipPrefix, 'id', inspection.profile.relationshipAttributes),
                value: property.relationshipId,
            },
        ]));
        insertWorksheetChild(root, container);
    }
    writeXlsxPartTree(entries, sheet.partPath, document);
    const contentTypeOverrides: Record<string, string> = {};
    for (const property of planned) {
        if (!property.bytes) continue;
        entries.set(property.partPath, new Uint8Array(property.bytes));
        contentTypeOverrides[property.partPath] = property.contentType;
    }
    if (Object.keys(contentTypeOverrides).length > 0) {
        updateOoxmlContentTypes(entries, { overrides: contentTypeOverrides }, xlsxPartDrafts(entries));
    }
    const usedIds = new Set(planned.map(({ relationshipId }) => relationshipId));
    const removeIds = worksheet.customProperties
        .map(({ relationshipId }) => relationshipId)
        .filter((relationshipId) => !usedIds.has(relationshipId));
    const byId = new Map(worksheetRelationships.map((relationship) => [relationship.id, relationship]));
    updateOoxmlRelationships(entries, sheet.partPath, {
        upsert: planned.map((property) => ({
            id: property.relationshipId,
            type: `${inspection.profile.documentRelationships}/customProperty`,
            target: relativeRelationshipTarget(sheet.partPath, property.partPath),
            targetMode: 'Internal' as const,
        })).filter((mutation) => {
            const existing = byId.get(mutation.id);
            return !existing || existing.type !== mutation.type || existing.targetMode !== mutation.targetMode
                || existing.resolvedTarget !== planned.find(({ relationshipId }) => relationshipId === mutation.id)?.partPath;
        }),
        removeIds,
    }, xlsxPartDrafts(entries));
    const retainedTargets = new Set(planned.map(({ partPath }) => partPath));
    for (const partPath of new Set(worksheet.customProperties.map((property) => property.partPath))) {
        if (retainedTargets.has(partPath))
            continue;
        const currentModel = readXlsxPackageGraph(entries);
        const incoming = currentModel.relationshipSets.some((set) => set.relationships.some((relationship) => relationship.targetMode === 'Internal' && splitTargetSuffix(relationship.resolvedTarget) === partPath));
        if (!incoming && entries.has(partPath))
            deleteOwnedPartGraph(entries, currentModel, partPath);
    }
    updateOoxmlContentTypes(entries, { cleanupOrphans: true, cleanupUnusedDefaults: true }, xlsxPartDrafts(entries));
    removeEmptyRelationshipPart(entries, sheet.partPath);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function normalizeEdit(edit: XlsxSetWorksheetCustomPropertiesEdit, existing: ReturnType<typeof parseXlsxWorksheetModel>['customProperties']): readonly NormalizedCustomPropertyEdit[] {
    if (typeof edit.sheetId !== 'string' || !edit.sheetId.trim()) {
        throw new TypeError('XLSX worksheet custom property sheetId must not be empty');
    }
    if (edit.patch === true && edit.properties === null)
        throw new TypeError('XLSX custom property patch requires named properties');
    if (edit.properties === null)
        return Object.freeze([]);
    if (!isList(edit.properties) || edit.properties.length === 0) {
        throw new TypeError('XLSX worksheet custom properties must be a non-empty array or null');
    }
    const names = new Set<string>();
    const previous = new Map(existing.map(property => [property.name, property]));
    const updates = edit.properties.map((property, index) => {
        if (!property || typeof property !== 'object') {
            throw new TypeError(`XLSX custom property ${index} must be an object`);
        }
        if (typeof property.name !== 'string' || !property.name.trim()
            || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/u.test(property.name)) {
            throw new TypeError(`XLSX custom property name is invalid at index ${index}`);
        }
        if (names.has(property.name))
            throw new TypeError(`Duplicate XLSX custom property name: ${property.name}`);
        names.add(property.name);
        const original = edit.patch === true ? previous.get(property.name) : undefined;
        if (edit.patch === true && !original) throw new Error('Unknown XLSX custom property: ' + property.name);
        const contentType = validatedContentType(property.contentType === undefined ? original?.contentType : property.contentType);
        return Object.freeze({
            name: property.name,
            contentType,
            bytes: decodeXlsxCustomPropertyBase64(property.dataBase64, property.name),
        });
    });
    if (edit.patch !== true) return updates;
    const byName = new Map(updates.map(property => [property.name, property]));
    return existing.map(({name}) => byName.get(name) ?? {name, unchanged: true as const});
}
function planProperties(entries: ReadonlyMap<string, Uint8Array>, edits: readonly NormalizedCustomPropertyEdit[], existing: ReturnType<typeof parseXlsxWorksheetModel>['customProperties'], relationships: readonly OoxmlPackageRelationship[], worksheetPart: string, incoming: ReadonlyMap<string, number>): readonly PlannedCustomProperty[] {
    const existingByName = new Map(existing.map((property) => [property.name, property]));
    const usedRelationshipIds = new Set(relationships.map(({ id }) => id));
    const usedPartPaths = new Set(entries.keys());
    return Object.freeze(edits.map((edit) => {
        const previous = existingByName.get(edit.name);
        if (edit.unchanged) {
            if (!previous) throw new Error('Missing XLSX custom property');
            return previous;
        }
        if (previous && previous.contentType === edit.contentType
            && sameBytes(entries.get(previous.partPath), edit.bytes)) {
            return Object.freeze({ ...edit, relationshipId: previous.relationshipId, partPath: previous.partPath });
        }
        const relationshipId = previous?.relationshipId ?? allocateRelationshipId(usedRelationshipIds);
        usedRelationshipIds.add(relationshipId);
        const incomingCount = previous ? incoming.get(previous.partPath) : 0;
        const partPath = previous && incomingCount !== undefined && incomingCount <= 1
            ? previous.partPath
            : allocatePartPath(usedPartPaths, worksheetPart);
        usedPartPaths.add(partPath);
        return Object.freeze({ ...edit, relationshipId, partPath });
    }));
}
function validatedContentType(contentType: string | undefined): string {
    if (typeof contentType !== 'string')
        throw new TypeError('XLSX custom property content type is invalid');
    const value = contentType.trim();
    if (!/^[A-Za-z0-9!#$&^_.+-]+\/[A-Za-z0-9!#$&^_.+-]+(?:\s*;\s*[A-Za-z0-9!#$&^_.+-]+=(?:"[^"]*"|[^\s;]+))*$/u.test(value)) {
        throw new TypeError(`XLSX custom property content type is invalid: ${contentType}`);
    }
    return value;
}
function allocateRelationshipId(used: ReadonlySet<string>): string {
    let index = 1;
    while (used.has(`rIdCustomProperty${index}`))
        index += 1;
    return `rIdCustomProperty${index}`;
}
function allocatePartPath(used: ReadonlySet<string>, worksheetPart: string): string {
    const packageDirectory = path.posix.dirname(path.posix.dirname(worksheetPart));
    let index = 1;
    let candidate = path.posix.join(packageDirectory, 'customProperties', `customProperty${index}.bin`);
    while (used.has(candidate)) {
        index += 1;
        candidate = path.posix.join(packageDirectory, 'customProperties', `customProperty${index}.bin`);
    }
    return candidate;
}
function relativeRelationshipTarget(sourcePart: string, targetPart: string): string {
    const target = path.posix.relative(path.posix.dirname(sourcePart), targetPart);
    if (!target || target.startsWith('/'))
        throw new Error(`Cannot relate XLSX custom property ${sourcePart} to ${targetPart}`);
    return target;
}
function requiredWorksheetRoot(document: ReturnType<typeof parseOoxmlXml>, namespaceUri: string, partPath: string): OoxmlXmlElement {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${partPath}`);
    }
    return itemAt(roots, 0);
}
function insertWorksheetChild(root: OoxmlXmlElement, element: OoxmlXmlElement): void {
    const desired = requireWorksheetChildOrder('customProperties');
    const index = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === root.name.namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desired);
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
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
function splitTargetSuffix(target: string): string {
    const index = target.search(/[?#]/u);
    return index < 0 ? target : target.slice(0, index);
}
function removeEmptyRelationshipPart(entries: Map<string, Uint8Array>, sourcePart: string): void {
    const relationshipPart = path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
    if (!entries.has(relationshipPart))
        return;
    const relationships = readXlsxPackageGraph(entries).relationshipSets.find(({ relationshipPart: candidate }) => candidate === relationshipPart)?.relationships ?? [];
    if (relationships.length === 0)
        entries.delete(relationshipPart);
}
function sameBytes(left: Uint8Array | undefined, right: Uint8Array | undefined): boolean {
    if (left === right)
        return true;
    if (!left || !right || left.byteLength !== right.byteLength)
        return false;
    for (let index = 0; index < left.byteLength; index += 1) {
        if (left[index] !== right[index])
            return false;
    }
    return true;
}
