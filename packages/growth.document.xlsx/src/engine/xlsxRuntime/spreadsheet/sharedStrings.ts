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
  RawSharedStringPart, SharedStringPartModel, XlsxPackageInspection, XlsxSharedStringCellEdit,
  XlsxSharedStringTableModel,
} from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { indexedWorksheet } from './gridSource.js';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, cloneOoxmlNode, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { createXlsxRichStringElement, parseXlsxRichString, validateXlsxRichStringEdit, xlsxRichStringSemanticKey, } from './richText.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxWorksheetTypedCellEdit } from './worksheetGridEditor.js';
const SHARED_STRINGS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml';
const MAX_OFFICE_SHARED_STRING_COUNT = 2_147_483_647;
export function parseXlsxSharedStringTable(entries: OoxmlArchiveEntries): XlsxSharedStringTableModel | undefined {
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.sharedStrings;
    if (!partPath) {
        scanSharedStringReferences(entries, inspection, 0, true);
        return undefined;
    }
    const part = parseSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    const references = scanSharedStringReferences(entries, inspection, part.items.length, true);
    const items = part.items.map((item, index) => Object.freeze({
        id: `shared-string:${index}`,
        index,
        ...item,
        referenceCount: references.counts[index] ?? 0,
    }));
    return Object.freeze({
        partPath,
        ...(part.declaredCount !== undefined ? { declaredCount: part.declaredCount } : {}),
        ...(part.declaredUniqueCount !== undefined ? { declaredUniqueCount: part.declaredUniqueCount } : {}),
        referenceCount: references.total,
        uniqueCount: items.length,
        items: Object.freeze(items),
    });
}
export function countXlsxSharedStrings(entries: OoxmlArchiveEntries, partPath: string | undefined, namespaceUri: string): number {
    return partPath ? parseSharedStringPart(entries, partPath, namespaceUri).items.length : 0;
}
export function applyXlsxSharedStringCellEdit(entries: Map<string, Uint8Array>, edit: XlsxSharedStringCellEdit): readonly string[] {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    validateXlsxRichStringEdit(edit.item);
    const before = snapshotXlsxPartState(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose editable cells: ${sheet.name}`);
    const model = parseXlsxWorksheetModel(entries, edit.sheetId);
    if (edit.scope !== undefined && !['cell','allReferences'].includes(edit.scope))
        throw new TypeError('XLSX shared string scope must be cell or allReferences');
    let inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.sharedStrings ?? createSharedStringPart(entries, inspection);
    inspection = inspectXlsxPackage(entries);
    const raw = rawSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    const parsed = parseSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    const candidate = createXlsxRichStringElement(raw.root.name.prefix, inspection.profile.spreadsheetml, 'si', edit.item);
    const candidateModel = parseXlsxRichString(candidate, inspection.profile.spreadsheetml, 'candidate');
    const candidateKey = xlsxRichStringSemanticKey(candidateModel);
    if (edit.scope === 'allReferences') {
        const address = formatXlsxCellReference(parseXlsxCellReference(edit.cell));
        const prior = model.cells.find(cell => cell.reference === address)?.content;
        if (prior?.kind !== 'sharedString') throw new TypeError('XLSX cell must reference a shared string');
        if (raw.directItems.length !== parsed.items.length)
            throw new Error('XLSX cannot safely replace an MCE-wrapped shared string');
        const original = itemAt(raw.directItems, prior.index);
        if (xlsxRichStringSemanticKey(itemAt(parsed.items, prior.index)) === candidateKey) return Object.freeze([]);
        // Preserve the identity of the si, even if the new text is identical
        // to another entry. Only explicit compaction may renumber indices.
        original.children = candidate.children;
        writeXlsxPartTree(entries, partPath, raw.document);
        return Object.freeze(diffXlsxPartState(before, entries));
    }
    let index = parsed.items.findIndex((item) => xlsxRichStringSemanticKey(item) === candidateKey);
    if (index < 0) {
        index = parsed.items.length;
        insertSharedStringItem(raw.root, candidate, inspection.profile.spreadsheetml);
        setOoxmlAttribute(raw.root, ooxmlName('', 'uniqueCount', ''), String(index + 1));
        writeXlsxPartTree(entries, partPath, raw.document);
    }
    applyXlsxWorksheetTypedCellEdit(entries, {
        sheetId: edit.sheetId,
        cell: edit.cell,
        content: { kind: 'sharedString', index },
    });
    synchronizeSharedStringCounts(entries);
    return Object.freeze(diffXlsxPartState(before, entries));
}
export function compactXlsxSharedStrings(entries: Map<string, Uint8Array>, { createMissing = false } = {}): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.sharedStrings;
    if (!partPath) {
        scanSharedStringReferences(entries, inspection, 0, true);
        // Ordinary grid edits on an imported legacy workbook may compact
        // existing indices, but only an explicit command may add a new part.
        if (!createMissing) return Object.freeze([]);
        createSharedStringPart(entries, inspection);
        return Object.freeze(diffXlsxPartState(before, entries));
    }
    const model = parseXlsxSharedStringTable(entries);
    if (!model) throw new Error('Missing XLSX shared strings');
    const raw = rawSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    if (raw.directItems.length !== model.items.length) {
        throw new Error('XLSX shared string compaction cannot safely rewrite MCE-wrapped string items');
    }
    const allReferences = scanSharedStringReferences(entries, inspection, model.items.length, false);
    const mapping = new Map<number, number>();
    const keyToNewIndex = new Map<string, number>();
    const retainedElements: OoxmlXmlElement[] = [];
    for (const item of model.items) {
        if ((allReferences.counts[item.index] ?? 0) === 0)
            continue;
        const key = xlsxRichStringSemanticKey(item);
        const duplicate = keyToNewIndex.get(key);
        if (duplicate !== undefined) {
            mapping.set(item.index, duplicate);
            continue;
        }
        const newIndex = retainedElements.length;
        keyToNewIndex.set(key, newIndex);
        mapping.set(item.index, newIndex);
        retainedElements.push(cloneOoxmlNode(itemAt(raw.directItems, item.index)));
    }
    rewriteSharedStringCellIndexes(entries, inspection, mapping);
    // CT_Sst permits zero si elements. Keep the workbook's sole shared
    // string table and its relationship even when the last value is cleared.
    replaceDirectSharedStringItems(raw.root, inspection.profile.spreadsheetml, retainedElements);
    setOoxmlAttribute(raw.root, ooxmlName('', 'count', ''), String(allReferences.total));
    setOoxmlAttribute(raw.root, ooxmlName('', 'uniqueCount', ''), String(retainedElements.length));
    writeXlsxPartTree(entries, partPath, raw.document);
    synchronizeSharedStringCounts(entries);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function parseSharedStringPart(entries: OoxmlArchiveEntries, partPath: string, namespaceUri: string): SharedStringPartModel {
    const document = processMarkupCompatibility(readXlsxPartTree(entries, partPath), SUPPORTED_XLSX_NAMESPACES);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'sst') {
        throw new Error(`XLSX shared string table root is invalid: ${partPath}`);
    }
    const standardChildren = childOoxmlElements(root).filter(({ name }) => name.namespaceUri === namespaceUri);
    let sawExtensionList = false;
    let extensionCount = 0;
    const itemElements: OoxmlXmlElement[] = [];
    for (const child of standardChildren) {
        if (child.name.localName === 'si') {
            if (sawExtensionList)
                throw new Error('XLSX shared string item occurs after extLst');
            itemElements.push(child);
        }
        else if (child.name.localName === 'extLst') {
            sawExtensionList = true;
            extensionCount += 1;
            if (extensionCount > 1)
                throw new Error('Duplicate XLSX shared string extLst');
        }
        else {
            throw new Error(`Unsupported XLSX shared string table child: ${child.name.localName}`);
        }
    }
    const declaredCount = optionalStringCount(root, 'count');
    const declaredUniqueCount = optionalStringCount(root, 'uniqueCount');
    return Object.freeze({
        ...(declaredCount !== undefined ? { declaredCount } : {}),
        ...(declaredUniqueCount !== undefined ? { declaredUniqueCount } : {}),
        items: Object.freeze(itemElements.map((item, index) => parseXlsxRichString(item, namespaceUri, `shared-string:${index}`))),
    });
}
function scanSharedStringReferences(entries: OoxmlArchiveEntries, inspection: XlsxPackageInspection, itemCount: number, semantic: boolean): Readonly<{ total: number; counts: readonly number[] }> {
    const counts = Array.from({ length: itemCount }, () => 0);
    let total = 0;
    for (const sheet of inspection.parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        // The flat grid grammar excludes t="s" by construction.
        if (indexedWorksheet(entries, sheet.partPath)) continue;
        const rawDocument = readXlsxPartTree(entries, sheet.partPath);
        const document = semantic
            ? processMarkupCompatibility(rawDocument, SUPPORTED_XLSX_NAMESPACES)
            : rawDocument;
        for (const cell of findOoxmlElements(document, inspection.profile.spreadsheetml, 'c')) {
            if (getOoxmlAttribute(cell, undefined, 't') !== 's')
                continue;
            if (childOoxmlElements(cell, inspection.profile.spreadsheetml, 'f').length > 0) {
                throw new Error(`XLSX shared string cell must not contain a formula in ${sheet.name}`);
            }
            const values = childOoxmlElements(cell, inspection.profile.spreadsheetml, 'v');
            // CT_Cell.v is optional. With no value a styled t="s" cell is
            // blank, not a reference to the first item in the string table.
            if (values.length === 0) continue;
            if (values.length !== 1)
                throw new Error(`XLSX shared string cell must contain exactly one value in ${sheet.name}`);
            const lexical = textOnly(itemAt(values, 0), 'shared string cell value');
            if (!/^\d+$/u.test(lexical))
                throw new Error(`XLSX shared string index is invalid: ${lexical}`);
            const index = Number(lexical);
            if (!Number.isSafeInteger(index) || index < 0 || index >= itemCount) {
                throw new RangeError(`XLSX shared string index is outside the shared string table: ${lexical}`);
            }
            counts[index] = (counts[index] ?? 0) + 1;
            total += 1;
            if (total > MAX_OFFICE_SHARED_STRING_COUNT)
                throw new RangeError('XLSX shared string reference count exceeds Office limits');
        }
    }
    return Object.freeze({ total, counts: Object.freeze(counts) });
}
function createSharedStringPart(entries: Map<string, Uint8Array>, inspection: XlsxPackageInspection): string {
    const partPath = allocateSharedStringPartPath(entries, inspection.parts.workbook);
    writeXlsxTemplatePart(entries, partPath, `<sst xmlns="${inspection.profile.spreadsheetml}" count="0" uniqueCount="0"/>`);
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: SHARED_STRINGS_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    const packageModel = readXlsxPackageGraph(entries);
    const sourceRelationships = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships ?? [];
    updateOoxmlRelationships(entries, inspection.parts.workbook, {
        upsert: [{
                id: allocateRelationshipId(sourceRelationships.map(({ id }) => id), 'rSharedStrings'),
                type: `${inspection.profile.documentRelationships}/sharedStrings`,
                target: path.posix.relative(path.posix.dirname(inspection.parts.workbook), partPath),
                targetMode: 'Internal',
            }],
    }, xlsxPartDrafts(entries));
    return partPath;
}
// Source edits may drop references without changing the stored string table.
// Leave optional counts absent on files that do not declare them.
export function syncDeclaredSharedStringCount(entries: Map<string, Uint8Array>) {
    const strings = parseXlsxSharedStringTable(entries);
    if (strings?.declaredCount === undefined || strings.declaredCount === strings.referenceCount) return;
    synchronizeSharedStringCounts(entries, strings.items);
    return strings.partPath;
}
export function synchronizeSharedStringCounts(entries: Map<string, Uint8Array>, items?: readonly {referenceCount: number}[]): void {
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.sharedStrings;
    if (!partPath)
        return;
    const strings = items ?? parseXlsxSharedStringTable(entries)?.items;
    if (!strings) throw new Error('Missing XLSX shared strings');
    const count = strings.reduce((total, item) => total + item.referenceCount, 0);
    const raw = rawSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    if (getOoxmlAttribute(raw.root, undefined, 'count') === String(count)
        && getOoxmlAttribute(raw.root, undefined, 'uniqueCount') === String(strings.length)) return;
    setOoxmlAttribute(raw.root, ooxmlName('', 'count', ''), String(count));
    setOoxmlAttribute(raw.root, ooxmlName('', 'uniqueCount', ''), String(strings.length));
    writeXlsxPartTree(entries, partPath, raw.document);
}
function rewriteSharedStringCellIndexes(entries: Map<string, Uint8Array>, inspection: XlsxPackageInspection, mapping: ReadonlyMap<number, number>): void {
    for (const sheet of inspection.parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        let changed = false;
        for (const cell of findOoxmlElements(document, inspection.profile.spreadsheetml, 'c')) {
            if (getOoxmlAttribute(cell, undefined, 't') !== 's')
                continue;
            const value = firstOoxmlElement(cell, inspection.profile.spreadsheetml, 'v');
            if (!value) continue;
            const oldIndex = Number(textOnly(value, 'shared string cell value'));
            const newIndex = mapping.get(oldIndex);
            if (newIndex === undefined)
                throw new Error(`XLSX shared string index ${oldIndex} was removed while still referenced`);
            if (newIndex === oldIndex)
                continue;
            value.children = [{ kind: 'text', value: String(newIndex) }];
            changed = true;
        }
        if (changed)
            writeXlsxPartTree(entries, sheet.partPath, document);
    }
}
function rawSharedStringPart(entries: OoxmlArchiveEntries, partPath: string, namespaceUri: string): RawSharedStringPart {
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'sst') {
        throw new Error(`XLSX shared string table root is invalid: ${partPath}`);
    }
    return Object.freeze({
        document,
        root,
        directItems: Object.freeze(childOoxmlElements(root, namespaceUri, 'si')),
    });
}
function insertSharedStringItem(root: OoxmlXmlElement, item: OoxmlXmlElement, namespaceUri: string): void {
    const extensionIndex = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && node.name.localName === 'extLst');
    root.children.splice(extensionIndex < 0 ? root.children.length : extensionIndex, 0, item);
}
function replaceDirectSharedStringItems(root: OoxmlXmlElement, namespaceUri: string, items: readonly OoxmlXmlElement[]): void {
    const firstItemIndex = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && node.name.localName === 'si');
    root.children = root.children.filter((node) => !(node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && node.name.localName === 'si'));
    let insertion = firstItemIndex;
    if (insertion < 0)
        insertion = root.children.findIndex((node) => node.kind === 'element'
            && node.name.namespaceUri === namespaceUri && node.name.localName === 'extLst');
    if (insertion < 0)
        insertion = root.children.length;
    root.children.splice(insertion, 0, ...items);
}
function optionalStringCount(element: OoxmlXmlElement, name: string) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX shared string ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF) {
        throw new RangeError(`XLSX shared string ${name} exceeds unsignedInt: ${raw}`);
    }
    return value;
}
function textOnly(element: OoxmlXmlElement, label: string): string {
    if (childOoxmlElements(element).length > 0)
        throw new Error(`XLSX ${label} must contain text only`);
    return element.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('');
}
function allocateSharedStringPartPath(entries: OoxmlArchiveEntries, workbookPart: string): string {
    const directory = path.posix.dirname(workbookPart);
    for (let suffix = 0; suffix < 1_000_000; suffix += 1) {
        const fileName = suffix === 0 ? 'sharedStrings.xml' : `sharedStrings${suffix}.xml`;
        const candidate = path.posix.join(directory, fileName);
        if (!entries.has(candidate))
            return candidate;
    }
    throw new Error('Unable to allocate an XLSX shared string part path');
}
function allocateRelationshipId(existingIds: readonly string[], base: string): string {
    const existing = new Set(existingIds);
    if (!existing.has(base))
        return base;
    for (let suffix = 1; suffix < 1_000_000; suffix += 1) {
        const candidate = `${base}${suffix}`;
        if (!existing.has(candidate))
            return candidate;
    }
    throw new Error('Unable to allocate an XLSX shared string relationship id');
}
