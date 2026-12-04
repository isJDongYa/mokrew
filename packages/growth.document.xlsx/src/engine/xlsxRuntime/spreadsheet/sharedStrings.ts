// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/sharedStrings.mjs
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, cloneOoxmlNode, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { createXlsxRichStringElement, parseXlsxRichString, validateXlsxRichStringEdit, xlsxRichStringSemanticKey, } from './richText.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxWorksheetTypedCellEdit } from './worksheetGridEditor.js';
const SHARED_STRINGS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml';
const MAX_OFFICE_SHARED_STRING_COUNT = 2_147_483_647;
export function parseXlsxSharedStringTable(entries) {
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
export function countXlsxSharedStrings(entries, partPath, namespaceUri) {
    return partPath ? parseSharedStringPart(entries, partPath, namespaceUri).items.length : 0;
}
export function applyXlsxSharedStringCellEdit(entries, edit) {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    validateXlsxRichStringEdit(edit.item);
    const before = new Map(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose editable cells: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    let inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.sharedStrings ?? createSharedStringPart(entries, inspection);
    inspection = inspectXlsxPackage(entries);
    const raw = rawSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    const parsed = parseSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    const candidate = createXlsxRichStringElement(raw.root.name.prefix, inspection.profile.spreadsheetml, 'si', edit.item);
    const candidateModel = parseXlsxRichString(candidate, inspection.profile.spreadsheetml, 'candidate');
    const candidateKey = xlsxRichStringSemanticKey(candidateModel);
    let index = parsed.items.findIndex((item) => xlsxRichStringSemanticKey(item) === candidateKey);
    if (index < 0) {
        index = parsed.items.length;
        insertSharedStringItem(raw.root, candidate, inspection.profile.spreadsheetml);
        setOoxmlAttribute(raw.root, ooxmlName('', 'uniqueCount', ''), String(index + 1));
        writeArchiveText(entries, partPath, serializeOoxmlXml(raw.document));
    }
    applyXlsxWorksheetTypedCellEdit(entries, {
        sheetId: edit.sheetId,
        cell: edit.cell,
        content: { kind: 'sharedString', index },
    });
    synchronizeSharedStringCounts(entries);
    return Object.freeze(changedArchiveParts(before, entries));
}
export function compactXlsxSharedStrings(entries) {
    const before = new Map(entries);
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.sharedStrings;
    if (!partPath) {
        scanSharedStringReferences(entries, inspection, 0, true);
        return Object.freeze([]);
    }
    const model = parseXlsxSharedStringTable(entries);
    const raw = rawSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    if (raw.directItems.length !== model.items.length) {
        throw new Error('XLSX shared string compaction cannot safely rewrite MCE-wrapped string items');
    }
    const allReferences = scanSharedStringReferences(entries, inspection, model.items.length, false);
    const mapping = new Map();
    const keyToNewIndex = new Map();
    const retainedElements = [];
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
        retainedElements.push(cloneOoxmlNode(raw.directItems[item.index]));
    }
    rewriteSharedStringCellIndexes(entries, inspection, mapping);
    if (retainedElements.length === 0 && canDeleteSharedStringPart(entries, partPath, raw.root, inspection.profile.spreadsheetml)) {
        deleteSharedStringPart(entries, inspection, partPath);
        return Object.freeze(changedArchiveParts(before, entries));
    }
    replaceDirectSharedStringItems(raw.root, inspection.profile.spreadsheetml, retainedElements);
    setOoxmlAttribute(raw.root, ooxmlName('', 'count', ''), String(allReferences.total));
    setOoxmlAttribute(raw.root, ooxmlName('', 'uniqueCount', ''), String(retainedElements.length));
    writeArchiveText(entries, partPath, serializeOoxmlXml(raw.document));
    synchronizeSharedStringCounts(entries);
    return Object.freeze(changedArchiveParts(before, entries));
}
function parseSharedStringPart(entries, partPath, namespaceUri) {
    const document = processMarkupCompatibility(parseOoxmlXml(readArchiveText(entries, partPath), partPath), SUPPORTED_XLSX_NAMESPACES);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'sst') {
        throw new Error(`XLSX shared string table root is invalid: ${partPath}`);
    }
    const standardChildren = childOoxmlElements(root).filter(({ name }) => name.namespaceUri === namespaceUri);
    let sawExtensionList = false;
    let extensionCount = 0;
    const itemElements = [];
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
    const declaredCount = optionalOfficeCount(root, 'count');
    const declaredUniqueCount = optionalOfficeCount(root, 'uniqueCount');
    return Object.freeze({
        ...(declaredCount !== undefined ? { declaredCount } : {}),
        ...(declaredUniqueCount !== undefined ? { declaredUniqueCount } : {}),
        items: Object.freeze(itemElements.map((item, index) => parseXlsxRichString(item, namespaceUri, `shared-string:${index}`))),
    });
}
function scanSharedStringReferences(entries, inspection, itemCount, semantic) {
    const counts = Array.from({ length: itemCount }, () => 0);
    let total = 0;
    for (const sheet of inspection.parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const rawDocument = parseOoxmlXml(readArchiveText(entries, sheet.partPath), sheet.partPath);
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
            if (values.length !== 1)
                throw new Error(`XLSX shared string cell must contain exactly one value in ${sheet.name}`);
            const lexical = textOnly(values[0], 'shared string cell value');
            if (!/^\d+$/u.test(lexical))
                throw new Error(`XLSX shared string index is invalid: ${lexical}`);
            const index = Number(lexical);
            if (!Number.isSafeInteger(index) || index < 0 || index >= itemCount) {
                throw new RangeError(`XLSX shared string index is outside the shared string table: ${lexical}`);
            }
            counts[index] += 1;
            total += 1;
            if (total > MAX_OFFICE_SHARED_STRING_COUNT)
                throw new RangeError('XLSX shared string reference count exceeds Office limits');
        }
    }
    return Object.freeze({ total, counts: Object.freeze(counts) });
}
function createSharedStringPart(entries, inspection) {
    const partPath = allocateSharedStringPartPath(entries, inspection.parts.workbook);
    writeArchiveText(entries, partPath, `<sst xmlns="${inspection.profile.spreadsheetml}" count="0" uniqueCount="0"/>`);
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: SHARED_STRINGS_CONTENT_TYPE } });
    const packageModel = parseOoxmlPackageModel(entries);
    const sourceRelationships = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships ?? [];
    updateOoxmlRelationships(entries, inspection.parts.workbook, {
        upsert: [{
                id: allocateRelationshipId(sourceRelationships.map(({ id }) => id), 'rSharedStrings'),
                type: `${inspection.profile.documentRelationships}/sharedStrings`,
                target: path.posix.relative(path.posix.dirname(inspection.parts.workbook), partPath),
                targetMode: 'Internal',
            }],
    });
    return partPath;
}
function synchronizeSharedStringCounts(entries) {
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.sharedStrings;
    if (!partPath)
        return;
    const part = parseSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    const references = scanSharedStringReferences(entries, inspection, part.items.length, true);
    const raw = rawSharedStringPart(entries, partPath, inspection.profile.spreadsheetml);
    setOoxmlAttribute(raw.root, ooxmlName('', 'count', ''), String(references.total));
    setOoxmlAttribute(raw.root, ooxmlName('', 'uniqueCount', ''), String(part.items.length));
    const serialized = serializeOoxmlXml(raw.document);
    if (serialized !== raw.source)
        writeArchiveText(entries, partPath, serialized);
}
function rewriteSharedStringCellIndexes(entries, inspection, mapping) {
    for (const sheet of inspection.parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const source = readArchiveText(entries, sheet.partPath);
        const document = parseOoxmlXml(source, sheet.partPath);
        let changed = false;
        for (const cell of findOoxmlElements(document, inspection.profile.spreadsheetml, 'c')) {
            if (getOoxmlAttribute(cell, undefined, 't') !== 's')
                continue;
            const value = firstOoxmlElement(cell, inspection.profile.spreadsheetml, 'v');
            if (!value)
                throw new Error(`XLSX shared string cell value is missing in ${sheet.name}`);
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
            writeArchiveText(entries, sheet.partPath, serializeOoxmlXml(document));
    }
}
function deleteSharedStringPart(entries, inspection, partPath) {
    const packageModel = parseOoxmlPackageModel(entries);
    const relationship = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === inspection.parts.workbook)?.relationships
        .find(({ type }) => type === `${inspection.profile.documentRelationships}/sharedStrings`);
    if (!relationship)
        throw new Error('XLSX shared string relationship is missing during deletion');
    updateOoxmlRelationships(entries, inspection.parts.workbook, { removeIds: [relationship.id] });
    entries.delete(partPath);
    const relationshipPart = relationshipPartForSource(partPath);
    const relationshipSet = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === partPath);
    if (relationshipSet && relationshipSet.relationships.length === 0)
        entries.delete(relationshipPart);
    updateOoxmlContentTypes(entries, {
        overrides: { [partPath]: null },
        cleanupOrphans: true,
        cleanupUnusedDefaults: true,
    });
}
function canDeleteSharedStringPart(entries, partPath, root, namespaceUri) {
    if (childOoxmlElements(root).some(({ name }) => name.namespaceUri !== namespaceUri || name.localName !== 'si'))
        return false;
    const packageModel = parseOoxmlPackageModel(entries);
    const relationshipSet = packageModel.relationshipSets.find(({ sourcePart }) => sourcePart === partPath);
    return !relationshipSet || relationshipSet.relationships.length === 0;
}
function rawSharedStringPart(entries, partPath, namespaceUri) {
    const source = readArchiveText(entries, partPath);
    const document = parseOoxmlXml(source, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'sst') {
        throw new Error(`XLSX shared string table root is invalid: ${partPath}`);
    }
    return Object.freeze({
        source,
        document,
        root,
        directItems: Object.freeze(childOoxmlElements(root, namespaceUri, 'si')),
    });
}
function insertSharedStringItem(root, item, namespaceUri) {
    const extensionIndex = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && node.name.localName === 'extLst');
    root.children.splice(extensionIndex < 0 ? root.children.length : extensionIndex, 0, item);
}
function replaceDirectSharedStringItems(root, namespaceUri, items) {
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
function optionalOfficeCount(element, name) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX shared string ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > MAX_OFFICE_SHARED_STRING_COUNT) {
        throw new RangeError(`XLSX shared string ${name} exceeds Office limits: ${raw}`);
    }
    return value;
}
function textOnly(element, label) {
    if (childOoxmlElements(element).length > 0)
        throw new Error(`XLSX ${label} must contain text only`);
    return element.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('');
}
function allocateSharedStringPartPath(entries, workbookPart) {
    const directory = path.posix.dirname(workbookPart);
    for (let suffix = 0; suffix < 1_000_000; suffix += 1) {
        const fileName = suffix === 0 ? 'sharedStrings.xml' : `sharedStrings${suffix}.xml`;
        const candidate = path.posix.join(directory, fileName);
        if (!entries.has(candidate))
            return candidate;
    }
    throw new Error('Unable to allocate an XLSX shared string part path');
}
function allocateRelationshipId(existingIds, base) {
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
function relationshipPartForSource(sourcePart) {
    return path.posix.join(path.posix.dirname(sourcePart), '_rels', `${path.posix.basename(sourcePart)}.rels`);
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
    for (let index = 0; index < left.byteLength; index += 1) {
        if (left[index] !== right[index])
            return false;
    }
    return true;
}
