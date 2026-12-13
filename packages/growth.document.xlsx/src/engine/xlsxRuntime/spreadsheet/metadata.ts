// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/metadata.mjs
import { inspectXlsxPartTree, readXlsxPackageGraph, xlsxXmlPartReader } from '../opc/partTrees.js';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, parseOoxmlXml, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
export const XLSX_RICH_VALUE_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
export const XLSX_RICH_VALUE_SUPPORT_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
export const XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons';
export const XLSX_RICH_VALUE_METADATA_NAME = 'XLRICHVALUE';
export const XLSX_RICH_VALUE_METADATA_EXTENSION = '{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}';
export const XLSX_RICH_VALUE_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue';
export const XLSX_RICH_VALUE_STRUCTURE_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure';
export const XLSX_RICH_VALUE_TYPES_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes';
export const XLSX_RICH_ARRAY_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/06/relationships/rdArray';
export const XLSX_SUPPORTING_PROPERTY_BAG_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/06/relationships/rdSupportingPropertyBag';
export const XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/06/relationships/rdSupportingPropertyBagStructure';
export const XLSX_RICH_VALUE_CONTENT_TYPE = 'application/vnd.ms-excel.rdRichValue+xml';
export const XLSX_RICH_VALUE_STRUCTURE_CONTENT_TYPE = 'application/vnd.ms-excel.rdRichValueStructure+xml';
export const XLSX_RICH_VALUE_TYPES_CONTENT_TYPE = 'application/vnd.ms-excel.rdRichValuetypes+xml';
export const XLSX_RICH_ARRAY_CONTENT_TYPE = 'application/vnd.ms-excel.rdArray+xml';
export const XLSX_SUPPORTING_PROPERTY_BAG_CONTENT_TYPE = 'application/vnd.ms-excel.rdSupportingPropertyBag+xml';
export const XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_CONTENT_TYPE = 'application/vnd.ms-excel.rdSupportingPropertyBagStructure+xml';
export const RICH_RELATIONS_TYPE = 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel';
export const RICH_RELATIONS_CONTENT = 'application/vnd.ms-excel.richvaluerel+xml';
export const RICH_RELATIONS_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel';
const metadataIndexBases = new WeakMap();

export function setXlsxMetadataIndexBaseHint(entries, indexBase) {
    if (indexBase === undefined) metadataIndexBases.delete(entries);
    else metadataIndexBases.set(entries, indexBase);
}

/** Parses the ISO metadata part and the complete core MS-XLSX rich-value relationship chain. */
export function parseXlsxMetadataModel(entries) {
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.metadata;
    if (!partPath)
        return undefined;
    const root = parseRoot(entries, partPath, inspection.profile.spreadsheetml, 'metadata');
    const typeContainer = directSingle(root, inspection.profile.spreadsheetml, 'metadataTypes');
    const typeElements = typeContainer
        ? childOoxmlElements(typeContainer, inspection.profile.spreadsheetml, 'metadataType')
        : [];
    if (typeContainer)
        assertCount(typeContainer, typeElements.length, 'metadataTypes');
    const types = typeElements.map(parseMetadataType);
    const typeNames = new Set();
    for (const type of types) {
        if (typeNames.has(type.name))
            throw new Error(`XLSX metadata type name is duplicated: ${type.name}`);
        typeNames.add(type.name);
    }
    const futureMetadata = childOoxmlElements(root, inspection.profile.spreadsheetml, 'futureMetadata')
        .map((element) => parseFutureMetadata(element, inspection.profile.spreadsheetml));
    if (new Set(futureMetadata.map(({ name }) => name)).size !== futureMetadata.length)
        throw new Error('XLSX future metadata type is duplicated');
    const indexBase = metadataIndexBases.get(entries) ?? xlsxWorksheetMetadataIndexBase(entries, inspection);
    const cellMetadata = parseMetadataBlocks(directSingle(root, inspection.profile.spreadsheetml, 'cellMetadata'), inspection.profile.spreadsheetml, types, 'cellMetadata', indexBase);
    const valueMetadata = parseMetadataBlocks(directSingle(root, inspection.profile.spreadsheetml, 'valueMetadata'), inspection.profile.spreadsheetml, types, 'valueMetadata', indexBase);
    validateMetadataBlockKinds(cellMetadata, true, 'cellMetadata');
    validateMetadataBlockKinds(valueMetadata, false, 'valueMetadata');
    const packageModel = readXlsxPackageGraph(entries);
    const richValues = parseRichValueCatalog(entries, packageModel, partPath, inspection.parts.workbook);
    const model = Object.freeze({
        partPath,
        indexBase,
        types: Object.freeze(types),
        futureMetadata: Object.freeze(futureMetadata),
        cellMetadata: Object.freeze(cellMetadata),
        valueMetadata: Object.freeze(valueMetadata),
        ...(richValues ? { richValues } : {}),
    });
    validateMetadataRecordValues(model);
    return model;
}
export function resolveXlsxCellMetadata(metadata, cellMetadataIndex, valueMetadataIndex) {
    if (cellMetadataIndex === undefined && valueMetadataIndex === undefined)
        return undefined;
    if (!metadata)
        throw new Error('XLSX cell references metadata but the workbook has no metadata part');
    const cell = xlsxMetadataBlock(metadata.cellMetadata, cellMetadataIndex);
    const value = xlsxMetadataBlock(metadata.valueMetadata, valueMetadataIndex);
    if (cellMetadataIndex !== undefined && !cell)
        throw new Error(`XLSX cell metadata index is out of range: ${cellMetadataIndex}`);
    if (valueMetadataIndex !== undefined && !value)
        throw new Error(`XLSX value metadata index is out of range: ${valueMetadataIndex}`);
    const richRecord = value?.records.find(({ type }) => type.name === XLSX_RICH_VALUE_METADATA_NAME);
    const richValue = richRecord === undefined ? undefined : metadata.richValues?.values[xlsxRichValueIndex(metadata, richRecord)];
    if (richRecord && !richValue)
        throw new Error(`XLSX rich value metadata index is out of range: ${richRecord.valueIndex}`);
    return Object.freeze({
        ...(cell ? { cell } : {}),
        ...(value ? { value } : {}),
        ...(richValue ? { richValue } : {}),
    });
}
// MS-XLSX 2.3.6.1.3.6. The legacy cache is also used for genuine
// #VALUE! errors. Decode only a resolved, typed and unambiguous _error
// binding. WPS may replace the field key with propagated=true on an IF.
export function resolveFieldError(content, metadata) {
    const rich = metadata?.richValue;
    if (content?.kind !== 'error' || content.code !== '#VALUE!' || rich?.type !== '_error') return content;
    const typed = (key, type) => {
        const matches = rich.entries.filter(e => e.key === key);
        return matches.length === 1 && matches[0].valueType === type ? matches[0].value : undefined;
    };
    if (typed('errorType', 'integer') !== 12) return content;
    const propagated = typed('propagated', 'boolean') === true;
    if (!propagated && typeof typed('field', 'string') !== 'string') return content;
    return Object.freeze({kind:'error', code:'#FIELD!', fallbackCode:content.code, errorType:12, propagated});
}

export function xlsxMetadataBlock(blocks, index) {
    return index === undefined ? undefined : blocks[index - (blocks[0]?.blockIndex ?? 1)];
}

export function xlsxRichValueIndex(metadata, record) {
    const future = metadata.futureMetadata.find(({ name }) => name === XLSX_RICH_VALUE_METADATA_NAME);
    // Early mokrew packages wrote the rich record ordinal directly and never included futureMetadata.
    if (!future) return record.valueIndex;
    const block = future.blocks[record.valueIndex];
    if (!block) throw new Error(`XLSX future rich value metadata index is out of range: ${record.valueIndex}`);
    return block.richValueIndex;
}

export function xlsxWorksheetMetadataIndexBase(entries, inspection) {
    const { spreadsheetml, conformance } = inspection.profile;
    for (const sheet of inspection.parts.sheets) {
        if (sheet.kind !== 'worksheet') continue;
        const authored = entries[xlsxXmlPartReader]?.(sheet.partPath);
        const xml = authored ? undefined : readArchiveText(entries, sheet.partPath);
        if (xml !== undefined && !/\b(?:cm|vm)\s*=\s*(['"])0+\1/u.test(xml)) continue;
        const cells = findOoxmlElements(authored ?? parseOoxmlXml(xml, sheet.partPath), spreadsheetml, 'c');
        if (cells.some(cell => ['cm', 'vm'].some(attribute => /^0+$/u.test(getOoxmlAttribute(cell, undefined, attribute) ?? '')))) return 0;
    }
    // ISO uses a zero-based ordinal. Excel writes one-based indexes in Transitional workbooks.
    return conformance === 'strict' ? 0 : 1;
}

function parseMetadataType(element, zeroIndex) {
    const name = requiredString(element, 'name', 'metadata type name');
    const minSupportedVersion = requiredUnsigned(element, 'minSupportedVersion', 'metadata minSupportedVersion');
    const behaviors = Object.freeze({
        ghostRow: booleanAttribute(element, 'ghostRow', false),
        ghostColumn: booleanAttribute(element, 'ghostCol', false),
        edit: booleanAttribute(element, 'edit', false),
        delete: booleanAttribute(element, 'delete', false),
        copy: booleanAttribute(element, 'copy', false),
        pasteAll: booleanAttribute(element, 'pasteAll', false),
        pasteFormulas: booleanAttribute(element, 'pasteFormulas', false),
        pasteValues: booleanAttribute(element, 'pasteValues', false),
        pasteFormats: booleanAttribute(element, 'pasteFormats', false),
        pasteComments: booleanAttribute(element, 'pasteComments', false),
        pasteDataValidation: booleanAttribute(element, 'pasteDataValidation', false),
        pasteBorders: booleanAttribute(element, 'pasteBorders', false),
        pasteColumnWidths: booleanAttribute(element, 'pasteColWidths', false),
        pasteNumberFormats: booleanAttribute(element, 'pasteNumberFormats', false),
        merge: booleanAttribute(element, 'merge', false),
        splitFirst: booleanAttribute(element, 'splitFirst', false),
        splitAll: booleanAttribute(element, 'splitAll', false),
        rowColumnShift: booleanAttribute(element, 'rowColShift', false),
        clearAll: booleanAttribute(element, 'clearAll', false),
        clearFormats: booleanAttribute(element, 'clearFormats', false),
        clearContents: booleanAttribute(element, 'clearContents', false),
        clearComments: booleanAttribute(element, 'clearComments', false),
        assign: booleanAttribute(element, 'assign', false),
        coerce: booleanAttribute(element, 'coerce', false),
        adjust: booleanAttribute(element, 'adjust', false),
        cellMetadata: booleanAttribute(element, 'cellMeta', false),
    });
    if (behaviors.delete !== behaviors.clearContents) {
        throw new Error(`XLSX metadata type ${name} delete and clearContents behaviors must be equal`);
    }
    const pasteBehavior = [
        behaviors.pasteAll, behaviors.pasteFormulas, behaviors.pasteValues, behaviors.pasteFormats,
        behaviors.pasteComments, behaviors.pasteDataValidation, behaviors.pasteBorders,
        behaviors.pasteColumnWidths, behaviors.pasteNumberFormats,
    ].some(Boolean);
    if (pasteBehavior && !behaviors.copy) {
        throw new Error(`XLSX metadata type ${name} copy behavior must be true when a paste behavior is true`);
    }
    return Object.freeze({
        index: zeroIndex + 1,
        name,
        minSupportedVersion,
        behaviors,
    });
}
function parseFutureMetadata(element, namespaceUri) {
    const name = requiredString(element, 'name', 'future metadata name');
    const blocks = childOoxmlElements(element, namespaceUri, 'bk').map((block, index) => {
        const richValueIndex = name === XLSX_RICH_VALUE_METADATA_NAME ? parseRichValueMetadataBlock(block, namespaceUri, index) : undefined;
        return Object.freeze({
            index,
            childElementNames: Object.freeze(childOoxmlElements(block).map(({ name: childName }) => childName.qualifiedName)),
            ...(richValueIndex === undefined ? {} : { richValueIndex }),
        });
    });
    assertCount(element, blocks.length, `futureMetadata ${name}`);
    return Object.freeze({ name, blocks: Object.freeze(blocks) });
}
function parseRichValueMetadataBlock(block, namespaceUri, index) {
    const list = directSingle(block, namespaceUri, 'extLst');
    const extensions = list ? childOoxmlElements(list, namespaceUri, 'ext').filter(extension =>
        getOoxmlAttribute(extension, undefined, 'uri')?.toUpperCase() === XLSX_RICH_VALUE_METADATA_EXTENSION) : [];
    const rvb = extensions.length === 1 ? childOoxmlElements(extensions[0], XLSX_RICH_VALUE_NAMESPACE, 'rvb') : [];
    if (rvb.length !== 1) throw new Error(`XLSX XLRICHVALUE future block ${index} requires one rich value binding`);
    return requiredUnsigned(rvb[0], 'i', 'rich value binding index');
}
function parseMetadataBlocks(container, namespaceUri, types, label, indexBase) {
    if (!container)
        return Object.freeze([]);
    const blocks = childOoxmlElements(container, namespaceUri, 'bk').map((block, index) => {
        const records = childOoxmlElements(block, namespaceUri, 'rc').map((record) => {
            const typeIndex = requiredUnsigned(record, 't', `${label} record type`);
            const valueIndex = requiredUnsigned(record, 'v', `${label} record value`);
            const type = types[typeIndex - 1];
            if (!type)
                throw new Error(`XLSX ${label} metadata type index is out of range: ${typeIndex}`);
            return Object.freeze({ typeIndex, valueIndex, type });
        });
        if (records.length === 0)
            throw new Error(`XLSX ${label} block ${index + 1} has no metadata records`);
        return Object.freeze({ blockIndex: index + indexBase, records: Object.freeze(records) });
    });
    assertCount(container, blocks.length, label);
    return Object.freeze(blocks);
}
function validateMetadataBlockKinds(blocks, expectedCellMetadata, label) {
    for (const block of blocks) {
        const typeIndexes = new Set();
        for (const record of block.records) {
            if (record.type.behaviors.cellMetadata !== expectedCellMetadata) {
                throw new Error(`XLSX ${label} block ${block.blockIndex} references ${expectedCellMetadata ? 'value' : 'cell'} metadata type ${record.type.name}`);
            }
            if (typeIndexes.has(record.typeIndex)) {
                throw new Error(`XLSX ${label} block ${block.blockIndex} duplicates metadata type ${record.type.name}`);
            }
            typeIndexes.add(record.typeIndex);
        }
    }
}
function parseRichValueCatalog(entries, packageModel, metadataPart, workbookPart) {
    const fromSource = (source, type, label) => {
        const primary = optionalSingleRelationship(packageModel, source, type, label);
        const alternate = optionalSingleRelationship(packageModel, workbookPart, type, label);
        if (primary && alternate && primary.resolvedTarget !== alternate.resolvedTarget) {
            throw new Error(`XLSX ${label} has ambiguous workbook and resource relationships`);
        }
        return primary ?? alternate;
    };
    const dataRelationship = fromSource(metadataPart, XLSX_RICH_VALUE_RELATIONSHIP, 'rich value data');
    if (!dataRelationship)
        return undefined;
    const dataPart = requiredRelatedPart(entries, packageModel, dataRelationship, XLSX_RICH_VALUE_CONTENT_TYPE, 'rich value data');
    const structureRelationship = fromSource(dataPart, XLSX_RICH_VALUE_STRUCTURE_RELATIONSHIP, 'rich value structure');
    if (!structureRelationship) throw new Error('XLSX rich value structure relationship is missing');
    const structurePart = requiredRelatedPart(entries, packageModel, structureRelationship, XLSX_RICH_VALUE_STRUCTURE_CONTENT_TYPE, 'rich value structure');
    const typesRelationship = fromSource(structurePart, XLSX_RICH_VALUE_TYPES_RELATIONSHIP, 'rich value types');
    const typesPart = typesRelationship
        ? requiredRelatedPart(entries, packageModel, typesRelationship, XLSX_RICH_VALUE_TYPES_CONTENT_TYPE, 'rich value types')
        : undefined;
    const arraysRelationship = optionalSingleRelationship(packageModel, dataPart, XLSX_RICH_ARRAY_RELATIONSHIP, 'rich value array');
    const arraysPart = arraysRelationship
        ? requiredRelatedPart(entries, packageModel, arraysRelationship, XLSX_RICH_ARRAY_CONTENT_TYPE, 'rich value array')
        : undefined;
    const bagsRelationship = optionalSingleRelationship(packageModel, dataPart, XLSX_SUPPORTING_PROPERTY_BAG_RELATIONSHIP, 'supporting property bag');
    const bagsPart = bagsRelationship
        ? requiredRelatedPart(entries, packageModel, bagsRelationship, XLSX_SUPPORTING_PROPERTY_BAG_CONTENT_TYPE, 'supporting property bag')
        : undefined;
    const bagStructuresRelationship = bagsPart
        ? requiredSingleRelationship(packageModel, bagsPart, XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_RELATIONSHIP, 'supporting property bag structure')
        : undefined;
    const bagStructuresPart = bagStructuresRelationship
        ? requiredRelatedPart(entries, packageModel, bagStructuresRelationship, XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_CONTENT_TYPE, 'supporting property bag structure')
        : undefined;
    const structures = parseRichValueStructures(entries, structurePart);
    const typeFlags = typesPart ? parseRichValueTypeFlags(entries, typesPart) : emptyTypeFlags();
    const arrays = arraysPart ? parseRichArrays(entries, arraysPart) : [];
    const supportingPropertyBagStructures = bagStructuresPart
        ? parseSupportingPropertyBagStructures(entries, bagStructuresPart)
        : [];
    const bagData = bagsPart
        ? parseSupportingPropertyBags(entries, bagsPart, supportingPropertyBagStructures)
        : Object.freeze({ arrays: Object.freeze([]), bags: Object.freeze([]) });
    const locator = fromSource(dataPart, RICH_RELATIONS_TYPE, 'rich value relations');
    const relationsPart = locator ? requiredRelatedPart(entries, packageModel, locator, RICH_RELATIONS_CONTENT, 'rich value relations') : undefined;
    const localImages = relationsPart ? readLocalImageRelationships(entries,packageModel,relationsPart) : [];
    const values = parseRichValues(entries, dataPart, structures, typeFlags).map(value => {
        if (value.type !== '_localImage') return value;
        const reference = value.entries.find(entry => entry.key === '_rvRel:LocalImageIdentifier');
        const image = reference?.valueType === 'integer' ? localImages[reference.value] : undefined;
        const description = value.entries.find(entry => entry.key === 'Text' && entry.valueType === 'string')?.value;
        return image ? Object.freeze({ ...value, localImage:Object.freeze({ ...image, ...(description ? {alt:description} : {}) }) }) : value;
    });
    validateRichValueReferences(values, arrays, bagData.bags);
    return Object.freeze({
        parts: Object.freeze({
            data: dataPart,
            structure: structurePart,
            ...(relationsPart ? { relations: relationsPart } : {}),
            ...(typesPart ? { types: typesPart } : {}),
            ...(arraysPart ? { arrays: arraysPart } : {}),
            ...(bagsPart ? { supportingPropertyBags: bagsPart } : {}),
            ...(bagStructuresPart ? { supportingPropertyBagStructures: bagStructuresPart } : {}),
        }),
        structures: Object.freeze(structures),
        values: Object.freeze(values),
        arrays: Object.freeze(arrays),
        supportingPropertyBagStructures: Object.freeze(supportingPropertyBagStructures),
        supportingPropertyBagArrays: bagData.arrays,
        supportingPropertyBags: bagData.bags,
    });
}
function readLocalImageRelationships(entries, packageModel, partPath) {
    const root = parseRoot(entries,partPath,RICH_RELATIONS_NAMESPACE,'richValueRels');
    const relationships = packageModel.relationshipSets.find(set => set.sourcePart === partPath)?.relationships ?? [];
    return childOoxmlElements(root,RICH_RELATIONS_NAMESPACE,'rel').map(record => {
        const id = getOoxmlAttribute(record,OOXML_NAMESPACE.relationshipAttributes,'id')
            ?? getOoxmlAttribute(record,OOXML_NAMESPACE.strictRelationshipAttributes,'id');
        const source = relationships.find(rel => rel.id === id);
        if (source?.targetMode !== 'Internal' || !source.type.endsWith('/image') || !entries.has(source.resolvedTarget)) return undefined;
        const contentType = ooxmlContentTypeForPart(packageModel.contentTypes,source.resolvedTarget);
        return contentType?.startsWith('image/') ? Object.freeze({ relationshipId:id, partPath:source.resolvedTarget, contentType }) : undefined;
    });
}
function parseRichValueStructures(entries, partPath) {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_NAMESPACE, 'rvStructures');
    const structures = childOoxmlElements(root, XLSX_RICH_VALUE_NAMESPACE, 's').map((structure, index) => {
        const type = requiredString(structure, 't', 'rich value structure type');
        const keyNames = new Set();
        const keys = childOoxmlElements(structure, XLSX_RICH_VALUE_NAMESPACE, 'k').map((key, keyIndex) => {
            const name = requiredString(key, 'n', 'rich value key name');
            if (keyNames.has(name))
                throw new Error(`XLSX rich value key is duplicated in ${type}: ${name}`);
            keyNames.add(name);
            const valueType = richValueType(getOoxmlAttribute(key, undefined, 't') ?? 'd');
            return Object.freeze({ index: keyIndex, name, valueType });
        });
        if (keys.length === 0)
            throw new Error(`XLSX rich value structure has no keys: ${type}`);
        return Object.freeze({ index, type, keys: Object.freeze(keys) });
    });
    assertCount(root, structures.length, 'rich value structures');
    return Object.freeze(structures);
}
function parseRichArrays(entries, partPath) {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'arrayData');
    const arrays = childOoxmlElements(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'a').map((element, arrayIndex) => {
        const rows = requiredUnsigned(element, 'r', 'rich array row count');
        const columns = optionalUnsigned(element, 'c', 'rich array column count') ?? 1;
        if (rows < 1 || rows > 1_048_576)
            throw new Error(`XLSX rich array row count is out of range: ${rows}`);
        if (columns < 1 || columns > 16_384)
            throw new Error(`XLSX rich array column count is out of range: ${columns}`);
        const expected = rows * columns;
        if (!Number.isSafeInteger(expected) || expected > 10_000_000) {
            throw new Error(`XLSX rich array cell count exceeds the engine limit: ${expected}`);
        }
        const valueElements = childOoxmlElements(element, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'v');
        if (valueElements.length !== expected) {
            throw new Error(`XLSX rich array ${arrayIndex} value count ${valueElements.length} does not match ${expected}`);
        }
        const values = valueElements.map((valueElement, index) => {
            const valueType = richArrayValueType(getOoxmlAttribute(valueElement, undefined, 't') ?? 'd');
            const value = parseRichArrayScalar(directText(valueElement), valueType, arrayIndex);
            return Object.freeze({
                index,
                row: Math.floor(index / columns),
                column: index % columns,
                valueType,
                value,
            });
        });
        return Object.freeze({ index: arrayIndex, rows, columns, values: Object.freeze(values) });
    });
    assertCount(root, arrays.length, 'rich arrays');
    return Object.freeze(arrays);
}
function parseSupportingPropertyBagStructures(entries, partPath) {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbStructures');
    const structures = childOoxmlElements(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 's').map((element, index) => {
        const keyNames = new Set();
        const keys = childOoxmlElements(element, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'k').map((key, keyIndex) => {
            const name = requiredString(key, 'n', 'supporting property bag key name');
            if (keyNames.has(name))
                throw new Error(`XLSX supporting property bag key is duplicated: ${name}`);
            keyNames.add(name);
            return Object.freeze({
                index: keyIndex,
                name,
                valueType: supportingPropertyBagValueType(getOoxmlAttribute(key, undefined, 't') ?? 'd'),
            });
        });
        if (keys.length === 0)
            throw new Error(`XLSX supporting property bag structure ${index} has no keys`);
        return Object.freeze({ index, keys: Object.freeze(keys) });
    });
    assertCount(root, structures.length, 'supporting property bag structures');
    return Object.freeze(structures);
}
function parseSupportingPropertyBags(entries, partPath, structures) {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'supportingPropertyBags');
    const arrayContainer = directSingle(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbArrays');
    const dataContainer = directSingle(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbData');
    if (!dataContainer)
        throw new Error('XLSX supporting property bag data is missing spbData');
    const arrays = (arrayContainer
        ? childOoxmlElements(arrayContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'a')
        : []).map((element, arrayIndex) => {
        const declared = requiredUnsigned(element, 'count', 'supporting property bag array count');
        const valueElements = childOoxmlElements(element, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'v');
        if (declared !== valueElements.length) {
            throw new Error(`XLSX supporting property bag array ${arrayIndex} count ${declared} does not match ${valueElements.length}`);
        }
        const values = valueElements.map((valueElement, index) => {
            const valueType = supportingPropertyBagArrayValueType(getOoxmlAttribute(valueElement, undefined, 't') ?? 'd');
            return Object.freeze({
                index,
                valueType,
                value: parseSupportingPropertyBagScalar(directText(valueElement), valueType, Number.MAX_SAFE_INTEGER),
            });
        });
        return Object.freeze({ index: arrayIndex, values: Object.freeze(values) });
    });
    if (arrayContainer)
        assertCount(arrayContainer, arrays.length, 'supporting property bag arrays');
    const bags = childOoxmlElements(dataContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spb').map((element, bagIndex) => {
        const structureIndex = requiredUnsigned(element, 's', 'supporting property bag structure index');
        const structure = structures[structureIndex];
        if (!structure)
            throw new Error(`XLSX supporting property bag structure index is out of range: ${structureIndex}`);
        const valueElements = childOoxmlElements(element, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'v');
        if (valueElements.length !== structure.keys.length) {
            throw new Error(`XLSX supporting property bag ${bagIndex} value count ${valueElements.length} does not match ${structure.keys.length}`);
        }
        const entries = valueElements.map((valueElement, index) => {
            const key = structure.keys[index];
            return Object.freeze({
                index,
                key: key.name,
                valueType: key.valueType,
                value: parseSupportingPropertyBagScalar(directText(valueElement), key.valueType, bagIndex),
            });
        });
        return Object.freeze({ index: bagIndex, structureIndex, entries: Object.freeze(entries) });
    });
    assertCount(dataContainer, bags.length, 'supporting property bags');
    validateSupportingPropertyBagReferences(arrays, bags);
    return Object.freeze({ arrays: Object.freeze(arrays), bags: Object.freeze(bags) });
}
function validateSupportingPropertyBagReferences(arrays, bags) {
    for (const array of arrays) {
        for (const { value } of array.values) {
            if (typeof value === 'object' && value.kind === 'supportingPropertyBagReference' && !bags[value.index]) {
                throw new Error(`XLSX supporting property bag array reference is out of range: ${value.index}`);
            }
        }
    }
    for (const bag of bags) {
        for (const { value } of bag.entries) {
            if (typeof value !== 'object')
                continue;
            if (value.kind === 'supportingPropertyBagReference' && value.index >= bag.index) {
                throw new Error(`XLSX supporting property bag reference ${value.index} must precede ${bag.index}`);
            }
            if (value.kind === 'supportingPropertyBagArrayReference' && !arrays[value.index]) {
                throw new Error(`XLSX supporting property bag array reference is out of range: ${value.index}`);
            }
        }
    }
}
function validateRichValueReferences(values, arrays, bags) {
    for (const richValue of values) {
        for (const { value } of richValue.entries) {
            if (typeof value !== 'object' || value.kind === 'error')
                continue;
            if (value.kind === 'richArrayReference') {
                const array = arrays[value.index];
                if (!array)
                    throw new Error(`XLSX rich array reference is out of range: ${value.index}`);
                for (const item of array.values) {
                    if (typeof item.value === 'object' && item.value.kind === 'richValueReference'
                        && item.value.index >= richValue.index) {
                        throw new Error(`XLSX rich array value reference ${item.value.index} must precede ${richValue.index}`);
                    }
                }
            }
            if (value.kind === 'supportingPropertyBagReference' && !bags[value.index]) {
                throw new Error(`XLSX supporting property bag reference is out of range: ${value.index}`);
            }
        }
    }
}
function parseRichValueTypeFlags(entries, partPath) {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'rvTypesInfo');
    const globalElement = directSingle(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'global');
    const typesElement = directSingle(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'types');
    const global = globalElement ? parseKeyFlagContainer(globalElement) : new Map();
    const byType = new Map();
    for (const typeElement of typesElement
        ? childOoxmlElements(typesElement, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'type')
        : []) {
        const name = requiredString(typeElement, 'name', 'rich value type name');
        if (byType.has(name))
            throw new Error(`XLSX rich value type info is duplicated: ${name}`);
        byType.set(name, parseKeyFlagContainer(typeElement));
    }
    return Object.freeze({ recognizedTypes: new Set(byType.keys()), global, byType });
}
function emptyTypeFlags() {
    return Object.freeze({ recognizedTypes: new Set(), global: new Map(), byType: new Map() });
}
function parseKeyFlagContainer(parent) {
    const keyFlags = directSingle(parent, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'keyFlags');
    const result = new Map();
    for (const key of keyFlags
        ? childOoxmlElements(keyFlags, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'key')
        : []) {
        const keyName = requiredString(key, 'name', 'rich value reserved key name');
        if (result.has(keyName))
            throw new Error(`XLSX rich value key flags are duplicated: ${keyName}`);
        const flags = new Map();
        for (const flag of childOoxmlElements(key, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'flag')) {
            const name = requiredString(flag, 'name', 'rich value key flag name');
            if (!RICH_VALUE_FLAG_NAMES.has(name))
                throw new Error(`XLSX rich value key flag is invalid: ${name}`);
            if (flags.has(name))
                throw new Error(`XLSX rich value key flag is duplicated: ${keyName}.${name}`);
            flags.set(name, requiredBoolean(flag, 'value', `rich value key flag ${name}`));
        }
        if (flags.size === 0)
            throw new Error(`XLSX rich value key flag list is empty: ${keyName}`);
        result.set(keyName, flags);
    }
    return result;
}
const RICH_VALUE_FLAG_NAMES = new Set([
    'ShowInCardView', 'ShowInDotNotation', 'ShowInAutoComplete',
    'ExcludeFromFile', 'ExcludeFromCalcComparison',
]);
function parseRichValues(entries, partPath, structures, typeFlags) {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_NAMESPACE, 'rvData');
    const values = childOoxmlElements(root, XLSX_RICH_VALUE_NAMESPACE, 'rv').map((element, index) => {
        const structureIndex = requiredUnsigned(element, 's', 'rich value structure index');
        const structure = structures[structureIndex];
        if (!structure)
            throw new Error(`XLSX rich value structure index is out of range: ${structureIndex}`);
        const fallbackElements = childOoxmlElements(element, XLSX_RICH_VALUE_NAMESPACE, 'fb');
        if (fallbackElements.length > 1)
            throw new Error(`XLSX rich value ${index} has duplicate fallback values`);
        const valueElements = childOoxmlElements(element, XLSX_RICH_VALUE_NAMESPACE, 'v');
        if (valueElements.length !== structure.keys.length) {
            throw new Error(`XLSX rich value ${index} value count ${valueElements.length} does not match ${structure.keys.length}`);
        }
        const richEntries = valueElements.map((valueElement, valueIndex) => {
            const key = structure.keys[valueIndex];
            const raw = directText(valueElement);
            const value = parseRichScalar(raw, key.valueType, index);
            return Object.freeze({
                index: valueIndex,
                key: key.name,
                valueType: key.valueType,
                raw,
                value,
                visibility: visibilityFor(typeFlags, structure.type, key.name),
            });
        });
        const display = richEntries.find(({ key }) => key === '_DisplayString');
        const icon = richEntries.find(({ key }) => key === '_Icon');
        if (display && display.valueType !== 'string')
            throw new Error('XLSX rich value _DisplayString must be a string');
        if (icon && icon.valueType !== 'string')
            throw new Error('XLSX rich value _Icon must be a string');
        return Object.freeze({
            index,
            structureIndex,
            type: structure.type,
            unknownType: !typeFlags.recognizedTypes.has(structure.type),
            ...(fallbackElements[0] ? { fallback: parseFallback(fallbackElements[0]) } : {}),
            entries: Object.freeze(richEntries),
            ...(display ? { displayText: display.value } : {}),
            ...(icon ? { icon: Object.freeze({ kind: 'named', value: icon.value }) } : {}),
        });
    });
    assertCount(root, values.length, 'rich values');
    return Object.freeze(values);
}
function visibilityFor(typeFlags, type, key) {
    const global = typeFlags.global.get(key);
    const specific = typeFlags.byType.get(type)?.get(key);
    const flag = (name) => specific?.get(name) ?? global?.get(name) ?? false;
    return Object.freeze({
        showInCardView: flag('ShowInCardView'),
        showInDotNotation: flag('ShowInDotNotation'),
        showInAutoComplete: flag('ShowInAutoComplete'),
        excludeFromFile: flag('ExcludeFromFile'),
        excludeFromCalculationComparison: flag('ExcludeFromCalcComparison'),
    });
}
function parseRichScalar(raw, type, currentIndex) {
    if (type === 'string')
        return raw;
    if (type === 'number')
        return finiteNumber(raw, 'rich value number');
    if (type === 'integer')
        return signedInteger(raw, 'rich value integer');
    if (type === 'boolean')
        return lexicalBoolean(raw, 'rich value boolean');
    if (type === 'error')
        return Object.freeze({ kind: 'error', code: errorCode(raw) });
    const index = unsignedInteger(raw, `rich value ${type} index`);
    if (type === 'richValueReference') {
        if (index >= currentIndex)
            throw new Error(`XLSX rich value reference ${index} must precede ${currentIndex}`);
        return Object.freeze({ kind: 'richValueReference', index });
    }
    if (type === 'richArrayReference')
        return Object.freeze({ kind: 'richArrayReference', index });
    return Object.freeze({ kind: 'supportingPropertyBagReference', index });
}
function parseFallback(element) {
    const rawType = getOoxmlAttribute(element, undefined, 't') ?? 'n';
    const raw = directText(element);
    if (rawType === 's')
        return Object.freeze({ type: 'string', value: raw });
    if (rawType === 'n')
        return Object.freeze({ type: 'number', value: finiteNumber(raw, 'rich value fallback number') });
    if (rawType === 'b')
        return Object.freeze({ type: 'boolean', value: lexicalBoolean(raw, 'rich value fallback boolean') });
    if (rawType === 'e')
        return Object.freeze({ type: 'error', value: Object.freeze({ kind: 'error', code: errorCode(raw) }) });
    throw new Error(`XLSX rich value fallback type is invalid: ${rawType}`);
}
function validateMetadataRecordValues(model) {
    const futureByName = new Map(model.futureMetadata.map((future) => [future.name, future]));
    const richFuture = futureByName.get(XLSX_RICH_VALUE_METADATA_NAME);
    for (const { richValueIndex } of richFuture?.blocks ?? []) {
        if (!model.richValues?.values[richValueIndex])
            throw new Error(`XLSX rich value binding index is out of range: ${richValueIndex}`);
    }
    for (const block of [...model.cellMetadata, ...model.valueMetadata]) {
        for (const record of block.records) {
            if (record.type.name === XLSX_RICH_VALUE_METADATA_NAME) {
                if (!model.richValues)
                    throw new Error('XLSX XLRICHVALUE metadata requires a rich value data relationship');
                const index = xlsxRichValueIndex(model, record);
                if (!model.richValues.values[index]) {
                    throw new Error(`XLSX rich value metadata index is out of range: ${index}`);
                }
                continue;
            }
            const future = futureByName.get(record.type.name);
            if (future && !future.blocks[record.valueIndex]) {
                throw new Error(`XLSX future metadata index is out of range for ${record.type.name}: ${record.valueIndex}`);
            }
        }
    }
}
function optionalSingleRelationship(packageModel, sourcePart, type, label) {
    const relationships = packageModel.relationshipSets.find(({ sourcePart: source }) => source === sourcePart)?.relationships
        .filter((relationship) => relationship.type === type) ?? [];
    if (relationships.length > 1)
        throw new Error(`XLSX ${label} relationship is duplicated`);
    return relationships[0];
}
function requiredSingleRelationship(packageModel, sourcePart, type, label) {
    const relationship = optionalSingleRelationship(packageModel, sourcePart, type, label);
    if (!relationship)
        throw new Error(`XLSX ${label} relationship is missing from ${sourcePart}`);
    return relationship;
}
function requiredRelatedPart(entries, packageModel, relationship, contentType, label) {
    if (relationship.targetMode !== 'Internal')
        throw new Error(`XLSX ${label} relationship must be internal`);
    if (!entries.has(relationship.resolvedTarget))
        throw new Error(`XLSX ${label} relationship target is missing: ${relationship.resolvedTarget}`);
    const actual = contentTypeForPart(packageModel, relationship.resolvedTarget);
    if (actual?.toLowerCase() !== contentType.toLowerCase())
        throw new Error(`XLSX ${label} content type is invalid: ${actual ?? '<missing>'}`);
    return relationship.resolvedTarget;
}
function contentTypeForPart(packageModel, partPath) {
    const override = packageModel.contentTypes.overrides[`/${partPath}`];
    if (override)
        return override;
    const dot = partPath.lastIndexOf('.');
    return dot < 0 ? undefined : packageModel.contentTypes.defaults[partPath.slice(dot + 1).toLowerCase()];
}
function parseRoot(entries, partPath, namespaceUri, localName) {
    const document = inspectXlsxPartTree(entries, partPath);
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || roots[0].name.namespaceUri !== namespaceUri || roots[0].name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return roots[0];
}
function directSingle(parent, namespaceUri, localName) {
    const matches = childOoxmlElements(parent, namespaceUri, localName);
    if (matches.length > 1)
        throw new Error(`XLSX ${localName} element is duplicated`);
    return matches[0];
}
function richValueType(value) {
    const mapped = {
        d: 'number', i: 'integer', b: 'boolean', e: 'error', s: 'string',
        r: 'richValueReference', a: 'richArrayReference', spb: 'supportingPropertyBagReference',
    };
    const result = mapped[value];
    if (!result)
        throw new Error(`XLSX rich value type is invalid: ${value}`);
    return result;
}
function richArrayValueType(value) {
    const type = richValueType(value);
    if (type === 'supportingPropertyBagReference') {
        throw new Error(`XLSX rich array value type is invalid: ${value}`);
    }
    return type;
}
function supportingPropertyBagValueType(value) {
    const mapped = {
        d: 'number', i: 'integer', b: 'boolean', s: 'string',
        spb: 'supportingPropertyBagReference', spba: 'supportingPropertyBagArrayReference',
    };
    const result = mapped[value];
    if (!result)
        throw new Error(`XLSX supporting property bag value type is invalid: ${value}`);
    return result;
}
function supportingPropertyBagArrayValueType(value) {
    const type = supportingPropertyBagValueType(value);
    if (type === 'supportingPropertyBagArrayReference') {
        throw new Error(`XLSX supporting property bag array value type is invalid: ${value}`);
    }
    return type;
}
function parseRichArrayScalar(raw, type, currentArrayIndex) {
    if (type === 'string')
        return raw;
    if (type === 'number')
        return finiteNumber(raw, 'rich array number');
    if (type === 'integer')
        return signedInteger(raw, 'rich array integer');
    if (type === 'boolean')
        return lexicalBoolean(raw, 'rich array boolean');
    if (type === 'error')
        return Object.freeze({ kind: 'error', code: errorCode(raw) });
    const index = unsignedInteger(raw, `rich array ${type} index`);
    if (type === 'richValueReference')
        return Object.freeze({ kind: 'richValueReference', index });
    if (index >= currentArrayIndex) {
        throw new Error(`XLSX nested rich array reference ${index} must precede ${currentArrayIndex}`);
    }
    return Object.freeze({ kind: 'richArrayReference', index });
}
function parseSupportingPropertyBagScalar(raw, type, currentBagIndex) {
    if (type === 'string')
        return raw;
    if (type === 'number')
        return finiteNumber(raw, 'supporting property bag number');
    if (type === 'integer')
        return signedInteger(raw, 'supporting property bag integer');
    if (type === 'boolean')
        return lexicalBoolean(raw, 'supporting property bag boolean');
    const index = unsignedInteger(raw, `supporting property bag ${type} index`);
    if (type === 'supportingPropertyBagReference') {
        if (currentBagIndex !== Number.MAX_SAFE_INTEGER && index >= currentBagIndex) {
            throw new Error(`XLSX supporting property bag reference ${index} must precede ${currentBagIndex}`);
        }
        return Object.freeze({ kind: 'supportingPropertyBagReference', index });
    }
    return Object.freeze({ kind: 'supportingPropertyBagArrayReference', index });
}
function requiredString(element, name, label) {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined || value.length === 0)
        throw new Error(`XLSX ${label} is required`);
    return value;
}
function requiredUnsigned(element, name, label) {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined)
        throw new Error(`XLSX ${label} is required`);
    return unsignedInteger(value, label);
}
function optionalUnsigned(element, name, label) {
    const value = getOoxmlAttribute(element, undefined, name);
    return value === undefined ? undefined : unsignedInteger(value, label);
}
function unsignedInteger(raw, label) {
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX ${label} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${label} is out of range: ${raw}`);
    return value;
}
function signedInteger(raw, label) {
    if (!/^-?\d+$/u.test(raw))
        throw new Error(`XLSX ${label} must be an integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value))
        throw new Error(`XLSX ${label} is out of range: ${raw}`);
    return value;
}
function finiteNumber(raw, label) {
    if (raw.trim() === '')
        throw new Error(`XLSX ${label} is empty`);
    const value = Number(raw);
    if (!Number.isFinite(value))
        throw new Error(`XLSX ${label} must be finite: ${raw}`);
    return value;
}
function booleanAttribute(element, name, fallback) {
    const raw = getOoxmlAttribute(element, undefined, name);
    return raw === undefined ? fallback : lexicalBoolean(raw, `metadata ${name}`);
}
function requiredBoolean(element, name, label) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX ${label} is required`);
    return lexicalBoolean(raw, label);
}
function lexicalBoolean(raw, label) {
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX ${label} must be a boolean: ${raw}`);
}
function assertCount(element, actual, label) {
    const raw = getOoxmlAttribute(element, undefined, 'count');
    if (raw === undefined)
        return;
    const declared = unsignedInteger(raw, `${label} count`);
    if (declared !== actual)
        throw new Error(`XLSX ${label} count ${declared} does not match ${actual}`);
}
function directText(element) {
    return element.children.map(nodeText).join('');
}
function nodeText(node) {
    if (node.kind === 'text' || node.kind === 'cdata')
        return node.value;
    if (node.kind === 'element')
        throw new Error(`XLSX rich value scalar cannot contain ${node.name.qualifiedName}`);
    return '';
}
function errorCode(raw) {
    if (!/^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|UNKNOWN!|CONNECT!|BUSY!|PYTHON!|EXTERNAL!)$/u.test(raw)) {
        throw new Error(`XLSX rich value error code is invalid: ${raw}`);
    }
    return raw;
}
