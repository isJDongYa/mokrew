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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type {
  RichFlagMap, XlsxFutureMetadataModel, XlsxMetadataBehaviors, XlsxMetadataBlockModel,
  XlsxMetadataModel, XlsxMetadataTypeModel, XlsxPackageInspection, XlsxResolvedCellMetadataModel,
  XlsxRichArrayModel, XlsxRichArrayValueType, XlsxRichValueCatalogModel, XlsxRichValueModel,
  XlsxRichValueScalar, XlsxRichValueStructureModel, XlsxRichValueValueType, XlsxRichValueVisibility,
  XlsxSupportingPropertyBagArrayModel, XlsxSupportingPropertyBagModel,
  XlsxSupportingPropertyBagStructureModel, XlsxSupportingPropertyBagValue,
  XlsxSupportingPropertyBagValueType, XlsxCellContentModel, XlsxRichValueEntryModel,
} from './spreadsheetTypes.js';
import type {
  OoxmlArchiveEntries, OoxmlPackageModel, OoxmlPackageRelationship, OoxmlXmlElement, OoxmlXmlNode,
  XlsxNamespaceProfile,
} from '@mokrew/document/opc/ooxml/index';
import { inspectXlsxPartTree, readXlsxPackageGraph, xlsxXmlPartReader, type PartArchive } from '../opc/partTrees.js';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { richImageReader, webImageContent, webImageNamespace, webImageRelationship } from './richImageData.js';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, parseOoxmlXml, } from '@mokrew/document/opc/ooxml/xmlAst';
import { MAX_XLSX_COLUMN, MAX_XLSX_ROW } from './cellReference.js';
import { parseXlsxRichStyles, XLSX_RICH_STYLES_RELATIONSHIP, XLSX_RICH_STYLES_CONTENT_TYPE } from './richStyles.js';
import { parseMetadataMdx } from './metadataMdx.js';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import { inspectXlsxPackage } from './package.js';
export const XLSX_RICH_VALUE_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
export const XLSX_RICH_VALUE_SUPPORT_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
export const XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons';
export const XLSX_RICH_VALUE_METADATA_NAME = 'XLRICHVALUE';
// The extension is a URI. Readers also accept legacy uppercase identifiers,
// but publishing uppercase here can make a consumer discard the rich binding.
export const XLSX_RICH_VALUE_METADATA_EXTENSION = '{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}';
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
const metadataIndexBases = new WeakMap<OoxmlArchiveEntries,number>();

export function setXlsxMetadataIndexBaseHint(entries: OoxmlArchiveEntries, indexBase: number|undefined) {
    if (indexBase === undefined) metadataIndexBases.delete(entries);
    else metadataIndexBases.set(entries, indexBase);
}

/** Parses the ISO metadata part and the complete core MS-XLSX rich-value relationship chain. */
export function parseXlsxMetadataModel(entries: OoxmlArchiveEntries): XlsxMetadataModel | undefined {
    const inspection = inspectXlsxPackage(entries);
    const partPath = inspection.parts.metadata;
    if (!partPath)
        return undefined;
    const root = parseRoot(entries, partPath, inspection.profile.spreadsheetml, 'metadata');
    const mdx = parseMetadataMdx(directSingle(root, inspection.profile.spreadsheetml, 'metadataStrings'),
        directSingle(root, inspection.profile.spreadsheetml, 'mdxMetadata'));
    const typeContainer = directSingle(root, inspection.profile.spreadsheetml, 'metadataTypes');
    const typeElements = typeContainer
        ? childOoxmlElements(typeContainer, inspection.profile.spreadsheetml, 'metadataType')
        : [];
    if (typeContainer)
        assertCount(typeContainer, typeElements.length, 'metadataTypes');
    const types = typeElements.map(parseMetadataType);
    const typeNames = new Set<string>();
    for (const type of types) {
        if (typeNames.has(type.name))
            throw new Error(`XLSX metadata type name is duplicated: ${type.name}`);
        typeNames.add(type.name);
    }
    const futureMetadata = childOoxmlElements(root, inspection.profile.spreadsheetml, 'futureMetadata')
        .map((element) => parseFutureMetadata(element, inspection.profile.spreadsheetml));
    if (new Set(futureMetadata.map(({ name }) => name)).size !== futureMetadata.length)
        throw new Error('XLSX future metadata type is duplicated');
    for (const section of futureMetadata) {
        if (!typeNames.has(section.name))
            throw new Error('XLSX future metadata type is not declared: '+section.name);
    }
    const indexBase = metadataIndexBases.get(entries) ?? xlsxWorksheetMetadataIndexBase(entries, inspection);
    const cellMetadata = parseMetadataBlocks(directSingle(root, inspection.profile.spreadsheetml, 'cellMetadata'), inspection.profile.spreadsheetml, types, 'cellMetadata', indexBase);
    const valueMetadata = parseMetadataBlocks(directSingle(root, inspection.profile.spreadsheetml, 'valueMetadata'), inspection.profile.spreadsheetml, types, 'valueMetadata', indexBase);
    validateMetadataBlockKinds(cellMetadata, true, 'cellMetadata');
    validateMetadataBlockKinds(valueMetadata, false, 'valueMetadata');
    const packageModel = readXlsxPackageGraph(entries);
    const richValues = parseRichValueCatalog(entries, packageModel, partPath, inspection.parts.workbook, inspection.profile);
    const model: XlsxMetadataModel = Object.freeze({
        partPath,
        indexBase,
        ...mdx,
        types: Object.freeze(types),
        futureMetadata: Object.freeze(futureMetadata),
        cellMetadata: Object.freeze(cellMetadata),
        valueMetadata: Object.freeze(valueMetadata),
        ...(richValues ? { richValues } : {}),
    });
    validateMetadataRecordValues(model);
    return model;
}
export function resolveXlsxCellMetadata(metadata: XlsxMetadataModel | undefined, cellMetadataIndex: number | undefined, valueMetadataIndex: number | undefined): XlsxResolvedCellMetadataModel | undefined {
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
    const richRecord = value?.records.find(({ type }: { type: XlsxMetadataTypeModel }) => type.name === XLSX_RICH_VALUE_METADATA_NAME);
    const richValue = richRecord === undefined ? undefined : metadata.richValues?.values[xlsxRichValueIndex(metadata, richRecord)];
    if (richRecord && !richValue)
        throw new Error(`XLSX rich value metadata index is out of range: ${richRecord.valueIndex}`);
    return Object.freeze({
        ...(cell ? { cell } : {}),
        ...(value ? { value } : {}),
        ...(richValue ? { richValue } : {}),
    });
}
// MS-XLSX 2.3.6.1.3. Only interpret a resolved _error on a legacy error cache.
// The display string for type 18 depends on an external language provider.
const richErrorCodes = new Map([
    [4, '#NAME?'], [8, '#SPILL!'], [9, '#CONNECT!'], [10, '#BLOCKED!'], [11, '#UNKNOWN!'],
    [12, '#FIELD!'], [13, '#CALC!'], [14, '#BUSY!'], [17, '#BUSY!'], [19, '#TIMEOUT!'],
]);

export function resolveRichError(content: XlsxCellContentModel|undefined, metadata: XlsxResolvedCellMetadataModel | undefined) {
    const rich = metadata?.richValue;
    if (content?.kind !== 'error' || content.code !== '#VALUE!' || rich?.type !== '_error') return content;
    const entries = new Map<string,XlsxRichValueEntryModel>();
    for (const entry of rich.entries) {
        if (entries.has(entry.key)) return content;
        entries.set(entry.key, entry);
    }
    const typed = (key: string, type: string) => {
        const entry=entries.get(key);
        return entry?.valueType===type ? entry.value : undefined;
    };
    const errorType = typed('errorType', 'integer');
    if(typeof errorType!=='number')return content;
    const code = richErrorCodes.get(errorType);
    if (!code) return content;
    const subType = typed('subType', 'integer');
    if (entries.has('subType') && (typeof subType!=='number' || !Number.isInteger(subType))) return content;
    // External stores dependent #FIELD! and #SPILL! errors with propagated=true
    // instead of copying field names or the source array's dimensions.
    const flag = typed('propagated', 'boolean');
    if (entries.has('propagated') && typeof flag !== 'boolean') return content;
    const propagated = flag === true;
    if (errorType === 12 && !propagated && typeof typed('field', 'string') !== 'string') return content;
    const target=typed('targetValue','richValueReference');
    if (errorType === 17 && (typeof target!=='object' || target.kind !== 'richValueReference')) return content;
    let spill: Readonly<{ rows: number; columns: number; }> | undefined;
    if (errorType === 8 && (!propagated || entries.has('colOffset') || entries.has('rwOffset'))) {
        const columns = typed('colOffset', 'integer'), rows = typed('rwOffset', 'integer');
        if (typeof columns!=='number' || !Number.isInteger(columns) || columns < 0 || columns >= MAX_XLSX_COLUMN
            || typeof rows!=='number' || !Number.isInteger(rows) || rows < 0 || rows >= MAX_XLSX_ROW) return content;
        spill = Object.freeze({ rows: rows + 1, columns: columns + 1 });
    }
    return Object.freeze({kind:'error', code, fallbackCode:content.code, errorType, propagated, propagatedPresent:flag !== undefined,
        ...(typeof subType==='number' ? {subType} : {}), ...(spill ? {spill} : {})});
}

export function xlsxMetadataBlock(blocks: readonly XlsxMetadataBlockModel[], index: number | undefined) {
    return index === undefined ? undefined : blocks[index - (blocks[0]?.blockIndex ?? 1)];
}

export function xlsxRichValueIndex(metadata: XlsxMetadataModel, record: Pick<import('./spreadsheetTypes.js').XlsxMetadataRecordModel,'valueIndex'>) {
    const future = metadata.futureMetadata.find(({ name }) => name === XLSX_RICH_VALUE_METADATA_NAME);
    if (!future) throw new Error('XLSX XLRICHVALUE requires a future metadata binding');
    const block = future.blocks[record.valueIndex];
    if (!block) throw new Error(`XLSX future rich value metadata index is out of range: ${record.valueIndex}`);
    if (block.richValueIndex===undefined) throw new Error('Missing XLSX rich value index');
    return block.richValueIndex;
}

export function xlsxWorksheetMetadataIndexBase(entries: OoxmlArchiveEntries & PartArchive, inspection: Pick<XlsxPackageInspection,'profile'|'parts'>) {
    const { spreadsheetml, conformance } = inspection.profile;
    for (const sheet of inspection.parts.sheets) {
        if (sheet.kind !== 'worksheet') continue;
        const authored = entries[xlsxXmlPartReader]?.(sheet.partPath);
        const xml = authored ? undefined : readArchiveText(entries, sheet.partPath);
        if (xml !== undefined && !/\b(?:cm|vm)\s*=\s*(['"])0+\1/u.test(xml)) continue;
        const tree = processMarkupCompatibility(authored ?? parseOoxmlXml(xml??'', sheet.partPath), SUPPORTED_XLSX_NAMESPACES);
        const worksheet = tree.children.find(item=>item.kind==='element');
        const data = worksheet && childOoxmlElements(worksheet,spreadsheetml,'sheetData')[0];
        const cells = data ? findOoxmlElements(data,spreadsheetml,'c') : [];
        if (cells.some(cell => ['cm', 'vm'].some(attribute => /^0+$/u.test(getOoxmlAttribute(cell, undefined, attribute) ?? '')))) return 0;
    }
    // ISO uses a zero-based ordinal. Excel writes one-based indexes in Transitional workbooks.
    return conformance === 'strict' ? 0 : 1;
}

function parseMetadataType(element: OoxmlXmlElement, zeroIndex: number): XlsxMetadataTypeModel {
    const name = decodeSpreadsheetText(requiredString(element, 'name', 'metadata type name'));
    const minSupportedVersion = requiredUnsigned(element, 'minSupportedVersion', 'metadata minSupportedVersion');
    const behaviors: XlsxMetadataBehaviors = Object.freeze({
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
function parseFutureMetadata(element: OoxmlXmlElement, namespaceUri: string): XlsxFutureMetadataModel {
    const name = decodeSpreadsheetText(requiredString(element, 'name', 'future metadata name'));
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
function parseRichValueMetadataBlock(block: OoxmlXmlElement, namespaceUri: string, index: number) {
    const list = directSingle(block, namespaceUri, 'extLst');
    const extensions = list ? childOoxmlElements(list, namespaceUri, 'ext').filter(extension =>
        getOoxmlAttribute(extension, undefined, 'uri')?.toLowerCase() === XLSX_RICH_VALUE_METADATA_EXTENSION) : [];
    const rvb = extensions.length === 1 ? childOoxmlElements(itemAt(extensions, 0), XLSX_RICH_VALUE_NAMESPACE, 'rvb') : [];
    if (rvb.length !== 1) throw new Error(`XLSX XLRICHVALUE future block ${index} requires one rich value binding`);
    if (childOoxmlElements(itemAt(rvb, 0)).length || directText(itemAt(rvb, 0)).trim())
        throw new Error('XLSX rich value binding must have empty content');
    return requiredUnsigned(itemAt(rvb, 0), 'i', 'rich value binding index');
}
function parseMetadataBlocks(container: OoxmlXmlElement | undefined, namespaceUri: string, types: readonly XlsxMetadataTypeModel[], label: string, indexBase: number): readonly XlsxMetadataBlockModel[] {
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
function validateMetadataBlockKinds(blocks: readonly XlsxMetadataBlockModel[], expectedCellMetadata: boolean, label: string): void {
    for (const block of blocks) {
        const typeIndexes = new Set<number>();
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
// MS-XLSX §§2.1.10–16. Spreadsheet producers also emit workbook-owned
// data and structure relationships. Keep their provenance in the read AST.
export function validateXlsxRichParts(entries: OoxmlArchiveEntries, model: OoxmlPackageModel, inspection: XlsxPackageInspection, metadata: XlsxMetadataModel | undefined) {
    const parts = metadata?.richValues?.parts;
    if (metadata?.richValues?.imageIssues?.length) throw new Error(metadata.richValues.imageIssues[0]);
    const owner = inspection.parts;
    const bindings: [string,string,(string|undefined),...(string|undefined)[]][] = [
        [XLSX_RICH_VALUE_RELATIONSHIP, XLSX_RICH_VALUE_CONTENT_TYPE, parts?.data, owner.metadata, owner.workbook],
        [XLSX_RICH_VALUE_STRUCTURE_RELATIONSHIP, XLSX_RICH_VALUE_STRUCTURE_CONTENT_TYPE, parts?.structure, parts?.data, owner.workbook],
        [XLSX_RICH_ARRAY_RELATIONSHIP, XLSX_RICH_ARRAY_CONTENT_TYPE, parts?.arrays, parts?.data],
        [XLSX_SUPPORTING_PROPERTY_BAG_RELATIONSHIP, XLSX_SUPPORTING_PROPERTY_BAG_CONTENT_TYPE, parts?.supportingPropertyBags, parts?.data],
        [XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_RELATIONSHIP, XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_CONTENT_TYPE, parts?.supportingPropertyBagStructures, parts?.supportingPropertyBags],
        [webImageRelationship, webImageContent, parts?.webImages, parts?.data],
        [RICH_RELATIONS_TYPE, RICH_RELATIONS_CONTENT, parts?.relations, parts?.data, owner.workbook],
        [XLSX_RICH_STYLES_RELATIONSHIP, XLSX_RICH_STYLES_CONTENT_TYPE, parts?.richStyles, parts?.supportingPropertyBags],
        [XLSX_RICH_VALUE_TYPES_RELATIONSHIP, XLSX_RICH_VALUE_TYPES_CONTENT_TYPE, parts?.types, parts?.structure, owner.workbook],
    ];
    const byRelationship = new Map(bindings.map(binding => [binding[0], binding]));
    const byContent = new Map(bindings.map(binding => [binding[1].toLowerCase(), binding]));
    for (const { sourcePart, relationships } of model.relationshipSets) {
        for (const { type, targetMode, resolvedTarget } of relationships) {
            const binding = byRelationship.get(type);
            if (!binding) continue;
            const [, , part, ...sources] = binding;
            if (targetMode !== 'Internal' || !sourcePart || !sources.includes(sourcePart)
                || (resolvedTarget !== part && !(type === XLSX_RICH_VALUE_TYPES_RELATIONSHIP && !part)))
                throw new Error(`XLSX rich data relationship has an invalid owner or target: ${sourcePart} → ${resolvedTarget}`);
            if (!part) requiredRelatedPart(entries, model, {targetMode, resolvedTarget}, binding[1], 'rich value types');
        }
    }
    for (const path of entries.keys()) {
        const binding = byContent.get(contentTypeForPart(model, path)?.toLowerCase()??'');
        if (!binding || path === binding[2]) continue;
        // §2.1.16 allows type information even without any rich values.
        if (binding[0] === XLSX_RICH_VALUE_TYPES_RELATIONSHIP) parseRichValueTypeFlags(entries, path);
        else throw new Error(`XLSX unbound rich data part: ${path}`);
    }
}
function parseRichValueCatalog(entries: OoxmlArchiveEntries, packageModel: OoxmlPackageModel, metadataPart: string, workbookPart: string, profile: XlsxNamespaceProfile): XlsxRichValueCatalogModel | undefined {
    const workbookOwned: string[] = [];
    const fromSource = (source: string, type: string, label: string) => {
        const primary = optionalSingleRelationship(packageModel, source, type, label);
        const alternate = optionalSingleRelationship(packageModel, workbookPart, type, label);
        if (primary && alternate && primary.resolvedTarget !== alternate.resolvedTarget) {
            throw new Error(`XLSX ${label} has ambiguous workbook and resource relationships`);
        }
        if (alternate) workbookOwned.push(type.slice(type.lastIndexOf('/') + 1));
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
    const webLink = optionalSingleRelationship(packageModel, dataPart, webImageRelationship, 'web image data');
    const webPart = webLink ? requiredRelatedPart(entries, packageModel, webLink, webImageContent, 'web image data') : undefined;
    const imageReader = richImageReader(entries, packageModel, profile);
    const imageRelations = relationsPart
        ? imageReader.slots(parseRoot(entries, relationsPart, RICH_RELATIONS_NAMESPACE, 'richValueRels'), relationsPart) : [];
    const webImages = webPart
        ? imageReader.webSlots(parseRoot(entries, webPart, webImageNamespace, 'webImagesSrd'), webPart) : [];
    const values = parseRichValues(entries, dataPart, structures, typeFlags)
        .map(value => imageReader.bind(value, imageRelations, webImages));
    validateRichValueReferences(values, arrays, bagData.bags);
    const richStyles = parseXlsxRichStyles(entries, packageModel, {
        dataPart, structurePart, ...optionalField('bagsPart', bagsPart), ...optionalField('bagStructuresPart', bagStructuresPart), values, supportingPropertyBags: bagData.bags,
    });
    return Object.freeze({
        parts: Object.freeze({
            data: dataPart,
            ...(richStyles ? { richStyles: richStyles.partPath } : {}),
            structure: structurePart,
            ...(relationsPart ? { relations: relationsPart } : {}),
            ...(webPart ? { webImages: webPart } : {}),
            ...(typesPart ? { types: typesPart } : {}),
            ...(arraysPart ? { arrays: arraysPart } : {}),
            ...(bagsPart ? { supportingPropertyBags: bagsPart } : {}),
            ...(bagStructuresPart ? { supportingPropertyBagStructures: bagStructuresPart } : {}),
        }),
        ...(richStyles ? { richStyles } : {}),
        ...(webPart ? { webImages:Object.freeze(webImages) } : {}),
        ...(relationsPart ? { imageRelations:Object.freeze(imageRelations) } : {}),
        ...(imageReader.issues.length ? { imageIssues:Object.freeze(imageReader.issues) } : {}),
        ...(workbookOwned.length ? { workbookOwned: Object.freeze(workbookOwned) } : {}),
        structures: Object.freeze(structures),
        values: Object.freeze(values),
        arrays: Object.freeze(arrays),
        supportingPropertyBagStructures: Object.freeze(supportingPropertyBagStructures),
        supportingPropertyBagArrays: bagData.arrays,
        supportingPropertyBags: bagData.bags,
    });
}
function parseRichValueStructures(entries: OoxmlArchiveEntries, partPath: string): readonly XlsxRichValueStructureModel[] {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_NAMESPACE, 'rvStructures');
    const structures = childOoxmlElements(root, XLSX_RICH_VALUE_NAMESPACE, 's').map((structure, index) => {
        const type = requiredString(structure, 't', 'rich value structure type');
        const keyNames = new Set<string>();
        const keys = childOoxmlElements(structure, XLSX_RICH_VALUE_NAMESPACE, 'k').map((key, keyIndex) => {
            const name = decodeSpreadsheetText(requiredString(key, 'n', 'rich value key name'));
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
    assertRichCount(root, structures.length, 'rich value structures');
    return Object.freeze(structures);
}
function parseRichArrays(entries: OoxmlArchiveEntries, partPath: string): readonly XlsxRichArrayModel[] {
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
            const value = parseRichArrayScalar(decodeSpreadsheetText(directText(valueElement)), valueType, arrayIndex);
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
    assertRichCount(root, arrays.length, 'rich arrays');
    return Object.freeze(arrays);
}
function parseSupportingPropertyBagStructures(entries: OoxmlArchiveEntries, partPath: string): readonly XlsxSupportingPropertyBagStructureModel[] {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbStructures');
    const structures = childOoxmlElements(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 's').map((element, index) => {
        const keyNames = new Set<string>();
        const keys = childOoxmlElements(element, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'k').map((key, keyIndex) => {
            const name = decodeSpreadsheetText(requiredString(key, 'n', 'supporting property bag key name'));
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
    assertRichCount(root, structures.length, 'supporting property bag structures');
    return Object.freeze(structures);
}
function parseSupportingPropertyBags(entries: OoxmlArchiveEntries, partPath: string, structures: readonly XlsxSupportingPropertyBagStructureModel[]): Readonly<{
  arrays: readonly XlsxSupportingPropertyBagArrayModel[];
  bags: readonly XlsxSupportingPropertyBagModel[];
}> {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'supportingPropertyBags');
    assertRichOrder(root, ['spbArrays', 'spbData']);
    const arrayContainer = directSingle(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbArrays');
    const dataContainer = directSingle(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbData');
    if (!dataContainer)
        throw new Error('XLSX supporting property bag data is missing spbData');
    const arrays = (arrayContainer
        ? childOoxmlElements(arrayContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'a')
        : []).map((element, arrayIndex) => {
        const declared = requiredUnsigned(element, 'count', 'supporting property bag array count');
        const valueElements = childOoxmlElements(element, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'v');
        if (!declared) throw new Error(`XLSX supporting property bag array ${arrayIndex} must not be empty`);
        if (declared !== valueElements.length) {
            throw new Error(`XLSX supporting property bag array ${arrayIndex} count ${declared} does not match ${valueElements.length}`);
        }
        const values = valueElements.map((valueElement, index) => {
            const valueType = supportingPropertyBagArrayValueType(getOoxmlAttribute(valueElement, undefined, 't') ?? 'd');
            return Object.freeze({
                index,
                valueType,
                value: parseSupportingPropertyBagScalar(decodeSpreadsheetText(directText(valueElement)), valueType, Number.MAX_SAFE_INTEGER),
            });
        });
        return Object.freeze({ index: arrayIndex, values: Object.freeze(values) });
    });
    if (arrayContainer)
        assertRichCount(arrayContainer, arrays.length, 'supporting property bag arrays');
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
            const key = itemAt(structure.keys, index);
            return Object.freeze({
                index,
                key: key.name,
                valueType: key.valueType,
                value: parseSupportingPropertyBagScalar(decodeSpreadsheetText(directText(valueElement)), key.valueType, bagIndex),
            });
        });
        return Object.freeze({ index: bagIndex, structureIndex, entries: Object.freeze(entries) });
    });
    assertRichCount(dataContainer, bags.length, 'supporting property bags');
    validateSupportingPropertyBagReferences(arrays, bags);
    return Object.freeze({ arrays: Object.freeze(arrays), bags: Object.freeze(bags) });
}
function validateSupportingPropertyBagReferences(arrays: readonly XlsxSupportingPropertyBagArrayModel[], bags: readonly XlsxSupportingPropertyBagModel[]): void {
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
function validateRichValueReferences(values: readonly XlsxRichValueModel[], arrays: readonly XlsxRichArrayModel[], bags: readonly XlsxSupportingPropertyBagModel[]): void {
    // MS-XLSX §2.6.157. Arrays can reference earlier arrays only. Compute each
    // transitive bound once, including for arrays shared by several rich values.
    const maxReference: number[] = [];
    for (const array of arrays) {
        let max = -1;
        for (const { value } of array.values) {
        if (typeof value !== 'object' || value === null) continue;
            if (value.kind === 'richValueReference') {
                if (value.index >= values.length)
                    throw new Error(`XLSX rich array value reference is out of range: ${value.index}`);
                max = Math.max(max, value.index);
            } else if (value.kind === 'richArrayReference') {
                max = Math.max(max, itemAt(maxReference, value.index));
            }
        }
        maxReference.push(max);
    }
    for (const richValue of values) {
        for (const { value } of richValue.entries) {
            if (typeof value !== 'object' || value.kind === 'error')
                continue;
            if (value.kind === 'richArrayReference') {
                const array = arrays[value.index];
                if (!array)
                    throw new Error(`XLSX rich array reference is out of range: ${value.index}`);
                if (itemAt(maxReference, value.index) >= richValue.index)
                    throw new Error(`XLSX rich array value reference ${maxReference[value.index]} must precede ${richValue.index}`);
            }
            if (value.kind === 'supportingPropertyBagReference' && !bags[value.index]) {
                throw new Error(`XLSX supporting property bag reference is out of range: ${value.index}`);
            }
        }
    }
}
function parseRichValueTypeFlags(entries: OoxmlArchiveEntries, partPath: string): RichFlagMap {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'rvTypesInfo');
    assertRichOrder(root, ['global', 'types', 'extLst']);
    const globalElement = directSingle(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'global');
    const typesElement = directSingle(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'types');
    const global = globalElement ? parseKeyFlagContainer(globalElement) : new Map<string, ReadonlyMap<string, boolean>>();
    const byType = new Map<string, ReadonlyMap<string, ReadonlyMap<string, boolean>>>();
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
function emptyTypeFlags(): RichFlagMap {
    return Object.freeze({ recognizedTypes: new Set<string>(), global: new Map<string, ReadonlyMap<string, boolean>>(),
        byType: new Map<string, ReadonlyMap<string, ReadonlyMap<string, boolean>>>() });
}
function parseKeyFlagContainer(parent: OoxmlXmlElement): ReadonlyMap<string, ReadonlyMap<string, boolean>> {
    assertRichOrder(parent, ['keyFlags', 'extLst']);
    const keyFlags = directSingle(parent, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'keyFlags');
    const result = new Map<string, ReadonlyMap<string, boolean>>();
    for (const key of keyFlags
        ? childOoxmlElements(keyFlags, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'key')
        : []) {
        const keyName = requiredString(key, 'name', 'rich value reserved key name');
        if (result.has(keyName))
            throw new Error(`XLSX rich value key flags are duplicated: ${keyName}`);
        const flags = new Map<string, boolean>();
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
function parseRichValues(entries: OoxmlArchiveEntries, partPath: string, structures: readonly XlsxRichValueStructureModel[], typeFlags: RichFlagMap): readonly XlsxRichValueModel[] {
    const root = parseRoot(entries, partPath, XLSX_RICH_VALUE_NAMESPACE, 'rvData');
    const values = childOoxmlElements(root, XLSX_RICH_VALUE_NAMESPACE, 'rv').map((element, index) => {
        const structureIndex = requiredUnsigned(element, 's', 'rich value structure index');
        const structure = structures[structureIndex];
        if (!structure)
            throw new Error(`XLSX rich value structure index is out of range: ${structureIndex}`);
        assertRichOrder(element, ['fb', 'v']);
        const fallbackElements = childOoxmlElements(element, XLSX_RICH_VALUE_NAMESPACE, 'fb');
        if (fallbackElements.length > 1)
            throw new Error(`XLSX rich value ${index} has duplicate fallback values`);
        const valueElements = childOoxmlElements(element, XLSX_RICH_VALUE_NAMESPACE, 'v');
        if (valueElements.length !== structure.keys.length) {
            throw new Error(`XLSX rich value ${index} value count ${valueElements.length} does not match ${structure.keys.length}`);
        }
        const richEntries = valueElements.map((valueElement, valueIndex) => {
            const key = itemAt(structure.keys, valueIndex);
            const raw = directText(valueElement);
            const value = parseRichScalar(decodeSpreadsheetText(raw), key.valueType, index);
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
        if (display && (display.valueType !== 'string' || typeof display.value !== 'string'))
            throw new Error('XLSX rich value _DisplayString must be a string');
        if (icon && (icon.valueType !== 'string' || typeof icon.value !== 'string'))
            throw new Error('XLSX rich value _Icon must be a string');
        return Object.freeze({
            index,
            structureIndex,
            type: structure.type,
            unknownType: !typeFlags.recognizedTypes.has(structure.type),
            ...(fallbackElements[0] ? { fallback: parseFallback(fallbackElements[0]) } : {}),
            entries: Object.freeze(richEntries),
            ...(display && typeof display.value === 'string' ? { displayText: display.value } : {}),
            ...(icon && typeof icon.value === 'string' ? { icon: Object.freeze({ kind: 'named' as const, value: icon.value }) } : {}),
        });
    });
    assertRichCount(root, values.length, 'rich values');
    return Object.freeze(values);
}
function visibilityFor(typeFlags: RichFlagMap, type: string, key: string): XlsxRichValueVisibility {
    const global = typeFlags.global.get(key);
    const specific = typeFlags.byType.get(type)?.get(key);
    const flag = (name: string) => specific?.get(name) ?? global?.get(name) ?? false;
    return Object.freeze({
        showInCardView: flag('ShowInCardView'),
        showInDotNotation: flag('ShowInDotNotation'),
        showInAutoComplete: flag('ShowInAutoComplete'),
        excludeFromFile: flag('ExcludeFromFile'),
        excludeFromCalculationComparison: flag('ExcludeFromCalcComparison'),
    });
}
function parseRichScalar(raw: string, type: XlsxRichValueValueType, currentIndex: number): XlsxRichValueScalar {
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
function parseFallback(element: OoxmlXmlElement): NonNullable<XlsxRichValueModel['fallback']> {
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
function validateMetadataRecordValues(model: XlsxMetadataModel): void {
    const futureByName = new Map(model.futureMetadata.map((future) => [future.name, future]));
    const richFuture = futureByName.get(XLSX_RICH_VALUE_METADATA_NAME);
    for (const { richValueIndex } of richFuture?.blocks ?? []) {
        if (richValueIndex===undefined || !model.richValues?.values[richValueIndex])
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
            if (record.type.name === 'XLMDX') {
                if (!model.mdxMetadata?.[record.valueIndex])
                    throw new Error('XLSX XLMDX metadata index is out of range: '+record.valueIndex);
                continue;
            }
            const future = futureByName.get(record.type.name);
            if (!future || !future.blocks[record.valueIndex]) {
                throw new Error(`XLSX future metadata index is out of range for ${record.type.name}: ${record.valueIndex}`);
            }
        }
    }
}
function optionalSingleRelationship(packageModel: OoxmlPackageModel, sourcePart: string, type: string, label: string): OoxmlPackageRelationship | undefined {
    const relationships = packageModel.relationshipSets.find(({ sourcePart: source }) => source === sourcePart)?.relationships
        .filter((relationship) => relationship.type === type) ?? [];
    if (relationships.length > 1)
        throw new Error(`XLSX ${label} relationship is duplicated`);
    return relationships[0];
}
function requiredSingleRelationship(packageModel: OoxmlPackageModel, sourcePart: string, type: string, label: string): OoxmlPackageRelationship {
    const relationship = optionalSingleRelationship(packageModel, sourcePart, type, label);
    if (!relationship)
        throw new Error(`XLSX ${label} relationship is missing from ${sourcePart}`);
    return relationship;
}
function requiredRelatedPart(entries: OoxmlArchiveEntries, packageModel: OoxmlPackageModel, relationship: Pick<OoxmlPackageRelationship,'targetMode'|'resolvedTarget'>, contentType: string, label: string): string {
    if (relationship.targetMode !== 'Internal')
        throw new Error(`XLSX ${label} relationship must be internal`);
    if (!entries.has(relationship.resolvedTarget))
        throw new Error(`XLSX ${label} relationship target is missing: ${relationship.resolvedTarget}`);
    const actual = contentTypeForPart(packageModel, relationship.resolvedTarget);
    if (actual?.toLowerCase() !== contentType.toLowerCase())
        throw new Error(`XLSX ${label} content type is invalid: ${actual ?? '<missing>'}`);
    return relationship.resolvedTarget;
}
function contentTypeForPart(packageModel: OoxmlPackageModel, partPath: string): string | undefined {
    const override = packageModel.contentTypes.overrides[`/${partPath}`];
    if (override)
        return override;
    const dot = partPath.lastIndexOf('.');
    return dot < 0 ? undefined : packageModel.contentTypes.defaults[partPath.slice(dot + 1).toLowerCase()];
}
function parseRoot(entries: OoxmlArchiveEntries, partPath: string, namespaceUri: string, localName: string): OoxmlXmlElement {
    const tree = inspectXlsxPartTree(entries, partPath);
    const document = localName === 'metadata' ? processMarkupCompatibility(tree, SUPPORTED_XLSX_NAMESPACES) : tree;
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return itemAt(roots, 0);
}
function directSingle(parent: OoxmlXmlElement, namespaceUri: string, localName: string): OoxmlXmlElement | undefined {
    const matches = childOoxmlElements(parent, namespaceUri, localName);
    if (matches.length > 1)
        throw new Error(`XLSX ${localName} element is duplicated`);
    return matches[0];
}
function richValueType(value: string): XlsxRichValueValueType {
    const mapped: Readonly<Record<string, XlsxRichValueValueType>> = {
        d: 'number', i: 'integer', b: 'boolean', e: 'error', s: 'string',
        r: 'richValueReference', a: 'richArrayReference', spb: 'supportingPropertyBagReference',
    };
    const result = mapped[value];
    if (result===undefined || !Object.hasOwn(mapped, value))
        throw new Error(`XLSX rich value type is invalid: ${value}`);
    return result;
}
function richArrayValueType(value: string): XlsxRichArrayValueType {
    const type = richValueType(value);
    if (type === 'supportingPropertyBagReference') {
        throw new Error(`XLSX rich array value type is invalid: ${value}`);
    }
    return type;
}
function supportingPropertyBagValueType(value: string): XlsxSupportingPropertyBagValueType {
    const mapped: Readonly<Record<string, XlsxSupportingPropertyBagValueType>> = {
        d: 'number', i: 'integer', b: 'boolean', s: 'string',
        spb: 'supportingPropertyBagReference', spba: 'supportingPropertyBagArrayReference',
    };
    const result = mapped[value];
    if (result===undefined || !Object.hasOwn(mapped, value))
        throw new Error(`XLSX supporting property bag value type is invalid: ${value}`);
    return result;
}
function supportingPropertyBagArrayValueType(value: string): Exclude<XlsxSupportingPropertyBagValueType, 'supportingPropertyBagArrayReference'> {
    const type = supportingPropertyBagValueType(value);
    if (type === 'supportingPropertyBagArrayReference') {
        throw new Error(`XLSX supporting property bag array value type is invalid: ${value}`);
    }
    return type;
}
function parseRichArrayScalar(raw: string, type: XlsxRichArrayValueType, currentArrayIndex: number): XlsxRichValueScalar {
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
function parseSupportingPropertyBagScalar(raw: string, type: XlsxSupportingPropertyBagValueType, currentBagIndex: number): XlsxSupportingPropertyBagValue {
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
function requiredString(element: OoxmlXmlElement, name: string, label: string): string {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined || value.length === 0)
        throw new Error(`XLSX ${label} is required`);
    return value;
}
function requiredUnsigned(element: OoxmlXmlElement, name: string, label: string): number {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined)
        throw new Error(`XLSX ${label} is required`);
    return unsignedInteger(value, label);
}
function optionalUnsigned(element: OoxmlXmlElement, name: string, label: string): number | undefined {
    const value = getOoxmlAttribute(element, undefined, name);
    return value === undefined ? undefined : unsignedInteger(value, label);
}
function unsignedInteger(raw: string, label: string): number {
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX ${label} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${label} is out of range: ${raw}`);
    return value;
}
function signedInteger(raw: string, label: string): number {
    if (!/^-?\d+$/u.test(raw))
        throw new Error(`XLSX ${label} must be an integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value))
        throw new Error(`XLSX ${label} is out of range: ${raw}`);
    return value;
}
function finiteNumber(raw: string, label: string): number {
    if (raw.trim() === '')
        throw new Error(`XLSX ${label} is empty`);
    const value = Number(raw);
    if (!Number.isFinite(value))
        throw new Error(`XLSX ${label} must be finite: ${raw}`);
    return value;
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    return raw === undefined ? fallback : lexicalBoolean(raw, `metadata ${name}`);
}
function requiredBoolean(element: OoxmlXmlElement, name: string, label: string): boolean {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        throw new Error(`XLSX ${label} is required`);
    return lexicalBoolean(raw, label);
}
function lexicalBoolean(raw: string, label: string): boolean {
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX ${label} must be a boolean: ${raw}`);
}
// Required by MS-XLSX §§5.20–5.21. The ISO metadata containers use optional counts.
function assertRichCount(element: OoxmlXmlElement, actual: number, label: string) {
    const declared = requiredUnsigned(element, 'count', label + ' count');
    if (declared !== actual)
        throw new Error(`XLSX ${label} count ${declared} does not match ${actual}`);
    const items: Readonly<Record<string, string>> = { rvData: 'rv', rvStructures: 's', arrayData: 'a', spbStructures: 's', spbData: 'spb', spbArrays: 'a' };
    const key = items[element.name.localName];
    if (!key) throw new Error('Unknown XLSX rich value container: '+element.name.localName);
    assertRichOrder(element, [key, 'extLst']);
}
function assertRichOrder(element: OoxmlXmlElement, names: string[]) {
    let prior = -1;
    for (const child of childOoxmlElements(element)) {
        if (child.name.namespaceUri !== element.name.namespaceUri) continue;
        const index = names.indexOf(child.name.localName);
        if (index < prior || index === -1 || (index === prior && child.name.localName === 'extLst'))
            throw new Error(`XLSX ${element.name.localName} has unexpected or out-of-order ${child.name.localName}`);
        prior = index;
    }
}
function assertCount(element: OoxmlXmlElement, actual: number, label: string): void {
    const raw = getOoxmlAttribute(element, undefined, 'count');
    if (raw === undefined)
        return;
    const declared = unsignedInteger(raw, `${label} count`);
    if (declared !== actual)
        throw new Error(`XLSX ${label} count ${declared} does not match ${actual}`);
}
function directText(element: OoxmlXmlElement): string {
    return element.children.map(nodeText).join('');
}
function nodeText(node: OoxmlXmlNode): string {
    if (node.kind === 'text' || node.kind === 'cdata')
        return node.value;
    if (node.kind === 'element')
        throw new Error(`XLSX rich value scalar cannot contain ${node.name.qualifiedName}`);
    return '';
}
function errorCode(raw: string): string {
    if (!/^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|UNKNOWN!|CONNECT!|BUSY!|PYTHON!|EXTERNAL!)$/u.test(raw)) {
        throw new Error(`XLSX rich value error code is invalid: ${raw}`);
    }
    return raw;
}
