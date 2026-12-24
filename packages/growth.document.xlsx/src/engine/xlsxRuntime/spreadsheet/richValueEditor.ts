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
import { isList } from './array.js';
import type {
  SupportingPropertyBagParts, WorksheetCellTarget, XlsxMetadataModel,
  XlsxPackageInspection, XlsxRichArrayResourceEdit, XlsxRichArrayValueType, XlsxRichEditValue,
  XlsxRichValueCatalogModel, XlsxRichValueEdit, XlsxRichValueEntryEdit, XlsxRichValueFallbackEdit,
  XlsxRichValueResourceEdit, XlsxRichValueResourcesEdit, XlsxRichValueValueType,
  XlsxSupportingPropertyBagArrayResourceEdit, XlsxSupportingPropertyBagResourceEdit,
  XlsxSupportingPropertyBagValueType, XlsxWorksheetRichValueEdit,
} from './spreadsheetTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import * as path from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellReference } from './cellReference.js';
import { writeXlsxTypedCellContent } from './cellContent.js';
import { XLSX_RICH_VALUE_METADATA_EXTENSION, XLSX_RICH_VALUE_METADATA_NAME, XLSX_RICH_VALUE_NAMESPACE, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, XLSX_RICH_VALUE_RELATIONSHIP, XLSX_RICH_VALUE_STRUCTURE_RELATIONSHIP, XLSX_RICH_ARRAY_RELATIONSHIP, XLSX_SUPPORTING_PROPERTY_BAG_RELATIONSHIP, XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_RELATIONSHIP, XLSX_RICH_VALUE_CONTENT_TYPE, XLSX_RICH_VALUE_STRUCTURE_CONTENT_TYPE, XLSX_RICH_ARRAY_CONTENT_TYPE, XLSX_SUPPORTING_PROPERTY_BAG_CONTENT_TYPE, XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_CONTENT_TYPE, parseXlsxMetadataModel, xlsxMetadataBlock, xlsxRichValueIndex, } from './metadata.js';
import { encodeSpreadsheetText } from './spreadsheetText.js';
import { internXlsxMetadataBlock } from './metadataEditor.js';
import { inspectXlsxPackage } from './package.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { RICH_RELATIONS_TYPE, RICH_RELATIONS_CONTENT, RICH_RELATIONS_NAMESPACE } from './metadata.js';
import { applyXlsxWorksheetTypedCellEdit } from './worksheetGridEditor.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';
import { linkWorksheetImage, storeWorksheetImage } from './worksheetImageMedia.js';
import { allocateXlsxPartPath, allocateXlsxRelationshipId, ensureXlsxMetadataPart, } from './metadataPackage.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { selectedSheetData, ensureXlsxCell, ensureXlsxRow, updateXlsxWorksheetDimension, } from './worksheetGridXml.js';
import { clearDisplayImage, writeDisplayImage } from './displayImageEditor.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
function ensureRichPartLinks(entries: Map<string, Uint8Array>, source: string, {data, structure, relations}: Partial<XlsxRichValueCatalogModel['parts']>) {
    const existing = readXlsxPackageGraph(entries).relationshipSets.find(item => item.sourcePart === source)?.relationships ?? [];
    const ids = existing.map(item => item.id);
    const upsert: Array<{id:string;type:string;target:string;targetMode:'Internal'}> = [];
    for (const [part, type, base] of [
        [data, XLSX_RICH_VALUE_RELATIONSHIP, 'rRichValues'],
        [structure, XLSX_RICH_VALUE_STRUCTURE_RELATIONSHIP, 'rRichValueStructures'],
        [relations, RICH_RELATIONS_TYPE, 'rRichValueRel'],
    ] as const) {
        if (!part || existing.some(item => item.type === type)) continue;
        const id = allocateXlsxRelationshipId(ids, base);
        ids.push(id);
        upsert.push({id, type, target:path.posix.relative(path.posix.dirname(source),part), targetMode:'Internal'});
    }
    if (upsert.length) updateOoxmlRelationships(entries, source, {upsert: upsert}, xlsxPartDrafts(entries));
}
export function applyXlsxInsertCellImageEdit(entries: Map<string, Uint8Array>, edit: Parameters<typeof writeDisplayImage>[1] & {storage?: 'richValue'|'displayImage'}) {
    const inspection = inspectXlsxPackage(entries);
    const cell = edit.cell;
    parseXlsxCellReference(cell);
    const workbook = parseXlsxWorkbookModel(entries);
    const worksheet = workbook.sheets.find((item) => item.id === edit.sheetId);
    if (worksheet?.kind !== 'worksheet') throw new Error('XLSX cell pictures require a worksheet');
    const alt = edit.alt ?? '';
    if (typeof alt !== 'string' || alt.length > 1_024 || /[\x00-\x08\x0B\x0C\x0E-\x1F]/u.test(alt))
        throw new TypeError('XLSX cell picture alternative text is invalid');

    if (edit.storage!==undefined && !['richValue','displayImage'].includes(edit.storage)) throw new TypeError('Invalid XLSX cell image storage');
    if (edit.storage==='displayImage' || inspection.displayImages) {
        const prior = parseXlsxWorksheetModel(entries,edit.sheetId,undefined,{workbook}).cells.find(item=>item.reference===cell);
        if (edit.storage==='displayImage' || (edit.storage===undefined && !prior?.metadata?.richValue)) {
            if (prior?.metadata?.richValue) applyXlsxWorksheetRichValueEdit(entries,{sheetId:edit.sheetId,cell,richValue:null});
            return writeDisplayImage(entries,edit,inspection,workbook.sheets,prior?.displayImage);
        }
        if (edit.storage==='richValue' && prior?.displayImage?.picture && !prior.displayImage.derived)
            clearDisplayImage(entries,edit.sheetId,cell,inspection,workbook.sheets,prior.displayImage);
    }
    // The cell is an ordinary rich value with a standard error fallback on older readers.
    applyXlsxWorksheetTypedCellEdit(entries, { sheetId:edit.sheetId, cell,
        content:{kind:'error',code:'#VALUE!'} });
    const type = '_localImage';
    const imageId = { key:'_rvRel:LocalImageIdentifier', valueType:'integer' as const, value:0 };
    const picture: XlsxRichValueEdit = { type, entries:[
        imageId,
        { key:'CalcOrigin', valueType:'integer', value:5 },
        { key:'Text', valueType:'string', value:alt },
    ] };
    const metadata = ensureRichValueCatalog(entries, inspection, picture);
    const parts = metadata.richValues?.parts;
    if (!parts) throw new Error('XLSX rich image catalog is missing');
    const data = parts.data;
    const part = parts.relations ?? allocateXlsxPartPath(entries, path.posix.dirname(data), 'richValueRel');
    const r = OOXML_NAMESPACE.relationshipAttributes;
    let document: OoxmlXmlDocument;
    if (parts.relations) document = readXlsxPartTree(entries, part);
    else {
        const xml = `<richValueRels xmlns="${RICH_RELATIONS_NAMESPACE}" xmlns:r="${r}"/>`;
        document = parseOoxmlXml(xml, part);
        writeXlsxPartTree(entries, part, document);
        updateOoxmlContentTypes(entries, { overrides:{ [part]:RICH_RELATIONS_CONTENT } }, xlsxPartDrafts(entries));
        ensureRichPartLinks(entries, data, {relations:part});
    }
    // Some readers discover local pictures directly from the workbook. Both paths must name the same parts.
    ensureRichPartLinks(entries, inspection.parts.workbook, {data, structure:parts.structure, relations:part});
    const root = rootElement(document, RICH_RELATIONS_NAMESPACE, 'richValueRels', part);
    const media = storeWorksheetImage(entries, inspection.parts.workbook, edit);
    const id = linkWorksheetImage(entries, part, media, inspection.profile);
    imageId.value = childOoxmlElements(root, RICH_RELATIONS_NAMESPACE, 'rel').length;
    const bindings = root.attributes.filter(attr => attr.name.namespaceUri === OOXML_NAMESPACE.xmlns);
    let prefix = bindings.find(attr => attr.name.prefix === 'xmlns' && attr.value === r)?.name.localName ?? 'r';
    if (!bindings.some(attr => attr.name.prefix === 'xmlns' && attr.name.localName === prefix && attr.value === r)) {
        while (bindings.some(attr => attr.name.prefix === 'xmlns' && attr.name.localName === prefix)) prefix += 'R';
        setOoxmlAttribute(root, ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), r);
    }
    root.children.splice(extensionInsertionIndex(root), 0,
        ooxmlElement(ooxmlName(root.name.prefix,'rel',RICH_RELATIONS_NAMESPACE), [{name:ooxmlName(prefix,'id',r),value:id}]));
    writeXlsxPartTree(entries, part, document);
    applyXlsxWorksheetRichValueEdit(entries, {sheetId:edit.sheetId,cell,richValue:picture});
    invalidateXlsxCalculationChain(entries);
}

/** Applies one copy-on-write rich-value edit and compacts orphaned vm/rv records on clear. */
export function applyXlsxWorksheetRichValueEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetRichValueEdit): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    if (!edit.sheetId)
        throw new TypeError('XLSX rich value sheetId must not be empty');
    const cellReference = parseXlsxCellReference(edit.cell);
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose rich-value cells`);
    if (edit.richValue===null && (inspection.displayImages)?.partPath) {
        const prior = parseXlsxWorksheetModel(entries,edit.sheetId,undefined,{workbook}).cells.find(item=>item.reference===edit.cell);
        if (!prior?.metadata?.richValue && clearDisplayImage(entries,edit.sheetId,edit.cell,inspection,workbook.sheets,prior?.displayImage))
            return Object.freeze(diffXlsxPartState(before,entries));
    }
    let metadata = parseXlsxMetadataModel(entries);
    if (edit.richValue === null && !metadata?.richValues)
        return Object.freeze([]);
    if (edit.richValue) {
        validateRichValueShape(edit.richValue);
        metadata = ensureRichValueCatalog(entries, inspection, edit.richValue);
    }
    if (!metadata?.richValues)
        throw new Error('XLSX rich value metadata catalog is unavailable');
    const metadataType = metadata.types.find(({ name }) => name === XLSX_RICH_VALUE_METADATA_NAME);
    if (!metadataType)
        throw new Error('XLSX rich value metadata type XLRICHVALUE is missing');
    const target = worksheetCell(entries, sheet.partPath, inspection.profile.spreadsheetml, cellReference.row, edit.cell);
    const existingVm = unsignedCellAttribute(target.cell, 'vm');
    const originalRecords = xlsxMetadataBlock(metadata.valueMetadata, existingVm)?.records ?? [];
    const retainedRecords = originalRecords.filter(({ typeIndex }) => typeIndex !== metadataType.index);
    if (edit.richValue === null) {
        if (retainedRecords.length === originalRecords.length)
            return Object.freeze([]);
        const { document, root } = metadataDocument(entries, metadata);
        const nextVm = retainedRecords.length
            ? internXlsxMetadataBlock(root, 'valueMetadata', metadata.valueMetadata, retainedRecords, metadata.indexBase)
            : undefined;
        writeXlsxPartTree(entries, metadata.partPath, document);
        setOoxmlAttribute(target.cell, ooxmlName('', 'vm', ''), nextVm === undefined ? undefined : String(nextVm));
        writeWorksheet(entries, target, inspection.profile.spreadsheetml);
        compactXlsxValueMetadata(entries, metadata);
        parseXlsxMetadataModel(entries);
        return Object.freeze(diffXlsxPartState(before, entries));
    }
    const resolvedEdit = edit.richValue.resources
        ? materializeRichValueResources(entries, metadata, edit.richValue)
        : resolveExistingRichValueReferences(edit.richValue);
    metadata = parseXlsxMetadataModel(entries);
    if (!metadata?.richValues)
        throw new Error('XLSX rich value catalog disappeared after resource materialization');
    const structure = validateRichValueEdit(resolvedEdit, metadata);
    const richDocument = readXlsxPartTree(entries, richCatalog(metadata).parts.data);
    const richRoot = rootElement(richDocument, XLSX_RICH_VALUE_NAMESPACE, 'rvData', richCatalog(metadata).parts.data);
    const richElements = childOoxmlElements(richRoot, XLSX_RICH_VALUE_NAMESPACE, 'rv');
    // Other sheet roots, rich values, and rich arrays can all refer to the old record.
    const richValueIndex: number = richElements.length;
    richRoot.children.splice(extensionInsertionIndex(richRoot), 0, createRichValueElement(richRoot, structure.index, resolvedEdit));
    setOoxmlAttribute(richRoot, ooxmlName('', 'count', ''), String(richValueIndex + 1));
    writeXlsxPartTree(entries, richCatalog(metadata).parts.data, richDocument);
    const { document, root } = metadataDocument(entries, metadata);
    const future = ensureRichValueFutureMetadata(root);
    const blocks = childOoxmlElements(future, root.name.namespaceUri, 'bk');
    future.children.push(createRichValueBinding(root, richValueIndex));
    setOoxmlAttribute(future, ooxmlName('', 'count', ''), String(blocks.length + 1));
    const vmIndex = internXlsxMetadataBlock(root, 'valueMetadata', metadata.valueMetadata, [
        ...retainedRecords, { typeIndex: metadataType.index, valueIndex: blocks.length, type: metadataType },
    ], metadata.indexBase);
    writeXlsxPartTree(entries, metadata.partPath, document);
    setOoxmlAttribute(target.cell, ooxmlName('', 'vm', ''), String(vmIndex));
    if (!firstOoxmlElement(target.cell, inspection.profile.spreadsheetml, 'v')
        && !firstOoxmlElement(target.cell, inspection.profile.spreadsheetml, 'is')) {
        writeXlsxTypedCellContent(target.cell, inspection.profile.spreadsheetml, { kind: 'error', code: '#VALUE!' }, undefined, workbook.properties.dateSystem, edit.cell);
    }
    writeWorksheet(entries, target, inspection.profile.spreadsheetml);
    const updatedMetadata = parseXlsxMetadataModel(entries);
    if (!updatedMetadata)
        throw new Error('XLSX rich value metadata disappeared after edit');
    compactXlsxValueMetadata(entries, updatedMetadata);
    parseXlsxMetadataModel(entries);
    return Object.freeze(diffXlsxPartState(before, entries));
}
// MS-XLSX §2.3.6.1.3.6. Assign an error to the changed formula cache,
// without compacting imported rich values or discarding other vm records.
type FieldError = {field:string;propagated:boolean};
export function prepareFieldErrorCaches(entries: Map<string, Uint8Array>, inspection: XlsxPackageInspection, errors: readonly FieldError[]) {
    if (!errors.length) return;
    const definitions = new Map<string,XlsxRichValueEdit>();
    const identity = ({field,propagated}: FieldError) => (propagated ? '1' : '0') + field;
    for (const detail of errors) {
        const id = identity(detail);
        if (definitions.has(id)) continue;
        definitions.set(id,{type:'_error', entries:[
            {key:'errorType',valueType:'integer',value:12},
            {key:'field',valueType:'string',value:detail.field},
            ...(detail.propagated ? [{key:'propagated',valueType:'boolean' as const,value:true}] : []),
        ]});
    }
    let catalog:XlsxMetadataModel|undefined;
    const shapes = new Map([...definitions.values()].map(edit => [edit.entries.length,edit]));
    for (const edit of shapes.values()) catalog = ensureRichValueCatalog(entries,inspection,edit);
    if (!catalog?.richValues) throw new Error('XLSX rich value catalog is missing');
    const metadata=catalog, values=catalog.richValues;
    const type = metadata.types.find((type) => type.name === XLSX_RICH_VALUE_METADATA_NAME);
    if (!type) throw new Error('XLSX rich error metadata type is missing');
    const {document,root} = metadataDocument(entries,metadata);
    const future = ensureRichValueFutureMetadata(root);
    const path = values.parts.data;
    const rich = readXlsxPartTree(entries,path);
    const data = rootElement(rich,XLSX_RICH_VALUE_NAMESPACE,'rvData',path);
    let index = values.values.length;
    let count = childOoxmlElements(future,root.name.namespaceUri,'bk').length;
    const records = new Map<string,import('./spreadsheetTypes.js').XlsxMetadataRecordModel>();
    // A later edit may need a previously generated field. Reuse only an
    // exact typed binding, never an opaque extension or another error type.
    const existing = metadata.futureMetadata.find((section)=>section.name===type.name)?.blocks ?? [];
    for (const [valueIndex,block] of existing.entries()) {
        const value = block.richValueIndex===undefined ? undefined : values.values[block.richValueIndex];
        if (value?.type !== '_error' || value.fallback) continue;
        const [error,field,flag] = value.entries;
        if (error?.value !== 12 || field?.key !== 'field' || typeof field.value!=='string') continue;
        const key = identity({field:field.value,propagated:flag?.value===true});
        const edit = definitions.get(key);
        if (edit && edit.entries.length===value.entries.length && edit.entries.every((entry,i)=>{
            const prior = itemAt(value.entries, i);
            return entry.key===prior.key && entry.valueType===prior.valueType && entry.value===prior.value;
        })) records.set(key,{type,typeIndex:type.index,valueIndex});
    }
    for (const [key,edit] of definitions) {
        if (records.has(key)) continue;
        const structure = validateRichValueEdit(edit,metadata);
        data.children.splice(extensionInsertionIndex(data),0,createRichValueElement(data,structure.index,edit));
        future.children.push(createRichValueBinding(root,index++));
        records.set(key,{type,typeIndex:type.index,valueIndex:count++});
    }
    let bound = 0;
    return {
        bind(cell: OoxmlXmlElement,detail: FieldError) {
            bound++;
            const vm = unsignedCellAttribute(cell,'vm');
            const block = xlsxMetadataBlock(metadata.valueMetadata,vm);
            if (vm !== undefined && (!block || block.records.some((record)=>record.typeIndex===type.index)))
                throw new Error('Cannot replace unrelated XLSX value metadata with a field error');
            const record = records.get(identity(detail));
            if (!record) throw new Error('Unknown XLSX field error binding');
            const merged = [...(block?.records ?? []),record];
            const next = internXlsxMetadataBlock(root,'valueMetadata',metadata.valueMetadata,merged,metadata.indexBase);
            setOoxmlAttribute(cell,ooxmlName('','vm',''),String(next));
        },
        finish() {
            if (bound !== errors.length) throw new Error('XLSX field error target missing from worksheet');
            if (index !== values.values.length) {
                setOoxmlAttribute(data,ooxmlName('','count',''),String(index));
                setOoxmlAttribute(future,ooxmlName('','count',''),String(count));
                writeXlsxPartTree(entries,path,rich);
            }
            writeXlsxPartTree(entries,metadata.partPath,document);
        },
    };
}
function validateRichValueShape(edit: XlsxRichValueEdit): void {
    if (!edit.type)
        throw new TypeError('XLSX rich value type must not be empty');
    if (!isList(edit.entries) || edit.entries.length === 0) {
        throw new TypeError('XLSX rich value entries must not be empty');
    }
    const keys = new Set<string>();
    for (const entry of edit.entries) {
        richValueTypeCode(entry.valueType);
        if (!entry.key || keys.has(entry.key))
            throw new TypeError(`XLSX rich value key is empty or duplicated: ${entry.key}`);
        keys.add(entry.key);
        validateRichValueEntry(entry);
    }
    if (edit.fallback)
        validateFallback(edit.fallback);
    if (edit.resources)
        validateRichValueResourcesShape(edit.resources);
}
function validateRichValueResourcesShape(resources: XlsxRichValueResourcesEdit): void {
    const ids = new Set<string>();
    const register = (id: string, label: string) => {
        if (!id || ids.has(id))
            throw new TypeError(`XLSX rich resource ${label} id is empty or duplicated: ${id}`);
        ids.add(id);
    };
    for (const value of resources.richValues ?? []) {
        register(value.id, 'rich value');
        validateRichValueShape({ type: value.type, ...optionalField('fallback', value.fallback), entries: value.entries });
    }
    for (const array of resources.arrays ?? []) {
        register(array.id, 'array');
        if (!Number.isSafeInteger(array.rows) || array.rows < 1 || array.rows > 1_048_576
            || !Number.isSafeInteger(array.columns) || array.columns < 1 || array.columns > 16_384) {
            throw new RangeError(`XLSX rich array dimensions are invalid: ${array.rows}x${array.columns}`);
        }
        if (array.rows * array.columns !== array.values.length) {
            throw new RangeError(`XLSX rich array ${array.id} value count does not match ${array.rows}x${array.columns}`);
        }
        for (const [index, value] of array.values.entries()) {
            validateTypedRichResourceValue(value.valueType, value.value, `rich array ${array.id}[${index}]`);
        }
    }
    for (const array of resources.supportingPropertyBagArrays ?? []) {
        register(array.id, 'supporting property bag array');
        if (!array.values.length)
            throw new TypeError(`XLSX supporting property bag array ${array.id} must not be empty`);
        for (const [index, value] of array.values.entries()) {
            if (isNestedBagArray(value.valueType))
                throw new TypeError('XLSX invalid nested supporting property bag array item');
            validateTypedSupportingValue(value.valueType, value.value, `supporting property bag array ${array.id}[${index}]`);
        }
    }
    for (const bag of resources.supportingPropertyBags ?? []) {
        register(bag.id, 'supporting property bag');
        if (bag.entries.length === 0)
            throw new TypeError(`XLSX supporting property bag ${bag.id} must not be empty`);
        const keys = new Set<string>();
        for (const entry of bag.entries) {
            if (!entry.key || keys.has(entry.key))
                throw new TypeError(`XLSX supporting property bag key is empty or duplicated: ${entry.key}`);
            keys.add(entry.key);
            validateTypedSupportingValue(entry.valueType, entry.value, `supporting property bag ${bag.id}.${entry.key}`);
        }
    }
}
function isNestedBagArray(type: XlsxSupportingPropertyBagValueType) {
    return type === 'supportingPropertyBagArrayReference';
}

function validateTypedRichResourceValue(type: XlsxRichArrayValueType, value: XlsxRichEditValue, label: string): void {
    if (richValueTypeCode(type) === 'spb') throw new TypeError('XLSX invalid rich array item: ' + label);
    validateTypedValue(type, value, label);
}
function validateTypedSupportingValue(type: XlsxSupportingPropertyBagValueType, value: XlsxRichEditValue, label: string): void {
    supportingPropertyBagTypeCode(type);
    validateTypedValue(type, value, label);
}
function validateTypedValue(type: string, value: XlsxRichEditValue, label: string): void {
    if (type === 'number') {
        if (typeof value !== 'number' || !Number.isFinite(value))
            throw new TypeError(`XLSX ${label} must be a finite number`);
    }
    else if (type === 'integer') {
        if (typeof value !== 'number' || !Number.isSafeInteger(value))
            throw new TypeError(`XLSX ${label} must be an integer`);
    }
    else if (type === 'boolean') {
        if (typeof value !== 'boolean')
            throw new TypeError(`XLSX ${label} must be a boolean`);
    }
    else if (type === 'string' || type === 'error') {
        if (typeof value !== 'string')
            throw new TypeError(`XLSX ${label} must be text`);
    }
    else {
        validateRichResourceReference(value, label);
    }
}
function validateRichResourceReference(value: XlsxRichEditValue, label: string): void {
    if (typeof value === 'number') {
        if (!Number.isSafeInteger(value) || value < 0)
            throw new TypeError(`XLSX ${label} reference must be non-negative`);
        return;
    }
    if (!value || typeof value !== 'object'
        || (value.kind !== 'local' && value.kind !== 'existing')) {
        throw new TypeError(`XLSX ${label} must be a local or existing resource reference`);
    }
    if (value.kind === 'local' && !value.id)
        throw new TypeError(`XLSX ${label} local resource id must not be empty`);
    if (value.kind === 'existing' && (!Number.isSafeInteger(value.index) || value.index < 0)) {
        throw new TypeError(`XLSX ${label} existing resource index must be non-negative`);
    }
}
function resolveExistingRichValueReferences(edit: XlsxRichValueEdit): XlsxRichValueEdit {
    return {
        type: edit.type,
        ...(edit.fallback ? { fallback: edit.fallback } : {}),
        entries: edit.entries.map((entry) => ({
            ...entry,
            value: typeof entry.value === 'object'
                ? entry.value.kind === 'existing'
                    ? entry.value.index
                    : (() => { throw new Error(`XLSX local rich resource reference requires resources: ${entry.value.id}`); })()
                : entry.value,
        })),
    };
}
function readRichMetadata(entries: Map<string, Uint8Array>) {
    const metadata = parseXlsxMetadataModel(entries);
    if (!metadata) throw new Error('Missing XLSX metadata after rich value update');
    return metadata;
}
function richCatalog(metadata:XlsxMetadataModel) {
    if (!metadata.richValues) throw new Error('XLSX rich value catalog is unavailable');
    return metadata.richValues;
}
function materializeRichValueResources(entries: Map<string, Uint8Array>, initialMetadata: XlsxMetadataModel, edit: XlsxRichValueEdit): XlsxRichValueEdit {
    const resources = edit.resources;
    if (!resources) return edit;
    validateRichValueResourcesShape(resources);
    const richResources = topologicalRichValueResources(resources);
    const bagResources = topologicalSupportingPropertyBags(resources);
    let metadata = initialMetadata;
    for (const resource of richResources) {
        ensureRichValueStructure(entries, metadata, {
            type: resource.type,
            ...(resource.fallback ? { fallback: resource.fallback } : {}),
            entries: resource.entries,
        });
        metadata = readRichMetadata(entries);
    }
    let arrayPart: string | undefined;
    let bagParts: SupportingPropertyBagParts | undefined;
    if ((resources.arrays?.length ?? 0) > 0) {
        arrayPart = ensureRichArrayPart(entries, metadata);
        metadata = readRichMetadata(entries);
    }
    if ((bagResources.length + (resources.supportingPropertyBagArrays?.length ?? 0)) > 0) {
        bagParts = ensureSupportingPropertyBagParts(entries, metadata);
        metadata = readRichMetadata(entries);
    }
    const richIndexes = new Map<string, number>();
    richResources.forEach((resource, index) => richIndexes.set(resource.id, richCatalog(metadata).values.length + index));
    const arrayIndexes = new Map<string, number>();
    (resources.arrays ?? []).forEach((resource, index) => arrayIndexes.set(resource.id, richCatalog(metadata).arrays.length + index));
    const bagIndexes = new Map<string, number>();
    bagResources.forEach((resource, index) => bagIndexes.set(resource.id, richCatalog(metadata).supportingPropertyBags.length + index));
    const bagArrayIndexes = new Map<string, number>();
    (resources.supportingPropertyBagArrays ?? []).forEach((resource, index) => bagArrayIndexes.set(resource.id, richCatalog(metadata).supportingPropertyBagArrays.length + index));
    if (arrayPart && resources.arrays) {
        appendRichArrayResources(entries, arrayPart, resources.arrays, richIndexes, arrayIndexes, metadata);
    }
    if (bagParts) {
        appendSupportingPropertyBagResources(entries, bagParts, metadata, bagResources, resources.supportingPropertyBagArrays ?? [], bagIndexes, bagArrayIndexes);
    }
    appendRichValueResources(entries, metadata, richResources, richIndexes, arrayIndexes, bagIndexes);
    return resolveRichValueDefinition(edit, richIndexes, arrayIndexes, bagIndexes, readRichMetadata(entries));
}
function topologicalRichValueResources(resources: XlsxRichValueResourcesEdit): readonly XlsxRichValueResourceEdit[] {
    const values = new Map((resources.richValues ?? []).map((value) => [value.id, value]));
    const arrays = new Map((resources.arrays ?? []).map((value) => [value.id, value]));
    const ordered: XlsxRichValueResourceEdit[] = [];
    const state = new Map<string, 'visiting' | 'done'>();
    const richDependenciesInArray = (id: string, seen = new Set<string>()): string[] => {
        if (seen.has(id))
            return [];
        seen.add(id);
        const array = arrays.get(id);
        if (!array)
            throw new Error(`XLSX local rich array resource was not found: ${id}`);
        return array.values.flatMap((entry): string[] => {
            if (entry.valueType === 'richValueReference')
                return [localReferenceId(entry.value)].filter((id): id is string => !!id);
            if (entry.valueType === 'richArrayReference') {
                const nested = localReferenceId(entry.value);
                return nested ? richDependenciesInArray(nested, seen) : [];
            }
            return [];
        });
    };
    const visit = (id: string) => {
        const current = state.get(id);
        if (current === 'done')
            return;
        if (current === 'visiting')
            throw new Error(`XLSX local rich value resource cycle was detected at ${id}`);
        const value = values.get(id);
        if (!value)
            throw new Error(`XLSX local rich value resource was not found: ${id}`);
        state.set(id, 'visiting');
        for (const entry of value.entries) {
            if (entry.valueType === 'richValueReference') {
                const dependency = localReferenceId(entry.value);
                if (dependency)
                    visit(dependency);
            }
            else if (entry.valueType === 'richArrayReference') {
                const array = localReferenceId(entry.value);
                if (array)
                    for (const dependency of richDependenciesInArray(array))
                        visit(dependency);
            }
        }
        state.set(id, 'done');
        ordered.push(value);
    };
    for (const id of values.keys())
        visit(id);
    return Object.freeze(ordered);
}
function topologicalSupportingPropertyBags(resources: XlsxRichValueResourcesEdit): readonly XlsxSupportingPropertyBagResourceEdit[] {
    const bags = new Map((resources.supportingPropertyBags ?? []).map((bag) => [bag.id, bag]));
    const ordered: XlsxSupportingPropertyBagResourceEdit[] = [];
    const state = new Map<string, 'visiting' | 'done'>();
    const visit = (id: string) => {
        const current = state.get(id);
        if (current === 'done')
            return;
        if (current === 'visiting')
            throw new Error(`XLSX local supporting property bag cycle was detected at ${id}`);
        const bag = bags.get(id);
        if (!bag)
            throw new Error(`XLSX local supporting property bag resource was not found: ${id}`);
        state.set(id, 'visiting');
        for (const entry of bag.entries) {
            if (entry.valueType !== 'supportingPropertyBagReference')
                continue;
            const dependency = localReferenceId(entry.value);
            if (dependency)
                visit(dependency);
        }
        state.set(id, 'done');
        ordered.push(bag);
    };
    for (const id of bags.keys())
        visit(id);
    return Object.freeze(ordered);
}
function localReferenceId(value: XlsxRichEditValue): string | undefined {
    return typeof value === 'object' && value.kind === 'local' ? value.id : undefined;
}
function appendRichValueResources(entries: Map<string, Uint8Array>, metadata: XlsxMetadataModel, resources: readonly XlsxRichValueResourceEdit[], richIndexes: ReadonlyMap<string, number>, arrayIndexes: ReadonlyMap<string, number>, bagIndexes: ReadonlyMap<string, number>): void {
    if (resources.length === 0)
        return;
    const catalog = richCatalog(metadata);
    const document = readXlsxPartTree(entries, catalog.parts.data);
    const root = rootElement(document, XLSX_RICH_VALUE_NAMESPACE, 'rvData', catalog.parts.data);
    for (const resource of resources) {
        const resolved = resolveRichValueDefinition(resource, richIndexes, arrayIndexes, bagIndexes, metadata);
        const structure = validateRichValueEdit(resolved, metadata);
        root.children.splice(extensionInsertionIndex(root), 0, createRichValueElement(root, structure.index, resolved));
    }
    setOoxmlAttribute(root, ooxmlName('', 'count', ''), String(childOoxmlElements(root, XLSX_RICH_VALUE_NAMESPACE, 'rv').length));
    writeXlsxPartTree(entries, catalog.parts.data, document);
}
function resolveRichValueDefinition(definition: Pick<XlsxRichValueEdit, 'type' | 'fallback' | 'entries'>, richIndexes: ReadonlyMap<string, number>, arrayIndexes: ReadonlyMap<string, number>, bagIndexes: ReadonlyMap<string, number>, metadata: XlsxMetadataModel): XlsxRichValueEdit {
    return {
        type: definition.type,
        ...(definition.fallback ? { fallback: definition.fallback } : {}),
        entries: definition.entries.map((entry) => ({
            ...entry,
            value: resolveRichEntryValue(entry, richIndexes, arrayIndexes, bagIndexes, metadata),
        })),
    };
}
function resolveRichEntryValue(entry: XlsxRichValueEntryEdit, richIndexes: ReadonlyMap<string, number>, arrayIndexes: ReadonlyMap<string, number>, bagIndexes: ReadonlyMap<string, number>, metadata: XlsxMetadataModel): number | boolean | string {
    if (entry.valueType === 'richValueReference') {
        return resolveResourceReference(entry.value, richIndexes, richCatalog(metadata).values.length, 'rich value');
    }
    if (entry.valueType === 'richArrayReference') {
        return resolveResourceReference(entry.value, arrayIndexes, richCatalog(metadata).arrays.length, 'rich array');
    }
    if (entry.valueType === 'supportingPropertyBagReference') {
        return resolveResourceReference(entry.value, bagIndexes, richCatalog(metadata).supportingPropertyBags.length, 'supporting property bag');
    }
    return primitiveRichValue(entry.value, `rich value ${entry.key}`);
}
function resolveResourceReference(value: XlsxRichEditValue, locals: ReadonlyMap<string, number>, existingCount: number, label: string): number {
    if (typeof value === 'number') {
        if (!Number.isSafeInteger(value) || value < 0 || value >= existingCount) {
            throw new RangeError(`XLSX existing ${label} index is out of range: ${value}`);
        }
        return value;
    }
    if (!value || typeof value !== 'object')
        throw new TypeError(`XLSX ${label} reference is invalid`);
    if (value.kind === 'existing') {
        if (!Number.isSafeInteger(value.index) || value.index < 0 || value.index >= existingCount) {
            throw new RangeError(`XLSX existing ${label} index is out of range: ${value.index}`);
        }
        return value.index;
    }
    const index = locals.get(value.id);
    if (index === undefined)
        throw new Error(`XLSX local ${label} resource was not found: ${value.id}`);
    return index;
}
function primitiveRichValue(value: XlsxRichEditValue, label: string): number | boolean | string {
    if (typeof value === 'object')
        throw new TypeError(`XLSX ${label} cannot use a resource reference`);
    return value;
}
function ensureRichArrayPart(entries: Map<string, Uint8Array>, metadata: XlsxMetadataModel): string {
    const catalog = richCatalog(metadata);
    if (catalog.parts.arrays)
        return catalog.parts.arrays;
    const directory = path.posix.dirname(catalog.parts.data);
    const partPath = allocateXlsxPartPath(entries, directory, 'rich-value-arrays');
    writeXlsxTemplatePart(entries, partPath, `<arrayData xmlns="${XLSX_RICH_VALUE_SUPPORT_NAMESPACE}" count="0"/>`);
    updateOoxmlContentTypes(entries, { overrides: { [partPath]: XLSX_RICH_ARRAY_CONTENT_TYPE } }, xlsxPartDrafts(entries));
    const packageModel = readXlsxPackageGraph(entries);
    const relationships = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === catalog.parts.data)?.relationships ?? [];
    updateOoxmlRelationships(entries, catalog.parts.data, { upsert: [{
                id: allocateXlsxRelationshipId(relationships.map(({ id }) => id), 'rRichArrays'),
                type: XLSX_RICH_ARRAY_RELATIONSHIP,
                target: path.posix.relative(path.posix.dirname(catalog.parts.data), partPath),
                targetMode: 'Internal',
            }] }, xlsxPartDrafts(entries));
    return partPath;
}
function appendRichArrayResources(entries: Map<string, Uint8Array>, partPath: string, resources: readonly XlsxRichArrayResourceEdit[], richIndexes: ReadonlyMap<string, number>, arrayIndexes: ReadonlyMap<string, number>, metadata: XlsxMetadataModel): void {
    const document = readXlsxPartTree(entries, partPath);
    const root = rootElement(document, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'arrayData', partPath);
    for (const resource of resources) {
        root.children.splice(extensionInsertionIndex(root), 0, ooxmlElement(ooxmlName(root.name.prefix, 'a', XLSX_RICH_VALUE_SUPPORT_NAMESPACE), [
            { name: ooxmlName('', 'r', ''), value: String(resource.rows) },
            { name: ooxmlName('', 'c', ''), value: String(resource.columns) },
        ], resource.values.map((entry, index) => ooxmlElement(ooxmlName(root.name.prefix, 'v', XLSX_RICH_VALUE_SUPPORT_NAMESPACE), [{ name: ooxmlName('', 't', ''), value: richValueTypeCode(entry.valueType) }], [{ kind: 'text', value: lexicalTypedValue(entry.valueType, entry.valueType === 'richValueReference'
                    ? resolveResourceReference(entry.value, richIndexes, richCatalog(metadata).values.length, `rich array ${resource.id}[${index}] rich value`)
                    : entry.valueType === 'richArrayReference'
                        ? resolveResourceReference(entry.value, arrayIndexes, richCatalog(metadata).arrays.length, `rich array ${resource.id}[${index}] nested array`)
                        : primitiveRichValue(entry.value, `rich array ${resource.id}[${index}]`)) }]))));
    }
    setOoxmlAttribute(root, ooxmlName('', 'count', ''), String(childOoxmlElements(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'a').length));
    writeXlsxPartTree(entries, partPath, document);
}
function ensureSupportingPropertyBagParts(entries: Map<string, Uint8Array>, metadata: XlsxMetadataModel): SupportingPropertyBagParts {
    const catalog = richCatalog(metadata);
    if (catalog.parts.supportingPropertyBags && catalog.parts.supportingPropertyBagStructures) {
        return { data: catalog.parts.supportingPropertyBags, structures: catalog.parts.supportingPropertyBagStructures };
    }
    const directory = path.posix.dirname(catalog.parts.data);
    const data = allocateXlsxPartPath(entries, directory, 'supporting-property-bags');
    const structures = allocateXlsxPartPath(entries, directory, 'supporting-property-bag-structures');
    writeXlsxTemplatePart(entries, data, `<supportingPropertyBags xmlns="${XLSX_RICH_VALUE_SUPPORT_NAMESPACE}"><spbArrays count="0"/><spbData count="0"/></supportingPropertyBags>`);
    writeXlsxTemplatePart(entries, structures, `<spbStructures xmlns="${XLSX_RICH_VALUE_SUPPORT_NAMESPACE}" count="0"/>`);
    updateOoxmlContentTypes(entries, { overrides: {
            [data]: XLSX_SUPPORTING_PROPERTY_BAG_CONTENT_TYPE,
            [structures]: XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_CONTENT_TYPE,
        } }, xlsxPartDrafts(entries));
    let packageModel = readXlsxPackageGraph(entries);
    const dataRelationships = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === catalog.parts.data)?.relationships ?? [];
    updateOoxmlRelationships(entries, catalog.parts.data, { upsert: [{
                id: allocateXlsxRelationshipId(dataRelationships.map(({ id }) => id), 'rSupportingPropertyBags'),
                type: XLSX_SUPPORTING_PROPERTY_BAG_RELATIONSHIP,
                target: path.posix.relative(path.posix.dirname(catalog.parts.data), data),
                targetMode: 'Internal',
            }] }, xlsxPartDrafts(entries));
    packageModel = readXlsxPackageGraph(entries);
    const bagRelationships = packageModel.relationshipSets
        .find(({ sourcePart }) => sourcePart === data)?.relationships ?? [];
    updateOoxmlRelationships(entries, data, { upsert: [{
                id: allocateXlsxRelationshipId(bagRelationships.map(({ id }) => id), 'rSupportingPropertyBagStructures'),
                type: XLSX_SUPPORTING_PROPERTY_BAG_STRUCTURE_RELATIONSHIP,
                target: path.posix.relative(path.posix.dirname(data), structures),
                targetMode: 'Internal',
            }] }, xlsxPartDrafts(entries));
    return { data, structures };
}
function appendSupportingPropertyBagResources(entries: Map<string, Uint8Array>, parts: SupportingPropertyBagParts, metadata: XlsxMetadataModel, bags: readonly XlsxSupportingPropertyBagResourceEdit[], arrays: readonly XlsxSupportingPropertyBagArrayResourceEdit[], bagIndexes: ReadonlyMap<string, number>, bagArrayIndexes: ReadonlyMap<string, number>): void {
    const structureDocument = readXlsxPartTree(entries, parts.structures);
    const structureRoot = rootElement(structureDocument, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbStructures', parts.structures);
    const signatures = richCatalog(metadata).supportingPropertyBagStructures.map((structure) => bagStructureSignature(structure.keys));
    const structureIndexes = new Map<string, number>();
    for (const bag of bags) {
        const signature = bagStructureSignature(bag.entries);
        let index = signatures.indexOf(signature);
        if (index < 0) {
            index = signatures.length;
            signatures.push(signature);
            structureRoot.children.splice(extensionInsertionIndex(structureRoot), 0, ooxmlElement(ooxmlName(structureRoot.name.prefix, 's', XLSX_RICH_VALUE_SUPPORT_NAMESPACE), [], bag.entries.map((entry) => ooxmlElement(ooxmlName(structureRoot.name.prefix, 'k', XLSX_RICH_VALUE_SUPPORT_NAMESPACE), [
                { name: ooxmlName('', 'n', ''), value: encodeSpreadsheetText(entry.key) },
                { name: ooxmlName('', 't', ''), value: supportingPropertyBagTypeCode(entry.valueType) },
            ]))));
        }
        structureIndexes.set(bag.id, index);
    }
    setOoxmlAttribute(structureRoot, ooxmlName('', 'count', ''), String(signatures.length));
    writeXlsxPartTree(entries, parts.structures, structureDocument);
    const dataDocument = readXlsxPartTree(entries, parts.data);
    const dataRoot = rootElement(dataDocument, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'supportingPropertyBags', parts.data);
    let arrayContainer = firstOoxmlElement(dataRoot, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbArrays');
    if (!arrayContainer && arrays.length) {
        arrayContainer = ooxmlElement(ooxmlName(dataRoot.name.prefix, 'spbArrays', XLSX_RICH_VALUE_SUPPORT_NAMESPACE), [], []);
        insertBeforeKinds(dataRoot, arrayContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, new Set(['spbData']));
    }
    const bagContainer = firstOoxmlElement(dataRoot, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbData');
    if (!bagContainer) throw new Error('XLSX supporting property bag data is missing');
    if (arrayContainer) for (const array of arrays) {
        arrayContainer.children.splice(extensionInsertionIndex(arrayContainer), 0, ooxmlElement(ooxmlName(arrayContainer.name.prefix, 'a', XLSX_RICH_VALUE_SUPPORT_NAMESPACE), [{ name: ooxmlName('', 'count', ''), value: String(array.values.length) }], array.values.map((entry, index) => ooxmlElement(ooxmlName(arrayContainer.name.prefix, 'v', XLSX_RICH_VALUE_SUPPORT_NAMESPACE), [{ name: ooxmlName('', 't', ''), value: supportingPropertyBagTypeCode(entry.valueType) }], [{ kind: 'text', value: lexicalTypedValue(entry.valueType, entry.valueType === 'supportingPropertyBagReference'
                    ? resolveResourceReference(entry.value, bagIndexes, richCatalog(metadata).supportingPropertyBags.length, `supporting property bag array ${array.id}[${index}]`)
                    : primitiveRichValue(entry.value, `supporting property bag array ${array.id}[${index}]`)) }]))));
    }
    for (const bag of bags) {
        bagContainer.children.splice(extensionInsertionIndex(bagContainer), 0, ooxmlElement(ooxmlName(bagContainer.name.prefix, 'spb', XLSX_RICH_VALUE_SUPPORT_NAMESPACE), [{ name: ooxmlName('', 's', ''), value: String(structureIndexes.get(bag.id)) }], bag.entries.map((entry) => ooxmlElement(ooxmlName(bagContainer.name.prefix, 'v', XLSX_RICH_VALUE_SUPPORT_NAMESPACE), [], [{ kind: 'text', value: lexicalTypedValue(entry.valueType, entry.valueType === 'supportingPropertyBagReference'
                    ? resolveResourceReference(entry.value, bagIndexes, richCatalog(metadata).supportingPropertyBags.length, `supporting property bag ${bag.id}.${entry.key}`)
                    : entry.valueType === 'supportingPropertyBagArrayReference'
                        ? resolveResourceReference(entry.value, bagArrayIndexes, richCatalog(metadata).supportingPropertyBagArrays.length, `supporting property bag ${bag.id}.${entry.key}`)
                        : primitiveRichValue(entry.value, `supporting property bag ${bag.id}.${entry.key}`)) }]))));
    }
    if (arrayContainer) setOoxmlAttribute(arrayContainer, ooxmlName('', 'count', ''), String(childOoxmlElements(arrayContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'a').length));
    setOoxmlAttribute(bagContainer, ooxmlName('', 'count', ''), String(childOoxmlElements(bagContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spb').length));
    writeXlsxPartTree(entries, parts.data, dataDocument);
}
function bagStructureSignature(entries: readonly { readonly name?: string; readonly key?: string; readonly valueType: string }[]): string {
    return entries.map((entry) => `${entry.name ?? entry.key}:${entry.valueType}`).join('\u0000');
}
function supportingPropertyBagTypeCode(type: XlsxSupportingPropertyBagValueType): string {
    const codes = {
        number: 'd', integer: 'i', boolean: 'b', string: 's',
        supportingPropertyBagReference: 'spb', supportingPropertyBagArrayReference: 'spba',
    };
    if (!Object.hasOwn(codes, type)) throw new TypeError('XLSX invalid supporting property bag type: ' + type);
    return codes[type];
}
function lexicalTypedValue(type: string, value: number | boolean | string): string {
    return type === 'boolean' ? value ? '1' : '0' : encodeSpreadsheetText(String(value));
}
function validateRichValueEdit(edit: XlsxRichValueEdit, metadata: XlsxMetadataModel) {
    validateRichValueShape(edit);
    const structure = metadata.richValues?.structures.find((candidate) => candidate.type === edit.type
        && candidate.keys.length === edit.entries.length
        && candidate.keys.every((key, index) => key.name === itemAt(edit.entries, index).key && key.valueType === itemAt(edit.entries, index).valueType));
    if (!structure)
        throw new Error(`XLSX rich value structure is not registered: ${edit.type}`);
    return structure;
}
function ensureRichValueCatalog(entries: Map<string, Uint8Array>, inspection: ReturnType<typeof inspectXlsxPackage>, edit: XlsxRichValueEdit): XlsxMetadataModel {
    let metadata = parseXlsxMetadataModel(entries);
    if (!metadata?.richValues) {
        createRichValueCatalog(entries, inspection, edit);
        metadata = readRichMetadata(entries);
    }
    else {
        ensureRichValueStructure(entries, metadata, edit);
        metadata = readRichMetadata(entries);
    }
    if (!metadata?.richValues)
        throw new Error('XLSX rich value catalog creation failed');
    return metadata;
}
function createRichValueCatalog(entries: Map<string, Uint8Array>, inspection: ReturnType<typeof inspectXlsxPackage>, edit: XlsxRichValueEdit): void {
    const metadataPart = ensureXlsxMetadataPart(entries, inspection, 'rich-values', 'rRichMetadata');
    const directory = path.posix.join(path.posix.dirname(inspection.parts.workbook), 'richData');
    const dataPart = allocateXlsxPartPath(entries, directory, 'rich-values');
    writeXlsxTemplatePart(entries, dataPart, `<rvData xmlns="${XLSX_RICH_VALUE_NAMESPACE}" count="0"/>`);
    const structurePart = allocateXlsxPartPath(entries, directory, 'rich-value-structures');
    writeXlsxTemplatePart(entries, structurePart, `<rvStructures xmlns="${XLSX_RICH_VALUE_NAMESPACE}" count="0"/>`);
    appendRichValueStructure(entries, structurePart, edit);
    updateOoxmlContentTypes(entries, { overrides: {
            [dataPart]: XLSX_RICH_VALUE_CONTENT_TYPE,
            [structurePart]: XLSX_RICH_VALUE_STRUCTURE_CONTENT_TYPE,
        } }, xlsxPartDrafts(entries));
    ensureRichPartLinks(entries, metadataPart, {data:dataPart});
    ensureRichPartLinks(entries, dataPart, {structure:structurePart});
    ensureRichValueMetadataContainers(entries, metadataPart, inspection.profile.spreadsheetml);
}
function ensureRichValueMetadataContainers(entries: Map<string, Uint8Array>, metadataPart: string, namespaceUri: string): void {
    const document = readXlsxPartTree(entries, metadataPart);
    const root = rootElement(document, namespaceUri, 'metadata', metadataPart);
    let metadataTypes = firstOoxmlElement(root, namespaceUri, 'metadataTypes');
    if (!metadataTypes) {
        metadataTypes = ooxmlElement(ooxmlName(root.name.prefix, 'metadataTypes', namespaceUri));
        root.children.splice(firstStandardElementIndex(root, namespaceUri), 0, metadataTypes);
    }
    const types = childOoxmlElements(metadataTypes, namespaceUri, 'metadataType');
    const matching = types.filter((type) => getOoxmlAttribute(type, undefined, 'name') === XLSX_RICH_VALUE_METADATA_NAME);
    if (matching.length > 1)
        throw new Error('XLSX metadata contains duplicate XLRICHVALUE metadata types');
    if (matching.length === 0)
        metadataTypes.children.push(richValueMetadataType(root.name.prefix, namespaceUri));
    setOoxmlAttribute(metadataTypes, ooxmlName('', 'count', ''), String(childOoxmlElements(metadataTypes, namespaceUri, 'metadataType').length));
    let valueMetadata = firstOoxmlElement(root, namespaceUri, 'valueMetadata');
    if (!valueMetadata) {
        valueMetadata = ooxmlElement(ooxmlName(root.name.prefix, 'valueMetadata', namespaceUri), [
            { name: ooxmlName('', 'count', ''), value: '0' },
        ]);
        insertBeforeKinds(root, valueMetadata, namespaceUri, new Set(['extLst']));
    }
    writeXlsxPartTree(entries, metadataPart, document);
}
function richValueMetadataType(prefix: string, namespaceUri: string): OoxmlXmlElement {
    const truthy = ['copy', 'pasteAll', 'pasteValues', 'merge', 'splitFirst', 'rowColShift',
        'clearFormats', 'clearComments', 'assign', 'coerce'];
    return ooxmlElement(ooxmlName(prefix, 'metadataType', namespaceUri), [
        { name: ooxmlName('', 'name', ''), value: XLSX_RICH_VALUE_METADATA_NAME },
        { name: ooxmlName('', 'minSupportedVersion', ''), value: '120000' },
        ...truthy.map((name) => ({ name: ooxmlName('', name, ''), value: '1' })),
    ]);
}
function ensureRichValueStructure(entries: Map<string, Uint8Array>, metadata: XlsxMetadataModel, edit: XlsxRichValueEdit): void {
    const matches = metadata.richValues?.structures.filter(({ type }) => type === edit.type) ?? [];
    // Local images and errors support different key sets in one workbook.
    const variants = edit.type === '_localImage' || edit.type === '_error';
    if (!variants && matches.length > 1)
        throw new Error(`XLSX rich value structure type is duplicated: ${edit.type}`);
    const exact = matches.some(item => item.keys.length === edit.entries.length
        && item.keys.every((key, index) => key.name === itemAt(edit.entries, index).key && key.valueType === itemAt(edit.entries, index).valueType));
    if (exact) return;
    if (!variants && matches.length)
        throw new Error(`XLSX rich value structure conflicts with registered type: ${edit.type}`);
    appendRichValueStructure(entries, richCatalog(metadata).parts.structure, edit);
}
function appendRichValueStructure(entries: Map<string, Uint8Array>, partPath: string, edit: XlsxRichValueEdit): void {
    const document = readXlsxPartTree(entries, partPath);
    const root = rootElement(document, XLSX_RICH_VALUE_NAMESPACE, 'rvStructures', partPath);
    const structures = childOoxmlElements(root, XLSX_RICH_VALUE_NAMESPACE, 's');
    root.children.splice(extensionInsertionIndex(root), 0, ooxmlElement(ooxmlName(root.name.prefix, 's', XLSX_RICH_VALUE_NAMESPACE), [
        { name: ooxmlName('', 't', ''), value: edit.type },
    ], edit.entries.map((entry) => ooxmlElement(ooxmlName(root.name.prefix, 'k', XLSX_RICH_VALUE_NAMESPACE), [
        { name: ooxmlName('', 'n', ''), value: encodeSpreadsheetText(entry.key) },
        { name: ooxmlName('', 't', ''), value: richValueTypeCode(entry.valueType) },
    ]))));
    setOoxmlAttribute(root, ooxmlName('', 'count', ''), String(structures.length + 1));
    writeXlsxPartTree(entries, partPath, document);
}
function richValueTypeCode(type: XlsxRichValueValueType): string {
    const codes = {
        number: 'd', integer: 'i', boolean: 'b', error: 'e', string: 's',
        richValueReference: 'r', richArrayReference: 'a', supportingPropertyBagReference: 'spb',
    };
    if (!Object.hasOwn(codes, type)) throw new TypeError('XLSX invalid rich value type: ' + type);
    return codes[type];
}
function firstStandardElementIndex(root: OoxmlXmlElement, namespaceUri: string): number {
    const index = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri);
    return index < 0 ? root.children.length : index;
}
function insertBeforeKinds(root: OoxmlXmlElement, element: OoxmlXmlElement, namespaceUri: string, kinds: ReadonlySet<string>): void {
    const index = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && kinds.has(node.name.localName));
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
}
function validateRichValueEntry(entry: XlsxRichValueEntryEdit): void {
    if (entry.valueType === 'number') {
        if (typeof entry.value !== 'number' || !Number.isFinite(entry.value))
            throw new TypeError(`XLSX rich value ${entry.key} must be a finite number`);
        return;
    }
    if (entry.valueType === 'integer') {
        if (typeof entry.value !== 'number' || !Number.isSafeInteger(entry.value))
            throw new TypeError(`XLSX rich value ${entry.key} must be an integer`);
        return;
    }
    if (entry.valueType === 'boolean') {
        if (typeof entry.value !== 'boolean')
            throw new TypeError(`XLSX rich value ${entry.key} must be a boolean`);
        return;
    }
    if (entry.valueType === 'string' || entry.valueType === 'error') {
        if (typeof entry.value !== 'string')
            throw new TypeError(`XLSX rich value ${entry.key} must be text`);
        return;
    }
    validateRichResourceReference(entry.value, `rich value ${entry.key}`);
}
function validateFallback(fallback: XlsxRichValueFallbackEdit): void {
    if (!['string','number','boolean','error'].includes(fallback.type))
        throw new TypeError('XLSX invalid rich value fallback type: ' + fallback.type);
    if (fallback.type === 'number') {
        if (typeof fallback.value !== 'number' || !Number.isFinite(fallback.value))
            throw new TypeError('XLSX rich value fallback must be finite');
    }
    else if (fallback.type === 'boolean') {
        if (typeof fallback.value !== 'boolean')
            throw new TypeError('XLSX rich value fallback must be a boolean');
    }
    else if (typeof fallback.value !== 'string')
        throw new TypeError('XLSX rich value fallback must be text');
}
function createRichValueElement(root: OoxmlXmlElement, structureIndex: number, edit: XlsxRichValueEdit): OoxmlXmlElement {
    const children: OoxmlXmlElement[] = [];
    if (edit.fallback) {
        children.push(ooxmlElement(ooxmlName(root.name.prefix, 'fb', XLSX_RICH_VALUE_NAMESPACE), [
            { name: ooxmlName('', 't', ''), value: fallbackCode(edit.fallback.type) },
        ], [{ kind: 'text', value: lexicalFallback(edit.fallback) }]));
    }
    for (const entry of edit.entries) {
        children.push(ooxmlElement(ooxmlName(root.name.prefix, 'v', XLSX_RICH_VALUE_NAMESPACE), [], [{ kind: 'text', value: lexicalEntry(entry) }]));
    }
    return ooxmlElement(ooxmlName(root.name.prefix, 'rv', XLSX_RICH_VALUE_NAMESPACE), [
        { name: ooxmlName('', 's', ''), value: String(structureIndex) },
    ], children);
}
function lexicalEntry(entry: XlsxRichValueEntryEdit): string {
    if (entry.valueType === 'boolean')
        return entry.value ? '1' : '0';
    if (typeof entry.value === 'object')
        throw new TypeError(`XLSX unresolved rich value reference: ${entry.key}`);
    return encodeSpreadsheetText(String(entry.value));
}
function fallbackCode(type: XlsxRichValueFallbackEdit['type']): string {
    return type === 'number' ? 'n' : type === 'boolean' ? 'b' : type === 'error' ? 'e' : 's';
}
function lexicalFallback(fallback: XlsxRichValueFallbackEdit): string {
    return fallback.type === 'boolean' ? fallback.value ? '1' : '0' : String(fallback.value);
}
function worksheetCell(entries: Map<string, Uint8Array>, partPath: string, namespaceUri: string, rowIndex: number, cellReference: string): WorksheetCellTarget {
    const document = readXlsxPartTree(entries, partPath);
    const root = rootElement(document, namespaceUri, 'worksheet', partPath);
    const sheetData = selectedSheetData(root, namespaceUri);
    if (!sheetData)
        throw new Error(`XLSX worksheet sheetData is missing: ${partPath}`);
    const row = ensureXlsxRow(sheetData, namespaceUri, rowIndex);
    const cell = ensureXlsxCell(row, namespaceUri, parseXlsxCellReference(cellReference));
    return { partPath, document, root, sheetData, cell };
}
function writeWorksheet(entries: Map<string, Uint8Array>, target: WorksheetCellTarget, namespaceUri: string): void {
    updateXlsxWorksheetDimension(target.root, target.sheetData, namespaceUri);
    writeXlsxPartTree(entries, target.partPath, target.document);
}
function valueMetadataUsage(entries: Map<string, Uint8Array>, namespaceUri: string): ReadonlyMap<number, number> {
    const usage = new Map<number, number>();
    for (const sheet of inspectXlsxPackage(entries).parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        for (const cell of findOoxmlElements(document, namespaceUri, 'c')) {
            const vm = unsignedCellAttribute(cell, 'vm');
            if (vm !== undefined)
                usage.set(vm, (usage.get(vm) ?? 0) + 1);
        }
    }
    return usage;
}
function ensureRichValueFutureMetadata(root: OoxmlXmlElement) {
    const namespaceUri = root.name.namespaceUri;
    const existing = childOoxmlElements(root, namespaceUri, 'futureMetadata').find(element =>
        getOoxmlAttribute(element, undefined, 'name') === XLSX_RICH_VALUE_METADATA_NAME);
    if (existing) return existing;
    const future = ooxmlElement(ooxmlName(root.name.prefix, 'futureMetadata', namespaceUri), [
        { name: ooxmlName('', 'name', ''), value: XLSX_RICH_VALUE_METADATA_NAME },
        { name: ooxmlName('', 'count', ''), value: '0' },
    ], []);
    insertBeforeKinds(root, future, namespaceUri, new Set(['cellMetadata', 'valueMetadata', 'extLst']));
    return future;
}
function createRichValueBinding(root: OoxmlXmlElement, index: number) {
    const standard = (local: string) => ooxmlName(root.name.prefix, local, root.name.namespaceUri);
    return ooxmlElement(standard('bk'), [], [
        ooxmlElement(standard('extLst'), [], [
            ooxmlElement(standard('ext'), [
                { name: ooxmlName('', 'uri', ''), value: XLSX_RICH_VALUE_METADATA_EXTENSION },
            ], [
                ooxmlElement(ooxmlName('xlrd', 'rvb', XLSX_RICH_VALUE_NAMESPACE), [
                    { name: ooxmlName('xmlns', 'xlrd', 'http://www.w3.org/2000/xmlns/'), value: XLSX_RICH_VALUE_NAMESPACE },
                    { name: ooxmlName('', 'i', ''), value: String(index) },
                ]),
            ]),
        ]),
    ]);
}
export function compactXlsxValueMetadata(entries: Map<string, Uint8Array>, before: XlsxMetadataModel): void {
    const usage = valueMetadataUsage(entries, rootNamespace(entries, before.partPath));
    const { document, root } = metadataDocument(entries, before);
    const valueMetadata = firstOoxmlElement(root, root.name.namespaceUri, 'valueMetadata');
    if (!valueMetadata)
        return;
    const blocks = childOoxmlElements(valueMetadata, root.name.namespaceUri, 'bk');
    const blockMap = new Map<number, number>();
    const base = before.indexBase ?? 1;
    let nextBlock = base;
    for (const [index, block] of blocks.entries()) {
        const oldIndex = index + base;
        if ((usage.get(oldIndex) ?? 0) === 0) {
            valueMetadata.children.splice(valueMetadata.children.indexOf(block), 1);
        }
        else {
            blockMap.set(oldIndex, nextBlock);
            nextBlock += 1;
        }
    }
    // CT_MetadataBlocks requires at least one bk when the optional container is present.
    if (!blockMap.size && childOoxmlElements(valueMetadata).length===0) root.children.splice(root.children.indexOf(valueMetadata),1);
    else setOoxmlAttribute(valueMetadata, ooxmlName('', 'count', ''), String(blockMap.size));
    writeXlsxPartTree(entries, before.partPath, document);
    rewriteWorksheetMetadataIndexes(entries, root.name.namespaceUri, blockMap);
    compactRichValueCatalog(entries, readRichMetadata(entries));
}
// Rich pictures are indexed by the position of <rel>, not by the relationship
// ID. Renumber retained slots and preserve media referenced by any other part.
function compactPictureRelations(entries: Map<string, Uint8Array>, catalog: XlsxRichValueCatalogModel, valueMap: ReadonlyMap<number, number>) {
    const part = catalog.parts.relations;
    if (!part) return;
    const discarded = new Set<number>(), retained = new Set<number>();
    for (const [index, value] of catalog.values.entries()) {
        for (const entry of value.entries) {
            if (!entry.key.startsWith('_rvRel:') || entry.valueType !== 'integer' || typeof entry.value !== 'number') continue;
            if (valueMap.has(index)) retained.add(entry.value);
            else if (value.localImage && entry.key === '_rvRel:LocalImageIdentifier') discarded.add(entry.value);
        }
    }
    for (const index of retained) discarded.delete(index);
    if (!discarded.size) return;
    const document = readXlsxPartTree(entries, part);
    const root = rootElement(document, RICH_RELATIONS_NAMESPACE, 'richValueRels', part);
    const slots = childOoxmlElements(root, RICH_RELATIONS_NAMESPACE, 'rel');
    const mapping = new Map<number,number>(), removeIds = new Set<string>(), keep = new Set<string>();
    for (const [index, slot] of slots.entries()) {
        const id = getOoxmlAttribute(slot,OOXML_NAMESPACE.relationshipAttributes,'id')
            ?? getOoxmlAttribute(slot,OOXML_NAMESPACE.strictRelationshipAttributes,'id');
        if (!id) throw new Error('Missing XLSX rich value relationship identifier');
        if (discarded.has(index)) removeIds.add(id);
        else { mapping.set(index,mapping.size); keep.add(id); }
    }
    removeUnmappedChildren(root, slots, mapping);
    writeXlsxPartTree(entries, part, document);
    for (const id of keep) removeIds.delete(id);
    if (removeIds.size) {
        updateOoxmlRelationships(entries, part, {removeIds:[...removeIds]}, xlsxPartDrafts(entries));
        const graph = readXlsxPackageGraph(entries);
        const paths = new Set(catalog.values.flatMap(({localImage}) =>
            localImage && removeIds.has(localImage.relationshipId) ? [localImage.partPath] : []));
        for (const set of graph.relationshipSets) for (const rel of set.relationships)
            if (rel.targetMode === 'Internal') paths.delete(rel.resolvedTarget);
        if (paths.size) {
            for (const path of paths) entries.delete(path);
            updateOoxmlContentTypes(entries,{overrides:Object.fromEntries([...paths].map(path => [path,null])),cleanupOrphans:true},xlsxPartDrafts(entries));
        }
    }
    return mapping;
}
function compactRichValueCatalog(entries: Map<string, Uint8Array>, metadata: XlsxMetadataModel): void {
    const catalog = metadata.richValues;
    if (!catalog)
        return;
    const roots = new Set<number>();
    for (const block of metadata.valueMetadata)
        for (const record of block.records) {
            if (record.type.name === XLSX_RICH_VALUE_METADATA_NAME)
                roots.add(xlsxRichValueIndex(metadata, record));
        }
    const reachableValues = new Set<number>();
    const reachableArrays = new Set<number>();
    const reachableBags = new Set<number>();
    const reachableBagArrays = new Set<number>();
    const visitValue = (index: number) => {
        if (reachableValues.has(index))
            return;
        const value = catalog.values[index];
        if (!value)
            throw new Error(`XLSX rich value reference is out of range: ${index}`);
        reachableValues.add(index);
        for (const entry of value.entries) {
            if (typeof entry.value !== 'object')
                continue;
            if (entry.value.kind === 'richValueReference')
                visitValue(entry.value.index);
            else if (entry.value.kind === 'richArrayReference')
                visitArray(entry.value.index);
            else if (entry.value.kind === 'supportingPropertyBagReference')
                visitBag(entry.value.index);
        }
    };
    const visitArray = (index: number) => {
        if (reachableArrays.has(index))
            return;
        const array = catalog.arrays[index];
        if (!array)
            throw new Error(`XLSX rich array reference is out of range: ${index}`);
        reachableArrays.add(index);
        for (const item of array.values) {
            if (typeof item.value !== 'object')
                continue;
            if (item.value.kind === 'richValueReference')
                visitValue(item.value.index);
            else if (item.value.kind === 'richArrayReference')
                visitArray(item.value.index);
        }
    };
    const visitBag = (index: number) => {
        if (reachableBags.has(index))
            return;
        const bag = catalog.supportingPropertyBags[index];
        if (!bag)
            throw new Error(`XLSX supporting property bag reference is out of range: ${index}`);
        reachableBags.add(index);
        for (const item of bag.entries) {
            if (typeof item.value !== 'object')
                continue;
            if (item.value.kind === 'supportingPropertyBagReference')
                visitBag(item.value.index);
            else
                visitBagArray(item.value.index);
        }
    };
    const visitBagArray = (index: number) => {
        if (reachableBagArrays.has(index))
            return;
        const array = catalog.supportingPropertyBagArrays[index];
        if (!array)
            throw new Error(`XLSX supporting property bag array reference is out of range: ${index}`);
        reachableBagArrays.add(index);
        for (const item of array.values) {
            if (typeof item.value === 'object' && item.value.kind === 'supportingPropertyBagReference') {
                visitBag(item.value.index);
            }
        }
    };
    for (const index of roots)
        visitValue(index);
    const valueMap = indexMapping(reachableValues, catalog.values.length);
    const imageMap = compactPictureRelations(entries,catalog,valueMap);
    const arrayMap = indexMapping(reachableArrays, catalog.arrays.length);
    const bagMap = indexMapping(reachableBags, catalog.supportingPropertyBags.length);
    const bagArrayMap = indexMapping(reachableBagArrays, catalog.supportingPropertyBagArrays.length);
    const liveStructures = new Set([...reachableValues].map((index) => itemAt(catalog.values, index).structureIndex));
    const structureMap = indexMapping(liveStructures, catalog.structures.length);
    const liveBagStructures = new Set([...reachableBags]
        .map((index) => itemAt(catalog.supportingPropertyBags, index).structureIndex));
    const bagStructureMap = indexMapping(liveBagStructures, catalog.supportingPropertyBagStructures.length);
    const richDocument = readXlsxPartTree(entries, catalog.parts.data);
    const richRoot = rootElement(richDocument, XLSX_RICH_VALUE_NAMESPACE, 'rvData', catalog.parts.data);
    removeUnmappedChildren(richRoot, childOoxmlElements(richRoot, XLSX_RICH_VALUE_NAMESPACE, 'rv'), valueMap);
    for (const [oldIndex, newIndex] of valueMap) {
        const model = itemAt(catalog.values, oldIndex);
        const element = itemAt(childOoxmlElements(richRoot, XLSX_RICH_VALUE_NAMESPACE, 'rv'), newIndex);
        setOoxmlAttribute(element, ooxmlName('', 's', ''), String(requiredMappedIndex(structureMap, model.structureIndex, 'rich value structure')));
        const valueElements = childOoxmlElements(element, XLSX_RICH_VALUE_NAMESPACE, 'v');
        for (const entry of model.entries) {
            if (imageMap && entry.key.startsWith('_rvRel:') && entry.valueType === 'integer' && typeof entry.value === 'number' && imageMap.has(entry.value))
                setElementText(itemAt(valueElements, entry.index), String(imageMap.get(entry.value)));
            if (typeof entry.value !== 'object')
                continue;
            if (entry.value.kind === 'richValueReference')
                setElementText(itemAt(valueElements, entry.index), String(requiredMappedIndex(valueMap, entry.value.index, 'rich value')));
            else if (entry.value.kind === 'richArrayReference')
                setElementText(itemAt(valueElements, entry.index), String(requiredMappedIndex(arrayMap, entry.value.index, 'rich array')));
            else if (entry.value.kind === 'supportingPropertyBagReference')
                setElementText(itemAt(valueElements, entry.index), String(requiredMappedIndex(bagMap, entry.value.index, 'supporting property bag')));
        }
    }
    setOoxmlAttribute(richRoot, ooxmlName('', 'count', ''), String(valueMap.size));
    writeXlsxPartTree(entries, catalog.parts.data, richDocument);
    rewriteRichValueMetadataRecords(entries, metadata, valueMap);
    compactRichValueStructures(entries, catalog.parts.structure, structureMap);
    if (catalog.parts.arrays)
        compactRichArrays(entries, catalog.parts.arrays, catalog.arrays, arrayMap, valueMap);
    if (catalog.parts.supportingPropertyBags)
        compactSupportingPropertyBags(entries, catalog.parts.supportingPropertyBags, catalog.supportingPropertyBags, catalog.supportingPropertyBagArrays, bagMap, bagArrayMap, bagStructureMap);
    if (catalog.parts.supportingPropertyBagStructures)
        compactSupportingPropertyBagStructures(entries, catalog.parts.supportingPropertyBagStructures, bagStructureMap);
}
function rewriteRichValueMetadataRecords(entries: Map<string, Uint8Array>, metadata: XlsxMetadataModel, indexMap: ReadonlyMap<number, number>): void {
    const { document, root } = metadataDocument(entries, metadata);
    const namespaceUri = root.name.namespaceUri;
    const valueMetadata = firstOoxmlElement(root, namespaceUri, 'valueMetadata');
    const records = valueMetadata ? findOoxmlElements(valueMetadata, namespaceUri, 'rc').filter(record => {
        const typeIndex = Number(getOoxmlAttribute(record, undefined, 't'));
        return metadata.types[typeIndex - 1]?.name === XLSX_RICH_VALUE_METADATA_NAME;
    }) : [];
    const future = ensureRichValueFutureMetadata(root);
    const blocks = childOoxmlElements(future, namespaceUri, 'bk');
    const live = new Set(records.map(record => Number(getOoxmlAttribute(record, undefined, 'v'))));
    const futureIndexMap = indexMapping(live, blocks.length);
    removeUnmappedChildren(future, blocks, futureIndexMap);
    for (const [oldIndex] of futureIndexMap) {
        const binding = itemAt(findOoxmlElements(itemAt(blocks, oldIndex), XLSX_RICH_VALUE_NAMESPACE, 'rvb'), 0);
        const original = xlsxRichValueIndex(metadata, { valueIndex: oldIndex });
        setOoxmlAttribute(binding, ooxmlName('', 'i', ''), String(requiredMappedIndex(indexMap, original, 'rich value metadata')));
    }
    setOoxmlAttribute(future, ooxmlName('', 'count', ''), String(futureIndexMap.size));
    for (const record of records) {
        const original = Number(getOoxmlAttribute(record, undefined, 'v'));
        setOoxmlAttribute(record, ooxmlName('', 'v', ''), String(requiredMappedIndex(futureIndexMap, original, 'future metadata')));
    }
    writeXlsxPartTree(entries, metadata.partPath, document);
}
function compactRichArrays(entries: Map<string, Uint8Array>, partPath: string, arrays: NonNullable<XlsxMetadataModel['richValues']>['arrays'], arrayMap: ReadonlyMap<number, number>, valueMap: ReadonlyMap<number, number>): void {
    const document = readXlsxPartTree(entries, partPath);
    const root = rootElement(document, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'arrayData', partPath);
    const elements = childOoxmlElements(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'a');
    removeUnmappedChildren(root, elements, arrayMap);
    for (const [oldIndex, newIndex] of arrayMap) {
        const array = itemAt(arrays, oldIndex);
        const values = childOoxmlElements(itemAt(childOoxmlElements(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'a'), newIndex), XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'v');
        for (const value of array.values) {
            if (typeof value.value !== 'object')
                continue;
            if (value.value.kind === 'richValueReference')
                setElementText(itemAt(values, value.index), String(requiredMappedIndex(valueMap, value.value.index, 'rich array value')));
            else if (value.value.kind === 'richArrayReference')
                setElementText(itemAt(values, value.index), String(requiredMappedIndex(arrayMap, value.value.index, 'nested rich array')));
        }
    }
    setOoxmlAttribute(root, ooxmlName('', 'count', ''), String(arrayMap.size));
    writeXlsxPartTree(entries, partPath, document);
}
function compactRichValueStructures(entries: Map<string, Uint8Array>, partPath: string, mapping: ReadonlyMap<number, number>): void {
    const document = readXlsxPartTree(entries, partPath);
    const root = rootElement(document, XLSX_RICH_VALUE_NAMESPACE, 'rvStructures', partPath);
    removeUnmappedChildren(root, childOoxmlElements(root, XLSX_RICH_VALUE_NAMESPACE, 's'), mapping);
    setOoxmlAttribute(root, ooxmlName('', 'count', ''), String(mapping.size));
    writeXlsxPartTree(entries, partPath, document);
}
function compactSupportingPropertyBags(entries: Map<string, Uint8Array>, partPath: string, bags: NonNullable<XlsxMetadataModel['richValues']>['supportingPropertyBags'], arrays: NonNullable<XlsxMetadataModel['richValues']>['supportingPropertyBagArrays'], bagMap: ReadonlyMap<number, number>, arrayMap: ReadonlyMap<number, number>, structureMap: ReadonlyMap<number, number>): void {
    const document = readXlsxPartTree(entries, partPath);
    const root = rootElement(document, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'supportingPropertyBags', partPath);
    const arrayContainer = firstOoxmlElement(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbArrays');
    if (arrayContainer) {
        removeUnmappedChildren(arrayContainer, childOoxmlElements(arrayContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'a'), arrayMap);
        for (const [oldIndex, newIndex] of arrayMap) {
            const element = itemAt(childOoxmlElements(arrayContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'a'), newIndex);
            const values = childOoxmlElements(element, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'v');
            for (const item of itemAt(arrays, oldIndex).values) {
                if (typeof item.value === 'object' && item.value.kind === 'supportingPropertyBagReference') {
                    setElementText(itemAt(values, item.index), String(requiredMappedIndex(bagMap, item.value.index, 'supporting property bag array value')));
                }
            }
        }
        setOoxmlAttribute(arrayContainer, ooxmlName('', 'count', ''), String(arrayMap.size));
    }
    const bagContainer = firstOoxmlElement(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbData');
    if (bagContainer) {
        removeUnmappedChildren(bagContainer, childOoxmlElements(bagContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spb'), bagMap);
        for (const [oldIndex, newIndex] of bagMap) {
            const model = itemAt(bags, oldIndex);
            const element = itemAt(childOoxmlElements(bagContainer, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spb'), newIndex);
            setOoxmlAttribute(element, ooxmlName('', 's', ''), String(requiredMappedIndex(structureMap, model.structureIndex, 'supporting property bag structure')));
            const values = childOoxmlElements(element, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'v');
            for (const item of model.entries) {
                if (typeof item.value !== 'object')
                    continue;
                const mapping = item.value.kind === 'supportingPropertyBagReference' ? bagMap : arrayMap;
                setElementText(itemAt(values, item.index), String(requiredMappedIndex(mapping, item.value.index, item.value.kind)));
            }
        }
        setOoxmlAttribute(bagContainer, ooxmlName('', 'count', ''), String(bagMap.size));
    }
    writeXlsxPartTree(entries, partPath, document);
}
function compactSupportingPropertyBagStructures(entries: Map<string, Uint8Array>, partPath: string, mapping: ReadonlyMap<number, number>): void {
    const document = readXlsxPartTree(entries, partPath);
    const root = rootElement(document, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 'spbStructures', partPath);
    removeUnmappedChildren(root, childOoxmlElements(root, XLSX_RICH_VALUE_SUPPORT_NAMESPACE, 's'), mapping);
    setOoxmlAttribute(root, ooxmlName('', 'count', ''), String(mapping.size));
    writeXlsxPartTree(entries, partPath, document);
}
function indexMapping(reachable: ReadonlySet<number>, length: number): ReadonlyMap<number, number> {
    const mapping = new Map<number, number>();
    for (let index = 0, next = 0; index < length; index += 1) {
        if (reachable.has(index))
            mapping.set(index, next++);
    }
    return mapping;
}
function removeUnmappedChildren(parent: OoxmlXmlElement, elements: readonly OoxmlXmlElement[], mapping: ReadonlyMap<number, number>): void {
    for (const [index, element] of elements.entries()) {
        if (!mapping.has(index))
            parent.children.splice(parent.children.indexOf(element), 1);
    }
}
function rewriteWorksheetMetadataIndexes(entries: Map<string, Uint8Array>, namespaceUri: string, mapping: ReadonlyMap<number, number>): void {
    for (const sheet of inspectXlsxPackage(entries).parts.sheets) {
        if (sheet.kind !== 'worksheet')
            continue;
        const document = readXlsxPartTree(entries, sheet.partPath);
        let changed = false;
        for (const cell of findOoxmlElements(document, namespaceUri, 'c')) {
            const oldIndex = unsignedCellAttribute(cell, 'vm');
            if (oldIndex === undefined)
                continue;
            const next = mapping.get(oldIndex);
            if (next === undefined)
                throw new Error(`XLSX live value metadata index was removed: ${oldIndex}`);
            if (next !== oldIndex) {
                setOoxmlAttribute(cell, ooxmlName('', 'vm', ''), String(next));
                changed = true;
            }
        }
        if (changed)
            writeXlsxPartTree(entries, sheet.partPath, document);
    }
}
function metadataDocument(entries: Map<string, Uint8Array>, metadata: XlsxMetadataModel) {
    const document = readXlsxPartTree(entries, metadata.partPath);
    return { document, root: rootElement(document, rootNamespace(entries, metadata.partPath), 'metadata', metadata.partPath) };
}
function rootNamespace(entries: Map<string, Uint8Array>, partPath: string): string {
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root)
        throw new Error(`XLSX XML root is missing: ${partPath}`);
    return root.name.namespaceUri;
}
function rootElement(document: OoxmlXmlDocument, namespaceUri: string, localName: string, partPath: string): OoxmlXmlElement {
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== localName) {
        throw new Error(`XLSX ${localName} root is invalid: ${partPath}`);
    }
    return itemAt(roots, 0);
}
function unsignedCellAttribute(cell: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(cell, undefined, name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX cell ${name} must be an unsigned integer`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value < 0)
        throw new Error(`XLSX cell ${name} is out of range: ${raw}`);
    return value;
}
function setElementText(element: OoxmlXmlElement, value: string): void {
    element.children = [{ kind: 'text', value }];
}
function requiredMappedIndex(mapping: ReadonlyMap<number, number>, oldIndex: number, label: string): number {
    const mapped = mapping.get(oldIndex);
    if (mapped === undefined)
        throw new Error(`XLSX live ${label} reference was removed: ${oldIndex}`);
    return mapped;
}
function extensionInsertionIndex(root: OoxmlXmlElement): number {
    const extension = childOoxmlElements(root, root.name.namespaceUri, 'extLst')[0];
    return extension ? root.children.indexOf(extension) : root.children.length;
}
