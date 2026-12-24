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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import type { XlsxPackageInspection } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlPackageModel, OoxmlPackageRelationship, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { localQueryTitle, readLocalQuery } from './localQuery.js';
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { pivotSubtotalSettings } from './pivotSubtotalSettings.js';
import { cacheProperties, cacheFieldProperties as standardCacheField, pivotAttributes, reportProperties, pivotSelections } from './pivotContentModel.js';
import { pivotDynamicSource } from './pivotDynamicSource.js';
import { pivotCalculationSettings } from './pivotCalculationSettings.js';
import { validateDefaultedEntities } from './pivotVersionSettings.js';
import { cacheFieldProperties,reportFieldProperties } from './pivotFieldExtensions.js';
import { workbookPivotGroups, workbookReportValues, pivotCacheFeatures } from './pivotWorkbookExtensions.js';
import { parseXlsxPivotLinkedParts, readXlsxPivotCacheExtensions, xlsxTimelineCacheDeclarations } from './pivotLinkedParts.js';

const DATA_MODEL_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.model+data';

export type PivotCatalog = ReturnType<typeof parseXlsxAdvancedDataCatalog>;
export type PivotTable = PivotCatalog['pivotTables'][number];
export type PivotCache = PivotCatalog['pivotCacheDefinitions'][number];

export function parseXlsxAdvancedDataCatalog(entries: OoxmlArchiveEntries, inspection: XlsxPackageInspection) {
    const packageModel = readXlsxPackageGraph(entries);
    const workbookRoot = spreadsheetRoot(entries, inspection.parts.workbook, inspection, 'workbook');
    const workbookRelationships = relationshipsFrom(packageModel, inspection.parts.workbook);
    const ns = inspection.profile.spreadsheetml;
    const declarations = childOoxmlElements(firstOoxmlElement(workbookRoot, ns, 'pivotCaches') ?? workbookRoot, ns, 'pivotCache');
    const timelineDeclarations = xlsxTimelineCacheDeclarations(workbookRoot, ns);
    const extended = workbookPivotGroups(workbookRoot,inspection.profile);
    const cacheGroups = new Map<string|undefined,'olapSlicer'|'workbookReport'>();
    for (const [group,nodes] of [['olapSlicer',extended.olap],['workbookReport',extended.external]] as const)
        for (const node of nodes) cacheGroups.set(getOoxmlAttribute(node,inspection.profile.relationshipAttributes,'id'),group);
    const cacheIdByRelationship = new Map([...extended.olap, ...extended.external, ...timelineDeclarations, ...declarations].map((element) => [
        getOoxmlAttribute(element, inspection.profile.relationshipAttributes, 'id'),
        requiredUnsigned(element, 'cacheId'),
    ]));
    const pivotCacheDefinitions = workbookRelationships.filter((relationship) => relationship.type === inspection.profile.documentRelationships + '/pivotCacheDefinition')
        .map((relationship) => parsePivotCacheDefinition(entries, packageModel, inspection, relationship,
        cacheIdByRelationship.get(relationship.id), cacheGroups.get(relationship.id)));
    const versions=new Map(pivotCacheDefinitions.map(cache=>[cache.cacheId,cache.cacheIdVersion]));
    const pivotTables = internalRelationships(packageModel, 'pivotTable', inspection.profile.documentRelationships)
        .map(({ sourcePart, relationship }) => parsePivotTable(entries, packageModel, inspection, sourcePart, relationship, versions));
    validateDefaultedEntities(pivotTables, pivotCacheDefinitions,
        path => spreadsheetRoot(entries, path, inspection, 'pivotCacheDefinition'));
    const pivotLinks = parseXlsxPivotLinkedParts(entries, inspection, packageModel, workbookRoot);
    const queryTables = internalRelationships(packageModel, 'queryTable')
        .filter(({ relationship }) => relationship.type === inspection.profile.documentRelationships + '/queryTable')
        .map(({ sourcePart, relationship }) => parseQueryTable(entries, inspection, sourcePart, relationship));
    const artifacts = [...entries.keys()].flatMap((partPath) => {
        const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, partPath) ?? '';
        const kind = artifactKind(contentType, packageModel, partPath);
        return kind ? [Object.freeze({
            id: `workbook:advanced-data:${encodeURIComponent(partPath)}`,
            kind,
            partPath,
            contentType,
            execution: 'blocked',
            refresh: 'not-attempted',
            preservation: 'byte-exact-until-explicit-edit',
        })] : [];
    }).sort((left, right) => left.partPath.localeCompare(right.partPath));
    return Object.freeze({
        pivotCacheDefinitions: Object.freeze(pivotCacheDefinitions),
        pivotTables: Object.freeze(pivotTables),
        ...pivotSelections(entries, inspection, pivotTables),
        pivotLinks: Object.freeze(pivotLinks),
        queryTables: Object.freeze(queryTables),
        artifacts: Object.freeze(artifacts),
        executionPolicy: 'blocked-until-explicit-sand-authorization',
        cachedValuesMayBeStale: pivotCacheDefinitions.length > 0 || queryTables.length > 0 || artifacts.length > 0,
    });
}

function parsePivotCacheDefinition(entries: OoxmlArchiveEntries, packageModel: OoxmlPackageModel, inspection: XlsxPackageInspection, relationship: OoxmlPackageRelationship, declaredCacheId: number | undefined, cacheGroup: 'olapSlicer'|'workbookReport'|undefined) {
    assertInternal(entries, relationship, 'pivot cache definition');
    const root = spreadsheetRoot(entries, relationship.resolvedTarget, inspection, 'pivotCacheDefinition');
    const cacheFieldsElement = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'cacheFields');
    if (!cacheFieldsElement || childOoxmlElements(cacheFieldsElement, inspection.profile.spreadsheetml)
        .some(child => child.name.localName !== 'cacheField')) throw new Error('Invalid XLSX cacheFields member');
    const fields = childOoxmlElements(cacheFieldsElement ?? root, inspection.profile.spreadsheetml, 'cacheField')
        .map((element, index) => parseCacheField(element, index, inspection.profile.spreadsheetml));
    assertCount(cacheFieldsElement, fields.length, 'pivot cache fields');
    const recordsRelationship = relationshipsFrom(packageModel, relationship.resolvedTarget)
        .filter((candidate) => candidate.type === inspection.profile.documentRelationships + '/pivotCacheRecords');
    if (recordsRelationship.length > 1)
        throw new Error(`XLSX pivot cache has multiple records parts: ${relationship.resolvedTarget}`);
    const recordsId = getOoxmlAttribute(root, inspection.profile.relationshipAttributes, 'id');
    if (recordsId !== recordsRelationship[0]?.id)
        throw new Error(`XLSX pivot records relationship does not match r:id ${recordsId}: ${relationship.resolvedTarget}`);
    const records = recordsRelationship[0]
        ? parsePivotCacheRecords(entries, inspection, recordsRelationship[0], fields)
        : undefined;
    const ns = inspection.profile.spreadsheetml;
    const itemsElement = firstOoxmlElement(root, ns, 'calculatedItems');
    const calculatedItems = childOoxmlElements(itemsElement ?? root, ns, 'calculatedItem').map(item => Object.freeze({
        field: optionalUnsigned(item, 'field'), formula: getOoxmlAttribute(item, undefined, 'formula'),
        area: parseCalculatedPivotArea(firstOoxmlElement(item, ns, 'pivotArea'), ns),
    }));
    assertCount(itemsElement, calculatedItems.length, 'pivot calculated items');
    const source = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'cacheSource');
    const worksheetSource = firstOoxmlElement(source ?? root, inspection.profile.spreadsheetml, 'worksheetSource');
    const sourceId = getOoxmlAttribute(worksheetSource, inspection.profile.relationshipAttributes, 'id');
    const features=pivotCacheFeatures(root);
    const dynamicSource=pivotDynamicSource(root,inspection.profile.relationshipAttributes);
    return Object.freeze({
        id: `workbook:pivot-cache-definition:${declaredCacheId ?? relationship.id}`,
        ...optionalField('cacheId', declaredCacheId),
        ...(dynamicSource&&{dynamicSource}),
        ...pivotSubtotalSettings(root),
        ...readXlsxPivotCacheExtensions(root, ns),
        ...features,
        ...cacheProperties(root),
        ...cacheFieldProperties(root,features.cacheIdVersion),
        ...(cacheGroup && {cacheGroup}),
        relationshipId: relationship.id,
        partPath: relationship.resolvedTarget,
        source: Object.freeze({
            kind: getOoxmlAttribute(source, undefined, 'type') ?? 'unknown',
            ...(worksheetSource ? {
                ...(sourceId !== undefined && { relationshipId: sourceId }),
                ...optionalField('sheetName', getOoxmlAttribute(worksheetSource, undefined, 'sheet')),
                ...optionalField('reference', getOoxmlAttribute(worksheetSource, undefined, 'ref')),
                ...optionalField('definedName', getOoxmlAttribute(worksheetSource, undefined, 'name')),
            } : {}),
            ...optionalField('connectionId', optionalUnsigned(source, 'connectionId')),
        }),
        ...(booleanAttribute(root,'invalid',false)&&{invalid:true}),
        saveData: booleanAttribute(root, 'saveData', true),
        refreshOnLoad: booleanAttribute(root, 'refreshOnLoad', false),
        ...optionalField('recordCount', optionalUnsigned(root, 'recordCount')),
        fields: Object.freeze(fields),
        calculatedItems: Object.freeze(calculatedItems),
        ...parsePivotDimensions(root, ns),
        ...(records ? { records } : {}),
        execution: 'blocked',
        refresh: 'manual-authorization-required',
    });
}

function parsePivotDimensions(root: OoxmlXmlElement, ns: string) {
    const collection = <T>(groupName: string, childName: string, parse: (node:OoxmlXmlElement) => T) => {
        const group = firstOoxmlElement(root, ns, groupName);
        if (!group) return;
        const values = childOoxmlElements(group, ns, childName).map(element => Object.freeze(parse(element)));
        assertCount(group, values.length, 'pivot ' + groupName);
        return Object.freeze(values);
    };
    const dimensions = collection('dimensions', 'dimension', (element: OoxmlXmlElement) => ({
        name: requiredText(element, 'name'), uniqueName: requiredText(element, 'uniqueName'),
        caption: requiredText(element, 'caption'), measure: booleanAttribute(element, 'measure', false),
    }));
    const measureGroups = collection('measureGroups', 'measureGroup', element => ({
        name: requiredText(element, 'name'), caption: requiredText(element, 'caption'),
    }));
    // Both attributes are optional in ECMA-376. Do not assume index zero for
    // an omitted link, or follow an index outside its own collection.
    const measureDimensionMaps = collection('maps', 'map', (element: OoxmlXmlElement) => {
        const links: {measureGroup?:number;dimension?:number} = {};
        for (const [key, targets] of [['measureGroup', measureGroups], ['dimension', dimensions]] as const) {
            const index = optionalUnsigned(element, key);
            if (index === undefined) continue;
            if (index >= (targets?.length ?? 0)) throw new Error(`XLSX pivot ${key} index out of range: ${index}`);
            links[key] = index;
        }
        return links;
    });
    return { ...(dimensions && { dimensions }), ...(measureGroups && { measureGroups }),
        ...(measureDimensionMaps && { measureDimensionMaps }) };
}

function parseCacheField(element: OoxmlXmlElement, index: number, namespaceUri: string) {
    const shared = firstOoxmlElement(element, namespaceUri, 'sharedItems');
    const sharedItems = shared ? childOoxmlElements(shared).map(parsePivotValue) : [];
    assertCount(shared, sharedItems.length, `pivot cache field ${index + 1} shared items`);
    return Object.freeze({
        index,
        name: requiredText(element, 'name'),
        ...standardCacheField(element),
        ...optionalField('numberFormatId', optionalUnsigned(element, 'numFmtId')),
        databaseField: booleanAttribute(element, 'databaseField', true),
        ...optionalField('caption', getOoxmlAttribute(element, undefined, 'caption')),
        ...optionalField('formula', getOoxmlAttribute(element, undefined, 'formula')),
        ...optionalField('group', parsePivotFieldGroup(firstOoxmlElement(element, namespaceUri, 'fieldGroup'), namespaceUri)),
        sharedItems: Object.freeze(sharedItems),
        ...(shared ? { sharedItemTypes: Object.freeze(childOoxmlElements(shared).map(item => item.name.localName)) } : {}),
    });
}

function parsePivotFieldGroup(group: OoxmlXmlElement | undefined, namespace: string) {
    if (!group) return undefined;
    const range = firstOoxmlElement(group, namespace, 'rangePr');
    const discrete = firstOoxmlElement(group, namespace, 'discretePr');
    const values = firstOoxmlElement(group, namespace, 'groupItems');
    const items = values ? childOoxmlElements(values, namespace) : [];
    const members = discrete ? childOoxmlElements(discrete, namespace, 'x').map(item => requiredUnsigned(item, 'v')) : [];
    assertCount(discrete, members.length, 'pivot discrete group members');
    assertCount(values, items.length, 'pivot group items');
    const number = (key: string) => {
        const source = getOoxmlAttribute(range, undefined, key);
        return source !== undefined && Number.isFinite(Number(source)) ? Number(source) : undefined;
    };
    return Object.freeze({
        ...optionalField('parent', optionalUnsigned(group, 'par')), ...optionalField('base', optionalUnsigned(group, 'base')),
        range: range ? Object.freeze({
            kind: getOoxmlAttribute(range, undefined, 'groupBy') ?? 'range',
            autoStart: booleanAttribute(range, 'autoStart', true), autoEnd: booleanAttribute(range, 'autoEnd', true),
            start: number('startNum'), end: number('endNum'), interval: number('groupInterval') ?? 1,
            startDate: getOoxmlAttribute(range, undefined, 'startDate'), endDate: getOoxmlAttribute(range, undefined, 'endDate'),
        }) : undefined,
        members: Object.freeze(members), items: Object.freeze(items.map(parsePivotValue)),
        itemTypes: Object.freeze(items.map(element => element.name.localName)),
    });
}
function parseCalculatedPivotArea(area: OoxmlXmlElement | undefined, namespace: string) {
    if (!area) return undefined;
    const container = firstOoxmlElement(area, namespace, 'references');
    const references = childOoxmlElements(container ?? area, namespace, 'reference').map(element => {
        const members = childOoxmlElements(element, namespace, 'x').map(item => requiredUnsigned(item, 'v'));
        assertCount(element, members.length, 'pivot calculated reference');
        return Object.freeze({
            field: optionalUnsigned(element, 'field'), selected: booleanAttribute(element, 'selected', true),
            byPosition: booleanAttribute(element, 'byPosition', false), members: Object.freeze(members),
        });
    });
    assertCount(container, references.length, 'pivot calculated references');
    return Object.freeze({
        field: optionalSigned(area, 'field'), type: getOoxmlAttribute(area, undefined, 'type') ?? 'normal',
        dataOnly: booleanAttribute(area, 'dataOnly', true), labelOnly: booleanAttribute(area, 'labelOnly', false),
        grandRow: booleanAttribute(area, 'grandRow', false), grandColumn: booleanAttribute(area, 'grandCol', false),
        offset: getOoxmlAttribute(area, undefined, 'offset'), axis: getOoxmlAttribute(area, undefined, 'axis'),
        useCacheIndex: booleanAttribute(area, 'cacheIndex', false), references: Object.freeze(references),
    });
}

function parsePivotCacheRecords(entries: OoxmlArchiveEntries, inspection: XlsxPackageInspection, relationship: OoxmlPackageRelationship, fields: readonly ReturnType<typeof parseCacheField>[]) {
    assertInternal(entries, relationship, 'pivot cache records');
    const root = spreadsheetRoot(entries, relationship.resolvedTarget, inspection, 'pivotCacheRecords');
    const ns = inspection.profile.spreadsheetml;
    const members = childOoxmlElements(root, ns);
    if (members.at(-1)?.name.localName === 'extLst') members.pop();
    if (members.some(node => node.name.localName !== 'r'))
        throw new Error(`Invalid XLSX pivotCacheRecords child order: ${relationship.resolvedTarget}`);
    const rows = members.map((record, row) => (
        childOoxmlElements(record).map((element, column) => {
            if (element.name.namespaceUri !== ns) throw new Error('Invalid XLSX pivot record namespace');
            const value = parsePivotValue(element);
            if (value && typeof value==='object' && value.kind==='shared-index') {
                const resolved = fields[column]?.sharedItems[value.index];
                if (resolved === undefined)
                    throw new Error(`XLSX pivot record shared item index is out of range: ${value.index} in ${relationship.resolvedTarget} record ${row+1} column ${column+1}`);
                return resolved;
            }
            return value;
        })
    ));
    assertCount(root, rows.length, 'pivot cache records');
    return Object.freeze({ partPath: relationship.resolvedTarget, count: rows.length, rows: Object.freeze(rows.map(row=>Object.freeze(row))) });
}

// Pivot filter column ordinals belong to a report, not to the visible grid.
// Preserve authored thresholds in the AST for inspection without applying a
// worksheet predicate to the report or evaluating unrelated criteria.
function pivotDynamicThresholds(container: OoxmlXmlElement, ns: string) {
    const rows: Array<Partial<Record<'filterId'|'field'|'reference'|'columnId'|'type'|'value'|'maximumValue'|'valueIso'|'maximumValueIso',string>>> = [];
    const attr = (node: OoxmlXmlElement, key: string) => getOoxmlAttribute(node, '', key);
    for (const filter of childOoxmlElements(container, ns, 'filter')) {
        const auto = firstOoxmlElement(filter, ns, 'autoFilter');
        if (!auto) continue;
        for (const col of childOoxmlElements(auto, ns, 'filterColumn')) {
            const criterion = firstOoxmlElement(col, ns, 'dynamicFilter');
            if (!criterion) continue;
            rows.push(Object.freeze(omitUndefined({
                filterId: attr(filter, 'id'), field: attr(filter, 'fld'), reference: attr(auto, 'ref'),
                columnId: attr(col, 'colId'), type: attr(criterion, 'type'), value: attr(criterion, 'val'),
                maximumValue: attr(criterion, 'maxVal'), valueIso: attr(criterion, 'valIso'),
                maximumValueIso: attr(criterion, 'maxValIso'),
            })));
        }
    }
    return rows.length ? Object.freeze(rows) : undefined;
}

function parsePivotTable(entries: OoxmlArchiveEntries, packageModel: OoxmlPackageModel, inspection: XlsxPackageInspection, sourcePart: string, relationship: OoxmlPackageRelationship, versions: ReadonlyMap<number|undefined,Parameters<typeof reportFieldProperties>[2]>) {
    assertInternal(entries, relationship, 'pivot table');
    const root = spreadsheetRoot(entries, relationship.resolvedTarget, inspection, 'pivotTableDefinition');
    const locations = childOoxmlElements(root, inspection.profile.spreadsheetml, 'location');
    if (locations.length !== 1) throw new Error(`XLSX pivot table requires one location: ${relationship.resolvedTarget}`);
    const location = locations[0];
    const properties=reportFieldProperties(root,sourcePart===inspection.parts.workbook,versions.get(requiredUnsigned(root,'cacheId')));
    const calculations=pivotCalculationSettings(root);
    const fieldsElement = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'pivotFields');
    const ns = inspection.profile.spreadsheetml;
    if (fieldsElement && childOoxmlElements(fieldsElement, ns).some(child => child.name.localName !== 'pivotField'))
        throw new Error('Invalid XLSX pivotFields member');
    type IgnoredField = {
        readonly index:number;readonly ignored:true;readonly items:readonly never[];readonly subtotals:readonly never[];
        readonly insertPageBreak?:never;readonly insertBlankRow?:never;readonly axis?:never;readonly dataField?:never;
        readonly name?:never;readonly sortType?:never;readonly properties?:never;readonly defaultSubtotal?:never;
        readonly repeatLabels?:never;readonly compact?:never;readonly outline?:never;readonly subtotalTop?:never;
        readonly numberFormatId?:never;readonly includeNewItemsInFilter?:never;readonly showAll?:never;
    };
    const fields = childOoxmlElements(fieldsElement ?? root, ns, 'pivotField').map((field, index) => {
        // Keep the physical slot for sourceField indices but ignore its
        // fallback role, labels and items (§2.4.105).
        if (calculations.ignored.has(index)||properties.ignoredFields.has(index)) return Object.freeze<IgnoredField>({index,ignored:true,
            items:Object.freeze([]),subtotals:Object.freeze([])});
        const itemsElement = firstOoxmlElement(field, ns, 'items');
        const items = childOoxmlElements(itemsElement ?? field, ns, 'item').map(item => Object.freeze({
            ...optionalField('cacheIndex', optionalUnsigned(item, 'x')), kind: getOoxmlAttribute(item, undefined, 't') ?? 'data',
            hidden: booleanAttribute(item, 'h', false), ...optionalField('caption', getOoxmlAttribute(item, undefined, 'n')),
            ...(getOoxmlAttribute(item, '', 'sd') !== undefined ? { detailsHidden: booleanAttribute(item, 'sd', true) } : {}),
        }));
        assertCount(itemsElement, items.length, 'pivot field items');
        const subtotals = ['sum', 'countA', 'avg', 'max', 'min', 'product', 'count', 'stdDev', 'stdDevP', 'var', 'varP'];
        return Object.freeze({
            ...optionalField('numberFormatId', optionalUnsigned(field, 'numFmtId')),
            properties: pivotAttributes(field),
            index, ...optionalField('axis', getOoxmlAttribute(field, undefined, 'axis')), ...optionalField('name', getOoxmlAttribute(field, undefined, 'name')),
            compact: booleanAttribute(field, 'compact', true), outline: booleanAttribute(field, 'outline', true),
            ...optionalField('sortType',getOoxmlAttribute(field, '', 'sortType')),
            ...(getOoxmlAttribute(field, '', 'includeNewItemsInFilter')!==undefined?
                {includeNewItemsInFilter:booleanAttribute(field,'includeNewItemsInFilter',false)}:{}),
            defaultSubtotal: booleanAttribute(field, 'defaultSubtotal', true),
            subtotalTop: booleanAttribute(field,'subtotalTop',true), repeatLabels:properties.fields.get(index)?.repeatLabels??false,
            insertBlankRow:booleanAttribute(field,'insertBlankRow',false),
            insertPageBreak:booleanAttribute(field,'insertPageBreak',false),
            subtotals: Object.freeze(subtotals.filter(name => booleanAttribute(field, name + 'Subtotal', false))),
            dataField: booleanAttribute(field, 'dataField', false), showAll: booleanAttribute(field, 'showAll', true),
            items: Object.freeze(items),
        });
    });
    if (fieldsElement && !fields.length) throw new Error('XLSX pivotFields cannot be empty');
    assertCount(fieldsElement, fields.length, 'pivot table fields');
    const dataFieldsElement = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'dataFields');
    const dataFields = childOoxmlElements(dataFieldsElement ?? root, inspection.profile.spreadsheetml, 'dataField').map((field,index) => {
        const aggregate = calculations.aggregates.get(index);
        const futureField = properties.futureFields.get(index);
        return Object.freeze({
        name: getOoxmlAttribute(field, undefined, 'name') ?? '', field: requiredUnsigned(field, 'fld'),
        subtotal: properties.counts.get(index)?.isCountDistinct ? 'countDistinct' : getOoxmlAttribute(field, '', 'subtotal') ?? 'sum',
        showDataAs: properties.data.get(index)?.pivotShowAs ?? getOoxmlAttribute(field, '', 'showDataAs') ?? 'normal',
        ...optionalField('sourceField', properties.data.get(index)?.sourceField),
        ...(futureField!==undefined&&{
            legacyField:requiredUnsigned(field,'fld'),field:futureField,sourceField:futureField,
        }),
        ...(aggregate&&{
            legacyField:requiredUnsigned(field,'fld'),legacySubtotal:getOoxmlAttribute(field,'','subtotal')??'sum',
            field:aggregate.sourceField,subtotal:aggregate.aggregationType,
            ...aggregate,
        }),
        baseField: optionalSigned(field, 'baseField') ?? -1, baseItem: optionalUnsigned(field, 'baseItem') ?? 1048832,
        numberFormatId: optionalUnsigned(field, 'numFmtId'),
        });
    });
    assertCount(dataFieldsElement, dataFields.length, 'pivot table data fields');
    const style = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'pivotTableStyleInfo');
    const compact = booleanAttribute(root, 'compact', true);
    const outline = booleanAttribute(root, 'outline', false);
    const cacheLink = relationshipsFrom(packageModel, relationship.resolvedTarget)
        .find(item => item.targetMode === 'Internal' && item.type === inspection.profile.documentRelationships + '/pivotCacheDefinition');
    const chartFormats = firstOoxmlElement(root, ns, 'chartFormats');
    const filters = firstOoxmlElement(root,ns,'filters');
    const dynamicThresholds = filters && pivotDynamicThresholds(filters,ns);
    return Object.freeze({
        id: `${sourcePart===inspection.parts.workbook?'workbook':'worksheet'}:pivot-table:${encodeURIComponent(relationship.resolvedTarget)}`,
        ...(sourcePart===inspection.parts.workbook && {nonWorksheet:true,...workbookReportValues(root)}),
        sourcePart,
        relationshipId: relationship.id,
        partPath: relationship.resolvedTarget,
        name: requiredText(root, 'name'),
        cacheId: requiredUnsigned(root, 'cacheId'), ...optionalField('cachePartPath',cacheLink?.resolvedTarget),
        layout: Object.freeze({ mode: compact ? 'compact' : outline ? 'outline' : 'tabular', compact, outline,
            compactData: booleanAttribute(root, 'compactData', true), outlineData: booleanAttribute(root, 'outlineData', false),
            indent: optionalUnsigned(root, 'indent') ?? 1 }),
        dataCaption: requiredText(root, 'dataCaption'),
        ...reportProperties(root),
        ...optionalField('grandTotalCaption', getOoxmlAttribute(root,'','grandTotalCaption')),

        ...(filters && {hasFilters:true}),
        ...(dynamicThresholds && {dynamicThresholds}),
        showDrill: booleanAttribute(root, 'showDrill', true),showHeaders:booleanAttribute(root,'showHeaders',true),
        refreshDataOnOpen: booleanAttribute(root, 'refreshDataOnOpen', false),
        ...(location ? { location: Object.freeze({ reference: requiredText(location, 'ref'),
            firstHeaderRow: requiredUnsigned(location, 'firstHeaderRow'), firstDataRow: requiredUnsigned(location, 'firstDataRow'),
            firstDataColumn: requiredUnsigned(location, 'firstDataCol'), rowPageCount: optionalUnsigned(location, 'rowPageCount') ?? 0,
            columnPageCount: optionalUnsigned(location, 'colPageCount') ?? 0 }) } : {}),
        fields: Object.freeze(fields),
        dataFields: Object.freeze(dataFields),
        ...(properties.fieldExtensions&&{fieldExtensions:properties.fieldExtensions}),
        ...(calculations.settings.length&&{calculationExtensions:calculations.settings}),
        ...pivotSubtotalSettings(root),
        chartFormats: Object.freeze(childOoxmlElements(chartFormats ?? root, ns, 'chartFormat').map(item => Object.freeze({
            chart: optionalUnsigned(item, 'chart'), format: optionalUnsigned(item, 'format'),
            series: booleanAttribute(item, 'series', false),
        }))),
        ...(style ? { style: Object.freeze({ name: getOoxmlAttribute(style, undefined, 'name'),
            showRowHeaders: booleanAttribute(style, 'showRowHeaders', false),
            showColumnHeaders: booleanAttribute(style, 'showColHeaders', false),
            showRowStripes: booleanAttribute(style, 'showRowStripes', false),
            showColumnStripes: booleanAttribute(style, 'showColStripes', false),
            showLastColumn: booleanAttribute(style, 'showLastColumn', true),
        }) } : {}),
        dataOnRows: booleanAttribute(root, 'dataOnRows', false),
        rowAxis: parsePivotFormulaAxis(root, 'row', ns),
        columnAxis: parsePivotFormulaAxis(root, 'col', ns),
        pageFields: Object.freeze(childOoxmlElements(firstOoxmlElement(root, ns, 'pageFields') ?? root, ns, 'pageField')
            .map(field => Object.freeze(omitUndefined({ field: signedPivotField(getOoxmlAttribute(field, undefined, 'fld')),
                selected: optionalUnsigned(field, 'item'), caption: getOoxmlAttribute(field, undefined, 'cap') })))),
        rowGrandTotals: booleanAttribute(root, 'rowGrandTotals', true),
        columnGrandTotals: booleanAttribute(root, 'colGrandTotals', true),
        execution: 'blocked',
    });
}

function optionalSigned(element: OoxmlXmlElement, name: string) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (!/^[+-]?\d+$/u.test(raw?.trim() ?? '')) return undefined;
    const value = Number(raw);
    return value >= -0x80000000 && value <= 0x7FFFFFFF ? value : undefined;
}
function signedPivotField(raw: string | undefined) {
    if (!/^[+-]?\d+$/u.test(raw?.trim() ?? '')) return undefined;
    const value = Number(raw);
    return Number.isSafeInteger(value) && value >= -2 && value <= 0x7FFFFFFF ? value : undefined;
}
function parsePivotFormulaAxis(root: OoxmlXmlElement, prefix: string, ns: string) {
    const fields = firstOoxmlElement(root, ns, prefix + 'Fields');
    const items = firstOoxmlElement(root, ns, prefix + 'Items');
    if (fields && childOoxmlElements(fields, ns).some(child => child.name.localName !== 'field'))
        throw new Error('Invalid XLSX '+prefix+'Fields member');
    const assignments = childOoxmlElements(fields ?? root, ns, 'field')
        .map(field => signedPivotField(getOoxmlAttribute(field, undefined, 'x')));
    const displayed = childOoxmlElements(items ?? root, ns, 'i').map(item => Object.freeze({
        kind: getOoxmlAttribute(item, undefined, 't') ?? 'data',
        ...optionalField('dataField', optionalUnsigned(item, 'i')), repeat: optionalUnsigned(item, 'r') ?? 0,
        indexes: Object.freeze(childOoxmlElements(item, ns, 'x').map(index => optionalSigned(index, 'v') ?? 0)),
    }));
    if (fields && !assignments.length) throw new Error('XLSX '+prefix+'Fields cannot be empty');
    assertCount(fields, assignments.length, 'pivot axis fields');
    assertCount(items, displayed.length, 'pivot axis items');
    return Object.freeze({ fields: Object.freeze(assignments), items: Object.freeze(displayed),
        ...(assignments.length && !items ? {missingItems:true} : {}) });
}

function parseQueryTable(entries: OoxmlArchiveEntries, inspection: XlsxPackageInspection, sourcePart: string, relationship: OoxmlPackageRelationship) {
    assertInternal(entries, relationship, 'query table');
    const root = spreadsheetRoot(entries, relationship.resolvedTarget, inspection, 'queryTable');
    const refresh = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'queryTableRefresh');
    const fieldsElement = firstOoxmlElement(refresh ?? root, inspection.profile.spreadsheetml, 'queryTableFields');
    const fields = childOoxmlElements(fieldsElement ?? root, inspection.profile.spreadsheetml, 'queryTableField').map((field) => Object.freeze({
        id: requiredUnsigned(field, 'id'), ...optionalField('name', getOoxmlAttribute(field, undefined, 'name')),
        dataBound: booleanAttribute(field, 'dataBound', true),
        rowNumbers: booleanAttribute(field, 'rowNumbers', false),
        clipped: booleanAttribute(field, 'clipped', false),
        fillFormulas: booleanAttribute(field, 'fillFormulas', false),
        ...optionalField('tableColumnId', optionalUnsigned(field, 'tableColumnId')),
    }));
    assertCount(fieldsElement, fields.length, 'query table fields');
    const deleted = firstOoxmlElement(refresh ?? root, inspection.profile.spreadsheetml, 'queryTableDeletedFields');
    const deletedFields = childOoxmlElements(deleted ?? root, inspection.profile.spreadsheetml, 'deletedField')
        .map(field => requiredText(field, 'name'));
    assertCount(deleted, deletedFields.length, 'deleted query table fields');
    // AG_AutoFormat carries no schema defaults. Preserve explicit false as
    // distinct from a setting delegated to the importing application.
    const autoFormat: Record<string, number | boolean> = {};
    const autoFormatId = optionalUnsigned(root, 'autoFormatId');
    if (autoFormatId !== undefined) autoFormat.autoFormatId = autoFormatId;
    for (const field of ['applyNumberFormats', 'applyBorderFormats', 'applyFontFormats',
        'applyPatternFormats', 'applyAlignmentFormats', 'applyWidthHeightFormats']) {
        const value = booleanAttribute(root, field, undefined);
        if (value !== undefined) autoFormat[field] = value;
    }
    return Object.freeze({
        id: `worksheet:query-table:${encodeURIComponent(relationship.resolvedTarget)}`,
        sourcePart,
        relationshipId: relationship.id,
        partPath: relationship.resolvedTarget,
        name: localQueryTitle(root) ?? requiredText(root, 'name'),
        ...readLocalQuery(root),
        connectionId: requiredUnsigned(root, 'connectionId'),
        refreshOnLoad: booleanAttribute(root, 'refreshOnLoad', false),
        backgroundRefresh: booleanAttribute(root, 'backgroundRefresh', true),
        disableRefresh: booleanAttribute(root, 'disableRefresh', false),
        deletedFields: Object.freeze(deletedFields),
        ...(Object.keys(autoFormat).length && {autoFormat:Object.freeze(autoFormat)}),
        fields: Object.freeze(fields),
        execution: 'blocked',
        cachedDataState: 'preserved-may-be-stale',
    });
}

function parsePivotValue(element: OoxmlXmlElement) {
    const raw = getOoxmlAttribute(element, undefined, 'v');
    if (element.name.localName === 'm') return null;
    if (raw === undefined) throw new Error(`XLSX pivot cache ${element.name.localName} requires v`);
    if (element.name.localName === 's') return raw;
    if (element.name.localName === 'n') return numberValue(raw);
    if (element.name.localName === 'b') {
        if (!['0','1','false','true'].includes(raw.trim())) throw new Error('Invalid XLSX pivot boolean: ' + raw);
        return raw.trim() === '1' || raw.trim() === 'true';
    }
    if (element.name.localName === 'd') {
        if (!/^\d{4,}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)?$/u.test(raw.trim()) || !Number.isFinite(Date.parse(raw.trim())))
            throw new Error('Invalid XLSX pivot date: ' + raw);
        return raw.trim();
    }
    if (element.name.localName === 'e') return Object.freeze({ kind: 'error', code: raw });
    if (element.name.localName === 'x') return Object.freeze({ kind: 'shared-index', index: unsignedValue(raw, 'pivot shared item index') });
    throw new Error(`Unsupported XLSX pivot cache value: ${element.name.qualifiedName}`);
}

function artifactKind(contentType: string, packageModel: OoxmlPackageModel, partPath: string) {
    if (contentType.toLowerCase() === DATA_MODEL_CONTENT_TYPE)
        return 'data-model';
    const lower = contentType.toLowerCase();
    if (lower.includes('datamashup') || lower.includes('powerquery') || lower.includes('querydefinition'))
        return 'query-definition';
    const relationships = packageModel.relationshipSets.flatMap(({ relationships }) => relationships)
        .filter(({ targetMode, resolvedTarget }) => targetMode === 'Internal' && resolvedTarget === partPath)
        .map(({ type }) => type.toLowerCase());
    // MS-XLSX customData is opaque add-in storage, not a query definition.
    if (relationships.some((type) => type.includes('mashup'))) return 'query-definition';
    return undefined;
}

function internalRelationships(packageModel: OoxmlPackageModel, kind: string, namespace?: string) {
    return packageModel.relationshipSets.flatMap(({ sourcePart, relationships }) => relationships
        .filter((relationship) => namespace ? relationship.type === namespace + '/' + kind : relationshipKind(relationship) === kind)
        .map((relationship) => {
            if (relationship.targetMode !== 'Internal') throw new Error(`XLSX ${kind} relationship must be internal: ${sourcePart}#${relationship.id}`);
            return { sourcePart, relationship };
        }));
}
function relationshipKind(relationship: OoxmlPackageRelationship) { return relationship.type.split('/').pop(); }
function relationshipsFrom(model: OoxmlPackageModel, sourcePart: string) { return model.relationshipSets.find((set) => set.sourcePart === sourcePart)?.relationships ?? []; }
function spreadsheetRoot(entries: OoxmlArchiveEntries, partPath: string, inspection: XlsxPackageInspection, localName: string) { const document = inspectXlsxPartTree(entries, partPath); const root = document.children.find((node) => node.kind === 'element'); if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== localName) throw new Error(`XLSX ${localName} root is invalid: ${partPath}`); return root; }
function assertInternal(entries: OoxmlArchiveEntries, relationship: OoxmlPackageRelationship, label: string) { if (relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) throw new Error(`XLSX ${label} target must be an existing internal part`); }
function requiredText(element: OoxmlXmlElement, name: string) { const value = getOoxmlAttribute(element, undefined, name); if (!value) throw new Error(`XLSX ${name} is required`); return value; }
function requiredUnsigned(element: OoxmlXmlElement, name: string): number { const value = optionalUnsigned(element, name); if (value === undefined) throw new Error(`XLSX ${name} is required`); return value; }
function optionalUnsigned(element: OoxmlXmlElement | undefined, name: string): number | undefined { if (!element) return undefined; const raw = getOoxmlAttribute(element, undefined, name); return raw === undefined ? undefined : unsignedValue(raw, name); }
function unsignedValue(raw: string, name: string) { if (!/^(?:\+?\d+|-0+)$/u.test(raw?.trim() ?? '')) throw new Error(`XLSX ${name} must be an unsigned integer: ${raw}`); const value = Number(raw); if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF) throw new Error(`XLSX ${name} is out of range: ${raw}`); return value; }
function numberValue(raw: string) { const value = Number(raw); if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(raw.trim()) || !Number.isFinite(value)) throw new Error(`XLSX pivot numeric value is invalid: ${raw}`); return value; }
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean): boolean;
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean | undefined): boolean | undefined;
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean | undefined): boolean | undefined { const raw = getOoxmlAttribute(element, undefined, name)?.trim(); if (raw === undefined) return fallback; if (['1', 'true', 'on'].includes(raw)) return true; if (['0', 'false', 'off'].includes(raw)) return false; throw new Error(`XLSX ${name} boolean is invalid: ${raw}`); }
function assertCount(element: OoxmlXmlElement | undefined, actual: number, label: string): void { if (!element) return; const expected = optionalUnsigned(element, 'count'); if (expected !== undefined && expected !== actual) throw new Error(`XLSX ${label} count ${expected} does not match ${actual}`); }
