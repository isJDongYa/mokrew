// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/advancedData.mjs
import { inspectXlsxPartTree, readXlsxPackageGraph } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxPivotLinkedParts, readXlsxPivotCacheExtensions, xlsxTimelineCacheDeclarations } from './pivotLinkedParts.js';

const DATA_MODEL_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.model+data';

export function parseXlsxAdvancedDataCatalog(entries, inspection) {
    const packageModel = readXlsxPackageGraph(entries);
    const workbookRoot = spreadsheetRoot(entries, inspection.parts.workbook, inspection, 'workbook');
    const workbookRelationships = relationshipsFrom(packageModel, inspection.parts.workbook);
    const ns = inspection.profile.spreadsheetml;
    const declarations = childOoxmlElements(firstOoxmlElement(workbookRoot, ns, 'pivotCaches') ?? workbookRoot, ns, 'pivotCache');
    const timelineDeclarations = xlsxTimelineCacheDeclarations(workbookRoot, ns);
    const cacheIdByRelationship = new Map([...timelineDeclarations, ...declarations].map((element) => [
        getOoxmlAttribute(element, inspection.profile.relationshipAttributes, 'id'),
        requiredUnsigned(element, 'cacheId'),
    ]));
    const pivotCacheDefinitions = workbookRelationships.filter((relationship) => relationshipKind(relationship) === 'pivotCacheDefinition')
        .map((relationship) => parsePivotCacheDefinition(entries, packageModel, inspection, relationship,
        cacheIdByRelationship.get(relationship.id)));
    const pivotTables = internalRelationships(packageModel, 'pivotTable')
        .map(({ sourcePart, relationship }) => parsePivotTable(entries, packageModel, inspection, sourcePart, relationship));
    const pivotLinks = parseXlsxPivotLinkedParts(entries, inspection, packageModel, workbookRoot);
    const queryTables = internalRelationships(packageModel, 'queryTable')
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
        pivotLinks: Object.freeze(pivotLinks),
        queryTables: Object.freeze(queryTables),
        artifacts: Object.freeze(artifacts),
        executionPolicy: 'blocked-until-explicit-sand-authorization',
        cachedValuesMayBeStale: pivotCacheDefinitions.length > 0 || queryTables.length > 0 || artifacts.length > 0,
    });
}

function parsePivotCacheDefinition(entries, packageModel, inspection, relationship, declaredCacheId) {
    assertInternal(entries, relationship, 'pivot cache definition');
    const root = spreadsheetRoot(entries, relationship.resolvedTarget, inspection, 'pivotCacheDefinition');
    const cacheFieldsElement = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'cacheFields');
    const fields = childOoxmlElements(cacheFieldsElement ?? root, inspection.profile.spreadsheetml, 'cacheField')
        .map((element, index) => parseCacheField(element, index, inspection.profile.spreadsheetml));
    assertCount(cacheFieldsElement, fields.length, 'pivot cache fields');
    const recordsRelationship = relationshipsFrom(packageModel, relationship.resolvedTarget)
        .filter((candidate) => relationshipKind(candidate) === 'pivotCacheRecords');
    if (recordsRelationship.length > 1)
        throw new Error(`XLSX pivot cache has multiple records parts: ${relationship.resolvedTarget}`);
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
    return Object.freeze({
        id: `workbook:pivot-cache-definition:${declaredCacheId ?? relationship.id}`,
        cacheId: declaredCacheId,
        ...readXlsxPivotCacheExtensions(root, ns),
        relationshipId: relationship.id,
        partPath: relationship.resolvedTarget,
        source: Object.freeze({
            kind: getOoxmlAttribute(source, undefined, 'type') ?? 'unknown',
            ...(worksheetSource ? {
                sheetName: getOoxmlAttribute(worksheetSource, undefined, 'sheet'),
                reference: getOoxmlAttribute(worksheetSource, undefined, 'ref'),
                definedName: getOoxmlAttribute(worksheetSource, undefined, 'name'),
            } : {}),
            ...(optionalUnsigned(source, 'connectionId') !== undefined ? { connectionId: optionalUnsigned(source, 'connectionId') } : {}),
        }),
        saveData: booleanAttribute(root, 'saveData', true),
        refreshOnLoad: booleanAttribute(root, 'refreshOnLoad', false),
        recordCount: optionalUnsigned(root, 'recordCount'),
        fields: Object.freeze(fields),
        calculatedItems: Object.freeze(calculatedItems),
        ...(records ? { records } : {}),
        execution: 'blocked',
        refresh: 'manual-authorization-required',
    });
}

function parseCacheField(element, index, namespaceUri) {
    const shared = firstOoxmlElement(element, namespaceUri, 'sharedItems');
    const sharedItems = shared ? childOoxmlElements(shared).map(parsePivotValue) : [];
    assertCount(shared, sharedItems.length, `pivot cache field ${index + 1} shared items`);
    return Object.freeze({
        index,
        name: requiredText(element, 'name'),
        ...(optionalUnsigned(element, 'numFmtId') !== undefined ? { numberFormatId: optionalUnsigned(element, 'numFmtId') } : {}),
        databaseField: booleanAttribute(element, 'databaseField', true),
        caption: getOoxmlAttribute(element, undefined, 'caption'),
        formula: getOoxmlAttribute(element, undefined, 'formula'),
        group: parsePivotFieldGroup(firstOoxmlElement(element, namespaceUri, 'fieldGroup'), namespaceUri),
        sharedItems: Object.freeze(sharedItems),
        ...(shared ? { sharedItemTypes: Object.freeze(childOoxmlElements(shared).map(item => item.name.localName)) } : {}),
    });
}

function parsePivotFieldGroup(group, namespace) {
    if (!group) return undefined;
    const range = firstOoxmlElement(group, namespace, 'rangePr');
    const discrete = firstOoxmlElement(group, namespace, 'discretePr');
    const values = firstOoxmlElement(group, namespace, 'groupItems');
    const items = values ? childOoxmlElements(values, namespace) : [];
    const members = discrete ? childOoxmlElements(discrete, namespace, 'x').map(item => requiredUnsigned(item, 'v')) : [];
    assertCount(discrete, members.length, 'pivot discrete group members');
    assertCount(values, items.length, 'pivot group items');
    const number = key => {
        const source = getOoxmlAttribute(range, undefined, key);
        return source !== undefined && Number.isFinite(Number(source)) ? Number(source) : undefined;
    };
    return Object.freeze({
        parent: optionalUnsigned(group, 'par'), base: optionalUnsigned(group, 'base'),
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
function parseCalculatedPivotArea(area, namespace) {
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

function parsePivotCacheRecords(entries, inspection, relationship, fields) {
    assertInternal(entries, relationship, 'pivot cache records');
    const root = spreadsheetRoot(entries, relationship.resolvedTarget, inspection, 'pivotCacheRecords');
    const rows = childOoxmlElements(root, inspection.profile.spreadsheetml, 'r').map((record) => (
        childOoxmlElements(record).map((element, column) => {
            const value = parsePivotValue(element);
            if (value?.kind === 'shared-index') {
                const resolved = fields[column]?.sharedItems[value.index];
                if (resolved === undefined)
                    throw new Error(`XLSX pivot record shared item index is out of range: ${value.index}`);
                return resolved;
            }
            return value;
        })
    ));
    assertCount(root, rows.length, 'pivot cache records');
    return Object.freeze({ partPath: relationship.resolvedTarget, count: rows.length, rows: Object.freeze(rows.map(Object.freeze)) });
}

function parsePivotTable(entries, packageModel, inspection, sourcePart, relationship) {
    assertInternal(entries, relationship, 'pivot table');
    const root = spreadsheetRoot(entries, relationship.resolvedTarget, inspection, 'pivotTableDefinition');
    const location = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'location');
    const fieldsElement = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'pivotFields');
    const ns = inspection.profile.spreadsheetml;
    const fields = childOoxmlElements(fieldsElement ?? root, ns, 'pivotField').map((field, index) => {
        const itemsElement = firstOoxmlElement(field, ns, 'items');
        const items = childOoxmlElements(itemsElement ?? field, ns, 'item').map(item => Object.freeze({
            cacheIndex: optionalUnsigned(item, 'x'), kind: getOoxmlAttribute(item, undefined, 't') ?? 'data',
            hidden: booleanAttribute(item, 'h', false), caption: getOoxmlAttribute(item, undefined, 'n'),
            ...(getOoxmlAttribute(item, '', 'sd') !== undefined ? { detailsHidden: booleanAttribute(item, 'sd', true) } : {}),
        }));
        assertCount(itemsElement, items.length, 'pivot field items');
        const subtotals = ['sum', 'countA', 'avg', 'max', 'min', 'product', 'count', 'stdDev', 'stdDevP', 'var', 'varP'];
        return Object.freeze({
            index, axis: getOoxmlAttribute(field, undefined, 'axis'), name: getOoxmlAttribute(field, undefined, 'name'),
            compact: booleanAttribute(field, 'compact', true), outline: booleanAttribute(field, 'outline', true),
            defaultSubtotal: booleanAttribute(field, 'defaultSubtotal', true),
            subtotalTop: booleanAttribute(field,'subtotalTop',true), repeatLabels:childOoxmlElements(field,ns,'extLst').some(exts=>childOoxmlElements(exts,ns,'ext').some(ext=>
                ext.children.some(x=>x.kind==='element' && x.name.localName==='pivotField' && booleanAttribute(x,'fillDownLabels',false)))),
            insertBlankRow:booleanAttribute(field,'insertBlankRow',false),
            insertPageBreak:booleanAttribute(field,'insertPageBreak',false),
            subtotals: Object.freeze(subtotals.filter(name => booleanAttribute(field, name + 'Subtotal', false))),
            dataField: booleanAttribute(field, 'dataField', false), showAll: booleanAttribute(field, 'showAll', true),
            items: Object.freeze(items),
        });
    });
    assertCount(fieldsElement, fields.length, 'pivot table fields');
    const dataFieldsElement = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'dataFields');
    const dataFields = childOoxmlElements(dataFieldsElement ?? root, inspection.profile.spreadsheetml, 'dataField').map((field) => Object.freeze({
        name: getOoxmlAttribute(field, undefined, 'name') ?? '', field: requiredUnsigned(field, 'fld'),
        subtotal: getOoxmlAttribute(field, undefined, 'subtotal') ?? 'sum',
        showDataAs: getOoxmlAttribute(field, undefined, 'showDataAs') ?? 'normal',
        baseField: optionalSigned(field, 'baseField') ?? -1, baseItem: optionalUnsigned(field, 'baseItem') ?? 1048832,
        numberFormatId: optionalUnsigned(field, 'numFmtId'),
    }));
    assertCount(dataFieldsElement, dataFields.length, 'pivot table data fields');
    const style = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'pivotTableStyleInfo');
    const compact = booleanAttribute(root, 'compact', true);
    const outline = booleanAttribute(root, 'outline', false);
    const cacheLink = relationshipsFrom(packageModel, relationship.resolvedTarget)
        .find(item => item.targetMode === 'Internal' && relationshipKind(item) === 'pivotCacheDefinition');
    const chartFormats = firstOoxmlElement(root, ns, 'chartFormats');
    return Object.freeze({
        id: `worksheet:pivot-table:${encodeURIComponent(relationship.resolvedTarget)}`,
        sourcePart,
        relationshipId: relationship.id,
        partPath: relationship.resolvedTarget,
        name: requiredText(root, 'name'),
        cacheId: requiredUnsigned(root, 'cacheId'), cachePartPath: cacheLink?.resolvedTarget,
        layout: Object.freeze({ mode: compact ? 'compact' : outline ? 'outline' : 'tabular', compact, outline,
            compactData: booleanAttribute(root, 'compactData', true), outlineData: booleanAttribute(root, 'outlineData', false),
            indent: optionalUnsigned(root, 'indent') ?? 1 }),
        dataCaption: requiredText(root, 'dataCaption'),
        showDrill: booleanAttribute(root, 'showDrill', true),showHeaders:booleanAttribute(root,'showHeaders',true),
        refreshDataOnOpen: booleanAttribute(root, 'refreshDataOnOpen', false),
        ...(location ? { location: Object.freeze({ reference: requiredText(location, 'ref'),
            firstHeaderRow: requiredUnsigned(location, 'firstHeaderRow'), firstDataRow: requiredUnsigned(location, 'firstDataRow'),
            firstDataColumn: requiredUnsigned(location, 'firstDataCol'), rowPageCount: optionalUnsigned(location, 'rowPageCount'),
            columnPageCount: optionalUnsigned(location, 'colPageCount') }) } : {}),
        fields: Object.freeze(fields),
        dataFields: Object.freeze(dataFields),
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
            .map(field => Object.freeze({ field: signedPivotField(getOoxmlAttribute(field, undefined, 'fld')),
                selected: optionalUnsigned(field, 'item'), caption: getOoxmlAttribute(field, undefined, 'cap') }))),
        rowGrandTotals: booleanAttribute(root, 'rowGrandTotals', true),
        columnGrandTotals: booleanAttribute(root, 'colGrandTotals', true),
        execution: 'blocked',
    });
}

function optionalSigned(element, name) {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (!/^[+-]?\d+$/u.test(raw ?? '')) return undefined;
    const value = Number(raw);
    return value >= -0x80000000 && value <= 0x7FFFFFFF ? value : undefined;
}
function signedPivotField(raw) {
    if (!/^-?\d+$/u.test(raw ?? '')) return undefined;
    const value = Number(raw);
    return Number.isSafeInteger(value) && value >= -2 && value <= 0x7FFFFFFF ? value : undefined;
}
function parsePivotFormulaAxis(root, prefix, ns) {
    const fields = firstOoxmlElement(root, ns, prefix + 'Fields');
    const items = firstOoxmlElement(root, ns, prefix + 'Items');
    const assignments = childOoxmlElements(fields ?? root, ns, 'field')
        .map(field => signedPivotField(getOoxmlAttribute(field, undefined, 'x')));
    const displayed = childOoxmlElements(items ?? root, ns, 'i').map(item => Object.freeze({
        kind: getOoxmlAttribute(item, undefined, 't') ?? 'data',
        dataField: optionalUnsigned(item, 'i'), repeat: optionalUnsigned(item, 'r') ?? 0,
        indexes: Object.freeze(childOoxmlElements(item, ns, 'x').map(index => optionalUnsigned(index, 'v') ?? 0)),
    }));
    assertCount(fields, assignments.length, 'pivot axis fields');
    assertCount(items, displayed.length, 'pivot axis items');
    return Object.freeze({ fields: Object.freeze(assignments), items: Object.freeze(displayed) });
}

function parseQueryTable(entries, inspection, sourcePart, relationship) {
    assertInternal(entries, relationship, 'query table');
    const root = spreadsheetRoot(entries, relationship.resolvedTarget, inspection, 'queryTable');
    const refresh = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'queryTableRefresh');
    const fieldsElement = firstOoxmlElement(refresh ?? root, inspection.profile.spreadsheetml, 'queryTableFields');
    const fields = childOoxmlElements(fieldsElement ?? root, inspection.profile.spreadsheetml, 'queryTableField').map((field) => Object.freeze({
        id: requiredUnsigned(field, 'id'), name: requiredText(field, 'name'),
        ...(optionalUnsigned(field, 'tableColumnId') !== undefined ? { tableColumnId: optionalUnsigned(field, 'tableColumnId') } : {}),
    }));
    assertCount(fieldsElement, fields.length, 'query table fields');
    return Object.freeze({
        id: `worksheet:query-table:${encodeURIComponent(relationship.resolvedTarget)}`,
        sourcePart,
        relationshipId: relationship.id,
        partPath: relationship.resolvedTarget,
        name: requiredText(root, 'name'),
        connectionId: requiredUnsigned(root, 'connectionId'),
        refreshOnLoad: booleanAttribute(root, 'refreshOnLoad', false),
        backgroundRefresh: booleanAttribute(root, 'backgroundRefresh', true),
        fields: Object.freeze(fields),
        execution: 'blocked',
        cachedDataState: 'preserved-may-be-stale',
    });
}

function parsePivotValue(element) {
    const raw = getOoxmlAttribute(element, undefined, 'v');
    if (element.name.localName === 'm') return null;
    if (element.name.localName === 's') return raw ?? '';
    if (element.name.localName === 'n') return numberValue(raw);
    if (element.name.localName === 'b') return raw === '1' || raw === 'true';
    if (element.name.localName === 'd') return raw ?? '';
    if (element.name.localName === 'e') return Object.freeze({ kind: 'error', code: raw ?? '#VALUE!' });
    if (element.name.localName === 'x') return Object.freeze({ kind: 'shared-index', index: unsignedValue(raw, 'pivot shared item index') });
    throw new Error(`Unsupported XLSX pivot cache value: ${element.name.qualifiedName}`);
}

function artifactKind(contentType, packageModel, partPath) {
    if (contentType === DATA_MODEL_CONTENT_TYPE)
        return 'data-model';
    const lower = contentType.toLowerCase();
    if (lower.includes('datamashup') || lower.includes('powerquery') || lower.includes('querydefinition'))
        return 'query-definition';
    const relationships = packageModel.relationshipSets.flatMap(({ relationships }) => relationships)
        .filter(({ targetMode, resolvedTarget }) => targetMode === 'Internal' && resolvedTarget === partPath)
        .map(({ type }) => type.toLowerCase());
    if (relationships.some((type) => type.endsWith('/model'))) return 'data-model';
    if (relationships.some((type) => type.includes('mashup') || type.includes('customdata'))) return 'query-definition';
    return undefined;
}

function internalRelationships(packageModel, kind) {
    return packageModel.relationshipSets.flatMap(({ sourcePart, relationships }) => relationships
        .filter((relationship) => relationshipKind(relationship) === kind)
        .map((relationship) => {
            if (relationship.targetMode !== 'Internal') throw new Error(`XLSX ${kind} relationship must be internal: ${sourcePart}#${relationship.id}`);
            return { sourcePart, relationship };
        }));
}
function relationshipKind(relationship) { return relationship.type.split('/').pop(); }
function relationshipsFrom(model, sourcePart) { return model.relationshipSets.find((set) => set.sourcePart === sourcePart)?.relationships ?? []; }
function spreadsheetRoot(entries, partPath, inspection, localName) { const document = inspectXlsxPartTree(entries, partPath); const root = document.children.find((node) => node.kind === 'element'); if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== localName) throw new Error(`XLSX ${localName} root is invalid: ${partPath}`); return root; }
function assertInternal(entries, relationship, label) { if (relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) throw new Error(`XLSX ${label} target must be an existing internal part`); }
function requiredText(element, name) { const value = getOoxmlAttribute(element, undefined, name); if (!value) throw new Error(`XLSX ${name} is required`); return value; }
function requiredUnsigned(element, name) { const value = optionalUnsigned(element, name); if (value === undefined) throw new Error(`XLSX ${name} is required`); return value; }
function optionalUnsigned(element, name) { if (!element) return undefined; const raw = getOoxmlAttribute(element, undefined, name); return raw === undefined ? undefined : unsignedValue(raw, name); }
function unsignedValue(raw, name) { if (!/^\d+$/u.test(raw ?? '')) throw new Error(`XLSX ${name} must be an unsigned integer: ${raw}`); const value = Number(raw); if (!Number.isSafeInteger(value)) throw new Error(`XLSX ${name} is out of range: ${raw}`); return value; }
function numberValue(raw) { const value = Number(raw); if (!Number.isFinite(value)) throw new Error(`XLSX pivot numeric value is invalid: ${raw}`); return value; }
function booleanAttribute(element, name, fallback) { const raw = getOoxmlAttribute(element, undefined, name); if (raw === undefined) return fallback; if (['1', 'true', 'on'].includes(raw)) return true; if (['0', 'false', 'off'].includes(raw)) return false; throw new Error(`XLSX ${name} boolean is invalid: ${raw}`); }
function assertCount(element, actual, label) { const expected = optionalUnsigned(element, 'count'); if (expected !== undefined && expected !== actual) throw new Error(`XLSX ${label} count ${expected} does not match ${actual}`); }
