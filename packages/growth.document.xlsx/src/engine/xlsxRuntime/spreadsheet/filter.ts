// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/filter.mjs
import { childOoxmlElements, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { readRichFilter, richSortEntries, richSortFields } from './richFilterSort.js';
export const XLSX_FILTER_OPERATORS = Object.freeze([
    'equal', 'lessThan', 'lessThanOrEqual', 'notEqual', 'greaterThanOrEqual', 'greaterThan',
]);
export const XLSX_DYNAMIC_FILTER_TYPES = Object.freeze([
    'null', 'aboveAverage', 'belowAverage', 'tomorrow', 'today', 'yesterday',
    'nextWeek', 'thisWeek', 'lastWeek', 'nextMonth', 'thisMonth', 'lastMonth',
    'nextQuarter', 'thisQuarter', 'lastQuarter', 'nextYear', 'thisYear', 'lastYear',
    'yearToDate', 'Q1', 'Q2', 'Q3', 'Q4', 'M1', 'M2', 'M3', 'M4', 'M5', 'M6',
    'M7', 'M8', 'M9', 'M10', 'M11', 'M12',
]);
export const XLSX_ICON_SET_TYPES = Object.freeze([
    '3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs',
    '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating',
    '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters',
]);
export const XLSX_CALENDAR_TYPES = Object.freeze([
    'gregorian', 'gregorianUs', 'gregorianMeFrench', 'gregorianArabic', 'hijri', 'hebrew',
    'taiwan', 'japan', 'thai', 'korea', 'saka', 'gregorianXlitEnglish',
    'gregorianXlitFrench', 'none',
]);
// Excel can write absolute A1 references in filter/sort attributes.
// Normalize only valid column and row anchors, never arbitrary '$' characters.
function filterRange(raw) {
    const cell = /^\$?([a-z]+)\$?([1-9]\d*)$/iu;
    return parseXlsxCellRangeReference(raw.trim().split(':').map(part => part.replace(cell, '$1$2')).join(':'));
}

export function parseXlsxAutoFilter(element, namespaceUri, stableId) {
    if (!element)
        return undefined;
    const rawReference = getOoxmlAttribute(element, '', 'ref');
    const range = rawReference===undefined ? undefined : filterRange(rawReference);
    const reference = range?.reference;
    const referenceWidth = range ? range.end.column-range.start.column+1 : undefined;
    const children = childOoxmlElements(element);
    let phase = 0;
    let sortElement;
    let extensionSeen = false;
    const columnElements = [];
    for (const child of children) {
        if (child.name.namespaceUri !== namespaceUri)
            throw new Error('XLSX autoFilter contains an unsupported namespace child');
        if (child.name.localName === 'filterColumn' && phase === 0)
            columnElements.push(child);
        else if (child.name.localName === 'sortState' && phase <= 1 && !sortElement) {
            phase = 1;
            sortElement = child;
        }
        else if (child.name.localName === 'extLst' && !extensionSeen) {
            phase = 2;
            extensionSeen = true;
        }
        else
            throw new Error(`XLSX autoFilter child order or multiplicity is invalid: ${child.name.localName}`);
    }
    const columnIds = new Set();
    const columns = columnElements.map((column, index) => {
        const columnId = requiredUnsigned(column, 'colId', 'filterColumn');
        if (referenceWidth !== undefined && columnId >= referenceWidth) {
            throw new Error(`XLSX filter column colId ${columnId} is outside autoFilter range width ${referenceWidth}`);
        }
        if (columnIds.has(columnId))
            throw new Error(`Duplicate XLSX filter column colId: ${columnId}`);
        columnIds.add(columnId);
        const criteriaElements = childOoxmlElements(column);
        if (criteriaElements.length > 1)
            throw new Error(`XLSX filterColumn ${columnId} may contain only one criteria choice`);
        let criteria;
        if (criteriaElements.length === 1) {
            const criteriaElement = criteriaElements[0];
            if (criteriaElement.name.namespaceUri !== namespaceUri)
                throw new Error('XLSX filterColumn criteria namespace is unsupported');
            criteria = criteriaElement.name.localName === 'extLst'
                ? readRichFilter(criteriaElement,parseCriteria) : parseCriteria(criteriaElement, namespaceUri);
        }
        return Object.freeze({
            id: `${stableId}:column:${columnId}`,
            index,
            columnId,
            hiddenButton: booleanAttribute(column, 'hiddenButton', false, 'filterColumn'),
            showButton: booleanAttribute(column, 'showButton', true, 'filterColumn'),
            ...(criteria ? { criteria } : {}),
        });
    });
    const sortState = parseXlsxSortState(sortElement, namespaceUri, `${stableId}:sort`);
    return Object.freeze({
        id: stableId,
        ...(reference ? { reference } : {missingReference:true}),
        columns: Object.freeze(columns),
        ...(sortState ? { sortState } : {}),
    });
}
export function parseXlsxSortState(element, namespaceUri, stableId) {
    if (!element)
        return undefined;
    const rawReference = getOoxmlAttribute(element, '', 'ref');
    if (!rawReference)
        throw new Error('XLSX sortState reference is required');
    const range = filterRange(rawReference);
    const reference = range.reference;
    const children = childOoxmlElements(element);
    const conditions = [];
    let extensionSeen = false;
    for (const child of children) {
        if (child.name.namespaceUri !== namespaceUri)
            throw new Error('XLSX sortState contains an unsupported namespace child');
        if (child.name.localName === 'sortCondition' && !extensionSeen)
            conditions.push(child);
        else if (child.name.localName === 'extLst' && !extensionSeen)
            extensionSeen = true;
        else
            throw new Error(`XLSX sortState child order or multiplicity is invalid: ${child.name.localName}`);
    }
    if (conditions.length > 64)
        throw new Error(`XLSX sortState has more than 64 sort conditions: ${conditions.length}`);
    const columnSort = booleanAttribute(element, 'columnSort', false, 'sortState');
    const parseCondition = (condition,index,rich=false) => {
        if (childOoxmlElements(condition).length > 0)
            throw new Error('XLSX sortCondition must be empty');
        const rawConditionReference = getOoxmlAttribute(condition, '', 'ref');
        if (!rawConditionReference)
            throw new Error('XLSX sortCondition reference is required');
        const key = filterRange(rawConditionReference);
        if (key.start.row<range.start.row || key.end.row>range.end.row ||
            key.start.column<range.start.column || key.end.column>range.end.column)
            throw new Error('XLSX sortCondition '+rawConditionReference+' is outside sortState '+reference);
        const sortBy = enumAttribute(condition, 'sortBy', ['value', 'cellColor', 'fontColor', 'icon'], 'value', 'sortCondition');
        const iconSet = optionalEnumAttribute(condition, 'iconSet', rich ?
            [...XLSX_ICON_SET_TYPES,'3Stars','3Triangles','5Boxes','NoIcons'] : XLSX_ICON_SET_TYPES, 'sortCondition');
        const iconId = optionalUnsigned(condition, 'iconId', 'sortCondition');
        if (iconId !== undefined && (!rich || iconSet))
            validateIconId(iconSet ?? '3Arrows', iconId, 'sortCondition');
        const differentialFormatId = optionalUnsigned(condition, 'dxfId', 'sortCondition');
        const customList = getOoxmlAttribute(condition, '', 'customList');
        const record = {
            id: `${stableId}:${rich?'rich-condition':'condition'}:${index}`,
            index,
            reference: key.reference,
            descending: booleanAttribute(condition, 'descending', false, 'sortCondition'),
            sortBy,
            ...(customList !== undefined ? { customList } : {}),
            ...(differentialFormatId !== undefined ? { differentialFormatId } : {}),
            ...(iconSet !== undefined ? { iconSet } : {}),
            ...(iconId !== undefined ? { iconId } : {}),
        };
        return rich ? richSortFields(condition,key,columnSort,record) : Object.freeze(record);
    };
    const parsedConditions = conditions.map((condition,index)=>parseCondition(condition,index));
    const richConditions = extensionSeen ? richSortEntries(children.at(-1)).map(({item},index)=>parseCondition(item,index,true)) : [];
    return Object.freeze({
        id: stableId,
        reference,
        columnSort,
        ...(richConditions.length && {richConditions:Object.freeze(richConditions)}),
        caseSensitive: booleanAttribute(element, 'caseSensitive', false, 'sortState'),
        sortMethod: enumAttribute(element, 'sortMethod', ['stroke', 'pinYin', 'none'], 'none', 'sortState'),
        conditions: Object.freeze(parsedConditions),
    });
}
export {filterRange as parseXlsxFilterRange,parseCriteria as parseXlsxFilterCriteria};
function parseCriteria(element, namespaceUri) {
    switch (element.name.localName) {
        case 'filters': return parseValuesCriteria(element, namespaceUri);
        case 'customFilters': return parseCustomCriteria(element, namespaceUri);
        case 'dynamicFilter': return parseDynamicCriteria(element);
        case 'colorFilter': return parseColorCriteria(element);
        case 'iconFilter': return parseIconCriteria(element);
        case 'top10': return parseTop10Criteria(element);
        case 'extLst': return undefined;
        default: throw new Error(`XLSX filterColumn criteria is unsupported: ${element.name.localName}`);
    }
}
function parseValuesCriteria(element, namespaceUri) {
    const values = [];
    const dateGroups = [];
    let datePhase = false;
    for (const child of childOoxmlElements(element)) {
        if (child.name.namespaceUri !== namespaceUri)
            throw new Error('XLSX filters contains an unsupported namespace child');
        if (child.name.localName === 'filter' && !datePhase) {
            assertEmpty(child, 'filter');
            values.push(getOoxmlAttribute(child, '', 'val'));
        }
        else if (child.name.localName === 'dateGroupItem') {
            datePhase = true;
            dateGroups.push(parseDateGroup(child));
        }
        else
            throw new Error(`XLSX filters child order or name is invalid: ${child.name.localName}`);
    }
    return Object.freeze({
        kind: 'values',
        values: Object.freeze(values),
        ...(values.includes(undefined) ? {missingValues:true} : {}),
        dateGroups: Object.freeze(dateGroups),
        blank: booleanAttribute(element, 'blank', false, 'filters'),
        calendarType: enumAttribute(element, 'calendarType', XLSX_CALENDAR_TYPES, 'none', 'filters'),
    });
}
function parseDateGroup(element) {
    assertEmpty(element, 'dateGroupItem');
    const year = requiredUnsigned(element, 'year', 'dateGroupItem');
    if (year > 65_535)
        throw new Error(`XLSX dateGroupItem year is outside unsignedShort: ${year}`);
    const grouping = requiredEnumAttribute(element, 'dateTimeGrouping', ['year', 'month', 'day', 'hour', 'minute', 'second'], 'dateGroupItem');
    const month = optionalComponent(element, 'month', 1, 12);
    const day = optionalComponent(element, 'day', 1, 31);
    const hour = optionalComponent(element, 'hour', 0, 23);
    const minute = optionalComponent(element, 'minute', 0, 59);
    const second = optionalComponent(element, 'second', 0, 59);
    const required = { year: 0, month: 1, day: 2, hour: 3, minute: 4, second: 5 }[grouping];
    const components = [month, day, hour, minute, second];
    for (let index = 0; index < required; index += 1) {
        if (components[index] === undefined)
            throw new Error(`XLSX dateGroupItem ${grouping} requires ${['month', 'day', 'hour', 'minute', 'second'][index]}`);
    }
    return Object.freeze({ year, ...(month !== undefined ? { month } : {}), ...(day !== undefined ? { day } : {}),
        ...(hour !== undefined ? { hour } : {}), ...(minute !== undefined ? { minute } : {}),
        ...(second !== undefined ? { second } : {}), grouping });
}
function parseCustomCriteria(element, namespaceUri) {
    const children = childOoxmlElements(element);
    if (children.length < 1 || children.length > 2)
        throw new Error('XLSX customFilters must contain one or two customFilter children');
    if (children.some((child) => child.name.namespaceUri !== namespaceUri || child.name.localName !== 'customFilter')) {
        throw new Error('XLSX customFilters contains an unsupported child');
    }
    return Object.freeze({
        kind: 'custom',
        ...(children.some(child=>getOoxmlAttribute(child,'','val')===undefined) ? {missingValues:true} : {}),
        and: booleanAttribute(element, 'and', false, 'customFilters'),
        conditions: Object.freeze(children.map((child) => {
            assertEmpty(child, 'customFilter');
            const value = getOoxmlAttribute(child, '', 'val');
            return Object.freeze({
                operator: enumAttribute(child, 'operator', XLSX_FILTER_OPERATORS, 'equal', 'customFilter'),
                ...(value !== undefined ? { value } : {}),
            });
        })),
    });
}
function parseDynamicCriteria(element) {
    assertEmpty(element, 'dynamicFilter');
    const value = optionalFiniteNumber(element, 'val', 'dynamicFilter');
    const maximumValue = optionalFiniteNumber(element, 'maxVal', 'dynamicFilter');
    const valueIso = optionalDateTime(element, 'valIso', 'dynamicFilter');
    const maximumValueIso = optionalDateTime(element, 'maxValIso', 'dynamicFilter');
    return Object.freeze({ kind: 'dynamic', type: requiredEnumAttribute(element, 'type', XLSX_DYNAMIC_FILTER_TYPES, 'dynamicFilter'),
        ...(value !== undefined ? { value } : {}), ...(maximumValue !== undefined ? { maximumValue } : {}),
        ...(valueIso ? { valueIso } : {}),
        ...(maximumValueIso ? { maximumValueIso } : {}) });
}
function parseColorCriteria(element) {
    assertEmpty(element, 'colorFilter');
    const differentialFormatId = optionalUnsigned(element, 'dxfId', 'colorFilter');
    return Object.freeze({ kind: 'color', ...(differentialFormatId !== undefined ? { differentialFormatId } : {}),
        cellColor: booleanAttribute(element, 'cellColor', true, 'colorFilter') });
}
function parseIconCriteria(element) {
    assertEmpty(element, 'iconFilter');
    const iconSet = requiredEnumAttribute(element, 'iconSet', XLSX_ICON_SET_TYPES, 'iconFilter');
    const iconId = optionalUnsigned(element, 'iconId', 'iconFilter');
    if (iconId !== undefined)
        validateIconId(iconSet, iconId, 'iconFilter');
    return Object.freeze({ kind: 'icon', iconSet, ...(iconId !== undefined ? { iconId } : {}) });
}
function parseTop10Criteria(element) {
    assertEmpty(element, 'top10');
    const value = requiredFiniteNumber(element, 'val', 'top10');
    const filterValue = optionalFiniteNumber(element, 'filterVal', 'top10');
    return Object.freeze({ kind: 'top10', top: booleanAttribute(element, 'top', true, 'top10'),
        percent: booleanAttribute(element, 'percent', false, 'top10'), value,
        ...(filterValue !== undefined ? { filterValue } : {}) });
}
function assertEmpty(element, label) {
    if (childOoxmlElements(element).length > 0)
        throw new Error(`XLSX ${label} must be empty`);
}
function booleanAttribute(element, name, fallback, label) {
    const raw = getOoxmlAttribute(element, '', name);
    if (raw === undefined)
        return fallback;
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX ${label} ${name} boolean is invalid: ${raw}`);
}
function optionalUnsigned(element, name, label) {
    const raw = getOoxmlAttribute(element, '', name);
    if (raw === undefined)
        return undefined;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX ${label} ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${label} ${name} is out of range: ${raw}`);
    return value;
}
function requiredUnsigned(element, name, label) {
    const value = optionalUnsigned(element, name, label);
    if (value === undefined)
        throw new Error(`XLSX ${label} ${name} is required`);
    return value;
}
function optionalComponent(element, name, minimum, maximum) {
    const value = optionalUnsigned(element, name, 'dateGroupItem');
    if (value !== undefined && (value < minimum || value > maximum))
        throw new Error(`XLSX dateGroupItem ${name} is out of range: ${value}`);
    return value;
}
function requiredFiniteNumber(element, name, label) {
    const value = optionalFiniteNumber(element, name, label);
    if (value === undefined)
        throw new Error(`XLSX ${label} ${name} is required`);
    return value;
}
function optionalFiniteNumber(element, name, label) {
    const raw = getOoxmlAttribute(element, '', name);
    if (raw === undefined)
        return undefined;
    const value = Number(raw);
    if (!Number.isFinite(value))
        throw new Error(`XLSX ${label} ${name} must be finite: ${raw}`);
    return value;
}
function optionalDateTime(element, name, label) {
    const value = getOoxmlAttribute(element, '', name);
    if (value === undefined)
        return undefined;
    if (!/^\d{4,}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})?$/u.test(value) || Number.isNaN(Date.parse(value))) {
        throw new Error(`XLSX ${label} ${name} is not a valid dateTime: ${value}`);
    }
    return value;
}
function enumAttribute(element, name, values, fallback, label) {
    return optionalEnumAttribute(element, name, values, label) ?? fallback;
}
function requiredEnumAttribute(element, name, values, label) {
    const value = optionalEnumAttribute(element, name, values, label);
    if (value === undefined)
        throw new Error(`XLSX ${label} ${name} is required`);
    return value;
}
function optionalEnumAttribute(element, name, values, label) {
    const raw = getOoxmlAttribute(element, '', name);
    if (raw === undefined)
        return undefined;
    if (!values.includes(raw))
        throw new Error(`XLSX ${label} ${name} is invalid: ${raw}`);
    return raw;
}
function validateIconId(iconSet, iconId, label) {
    const count = Number(iconSet[0]);
    if (!Number.isInteger(iconId) || iconId < 0 || iconId >= count)
        throw new Error(`XLSX ${label} iconId ${iconId} is outside ${iconSet}`);
}
