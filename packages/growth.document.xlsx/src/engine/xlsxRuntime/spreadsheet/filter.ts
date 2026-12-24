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
  XlsxAutoFilterModel, XlsxDateGroupItem, XlsxFilterCriteria, XlsxIconSetType, XlsxSortConditionModel,
  XlsxSortStateModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { xmlDateTime } from './xmlDateTime.js';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import { tableHeaderSortKey } from '../compatibility/source.js';
import { readRichFilter, richSortEntries, richSortFields } from './richFilterSort.js';
const x14=ns.spreadsheet2010DataValidation;
const isExtended=(element: OoxmlXmlElement | undefined)=>element?.name.namespaceUri===x14;
function extendedFields(element: OoxmlXmlElement,allowed: string[]) {
    if(element.attributes.some(({name})=>name.namespaceUri!==ns.xmlns &&
        (name.namespaceUri || !allowed.includes(name.localName))) ||
       element.children.some(n=>(n.kind==='text'||n.kind==='cdata') && n.value.trim()))
        throw new Error('XLSX x14 '+element.name.localName+' contains unsupported data');
}
function criteriaText(element: OoxmlXmlElement) {
    const raw=getOoxmlAttribute(element,'','val');
    if(!isExtended(element)||raw===undefined)return raw;
    const value=decodeSpreadsheetText(raw);
    if(Array.from(value).length>=65536)throw new RangeError('XLSX x14 filter value exceeds 65535 characters');
    return value;
}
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
function filterRange(raw: string | undefined) {
    const cell = /^\$?([a-z]+)\$?([1-9]\d*)$/iu;
    return parseXlsxCellRangeReference((raw??'').trim().split(':').map(part => part.replace(cell, '$1$2')).join(':'));
}

export function parseXlsxAutoFilter(element: OoxmlXmlElement | undefined, namespaceUri: string, stableId: string): XlsxAutoFilterModel | undefined {
    if (!element)
        return undefined;
    const rawReference = getOoxmlAttribute(element, '', 'ref');
    const range = rawReference===undefined ? undefined : filterRange(rawReference);
    const reference = range?.reference;
    const referenceWidth = range ? range.end.column-range.start.column+1 : undefined;
    const children = childOoxmlElements(element);
    let phase = 0;
    let sortElement: OoxmlXmlElement | undefined;
    let extensionSeen = false;
    const columnElements: OoxmlXmlElement[] = [];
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
    const columnIds = new Set<number>();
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
        let criteria: XlsxFilterCriteria | undefined;
        if (criteriaElements.length === 1) {
            const criteriaElement = itemAt(criteriaElements, 0);
            if (isExtended(criteriaElement) && ['customFilters','iconFilter'].includes(criteriaElement.name.localName)) {
                criteria=parseCriteria(criteriaElement,x14);
            } else if (criteriaElement.name.namespaceUri !== namespaceUri)
                throw new Error('XLSX filterColumn criteria namespace is unsupported');
            else criteria = criteriaElement.name.localName === 'extLst'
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
export function parseXlsxSortState(element: OoxmlXmlElement | undefined, namespaceUri: string, stableId: string, table?: Parameters<typeof tableHeaderSortKey>[0]): XlsxSortStateModel | undefined {
    if (!element)
        return undefined;
    const rawReference = getOoxmlAttribute(element, '', 'ref');
    if (!rawReference)
        throw new Error('XLSX sortState reference is required');
    const range = filterRange(rawReference);
    const reference = range.reference;
    const children = childOoxmlElements(element);
    const conditions: OoxmlXmlElement[] = [];
    let extensionSeen = false;
    for (const child of children) {
        if (child.name.namespaceUri !== namespaceUri && !(isExtended(child)&&child.name.localName==='sortCondition'))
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
    const parseCondition = (condition: OoxmlXmlElement,index: number,rich=false) => {
        if (childOoxmlElements(condition).length > 0)
            throw new Error('XLSX sortCondition must be empty');
        const rawConditionReference = getOoxmlAttribute(condition, '', 'ref');
        if (!rawConditionReference)
            throw new Error('XLSX sortCondition reference is required');
        const key = filterRange(rawConditionReference);
        let referenceKey = key;
        if (key.start.row<range.start.row || key.end.row>range.end.row ||
            key.start.column<range.start.column || key.end.column>range.end.column) {
            const headerKey = table && !columnSort && !rich && conditions.length === 1 &&
                tableHeaderSortKey(table, range, key);
            if (!headerKey)
                throw new Error('XLSX sortCondition '+rawConditionReference+' is outside sortState '+reference);
            referenceKey = headerKey;
        }
        const sortBy = enumAttribute(condition, 'sortBy', ['value', 'cellColor', 'fontColor', 'icon'], 'value', 'sortCondition');
        const extended=isExtended(condition);
        const iconSet = optionalEnumAttribute(condition, 'iconSet', rich || extended ?
            [...XLSX_ICON_SET_TYPES,'3Stars','3Triangles','5Boxes','NoIcons'] : XLSX_ICON_SET_TYPES, 'sortCondition');
        const iconId = optionalUnsigned(condition, 'iconId', 'sortCondition');
        if (iconId !== undefined && (!(rich || extended) || iconSet))
            validateIconId(iconSet ?? '3Arrows', iconId, 'sortCondition');
        const differentialFormatId = optionalUnsigned(condition, 'dxfId', 'sortCondition');
        const customList = getOoxmlAttribute(condition, '', 'customList');
        const record: { -readonly [K in keyof XlsxSortConditionModel]: XlsxSortConditionModel[K] } & {sourceReference?:string} = {
            id: `${stableId}:${rich?'rich-condition':'condition'}:${index}`,
            index,
            reference: referenceKey.reference,
            ...(referenceKey !== key ? {sourceReference: rawConditionReference} : {}),
            descending: booleanAttribute(condition, 'descending', false, 'sortCondition'),
            sortBy,
            ...(customList !== undefined ? { customList } : {}),
            ...(differentialFormatId !== undefined ? { differentialFormatId } : {}),
            ...(iconSet !== undefined ? { iconSet } : {}),
            ...(iconId !== undefined ? { iconId } : {}),
        };
        if(extended){
            extendedFields(condition,['sortBy','ref','iconSet','iconId','dxfId','descending','customList']);
            if(columnSort?key.start.row!==key.end.row:key.start.column!==key.end.column)
                throw new Error('XLSX x14 sortCondition references more than one field');
            if(differentialFormatId!==undefined&&!['cellColor','fontColor'].includes(sortBy))
                throw new Error('XLSX x14 sortCondition dxfId requires color');
            if((iconSet!==undefined||iconId!==undefined)&&sortBy!=='icon')
                throw new Error('XLSX x14 sortCondition icon attributes require icon sorting');
            if(sortBy!=='value')delete record.customList;
            else if(customList!==undefined)record.customList=decodeSpreadsheetText(customList);
            // §2.6.61 distinguishes lexical absence from a defaulted iconSet.
            record.extensionNamespace=x14;
            if(sortBy==='icon')record.noIcon=iconId===undefined||iconSet===undefined||iconSet==='NoIcons';
        }
        return rich ? richSortFields(condition,key,columnSort,record) : Object.freeze(record);
    };
    const parsedConditions = conditions.map((condition,index)=>parseCondition(condition,index));
    const richConditions = extensionSeen ? richSortEntries(children.at(-1) as Parameters<typeof richSortEntries>[0]).map(({item},index)=>parseCondition(item,index,true)) : [];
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
function parseCriteria(element: OoxmlXmlElement, namespaceUri: string): XlsxFilterCriteria | undefined {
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
function parseValuesCriteria(element: OoxmlXmlElement, namespaceUri: string): XlsxFilterCriteria {
    const values: (string | undefined)[] = [];
    const dateGroups: XlsxDateGroupItem[] = [];
    const extendedIndexes: number[]=[];
    let datePhase = false;
    for (const child of childOoxmlElements(element)) {
        if (child.name.namespaceUri !== namespaceUri && !(isExtended(child)&&child.name.localName==='filter'))
            throw new Error('XLSX filters contains an unsupported namespace child');
        if (child.name.localName === 'filter' && !datePhase) {
            assertEmpty(child, 'filter');
            if(isExtended(child)){
                extendedFields(child,['val']);
                extendedIndexes.push(values.length);
            }
            values.push(criteriaText(child));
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
        ...(extendedIndexes.length?{extensionNamespace:x14,extendedIndexes:Object.freeze(extendedIndexes)}:{}),
        ...(values.includes(undefined) ? {missingValues:true} : {}),
        dateGroups: Object.freeze(dateGroups),
        blank: booleanAttribute(element, 'blank', false, 'filters'),
        calendarType: enumAttribute(element, 'calendarType', XLSX_CALENDAR_TYPES, 'none', 'filters'),
    });
}
function parseDateGroup(element: OoxmlXmlElement): XlsxDateGroupItem {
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
function parseCustomCriteria(element: OoxmlXmlElement, namespaceUri: string): XlsxFilterCriteria {
    if(isExtended(element))extendedFields(element,['and']);
    const children = childOoxmlElements(element);
    if (children.length < 1 || children.length > 2)
        throw new Error('XLSX customFilters must contain one or two customFilter children');
    if (children.some((child) => child.name.namespaceUri !== namespaceUri || child.name.localName !== 'customFilter')) {
        throw new Error('XLSX customFilters contains an unsupported child');
    }
    return Object.freeze({
        kind: 'custom',
        ...(isExtended(element)?{extensionNamespace:x14}:{}),
        ...(children.some(child=>getOoxmlAttribute(child,'','val')===undefined) ? {missingValues:true} : {}),
        and: booleanAttribute(element, 'and', false, 'customFilters'),
        conditions: Object.freeze(children.map((child) => {
            assertEmpty(child, 'customFilter');
            if(isExtended(child))extendedFields(child,['operator','val']);
            const value = criteriaText(child);
            return Object.freeze({
                operator: enumAttribute(child, 'operator', XLSX_FILTER_OPERATORS, 'equal', 'customFilter'),
                ...(value !== undefined ? { value } : {}),
            });
        })),
    });
}
function parseDynamicCriteria(element: OoxmlXmlElement): XlsxFilterCriteria {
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
function parseColorCriteria(element: OoxmlXmlElement): XlsxFilterCriteria {
    assertEmpty(element, 'colorFilter');
    const differentialFormatId = optionalUnsigned(element, 'dxfId', 'colorFilter');
    return Object.freeze({ kind: 'color', ...(differentialFormatId !== undefined ? { differentialFormatId } : {}),
        cellColor: booleanAttribute(element, 'cellColor', true, 'colorFilter') });
}
function parseIconCriteria(element: OoxmlXmlElement): XlsxFilterCriteria | undefined {
    assertEmpty(element, 'iconFilter');
    if(isExtended(element)){
        extendedFields(element,['iconSet','iconId']);
        const iconSet=requiredEnumAttribute(element,'iconSet',[...XLSX_ICON_SET_TYPES,'3Stars','3Triangles','5Boxes','NoIcons'],'iconFilter');
        const iconId=requiredUnsigned(element,'iconId','iconFilter');
        validateIconId(iconSet,iconId,'iconFilter');
        if(iconSet==='NoIcons')return undefined;
        return Object.freeze({kind:'icon',iconSet,iconId,extensionNamespace:x14});
    }
    const iconSet = requiredEnumAttribute(element, 'iconSet', XLSX_ICON_SET_TYPES, 'iconFilter');
    const iconId = optionalUnsigned(element, 'iconId', 'iconFilter');
    if (iconId !== undefined)
        validateIconId(iconSet, iconId, 'iconFilter');
    return Object.freeze({ kind: 'icon', iconSet, ...(iconId !== undefined ? { iconId } : {}) });
}
function parseTop10Criteria(element: OoxmlXmlElement): XlsxFilterCriteria {
    assertEmpty(element, 'top10');
    const value = requiredFiniteNumber(element, 'val', 'top10');
    const filterValue = optionalFiniteNumber(element, 'filterVal', 'top10');
    return Object.freeze({ kind: 'top10', top: booleanAttribute(element, 'top', true, 'top10'),
        percent: booleanAttribute(element, 'percent', false, 'top10'), value,
        ...(filterValue !== undefined ? { filterValue } : {}) });
}
function assertEmpty(element: OoxmlXmlElement, label: string): void {
    if (childOoxmlElements(element).length > 0)
        throw new Error(`XLSX ${label} must be empty`);
}
function booleanAttribute(element: OoxmlXmlElement, name: string, fallback: boolean, label: string): boolean {
    const raw = getOoxmlAttribute(element, '', name);
    if (raw === undefined)
        return fallback;
    if (raw.trim() === '1' || raw.trim() === 'true')
        return true;
    if (raw.trim() === '0' || raw.trim() === 'false')
        return false;
    throw new Error(`XLSX ${label} ${name} boolean is invalid: ${raw}`);
}
function optionalUnsigned(element: OoxmlXmlElement, name: string, label: string): number | undefined {
    const raw = getOoxmlAttribute(element, '', name);
    if (raw === undefined)
        return undefined;
    if (!/^[+-]?\d+$/u.test(raw.trim()))
        throw new Error(`XLSX ${label} ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value < 0 || value > 0xFFFF_FFFF)
        throw new Error(`XLSX ${label} ${name} is out of range: ${raw}`);
    return value || 0;
}
function requiredUnsigned(element: OoxmlXmlElement, name: string, label: string): number {
    const value = optionalUnsigned(element, name, label);
    if (value === undefined)
        throw new Error(`XLSX ${label} ${name} is required`);
    return value;
}
function optionalComponent(element: OoxmlXmlElement, name: string, minimum: number, maximum: number): number | undefined {
    const value = optionalUnsigned(element, name, 'dateGroupItem');
    if (value !== undefined && (value < minimum || value > maximum))
        throw new Error(`XLSX dateGroupItem ${name} is out of range: ${value}`);
    return value;
}
function requiredFiniteNumber(element: OoxmlXmlElement, name: string, label: string): number {
    const value = optionalFiniteNumber(element, name, label);
    if (value === undefined)
        throw new Error(`XLSX ${label} ${name} is required`);
    return value;
}
function optionalFiniteNumber(element: OoxmlXmlElement, name: string, label: string): number | undefined {
    const raw = getOoxmlAttribute(element, '', name);
    if (raw === undefined)
        return undefined;
    const value = Number(raw);
    if (!Number.isFinite(value))
        throw new Error(`XLSX ${label} ${name} must be finite: ${raw}`);
    return value;
}
function optionalDateTime(element: OoxmlXmlElement, name: string, label: string): string | undefined {
    const value = getOoxmlAttribute(element, '', name);
    if (value === undefined)
        return undefined;
    if (!xmlDateTime(value)) {
        throw new Error(`XLSX ${label} ${name} is not a valid dateTime: ${value}`);
    }
    return value;
}
function enumAttribute<const T extends readonly string[]>(element: OoxmlXmlElement, name: string, values: T, fallback: T[number], label: string): T[number] {
    return optionalEnumAttribute(element, name, values, label) ?? fallback;
}
function requiredEnumAttribute<const T extends readonly string[]>(element: OoxmlXmlElement, name: string, values: T, label: string): T[number] {
    const value = optionalEnumAttribute(element, name, values, label);
    if (value === undefined)
        throw new Error(`XLSX ${label} ${name} is required`);
    return value;
}
function optionalEnumAttribute<const T extends readonly string[]>(element: OoxmlXmlElement, name: string, values: T, label: string): T[number] | undefined {
    const raw = getOoxmlAttribute(element, '', name);
    if (raw === undefined)
        return undefined;
    if (!values.includes(raw))
        throw new Error(`XLSX ${label} ${name} is invalid: ${raw}`);
    return raw;
}
function validateIconId(iconSet: XlsxIconSetType, iconId: number, label: string): void {
    const count = iconSet==='NoIcons'?1:Number(iconSet[0]);
    if (!Number.isInteger(iconId) || iconId < 0 || iconId >= count)
        throw new Error(`XLSX ${label} iconId ${iconId} is outside ${iconSet}`);
}
