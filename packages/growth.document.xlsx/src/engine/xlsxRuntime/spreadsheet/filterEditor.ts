// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/filterEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { parseXlsxAutoFilter, parseXlsxSortState, } from './filter.js';
import { parseXlsxCellRangeReference } from './cellReference.js';

export function applyXlsxAutoFilterColumnEdits(entries, sheetId, edits) {
    const context = openWorksheet(entries, sheetId);
    const { root, namespaceUri } = context;
    for (const edit of edits) {
        let filter = directChild(root, namespaceUri, 'autoFilter');
        const previousRange = filter && getOoxmlAttribute(filter, undefined, 'ref');
        if (!previousRange || parseXlsxCellRangeReference(previousRange).reference !== edit.reference) {
            if (filter) root.children.splice(root.children.indexOf(filter), 1);
            filter = buildXlsxAutoFilterElement(root.name.prefix, namespaceUri, { reference: edit.reference });
            insertWorksheetElement(root, namespaceUri, filter);
        }
        const columns = childOoxmlElements(filter, namespaceUri, 'filterColumn');
        const previous = columns.find(column => Number(getOoxmlAttribute(column, undefined, 'colId')) === edit.columnId);
        if (previous) {
            previous.children = edit.criteria ? [buildCriteriaElement(root.name.prefix, namespaceUri, edit.criteria)] : [];
            if (!edit.criteria && previous.attributes.every(({ name }) => name.localName === 'colId')) {
                filter.children.splice(filter.children.indexOf(previous), 1);
            }
        } else if (edit.criteria) {
            const inserted = buildXlsxAutoFilterElement(root.name.prefix, namespaceUri, {
                reference: edit.reference, columns: [{ columnId: edit.columnId, criteria: edit.criteria }],
            }).children[0];
            const following = childOoxmlElements(filter).find(child => child.name.localName !== 'filterColumn'
                || Number(getOoxmlAttribute(child, undefined, 'colId')) > edit.columnId);
            filter.children.splice(following ? filter.children.indexOf(following) : filter.children.length, 0, inserted);
        }
        parseXlsxAutoFilter(filter, namespaceUri, `${sheetId}:auto-filter`);
    }
    const final = parseXlsxAutoFilter(directChild(root, namespaceUri, 'autoFilter'), namespaceUri, `${sheetId}:auto-filter`);
    let properties = directChild(root, namespaceUri, 'sheetPr');
    if (!properties && final.columns.some(column => column.criteria)) {
        properties = ooxmlElement(ooxmlName(root.name.prefix, 'sheetPr', namespaceUri));
        insertWorksheetElement(root, namespaceUri, properties);
    }
    if (properties) setOptional(properties, 'filterMode', final.columns.some(column => column.criteria));
    return finishWorksheet(entries, context);
}
export function applyXlsxSetAutoFilterEdit(entries, edit) {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const context = openWorksheet(entries, edit.sheetId);
    const existing = firstOoxmlElement(context.root, context.namespaceUri, 'autoFilter');
    if (existing)
        context.root.children.splice(context.root.children.indexOf(existing), 1);
    if (edit.filter !== null) {
        if (!edit.filter || typeof edit.filter !== 'object')
            throw new TypeError('XLSX autoFilter edit must be an object or null');
        const extension = existing ? directChild(existing, context.namespaceUri, 'extLst') : undefined;
        const existingSort = existing ? directChild(existing, context.namespaceUri, 'sortState') : undefined;
        const sortExtension = existingSort ? directChild(existingSort, context.namespaceUri, 'extLst') : undefined;
        const element = buildXlsxAutoFilterElement(context.root.name.prefix, context.namespaceUri, edit.filter, extension, sortExtension);
        parseXlsxAutoFilter(element, context.namespaceUri, `${edit.sheetId}:auto-filter`);
        insertWorksheetElement(context.root, context.namespaceUri, element);
    }
    return finishWorksheet(entries, context);
}
export function applyXlsxSetSortStateEdit(entries, edit) {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const context = openWorksheet(entries, edit.sheetId);
    const existing = firstOoxmlElement(context.root, context.namespaceUri, 'sortState');
    if (existing)
        context.root.children.splice(context.root.children.indexOf(existing), 1);
    if (edit.sortState !== null) {
        if (!edit.sortState || typeof edit.sortState !== 'object')
            throw new TypeError('XLSX sortState edit must be an object or null');
        const extension = existing ? directChild(existing, context.namespaceUri, 'extLst') : undefined;
        const element = buildXlsxSortStateElement(context.root.name.prefix, context.namespaceUri, edit.sortState, extension);
        parseXlsxSortState(element, context.namespaceUri, `${edit.sheetId}:sort-state`);
        insertWorksheetElement(context.root, context.namespaceUri, element);
    }
    return finishWorksheet(entries, context);
}
export function buildXlsxAutoFilterElement(prefix, namespaceUri, edit, extension, sortExtension) {
    const element = ooxmlElement(ooxmlName(prefix, 'autoFilter', namespaceUri));
    setOptional(element, 'ref', edit.reference);
    element.children = (edit.columns ?? []).map((column) => {
        const child = ooxmlElement(ooxmlName(prefix, 'filterColumn', namespaceUri));
        setOptional(child, 'colId', column.columnId);
        setOptional(child, 'hiddenButton', column.hiddenButton);
        setOptional(child, 'showButton', column.showButton);
        if (column.criteria)
            child.children = [buildCriteriaElement(prefix, namespaceUri, column.criteria)];
        return child;
    });
    if (edit.sortState)
        element.children.push(buildXlsxSortStateElement(prefix, namespaceUri, edit.sortState, sortExtension));
    if (extension)
        element.children.push(extension);
    return element;
}
export function buildXlsxSortStateElement(prefix, namespaceUri, edit, extension) {
    const element = ooxmlElement(ooxmlName(prefix, 'sortState', namespaceUri));
    setOptional(element, 'ref', edit.reference);
    setOptional(element, 'columnSort', edit.columnSort);
    setOptional(element, 'caseSensitive', edit.caseSensitive);
    setOptional(element, 'sortMethod', edit.sortMethod);
    element.children = (edit.conditions ?? []).map((condition) => {
        const child = ooxmlElement(ooxmlName(prefix, 'sortCondition', namespaceUri));
        setOptional(child, 'ref', condition.reference);
        setOptional(child, 'descending', condition.descending);
        setOptional(child, 'sortBy', condition.sortBy);
        setOptional(child, 'customList', condition.customList);
        setOptional(child, 'dxfId', condition.differentialFormatId);
        setOptional(child, 'iconSet', condition.iconSet);
        setOptional(child, 'iconId', condition.iconId);
        return child;
    });
    if (extension)
        element.children.push(extension);
    return element;
}
function buildCriteriaElement(prefix, namespaceUri, criteria) {
    switch (criteria.kind) {
        case 'values': {
            const element = ooxmlElement(ooxmlName(prefix, 'filters', namespaceUri));
            setOptional(element, 'blank', criteria.blank);
            setOptional(element, 'calendarType', criteria.calendarType);
            element.children = criteria.values.map((value) => {
                const filter = ooxmlElement(ooxmlName(prefix, 'filter', namespaceUri));
                setOptional(filter, 'val', value);
                return filter;
            });
            element.children.push(...criteria.dateGroups.map((group) => {
                const date = ooxmlElement(ooxmlName(prefix, 'dateGroupItem', namespaceUri));
                setOptional(date, 'year', group.year);
                setOptional(date, 'month', group.month);
                setOptional(date, 'day', group.day);
                setOptional(date, 'hour', group.hour);
                setOptional(date, 'minute', group.minute);
                setOptional(date, 'second', group.second);
                setOptional(date, 'dateTimeGrouping', group.grouping);
                return date;
            }));
            return element;
        }
        case 'custom': {
            const element = ooxmlElement(ooxmlName(prefix, 'customFilters', namespaceUri));
            setOptional(element, 'and', criteria.and);
            element.children = criteria.conditions.map((condition) => {
                const child = ooxmlElement(ooxmlName(prefix, 'customFilter', namespaceUri));
                setOptional(child, 'operator', condition.operator);
                setOptional(child, 'val', condition.value);
                return child;
            });
            return element;
        }
        case 'dynamic': {
            const element = ooxmlElement(ooxmlName(prefix, 'dynamicFilter', namespaceUri));
            setOptional(element, 'type', criteria.type);
            setOptional(element, 'val', criteria.value);
            setOptional(element, 'maxVal', criteria.maximumValue);
            setOptional(element, 'valIso', criteria.valueIso);
            setOptional(element, 'maxValIso', criteria.maximumValueIso);
            return element;
        }
        case 'color': {
            const element = ooxmlElement(ooxmlName(prefix, 'colorFilter', namespaceUri));
            setOptional(element, 'dxfId', criteria.differentialFormatId);
            setOptional(element, 'cellColor', criteria.cellColor);
            return element;
        }
        case 'icon': {
            const element = ooxmlElement(ooxmlName(prefix, 'iconFilter', namespaceUri));
            setOptional(element, 'iconSet', criteria.iconSet);
            setOptional(element, 'iconId', criteria.iconId);
            return element;
        }
        case 'top10': {
            const element = ooxmlElement(ooxmlName(prefix, 'top10', namespaceUri));
            setOptional(element, 'top', criteria.top);
            setOptional(element, 'percent', criteria.percent);
            setOptional(element, 'val', criteria.value);
            setOptional(element, 'filterVal', criteria.filterValue);
            return element;
        }
    }
}
function setOptional(element, name, value) {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), typeof value === 'boolean' ? (value ? '1' : '0') : String(value));
}
function openWorksheet(entries, sheetId) {
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose filters: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, sheetId);
    const source = readArchiveText(entries, sheet.partPath);
    const document = parseOoxmlXml(source, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    return { source, document, root, partPath: sheet.partPath, namespaceUri: inspection.profile.spreadsheetml };
}
function finishWorksheet(entries, context) {
    const serialized = serializeOoxmlXml(context.document);
    if (serialized === context.source)
        return Object.freeze([]);
    writeArchiveText(entries, context.partPath, serialized);
    return Object.freeze([context.partPath]);
}
function insertWorksheetElement(root, namespaceUri, element) {
    const order = xlsxWorksheetChildOrder(element.name.localName);
    const index = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
}
function directChild(parent, namespaceUri, localName) {
    return childOoxmlElements(parent, namespaceUri, localName)[0];
}
