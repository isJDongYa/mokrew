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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  XlsxAutoFilterEdit, XlsxFilterCriteriaEdit, XlsxSetAutoFilterEdit, XlsxSetSortStateEdit,
  XlsxSortStateEdit, XlsxWorksheetModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { selectedFilterChild } from './filterAlternates.js';
import { parseXlsxAutoFilter, parseXlsxSortState, parseXlsxFilterRange } from './filter.js';

type WorksheetTable = XlsxWorksheetModel['tables'][number];
type Threshold = ReturnType<typeof import('../ast/filterRefresh.js').refreshedFilter>['changes'][number];
export type ColumnFilterPlan = {
    reference: string;
    tableId?: string;
} & (
    | {columnId:number; criteria?:XlsxFilterCriteriaEdit|null}
    | {thresholds:readonly Threshold[]}
);
export type FilterPlan = ColumnFilterPlan | {replacement:XlsxAutoFilterEdit|null; reference?:string};
type OpenFilter = {
    table: WorksheetTable;
    document: ReturnType<typeof readXlsxPartTree>;
    source: OoxmlXmlElement;
    filter: OoxmlXmlElement;
};
export function applyXlsxAutoFilterColumnEdits(entries: Map<string, Uint8Array>, sheetId: string, edits: readonly FilterPlan[]) {
    const context = openWorksheet(entries, sheetId);
    const { root, namespaceUri } = context;
    const tableFilters = new Map<string, OpenFilter>();
    const tables = context.model.tables;
    for (const edit of edits) {
        if ('replacement' in edit) {
            replaceAutoFilter(context,edit.replacement,sheetId);
            continue;
        }
        if (edit.tableId) {
            const table = tables.find(item=>item.id===edit.tableId);
            if (!table?.filter || table.filter.reference!==edit.reference) throw new Error('The table filter range changed');
            let target = tableFilters.get(table.id);
            if (!target) {
                const document = readXlsxPartTree(entries,table.partPath);
                const source = document.children.find(node=>node.kind==='element');
                if (!source) throw new Error('The table filter is unavailable');
                const filter = directChild(source,namespaceUri,'autoFilter');
                if (!filter) throw new Error('The table filter is unavailable');
                target = {document,source,filter,table};
                tableFilters.set(table.id,target);
            }
            setOptional(target.filter,'ref',edit.reference);
            editFilterColumn(target.source,target.filter,namespaceUri,edit,sheetId);
            continue;
        }
        let filter = directChild(root, namespaceUri, 'autoFilter');
        const previousRange = filter && getOoxmlAttribute(filter, '', 'ref');
        if (!previousRange || parseXlsxFilterRange(previousRange).reference !== edit.reference) {
            if (filter) root.children.splice(root.children.indexOf(filter), 1);
            filter = buildXlsxAutoFilterElement(root.name.prefix, namespaceUri, { reference: edit.reference });
            insertWorksheetElement(root, namespaceUri, filter);
        }
        editFilterColumn(root,filter,namespaceUri,edit,sheetId);
    }
    for (const {table,document} of tableFilters.values()) writeXlsxPartTree(entries,table.partPath,document);
    const final = parseXlsxAutoFilter(selectedFilterChild(root,directChild(root, namespaceUri, 'autoFilter')), namespaceUri, `${sheetId}:auto-filter`);
    const active = final?.columns.some(column=>column.criteria) || tables.some(table=>{
        const updated = tableFilters.get(table.id);
        const filter = updated ? parseXlsxAutoFilter(selectedFilterChild(updated.source,updated.filter),namespaceUri,`${table.id}:auto-filter`) : table.filter;
        return filter?.columns.some(column=>column.criteria);
    });
    let properties = directChild(root, namespaceUri, 'sheetPr');
    if (!properties && active) {
        properties = ooxmlElement(ooxmlName(root.name.prefix, 'sheetPr', namespaceUri));
        insertWorksheetElement(root, namespaceUri, properties);
    }
    if (properties) setOptional(properties, 'filterMode', Boolean(active));
    return finishWorksheet(entries, context);
}

function editFilterColumn(root: OoxmlXmlElement,filter: OoxmlXmlElement | undefined,namespaceUri: string,edit: ColumnFilterPlan,sheetId: string) {
    if (!filter) throw new Error('The worksheet filter is unavailable');
    const columns = childOoxmlElements(filter, namespaceUri, 'filterColumn');
    if ('thresholds' in edit) {
        for(const change of edit.thresholds){
            const column=columns.find(c=>Number(getOoxmlAttribute(c,'','colId'))===change.columnId);
            const target=column&&directChild(column,namespaceUri,change.kind==='top10'?'top10':'dynamicFilter');
            if(!target)throw new Error('筛选基准已变化，无法重新应用。');
            const rule = change.criteria;
            const fields=rule.kind==='top10'?{filterVal:rule.filterValue}:
                {val:rule.value,maxVal:rule.maximumValue,valIso:rule.valueIso,maxValIso:rule.maximumValueIso};
            for(const [name,value] of Object.entries(fields)){
                setOoxmlAttribute(target,ooxmlName('',name,''),value===undefined?undefined:String(value));
            }
        }
        return;
    }
    const previous = columns.find(column => Number(getOoxmlAttribute(column, '', 'colId')) === edit.columnId);
    if (previous) {
        previous.children = edit.criteria ? [buildCriteriaElement(filter.name.prefix, namespaceUri, edit.criteria)] : [];
        if (!edit.criteria && previous.attributes.every(({name,value}) => name.namespaceUri===''&&
            (name.localName==='colId'||name.localName==='hiddenButton'&&['0','false'].includes(value)
             ||name.localName==='showButton'&&['1','true'].includes(value)))) {
            filter.children.splice(filter.children.indexOf(previous), 1);
        }
    } else if (edit.criteria) {
        const inserted = itemAt(buildXlsxAutoFilterElement(filter.name.prefix, namespaceUri, {
            reference: edit.reference, columns: [{ columnId: edit.columnId, criteria: edit.criteria }],
        }).children, 0);
        const following = childOoxmlElements(filter).find(child => child.name.localName !== 'filterColumn'
            || Number(getOoxmlAttribute(child, '', 'colId')) > edit.columnId);
        filter.children.splice(following ? filter.children.indexOf(following) : filter.children.length, 0, inserted);
    }
    parseXlsxAutoFilter(selectedFilterChild(root,filter),namespaceUri,`${sheetId}:auto-filter`);
}

// A table's filter covers the header and records. A direct table sort
// describes the records alone. Neither range includes a totals row.
export function tableSortBounds(table: Pick<WorksheetTable, 'range'|'headerRowCount'|'totalsRowCount'>) {
    const {start,end}=parseXlsxFilterRange(table.range);
    const first=start.row+table.headerRowCount;
    const last=end.row-table.totalsRowCount;
    if(first>last)throw new RangeError('请至少选择一行数据用于排序');
    const rows=(row: number)=>parseXlsxFilterRange(formatXlsxCellReference({...start,row})+':'+formatXlsxCellReference({...end,row:last}));
    return {first,records:rows(start.row),data:rows(first)};
}

function replaceSortState(parent: OoxmlXmlElement | undefined,namespaceUri: string | undefined,existing: OoxmlXmlElement | undefined,state: XlsxSortStateEdit) {
    if (existing && childOoxmlElements(existing).some(node=>node.name.namespaceUri!==namespaceUri ||
        !['sortCondition','extLst'].includes(node.name.localName)))
        throw new Error('XLSX cannot overwrite alternative sort conditions with ordinary keys');
    if (!parent || !namespaceUri) throw new Error('Missing XLSX sort parent');
    const replacement=buildXlsxSortStateElement(parent.name.prefix,namespaceUri,state,
        existing && directChild(existing,namespaceUri,'extLst'));
    // Extension prefixes can be declared on the sortState itself.
    if(existing)replacement.attributes.push(...existing.attributes.filter(a=>a.name.namespaceUri));
    if(existing)parent.children.splice(parent.children.indexOf(existing),1,replacement);
    else if(parent.name.localName==='worksheet')insertWorksheetElement(parent,namespaceUri,replacement);
    else {
        const before=directChild(parent,namespaceUri,parent.name.localName==='table'?'tableColumns':'extLst');
        parent.children.splice(before?parent.children.indexOf(before):parent.children.length,0,replacement);
    }
    return replacement;
}

export function applyXlsxTableSortState(entries: Map<string, Uint8Array>,sheetId: string,tableId: string,sortState: XlsxSortStateEdit) {
    const {namespaceUri,model} = openWorksheet(entries,sheetId);
    const table = model.tables.find(item=>item.id===tableId);
    if(!table)throw new Error('The table sort range changed');
    const {records,data}=tableSortBounds(table);
    if(records.reference!==sortState.reference || table.filter && table.filter.reference!==records.reference)
        throw new Error('The table sort range changed');
    if (table.sortState?.richConditions?.length || table.filter?.sortState?.richConditions?.length)
        throw new Error('XLSX cannot overwrite a rich table sort with ordinary keys');
    const document = readXlsxPartTree(entries,table.partPath);
    const root = document.children.find(node=>node.kind==='element');
    if (!root) throw new Error('Missing XLSX filter root');
    const filter = directChild(root,namespaceUri,'autoFilter');
    const nested = filter && directChild(filter,namespaceUri,'sortState');
    const direct = directChild(root,namespaceUri,'sortState');
    // Keep existing storage and extensions, including files containing both
    // forms. Creating a sort must never enable a previously absent filter.
    if (direct || !filter) {
        const replacement=replaceSortState(root,namespaceUri,direct,{...sortState,reference:data.reference});
        parseXlsxSortState(replacement,namespaceUri,tableId+':sort');
    }
    if (filter && (nested || !direct)) {
        replaceSortState(filter,namespaceUri,nested,sortState);
        parseXlsxAutoFilter(selectedFilterChild(root,filter),namespaceUri,tableId+':auto-filter');
    }
    writeXlsxPartTree(entries,table.partPath,document);
    return [table.partPath];
}

export function applyXlsxSetAutoFilterEdit(entries: Map<string, Uint8Array>, edit: XlsxSetAutoFilterEdit): readonly string[] {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const context = openWorksheet(entries, edit.sheetId);
    replaceAutoFilter(context,edit.filter,edit.sheetId);
    return finishWorksheet(entries, context);
}
function replaceAutoFilter(context: ReturnType<typeof openWorksheet>,filter: XlsxAutoFilterEdit | null,sheetId: string) {
    if (context.model.autoFilter?.columns.some(column=>column.criteria?.kind==='rich')
        || context.model.autoFilter?.sortState?.richConditions?.length)
        throw new Error('XLSX cannot overwrite a rich autoFilter with ordinary criteria');
    const existing = firstOoxmlElement(context.root, context.namespaceUri, 'autoFilter');
    if (existing)
        context.root.children.splice(context.root.children.indexOf(existing), 1);
    if (filter !== null) {
        if (!filter || typeof filter !== 'object')
            throw new TypeError('XLSX autoFilter edit must be an object or null');
        const extension = existing ? directChild(existing, context.namespaceUri, 'extLst') : undefined;
        const existingSort = existing ? directChild(existing, context.namespaceUri, 'sortState') : undefined;
        const sortExtension = existingSort ? directChild(existingSort, context.namespaceUri, 'extLst') : undefined;
        const element = buildXlsxAutoFilterElement(context.root.name.prefix, context.namespaceUri, filter, extension, sortExtension);
        parseXlsxAutoFilter(element, context.namespaceUri, `${sheetId}:auto-filter`);
        insertWorksheetElement(context.root, context.namespaceUri, element);
    }
}
export function applyXlsxSetSortStateEdit(entries: Map<string, Uint8Array>, edit: XlsxSetSortStateEdit): readonly string[] {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const context = openWorksheet(entries, edit.sheetId);
    if (context.model.sortState?.richConditions?.length || context.model.autoFilter?.sortState?.richConditions?.length)
        throw new Error('XLSX cannot overwrite a rich sort with ordinary keys');
    const existing = firstOoxmlElement(context.root, context.namespaceUri, 'sortState');
    if (edit.sortState === null) {
        if (existing) context.root.children.splice(context.root.children.indexOf(existing), 1);
    } else {
        if (!edit.sortState || typeof edit.sortState !== 'object')
            throw new TypeError('XLSX sortState edit must be an object or null');
        const element = replaceSortState(context.root,context.namespaceUri,existing,edit.sortState);
        parseXlsxSortState(element, context.namespaceUri, `${edit.sheetId}:sort-state`);
    }
    return finishWorksheet(entries, context);
}
export function buildXlsxAutoFilterElement(prefix: string, namespaceUri: string, edit: XlsxAutoFilterEdit, extension?: OoxmlXmlElement, sortExtension?: OoxmlXmlElement): OoxmlXmlElement {
    if (typeof edit.reference!=='string' || !edit.reference.trim())
        throw new TypeError('XLSX autoFilter requires a reference');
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
export function buildXlsxSortStateElement(prefix: string, namespaceUri: string, edit: XlsxSortStateEdit, extension?: OoxmlXmlElement): OoxmlXmlElement {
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
// A missing old val is unknown. A new empty string or zero is an actual
// comparison and must be serialized, even when the caller passes numeric 0.
function criterionValue(value: string | undefined) {
    if (typeof value==='string' || Number.isFinite(value)) return String(value);
    throw new TypeError('XLSX filter requires an explicit comparison value');
}
function buildCriteriaElement(prefix: string, namespaceUri: string, criteria: XlsxFilterCriteriaEdit): OoxmlXmlElement {
    switch (criteria.kind) {
        case 'values': {
            const element = ooxmlElement(ooxmlName(prefix, 'filters', namespaceUri));
            setOptional(element, 'blank', criteria.blank);
            setOptional(element, 'calendarType', criteria.calendarType);
            element.children = (criteria.values ?? []).map((value) => {
                const filter = ooxmlElement(ooxmlName(prefix, 'filter', namespaceUri));
                setOptional(filter, 'val', criterionValue(value));
                return filter;
            });
            element.children.push(...(criteria.dateGroups ?? []).map((group) => {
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
                setOptional(child, 'val', criterionValue(condition.value));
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
    throw new TypeError('Unsupported XLSX filter condition');
}
function setOptional(element: OoxmlXmlElement, name: string, value: string | number | boolean | undefined): void {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), typeof value === 'boolean' ? (value ? '1' : '0') : String(value));
}
function openWorksheet(entries: Map<string, Uint8Array>, sheetId: string) {
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose filters: ${sheet.name}`);
    const model = parseXlsxWorksheetModel(entries, sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    return { document, root, model, partPath: sheet.partPath, namespaceUri: inspection.profile.spreadsheetml };
}
function finishWorksheet(entries: Map<string, Uint8Array>, context: ReturnType<typeof openWorksheet>): readonly string[] {
    if (!writeXlsxPartTree(entries, context.partPath, context.document))
        return Object.freeze([]);
    return Object.freeze([context.partPath]);
}
function insertWorksheetElement(root: OoxmlXmlElement, namespaceUri: string, element: OoxmlXmlElement): void {
    const order = requireWorksheetChildOrder(element.name.localName);
    const index = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
}
function directChild(parent: OoxmlXmlElement, namespaceUri: string, localName: string): OoxmlXmlElement | undefined {
    return childOoxmlElements(parent, namespaceUri, localName)[0];
}
