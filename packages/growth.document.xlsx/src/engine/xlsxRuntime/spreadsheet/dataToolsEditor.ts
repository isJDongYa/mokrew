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
import type { XlsxIconSetType, XlsxSortBy, XlsxWorksheetCellModel } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, XlsxCellRangeReference, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { parseXlsxCellRangeReference, formatXlsxCellReference } from './cellReference.js';
import { xlsxCalendarSystem, xlsxIsoDateSerial } from './dateSerial.js';
import { XLSX_ICON_SET_TYPES } from './filter.js';
import { filterIconReader } from '../ast/filterRefresh.js';
import { applyXlsxWorksheetRowPropertiesEdit } from './worksheetDimensionEditor.js';
import { missingConditionalType } from './conditionalFormatting.js';
import { parseXlsxStylesModel } from './styles.js';
import { appendXlsxConditionalStyle, applyXlsxRangeStyleEdit } from './styleEditor.js';
import { isList } from './array.js';
import { planTextToColumns, type DuplicateRows, type SplitInput } from '../ast/dataToolsView.js';
import { checkDelimitedTarget } from '../ast/delimitedTarget.js';
import { applyXlsxNativeReportCellWrites } from './analysisReportEditor.js';
import { xlsxCellFilterRgb, xlsxFilterRgb } from '../ast/worksheetFilters.js';
import { parseXlsxSharedStringTable, synchronizeSharedStringCounts } from './sharedStrings.js';
import { applyXlsxDeleteConditionalFormattingRuleEdit, applyXlsxSetConditionalFormattingRuleEdit } from './conditionalFormattingEditor.js';
import { applyXlsxDeleteDataValidationEdit, applyXlsxSetDataValidationEdit } from './dataValidationEditor.js';
import { compactTableRules, planRowCompaction } from '../ast/deduplicateRows.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { remapXlsxNotes } from './cellAxisEditor.js';
import { inspectXlsxPackage } from './package.js';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { findOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { compactXlsxNativeRows } from './dataCompactionEditor.js';
import { applyXlsxSetAutoFilterEdit, applyXlsxSetSortStateEdit, applyXlsxTableSortState, tableSortBounds } from './filterEditor.js';

type Target = {sheetId:string;range:string};
type SortKey = {
    column:number;order:'ascending'|'descending';sortBy?:XlsxSortBy;
    iconSet?:XlsxIconSetType;iconId?:number;color?:string;customList?:string;differentialFormatId?:number;
};
type SortOptions = Target & {
    keys:readonly SortKey[];caseSensitive?:boolean;hasHeader?:boolean;
    tableId?:string;sortMethod?:'pinYin'|'stroke';
};
type PreparedKey = SortKey & {ranks?:Map<string,number>;differentialFormatId?:number};
type FilterOptions = Target & {
    hasHeader?:boolean;column:number;acceptedValues: readonly (string|number|boolean|null)[];
};
type SortValue = string | number | boolean | typeof sortError | null | undefined;

const MAX_DATA_TOOL_CELLS = 1_000_000;

export function applyXlsxSortRangeEdit(entries: Map<string, Uint8Array>, edit: SortOptions) {
    const context = dataContext(entries, edit, true);
    const { model, sharedStrings, sheet } = context;
    if (edit.hasHeader !== undefined && typeof edit.hasHeader !== 'boolean' ||
        edit.caseSensitive !== undefined && typeof edit.caseSensitive !== 'boolean' ||
        edit.sortMethod !== undefined && !['pinYin','stroke'].includes(edit.sortMethod))
        throw new TypeError('无效的排序选项。');
    let range = context.range;
    let first = range.start.row + Number(edit.hasHeader === true);
    // A plain range command (including an entire-column selection) must
    // never move records through a table boundary or detach one field.
    // Resolve ownership before changing cells, styles or saved sort keys.
    const overlaps = model.tables.filter(candidate => {
        const {start,end} = parseXlsxCellRangeReference(candidate.range);
        return start.row <= range.end.row && end.row >= range.start.row
            && start.column <= range.end.column && end.column >= range.start.column;
    });
    const [table] = overlaps;
    if (edit.tableId !== undefined && edit.tableId !== table?.id)
        throw new Error('表格排序范围已改变。');
    if (table) {
        const bounds = tableSortBounds(table);
        // Allow the complete table, header + records, or just the entire
        // body. The stored sort always belongs to the table in each case.
        if (overlaps.length !== 1 || ![table.range,bounds.records.reference,bounds.data.reference].includes(range.reference) ||
            edit.hasHeader !== undefined && edit.hasHeader !== (range.start.row < bounds.first))
            throw Object.assign(new Error('请选择完整的表格或全部数据行，并检查标题行设置。'),
                {code:'XLSX_TABLE_SORT_RANGE',range:range.reference});
        range = bounds.records;
        first = bounds.first;
    }
    const collator = new Intl.Collator(edit.sortMethod === 'stroke' ? 'zh-CN-u-co-stroke' : 'zh-CN-u-co-pinyin',
        {numeric:true,sensitivity:edit.caseSensitive?'variant':'base',caseFirst:'lower'});
    const listKey = (value: SortValue) => edit.caseSensitive ? String(value) : String(value).toLocaleLowerCase('und');
    const keys = isList(edit.keys) && edit.keys.map((key):PreparedKey=>({...key}));
    if (!isList(keys) || !keys.length || keys.length > 64)
        throw new TypeError('请输入 1 到 64 个排序条件');
    const width = range.end.column - range.start.column + 1;
    const columns = new Set<number>();
    for (const key of keys) {
        if (!Number.isSafeInteger(key.column) || key.column < 1 || key.column > width || columns.has(key.column))
            throw new RangeError('排序列必须位于区域内，且不能重复');
        if (key.order !== 'ascending' && key.order !== 'descending')
            throw new TypeError('排序方向必须是升序或降序');
        const by=key.sortBy===undefined?'value':key.sortBy;
        if (!['value','cellColor','fontColor','icon'].includes(by) ||
            (key.color!==undefined && by!=='cellColor' && by!=='fontColor') ||
            ((key.iconSet!==undefined || key.iconId!==undefined) && by!=='icon') ||
            (key.customList!==undefined && by!=='value') || key.differentialFormatId!==undefined)
            throw new TypeError('排序依据与排序参数不一致。');
        if (key.customList!==undefined) {
            if (typeof key.customList!=='string' || /[\u0000-\u001f\ufffe\uffff]/u.test(key.customList))
                throw new TypeError('请提供逗号分隔的自定义序列。');
            const items=key.customList.split(',').map((v: string)=>listKey(v.trim()));
            key.ranks=new Map(items.map((value,index: number)=>[value,index]));
            if (key.ranks.has('') || key.ranks.size!==items.length)
                throw new TypeError('自定义序列不能包含空项或重复项。');
        } else if (by==='icon') {
            if (!key.iconSet || !XLSX_ICON_SET_TYPES.includes(key.iconSet) || typeof key.iconId!=='number' || !Number.isSafeInteger(key.iconId) ||
                key.iconId<0 || key.iconId>=Number(key.iconSet[0]))
                throw new TypeError('请选择有效的图标集和图标。');
        } else if (by!=='value') {
            if (typeof key.color!=='string' || !/^#[0-9a-f]{6}$/iu.test(key.color))
                throw new TypeError('请选择填充或字体颜色');
            const color={kind:'rgb',rgb:'FF'+key.color.slice(1).toUpperCase()} as const;
            const fill=key.sortBy==='cellColor';
            const formats=parseXlsxStylesModel(entries)?.differentialFormats??[];
            let id=formats.findIndex(style=>xlsxFilterRgb(style,fill)===color.rgb.slice(-6));
            if(id<0) {
                id=formats.length;
                appendXlsxConditionalStyle(entries,id,fill?{fill:{kind:'pattern',pattern:'solid',background:color}}:{font:{color}});
            }
            key.differentialFormatId=id;
        }
        columns.add(key.column);
    }
    if (first > range.end.row) throw new Error('请至少选择一行数据用于排序');
    const intersects = (reference: string) => {
        const bound = typeof reference === 'string' ? parseXlsxCellRangeReference(reference) : reference;
        return bound.start.row <= range.end.row && bound.end.row >= first
            && bound.start.column <= range.end.column && bound.end.column >= range.start.column;
    };
    if (model.mergedRanges.some(merge => intersects(merge.reference))
        || model.cells.some(cell => cell.row >= first && inside(range,cell)
            && (cell.formulaMembership || cell.formula && cell.formula.kind !== 'normal'))) {
        throw new Error('排序区域包含合并单元格或公式组。');
    }
    const index = new Map(model.cells.filter(cell => cell.row >= first && inside(range,cell))
        .map(cell => [cell.reference,cell]));
    const hidden = new Set(model.rows.filter(row => row.hidden).map(row => row.index));
    const rows = Array.from({ length: range.end.row - first + 1 }, (_,offset) => first + offset);
    const system=xlsxCalendarSystem(context.workbook);
    const conditional=keys.some(k=>k.sortBy && k.sortBy!=='value')&&model.conditionalFormattingRules.length;
    const colorContext=conditional?{workbook:context.workbook,sharedStrings,worksheets:new Map(
        context.workbook.sheets.filter((s)=>s.kind==='worksheet').map((s)=>[s.id,s.id===sheet.id?model:parseXlsxWorksheetModel(entries,s.id)]))}:undefined;
    const icon=keys.some(k=>k.sortBy==='icon')?filterIconReader(model,system,colorContext):undefined;
    const order = rows.filter(row => !hidden.has(row)).map(row => ({
        row, values: keys.map(key => {
            const reference = formatXlsxCellReference({ row, column: range.start.column + key.column - 1 });
            if(key.sortBy==='icon') {
                const cell=index.get(reference);
                const mark=cell&&icon?icon(cell):null;
                if(mark===undefined)throw new Error('排序列有尚未计算的图标，请先重新计算。');
                return mark===key.iconSet+':'+key.iconId?0:1;
            }
            if(key.sortBy==='cellColor'||key.sortBy==='fontColor') {
                const rgb=xlsxCellFilterRgb(model,index.get(reference),key.sortBy==='cellColor',colorContext);
                return rgb===key.color?.slice(1).toUpperCase()?0:1;
            }
            const content = index.get(reference)?.content;
            if (content?.kind === 'error') return sortError;
            if (content?.kind === 'date') return xlsxIsoDateSerial(content.iso, system);
            return scalarValue(content, sharedStrings, true);
        }),
    }));
    order.sort((left, right) => {
        for (const [index,key] of keys.entries()) {
            const a = left.values[index], b = right.values[index];
            // The list ranks only its own entries. Unlisted values follow in
            // ordinary order, and blanks stay last in both directions.
            if (key.ranks && a!=null && b!=null) {
                const leftRank=key.ranks.get(listKey(a)),rightRank=key.ranks.get(listKey(b));
                if(leftRank!==undefined && rightRank!==undefined){
                    if(leftRank===rightRank)continue;
                    return key.order==='ascending'?leftRank-rightRank:rightRank-leftRank;
                }
                if(leftRank!==undefined || rightRank!==undefined)return leftRank!==undefined?-1:1;
            }
            const comparison = compareValues(a,b,collator);
            if (comparison) return a == null || b == null || key.order === 'ascending' ? comparison : -comparison;
        }
        return left.row - right.row;
    });
    let cursor = 0;
    const retained = rows.map(row => hidden.has(row) ? row : itemAt(order,cursor++).row);
    const reordered = retained.some((row,index) => row !== rows[index]);
    if (reordered) {
        const destination = new Map(retained.map((source,index)=>[source,first+index]));
        const relocate = (point: XlsxCellReference) => point.column >= range.start.column && point.column <= range.end.column && destination.has(point.row)
            ? {...point,row:destination.get(point.row) ?? point.row} : point;
        const links = new Map<string,string>();
        for (const link of model.hyperlinks ?? []) {
            if (!intersects(link.reference)) continue;
            const {start,end} = parseXlsxCellRangeReference(link.reference);
            if (start.row !== end.row || start.column < range.start.column || end.column > range.end.column)
                throw Object.assign(new Error('排序会拆分超链接范围。'), {code:'XLSX_SPLIT_HYPERLINK',range:link.reference});
            const left = formatXlsxCellReference(relocate(start)), right = formatXlsxCellReference(relocate(end));
            links.set(link.reference,left === right ? left : left+':'+right);
        }
        const ns = inspectXlsxPackage(entries).profile.spreadsheetml;
        compactXlsxNativeRows(entries,{ sheetId:sheet.id, range:range.reference, first, retained, styles:{} });
        if (links.size) {
            const tree = readXlsxPartTree(entries,sheet.partPath);
            for (const node of findOoxmlElements(tree,ns,'hyperlink')) {
                const reference = getOoxmlAttribute(node,undefined,'ref');
                if (reference && links.has(reference)) setOoxmlAttribute(node,ooxmlName('','ref',''),links.get(reference));
            }
            writeXlsxPartTree(entries,sheet.partPath,tree);
        }
        if ([...model.comments,...model.threadedComments].some(note=>note.reference && intersects(note.reference)))
            remapXlsxNotes(entries,model,'row',relocate,ns);
    }
    const sortState = {
            reference:range.reference,...optionalField('caseSensitive', edit.caseSensitive),...optionalField('sortMethod', edit.sortMethod),
            conditions:keys.map((key) => {
                const column = range.start.column + key.column - 1;
                return {
                    reference:formatXlsxCellReference({row:first,column}) + ':' + formatXlsxCellReference({row:range.end.row,column}),
                    descending:key.order === 'descending',sortBy:key.sortBy??'value',...optionalField('differentialFormatId', key.differentialFormatId),
                    ...optionalField('customList', key.customList),...optionalField('iconSet', key.iconSet),...optionalField('iconId', key.iconId),
                };
            }),
    };
    const changed = new Set(table ? applyXlsxTableSortState(entries,sheet.id,table.id,sortState)
        : applyXlsxSetSortStateEdit(entries,{sheetId:sheet.id,sortState}));
    if (keys.some(key=>key.differentialFormatId!==undefined)) {
        const styles=inspectXlsxPackage(entries).parts.styles;
        if (styles) changed.add(styles);
    }
    if (reordered) changed.add(sheet.partPath);
    return Object.freeze([...changed].sort());
}

export function applyXlsxFilterRangeEdit(entries: Map<string, Uint8Array>, edit: FilterOptions) {
    const context = dataContext(entries, edit);
    const width = context.range.end.column - context.range.start.column + 1;
    if (!Number.isSafeInteger(edit.column) || edit.column < 1 || edit.column > width)
        throw new RangeError(`XLSX filter column is outside 1:${width}`);
    if (!isList(edit.acceptedValues))
        throw new TypeError('XLSX filter acceptedValues must be an array');
    const accepted = new Set(edit.acceptedValues.map(normalizedKey));
    const matrix = scalarMatrix(context);
    const changed = new Set<string>();
    const firstRow = context.range.start.row + (edit.hasHeader === true ? 1 : 0);
    for (let row = firstRow; row <= context.range.end.row; row += 1) {
        const hidden = !accepted.has(normalizedKey(matrix[row - context.range.start.row]?.[edit.column - 1]));
        for (const partPath of applyXlsxWorksheetRowPropertiesEdit(entries, {
            sheetId: context.sheet.id, row, hidden,
        })) changed.add(partPath);
    }
    for (const partPath of applyXlsxSetAutoFilterEdit(entries, {
        sheetId: context.sheet.id,
        filter: {
            reference: context.range.reference,
            columns: [{ columnId: edit.column - 1, criteria: {
                kind: 'values', values: edit.acceptedValues.map(String), dateGroups: [], blank: edit.acceptedValues.some((value) => value === null || value === ''),
            } }],
        },
    })) changed.add(partPath);
    return Object.freeze([...changed].sort());
}

export function dataToolAst(entries: OoxmlArchiveEntries, edit: Target) {
    const { workbook, sheet, model, sharedStrings } = dataContext(entries, edit, true);
    const worksheets = new Map<string,typeof model>([[sheet.id,model]]);
    if (model.cells.some(cell => cell.formula) || model.conditionalFormattingRules.some(rule => rule.differentialStyle?.numberFormat)) {
        for (const peer of workbook.sheets) if (peer.kind === 'worksheet' && peer.id !== sheet.id)
            worksheets.set(peer.id, parseXlsxWorksheetModel(entries, peer.id));
    }
    return { workbook, worksheets, sharedStrings };
}

export function applyXlsxRemoveDuplicatesEdit(entries: Map<string, Uint8Array>, edit: DuplicateRows & Target) {
    const ast=dataToolAst(entries,edit);
    const sheet=ast.worksheets.get(edit.sheetId);
    const plan = planRowCompaction(ast, edit);
    if (!plan) return Object.freeze([]);
    const edits=compactTableRules(ast,plan.edit);
    compactXlsxNativeRows(entries, plan.edit);
    if (!sheet) throw new Error('Missing XLSX sort target');
    const changed=new Set([sheet.partPath]);
    if(plan.edit.tablePart)changed.add(plan.edit.tablePart);
    for(const rule of edits){
        let paths: readonly string[];
        if (rule.kind==='sheet.deleteConditionalFormattingRule') paths=applyXlsxDeleteConditionalFormattingRuleEdit(entries,rule);
        else if (rule.kind==='sheet.deleteDataValidation') paths=applyXlsxDeleteDataValidationEdit(entries,rule);
        else if (rule.kind==='sheet.setConditionalFormattingRule') {
            if (!rule.type) {
                const issue=missingConditionalType(rule,plan.sheet);
                throw Object.assign(new Error(issue.message),issue);
            }
            paths=applyXlsxSetConditionalFormattingRuleEdit(entries,{...rule,type:rule.type});
        } else paths=applyXlsxSetDataValidationEdit(entries,rule);
        for(const path of paths)changed.add(path);
    }
    if (plan.active.some((cell) => cell.content?.kind === 'sharedString' && !plan.targetOf.has(cell.row))) {
        synchronizeSharedStringCounts(entries);
        const strings=inspectXlsxPackage(entries).parts.sharedStrings;
    if(strings)changed.add(strings);
    }
    return Object.freeze([...changed].sort());
}

export function applyXlsxTextToColumnsEdit(entries: Map<string,Uint8Array>, edit: SplitInput & Target) {
    const plan=planTextToColumns(dataToolAst(entries,edit),edit);
    checkDelimitedTarget(plan,edit,'split');
    const {sheet,dateRanges,textRanges}=plan;
    const writes=plan.rows.flatMap(row=>row.fields);
    const strings=applyXlsxNativeReportCellWrites(entries,{sheetId:sheet.id,writes});
    const changed=new Set([sheet.partPath]);
    if(strings)changed.add(strings);
    for(const [ranges,numberFormat] of [[dateRanges,'yyyy-mm-dd'],[textRanges,'@']] as const){
        if(!ranges.length)continue;
        const [range,...additionalRanges]=ranges;
        for(const part of applyXlsxRangeStyleEdit(entries,{sheetId:sheet.id,...optionalField('range', range),additionalRanges,style:{numberFormat}}))
            changed.add(part);
    }
    return Object.freeze([...changed].sort());
}

function dataContext(entries: OoxmlArchiveEntries, edit: Target, allowFormulas = false) {
    if (!edit.sheetId)
        throw new TypeError('XLSX data tool sheetId must not be empty');
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet || sheet.kind !== 'worksheet')
        throw new Error(`XLSX editable worksheet was not found: ${edit.sheetId}`);
    const range = parseXlsxCellRangeReference(edit.range);
    const height = range.end.row - range.start.row + 1;
    const size = height * (range.end.column - range.start.column + 1);
    if (size > MAX_DATA_TOOL_CELLS)
        throw new RangeError(`XLSX data tool range exceeds ${MAX_DATA_TOOL_CELLS} cells`);
    const model = parseXlsxWorksheetModel(entries, sheet.id);
    const sharedStrings = parseXlsxSharedStringTable(entries)?.items ?? [];
    for (const cell of model.cells) {
        if (!allowFormulas && inside(range, cell) && cell.formula)
            throw new Error(`XLSX data tool requires scalar cells; formula found at ${cell.reference}`);
    }
    return { workbook, sheet, range, height, model, sharedStrings };
}
function scalarMatrix(context: ReturnType<typeof dataContext>) {
    const byReference = new Map(context.model.cells.map((cell) => [cell.reference, cell]));
    const rows: (string | number | boolean | null)[][] = [];
    for (let row = context.range.start.row; row <= context.range.end.row; row += 1) {
        const values: (string | number | boolean | null)[] = [];
        for (let column = context.range.start.column; column <= context.range.end.column; column += 1) {
            values.push(scalarValue(byReference.get(formatXlsxCellReference({ row, column }))?.content, context.sharedStrings));
        }
        rows.push(values);
    }
    return rows;
}
type TemporalContent = {kind:'serialDateTime'|'time'|'duration';serial?:number;value?:number;iso?:string};
function scalarValue(content: XlsxWorksheetCellModel['content'] | TemporalContent,
    sharedStrings: ReturnType<typeof dataContext>['sharedStrings'], typed = false) {
    if (!content) return null;
    if (content.kind === 'number' || content.kind === 'boolean') return content.value;
    if (content.kind === 'error') return content.code;
    if (content.kind === 'formulaString') return content.value;
    if (content.kind === 'inlineString') {
        if (!typed && content.value.kind !== 'plain')
            throw new Error('XLSX data tools do not flatten rich inline strings');
        return content.value.text;
    }
    if (content.kind === 'sharedString') {
        const value = sharedStrings[content.index];
        if (!value || !typed && value.kind !== 'plain')
            throw new Error('XLSX data tools do not flatten rich shared strings');
        return value.text;
    }
    if (content.kind === 'date') return content.iso;
    if (content.kind === 'serialDateTime' || content.kind === 'time' || content.kind === 'duration') {
        if (typed) return content.serial ?? content.value ?? content.iso ?? null;
        throw new Error(`XLSX data tool does not coerce ${content.kind} values`);
    }
    return null;
}
function inside(range: XlsxCellRangeReference, cell: XlsxWorksheetCellModel) {
    return cell.row >= range.start.row && cell.row <= range.end.row
        && cell.column >= range.start.column && cell.column <= range.end.column;
}
// Match SORT's type order. All errors tie, distinct from literal strings such as "#N/A".
const sortError = Symbol('error');
function sortRank(value: SortValue) {
    if (typeof value === 'number') return 0;
    if (typeof value === 'string') return 1;
    return value === sortError ? 3 : 2;
}
function compareValues(left: SortValue, right: SortValue, collator: Intl.Collator) {
    if (left === right) return 0;
    if (left === null || left === undefined) return 1;
    if (right === null || right === undefined) return -1;
    const rank = sortRank(left) - sortRank(right);
    if (rank) return rank;
    return typeof left === 'string' && typeof right === 'string' ? collator.compare(left, right) : Number(left) - Number(right);
}
function normalizedKey(value: string | number | boolean | null | undefined) {
    return typeof value === 'string' ? value.toLocaleLowerCase('und') : JSON.stringify(value);
}
