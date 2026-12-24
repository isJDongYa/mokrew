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
import { needsStripePrefix, selectorBands } from '../../compatibility/tableBands.js';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { NativeElement as Element } from '../../ast/wordNodes.js';
import { mergeTableStyle, mergeTableSurface, parseTableStyle } from '../../parser/word.part01.js';
import { parseTableLook, parseTableSurface, tableSelectors, tableConditionalRegion, tableRegionGrid, tableRegionTypes } from '../../parser/word.part02.js';
import { wordBoolean } from '../../parser/wordSchemaValues.js';
import { wordTableCellSpan } from '../../wordTableGrid.js';
import { tableStyleDefinitions } from './wordStyleEditing.js';
import { requireTable } from './wordDocumentEditor.part04.js';
import { insertWordPropertyChild } from './wordDocumentEditor.part06.js';
import { directWordChild, ensureWordChild, removeNode, wordElement, wordName } from './wordDocumentEditor.part09.js';

type Context = {
    wordPrefix: string;
    wordNamespace: string;
    partChanges: { tableSettings?: {
        officeSettings?: { differentiateMultirowTableHeaders?: boolean };
        documentProtection?: { enforcement?: boolean };
    } };
};
type Edit = {kind: string; tableId?: string; startCellId?: string; properties?: Record<string, unknown>};
const gridEdits = new Set(['word.insertTableRow', 'word.deleteTableRow', 'word.insertTableColumn', 'word.deleteTableColumn',
    'word.mergeTableCells', 'word.splitTableCell', 'word.splitTable', 'word.reorderTableBand', 'word.reshapeTable', 'word.sortTableRows']);
const keys = tableSelectors.map(([, key]) => key);
const regionFlags: readonly string[] = tableSelectors.map(([flag]) => flag);
const child = (node: Element | undefined, name: string): Element | undefined => (node && directWordChild(node, name)) as Element;
const value = (node: Element | undefined, name: string) => node && getOoxmlAttribute(node,node.name.namespaceUri,name);
const pending = (props: Element | undefined) => props && (child(props,props.name.localName+'Change')
    || child(props,'ins') || child(props,'del') || child(props,'cellIns') || child(props,'cellDel') || child(props,'cellMerge'));

// cnfStyle is a positional selector, not a copy of the resolved colors. Only
// update a complete selector that matched this member before the edit. A
// partial mask, conflicting flags or an explicit opt-out is user data.
function derived(node: Element, expected: string, paragraph: boolean) {
    if (!paragraph && !expected.includes('1')) return false;
    const raw = value(node,'val');
    const region = tableConditionalRegion(node);
    if (!region) return false;
    const {flags} = region;
    if (raw !== undefined && (node.name.namespaceUri !== OOXML_NAMESPACE.wordprocessingml || raw !== expected)) return false;
    const names = regionFlags.filter(key => value(node,key) !== undefined);
    if (names.length !== 0 && names.length !== keys.length) return false;
    return regionFlags.every((key,i) => flags[key] === (expected[i] === '1') &&
        (!names.length || wordBoolean(value(node,key),node.name.namespaceUri) === flags[key]));
}

type Selection = {properties: string; mask: string};
function selections(context: Context, table: Element) {
    const parents = tableStyleDefinitions(context as Parameters<typeof tableStyleDefinitions>[0],table) as Element[] | undefined;
    if (!parents) return;
    const result = new Map<Element,Selection>();
    if (!parents.length) return result;
    const style = parents.reduceRight<ReturnType<typeof mergeTableStyle> | undefined>(
        (base,node) => mergeTableStyle(base,parseTableStyle(node)),undefined);
    const resolved = mergeTableStyle(style,style?.conditions.get('wholeTable'));
    const props = child(table,'tblPr');
    const surface = mergeTableSurface(resolved.table,parseTableSurface(props));
    const multi = context.partChanges.tableSettings?.officeSettings?.differentiateMultirowTableHeaders;
    const controls = new Map<Parameters<typeof tableRegionGrid>[0], Parameters<typeof tableRegionGrid>[0][]>();
    const {rows,rowGrids,columnCount,styledHeaders,look} = tableRegionGrid(table,child(table,'tblGrid'),resolved,surface,multi,controls);
    const [horizontal,vertical] = selectorBands(props,parents);
    for (const [index,row] of rows.entries()) {
        if (controls.has(row) || pending(child(row,'trPr'))) continue;
        const exception = child(row,'tblPrEx');
        const active = parseTableLook(child(exception,'tblLook')) ?? look;
        const current = {...active,horizontalBanding:active.horizontalBanding && !!horizontal,verticalBanding:active.verticalBanding && !!vertical};
        const select = (column?: number,span = 1) => {
            const types = tableRegionTypes(current,index,rows.length,styledHeaders,column,columnCount,surface,span);
            return keys.map(k => resolved.conditions.has(k) && types.includes(k) ? '1' : '0').join('');
        };
        const rowMask = select();
        result.set(row,{properties:'trPr',mask:rowMask});
        let column = itemAt(rowGrids, index).before;
        for (const cell of itemAt(rowGrids, index).cells) {
            const span = wordTableCellSpan(cell);
            const all = select(column,span);
            column += span;
            if (controls.has(cell) || pending(child(cell,'tcPr'))) continue;
            // The row already carries its own bands. A cell contributes the
            // column and corner flags. Only maintain existing paragraph flags.
            const mask = keys.map((_,i) => rowMask[i]==='1'?'0':all[i]).join('');
            result.set(cell,{properties:'tcPr',mask});
            for (const p of childOoxmlElements(cell,context.wordNamespace,'p') as Element[]) {
                const pp = child(p,'pPr');
                if (child(pp,'cnfStyle') && !pending(pp)) result.set(p,{properties:'pPr',mask:all});
            }
        }
    }
    return result;
}

function sync(context: Context, before: Map<Element,Selection>, table: Element, apply: boolean) {
    const next = selections(context,table);
    if (!next) return;
    if (!apply && next.size === before.size && [...next].every(([node, item]) => before.get(node)?.mask === item.mask)) return;
    for (const [member,{mask,properties}] of next) {
        const prior = before.get(member)?.mask;
        const props = child(member,properties);
        const old = child(props,'cnfStyle');
        if (prior === mask && (old || !apply && !needsStripePrefix(mask))) continue;
        // Only shift zero paragraph masks on a structural change. Explicit
        // style application must not turn an authored all-off marker on.
        if (old && (!prior || !derived(old,prior,!apply && properties==='pPr'))) continue;
        if (!mask.includes('1') && properties !== 'pPr') {
            if (!old) continue;
            if (!old.children.length && old.attributes.every(a=>a.name.namespaceUri===context.wordNamespace &&
                (a.name.localName==='val' || regionFlags.includes(a.name.localName)))) {
                if (props) removeNode(props,old);
                continue;
            }
        }
        const node = old ?? wordElement(context as Parameters<typeof wordElement>[0],'cnfStyle');
        if (!old) insertWordPropertyChild(context as Parameters<typeof insertWordPropertyChild>[0],props ?? ensureWordChild(context as Parameters<typeof ensureWordChild>[0],member,properties,0),node);
        if (context.wordNamespace === OOXML_NAMESPACE.wordprocessingml && (!old || value(old,'val') !== undefined))
            setOoxmlAttribute(node,wordName(context as Parameters<typeof wordName>[0],'val'),mask);
        if (!old || value(old,'firstRow') !== undefined) {
            regionFlags.forEach((key,index) => {
                if (prior?.[index] !== mask[index] || !old) setOoxmlAttribute(node,wordName(context as Parameters<typeof wordName>[0],key),mask.charAt(index));
            });
        }
    }
}

// Keep the old positions keyed by the draft nodes, so a move/split or an
// inserted row cannot transfer another member's opt-out to a new position.
export function editTableSelectors(context: Context, command: Edit) {
    if (!command.tableId || context.partChanges.tableSettings?.documentProtection?.enforcement) return;
    const apply = command.kind === 'word.setTableProperties' &&
        (command.properties?.look !== undefined || command.properties?.styleId !== undefined);
    if (!apply && !gridEdits.has(command.kind)
        && !(command.kind==='word.setTableRowProperties' && command.properties?.repeatHeader!==undefined)
        && !(command.kind==='word.pasteTable' && command.startCellId)) return;
    const table = requireTable(context as Parameters<typeof requireTable>[0],command.tableId);
    const before = selections(context,table);
    if (!before) return;
    return (split?: Element) => {
        sync(context,before,table,apply);
        if (split) sync(context,before,split,apply);
    };
}
