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
import { optionalField } from '@mokrew/contracts/field-values';
import type { XlsxMetadataModel, XlsxWorksheetCellModel, XlsxMetadataRecordModel, XlsxMetadataBehaviors, XlsxFormulaEdit } from '../spreadsheet/spreadsheetTypes.js';
import type { XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { parseXlsxDirectFormulaReference } from '../spreadsheet/formulaReferences.js';
import { formatXlsxCellReference } from '../spreadsheet/cellReference.js';
import { resolveXlsxCellMetadata } from '../spreadsheet/metadata.js';

const kinds = ['cellMetadata', 'valueMetadata'] as const;
type Kind = typeof kinds[number];
type Records = readonly XlsxMetadataRecordModel[];
type Bindings = Record<Kind,Records>;
type MetadataCell = Pick<XlsxWorksheetCellModel,'reference'|'id'|'row'|'column'|'cellMetadataIndex'|'valueMetadataIndex'|'metadata'>;
type PlannerInput = {metadataCatalog?:XlsxMetadataModel;worksheets:ReadonlyMap<string, {cells:readonly (MetadataCell & {content?:{kind:string}})[]}>;
    workbook:{sheets:readonly {id:string;name:string}[]}};
type MetadataPlan = import('../spreadsheet/metadataEditor.js').MetadataPlan;
const signature = (records: Records) => records.map(({ typeIndex, valueIndex }) => `${typeIndex}:${valueIndex}`).join('/');

export function planXlsxMergedMetadata(catalog: XlsxMetadataModel|undefined, worksheet: {id:string; cells:readonly XlsxWorksheetCellModel[]}, range: XlsxCellRangeReference, covered: readonly XlsxWorksheetCellModel[], split: boolean) {
    if (!catalog) return undefined;
    const catalogPlan = createMetadataBindingPlanner(catalog);
    const existing = new Map(worksheet.cells.map((cell: XlsxWorksheetCellModel) => [cell.reference, cell]));
    const anchor = existing.get(range.startCell);
    if (split) {
        if (!anchor?.metadata) return undefined;
        const first = catalogPlan.filter(anchor, flags => flags.splitFirst || flags.splitAll);
        catalogPlan.update(range.startCell, anchor, first);
        const all = catalogPlan.filter(anchor, flags => flags.splitAll);
        if (Object.values(all).some(records => records.length)) {
            for (let row = range.start.row; row <= range.end.row; row += 1) {
                for (let column = range.start.column; column <= range.end.column; column += 1) {
                    const ref = formatXlsxCellReference({ row, column });
                    if (ref === range.startCell) continue;
                    const cell:XlsxWorksheetCellModel = existing.get(ref) ?? { id: `${worksheet.id}:cell:${ref}`, reference: ref, row, column, phonetic: false, storageType: 'n' };
                    catalogPlan.update(ref, cell, {
                        cellMetadata:combineMetadataRecords(cellRecords(cell,'cellMetadata'),all.cellMetadata),
                        valueMetadata:combineMetadataRecords(cellRecords(cell,'valueMetadata'),all.valueMetadata),
                    });
                }
            }
        }
    } else {
        if (anchor?.metadata) catalogPlan.update(range.startCell, anchor, catalogPlan.filter(anchor, flags => flags.merge));
        for (const cell of covered) {
            if (cell.metadata) catalogPlan.update(cell.reference, cell, { cellMetadata: [], valueMetadata: [] });
        }
    }
    return catalogPlan.result();
}

export function planXlsxScalarMetadata(ast: PlannerInput, sheetId: string, previous: MetadataCell|undefined, cell: MetadataCell, content: import('../spreadsheet/spreadsheetTypes.js').XlsxTypedCellContentEdit, formula?:XlsxFormulaEdit) {
    const catalog = ast.metadataCatalog;
    if (!catalog)return;
    const planner = createMetadataBindingPlanner<MetadataCell>(catalog);
    const operation = content.kind === 'blank' ? 'clearContents' : 'edit';
    const records = planner.filter(previous, flags => flags[operation]);
    let coercedContent = content;
    const direct = formula?.kind === 'normal' ? parseXlsxDirectFormulaReference(formula.text) : undefined;
    if (direct) {
        const resolvedSheet = direct.sheetName === undefined ? sheetId : ast.workbook.sheets.find(({ name }) =>
            name.toLocaleLowerCase('und') === direct.sheetName?.toLocaleLowerCase('und'))?.id;
        if (resolvedSheet && (resolvedSheet !== sheetId || direct.cell !== cell.reference)) {
            const source = ast.worksheets.get(resolvedSheet)?.cells.find(({ reference }) => reference === direct.cell);
            const assigned = cellRecords(source, 'valueMetadata').filter(({ type }) => type.behaviors.assign);
            const coercion = metadataCategory(source?.content) !== metadataCategory(content);
            if (coercion && assigned.some(({ type }) => !type.behaviors.coerce)) coercedContent = { kind: 'error', code: '#VALUE!' };
            records.valueMetadata = combineMetadataRecords(records.valueMetadata,
                assigned.filter(({ type }) => !coercion || type.behaviors.coerce));
        }
    }
    planner.update(cell.reference, { ...cell, ...previous }, records);
    return { content: coercedContent, ...planner.result() };
}

function metadataCategory(content: {kind:string}|undefined) {
    if (!content) return 'blank';
    switch (content.kind) {
        case 'blank': case 'boolean': case 'error': return content.kind;
        case 'number': case 'date': case 'serialDateTime': case 'time': case 'duration': return 'number';
        default: return 'string';
    }
}

export function createMetadataBindingPlanner<C extends MetadataCell=XlsxWorksheetCellModel>(catalog: XlsxMetadataModel) {
    const lookup = new Map<Kind,Map<string,number>>();
    const indexBase=catalog.indexBase??1;
    const additions: MetadataPlan['additions'][number][] = [];
    const pending = new Map<string,{cell:C;cm?:number;vm?:number}>();
    const patches: MetadataPlan['patches'][number][] = [];
    const counts = { cellMetadata: catalog.cellMetadata.length, valueMetadata: catalog.valueMetadata.length };
    function intern(kind: Kind, records: Records, originalIndex?: number) {
        if (!records.length) return undefined;
        const blocks = catalog[kind];
        const source = originalIndex===undefined ? undefined : blocks[originalIndex - indexBase];
        const key = signature(records);
        if (source && signature(source.records) === key) return originalIndex;
        if (!lookup.has(kind)) {
            const mapped = new Map<string,number>();
            for (const block of blocks) {
                const signatureKey = signature(block.records);
                if (!mapped.has(signatureKey)) mapped.set(signatureKey, block.blockIndex);
            }
            lookup.set(kind, mapped);
        }
        const registered = lookup.get(kind);
        if (!registered) throw new Error('Missing XLSX metadata index');
        if (registered.has(key)) return registered.get(key);
        const blockIndex = counts[kind]++ + indexBase;
        additions.push(Object.freeze({ kind, blockIndex, records: Object.freeze(records) }));
        registered.set(key, blockIndex);
        return blockIndex;
    }
    return {
        filter(cell: MetadataCell|undefined, predicate:(flags:XlsxMetadataBehaviors,kind:Kind)=>boolean):Bindings {
            const retained=(kind:Kind)=>cellRecords(cell,kind).filter(({type})=>predicate(type.behaviors,kind));
            return {cellMetadata:retained('cellMetadata'),valueMetadata:retained('valueMetadata')};
        },
        update(ref: string, previous: C, records: Bindings) {
            const cm = intern('cellMetadata', records.cellMetadata, previous?.cellMetadataIndex);
            const vm = intern('valueMetadata', records.valueMetadata, previous?.valueMetadataIndex);
            if (cm === previous?.cellMetadataIndex && vm === previous?.valueMetadataIndex) return;
            patches.push(Object.freeze({ ref, ...optionalField('cm', cm), ...optionalField('vm', vm) }));
            pending.set(ref,{cell:previous,...optionalField('cm', cm),...optionalField('vm', vm)});
        },
        result() {
            if (!patches.length) return undefined;
            const next = additions.length ? Object.freeze({
                ...catalog,
                ...Object.fromEntries(kinds.map(kind => [
                    kind,
                    Object.freeze([...catalog[kind], ...additions.filter(entry => entry.kind === kind)
                        .map(({ blockIndex, records }) => Object.freeze({ blockIndex, records }))]),
                ])),
            }) : catalog;
            type Updated = 'metadata'|'cellMetadataIndex'|'valueMetadataIndex';
            const changed = new Map<string,Readonly<Omit<C,Updated> & Pick<MetadataCell,Updated>>>();
            for (const [ref, {cell,cm:cellMetadataIndex,vm:valueMetadataIndex}] of pending) {
                const {cellMetadataIndex:_cm,valueMetadataIndex:_vm,metadata:_discard,...rest}=cell;
                const resolved = resolveXlsxCellMetadata(next, cellMetadataIndex, valueMetadataIndex);
                changed.set(ref, Object.freeze({
                    ...rest,
                    ...(cellMetadataIndex === undefined ? {} : { cellMetadataIndex }),
                    ...(valueMetadataIndex === undefined ? {} : { valueMetadataIndex }),
                    ...(resolved ? { metadata: resolved } : {}),
                }));
            }
            return {
                catalog: next, cells: changed,
                write: Object.freeze({ partPath: catalog.partPath, indexBase,
                    additions: Object.freeze(additions), patches: Object.freeze(patches) }),
            };
        },
    };
}

function cellRecords(cell: MetadataCell|undefined, kind: Kind):Records {
    return cell?.metadata?.[kind === 'cellMetadata' ? 'cell' : 'value']?.records ?? [];
}

export function combineMetadataRecords(existing: Records, incoming: Records) {
    if (!incoming.length) return existing;
    const types = new Set(incoming.map(({ typeIndex }) => typeIndex));
    return Object.freeze([...existing.filter(({ typeIndex }) => !types.has(typeIndex)), ...incoming]);
}
