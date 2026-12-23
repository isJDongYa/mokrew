import type { SpreadsheetSnapshot, XlsxMetadataModel, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
import type { XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { parseXlsxDirectFormulaReference } from '../spreadsheet/formulaReferences.js';
import { formatXlsxCellReference } from '../spreadsheet/cellReference.js';
import { resolveXlsxCellMetadata } from '../spreadsheet/metadata.js';

const kinds = ['cellMetadata', 'valueMetadata'];
const signature = (records: any[]) => records.map(({ typeIndex, valueIndex }) => `${typeIndex}:${valueIndex}`).join('/');

export function planXlsxMergedMetadata(catalog: any, worksheet: Record<string, any>, range: XlsxCellRangeReference, covered: any, split: boolean) {
    if (!catalog) return undefined;
    const catalogPlan = createMetadataBindingPlanner(catalog);
    const existing = new Map(worksheet.cells.map((cell: XlsxWorksheetCellModel) => [cell.reference, cell]));
    const anchor = existing.get(range.startCell) as Record<string, any>;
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
                    const cell = existing.get(ref) ?? { id: `${worksheet.id}:cell:${ref}`, reference: ref, row, column, phonetic: false, storageType: 'n' };
                    catalogPlan.update(ref, cell, Object.fromEntries(kinds.map(kind => [kind, combineMetadataRecords(cellRecords(cell, kind), all[kind])])));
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

export function planXlsxScalarMetadata(ast: SpreadsheetSnapshot, sheetId: string, previous: Record<string, any>, cell: XlsxWorksheetCellModel, content: Record<string, any>, formula: Record<string, any>) {
    const catalog = ast.metadataCatalog;
    const planner = createMetadataBindingPlanner(catalog);
    const operation = content.kind === 'blank' ? 'clearContents' : 'edit';
    const records = planner.filter(previous, flags => flags[operation]);
    let coercedContent = content;
    const direct = formula?.kind === 'normal' ? parseXlsxDirectFormulaReference(formula.text) : undefined;
    if (direct) {
        const resolvedSheet = direct.sheetName === undefined ? sheetId : ast.workbook.sheets.find(({ name }) =>
            name.toLocaleLowerCase('und') === direct.sheetName!.toLocaleLowerCase('und'))?.id;
        if (resolvedSheet && (resolvedSheet !== sheetId || direct.cell !== cell.reference)) {
            const source = ast.worksheets.get(resolvedSheet)?.cells.find(({ reference }: Record<string, any>) => reference === direct.cell);
            const assigned = cellRecords(source, 'valueMetadata').filter(({ type }: { type: { behaviors: Record<string, any> } }) => type.behaviors.assign);
            const coercion = metadataCategory(source?.content) !== metadataCategory(content);
            if (coercion && assigned.some(({ type }: { type: { behaviors: Record<string, any> } }) => !type.behaviors.coerce)) coercedContent = { kind: 'error', code: '#VALUE!' };
            records.valueMetadata = combineMetadataRecords(records.valueMetadata,
                assigned.filter(({ type }: { type: { behaviors: Record<string, any> } }) => !coercion || type.behaviors.coerce));
        }
    }
    planner.update(cell.reference, { ...cell, ...previous }, records);
    return { content: coercedContent, ...planner.result() };
}

function metadataCategory(content: Record<string, unknown>) {
    if (!content) return 'blank';
    switch (content.kind) {
        case 'blank': case 'boolean': case 'error': return content.kind;
        case 'number': case 'date': case 'serialDateTime': case 'time': case 'duration': return 'number';
        default: return 'string';
    }
}

export function createMetadataBindingPlanner(catalog: Record<string, any>) {
    const lookup = new Map();
    const additions: any[] = [];
    const changed = new Map();
    const patches: any[] = [];
    const counts = { cellMetadata: catalog.cellMetadata.length, valueMetadata: catalog.valueMetadata.length };
    function intern(kind: string, records: any[], originalIndex: number) {
        if (!records.length) return undefined;
        const blocks = catalog[kind];
        const source = blocks[originalIndex - catalog.indexBase];
        const key = signature(records);
        if (source && signature(source.records) === key) return originalIndex;
        if (!lookup.has(kind)) {
            const mapped = new Map();
            for (const block of blocks) {
                const signatureKey = signature(block.records);
                if (!mapped.has(signatureKey)) mapped.set(signatureKey, block.blockIndex);
            }
            lookup.set(kind, mapped);
        }
        const registered = lookup.get(kind);
        if (registered.has(key)) return registered.get(key);
        const blockIndex = counts[kind as keyof typeof counts]++ + catalog.indexBase;
        additions.push(Object.freeze({ kind, blockIndex, records: Object.freeze(records) }));
        registered.set(key, blockIndex);
        return blockIndex;
    }
    return {
        filter(cell: Record<string, unknown>, predicate: (...args: any[]) => any) {
            return Object.fromEntries(kinds.map(kind =>
                [kind, cellRecords(cell, kind).filter(({ type }: { type: { behaviors: Record<string, any> } }) => predicate(type.behaviors, kind))]));
        },
        update(ref: string, previous: Record<string, any>, records: Record<string, any>) {
            const cm = intern('cellMetadata', records.cellMetadata, previous?.cellMetadataIndex);
            const vm = intern('valueMetadata', records.valueMetadata, previous?.valueMetadataIndex);
            if (cm === previous?.cellMetadataIndex && vm === previous?.valueMetadataIndex) return;
            patches.push(Object.freeze({ ref, cm, vm }));
            changed.set(ref, Object.freeze({ ...previous, cellMetadataIndex: cm, valueMetadataIndex: vm }));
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
            for (const [ref, cell] of changed) {
                const { cellMetadataIndex, valueMetadataIndex, metadata: _discard, ...rest } = cell;
                const resolved = resolveXlsxCellMetadata(next as XlsxMetadataModel | undefined, cellMetadataIndex, valueMetadataIndex);
                changed.set(ref, Object.freeze({
                    ...rest,
                    ...(cellMetadataIndex === undefined ? {} : { cellMetadataIndex }),
                    ...(valueMetadataIndex === undefined ? {} : { valueMetadataIndex }),
                    ...(resolved ? { metadata: resolved } : {}),
                }));
            }
            return {
                catalog: next, cells: changed,
                write: Object.freeze({ partPath: catalog.partPath, indexBase: catalog.indexBase,
                    additions: Object.freeze(additions), patches: Object.freeze(patches) }),
            };
        },
    };
}

function cellRecords(cell: Record<string, any>, kind: string) {
    return cell?.metadata?.[kind === 'cellMetadata' ? 'cell' : 'value']?.records ?? [];
}

export function combineMetadataRecords(existing: any[], incoming: any[]) {
    if (!incoming.length) return existing;
    const types = new Set(incoming.map(({ typeIndex }) => typeIndex));
    return Object.freeze([...existing.filter(({ typeIndex }) => !types.has(typeIndex)), ...incoming]);
}
