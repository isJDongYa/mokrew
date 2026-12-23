import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPackageGraph } from '../opc/partTrees.js';
import { parseXlsxStylesModel } from './styles.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';

const DEFAULT_AUDIT_BUDGETS = Object.freeze({
    parts: 20_000,
    uncompressedBytes: 1024 * 1024 * 1024,
    relationships: 4_000_000,
    materializedCells: 10_000_000,
    formulas: 2_000_000,
    cellStyles: 65_536,
    mediaBytes: 512 * 1024 * 1024,
});

export function auditXlsxWorkbook(entries: OoxmlArchiveEntries, options: Record<string, any> = {}) {
    const limits = auditBudgets(options.budgets);
    const packageModel = readXlsxPackageGraph(entries);
    const workbook = parseXlsxWorkbookModel(entries as Map<string, Uint8Array<ArrayBufferLike>>);
    const worksheets = workbook.sheets.filter(({ kind }: { kind: string }) => kind === 'worksheet').map(({ id }: { id: string }) => parseXlsxWorksheetModel(entries, id));
    const styles = parseXlsxStylesModel(entries);
    const allCells = worksheets.flatMap(({ cells }: Record<string, any>) => cells);
    const totalBytes = [...entries.values()].reduce((sum, bytes) => sum + bytes.byteLength, 0);
    const mediaBytes = [...entries].filter(([partPath]) => /(^|\/)media\//u.test(partPath)).reduce((sum, [, bytes]) => sum + bytes.byteLength, 0);
    const relationshipCount = packageModel.relationshipSets.reduce((sum, set) => sum + set.relationships.length, 0);
    const statistics = Object.freeze({
        parts: entries.size,
        uncompressedBytes: totalBytes,
        relationships: relationshipCount,
        worksheets: worksheets.length,
        materializedCells: allCells.length,
        formulas: allCells.filter(({ formula }: Record<string, any>) => Boolean(formula)).length,
        cellStyles: styles?.cellFormats.length ?? 1,
        mediaBytes,
        drawings: worksheets.reduce((sum: any, sheet: Record<string, any>) => sum + sheet.drawings.length, 0),
        comments: worksheets.reduce((sum: any, sheet: Record<string, any>) => sum + sheet.comments.length + sheet.threadedComments.length, 0),
        pivotTables: workbook.advancedData.pivotTables.length,
        queryTables: workbook.advancedData.queryTables.length,
    });
    const budgets = Object.freeze(Object.entries(limits).map(([name, maximum]) => Object.freeze({
        name, actual: statistics[name as keyof typeof statistics], maximum, status: statistics[name as keyof typeof statistics] <= maximum ? 'pass' : 'fail',
    })));
    const activeContent = workbook.extensions.activeContent ?? [];
    const externalData = workbook.externalReferences.length + workbook.connections.length
        + workbook.advancedData.queryTables.length + workbook.advancedData.artifacts.length;
    const externalMedia = worksheets.flatMap(({ drawings }: Record<string, any>) => drawings).filter(({ external }: Record<string, any>) => external).length;
    const findings = [];
    if (activeContent.length) findings.push(finding('active-content', 'warning', activeContent.length, 'Executable content is preserved but never executed'));
    if (externalData) findings.push(finding('external-data', 'warning', externalData, 'External/query data is preserved but refresh is blocked'));
    if (externalMedia) findings.push(finding('external-media', 'warning', externalMedia, 'External media is not fetched automatically'));
    if (workbook.advancedData.cachedValuesMayBeStale) findings.push(finding('stale-cache', 'warning', 1, 'Cached advanced-data values may be stale'));
    if (budgets.some(({ status }) => status === 'fail')) findings.push(finding('resource-budget', 'error', budgets.filter(({ status }) => status === 'fail').length, 'Workbook exceeds a declared resource budget'));
    const security = Object.freeze({
        activeCodeExecution: 'blocked',
        externalDataExecution: 'blocked',
        externalMediaFetch: 'blocked',
        findings: Object.freeze(findings),
    });
    return Object.freeze({
        format: 'xlsx',
        status: budgets.some(({ status }) => status === 'fail') ? 'fail' : findings.length ? 'warning' : 'pass',
        statistics,
        budgets,
        security,
    });
}

function auditBudgets(overrides: Record<string, any> = {}) { return Object.freeze(Object.fromEntries(Object.entries(DEFAULT_AUDIT_BUDGETS).map(([name, fallback]) => { const value = overrides[name] ?? fallback; if (!Number.isSafeInteger(value) || value < 1) throw new RangeError(`XLSX audit budget ${name} must be a positive safe integer`); return [name, value]; }))); }
function finding(id: string, severity: string, count: number, message: string) { return Object.freeze({ id, severity, count, message }); }
