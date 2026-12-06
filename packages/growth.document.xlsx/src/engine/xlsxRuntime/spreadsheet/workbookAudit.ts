// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/workbookAudit.mjs
import { readXlsxPackageGraph } from '../opc/partTrees.js';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { readOoxmlArchive, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { parseXlsxStylesModel } from './styles.js';
import { validateXlsxPackageForSave } from './validation.js';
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

export function auditXlsxWorkbook(entries, options = {}) {
    const limits = auditBudgets(options.budgets);
    const packageModel = readXlsxPackageGraph(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const worksheets = workbook.sheets.filter(({ kind }) => kind === 'worksheet').map(({ id }) => parseXlsxWorksheetModel(entries, id));
    const styles = parseXlsxStylesModel(entries);
    const allCells = worksheets.flatMap(({ cells }) => cells);
    const totalBytes = [...entries.values()].reduce((sum, bytes) => sum + bytes.byteLength, 0);
    const mediaBytes = [...entries].filter(([partPath]) => /(^|\/)media\//u.test(partPath)).reduce((sum, [, bytes]) => sum + bytes.byteLength, 0);
    const relationshipCount = packageModel.relationshipSets.reduce((sum, set) => sum + set.relationships.length, 0);
    const statistics = Object.freeze({
        parts: entries.size,
        uncompressedBytes: totalBytes,
        relationships: relationshipCount,
        worksheets: worksheets.length,
        materializedCells: allCells.length,
        formulas: allCells.filter(({ formula }) => Boolean(formula)).length,
        cellStyles: styles?.cellFormats.length ?? 1,
        mediaBytes,
        drawings: worksheets.reduce((sum, sheet) => sum + sheet.drawings.length, 0),
        comments: worksheets.reduce((sum, sheet) => sum + sheet.comments.length + sheet.threadedComments.length, 0),
        pivotTables: workbook.advancedData.pivotTables.length,
        queryTables: workbook.advancedData.queryTables.length,
    });
    const budgets = Object.freeze(Object.entries(limits).map(([name, maximum]) => Object.freeze({
        name, actual: statistics[name], maximum, status: statistics[name] <= maximum ? 'pass' : 'fail',
    })));
    const activeContent = workbook.extensions.activeContent ?? [];
    const externalData = workbook.externalReferences.length + workbook.connections.length
        + workbook.advancedData.queryTables.length + workbook.advancedData.artifacts.length;
    const externalMedia = worksheets.flatMap(({ drawings }) => drawings).filter(({ external }) => external).length;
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

export function verifyXlsxCorpus(cases, options = {}) {
    if (!Array.isArray(cases) || cases.length === 0)
        throw new TypeError('XLSX corpus cases must be a non-empty array');
    const seen = new Set();
    const results = cases.map((item) => {
        if (!item || typeof item.id !== 'string' || !item.id || seen.has(item.id))
            throw new TypeError(`XLSX corpus case id is missing or duplicated: ${item?.id}`);
        seen.add(item.id);
        const input = Buffer.from(item.bytes);
        const entries = readOoxmlArchive(input);
        validateXlsxPackageForSave(entries);
        const beforeSemantic = semanticDigest(parseXlsxWorkbookModel(entries));
        const output = writeOoxmlArchive(entries);
        const reopened = readOoxmlArchive(output);
        validateXlsxPackageForSave(reopened);
        const packageRoundTrip = equalEntries(entries, reopened);
        const semanticRoundTrip = beforeSemantic === semanticDigest(parseXlsxWorkbookModel(reopened));
        return Object.freeze({
            id: item.id,
            sourceKind: item.sourceKind ?? 'unknown',
            sourceSha256: sha256(input),
            outputSha256: sha256(output),
            packageRoundTrip,
            semanticRoundTrip,
            audit: auditXlsxWorkbook(reopened),
        });
    });
    const interoperability = Object.freeze((options.interoperability ?? []).map((evidence) => Object.freeze({ ...evidence,
        cases: Object.freeze([...(evidence.cases ?? [])]) })));
    const requirements = options.requirements ?? {};
    const minimumRealFiles = requirements.minimumRealFiles ?? 2;
    const requiredInteroperability = requirements.requiredInteroperability ?? ['Excel', 'WPS', 'LibreOffice Calc'];
    const realCount = results.filter(({ sourceKind }) => sourceKind === 'real-file').length;
    const missingEvidence = [];
    if (realCount < minimumRealFiles)
        missingEvidence.push(`real-files:${realCount}/${minimumRealFiles}`);
    for (const product of requiredInteroperability) {
        if (!interoperability.some((item) => item.product.toLowerCase() === product.toLowerCase() && item.status === 'passed'))
            missingEvidence.push(`interoperability:${product}`);
    }
    if (results.some(({ packageRoundTrip, semanticRoundTrip, audit }) => !packageRoundTrip || !semanticRoundTrip || audit.status === 'fail'))
        missingEvidence.push('corpus-validation');
    return Object.freeze({
        cases: Object.freeze(results),
        interoperability,
        requirements: Object.freeze({ minimumRealFiles, requiredInteroperability: Object.freeze([...requiredInteroperability]) }),
        missingEvidence: Object.freeze(missingEvidence),
        releaseReady: missingEvidence.length === 0,
    });
}

function auditBudgets(overrides = {}) { return Object.freeze(Object.fromEntries(Object.entries(DEFAULT_AUDIT_BUDGETS).map(([name, fallback]) => { const value = overrides[name] ?? fallback; if (!Number.isSafeInteger(value) || value < 1) throw new RangeError(`XLSX audit budget ${name} must be a positive safe integer`); return [name, value]; }))); }
function finding(id, severity, count, message) { return Object.freeze({ id, severity, count, message }); }
function sha256(value) { return sha256Hex(value); }
function semanticDigest(value) { return sha256(Buffer.from(JSON.stringify(value, jsonValue))); }
function jsonValue(_key, value) { if (value instanceof Map) return [...value.entries()]; if (value instanceof Set) return [...value]; if (value instanceof Uint8Array) return Buffer.from(value).toString('base64'); return value; }
function equalEntries(left, right) { if (left.size !== right.size) return false; return [...left].every(([partPath, bytes]) => right.has(partPath) && Buffer.from(bytes).equals(Buffer.from(right.get(partPath)))); }
