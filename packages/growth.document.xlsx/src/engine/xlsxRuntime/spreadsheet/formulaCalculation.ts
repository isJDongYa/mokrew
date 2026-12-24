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
import { optionalField, omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type { ErrorValue, Reason } from './calculationTypes.js';
import type { ReferenceArea, ReferenceResult } from './formulaAreas.js';
import type { ArrayMember, Blocker, CalculationCell, CalendarWorkbook, CalculationContext, CalculationIssue, CalculationOptions, CalculationSheet,
    CellContent, DependencyAreas, Follower, FormulaBinding, FormulaLocation, FormulaValue, Graph, Pending,
    ReferenceSheet, ResolvedAreas, SolverReport, SpillSource, StringTable, Versions, WideRanges } from './calculationTypes.js';
import type { XlsxFormulaEnvironment } from './formulaInformation.js';
import type { LocalCube, LocalCubeDefinition } from './localCubeModel.js';
import type { FormulaExpression, XlsxDateSystem } from './spreadsheetTypes.js';
import type { XlsxCellRangeReference, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { cellFormulaBar } from './formulaPresentation.js';
import { aggregateFunctions, scalarFormulaContext, textAggregates } from './formulaResult.js';
import { missingArrayCause } from './missingArray.js';
import { hasSpillExpression } from '../compatibility/source.js';
import { subtotalFunctions } from './subtotalFunctions.js';
import { demandedPredecessors, canonicalCell, cellKey, reverseDependencies, formulaDependents, affectedFormulaCells, executionOrder } from './dependencySchedule.js';
import { xlsxCalendarSystem } from './dateSerial.js';
import { localCall, localFunctions } from './formulaLocal.js';
import { entityMember, localEntity } from './formulaMembers.js';
import { convertEuro } from './formulaEuro.js';
import { xlsxFunctionSignature } from './functionSignatures.js';
import { forecastSeries } from './formulaForecast.js';
import { localXmlValues } from './formulaXml.js';
import { integerFunctions, integerFunction } from './formulaInteger.js';
import { displayImageValue } from '../compatibility/displayImages.js';
import { NumericSum, sumNumbers } from '../ast/accumulator.js';
import { cellAt } from '../ast/gridIndex.js';
import { readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { parseXlsxCellReference, parseXlsxCellRangeReference, formatXlsxCellReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW } from './cellReference.js';
import { visitXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { createXlsxLocalCubeEvaluator, localCubeFunctions } from './localCubeFormula.js';
import { cubeKey, loadLocalCubeFacts } from './localCubeModel.js';
import { parseXlsxFormula, serializeXlsxFormula } from './formulaLanguage.js';
import { calculateXlsxNumericIterations } from './iterativeCalculation.js';
import { offlineProviderFunctions } from './offlineFormulaSources.js';
import { xlsxFilterEffectRows } from '../ast/worksheetFilters.js';
import { alignXlsxCriteriaArea, collectXlsxReferenceAreas, createXlsxReferenceContext, lexicalXlsxName, xlsxParameterName, resolveXlsxName, resolveXlsxReference, xlsxAreaContains, xlsxAreaSize } from './formulaAreas.js';
import { translateXlsxFormulaA1References } from './formulaReferences.js';
import { parseXlsxSharedStringTable } from './sharedStrings.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxIsoDateSerial, xlsxDateTimeToSerial, xlsxSerialToDateTime, xlsxTimeToSerial } from './dateSerial.js';
import { evaluateXlsxCalendar, parseDateText } from './formulaCalendar.js';
import { evaluateXlsxMath, xlsxMultinomial } from './formulaMath.js';
import { frequencyDistribution, multiplyMatrices, probabilityBetween, regressionArray, solveSquareMatrix } from './formulaMatrix.js';
import { eastAsianTextFunctions, evaluateXlsxEastAsianText } from './formulaEastAsianText.js';
import { evaluateAdditionalXlsxText, isAdditionalXlsxTextFunction } from './formulaAdditionalText.js';
import { evaluateXlsxEngineering, isXlsxEngineeringFunction, variadicEngineeringFunctions } from './formulaEngineering.js';
import { evaluateProbabilityFunction, isProbabilityFunction } from './formulaProbability.js';
import { chiSquareTest, fTest, tTest, zTest } from './probabilityTests.js';
import { evaluateFinanceFunction, isFinanceFunction } from './formulaFinance.js';
import { internalRate, modifiedInternalRate, netPresentValue, scheduledFutureValue } from './financialCashFlows.js';
import { evaluateBondFunction, isBondFunction } from './bondSchedule.js';
import { evaluateSecurityFunction, isSecurityFunction } from './securityPricing.js';
import { formatXlsxNumber, parseXlsxNumberFormat } from './numberFormat.js';
import { orderStatisticFunctions, percentileRankFunctions, rankFunctions, xlsxOrderStatistic } from './formulaOrderStatistics.js';
import { centeredSample, varianceStatistic, distributionStatistic, distributionStatistics, regressionStatistic, regressionStatistics, trimmedMean } from './formulaStatistics.js';
import { xlsxAddress, xlsxIndexAxes, xlsxLookupCoordinate, xlsxR1C1ToA1 } from './formulaLookupReferences.js';

import { xlsxCellInformation, xlsxEnvironmentInformation } from './formulaInformation.js';
import { hasLocalPivotSnapshots, resolveXlsxPivotResult } from './formulaPivot.js';
import { localizedText,evaluateLocalizedText } from './formulaLocalizedText.js';
import { dynamicXlsxFunctions, evaluateXlsxDynamicArray, valueRows } from './formulaDynamicArrays.js';

const MAX_DENSE_CELLS = 1_000_000;
const evaluatedErrors = new WeakSet<ErrorValue>();
const pairedSquares = new Map([
    ['SUMX2MY2', (x: number, y: number) => x === y ? 0 : (x - y) * (x + y)],
    ['SUMX2PY2', (x: number, y: number) => x ** 2 + y ** 2],
    ['SUMXMY2', (x: number, y: number) => (x - y) ** 2],
]);
const probabilityTests = new Map([['CHITEST', 'chi'], ['CHISQ.TEST', 'chi'], ['FTEST', 'f'], ['F.TEST', 'f'],
    ['TTEST', 't'], ['T.TEST', 't'], ['ZTEST', 'z'], ['Z.TEST', 'z']]);
const cashFlowFunctions = new Set(['NPV', 'IRR', 'MIRR', 'XIRR', 'XNPV', 'FVSCHEDULE']);
// Only explicit legacy owners may populate a fixed rectangle. A plain
// formula with the same expression keeps its scalar context. IF returns
// one branch directly, so its array-producing branches matter here too.
type FormulaCall = Extract<FormulaExpression, { kind: 'call' }>;

// A syntactically omitted argument has its own 'missing' node. An absent
// entry here means that the operator's arity check has failed.
function formulaArgument(args: readonly FormulaExpression[], index: number) {
    const argument = args[index];
    if (!argument) throw new RangeError('Missing formula argument at index ' + index);
    return argument;
}

function fixedMatrixExpression(node: FormulaExpression | undefined,depth=0): boolean{
    if(!node || depth>32)return false;
    if(node.kind==='range')return true;
    if(node.kind==='group')return fixedMatrixExpression(node.expression,depth+1);
    if(node.kind==='binary')return fixedMatrixExpression(node.left,depth+1) || fixedMatrixExpression(node.right,depth+1);
    if(node.kind==='percent' || node.kind==='unary')return (node.kind === 'percent' || node.operator!=='@') && fixedMatrixExpression(node.operand,depth+1);
    if(node.kind!=='call')return false;
    if(node.name==='IF')return node.arguments.some((arg: FormulaExpression)=>['array','range','axisRange'].includes(arg.kind)
        || fixedMatrixExpression(arg,depth+1));
    return ['MUNIT','RANDARRAY','MODE.MULT','IFERROR','IFNA','CHOOSE','COLUMN','ROW','INDEX','XLOOKUP','NOT','SWITCH','IFS'].includes(node.name)
        || matrixFunctions.has(node.name);
}
const matrixFunctions = new Set(['TRANSPOSE', 'FREQUENCY', 'MDETERM', 'MINVERSE', 'MMULT', 'PROB', 'LINEST', 'LOGEST', 'TREND', 'GROWTH']);
const databaseAggregates = new Map([
    ['DAVERAGE', 'AVERAGE'], ['DMAX', 'MAX'], ['DMIN', 'MIN'], ['DPRODUCT', 'PRODUCT'],
    ['DSTDEV', 'STDEV'], ['DSTDEVP', 'STDEVP'], ['DSUM', 'SUM'], ['DVAR', 'VAR'], ['DVARP', 'VARP'],
]);
const ERRORS = new Map([
    ['#NULL!', error('#NULL!')], ['#DIV/0!', error('#DIV/0!')], ['#VALUE!', error('#VALUE!')],
    ['#REF!', error('#REF!')], ['#NAME?', error('#NAME?')], ['#NUM!', error('#NUM!')],
    ['#N/A', error('#N/A')], ['#SPILL!', error('#SPILL!')], ['#CALC!', error('#CALC!')],
    ['#BLOCKED!', error('#BLOCKED!')], ['#UNKNOWN!', error('#UNKNOWN!')],
]);

export function requiresSpillRecalculation(result: {kind:string;code?:string}) {
    return result.kind === 'error' && result.code === '#SPILL!';
}

function readCalculationInputs(input: Uint8Array | Map<string, Uint8Array>) {
    const entries = input instanceof Map ? input : readOoxmlArchive(input);
    const workbook = parseXlsxWorkbookModel(entries);
    const sharedStrings = parseXlsxSharedStringTable(entries)?.items ?? [];
    const models = new Map(workbook.sheets.filter(({ kind }: { kind: string }) => kind === 'worksheet')
        .map(sheet => [sheet.id, parseXlsxWorksheetModel(entries, sheet.id, undefined, { workbook })]));
    return {workbook, models, sharedStrings};
}

export function calculateXlsxWorkbook(input: Map<string, Uint8Array>, options: CalculationOptions = {}) {
    const {workbook, models, sharedStrings} = readCalculationInputs(input);
    return calculateXlsxModel(workbook, models, sharedStrings, options);
}

// A reusable plan stores only expression trees, coordinates and edges. Rebind
// each consulted formula to this revision instead of retaining old workbooks.
function isFormulaCell(cell:CalculationCell|undefined):cell is FormulaBinding['cell'] {
    return cell?.formula !== undefined;
}
function bindFormulaPlan(plan: Map<string, FormulaLocation>, sheetById: Map<string, ReferenceSheet>) {
    const bound = new Map<string,FormulaBinding>();
    return {
        has: (key: string) => plan.has(key),
        get(key: string) {
            if (bound.has(key)) return bound.get(key);
            const binding = plan.get(key);
            if (!binding) return;
            const item = sheetById.get(binding.sheetId);
            const cell = item && cellAt(item.model.cells,binding);
            if (!item || !isFormulaCell(cell)) throw new Error('Missing bound XLSX formula at ' + key);
            const formula = omitUndefined({item,cell,text:binding.text,ast:binding.ast,error:binding.error});
            bound.set(key,formula);
            return formula;
        },
    };
}

// Version tokens are supplied by the host. Looking up a cached graph must
// never sample a clock, generate randomness or contact a data provider.
const contextCalls=new Map<keyof Versions,Set<string>>([
    ['locale',new Set(['NUMBERVALUE','DOLLAR','RMB','USDOLLAR','TEXT','VALUE','FIXED','DATEVALUE'])],
    ['file',new Set(['CELL','INFO'])],
    ['clock',new Set(['TODAY','NOW','DATEVALUE','VALUE'])],
    ['random',new Set(['RAND','RANDBETWEEN','RANDARRAY'])],
    ['external',new Set(['RTD',...localCubeFunctions])],
]);
function dependencyContext(environment: XlsxFormulaEnvironment={}) {
    return omitUndefined({locale:environment.locale, file:JSON.stringify([environment.documentPath,environment.release,environment.openWorksheetCount?.()]),
        clock:environment.clockVersion,random:environment.randomVersion,external:environment.externalVersion});
}

function indexReferenceAreas(key: string, areas: Iterable<ReferenceArea, void, void>, dependencies: Set<string>, sheetById: Map<string, ReferenceSheet>, wideRanges: WideRanges) {
    for (const area of areas) {
        if (xlsxAreaSize(area) <= 256) {
            for (let row = area.top; row <= area.bottom; row++) {
                for (let column = area.left; column <= area.right; column++) {
                    dependencies.add(cellKey(area.sheetId, formatXlsxCellReference({ row, column })));
                }
            }
        } else {
            const ranges = wideRanges.get(area.sheetId) ?? [];
            ranges.push({ key, area });
            wideRanges.set(area.sheetId, ranges);
            for (const candidate of sheetById.get(area.sheetId)?.model.cells ?? []) {
                if (xlsxAreaContains(area, candidate.row, candidate.column)) dependencies.add(cellKey(area.sheetId, candidate.reference));
            }
        }
    }
}

// Runtime addresses belong to the evaluated AST alone. Never write these
// edges into the reusable binding plan or evaluate a skipped branch for them.
function indexResolvedAddresses(resolved: ResolvedAreas, dependencyAreas: DependencyAreas, sheetById: Map<string, ReferenceSheet>, wideRanges: WideRanges, graph: Graph, reverseGraph: Graph) {
    const added = new Map<string,Set<string>>();
    for (const [key, targets] of resolved) {
        const areas = dependencyAreas.get(key) ?? [];
        for (const area of areas) targets.delete(areaKey(area));
        if (!targets.size) continue;
        dependencyAreas.set(key, Object.freeze([...areas, ...targets.values()]));
        const dependencies = new Set<string>();
        indexReferenceAreas(key, targets.values(), dependencies, sheetById, wideRanges);
        for (const dependency of dependencies) {
            const dependents = added.get(dependency) ?? new Set(reverseGraph.get(dependency));
            dependents.add(key);
            added.set(dependency, dependents);
        }
        graph.set(key, Object.freeze([...new Set([...graph.get(key) ?? [], ...dependencies])].sort()));
    }
    for (const [address, dependents] of added) reverseGraph.set(address, Object.freeze([...dependents].sort()));
}

function areaKey({sheetId, top, bottom, left, right}: ReferenceArea) {
    return [sheetId, top, bottom, left, right].join('!');
}

function indexXlsxModel(workbook: CalendarWorkbook, models: ReadonlyMap<string, CalculationSheet>, sharedStrings: StringTable, options: CalculationOptions) {
    const { signal, onProgress } = options;
    signal?.throwIfAborted();
    const progress = (phase: string,completed: number,total?: number) => {
        onProgress?.({phase,completed,...optionalField('total', total)});
        signal?.throwIfAborted();
    };
    const sheets: ReferenceSheet[] = workbook.sheets.flatMap((sheet) => {
        const model = models.get(sheet.id);
        return model && !model.opaqueSource ? [{ sheet, model }] : [];
    });
    const sheetById = new Map(sheets.map((item) => [item.sheet.id, item]));
    const referenceContext = createXlsxReferenceContext(workbook, sheets);
    const cells = new Map<string,FormulaValue>();
    const reuse = options.references && options.bindingPlan;
    // Reused plans only implement has/get. The guarded build and enumeration paths below
    // operate on the new map when no reusable plan is supplied.
    const parsed = new Map<string,FormulaBinding>();
    const formulas = reuse ? bindFormulaPlan(reuse.formulas,sheetById) : parsed;
    const graph: Graph = reuse?.graph ?? new Map<string, readonly string[]>();
    const dependencyAreas: DependencyAreas = reuse?.dependencyAreas ?? new Map<string, readonly ReferenceArea[]>();
    const wideRanges: WideRanges = reuse?.wideRanges ?? new Map<string, { key: string; area: ReferenceArea; }[]>();
    const volatileReferences = reuse?.volatileReferences ?? [];
    let volatileInputs = reuse?.volatileInputs ?? false;
    const versions=dependencyContext(options.formulaEnvironment);
    const sensitive: Map<keyof Versions,import('./calculationTypes.js').Address[]> = reuse?.sensitive ?? new Map([...contextCalls.keys()].map(k=>[k,[]]));
    const diagnostics: CalculationIssue[] = reuse ? [...reuse.diagnostics] : [];
    let parsedFormulas = 0;
    let scalarOnly = !workbook.localCubes?.length && !workbook.calculation?.iterate;
    // Formula-free row pages are already an ordered sparse index. Leave
    // them visible to cross-sheet references and fetch only requested cells.
    const lazySheets=new Set(sheets.filter((item)=>item.model.pages?.formulas===0).map(item=>item.sheet.id));
    if (!reuse) for (const item of sheets) {
        if (lazySheets.has(item.sheet.id)) continue;
        for (const cell of item.model.cells) {
            if ((cells.size & 1023) === 0) progress('index',cells.size);
            const key = cellKey(item.sheet.id, cell.reference);
            cells.set(key, contentValue(cell.content, sharedStrings, xlsxCalendarSystem(workbook)));
            if (!isFormulaCell(cell))
                continue;
            if (cell.formula.kind !== 'normal') scalarOnly = false;
            const text = formulaText(cell);
            if (text === undefined) {
                parsed.set(key, { item, cell, error: error('#BLOCKED!') });
                graph.set(key, Object.freeze([]));
                continue;
            }
            try {
                parsedFormulas++;
                const ast = parseXlsxFormula(text);
                if (options.captureBindings) {
                    const tags=new Set<keyof Versions>();
                    visitXlsxFormula(ast,node=>{
                        if (node.kind==='call') for(const [topic,calls] of contextCalls) if(calls.has(node.name)) tags.add(topic);
                        if ('scope' in node && node.scope && typeof node.scope === 'object' && 'workbook' in node.scope && node.scope.workbook) tags.add('external');
                        return true;
                    });
                    for(const topic of tags) sensitive.get(topic)?.push([item.sheet.id,cell.reference]);
                }
                let volatile = false;
                const areas = collectXlsxReferenceAreas(ast, item, cell, referenceContext, (name: string) => {
                    volatile = true;
                    if (name !== 'GETPIVOTDATA') volatileInputs = true;
                });
                if (volatile) volatileReferences.push([item.sheet.id, cell.reference]);
                dependencyAreas.set(key, areas);
                const dependencies = new Set<string>();
                indexReferenceAreas(key, areas, dependencies, sheetById, wideRanges);
                parsed.set(key, { item, cell, text, ast });
                graph.set(key, Object.freeze([...dependencies].sort()));
            }
            catch (reason) {
                parsed.set(key, { item, cell, error: error('#CALC!') });
                graph.set(key, Object.freeze([]));
                diagnostics.push(Object.freeze({ kind: 'parse-error', sheetId: item.sheet.id, cell: cell.reference, formula: text, message: reason instanceof Error ? reason.message : String(reason) }));
            }
        }
    }
    // During an incremental pass only affected cells need values. Read
    // unmodified precedents from the current sparse grid on demand.
    const results = new Map(cells);
    const storedValue = (key: string) => {
        if (results.has(key)) return results.get(key);
        const split = key.lastIndexOf('!');
        if (!reuse && !lazySheets.has(key.slice(0,split))) return;
        const item = sheetById.get(key.slice(0,split));
        if (!item) return;
        const cell = cellAt(item.model.cells,parseXlsxCellReference(key.slice(split+1)));
        if (!cell) return;
        const value = contentValue(cell.content,sharedStrings,xlsxCalendarSystem(workbook));
        results.set(key,value);
        return value;
    };
    // Collect explicit, unambiguous references to spill anchors.
    const requestedSpills = new Set<string>();
    if (!reuse) for (const {item,cell,ast,text} of parsed.values()) {
        if (!ast || !text || !/(?:ANCHORARRAY|#)/iu.test(text)) continue;
        visitXlsxFormula(ast,node=>{
            const operand = node.kind==='spill' ? node.operand :
                node.kind==='call' && node.name==='ANCHORARRAY' && node.arguments.length===1 ? node.arguments[0] : undefined;
            if (operand?.kind==='reference' && !operand.workbook) {
                const areas=resolveXlsxReference(operand,item,cell,referenceContext);
                if(isList(areas) && areas.length===1 && xlsxAreaSize(itemAt(areas, 0))===1){
                    const {sheetId,top,left}=itemAt(areas, 0);
                    requestedSpills.add(cellKey(sheetId,formatXlsxCellReference({row:top,column:left})));
                }
            }
            return true;
        });
    }
    const legacyArrayMembers = new Map<string,string>();
    const legacyArrays = new Map<string,ArrayMember[]>();
    const dynamicArrays = new Map<string,ArrayMember[]>();
    const dynamicRanges = new Map<string,string>();
    const spillBlockers = new Map<string,string[]>();
    const spillSources = new Map<string,SpillSource>();
    const arrayFollowers = new Map<string,Follower>();
    if (!reuse) for (const [key, formula] of parsed) {
        const dynamic = formula.cell.formula.kind === 'dynamicArray' ||
            requestedSpills.has(key) && formula.ast?.kind === 'call' && hasSpillExpression(formula.cell.formula.kind,formula.ast,dynamicXlsxFunctions);
        const legacy = formula.cell.formula.kind === 'array' && fixedMatrixExpression(formula.ast);
        if (!dynamic && !legacy) continue;
        if (!('range' in formula.cell.formula)) continue;
        const sourceRange = formula.cell.formula.range;
        if (!sourceRange) continue;
        const { start, end } = typeof sourceRange === 'string' ? parseXlsxCellRangeReference(sourceRange) : sourceRange;
        const rows = end.row - start.row + 1;
        const columns = end.column - start.column + 1;
        if (start.row !== formula.cell.row || start.column !== formula.cell.column
            || rows * columns > MAX_DENSE_CELLS - legacyArrayMembers.size) continue;
        const sheetId = formula.item.sheet.id;
        const members: ArrayMember[] = [];
        for (let row = 0; row < rows; row++) {
            for (let column = 0; column < columns; column++) {
                if (!row && !column) continue;
                const reference = formatXlsxCellReference({ row: start.row + row, column: start.column + column });
                members.push({ sheetId, reference, key: cellKey(sheetId, reference), row, column,
                    ...(!dynamic && {membership:Object.freeze({kind:'array',masterCell:formula.cell.reference,
                        range:typeof sourceRange==='string'?sourceRange:sourceRange.reference})}) });
            }
        }
        if (members.some(member => formulas.has(member.key) || legacyArrayMembers.has(member.key))) continue;
        if (dynamic) dynamicArrays.set(key, members);
        else legacyArrays.set(key, members);
        for (const member of members) {
            legacyArrayMembers.set(member.key, key);
            graph.set(member.key, [key]);
        }
    }
    return {signal, progress, sheets, sheetById, referenceContext, cells, reuse, parsed, formulas, graph, dependencyAreas,
        wideRanges, volatileReferences, volatileInputs, versions, sensitive, diagnostics, parsedFormulas, scalarOnly, results, storedValue,
        legacyArrayMembers, legacyArrays, dynamicArrays, dynamicRanges, spillBlockers, spillSources, arrayFollowers};
}

// Bind dependencies without evaluating RAND, refreshing an external provider
// or changing any cached result in a manually calculated workbook.
export function planXlsxCalculationChain(input: Map<string, Uint8Array>) {
    const {workbook, models, sharedStrings} = readCalculationInputs(input);
    const {parsed, formulas, legacyArrayMembers, graph} = indexXlsxModel(workbook, models, sharedStrings, {});
    const ordered = executionOrder([...parsed.keys(), ...legacyArrayMembers.keys()], graph);
    return ordered.flatMap(key => {
        const binding = formulas.get(key);
        if (!binding) return [];
        const {item,cell} = binding;
        const {sheetId,name} = item.sheet;
        if (sheetId > 0x7fff_ffff)
            throw new Error(`XLSX calculation chain cannot represent sheet id ${sheetId} for ${name}`);
        return [{sheetId, cell:cell.reference, array:['array','dynamicArray'].includes(cell.formula.kind)}];
    });
}

export function calculateXlsxModel(workbook: CalendarWorkbook, models: ReadonlyMap<string,CalculationSheet>, sharedStrings: StringTable, options: CalculationOptions = {}) {
    const {signal, progress, sheets, sheetById, referenceContext, cells, reuse, parsed, formulas, graph, dependencyAreas,
        wideRanges, volatileReferences, volatileInputs, versions, sensitive, diagnostics, parsedFormulas, scalarOnly, results, storedValue,
        legacyArrayMembers, legacyArrays, dynamicArrays, dynamicRanges, spillBlockers, spillSources, arrayFollowers} =
        indexXlsxModel(workbook, models, sharedStrings, options);
    const reverseGraph = reuse?.reverseGraph ?? reverseDependencies(graph, signal);
    // Report completed phases separately. A sorted address is not evidence
    // of evaluation. Only a cache miss entering readCalculatedCell is claimed.
    const observe=options.observeCalculation;
    observe?.({stage:'bound',formulas:reuse?.formulas.size ?? parsed.size,parsed:parsedFormulas,reverseKeys:reverseGraph.size});
    const bindingDiagnostics = options.captureBindings ? diagnostics.slice() : undefined;
    const state = new Map<string,'visiting'|'done'>();
    const order: string[] = [];
    let calculationTime: Date | undefined;
    const clockSource = options.clock;
    const clock = typeof clockSource?.now === 'function' ? { now: () => calculationTime ??= clockSource.now() } : undefined;
    const hyperlinkTargets = new Map<string,string>();
    const context: CalculationContext = {
        workbook, sharedStrings, formulas, graph, results, storedValue, state, order, diagnostics, sheetById, referenceContext, solverReports:new Map<string, SolverReport>(), observe,
        ...(options.snapshot && !reuse && !options.captureBindings && {resolvedAddresses: new Map<string, Map<string, ReferenceArea>>()}),
        fieldErrors:new WeakMap<FormulaValue, {owner?:string; field:string}>(), forecastCache:{}, ...optionalField('snapshot', options.snapshot), ...optionalField('clock', clock), legacyArrays, legacyArrayMembers, dynamicArrays, dynamicRanges, spillBlockers, spillSources, arrayFollowers, ...optionalField('preserveUnavailable', options.preserveUnavailable),
        ...optionalField('unavailableCache', options.unavailableCache),
        unavailable: new Set<string>(), unavailableDetails: new Map<string, Reason>(), namesInProgress: new Set<string>(), entityResults: new Map<string, FormulaValue>(),
        ...optionalField('retiredDefinedNames', options.retiredDefinedNames),
        ...optionalField('formulaTrace', options.formulaTrace), ...optionalField('numberFormatRanges', options.numberFormatRanges),
        ...optionalField('trialRules', options.trialRules), ...optionalField('signal', signal), ...optionalField('random', options.random), ...optionalField('formulaEnvironment', options.formulaEnvironment), ...optionalField('visibleCell', options.visibleCell),
        ...optionalField('recentCell', options.recentCell ?? options.references?.at(-1)), hyperlinkTargets, ...optionalField('linkedSource', options.linkedSource),
    };
    // Any calculation that actually reads a missing anchor must keep its own cache.
    for (const {sheet,model} of sheets) for (const address of model.missingArrays ?? []) {
        const key = cellKey(sheet.id, address);
        context.unavailable.add(key);
        context.unavailableDetails.set(key, { ...missingArrayCause, source:key });
    }
    const localCubeSources = new Map<string, {definition: LocalCubeDefinition; source: ReferenceSheet}>((workbook.localCubes ?? []).flatMap((definition: LocalCubeDefinition) => {
        const source = sheets.find(({sheet}) => sheet.name === definition.sheetName);
        return source ? [[cubeKey(definition.connectionName), {definition, source}]] : [];
    }));
    const localCubes = new Map<string,LocalCube|undefined>();
    if (localCubeSources.size) context.unavailableCubeInputs = new WeakSet<FormulaValue>();
    if (localCubeSources.size) context.localCube = createXlsxLocalCubeEvaluator(connection => {
        const key = cubeKey(connection);
        if (!localCubes.has(key)) {
            const binding = localCubeSources.get(key);
            const cube = binding && !binding.source.model.cells.some((cell) =>
                (cell.formula || cell.content?.kind === 'error') && containsSourceCell(binding.definition.source, cell))
                ? loadLocalCubeFacts(binding.definition, reference => storedValue(cellKey(binding.source.sheet.id, reference))?.value)
                : undefined;
            localCubes.set(key, cube);
        }
        return localCubes.get(key);
    });
    const changed = options.references === undefined ? undefined : [...options.references, ...volatileReferences];
    if (changed && options.references) {
        if (reuse?.versions) for(const [topic,cells] of sensitive)
            if (versions[topic]!==reuse.versions[topic]) for (const address of cells) changed.push(address);
        const touchesCube = [...localCubeSources.values()].some(({definition, source}) => options.references
            ?.some(([sheetId, reference]) => sheetId === source.sheet.id && containsSourceCell(definition.source, parseXlsxCellReference(reference))));
        if (touchesCube) {
            for (const {item, cell, ast} of parsed.values()) {
                if (!ast || !/CUBE/i.test(formulaText(cell) ?? '')) continue;
                let usesCube = false;
                visitXlsxFormula(ast, node => {
                    if (node.kind === 'call' && localCubeFunctions.has(node.name)) usesCube = true;
                    return !usesCube;
                });
                if (usesCube) changed.push([item.sheet.id, cell.reference]);
            }
        }
        const touchedSheets = new Set(options.references.map(([sheet]) => sheet));
        if (!reuse) for (const { item, cell } of parsed.values()) {
            if (cell.content?.kind === 'error' && cell.content.code === '#SPILL!' && touchedSheets.has(item.sheet.id)
                && dynamicArrays.has(cellKey(item.sheet.id, cell.reference))) {
                changed.push([item.sheet.id, cell.reference]);
            }
        }
    }
    const targets = changed === undefined ? [...parsed.keys()].filter(key => !options.sheetId || formulas.get(key)?.item.sheet.id === options.sheetId)
        : [...new Set([...changed.map(([sheetId, reference]) => cellKey(sheetId, canonicalCell(reference))),
            ...affectedFormulaCells(changed, reverseGraph, wideRanges, signal)])].filter(key => formulas.has(key));
    const active = targets.filter(key => !options.skipDataTables || formulas.get(key)?.cell.formula.kind !== 'dataTable');
    observe?.({stage:'propagated',...optionalField('roots', changed?.length),targets:active.length});
    calculateXlsxNumericIterations(workbook.calculation,active,graph,reverseGraph,formulas,cells,(key,iterationGuesses)=>{
        const formula=formulas.get(key);
        if (!formula?.ast) return formula?.error ?? error('#VALUE!');
        return evaluateAst(formula.ast,formula.item,omitUndefined({...context,formulaTrace:undefined,cell:formula.cell,iterationGuesses}));
    },(key,result)=>{
        context.results.set(key,result);
        context.state.set(key,'done');
        context.order.push(key);
    },issue=>context.diagnostics.push(Object.freeze(issue)),signal);
    progress('calculate',0,active.length);
    const schedule = active.length < 64 ? active : executionOrder(active,graph,signal);
    for (const key of schedule) if (dynamicArrays.has(key)) evaluateCell(key, context);
    for (let i = 0; i < schedule.length; i++) {
        if ((i & 255) === 255) progress('calculate',i,active.length);
        evaluateCell(itemAt(schedule, i), context);
    }
    if (context.resolvedAddresses) {
        indexResolvedAddresses(context.resolvedAddresses, dependencyAreas, sheetById, wideRanges, graph, reverseGraph);
        delete context.resolvedAddresses;
    }
    progress('calculate',active.length,active.length);
    signal?.throwIfAborted();
    observe?.({stage:'complete',executions:order.length,unavailable:context.unavailable.size});
    // A successful pass over the affected references is not a full recalc.
    // Carry the source's cache status only for a completely bound scalar graph.
    const scalarCaches = Boolean(options.captureBindings && !diagnostics.length &&
        !context.unavailable.size && !volatileInputs && !workbook.calculation?.iterate &&
        // Report lookups are always rescheduled. A complete pass over local, saved
        // snapshots has no outstanding calculation to request on the next open.
        (!volatileReferences.length || (order.length === (reuse?.formulas ?? parsed).size &&
            hasLocalPivotSnapshots(workbook.advancedData))) &&
        !workbook.localCubes?.length && [...sensitive.values()].every(group => !group.length) &&
        (reuse ? reuse.scalarCaches : Array.from(parsed.values()).every(({cell,ast,error}) =>
            ast && !error && (cell.formula.kind === 'normal' || cell.formula.kind === 'shared') &&
            cell.content && cell.content.kind!=='blank')));
    // Publish a complete binding plan only after evaluation and cancellation checks.
    if (reuse && options.captureBindings) options.captureBindings({...reuse,versions,sensitive});
    if (!reuse && scalarOnly && options.captureBindings) {
        const bindings = new Map<string,FormulaLocation>();
        for (const [key,{item,cell,text,ast,error}] of parsed) {
            bindings.set(key,omitUndefined({sheetId:item.sheet.id,row:cell.row,column:cell.column,text,ast,error}));
        }
        options.captureBindings({formulas:bindings,versions,sensitive,scalarCaches,graph,reverseGraph,dependencyAreas,wideRanges,volatileReferences,volatileInputs,
            diagnostics:bindingDiagnostics ?? []});
    }

    return Object.freeze({
        results,
        fieldError(key: string, result: FormulaValue) {
            const origin = context.fieldErrors.get(result);
            if (origin) return Object.freeze({field:origin.field,propagated:origin.owner !== key});
            return undefined;
        },
        arrayFollowers,
        dynamicRanges,
        spillBlockers,
        spillSources,
        hyperlinkTargets,
        graph,
        reverseGraph,
        dependencyAreas,
        solverReports: context.solverReports,
        entityResults: context.entityResults,
        order: Object.freeze([...order]),
        targets: Object.freeze(active),
        scalarCaches,
        metrics: Object.freeze({ reusedBindings: Boolean(reuse), parsedFormulas, indexedCells:cells.size,
            targetedFormulas:active.length, evaluatedFormulas:order.length }),
        unavailable: Object.freeze([...context.unavailable]),
        unavailableDetails: context.unavailableDetails,
        previewAt(sheetId: string, reference: string, formula: string, asCell = false) {
            const item = sheetById.get(sheetId);
            if (!item) return {value:error('#REF!')};
            const cell = { ...parseXlsxCellReference(reference), reference };
            const pending: Pending = {};
            const value = evaluateCellExpression(parseXlsxFormula(formula), item, omitUndefined({ ...context, cell, pending, previewing:true,
                hyperlinkTargets:new Map<string, string>(), diagnostics:[], formulaTrace:undefined }), asCell);
            return {value, pending:pending.reason};
        },
        diagnostics: Object.freeze([...diagnostics]),
        evaluateAt(sheetId: string, reference: string, formula: string) {
            const item = sheetById.get(sheetId);
            if (!item) return error('#REF!');
            const cell = { ...parseXlsxCellReference(reference), reference };
            try {
                return evaluateAst(parseXlsxFormula(formula), item, { ...context, cell });
            } catch {
                return error('#CALC!');
            }
        },
        readAt: (sheetId: string, reference: string) => evaluateCell(cellKey(sheetId, canonicalCell(reference)), context),
        value: (sheetId: string, reference: string): FormulaValue => storedValue(cellKey(sheetId, canonicalCell(reference))) ?? blank(),
        dependencies: (sheetId: string, reference: string) => graph.get(cellKey(sheetId, canonicalCell(reference))) ?? Object.freeze([]),
        dependents: (sheetId: string | undefined, reference: string) => sheetId===undefined ? [] : formulaDependents(cellKey(sheetId, canonicalCell(reference)), reverseGraph, wideRanges),
        affectedBy: (references: (readonly [string, string])[]) => affectedFormulaCells(references, reverseGraph, wideRanges),
    });
}

function containsSourceCell(range: Pick<XlsxCellRangeReference,'start'|'end'>, cell: XlsxCellReference) {
    return !!cell && cell.row >= range.start.row && cell.row <= range.end.row
        && cell.column >= range.start.column && cell.column <= range.end.column;
}

export function formulaText(cell: Partial<XlsxCellReference> & {formula?: {kind:string; text?:string; role?:string; masterCell?:string; masterText?:string}}) {
    const formula = cell.formula;
    if (!formula) return;
    if (formula.kind === 'shared' && formula.role === 'follower' && formula.masterCell && formula.masterText !== undefined) {
        const master = parseXlsxCellReference(formula.masterCell);
        if (cell.row === undefined || cell.column === undefined) return;
        return translateXlsxFormulaA1References(formula.masterText, cell.row - master.row, cell.column - master.column);
    }
    if (formula.kind === 'dataTable')
        return formula.text || undefined;
    return formula.text;
}

// Track reads on the branch actually taken. A saved value is for display only.
// The caller must not consume it (even through a range, IFERROR or ISERROR).
function evaluateCell(key: string, context: CalculationContext): FormulaValue {
    const display = readCalculatedCell(key, context);
    const result = context.entityResults.get(key) ?? display;
    const reason = context.unavailableDetails.get(key);
    if (reason && context.pending) {
        context.pending.reason ??= { ...reason, dependency:key };
        return error(reason.code);
    }
    return result;
}

function unconditionalScalar(key: string, context: CalculationContext) {
    const binding = context.formulas.get(key);
    if (!binding?.ast || context.dynamicArrays.has(key) || context.legacyArrays.has(key)) return false;
    let safe = true;
    visitXlsxFormula(binding.ast, item => {
        safe &&= ['number','boolean','text','group','percent','reference','binary','unary'].includes(item.kind)
            && item.workbook === undefined;
        return safe;
    });
    return safe;
}

function readCalculatedCell(key: string, context: CalculationContext): FormulaValue {
    const iterationValue = context.iterationGuesses?.get(key);
    if (iterationValue) return iterationValue;
    const formula = context.formulas.get(key);
    if (!formula) {
        const owner = context.legacyArrayMembers.get(key);
        if (owner && context.state.get(owner) !== 'done') evaluateCell(owner, context);
        return context.storedValue(key) ?? blank();
    }
    if (context.state.get(key) === 'done')
        return context.results.get(key) ?? error('#CALC!');
    if (context.state.get(key) === 'visiting') {
        context.diagnostics.push(Object.freeze({ kind: 'circular-reference', cell: key }));
        return error('#NUM!');
    }
    if ((context.callDepth ?? 0) >= 16 && !context.iterationGuesses && !context.draining && context.graph) {
        const order = demandedPredecessors(key, context.graph, context.state,
            address => unconditionalScalar(address, context), context.signal);
        if (order.length) {
            const { pending: _pending, ...source } = context;
            const isolated = { ...source, draining:true, callDepth:0 };
            for (const address of order) readCalculatedCell(address, isolated);
            return context.results.get(key) ?? error('#CALC!');
        }
    }
    if ((context.callDepth ?? 0) >= 96) {
        context.diagnostics.push(Object.freeze({kind:'depth-limit',cell:key}));
        return error('#CALC!');
    }
    if (context.observe) {
        const ready=(context.graph.get(key) ?? []).every((predecessor)=>
            !context.formulas.has(predecessor) || context.state.get(predecessor)==='done');
        context.observe({stage:'claimed',key,ready});
    }
    context.state.set(key, 'visiting');

    let result: FormulaValue;
    const pending: Pending = {};
    // A fixed formula evaluates its operands as arrays even when a
    // reduction returns only one cell. Spill ownership stays independent.
    const local = { ...context, ownerKey:key, callDepth:(context.callDepth ?? 0)+1, pending, cell:formula.cell,
        arrayMode:context.dynamicArrays.has(key) || formula.cell.formula.kind==='array' };
    const displayBinding=formula.cell.displayImage;
    if (displayBinding?.picture && !displayBinding.derived) result = text(displayImageValue(displayBinding));
    else if (displayBinding?.issue==='mode' && formula.ast?.kind==='call' && formula.ast.arguments.length===2 && formula.ast.arguments[1]?.kind==='number') result = error('#VALUE!');
    else if (formula.error) result = formula.error;
    else if (!formula.ast) result = error('#VALUE!');
    else result = evaluateCellExpression(formula.ast, formula.item, local,
        formula.cell.formula.kind === 'normal' || formula.cell.formula.kind === 'shared');
    if (pending.volatile) result = context.storedValue(key) ?? blank();
    if (pending.reason) result = error(pending.reason.code);
    if (result.kind === 'lambda') result = evaluatedError('#CALC!');
    if (context.dynamicArrays.has(key) && !unavailableError(result)) result = stageDynamicSpill(key, formula, result, context);
    const members = context.legacyArrays.get(key);
    if (members && !unavailableError(result)) {
        for (const member of members) {
            const value = result.kind === 'array' ? result.rows[member.row]?.[member.column] ?? error('#N/A')
                : result.kind === 'error' ? result : error('#N/A');
            const normalized = value.kind === 'blank' ? number(0) : memberDisplay(value,member.key,context);
            context.results.set(member.key, normalized);
            context.arrayFollowers.set(member.key, { ...member, result: normalized });
        }
    }
    if (result.kind === 'array')
        result = result.rows[0]?.[0] ?? error('#CALC!');
    if (result.kind === 'sparse') result = result.first;
    if (result.kind === 'reference')
        result = evaluateCell(result.key, local);
    // A blank item in the anchor position has the same numeric result
    // as a blank follower. It is not an absent calculation cache.
    if (result.kind === 'blank' && (formula.ast?.kind === 'reference' || formula.ast?.kind === 'call' && formula.ast.name === 'FIELDVALUE' || context.dynamicArrays.has(key)))
        result = number(0);
    result=memberDisplay(result,key,context);
    if (result.kind === 'error' && result.code === '#NUM!' && context.state.get(key) === 'visiting') {
        context.results.set(key,result);
    }
    if (result.kind === 'error') context.hyperlinkTargets.delete(key);
    if (result.kind === 'error' && result.code === '#BLOCKED!') {
        context.diagnostics.push(Object.freeze({ kind: 'blocked', sheetId: formula.item.sheet.id, cell: formula.cell.reference, ...optionalField('formula', formula.text) }));
    }
    if (result.kind==='error' && unavailableError(result)) {
        const reason = { ...(pending.reason ?? {code:result.code}), source:pending.reason?.source ?? key };
        context.unavailableDetails.set(key,reason);
        context.unavailable.add(key);
        for (const member of context.dynamicArrays.get(key) ?? context.legacyArrays.get(key) ?? []) {
            context.unavailableDetails.set(member.key,{ ...reason, dependency:key });
            context.unavailable.add(member.key);
        }
        if (context.preserveUnavailable) {
            const cache = context.unavailableCache?.(key, formula.cell, reason) ?? formula.cell.content;
            result = contentValue(cache, context.sharedStrings, xlsxCalendarSystem(context.workbook));
            context.unavailableCubeInputs?.add(result);
        }
    }
    context.results.set(key, result);
    context.state.set(key, 'done');
    context.order.push(key);
    context.observe?.({stage:'evaluated',key});
    return result;
}

function unavailableError(value: FormulaValue):boolean {
    return value.kind === 'error' && !evaluatedErrors.has(value) && ['#NAME?', '#BLOCKED!', '#CALC!'].includes(value.code);
}

function stageDynamicSpill(anchor: string, formula: FormulaBinding, value: FormulaValue, context: CalculationContext) {
    const { row, column, reference } = formula.cell;
    const { item } = formula;
    const sheetId = item.sheet.id;
    const previous = context.dynamicArrays.get(anchor) ?? [];
    const rows = value.kind === 'array' ? value.rows : [[value]];
    const end = { row: row + rows.length - 1, column: column + (rows[0]?.length ?? 0) - 1 };
    const next = new Map<string,Follower>();
    let blocker: Blocker | undefined = end.row > MAX_XLSX_ROW || end.column > MAX_XLSX_COLUMN ? { kind: 'worksheet-boundary', cell:reference,
        edge:formatXlsxCellReference({row:Math.min(end.row,MAX_XLSX_ROW),column:Math.min(end.column,MAX_XLSX_COLUMN)}),
        overflowRows:Math.max(0,end.row-MAX_XLSX_ROW),overflowColumns:Math.max(0,end.column-MAX_XLSX_COLUMN) }
        : !rows[0]?.length ? { kind: 'empty-array' } : undefined;
    if (!blocker && (rows.length > 1 || itemAt(rows, 0).length > 1)) {
        const intersects = (range: XlsxCellRangeReference) => row <= range.end.row && end.row >= range.start.row
            && column <= range.end.column && end.column >= range.start.column;
        const obstacles = [...(item.model.mergedRanges ?? []).map(merge => ({ kind: 'merged-range', range: merge.reference, id: merge.id })),
            ...(item.model.tables ?? []).map((table) => ({ kind: 'table', range: table.range, id: table.id }))];
        for (const obstacle of obstacles) {
            const area = parseXlsxCellRangeReference(obstacle.range);
            if (!intersects(area)) continue;
            blocker = { ...obstacle, cell: area.startCell };
            break;
        }
        for (const [i,line] of rows.entries()) {
            if (blocker) break;
            for (const [j,item] of line.entries()) {
                if (!i && !j) continue;
                const target = formatXlsxCellReference({ row: row + i, column: column + j });
                const key = cellKey(sheetId, target);
                const owner = context.legacyArrayMembers.get(key);
                const existing = context.results.get(key);
                if (context.formulas.has(key)) blocker = { kind: 'formula-cell', cell: target };
                else if (owner && owner !== anchor) blocker = { kind: 'array-member', cell: target, owner: owner.slice(owner.lastIndexOf('!') + 1) };
                else if (!owner && existing && existing.kind !== 'blank') blocker = { kind: 'occupied-cell', cell: target };
                if (blocker) break;
                const result = item.kind === 'blank' ? number(0) : item;
                next.set(key, { sheetId, reference: target, key, row:i, column:j, result });
            }
        }
    }
    const blocked = Boolean(blocker);
    if (blocker?.cell) context.spillBlockers.set(anchor, [blocker.cell]);
    context.spillSources.set(anchor, Object.freeze({ sheetId, anchor: reference, rows: rows.length, columns: rows[0]?.length ?? 0,
        blocked, ...(blocker ? { blocker: Object.freeze(blocker) } : {}) }));
    if (blocked) next.clear();
    for (const member of previous) if (!next.has(member.key) && context.results.has(member.key)) {
        const result = blank();
        context.results.set(member.key,result);
        context.arrayFollowers.set(member.key,{...member,result});
    }
    const through = !blocked && next.size ? formatXlsxCellReference(end) : reference;
    const range = through === reference ? reference : reference + ':' + through;
    const membership=Object.freeze({kind:'dynamicArray',masterCell:reference,range});
    for (const [key,member] of next) {
        const result=memberDisplay(member.result,key,context);
        context.arrayFollowers.set(key,{...member,membership,result});
        context.legacyArrayMembers.set(key,anchor);
        context.results.set(key,result);
    }
    context.dynamicRanges.set(anchor,range);
    return blocked ? evaluatedError('#SPILL!') : value;
}

function readReferenceAreas(areas: ReferenceArea[], context: CalculationContext, cellOnly = false, sparseAggregate = false):FormulaValue {
    const read = (area: ReferenceArea, row: number, column: number) => evaluateCell(cellKey(area.sheetId, formatXlsxCellReference({ row, column })), context);
    const area = itemAt(areas, 0);
    if (cellOnly && areas.length === 1) return read(area, area.top, area.left);
    // Numeric aggregates ignore absent cells. Avoid allocating an array of
    // a million blanks, but retain the shape for array operations and any
    // cells which can be produced by dynamic or legacy array calculations.
    const sparse = sparseAggregate && !context.dynamicArrays.size && !context.legacyArrayMembers.size
        && xlsxAreaSize(area)>4096 && xlsxAreaSize(area)>(context.sheetById.get(area.sheetId)?.model.cells.length ?? 0)*2;
    if (!sparse && areas.length === 1 && xlsxAreaSize(area) <= MAX_DENSE_CELLS) {
        return array(Array.from({ length: area.bottom - area.top + 1 }, (_, row) =>
            Array.from({ length: area.right - area.left + 1 }, (_, column) => read(area, area.top + row, area.left + column))));
    }
    const values: FormulaValue[] = [];
    let capacity = 0;
    for (const bounds of areas) {
        capacity += xlsxAreaSize(bounds);
        for (const cell of context.sheetById.get(bounds.sheetId)?.model.cells ?? []) {
            if (xlsxAreaContains(bounds, cell.row, cell.column)) values.push(evaluateCell(cellKey(bounds.sheetId, cell.reference), context));
        }
    }
    return { kind: 'sparse', values, implicitBlanks: capacity - values.length, first: read(area, area.top, area.left) };
}

// Keep evaluated error objects intact. Turning a literal #NAME? into a
// new error from its code would mark a calculated value as unavailable.
function referenceResult(result: ReferenceResult) {
    return typeof result === 'string' ? error(result) : result;
}

function calculationReference(node: FormulaExpression, current: ReferenceSheet, context: CalculationContext, names?: Set<string>): Exclude<ReferenceResult,string> {
    const result = resolveXlsxReference(node, current, context.cell, context.referenceContext, names,
        (call, sheet, _cell, scopedNames) => {
            const nested = { ...context };
            if (call.kind === 'spill') return spillReference(call.operand, sheet, nested, scopedNames);
            if (call.name === 'ANCHORARRAY') return call.arguments.length === 1
                ? spillReference(itemAt(call.arguments, 0), sheet, nested, scopedNames) : '#VALUE!';
            return lookupReference(call, sheet, nested, scopedNames);
        });
    return referenceResult(result);
}

function spillReference(operand: FormulaExpression, current: ReferenceSheet, context: CalculationContext, names: Set<string>) {
    const areas = calculationReference(operand, current, context, names);
    if (areas?.kind === 'error') return areas;
    if (areas?.length !== 1 || xlsxAreaSize(itemAt(areas, 0)) !== 1) return '#REF!';
    const area = itemAt(areas, 0);
    const key = cellKey(area.sheetId, formatXlsxCellReference({ row: area.top, column: area.left }));
    const anchor = context.formulas.get(key)?.cell.formula;
    if (anchor?.kind !== 'dynamicArray' && !context.dynamicArrays.has(key)) return '#REF!';
    const result = evaluateCell(key, context);
    if (result.kind === 'error') return result.code === '#SPILL!' ? '#REF!' : result;
    const range = context.dynamicRanges.get(key) ?? (anchor && 'range' in anchor ? anchor.range : undefined);
    if (!range) return '#REF!';
    const { start, end } = typeof range === 'string' ? parseXlsxCellRangeReference(range) : range;
    if (start.row !== area.top || start.column !== area.left) return '#REF!';
    return [{ ...area, bottom: end.row, right: end.column }];
}

function evaluateCellExpression(ast: FormulaExpression, current: ReferenceSheet, context: CalculationContext, asCell: boolean) {
    const operands = asCell ? scalarFormulaContext(ast).ranges : undefined;
    return evaluateAst(ast, current, { ...context, scalarRanges: operands });
}

function implicitIntersection(operand: FormulaExpression, current: ReferenceSheet, context: CalculationContext): FormulaValue {
    const areas = calculationReference(operand, current, context);
    if (areas?.kind === 'error') return areas;
    if (!areas?.length) return scalar(evaluateAst(operand, current, context));
    if (areas.length !== 1) return error('#VALUE!');
    const area = itemAt(areas, 0);
    const row = area.top === area.bottom ? area.top : context.cell?.row;
    const column = area.left === area.right ? area.left : context.cell?.column;
    if (row===undefined || column===undefined || !xlsxAreaContains(area, row, column)) return error('#VALUE!');
    return evaluateCell(cellKey(area.sheetId, formatXlsxCellReference({ row, column })), context);
}

function evaluateAst(ast: FormulaExpression,current: ReferenceSheet,context: CalculationContext): FormulaValue {
    const value = traceAst(ast,current,context);
    if (value.kind==='error' && context.pending && (ast.kind === 'call' || ast.kind === 'name') && unavailableError(value)) {
        const reason = context.pending.reason;
        if (!reason || /^_xleta\./iu.test(reason.name ?? '')) context.pending.reason = {code:value.code, name:ast.name};
    }
    return value;
}

function traceAst(ast: FormulaExpression,current: ReferenceSheet,context: CalculationContext): FormulaValue {
    const capture=context.formulaTrace;
    if (!capture || capture.sheetId!==current?.sheet.id || capture.reference!==context.cell?.reference) {
        return evaluateAstNode(ast,current,context);
    }
    const depth=context.traceDepth ?? 0;
    const result=evaluateAstNode(ast,current,{...context,traceDepth:depth+1});
    if (capture.steps.length < 384) {
        const value=result;
        const display=value.kind==='array' ? String(value.rows.length)+' × '+String(value.rows[0]?.length ?? 0)
            : value.kind==='lambda' ? 'LAMBDA'
            : value.kind==='boolean' ? (value.value?'TRUE':'FALSE') : String(value.value ?? value.code ?? '');
        let expression: string;
        try { expression=serializeXlsxFormula(ast) }
        catch { expression=ast.kind }
        capture.steps.push({ depth, expression, result:display, kind:value.kind });
    } else capture.limit=true;
    return result;
}

function evaluateAstNode(ast: FormulaExpression, current: ReferenceSheet, context: CalculationContext): FormulaValue {
    if (context.scalarRanges?.has(ast)) {
        const value = implicitIntersection(ast, current, { ...context, scalarRanges: undefined });
        return value.kind === 'blank' ? number(0) : value;
    }
    if (ast.kind === 'number') return number(ast.value);
    if (ast.kind === 'text' || ast.kind === 'cubeMember') return text(ast.value);
    if (ast.kind === 'boolean') return boolean(ast.value);
    if (ast.kind === 'error') return evaluatedError(ast.code);
    if (ast.kind === 'missing') return blank();
    if (ast.kind === 'group') return evaluateAst(ast.expression, current, context);
    if (ast.kind === 'array') return array(ast.rows.map(row => row.map(value => evaluateAst(value, current, context))));
    if (['reference', 'axisRange', 'range', 'structured', 'union', 'intersection', 'name', 'spill'].includes(ast.kind)) {
        if (ast.kind === 'name' && ast.workbook === undefined) return evaluateName(ast, current, context);
        const source = context.linkedSource;
        if (source && ast.kind==='reference' && ast.workbook===source.index && ast.sheet) {
            const sheet=source.worksheets.get(ast.sheet.toLocaleLowerCase('und'));
            if (sheet) {
                const cell=cellAt(sheet.cells,parseXlsxCellReference(canonicalCell(ast.reference)));
                if (!cell) return number(0);
                if (cell.content) return contentValue(cell.content,source.sharedStrings,xlsxCalendarSystem(context.workbook));
            }
        }
        const areas = calculationReference(ast, current, context);
        if (areas?.kind === 'error') return areas;
        if (!areas?.length) return error('#CALC!');
        return readReferenceAreas(areas, context, ast.kind === 'reference',context.sparseOperand===ast);
    }
    if (ast.kind === 'percent' || ast.kind === 'unary') {
        if (ast.kind === 'unary' && ast.operator === '@') return implicitIntersection(ast.operand, current, context);
        const operand = evaluateAst(ast.operand, current, context);
        const apply = (value: FormulaValue) => value.kind === 'error' ? value : numericResult(value,
            (n: number) => ast.kind === 'percent' ? n / 100 : ast.operator === '-' ? -n : n);
        if (context.arrayMode && operand.kind === 'array') return array(operand.rows.map((row) => row.map(apply)));
        return apply(scalar(operand));
    }
    if (ast.kind === 'binary')
        return evaluateBinary(ast, current, context);
    if (ast.kind === 'invoke') return invokeLambda(evaluateAst(ast.callee,current,context),
        ast.arguments.map((argument: FormulaExpression) => argument.kind==='missing'?{...blank(),omitted:true}:evaluateAst(argument,current,context)),context);
    if (ast.kind === 'call') return evaluateCall(ast, current, context);
    return error('#CALC!');
}

function evaluateBinary(ast: Extract<FormulaExpression, { kind: 'binary' }>, current: ReferenceSheet, context: CalculationContext): FormulaValue {
    const first = evaluateAst(ast.left, current, context);
    if (first.kind === 'error') return first;
    const second = evaluateAst(ast.right, current, context);
    if (context.arrayMode && (first.kind === 'array' || second.kind === 'array')) {
        const left = valueRows(first);
        const right = valueRows(second);
        const width = Math.max(itemAt(left, 0).length,itemAt(right, 0).length);
        const height = Math.max(left.length,right.length);
        if (width * height > MAX_DENSE_CELLS) return evaluatedError('#SPILL!');
        const at = (matrix: readonly (readonly FormulaValue[])[],row: number,column: number) => matrix[matrix.length === 1 ? 0 : row]?.[itemAt(matrix, 0).length === 1 ? 0 : column] ?? error('#N/A');
        return array(Array.from({length:height},(_,row) => Array.from({length:width},(_,column) =>
            evaluateBinaryValues(ast.operator,at(left,row,column),at(right,row,column)))));
    }
    return evaluateBinaryValues(ast.operator,scalar(first),scalar(second));
}

function evaluateBinaryValues(operator: string, left: FormulaValue, right: FormulaValue) {
    if (left.kind === 'error') return left;
    if (right.kind === 'error') return right;
    if (left.kind === 'entity' || right.kind === 'entity') return error('#VALUE!');
    if (operator === '&') return text(toText(left) + toText(right));
    if (['=', '<>', '<', '<=', '>', '>='].includes(operator)) {
        const comparison = compareValues(left, right);
        return boolean(matchesComparison(operator, comparison));
    }
    const leftNumber = toNumber(left);
    const rightNumber = toNumber(right);
    if (leftNumber === undefined || rightNumber === undefined) return error('#VALUE!');
    if (operator === '/' && rightNumber === 0) return error('#DIV/0!');
    const value = operator === '+' ? leftNumber + rightNumber : operator === '-' ? leftNumber - rightNumber
        : operator === '*' ? leftNumber * rightNumber : operator === '/' ? leftNumber / rightNumber
            : Math.pow(leftNumber, rightNumber);
    return Number.isFinite(value) ? number(value) : error('#NUM!');
}

function containsUnavailableCubeInput(value: FormulaValue, unavailable: WeakSet<FormulaValue>):boolean {
    if (unavailable.has(value)) return true;
    if (value.kind === 'array') return value.rows.some((row) => row.some((item) => containsUnavailableCubeInput(item, unavailable)));
    return value.kind === 'sparse' && value.values.some((item) => containsUnavailableCubeInput(item, unavailable));
}

function readFormulaProperty({name,arguments:args}: FormulaCall,current: ReferenceSheet,context: CalculationContext) {
    if(args.length>1)return error('#VALUE!');
    const sheets=context.workbook.sheets;
    if(name==='ISOMITTED'){
        if(!args.length)return error('#VALUE!');
        return boolean(formulaArgument(args, 0).kind==='missing'||evaluateAst(formulaArgument(args, 0),current,context).omitted===true);
    }
    if(name==='SHEETS'&&!args.length)return number(sheets.length);
    if(name==='SHEET'&&!args.length)return number(sheets.findIndex((s)=>s.id===current.sheet.id)+1);
    if(!args.length)return error('#VALUE!');
    const areas=calculationReference(formulaArgument(args, 0),current,context);
    if(name==='SHEET' && !isList(areas)){
        const arg=scalar(evaluateAst(formulaArgument(args, 0),current,context));
        if(arg.kind==='error')return arg;
        const index=sheets.findIndex((s)=>s.name.toLowerCase()===toText(arg).toLowerCase());
        return index<0 ? error('#N/A') : number(index+1);
    }
    if(areas?.kind==='error')return areas;
    if(!areas?.length)return error(name==='SHEETS'?'#REF!':'#VALUE!');
    if(name==='SHEETS')return number(new Set(areas.map((a)=>a.sheetId)).size);
    const {sheetId,top,left}=itemAt(areas, 0);
    if(name==='SHEET')return number(sheets.findIndex((s)=>s.id===sheetId)+1);
    const sheet=context.sheetById.get(sheetId)?.model;
    if(!sheet)return error('#REF!');
    const cell=cellAt(sheet.cells,{row:top,column:left});
    if (name==='ISFORMULA') return boolean(!!cell?.formula);
    // Fixed-array members display their master's expression. A dynamic
    // spill follower has no expression. Respect protection at both cells.
    const address = formatXlsxCellReference({ row: top, column: left });
    const anchor = context.legacyArrayMembers?.get(cellKey(sheetId,address));
    const owner = anchor && context.legacyArrays?.has(anchor) ? context.formulas.get(anchor)?.cell : cell;
    if (!owner?.formula || sheet.protection?.sheet && [address,owner.reference].some(ref =>
        sheet.cellPresentations?.get(ref)?.resolvedStyle?.protection?.hidden)) return error('#N/A');
    const source = formulaText(owner);
    if (!source) return error('#N/A');
    const visible = cellFormulaBar(source,owner.formula.kind);
    if (visible.length - 1 > 8192) return error('#N/A');
    return text(owner.formula.kind==='array' ? '{'+visible+'}' : visible);
}

function createFormulaArray({name,arguments:args}: FormulaCall,current: ReferenceSheet,context: CalculationContext) {
    const random=name==='RANDARRAY', unit=name==='MUNIT';
    if(random?args.length>5:args.length!==(unit?1:3))return error('#VALUE!');
    const params=args.slice(0,random?5:unit?1:2).map((a: FormulaExpression)=>a.kind==='missing'?undefined:scalar(evaluateAst(a,current,context)));
    const issue=params.find((v)=>v?.kind==='error');
    if(issue)return issue;
    const numeric=(index: number,fallback: number)=>params[index]===undefined?fallback:toNumber(params[index])??NaN;
    const rows=Math.trunc(numeric(0,random?1:NaN)), columns=unit?rows:Math.trunc(numeric(1,random?1:NaN));
    if(!(rows>=1&&columns>=1))return error('#VALUE!');
    if(rows*columns>MAX_DENSE_CELLS)return error('#SPILL!');
    const min=numeric(2,0),max=numeric(3,1),whole=params[4]?toBoolean(params[4]):false;
    if(random&&(!(min<=max)||whole&&Math.ceil(min)>Math.floor(max)))return error('#VALUE!');
    const closure=random||unit ? undefined:evaluateAst(formulaArgument(args, 2),current,context);
    if(closure && (closure.kind!=='lambda'||closure.params.length!==2))return error('#VALUE!');
    const out: FormulaValue[][]=[];
    for(let r=0;r<rows;r++){
        context.signal?.throwIfAborted();
        const row: FormulaValue[]=[];
        for(let c=0;c<columns;c++){
            if(unit) row.push(number(Number(r===c)));
            else if(random){
                if(min===max)row.push(number(min));
                else if(whole)row.push(randomBetween(min,max,context));
                else {
                    const sample=randomNumber(context);
                    row.push(sample.kind==='error'?sample:finiteNumber(Number.isFinite(max-min)
                        ? min+sample.value*(max-min) : (1-sample.value)*min+sample.value*max));
                }
            }else{
                if (!closure) return error('#VALUE!');
                const value=invokeLambda(closure,[number(r+1),number(c+1)],context);
                if(['array','sparse','lambda'].includes(value.kind))return evaluatedError('#CALC!');
                row.push(value);
            }
        }
        out.push(row);
    }
    return array(out);
}

const seriesNames=new Set(['FORECAST.ETS','FORECAST.ETS.CONFINT','FORECAST.ETS.STAT','FORECAST.ETS.SEASONALITY']);
function recordSolver(current: ReferenceSheet,context: CalculationContext,details: SolverReport) {
    if(context.solverReports?.size<65536 && context.cell?.reference)
        context.solverReports.set(cellKey(current.sheet.id,context.cell.reference),Object.freeze(details));
}
function calculateSeries(ast: FormulaCall,current: ReferenceSheet,context: CalculationContext) {
    const stat=ast.name==='FORECAST.ETS.STAT', period=ast.name==='FORECAST.ETS.SEASONALITY';
    const interval=ast.name==='FORECAST.ETS.CONFINT';
    const {minimumArguments,maximumArguments}=xlsxFunctionSignature(ast.name);
    if(ast.arguments.length<minimumArguments||ast.arguments.length>maximumArguments)return error('#VALUE!');
    const args=ast.arguments.map((a)=>evaluateAst(a,current,{...context,arrayMode:true}));
    const failure=flatten(args).find(v=>v.kind==='error');
    if(failure)return failure;
    const arg=(i: number,d=NaN)=>!args[i]||formulaArgument(ast.arguments, i).kind==='missing'?d:toNumber(scalar(args[i]))??NaN;
    const data=stat||period?0:1, options=period?2:interval?4:3;
    const vector=(i: number)=>flatten([itemAt(args, i)]).map(v=>v.kind==='number'?v.value:NaN);
    const times=vector(data+1), values=vector(data);
    if(times.some(Number.isNaN)||values.some(Number.isNaN))return error('#VALUE!');
    if(stat&&!(arg(2)>=1&&arg(2)<=8))return error('#NUM!');
    const report={};
    const result=forecastSeries(omitUndefined({times,values,report,dateSystem:xlsxCalendarSystem(context.workbook),target:stat||period?undefined:arg(0),
        metric:period?0:stat?arg(2):undefined,level:interval?arg(3,0.95):undefined,
        period:period?1:arg(options,1),fill:arg(options+(period?0:1),1),
        aggregation:arg(options+(period?1:2),1),signal:context.signal,cache:context.forecastCache}));
    recordSolver(current,context,{name:ast.name,model:'additive-ETS-v2',status:typeof result==='number'?'computed':result,
      ...report});
    return typeof result==='number'?finiteNumber(result):error(result);
}

function localFormula(ast: FormulaCall,current: ReferenceSheet,context: CalculationContext): FormulaValue {
    const groupIndex=ast.name==='GROUPBY'?2:ast.name==='PIVOTBY'?3:-1;
    const args=ast.arguments.map((node: FormulaExpression,i: number)=>node.kind==='missing' || i===groupIndex ||
        ast.name==='SHEETSNAME' && !i ? undefined : evaluateAst(node,current,{...context,arrayMode:true}));
    let sheetNames: string[] | undefined,aggregate: ((rows:FormulaValue[][], total?:FormulaValue[][])=>FormulaValue) | undefined,relativeAggregate=false;
    if (ast.name==='SHEETSNAME') {
        const reference=ast.arguments[0];
        const ids=!reference || reference.kind==='missing' ? undefined : calculationReference(reference,current,context);
        if (ids!==undefined && !isList(ids) || reference && reference.kind!=='missing' && !ids) return error('#VALUE!');
        sheetNames=context.workbook.sheets.filter((sheet)=>!ids || ids.some(area=>area.sheetId===sheet.id)).map((sheet)=>sheet.name);
    }
    const operand=ast.arguments[groupIndex];
    if (operand) {
        const id=operand.kind==='name'?operand.name.toUpperCase().replace(/^_XLETA\./u,''):'';
        if (aggregateFunctions.has(id)) aggregate=(rows: FormulaValue[][])=>evaluateAggregate(id,[operand],[array(rows)]);
        else if (id==='COUNTA') aggregate=(rows: FormulaValue[][])=>number(rows.filter(([v])=>v?.kind!=='blank').length);
        else if (id==='PERCENTOF') {
            relativeAggregate=true;
            const totals=new WeakMap<FormulaValue[][],number>();
            const sum=(rows: FormulaValue[][])=>sumNumbers(rows.flatMap(([v])=>v?.kind==='number'?[v.value]:[]));
            aggregate=(rows: FormulaValue[][],total:FormulaValue[][]=[])=>{
                const denominator=totals.get(total) ?? sum(total);
                totals.set(total,denominator);
                if (denominator===0) return error('#DIV/0!');
                return Number.isFinite(denominator)?finiteNumber(sum(rows)/denominator):error('#NUM!');
            };
        } else {
            const closure=evaluateAst(operand,current,context);
            if (closure.kind!=='lambda' || ![1,2].includes(closure.params.length)) return error('#VALUE!');
            relativeAggregate=closure.params.length===2;
            aggregate=(rows: FormulaValue[][],total:FormulaValue[][]=[])=>scalar(invokeLambda(closure,relativeAggregate?[array(rows),array(total)]:[array(rows)],context));
        }
    }
    return localCall(ast.name,args,omitUndefined({scalar,toNumber,toText,toBoolean,number,text,boolean,array,error:evaluatedError,
        maximumCells:MAX_DENSE_CELLS,compare:compareValues,sheetNames,aggregate,relativeAggregate,documentPath:context.formulaEnvironment?.documentPath}));
}

// ECMA-376-1 §§18.17.7.9,147,233,246. Direct logical arguments and
// referenced text have different conversion rules. Never use string truthiness.
function logicalOperand(value: FormulaValue) {
    if (value.kind === 'error' || value.kind === 'boolean') return value;
    if (value.kind === 'blank' || value.kind === 'number') return boolean(toBoolean(value));
    if (value.kind === 'text' && /^(true|false)$/iu.test(value.value)) return boolean(value.value.toUpperCase() === 'TRUE');
    return error('#VALUE!');
}

function evaluateLogical({name, arguments:args}: FormulaCall, current: ReferenceSheet, context: CalculationContext): FormulaValue {
    if (name === 'NOT') {
        if (args.length !== 1) return error('#VALUE!');
        const negate = (value: FormulaValue) => {
            const test = logicalOperand(value);
            return test.kind === 'error' ? test : boolean(!test.value);
        };
        const value = evaluateAst(formulaArgument(args, 0), current, context);
        return value.kind === 'array' ? array(value.rows.map((row) => row.map(negate))) : negate(scalar(value));
    }
    if (!args.length || args.length > 255) return error('#VALUE!');
    // Evaluate every argument, including those after a decisive TRUE or FALSE.
    const operands = args.map((node) => evaluateAst(node, current, context));
    let count = 0, matches = 0;
    for (const [index, operand] of operands.entries()) {
        let node = formulaArgument(args, index);
        while (node.kind === 'group') node = node.expression;
        const skipText = operand.kind === 'array' || operand.kind === 'sparse'
            || ['reference','range','axisRange','structured','spill','union','intersection'].includes(node.kind)
            || node.kind === 'call' && ['INDIRECT','INDEX','OFFSET'].includes(node.name)
            || node.kind === 'name' && isList(calculationReference(node,current,context));
        for (const item of flatten([operand])) {
            if (skipText && (item.kind === 'blank' || item.kind === 'text')) continue;
            const test = logicalOperand(item);
            if (test.kind === 'error') return test;
            count++;
            if (test.value) matches++;
        }
    }
    if (!count) return error('#VALUE!');
    return boolean(name === 'AND' ? matches === count : name === 'OR' ? matches > 0 : matches % 2 === 1);
}

// Lazily memoize evaluated operands, including array results. Each cell
// decides independently which branch to use, without touching dead branches.
function evaluateDecision({name, arguments:args}: FormulaCall, current: ReferenceSheet, context: CalculationContext) {
    const count = args.length;
    if (name === 'IF' ? count < 2 || count > 3 : name === 'IFS' ? count < 2 || count > 254 || count % 2
        : count < 3 || count > 254) return error('#VALUE!');
    const cache = new Map<number,FormulaValue>();
    let height = 1, width = 1, matrix = false;
    const at = (index: number, row: number, col: number) => {
        if (!cache.has(index)) {
            const value = evaluateAst(formulaArgument(args, index), current, context);
            if (value.kind === 'array') {
                matrix = true;
                height = Math.max(height, value.rows.length);
                width = Math.max(width, value.rows[0]?.length ?? 0);
            }
            cache.set(index, value);
        }
        const value = cache.get(index);
        if (!value) return error('#N/A');
        if (value.kind !== 'array') return scalar(value);
        const line = value.rows[value.rows.length === 1 ? 0 : row];
        return line?.[line.length === 1 ? 0 : col] ?? error('#N/A');
    };
    const choose = (row: number,col: number) => {
        if (name === 'IF') {
            const test = logicalOperand(at(0,row,col));
            if (test.kind === 'error') return test;
            if (!test.value && count === 2) return boolean(false);
            return lookupResult(at(test.value ? 1 : 2,row,col));
        }
        if (name === 'IFS') {
            for (let i = 0; i < count; i += 2) {
                const test = logicalOperand(at(i,row,col));
                if (test.kind === 'error') return test;
                if (test.value) return lookupResult(at(i+1,row,col));
            }
            return error('#N/A');
        }
        const subject = lookupResult(at(0,row,col));
        if (subject.kind === 'error') return subject;
        for (let i = 1; i + 1 < count; i += 2) {
            const candidate = lookupResult(at(i,row,col));
            if (candidate.kind === 'error') return candidate;
            if (candidate.kind === subject.kind && compareLookupValue(candidate,subject) === 0)
                return lookupResult(at(i+1,row,col));
        }
        return count % 2 === 0 ? lookupResult(at(count-1,row,col)) : error('#N/A');
    };
    const first = choose(0,0);
    if (!matrix) return first;
    const result: FormulaValue[][] = [];
    // A later condition may introduce a wider branch. Fill any newly
    // exposed columns of earlier rows in a second pass.
    let complete = 0;
    while (complete < width) {
        const through = width;
        for (let i = 0; i < height; i++) {
            if (height * width > MAX_DENSE_CELLS) return error('#CALC!');
            const row = result[i] ??= [];
            while (row.length < through) row.push(i === 0 && !row.length ? first : choose(i,row.length));
        }
        complete = through;
    }
    return array(result);
}

// Keep rich values in the calculation graph. Only the display scalar is
// eligible for the cell cache, including follower cells of a spilled result.
function memberDisplay(value: FormulaValue,key: string,context: CalculationContext) {
    if (value.kind!=='entity' && !value.fields && value.iconIndex===undefined) return value;
    context.entityResults.set(key,value);
    if (value.kind==='entity') return text(value.value);
    const {fields,fieldNames,iconIndex,...display}=value;
    return display;
}

const memberApi={text,boolean,error:evaluatedError,toText,toNumber,array,withPreferredFormat,maximumCells:MAX_DENSE_CELLS};

function evaluateMember(ast: FormulaCall,current: ReferenceSheet,context: CalculationContext): FormulaValue {
    const [source,...inputs]=ast.arguments;
    if (!source) return evaluatedError('#VALUE!');
    let target=evaluateAst(source,current,context);
    // Imported typed data may expose only keys explicitly marked visible
    // by the producer. Do not infer permission from a label or cache.
    if(source.kind==='reference' && !target.fields && target.kind!=='error') {
        const areas=calculationReference(source,current,context);
        if (isList(areas) && areas.length===1) {
            const area=itemAt(areas, 0), model: CalculationSheet | undefined=context.sheetById.get(area.sheetId)?.model;
            const cell=model && cellAt(model.cells,{row:area.top,column:area.left});
            const rich=cell?.metadata?.richValue;
            if (rich && !cell.formula) {
                const fields=new Map<string,FormulaValue>(),fieldNames=new Map<string,string>();
                for (const item of rich.entries) {
                    if (item.key.startsWith('_') || item.visibility.excludeFromFile || !item.visibility.showInDotNotation) continue;
                    const name=item.key.toLowerCase(),v=item.value;
                    fields.set(name,typeof v==='string'?text(v):typeof v==='number'?number(v):
                        typeof v==='boolean'?boolean(v):v?.kind==='error'?error(v.code):error('#FIELD!'));
                    fieldNames.set(name,item.key);
                }
                target={kind:'entity',value:toText(target),linked:true,fields,fieldNames};
            }
        }
    }
    const args=inputs.map((node)=>evaluateAst(node,current,context));
    return entityMember(ast.name,target,args,memberApi);
}

function evaluateEntity(args: readonly FormulaExpression[],current: ReferenceSheet,context: CalculationContext): FormulaValue {
    if (args.length<3 || args.length>253 || args.length%2===0) return error('#VALUE!');
    const label=scalar(evaluateAst(formulaArgument(args, 0),current,context));
    return localEntity(label,args.slice(1).map(node=>evaluateAst(node,current,context)),memberApi);
}

function euroFormula(args: readonly FormulaExpression[],current: ReferenceSheet,context: CalculationContext): FormulaValue {
    if (args.length<3 || args.length>5 || ['array','dynamicArray'].includes(context.cell?.formula?.kind ?? '')) return error('#VALUE!');
    const values=args.map(node=>lookupArgument(node,current,context));
    const issue=values.find((v)=>v?.kind==='error');
    if (issue) return issue;
    const [value,source,target,option,places]=values;
    if (!value || source?.kind!=='text' || target?.kind!=='text') return error('#VALUE!');
    const full=option ? logicalOperand(option) : boolean(false);
    if (full.kind==='error') return full;
    const result=convertEuro(toNumber(value),source.value,target.value,full.value,places?toNumber(places)??NaN:undefined);
    return typeof result==='number'?number(result):error(result);
}

// Validate local operands but never make an external request. A valid IMAGE
// stays unavailable, leaving an imported cache displayable and non-executable.
function evaluateOfflineImage(args: readonly FormulaExpression[],current: ReferenceSheet,context: CalculationContext) {
    if (!args.length || args.length > 5) return error('#VALUE!');
    const values = args.map(node => lookupArgument(node,current,context));
    const issue = values.find(value => value?.kind === 'error');
    if (issue) return issue;
    const [source,alt,sizing,...dimensions] = values;
    if (source?.kind !== 'text' || !/^https:\/\/[^/\s]+\//iu.test(source.value)
        || alt && !['text','blank'].includes(alt.kind)) return error('#VALUE!');
    const mode = sizing ? toNumber(sizing) : 0;
    const sizes = dimensions.filter(item => item !== undefined && item.kind !== 'blank');
    if (mode===undefined || ![0,1,2,3].includes(mode) || (mode === 3 ? !sizes.length || sizes.some(item => !((toNumber(item)??NaN) >= 1)) : sizes.length))
        return error('#VALUE!');
    return error('#BLOCKED!');
}

function evaluateCall(ast: FormulaCall, current: ReferenceSheet, context: CalculationContext): FormulaValue {
    if (ast.member) return evaluateMember(ast,current,context);
    const decision=context.trialRules?.call?.(ast);
    if(decision==='unknown-name')return evaluatedError('#NAME?');
    if(decision==='domain-error')return evaluatedError('#NUM!');
    if(decision==='array-value-error')return evaluatedError('#VALUE!');
    if (decision === 'endpoint') {
        const first = ast.arguments[0];
        return first?.kind === 'number' ? number(first.value) : evaluatedError('#VALUE!');
    }
    if (!decision && context.trialRules?.functions?.(ast.name)==='unrecognized') return error('#NAME?');
    if (ast.name==='EUROCONVERT') return euroFormula(ast.arguments,current,context);
    if (ast.name==='LONGTEXT') {
        // MS-XLSX §2.2.2 describes its argument production only.
        const args=ast.arguments;
        const valid=args.length>=2 && args.length<=17 && args.every((node)=>node.kind==='text' && !node.guid);
        recordSolver(current,context,{name:ast.name,status:'preserved',reason:valid?'syntax-only':'invalid-literals',
            ...(valid && {characters:args.reduce((n,node)=>n+(node.kind==='text'?node.value.length:0),0)})});
        return error('#NAME?');
    }
    if (localFunctions.has(ast.name)) return localFormula(ast,current,context);
    if (seriesNames.has(ast.name))return calculateSeries(ast,current,context);
    if (ast.name==='ENTITY') return evaluateEntity(ast.arguments,current,context);
    if (ast.name==='IMAGE') return evaluateOfflineImage(ast.arguments,current,context);
    if (ast.name==='FIELDVALUE'){
        const fieldResult=(result: FormulaValue,reason: string)=>{
            recordSolver(current,context,{name:ast.name,status:result.kind==='error'?result.code:result.kind,reason});
            return result;
        };
        if(ast.arguments.length!==2)return fieldResult(error('#VALUE!'),'arity');
        const field=scalar(evaluateAst(formulaArgument(ast.arguments, 1),current,context));
        if(field.kind==='error')return fieldResult(field,'field-argument');
        const requested=toText(field);
        const key=requested.toLowerCase();
        const missingField=()=>{
            const result=error('#FIELD!');
            context.fieldErrors.set(result,{...optionalField('owner', context.ownerKey),field:requested});
            return result;
        };
        const areas=calculationReference(formulaArgument(ast.arguments, 0),current,context);
        if(areas?.kind==='error')return fieldResult(areas,'invalid-reference');
        if(areas && areas.length!==1)return fieldResult(missingField(),'not-one-reference');
        const area=areas?.[0];
        const model: CalculationSheet | undefined=area && context.sheetById.get(area.sheetId)?.model;
        if(area && !model)return fieldResult(error('#REF!'),'missing-sheet');
        const cell=area && model && cellAt(model.cells,{row:area.top,column:area.left});
        if(!area || cell?.formula) {
            const entity=area && cell ? evaluateCell(cellKey(area.sheetId,cell.reference),context)
                : evaluateAst(formulaArgument(ast.arguments, 0),current,context);
            if (entity.fields) return fieldResult(entity.fields.get(key) ?? missingField(),'local-entity');
            if (entity.kind==='error' && !cell?.metadata?.richValue) return fieldResult(entity,'value-argument');
            if (!area) return fieldResult(missingField(),'not-one-reference');
        }
        const item=cell?.metadata?.richValue?.entries.find((e)=>e.key.toLowerCase()===key &&
            !e.key.startsWith('_') && !e.visibility.excludeFromFile && e.visibility.showInDotNotation);
        if(!item)return fieldResult(missingField(),cell?.metadata?.richValue?'no-visible-field':
            cell?.valueMetadataIndex!=null?'unresolved-metadata':'not-rich');
        const value=item.value;
        return fieldResult(typeof value==='string'?text(value):typeof value==='number'?number(value):
            typeof value==='boolean'?boolean(value):value?.kind==='error'?error(value.code):missingField(),'visible-field');
    }
    if (ast.name==='FILTERXML'){
        if(ast.arguments.length!==2)return error('#VALUE!');
        const args=ast.arguments.map((a)=>scalar(evaluateAst(a,current,context)));
        const issue=args.find((a)=>a.kind==='error');
        if(issue)return issue;
        const report={};
        const output=localXmlValues(toText(itemAt(args, 0)),toText(itemAt(args, 1)),report);
        recordSolver(current,context,{name:ast.name,status:output?'computed':'#VALUE!',...report});
        if(!output)return error('#VALUE!');
        const elements=output.map(v=>/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$/u.test(v)&&Number.isFinite(Number(v))?number(+v):text(v));
        return elements.length===1?itemAt(elements, 0):array(elements.map(v=>[v]));
    }
    if ((ast.name === 'NOW' || ast.name === 'TODAY' || ast.name === 'RAND') && ast.arguments.length) return error('#VALUE!');
    if (context.previewing && ['NOW','TODAY','RAND','RANDBETWEEN','RANDARRAY','RTD'].includes(ast.name)) {
        if (context.pending) context.pending.reason ??= {code:'#BLOCKED!', name:ast.name, volatile:true};
        return error('#BLOCKED!');
    }
    // Reading a workbook or a wizard argument must not resample time or randomness.
    // Still walk the other operands so unsupported dependencies remain visible.
    if (context.snapshot && ['NOW','TODAY','RAND','RANDBETWEEN','RANDARRAY'].includes(ast.name)) {
        for (const operand of ast.arguments) evaluateAst(operand,current,context);
        if (context.pending) context.pending.volatile = true;
        return number(0);
    }
    if (['SHEET','SHEETS','ISFORMULA','FORMULATEXT','ISOMITTED'].includes(ast.name))
        return readFormulaProperty(ast,current,context);
    if (['MAKEARRAY','MUNIT','RANDARRAY'].includes(ast.name))return createFormulaArray(ast,current,context);
    if (ast.name === 'LET') return evaluateLet(ast.arguments,current,context);
    if (ast.name === 'LAMBDA') return createLambda(ast.arguments,current,context);
    if (ast.name === 'REDUCE' || ast.name === 'SCAN') {
        if (ast.arguments.length !== 3) return evaluatedError('#VALUE!');
        const [start,source,lambda] = ast.arguments;
        if (!start || !source || !lambda) return evaluatedError('#VALUE!');
        let last = start.kind === 'missing' ? undefined : evaluateAst(start,current,context);
        const input = evaluateAst(source,current,{...context,arrayMode:true});
        if (input.kind === 'sparse') return evaluatedError('#CALC!');
        const closure = evaluateAst(lambda,current,context);
        if (closure.kind !== 'lambda' || closure.params.length !== 2) return evaluatedError('#VALUE!');
        const accumulate = (value: FormulaValue) => {
            last = last === undefined ? value : invokeLambda(closure,[last,value],context);
            return last.kind === 'array' ? evaluatedError('#CALC!') : last;
        };
        if (ast.name === 'SCAN') return array(valueRows(input).map(row=>row.map(accumulate)));
        for (const row of valueRows(input)) for (const value of row) accumulate(value);
        return last ?? evaluatedError('#CALC!');
    }
    if (['MAP','BYROW','BYCOL'].includes(ast.name)) return evaluateLambdaArray(ast,current,context);
    const local = context.lexical?.get(lexicalXlsxName(ast.name));
    if (local) return invokeLambda(local,ast.arguments.map((argument: FormulaExpression) => argument.kind==='missing'?{...blank(),omitted:true}:evaluateAst(argument,current,context)),context);
    if (ast.name === 'FORMATNUMBER') {
        if (!ast.arguments.length || ast.arguments.length > 2 || formulaArgument(ast.arguments, 0).kind === 'missing') return error('#VALUE!');
        const [value, format] = ast.arguments;
        if (!value) return error('#VALUE!');
        const input = evaluateAst(value,current,{...context,arrayMode:true});
        const fmt = format && format.kind !== 'missing' ? evaluateAst(format,current,{...context,arrayMode:true}) : undefined;
        if (input.kind === 'sparse' || fmt?.kind === 'sparse') return evaluatedError('#CALC!');
        return fmt?.kind === 'array' ? entityMember('SETNUMBERFORMAT',input,[fmt],memberApi) : withPreferredFormat(input,fmt);
    }
    if (localizedText.has(ast.name)) {
        const args=ast.arguments.map((arg)=>evaluateAst(arg,current,ast.name==='TEXTSPLIT'?{...context,arrayMode:true}:context));
        if (args.some((value)=>value.kind==='sparse')) return evaluatedError('#CALC!');
        return evaluateLocalizedText(ast.name,args,{number,text,error:evaluatedError,array,numeric:toNumber,string:toText,
            maximumCells:MAX_DENSE_CELLS},context.formulaEnvironment?.locale);
    }
    if (dynamicXlsxFunctions.has(ast.name)) {
        const args = ast.arguments.map((argument) => evaluateAst(argument, current, { ...context, arrayMode: true }));
        if (args.some((value) => value.kind === 'sparse')) return evaluatedError('#CALC!');
        return evaluateXlsxDynamicArray(ast.name, args, {
            number, error: evaluatedError, array, numeric: toNumber, boolean: toBoolean, maximumCells: MAX_DENSE_CELLS,
        });
    }
    if (ast.name === 'SINGLE') return ast.arguments.length === 1
        ? implicitIntersection(formulaArgument(ast.arguments, 0), current, context) : error('#VALUE!');
    if (ast.name === 'ANCHORARRAY') {
        const areas = calculationReference(ast, current, context);
        return !areas ? error('#REF!') : areas.kind === 'error' ? areas : readReferenceAreas(areas, context);
    }
    if (['CELL', 'INFO', 'HYPERLINK'].includes(ast.name)) return evaluateMetadataFormula(ast, current, context);
    if (ast.name === 'GETPIVOTDATA') return evaluatePivotFormula(ast.arguments, current, context);
    if (ast.name === 'PHONETIC') return evaluatePhonetic(ast.arguments, current, context);
    if (ast.name === 'SUBTOTAL' || ast.name === 'AGGREGATE')
        return evaluateSubtotal(ast.arguments, current, context, ast.name === 'AGGREGATE');
    if (ast.name === 'RTD' && context.formulaEnvironment?.rtd) {
        if (ast.arguments.length < 3 || ast.arguments.length > 255) return error('#VALUE!');
        const args = ast.arguments.map((argument) => scalar(evaluateAst(argument, current, context)));
        const failure = args.find((value) => value.kind === 'error');
        if (failure) return failure;
        const [program, host, ...topics] = args;
        if (program?.kind !== 'text' || !host || host.kind!=='text' && host.kind!=='blank') return error('#VALUE!');
        const match = context.formulaEnvironment.rtd(program.value, host.kind==='text'?host.value:'', topics.map((topic) => topic.value ?? null));
        if (!match) return error('#BLOCKED!');
        const { value } = match;
        if (value === undefined) return error('#N/A');
        const cell = (value: boolean | number | string | null) => value === null ? blank() : typeof value === 'boolean' ? boolean(value)
            : typeof value === 'number' ? number(value) : text(value);
        return isList(value) ? array(value.map(row => row.map(cell))) : cell(value);
    }
    if (context.localCube && localCubeFunctions.has(ast.name)) {
        const args = ast.arguments.map((argument) => evaluateAst(argument, current, context));
        const unavailable=context.unavailableCubeInputs;
        if (unavailable && args.some((value) => containsUnavailableCubeInput(value, unavailable))) return error('#BLOCKED!');
        return context.localCube(ast.name, args) ?? error('#BLOCKED!');
    }
    if (offlineProviderFunctions.has(ast.name)) return error('#BLOCKED!');
    if (['AREAS', 'COLUMN', 'COLUMNS', 'ROW', 'ROWS'].includes(ast.name)) return evaluateReferenceFunction(ast, current, context);
    if (ast.name === 'ADDRESS') return evaluateAddress(ast.arguments, current, context);
    if (['OFFSET', 'INDIRECT', 'INDEX'].includes(ast.name)) {
        const areas = lookupReference(ast, current, context);
        if (areas?.kind === 'error') return areas;
        if (areas?.length) return lookupResult(readReferenceAreas(areas, context, xlsxAreaSize(itemAt(areas, 0)) === 1));
        return evaluateIndexArray(ast, current, context);
    }
    if (['IF','IFS','SWITCH'].includes(ast.name)) return evaluateDecision(ast, current, context);
    if (['AND','OR','XOR','NOT'].includes(ast.name)) return evaluateLogical(ast, current, context);
    if (ast.name === 'IFERROR' || ast.name === 'IFNA') {
        if (ast.arguments.length !== 2) return error('#VALUE!');
        const traps = (value: FormulaValue) => value.kind === 'error' && (ast.name === 'IFERROR' || value.code === '#N/A');
        // ECMA-376 Part 1 §18.17.7.148 treats a referenced empty cell
        // as empty text. An explicitly omitted operand is a zero.
        const normalize = (value: FormulaValue) => value.kind === 'blank' ? text('') : value;
        const operand = (node: FormulaExpression) => node.kind === 'missing' ? number(0) : evaluateAst(node, current, context);
        const source = operand(formulaArgument(ast.arguments, 0));
        if (source.kind !== 'array') {
            const result = traps(source) ? operand(formulaArgument(ast.arguments, 1)) : source;
            return result.kind === 'array' ? array(result.rows.map((row)=>row.map(normalize))) : normalize(result);
        }
        // Evaluate a fallback at most once and only if a matching error exists.
        let fallback:readonly (readonly FormulaValue[])[]|undefined;
        return array(source.rows.map((line,i: number) => line.map((value,j: number) => {
            if (!traps(value)) return normalize(value);
            fallback ??= valueRows(operand(formulaArgument(ast.arguments, 1)));
            const row = fallback[fallback.length === 1 ? 0 : i];
            return normalize(row?.[row.length === 1 ? 0 : j] ?? error('#N/A'));
        })));
    }
    if (ast.name === 'CHOOSE') return evaluateChoose(ast.arguments,current,context);
    if (ast.name === 'NA')
        return ast.arguments.length === 0 ? error('#N/A') : error('#VALUE!');
    if (ast.name === 'TRUE' || ast.name === 'FALSE')
        return ast.arguments.length === 0 ? boolean(ast.name === 'TRUE') : error('#VALUE!');
    if (['COUNTIF', 'SUMIF', 'AVERAGEIF', 'COUNTIFS', 'SUMIFS', 'AVERAGEIFS', 'MAXIFS', 'MINIFS'].includes(ast.name)) {
        return evaluateCriteriaFunction(ast, current, context);
    }
    if (databaseAggregates.has(ast.name) || ['DCOUNT', 'DCOUNTA', 'DGET'].includes(ast.name)) {
        return evaluateDatabaseFunction(ast, current, context);
    }
    if (ast.name === 'SUMPRODUCT') return evaluateSumProduct(ast.arguments, current, context);
    const pair=pairedSquares.get(ast.name);
    if (pair) return evaluatePairedSquares(pair, ast.arguments, current, context);
    if (regressionStatistics.has(ast.name)) return evaluateRegression(ast, current, context);
    if (probabilityTests.has(ast.name)) return evaluateProbabilityTest(probabilityTests.get(ast.name), ast.arguments, current, context);
    if (cashFlowFunctions.has(ast.name)) return evaluateCashFlow(ast.name, ast.arguments, current, context);
    if (['MATCH', 'XMATCH', 'LOOKUP', 'VLOOKUP', 'HLOOKUP', 'XLOOKUP'].includes(ast.name)) return evaluateLookupFunction(ast, current, context);
    // Count arguments before expanding ranges. One range may legitimately
    // supply many more cells than there are argument slots.
    if (ast.name === 'COUNTA' && (!ast.arguments.length || ast.arguments.length > 255)) return error('#VALUE!');
    const args = ast.arguments.map((argument: FormulaExpression) => evaluateAst(argument, current,
        aggregateFunctions.has(ast.name) && ['range','axisRange'].includes(argument.kind)
            ? {...context,sparseOperand:argument} : context));
    if (matrixFunctions.has(ast.name)) return evaluateMatrixFunction(ast, args);
    if (['ISBLANK', 'ISERR', 'ISERROR', 'ISLOGICAL', 'ISNA', 'ISNONTEXT', 'ISNUMBER', 'ISTEXT', 'TYPE', 'ISREF', 'ERROR.TYPE', 'N'].includes(ast.name)) {
        if (args.length !== 1) return error('#VALUE!');
        return evaluateInformationFunction(ast.name, requiredValue(args,0), formulaArgument(ast.arguments, 0), current, context);
    }
    if (orderStatisticFunctions.has(ast.name)) return evaluateOrderStatistic(ast, args);
    if (ast.name === 'TRIMMEAN') {
        if (args.length !== 2) return error('#VALUE!');
        const values = flatten([requiredValue(args,0)]);
        const percent = scalar(requiredValue(args,1));
        const failure = values.find(value => value.kind === 'error') ?? (percent.kind === 'error' ? percent : undefined);
        if (failure) return failure;
        const proportion = toNumber(percent);
        if (proportion === undefined) return error('#VALUE!');
        return numericStatistic(trimmedMean(values.filter(value => value.kind === 'number').map(value => value.value), proportion));
    }
    const values = flatten(args);
    if (ast.name === 'COUNTA') return number(values.filter(({ kind }) => kind !== 'blank').length);
    if (ast.name === 'COUNTBLANK') return args.length === 1
        ? number(values.filter(value => value.kind === 'blank' || value.kind === 'text' && value.value === '').length + (args[0]?.kind==='sparse'?args[0].implicitBlanks:0))
        : error('#VALUE!');
    if (aggregateFunctions.has(ast.name)) return evaluateAggregate(ast.name, ast.arguments, args);
    const firstError = values.find(({ kind }) => kind === 'error');
    if (firstError) return firstError;
    if (isXlsxEngineeringFunction(ast.name)) {
        const variadic = variadicEngineeringFunctions.has(ast.name);
        if (variadic && (!args.length || args.length > 255)) return error('#VALUE!');
        const operands = variadic ? values.filter(value => value.kind !== 'blank') : args.map(scalar);
        const result = evaluateXlsxEngineering(ast.name, operands.map((value, index: number) => {
            if (!variadic && formulaArgument(ast.arguments, index).kind === 'missing') return undefined;
            return value.kind === 'blank' ? null : value.value;
        }));
        if (typeof result === 'number') return finiteNumber(result);
        return result.startsWith('#') ? error(result) : text(result);
    }
    if (ast.name === 'MODE.MULT') return evaluateAggregate(ast.name, ast.arguments, args);
    const numbers = args.map((value) => toNumber(scalar(value)));
    if (ast.name === 'GCD' || ast.name === 'LCM') {
        // Count arguments, not the cells supplied by a single reference.
        if (args.length > 255) return error('#VALUE!');
        const factors = values.filter(v => v.kind !== 'blank').map(toNumber);
        return numericStatistic(evaluateXlsxMath(ast.name, factors));
    }
    if (['CEILING.MATH','FLOOR.MATH','CEILING.PRECISE','FLOOR.PRECISE','ISO.CEILING'].includes(ast.name)
        && ast.arguments[1]?.kind === 'missing') numbers[1] = 1;
    if(integerFunctions.has(ast.name)){
        const result=integerFunction(ast.name,numbers,args.length?toText(scalar(requiredValue(args,0))):'');
        return typeof result==='number'?finiteNumber(result):result.startsWith('#')?error(result):text(result);
    }
    if(['COT','COTH','CSC','CSCH'].includes(ast.name)&&args.length===1&&numbers[0]===0)return error('#DIV/0!');
    if (ast.name === 'ISEVEN' || ast.name === 'ISODD') {
        if (numbers.length !== 1 || numbers[0] === undefined) return error('#VALUE!');
        return boolean((Math.abs(Math.trunc(numbers[0])) % 2 === 0) === (ast.name === 'ISEVEN'));
    }
    if (ast.name === 'MULTINOMIAL') {
        if (args.length > 255) return error('#VALUE!');
        const list: number[] = [];
        for (const [index, argument] of args.entries()) {
            if (argument.kind === 'array' || argument.kind === 'sparse' || formulaArgument(ast.arguments, index).kind === 'reference') {
                for (const item of flatten([argument])) if (item.kind === 'number') list.push(item.value);
            } else if (numbers[index] === undefined) return error('#VALUE!');
            else list.push(numbers[index]);
        }
        return numericStatistic(xlsxMultinomial(list));
    }
    if (ast.name === 'SERIESSUM') {
        if (args.length !== 4 || numbers.slice(0, 3).includes(undefined)) return error('#VALUE!');
        const [value, start, step] = numbers;
        if(value===undefined || start===undefined || step===undefined)return error('#VALUE!');
        const coefficients = flatten([requiredValue(args,3)]).map(toNumber);
        if (!coefficients.length || !coefficients.every(n=>n!==undefined)) return error('#VALUE!');
        return finiteNumber(sumNumbers(coefficients.map((coefficient: number, index: number) => coefficient * value ** (start + step * index))));
    }
    if (isAdditionalXlsxTextFunction(ast.name) || eastAsianTextFunctions.has(ast.name)) {
        const scalars = args.map((value, index: number) => {
            if (formulaArgument(ast.arguments, index).kind === 'missing') return undefined;
            const operand = scalar(value);
            return operand.kind === 'blank' ? null : operand.value;
        });
        return eastAsianTextFunctions.has(ast.name) ? evaluateXlsxEastAsianText(ast.name, scalars, wildcardSearchExpression)
            : evaluateAdditionalXlsxText(ast.name, scalars, xlsxCalendarSystem(context.workbook),
                () => (context.clock?.now?.() ?? new Date()).getFullYear(),
                context.formulaEnvironment?.locale ?? (/^[（(\s-]*[￥¥]/u.test(String(context.cell?.content && 'value' in context.cell.content ? context.cell.content.value : '')) ? 'zh-CN' : undefined));
    }
    if (isProbabilityFunction(ast.name) || isFinanceFunction(ast.name) || isBondFunction(ast.name) || isSecurityFunction(ast.name)) {
        const parameters = numbers.map((value, index: number) => formulaArgument(ast.arguments, index).kind === 'missing' ? undefined : value);
        if (parameters.some((value, index: number) => value === undefined && formulaArgument(ast.arguments, index).kind !== 'missing')) return error('#VALUE!');
        if (isBondFunction(ast.name)) return numericStatistic(evaluateBondFunction(ast.name, parameters, xlsxCalendarSystem(context.workbook)));
        if (isSecurityFunction(ast.name)) return numericStatistic(evaluateSecurityFunction(ast.name, parameters, xlsxCalendarSystem(context.workbook),details=>recordSolver(current,context,details)));
        if (isFinanceFunction(ast.name)) return numericStatistic(evaluateFinanceFunction(ast.name, parameters,details=>recordSolver(current,context,details)));
        return numericStatistic(evaluateProbabilityFunction(ast.name, parameters));
    }
    const math = evaluateXlsxMath(ast.name, numbers);
    if (math !== undefined) return typeof math === 'number' ? number(math) : error(math);
    if (ast.name === 'TEXT') {
        if (args.length !== 2 || numbers[0] === undefined) return error('#VALUE!');
        try {
            return text(formatXlsxNumber(numbers[0], toText(scalar(requiredValue(args,1))), { dateSystem: xlsxCalendarSystem(context.workbook) }));
        } catch { return error('#VALUE!'); }
    }
    if (ast.name === 'T') return args.length !== 1 ? error('#VALUE!') : scalar(requiredValue(args,0)).kind === 'text' ? scalar(requiredValue(args,0)) : text('');
    if (['CONCAT', 'CONCATENATE', 'EXACT', 'FIND', 'LEFT', 'LEN', 'LOWER', 'MID', 'REPLACE', 'RIGHT', 'SEARCH', 'SUBSTITUTE', 'TEXTJOIN', 'TRIM', 'UPPER'].includes(ast.name)) {
        return evaluateTextFunction(ast.name, args, values);
    }
    if (ast.name === 'DATE') return dateFunction(numbers, xlsxCalendarSystem(context.workbook));
    if (ast.name === 'TIME') return timeFunction(numbers);
    const calendar = evaluateXlsxCalendar(ast.name, args, xlsxCalendarSystem(context.workbook),
        () => (context.clock?.now?.() ?? new Date()).getFullYear());
    if (calendar !== undefined) return typeof calendar === 'number' ? number(calendar) : error(calendar);
    if (ast.name === 'TODAY' || ast.name === 'NOW') return volatileDate(ast.name, context);
    if (ast.name === 'RAND') return randomNumber(context);
    if (ast.name === 'RANDBETWEEN') return numbers.length !== 2 || numbers[0]===undefined || numbers[1]===undefined ? error('#VALUE!') : randomBetween(numbers[0], numbers[1], context);
    if (!ast.namespace) {
        const named = evaluateName({ name: ast.name }, current, context);
        if (named.kind === 'lambda') return invokeLambda(named,args,context);
    }
    return error('#NAME?');
}

function evaluatePivotFormula(args: readonly FormulaExpression[], current: ReferenceSheet, context: CalculationContext) {
    if (args.length < 2 || args.length > 254 || args.length % 2 !== 0 || formulaArgument(args, 1).kind === 'missing') return error('#VALUE!');
    const name = lookupArgument(args[0], current, context);
    if (name?.kind === 'error') return name;
    if (name?.kind !== 'text') return error('#VALUE!');
    const areas = calculationReference(formulaArgument(args, 1), current, context);
    if (areas?.kind === 'error') return areas;
    if (!areas?.length) return error('#REF!');
    const fields: { field: string; value: string | number | boolean | null; }[] = [];
    for (let index = 2; index < args.length; index += 2) {
        const field = lookupArgument(args[index], current, context);
        const item = lookupArgument(args[index + 1], current, context);
        if (field?.kind === 'error') return field;
        if (item?.kind === 'error') return item;
        if (field?.kind !== 'text' || !item) return error('#VALUE!');
        fields.push({ field: field.value, value: item.value ?? null });
    }
    const result = resolveXlsxPivotResult(context.workbook.advancedData, context.sheetById.values(), areas,
        name.value, fields, xlsxCalendarSystem(context.workbook), (sheetId,row,column) => {
            const cells=context.sheetById.get(sheetId)?.model.cells;
        const cell=cells && cellAt(cells,{row,column});
            if (!cell?.content || cell.formula || !['number','inlineString','sharedString'].includes(cell.content.kind)) return;
            const value=contentValue(cell.content,context.sharedStrings,xlsxCalendarSystem(context.workbook)).value;
            if (typeof value === 'string' || typeof value === 'number') return value;
            return undefined;
        });
    return result ? evaluateCell(cellKey(result.sheetId, formatXlsxCellReference(result)), context) : error('#REF!');
}

function evaluateMetadataFormula({ name, arguments: args }: FormulaCall, current: ReferenceSheet, context: CalculationContext) {
    if (args.length < 1 || args.length > (name === 'INFO' ? 1 : 2)) return error('#VALUE!');
    const key = lookupArgument(args[0], current, context);
    if (key?.kind === 'error') return key;
    if (key?.kind !== 'text') return error('#VALUE!');
    if (name === 'HYPERLINK') {
        const friendly = lookupArgument(args[1], current, context);
        if (friendly?.kind === 'error') return friendly;
        if (key.value && context.cell) context.hyperlinkTargets.set(cellKey(current.sheet.id, context.cell.reference), key.value);
        return friendly?.kind === 'blank' ? number(0) : friendly ?? key;
    }
    if (name === 'INFO') {
        const active = context.workbook.views?.[0]?.activeSheet;
        const selectedSheet = context.sheetById.get(context.visibleCell?.sheetId ?? '')
            ?? context.sheetById.get(active === undefined ? '' : context.workbook.sheets[active]?.id ?? '') ?? current;
        const view = selectedSheet.model.views?.[0];
        const pane = view?.pane;
        const savedOrigin = parseXlsxCellReference(pane?.topLeftCell ?? view?.topLeftCell ?? 'A1');
        const frozen = pane?.state === 'frozen' || pane?.state === 'frozenSplit';
        const origin = context.visibleCell?.reference ?? formatXlsxCellReference({
            row: frozen && (pane.ySplit ?? 0) > 0 ? 1 : savedOrigin.row,
            column: frozen && (pane.xSplit ?? 0) > 0 ? 1 : savedOrigin.column,
        });
        return xlsxEnvironmentInformation(key.value, context.formulaEnvironment, {
            sheets: context.sheetById.size, ...optionalField('mode', context.workbook.calculation?.mode), origin,
        });
    }
    let sheet:ReferenceSheet | undefined = current;
    let coordinate: XlsxCellReference;
    if (args[1] && args[1].kind !== 'missing') {
        const areas = calculationReference(args[1], current, context);
        if (areas?.kind === 'error') return areas;
        if (areas?.length !== 1) return error('#VALUE!');
        const area = itemAt(areas, 0);
        sheet = context.sheetById.get(area.sheetId);
        coordinate = { row: area.top, column: area.left };
    } else {
        const [sheetId, reference] = context.recentCell ?? [];
        sheet = context.sheetById.get(sheetId ?? '') ?? current;
        const view = sheet.model.views?.[0];
        const selection = view?.selections?.find((item) =>
            (item.pane ?? 'topLeft') === (view.pane?.activePane ?? 'topLeft')) ?? view?.selections?.[0];
        const address=reference ?? selection?.activeCell ?? context.cell?.reference;
            if (!address) return error('#REF!');
            coordinate = parseXlsxCellReference(address);
    }
    if (!sheet) return error('#REF!');
    const { row, column } = coordinate;
    const address = formatXlsxCellReference(coordinate);
    const sourceKey = cellKey(sheet.sheet.id, address);
    const columnWidth = sheet.model.columnRanges.findLast((range) => column >= range.min && column <= range.max)?.width
        ?? sheet.model.format?.defaultColumnWidth ?? sheet.model.format?.baseColumnWidth ?? 8.43;
    // Range formats in the AST take precedence until compilation assigns a style ID.
    const inherited = sheet.model.cellPresentations.get(address)?.resolvedStyle;
    const pending = context.numberFormatRanges?.findLast(({ sheetId, range }) => sheetId === sheet.sheet.id
        && row >= range.start.row && row <= range.end.row && column >= range.start.column && column <= range.end.column);
    const style = pending ? { ...inherited, numberFormat: { code: pending.format.source } } : inherited;
    return xlsxCellInformation(key.value, {
        row, column, worksheet: sheet.sheet.name, ...optionalField('path', context.formulaEnvironment?.documentPath), columnWidth,
        ...optionalField('style', style), hasFormula: context.formulas.has(sourceKey),
        value: () => evaluateCell(sourceKey, context),
    });
}

function chooseIndex(value: FormulaValue, count: number) {
    if (value.kind === 'error') return value;
    const index = Math.trunc(toNumber(value) ?? NaN);
    return index >= 1 && index < count ? index : error('#VALUE!');
}

function evaluateChoose(args: readonly FormulaExpression[], current: ReferenceSheet, context: CalculationContext): FormulaValue {
    if (args.length < 2 || args.length > 255) return error('#VALUE!');
    const selector = evaluateAst(formulaArgument(args, 0),current,context);
    const cache = new Map<number,FormulaValue>();
    const choose = (value: FormulaValue) => {
        const index = chooseIndex(value,args.length);
        if (typeof index !== 'number') return index;
        const selected=cache.get(index) ?? lookupResult(evaluateAst(formulaArgument(args, index),current,context));
        cache.set(index,selected);
        return selected;
    };
    if (selector.kind !== 'array') return choose(scalar(selector));
    // Array selectors such as CHOOSE({1,2},A1:A3,B1:B3) combine whole columns.
    const selections = selector.rows.map((row) => row.map(choose));
    let rows = selections.length, columns = selections[0]?.length ?? 0;
    for (const value of cache.values()) if (value.kind === 'array') {
        rows = Math.max(rows,value.rows.length);
        columns = Math.max(columns,value.rows[0]?.length ?? 0);
    }
    if (rows * columns > MAX_DENSE_CELLS) return evaluatedError('#CALC!');
    const at = (matrix: readonly (readonly FormulaValue[])[],i: number,j: number) => {
        const row = matrix[matrix.length === 1 ? 0 : i];
        return row?.[row.length === 1 ? 0 : j] ?? error('#N/A');
    };
    return array(Array.from({length:rows},(_,i) => Array.from({length:columns},(_,j) => {
        const value = at(selections,i,j);
        return value.kind === 'array' ? lookupResult(at(value.rows,i,j)) : value;
    })));
}

function evaluateReferenceFunction(ast: FormulaCall, current: ReferenceSheet, context: CalculationContext) {
    const { name, arguments: args } = ast;
    if (args.length > 1) return error('#VALUE!');
    if (!args.length) {
        if (!context.cell) return error('#VALUE!');
        if (name === 'ROW') return number(context.cell.row);
        if (name === 'COLUMN') return number(context.cell.column);
        return error('#VALUE!');
    }
    const areas = calculationReference(formulaArgument(args, 0), current, context);
    if (areas?.kind === 'error') return areas;
    if (areas?.length) {
        if (name === 'AREAS') return number(areas.length);
        if (areas.length !== 1) return error(name === 'ROWS' || name === 'COLUMNS' ? '#NULL!' : '#REF!');
        const { top, bottom, left, right } = itemAt(areas, 0);
        if (name === 'ROWS') return number(bottom - top + 1);
        if (name === 'COLUMNS') return number(right - left + 1);
        if (name === 'COLUMN') return array([Array.from({ length: right - left + 1 }, (_, index) => number(left + index))]);
        if (bottom - top + 1 > MAX_DENSE_CELLS) return error('#CALC!');
        return array(Array.from({ length: bottom - top + 1 }, (_, index) => [number(top + index)]));
    }
    if (name === 'ROWS' || name === 'COLUMNS') {
        const value = evaluateAst(formulaArgument(args, 0), current, context);
        if (value.kind === 'error') return value;
        if (value.kind === 'array') return number(name === 'ROWS' ? value.rows.length : value.rows[0]?.length ?? 0);
    }
    return error('#VALUE!');
}

function lookupArgument(node: FormulaExpression | undefined, current: ReferenceSheet, context: CalculationContext): FormulaValue|undefined {
    return !node || node.kind === 'missing' ? undefined : scalar(evaluateAst(node, current, context));
}

function referenceFlag(value:FormulaValue|undefined, fallback = true) {
    if (value === undefined) return fallback;
    return value.kind === 'text' && /^(?:TRUE|FALSE)$/iu.test(value.value)
        ? value.value.toUpperCase() === 'TRUE' : toBoolean(value);
}

function evaluateAddress(args: readonly FormulaExpression[], current: ReferenceSheet, context: CalculationContext) {
    if (args.length < 2 || args.length > 5 || formulaArgument(args, 0).kind === 'missing' || formulaArgument(args, 1).kind === 'missing') return error('#VALUE!');
    const values = args.map(node => lookupArgument(node, current, context));
    const failure = values.find(value => value?.kind === 'error');
    if (failure) return failure;
    const row = integerArgument(values[0]);
    const column = integerArgument(values[1]);
    const mode = integerArgument(values[2], 1);
    if (row===undefined || column===undefined || mode===undefined) return error('#VALUE!');
    const result = xlsxAddress(row, column, mode, referenceFlag(values[3]), values[4] ? toText(values[4]) : '');
    return result === undefined ? error('#NUM!') : text(result);
}

function lookupReference(node: FormulaCall, current: ReferenceSheet, context: CalculationContext, names?: Set<string>): Exclude<ReferenceResult,string> {
    const result = resolveLookupReference(node, current, context, names ?? new Set<string>());
    if (context.resolvedAddresses && context.ownerKey && isList(result)
        && (node.name === 'INDIRECT' || node.name === 'OFFSET')) {
        const targets = context.resolvedAddresses.get(context.ownerKey) ?? new Map<string,ReferenceArea>();
        for (const area of result) targets.set(areaKey(area), area);
        context.resolvedAddresses.set(context.ownerKey, targets);
    }
    return referenceResult(result);
}

function resolveLookupReference({ name, arguments: args }: FormulaCall, current: ReferenceSheet, context: CalculationContext, names: Set<string>): ReferenceResult {
    if (name === 'CHOOSE') {
        if (args.length < 2 || args.length > 255) return '#VALUE!';
        const selector = evaluateAst(formulaArgument(args, 0),current,context);
        if (selector.kind === 'array') return;
        const index = chooseIndex(scalar(selector),args.length);
        return typeof index === 'number' ? calculationReference(formulaArgument(args, index),current,context,names) : index;
    }
    if (name === 'XLOOKUP') {
        return evaluateLookupFunction({kind:'call',name,arguments:args},current,context,true);
    }
    if (name === 'INDIRECT') {
        if (args.length < 1 || args.length > 2 || formulaArgument(args, 0).kind === 'missing') return '#VALUE!';
        const input = lookupArgument(args[0], current, context);
        const mode = lookupArgument(args[1], current, context);
        if (!input) return '#VALUE!';
        if (input.kind === 'error') return input;
        if (mode?.kind === 'error') return mode;
        const source = toText(input).trim();
        if (!source || source.startsWith('=')) return '#REF!';
        const a1 = args.length===1 && context.trialRules?.indirect==='R1C1' ? false : referenceFlag(mode);
        const translated = a1 ? source : context.cell ? xlsxR1C1ToA1(source, context.cell) : undefined;
        if (!translated) return '#REF!';
        let reference: FormulaExpression;
        try { reference = parseXlsxFormula(translated ?? source); } catch { return '#REF!'; }
        if (!translated && reference.kind !== 'name') return '#REF!';
        if (!['reference', 'axisRange', 'range', 'name', 'structured'].includes(reference.kind)) return '#REF!';
        const result = calculationReference(reference, current, context, names);
        return !result || result.kind==='error' && result.code === '#BLOCKED!' ? '#REF!' : result;
    }
    if (name !== 'OFFSET' && name !== 'INDEX') return;
    const offset = name === 'OFFSET';
    if (args.length < (offset ? 3 : 2) || args.length > (offset ? 5 : 4) || formulaArgument(args, 0).kind === 'missing') return '#VALUE!';
    const areas = calculationReference(formulaArgument(args, 0), current, context, names);
    if (areas?.kind === 'error') return areas;
    if (!areas?.length) return offset ? '#VALUE!' : undefined;
    const options = args.slice(1).map((node) => lookupArgument(node, current, context));
    const failure = options.find((value) => value?.kind === 'error');
    if (failure) return failure;
    const numbers = options.map((value) => integerArgument(value));
    if (numbers.some((value, index: number) => value === undefined && options[index] !== undefined)) return '#VALUE!';
    if (offset) {
        if (areas.length !== 1) return '#VALUE!';
        const area = itemAt(areas, 0);
        const [rows = 0, columns = 0, height = area.bottom - area.top + 1, width = area.right - area.left + 1] = numbers;
        const top = area.top + rows;
        const left = area.left + columns;
        const bottom = top + height - 1;
        const right = left + width - 1;
        if (height < 1 || width < 1) return '#VALUE!';
        if (![top, bottom].every(value => xlsxLookupCoordinate(value, MAX_XLSX_ROW))
            || ![left, right].every(value => xlsxLookupCoordinate(value, MAX_XLSX_COLUMN))) return '#REF!';
        return [{ sheetId: area.sheetId, top, bottom, left, right }];
    }
    if (areas.some(area => area.sheetId !== itemAt(areas, 0).sheetId)) return '#VALUE!';
    const [row = 0, column, selection = 1] = numbers;
    const area = areas[selection - 1];
    if (!area) return '#REF!';
    const axes = xlsxIndexAxes(area.bottom - area.top + 1, area.right - area.left + 1, row, column);
    if (!axes) return '#REF!';
    return [{ sheetId: area.sheetId, top: area.top + axes.top, bottom: area.top + axes.bottom,
        left: area.left + axes.left, right: area.left + axes.right }];
}

function evaluateIndexArray({ arguments: args }: FormulaCall, current: ReferenceSheet, context: CalculationContext) {
    if (args.length > 3) return error('#VALUE!');
    const grid = formulaGrid(formulaArgument(args,0), current, context);
    if (grid.kind === 'error') return grid;
    const row = lookupArgument(args[1], current, context);
    const column = lookupArgument(args[2], current, context);
    if (row?.kind === 'error') return row;
    if (column?.kind === 'error') return column;
    const start = integerArgument(row, 0);
    const cross = integerArgument(column);
    if (start === undefined || column && cross === undefined) return error('#VALUE!');
    const axes = xlsxIndexAxes(grid.rows, grid.columns, start, cross);
    if (!axes) return error('#REF!');
    if (axes.top === axes.bottom && axes.left === axes.right) return lookupResult(gridCell(grid, axes.top * grid.columns + axes.left));
    return array(Array.from({ length: axes.bottom - axes.top + 1 }, (_, row) =>
        Array.from({ length: axes.right - axes.left + 1 }, (_, column) => gridCell(grid, (axes.top + row) * grid.columns + axes.left + column))));
}

function evaluateOrderStatistic({ name, arguments: operands }: FormulaCall, args: FormulaValue[]) {
    const rank = rankFunctions.has(name);
    const option = rank || percentileRankFunctions.has(name);
    if (args.length < 2 || args.length > (option ? 3 : 2)) return error('#VALUE!');
    const data = flatten([requiredValue(args,rank ? 1 : 0)]);
    const selected = scalar(requiredValue(args,rank ? 0 : 1));
    const extra = args[2] && formulaArgument(operands, 2).kind !== 'missing' ? scalar(args[2]) : undefined;
    const failure = [selected, extra].find(value => value?.kind === 'error') ?? data.find(value => value.kind === 'error');
    if (failure) return failure;
    const value = toNumber(selected);
    const parameter = extra && toNumber(extra);
    if (value === undefined || extra && parameter === undefined) return error('#VALUE!');
    const result = xlsxOrderStatistic(name, data.filter(value => value.kind === 'number').map(value => value.value), value, parameter);
    return typeof result === 'number' ? finiteNumber(result) : error(result);
}

function evaluateAggregate(name: string, operands: readonly FormulaExpression[], args: FormulaValue[]) {
    if (!args.length || args.length > 255) return error('#VALUE!');
    const includeText = textAggregates.has(name);
    const operation = textAggregates.get(name) ?? name;
    const usesReference = (node: FormulaExpression): boolean => node.kind === 'group' ? usesReference(node.expression) :
        ['reference', 'axisRange', 'range', 'structured', 'name', 'union', 'intersection'].includes(node.kind);
    const numbers: number[] = [];
    for (const [index, argument] of args.entries()) {
        const referenced = argument.kind === 'array' || argument.kind === 'sparse' || usesReference(formulaArgument(operands,index));
        for (const value of flatten([argument])) {
            if (value.kind === 'error' && operation !== 'COUNT') return value;
            if (value.kind === 'blank') continue;
            if (value.kind === 'number') numbers.push(value.value);
            else if (referenced && includeText && value.kind === 'text') numbers.push(0);
            else if (referenced && includeText && value.kind === 'boolean') numbers.push(Number(value.value));
            else if (!referenced) {
                const numeric = toNumber(value);
                if (numeric !== undefined) numbers.push(numeric);
                else if (value.kind === 'text' && operation !== 'COUNT') return error('#VALUE!');
            }
        }
    }
    if (operation === 'MODE.MULT') {
        const counts = new Map<number,number>();
        let high = 1;
        for (const n of numbers) {
            const frequency = (counts.get(n) ?? 0) + 1;
            high = Math.max(high, frequency);
            counts.set(n, frequency);
        }
        if (high < 2) return error('#N/A');
        return array([...counts].filter(([, n]) => n === high).map(([n]) => [number(n)]));
    }
    return evaluateNumericAggregate(operation, numbers);
}

const subtotalOperations = [undefined, ...subtotalFunctions.map(entry => entry.name)];
const aggregateOperations = [...subtotalOperations,'MEDIAN','MODE.SNGL','LARGE','SMALL',
    'PERCENTILE.INC','QUARTILE.INC','PERCENTILE.EXC','QUARTILE.EXC'];

function evaluateSubtotal([selection, ...operands]: readonly FormulaExpression[], current: ReferenceSheet, context: CalculationContext, aggregate: boolean): FormulaValue {
    if (operands.length < 1 || operands.length > 254 || !selection) return error('#VALUE!');
    const argument = scalar(evaluateAst(selection, current, context));
    if (argument.kind === 'error') return argument;
    const code = toNumber(argument) ?? NaN;
    const flag = aggregate ? scalar(evaluateAst(formulaArgument(operands,0), current, context)) : number(code > 100 ? 1 : 0);
    if (aggregate) operands.shift();
    if (flag.kind === 'error') return flag;
    const option = toNumber(flag) ?? NaN;
    if (!operands.length || !Number.isInteger(option) || option < 0 || option > 7) return error('#VALUE!');
    const excludeHidden = (option & 1) !== 0;
    const ignoreErrors = (option & 2) !== 0;
    const ignoreNested = (option & 4) === 0;
    const operations = aggregate ? aggregateOperations : subtotalOperations;
    const operation = Number.isInteger(code) ? operations[code - (!aggregate && excludeHidden ? 100 : 0)] : undefined;
    if (!operation) return error(code === undefined ? '#VALUE!' : '#NUM!');
    let rank: number | undefined;
    if (aggregate && code >= 14) {
        if (operands.length !== 2) return error('#VALUE!');
        const parameter = scalar(evaluateAst(formulaArgument(operands,1), current, context));
        operands.pop();
        if (parameter.kind === 'error') return parameter;
        rank = toNumber(parameter);
        if (rank === undefined) return error('#VALUE!');
    }
    const values: number[] = [];
    let nonblank = 0;
    const collect = (value: FormulaValue) => {
        if (value.kind === 'error' && ignoreErrors) return;
        if (value.kind !== 'blank') nonblank++;
        if (value.kind === 'number') values.push(value.value);
        if (value.kind === 'error' && operation !== 'COUNT' && operation !== 'COUNTA') return value;
        return undefined;
    };
    function hasSubtotal(node: FormulaExpression | undefined): boolean {
        if (!node) return false;
        switch (node.kind) {
            case 'call':
                return node.name === 'SUBTOTAL' || node.name === 'AGGREGATE' || node.arguments.some(hasSubtotal);
            case 'invoke': return hasSubtotal(node.callee) || node.arguments.some(hasSubtotal);
            case 'union': case 'intersection': case 'binary': return hasSubtotal(node.left) || hasSubtotal(node.right);
            case 'range': return hasSubtotal(node.start) || hasSubtotal(node.end);
            case 'unary': case 'spill': case 'percent': return hasSubtotal(node.operand);
            case 'group': return hasSubtotal(node.expression);
            case 'array': return node.rows.some(row => row.some(hasSubtotal));
            default: return false;
        }
    }
    const visibility = new Map<string,Set<number>>();
    for (const operand of operands) {
        const areas = calculationReference(operand, current, context);
        if (areas?.kind === 'error') return areas;
        if (!areas?.length) {
            if (!aggregate) return error('#VALUE!');
            const value = evaluateAst(operand,current,{ ...context, arrayMode:true });
            for (const item of flatten([value])) {
                const failure = collect(item);
                if (failure) return failure;
            }
            continue;
        }
        for (const area of areas) {
            const model = context.sheetById.get(area.sheetId)?.model;
            if (!model) return error('#REF!');
            if (!visibility.has(area.sheetId)) {
                // External AGGREGATE uses bit 0 for both filtered and manually hidden rows.
                // SUBTOTAL excludes filtered rows. Hidden rows that pass the
                // filter still participate for the 1..11 function numbers.
                const filtered = aggregate ? [] : xlsxFilterEffectRows(model, context.sharedStrings,undefined,xlsxCalendarSystem(context.workbook));
                const hiddenRows = excludeHidden ? model.rows.filter((row) => row.hidden).map((row) => row.index) : [];
                visibility.set(area.sheetId, new Set([...filtered, ...hiddenRows]));
            }
            const hidden = visibility.get(area.sheetId);
            for (const cell of model.cells) {
                if (!xlsxAreaContains(area, cell.row, cell.column) || hidden?.has(cell.row)) continue;
                const key = cellKey(area.sheetId, cell.reference);
                if (ignoreNested && hasSubtotal(context.formulas.get(key)?.ast)) continue;
                const failure = collect(evaluateCell(key, context));
                if (failure) return failure;
            }
        }
    }
    if (rank !== undefined) return numericStatistic(xlsxOrderStatistic(operation, values, rank));
    return operation === 'COUNTA' ? number(nonblank) : evaluateNumericAggregate(operation, values);
}

export function evaluateNumericAggregate(operation: string | undefined, numbers: number[]) {
    if (operation===undefined) return error('#VALUE!');
    const count = numbers.length;
    if (distributionStatistics.has(operation)) return numericStatistic(distributionStatistic(operation, numbers));
    const sum = () => sumNumbers(numbers);
    if (operation === 'COUNT') return number(count);
    if (operation === 'SUM') return finiteNumber(sum());
    if (operation === 'SUMSQ') return finiteNumber(numbers.reduce((total, value: number) => total + value * value, 0));
    if (operation === 'PRODUCT') return finiteNumber(count ? numbers.reduce((total: number, value: number) => total * value, 1) : 0);
    if (operation === 'MIN' || operation === 'MAX') {
        const comparison = operation === 'MIN' ? Math.min : Math.max;
        return number(count ? numbers.reduce((best: number, value: number) => comparison(best, value)) : 0);
    }
    if (operation === 'GEOMEAN' || operation === 'HARMEAN') {
        if (!count || numbers.some(value => value <= 0)) return error('#NUM!');
        if (operation === 'GEOMEAN') return finiteNumber(Math.exp(numbers.reduce((total, value: number) => total + Math.log(value), 0) / count));
        const smallest = numbers.reduce((low: number, value: number) => Math.min(low, value));
        return finiteNumber(smallest * (count / numbers.reduce((total, value: number) => total + smallest / value, 0)));
    }
    if (!count) return error(operation === 'MEDIAN' ? '#NUM!' : '#DIV/0!');
    if (operation === 'MEDIAN') {
        numbers.sort((left: number, right: number) => left - right);
        const middle = Math.floor(count / 2);
        return number(count % 2 ? itemAt(numbers, middle) : itemAt(numbers, middle - 1) / 2 + itemAt(numbers, middle) / 2);
    }
    if (operation === 'AVERAGE') return finiteNumber(sum()/count);
    if (operation === 'DEVSQ') {
        const { squared, scale } = centeredSample(numbers);
        return finiteNumber(squared * scale * scale);
    }
    const population = ['VARP', 'VAR.P', 'STDEVP', 'STDEV.P'].includes(operation);
    return numericStatistic(varianceStatistic(numbers,population,operation.startsWith('STDEV')));
}

function numericStatistic(result: number | string | undefined) {
    return typeof result === 'number' ? finiteNumber(result) : error(result ?? '#NUM!');
}

function evaluateCashFlow(name: string, operands: readonly FormulaExpression[], current: ReferenceSheet, context: CalculationContext): FormulaValue {
    const fixed = { IRR: [1, 2], MIRR: [3, 3], XIRR: [2, 3], XNPV: [3, 3], FVSCHEDULE: [2, 2], NPV: [2, 255] }[name];
    if (!fixed) return error('#VALUE!');
    // An explicitly empty NPV cash-flow slot still consumes a period.
    // Only its rate is required to have a value before the variadic list.
    const required=name==='NPV'?1:fixed[0];
    if (operands.length < itemAt(fixed, 0) || operands.length > itemAt(fixed, 1) ||
        operands.slice(0,required).some((item)=>item.kind==='missing')) return error('#VALUE!');
    const read = (index: number) => scalar(evaluateAst(formulaArgument(operands,index), current, context));
    const numeric = (index: number) => {
        const actual = read(index);
        if (actual.kind === 'error') return actual;
        const value = toNumber(actual);
        return value === undefined ? error('#VALUE!') : value;
    };
    if (name === 'NPV') {
        const rate = numeric(0);
        if (typeof rate !== 'number') return rate;
        const values: number[] = [];
        for (const operand of operands.slice(1)) {
            const grid = formulaGrid(operand, current, context);
            if (grid.kind === 'error') continue;
            if (grid.area || grid.rows !== 1 || grid.columns !== 1 || operand.kind === 'array') {
                for (const value of orderedCashCells(grid)) if (value.kind === 'number') values.push(value.value);
            } else {
                const amount = toNumber(gridCell(grid, 0));
                if (amount !== undefined) values.push(amount);
            }
        }
        if (rate === -1) return error('#DIV/0!');
        return finiteNumber(netPresentValue(rate, values));
    }
    const first = name === 'FVSCHEDULE' || name === 'XNPV' ? 1 : 0;
    const grid = formulaGrid(formulaArgument(operands,first), current, context);
    if (grid.kind === 'error') return grid;
    const cells = orderedCashCells(grid);
    const failure = cells.find(value => value.kind === 'error');
    if (failure) return name==='FVSCHEDULE' ? error('#VALUE!') : failure;
    const amounts = cells.filter(cell => cell.kind === 'number').map(cell => cell.value);
    if (name === 'FVSCHEDULE') {
        const principal = numeric(0);
        if (typeof principal !== 'number') return principal;
        if (amounts.length !== cells.length) return error('#VALUE!');
        return finiteNumber(scheduledFutureValue(principal, amounts));
    }
    if (name === 'MIRR') {
        const finance = numeric(1);
        const reinvest = numeric(2);
        if (typeof finance !== 'number') return finance;
        if (typeof reinvest !== 'number') return reinvest;
        return numericStatistic(modifiedInternalRate(amounts, finance, reinvest));
    }
    const dated = name !== 'IRR';
    const option = dated ? name === 'XIRR' ? 2 : 0 : 1;
    const rate = operands[option] && operands[option].kind !== 'missing' ? numeric(option) : .1;
    if (typeof rate !== 'number') return rate;
    const observe=(details: SolverReport)=>recordSolver(current,context,details);
    if (!dated) return numericStatistic(internalRate(amounts, rate, undefined, observe));
    const dateGrid = formulaGrid(formulaArgument(operands,first + 1), current, context);
    if (dateGrid.kind === 'error') return dateGrid;
    const calendar = orderedCashCells(dateGrid);
    const dateError = calendar.find(value => value.kind === 'error');
    if (dateError) return dateError;
    const count = grid.rows * grid.columns;
    if (count !== dateGrid.rows * dateGrid.columns || count !== calendar.length || count !== cells.length) return error('#NUM!');
    if (amounts.length !== cells.length || !calendar.every(cell => cell.kind === 'number')) return error('#VALUE!');
    const dates = calendar.map(cell => Math.trunc(cell.value));
    try {
        for (const day of dates) {
            const date=xlsxSerialToDateTime(day, xlsxCalendarSystem(context.workbook));
            if (!('year' in date) || day < itemAt(dates, 0)) return error('#NUM!');
        }
    } catch { return error('#NUM!'); }
    if (name === 'XIRR') return numericStatistic(internalRate(amounts, rate, dates, observe));
    if (rate<=0 || !amounts.some(value => value > 0) || !amounts.some(value => value < 0)) return error('#NUM!');
    return finiteNumber(netPresentValue(rate, amounts, dates));
}

function orderedCashCells(grid: ValueGrid) {
    return [...grid.values].sort(([a], [b]) => a - b).map(([, value]) => value);
}

function evaluateProbabilityTest(kind: string | undefined, operands: readonly FormulaExpression[], current: ReferenceSheet, context: CalculationContext) {
    if (kind === 'z' ? operands.length < 2 || operands.length > 3 : operands.length !== (kind === 't' ? 4 : 2)) return error('#VALUE!');
    const first = formulaGrid(formulaArgument(operands,0), current, context);
    const second = kind === 'z' ? undefined : formulaGrid(formulaArgument(operands,1), current, context);
    if (first.kind === 'error') return first;
    for (const value of first.values.values()) if (value.kind === 'error') return value;
    if (second?.kind === 'error') return second;
    if (second) for (const value of second.values.values()) if (value.kind === 'error') return value;
    const numbers = (grid: ValueGrid) => [...grid.values.values()].filter(value => value.kind === 'number').map(value => value.value);
    const parameters = operands.slice(kind === 'z' ? 1 : 2).map((node: FormulaExpression) => node.kind === 'missing' ? undefined
        : scalar(evaluateAst(node, current, context)));
    const failure = parameters.find((value) => value?.kind === 'error');
    if (failure) return failure;
    const numeric = parameters.map((value) => value && toNumber(value));
    if (numeric.some((value, index: number) => value === undefined && parameters[index] !== undefined)) return error('#VALUE!');
    if (kind === 'z') return numeric[0] === undefined ? error('#VALUE!') : numericStatistic(zTest(numbers(first), numeric[0], numeric[1]));
    if (!second) return error('#VALUE!');
    if (kind === 'f') return numericStatistic(fTest(numbers(first), numbers(second)));
    if (kind === 'chi') {
        if (!sameGrid(first, second)) return error('#N/A');
        const pairs: [number,number][] = [];
        for (const position of gridKeys([first, second])) {
            const observed = gridCell(first, position);
            const expected = gridCell(second, position);
            if (observed.kind === 'blank' && expected.kind === 'blank') continue;
            if ([observed, expected].some(value => value.kind !== 'number' && value.kind !== 'blank')) continue;
            pairs.push([toNumber(observed)??0, toNumber(expected)??0]);
        }
        return numericStatistic(chiSquareTest(pairs, first.rows, first.columns));
    }
    if (numeric[0]===undefined || numeric[1]===undefined) return error('#VALUE!');
    const tails = Math.trunc(numeric[0]), testKind=Math.trunc(numeric[1]);
    if (![1, 2].includes(tails) || ![1, 2, 3].includes(testKind)) return error('#NUM!');
    if (testKind !== 1) return numericStatistic(tTest(numbers(first), numbers(second), tails, testKind));
    if (first.rows * first.columns !== second.rows * second.columns) return error('#N/A');
    const left: number[] = [];
    const right: number[] = [];
    for (const [position, observed] of first.values) {
        const paired = gridCell(second, position);
        if (observed.kind === 'number' && paired.kind === 'number') { left.push(observed.value); right.push(paired.value); }
    }
    return numericStatistic(tTest(left, right, tails, testKind));
}

function evaluateRegression({ name, arguments: operands }: FormulaCall, current: ReferenceSheet, context: CalculationContext) {
    const forecast = name.startsWith('FORECAST');
    if (operands.length !== (forecast ? 3 : 2)) return error('#VALUE!');
    let input: number | undefined;
    if (forecast) {
        const value = scalar(evaluateAst(formulaArgument(operands, 0), current, context));
        if (value.kind === 'error') return value;
        input = toNumber(value);
        if (input === undefined) return error('#VALUE!');
    }
    const offset = Number(forecast);
    const y = formulaGrid(formulaArgument(operands, offset), current, context);
    if (y.kind === 'error') return y;
    const x = formulaGrid(formulaArgument(operands, offset + 1), current, context);
    if (x.kind === 'error') return x;
    if (x.rows * x.columns !== y.rows * y.columns) return error('#N/A');
    const pairs: [number,number][] = [];
    for (const index of gridKeys([y, x])) {
        const dependent = gridCell(y, index);
        const independent = gridCell(x, index);
        if (dependent.kind === 'error') return dependent;
        if (independent.kind === 'error') return independent;
        if (dependent.kind === 'number' && independent.kind === 'number') pairs.push([dependent.value, independent.value]);
    }
    return numericStatistic(regressionStatistic(name, pairs, input));
}

function evaluateMatrixFunction(ast: FormulaCall, args: FormulaValue[]) {
    const name = ast.name;
    const arity = args.length;
    // A failed operand has no matrix to transpose. An error contained
    // in a valid matrix, on the other hand, moves with its own element.
    if (name === 'TRANSPOSE') {
        if (arity === 1 && requiredValue(args,0).kind === 'error') return requiredValue(args,0);
    } else {
        const fault = flatten(args).find(value => value.kind === 'error');
        if (fault) return fault;
    }
    const grid = (value: FormulaValue|undefined) => value?.kind === 'array' ? value.rows : value?.kind === 'sparse' || !value ? undefined : [[value]];
    const numeric = (value: FormulaValue|undefined) => {
        const rows = grid(value);
        return rows?.every((row) => row.every((cell) => cell.kind === 'number')) ? rows.map((row) => row.map((cell) => cell.value)) : undefined;
    };
    const fromMatrix = (result: string | number | (string | number)[][]) => typeof result === 'string' ? error(result) : typeof result === 'number' ? finiteNumber(result)
        : array(result.map((row) => row.map((value) => typeof value === 'string' ? error(value) : finiteNumber(value))));
    if (name === 'TRANSPOSE') {
        const rows = grid(args[0]);
        if (arity !== 1 || !rows?.length || !rows[0]?.length) return error('#VALUE!');
        return array(rows[0].map((_: unknown, column: number) => rows.map((row) => row[column]?.kind === 'blank' ? number(0) : requiredValue(row,column))));
    }
    if (name === 'FREQUENCY') {
        if (arity !== 2) return error('#VALUE!');
        const numbers = (value: FormulaValue) => flatten([value]).filter(cell => cell.kind === 'number').map(cell => cell.value);
        return fromMatrix(frequencyDistribution(numbers(requiredValue(args,0)), numbers(requiredValue(args,1))));
    }
    if (name === 'PROB') {
        if (arity < 3 || arity > 4) return error('#VALUE!');
        const data = numeric(requiredValue(args,0));
        const probabilities = numeric(requiredValue(args,1));
        const lower = toNumber(scalar(requiredValue(args,2)));
        const upper = arity === 4 && formulaArgument(ast.arguments, 3).kind !== 'missing' ? toNumber(scalar(requiredValue(args,3))) : lower;
        return !data || !probabilities || lower === undefined || upper === undefined ? error('#VALUE!')
            : numericStatistic(probabilityBetween(data.flat(), probabilities.flat(), lower, upper));
    }
    const first = numeric(args[0]);
    const second = ast.arguments[1]?.kind === 'missing' ? undefined : numeric(args[1]);
    if (!first || arity >= 2 && formulaArgument(ast.arguments, 1).kind !== 'missing' && !second) return error('#VALUE!');
    if (name === 'MDETERM' || name === 'MINVERSE') {
        return arity === 1 ? fromMatrix(solveSquareMatrix(first, name === 'MINVERSE')) : error('#VALUE!');
    }
    if (name === 'MMULT') return arity === 2 && second ? fromMatrix(multiplyMatrices(first, second)) : error('#VALUE!');
    if (arity > 4 || !arity) return error('#VALUE!');
    const predict = name === 'TREND' || name === 'GROWTH';
    const option = (index: number, fallback: boolean) => ast.arguments[index] && ast.arguments[index].kind !== 'missing'
        ? referenceFlag(scalar(requiredValue(args,index))) : fallback;
    const newX = predict && arity >= 3 && formulaArgument(ast.arguments, 2).kind !== 'missing' ? numeric(requiredValue(args,2)) : undefined;
    if (predict && arity >= 3 && formulaArgument(ast.arguments, 2).kind !== 'missing' && !newX) return error('#VALUE!');
    return fromMatrix(regressionArray(name, {
        knownY: first, ...optionalField('knownX', second), ...optionalField('newX', newX), constant: option(predict ? 3 : 2, true), statistics: !predict && option(3, false),
    }));
}

function evaluatePhonetic(arguments_: readonly FormulaExpression[], current: ReferenceSheet, context: CalculationContext) {
    if (arguments_.length !== 1) return error('#VALUE!');
    const source = formulaArgument(arguments_,0);
    const areas = calculationReference(source, current, context);
    if (areas?.kind === 'error') return areas;
    if ((areas?.length ?? 0) > 1) return error('#N/A');
    if (!areas?.length) {
        const value = scalar(evaluateAst(source, current, context));
        return value.kind === 'error' || value.kind === 'text' ? value : error('#VALUE!');
    }
    const { sheetId, top, left } = itemAt(areas, 0);
    const reference = formatXlsxCellReference({ row: top, column: left });
    const cell = context.sheetById.get(sheetId)?.model.cells.find((item) => item.reference === reference);
    const content = cell?.content;
    const string = content?.kind === 'sharedString' ? context.sharedStrings[content.index]
        : content?.kind === 'inlineString' ? content.value : undefined;
    if (string?.phoneticRuns?.length) return text(string.phoneticRuns.map((run) => run.text).join(''));
    // Numeric cells have no phonetic text. Preserve an actual error value.
    if (!cell?.formula && content?.kind === 'number') return text('');
    const value = evaluateCell(cellKey(sheetId, reference), context);
    return value.kind === 'error' ? value : text(toText(value));
}

function evaluateTextFunction(name: string, args: FormulaValue[], flattenedValues: FormulaValue[]) {
    const values = args.map((value) => scalar(value));
    if (name === 'CONCAT' || name === 'CONCATENATE' || name === 'TEXTJOIN') {
        const join = name === 'TEXTJOIN';
        if (args.length < (join ? 3 : 1) || args.length > (join ? 254 : name === 'CONCAT' ? 253 : 255)) return error('#VALUE!');
        const delimiters = join ? flatten([requiredValue(args,0)]).map(toText) : [''];
        const ignore = join ? logicalOperand(requiredValue(values,1)) : boolean(false);
        if (ignore.kind === 'error') return ignore;
        let result = '', count = 0;
        for (const value of join ? flatten(args.slice(2)) : flattenedValues) {
            const piece = toText(value);
            if (ignore.value && !piece) continue;
            const separator = count && delimiters.length ? itemAt(delimiters, (count-1)%delimiters.length) : '';
            // Avoid allocating very large intermediate strings for repeated ranges.
            if (result.length + piece.length + separator.length > 32767) return error('#VALUE!');
            result += separator + piece;
            count++;
        }
        return text(result);
    }
    if (name === 'LEN')
        return values.length === 1 ? number(textCharacters(toText(requiredValue(values,0))).length) : error('#VALUE!');
    if (name === 'LOWER' || name === 'UPPER' || name === 'TRIM') {
        if (values.length !== 1) return error('#VALUE!');
        const value = toText(requiredValue(values,0));
        if (name === 'LOWER') return text(value.toLocaleLowerCase('und'));
        if (name === 'UPPER') return text(value.toLocaleUpperCase('und'));
        return text(value.trim().replace(/\s+/gu, ' '));
    }
    if (name === 'LEFT' || name === 'RIGHT') {
        if (values.length < 1 || values.length > 2) return error('#VALUE!');
        const count = values[1] === undefined ? 1 : integerTextArgument(values[1]);
        if (count === undefined || count < 0) return error('#VALUE!');
        const characters = textCharacters(toText(requiredValue(values,0)));
        return text(name === 'LEFT' ? characters.slice(0, count).join('') : characters.slice(-count || characters.length).join(''));
    }
    if (name === 'MID') {
        if (values.length !== 3) return error('#VALUE!');
        const start = integerTextArgument(values[1]);
        const count = integerTextArgument(values[2]);
        if (start === undefined || count === undefined || start < 1 || count < 0) return error('#VALUE!');
        return text(textCharacters(toText(requiredValue(values,0))).slice(start - 1, start - 1 + count).join(''));
    }
    if (name === 'EXACT') {
        return values.length === 2 ? boolean(toText(requiredValue(values,0)) === toText(requiredValue(values,1))) : error('#VALUE!');
    }
    if (name === 'FIND' || name === 'SEARCH') {
        if (values.length < 2 || values.length > 3) return error('#VALUE!');
        const start = values[2] === undefined ? 1 : integerTextArgument(values[2]);
        const within = toText(requiredValue(values,1));
        const characters = textCharacters(within);
        if (start === undefined || start < 1 || start > characters.length + 1) return error('#VALUE!');
        const remainder = characters.slice(start - 1).join('');
        const matchIndex = name === 'FIND'
            ? remainder.indexOf(toText(requiredValue(values,0)))
            : (wildcardSearchExpression(toText(requiredValue(values,0))).exec(remainder)?.index ?? -1);
        return matchIndex < 0 ? error('#VALUE!') : number(start + textCharacters(remainder.slice(0, matchIndex)).length);
    }
    if (name === 'REPLACE') {
        if (values.length !== 4) return error('#VALUE!');
        const start = integerTextArgument(values[1]);
        const count = integerTextArgument(values[2]);
        if (start === undefined || count === undefined || start < 1 || count < 0) return error('#VALUE!');
        const characters = textCharacters(toText(requiredValue(values,0)));
        characters.splice(start - 1, count, ...textCharacters(toText(requiredValue(values,3))));
        return text(characters.join(''));
    }
    if (name === 'SUBSTITUTE') {
        if (values.length < 3 || values.length > 4) return error('#VALUE!');
        const original = toText(requiredValue(values,0));
        const source = toText(requiredValue(values,1));
        const replacement = toText(requiredValue(values,2));
        if (!source) return text(original);
        if (values[3] === undefined) return text(original.split(source).join(replacement));
        const instance = integerTextArgument(values[3]);
        if (instance === undefined || instance < 1) return error('#VALUE!');
        let occurrence = 0;
        let offset = 0;
        while (offset <= original.length) {
            const found = original.indexOf(source, offset);
            if (found < 0) return text(original);
            occurrence += 1;
            if (occurrence === instance)
                return text(`${original.slice(0, found)}${replacement}${original.slice(found + source.length)}`);
            offset = found + source.length;
        }
        return text(original);
    }
    return error('#NAME?');
}

function integerTextArgument(value: FormulaValue|undefined) {
    if(!value)return;
    const numeric = toNumber(value);
    return numeric === undefined || !Number.isFinite(numeric) ? undefined : Math.trunc(numeric);
}

function textCharacters(value: string) {
    return Array.from(value);
}

function wildcardSearchExpression(value: string) {
    let source = '';
    for (let index = 0; index < value.length; index += 1) {
        const character = value.charAt(index);
        if (character === '~' && index + 1 < value.length)
            source += escapeRegularExpression(value.charAt(++index));
        else if (character === '*') source += '.*?';
        else if (character === '?') source += '.';
        else source += escapeRegularExpression(character);
    }
    return new RegExp(source, 'iu');
}

function evaluateInformationFunction(name: string, value: FormulaValue, operand: FormulaExpression, current: ReferenceSheet, context: CalculationContext) {
    if (name === 'TYPE' && (value.kind === 'array' || value.kind === 'sparse')) return number(64);
    const candidate = scalar(value);
    if (name === 'ISREF') return boolean(isList(calculationReference(operand, current, context)));
    if (name === 'ISBLANK') return boolean(candidate.kind === 'blank');
    if (name === 'ISERROR') return boolean(candidate.kind === 'error');
    if (name === 'ISERR') return boolean(candidate.kind === 'error' && candidate.code !== '#N/A');
    if (name === 'ISNA') return boolean(candidate.kind === 'error' && candidate.code === '#N/A');
    if (name === 'ISNUMBER') return boolean(candidate.kind === 'number');
    if (name === 'ISTEXT') return boolean(candidate.kind === 'text');
    if (name === 'ISNONTEXT') return boolean(candidate.kind !== 'text');
    if (name === 'ISLOGICAL') return boolean(candidate.kind === 'boolean');
    if (name === 'N') return candidate.kind === 'error' ? candidate : number(candidate.kind === 'text' ? 0 : toNumber(candidate) ?? 0);
    if (name === 'ERROR.TYPE') {
        if (candidate.kind === 'error' && candidate.code === '#GETTING_DATA') return number(8);
        if (candidate.kind === 'error' && candidate.code === '#FIELD!') return number(13);
        const index = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'].indexOf(candidate.code??'');
        return index < 0 ? error('#N/A') : number(index + 1);
    }
    return number(candidate.kind === 'number' ? 1 : candidate.kind === 'text' ? 2
        : candidate.kind === 'boolean' ? 4 : candidate.kind === 'error' ? 16
            : candidate.kind === 'array' ? 64 : 1);
}

function matchesComparison(operator: string, comparison: number) {
    return operator === '=' ? comparison === 0 : operator === '<>' ? comparison !== 0
        : operator === '<' ? comparison < 0 : operator === '<=' ? comparison <= 0
            : operator === '>' ? comparison > 0 : comparison >= 0;
}

function criteriaNumber(value: FormulaValue["value"]) {
    if (typeof value === 'number') return value;
    if (typeof value !== 'string') return;
    const lexical = value.trim();
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?%?$/u.test(lexical)) return;
    const numeric = Number(lexical.replace(/%$/u, ''));
    if (Number.isFinite(numeric)) return lexical.endsWith('%') ? numeric / 100 : numeric;
    return undefined;
}

function criterionPredicate(input: FormulaValue, name: string, context: CalculationContext) {
    const criterion = input.kind === 'blank' ? number(0) : input;
    const expression = criterion.kind === 'text' ? /^(<=|>=|<>|=|<|>)([\s\S]*)$/u.exec(criterion.value) : undefined;
    const operator = expression?.[1] ?? '=';
    const target = expression ? expression[2] : criterion.value;
    const equality = operator === '=' || operator === '<>';
    if (target === '' && equality) {
        return (candidate: FormulaValue) => (operator === '=') === (candidate.kind === 'blank' || candidate.kind === 'text' && candidate.value === '');
    }
    const expectedNumber = criteriaNumber(target) ?? (typeof target === 'string' && /[/:-]/u.test(target)
        ? parseDateText(target, xlsxCalendarSystem(context.workbook), () => (context.clock?.now?.() ?? new Date()).getFullYear()) : undefined);
    const expectedBoolean = typeof target === 'boolean' ? target
        : typeof target === 'string' && /^(?:TRUE|FALSE)$/iu.test(target) ? target.toUpperCase() === 'TRUE' : undefined;
    const prefix = name === 'database' && !expression && typeof target === 'string'
        && expectedNumber === undefined && expectedBoolean === undefined;
    const wildcard = typeof target === 'string' && equality && (prefix || /[*?~]/u.test(target)) ? wildcardExpression(target, prefix) : undefined;
    const compareText = (lexical: string) => matchesComparison(operator, lexical.localeCompare(String(target), 'und', { sensitivity: 'accent' }));
    return (candidate: FormulaValue) => {
        if (candidate.kind === 'error') return typeof target === 'string' && ERRORS.has(target.toUpperCase()) && compareText(candidate.code);
        if (candidate.kind === 'boolean' && name === 'AVERAGEIF') return false;
        const unequal = operator === '<>' && candidate.kind !== 'blank';
        if (expectedNumber !== undefined) {
            const value = candidate.kind === 'number' || candidate.kind === 'text' ? criteriaNumber(candidate.value)
                : name === 'AVERAGEIFS' && candidate.kind === 'boolean' ? Number(candidate.value)
                    : candidate.kind === 'blank' && (name === 'AVERAGEIFS' || name === 'COUNTIFS') ? 0 : undefined;
            return value === undefined ? unequal : matchesComparison(operator, compareNumbers(value, expectedNumber));
        }
        if (expectedBoolean !== undefined) return candidate.kind === 'boolean'
            ? matchesComparison(operator, Number(candidate.value) - Number(expectedBoolean)) : unequal;
        if (wildcard) return (operator === '=') === (candidate.kind === 'text' && wildcard(candidate.value));
        return candidate.kind === 'text' ? compareText(candidate.value) : unequal;
    };
}

export function wildcardExpression(value: string, prefix = false) {
    const tokens: {literal?:string;wildcard?:"*"|"?"}[] = [];
    const characters = Array.from(value.toLocaleLowerCase('und'));
    for (let index = 0; index < characters.length; index++) {
        const character = characters[index];
        if (character === '~' && ['~', '*', '?'].includes(itemAt(characters, index + 1))) tokens.push({ ...optionalField('literal', characters[++index]) });
        else if (character === '*' || character === '?') tokens.push({ wildcard: character });
        else tokens.push({ ...optionalField('literal', character) });
    }
    if (prefix) tokens.push({ wildcard: '*' });
    return (candidate: string) => {
        const text = Array.from(candidate.toLocaleLowerCase('und'));
        let position = 0;
        let token = 0;
        let star = -1;
        let resume = 0;
        while (position < text.length) {
            const part = tokens[token];
            if (part?.wildcard === '*') { star = token++; resume = position; }
            else if (part?.wildcard === '?' || part?.literal === text[position]) { token++; position++; }
            else if (star >= 0) { token = star + 1; position = ++resume; }
            else return false;
        }
        return tokens.slice(token).every(part => part.wildcard === '*');
    };
}

type ValueGrid = {kind?:undefined;rows:number; columns:number; area?:ReferenceArea; values: Map<number,FormulaValue>; empty:FormulaValue};
function formulaGrid(node: FormulaExpression, current: ReferenceSheet, context: CalculationContext, size?:ValueGrid): ValueGrid|ErrorValue {
    const areas = calculationReference(node, current, context);
    if (areas?.kind === 'error') return areas;
    if ((areas?.length ?? 0) > 1) return error('#VALUE!');
    if (areas?.length) {
        const area = size?.area ? alignXlsxCriteriaArea(itemAt(areas, 0), size.area) : areas[0];
        if (!area) return error('#REF!');
        const rows = area.bottom - area.top + 1;
        const columns = area.right - area.left + 1;
        const values = new Map<number,FormulaValue>();
        const model = context.sheetById.get(area.sheetId)?.model;
        if (!model) return error('#REF!');
        const read = (row: number, column: number, ref: string) => {
            const value = evaluateCell(cellKey(area.sheetId, ref), context);
            if (value.kind !== 'blank') values.set((row - area.top) * columns + column - area.left, value);
        }
        if (rows * columns <= Math.min(256, model.cells.length)) {
            for (let row = area.top; row <= area.bottom; row++) for (let column = area.left; column <= area.right; column++) {
                read(row, column, formatXlsxCellReference({ row, column }));
            }
        } else {
            for (const cell of model.cells) if (xlsxAreaContains(area, cell.row, cell.column)) read(cell.row, cell.column, cell.reference);
        }
        return { rows, columns, values, area, empty: blank() };
    }
    const value = evaluateAst(node, current, context);
    if (value.kind === 'error') return value;
    if (value.kind === 'sparse') return error('#VALUE!');
    const matrix = valueMatrix(value);
    const columns = matrix[0]?.length ?? 0;
    if (!columns || matrix.some((row) => row.length !== columns)) return error('#VALUE!');
    const values = new Map<number,FormulaValue>();
    for (const [row, items] of matrix.entries()) for (const [column, item] of items.entries()) {
        if (item.kind !== 'blank') values.set(row * columns + column, item);
    }
    return { rows: matrix.length, columns, values, empty: blank() };
}

const sameGrid = (a:ValueGrid, b:ValueGrid) => a.rows === b.rows && a.columns === b.columns;
function gridKeys(grids: {values: ReadonlyMap<number, unknown>}[]) {
    const keys = new Set<number>();
    for (const grid of grids) for (const index of grid.values.keys()) keys.add(index);
    return keys;
}
const gridCell = (grid: ValueGrid, index: number) => grid.values.get(index) ?? grid.empty;

function databaseFieldLabels(grid: ValueGrid) {
    const labels = new Map<string,number>();
    for (const [index, value] of grid.values) {
        if (index >= grid.columns || value.kind !== 'text') continue;
        const heading = value.value.toLocaleLowerCase('und');
        labels.set(heading, Math.min(index, labels.get(heading) ?? index));
    }
    return labels;
}

function databaseFormulaCriterion(criteria: ValueGrid, index: number, context: CalculationContext) {
    const area = criteria.area;
    if (!area) return;
    const reference = formatXlsxCellReference({ row: area.top + Math.floor(index / criteria.columns), column: area.left + index % criteria.columns });
    const formula = context.formulas.get(cellKey(area.sheetId, reference));
    if (!formula?.ast || formula.text === undefined) return;
    const {ast: syntax, text} = formula;
    return (row: number) => {
        const ast = row === 1 ? syntax : parseXlsxFormula(translateXlsxFormulaA1References(text, row - 1, 0));
        const value = scalar(evaluateAst(ast, formula.item, { ...context, cell: formula.cell }));
        return value.kind === 'boolean' && value.value;
    };
}

function evaluateDatabaseFunction({ name, arguments: args }: FormulaCall, current: ReferenceSheet, context: CalculationContext) {
    if (args.length !== 3) return error('#VALUE!');
    const database = formulaGrid(formulaArgument(args, 0), current, context);
    const criteria = formulaGrid(formulaArgument(args, 2), current, context);
    if (database.kind === 'error') return database;
    if (criteria.kind === 'error') return criteria;
    // §18.17.7.77 requires two ranges. Keep the published DAVERAGE
    // example using the whole source as criteria, but reject partial overlap.
    const source = database.area, filter = criteria.area;
    if (!source || !filter || criteria.rows < 2) return error('#VALUE!');
    if (source.sheetId === filter.sheetId && source.left <= filter.right && source.right >= filter.left
        && source.top <= filter.bottom && source.bottom >= filter.top
        && (source.left !== filter.left || source.right !== filter.right
            || source.top !== filter.top || source.bottom !== filter.bottom)) return error('#VALUE!');
    const field = scalar(evaluateAst(formulaArgument(args, 1), current, context));
    if (field.kind === 'error') return field;
    const labels = databaseFieldLabels(database);
    const countRecords = formulaArgument(args, 1).kind === 'missing' && (name === 'DCOUNT' || name === 'DCOUNTA');
    const column = field.kind === 'text' ? labels.get(field.value.toLocaleLowerCase('und'))
        : field.kind === 'number' ? Math.trunc(field.value) - 1 : undefined;
    if (!countRecords && (column === undefined || column < 0 || column >= database.columns)) return error('#VALUE!');

    // Each criteria row is an alternative. Repeated headings within it filter the same field.
    const alternatives = new Map<number,Array<(row:number)=>boolean>>();
    for (const [index, target] of criteria.values) {
        if (index < criteria.columns) continue;
        const heading = gridCell(criteria, index % criteria.columns);
        const field = heading.kind === 'text' ? labels.get(heading.value.toLocaleLowerCase('und')) : undefined;
        let test = field === undefined ? databaseFormulaCriterion(criteria, index, context) : undefined;
        if (!test) {
            if (target.kind === 'text' && target.value === '') continue;
            if (field === undefined) return error('#VALUE!');
            const matches = target.kind === 'error' ? () => false : criterionPredicate(target, 'database', context);
            test = row => matches(gridCell(database, row * database.columns + field));
        }
        const row = Math.floor(index / criteria.columns);
        const conditions = alternatives.get(row) ?? [];
        conditions.push(test);
        alternatives.set(row, conditions);
    }
    const unrestricted = alternatives.size < criteria.rows - 1;
    if (unrestricted && countRecords) return number(database.rows - 1);
    const clauses = [...alternatives.values()];
    let count = 0;
    let single: FormulaValue | undefined;
    let failure: Extract<FormulaValue, { kind: 'error' }> | undefined;
    const numbers: number[] = [];
    for (let row = 1; row < database.rows; row++) {
        if (!unrestricted && !clauses.some(tests => tests.every((matches) => matches(row)))) continue;
        if (countRecords) { count++; continue; }
        if (column===undefined) return error('#VALUE!');
        const value = gridCell(database, row * database.columns + column);
        if (name === 'DGET') {
            if (single) return error('#NUM!');
            single = value;
        } else if (name === 'DCOUNT') count += Number(value.kind === 'number');
        else if (name === 'DCOUNTA') count += Number(value.kind !== 'blank');
        else if (value.kind === 'error') failure ??= value;
        else if (value.kind === 'number') numbers.push(value.value);
    }
    if (name === 'DGET') return !single ? error('#VALUE!') : single.kind === 'blank' ? number(0) : single;
    if (name === 'DCOUNT' || name === 'DCOUNTA') return number(count);
    return failure ?? evaluateNumericAggregate(databaseAggregates.get(name), numbers);
}

function evaluateCriteriaFunction({ name, arguments: args }: FormulaCall, current: ReferenceSheet, context: CalculationContext): FormulaValue {
    const countOnly = name.startsWith('COUNT');
    const multiple = name.endsWith('S');
    const resultFirst = multiple && !countOnly;
    const pairs = multiple ? args.slice(resultFirst ? 1 : 0) : args.slice(0, 2);
    if (multiple ? pairs.length < 2 || pairs.length > 254 || pairs.length % 2
        : args.length < 2 || args.length > (countOnly ? 2 : 3)) return error('#VALUE!');
    const filters: {grid:ValueGrid;matches:ReturnType<typeof criterionPredicate>}[] = [];
    for (let index = 0; index < pairs.length; index += 2) {
        const grid = formulaGrid(formulaArgument(pairs, index), current, context);
        if (grid.kind === 'error') return grid;
        if (filters.length && !sameGrid(itemAt(filters, 0).grid, grid)) return error('#VALUE!');
        const criterion = scalar(evaluateAst(formulaArgument(pairs, index + 1), current, context));
        if (criterion.kind === 'error') return criterion;
        filters.push({ grid, matches: criterionPredicate(criterion, name, context) });
    }
    const { grid: size } = itemAt(filters, 0);
    const matches = (index: number) => filters.every(({ grid, matches }) => matches(gridCell(grid, index)));
    if (countOnly) {
        const keys = gridKeys(filters.map(filter => filter.grid));
        let count = matches(-1) ? size.rows * size.columns - keys.size : 0;
        for (const index of keys) if (matches(index)) count++;
        return number(count);
    }
    const output = resultFirst ? args[0] : args[2];
    const result = output && output.kind !== 'missing' ? formulaGrid(output, current, context, multiple && name !== 'SUMIFS' ? undefined : size) : size;
    if (result.kind === 'error') return result;
    if (!sameGrid(size, result)) return error('#VALUE!');
    const extremum = name === 'MAXIFS' ? Math.max : name === 'MINIFS' ? Math.min : undefined;
    const average = name === 'AVERAGEIF' || name === 'AVERAGEIFS';
    const total = new NumericSum();
    let sum = 0;
    let count = 0;
    for (const [index, value] of result.values) {
        if (!matches(index)) continue;
        if (value.kind === 'error') return value;
        if (value.kind === 'number') {
            if (!extremum) total.add(value.value);
            else sum = count ? extremum(sum, value.value) : value.value;
            count++;
        }
        else if (value.kind === 'boolean' && name === 'SUMIFS') total.add(Number(value.value));
    }
    if (extremum) return finiteNumber(sum);
    if (!average) return finiteNumber(total.total());
    if (!count) return error('#DIV/0!');
    const resultSum = total.total();
    if (Number.isFinite(resultSum)) return finiteNumber(resultSum / count);
    // A mean may still be finite when the intermediate sum overflowed.
    const scaled = new NumericSum();
    for (const [index, value] of result.values)
        if (value.kind === 'number' && matches(index)) scaled.add(value.value / count);
    return finiteNumber(scaled.total());
}

function productGrid(node: FormulaExpression, current: ReferenceSheet, context: CalculationContext): ValueGrid|ErrorValue {
    if (node.kind === 'group') return productGrid(node.expression, current, context);
    if (node.kind === 'unary' && node.operator !== '@' || node.kind === 'percent') {
        const source = productGrid(node.operand, current, context);
        if (source.kind === 'error') return source;
        const factor = node.kind === 'percent' ? .01 : node.operator === '-' ? -1 : 1;
        const apply = (value: FormulaValue) => value.kind === 'error' ? value : numericResult(value, (number: number) => number * factor);
        return { ...source, empty: apply(source.empty), values: new Map([...source.values].map(([index, value]) => [index, apply(value)])) };
    }
    if (node.kind !== 'binary') return formulaGrid(node, current, context);
    const left = productGrid(node.left, current, context);
    if (left.kind === 'error') return left;
    const right = productGrid(node.right, current, context);
    if (right.kind === 'error') return right;
    const compatible = sameGrid(left, right);
    const scalarLeft = !compatible && left.rows === 1 && left.columns === 1;
    const scalarRight = !compatible && right.rows === 1 && right.columns === 1;
    if (!compatible && !scalarLeft && !scalarRight) return error('#VALUE!');
    const size = scalarLeft ? right : left;
    const keys = compatible ? gridKeys([left, right]) : size.values.keys();
    const combine = (index: number) => evaluateBinaryValues(node.operator, gridCell(left, scalarLeft ? 0 : index), gridCell(right, scalarRight ? 0 : index));
    return { rows: size.rows, columns: size.columns, empty: combine(-1),
        values: new Map([...keys].map(index => [index, combine(index)])) };
}

function evaluateSumProduct(args: readonly FormulaExpression[], current: ReferenceSheet, context: CalculationContext) {
    if (!args.length || args.length > 255) return error('#VALUE!');
    const grids = args.map(node => productGrid(node, current, context));
    if (!grids.every(grid=>grid.kind!=='error')) return grids.find(grid=>grid.kind==='error') ?? error('#VALUE!');
    const first = grids[0];
    if(!first) return error('#VALUE!');
    // P1 §18.17.7.309. Office's #VALUE! deviation is documented in
    // MS-OI29500 §2.1.1049.
    if (!grids.every(grid => sameGrid(grid, first))) return error('#NUM!');
    const keys = gridKeys(grids);
    const product = (index: number) => {
        let result = 1;
        for (const grid of grids) {
            const value = gridCell(grid, index);
            if (value.kind === 'error') return value;
            result *= value.kind === 'number' ? value.value : 0;
        }
        return result;
    };
    const remaining = first.rows * first.columns - keys.size;
    const defaultProduct = remaining ? product(-1) : 0;
    if (typeof defaultProduct !== 'number') return defaultProduct;
    const sum = new NumericSum();
    sum.add(remaining * defaultProduct);
    for (const index of keys) {
        const value = product(index);
        if (typeof value !== 'number') return value;
        sum.add(value);
    }
    return finiteNumber(sum.total());
}

function evaluatePairedSquares(operation: (left:number, right:number) => number, args: readonly FormulaExpression[], current: ReferenceSheet, context: CalculationContext) {
    if (args.length !== 2) return error('#VALUE!');
    const left=productGrid(formulaArgument(args,0),current,context);
    const right=productGrid(formulaArgument(args,1),current,context);
    if (left.kind === 'error') return left;
    if (right.kind === 'error') return right;
    const size = left.rows * left.columns;
    if (size !== right.rows * right.columns) return error('#N/A');
    const keys = gridKeys([left, right]);
    const paired = (index: number) => {
        const x = gridCell(left, index);
        const y = gridCell(right, index);
        if (x.kind === 'error') return x;
        if (y.kind === 'error') return y;
        return x.kind === 'number' && y.kind === 'number' ? operation(x.value, y.value) : 0;
    };
    const remaining = size - keys.size;
    const empty = remaining ? paired(-1) : 0;
    if (typeof empty !== 'number') return empty;
    const result = new NumericSum();
    result.add(empty * remaining);
    for (const index of keys) {
        const value = paired(index);
        if (typeof value !== 'number') return value;
        result.add(value);
    }
    return finiteNumber(result.total());
}

function escapeRegularExpression(value: string) {
    return value.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
}

function lookupResult(value: FormulaValue) {
    return value.kind === 'blank' ? number(0) : value;
}

function lookupVector(grid: ValueGrid, horizontal: boolean, offset = 0) {
    return { length: horizontal ? grid.columns : grid.rows,
        get: (index: number) => gridCell(grid, horizontal ? offset * grid.columns + index : index * grid.columns + offset) };
}

const lookupTypeOrder:Record<FormulaValue['kind'],number> = { number:0,text:1,boolean:2,blank:3,error:4,
    array:NaN,sparse:NaN,entity:NaN,lambda:NaN,reference:NaN };
function compareLookupValue(value: FormulaValue, key: FormulaValue) {
    if (value.kind !== key.kind || value.kind === 'error') return undefined;
    if (value.kind === 'blank') return 0;
    return value.kind === 'text' ? value.value.localeCompare(String(key.value), 'und', { sensitivity: 'accent' })
        : Number(value.value) - Number(key.value);
}

function lookupPosition(lookup: FormulaValue, vector:ReturnType<typeof lookupVector>, matchMode: number, searchMode: number) {
    const wildcard = matchMode === 2 && lookup.kind === 'text' ? wildcardExpression(lookup.value) : undefined;
    const direction = searchMode < 0 ? -1 : 1;
    const binary = Math.abs(searchMode) === 2 && !wildcard;
    let low = 0;
    let high = vector.length - 1;
    let best = -1;
    while (low <= high) {
        const index = binary ? Math.floor((low + high) / 2) : direction > 0 ? low : high;
        const value = vector.get(index);
        const comparison = compareLookupValue(value, lookup);
        if (wildcard ? value.kind === 'text' && wildcard(value.value) : comparison === 0) return index;
        if (comparison!==undefined && (matchMode === -1 && comparison < 0 || matchMode === 1 && comparison > 0)
            && (best < 0 || matchMode * (compareLookupValue(value, vector.get(best))??NaN) < 0)) best = index;
        const order = comparison ?? lookupTypeOrder[value.kind] - lookupTypeOrder[lookup.kind];
        if (binary ? direction * order < 0 : direction > 0) low = index + 1;
        else high = index - 1;
    }
    return best;
}

function evaluateLookupFunction(call: FormulaCall, current: ReferenceSheet, context: CalculationContext, asReference: true): Exclude<ReferenceResult,string>;
function evaluateLookupFunction(call: FormulaCall, current: ReferenceSheet, context: CalculationContext, asReference?: false): FormulaValue;
function evaluateLookupFunction({ name, arguments: args }: FormulaCall, current: ReferenceSheet, context: CalculationContext, asReference=false): Exclude<ReferenceResult,string>|FormulaValue {
    const limits: Record<string,[number,number]> = { MATCH: [2, 3], XMATCH: [2, 4], LOOKUP: [2, 3], VLOOKUP: [3, 4], HLOOKUP: [3, 4], XLOOKUP: [3, 6] };
    const bounds=limits[name];
    if (!bounds) return error('#NAME?');
    const [minimum,maximum]=bounds;
    if (args.length < minimum || args.length > maximum || formulaArgument(args, 1).kind === 'missing') return error('#VALUE!');
    const key = lookupArgument(args[0], current, context) ?? blank();
    if (key.kind === 'error') return key;
    const lookup = name === 'XLOOKUP' && formulaArgument(args, 0).kind === 'missing' ? key : lookupResult(key);
    const grid = formulaGrid(formulaArgument(args, 1), current, context);
    if (grid.kind === 'error') return grid;
    const third = () => lookupArgument(args[2], current, context);
    const fourth = () => lookupArgument(args[3], current, context);
    const legacyTable = name === 'VLOOKUP' || name === 'HLOOKUP';
    if (legacyTable) {
        const requested = third();
        const range = fourth();
        if (requested?.kind === 'error' || range?.kind === 'error') return requested?.kind === 'error' ? requested : range;
        const index = integerArgument(requested);
        if (index === undefined || (index) < 1) return error('#VALUE!');
        const horizontal = name === 'HLOOKUP';
        if (index > (horizontal ? grid.rows : grid.columns)) return error('#REF!');
        const approximate = referenceFlag(range);
        const position = lookupPosition(lookup, lookupVector(grid, horizontal), approximate ? -1 : 2, approximate ? -1 : 1);
        return position < 0 ? error('#N/A') : lookupResult(lookupVector(grid, horizontal, (index) - 1).get(position));
    }

    const horizontal = grid.columns > grid.rows;
    const vector = lookupVector(grid, horizontal);
    const isVector = grid.rows === 1 || grid.columns === 1;
    if (!isVector && (name !== 'LOOKUP' || args.length === 3)) return error('#N/A');
    if (name === 'LOOKUP') {
        const position = lookupPosition(lookup, vector, -1, -1);
        if (position < 0) return error('#N/A');
        if (!args[2] || args[2].kind === 'missing') {
            return lookupResult(lookupVector(grid, horizontal, (horizontal ? grid.rows : grid.columns) - 1).get(position));
        }
        const result = formulaGrid(args[2], current, context);
        if (result.kind === 'error') return result;
        if (result.rows > 1 && result.columns > 1 || result.rows * result.columns !== vector.length) return error('#N/A');
        return lookupResult(gridCell(result, position));
    }

    const mode = name === 'XLOOKUP' ? lookupArgument(args[4], current, context) : third();
    const direction = name === 'XLOOKUP' ? lookupArgument(args[5], current, context) : name === 'XMATCH' ? fourth() : undefined;
    if (mode?.kind === 'error' || direction?.kind === 'error') return mode?.kind === 'error' ? mode : direction;
    const match = integerArgument(mode, name === 'MATCH' ? 1 : 0);
    if (name === 'MATCH') {
        if (match===undefined || ![0, 1, -1].includes(match)) return error('#NUM!');
        const position = lookupPosition(lookup, vector, match === 0 ? 2 : -match, match === 0 ? 1 : -1);
        return position < 0 ? error('#N/A') : number(position + 1);
    }
    const search = integerArgument(direction, 1);
    if (match===undefined || search===undefined || ![0, 1, -1, 2].includes(match) || ![1, -1, 2, -2].includes(search)) return error('#VALUE!');
    const position = lookupPosition(lookup, vector, match, search);
    if (name === 'XMATCH') return position < 0 ? error('#N/A') : number(position + 1);
    if (formulaArgument(args, 2).kind === 'missing') return error('#VALUE!');
    // Resolve the selected row/column before dereferencing. This preserves the
    // range for ROW/ISREF and avoids reading unrelated results (e.g. blocked data).
    const areas = calculationReference(formulaArgument(args, 2), current, context);
    if (areas?.kind === 'error') return areas;
    if ((areas?.length ?? 0) > 1) return error('#VALUE!');
    const source = areas?.[0];
    if (source) {
        const length = horizontal ? source.right - source.left + 1 : source.bottom - source.top + 1;
        if (length !== vector.length) return error('#VALUE!');
        if (position >= 0) {
            const selected = horizontal
                ? { ...source, left:source.left+position, right:source.left+position }
                : { ...source, top:source.top+position, bottom:source.top+position };
            if (asReference) return [selected];
            return lookupResult(readReferenceAreas([selected],context,xlsxAreaSize(selected) === 1));
        }
    }
    if (position < 0) {
        if (!args[3] || args[3].kind === 'missing') return error('#N/A');
        return asReference ? calculationReference(args[3], current, context) : evaluateAst(args[3], current, context);
    }
    if (asReference) return;
    const result = formulaGrid(formulaArgument(args, 2), current, context);
    if (result.kind === 'error') return result;
    if ((horizontal ? result.columns : result.rows) !== vector.length) return error('#VALUE!');
    if ((horizontal ? result.rows : result.columns) === 1) return lookupResult(gridCell(result, position));
    return array(horizontal
        ? Array.from({ length: result.rows }, (_, row) => [lookupResult(gridCell(result, row * result.columns + position))])
        : [Array.from({ length: result.columns }, (_, column) => lookupResult(gridCell(result, position * result.columns + column)))]);
}

function evaluateLet(args: readonly FormulaExpression[], sheet: ReferenceSheet, context: CalculationContext): FormulaValue {
    if (args.length < 3 || args.length > 253 || args.length % 2 === 0) return evaluatedError('#VALUE!');
    const lexical = new Map(context.lexical);
    const inside = { ...context, lexical };
    for (let index = 0; index < args.length - 1; index += 2) {
        const name = xlsxParameterName(formulaArgument(args, index));
        if (!name) return evaluatedError('#VALUE!');
        lexical.set(name,evaluateAst(formulaArgument(args, index+1),sheet,inside));
    }
    return evaluateAst(formulaArgument(args,args.length-1),sheet,inside);
}

function createLambda(args: readonly FormulaExpression[],sheet: ReferenceSheet,context: CalculationContext): FormulaValue {
    if (!args.length || args.length > 254) return evaluatedError('#VALUE!');
    const params = args.slice(0,-1).map(xlsxParameterName);
    if (params.some(param=>param===undefined) || new Set(params).size !== params.length) return evaluatedError('#VALUE!');
    return {kind:'lambda',params:params.filter(param=>param!==undefined),body:formulaArgument(args,args.length-1),sheet,lexical:new Map(context.lexical)};
}

function invokeLambda(closure: FormulaValue, values: FormulaValue[], context: CalculationContext): FormulaValue {
    if (closure.kind === 'error') return closure;
    if (closure.kind !== 'lambda' || values.length !== closure.params.length) return evaluatedError('#VALUE!');
    const depth = (context.lambdaDepth ?? 0) + 1;
    if (depth > 128) return evaluatedError('#NUM!');
    const lexical = new Map<string,FormulaValue>(closure.lexical);
    closure.params.forEach((name: string,index: number) => lexical.set(name,requiredValue(values,index)));
    return evaluateAst(closure.body,closure.sheet,{ ...context,lexical,lambdaDepth:depth });
}

function evaluateLambdaArray(ast: FormulaCall, sheet: ReferenceSheet, context: CalculationContext): FormulaValue {
    const { name, arguments: args } = ast;
    const map = name === 'MAP';
    if (args.length < 2 || !map && args.length !== 2) return evaluatedError('#VALUE!');
    const closure = evaluateAst(formulaArgument(args,args.length-1),sheet,context);
    if (closure.kind === 'error') return closure;
    if (closure.kind !== 'lambda' || closure.params.length !== (map ? args.length-1 : 1)) return evaluatedError('#VALUE!');
    const inputs = args.slice(0,-1).map((argument) => evaluateAst(argument,sheet,{ ...context,arrayMode:true }));
    const failure = inputs.find((value) => value.kind === 'error');
    if (failure) return failure;
    if (inputs.some((value) => value.kind === 'sparse')) return evaluatedError('#CALC!');
    const matrices = inputs.map(valueRows);
    const first = matrices[0];
    if (!first) return evaluatedError('#VALUE!');
    const rows = first.length;
    const firstRow = first[0];
    const columns = firstRow?.length;
    if (!rows || !columns || rows * columns > MAX_DENSE_CELLS
        || matrices.some((matrix) => matrix.length !== rows || matrix[0]?.length !== columns)) return evaluatedError('#VALUE!');
    const invoke = (values: FormulaValue[]) => {
        const value = invokeLambda(closure,values,context);
        return value.kind === 'array' || value.kind === 'sparse' || value.kind === 'lambda' ? evaluatedError('#CALC!') : value;
    };
    if (map) return array(first.map((row,rowId) => row.map((_value,columnId) => invoke(matrices.map((input) => requiredValue(itemAt(input, rowId),columnId))))));
    if (name === 'BYROW') return array(first.map((row) => [invoke([array([row])])]));
    return array([firstRow.map((_value,columnId) => invoke([array(first.map((row) => [requiredValue(row,columnId)]))]))]);
}

function valueMatrix(value: FormulaValue) {
    return value.kind === 'array' ? value.rows : [[value]];
}

function integerArgument(value: FormulaValue|undefined, fallback?: number) {
    if (value === undefined) return fallback;
    const numeric = toNumber(scalar(value));
    return numeric === undefined || !Number.isFinite(numeric) ? undefined : Math.trunc(numeric);
}

function evaluateName(node: {name:string; sheet?:string}, current: ReferenceSheet, context: CalculationContext) {
    const local = node.sheet === undefined && context.lexical?.get(lexicalXlsxName(node.name));
    if (local) return local;
    const name = resolveXlsxName(node, current, context.referenceContext);
    if (!name?.expression) return context.retiredDefinedNames?.has(node.name.toLocaleLowerCase('und'))
        ? evaluatedError('#NAME?') : error('#NAME?');
    if (context.namesInProgress.has(name.definition.id)) return error('#NUM!');
    context.namesInProgress.add(name.definition.id);
    try {
        return evaluateAst(name.expression, name.target, context);
    }
    catch {
        return error('#NAME?');
    }
    finally {
        context.namesInProgress.delete(name.definition.id);
    }
}
function contentValue(content: CellContent | undefined, sharedStrings: StringTable, dateSystem: XlsxDateSystem): FormulaValue {
    if (!content) return blank();
    if (content.kind === 'number') return 'preferredFormat' in content && typeof content.preferredFormat === 'string' ? { ...content, preferredFormat:content.preferredFormat } : number(content.value);
    if (content.kind === 'boolean') return boolean(content.value);
    // A cell with t="e" carries an error value. Unresolved dependencies
    // are tracked separately by evaluateCell, even if a display cache exists.
    if (content.kind === 'error') return evaluatedError(content.code);
    if (content.kind === 'formulaString') return text(content.value);
    if (content.kind === 'inlineString') return text('text' in content.value ? content.value.text : content.value.runs.map(run => run.text).join(''));
    if (content.kind === 'sharedString') return text(sharedStrings[content.index]?.text ?? '');
    if (content.kind === 'date') {
        try { return number(xlsxIsoDateSerial(content.iso, dateSystem)); }
        catch { return error('#NUM!'); }
    }
    if (content.kind === 'serialDateTime') return number(xlsxDateTimeToSerial(content.value, dateSystem));
    if (content.kind === 'time') return number(xlsxTimeToSerial(content.value));
    return blank();
}
function dateFunction(values: (number|undefined)[], dateSystem: XlsxDateSystem) {
    const [y,m,d]=values;
    if (values.length !== 3 || y===undefined || m===undefined || d===undefined) return error('#VALUE!');
    const year=Math.trunc(y), month=Math.trunc(m), day=Math.trunc(d);
    if (year < 0 || year >= 10_000) return error('#NUM!');
    // P1 §18.17.7.74 maps only 0..99 in the Strict 1900 calendar.
    // The compatibility calendar and 1904 preserve Office's 0..1899 rule.
    const actualYear = year < (dateSystem === 'strict1900' ? 100 : 1900) ? year + 1900 : year;
    const first = new Date(Date.UTC(actualYear, month - 1, 1));
    try {
        // A month outside the supported years can still normalize to an in-range
        // date, for example DATE(9999,13,0). Validate the final date in that case.
        if (first.getUTCFullYear() <= 9999 && first.getUTCFullYear() >= (dateSystem === '1900' ? 1900 : 1)) {
            const serial = xlsxDateTimeToSerial({ year: first.getUTCFullYear(), month: first.getUTCMonth() + 1, day: 1 }, dateSystem) + day - 1;
            xlsxSerialToDateTime(serial, dateSystem);
            return number(serial);
        }
        const normalized = new Date(Date.UTC(actualYear, month - 1, day));
        return number(xlsxDateTimeToSerial({ year: normalized.getUTCFullYear(), month: normalized.getUTCMonth() + 1, day: normalized.getUTCDate() }, dateSystem));
    }
    catch { return error('#NUM!'); }
}
function timeFunction(values: (number|undefined)[]) {
    const [hour,minute,second]=values;
    if (values.length !== 3 || hour===undefined || minute===undefined || second===undefined) return error('#VALUE!');
    if ([hour,minute,second].some(value=>value<0 || value>32767)) return error('#NUM!');
    const seconds = Math.trunc(hour) * 3600 + Math.trunc(minute) * 60 + Math.trunc(second);
    return number((seconds % 86400) / 86400);
}
function volatileDate(kind: string, context: CalculationContext) {
    if (typeof context.clock?.now !== 'function') return error('#BLOCKED!');
    const value = context.clock.now();
    const date = { year: value.getFullYear(), month: value.getMonth() + 1, day: value.getDate() };
    const time = kind === 'TODAY' ? {} : { hour: value.getHours(), minute: value.getMinutes(), second: value.getSeconds(),
        nanosecond: value.getMilliseconds() * 1_000_000 };
    try { return number(xlsxDateTimeToSerial({ ...date, ...time }, xlsxCalendarSystem(context.workbook))); }
    catch { return error('#NUM!'); }
}
function randomNumber(context: CalculationContext) {
    if (typeof context.random !== 'function') return error('#BLOCKED!');
    const value = context.random();
    return Number.isFinite(value) && value >= 0 && value < 1 ? number(value) : error('#NUM!');
}
function randomBetween(minimum: number, maximum: number, context: CalculationContext) {
    minimum = Math.ceil(minimum);
    maximum = Math.floor(maximum);
    if (maximum < minimum) return error('#NUM!');
    const random = randomNumber(context);
    if (random.kind === 'error') return random;
    const width=maximum-minimum+1;
    const value=Number.isFinite(width)?Math.floor(random.value*width)+minimum:
        Math.floor((1-random.value)*minimum+random.value*maximum);
    return finiteNumber(Math.min(maximum,Math.max(minimum,value)));
}
function finiteNumber(value: number) {
    return Number.isFinite(value) ? number(value === 0 ? 0 : value) : error('#NUM!');
}
function requiredValue(values:readonly FormulaValue[],index:number):FormulaValue {
    const value=values[index];
    if(!value)throw new RangeError('Missing XLSX function operand');
    return value;
}
function flatten(values: FormulaValue[]) {
    return values.flatMap((value) => value.kind === 'array' ? value.rows.flat() : value.kind === 'sparse' ? value.values : [value]);
}
function scalar(value: FormulaValue):FormulaValue {
    return value.kind === 'array' ? value.rows[0]?.[0] ?? blank() : value.kind === 'sparse' ? value.first : value;
}
function numericResult(value: FormulaValue, operation:(n:number)=>number) {
    const numeric = toNumber(value);
    if (numeric === undefined) return error('#VALUE!');
    const result = operation(numeric);
    return Number.isFinite(result) ? number(result) : error('#NUM!');
}
function toNumber(value: FormulaValue) {
    if (value.kind === 'number') return value.value;
    if (value.kind === 'boolean') return value.value ? 1 : 0;
    if (value.kind === 'blank') return 0;
    if (value.kind === 'text' && value.value.trim() && Number.isFinite(Number(value.value))) return Number(value.value);
    return undefined;
}
function toBoolean(value: FormulaValue) {
    if (value.kind === 'boolean') return value.value;
    if (value.kind === 'number') return value.value !== 0;
    if (value.kind === 'text') return value.value.length > 0;
    return false;
}
function toText(value: FormulaValue) {
    if (value.kind === 'text' || value.kind === 'entity') return value.value;
    if (value.kind === 'number') return String(value.value);
    if (value.kind === 'boolean') return value.value ? 'TRUE' : 'FALSE';
    if (value.kind === 'error') return value.code;
    return '';
}
// External treats 1+2E-15 as 1 and distinguishes 1+5E-15. No absolute floor:
// a small nonzero value still differs from zero, regardless of its display format.
function compareNumbers(a: number, b: number) {
    const difference = a - b;
    return Math.abs(difference) <= 2e-15 * Math.max(Math.abs(a), Math.abs(b)) ? 0 : difference;
}
function compareValues(left: FormulaValue, right: FormulaValue) {
    const leftNumber = toNumber(left);
    const rightNumber = toNumber(right);
    if (leftNumber !== undefined && rightNumber !== undefined) return compareNumbers(leftNumber, rightNumber);
    return toText(left).localeCompare(toText(right), 'und', { sensitivity: 'base' });
}
function blank() { return Object.freeze({ kind: 'blank' }); }
// FORMATNUMBER carries presentation on the numeric value. Arithmetic
// creates a fresh number and therefore does not inherit this preference.
function withPreferredFormat(value: FormulaValue, format?:FormulaValue) {
    if (format?.kind === 'error') return format;
    if (value.kind === 'sparse') return evaluatedError('#CALC!');
    const code = format?.kind === 'blank' ? undefined : format?.value;
    if (code !== undefined) {
        if (format?.kind !== 'text' || typeof code!=='string') return error('#VALUE!');
        try { parseXlsxNumberFormat(code); } catch { return error('#VALUE!'); }
    }
    const apply = (item: FormulaValue) => {
        if (item.kind === 'blank') item = number(0);
        if (item.kind !== 'number') return item;
        const { preferredFormat, ...original } = item;
        return Object.freeze(code === undefined ? original : { ...original, preferredFormat: code });
    };
    return value.kind === 'array' ? array(value.rows.map((row) => row.map(apply))) : apply(value);
}
function number(value: number) { return Object.freeze({ kind: 'number', value }); }
function text(value: string) { return Object.freeze({ kind: 'text', value }); }
function boolean(value: boolean) { return Object.freeze({ kind: 'boolean', value }); }
function error(code: string) { return Object.freeze({ kind: 'error', code }); }
function evaluatedError(code: string) { const value = error(code); evaluatedErrors.add(value); return value; }
function array<T extends FormulaValue>(rows: readonly (readonly T[])[]) { return Object.freeze({ kind: 'array', rows: Object.freeze(rows.map((row) => Object.freeze(row))) }); }
