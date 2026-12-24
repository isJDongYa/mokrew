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
import type { XlsxCellReference, XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import type {
    FormulaExpression, XlsxCellContentModel, XlsxTypedCellContentEdit, XlsxWorkbookSheetModel,
    XlsxWorksheetCellModel, XlsxWorksheetModel, XlsxWorksheetRowModel, XlsxFormulaMembershipModel, XlsxCellFormulaModel,
} from './spreadsheetTypes.js';
import type { ReferenceArea, createXlsxReferenceContext } from './formulaAreas.js';
import type { XlsxFormulaEnvironment } from './formulaInformation.js';
import type { ScalarLiteral } from './formulaDynamicArrays.js';
import type { ForecastInput } from './formulaForecast.js';
import type { createXlsxLocalCubeEvaluator } from './localCubeFormula.js';
import type { parseXlsxWorkbookModel } from './workbookModel.js';

export type CalendarWorkbook = {
    sheets: readonly XlsxWorkbookSheetModel[];
    properties: {dateSystem:'1900'|'1904'};
    definedNames?: readonly { id:string; name:string; type:string; formula:string; hidden?:boolean; comment?:string;
        scope:{kind:string;sheetId?:string} }[];
    advancedData?: import('./pivotResultTypes.js').Catalog;
    views?: readonly {activeSheet?:number}[];
    calculation?: {mode?:string; iterate?:boolean; iterationCount?:number; iterationDelta?:number};
    localCubes?: ReturnType<typeof parseXlsxWorkbookModel>['localCubes'];
    conformance?:string;
};
export type CalculationCell = Pick<XlsxWorksheetCellModel,'row'|'column'|'reference'|'displayImage'|'metadata'|'valueMetadataIndex'|'formulaMembership'> & {content?:CellContent;formula?:CellFormula};
type CellFormula = XlsxCellFormulaModel | {kind:'normal';text:string};
export type CalculationSheet = Pick<XlsxWorksheetModel,'partPath'|'protection'|'mergedRanges'|'views'|'format'|'autoFilter'> & {
    rows:readonly (Pick<XlsxWorksheetRowModel,'id'|'index'> & Partial<XlsxWorksheetRowModel>)[];
    cellPresentations:ReadonlyMap<string,{resolvedStyle?:{protection?:{locked?:boolean; hidden?:boolean};
        alignment?:{horizontal?:string}; numberFormat?:{code?:string}}}>;
    tables?:readonly (Omit<import('./formulaAreas.js').ReferenceTable,'columns'> & {
        id:string; numericId:number; columns:readonly {id:number;name:string}[];
        filter?:{reference:string;columns:readonly {columnId:number;criteria?:import('./spreadsheetTypes.js').XlsxFilterCriteria}[]};
    })[];
    cells:readonly CalculationCell[];
    columnRanges:readonly Pick<XlsxWorksheetModel['columnRanges'][number],'min'|'max'|'width'|'styleIndex'>[];
    opaqueSource?: boolean;
    pages?: {formulas: number};
    missingArrays?: readonly string[];
};
export type ReferenceSheet = {sheet: XlsxWorkbookSheetModel; model: CalculationSheet};
export type CellContent = XlsxCellContentModel | XlsxTypedCellContentEdit;
export type CellPosition = XlsxCellReference & {reference: string; formula?:CellFormula; content?:CellContent};
export type StringTable = readonly {text?: string; phoneticRuns?: readonly {text:string}[]}[];
type ValueProperties = {
    code?: string;
    value?: string | number | boolean;
    fields?: Map<string, FormulaValue>;
    fieldNames?: Map<string, string>;
    preferredFormat?: string;
    iconIndex?: number;
    linked?: boolean;
    omitted?: boolean;
};
export type Atom = ValueProperties & (ScalarLiteral | {kind:'entity'; value:string}
    | {kind:'lambda'; params:string[]; body:FormulaExpression; sheet:ReferenceSheet; lexical: Map<string, FormulaValue>});
export type FormulaValue = Atom | ValueProperties & (
    | {kind:'array'; rows:readonly (readonly FormulaValue[])[]}
    | {kind:'sparse'; values:FormulaValue[]; implicitBlanks:number; first:FormulaValue}
    | {kind:'reference'; key:string}
);
export type ErrorValue = {kind:'error'; code:string};
export type NumericValue = {kind:'number'; value:number};
type FormulaSource = {text?: string; ast?: FormulaExpression; error?: ErrorValue};
export type FormulaBinding = FormulaSource & { item:ReferenceSheet; cell: CalculationCell & {formula:CellFormula} };
export type FormulaLocation = FormulaSource & XlsxCellReference & {sheetId:string};
export type Graph = Map<string,readonly string[]>;
export type WideRanges = Map<string,{key:string; area:ReferenceArea}[]>;
export type DependencyAreas = Map<string,readonly ReferenceArea[]>;
export type ResolvedAreas = Map<string,Map<string,ReferenceArea>>;
export type Address = readonly [string,string];
export type CalculationIssue = {
    kind:string; cell:string; sheetId?:string; code?:string; name?:string; formula?:string;
    message?:string; iterations?:number; delta?:number; tolerance?:number; members?:number;
};
export type Versions = {locale?:string; file:string; clock?:string|number; random?:string|number; external?:string|number};
export type BindingPlan = {
    formulas:Map<string,FormulaLocation>; versions:Versions; sensitive:Map<keyof Versions,Address[]>;
    scalarCaches:boolean; graph: Graph; reverseGraph:Graph; dependencyAreas:DependencyAreas; wideRanges:WideRanges;
    volatileReferences:Address[]; volatileInputs:boolean; diagnostics:CalculationIssue[];
};
type Observation =
    | {stage:'bound'; formulas:number; parsed:number; reverseKeys:number}
    | {stage:'propagated'; roots?:number; targets:number}
    | {stage:'claimed'; key:string; ready:boolean}
    | {stage:'evaluated'; key:string}
    | {stage:'complete'; executions:number; unavailable:number};
export interface CalculationOptions {
    references?: readonly Address[];
    bindingPlan?:BindingPlan;
    captureBindings?:(plan:BindingPlan)=>void;
    signal?:AbortSignal;
    sheetId?:string;
    snapshot?:boolean;
    skipDataTables?:boolean;
    preserveUnavailable?:boolean;
    unavailableCache?:(key:string,cell:CalculationCell,reason:Reason)=>CellContent|undefined;
    observeCalculation?:(event:Observation)=>void;
    onProgress?:(event:{phase:string; completed:number; total?:number})=>void;
    clock?:{now:()=>Date};
    random?:()=>number;
    retiredDefinedNames?:ReadonlySet<string>;
    trialRules?:TrialRules;
    formulaTrace?:{sheetId:string; reference:string; steps:{depth:number;expression:string;result:string;kind:string}[];limit:boolean};
    formulaEnvironment?:XlsxFormulaEnvironment;
    numberFormatRanges?:readonly {sheetId:string;range:Pick<XlsxCellRangeReference,'start'|'end'>;format:{source:string}}[];
    visibleCell?:{sheetId:string;reference:string};
    recentCell?:Address;
    linkedSource?:{index:string|number; worksheets:ReadonlyMap<string,CalculationSheet>;sharedStrings:StringTable};
}
export type ArrayMember = { key:string; sheetId:string; reference:string; column:number; row:number;
    membership?:XlsxFormulaMembershipModel };
export type Follower = ArrayMember & {result:FormulaValue};
export type Blocker = { kind:string; cell?:string; owner?:string; edge?:string; overflowRows?:number;
    overflowColumns?:number; range?:string; id?:string };
export type SpillSource = {sheetId:string; anchor:string; rows:number; columns:number; blocked:boolean; blocker?:Blocker};
export type Reason = {code:string; source?:string; dependency?:string; name?:string; volatile?:boolean};
export type Pending = {reason?:Reason;volatile?:boolean};
export type SolverReport = Readonly<Record<string,string|number|boolean|undefined>>;
export interface CalculationContext extends CalculationOptions {
    workbook:CalendarWorkbook;
    sharedStrings:StringTable;
    formulas:Pick<Map<string, FormulaBinding>, 'has'|'get'>;
    graph:Graph;
    results:Map<string,FormulaValue>;
    storedValue:(key:string)=>FormulaValue|undefined;
    state:Map<string,'visiting'|'done'>;
    order:string[];
    diagnostics:CalculationIssue[];
    sheetById:Map<string,ReferenceSheet>;
    referenceContext:ReturnType<typeof createXlsxReferenceContext<ReferenceSheet>>;
    solverReports:Map<string,SolverReport>;
    observe?:CalculationOptions['observeCalculation'];
    resolvedAddresses?:ResolvedAreas;
    fieldErrors:WeakMap<FormulaValue,{owner?:string; field:string}>;
    forecastCache:NonNullable<ForecastInput['cache']>;
    legacyArrays:Map<string,ArrayMember[]>;
    legacyArrayMembers:Map<string,string>;
    dynamicArrays:Map<string,ArrayMember[]>;
    dynamicRanges:Map<string,string>;
    spillBlockers:Map<string,string[]>;
    spillSources:Map<string,SpillSource>;
    arrayFollowers:Map<string,Follower>;
    unavailable:Set<string>;
    unavailableDetails:Map<string,Reason>;
    namesInProgress:Set<string>;
    entityResults:Map<string,FormulaValue>;
    hyperlinkTargets:Map<string,string>;
    unavailableCubeInputs?:WeakSet<FormulaValue>;
    localCube?:ReturnType<typeof createXlsxLocalCubeEvaluator>;
    callDepth?:number;
    draining?:boolean;
    previewing?:boolean;
    sparseOperand?:FormulaExpression;
    traceDepth?:number;
    arrayMode?:boolean;
    scalarRanges?:ReturnType<typeof import('./formulaResult.js').scalarFormulaContext>['ranges'];
    lexical?:Map<string,FormulaValue>;
    lambdaDepth?:number;
    iterationGuesses?:ReadonlyMap<string,NumericValue>;
    ownerKey?:string;
    cell?:CellPosition;
    pending?:Pending;
}

export type TrialCall={name:string;namespace?:string;arguments?:readonly {kind:string;value?:unknown;rows?:readonly (readonly unknown[])[]}[]};
export interface TrialRules {
  readonly functions?: (name:string)=>'unrecognized'|undefined;
  readonly call?: (node:TrialCall)=>string|undefined;
  readonly indirect?: 'A1'|'R1C1';
  readonly cache?: 'keep-unavailable'|'report-error';
}
