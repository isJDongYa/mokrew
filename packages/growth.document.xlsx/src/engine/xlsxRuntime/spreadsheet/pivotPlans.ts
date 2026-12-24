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
import type { PivotCache, PivotCatalog, PivotTable } from './advancedData.js';
import type { PivotDefinitionEdit, PivotValue, ReportCell } from './gridEdits.js';
import type { XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import type { SpreadsheetDataToolView, ToolCell, ToolSheet, XlsxConnectionModel, XlsxPivotCacheModel, XlsxExtensionCatalogModel } from './spreadsheetTypes.js';

export type PivotGroupSettings = {
  field:number;unit:string;name?:string;members?:string[];start?:number;end?:number;interval?:number;
};
export type PivotGrouping = {
  field:number;unit:string;labels:string[];interval?:number;start?:number|string;end?:number|string;
  label(value:PivotValue):Extract<PivotValue,{kind:'text'}>;
  position(value:PivotValue):number;
};
export type PivotPresentation = {
  rowGrandTotals:boolean;columnGrandTotals:boolean;rowSort:string;columnSort:string;
  showDrill:boolean;showHeaders:boolean;repeatLabels?:boolean;layout:string;style?:PivotTable['style'];
  caption:string;valueCaption?:string;summary:string;summaryTop?:boolean;showAll?:boolean;
  insertBlankRow?:boolean;insertPageBreak?:boolean;showDataAs:string;baseField:number;
  baseItem:number;numberFormatId:number;filter:number|null;selected:number|null;
};
export type PivotSelectors = {
  rowField?:number|null;columnField?:number|null;valueField?:number|null;subtotal?:string;
};
export type PivotRequest = PivotSelectors & {
  kind?:string;view?:string;sheetId?:string;sourceSheetId?:string;sourceTableId?:string;
  range?:string;name?:string;destination?:string;cell?:string;pivotId?:string;
  querySource?:{spec:string;connectionId?:number;values:readonly (readonly (string|number|boolean|null)[])[];blank?:boolean};
  queryFields?:{digest:string;row:number|null;column:number|null;value:number|null;subtotal:string;filter?:number|null;selected?:number[]|null};
  grouping?:PivotGroupSettings|null;presentation?:Partial<PivotPresentation>;isolate?:boolean;separateCache?:boolean;
  sourceRange?:string;controlPart?:string;filters?:readonly {field:number;items:number[]}[];
};
export type PivotDataSource = {
  source: {id:string;name:string;kind?:never;connectionId?:never} | {kind:'external';connectionId:number};
  headers:string[];records:PivotValue[][];range?:XlsxCellRangeReference;tableName?:string;
};
export type PivotEditing = {
  table:PivotTable; data:PivotDataSource; shared:PivotValue[][];allRows?:PivotValue[][];
  grouping?:PivotGrouping|null; presentation?:PivotPresentation; localized?:boolean;
  scope:{
    axisSelections: Map<number,Set<number>>;
    cacheIndex(field:number,value:PivotValue):number;
    cacheSize(field:number):number;
  };
};
export type PivotSheet = Pick<ToolSheet,'id'|'name'|'partPath'|'protection'|'tables'|'mergedRanges'> & {cells:readonly ToolCell[]};
export type PivotDraft = Omit<PivotDefinitionEdit,'kind'|'destinationPart'|'location'> & {
  grouping?:PivotGrouping;
  axisCacheIndexes?:Record<number,number[]>;
  hiddenAxisMembers?:Record<number,number[]>;
  unusedAxisMembers?:Record<number,number[]>;
  baseItem?:number;
  queryPage?:{filter:null;members?:never;hidden?:never}|{filter:number;members:number[];hidden:Set<number>};
};
export type PivotRevisionPlan = PivotDraft & {
  location:string;table:PivotTable;writes:ReportCell[];presentation?:PivotPresentation;writePresentation:boolean;range?:XlsxCellRangeReference;
};
export type PivotRevision = {
  cache:PivotCache;plans:[PivotRevisionPlan,...PivotRevisionPlan[]];preserveCache:boolean;newCacheId?:number;
  queryRows?:(string|number|boolean|null)[][];
  controlUpdates?:Parameters<typeof import('../ast/pivotRefreshLinks.js').refreshSelections>[0];
};
export type PivotWorkbook = {
  sheets:readonly {id:string;name:string;partPath:string;sheetId:number}[];
  advancedData?:PivotCatalog;
  pivotCaches?:readonly XlsxPivotCacheModel[];
  definedNames?:readonly {name:string}[];
  connections?:readonly (XlsxConnectionModel & {localSpec?:string})[];
  extensions?:XlsxExtensionCatalogModel & {pivotRich?:import('./pivotRichInfo.js').PivotRichInfo};
};
export function pivotContext(ast:{workbook:PivotWorkbook;worksheets:SpreadsheetDataToolView['worksheets']}) {
  return {book:ast.workbook,sheets:ast.worksheets,catalog:ast.workbook.advancedData};
}

export function requirePivot<T>(value:T|undefined,reason='The stored PivotTable definition is incomplete.') {
  if (value===undefined) throw new Error(reason);
  return value;
}
export function pivotStructureReference(structure:{reference?:string;range?:string;location?:{reference:string}}) {
  return structure.reference??structure.range??structure.location?.reference;
}
