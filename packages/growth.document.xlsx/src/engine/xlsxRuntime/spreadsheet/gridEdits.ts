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
import type { DataConsolidation } from './consolidation.js';
import type { ScalarLiteral } from './formulaDynamicArrays.js';
import type { XlsxFormulaEdit, XlsxSortStateModel, XlsxTypedCellContentEdit } from './spreadsheetTypes.js';

export type ReportCell = {
  readonly cell: string;
  readonly content: XlsxTypedCellContentEdit;
  readonly formula?: XlsxFormulaEdit;
  readonly styleIndex?: number;
};
export type AnalysisCellsEdit = {
  readonly kind: 'sheet.writeAnalysisCells';
  readonly sheetId: string;
  readonly writes: readonly ReportCell[];
  readonly dataConsolidate?: DataConsolidation;
};

export type RecordTableResize = {
  readonly tablePart?: string;
  readonly previousRange?: string;
  readonly nextRange?: string;
  readonly filterRange?: string;
  readonly tableSort?: XlsxSortStateModel;
  readonly filterSort?: XlsxSortStateModel;
};
export type RecordAppendEdit = RecordTableResize & {
  readonly kind: 'sheet.appendRecordGrid';
  readonly sheetId: string;
  readonly startColumn: number;
  readonly endColumn: number;
  readonly row: number;
  readonly expansion: number;
  readonly styles: Readonly<Record<string,number>>;
  readonly movedStyles: Readonly<Record<string,number>>;
};
export type RowCompactionEdit = RecordTableResize & {
  readonly kind: 'sheet.compactDataRows';
  readonly sheetId: string;
  readonly range: string;
  readonly first: number;
  readonly retained: readonly number[];
  readonly styles: Readonly<Record<string,number>>;
};

// A pivot cache retains dates as typed ISO values even when a report cell
// displays them as labels. Shared item positions are local to one field.
export type PivotValue = ScalarLiteral | { kind:'date'; value:string };
export type PivotData = {
  readonly headers: readonly string[];
  readonly records: readonly (readonly PivotValue[])[];
  readonly shared: readonly (readonly PivotValue[])[];
};
export type PivotDefinitionEdit = PivotData & {
  readonly kind: 'sheet.addPivotDefinition';
  readonly sheetId: string;
  readonly destinationPart: string;
  readonly name: string;
  readonly cacheId: number;
  readonly location: string;
  readonly rowField: number | null;
  readonly columnField: number | null;
  readonly valueField: number | null;
  readonly subtotal: string;
  readonly fieldCaption: string;
  readonly dataCaption: string;
  readonly sourceSheetId?: string;
  readonly sourceSheet?: string;
  readonly sourceRange?: string;
  readonly sourceTableName?: string;
  readonly queryConnectionId?: number;
};
