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
import type { SingleEdit as NativeEdit, BatchEdit } from '../engine/xlsxRuntime/editor/commands.js';
import type { Tab } from '@mokrew/workbench/workbench';
import type { documentImages } from '@mokrew/document/ui/office-images';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { mountSheetView, SheetInputChange, SheetInputResult, SheetViewAnchor } from './sheet-view.js';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeView } from '@mokrew/document/ui/office-workbench';
import type { WorkbookXmlMap, WorkbookXmlValueCommand } from '@mokrew/contracts/spreadsheet-package';
import type { DataContext } from './sheet-local-data.js';
import type { Cell } from './sheet-cell.js';

export type SheetTools = import('@mokrew/document/ui/office-ribbon').OfficeTools<SpreadsheetEdit>;
export type SheetOfficeView = OfficeView<SpreadsheetEdit>;
// Cross-document copies are resolved by the document service before native edits run.
type WorksheetCopy = {kind:'workbook.copyWorksheetFrom';sourceId:string;sourceRevision:number;sheetId:string;name:string;position:number;state?:'visible'|'hidden'|'veryHidden'};
// Model the serialized command object, preserving the required members of each variant.
type CommandFields<T> = { [K in keyof T]: T[K] };
export type SingleEdit = CommandFields<NativeEdit> | WorksheetCopy;
export type SpreadsheetEdit = SingleEdit | (Omit<BatchEdit,'commands'> & {commands:readonly SingleEdit[]});
export type { SourceCommand } from '../engine/xlsxRuntime/spreadsheet/commandProtocol.js';
export type EditOf<K extends SpreadsheetEdit['kind']> = Extract<SpreadsheetEdit, {kind: K}>;
export type SelectedDrawing = Fields & { id: string };

export type SheetWrite = SheetInputChange & { result?: SheetInputResult };
export type SelectionHost = {
  ribbon: HTMLElement;
  app: Workbench;
  host: HTMLElement;
  readonly document: { id: string; revision: number; mode: string; format: string; cursor: number } | undefined;
  readonly selection: SheetSelection | undefined;
  readonly grid: Pick<ReturnType<typeof mountSheetView>, 'selectionAnchor' | 'focus' | 'setPainter' | 'offerPainterChoice' | 'offerFillChoice' | 'locate' | 'trace' | 'hasDraft' | 'selectCellsByCondition'> | undefined;
  readonly signal: AbortSignal | undefined;
  readonly workbook: Fields;
  readonly pending: Promise<unknown>;
  sheets(): Fields[];
  read(fields: Fields, signal?: AbortSignal): Promise<{ document: { revision: number }; content: Fields }>;
  write(command: SpreadsheetEdit, selection?: SheetViewAnchor, input?: SheetWrite, sortOrigin?: SheetViewAnchor): Promise<void>;
  dispatch(command: SpreadsheetEdit): Promise<void>;
  commitInput(wait?: boolean): Promise<void> | undefined;
  scheduleRibbon(): void;
};

export type WorkbookContext = SelectionHost & {
  readonly document: (NonNullable<SelectionHost['document']> & {
    name: string; path?: string; shared?: boolean; clipboardVersion?: string;
  }) | undefined;
  readonly grid: ReturnType<typeof mountSheetView> | undefined;
  readonly remoteRevision: number;
  lifetime: AbortSignal;
  tab: Tab;
  scope: { id: string; workspace: Tab['workspaceId'] };
  documentRoot: HTMLElement;
  storage: string;
  pictureUrl: ReturnType<typeof documentImages>['url'];
};

export type SheetWorkbench = SheetOfficeView & {
  sheetData: (kind:'protection-verifier'|'shareRange'|'surveyIntake'|'selection-sort'|'selection-region'|'table-style-preview'|'grid'|'delimitedTarget',request:Fields) => Promise<Fields>;
  localData:DataContext;
  openSheetWindow?:()=>Promise<void>;
  sheetAttachment: (sheetId:string,drawingId:string) => Promise<void>;
  placeSheetCamera: (selection: SheetSelection, control: HTMLElement) => void;
  sheetCamera: (selection:SheetSelection,source:string,name:string) => Promise<void>;
  sheetMerge: (anchor:HTMLElement,selection:SheetSelection,variant?:'all'|'rows'|'center'|'join'|'equal') => Promise<void>;
  sheetRtd: (anchor: HTMLElement) => void;
  xmlMap: {
    sources: () => Promise<WorkbookXmlMap[]>;
    import: (mapId: string, base64: string) => Promise<{ commands: WorkbookXmlValueCommand[]; matched: number }>;
    export: (mapId: string) => Promise<{ name: string; xml: string }>;
  };
};

export type SheetFillEdit = { mode: 'repeat' | 'linear' | 'growth' | 'date' | 'direction'; direction?:'down'|'right'|'up'|'left'; step?: number; unit?: string;
  visibleOnly?: boolean; range?: string; source?: string };

export type SheetSelectionEdit = { operation: 'to-number' | 'to-text' }
  | { operation: 'insert-text'; text: string; placement: string };

export type SheetSelection = {
  writable?:boolean;
  sheet: string;
  cell: string;
  range: string;
  row: number;
  column: number;
  endRow: number;
  endColumn: number;
  ranges?: readonly string[];
  visibleRange?: string;
  value: string;
  style?: Fields;
  mixedStyles?: readonly string[];
  hyperlink?:Cell['hyperlink'];
  cellControl?:Cell['cellControl'];
};
