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
type SourceEdit = import('./sourceCommands.js').SourceEdit;
type WorkbookCommand = import('./workbook.js').WorkbookCommand;
type EditMetadata = {
  readonly unlockTicket?:string;
  readonly formulaViewport?:{sheetId:string;reference:string};
  readonly validationApproval?: {generation:number;command:string;proof?:string;plan?:string};
  readonly xlsxInteraction?:{id:string;replace?:boolean};
  readonly revisionIdentity?:{guid:string;dateTime:string;author:string};
  readonly preconditions?: NonNullable<Parameters<typeof import('./handles.js').checkCellConditions>[1]['preconditions']>;
  readonly expectedColumns?:number;
  readonly sourceSha256?:string;
};
export type SingleEdit = (
  | SourceEdit
  | Exclude<WorkbookCommand,{kind:SourceEdit['kind']}>
  | {kind:'document.removeDigitalSignatures'}
  | {kind:'workbook.captureRtd';payload:string}
  | {kind:'sheet.recalculate';sheetId:string}
) & EditMetadata;
export type BatchEdit = {kind:'document.batch';commands:readonly SingleEdit[]} & EditMetadata;
export type SpreadsheetEdit = SingleEdit | BatchEdit;
