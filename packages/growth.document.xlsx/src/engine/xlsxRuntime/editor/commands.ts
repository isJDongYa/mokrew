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
