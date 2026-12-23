import { sha256Hex } from '@mokrew/document/metadata/sha256';

// Only logical addresses and resolved metrics cross the device boundary.
// Neither the running task nor the view is needed to read a saved cursor.
export type DocxRemainder = {
  remaining: number; paragraph?: string; offset: number;
};
export type DocxTableCursor = {
  row: number; rowId: string; continued: boolean;
  expansions: [start:number,end:number,headings:number][];
  cells: (DocxRemainder & { id: string; column: number; span: number })[];
};
export type DocxPageCursor<Outline> = {
  completed: number; section: number; sectionId: string;
  previousColumn: number; nextColumn: number; widths: number[];
  next: { block: number; id: string; offset: number };
  table?: DocxTableCursor;
  notes: (DocxRemainder & { id: string; continued: boolean })[];
  numbering: {
    nextLabel: number;
    chapter?: {section: string; prefix: string};
    lines?: { sectionId:string; next:number; countedTables:string[] };
    assigned: string[]; labels: [string,string][];
    owners: [string,number][]; pages: [string,number][];
  };
  wrap: Outline[];
};
export type DocxPageCheckpoint<T> = {
  schema: 1; identity: string; state: DocxPageCursor<T>; checksum: string;
};
export function docxCheckpointIdentity(word:unknown, revision:number, environment:unknown) {
  if (!Number.isSafeInteger(revision) || revision<0) throw new RangeError('Invalid Word layout revision');
  return sha256Hex(JSON.stringify([word,revision,environment]));
}
export function saveDocxPageCheckpoint<T>(identity:string, state:DocxPageCursor<T>):DocxPageCheckpoint<T> {
  const data=JSON.stringify(state);
  return {schema:1,identity,state:structuredClone(state),checksum:sha256Hex(identity+data)};
}
export function resumeDocxPageCheckpoint<T>(identity:string, checkpoint:DocxPageCheckpoint<T>):DocxPageCursor<T> {
  const data=JSON.stringify(checkpoint.state);
  if (checkpoint.schema!==1 || identity!==checkpoint.identity || sha256Hex(identity+data)!==checkpoint.checksum)
    throw Object.assign(new Error('此分页断点不再适用于当前文档或设备，请重新分页。'),{code:'docx-checkpoint-stale'});
  return structuredClone(checkpoint.state);
}
