import { isDeepStrictEqual } from 'node:util';
import { applyWordDocumentCommand } from '../engine/wordDocumentEditor.js';
import { createDocxMainPartDraft, type DocxMainPart } from './mainPart.js';

const mainPartCommands = new Set([
  'word.setParagraph',
  'word.setParagraphs',
  'word.setParagraphFormat',
  'word.setRunFormat',
  'word.setParagraphColumnBreak',
  'word.replaceText',
  'word.insertTable',
  'word.setTableProperties',
  'word.setTableRowProperties',
  'word.setTableCellProperties',
  'word.insertTableRow',
  'word.deleteTableRow',
  'word.insertTableColumn',
  'word.deleteTableColumn',
  'word.mergeTableCells',
  'word.splitTableCell',
  'word.resolveRevision',
  'word.resolveRevisions',
  'word.setSectionLayout',
]);

export function supportsDocxMainPartEdit(command: { kind: string }) {
  return mainPartCommands.has(command.kind);
}

export function editDocxMainPart(
  part: DocxMainPart,
  sourceEntries: ReadonlyMap<string, Uint8Array>,
  command: { kind: string },
  clock?: { now: () => Date },
) {
  const draft = createDocxMainPartDraft(part);
  const entries = new Map(sourceEntries);
  applyWordDocumentCommand(entries, command, clock, draft.tree);
  const mainPart = isDeepStrictEqual(part.tree, draft.tree) ? part : draft.commit();
  const changedParts = new Set<string>();
  if (mainPart !== part) changedParts.add(part.path);
  for (const [path, bytes] of entries) {
    const original = sourceEntries.get(path);
    if (original === undefined || (bytes !== original && !Buffer.from(bytes).equals(original))) changedParts.add(path);
  }
  for (const path of sourceEntries.keys()) {
    if (!entries.has(path)) changedParts.add(path);
  }
  return { mainPart, entries, changedParts: Object.freeze([...changedParts].sort()) };
}
