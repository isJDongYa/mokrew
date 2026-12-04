import { isDeepStrictEqual } from 'node:util';
import { applyWordDocumentCommand } from './native/wordDocumentEditor.js';
import { isWordTableContentEdit } from './native/wordTableContentEditing.js';
import { isWordTableLayoutEdit } from './native/wordTableLayoutEditing.js';
import { isWordTextSelectionEdit } from './native/wordTextSelection.js';
import { changedDocxXmlPart, createDocxXmlPartDraft, forkDocxXmlPart, type DocxXmlPart } from '../ast/xmlPart.js';
import { readDocxXmlPart } from '../parser/xmlPart.js';

const nativeCommands = new Set([
  'word.setParagraph',
  'word.setParagraphs',
  'word.setParagraphFormat',
  'word.setRunFormat',
  'word.setParagraphColumnBreak',
  'word.insertParagraph',
  'word.deleteParagraph',
  'word.splitParagraph',
  'word.mergeParagraph',
  'word.moveParagraphs',
  'word.moveText',
  'word.replaceText',
  'word.insertPageBreak',
  'word.insertHardBreak',
  'word.insertSectionBreak',
  'word.deleteSectionBreak',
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
  'word.setSectionPageBorders',
  'word.setSectionLineNumbers',
  'word.setPageBackground',
  'word.editPageStory',
  'word.setSectionWatermark',
  'word.setTrackChanges',
  'word.setDocumentProtection',
  'word.insertNote',
  'word.updateNote',
  'word.deleteNote',
  'word.updateNoteSpecialStory',
  'word.convertFootnoteToEndnote',
  'word.insertBookmark',
  'word.deleteBookmark',
  'word.insertSymbol',
  'word.updateSymbol',
  'word.deleteSymbol',
  'word.setLastRenderedPageBreaks',
  'word.setEditableRange',
  'word.applyComparisonEdits',
  'word.applyListEdits',
  'word.insertField',
  'word.updateField',
  'word.deleteField',
  'word.applyFieldEdits',
  'word.writeCaption',
  'word.writeCaptionReference',
  'word.writeHeadingContents',
  'word.writeDatabaseCache',
  'word.insertMath',
  'word.updateMath',
  'word.editMathSlot',
  'word.writeMathLinear',
  'word.deleteMath',
  'word.moveImageAnchor',
  'word.shiftImageLayer',
]);

export function supportsDocxPartEdit(command: { kind: string }) {
  return nativeCommands.has(command.kind)
    || isWordTextSelectionEdit(command)
    || isWordTableContentEdit(command)
    || isWordTableLayoutEdit(command);
}

export function editDocxParts(
  ast: { mainPart: DocxXmlPart; xmlParts: readonly DocxXmlPart[] },
  sourceEntries: ReadonlyMap<string, Uint8Array>,
  command: { kind: string },
  clock?: { now: () => Date },
) {
  const entries = new Map(sourceEntries);
  const parts = new Map(ast.xmlParts.map(part => [part.path, part]));
  const changedParts = new Set<string>();
  const existingPart = (path: string) => parts.get(path) ?? readDocxXmlPart(path, entries);
  const partChanges = {
    has: (path: string) => parts.has(path) || entries.has(path),
    inspect: (path: string) => existingPart(path).tree,
    read: (path: string) => createDocxXmlPartDraft(existingPart(path)).tree,
    write(path: string, tree: DocxXmlPart['tree']) {
      if (this.has(path) && isDeepStrictEqual(existingPart(path).tree, tree)) return;
      parts.set(path, changedDocxXmlPart(path, tree));
      changedParts.add(path);
    },
    fork(source: string, target: string) {
      parts.set(target, forkDocxXmlPart(existingPart(source), target));
      changedParts.add(target);
    },
  };
  const main = ast.mainPart;
  const draft = createDocxXmlPartDraft(main);
  applyWordDocumentCommand(entries, command, clock, draft.tree, partChanges);
  partChanges.write(main.path, draft.tree);
  for (const [path, bytes] of entries) {
    const original = sourceEntries.get(path);
    if (original === undefined || (bytes !== original && !Buffer.from(bytes).equals(original))) {
      if (path === '[Content_Types].xml' || path.endsWith('.rels')) {
        const parsed = readDocxXmlPart(path, entries);
        parts.set(path, changedDocxXmlPart(path, parsed.tree));
      } else {
        parts.delete(path);
      }
      changedParts.add(path);
    }
  }
  for (const path of sourceEntries.keys()) {
    if (!entries.has(path)) {
      parts.delete(path);
      changedParts.add(path);
    }
  }
  return { xmlParts: [...parts.values()], entries, changedParts: Object.freeze([...changedParts].sort()) };
}
