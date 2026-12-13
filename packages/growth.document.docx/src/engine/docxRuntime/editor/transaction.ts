import { isDeepStrictEqual } from 'node:util';
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { applyOoxmlCustomPropertyCommand } from '@mokrew/document/opc/ooxml/properties';
import type { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { applyWordDocumentCommand } from './native/wordDocumentEditor.js';
import { isWordTableContentEdit } from './native/wordTableContentEditing.js';
import { isWordTableLayoutEdit } from './native/wordTableLayoutEditing.js';
import { isWordTextSelectionEdit } from './native/wordTextSelection.js';
import { isWordTextBoxCommand } from './native/wordTextBoxEditing.js';
import { isWordShapeGroupCommand } from './native/wordShapeGrouping.js';
import { changedDocxXmlPart, createDocxXmlPartDraft, forkDocxXmlPart, type DocxXmlPart } from '../ast/xmlPart.js';
import { readDocxXmlPart } from '../parser/xmlPart.js';
import { docxXmlPartBytes } from '../opc/xmlPartBytes.js';

const nativeCommands = new Set([
  'word.setParagraph',
  'word.setParagraphs',
  'word.pasteParagraphs',
  'word.setParagraphFormat',
  'word.setRunFormat',
  'word.setHyperlinkTarget',
  'word.setParagraphColumnBreak',
  'word.insertParagraph',
  'word.deleteParagraph',
  'word.splitParagraph',
  'word.mergeParagraph',
  'word.moveParagraphs',
  'word.moveChapter',
  'word.moveText',
  'word.replaceText',
  'word.insertPageBreak',
  'word.insertHardBreak',
  'word.deleteHardBreak',
  'word.insertSectionBreak',
  'word.deleteSectionBreak',
  'word.insertTable',
  'word.setTableProperties',
  'word.setTableRowProperties',
  'word.setTableCellProperties',
  'word.patchTableCellBorders',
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
  'word.setHeaderFooter',
  'word.deleteHeaderFooter',
  'word.setSectionWatermark',
  'word.setTrackChanges',
  'word.setDocumentProtection',
  'word.insertNote',
  'word.updateNote',
  'word.editNoteRange',
  'word.deleteNote',
  'word.updateNoteSpecialStory',
  'word.convertFootnoteToEndnote',
  'word.convertEndnoteToFootnote',
  'word.insertBookmark',
  'word.deleteBookmark', 'word.renameBookmark',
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
  'word.applyBibliographyStyle',
  'word.writeCaption',
  'word.writeCaptionReference',
  'word.writeHeadingContents',
  'word.writeDatabaseCache',
  'word.writeLinkedFieldCache',
  'word.insertMath',
  'word.updateMath',
  'word.editMathSlot',
  'word.writeMathLinear',
  'word.deleteMath',
  'word.moveImageAnchor',
  'word.shiftImageLayer',
  'word.insertImage',
  'word.replaceImage',
  'word.insertChart',
  'word.updateChart',
  'word.updateDiagram',
  'word.refreshDiagramDrawing',
  'word.changeDiagramLevel',
  'word.insertDiagramNode',
  'word.setImageProperties',
  'word.insertInk',
  'word.updateInk',
  'word.insertFileAttachment',
  'word.insertDocumentContent',
  'word.setEmbeddedObjectPreview',
  'word.updateDrawing',
  'word.deleteDrawing',
  'word.materializeAltChunk',
  'word.deleteAltChunk',
  'word.createStyle',
  'word.updateStyle',
  'word.deleteStyle',
  'word.setDocumentTheme',
  'word.insertContentControl',
  'word.setContentControlBinding',
  'word.updateContentControl',
  'word.updateContentControlOptions',
  'word.insertRepeatingSectionItem',
  'word.deleteRepeatingSectionItem',
  'word.insertCoverPage',
  'word.setCustomProperty',
  'word.addComment',
  'word.updateComment',
  'word.deleteComment',
  'word.replyComment',
  'word.setCommentResolved',
  'word.createCommentTask',
  'word.updateCommentTask',
  'word.undoCommentTaskEvent',
  'word.setMailMergeSource',
  'word.setMailMergeMappings',
  'word.writeMailMergeRecipientRules',
  'word.flattenMailMergeFields',
  'document.removeDigitalSignatures',
]);

export function supportsDocxPartEdit(command: { kind: string }) {
  return nativeCommands.has(command.kind)
    || isWordTextSelectionEdit(command)
    || isWordTableContentEdit(command)
    || isWordTableLayoutEdit(command)
    || isWordTextBoxCommand(command)
    || isWordShapeGroupCommand(command);
}

export function editDocxParts(
  ast: { mainPart: DocxXmlPart; xmlParts: readonly DocxXmlPart[]; container: ReturnType<typeof parseOoxmlPackageModel> },
  sourceEntries: ReadonlyMap<string, Uint8Array>,
  command: { kind: string },
  clock?: { now: () => Date },
) {
  if (!supportsDocxPartEdit(command)) throw new Error(`DOCX does not support edit command ${command.kind}`);
  const resources = new Map(sourceEntries);
  const parts = new Map(ast.xmlParts.map(part => [part.path, part]));
  const changedParts = new Set<string>();
  const compiled = new WeakMap<DocxXmlPart, Uint8Array>();
  const entries = {
    get size() { return new Set([...resources.keys(), ...parts.keys()]).size; },
    has: (path: string) => parts.has(path) || resources.has(path),
    keys: () => new Set([...resources.keys(), ...parts.keys()]).keys(),
    get(path: string) {
      const part = parts.get(path);
      const resource = resources.get(path);
      if (!part || !part.modified && resource) return resource;
      let bytes = compiled.get(part);
      if (!bytes) {
        bytes = docxXmlPartBytes(part);
        compiled.set(part, bytes);
      }
      return bytes;
    },
    set(path: string, bytes: Uint8Array) {
      const previous = this.get(path);
      if (previous === bytes || previous && Buffer.from(previous).equals(bytes)) return this;
      resources.set(path, bytes);
      parts.delete(path);
      if (path === '[Content_Types].xml' || path.toLowerCase().endsWith('.rels')) {
        const parsed = readDocxXmlPart(path, this);
        parts.set(path, changedDocxXmlPart(path, parsed.tree));
      }
      changedParts.add(path);
      return this;
    },
    delete(path: string) {
      const part = parts.delete(path);
      const resource = resources.delete(path);
      if (part || resource) changedParts.add(path);
      return part || resource;
    },
    *[Symbol.iterator]() {
      for (const path of this.keys()) yield [path, this.get(path)] as const;
    },
  };
  const existingPart = (path: string) => {
    let part = parts.get(path);
    if (!part) {
      part = readDocxXmlPart(path, entries);
      parts.set(path, part);
    }
    return part;
  };
  const partChanges = {
    has: entries.has,
    keys: entries.keys,
    delete: (path: string) => entries.delete(path),
    peek: (path: string) => parts.get(path)?.tree,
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
  if (command.kind === 'document.removeDigitalSignatures') {
    removeOoxmlDigitalSignatures(entries, ast.container, partChanges);
  } else if (command.kind === 'word.setCustomProperty') {
    applyOoxmlCustomPropertyCommand(entries, command, { model: ast.container, xmlParts: partChanges });
  } else {
    const main = ast.mainPart;
    const draft = createDocxXmlPartDraft(main);
    applyWordDocumentCommand(entries, command, clock, draft.tree, partChanges);
    partChanges.write(main.path, draft.tree);
  }
  return { xmlParts: [...parts.values()], entries: resources, changedParts: Object.freeze([...changedParts].sort()) };
}
