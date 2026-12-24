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
import { optionalField } from '@mokrew/contracts/field-values';
import type { TextBoxWarning } from '../compatibility/textBoxAlternatives.js';
import { reconcileWordNativeVersions } from './native/wordNativeVersions.js';
import { assertProtectedControls } from './controlProtection.js';
import { checkDerivedPlan } from './derivedPlan.js';
import { checkDocxPropertyTarget } from '../ast/propertyValues.js';
import { editCoreProperty } from '../opc/coreProperties.js';
import { anonymizeReviewers } from './reviewerPrivacy.js';
import { DocxPartStore } from '../opc/partStore.js';
import { isDeepStrictEqual } from 'node:util';
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { applyOoxmlCustomPropertyCommand } from '@mokrew/document/opc/ooxml/properties';
import type { WordDocumentEditCommand, WordSessionSnapshot, WordDonor } from '../wordTypes.js';
import { writeStoryPicture } from './native/wordStoryPicture.js';
import { applyWordDocumentCommand } from './native/wordDocumentEditor.js';
import { isWordTableContentEdit } from './native/wordTableContentEditing.js';
import { isWordTableLayoutEdit } from './native/wordTableLayoutEditing.js';
import { isWordTextSelectionEdit } from './native/wordTextSelection.js';
import { isWordTextBoxCommand } from './native/wordTextBoxEditing.js';
import { isWordShapeGroupCommand } from './native/wordShapeGrouping.js';
import { changedDocxXmlPart, createDocxXmlPartDraft, forkDocxXmlPart, type DocxXmlPart } from '../ast/xmlPart.js';
import { readDocxXmlPart } from '../parser/xmlPart.js';
import type { ChartCell } from '../ast/chartWorkbook.js';
import { freezeDocxTree } from '../ast/documentAst.js';
import { docxStage, readDocxResourceInput } from '../diagnostics.js';
import { inspectChartWorkbook } from '@mokrew/document/drawing/chart-workbook';
import { stagedOfficeChartWorksheet, type OfficeChartSeriesData } from '@mokrew/document/drawing/chart-creation';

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
  'word.deleteSection',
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
  'word.anonymizeReviewers',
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
  'word.moveMath',
  'word.setMathFont',
  'word.toggleMathNumber',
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
  'word.insertDiagramNode','word.deleteDiagramNode',
  'word.insertDiagram','word.editLocalDiagram',
  'word.setImageProperties',
  'word.insertInk',
  'word.updateInk',
  'word.insertFileAttachment',
  'word.replaceFileAttachment',
  'word.insertDocumentContent',
  'word.extractPages',
  'word.appendPages',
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
  'word.removeContentControl',
  'word.insertRepeatingSectionItem',
  'word.deleteRepeatingSectionItem',
  'word.insertCoverPage',
  'word.setCustomProperty',
  'word.setCoreProperty',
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

const workbooks = new WeakMap<Uint8Array, ReturnType<typeof inspectChartWorkbook>>();

export function createDocxDrafts(ast:WordSessionSnapshot, sourceEntries: ReadonlyMap<string,Uint8Array>,
  command:WordDocumentEditCommand, importCache = new Map<string,WordDonor>()) {
  const resources = sourceEntries instanceof DocxPartStore ? sourceEntries.fork() : new Map(sourceEntries);
  const embedded = new Map(ast.embeddedWorkbooks?.map(item => [item.path, item]));
  const parts = new Map(ast.xmlParts.map(part => [part.path, part]));
  const changedParts = new Set<string>();
  const entries = {
    get size() { return new Set([...resources.keys(), ...parts.keys(), ...embedded.keys()]).size; },
    has: (path: string) => parts.has(path) || resources.has(path) || embedded.has(path),
    peekXmlTree: (path: string | undefined) => path===undefined?undefined:parts.get(path)?.tree,
    keys: () => new Set([...resources.keys(), ...parts.keys(), ...embedded.keys()]).keys(),
    get(path: string) {
      // Byte access is only for resources and retained input. Never compile
      // an edited XML part just to satisfy a read inside a command.
      if (parts.get(path)?.modified) throw new Error('Read editable DOCX XML through the part tree');
      return resources.get(path);
    },
    matchResource(bytes: Uint8Array) {
      const candidate = resources instanceof DocxPartStore ? resources.candidateFilter(bytes) : undefined;
      return (path: string) => {
        if (candidate && !candidate(path)) return false;
        const current = this.get(path);
        return current?.byteLength === bytes.byteLength && Buffer.compare(current, bytes) === 0;
      };
    },
    set(path: string, bytes: Uint8Array) {
      if (parts.has(path) || path === '[Content_Types].xml' || path.toLowerCase().endsWith('.rels'))
        throw new Error('Write DOCX XML through a part draft');
      const previous = this.get(path);
      if (previous === bytes || previous && Buffer.from(previous).equals(bytes)) return this;
      embedded.delete(path);
      resources.set(path, bytes);
      changedParts.add(path);
      return this;
    },
    delete(path: string) {
      const child = embedded.delete(path);
      const part = parts.delete(path);
      const resource = resources.delete(path);
      if (part || resource || child) changedParts.add(path);
      return part || resource || child;
    },
    *[Symbol.iterator]() {
      for (const path of this.keys()) {
        const bytes = this.get(path);
        if (bytes !== undefined) yield [path, bytes] as const;
      }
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
  const diagnostics:TextBoxWarning[] = [];
  const partChanges = {
    report(warning:TextBoxWarning) { diagnostics.push(warning); },
    importCache,
    sourcePackage: ast.container,
    documentPart: ast.mainPart.path,
    ...optionalField('numberingPart', ast.word?.numbering?.partPath),
    ...optionalField('tableSettings',ast.word?.settings),
    ...optionalField('stylePart', ast.word?.styleSheet?.partPath),
    definitionPart(role: 'numbering' | 'styles', conventional: string) {
      // Creating a missing definition is allowed. Adopting an unrelated XML
      // part or trying to repair an invalid relationship is a separate edit.
      const bound = role === 'styles' ? ast.word?.styleSheet?.partPath : ast.word?.numbering?.partPath;
      if (bound) return bound;
      if (changedParts.has(conventional) && parts.has(conventional)) return conventional;
      if (entries.has(conventional) || ast.word?.partDiagnostics?.some(d => d.part === ast.mainPart.path && d.role === role)) {
        throw Object.assign(new Error('DOCX definition is not bound to the main document: ' + role),
          { code: 'docx-unbound-definition', role });
      }
      return undefined;
    },
    boundControlIds: () => ast.word?.contentControls?.filter(control=>control.dataBinding).map(control=>control.contentControlId) ?? [],
    createWorkbook(path: string, series: readonly OfficeChartSeriesData[], strict: boolean) {
      if (entries.has(path)) throw new Error('Chart workbook path already exists');
      embedded.set(path, freezeDocxTree({path, seed:{ series:structuredClone(series), strict }, changes:[]}));
      changedParts.add(path);
    },
    workbook(path: string) {
      const child = embedded.get(path);
      const bytes = resources.get(path);
      const seed = child?.seed;
      if (!seed && !bytes) return;
      const base = !seed && bytes ? workbooks.get(bytes) ?? readDocxResourceInput('embedded-workbook', () => inspectChartWorkbook(bytes)) : undefined;
      if (base && bytes) workbooks.set(bytes, base);
      const changes = new Map((child?.changes ?? []).map(item => [item.sheet.toLowerCase() + '!' + item.cell, item]));
      return {
        sheet: seed ? stagedOfficeChartWorksheet(seed.series)
          : (sheet:string) => {
            if (!base) throw new Error('The chart has no embedded DOCX workbook');
            const lookup = readDocxResourceInput('embedded-workbook', () => base.sheet(sheet));
            return (...args: Parameters<typeof lookup>) => readDocxResourceInput('embedded-workbook', () => lookup(...args));
          },
        pending: Object.fromEntries([...changes].map(([key, item]) => [key, item.value])),
        update(updates: readonly ChartCell[]) {
          if (base) readDocxResourceInput('embedded-workbook', () => base.validate(updates));
          for (const cell of updates) changes.set(cell.sheet.toLowerCase() + '!' + cell.cell, cell);
          embedded.set(path, freezeDocxTree({ path, ...optionalField('seed', seed), changes:[...changes.values()] }));
          changedParts.add(path);
        },
      };
    },
    has: entries.has,
    keys: entries.keys,
    delete: (path: string) => entries.delete(path),
    peek: (path: string) => parts.get(path)?.tree,
    inspect: (path: string) => existingPart(path).tree,
    read: (path: string) => createDocxXmlPartDraft(existingPart(path)).tree,
    write(path: string, tree: DocxXmlPart['tree']) {
      if (this.has(path)) {
        const source=existingPart(path).tree;
        if(isDeepStrictEqual(source,tree))return;
        if (!(command.kind === 'word.updateContentControl' || command.kind === 'word.updateContentControlOptions' || command.kind === 'word.insertContentControl' || command.kind === 'word.removeContentControl' || command.kind === 'word.insertRepeatingSectionItem' || command.kind === 'word.deleteRepeatingSectionItem')
            && ast.word?.contentControls?.some(item=>item.sourcePartPath===path &&
              (item.type==='group'||item.lock==='content'||item.lock==='both'))) {
          assertProtectedControls(source,tree);
        }
        reconcileWordNativeVersions(source,tree);
      }
      parts.set(path, changedDocxXmlPart(path, tree));
      changedParts.add(path);
    },
    fork(source: string, target: string) {
      parts.set(target, forkDocxXmlPart(existingPart(source), target));
      changedParts.add(target);
    },
  };
  return { entries, resources, parts, embedded, changedParts, diagnostics, partChanges };
}

export function editDocxParts(ast: WordSessionSnapshot, sourceEntries: ReadonlyMap<string,Uint8Array>,
  command:WordDocumentEditCommand, clock?:{now():Date}, importCache?:Map<string,WordDonor>) {
  if (!supportsDocxPartEdit(command)) throw new Error(`DOCX does not support edit command ${command.kind}`);
  checkDerivedPlan(ast, command);
  docxStage('native-operation',command.kind);
  const { entries, resources, parts, embedded, changedParts, diagnostics, partChanges } =
    createDocxDrafts(ast,sourceEntries,command,importCache);
  if ('storyId' in command && command.storyId !== undefined && (command.kind === 'word.replaceImage' || command.kind === 'word.setImageProperties' || command.kind === 'word.shiftImageLayer' || command.kind === 'word.moveImageAnchor' || command.kind === 'word.deleteDrawing')) {
    writeStoryPicture(entries, ast, partChanges, command);
  } else if (command.kind === 'document.removeDigitalSignatures') {
    removeOoxmlDigitalSignatures(entries, ast.container, partChanges);
  } else if(command.kind==='word.anonymizeReviewers'){
    const paths=new Set([ast.mainPart.path]);
    for(const set of ast.container.relationshipSets)if(set.sourcePart===ast.mainPart.path)
      for(const rel of set.relationships)if(rel.targetMode==='Internal'&&rel.resolvedTarget
        &&/\/(?:comments|people|header|footer|footnotes|endnotes)$/u.test(rel.type)) paths.add(rel.resolvedTarget);
    anonymizeReviewers(partChanges,paths);
  } else if (command.kind === 'word.setCoreProperty') {
    editCoreProperty(entries,ast.container,partChanges,command);
  } else if (command.kind === 'word.setCustomProperty') {
    const path = (ast.container.propertyParts).custom;
    checkDocxPropertyTarget(path?ast.xmlParts.find(part=>part.path===path):undefined,command);
    applyOoxmlCustomPropertyCommand(entries, command, { model: ast.container, xmlParts: partChanges, preserveUnnamedProperties: true });
  } else {
    const main = ast.mainPart;
    const draft = createDocxXmlPartDraft(main);
    applyWordDocumentCommand(entries, command, clock, draft.tree, partChanges);
    partChanges.write(main.path, draft.tree);
  }
  return { ...(diagnostics.length ? {diagnostics:Object.freeze(diagnostics)} : {}),
    xmlParts: [...parts.values()], entries: resources, embeddedWorkbooks: Object.freeze([...embedded.values()]), changedParts: Object.freeze([...changedParts].sort()) };
}
