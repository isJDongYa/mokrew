// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/ast/documentAst.mjs
import { equivalentWordMathLinear } from '../wordMathLinear.js';
import { wordRevisionsInScope } from '@mokrew/document/docx/revision-selection';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { parseDocxPreviewArchive } from '../preview/index.js';
import { applyWordDocumentCommand } from '../engine/wordDocumentEditor.js';
import { isWordTextBoxCommand } from '../engine/wordTextBoxEditing.js';
import { isWordShapeGroupCommand } from '../engine/wordShapeGrouping.js';
import { wordThemeRequest } from '../engine/wordThemeEditing.js';
import { wordWatermarkRequest } from '../engine/wordWatermarkEditing.js';
import { normalizeWordDocumentGrid } from '../engine/wordDocumentGrid.js';
import { applyDocxBlockStructureCommand } from './blockStructure.js';
import { findParagraph, findParagraphLocation, replaceParagraph, stripBlockMetadata, stripSectionMetadata } from './documentTree.js';
import { applyDocxInlineSymbolCommand } from './inlineSymbols.js';
import { applyDocxParagraphLifecycleCommand } from './paragraphLifecycle.js';
import { applyDocxNoteCommand } from './notes.js';
import { applyDocxBookmarkCommand } from './bookmarks.js';
import { applyDocxSectionBreakCommand } from './sectionBreaks.js';
import { validateWordRunFormat } from '../engine/runFormatting.js';
import { isWordStyleEdit } from '../engine/wordStyleEditing.js';
import { applyWordListCommand } from './wordListCommands.js';
import { isWordTableLayoutEdit } from '../engine/wordTableLayoutEditing.js';
import { isWordTextSelectionEdit } from '../engine/wordTextSelection.js';
import { isWordTableContentEdit } from '../engine/wordTableContentEditing.js';
import { isWordBibliographyStyle } from '../wordBibliography.js';
import { evaluateWordBibliography } from '../wordBibliographyFields.js';
import { wordHeadingContentsOptions } from '../wordContentsGroups.js';
import { nativeIndexEntryInstruction } from '../wordReferenceEntries.js';
import { readWordInteractiveField, validatedWordFieldAnswer, wordFieldAutoTextOptions } from '../wordInteractiveFields.js';
import { parseWordFieldInstruction } from '../wordFieldSyntax.js';
import { readWordMergeInput, wordMailMergeMappings } from '../wordMailMergeSource.js';
import { evaluateWordFieldResults, evaluateWordReferenceField } from '../wordFieldEvaluation.js';
import { readWordPackage } from '../wordPackage.js';
import { wordStories } from './wordStories.js';

import { prepareWordLinkedFieldCache, readWordReferencedDocument, wordReferencedHeadingRows } from './wordLinkedEdits.js';
import { readWordDatabaseInstruction, refreshWordDatabaseValues } from '../wordDatabaseFields.js';

import { compileDocxPackageEntries } from './compiler.js';
import { readDocxMainPart } from './mainPart.js';

export const DOCX_DOCUMENT_AST_KIND = 'docx.document-ast';

export function parseDocxDocumentAst(entries, filePath, parsedMainPart) {
  const container = readWordPackage(entries);
  const { documentPart } = container;
  const mainPart = parsedMainPart ?? readDocxMainPart(documentPart, entries);
  if (mainPart.path !== documentPart) throw new Error('DOCX AST main part does not match its package relationship');
  const preview = parseDocxPreviewArchive(filePath, entries, { container, mainPart, resourceUrlBuilder: () => '' });
  const blocks = annotateBlocks(preview.word.blocks, documentPart);
  const sections = Object.freeze(preview.word.sections.map((section) => Object.freeze({
    ...section,
    meta: nodeMeta(`docx:${section.id}`, documentPart),
  })));
  return Object.freeze({
    kind: DOCX_DOCUMENT_AST_KIND,
    meta: nodeMeta('docx:document', documentPart),
    container,
    mainPart,
    word: Object.freeze({ ...preview.word, blocks, sections }),
    projectionWord: freeze({
      ...preview.word,
      blocks: stripBlockMetadata(blocks),
      sections: stripSectionMetadata(sections),
    }),
    preview: freeze({ ...preview, word: undefined }),
    resourcePaths: Object.freeze(Object.keys(preview.resources).sort()),
    paragraphEdits: Object.freeze([]),
    blockStructureEdits: Object.freeze([]),
    noteEdits: Object.freeze([]),
    bookmarkEdits: Object.freeze([]),
    sectionBreakEdits: Object.freeze([]),
    dirtyTableProperties: Object.freeze({}),
    dirtySectionLayouts: Object.freeze({}),
    dirtySettingsFields: Object.freeze([]),
    dirtyPagination: false,
    dirtyNodeIds: Object.freeze([]),
  });
}

export function applyDocxDocumentAstCommand(ast, command, fieldContext = {}) {
  assertDocxDocumentAst(ast);
  if (command.kind === 'word.editList') return applyWordListCommand(ast, command);
  if (command.kind === 'word.applyListEdits') throw new Error('Apply DOCX lists through word.editList');
  if (command.kind === 'word.setSectionWatermark') {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX watermarks');
    const section = command.sectionId === undefined ? undefined : ast.word.sections.find(section=>section.id===command.sectionId);
    if (command.sectionId !== undefined && !section) throw new Error('The DOCX watermark section was not found');
    const request = wordWatermarkRequest(command);
    if (request.type === 'remove' && !section?.headers?.some(story=>story.watermarks?.length) && command.sectionId !== undefined) {
      return Object.freeze({ ...noChange(ast), skipWrite: true });
    }
    return reparseWordChange(ast,command,section?.meta.nodeId ?? ast.meta.nodeId,'replace');
  }
  if (command.kind === 'word.editPageStory') {
    const section = ast.word.sections.find(section => section.id === command.sectionId);
    if (command.action !== 'oddEven' && !section) throw new Error(`DOCX section does not exist: ${command.sectionId}`);
    if (ast.word.trackChanges && ['setText', 'insertPageNumber'].includes(command.action)) {
      throw new Error('Turn off change tracking before editing DOCX page story contents');
    }
    return reparseWordChange(ast, command, section?.meta.nodeId ?? ast.meta.nodeId, 'replace');
  }
  if (['word.insertImage', 'word.replaceImage', 'word.setImageProperties', 'word.moveImageAnchor', 'word.shiftImageLayer'].includes(command.kind)) {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX pictures');
    if (command.kind === 'word.insertImage') {
      const paragraph = command.paragraphId && findParagraph(ast.word.blocks, command.paragraphId)?.paragraph;
      if (command.paragraphId && !paragraph) throw new Error(`DOCX paragraph was not found: ${command.paragraphId}`);
      return reparseWordChange(ast, command, paragraph?.meta.nodeId ?? ast.meta.nodeId, 'insert');
    }
    return reparseWordChange(ast, command, `docx:drawing:${command.drawingId}`, 'replace');
  }
  if (command.kind === 'word.updateChart' || command.kind === 'word.insertChart') {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing a DOCX chart');
    if (command.kind === 'word.insertChart') {
      assertBodyTableInsertion(ast, command.afterParagraphId);
      return reparseWordChange(ast, command, ast.meta.nodeId, 'insert');
    }
    return reparseWordChange(ast, command, `docx:drawing:${command.drawingId}`, 'replace');
  }
  if (['word.updateDiagram', 'word.refreshDiagramDrawing', 'word.insertDiagramNode', 'word.changeDiagramLevel'].includes(command.kind)) {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX SmartArt');
    return reparseWordChange(ast, command, `docx:drawing:${command.drawingId}`, 'replace');
  }
  if (command.kind === 'word.insertInk' || command.kind === 'word.updateInk') {
    if (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) throw new Error('This DOCX does not allow editing ink');
    if (command.kind === 'word.insertInk') {
      assertBodyTableInsertion(ast, command.afterParagraphId);
      return reparseWordChange(ast, command, ast.meta.nodeId, 'insert');
    }
    return reparseWordChange(ast, command, `docx:drawing:${command.drawingId}`, 'replace');
  }
  if (isWordTextBoxCommand(command)) {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX text boxes');
    if (command.kind === 'word.insertTextBox' || command.kind === 'word.insertWordArt') {
      assertBodyTableInsertion(ast, command.afterParagraphId);
      return reparseWordChange(ast, command, ast.meta.nodeId, 'insert');
    }
    return reparseWordChange(ast, command, `docx:drawing:${command.drawingId}`, 'replace');
  }
  if (isWordShapeGroupCommand(command)) {
    if (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) throw new Error('当前文档不能组合浮动图形');
    return reparseWordChange(ast, command, ast.meta.nodeId, 'replace');
  }
  if (isWordStyleEdit(command)) {
    const kind = command.kind === 'word.createStyle' ? 'insert' : command.kind === 'word.deleteStyle' ? 'remove' : 'replace';
    const nodeId = command.styleId ? `docx:style:${command.styleId}` : 'docx:styleSheet';
    return reparseWordChange(ast, command, nodeId, kind);
  }
  if (command.kind === 'word.resolveRevision') {
    const id = typeof command.revisionId === 'string' ? command.revisionId.trim() : '';
    if (!id) throw new TypeError('DOCX revision id must not be empty');
    const revision = ast.word.revisions.find(item => item.id === id);
    if (!['accept', 'reject'].includes(command.resolution)) throw new TypeError('DOCX revision resolution requires accept or reject');
    const paragraph = revision?.paragraphId && findParagraph(ast.word.blocks, revision.paragraphId)?.paragraph;
    return reparseWordChange(ast, command, paragraph?.meta.nodeId ?? ast.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.resolveRevisions') {
    const scope = command.scope;
    const author = scope && typeof scope.author === 'string';
    const range = scope && typeof scope.range === 'object' && scope.range !== null;
    if (Boolean(author) === Boolean(range) || !['accept', 'reject'].includes(command.resolution)) {
      throw new TypeError('DOCX revision batch requires an author or a source range and a resolution');
    }
    const revisionIds = wordRevisionsInScope(ast.word, scope);
    if (!revisionIds.length) return Object.freeze({ ...noChange(ast), skipWrite: true });
    return Object.freeze({
      ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      writeCommand: { kind: 'word.resolveRevisions', resolution: command.resolution, revisionIds },
    });
  }
  if (['word.insertMath', 'word.editMathSlot', 'word.writeMathLinear'].includes(command.kind)) {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX equations');
    const paragraph = typeof command.paragraphId === 'string' && findParagraph(ast.word.blocks, command.paragraphId)?.paragraph;
    if (!paragraph) throw new Error('DOCX equation requires a document source paragraph');
    if (command.kind !== 'word.insertMath') {
      const math = paragraph.runs.find(run => run.math?.ordinal === command.ordinal)?.math;
      if (!math) throw new Error('DOCX equation is not available in that source paragraph');
      if (command.kind === 'word.writeMathLinear' && typeof math.linear === 'string' && math.linear === command.expected
        && typeof command.text === 'string' && command.text.trim() && equivalentWordMathLinear(math.linear, command.text)) {
        return Object.freeze({ ...noChange(ast), skipWrite: true });
      }
    }
    return reparseWordChange(ast, command, paragraph.meta.nodeId, command.kind === 'word.insertMath' ? 'insert' : 'replace');
  }
  if (command.kind === 'word.setTrackChanges') return setTrackChanges(ast, command);
  if (command.kind === 'word.setDocumentProtection') return setDocumentProtection(ast, command);
  if (command.kind === 'word.setEditableRange') {
    return reparseWordChange(ast, command, ast.meta.nodeId, command.remove === true ? 'remove' : 'insert');
  }
  if (command.kind === 'word.insertFileAttachment' || command.kind === 'word.setEmbeddedObjectPreview') {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX attachments');
    if (command.kind === 'word.insertFileAttachment') {
      const target = command.afterParagraphId && findParagraphLocation(ast.word.blocks, command.afterParagraphId);
      if (command.afterParagraphId !== undefined && (!target || target.container !== ast.word.blocks)) {
        throw new Error('DOCX file attachments must be inserted in the document body');
      }
      return reparseWordChange(ast, command, ast.meta.nodeId, 'insert');
    }
    return reparseWordChange(ast, command, 'docx:drawing:' + command.drawingId, 'replace');
  }
  if (command.kind === 'word.deleteDrawing') {
    return reparseWordChange(ast, command, 'docx:drawing:' + command.drawingId, 'remove');
  }
  if (command.kind === 'word.insertContentControl') {
    assertBodyTableInsertion(ast, command.afterParagraphId);
    return reparseWordChange(ast, command, ast.meta.nodeId, 'insert');
  }
  if (['word.updateContentControl', 'word.updateContentControlOptions', 'word.insertRepeatingSectionItem', 'word.deleteRepeatingSectionItem'].includes(command.kind)) {
    const control = ast.word.contentControls.find(item => item.contentControlId === command.contentControlId);
    if (!control) throw new Error(`DOCX content control was not found: ${command.contentControlId}`);
    if (control.lock === 'content' || control.lock === 'both') throw new Error('DOCX content control content is locked');
    return reparseWordChange(ast, command, `docx:${control.contentControlId}`, 'replace');
  }
  if (command.kind === 'word.applyComparisonEdits') {
    if (!Array.isArray(command.edits) || !command.edits.length || command.edits.length > 10_000) {
      throw new TypeError('DOCX comparison requires selected edits');
    }
    const changedNodeIds = new Set();
    const structuralChanges = [];
    for (const edit of command.edits) {
      if (!edit || !['text', 'run-format', 'paragraph-format', 'insert-paragraph', 'delete-paragraph'].includes(edit.kind)) {
        throw new TypeError('Invalid DOCX comparison edit');
      }
      if (edit.kind === 'insert-paragraph') {
        changedNodeIds.add(ast.meta.nodeId);
        structuralChanges.push(Object.freeze({ kind: 'insert', nodeId: ast.meta.nodeId }));
        continue;
      }
      const source = typeof edit.paragraphId === 'string' && findParagraph(ast.word.blocks, edit.paragraphId)?.paragraph;
      if (!source || source.text !== edit.expected) throw new Error('DOCX comparison source changed');
      changedNodeIds.add(source.meta.nodeId);
      structuralChanges.push(Object.freeze({ kind: edit.kind === 'delete-paragraph' ? 'remove' : 'replace', nodeId: source.meta.nodeId }));
    }
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      changedNodeIds: Object.freeze([...changedNodeIds]), structuralChanges: Object.freeze(structuralChanges) });
  }
  if (command.kind === 'word.addComment') {
    const start = typeof command.startParagraphId === 'string' && findParagraph(ast.word.blocks, command.startParagraphId)?.paragraph;
    const end = typeof command.endParagraphId === 'string' && findParagraph(ast.word.blocks, command.endParagraphId)?.paragraph;
    if (!start || !end) throw new Error('DOCX comment requires two document source positions');
    return reparseWordChange(ast, command, start.meta.nodeId, 'insert');
  }
  if (['word.replyComment', 'word.setCommentResolved', 'word.deleteComment'].includes(command.kind)) {
    const comments = ast.word.comments;
    const id = typeof command.commentId === 'string' ? command.commentId.trim() : '';
    let comment = comments.find(item => item.id === id);
    if (!comment) throw new Error(`DOCX comment was not found: ${id}`);
    if (command.kind === 'word.deleteComment') return reparseWordChange(ast, command, `docx:comment:${id}`, 'remove');
    const visited = new Set();
    while (comment.replyToCommentId) {
      if (visited.has(comment.id)) throw new Error('DOCX comment thread contains a cycle');
      visited.add(comment.id);
      const parent = comments.find(item => item.id === comment.replyToCommentId);
      if (!parent) break;
      comment = parent;
    }
    if (command.kind === 'word.replyComment' && comment.resolved) throw new Error('Reopen the DOCX comment before replying');
    if (command.kind === 'word.setCommentResolved' && typeof command.resolved !== 'boolean') {
      throw new TypeError('DOCX comment resolution must be a boolean');
    }
    if (command.kind === 'word.setCommentResolved' && Boolean(comment.resolved) === command.resolved) {
      return Object.freeze({ ...noChange(ast), skipWrite: true });
    }
    return Object.freeze({
      ...reparseWordChange(ast, command, `docx:comment:${comment.id}`, command.kind === 'word.replyComment' ? 'insert' : 'replace'),
      writeCommand: { ...command, commentId: comment.id },
    });
  }
  if (command.kind === 'word.setLastRenderedPageBreaks') return setLastRenderedPageBreaks(ast, command);
  const bookmark = applyDocxBookmarkCommand(ast, command);
  if (bookmark) return bookmark;
  const sectionBreak = applyDocxSectionBreakCommand(ast, command);
  if (sectionBreak) return sectionBreak;
  if (command.kind === 'word.setRunFormat') return formatRunSelection(ast, command);
  if (command.kind === 'word.setParagraphColumnBreak') {
    const location = typeof command.paragraphId === 'string' && findParagraphLocation(ast.word.blocks, command.paragraphId);
    if (!location || location.container !== ast.word.blocks) throw new Error('DOCX paragraph column breaks require a body paragraph');
    if (ast.word.trackChanges) throw new Error('Turn off change tracking to set paragraph column boundaries');
    return reparseParagraphChange(ast, command, location.paragraph);
  }
  if (command.kind === 'word.setParagraphFormat' && command.paragraphFormat
      && ['styleId', 'borders', 'shading', 'tabStops'].some(name => Object.hasOwn(command.paragraphFormat, name))
      && !paragraphCommandOwnsPackageResources(command)) {
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found) throw new Error(`DOCX paragraph was not found: ${command.paragraphId}`);
    const { styleId } = command.paragraphFormat;
    if (styleId !== undefined && styleId !== null && !ast.word.styles.some(style => style.id === styleId && style.type === 'paragraph')) {
      throw new Error(`DOCX paragraph style was not found: ${styleId}`);
    }
    return reparseParagraphChange(ast, command, found.paragraph);
  }
  if (command.kind === 'word.insertTable') {
    assertBodyTableInsertion(ast, command.afterParagraphId);
    return reparseWordChange(ast, command, ast.meta.nodeId, 'insert');
  }
  if (isWordTextSelectionEdit(command)) {
    if (command.kind === 'word.replaceFoundRanges') return reparseWordChange(ast, command, ast.meta.nodeId, 'replace');
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found) throw new Error('Word paragraph was not found');
    return reparseWordChange(ast, command, found.paragraph.meta.nodeId, 'replace');
  }
  if (isWordTableContentEdit(command)) {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before reorganizing DOCX table content');
    if (command.kind === 'word.pasteTable') assertBodyTableInsertion(ast, command.afterParagraphId);
    const node = command.tableId ? findTable(ast.word.blocks, command.tableId) : undefined;
    if (command.tableId && !node) throw new Error(`DOCX table was not found: ${command.tableId}`);
    return reparseWordChange(ast, command, node?.meta.nodeId ?? ast.meta.nodeId, 'replace');
  }
  if (TABLE_GRID_EDITS.has(command.kind) || isWordTableLayoutEdit(command)) {
    const table = typeof command.tableId === 'string' && findTable(ast.word.blocks, command.tableId);
    if (!table) throw new Error(`DOCX table was not found: ${command.tableId}`);
    if (ast.word.trackChanges && isWordTableLayoutEdit(command)) throw new Error('Turn off change tracking before changing DOCX table layout');
    return reparseWordChange(ast, command, table.meta.nodeId, 'replace');
  }
  if (ast.word.trackChanges && ['word.setParagraph', 'word.setParagraphs', 'word.setParagraphFormat'].includes(command.kind)) {
    const paragraph = command.paragraphId && findParagraph(ast.word.blocks, command.paragraphId)?.paragraph;
    if (command.paragraphId && !paragraph) throw new Error(`DOCX paragraph was not found: ${command.paragraphId}`);
    return reparseWordChange(ast, command, paragraph?.meta.nodeId ?? ast.meta.nodeId, 'replace');
  }
  if (ast.word.trackChanges) return undefined;
  const note = applyDocxNoteCommand(ast, command);
  if (note) return note;
  const paragraphLifecycle = applyDocxParagraphLifecycleCommand(ast, command);
  if (paragraphLifecycle) return paragraphLifecycle;
  const blockStructure = applyDocxBlockStructureCommand(ast, command);
  if (blockStructure) return blockStructure;
  const inlineSymbol = applyDocxInlineSymbolCommand(ast, command);
  if (inlineSymbol) return inlineSymbol;
  if (command.kind === 'word.setTableProperties') return setTableProperties(ast, command);
  if (command.kind === 'word.setTableRowProperties') return setTableRowProperties(ast, command);
  if (command.kind === 'word.setTableCellProperties') return setTableCellProperties(ast, command);
  if (command.kind === 'word.setDocumentTheme') {
    const change = wordThemeRequest(command);
    if (!Object.keys(change.colors).length && !Object.keys(change.fonts).length && !change.colorName && !change.fontName) {
      return Object.freeze({ ...noChange(ast), skipWrite: true });
    }
    return reparseWordChange(ast, command, ast.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.setPageBackground') {
    const current = ast.word.pageBackground?.toUpperCase();
    const requested = typeof command.color === 'string' ? command.color.replace(/^#/u, '').toUpperCase() : undefined;
    if (requested && current === requested && !ast.word.pageBackgroundTheme) return Object.freeze({ ...noChange(ast), skipWrite: true });
    return reparseWordChange(ast, command, ast.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.setSectionPageBorders' || command.kind === 'word.setSectionLineNumbers') {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX page borders or line numbering');
    const section = ast.word.sections.find(section => section.id === command.sectionId);
    if (!section) throw new Error('DOCX section was not found');
    return reparseWordChange(ast, command, section.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.setBibliographyStyle') {
    if (!isWordBibliographyStyle(command.style)) throw new Error('Unsupported DOCX bibliography style');
    const bibliography = ast.word.bibliography;
    if (!bibliography) throw new Error('DOCX bibliography source store is unavailable');
    if (bibliography.style === command.style) return Object.freeze({ ...noChange(ast), skipWrite: true });
    const requested = ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart
      && /^(?:CITATION|BIBLIOGRAPHY)(?:\s|$)/iu.test(field.instruction)).map(field => field.id);
    const updates = requested.length ? evaluateWordFieldResults({
      ...ast, word: { ...ast.word, bibliography: { ...bibliography, style: command.style } },
    }, { fieldIds: requested }) : { writes: [], unresolved: [] };
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      diagnostics: Object.freeze(updates.unresolved.map(id => ({ id, reason: 'field-value-unavailable' }))),
      writeCommand: { kind: 'word.applyBibliographyStyle', style: command.style, edits: nativeWordFieldEdits(updates.writes) },
    });
  }
  if (command.kind === 'word.insertCitation' || command.kind === 'word.insertBibliography') {
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found || ast.word.trackChanges) throw new Error('Select an editable DOCX paragraph before inserting a citation or bibliography');
    const tag = command.sourceTag;
    const citation = command.kind === 'word.insertCitation';
    if (citation && (typeof tag !== 'string' || !tag || tag.length > 255 || /[\u0000-\u001f]/u.test(tag))) {
      throw new TypeError('A DOCX citation requires a source tag');
    }
    const instruction = citation ? 'CITATION ' + JSON.stringify(tag) : 'BIBLIOGRAPHY';
    const result = evaluateWordBibliography(ast.word.bibliography, instruction);
    if (result === undefined) throw new Error('DOCX citation or bibliography could not be resolved with the selected style');
    return Object.freeze({ ...reparseWordChange(ast, command, found.paragraph.meta.nodeId, 'insert'),
      writeCommand: { kind: 'word.insertField', representation: citation ? 'simple' : 'complex',
        paragraphId: command.paragraphId, offset: command.offset, instruction, result },
    });
  }
  if (command.kind === 'word.applyBibliographyStyle') throw new Error('Use a DOCX bibliography style command');
  if (command.kind === 'word.insertCaption' || command.kind === 'word.insertCaptionReference') return editWordCaption(ast, command);
  if (command.kind === 'word.writeCaption' || command.kind === 'word.writeCaptionReference') throw new Error('Use a DOCX caption command');
  if (command.kind === 'word.convertFootnoteToEndnote') {
    const note = ast.word.footnotes.find(note => note.id === command.noteId);
    const paragraph = note?.paragraphId && findParagraph(ast.word.blocks, note.paragraphId)?.paragraph;
    if (!paragraph || ast.word.trackChanges) throw new Error('Select a DOCX body footnote and turn off change tracking before converting it');
    return reparseWordChange(ast, command, paragraph.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.insertCoverPage') {
    if (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) throw new Error('The DOCX cover cannot be edited while protected or tracked');
    const ordinal = ast.word.glossary.findIndex(entry => entry.id === command.entryId);
    const entry = ast.word.glossary[ordinal];
    if (!entry?.blocks.length || !['coverpg', 'cover pages'].includes(entry.gallery?.trim().toLowerCase())) {
      throw new Error('Select a native DOCX cover-page building block');
    }
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'insert'),
      writeCommand: { kind: 'word.insertCoverPage', ordinal, entryName: entry.name },
    });
  }
  if (command.kind === 'word.setContentControlBinding') {
    const control = ast.word.contentControls.find(item => item.contentControlId === command.contentControlId);
    const canBind = control && ['plain-text', 'text', 'date', 'checkbox', 'dropdown', 'combo-box'].includes(control.type)
      && !['both', 'content'].includes(control.lock);
    if (!canBind || ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) {
      throw new Error('Select an unlocked DOCX XML-bindable content control');
    }
    if (!ast.word.customXmlParts.some(part => part.storeItemId === command.storeItemId)) {
      throw new Error('The selected DOCX custom XML data store does not exist');
    }
    return reparseWordChange(ast, command, 'docx:' + control.contentControlId, 'replace');
  }
  if (command.kind === 'word.writeDatabaseCache') throw new Error('Refresh the DOCX DATABASE field from a chosen source');
  if (command.kind === 'word.refreshDatabaseField') {
    const field = ast.word.databaseFields?.find(item => item.id === command.fieldId);
    if (!field || field.locked || ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) {
      throw new Error('Select an unlocked DOCX DATABASE field with editing permitted');
    }
    const declaration = readWordDatabaseInstruction(field.instruction);
    if (!declaration) throw new Error('The DOCX DATABASE declaration does not point to a supported local data source');
    const rows = refreshWordDatabaseValues(declaration, command.sourceName, command.base64);
    return Object.freeze({ ...reparseWordChange(ast, command, 'docx:' + field.id, 'replace'),
      writeCommand: { kind: 'word.writeDatabaseCache', ordinal: field.ordinal, instruction: field.instruction, rows },
    });
  }
  if (command.kind === 'word.writeLinkedFieldCache') throw new Error('Refresh linked DOCX fields from an explicitly chosen source');
  if (command.kind === 'word.refreshLinkedField') {
    const writeCommand = prepareWordLinkedFieldCache(ast, command);
    return Object.freeze({ ...reparseWordChange(ast, command, 'docx:' + command.fieldId, 'replace'), writeCommand });
  }
  if (command.kind === 'word.insertHeadingContents' || command.kind === 'word.updateHeadingContents' || command.kind === 'word.refreshReferencedContents') {
    return editWordHeadingContents(ast, command);
  }
  if (command.kind === 'word.writeHeadingContents') throw new Error('Use a DOCX table of contents command');
  if (command.kind === 'word.markIndexEntry' || command.kind === 'word.insertIndex') {
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found || ast.word.trackChanges) throw new Error('Select an editable DOCX paragraph before adding an index field');
    const marker = command.kind === 'word.markIndexEntry';
    const type = typeof command.identifier === 'string' ? command.identifier.trim() : '';
    if (type && !/^\p{L}$/u.test(type)) throw new Error('DOCX index type must be a letter');
    const instruction = marker ? nativeIndexEntryInstruction(command.entry, command.subentry, type, command.crossReference)
      : 'INDEX' + (type ? ' \\f ' + JSON.stringify(type) : '') + (command.runIn === true ? ' \\r' : '');
    const result = marker ? '' : evaluateWordReferenceField(ast, instruction, command);
    if (result === undefined) throw new Error('No available DOCX index entries for the current page layout');
    return Object.freeze({ ...reparseWordChange(ast, command, found.paragraph.meta.nodeId, 'insert'),
      writeCommand: { kind: 'word.insertField', representation: 'complex', marker,
        paragraphId: command.paragraphId, offset: command.offset, instruction, result },
    });
  }
  if (command.kind === 'word.answerFieldPrompt' || command.kind === 'word.selectAutoTextFieldEntry') {
    return editWordInteractiveField(ast, command);
  }

  if (command.kind === 'word.flattenMailMergeFields') throw new Error('Export DOCX mail merge results to a new document');
  if (command.kind === 'word.writeMailMergeRecipientRules') throw new Error('Edit the inclusion state of a DOCX mail recipient');
  if (command.kind === 'word.setMailMergeRecipientIncluded') {
    if (ast.word.settings?.documentProtection?.enforcement) throw new Error('The DOCX document is protected from mail merge configuration changes');
    const source = ast.word.mailMergeSource;
    const { ordinal, include } = command;
    if (source?.kind !== 'table' || !Number.isSafeInteger(ordinal) || ordinal < 0 || ordinal >= source.records.length || typeof include !== 'boolean') {
      throw new Error('Select a recipient from the available DOCX mail merge source');
    }
    const excluded = new Set(source.excludedRecords);
    if (include) excluded.delete(ordinal); else excluded.add(ordinal);
    const writeCommand = { kind: 'word.writeMailMergeRecipientRules', source, excluded: [...excluded].sort((first, second) => first - second) };
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'), writeCommand });
  }
  if (command.kind === 'word.setMailMergeSource' || command.kind === 'word.setMailMergeMappings') {
    if (ast.word.settings?.documentProtection?.enforcement) throw new Error('The DOCX document is protected from mail merge configuration changes');
    if (command.kind === 'word.setMailMergeSource') readWordMergeInput(command.sourceName, command.dataBase64);
    const source = ast.word.mailMergeSource;
    if (command.kind === 'word.setMailMergeMappings' && source?.kind !== 'table') throw new Error('Select a CSV or TSV data source before mapping DOCX merge fields');
    const writeCommand = command.kind === 'word.setMailMergeMappings'
      ? { ...command, mappings: wordMailMergeMappings(command.mappings, source.columns), mergeColumns: source.columns } : command;
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'), writeCommand });
  }
  if (command.kind === 'word.insertField') {
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found || ast.word.trackChanges) throw new Error('Select an editable DOCX paragraph before inserting a field');
    return reparseWordChange(ast, command, found.paragraph.meta.nodeId, 'insert');
  }
  if (command.kind === 'word.refreshFields') {
    const { writes, unresolved } = evaluateWordFieldResults(ast, { ...command, sourceByteLength: fieldContext.sourceByteLength });
    if (!writes.length) return Object.freeze({ ...noChange(ast), skipWrite: true });
    const edits = nativeWordFieldEdits(writes);
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      diagnostics: Object.freeze(unresolved.map(id => ({ id, reason: 'field-value-unavailable' }))),
      writeCommand: { kind: 'word.applyFieldEdits', edits },
    });
  }
  if (command.kind === 'word.updateField' || command.kind === 'word.deleteField') {
    const field = ast.word.fields.find(item => item.id === command.fieldId && item.sourcePartPath === ast.container.documentPart);
    if (!field) throw new Error('DOCX body field was not found');
    if (field.locked && command.kind === 'word.updateField' && command.locked !== false && (command.result !== undefined || command.instruction !== undefined)) {
      throw new Error('Unlock the DOCX field before changing its contents');
    }
    const { paragraphId, ordinal, instruction } = field;
    const edit = { paragraphId, ordinal, instruction, remove: command.kind === 'word.deleteField', changes: command };
    return Object.freeze({ ...reparseWordChange(ast, command, `docx:${field.id}`, edit.remove ? 'remove' : 'replace'),
      writeCommand: { kind: 'word.applyFieldEdits', edits: [edit] },
    });
  }
  if (command.kind === 'word.applyFieldEdits') throw new Error('Use a DOCX field edit or refresh command');
  if (command.kind === 'word.setSectionLayout') return setSectionLayout(ast, command);
  if (command.kind === 'word.replaceText') return replaceText(ast, command);
  if (paragraphCommandOwnsPackageResources(command)) return undefined;
  const edits = command.kind === 'word.setParagraph'
    ? [command]
    : command.kind === 'word.setParagraphFormat'
      ? [command]
    : command.kind === 'word.setParagraphs'
      ? command.paragraphs.map((edit) => ({ kind: 'word.setParagraph', ...edit }))
      : undefined;
  if (!edits) return undefined;
  let blocks = ast.word.blocks;
  const inverseCommands = [];
  const changedNodeIds = [];
  const editMap = new Map(ast.paragraphEdits.map((edit) => [edit.paragraphId.toLowerCase(), edit]));
  for (const edit of edits) {
    const found = findParagraph(blocks, edit.paragraphId);
    if (!found) throw new Error(`DOCX paragraph was not found: ${edit.paragraphId}`);
    const pending = editMap.get(found.paragraph.id.toLowerCase());
    const editableRuns = edit.kind === 'word.setParagraphFormat'
      ? freeze(structuredClone(found.paragraph.runs.filter(({ revision }) => !revision)))
      : freeze(structuredClone(edit.runs.map(canonicalRun)));
    const runs = preserveRevisionRuns(found.paragraph.runs, editableRuns);
    const paragraphFormat = edit.paragraphFormat === undefined
      ? found.paragraph.paragraphFormat
      : applyParagraphFormatPatch(found.paragraph.paragraphFormat, edit.paragraphFormat);
    const directParagraphFormat = edit.paragraphFormat === undefined
      ? found.paragraph.directParagraphFormat
      : applyParagraphFormatPatch(found.paragraph.directParagraphFormat ?? {}, edit.paragraphFormat);
    if (JSON.stringify(found.paragraph.runs) === JSON.stringify(runs)
      && (edit.paragraphFormat === undefined || JSON.stringify(found.paragraph.paragraphFormat) === JSON.stringify(paragraphFormat))) continue;
    inverseCommands.push(Object.freeze({
      kind: 'word.setParagraph', paragraphId: found.paragraph.id,
      runs: found.paragraph.runs.filter(({ revision }) => !revision),
      paragraphFormat: found.paragraph.paragraphFormat,
    }));
    const nextParagraph = Object.freeze({
      ...found.paragraph,
      text: runs.map(({ text = '' }) => text).join(''),
      runs,
      ...(edit.paragraphFormat === undefined ? {} : { paragraphFormat }),
      ...(edit.paragraphFormat === undefined ? {} : { directParagraphFormat }),
      meta: dirtyMeta(found.paragraph.meta),
    });
    blocks = replaceParagraph(blocks, found.paragraph.id, nextParagraph);
    changedNodeIds.push(found.paragraph.meta.nodeId);
    const serializedParagraphFormat = edit.paragraphFormat === undefined
      ? pending?.paragraphFormat
      : freeze({ ...(pending?.paragraphFormat ?? {}), ...structuredClone(edit.paragraphFormat) });
    const formatOnly = edit.kind === 'word.setParagraphFormat' && pending?.kind !== 'word.setParagraph';
    editMap.set(found.paragraph.id.toLowerCase(), Object.freeze({
      kind: formatOnly ? 'word.setParagraphFormat' : 'word.setParagraph', paragraphId: found.paragraph.id,
      ...(formatOnly ? {} : { runs: editableRuns }),
      ...(serializedParagraphFormat === undefined ? {} : { paragraphFormat: serializedParagraphFormat }),
    }));
  }
  if (changedNodeIds.length === 0) return noChange(ast);
  const rootMeta = dirtyMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      word: Object.freeze({ ...ast.word, blocks }),
      projectionWord: Object.freeze({ ...ast.projectionWord, blocks: stripBlockMetadata(blocks) }),
      paragraphEdits: Object.freeze([...editMap.values()]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze(changedNodeIds),
    structuralChanges: Object.freeze(changedNodeIds.map((nodeId) => Object.freeze({ kind: 'replace', nodeId }))),
    inverse: inverseCommands.length === 1
      ? inverseCommands[0]
      : Object.freeze({ kind: 'document.batch', commands: Object.freeze(inverseCommands.reverse()) }),
  });
}

function formatRunSelection(ast, command) {
  validateWordRunFormat(command.format);
  const found = findParagraph(ast.word.blocks, command.paragraphId);
  if (!found) throw new Error(`DOCX paragraph was not found: ${command.paragraphId}`);
  const { startOffset, endOffset } = command;
  if (!Number.isSafeInteger(startOffset) || !Number.isSafeInteger(endOffset) || startOffset < 0
      || endOffset <= startOffset || endOffset > found.paragraph.text.length) {
    throw new RangeError('DOCX character format range is outside the paragraph');
  }
  if (found.paragraph.runs.some(run => run.revision || run.field || run.drawing || run.math || run.ruby
      || run.noteReference || run.dynamicBlock || run.resourceId || run.image)) {
    throw new Error('Select a paragraph without embedded objects, fields or unresolved text revisions');
  }
  return reparseParagraphChange(ast, command, found.paragraph);
}

function editWordCaption(ast, command) {
  if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing a DOCX caption');
  const found = findParagraph(ast.word.blocks, command.paragraphId)?.paragraph;
  if (!found) throw new Error('Select an editable DOCX paragraph for the caption');
  if (command.kind === 'word.insertCaptionReference') {
    const field = ast.word.fields.find(field => field.id === command.captionFieldId && field.sourcePartPath === ast.container.documentPart
      && /^SEQ(?:\s|$)/iu.test(field.instruction));
    const source = field && findParagraph(ast.word.blocks, field.paragraphId)?.paragraph;
    if (source?.styleId !== 'Caption' || source.id === found.id) throw new Error('Select a native caption in another paragraph');
    const bookmark = ast.word.bookmarks.find(item => item.startParagraphId === source.id && item.endParagraphId === source.id
      && item.startOffset === 0 && item.endOffset === source.text.length && /^[a-z_][a-z0-9_]{0,39}$/iu.test(item.name));
    const result = source.text;
    return Object.freeze({ ...reparseWordChange(ast, command, found.meta.nodeId, 'insert'),
      writeCommand: { kind: 'word.writeCaptionReference', sourceParagraphId: source.id, paragraphId: found.id,
        offset: command.offset, bookmark: bookmark?.name, result },
    });
  }
  if (!['table', 'picture', 'chart'].includes(command.objectKind)
    || typeof command.objectId !== 'string' || !command.objectId || command.objectId.length > 512) {
    throw new Error('Select a picture, chart or table before inserting a DOCX caption');
  }
  const label = typeof command.label === 'string' ? command.label.trim() : '';
  const text = typeof command.text === 'string' ? command.text.trim() : '';
  const placement = command.placement ?? 'after';
  if (!/^[\p{L}_][\p{L}\p{M}\p{N}_-]{0,39}$/u.test(label) || text.length > 4096
    || /[\u0000-\u001f]/u.test(text) || !['before', 'after'].includes(placement)) throw new Error('Invalid DOCX caption label or placement');
  const instruction = 'SEQ ' + label + ' \\* ARABIC';
  const probe = { id: 'word:caption-sequence', sourcePartPath: ast.container.documentPart,
    paragraphId: found.id, ordinal: placement === 'before' ? -1 : Number.MAX_SAFE_INTEGER, instruction, result: '' };
  const projected = { ...ast, word: { ...ast.word, fields: [...ast.word.fields, probe] } };
  const { writes } = evaluateWordFieldResults(projected, { fieldIds: [probe.id] });
  const number = writes[0]?.result;
  if (!number) throw new Error('DOCX caption sequence could not be calculated');
  return Object.freeze({ ...reparseWordChange(ast, command, found.meta.nodeId, 'insert'),
    writeCommand: { kind: 'word.writeCaption', objectKind: command.objectKind, objectId: command.objectId,
      placement, label, text, instruction, number },
  });
}

function editWordHeadingContents(ast, command) {
  if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing a DOCX table of contents');
  const inserting = command.kind === 'word.insertHeadingContents';
  const tables = ast.word.contentsTables ?? [];
  const table = inserting ? undefined : tables.find(item => item.id === command.tableId);
  if (!inserting && (!table || table.locked)) throw new Error('The DOCX table of contents is unavailable or locked');
  if (!inserting && command.scope === 'pages') {
    const paragraphs = new Set(table.paragraphIds);
    const fieldIds = ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart
      && paragraphs.has(field.paragraphId) && /^PAGEREF(?:\s|$)/iu.test(field.instruction) && !field.locked).map(field => field.id);
    if (!fieldIds.length) return Object.freeze({ ...noChange(ast), skipWrite: true });
    const { writes } = evaluateWordFieldResults(ast, { ...command, fieldIds });
    if (!writes.length) return Object.freeze({ ...noChange(ast), skipWrite: true });
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      writeCommand: { kind: 'word.applyFieldEdits', edits: nativeWordFieldEdits(writes) },
    });
  }
  const referenced = command.kind === 'word.refreshReferencedContents';
  if (!inserting && !referenced && command.scope !== 'all') throw new Error('Unknown DOCX table of contents update scope');
  const references = ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart && field.linked?.mode === 'reference');
  if (!inserting && references.length && !referenced) throw new Error('Select the linked reference document to refresh this DOCX table of contents');
  if (referenced && references.length !== 1) throw new Error('Select one reference document for this table of contents');
  const maxDepth = command.depth ?? 3;
  if (inserting && (!Number.isInteger(maxDepth) || maxDepth < 1 || maxDepth > 9)) throw new Error('DOCX table of contents depth must be between 1 and 9');
  const instruction = table?.instruction ?? ('TOC \\o "1-' + maxDepth + '" \\h \\z \\u');
  const options = wordHeadingContentsOptions(instruction);
  if (!options) throw new Error('This DOCX table of contents uses entry types that cannot be rebuilt');
  const afterParagraphId = inserting ? command.afterParagraphId : undefined;
  const excluded = new Set(tables.flatMap(item => item.paragraphIds));
  if (afterParagraphId && (excluded.has(afterParagraphId)
    || !ast.word.blocks.some(block => block.type === 'paragraph' && block.id === afterParagraphId && !block.contentControl))) {
    throw new Error('Place the table of contents directly in the DOCX document body');
  }
  const layoutAnchor = table?.startParagraphId ?? afterParagraphId;
  const section = ast.word.sections.find(section => section.blocks?.some(block => block.id === layoutAnchor));
  const pageLayout = section?.pageLayout ?? ast.word.pageLayout;
  const innerWidth = (pageLayout.width - pageLayout.margins.left - pageLayout.margins.right - (pageLayout.gutter ?? 0));
  const columnCount = pageLayout.columns?.count ?? 1;
  const firstColumn = pageLayout.columns?.items?.[0]?.width;
  const width = firstColumn ?? (innerWidth - (columnCount - 1) * (pageLayout.columns?.spacing ?? 0)) / columnCount;
  const tabStop = Math.round(Math.min(Math.max(width * 20, 240), 31680));
  const rows = [];
  for (const block of ast.word.blocks) {
    if (block.type !== 'paragraph' || excluded.has(block.id)) continue;
    const level = block.outlineLevel === undefined ? undefined : block.outlineLevel + 1;
    if (!level || level < options.levels[0] || level > options.levels[1]) continue;
    const text = block.runs.filter(run => !run.hidden && !run.noteReference).map(run => run.text).join('').replace(/\s+/gu, ' ').trim();
    if (!text) continue;
    const noPage = options.omit && level >= options.omit[0] && level <= options.omit[1];
    const page = noPage ? undefined : command.pagination?.paragraphs?.[block.id]?.label;
    if (!noPage && (typeof page !== 'string' || !page || page.length > 30)) throw new Error('Paginate the full DOCX before building its table of contents');
    rows.push({ paragraphId: block.id, level, text, page });
  }
  if (referenced) rows.push(...wordReferencedHeadingRows(readWordReferencedDocument(ast, command), options, command.referencePagination));
  if (!rows.length || rows.length > 1000) throw new Error('A DOCX table of contents requires between 1 and 1,000 matching headings');
  return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, inserting ? 'insert' : 'replace'),
    writeCommand: { kind: 'word.writeHeadingContents', instruction, rows, tabStop, afterParagraphId,
      startParagraphId: table?.startParagraphId, hyperlinks: options.hyperlinks },
  });
}

function editWordInteractiveField(ast, command) {
  const current = ast.word.fields.find(field => field.id === command.fieldId && field.sourcePartPath === ast.container.documentPart);
  if (!current || current.locked || current.hiddenByParent || ast.word.trackChanges) throw new Error('Select an unlocked DOCX body field');
  const parsed = readWordInteractiveField(current.instruction);
  let result;
  let answerBookmark;
  if (command.kind === 'word.answerFieldPrompt' && (parsed?.kind === 'ask' || parsed?.kind === 'fill')) {
    result = validatedWordFieldAnswer(command.answer, parsed.defaultValue ?? current.result);
    answerBookmark = parsed.bookmark;
  } else if (command.kind === 'word.selectAutoTextFieldEntry' && parsed?.kind === 'autoTextList') {
    const paragraph = findParagraph(ast.word.blocks, current.paragraphId)?.paragraph;
    const choices = wordFieldAutoTextOptions(parsed, paragraph?.styleId, ast.word.glossary ?? [], ast.word.styles ?? []);
    result = choices.find(item => item.id === command.entryId)?.text;
  }
  if (result === undefined) throw new Error('The requested DOCX field entry is unavailable');
  const edit = { paragraphId: current.paragraphId, ordinal: current.ordinal, instruction: current.instruction,
    changes: { result, dirty: false, ...(answerBookmark ? { answerBookmark } : {}) } };
  const matching = answerBookmark ? ast.word.fields.filter(field => {
    if (field.sourcePartPath !== ast.container.documentPart || field.locked || !/^REF(?:\s|$)/iu.test(field.instruction)) return false;
    const target = parseWordFieldInstruction(field.instruction)?.args[0];
    return target?.toLowerCase() === answerBookmark.toLowerCase();
  }).map(field => field.id) : [];
  const related = matching.length ? nativeWordFieldEdits(evaluateWordFieldResults({
    ...ast, word: { ...ast.word, fields: ast.word.fields.map(field => field.id === current.id ? { ...field, result } : field) },
  }, { fieldIds: matching }).writes) : [];
  return Object.freeze({ ...reparseWordChange(ast, command, 'docx:' + current.id, 'replace'),
    writeCommand: { kind: 'word.applyFieldEdits', edits: [edit, ...related] },
  });
}

function nativeWordFieldEdits(writes) {
  return writes.map(({ paragraphId, ordinal, instruction, result, dirty }) => ({
    paragraphId, ordinal, instruction, changes: { result, dirty },
  }));
}

function reparseParagraphChange(ast, command, paragraph) {
  return reparseWordChange(ast, command, paragraph.meta.nodeId, 'replace');
}

function reparseWordChange(ast, command, nodeId, kind) {
  return Object.freeze({
    ast, changed: true, reparseAfterWrite: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind, nodeId })]),
    inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
  });
}

function setTrackChanges(ast, command) {
  if (typeof command.enabled !== 'boolean') throw new TypeError('DOCX track changes enabled must be a boolean');
  if (ast.word.trackChanges === command.enabled) return noChange(ast);
  return settingsChange(ast, {
    field: 'trackChanges',
    before: ast.word.trackChanges,
    after: command.enabled,
    word: Object.freeze({ ...ast.word, trackChanges: command.enabled }),
    projectionWord: Object.freeze({ ...ast.projectionWord, trackChanges: command.enabled }),
    inverse: Object.freeze({ kind: 'word.setTrackChanges', enabled: ast.word.trackChanges }),
  });
}

function setDocumentProtection(ast, command) {
  const protection = validatedDocumentProtection(command.protection);
  const before = ast.word.settings?.documentProtection;
  if (JSON.stringify(before) === JSON.stringify(protection ?? undefined)) return noChange(ast);
  const settings = updateDocumentProtection(ast.word.settings, protection);
  const projectionSettings = updateDocumentProtection(ast.projectionWord.settings, protection);
  return settingsChange(ast, {
    field: 'documentProtection',
    before,
    after: protection ?? undefined,
    word: Object.freeze({ ...ast.word, settings }),
    projectionWord: Object.freeze({ ...ast.projectionWord, settings: projectionSettings }),
    inverse: Object.freeze({ kind: 'word.setDocumentProtection', protection: before ?? null }),
  });
}

function validatedDocumentProtection(value) {
  if (value === null) return null;
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new TypeError('DOCX document protection must be an object or null');
  }
  if (!['comments', 'forms', 'none', 'readOnly', 'trackedChanges'].includes(value.edit)) {
    throw new TypeError('DOCX document protection edit mode is invalid');
  }
  if (typeof value.enforcement !== 'boolean' || typeof value.formatting !== 'boolean') {
    throw new TypeError('DOCX document protection enforcement and formatting must be booleans');
  }
  return freeze(structuredClone(value));
}

function updateDocumentProtection(current, protection) {
  const settings = current
    ? { ...current }
    : {
      partPath: 'word/settings.xml',
      view: {},
      flags: {},
      values: {},
      documentVariables: [],
      compatibility: [],
    };
  if (protection === null) delete settings.documentProtection;
  else settings.documentProtection = protection;
  return freeze(settings);
}

function settingsChange(ast, { field, before, after, word, projectionWord, inverse }) {
  const nodeId = 'docx:settings';
  const rootMeta = dirtyMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      word,
      projectionWord,
      dirtySettingsFields: Object.freeze([...new Set([...ast.dirtySettingsFields, field])]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId, property: field, before, after,
    })]),
    inverse,
  });
}

const SECTION_LAYOUT_FIELDS = Object.freeze([
  'orientation', 'pageWidth', 'pageHeight', 'margins', 'gutter',
  'headerDistance', 'footerDistance', 'columns', 'sectionStart', 'pageNumberStart', 'grid',
]);
const PAGE_SIZE_FIELDS = new Set(['orientation', 'pageWidth', 'pageHeight']);

function setSectionLayout(ast, command) {
  const section = command.sectionId === undefined
    ? ast.word.sections.at(-1)
    : ast.word.sections.find(({ id }) => sameWordId(id, command.sectionId));
  if (!section) throw new Error(`DOCX section does not exist: ${command.sectionId}`);
  const touched = SECTION_LAYOUT_FIELDS.filter((field) => command[field] !== undefined);
  if (touched.length === 0) return noChange(ast);
  const before = section.pageLayout;
  const pageLayout = structuredClone(before);
  if (command.pageWidth !== undefined) pageLayout.width = roundTwipPoint(command.pageWidth);
  if (command.pageHeight !== undefined) pageLayout.height = roundTwipPoint(command.pageHeight);
  if (command.orientation === 'landscape' && pageLayout.width < pageLayout.height) {
    [pageLayout.width, pageLayout.height] = [pageLayout.height, pageLayout.width];
  }
  if (command.orientation === 'portrait' && pageLayout.width > pageLayout.height) {
    [pageLayout.width, pageLayout.height] = [pageLayout.height, pageLayout.width];
  }
  pageLayout.orientation = command.orientation
    ?? (pageLayout.width > pageLayout.height ? 'landscape' : 'portrait');
  if (command.margins !== undefined) {
    pageLayout.margins = { ...pageLayout.margins };
    for (const side of ['top', 'right', 'bottom', 'left']) {
      if (command.margins[side] !== undefined) pageLayout.margins[side] = roundTwipPoint(command.margins[side]);
    }
  }
  for (const [field, property] of [
    ['gutter', 'gutter'], ['headerDistance', 'headerDistance'], ['footerDistance', 'footerDistance'],
  ]) {
    if (command[field] !== undefined) pageLayout[property] = roundTwipPoint(command[field]);
  }
  if (command.columns !== undefined) pageLayout.columns = {
    count: command.columns.count,
    spacing: roundTwipPoint(command.columns.spacing),
    separator: command.columns.separator === true,
    ...(command.columns.items ? { equalWidth: false, items: command.columns.items.map(({ width, spacing }) => ({
      width: roundTwipPoint(width), ...(spacing === undefined ? {} : { spacing: roundTwipPoint(spacing) }),
    })) } : {}),
  };
  if (command.grid === null) delete pageLayout.grid;
  else if (command.grid !== undefined) pageLayout.grid = normalizeWordDocumentGrid(command.grid);
  if (command.sectionStart !== undefined) pageLayout.sectionStart = command.sectionStart;
  if (command.pageNumberStart === null) delete pageLayout.pageNumberStart;
  else if (command.pageNumberStart !== undefined) pageLayout.pageNumberStart = command.pageNumberStart;
  if (JSON.stringify(before) === JSON.stringify(pageLayout)) return noChange(ast);

  const replacement = Object.freeze({
    ...section, pageLayout: freeze(pageLayout), meta: dirtyMeta(section.meta),
  });
  const sections = Object.freeze(ast.word.sections.map((candidate) => (
    sameWordId(candidate.id, section.id) ? replacement : candidate
  )));
  const previousDirty = ast.dirtySectionLayouts[section.id] ?? { fields: [], marginFields: [] };
  const marginFields = command.margins === undefined
    ? previousDirty.marginFields
    : [...new Set([
        ...previousDirty.marginFields,
        ...['top', 'right', 'bottom', 'left'].filter((side) => command.margins[side] !== undefined),
      ])];
  const rootMeta = dirtyMeta(ast.meta);
  const inverse = { kind: 'word.setSectionLayout', sectionId: section.id };
  for (const field of touched) {
    if (field === 'pageWidth') inverse.pageWidth = before.width;
    else if (field === 'pageHeight') inverse.pageHeight = before.height;
    else if (field === 'margins') inverse.margins = Object.fromEntries(
      Object.keys(command.margins).map((side) => [side, before.margins[side]]),
    );
    else if (field === 'pageNumberStart' || field === 'grid') inverse[field] = before[field] ?? null;
    else inverse[field] = structuredClone(before[field]);
  }
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      word: Object.freeze({ ...ast.word, sections }),
      projectionWord: Object.freeze({ ...ast.projectionWord, sections: stripSectionMetadata(sections) }),
      dirtySectionLayouts: Object.freeze({
        ...ast.dirtySectionLayouts,
        [section.id]: Object.freeze({
          fields: Object.freeze([...new Set([...previousDirty.fields, ...touched])]),
          marginFields: Object.freeze(marginFields),
        }),
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, section.meta.nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([section.meta.nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId: section.meta.nodeId, property: 'pageLayout', before, after: replacement.pageLayout,
    })]),
    inverse: Object.freeze(inverse),
  });
}

function roundTwipPoint(value) {
  return Math.round(value * 20) / 20;
}

const TABLE_FIELDS = Object.freeze(['width', 'alignment', 'layout', 'indent', 'cellSpacing', 'shading', 'borders']);
const ROW_FIELDS = Object.freeze(['height', 'heightRule', 'repeatHeader', 'cantSplit']);
const CELL_FIELDS = Object.freeze(['width', 'verticalAlign', 'textDirection', 'shading', 'borders', 'margins']);
const TABLE_GRID_EDITS = new Set(['word.insertTableRow', 'word.deleteTableRow', 'word.insertTableColumn',
  'word.deleteTableColumn', 'word.mergeTableCells', 'word.splitTableCell']);

function assertBodyTableInsertion(ast, paragraphId) {
  if (paragraphId === undefined) return;
  const target = typeof paragraphId === 'string' && findParagraphLocation(ast.word.blocks, paragraphId);
  if (!target || target.container !== ast.word.blocks) throw new Error('DOCX tables must be inserted at a body paragraph');
}

function setTableProperties(ast, command) {
  if (command.properties?.styleId !== undefined) return undefined;
  const table = findTable(ast.word.blocks, command.tableId);
  if (!table) throw new Error(`DOCX table was not found: ${command.tableId}`);
  return tablePropertyChange(ast, command, table, 'table', TABLE_FIELDS);
}

function setTableRowProperties(ast, command) {
  const table = findTable(ast.word.blocks, command.tableId);
  if (!table) throw new Error(`DOCX table was not found: ${command.tableId}`);
  const row = table.rows.find(({ id }) => sameWordId(id, command.rowId));
  if (!row) throw new Error(`DOCX table row was not found: ${command.rowId}`);
  return tablePropertyChange(ast, command, row, 'row', ROW_FIELDS, table);
}

function setTableCellProperties(ast, command) {
  const table = findTable(ast.word.blocks, command.tableId);
  if (!table) throw new Error(`DOCX table was not found: ${command.tableId}`);
  const cell = table.rows.flatMap(({ cells }) => cells).find(({ id }) => sameWordId(id, command.cellId));
  if (!cell) throw new Error(`DOCX table cell was not found: ${command.cellId}`);
  return tablePropertyChange(ast, command, cell, 'cell', CELL_FIELDS, table);
}

function tablePropertyChange(ast, command, target, targetKind, allowedFields, table = target) {
  if (!command.properties || typeof command.properties !== 'object' || Array.isArray(command.properties)) {
    throw new TypeError('DOCX table properties must be an object');
  }
  const directKey = `direct${capitalize(targetKind)}Properties`;
  const inheritedKey = `inherited${capitalize(targetKind)}Properties`;
  const touched = allowedFields.filter((field) => command.properties[field] !== undefined);
  if (touched.length === 0) return noChange(ast);
  const direct = applyDirectPropertyPatch(target[directKey] ?? {}, command.properties, touched);
  const effective = mergeTablePropertyLayer(target[inheritedKey] ?? {}, direct, targetKind);
  const changed = touched.some((field) => JSON.stringify(target[field]) !== JSON.stringify(effective[field]));
  if (!changed && JSON.stringify(target[directKey] ?? {}) === JSON.stringify(direct)) return noChange(ast);
  const inverseProperties = Object.fromEntries(touched.map((field) => [field,
    target[directKey]?.[field] === undefined ? null : structuredClone(target[directKey][field]),
  ]));
  const nextTargetValue = {
    ...target,
    ...Object.fromEntries(allowedFields.map((field) => [field, effective[field]])),
    [directKey]: direct,
    meta: dirtyMeta(target.meta),
  };
  for (const field of allowedFields) if (effective[field] === undefined) delete nextTargetValue[field];
  const nextTarget = Object.freeze(nextTargetValue);
  const blocks = updateTableTarget(ast.word.blocks, table.id, targetKind, target.id, nextTarget);
  const nodeId = target.meta.nodeId;
  const dirtyTableProperties = addDirtyTableProperties(ast.dirtyTableProperties, nodeId, {
    kind: command.kind,
    tableId: table.id,
    targetId: target.id,
    fields: touched,
  });
  const rootMeta = dirtyMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      word: Object.freeze({ ...ast.word, blocks }),
      projectionWord: Object.freeze({ ...ast.projectionWord, blocks: stripBlockMetadata(blocks) }),
      dirtyTableProperties,
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze(touched.map((property) => Object.freeze({
      kind: 'property', nodeId, property, before: target[property], after: effective[property],
    }))),
    inverse: Object.freeze({
      kind: command.kind,
      tableId: table.id,
      ...(targetKind === 'row' ? { rowId: target.id } : {}),
      ...(targetKind === 'cell' ? { cellId: target.id } : {}),
      properties: Object.freeze(inverseProperties),
    }),
  });
}

function applyDirectPropertyPatch(current, patch, fields) {
  const next = structuredClone(current);
  for (const field of fields) {
    if (patch[field] === null) delete next[field];
    else next[field] = structuredClone(patch[field]);
  }
  return freeze(next);
}

function mergeTablePropertyLayer(inherited, direct, kind) {
  const merged = { ...inherited, ...direct };
  if (inherited.borders || direct.borders) merged.borders = { ...(inherited.borders ?? {}), ...(direct.borders ?? {}) };
  if (kind === 'cell' && (inherited.margins || direct.margins)) {
    merged.margins = { ...(inherited.margins ?? {}), ...(direct.margins ?? {}) };
  }
  return merged;
}

function addDirtyTableProperties(current, nodeId, addition) {
  const previous = current[nodeId];
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze({
      ...addition,
      fields: Object.freeze([...new Set([...(previous?.fields ?? []), ...addition.fields])]),
    }),
  });
}

function capitalize(value) {
  return value[0].toUpperCase() + value.slice(1);
}

function setLastRenderedPageBreaks(ast, command) {
  if (!Array.isArray(command.breaks) || command.breaks.length > 100_000) {
    throw new TypeError('DOCX pagination metadata must be an array of at most 100,000 page breaks');
  }
  const paragraphList = allParagraphs(ast.word.blocks);
  if (paragraphList.some(({ runs }) => runs.some(protectedPaginationRun))) return undefined;
  const requested = new Map();
  const seen = new Set();
  for (const item of command.breaks) {
    const paragraph = paragraphList.find(({ id }) => sameWordId(id, item?.paragraphId));
    if (!paragraph) throw new Error(`DOCX paragraph was not found: ${item?.paragraphId}`);
    if (!Number.isSafeInteger(item.offset) || item.offset < 0 || item.offset > paragraph.text.length) {
      throw new RangeError(`DOCX pagination offset is invalid: ${item.offset}`);
    }
    const key = `${paragraph.id.toLowerCase()}:${item.offset}`;
    if (seen.has(key)) throw new TypeError('DOCX pagination metadata contains a duplicate page break');
    seen.add(key);
    const offsets = requested.get(paragraph.id) ?? [];
    offsets.push(item.offset);
    requested.set(paragraph.id, offsets);
  }
  const inverseBreaks = collectLastRenderedPageBreaks(ast.word.blocks);
  let blocks = ast.word.blocks;
  const changedNodeIds = [];
  for (const paragraph of paragraphList) {
    let runs = paragraph.runs.filter(({ lastRenderedPageBreak }) => !lastRenderedPageBreak);
    for (const offset of [...(requested.get(paragraph.id) ?? [])].sort((left, right) => right - left)) {
      runs = insertLastRenderedPageBreak(runs, offset);
    }
    runs = freeze(runs.map((run) => Object.freeze(run)));
    if (JSON.stringify(runs) === JSON.stringify(paragraph.runs)) continue;
    const replacement = Object.freeze({ ...paragraph, runs, meta: dirtyMeta(paragraph.meta) });
    blocks = replaceParagraph(blocks, paragraph.id, replacement);
    changedNodeIds.push(paragraph.meta.nodeId);
  }
  if (changedNodeIds.length === 0) return noChange(ast);
  const rootMeta = dirtyMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      word: Object.freeze({ ...ast.word, blocks }),
      projectionWord: Object.freeze({ ...ast.projectionWord, blocks: stripBlockMetadata(blocks) }),
      dirtyPagination: true,
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze(changedNodeIds),
    structuralChanges: Object.freeze(changedNodeIds.map((nodeId) => Object.freeze({
      kind: 'replace', nodeId, field: 'lastRenderedPageBreaks',
    }))),
    inverse: Object.freeze({ kind: 'word.setLastRenderedPageBreaks', breaks: inverseBreaks }),
  });
}

function protectedPaginationRun(run) {
  return run.revision || run.noteReference || run.storyReferenceMark || run.noteSeparatorMark
    || run.dynamicBlock || run.math || run.ruby;
}

function insertLastRenderedPageBreak(runs, offset) {
  let cursor = 0;
  const output = [];
  for (const [index, run] of runs.entries()) {
    const end = cursor + run.text.length;
    if (offset >= cursor && offset <= end) {
      const split = offset - cursor;
      if (split > 0) output.push({ ...run, text: run.text.slice(0, split) });
      output.push({ text: '', lastRenderedPageBreak: true });
      if (split < run.text.length) output.push({ ...run, text: run.text.slice(split) });
      output.push(...runs.slice(index + 1));
      return output;
    }
    output.push(run);
    cursor = end;
  }
  if (offset === cursor) return [...output, { text: '', lastRenderedPageBreak: true }];
  throw new RangeError(`DOCX pagination offset is invalid: ${offset}`);
}

function collectLastRenderedPageBreaks(blocks) {
  const output = [];
  for (const paragraph of allParagraphs(blocks)) {
    let offset = 0;
    for (const run of paragraph.runs) {
      if (run.lastRenderedPageBreak) output.push(Object.freeze({ paragraphId: paragraph.id, offset }));
      offset += run.text.length;
    }
  }
  return Object.freeze(output);
}

function replaceText(ast, command) {
  if (typeof command.search !== 'string' || command.search.length === 0) throw new TypeError('DOCX replacement search must be non-empty text');
  if (typeof command.replacement !== 'string') throw new TypeError('DOCX replacement value must be text');
  const edits = [];
  for (const paragraph of allParagraphs(ast.word.blocks)) {
    const editableRuns = paragraph.runs.filter(({ revision }) => !revision);
    const source = editableRuns.map(({ text = '' }) => text).join('');
    const replaced = replaceWordValue(source, command.search, command.replacement, command);
    if (replaced.count === 0) continue;
    if (paragraph.runs.some(protectedReplacementRun)) return undefined;
    edits.push(Object.freeze({
      paragraphId: paragraph.id,
      runs: distributeWordRunText(editableRuns, replaced.value),
    }));
    if (command.all === false) break;
  }
  if (edits.length === 0) return undefined;
  return applyDocxDocumentAstCommand(ast, {
    kind: 'word.setParagraphs',
    paragraphs: edits,
  });
}

function allParagraphs(blocks) {
  const output = [];
  for (const block of blocks) {
    if (block.type === 'paragraph') output.push(block);
    else if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) output.push(...allParagraphs(cell.blocks));
    }
  }
  return output;
}

function protectedReplacementRun(run) {
  return run.revision || run.math || run.noteReference || run.storyReferenceMark
    || run.noteSeparatorMark || run.dynamicBlock || run.lastRenderedPageBreak
    || run.symbol || run.ruby || run.break || run.hyphen || run.positionalTab;
}

function replaceWordValue(value, search, replacement, command) {
  const source = command.matchCase === true ? value : value.toLocaleLowerCase('und');
  const needle = command.matchCase === true ? search : search.toLocaleLowerCase('und');
  let offset = 0;
  let output = '';
  let count = 0;
  while (offset <= value.length) {
    const found = source.indexOf(needle, offset);
    if (found < 0) break;
    const end = found + search.length;
    if (command.wholeWord === true && !isWholeWordMatch(value, found, end)) {
      output += value.slice(offset, end);
      offset = end;
      continue;
    }
    output += value.slice(offset, found) + replacement;
    offset = end;
    count += 1;
    if (command.all === false) break;
  }
  return { count, value: count === 0 ? value : output + value.slice(offset) };
}

function isWholeWordMatch(value, start, end) {
  return !/[\p{L}\p{M}\p{N}_]/u.test([...value.slice(0, start)].at(-1) ?? '')
    && !/[\p{L}\p{M}\p{N}_]/u.test([...value.slice(end)][0] ?? '');
}

function distributeWordRunText(runs, value) {
  let offset = 0;
  return Object.freeze(runs.map((run, index) => {
    const take = index === runs.length - 1
      ? value.length - offset
      : Math.min(run.text.length, value.length - offset);
    const text = value.slice(offset, offset + Math.max(0, take));
    offset += Math.max(0, take);
    return Object.freeze({ ...run, text });
  }));
}

function paragraphCommandOwnsPackageResources(command) {
  const formats = command.kind === 'word.setParagraphs'
    ? command.paragraphs.map(({ paragraphFormat }) => paragraphFormat)
    : command.kind === 'word.setParagraph' || command.kind === 'word.setParagraphFormat'
      ? [command.paragraphFormat]
      : [];
  return formats.some((format) => format
    && (format.listDefinition !== undefined || format.listType === 'bullet' || format.listType === 'number'));
}

function applyParagraphFormatPatch(current, patch) {
  const next = structuredClone(current ?? {});
  if (typeof patch.hangingIndent === 'number') delete next.firstLineIndent;
  if (typeof patch.firstLineIndent === 'number') delete next.hangingIndent;
  for (const [key, value] of Object.entries(patch)) {
    if (value === undefined) continue;
    if (value === null) {
      delete next[key];
      continue;
    }
    next[key] = key === 'tabStops'
      ? structuredClone(value).sort((left, right) => left.position - right.position)
      : structuredClone(value);
  }
  return freeze(next);
}

function preserveRevisionRuns(existingRuns, editableRuns) {
  const buckets = new Map();
  let editableIndex = 0;
  for (const run of existingRuns) {
    if (!run.revision) {
      editableIndex += 1;
      continue;
    }
    const bucket = buckets.get(editableIndex) ?? [];
    bucket.push(run);
    buckets.set(editableIndex, bucket);
  }
  if (!buckets.size) return editableRuns;
  const result = [];
  for (let index = 0; index <= editableRuns.length; index += 1) {
    result.push(...(buckets.get(Math.min(index, editableRuns.length)) ?? []));
    if (index < editableRuns.length) result.push(editableRuns[index]);
  }
  for (const [index, runs] of buckets) {
    if (index > editableRuns.length) result.push(...runs);
  }
  return freeze(result);
}

export function materializeDocxDocumentAst(ast, sourceEntries, clock) {
  assertDocxDocumentAst(ast);
  const entries = compileDocxPackageEntries(ast.mainPart, sourceEntries);
  const dirtySettings = new Set(ast.dirtySettingsFields);
  if (dirtySettings.has('trackChanges')) {
    applyWordDocumentCommand(entries, {
      kind: 'word.setTrackChanges', enabled: ast.word.trackChanges,
    }, clock);
  }
  if (dirtySettings.has('documentProtection')) {
    applyWordDocumentCommand(entries, {
      kind: 'word.setDocumentProtection',
      protection: ast.word.settings?.documentProtection ?? null,
    }, clock);
  }
  for (const descriptor of Object.values(ast.dirtyTableProperties)) {
    const table = findTable(ast.word.blocks, descriptor.tableId);
    if (!table) continue;
    const target = descriptor.kind === 'word.setTableProperties'
      ? table
      : descriptor.kind === 'word.setTableRowProperties'
        ? table.rows.find(({ id }) => sameWordId(id, descriptor.targetId))
        : table.rows.flatMap(({ cells }) => cells).find(({ id }) => sameWordId(id, descriptor.targetId));
    if (!target) continue;
    const targetKind = descriptor.kind === 'word.setTableProperties'
      ? 'table'
      : descriptor.kind === 'word.setTableRowProperties' ? 'row' : 'cell';
    const direct = target[`direct${capitalize(targetKind)}Properties`] ?? {};
    const properties = Object.fromEntries(descriptor.fields.map((field) => [
      field, direct[field] === undefined ? null : structuredClone(direct[field]),
    ]));
    applyWordDocumentCommand(entries, {
      kind: descriptor.kind,
      materializeDirect: true,
      tableId: table.id,
      ...(targetKind === 'row' ? { rowId: target.id } : {}),
      ...(targetKind === 'cell' ? { cellId: target.id } : {}),
      properties,
    }, clock);
  }
  for (const [sectionId, descriptor] of Object.entries(ast.dirtySectionLayouts)) {
    const section = ast.word.sections.find(({ id }) => sameWordId(id, sectionId));
    if (!section) continue;
    const layout = section.pageLayout;
    const fields = new Set(descriptor.fields);
    const command = { kind: 'word.setSectionLayout', sectionId: section.id };
    if ([...PAGE_SIZE_FIELDS].some((field) => fields.has(field))) {
      command.orientation = layout.orientation;
      command.pageWidth = layout.width;
      command.pageHeight = layout.height;
    }
    if (fields.has('margins')) command.margins = Object.fromEntries(
      descriptor.marginFields.map((side) => [side, layout.margins[side]]),
    );
    for (const field of ['gutter', 'headerDistance', 'footerDistance', 'columns', 'sectionStart']) {
      if (fields.has(field)) command[field] = structuredClone(layout[field]);
    }
    if (fields.has('pageNumberStart')) command.pageNumberStart = layout.pageNumberStart ?? null;
    if (fields.has('grid')) command.grid = structuredClone(layout.grid ?? null);
    applyWordDocumentCommand(entries, { ...command, materializeDirect: true }, clock);
  }
  for (const command of ast.blockStructureEdits) {
    applyWordDocumentCommand(entries, { ...command, materializeDirect: true }, clock);
  }
  for (const command of ast.paragraphEdits) {
    applyWordDocumentCommand(entries, { ...command, materializeDirect: true }, clock);
  }
  for (const command of ast.noteEdits) applyWordDocumentCommand(entries, command, clock);
  for (const command of ast.bookmarkEdits) applyWordDocumentCommand(entries, command, clock);
  for (const command of ast.sectionBreakEdits) applyWordDocumentCommand(entries, command, clock);
  if (ast.dirtyPagination) applyWordDocumentCommand(entries, {
    kind: 'word.setLastRenderedPageBreaks',
    materializeDirect: true,
    breaks: collectLastRenderedPageBreaks(ast.word.blocks),
  }, clock);
  return entries;
}

export function projectDocxDocumentAst(ast, filePath, resourceUrlBuilder = defaultResourceUrl) {
  assertDocxDocumentAst(ast);
  const source = ast.projectionWord;
  const lastSection = source.sections.at(-1);
  // Imported files can contain trailing blocks after the body section properties.
  const word = lastSection && lastSection.endBlockIndex < source.blocks.length
    ? { ...source, sections: [...source.sections.slice(0, -1), { ...lastSection, endBlockIndex: source.blocks.length }] }
    : source;
  return {
    ...ast.preview,
    word: { ...word, stories: wordStories(word, ast.container) },
    path: filePath,
    title: filePath.split(/[\\/]/u).at(-1) ?? filePath,
    resources: Object.fromEntries(Object.entries(ast.preview.resources).map(([resourceId, resource]) => [
      resourceId,
      { ...resource, url: resourceUrlBuilder(filePath, resource.path) },
    ])),
  };
}

export function assertDocxDocumentAst(ast) {
  if (!ast || ast.kind !== DOCX_DOCUMENT_AST_KIND || !ast.word || !Array.isArray(ast.word.blocks)) {
    throw new TypeError('DOCX document AST is invalid');
  }
}

function annotateBlocks(blocks, documentPart) {
  return Object.freeze(blocks.map(({ sourceSpan, ...block }) => {
    if (block.type === 'paragraph') return Object.freeze({ ...block, meta: nodeMeta(`docx:${block.id}`, documentPart, sourceSpan) });
    if (block.type !== 'table') return freeze(structuredClone(block));
    return Object.freeze({
      ...block,
      meta: nodeMeta(`docx:${block.id}`, documentPart, sourceSpan),
      rows: Object.freeze(block.rows.map(({ sourceSpan: rowSpan, ...row }) => Object.freeze({
        ...row,
        meta: nodeMeta(`docx:${row.id}`, documentPart, rowSpan),
        cells: Object.freeze(row.cells.map(({ sourceSpan: cellSpan, ...cell }) => Object.freeze({
          ...cell,
          meta: nodeMeta(`docx:${cell.id}`, documentPart, cellSpan),
          blocks: annotateBlocks(cell.blocks, documentPart),
        }))),
      }))),
    });
  }));
}

function findTable(blocks, tableId) {
  for (const block of blocks) {
    if (block.type === 'table' && sameWordId(block.id, tableId)) return block;
    if (block.type !== 'table') continue;
    for (const row of block.rows) for (const cell of row.cells) {
      const nested = findTable(cell.blocks, tableId);
      if (nested) return nested;
    }
  }
  return undefined;
}

function updateTableTarget(blocks, tableId, targetKind, targetId, replacement) {
  return Object.freeze(blocks.map((block) => {
    if (block.type !== 'table') return block;
    if (sameWordId(block.id, tableId)) {
      if (targetKind === 'table') return replacement;
      return Object.freeze({
        ...block,
        rows: Object.freeze(block.rows.map((row) => {
          if (targetKind === 'row' && sameWordId(row.id, targetId)) return replacement;
          return Object.freeze({
            ...row,
            cells: Object.freeze(row.cells.map((cell) => (
              targetKind === 'cell' && sameWordId(cell.id, targetId) ? replacement : cell
            ))),
          });
        })),
      });
    }
    return Object.freeze({
      ...block,
      rows: Object.freeze(block.rows.map((row) => Object.freeze({
        ...row,
        cells: Object.freeze(row.cells.map((cell) => Object.freeze({
          ...cell,
          blocks: updateTableTarget(cell.blocks, tableId, targetKind, targetId, replacement),
        }))),
      }))),
    });
  }));
}

function sameWordId(left, right) {
  return typeof left === 'string' && typeof right === 'string' && left.toLowerCase() === right.toLowerCase();
}

const DIRECT_RUN_FORMAT_KEYS = Object.freeze([
  'bold', 'italic', 'underline', 'underlineStyle', 'underlineColor', 'strike', 'doubleStrike', 'capitalization',
  'outline', 'shadow', 'emboss', 'imprint', 'hidden', 'webHidden', 'noProof',
  'fontFamily', 'eastAsiaFont', 'complexScriptFont', 'language',
  'eastAsiaLanguage', 'bidiLanguage', 'rightToLeft', 'complexScript',
  'eastAsianLayout', 'fontSize', 'complexScriptFontSize', 'kerning',
  'characterSpacing', 'scaling', 'position', 'color', 'highlight', 'highlightName', 'verticalAlign', 'glyphFill', 'glyphOutline',
]);

function canonicalRun(run) {
  const directFormat = Object.fromEntries(DIRECT_RUN_FORMAT_KEYS
    .filter((key) => run[key] !== undefined)
    .map((key) => [key, run[key]]));
  const symbol = run.symbol && Number.isSafeInteger(run.symbol.codePoint)
    ? {
      ...run.symbol,
      character: String.fromCodePoint(run.symbol.codePoint),
      fontFamily: run.symbol.fontFamily?.trim() || 'Symbol',
    }
    : run.symbol;
  return {
    ...run,
    ...(symbol ? { symbol } : {}),
    ...(Object.keys(directFormat).length ? { directFormat } : {}),
  };
}

function nodeMeta(nodeId, locator, sourceSpan) {
  return createNodeMeta({ nodeId, sourceAnchor: { containerId: 'docx-package', locator, ...(sourceSpan ? { sourceSpan } : {}) }, extensionSlots: [] });
}

function dirtyMeta(meta) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]) });
}

function freeze(value) {
  if (!value || typeof value !== 'object' || Object.isFrozen(value)) return value;
  for (const nested of Object.values(value)) freeze(nested);
  return Object.freeze(value);
}

function defaultResourceUrl(sourceFilePath, partPath) {
  const normalized = normalizePartPath(partPath) ?? partPath;
  return `/api/workbench/office/resource?path=${encodeURIComponent(sourceFilePath)}&part=${encodeURIComponent(normalized)}`;
}
