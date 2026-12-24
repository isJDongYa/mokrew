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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { WordRun, WordDrawing } from '../ast/wordModel.js';
import type { WordPageLayout, ParagraphProperties } from '../ast/wordFormatting.js';
import type { WordFieldChange } from '../wordCommandInputs.js';
import type { DocxBlock, DocxTable, DocxParagraph } from '../ast/documentAst.js';
import type { WordCommand, WordDocumentEditCommand, WordSessionSnapshot, WordTextRunEdit } from '../wordTypes.js';
import { captionReferenceParts } from '@mokrew/docx-shared/reference-number';
import { coverArea } from './native/wordCoverDesign.js';
import { coverDesigns } from '@mokrew/docx-shared/cover-pages';
import { selectedChartRelationship } from '../wordChartDrawing.js';
import { assertWordFieldPermissions } from '../wordPermissionRanges.js';
import { bindDerivedPlan, fieldEditPlan } from './derivedPlan.js';
import { checkFieldLocation } from '../wordLinkedFields.js';
import { fieldSourceStamp } from '../fieldCache.js';
import { checkDocxPageInstance } from '../ast/layout.js';
import { checkWordGridEdit } from '../ast/tableGrid.js';
import { equivalentWordMathLinear } from '../wordMathLinear.js';
import { wordRevisionsInScope } from '@mokrew/docx-shared/revision-selection';
import { isWordTextBoxCommand } from './native/wordTextBoxEditing.js';
import { isWordShapeGroupCommand, bindGroupOrigins, groupOrigins } from './native/wordShapeGrouping.js';
import { wordThemeRequest } from './native/wordThemeEditing.js';
import { wordWatermarkRequest } from './native/wordWatermarkEditing.js';
import { normalizeWordDocumentGrid } from './native/wordDocumentGrid.js';
import { prepareDocxBlockMove } from './blockStructure.js';
import { findParagraph, findParagraphLocation } from '../ast/documentTree.js';
import { applyDocxInlineSymbolCommand } from './inlineSymbols.js';
import { prepareDocxParagraphLifecycleEdit } from './paragraphLifecycle.js';
import { applyDocxNoteCommand } from './notes.js';
import { applyDocxBookmarkCommand } from './bookmarks.js';
import { prepareDocxBreakEdit } from './sectionBreaks.js';
import { validateWordRunFormat } from './native/runFormatting.js';
import { isWordStyleEdit } from './native/wordStyleEditing.js';
import { applyWordListCommand } from './wordListCommands.js';
import { isWordTableLayoutEdit } from './native/wordTableLayoutEditing.js';
import { isWordTextSelectionEdit } from './native/wordTextSelection.js';
import { isWordTableContentEdit } from './native/wordTableContentEditing.js';
import { planSourceChange } from './native/wordBibliographyEditing.js';
import { isWordBibliographyStyle } from '../wordBibliography.js';
import { bibliographyInstruction, citationInstruction, evaluateWordBibliography, wordBibliographicSourceTags } from '../wordBibliographyFields.js';
import { wordHeadingContentsOptions, wordContentsLevel } from '../wordContentsGroups.js';
import { readWordReferenceEntry,nativeIndexEntryInstruction,wordIndexInstruction,indexRefreshNotice } from '@mokrew/docx-shared/reference-entries';
import { readWordInteractiveField, validatedWordFieldAnswer, wordFieldAutoTextOptions } from '../wordInteractiveFields.js';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';
import { greetingWithFallback } from '../wordMailMergeRules.js';
import { defaultWordMergeMappings, readWordMergeInput, wordMailMergeMappings } from '../wordMailMergeSource.js';
import { evaluateLegacyFormExit, evaluateWordFieldResults, evaluateWordReferenceField, validFormText } from '../wordFieldEvaluation.js';

import { prepareWordLinkedFieldCache, readWordReferenceTarget, wordReferencedHeadingRows } from './wordLinkedEdits.js';
import { readWordDatabaseInstruction, refreshWordDatabaseValues } from '../wordDatabaseFields.js';
import { assertDocxDocumentAst, freezeDocxTree } from '../ast/documentAst.js';

type FieldContext = {filePath:string;sourceByteLength?:number};
type FieldWrite = ReturnType<typeof evaluateWordFieldResults>['writes'][number];
type Protection = NonNullable<WordSessionSnapshot['word']['settings']>['documentProtection'];
type SettingChange = {field:'trackChanges';before:boolean;after:boolean;inverse:WordCommand<'word.setTrackChanges'>} |
  {field:'documentProtection';before:Protection;after:Protection;inverse:{kind:'word.setDocumentProtection';protection:Protection|null}};
type SectionBackup = {kind:'word.setSectionLayout';sectionId:string;pageWidth?:number;pageHeight?:number;
  margins?:Partial<WordPageLayout['margins']>} & {
    [K in Exclude<typeof SECTION_LAYOUT_FIELDS[number],'pageWidth'|'pageHeight'|'margins'>]?: WordPageLayout[K]|null
  };
export type DocxCommandDiagnostic = {reason:string;id?:string;role?:string;paragraphId?:string;ordinal?:number;
  sourcePartPath?:string;updated?:boolean;message?:string};
export type DocxPlannedChange = {
  ast:WordSessionSnapshot;
  changed:boolean;
  skipWrite?:boolean;
  reparseAfterWrite?:boolean;
  writeCommand?:WordDocumentEditCommand;
  diagnostics?:readonly DocxCommandDiagnostic[];
  changedNodeIds:readonly string[];
  structuralChanges:readonly {kind:string;nodeId:string;property?:string;field?:string}[];
  inverse?:{kind:string};
};

export function prepareDocxCommand(ast: WordSessionSnapshot, command: WordDocumentEditCommand, fieldContext: FieldContext = {filePath:''}): DocxPlannedChange | undefined {
  assertDocxDocumentAst(ast);
  // Range validation and edit permissions run before command planning.
  // Most keystrokes only need the metadata of one existing paragraph.
  if (command.kind === 'word.editTextSelection') {
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found) throw new Error('Word paragraph was not found');
    return reparseParagraphChange(ast, command, found.paragraph);
  }
  if (command.kind === 'word.editList') return applyWordListCommand(ast, command);
  if (command.kind === 'word.setSectionWatermark') {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX watermarks');
    const section = command.sectionId === undefined ? undefined : ast.word.sections.find(section =>section.id===command.sectionId);
    if (command.sectionId !== undefined && !section) throw new Error('The DOCX watermark section was not found');
    const request = wordWatermarkRequest(command);
    if (request.type === 'remove' && !section?.headers?.some(story =>story.watermarks?.length) && command.sectionId !== undefined) {
      return Object.freeze({ ...noChange(ast), skipWrite: true });
    }
    return reparseWordChange(ast,command,section?.meta.nodeId ?? ast.meta.nodeId,'replace');
  }
  if (command.kind === 'word.editPageStory') {
    checkDocxPageInstance(ast,command);
    const section = ast.word.sections.find(section => section.id === command.sectionId);
    if (command.action !== 'oddEven' && !section) throw new Error(`DOCX section does not exist: ${command.sectionId}`);
    if (section && (command.story==='header'||command.story==='footer') && command.type && command.action !== 'link') {
      for (let i=ast.word.sections.indexOf(section); i>=0; i--) {
        const owner = ast.word.sections[i];
        if (!owner) continue;
        if (ast.word.partDiagnostics?.some(issue => issue.role === command.story && issue.sectionId === owner.id && issue.variant === command.type))
          throw new Error('Cannot edit a DOCX page story with an invalid section reference');
        if (owner[command.story==='header'?'headers':'footers']?.some(item => item.type === command.type && !item.inherited)) break;
      }
    }
    if (ast.word.trackChanges && ['setText', 'editRange', 'insertPageNumber', 'deletePageNumbers', 'clearStory', 'decorate'].includes(command.action)) {
      throw new Error('Turn off change tracking before editing DOCX page story contents');
    }
    return reparseWordChange(ast, command, section?.meta.nodeId ?? ast.meta.nodeId, 'replace');
  }
  if ((command.kind === 'word.insertImage' || command.kind === 'word.replaceImage' || command.kind === 'word.setImageProperties' || command.kind === 'word.moveImageAnchor' || command.kind === 'word.shiftImageLayer')) {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX pictures');
    if (command.kind === 'word.insertImage') {
      const paragraph = command.paragraphId ? findParagraph(ast.word.blocks, command.paragraphId)?.paragraph : undefined;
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
    // AlternateContent may reuse a drawing ID in the primary and fallback
    // branches. Bind the writer to the relationship selected by this AST.
    const active: WordDrawing[] = [];
    const drawingId = command.drawingId;
    function scan(blocks: readonly DocxBlock[]) {
      for (const block of blocks) {
        for (const {image} of block.type==='paragraph' ? block.runs : []) {
          if (image?.drawingKind === 'chart' && image.drawingId === drawingId && image.chart)
            active.push(image);
        }
        if (block.type==='table') for (const row of block.rows) for (const cell of row.cells) scan(cell.blocks);
      }
    }
    scan(ast.word.blocks);
    if (active.length > 1) throw new Error('DOCX chart drawingId is not unique');
    if (!active[0]?.relationshipId && ast.word.compatibility?.alternateContent?.length)
      throw new Error('DOCX chart drawing is not in the selected compatibility branch');
    const group=command.userShape;
    if (group?.removeContent!==undefined){
      const members=active[0]?.chart?.userShapes?.members?.filter(m =>m.id===group.id);
      const parts=members?.[0]?.contentParts?.filter(p =>p.id===group.removeContent?.id);
      if (members?.length!==1 || parts?.length!==1 || parts[0]?.locked || !parts[0]?.ink)
        throw new Error('图表墨迹缺失、锁定或不可编辑');
    }
    const change = reparseWordChange(ast, command, `docx:drawing:${command.drawingId}`, 'replace');
    const relationshipId=active[0]?.relationshipId;
    return Object.freeze({...change, writeCommand: {...command, ...(relationshipId!==undefined ? {[selectedChartRelationship]:relationshipId} : {})}});

  }
  if ((command.kind === 'word.updateDiagram' || command.kind === 'word.refreshDiagramDrawing' || command.kind === 'word.insertDiagramNode' || command.kind === 'word.deleteDiagramNode' || command.kind === 'word.changeDiagramLevel')) {
    if (ast.word.trackChanges||ast.word.settings?.documentProtection?.enforcement) throw new Error('当前文档禁止图示编辑');
    return reparseWordChange(ast, command, `docx:drawing:${command.drawingId}`, 'replace');
  }
  if (command.kind==='word.insertDiagram'||command.kind==='word.editLocalDiagram') {
    if (ast.word.trackChanges||ast.word.settings?.documentProtection?.enforcement) throw new Error('当前文档禁止图示编辑');
    if (command.kind==='word.insertDiagram') {
      assertBodyTableInsertion(ast,command.afterParagraphId);
      return reparseWordChange(ast,command,ast.meta.nodeId,'insert');
    }
    const existing=ast.word.blocks.find(b =>'diagram' in b&&b.diagram&&b.drawingId===command.drawingId);
    if (!existing||!('name' in existing)||existing.name!=='Mokrew '+command.layout)throw new Error('图示已变更');
    return reparseWordChange(ast,command,'docx:drawing:'+command.drawingId,'replace');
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
    if (command.kind === 'word.insertCanvas' || command.canvasId !== undefined) {
      if (ast.word.settings?.documentProtection?.enforcement) throw new Error('受保护的文档不允许编辑画布');
      if (command.canvasId !== undefined) {
        if (command.kind!=='word.insertShape'||typeof command.canvasId!=='string'||!command.canvasId) throw new Error('请选择画布及要添加的图形');
        return reparseWordChange(ast, command, `docx:drawing:${command.canvasId}`, 'replace');
      }
    }
    if (command.kind === 'word.insertCanvas' || command.kind === 'word.insertShape' || command.kind === 'word.insertTextBox' || command.kind === 'word.insertWordArt') {
      assertBodyTableInsertion(ast, command.afterParagraphId);
      return reparseWordChange(ast, command, ast.meta.nodeId, 'insert');
    }
    return reparseWordChange(ast, command, `docx:drawing:${command.drawingId}`, 'replace');
  }
  if (isWordShapeGroupCommand(command)) {
    if (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) throw new Error('当前文档不能组合浮动图形');
    const change=reparseWordChange(ast, command, ast.meta.nodeId, 'replace');
    if(command.kind!=='word.groupShapes')return change;
    return Object.freeze({...change,writeCommand:{...command,[groupOrigins]:bindGroupOrigins(ast.word,command)}});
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
    const paragraph = revision?.paragraphId ? findParagraph(ast.word.blocks, revision.paragraphId)?.paragraph : undefined;
    return reparseWordChange(ast, command, paragraph?.meta.nodeId ?? ast.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.resolveRevisions') {
    const scope = command.scope;
    const author = scope && 'author' in scope && typeof scope.author === 'string';
    const range = scope && 'range' in scope && typeof scope.range === 'object' && scope.range !== null;
    const selected = scope && 'ids' in scope;
    if (!scope || selected && !isList(scope.ids)) throw new TypeError('Invalid DOCX revision scope');
    if ([author,range,selected].filter(Boolean).length!==1 || !['accept', 'reject'].includes(command.resolution)) {
      throw new TypeError('DOCX revision batch requires an author or a source range and a resolution');
    }
    const revisionIds = selected ? [...new Set(scope.ids)] : wordRevisionsInScope(ast.word, scope);
    if (selected) {
      const remaining = new Set(ast.word.revisions.filter(r =>r.type!=='move-to'||!r.pairedRevisionId).map(r =>r.id));
      if (revisionIds.some(id=>!remaining.has(id))) throw new Error('The selected revisions have changed');
    }
    if (!revisionIds.length) return Object.freeze({ ...noChange(ast), skipWrite: true });
    return Object.freeze({
      ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      writeCommand: { kind: 'word.resolveRevisions' as const, resolution: command.resolution, revisionIds },
    });
  }
  if (command.kind==='word.moveMath') {
    const {blocks,settings,trackChanges}=ast.word;
    const source=blocks.find(p =>p.type==='paragraph' && p.id===command.paragraphId);
    const target=blocks.find(p =>p.type==='paragraph' && p.id===command.destination);
    if (source?.type!=='paragraph'||target?.type!=='paragraph') throw new Error('Select an editable body equation');
    const equation=source.runs.find(r =>r.math?.ordinal===command.ordinal);
    if(!source||!target||!equation||equation.revision||source.parentContentControlId||target.parentContentControlId
        ||trackChanges||settings?.documentProtection?.enforcement) throw new Error('Select an editable body equation');
    const start=source.runs.slice(0,source.runs.indexOf(equation)).reduce((i: number,r)=>i+r.text.length,0);
    const end=start+equation.text.length;
    if(source===target&&command.offset>=start&&command.offset<=end)return Object.freeze({...noChange(ast),skipWrite:true});
    const offset=source===target&&command.offset>end?command.offset-equation.text.length:command.offset;
    return reparseWordChange(ast,{...command,offset},source.meta.nodeId,'replace');
  }
  if ((command.kind === 'word.insertMath' || command.kind === 'word.editMathSlot' || command.kind === 'word.writeMathLinear' || command.kind === 'word.setMathFont' || command.kind === 'word.toggleMathNumber')) {
    if (ast.word.settings?.documentProtection?.enforcement && (command.kind === 'word.setMathFont' || command.kind === 'word.toggleMathNumber')) throw new Error('Cannot change a protected formula');
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX equations');
    const paragraph = typeof command.paragraphId === 'string' && findParagraph(ast.word.blocks, command.paragraphId)?.paragraph;
    if (!paragraph) throw new Error('DOCX equation requires a document source paragraph');
    if (command.kind !== 'word.insertMath') {
      const math = paragraph.runs.find(run => run.math?.ordinal === command.ordinal)?.math;
      if (!math) throw new Error('DOCX equation is not available in that source paragraph');
      if(command.kind==='word.toggleMathNumber' && (!ast.word.blocks.includes(paragraph) || paragraph.parentContentControlId))
        throw new Error('Select an editable body equation');
      if (command.kind === 'word.writeMathLinear' && typeof math.linear === 'string' && math.linear === command.expected
        && typeof command.text === 'string' && command.text.trim() && equivalentWordMathLinear(math.linear, command.text)) {
        return Object.freeze({ ...noChange(ast), skipWrite: true });
      }
    }
    return reparseWordChange(ast, command, paragraph.meta.nodeId, command.kind === 'word.insertMath' ? 'insert' : 'replace');
  }
  if (command.kind === 'word.anonymizeReviewers') {
    if (command.confirm !== true) throw new Error('Confirm anonymizing review authors and removing presence identifiers');
    if (!ast.word.comments.length && !ast.word.revisions.length && !ast.word.people?.records?.length)
      return Object.freeze({...noChange(ast),skipWrite:true});
    return reparseWordChange(ast, command, ast.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.setTrackChanges') return setTrackChanges(ast, command);
  if (command.kind === 'word.setDocumentProtection') return setDocumentProtection(ast, command);
  if (command.kind === 'word.setEditableRange') {
    return reparseWordChange(ast, command, ast.meta.nodeId, command.remove === true ? 'remove' : 'insert');
  }
  if (command.kind === 'word.materializeAltChunk') {
    // The imported document is parsed at open. An edit may only use the
    // selected AST projection, never reparse or fetch its original payload.
    const matches: Extract<DocxBlock,{type:'alt-chunk'}>[] = [];
    const altChunkId = command.altChunkId;
    function collect(blocks: readonly DocxBlock[]) {
      for (const block of blocks) {
        if (block.type === 'alt-chunk' && block.id === altChunkId) matches.push(block);
        if (block.type === 'table') for (const row of block.rows) for (const cell of row.cells) collect(cell.blocks);
      }
    }
    collect(ast.word.blocks);
    if (matches.length !== 1 || !matches[0]) throw new Error('DOCX altChunk relationship is invalid or ambiguous');
    const [chunk] = matches;
    if (!chunk.materializable) throw new Error('DOCX altChunk content type cannot be materialized: ' + chunk.contentType);
    const materialized = chunk.blocks.map(block => block.type === 'table'
      ? { type: 'table' as const, rows: block.rows.map(row => row.cells.map(cell => {
        const paragraph = cell.blocks[0];
        if (!paragraph) throw new Error('Missing imported DOCX table cell paragraph');
        return paragraph.runs;
      })) }
      : block);
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      writeCommand: { kind: 'word.materializeAltChunk' as const, altChunkId: chunk.id, partPath: chunk.partPath, materialized } });
  }
  if (command.kind === 'word.insertDocumentContent' || command.kind === 'word.insertFileAttachment' || command.kind === 'word.setEmbeddedObjectPreview' || command.kind==='word.replaceFileAttachment') {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX attachments');
    if (command.kind === 'word.insertFileAttachment' || command.kind === 'word.insertDocumentContent') {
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
  if (command.kind === 'word.removeContentControl') {
    const control = ast.word.contentControls.find(item => item.contentControlId === command.contentControlId);
    if (!control?.id || ast.word.contentControls.filter(item =>item.id===control.id).length!==1)
      throw new Error('Choose one unambiguous control to remove');
    if (control.parentContentControlId || ['control','both'].includes(control.lock??'') || ast.word.trackChanges ||
        ast.word.settings?.documentProtection?.enforcement || ['repeating-section','repeating-section-item'].includes(control.type??''))
      throw new Error('此控件的结构已锁定，或文档处于保护和修订状态。');
    const bindingParts=[...new Set(control.webExtension?.bindings?.map(link =>link.partPath)??[])];
    return Object.freeze({ ...reparseWordChange(ast,command,'docx:'+control.contentControlId,'remove'),
      writeCommand:{kind:command.kind,contentControlId:control.contentControlId,bindingParts} });
  }
  if (command.kind === 'word.insertContentControl') {
    if (['repeating-section','group'].includes(command.controlType)) {
      if (ast.word.settings?.documentProtection?.enforcement || ast.word.trackChanges)
        throw new Error('Stop protection and tracking before grouping DOCX controls');
      for (const id of [command.firstControlId, command.lastControlId]) {
        const [control, duplicate] = ast.word.contentControls.filter(item =>item.contentControlId === id);
        if (!control || duplicate || control.parentContentControlId || control.dataBinding || control.lock)
          throw new Error('Select unbound, unlocked top-level DOCX controls to create a repeating section');
      }
    }
    if (command.firstParagraphId !== undefined || command.lastParagraphId !== undefined) {
      const start=ast.word.blocks.findIndex(b =>b.id===command.firstParagraphId);
      const end=ast.word.blocks.findIndex(b =>b.id===command.lastParagraphId);
      if (command.controlType!=='rich-text'||command.afterParagraphId!==undefined||command.value||command.emptyPrompt||
          ast.word.settings?.documentProtection?.enforcement||ast.word.trackChanges||start<0||end<start||
          ast.word.blocks.slice(start,end+1).some(b =>b.type!=='paragraph'||b.parentContentControlId||b.revision))
        throw new Error('选择正文中完整、未受保护的普通段落以创建富文本控件。');
    } else if (command.afterParagraphId !== undefined && ['text', 'rich-text'].includes(command.controlType)) {
      const target = findParagraphLocation(ast.word.blocks, command.afterParagraphId);
      if (!target || target.container !== ast.word.blocks && (!target.cellId || target.paragraph.parentContentControlId))
        throw new Error('Select a body paragraph or an ordinary table cell for the text control');
    } else assertBodyTableInsertion(ast, command.afterParagraphId);
    return reparseWordChange(ast, command, ast.meta.nodeId, 'insert');
  }
  if ((command.kind === 'word.updateContentControl' || command.kind === 'word.updateContentControlOptions' || command.kind === 'word.insertRepeatingSectionItem' || command.kind === 'word.deleteRepeatingSectionItem')) {
    const control = ast.word.contentControls.find(item => item.contentControlId === command.contentControlId);
    if (!control) throw new Error(`DOCX content control was not found: ${command.contentControlId}`);
    if (command.kind === 'word.updateContentControl' && command.newPlaceholder !== undefined && (ast.word.settings?.documentProtection?.enforcement || ast.word.trackChanges))
      throw new Error('Stop protection and tracking before editing a content control placeholder');
    const changingProperties = command.kind === 'word.updateContentControlOptions'
      && (['contentLocked','controlLocked','title','tag'] as const).some(key=>command[key]!==undefined);
    if (changingProperties) {
      if ((['contentLocked','controlLocked'] as const).some(key=>command[key]!==undefined && typeof command[key]!=='boolean')
          || (['title','tag'] as const).some(key=>command[key]!==undefined && (typeof command[key]!=='string'||command[key].length>255||/[\x00-\x1F]/u.test(command[key])))
          || command.options !== undefined || command.selectedValue !== undefined)
        throw new Error('Change the DOCX control lock separately from its contents');
      if (!control.id || ast.word.contentControls.some(item =>item!==control && item.id===control.id) || control.parentContentControlId || ast.word.settings?.documentProtection?.enforcement || ast.word.trackChanges)
        throw new Error('Choose an unprotected top-level DOCX control to change its lock');
    } else if (control.lock === 'content' || control.lock === 'both') {
      if (command.kind !== 'word.updateContentControl' || control.type!=='rich-text'
          || control.formattingAllowed!==true || command.range?.formatOnly!==true)
        throw new Error('DOCX content control content is locked');
    }
    let ancestor=control;
    const seen=new Set<typeof ancestor>();
    while (ancestor.parentContentControlId) {
      if (seen.has(ancestor)) throw new Error('Ambiguous control hierarchy');
      seen.add(ancestor);
      const parentControl=ast.word.contentControls.find(item =>item.contentControlId===ancestor.parentContentControlId);
      if (!parentControl || ['content','both'].includes(parentControl.lock??'')) throw new Error('DOCX parent control content is locked');
      ancestor=parentControl;
    }
    return reparseWordChange(ast, command, `docx:${control.contentControlId}`, 'replace');
  }
  if (command.kind === 'word.applyComparisonEdits') {
    if (!isList(command.edits) || !command.edits.length || command.edits.length > 10_000) {
      throw new TypeError('DOCX comparison requires selected edits');
    }
    const changedNodeIds = new Set<string>();
    const structuralChanges: { kind: 'insert' | 'replace' | 'remove'; nodeId: string }[] = [];
    for (const edit of command.edits) {
      if (!edit || !['text', 'run-format', 'paragraph-format', 'insert-paragraph', 'delete-paragraph', 'move-paragraph'].includes(edit.kind)) {
        throw new TypeError('Invalid DOCX comparison edit');
      }
      if (edit.kind === 'insert-paragraph') {
        changedNodeIds.add(ast.meta.nodeId);
        structuralChanges.push(Object.freeze({ kind: 'insert', nodeId: ast.meta.nodeId }));
        continue;
      }
      const source = typeof edit.paragraphId === 'string' && findParagraph(ast.word.blocks, edit.paragraphId)?.paragraph;
      if (!source || source.text !== edit.expected) throw Object.assign(new Error('DOCX comparison source changed'),{
        code:'docx-comparison-conflict', paragraphId:edit.paragraphId, changeIndex:command.edits.indexOf(edit),
        expected:edit.expected, current:source ? source.text : undefined, action:'refresh',
      });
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
  if ((command.kind === 'word.replyComment' || command.kind === 'word.setCommentResolved' || command.kind === 'word.deleteComment')) {
    const comments = ast.word.comments;
    const id = typeof command.commentId === 'string' ? command.commentId.trim() : '';
    let comment = comments.find(item => item.id === id);
    if (!comment) throw new Error(`DOCX comment was not found: ${id}`);
    if (command.kind === 'word.deleteComment') return reparseWordChange(ast, command, `docx:comment:${id}`, 'remove');
    const visited = new Set<string>();
    while (comment.replyToCommentId) {
      if (visited.has(comment.id)) throw new Error('DOCX comment thread contains a cycle');
      visited.add(comment.id);
      const parentId:string = comment.replyToCommentId;
      const parent = comments.find(item => item.id === parentId);
      if (!parent) break;
      comment = parent;
    }
    if (command.kind === 'word.replyComment' && comment.resolved) throw new Error('Reopen the DOCX comment before replying');
    if (command.kind === 'word.setCommentResolved' && typeof command.resolved !== 'boolean') {
      throw new TypeError('DOCX comment resolution must be a boolean');
    }
    // Resolution applies to the discussion. A child can differ even when
    // the parent already has the requested state.
    return Object.freeze({
      ...reparseWordChange(ast, command, `docx:comment:${comment.id}`, command.kind === 'word.replyComment' ? 'insert' : 'replace'),
      writeCommand: { ...command, commentId: comment.id },
    });
  }
  if (command.kind === 'word.setLastRenderedPageBreaks') return setLastRenderedPageBreaks(ast, command);
  if (command.kind === 'word.renameBookmark') {
    const target=ast.word.bookmarks.find(item =>item.id===command.bookmarkId);
    if (!target?.endParagraphId || target.shadowedBy!==undefined || typeof command.name!=='string' || ast.word.bookmarks.some(item =>item!==target &&
        item.name.toLocaleLowerCase()===command.name.trim().toLocaleLowerCase())) throw new Error('书签不存在或新名称重复。');
    return reparseWordChange(ast, command, 'docx:bookmark:'+target.id, 'replace');
  }
  const bookmark = applyDocxBookmarkCommand(ast, command);
  if (bookmark) return bookmark;
  const sectionBreak = prepareDocxBreakEdit(ast, command);
  if (sectionBreak) return sectionBreak;
  if (command.kind === 'word.setRunFormat') return formatRunSelection(ast, command);
  if (command.kind === 'word.setHyperlinkTarget') {
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found || ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) {
      throw new Error('The Word hyperlink requires an editable paragraph without change tracking');
    }
    return reparseWordChange(ast, command, found.paragraph.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.setParagraphColumnBreak') {
    const location = typeof command.paragraphId === 'string' && findParagraphLocation(ast.word.blocks, command.paragraphId);
    if (!location || location.container !== ast.word.blocks) throw new Error('DOCX paragraph column breaks require a body paragraph');
    if (ast.word.trackChanges) throw new Error('Turn off change tracking to set paragraph column boundaries');
    return reparseParagraphChange(ast, command, location.paragraph);
  }
  if (command.kind === 'word.setParagraphFormat' && command.paragraphFormat
      && ['styleId', 'borders', 'shading', 'tabStops', 'outlineLevel', 'textAlignment', 'suppressLineNumbers'].some(name => Object.hasOwn(command.paragraphFormat, name))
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
    const target = command.afterParagraphId !== undefined && findParagraphLocation(ast.word.blocks, command.afterParagraphId);
    if (command.afterParagraphId !== undefined && !target) throw new Error('DOCX table insertion paragraph was not found');
    if (target && target.cellId && target.tableId) {
      const table = findTable(ast.word.blocks, target.tableId);
      const row = table?.rows.find(item => item.id === target.rowId);
      const cell = row?.cells.find(item => item.id === target.cellId);
      if (!cell || cell.verticalMerge === 'continue') throw new Error('Select a visible DOCX cell to insert a nested table');
      return reparseWordChange(ast, command, cell.meta.nodeId, 'insert');
    }
    return reparseWordChange(ast, command, ast.meta.nodeId, 'insert');
  }
  if (isWordTextSelectionEdit(command)) {
    if (command.kind==='word.setPhoneticGuide' && (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement))
      throw new Error('当前文档不允许修改注音');
    if (command.kind === 'word.transformText' && (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement)) {
      throw new Error('请先停止修订并解除保护，再转换文字。');
    }
    if (command.kind === 'word.replaceFoundRanges') return reparseWordChange(ast, command, ast.meta.nodeId, 'replace');
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found) throw new Error('Word paragraph was not found');
    const change = reparseWordChange(ast, command, found.paragraph.meta.nodeId, 'replace');
    if (command.kind === 'word.replaceTextAsRevision' && command.endParagraphId !== undefined) {
      const start = findParagraphLocation(ast.word.blocks, command.paragraphId);
      const end = findParagraphLocation(ast.word.blocks, command.endParagraphId);
      if (!start || !end || end.container !== start.container || end.index < start.index) throw new Error('Word revision range no longer matches its paragraphs');
      const blocks = start.container.slice(start.index, end.index + 1);
      if (!blocks.every(block => block.type === 'paragraph') || blocks.some(block=>block.contentControl)) throw new Error('修订选区不能跨表格或控件');
      const ids = blocks.map(block => block.meta.nodeId);
      return Object.freeze({ ...change, changedNodeIds: Object.freeze(ids),
        structuralChanges: Object.freeze(ids.map(nodeId => Object.freeze({ kind: 'replace', nodeId }))) });
    }
    if (command.kind === 'word.joinParagraphs' && command.deleteTableIds !== undefined) {
      if (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement
        || !isList(command.deleteTableIds) || !command.deleteTableIds.length)
        throw new Error('Deleting a DOCX table requires an editable, unprotected range');
      const first = ast.word.blocks.indexOf(found.paragraph);
      const last = ast.word.blocks.findIndex(block =>block.id===command.nextParagraphId);
      const tables = ast.word.blocks.slice(first+1,last);
      const next = ast.word.blocks[last];
      if (first < 0 || last <= first || next?.type!=='paragraph' || !tables.every(block=>block.type==='table') || tables.length !== command.deleteTableIds.length
        || tables.some((table,i: number)=>table.type!=='table' || table.id !== command.deleteTableIds?.[i]))
        throw new Error('The selected DOCX tables have changed');
      for (const table of tables) checkWordGridEdit(table,command);
      const removed = [...tables,next].map(node=>node.meta.nodeId);
      return Object.freeze({...change,changedNodeIds:Object.freeze([...change.changedNodeIds,...removed]),
        structuralChanges:Object.freeze([...change.structuralChanges,...removed.map(nodeId=>Object.freeze({kind:'delete',nodeId}))])});
    }
    if (command.kind !== 'word.splitAtSelection' || command.followNextStyle !== true) return change;
    const style = ast.word.styleSheet?.styles.find(style => style.id === found.paragraph.styleId && style.type === 'paragraph');
    const next = style?.nextStyle;
    const nextParagraphStyle = next && next !== style.id && command.endOffset === found.paragraph.text.length ? next : undefined;
    return Object.freeze({ ...change, writeCommand: omitUndefined({ ...command, nextParagraphStyle }) });
  }
  if (isWordTableContentEdit(command)) {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before reorganizing DOCX table content');
    const tableId = 'tableId' in command ? command.tableId : undefined;
    const node = tableId ? findTable(ast.word.blocks, tableId) : undefined;
    if (tableId && !node) throw new Error(`DOCX table was not found: ${tableId}`);
    if (command.kind === 'word.pasteTable') {
      if (ast.word.settings?.documentProtection?.enforcement) throw new Error('受保护的文档无法粘贴表格。');
      if (command.startCellId !== undefined || command.endCellId !== undefined
          || command.tableId !== undefined && command.text !== undefined) {
        if (!node || typeof command.startCellId !== 'string' || typeof command.text !== 'string'
          || command.endCellId !== undefined && typeof command.endCellId !== 'string' || command.afterParagraphId !== undefined)
          throw new Error('粘贴区域需要有效的表格和起始单元格。');
        checkWordGridEdit(node, command);
      } else assertBodyTableInsertion(ast, command.afterParagraphId);
    }
    return reparseWordChange(ast, command, node?.meta.nodeId ?? ast.meta.nodeId, 'replace');
  }
  if ((TABLE_GRID_EDITS.has(command.kind) && 'tableId' in command) || isWordTableLayoutEdit(command)) {
    const table = typeof command.tableId === 'string' && findTable(ast.word.blocks, command.tableId);
    if (!table) throw new Error(`DOCX table was not found: ${command.tableId}`);
    if (TABLE_GRID_EDITS.has(command.kind)) checkWordGridEdit(table,command);
    if (ast.word.trackChanges && isWordTableLayoutEdit(command)) throw new Error('Turn off change tracking before changing DOCX table layout');
    if (command.kind === 'word.deleteLastTableBand' || command.kind === 'word.deleteTable') {
      if (ast.word.settings?.documentProtection?.enforcement) throw new Error('受保护的表格不可删除。');
      checkWordGridEdit(table,command);
    }
    if (command.kind === 'word.reorderTableBand' && ast.word.settings?.documentProtection?.enforcement) {
      throw new Error('此 Word 文档已启用保护，无法拖动重排行列。');
    }
    if (command.kind === 'word.setTableBorderEdge' && ast.word.settings?.documentProtection?.enforcement) {
      throw new Error('The Word table border is not editable');
    }
    return reparseWordChange(ast, command, table.meta.nodeId, 'replace');
  }
  if (ast.word.trackChanges && (command.kind === 'word.setParagraph' || command.kind === 'word.setParagraphs' || command.kind === 'word.setParagraphFormat')) {
    const paragraphId = command.kind === 'word.setParagraphs' ? undefined : command.paragraphId;
    const paragraph = paragraphId ? findParagraph(ast.word.blocks, paragraphId)?.paragraph : undefined;
    if (paragraphId && !paragraph) throw new Error(`DOCX paragraph was not found: ${paragraphId}`);
    return reparseWordChange(ast, command, paragraph?.meta.nodeId ?? ast.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.updateNote' && command.moveTo !== undefined
    && (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement)) {
    throw new Error('A protected or tracked note reference cannot be moved');
  }
  // Reject direct submissions before tracked edits switch to the native writer.
  // A validated parent command can still supply these plans as its writeCommand.
  if (command.kind === 'word.applyListEdits') throw new Error('Apply DOCX lists through word.editList');
  if (command.kind === 'word.applyBibliographyStyle') throw new Error('Use a DOCX bibliography style command');
  if (command.kind === 'word.writeCaption' || command.kind === 'word.writeCaptionReference') throw new Error('Use a DOCX caption command');
  if (command.kind === 'word.writeDatabaseCache') throw new Error('Refresh the DOCX DATABASE field from a chosen source');
  if (command.kind === 'word.writeLinkedFieldCache') throw new Error('Refresh linked DOCX fields from an explicitly chosen source');
  if (command.kind === 'word.writeHeadingContents') throw new Error('Use a DOCX table of contents command');
  if (command.kind === 'word.flattenMailMergeFields') throw new Error('Export DOCX mail merge results to a new document');
  if (command.kind === 'word.writeMailMergeRecipientRules') throw new Error('Edit the inclusion state of a DOCX mail recipient');
  if (command.kind === 'word.applyFieldEdits') throw new Error('Use a DOCX field edit or refresh command');
  if (command.kind === 'word.deleteSection') {
    const index = ast.word.sections.findIndex(section => section.id === command.sectionId);
    const selected=ast.word.sections[index];
    if (!selected || index <= 0) throw new Error('Select a section after the first section');
    if (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) {
      throw new Error('Cannot delete an entire section while tracking or protected');
    }
    return reparseWordChange(ast, command, selected.meta.nodeId, 'remove');
  }
  // Tracked edits can fall through to raw handlers. Do not bypass field
  // locks or remove a result without recording a revision in that path.
  if (command.kind === 'word.setGreetingFallback') {
    const target = ast.word.fields.find(field =>field.id===command.fieldId && field.sourcePartPath===ast.container.documentPart);
    if (target?.mergeField?.kind !== 'greeting' || target.hiddenByParent || target.locked)
      throw new Error('Select an unlocked greeting field');
    return prepareDocxCommand(ast, {kind:'word.updateField', fieldId:target.id, instruction:greetingWithFallback(target.instruction,command.fallback)}, fieldContext);
  }
  if (command.kind === 'word.fillLegacyFormField') {
    const protection = ast.word.settings?.documentProtection;
    if (ast.word.trackChanges || (protection?.enforcement && protection.edit !== 'forms'))
      throw new Error('Cannot fill a DOCX form while tracking changes or protected');
    if (typeof command.value !== 'string' || typeof command.fieldId !== 'string' ||
        Object.keys(command).some(key=>!['kind','fieldId','value'].includes(key)))
      throw new Error('A DOCX form fill accepts only a field id and value');
  }
  if ((command.kind === 'word.deleteField' || command.kind === 'word.updateField')
    && (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement)) {
    throw new Error('Cannot edit a DOCX field while tracking changes or protected');
  }
  if (ast.word.trackChanges) return undefined;
  const note = applyDocxNoteCommand(ast, command);
  if (note) return note;
  if (command.kind === 'word.editNoteRange') {
    const notes = command.noteType === 'footnote' ? ast.word.footnotes : command.noteType === 'endnote' ? ast.word.endnotes : [];
    if (ast.word.settings?.documentProtection?.enforcement || !notes.some(item => item.id === command.noteId)) {
      throw new Error('The Word note is not editable');
    }
    return reparseWordChange(ast, command, 'docx:' + command.noteType + ':' + command.noteId, 'replace');
  }
  const paragraphLifecycle = prepareDocxParagraphLifecycleEdit(ast, command);
  if (paragraphLifecycle) return paragraphLifecycle;
  const blockStructure = prepareDocxBlockMove(ast, command);
  if (blockStructure) return blockStructure;
  const inlineSymbol = applyDocxInlineSymbolCommand(ast, command);
  if (inlineSymbol) return inlineSymbol;
  if (command.kind === 'word.setTableProperties') return setTableProperties(ast, command);
  if (command.kind === 'word.setTableRowProperties') return setTableRowProperties(ast, command);
  if (command.kind === 'word.setTableCellProperties') return setTableCellProperties(ast, command);
  if (command.kind === 'word.patchTableCellBorders') {
    const table = findTable(ast.word.blocks, command.tableId);
    const cell = table?.rows.flatMap(row => row.cells).find(item => item.id === command.cellId);
    if (!cell || ast.word.settings?.documentProtection?.enforcement) throw new Error('The Word table border is not editable');
    return reparseWordChange(ast, command, cell.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.setDocumentTheme') {
    const change = wordThemeRequest(command);
    if (command.drawingOptions===undefined && command.removeObsoleteId===undefined && !Object.keys(change.colors).length && !Object.keys(change.fonts).length && !change.colorName && !change.fontName && !change.effects) {
      return Object.freeze({ ...noChange(ast), skipWrite: true });
    }
    return reparseWordChange(ast, command, ast.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.setPageBackground') {
    const current = ast.word.pageBackground?.toUpperCase();
    const requested = typeof command.color === 'string' ? command.color.replace(/^#/u, '').toUpperCase() : undefined;
    if (command.image === undefined && requested && current === requested && !ast.word.pageBackgroundTheme && !command.themeColor && !command.gradient && !ast.word.pageBackgroundGradient) return Object.freeze({ ...noChange(ast), skipWrite: true });
    return reparseWordChange(ast, command, ast.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.setSectionPageBorders' || command.kind === 'word.setSectionLineNumbers') {
    if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing DOCX page borders or line numbering');
    const section = ast.word.sections.find(section => section.id === command.sectionId);
    if (!section) throw new Error('DOCX section was not found');
    return reparseWordChange(ast, command, section.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.setBibliographyStyle' || command.kind === 'word.updateBibliographySource') {
    const bibliography = ast.word.bibliography;
    if (!bibliography) throw new Error('DOCX bibliography source store is unavailable');
    const sourceEdit=command.kind==='word.updateBibliographySource';
    if(sourceEdit && ast.word.trackChanges)throw new Error('Turn off change tracking before editing a source');
    const style=sourceEdit?bibliography.style:command.style;
    if (!isWordBibliographyStyle(style)) throw new Error('Unsupported DOCX bibliography style');
    const change=sourceEdit?planSourceChange(bibliography,command):undefined;
    if (sourceEdit?!change:bibliography.style===style) return Object.freeze({ ...noChange(ast), skipWrite: true });
    const requested = ast.word.fields.filter(field => {
      if(field.sourcePartPath!==ast.container.documentPart || !/^(?:CITATION|BIBLIOGRAPHY)(?:\s|$)/iu.test(field.instruction))return false;
      if(!change)return true;
      const tags=wordBibliographicSourceTags(field.instruction);
      if(tags?.length)return tags.includes(change.source.tag);
      return /^BIBLIOGRAPHY(?:\s|$)/iu.test(field.instruction);
    }).map(field => field.id);
    const updates = requested.length ? evaluateWordFieldResults({
      ...ast, word: { ...ast.word, bibliography: change?.bibliography ?? { ...bibliography, style } },
    }, { fieldIds: requested }) : { writes: [], unresolved: [] };
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      diagnostics: Object.freeze(updates.unresolved.map(id => ({ id, reason: 'field-value-unavailable' }))),
      writeCommand: bindDerivedPlan(ast, { kind: 'word.applyBibliographyStyle', style, ...optionalField('source', change?.source),
        stores: change?[]:bibliography.stores.map(({ partPath }) => partPath), edits: nativeWordFieldEdits(updates.writes) }),
    });
  }
  if (command.kind === 'word.insertCitation' || command.kind === 'word.insertBibliography') {
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found || ast.word.trackChanges) throw new Error('Select an editable DOCX paragraph before inserting a citation or bibliography');
    const citation = command.kind === 'word.insertCitation';
    if (citation && command.sources !== undefined && (command.sourceTag !== undefined || command.pages !== undefined))
      throw new TypeError('Conflicting citation source selections');
    if (citation && !command.sources && command.sourceTag === undefined) throw new TypeError('A DOCX citation requires a source tag');
    const instruction = citation ? citationInstruction(command.sources === undefined
      ? [{ tag: command.sourceTag ?? '', ...optionalField('pages', command.pages) }] : command.sources) : bibliographyInstruction(command.sourceTags);
    const result = evaluateWordBibliography(ast.word.bibliography, instruction);
    if (result === undefined) throw new Error('DOCX citation or bibliography could not be resolved with the selected style');
    return Object.freeze({ ...reparseWordChange(ast, command, found.paragraph.meta.nodeId, 'insert'),
      writeCommand: { kind: 'word.insertField' as const, representation: citation ? 'simple' as const : 'complex' as const,
        paragraphId: command.paragraphId, offset: command.offset, instruction, result },
    });
  }
  if (command.kind === 'word.insertCaption' || command.kind === 'word.insertCaptionReference') return editWordCaption(ast, command);
  if (command.kind === 'word.updateNoteSpecialStory') return reparseWordChange(ast,command,ast.meta.nodeId,'replace');
  if (command.kind === 'word.convertFootnoteToEndnote' || command.kind === 'word.convertEndnoteToFootnote') {
    const notes = command.kind === 'word.convertEndnoteToFootnote' ? ast.word.endnotes : ast.word.footnotes;
    const note = notes.find(note => note.id === command.noteId);
    const paragraph = note?.paragraphId && findParagraph(ast.word.blocks, note.paragraphId)?.paragraph;
    if (!paragraph || ast.word.trackChanges) throw new Error('Select a DOCX body note and turn off change tracking before converting it');
    return reparseWordChange(ast, command, paragraph.meta.nodeId, 'replace');
  }
  if (command.kind === 'word.insertCoverPage') {
    if (ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) throw new Error('The DOCX cover cannot be edited while protected or tracked');
    if (command.remove === true) return reparseWordChange(ast, command, ast.meta.nodeId, 'remove');
    if (command.template !== undefined) {
      const design=coverDesigns.find(entry=>entry.id===command.template);
      if (!design || command.entryId!==undefined) throw new Error('请选择一个有效的内置封面');
      const area=coverArea(ast.word.sections[0]?.pageLayout ?? ast.word.pageLayout);
      return Object.freeze({...reparseWordChange(ast,command,ast.meta.nodeId,'insert'),
        writeCommand:{kind:command.kind,template:design.id,entryName:design.name,area}});
    }
    const ordinal = ast.word.glossary.findIndex(entry => entry.id === command.entryId);
    const entry = ast.word.glossary[ordinal];
    if (!entry?.blocks.length || !['coverpg', 'cover pages'].includes(entry.gallery?.trim().toLowerCase()??'')) {
      throw new Error('Select a native DOCX cover-page building block');
    }
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'insert'),
      writeCommand: { kind: 'word.insertCoverPage' as const, ordinal, entryName: entry.name },
    });
  }
  if (command.kind === 'word.setContentControlBinding') {
    const control = ast.word.contentControls.find(item => item.contentControlId === command.contentControlId);
    const canBind = control && ['plain-text', 'text', 'date', 'checkbox', 'dropdown', 'combo-box'].includes(control.type??'')
      && !['both', 'content'].includes(control.lock??'');
    if (!canBind || ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) {
      throw new Error('Select an unlocked DOCX XML-bindable content control');
    }
    if (!ast.word.customXmlParts.some(part => part.storeItemId === command.storeItemId)) {
      throw new Error('The selected DOCX custom XML data store does not exist');
    }
    return reparseWordChange(ast, command, 'docx:' + control.contentControlId, 'replace');
  }
  if (command.kind === 'word.refreshDatabaseField') {
    const field = ast.word.databaseFields?.find(item => item.id === command.fieldId);
    if (!field || field.locked || ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) {
      throw new Error('Select an unlocked DOCX DATABASE field with editing permitted');
    }
    const declaration = readWordDatabaseInstruction(field.instruction);
    if (!declaration) throw new Error('The DOCX DATABASE declaration does not point to a supported local data source');
    checkFieldLocation(declaration.source,command.sourceAddress);
    const rows = refreshWordDatabaseValues(declaration, command.sourceName, command.base64);
    return Object.freeze({ ...reparseWordChange(ast, command, 'docx:' + field.id, 'replace'),
      writeCommand: bindDerivedPlan(ast, { kind: 'word.writeDatabaseCache', ordinal: field.ordinal, instruction: field.instruction, rows,
        stamp:fieldSourceStamp(Buffer.from(command.base64,'base64'),command.sourceName,command,field.instruction) }),
    });
  }
  if (command.kind === 'word.refreshLinkedField') {
    const writeCommand = bindDerivedPlan(ast, prepareWordLinkedFieldCache(ast, command, fieldContext.filePath));
    return Object.freeze({ ...reparseWordChange(ast, command, 'docx:' + command.fieldId, 'replace'), writeCommand });
  }
  if (command.kind === 'word.refreshReferencedContents' && command.resultFieldId!==undefined) {
    const fields=ast.word.fields.filter(f =>f.sourcePartPath===ast.container.documentPart && !f.hiddenByParent);
    const result=fields.find(f =>f.id===command.resultFieldId);
    const refs=fields.filter(f =>/^RD(?:\s|$)/iu.test(f.instruction.trim()));
    if (!command.fieldId || refs.length!==1 || refs[0]?.id!==command.fieldId || command.tableId!==undefined ||
        !result || result.locked || result.endParagraphId || !/^(?:INDEX|TOA)(?:\s|$)/iu.test(result.instruction.trim()) ||
        ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) {
      throw new Error('请选择一个可编辑的索引或引文目录和对应的引用文档域');
    }
    const target=readWordReferenceTarget(ast,command,fieldContext.filePath);
    const value=evaluateWordReferenceField(ast,result.instruction,command,
      {document:target.document,pagination:command.referencePagination});
    if (value===undefined) throw new Error('请先为主文档和引用文档分页，并核对索引标记');
    const writes:FieldWrite[]=[{paragraphId:result.paragraphId,ordinal:result.ordinal,instruction:result.instruction,result:value,dirty:false}];
    assertWordFieldPermissions(ast.word,ast.container.documentPart,writes,[result.id,command.fieldId]);
    return Object.freeze({...reparseWordChange(ast,command,ast.meta.nodeId,'replace'),
      writeCommand:fieldEditPlan(ast,nativeWordFieldEdits(writes),target.reference)});
  }
  if (command.kind === 'word.insertHeadingContents' || command.kind === 'word.updateHeadingContents' || command.kind === 'word.refreshReferencedContents') {
    return editWordHeadingContents(ast, command, fieldContext.filePath);
  }
  if (command.kind === 'word.markIndexEntry' || command.kind === 'word.insertIndex') {
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found || ast.word.trackChanges) throw new Error('Select an editable DOCX paragraph before adding an index field');
    const marker = command.kind === 'word.markIndexEntry';
    const type = typeof command.identifier === 'string' ? command.identifier.trim() : '';
    if (type && !/^\p{L}$/u.test(type)) throw new Error('DOCX index type must be a letter');
    const columns=command.columns??1;
    if(!marker && (!Number.isInteger(columns)||columns<1||columns>4 ||
        command.sortBy!==undefined&&!['pinyin','stroke'].includes(command.sortBy))) throw new Error('Invalid DOCX index settings');
    const matching=marker?[]:ast.word.fields.filter(field =>field.referenceEntry?.kind==='index' &&
      field.sourcePartPath===ast.container.documentPart && field.referenceEntry.identifier.toLowerCase()===(type||'i').toLowerCase());
    const instruction=marker ? nativeIndexEntryInstruction(command.entry, command.subentry, type, command.crossReference)
      : wordIndexInstruction({...command,identifier:type},matching.some(field =>field.referenceEntry?.kind==='index' && field.referenceEntry.entry.some((item: string)=>/\p{Script=Han}/u.test(item))));
    // An empty index is still an editable INDEX field. A later update can
    // populate it after the first XE marker has been added.
    const empty = !matching.length;
    const result = marker || empty ? '' : evaluateWordReferenceField(ast, instruction, command);
    if (result === undefined) throw new Error('No available DOCX index entries for the current page layout');
    return Object.freeze({ ...reparseWordChange(ast, command, found.paragraph.meta.nodeId, 'insert'),
      writeCommand: { kind: 'word.insertField' as const, representation: 'complex' as const, marker,
        paragraphId: command.paragraphId, offset: command.offset, instruction, result },
    });
  }
  if (command.kind === 'word.answerFieldPrompt' || command.kind === 'word.selectAutoTextFieldEntry') {
    return editWordInteractiveField(ast, command);
  }

  if (command.kind === 'word.setMailMergeRecipientIncluded') {
    if (ast.word.settings?.documentProtection?.enforcement) throw new Error('The DOCX document is protected from mail merge configuration changes');
    const source = ast.word.mailMergeSource;
    const { ordinal, include } = command;
    if (source?.kind !== 'table' || !Number.isSafeInteger(ordinal) || ordinal < 0 || ordinal >= source.records.length || typeof include !== 'boolean') {
      throw new Error('Select a recipient from the available DOCX mail merge source');
    }
    if (source.recipientProblem) throw new Error('Invalid DOCX recipient data relationship: ' + source.recipientProblem);
    const excluded = new Set(source.excludedRecords);
    if (include) excluded.delete(ordinal); else excluded.add(ordinal);
    const writeCommand = bindDerivedPlan(ast, { kind: 'word.writeMailMergeRecipientRules', source,
      excluded: Object.freeze([...excluded].sort((first, second) => (first) - (second))) });
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'), writeCommand });
  }
  if (command.kind === 'word.setMailMergeSource' || command.kind === 'word.setMailMergeMappings') {
    if (ast.word.settings?.documentProtection?.enforcement) throw new Error('The DOCX document is protected from mail merge configuration changes');
    const source = ast.word.mailMergeSource;
    if (command.kind === 'word.setMailMergeSource') {
      if (command.clear === true) {
        if (command.sourceName !== undefined || command.dataBase64 !== undefined)
          throw new Error('Cannot select and disconnect a DOCX mail merge source in the same command');
        if (!source && !ast.word.settings?.mailMerge) return Object.freeze({ ...noChange(ast), skipWrite: true });
        return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'remove'), writeCommand: command });
      }
      const { table } = readWordMergeInput(command.sourceName, command.dataBase64);
      const next = defaultWordMergeMappings(table.columns);
      const missing = source?.kind === 'table' ? Object.keys(source.mappings).filter(role => source.mappings[role] !== next[role]) : [];
      // Report only predefined role names. Never include a recipient row or the old source bytes.
      const diagnostics = missing.map(role => Object.freeze({ reason: 'merge-mapping-reset', role }));
      return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'), writeCommand: command,
        ...(diagnostics.length ? { diagnostics: Object.freeze(diagnostics) } : {}) });
    }
    if (source?.kind !== 'table') throw new Error('Select a CSV or TSV data source before mapping DOCX merge fields');
    const mergeAliases = ast.word.fields.flatMap(field => field.sourcePartPath === ast.container.documentPart &&
      field.mergeField?.kind === 'column' && field.mergeField.name !== undefined ? [field.mergeField.name] : []);
    const mappings = wordMailMergeMappings(command.mappings, source.columns, mergeAliases);
    const writeCommand = { ...command, mappings, mergeColumns: source.columns, mergeAliases };
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'), writeCommand });
  }
  if (command.kind === 'word.insertField') {
    const found = findParagraph(ast.word.blocks, command.paragraphId);
    if (!found || ast.word.trackChanges) throw new Error('Select an editable DOCX paragraph before inserting a field');
    return reparseWordChange(ast, command, found.paragraph.meta.nodeId, 'insert');
  }
  if (command.kind === 'word.refreshFields') {
    const { writes, unresolved, problems } = evaluateWordFieldResults(ast, { ...command, filePath: fieldContext.filePath, ...optionalField('sourceByteLength', fieldContext.sourceByteLength) });
    assertWordFieldPermissions(ast.word,ast.container.documentPart,writes,command.fieldIds);
    const skipped = command.report === true && new Set(unresolved);
    const targets = command.report === true && command.fieldIds && new Set(command.fieldIds);
    const updatedFields = command.report === true && new Set(writes.map(write => write.paragraphId + '/' + write.ordinal));
    const diagnostics = Object.freeze(command.report === true ? ast.word.fields.filter(field =>
      field.sourcePartPath===ast.container.documentPart && (!targets || targets.has(field.id))).map(field =>{
      const {id,instruction,ordinal,paragraphId,sourcePartPath}=field;
      const updated=updatedFields && updatedFields.has(paragraphId + '/' + ordinal);
      const directive=/^(?:PRINT|PRIVATE|ADVANCE)(?:\s|$)/iu.test(instruction.trim());
      const equation=/^EQ\s/iu.test(instruction.trim());
      const reason=field.locked?'field-locked':problems.get(id)??(updated?'field-updated':skipped && skipped.has(id)
        ?directive?'field-directive-preserved':equation?'field-equation-preserved':'field-unsupported-or-unresolved':'field-unchanged');
      const chinese=/^zh(?:-|$)/iu.test(command.locale ?? ast.word.defaultLanguage.language ?? '');
      const message=field.endParagraphId && /^INDEX(?:\s|$)/iu.test(instruction) && !updated && reason!=='field-unchanged'
        ? indexRefreshNotice(reason)[chinese?0:1]
        : reason==='field-formula-division-by-zero'
        ? (chinese ? '公式的除数不能为零' : 'Cannot divide by zero')
        : reason==='field-equation-preserved'
          ? (chinese?'未能转换旧式公式，已保留原指令和域结果。':'Could not convert this EQ field. Kept its code and saved result.')
        : reason==='field-unsupported-or-unresolved' && field.documentProperty?.available===false
          ? (chinese?'找不到文档属性，已保留原域结果。':'Document property not found. Kept the saved field result.')
          : undefined;
      return Object.freeze({id,paragraphId,ordinal,sourcePartPath,reason,updated,...(message ? {message} : {})});
    }) : unresolved.map(id => Object.freeze({ id, reason: problems.get(id) ?? 'field-value-unavailable' })));
    if (!writes.length) return Object.freeze({ ...noChange(ast), diagnostics, skipWrite: true });
    const edits = refreshedFieldEdits(ast,writes);
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'), diagnostics,
      writeCommand: fieldEditPlan(ast, edits),
    });
  }
  if (command.kind === 'word.updateField' || command.kind === 'word.deleteField' || command.kind === 'word.fillLegacyFormField') {
    const field = ast.word.fields.find(item => item.id === command.fieldId && item.sourcePartPath === ast.container.documentPart);
    if (!field) throw new Error('DOCX body field was not found');
    if (field.preserveReason || field.endParagraphId) throw new Error('Cannot rewrite preserved DOCX field: ' + (field.preserveReason ?? 'field-cross-paragraph'));
    if (field.locked && command.kind === 'word.updateField' && command.locked !== false && (command.result !== undefined || command.instruction !== undefined)) {
      throw new Error('Unlock the DOCX field before changing its contents');
    }
    const { paragraphId, ordinal, instruction } = field;
    const remove = command.kind === 'word.deleteField';
    if (remove) {
      if (command.keepResult !== undefined && typeof command.keepResult !== 'boolean') throw new TypeError('DOCX keepResult must be boolean');
      if (field.locked || field.hiddenByParent || field.nestedFieldIds?.length) {
        throw new Error('Cannot remove a locked or nested DOCX field');
      }
    }
    const form = field.legacyForm;
    if (command.kind === 'word.fillLegacyFormField') {
      if (!form || field.locked || field.hiddenByParent || field.nestedFieldIds?.length || field.representation !== 'complex')
        throw new Error('Select an enabled, unlocked DOCX form field');
    }
    const update = command.kind==='word.fillLegacyFormField'
      ? { kind:'word.updateField' as const, fieldId:field.id, result:command.value }
      : command;
    const edits: WordFieldChange[] = [{ paragraphId, ordinal, instruction, remove, changes: update }];
    if (form && update.kind!=='word.deleteField' && (update.result !== undefined || update.instruction !== undefined)) {
      if (form.enabled === false) throw new Error('The DOCX form field is disabled');
      if (update.instruction !== undefined && update.instruction !== instruction) throw new Error('Cannot change the type of a DOCX form field');
      if (update.result !== undefined) {
        const value = update.result;
        if (typeof value !== 'string') throw new TypeError('Invalid DOCX form value');
        if (form.type === 'checkbox') {
          if (value !== '☒' && value !== '☐') throw new Error('Choose a DOCX checkbox state');
          itemAt(edits, 0).formState = { type:'checkBox', key:'checked', value:value === '☒' ? '1' : '0' };
        } else if (form.type === 'dropdown') {
          const index = form.options.indexOf(value);
          if (index < 0 || index !== form.options.lastIndexOf(value)) throw new Error('Choose a unique DOCX dropdown value');
          itemAt(edits, 0).formState = { type:'ddList', key:'result', value:String(index) };
        } else if (!validFormText(form, value)) throw new Error('Invalid DOCX text form type or length');
        if (form.calcOnExit && field.result !== value) {
          const {writes} = evaluateLegacyFormExit(ast,{
            filePath:fieldContext.filePath,...optionalField('sourceByteLength', fieldContext.sourceByteLength),
          },field.id,value);
          edits.push(...refreshedFieldEdits(ast,writes));
        }
      }
    }
    if (update.kind!=='word.deleteField' && field.hiddenByParent && (update.instruction !== undefined && update.instruction !== instruction
      || update.result !== undefined && update.result !== field.result)) {
      // Keep the displayed parent result until an explicit refresh. Persist
      // its stale state even if the edited operand is no longer visible.
      const parents = ast.word.fields.filter(parent => parent.paragraphId === paragraphId && parent.nestedFieldIds?.length);
      const affected = new Set([field.id]);
      for (const parent of parents) {
        if (!parent.nestedFieldIds?.some((id: string) => affected.has(id))) continue;
        if (parent.locked) throw new Error('Unlock the containing DOCX field before changing its contents');
        affected.add(parent.id);
        edits.push({ paragraphId, ordinal:parent.ordinal, instruction:parent.instruction, changes:{dirty:true} });
      }
    }
    return Object.freeze({ ...reparseWordChange(ast, update, `docx:${field.id}`, remove ? 'remove' : 'replace'),
      writeCommand: fieldEditPlan(ast, edits),
    });
  }
  if (command.kind === 'word.setSectionLayout') {
    if (command.mirrorMargins !== undefined || command.gutterAtTop !== undefined ||
        command.bordersDoNotSurroundHeader!==undefined || command.bordersDoNotSurroundFooter!==undefined || command.alignBordersAndEdges!==undefined || command.textDirection !== undefined || command.noteNumbering !== undefined) {
      setSectionLayout(ast,command);
      return reparseWordChange(ast,command,ast.meta.nodeId,'replace');
    }
    return setSectionLayout(ast, command);
  }
  if (command.kind === 'word.replaceText') return replaceText(ast, command);
  if (paragraphCommandOwnsPackageResources(command)) return undefined;
  const edits = command.kind === 'word.setParagraph'
    ? [command]
    : command.kind === 'word.setParagraphFormat'
      ? [command]
    : command.kind === 'word.setParagraphs'
      ? command.paragraphs.map((edit) => ({ kind: 'word.setParagraph' as const, ...edit }))
      : undefined;
  if (!edits) return undefined;
  const blocks = ast.word.blocks;
  const inverseCommands: Readonly<{ kind: "word.setParagraph"; paragraphId: string; runs: WordRun[]; paragraphFormat: ParagraphProperties }>[] = [];
  const changedNodeIds: string[] = [];
  for (const edit of edits) {
    const found = findParagraph(blocks, edit.paragraphId);
    if (!found) throw new Error(`DOCX paragraph was not found: ${edit.paragraphId}`);
    const editableRuns = edit.kind === 'word.setParagraphFormat'
      ? freezeDocxTree(structuredClone(found.paragraph.runs.filter(({ revision }) => !revision)))
      : freezeDocxTree(structuredClone(edit.runs.map(canonicalRun)));
    const runs = preserveRevisionRuns(found.paragraph.runs, editableRuns);
    const paragraphFormat = edit.paragraphFormat === undefined
      ? found.paragraph.paragraphFormat
      : applyParagraphFormatPatch(found.paragraph.paragraphFormat, edit.paragraphFormat);
    if (JSON.stringify(found.paragraph.runs) === JSON.stringify(runs)
      && (edit.paragraphFormat === undefined || JSON.stringify(found.paragraph.paragraphFormat) === JSON.stringify(paragraphFormat))) continue;
    inverseCommands.push(Object.freeze({
      kind: 'word.setParagraph', paragraphId: found.paragraph.id,
      runs: found.paragraph.runs.filter(({ revision }) => !revision),
      paragraphFormat: found.paragraph.paragraphFormat,
    }));
    changedNodeIds.push(found.paragraph.meta.nodeId);
  }
  if (changedNodeIds.length === 0) return noChange(ast);
  return Object.freeze({
    ast,
    changed: true,
    changedNodeIds: Object.freeze(changedNodeIds),
    structuralChanges: Object.freeze(changedNodeIds.map((nodeId) => Object.freeze({ kind: 'replace', nodeId }))),
    ...optionalField('inverse', inverseCommands.length === 1
      ? inverseCommands[0]
      : Object.freeze({ kind: 'document.batch', commands: Object.freeze(inverseCommands.reverse()) })),
  });
}

function formatRunSelection(ast: WordSessionSnapshot, command: WordCommand<'word.setRunFormat'>) {
  validateWordRunFormat(command.format, true);
  const { styleId } = command.format;
  if (styleId !== undefined && styleId !== null) {
    const style = ast.word.styleSheet?.styles.find(item => item.id === styleId && item.type === 'character');
    if (!style || style.locked || style.duplicateId) throw new Error('DOCX character style is unavailable: ' + styleId);
  }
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

function editWordCaption(ast: WordSessionSnapshot, command: WordCommand<'word.insertCaption' | 'word.insertCaptionReference'>) {
  if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing a DOCX caption');
  const found = findParagraph(ast.word.blocks, command.paragraphId)?.paragraph;
  if (!found) throw new Error('Select an editable DOCX paragraph for the caption');
  if (command.kind === 'word.insertCaptionReference') {
    const field = ast.word.fields.find(field => field.id === command.captionFieldId && field.sourcePartPath === ast.container.documentPart
      && /^SEQ(?:\s|$)/iu.test(field.instruction));
    const source = field && findParagraph(ast.word.blocks, field.paragraphId)?.paragraph;
    if (!field || source?.styleId !== 'Caption' || source.id === found.id) throw new Error('Select a native caption in another paragraph');
    const part = command.referencePart ?? 'full';
    if (!['full','number','labelNumber','description'].includes(part) || command.hyperlink !== undefined && typeof command.hyperlink !== 'boolean')
      throw new Error('Invalid DOCX caption reference options');
    const parts = captionReferenceParts(source.runs,field.id);
    const result = part === 'number' ? field.result : part === 'full' ? source.text : parts?.[part];
    if (part === 'description' && (!result || !source.text.endsWith(result))) throw new Error('The selected DOCX caption has no description');
    if (!result || field.hiddenByParent || field.preserveReason) throw new Error('The selected DOCX caption number is unavailable');
    const bookmark = part === 'full' && ast.word.bookmarks.find(item => item.startParagraphId === source.id && item.endParagraphId === source.id
      && item.startOffset === 0 && item.endOffset === source.text.length && /^[a-z_][a-z0-9_]{0,39}$/iu.test(item.name));
    return Object.freeze({ ...reparseWordChange(ast, command, found.meta.nodeId, 'insert'),
      writeCommand: bindDerivedPlan(ast, { kind: 'word.writeCaptionReference', sourceParagraphId: source.id, paragraphId: found.id,
        offset: command.offset, ...optionalField('bookmark',bookmark ? bookmark.name : undefined), result, hyperlink: command.hyperlink !== false,
        ...(part === 'description' ? {descriptionStart:source.text.length-result.length} : {}),
        ...(part === 'number' || part === 'labelNumber' ? { sequenceOrdinal:field.ordinal, sequenceInstruction:field.instruction,
          includeLabel:part === 'labelNumber' } : {}) }),
    });
  }
  if (!['table', 'picture', 'chart', 'equation', 'paragraph'].includes(command.objectKind)
    || command.objectKind === 'paragraph' && command.objectId !== found.id
    || command.objectKind === 'equation' && (command.objectId !== found.id || !found.runs.some(run => run.math || run.equation))
    || typeof command.objectId !== 'string' || !command.objectId || command.objectId.length > 512) {
    throw new Error('Select a picture, chart or table before inserting a DOCX caption');
  }
  const label = typeof command.label === 'string' ? command.label.trim() : '';
  const text = typeof command.text === 'string' ? command.text.trim() : '';
  const placement = command.placement ?? 'after';
  if (!/^[\p{L}_][\p{L}\p{M}\p{N}_-]{0,39}$/u.test(label) || text.length > 4096
    || /[\u0000-\u001f]/u.test(text) || !['before', 'after'].includes(placement)) throw new Error('Invalid DOCX caption label or placement');
  const format = command.format ?? 'ARABIC';
  if (!['ARABIC','ROMAN','roman','ALPHABETIC','alphabetic'].includes(format)) throw new Error('Invalid caption number format');
  const level = command.restartLevel;
  if (level !== undefined && (!Number.isInteger(level) || level < 1 || level > 9))
    throw new Error('Invalid caption restart heading level');
  const instruction = 'SEQ ' + label + (level === undefined ? '' : ' \\s ' + level) + ' \\* ' + format;
  const probe = { id: 'word:caption-sequence', sourcePartPath: ast.container.documentPart,
    paragraphId: found.id, ordinal: placement === 'before' ? -1 : Number.MAX_SAFE_INTEGER, instruction, result: '' };
  const projected = { ...ast, word: { ...ast.word, fields: [...ast.word.fields, probe] } };
  const { writes } = evaluateWordFieldResults(projected, { fieldIds: [probe.id] });
  const number = writes[0]?.result;
  if (!number) throw new Error('DOCX caption sequence could not be calculated');
  return Object.freeze({ ...reparseWordChange(ast, command, found.meta.nodeId, 'insert'),
    writeCommand: bindDerivedPlan(ast, { kind: 'word.writeCaption', objectKind: command.objectKind, objectId: command.objectId,
      placement, label, text, instruction, number, omitLabel:command.omitLabel===true, omitSpace:command.omitSpace===true }),
  });
}

function editWordHeadingContents(ast: WordSessionSnapshot, command: WordCommand<'word.insertHeadingContents' | 'word.updateHeadingContents' | 'word.refreshReferencedContents'>, filePath: string) {
  if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing a DOCX table of contents');
  const inserting = command.kind === 'word.insertHeadingContents';
  const tables = ast.word.contentsTables ?? [];
  const manualTables=ast.word.manualContents??[];
  const remove=command.kind==='word.updateHeadingContents'&&command.scope==='remove';
  const table: {id:string;locked:boolean;startParagraphId:string;paragraphIds:(string|undefined)[];manual?:boolean;
    instruction?:string;leader?:string;alignRight?:boolean} | undefined = inserting ? undefined : (remove?[...tables,...manualTables]:tables).find(item => item.id === command.tableId);
  if (command.manual!==undefined && (typeof command.manual!=='boolean'||!inserting))
    throw new TypeError('Manual contents can only be inserted, not refreshed');
  if(command.contentsPage!==undefined&&(!inserting||!['classic','simple'].includes(command.contentsPage)))
    throw new TypeError('Invalid DOCX contents page mode');
  if(command.before!==undefined&&(!inserting||typeof command.before!=='boolean'||!command.afterParagraphId))
    throw new TypeError('Choose a body paragraph for the table of contents');
  if (!inserting && (!table || table.locked)) throw new Error('The DOCX table of contents is unavailable or locked');
  if (remove && table) {
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      writeCommand:bindDerivedPlan(ast,{kind:'word.writeHeadingContents',remove:true,manual:table.manual===true,
        startParagraphId:table.startParagraphId,...optionalField('previousInstruction',table.instruction)}) });
  }
  if (table && command.kind === 'word.updateHeadingContents' && command.scope === 'pages') {
    const paragraphs = new Set(table.paragraphIds);
    const fieldIds = ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart
      && paragraphs.has(field.paragraphId) && /^PAGEREF(?:\s|$)/iu.test(field.instruction) && !field.locked).map(field => field.id);
    if (!fieldIds.length) return Object.freeze({ ...noChange(ast), skipWrite: true });
    const { writes } = evaluateWordFieldResults(ast, { ...command, fieldIds });
    if (!writes.length) return Object.freeze({ ...noChange(ast), skipWrite: true });
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'replace'),
      writeCommand: fieldEditPlan(ast, nativeWordFieldEdits(writes)),
    });
  }
  const referenced = command.kind === 'word.refreshReferencedContents';
  if (!inserting && !referenced && command.scope !== 'all') throw new Error('Unknown DOCX table of contents update scope');
  const references = ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart
    && !field.hiddenByParent && /^RD(?:\s|$)/iu.test(field.instruction.trim()));
  if (!inserting && references.length && !referenced) throw new Error('Select the linked reference document to refresh this DOCX table of contents');
  if (referenced && references.length !== 1) throw new Error('Select one reference document for this table of contents');
  const maxDepth = command.depth ?? 3;
  if (inserting && (!Number.isInteger(maxDepth) || maxDepth < 1 || maxDepth > 9)) throw new Error('DOCX table of contents depth must be between 1 and 9');
  const optionsDraft = command.contentsOptions;
  let instruction = table?.instruction ?? ('TOC \\o "1-' + maxDepth + '" \\h \\z \\u');
  if (optionsDraft) {
    if (!Number.isInteger(maxDepth) || maxDepth<1 || maxDepth>9) throw new RangeError('Invalid DOCX heading level');
    const mapping: (string | number)[] = [];
    for (const {styleId,level} of optionsDraft.styles ?? []) {
      const style = ast.word.styles.find(style =>style.type==='paragraph' && style.id===styleId);
      const name = style?.name ?? style?.id;
      if (!name || /[,;"\\\r\n]/u.test(name) || !Number.isInteger(level) || level<1 || level>9) throw new Error('Invalid DOCX style mapping');
      mapping.push(name,level);
    }
    if (optionsDraft.caption && !/^[\p{L}_][\p{L}\p{M}\p{N}_-]{0,39}$/u.test(optionsDraft.caption)) throw new Error('Invalid caption label');
    instruction = optionsDraft.caption ? 'TOC \\c "' + optionsDraft.caption + '"' : 'TOC \\o "1-' + maxDepth + '" \\u'
      + (mapping.length ? ' \\t "' + mapping.join(',') + '"' : '');
    if(optionsDraft.entryId){
      if(!/^[A-Z]$/u.test(optionsDraft.entryId))throw new Error('Invalid contents entry identifier');
      instruction='TOC \\f '+optionsDraft.entryId;
    }else if(optionsDraft.styleOnly){
      if(!mapping.length)throw new Error('请选择题注样式');
      instruction='TOC \\t "'+mapping.join(',')+'"';
    }
    instruction += (optionsDraft.hyperlinks ? ' \\h' : '') + (optionsDraft.pages === false ? ' \\n' : '') + ' \\z';
  }
  const options = wordHeadingContentsOptions(instruction);
  if (!options) throw new Error('This DOCX table of contents uses entry types that cannot be rebuilt');
  const afterParagraphId = inserting ? command.afterParagraphId : undefined;
  const excluded = new Set([...tables,...manualTables].flatMap(item=>item.ownerParagraphIds??item.paragraphIds));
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
  if (command.manual) {
    if(optionsDraft || command.depth!==undefined&&command.depth!==3) throw new Error('Manual contents use three editable rows');
    const prefix=command.language==='en'?'Heading ':'标题 ';
    const rows=[1,2,3].map(level=>({level,referenced:true as const,text:prefix+level,page:String(level)}));
    return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, 'insert'),
      writeCommand:bindDerivedPlan(ast,{kind:'word.writeHeadingContents',manual:true,rows,tabStop,...optionalField('afterParagraphId',afterParagraphId),
        ...optionalField('contentsPage',command.contentsPage),before:command.before===true,english:command.language==='en'}) });
  }
  // Refresh only this label's SEQ fields in the same transaction as the table.
  // An ordinary TOC, other labels, and unrelated fields must keep their results.
  const caption = options.caption?.toLowerCase();
  const sequence = caption ? ast.word.fields.filter(field =>
    field.sourcePartPath === ast.container.documentPart && !field.locked && !excluded.has(field.paragraphId)
    && /^SEQ\s+"?([^\s"]+)/iu.exec(field.instruction ?? '')?.[1]?.toLowerCase() === caption) : [];
  const sequenceWrites = sequence.length ? evaluateWordFieldResults(ast, { fieldIds: sequence.map(field => field.id) }).writes : [];
  const refreshed = new Map(sequenceWrites.map(write => [write.paragraphId + ':' + write.ordinal, write.result]));
  const results = new Map(sequence.map(field => [field.id, refreshed.get(field.paragraphId + ':' + field.ordinal)]));
  const rows: ({ referenced: true; text: string; level: number; page?: string } | { paragraphId: string;
    level: number; text: string; page?: string })[] = [];
  const entries = new Map<string,Extract<ReturnType<typeof readWordReferenceEntry>,{kind:'contents'}>[]>();
  if(options.entryId)for(const field of ast.word.fields){
    if(field.sourcePartPath!==ast.container.documentPart)continue;
    const entry=readWordReferenceEntry(field.instruction);
    if(entry?.kind!=='contents'||entry.identifier?.toUpperCase()!==options.entryId.toUpperCase())continue;
    const list = entries.get(field.paragraphId) ?? [];
    list.push(entry);
    entries.set(field.paragraphId,list);
  }
  for (const block of ast.word.blocks) {
    if (block.type !== 'paragraph' || excluded.has(block.id)) continue;
    if(options.entryId){
      for(const entry of entries.get(block.id)??[]){
        const omit=entry.omitPage||options.omit&&entry.level>=options.omit[0]&&entry.level<=options.omit[1];
        const page=omit?undefined:command.pagination?.paragraphs?.[block.id]?.label;
        if(!omit&&(!page||typeof page!=='string'||page.length>30))throw new Error('请先完成全文分页');
        rows.push({paragraphId:block.id,level:entry.level,text:entry.text,...optionalField('page',page)});
      }
      continue;
    }
    const level = wordContentsLevel(block,ast.word.styles,options);
    if (!level) continue;
    const text = block.runs.filter(run => !run.hidden && !run.noteReference).map(run => {
      const value = run.fieldId === undefined ? undefined : results.get(run.fieldId);
      return value === undefined ? run.text : run.fieldContinuation ? '' : value;
    }).join('').replace(/\s+/gu, ' ').trim();
    if (!text) continue;
    const noPage = options.omit && level >= options.omit[0] && level <= options.omit[1];
    const page = noPage ? undefined : command.pagination?.paragraphs?.[block.id]?.label;
    if (!noPage && (typeof page !== 'string' || !page || page.length > 30)) throw new Error('Paginate the full DOCX before building its table of contents');
    rows.push({ paragraphId: block.id, level, text, ...optionalField('page',page) });
  }
  const target = referenced ? readWordReferenceTarget(ast, command, filePath) : undefined;
  if (target && referenced) rows.push(...wordReferencedHeadingRows(target.document, options, command.referencePagination));
  if (!rows.length || rows.length > 1000) throw new Error('A DOCX table of contents requires between 1 and 1,000 matching headings');
  return Object.freeze({ ...reparseWordChange(ast, command, ast.meta.nodeId, inserting ? 'insert' : 'replace'),
    writeCommand: bindDerivedPlan(ast, { kind: 'word.writeHeadingContents', instruction, ...optionalField('previousInstruction',table?.instruction), rows, tabStop, ...optionalField('afterParagraphId',afterParagraphId),
      ...(target ? { reference: target.reference } : {}),
      ...optionalField('contentsPage',inserting ? command.contentsPage : undefined), before:command.before===true,english:command.language==='en',
      sequenceEdits: nativeWordFieldEdits(sequenceWrites),
      replaceTabs:!!optionsDraft,...optionalField('leader',optionsDraft?.leader ?? table?.leader), ...optionalField('alignRight',optionsDraft?.alignRight ?? table?.alignRight),
      ...optionalField('startParagraphId',table?.startParagraphId), hyperlinks: options.hyperlinks }),
  });
}

// A field result is inline. Project only the source text and explicit run
// formatting, never relationship IDs, drawing references or nested fields.
function glossaryFieldRuns(entry: WordSessionSnapshot['word']['glossary'][number]|undefined, result: string) {
  const runs: { text: string }[] = [];
  const keys = ['fontFamily','fontSize','bold','italic','underline','strike','color','highlight','superscript','subscript'];
  for (const paragraph of entry?.blocks ?? []) {
    if (paragraph.type !== 'paragraph') return;
    if (runs.length) runs.push({text:'\n'});
    for (const run of paragraph.runs ?? []) {
      const next = {text:run.text,...Object.fromEntries(Object.entries(run.directFormat??{}).filter(([key,value])=>keys.includes(key)&&value!==undefined))};
      runs.push(next);
    }
  }
  if (runs.length && runs.map(run=>run.text).join('') === result) return runs;
  return undefined;
}

function editWordInteractiveField(ast: WordSessionSnapshot, command: WordCommand<'word.answerFieldPrompt' | 'word.selectAutoTextFieldEntry'>) {
  const current = ast.word.fields.find(field => field.id === command.fieldId && field.sourcePartPath === ast.container.documentPart);
  if (!current || current.locked || current.hiddenByParent || ast.word.trackChanges) throw new Error('Select an unlocked DOCX body field');
  const parsed = readWordInteractiveField(current.instruction);
  let result:string|undefined;
  let answerBookmark:string|undefined;
  if (command.kind === 'word.answerFieldPrompt' && (parsed?.kind === 'ask' || parsed?.kind === 'fill')) {
    result = validatedWordFieldAnswer(command.answer, parsed.defaultValue ?? current.result);
    answerBookmark = parsed.bookmark;
  } else if (command.kind === 'word.selectAutoTextFieldEntry' && parsed?.kind === 'autoTextList') {
    const paragraph = findParagraph(ast.word.blocks, current.paragraphId)?.paragraph;
    const choices = wordFieldAutoTextOptions(parsed, paragraph?.styleId, ast.word.glossary ?? [], ast.word.styles ?? []);
    result = choices.find(item => item.id === command.entryId)?.text;
  }
  if (result === undefined) throw new Error('The requested DOCX field entry is unavailable');
  const edit:WordFieldChange = { paragraphId: current.paragraphId, ordinal: current.ordinal, instruction: current.instruction,
    changes: { result, dirty: false, ...(answerBookmark ? { answerBookmark } : {}) } };
  if (parsed?.kind === 'autoTextList') {
    const runs = glossaryFieldRuns(ast.word.glossary.find(item =>item.id === command.entryId), result);
    if (runs !== undefined) edit.glossaryRuns = runs;
  }
  const matching = answerBookmark ? ast.word.fields.filter(field => {
    if (field.sourcePartPath !== ast.container.documentPart || field.locked || !/^REF(?:\s|$)/iu.test(field.instruction)) return false;
    const target = parseWordFieldInstruction(field.instruction)?.args[0];
    return target?.toLowerCase() === answerBookmark.toLowerCase();
  }).map(field => field.id) : [];
  const related = matching.length ? nativeWordFieldEdits(evaluateWordFieldResults({
    ...ast, word: { ...ast.word, fields: ast.word.fields.map(field => field.id === current.id ? { ...field, result } : field) },
  }, { fieldIds: matching }).writes) : [];
  return Object.freeze({ ...reparseWordChange(ast, command, 'docx:' + current.id, 'replace'),
    writeCommand: fieldEditPlan(ast, [edit, ...related]),
  });
}

function refreshedFieldEdits(ast: WordSessionSnapshot,writes: readonly FieldWrite[]) {
    const edits = nativeWordFieldEdits(writes);
    for (const edit of edits) {
      if (!/^AUTOTEXT\s/iu.test(edit.instruction)) continue;
      const name = parseWordFieldInstruction(edit.instruction)?.args[0]?.toLowerCase();
      const entry = ast.word.glossary?.find(item =>item.name.toLowerCase() === name);
      const runs = glossaryFieldRuns(entry, edit.changes.result);
      if (runs !== undefined) edit.glossaryRuns = runs;
    }
    return edits;
}

function nativeWordFieldEdits(writes: readonly FieldWrite[]): (WordFieldChange & {changes:{result:string}})[] {
  return writes.map(({ paragraphId, ordinal, instruction, result, dirty, indexEdits }) => ({
    paragraphId, ordinal, instruction, changes: { result, dirty }, ...(indexEdits && {indexEdits}),
  }));
}

function reparseParagraphChange(ast: WordSessionSnapshot, command: WordDocumentEditCommand, paragraph: DocxParagraph) {
  return reparseWordChange(ast, command, paragraph.meta.nodeId, 'replace');
}

function reparseWordChange(ast: WordSessionSnapshot, command: WordDocumentEditCommand, nodeId: string, kind: string) {
  return Object.freeze({
    ast, changed: true, reparseAfterWrite: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind, nodeId })]),
    inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
  });
}

function setTrackChanges(ast: WordSessionSnapshot, command: WordCommand<'word.setTrackChanges'>) {
  if (typeof command.enabled !== 'boolean') throw new TypeError('DOCX track changes enabled must be a boolean');
  if (ast.word.trackChanges === command.enabled) return Object.freeze({ ...noChange(ast), skipWrite: true });
  return settingsChange(ast, {
    field: 'trackChanges',
    before: ast.word.trackChanges,
    after: command.enabled,
    inverse: Object.freeze({ kind: 'word.setTrackChanges', enabled: ast.word.trackChanges }),
  });
}

function setDocumentProtection(ast: WordSessionSnapshot, command: WordCommand<'word.setDocumentProtection'>) {
  const protection = validatedDocumentProtection(command.protection);
  const before = ast.word.settings?.documentProtection;
  if (JSON.stringify(before) === JSON.stringify(protection ?? undefined)) return Object.freeze({ ...noChange(ast), skipWrite: true });
  return settingsChange(ast, {
    field: 'documentProtection',
    before,
    after: protection ?? undefined,
    inverse: Object.freeze({ kind: 'word.setDocumentProtection', protection: before ?? null }),
  });
}

function validatedDocumentProtection(value: WordCommand<'word.setDocumentProtection'>['protection']) {
  if (value === null) return null;
  if (!value || typeof value !== 'object' || isList(value)) {
    throw new TypeError('DOCX document protection must be an object or null');
  }
  if (!['comments', 'forms', 'none', 'readOnly', 'trackedChanges'].includes(value.edit)) {
    throw new TypeError('DOCX document protection edit mode is invalid');
  }
  if (typeof value.enforcement !== 'boolean' || typeof value.formatting !== 'boolean') {
    throw new TypeError('DOCX document protection enforcement and formatting must be booleans');
  }
  return freezeDocxTree(structuredClone(value));
}

function settingsChange(ast: WordSessionSnapshot, { field, before, after, inverse }:SettingChange) {
  const nodeId = 'docx:settings';
  return Object.freeze({
    ast,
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
  'headerDistance', 'footerDistance', 'columns', 'sectionStart', 'pageNumberStart', 'pageNumberFormat', 'pageChapterStyle', 'pageChapterSeparator', 'verticalAlignment', 'grid',
] as const);

function setSectionLayout(ast: WordSessionSnapshot, command: WordCommand<'word.setSectionLayout'>) {
  const sectionId = command.sectionId;
  const section = sectionId === undefined
    ? ast.word.sections.at(-1)
    : ast.word.sections.find(({ id }: { id: string }) => sameWordId(id, sectionId));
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
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      if (command.margins[side] !== undefined) pageLayout.margins[side] = roundTwipPoint(command.margins[side]);
    }
  }
  for (const [field, property] of [
    ['gutter', 'gutter'], ['headerDistance', 'headerDistance'], ['footerDistance', 'footerDistance'],
  ] as const) {
    const value = command[field];
    if (value !== undefined) pageLayout[property] = roundTwipPoint(value);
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
  for (const [key, accepted] of [
    ['pageNumberFormat', ['decimal','decimalZero','decimalFullWidth','decimalEnclosedCircle','upperRoman','lowerRoman','upperLetter','lowerLetter',
      'numberInDash','chineseCounting','chineseCountingThousand','chineseLegalSimplified','none']],
    ['pageChapterStyle', [1,2,3,4,5,6,7,8,9]],
    ['pageChapterSeparator', ['hyphen','period','colon','enDash','emDash']],
    ['verticalAlignment', ['top','center','bottom','both']],
  ] as const) {
    if (command[key] === undefined) continue;
    if (command[key] === null) delete pageLayout[key];
    else if (accepted.some(value=>value===command[key])) Object.assign(pageLayout,{[key]:command[key]});
    else throw new TypeError('Unsupported DOCX section property: ' + key);
  }
  if (JSON.stringify(before) === JSON.stringify(pageLayout)) return noChange(ast);

  const inverse:SectionBackup = { kind: 'word.setSectionLayout', sectionId: section.id };
  function saveLayout(field:Exclude<typeof touched[number], 'pageWidth'|'pageHeight'|'margins'>) {
    const clearable = ['pageNumberStart','pageNumberFormat','pageChapterStyle','pageChapterSeparator','verticalAlignment','grid'].includes(field);
    Object.assign(inverse,{[field]:clearable ? before[field] ?? null : structuredClone(before[field])});
  }
  for (const field of touched) {
    if (field === 'pageWidth') inverse.pageWidth = before.width;
    else if (field === 'pageHeight') inverse.pageHeight = before.height;
    else if (field === 'margins') inverse.margins = Object.fromEntries(
      Object.entries(before.margins).filter(([side])=>Object.hasOwn(command.margins ?? {},side)),
    );
    else saveLayout(field);
  }
  return Object.freeze({
    ast,
    changed: true,
    changedNodeIds: Object.freeze([section.meta.nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId: section.meta.nodeId, property: 'pageLayout', before, after: freezeDocxTree(pageLayout),
    })]),
    inverse: Object.freeze(inverse),
  });
}

function roundTwipPoint(value: number) {
  return Math.round(value * 20) / 20;
}

const TABLE_FIELDS = Object.freeze(['width', 'alignment', 'layout', 'indent', 'cellSpacing', 'cellMargins', 'shading', 'borders'] as const);
const ROW_FIELDS = Object.freeze(['height', 'heightRule', 'repeatHeader', 'cantSplit'] as const);
const CELL_FIELDS = Object.freeze(['width', 'verticalAlign', 'textDirection', 'shading', 'borders', 'margins', 'fitText'] as const);
const TABLE_GRID_EDITS = new Set(['word.insertTableRow', 'word.deleteTableRow', 'word.insertTableColumn',
  'word.deleteTableColumn', 'word.mergeTableCells', 'word.splitTableCell']);

function assertBodyTableInsertion(ast: WordSessionSnapshot, paragraphId: string | undefined) {
  if (paragraphId === undefined) return;
  const target = typeof paragraphId === 'string' && findParagraphLocation(ast.word.blocks, paragraphId);
  if (!target || target.container !== ast.word.blocks) throw new Error('DOCX tables must be inserted at a body paragraph');
}

function setTableProperties(ast: WordSessionSnapshot, command: WordCommand<'word.setTableProperties'>) {
  if (command.properties?.styleId !== undefined || command.properties?.look !== undefined || command.properties?.description !== undefined || command.properties?.caption !== undefined) return undefined;
  const table = findTable(ast.word.blocks, command.tableId);
  if (!table) throw new Error(`DOCX table was not found: ${command.tableId}`);
  return tablePropertyChange(ast, command, table, 'table', TABLE_FIELDS, table.directTableProperties, table.inheritedTableProperties);
}

function setTableRowProperties(ast: WordSessionSnapshot, command: WordCommand<'word.setTableRowProperties'>) {
  const table = findTable(ast.word.blocks, command.tableId);
  if (!table) throw new Error(`DOCX table was not found: ${command.tableId}`);
  const row = table.rows.find(({ id }: { id: string }) => sameWordId(id, command.rowId));
  if (!row) throw new Error(`DOCX table row was not found: ${command.rowId}`);
  return tablePropertyChange(ast, command, row, 'row', ROW_FIELDS, row.directRowProperties, row.inheritedRowProperties);
}

function setTableCellProperties(ast: WordSessionSnapshot, command: WordCommand<'word.setTableCellProperties'>) {
  const table = findTable(ast.word.blocks, command.tableId);
  if (!table) throw new Error(`DOCX table was not found: ${command.tableId}`);
  const cell = table.rows.flatMap(({ cells }) => cells).find(({ id }: { id: string }) => sameWordId(id, command.cellId));
  if (!cell) throw new Error(`DOCX table cell was not found: ${command.cellId}`);
  return tablePropertyChange(ast, command, cell, 'cell', CELL_FIELDS, cell.directCellProperties, cell.inheritedCellProperties);
}

type TableField = typeof TABLE_FIELDS[number] | typeof ROW_FIELDS[number] | typeof CELL_FIELDS[number];
type TableLayers = import('../ast/wordFormatting.js').TableProperties & import('../ast/wordFormatting.js').RowProperties &
  import('../ast/wordFormatting.js').CellProperties;
type TableInputs = import('../wordTypes.js').WordTablePropertiesEdit & import('../wordTypes.js').WordTableRowPropertiesEdit &
  import('../wordTypes.js').WordTableCellPropertiesEdit;
type TableValues = {[K in TableField]?: TableLayers[K] | TableInputs[K]};
type TableUpdate = WordCommand<'word.setTableProperties'|'word.setTableRowProperties'|'word.setTableCellProperties'>;
function tablePropertyChange(ast: WordSessionSnapshot, command: TableUpdate,
  target: TableValues & {id:string;meta:{nodeId:string}}, targetKind: 'table'|'row'|'cell',
  allowedFields: readonly TableField[], current:TableValues, inherited:TableValues = {}) {
  const patch:TableValues = command.properties;
  if (!patch || typeof patch !== 'object' || isList(patch)) {
    throw new TypeError('DOCX table properties must be an object');
  }
  const touched = allowedFields.filter((field) => patch[field] !== undefined);
  if (touched.length === 0) return noChange(ast);
  const next = structuredClone(current);
  const inverseProperties: {[K in TableField]?: TableValues[K]|null} = {};
  function assign<K extends TableField>(field:K) {
    if (patch[field] === null) delete next[field];
    else next[field] = structuredClone(patch[field]);
    inverseProperties[field] = current[field] === undefined ? null : structuredClone(current[field]);
  }
  touched.forEach(assign);
  const effective = mergeTablePropertyLayer(inherited, next, targetKind);
  const changed = touched.some((field) => JSON.stringify(target[field]) !== JSON.stringify(effective[field]));
  if (!changed && JSON.stringify(current) === JSON.stringify(next)) return noChange(ast);
  const nodeId = target.meta.nodeId;
  return Object.freeze({
    ast,
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze(touched.map((property) => Object.freeze({
      kind: 'property', nodeId, property, before: target[property], after: effective[property],
    }))),
    inverse: Object.freeze({
      kind: command.kind,
      tableId: command.tableId,
      ...(targetKind === 'row' ? { rowId: target.id } : {}),
      ...(targetKind === 'cell' ? { cellId: target.id } : {}),
      properties: Object.freeze(inverseProperties),
    }),
  });
}

function mergeTablePropertyLayer(inherited: TableValues, direct: TableValues, kind: string) {
  const merged = { ...inherited, ...direct };
  if (inherited.borders || direct.borders) merged.borders = { ...(inherited.borders ?? {}), ...(direct.borders ?? {}) };
  if (kind === 'table' && (inherited.cellMargins || direct.cellMargins)) {
    merged.cellMargins = { ...(inherited.cellMargins ?? {}), ...(direct.cellMargins ?? {}) };
  }
  if (kind === 'cell' && (inherited.margins || direct.margins)) {
    merged.margins = { ...(inherited.margins ?? {}), ...(direct.margins ?? {}) };
  }
  return merged;
}

function setLastRenderedPageBreaks(ast: WordSessionSnapshot, command: WordCommand<'word.setLastRenderedPageBreaks'>) {
  const list:boolean = isList(command.breaks);
  if (!list || command.breaks.length > 100_000) {
    throw new TypeError('DOCX pagination metadata must be an array of at most 100,000 page breaks');
  }
  const paragraphList = allParagraphs(ast.word.blocks);
  if (paragraphList.some(({ runs }) => runs.some(protectedPaginationRun))) return undefined;
  const requested = new Map<string,number[]>();
  const seen = new Set<string>();
  for (const item of command.breaks) {
    const paragraph = paragraphList.find(({ id }: { id: string }) => sameWordId(id, item?.paragraphId));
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
  const offsetsByParagraph = new Map<string,number[]>();
  for (const previous of inverseBreaks) {
    const offsets = offsetsByParagraph.get(previous.paragraphId) ?? [];
    offsets.push(previous.offset);
    offsetsByParagraph.set(previous.paragraphId, offsets);
  }
  const changedNodeIds = paragraphList.filter(paragraph => {
    const before = offsetsByParagraph.get(paragraph.id) ?? [];
    const after = [...(requested.get(paragraph.id) ?? [])].sort((left, right) => left - right);
    return JSON.stringify(before) !== JSON.stringify(after);
  }).map(paragraph => paragraph.meta.nodeId);
  if (changedNodeIds.length === 0) return noChange(ast);
  return Object.freeze({
    ast,
    changed: true,
    changedNodeIds: Object.freeze(changedNodeIds),
    structuralChanges: Object.freeze(changedNodeIds.map(nodeId => Object.freeze({
      kind: 'replace', nodeId, field: 'lastRenderedPageBreaks',
    }))),
    inverse: Object.freeze({ kind: 'word.setLastRenderedPageBreaks', breaks: inverseBreaks }),
  });
}

function protectedPaginationRun(run: WordRun) {
  return run.revision || run.noteReference || run.storyReferenceMark || run.noteSeparatorMark
    || run.dynamicBlock || run.math || run.ruby;
}

function collectLastRenderedPageBreaks(blocks: readonly DocxBlock[]) {
  const output: Readonly<{ paragraphId: string; offset: number }>[] = [];
  for (const paragraph of allParagraphs(blocks)) {
    let offset = 0;
    for (const run of paragraph.runs) {
      if (run.lastRenderedPageBreak) output.push(Object.freeze({ paragraphId: paragraph.id, offset }));
      offset += run.text.length;
    }
  }
  return Object.freeze(output);
}

function replaceText(ast: WordSessionSnapshot, command: WordCommand<'word.replaceText'>) {
  if (typeof command.search !== 'string' || command.search.length === 0) throw new TypeError('DOCX replacement search must be non-empty text');
  if (typeof command.replacement !== 'string') throw new TypeError('DOCX replacement value must be text');
  const edits: { paragraphId: string; runs: ReturnType<typeof distributeWordRunText> }[] = [];
  for (const paragraph of allParagraphs(ast.word.blocks)) {
    const editableRuns = paragraph.runs.filter(({ revision }) => !revision);
    const source = editableRuns.map(({ text = '' }) => text).join('');
    const replaced = replaceWordValue(source, command.search, command.replacement, command);
    if (replaced.count === 0) continue;
    if (paragraph.runs.some(protectedReplacementRun) || !editableRuns.every(editableTextRun)) return undefined;
    edits.push(Object.freeze({
      paragraphId: paragraph.id,
      runs: distributeWordRunText(editableRuns, replaced.value),
    }));
    if (command.all === false) break;
  }
  if (edits.length === 0) return undefined;
  return prepareDocxCommand(ast, {
    kind: 'word.setParagraphs',
    paragraphs: edits,
  });
}

function allParagraphs(blocks: readonly DocxBlock[]): DocxParagraph[] {
  const output: DocxParagraph[] = [];
  for (const block of blocks) {
    if (block.type === 'paragraph') output.push(block);
    else if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) output.push(...allParagraphs(cell.blocks));
    }
  }
  return output;
}

function editableTextRun(run:WordRun):run is WordRun & WordTextRunEdit {
  const bracket = run.eastAsianLayout?.combineBrackets;
  return !protectedReplacementRun(run) && run.lastRenderedPageBreak === undefined &&
    (bracket===undefined || bracket==='none' || bracket==='round' || bracket==='square' || bracket==='angle' || bracket==='curly');
}

function protectedReplacementRun(run: WordRun) {
  return run.revision || run.math || run.noteReference || run.storyReferenceMark
    || run.noteSeparatorMark || run.dynamicBlock || run.lastRenderedPageBreak
    || run.symbol || run.ruby || run.break || run.hyphen || run.positionalTab;
}

function replaceWordValue(value: string, search: string, replacement: string, command: WordCommand<'word.replaceText'>) {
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

function isWholeWordMatch(value: string, start: number, end: number) {
  return !/[\p{L}\p{M}\p{N}_]/u.test([...value.slice(0, start)].at(-1) ?? '')
    && !/[\p{L}\p{M}\p{N}_]/u.test([...value.slice(end)][0] ?? '');
}

function distributeWordRunText(runs: readonly WordTextRunEdit[], value: string) {
  let offset = 0;
  return Object.freeze(runs.map((run, index: number) => {
    const take = index === runs.length - 1
      ? value.length - offset
      : Math.min(run.text.length, value.length - offset);
    const text = value.slice(offset, offset + Math.max(0, take));
    offset += Math.max(0, take);
    return Object.freeze({ ...run, text });
  }));
}

function paragraphCommandOwnsPackageResources(command: WordDocumentEditCommand) {
  const formats = command.kind === 'word.setParagraphs'
    ? command.paragraphs.map(({ paragraphFormat }) => paragraphFormat)
    : command.kind === 'word.setParagraph' || command.kind === 'word.setParagraphFormat'
      ? [command.paragraphFormat]
      : [];
  return formats.some((format) => format
    && (format.listDefinition !== undefined || format.listType === 'bullet' || format.listType === 'number'));
}

function applyParagraphFormatPatch(current: ParagraphProperties|undefined, patch: import('../wordTypes.js').WordParagraphFormatEdit) {
  const next = structuredClone(current ?? {});
  if (typeof patch.hangingIndent === 'number') delete next.firstLineIndent;
  if (typeof patch.firstLineIndent === 'number') delete next.hangingIndent;
  type Draft = ParagraphProperties & Omit<import('../wordTypes.js').WordParagraphFormatEdit,keyof ParagraphProperties>;
  type Value = Draft[keyof Draft] | import('../wordTypes.js').WordParagraphFormatEdit[keyof import('../wordTypes.js').WordParagraphFormatEdit];
  const changes = new Map<string,Value>(Object.entries(next));
  for (const [key, value] of Object.entries({...patch})) {
    if (value === undefined) continue;
    if (value === null) changes.delete(key);
    else if (key==='tabStops' && patch.tabStops) {
      changes.set(key,structuredClone([...patch.tabStops]).sort((left,right)=>left.position-right.position));
    } else changes.set(key,structuredClone(value));
  }
  return freezeDocxTree(Object.fromEntries(changes));
}

function preserveRevisionRuns(existingRuns: readonly WordRun[], editableRuns: readonly (WordRun | WordTextRunEdit)[]) {
  const buckets = new Map<number,WordRun[]>();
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
  const result: (WordTextRunEdit | WordRun | undefined)[] = [];
  for (let index = 0; index <= editableRuns.length; index += 1) {
    result.push(...(buckets.get(Math.min(index, editableRuns.length)) ?? []));
    if (index < editableRuns.length) result.push(editableRuns[index]);
  }
  for (const [index, runs] of buckets) {
    if (index > editableRuns.length) result.push(...runs);
  }
  return freezeDocxTree(result);
}

function findTable(blocks: readonly DocxBlock[], tableId: string): DocxTable|undefined {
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

function sameWordId(left: string, right: string) {
  return typeof left === 'string' && typeof right === 'string' && left.toLowerCase() === right.toLowerCase();
}

const DIRECT_RUN_FORMAT_KEYS = Object.freeze([
  'bold', 'italic', 'underline', 'underlineStyle', 'underlineColor', 'strike', 'doubleStrike', 'capitalization',
  'outline', 'shadow', 'emboss', 'imprint', 'hidden', 'webHidden', 'noProof',
  'fontFamily', 'eastAsiaFont', 'complexScriptFont', 'language',
  'eastAsiaLanguage', 'bidiLanguage', 'rightToLeft', 'complexScript',
  'eastAsianLayout', 'fontSize', 'complexScriptFontSize', 'kerning',
  'characterSpacing', 'fitWidth','scaling', 'position', 'color', 'highlight', 'highlightName', 'shading', 'border', 'verticalAlign', 'glyphFill', 'glyphOutline', 'glyphShadow','glyphGlow','glyphReflection','glyphDepth',
] as const);

function canonicalRun(run: WordTextRunEdit) {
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

function noChange(ast: WordSessionSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]) });
}
