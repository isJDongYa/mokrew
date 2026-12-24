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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, relative, resolve, sep } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
const { supportsDocxPartEdit } = await installed('growth.document.docx/dist/engine/docxRuntime/editor/transaction.js');

const root=fileURLToPath(new URL('../',import.meta.url));
const families={
  '文字和段落': 'editTextSelection moveText setParagraph setParagraphs insertParagraph deleteParagraph mergeParagraph splitParagraph splitAtSelection joinParagraphs moveParagraphs moveChapter pasteParagraphs sortParagraphs replaceText replaceFoundRanges transformText insertSymbol updateSymbol deleteSymbol setHyperlinkTarget',
  '字符与样式': 'setRunFormat setParagraphFormat createStyle updateStyle deleteStyle setDocumentTheme setPhoneticGuide addDropCap editList applyListEdits',
  '分页与分节': 'insertHardBreak deleteHardBreak insertPageBreak setParagraphColumnBreak insertSectionBreak deleteSectionBreak deleteSection setSectionLayout setSectionLineNumbers setSectionPageBorders setPageBackground setLastRenderedPageBreaks insertCoverPage extractPages appendPages',
  '表格结构': 'insertTable insertTableRow deleteTableRow insertTableColumn deleteTableColumn deleteLastTableBand deleteTable mergeTableCells splitTableCell splitTable reshapeTable reorderTableBand sortTableRows moveTable pasteTable convertTextToTable convertTableToText',
  '表格布局': 'setTableProperties setTableRowProperties setTableCellProperties setTableBorderEdge setTableOuterBorders patchTableCellBorders autoFitTable resizeTable resizeTableColumn distributeTableRows distributeTableColumns positionTable',
  '图像和图形': 'insertImage replaceImage setImageProperties moveImageAnchor shiftImageLayer insertShape insertCanvas insertWordArt updateDrawing deleteDrawing groupShapes ungroupShapes transformGroupMembers',
  '文本框': 'insertTextBox editTextBoxParagraph setTextBoxText setTextBoxDirection linkTextBoxes',
  '图表和图解': 'insertChart updateChart updateDiagram changeDiagramLevel insertDiagramNode deleteDiagramNode refreshDiagramDrawing insertDiagram editLocalDiagram',
  '公式、墨迹和附件': 'insertMath updateMath deleteMath editMathSlot writeMathLinear moveMath setMathFont toggleMathNumber insertInk updateInk insertFileAttachment replaceFileAttachment setEmbeddedObjectPreview',
  '常规域和书签': 'insertBookmark renameBookmark deleteBookmark insertField updateField deleteField refreshFields applyFieldEdits selectAutoTextFieldEntry answerFieldPrompt fillLegacyFormField setCustomProperty setCoreProperty',
  '目录及引文': 'insertHeadingContents updateHeadingContents writeHeadingContents refreshReferencedContents insertCaption insertCaptionReference writeCaption writeCaptionReference insertIndex markIndexEntry insertBibliography insertCitation updateBibliographySource applyBibliographyStyle setBibliographyStyle',
  '页眉页脚和水印': 'setHeaderFooter deleteHeaderFooter editPageStory setSectionWatermark',
  '脚注与尾注': 'insertNote editNoteRange updateNote deleteNote updateNoteSpecialStory convertEndnoteToFootnote convertFootnoteToEndnote',
  '修订和比较': 'setTrackChanges replaceTextAsRevision resolveRevision resolveRevisions applyComparisonEdits',
  '批注和任务记录': 'anonymizeReviewers addComment updateComment deleteComment replyComment setCommentResolved createCommentTask updateCommentTask undoCommentTaskEvent',
  '控件和保护': 'insertContentControl removeContentControl updateContentControl updateContentControlOptions setContentControlBinding insertRepeatingSectionItem deleteRepeatingSectionItem setDocumentProtection setEditableRange',
  '插入和数据引用': 'insertDocumentContent materializeAltChunk deleteAltChunk refreshDatabaseField writeDatabaseCache refreshLinkedField writeLinkedFieldCache',
  '本地合并': 'setGreetingFallback setMailMergeSource setMailMergeMappings setMailMergeRecipientIncluded writeMailMergeRecipientRules flattenMailMergeFields',
};
const plans=new Set('applyListEdits applyFieldEdits writeCaption writeCaptionReference writeHeadingContents applyBibliographyStyle writeDatabaseCache writeLinkedFieldCache writeMailMergeRecipientRules flattenMailMergeFields extractPages appendPages'.split(' ').map(n=>'word.'+n));
const names=Object.entries(families).flatMap(([family,list])=>list.split(' ').map(n=>['word.'+n,family]));
const catalog=new Map(names);
const translations={
  'word.setTypingFormat':'view-only',
  'word.insertLineBreak':'input-to-selection',
  'word.mergeComparison':'compare-to-applyComparisonEdits',
};
// The native writer also accepts internal plans. Its support check is not
// the list of commands an editor or a document_edit caller can submit.
const prepared = new Set([
  'editList', 'refreshFields', 'selectAutoTextFieldEntry', 'answerFieldPrompt',
  'insertHeadingContents', 'updateHeadingContents', 'refreshReferencedContents',
  'insertCaption', 'insertCaptionReference', 'insertIndex', 'markIndexEntry',
  'insertBibliography', 'insertCitation', 'updateBibliographySource', 'setBibliographyStyle',
  'refreshDatabaseField', 'refreshLinkedField', 'setMailMergeRecipientIncluded', 'fillLegacyFormField', 'setGreetingFallback',
].map(kind=>'word.'+kind));
const requirements = {
  'word.insertCanvas': 'Editable body insertion point, tracking and protection off',
  'word.insertDiagram': 'Editable body insertion point, 2–18 valid nodes, supported layout, tracking and protection off',
  'word.editLocalDiagram': 'Existing local drawing ID and matching layout, 2–18 valid nodes, tracking and protection off',
  'word.deleteTable': 'Standalone body table with matching row and cell, no nested objects, fields, crossing ranges, tracking or protection',
  'word.deleteLastTableBand': 'Standalone body table, only row or column, matching row and cell, no nested objects, fields, crossing ranges, tracking or protection',
  'word.deleteSection': 'Existing non-first section without protected content or crossing ranges, tracking and protection off',
  'word.moveMath': 'Editable body equation and destination paragraph outside content controls, tracking and protection off',
  'word.setMathFont': 'Existing paragraph and equation ordinal with tracking and protection off',
  'word.toggleMathNumber': 'Standalone body equation outside content controls with tracking and protection off',
  'word.setTypingFormat': 'Collapsed selection at the current insertion point',
  'word.insertLineBreak': 'Current insertion point matches the paragraph and offset',
  'word.mergeComparison': 'Approved differences from a current comparison',
  'word.applyComparisonEdits': 'Only the plan produced by the comparison service',
  'document.batch': 'Validate every enclosed command before committing the batch',
  'document.removeDigitalSignatures': 'Explicit signature removal',
};
function access(kind,route) {
  const caller = {
    'view-only':'view', 'input-to-selection':'view', 'comparison-only':'comparison-service',
    internal:'engine', 'compare-to-applyComparisonEdits':'document-service',
  }[route] ?? 'document-command';
  const execution = supportsDocxPartEdit({kind}) ? 'native' : prepared.has(kind) ? 'planner' : route;
  const prerequisite = requirements[kind] ?? (plans.has(kind)
    ? 'Generated by its parent operation only' : 'Authorized current revision and command-specific validation');
  return {caller,execution,prerequisite};
}
function sources(directories, skipDirectory) {
  const entries=new Map();
  for (const directory of directories) {
    const folder=join(root,'packages',directory);
    for(const path of readdirSync(folder,{recursive:true}).filter(p=>p.endsWith('.ts'))){
      const file=join(folder,path);
      if (skipDirectory && file.startsWith(join(root, 'packages', skipDirectory) + sep)) continue;
      const source=readFileSync(file,'utf8');
      for(const match of source.matchAll(/['"`](word\.[a-zA-Z0-9]+)['"`]/gu)){
        const kind=match[1];
        const positions=entries.get(kind)??[];
        positions.push(relative(root,file)+'#L'+source.slice(0,match.index).split('\n').length);
        entries.set(kind,positions);
      }
    }
  }
  return entries;
}
function verify(engine,web,service){
  assert.equal(catalog.size,names.length,'Duplicate DOCX command');
  assert.deepEqual(new Set(engine.keys()),new Set(catalog.keys()),'Unclassified or retired DOCX operation');
  for(const kind of new Set([...web.keys(),...service.keys()]))
    assert.ok(catalog.has(kind)||Object.hasOwn(translations,kind),'Unclassified UI or tool operation '+kind);
  for(const kind of plans) {
    assert.ok(catalog.has(kind),'Unknown internal plan '+kind);
    assert.ok(!web.has(kind) && !service.has(kind),'Internal plan exposed to UI or service '+kind);
  }
  for(const kind of prepared) assert.ok(catalog.has(kind),'Unknown planner command '+kind);
  for(const kind of catalog.keys()) {
    assert.equal(supportsDocxPartEdit({kind}),!prepared.has(kind),'Unexpected execution path '+kind);
  }
  for(const kind of Object.keys(translations)) {
    assert.ok(web.has(kind) && !engine.has(kind),'Missing translation or unexpected writer '+kind);
    assert.equal(service.has(kind),kind==='word.mergeComparison','Unexpected service translation '+kind);
  }
  assert.ok(!web.has('word.applyComparisonEdits') && service.has('word.applyComparisonEdits'));
  for(const kind of Object.keys(requirements).filter(k=>catalog.has(k) && k!=='word.applyComparisonEdits')) {
    assert.ok(web.has(kind) && supportsDocxPartEdit({kind}), 'Missing UI or native writer '+kind);
  }
}
test('DOCX-K-047 editor commands, UI translations, service restrictions and internal plans',()=>{
  const engine=sources(['growth.document.docx/src/engine']);
  const workbench = 'growth.documents/src/ui';
  const web=sources(['growth.web/src/ui','document/src/ui','growth.document.docx/src/ui',workbench]);
  const service=sources(['growth.documents/src'],workbench);
  verify(engine,web,service);
  assert.throws(()=>verify(engine,web,new Map([...service,['word.setTypingFormat',[]]])),/Unexpected service translation/);
  assert.throws(()=>verify(new Map([...engine,['word.unclassified',[]]]),web,service),/Unclassified/);
  assert.throws(()=>verify(engine,new Map([...web,['word.unclassified',[]]]),service),/Unclassified/);
  assert.throws(()=>verify(engine,web,new Map([...service,['word.applyFieldEdits',[]]])),/Internal plan/);
  for (const kind of ['word.extractPages','word.appendPages']) {
    assert.throws(()=>verify(engine,new Map([...web,[kind,[]]]),service),/Internal plan/);
    assert.throws(()=>verify(engine,web,new Map([...service,[kind,[]]])),/Internal plan/);
  }
  const rows=[...names,...Object.keys(translations).map(kind=>[kind,'界面和服务转换']),
    ['document.batch','原子批处理'],['document.removeDigitalSignatures','签名移除']].map(([kind,family])=>{
    const route=translations[kind]??(plans.has(kind)?'internal':kind==='word.applyComparisonEdits'?'comparison-only':
      kind==='document.batch'?'batch':'command');
    return {kind,family,route,...access(kind,route),editor:engine.get(kind)??[],ui:web.get(kind)??[],service:service.get(kind)??[]};
  });
  if(process.argv[3]){
    const dest=resolve(process.argv[3]);
    mkdirSync(dest,{recursive:true});
    writeFileSync(join(dest,'commands.json'),JSON.stringify(rows,null,2));
  }
  assert.equal(rows.filter(row=>row.route==='internal').length,plans.size);
  console.log('DOCX command names',catalog.size,'internal plans',plans.size,'UI and comparison translations',Object.keys(translations).length);
});
