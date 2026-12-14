import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, relative, resolve } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';

const root=fileURLToPath(new URL('../',import.meta.url));
const families={
  '文字和段落': 'editTextSelection moveText setParagraph setParagraphs insertParagraph deleteParagraph mergeParagraph splitParagraph splitAtSelection joinParagraphs moveParagraphs moveChapter pasteParagraphs sortParagraphs replaceText replaceFoundRanges transformText insertSymbol updateSymbol deleteSymbol setHyperlinkTarget',
  '字符与样式': 'setRunFormat setParagraphFormat createStyle updateStyle deleteStyle setDocumentTheme setPhoneticGuide addDropCap editList applyListEdits',
  '分页与分节': 'insertHardBreak deleteHardBreak insertPageBreak setParagraphColumnBreak insertSectionBreak deleteSectionBreak setSectionLayout setSectionLineNumbers setSectionPageBorders setPageBackground setLastRenderedPageBreaks insertCoverPage',
  '表格结构': 'insertTable insertTableRow deleteTableRow insertTableColumn deleteTableColumn mergeTableCells splitTableCell splitTable reshapeTable reorderTableBand sortTableRows moveTable pasteTable convertTextToTable convertTableToText',
  '表格布局': 'setTableProperties setTableRowProperties setTableCellProperties setTableBorderEdge setTableOuterBorders patchTableCellBorders autoFitTable resizeTable resizeTableColumn distributeTableRows distributeTableColumns positionTable',
  '图像和图形': 'insertImage replaceImage setImageProperties moveImageAnchor shiftImageLayer insertShape insertWordArt updateDrawing deleteDrawing groupShapes ungroupShapes transformGroupMembers',
  '文本框': 'insertTextBox editTextBoxParagraph setTextBoxText setTextBoxDirection linkTextBoxes',
  '图表和图解': 'insertChart updateChart updateDiagram changeDiagramLevel insertDiagramNode refreshDiagramDrawing',
  '公式、墨迹和附件': 'insertMath updateMath deleteMath editMathSlot writeMathLinear insertInk updateInk insertFileAttachment replaceFileAttachment setEmbeddedObjectPreview',
  '常规域和书签': 'insertBookmark renameBookmark deleteBookmark insertField updateField deleteField refreshFields applyFieldEdits selectAutoTextFieldEntry answerFieldPrompt setCustomProperty',
  '目录及引文': 'insertHeadingContents updateHeadingContents writeHeadingContents refreshReferencedContents insertCaption insertCaptionReference writeCaption writeCaptionReference insertIndex markIndexEntry insertBibliography insertCitation updateBibliographySource applyBibliographyStyle setBibliographyStyle',
  '页眉页脚和水印': 'setHeaderFooter deleteHeaderFooter editPageStory setSectionWatermark',
  '脚注与尾注': 'insertNote editNoteRange updateNote deleteNote updateNoteSpecialStory convertEndnoteToFootnote convertFootnoteToEndnote',
  '修订和比较': 'setTrackChanges replaceTextAsRevision resolveRevision resolveRevisions applyComparisonEdits',
  '批注和任务记录': 'anonymizeReviewers addComment updateComment deleteComment replyComment setCommentResolved createCommentTask updateCommentTask undoCommentTaskEvent',
  '控件和保护': 'insertContentControl updateContentControl updateContentControlOptions setContentControlBinding insertRepeatingSectionItem deleteRepeatingSectionItem setDocumentProtection setEditableRange',
  '插入和数据引用': 'insertDocumentContent materializeAltChunk deleteAltChunk refreshDatabaseField writeDatabaseCache refreshLinkedField writeLinkedFieldCache',
  '本地合并': 'setMailMergeSource setMailMergeMappings setMailMergeRecipientIncluded writeMailMergeRecipientRules flattenMailMergeFields',
};
const plans=new Set('applyListEdits applyFieldEdits writeCaption writeCaptionReference writeHeadingContents applyBibliographyStyle writeDatabaseCache writeLinkedFieldCache writeMailMergeRecipientRules flattenMailMergeFields'.split(' ').map(n=>'word.'+n));
const names=Object.entries(families).flatMap(([family,list])=>list.split(' ').map(n=>['word.'+n,family]));
const catalog=new Map(names);
const translations={
  'word.setTypingFormat':'view-only',
  'word.insertLineBreak':'input-to-selection',
  'word.mergeComparison':'compare-to-applyComparisonEdits',
};
function sources(name) {
  const folder=join(root,'packages',name,'src'), entries=new Map();
  for(const path of readdirSync(folder,{recursive:true}).filter(p=>p.endsWith('.ts'))){
    const file=join(folder,path);
    const source=readFileSync(file,'utf8');
    for(const match of source.matchAll(/['"`](word\.[a-zA-Z0-9]+)['"`]/gu)){
      const kind=match[1];
      const positions=entries.get(kind)??[];
      positions.push(relative(root,file)+'#L'+source.slice(0,match.index).split('\n').length);
      entries.set(kind,positions);
    }
  }
  return entries;
}
function verify(engine,web,service){
  assert.equal(catalog.size,names.length,'Duplicate DOCX command');
  assert.deepEqual(new Set(engine.keys()),new Set(catalog.keys()),'Unclassified or retired DOCX operation');
  for(const kind of new Set([...web.keys(),...service.keys()]))
    assert.ok(catalog.has(kind)||Object.hasOwn(translations,kind),'Unclassified UI or tool operation '+kind);
  for(const kind of plans) assert.ok(!web.has(kind),'Internal plan exposed to UI '+kind);
}
test('DOCX-K-047 editor commands, UI translations, service restrictions and internal plans',()=>{
  const engine=sources('growth.document.docx'),web=sources('growth.web'),service=sources('growth.documents');
  verify(engine,web,service);
  assert.throws(()=>verify(new Map([...engine,['word.unclassified',[]]]),web,service),/Unclassified/);
  assert.throws(()=>verify(engine,new Map([...web,['word.unclassified',[]]]),service),/Unclassified/);
  const rows=[...names,...Object.keys(translations).map(kind=>[kind,'界面和服务转换']),
    ['document.batch','原子批处理'],['document.removeDigitalSignatures','签名移除']].map(([kind,family])=>{
    const route=translations[kind]??(plans.has(kind)?'internal':kind==='word.applyComparisonEdits'?'comparison-only':
      kind==='document.batch'?'batch':'command');
    return {kind,family,route,editor:engine.get(kind)??[],ui:web.get(kind)??[],service:service.get(kind)??[]};
  });
  if(process.argv[3]){
    const dest=resolve(process.argv[3]);
    mkdirSync(dest,{recursive:true});
    writeFileSync(join(dest,'commands.json'),JSON.stringify(rows,null,2));
  }
  assert.equal(rows.filter(row=>row.route==='internal').length,plans.size);
  console.log('DOCX command names',catalog.size,'internal plans',plans.size,'UI and comparison translations',Object.keys(translations).length);
});
