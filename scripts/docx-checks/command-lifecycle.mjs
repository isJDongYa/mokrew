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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {test} from 'node:test';
import {unzipSync} from 'fflate';

const checkFiles = documentCheck('docx', 'command-lifecycle');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');

const folder = checkFiles.fixtures;
const output = checkFiles.output;
const hash = data => createHash('sha256').update(data).digest('hex');
// Lexical offsets belong to the input byte stream. The XML writer may use a
// different spelling or length while preserving the same semantic structure.
const semantics = s => JSON.parse(JSON.stringify(s.preview().word,(key,value) => key==='sourceSpan' ? undefined : value));
const partHashes = data => Object.fromEntries(Object.entries(unzipSync(data)).map(([k,v])=>[k,hash(v)]));
const runs = text => [{text}];
const key = n => 'word:para:E000000'+n;
const paragraphId = key(3);
const p = command => ({paragraphId,...command});
const word = command => ({...command,kind:'word.'+command.kind});
const mark = (s) => {
  const {cursor,revision,stateId,dirty} = s.state();
  return {cursor,revision,stateId,dirty};
};
function exercise(number,title,work) {
  test('DOCX native lifecycle '+number+' '+title,()=>{
    const name = readdirSync(folder).find(f=>f.startsWith('docx-'+number+'-') && f.endsWith('.docx'));
    assert.ok(name,number);
    const original = readFileSync(join(folder,name));
    const s = open(name,original);
    const steps = [];
    const apply = (command,check) => {
      const before = s.ast(), base = mark(s);
      const bytes = s.serialize();
      const change = s.apply(word(command),{expectedRevision:base.revision});
      const after = s.ast(), updated = mark(s);
      assert.ok(change.changed,command.kind+' must produce a change');
      assert.equal(updated.revision,base.revision+1);
      assert.equal(updated.cursor,base.cursor+1);
      assert.ok(change.changedParts.length,command.kind);
      check?.(after.word);
      assert.ok(s.undo());
      assert.strictEqual(s.ast(),before);
      const undone=mark(s);
      assert.equal(undone.dirty,base.dirty);
      assert.ok(s.redo());
      assert.strictEqual(s.ast(),after);
      const redone=mark(s);
      assert.equal(redone.revision,base.revision+3);
      const saved=s.save();
      const reopened=open(name,saved);
      const past=partHashes(bytes), next=partHashes(saved);
      const diff=[...new Set([...Object.keys(past),...Object.keys(next)])].filter(path=>past[path]!==next[path]);
      assert.ok(diff.length>0);
      for (const path of diff) assert.ok(change.changedParts.includes(path), 'unreported change '+path);
      assert.deepEqual(semantics(reopened),semantics(s),'semantic re-open '+command.kind);
      assert.deepEqual(reopened.ast().container.relationshipSets,after.container.relationshipSets);
      check?.(reopened.ast().word);
      const full = compileDocxArchive(after,new Map(Object.entries(unzipSync(saved))),'full');
      const recomputed = open(name,full);
      assert.deepEqual(semantics(recomputed),semantics(reopened),'full compile '+command.kind);
      assert.deepEqual(recomputed.ast().container.relationshipSets,reopened.ast().container.relationshipSets);
      assert.deepEqual(reopened.serialize(),saved);
      steps.push({kind:command.kind,base,updated,undone,redone,saved:mark(s),changed:diff,declared:change.changedParts,
        before:hash(bytes),after:hash(saved),full:hash(full)});
      reopened.close();
      recomputed.close();
    };
    work(apply,()=>s.ast().word);
    assert.ok(steps.length);
    const final=s.serialize();
    const next=open(name,final);
    const insertion=word({kind:'insertParagraph',text:'再次核对'});
    next.apply(insertion);
    assert.ok(next.undo());
    assert.deepEqual(next.serialize(),final);
    assert.ok(next.redo());
    assert.ok(open(name,next.save()).ast().word.blocks.some(b=>b.text==='再次核对'));
    assert.deepEqual(original,readFileSync(join(folder,name)));
    const file=join(output,number+'-'+title.replaceAll(' ','-'));
    writeFileSync(file+'.docx',final);
    writeFileSync(file+'.json',JSON.stringify({name,source:hash(original),steps},null,2));
  });
}

exercise('04','paragraphs',(apply,get)=>{
  apply({kind:'setParagraphs', paragraphs:[{paragraphId,runs:runs('Review draft')},{paragraphId:key(4),runs:runs('记录')}]});
  apply(p({kind:'transformText',expected:'Review draft',startOffset:0,endOffset:6,action:'upper'}),
    w=>assert.ok(w.blocks.some(b=>b.text==='REVIEW draft')));
  apply({kind:'replaceText',search:'draft',replacement:'稿件',all:true});
  apply(p({kind:'splitParagraph',beforeRuns:runs('REVIEW '),afterRuns:runs('稿件')}));
  const second=get().blocks.find(b=>b.text==='稿件').id;
  apply({kind:'mergeParagraph',firstParagraphId:paragraphId,secondParagraphId:second,runs:runs('REVIEW 稿件')});
  apply(p({kind:'pasteParagraphs',beforeRuns:runs('REVIEW '),afterRuns:runs('稿件'),
    paragraphs:[{runs:[{text:'再看',italic:true}]},{runs:runs('第二行')}]}));
  apply({kind:'deleteParagraph',paragraphId:get().blocks.find(b=>b.text==='第二行稿件').id});
});
exercise('36','core-properties',apply=>{
  apply({kind:'setCoreProperty',name:'title',value:'Revised gate register'});
  apply({kind:'setCoreProperty',name:'creator',value:'Archive office'});
});
exercise('04','typography',apply=>{
  apply(p({kind:'setPhoneticGuide',startOffset:0,endOffset:2,guide:'pǔ tōng'}));
  apply({kind:'addDropCap',paragraphId:key(4),variant:'drop',lines:2,spacing:3});
});
exercise('04','symbol',apply=>{
  const at={paragraphId,offset:0};
  apply({kind:'insertSymbol',...at,codePoint:0x2605});
  apply({kind:'updateSymbol',...at,codePoint:0x2606});
  apply({kind:'deleteSymbol',...at});
});
exercise('16','hyperlink',apply=>{
  apply({kind:'setHyperlinkTarget',paragraphId:key(4),offset:13,expectedHref:'#CalibrationProcedure',href:'https://example.org/check'});
});
exercise('04','breaks',apply=>{
  apply({kind:'setLastRenderedPageBreaks',breaks:[{paragraphId,offset:2}]});
  apply({kind:'insertPageBreak',afterParagraphId:paragraphId});
  apply({kind:'insertHardBreak',paragraphId:key(4),offset:2,breakType:'page',count:1});
  apply({kind:'deleteHardBreak',paragraphId:key(4),ordinal:0,breakType:'page'});
});
exercise('04','bookmark and field',(apply,get)=>{
  apply({kind:'insertBookmark',name:'Walkthrough',startParagraphId:paragraphId,endParagraphId:paragraphId,startOffset:1,endOffset:3});
  const bookmarkId=get().bookmarks.find(b=>b.name==='Walkthrough').id;
  apply({kind:'renameBookmark',bookmarkId,name:'Confirmed'});
  apply({kind:'deleteBookmark',bookmarkId});
  apply({kind:'insertField',paragraphId,offset:1,representation:'simple',instruction:'DATE',result:'today'});
  apply({kind:'deleteField',fieldId:get().fields.find(f=>f.instruction.trim()==='DATE').id});
});
exercise('04','table',(apply,get)=>{
  apply({kind:'insertTable',afterParagraphId:paragraphId,rows:3,columns:3});
  const table=()=>get().blocks.find(b=>b.type==='table');
  const edit=cmd=>apply({...cmd,tableId:table().id});
  const first=()=>table().rows[0].cells[0].id;
  const border={style:'single',size:1.5,color:'#755131'};
  edit({kind:'setTableBorderEdge',edge:'left',border});
  edit({kind:'patchTableCellBorders',cellId:first(),borders:{top:border}});
  edit({kind:'resizeTableColumn',column:0,delta:9,measuredColumns:[60,70,80]});
  edit({kind:'resizeTable',measuredColumns:[70,60,80],measuredRows:table().rows.map(r=>({rowId:r.id,height:22})),widthScale:1.25,heightScale:1.5});
  edit({kind:'positionTable',position:{horizontal:'page',vertical:'page',x:72,y:100,left:3,right:3,top:4,bottom:4}});
  edit({kind:'positionTable',position:null});
  edit({kind:'moveTable',paragraphId:key(1),position:'after'});
});
exercise('04','bands',(apply,get)=>{
  apply({kind:'insertTable',afterParagraphId:paragraphId,rows:3,columns:3});
  const table=()=>get().blocks.find(b=>b.type==='table');
  const edit=cmd=>apply({...cmd,tableId:table().id});
  apply({kind:'setParagraph',paragraphId:table().rows[0].cells[0].blocks[0].id,runs:runs('移动')});
  edit({kind:'reorderTableBand',axis:'row',fromId:table().rows[0].id,toId:table().rows[1].id,position:'after'});
  edit({kind:'reshapeTable',action:'transpose',cellId:table().rows[0].cells[0].id});
});
exercise('04','box',(apply,get)=>{
  apply({kind:'insertTextBox',name:'Review',text:'待核',width:136,height:55,afterParagraphId:paragraphId});
  const drawingId=get().blocks.find(b=>b.drawingKind==='text-box').drawingId;
  apply({kind:'editTextBoxParagraph',drawingId,paragraphIndex:0,startOffset:2,endOffset:2,text:'准'});
  apply({kind:'setTextBoxDirection',drawingId,direction:'eaVert'});
});
exercise('34','math',(apply,get)=>{
  const mathId=get().blocks.flatMap(b=>b.runs??[]).find(r=>r.math).math.id;
  apply({kind:'updateMath',mathId,expression:{kind:'fraction',numerator:'n+2',denominator:'d-1'}});
  apply({kind:'deleteMath',mathId});
});
exercise('04','chapter',apply=>{
  apply({kind:'moveChapter',sourceHeadingId:key('B'),targetHeadingId:key(2),position:'before'});
});
exercise('04','revision',apply=>{
  apply(p({kind:'replaceTextAsRevision',startOffset:0,endOffset:2,expected:'普通',text:'常规',
    revisionAuthor:'Local editor',revisionDate:'2026-12-13T02:00:00.000Z'}));
});
exercise('04','watermark',apply=>{
  apply({kind:'setSectionWatermark',watermark:'text',text:'校对',color:'#708090',rotation:-35,opacity:28});
});
exercise('04','notes',(apply,get)=>{
  apply({kind:'insertNote',paragraphId,offset:2,noteType:'endnote',text:'确认'});
  const noteId=get().endnotes[0].id;
  apply({kind:'editNoteRange',noteId,noteType:'endnote',paragraph:0,startOffset:1,endOffset:1,text:'已'});
  apply({kind:'convertEndnoteToFootnote',noteId});
});
exercise('82','VML',apply=>{
  apply({kind:'updateDrawing',drawingId:'square-marker',name:'West gate',fillColor:'#476865'});
});
exercise('97','group',(apply,get)=>{
  apply({kind:'groupShapes',drawingIds:['970','971']});
  const drawingId=get().blocks.find(block=>block.drawingKind==='shape-group').drawingId;
  apply({kind:'ungroupShapes',drawingId});
});
for (const kind of ['materializeAltChunk','deleteAltChunk']) exercise('39',kind,(apply,get)=>{
  const chunk=get().blocks.find(b=>b.type==='alt-chunk');
  assert.ok(chunk.materializable);
  apply({kind,altChunkId:chunk.id},w=>assert.ok(!w.blocks.some(b=>b.type==='alt-chunk')));
});
