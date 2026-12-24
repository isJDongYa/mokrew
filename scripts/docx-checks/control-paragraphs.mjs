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
const checkFiles = documentCheck('docx', 'control-paragraphs');
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const file='docx-01-operations-handbook.docx';
const dir=checkFiles.root;
const source=readFileSync(join(dir,'__echoink_document_fixtures__','docx',file));
const body=s=>s.read({scope:'body',limit:100}).word.items;
const controls=s=>s.read({scope:'controls',limit:100}).word.items;
const para=(s,id)=>s.read({scope:'paragraph',id}).word;
const command={kind:'word.insertContentControl',controlType:'rich-text',value:'',title:'Gate notes',
  firstParagraphId:'word:para:E0000004',lastParagraphId:'word:para:E0000005'};
const edit=(s,range)=>s.apply({kind:'word.updateContentControl',contentControlId:controls(s)[0].id,range});
function reject(s,op){
  const before=body(s),list=controls(s);
  assert.throws(op);assert.deepEqual(body(s),before);assert.deepEqual(controls(s),list);
}

test('A rich control wraps existing body paragraphs and uses whole-story offsets across edits',()=>{
  const s=open(file,source),first=para(s,command.firstParagraphId),last=para(s,command.lastParagraphId);
  const original=body(s);
  s.apply(command);
  const [owner]=controls(s);assert.equal(owner.level,'block');assert.equal(owner.text,first.text+'\n'+last.text);
  assert.ok(s.undo());assert.deepEqual(body(s),original);assert.ok(s.redo());
  const base=first.text.length+1;
  const offset=last.text.indexOf('读数');assert.ok(offset>0);
  edit(s,{startOffset:base+offset,endOffset:base+offset+2,formatOnly:true,format:{color:'#C00000'}});
  const at=last.text.indexOf('整点'),newParagraphId='word:para:7D00C141';
  edit(s,{startOffset:base+at,endOffset:base+at,newParagraphId});
  const expected=[first.text,last.text.slice(0,at),last.text.slice(at)];
  const check=doc=>{
    const group=body(doc).filter(b=>b.parentContentControlId===owner.id);
    assert.deepEqual(group.map(b=>b.id),[command.firstParagraphId,command.lastParagraphId,newParagraphId]);
    assert.deepEqual(group.map(b=>para(doc,b.id).text),expected);
    assert.equal(controls(doc)[0].text,expected.join('\n'));
    assert.deepEqual(para(doc,group[0].id).runs,first.runs);
    assert.deepEqual(para(doc,group[1].id).runs.filter(r=>r.color==='#C00000').map(r=>r.text),['读数']);
  };
  check(s);assert.ok(s.undo());assert.equal(controls(s)[0].text,owner.text);assert.ok(s.redo());
  const cold=open(file,s.save());check(cold);cold.close();s.close();
});

test('Crossing a table or another control, reusing a paragraph ID and malformed text ranges are atomic refusals',()=>{
  const s=open(file,source),table=body(s).find(b=>b.type==='table');
  for(const patch of [{lastParagraphId:table.id},{lastParagraphId:undefined},{lastParagraphId:'word:para:E0000001'},
    {afterParagraphId:command.firstParagraphId},{value:'unexpected'},{controlType:'text'},{multiline:true}])
    reject(s,()=>s.apply({...command,...patch}));
  s.apply(command);reject(s,()=>s.apply(command));
  const end=para(s,command.firstParagraphId).text.length;
  for(const range of [{startOffset:end,endOffset:end+2,text:'break'},{startOffset:end,endOffset:end,newParagraphId:command.lastParagraphId},
    {startOffset:2,endOffset:2,newParagraphId:'word:para:7D00C143',text:'unexpected'}])
    reject(s,()=>edit(s,range));
  assert.ok(s.undo());assert.deepEqual(controls(s),[]);s.close();
});

for(const multiline of [false,true])test('Plain text control preserves its multiLine mode and prompt '+multiline,()=>{
  const s=open(file,source),prompt='Enter text';
  s.apply({kind:'word.insertContentControl',controlType:'text',afterParagraphId:command.firstParagraphId,
    title:'Observation',value:'',emptyPrompt:prompt,multiline});
  const [owner]=controls(s);assert.ok(owner.showingPlaceholder);
  if(!multiline)reject(s,()=>edit(s,{startOffset:0,endOffset:prompt.length,text:'invalid\nvalue'}));
  const text=multiline?'north\ngate':'north gate';
  edit(s,{startOffset:0,endOffset:prompt.length,text});assert.equal(controls(s)[0].text,text);
  const bytes=s.save();assert.equal(/<w:text [^>]*w:multiLine="1"/u.test(strFromU8(unzipSync(bytes)['word/document.xml'])),multiline);
  const cold=open(file,bytes);assert.equal(controls(cold)[0].text,text);
  edit(cold,{startOffset:0,endOffset:text.length,text:''});
  assert.equal(controls(cold)[0].text,prompt);assert.ok(controls(cold)[0].showingPlaceholder);cold.close();s.close();
});
