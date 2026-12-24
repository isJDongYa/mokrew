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
const checkFiles = documentCheck('docx', 'enclosed-characters');
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const name='docx-04-multilingual-formatting.docx';
const path=join(checkFiles.fixtures,name);
const bytes=readFileSync(path),id='word:para:E0000001';
const read=s=>s.read({scope:'paragraph',id,explainFormat:true}).word;

for(const symbol of ['○','□','△','◇'])test('enclosed character '+symbol+' has its own point size',()=>{
  const s=open(name,bytes),base=read(s);
  const command={kind:'word.transformText',action:'enclose',symbol,expected:base.text,paragraphId:id,startOffset:0,endOffset:1,fontSize:17.5};
  for(const change of [{symbol:'－'},{fontSize:0},{fontSize:1639},{endOffset:3},{expected:base.text+'!'}]){
    assert.throws(()=>s.apply({...command,...change}));
    assert.deepEqual(read(s).runs,base.runs);
  }
  s.apply(command);
  const checked=read(s);
  assert.equal(checked.runs[0].fontSize,17.5);
  assert.ok(checked.runs[0].fieldId);
  assert.equal(checked.runs[1].fontSize,base.runs[0].fontSize);
  const saved=s.save();
  const main={path:'word/document.xml',contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
  const validation=validateOoxmlSchema(new Map(Object.entries(unzipSync(saved))),[main],'transitional');
  assert.equal(validation.checkedParts,1);assert.deepEqual(validation.issues,[]);
  const cold=open(name,saved);
  assert.deepEqual(read(cold).runs,checked.runs);
  cold.apply({...command,action:'uncover'});
  assert.equal(read(cold).text,base.text);
  assert.ok(!read(cold).runs[0].fieldId);
  assert.equal(read(cold).runs[0].fontSize,17.5);
  assert.ok(cold.undo());assert.deepEqual(read(cold).runs,checked.runs);
  assert.ok(cold.redo());assert.ok(!read(cold).runs[0].fieldId);
  cold.close();s.close();assert.deepEqual(readFileSync(path),bytes);
});

test('styled halves share a layout id but adjacent two-line ranges remain distinct',()=>{
  const s=open(name,bytes);
  const set=(from,to,format)=>s.apply({kind:'word.setRunFormat',paragraphId:id,startOffset:from,endOffset:to,format});
  const baseline=read(s);
  set(0,1,{bold:true,fontSize:13});
  const combine={combine:true,combineBrackets:'curly'};
  set(0,3,{eastAsianLayout:combine});
  set(3,5,{eastAsianLayout:combine});
  const result=read(s);
  assert.equal(result.text,baseline.text);
  const [first,second,third]=result.runs;
  assert.equal(first.fontSize,13);assert.ok(first.bold);
  assert.equal(first.eastAsianLayout.id,second.eastAsianLayout.id);
  assert.notEqual(first.eastAsianLayout.id,third.eastAsianLayout.id);
  assert.equal(third.startOffset,3);
  const cold=open(name,s.save());assert.deepEqual(read(cold).runs,result.runs);cold.close();
  for(const value of [1.1,Number.MAX_SAFE_INTEGER+1,'5']){
    assert.throws(()=>set(0,3,{eastAsianLayout:{...combine,id:value}}));
    assert.deepEqual(read(s).runs,result.runs);
  }
  for(const value of [-1552701694,0,256,65538]){
    set(0,3,{eastAsianLayout:{...combine,id:value}});
    const reopened=open(name,s.save());
    assert.deepEqual(read(reopened).runs.slice(0,2).map(r=>r.eastAsianLayout.id),[value,value]);
    reopened.close();
  }
  s.close();assert.deepEqual(readFileSync(path),bytes);
});
