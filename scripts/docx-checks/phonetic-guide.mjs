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
const checkFiles = documentCheck('docx', 'phonetic-guide');
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const root=checkFiles.fixtures;
const file='docx-04-multilingual-formatting.docx';
const base=readFileSync(join(root,file));
const id='word:para:E0000001';
const command={kind:'word.setPhoneticGuide',paragraphId:id,startOffset:0,endOffset:2};
const read=session=>{
  const {nodeRef,...item}=session.read({scope:'paragraph',id,explainFormat:true}).word;
  return item;
};
test('bare and annotated ranges use base offsets and preserve styled base runs',()=>{
  const s=open(file,base);
  s.apply({kind:'word.setRunFormat',paragraphId:id,startOffset:0,endOffset:1,format:{bold:true,color:'#6F0022'}});
  const before=read(s);
  s.apply({...command,guide:'duì zhāo',fontSize:8.5,baseFontSize:14,alignment:'left',raise:1.5});
  const first=read(s);
  assert.equal(first.text,before.text);
  assert.equal(first.runs[0].ruby.annotation,'duì zhāo');
  s.apply({...command,guide:'duì zhào',alignment:'distributeLetter',fontSize:9});
  const edited=read(s);
  assert.deepEqual(edited.runs[0].ruby,{annotation:'duì zhào',alignment:'distributeLetter',fontSize:9,
    raise:1.5,baseFontSize:14,language:'zh-CN'});
  const bytes=s.save();
  const main={path:'word/document.xml',contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
  const validation=validateOoxmlSchema(new Map(Object.entries(unzipSync(bytes))),[main],'transitional');
  assert.equal(validation.checkedParts,1);assert.deepEqual(validation.issues,[]);
  const reopened=open(file,bytes);assert.deepEqual(read(reopened),edited);
  for(const patch of [{startOffset:1,remove:true},{endOffset:3,guide:'新读音'},{guide:''},{guide:'a',remove:true},{guide:'a',alignment:'xyz'}]){
    assert.throws(()=>reopened.apply({...command,...patch}));
    assert.deepEqual(read(reopened),edited);
  }
  reopened.apply({...command,remove:true});
  const plain=read(reopened);
  assert.equal(plain.text,before.text);
  assert.ok(plain.runs[0].bold);assert.equal(plain.runs[0].color,before.runs[0].color);
  assert.equal(plain.runs[1].color,before.runs[1].color);
  assert.ok(!plain.runs.some(r=>r.ruby));
  assert.ok(reopened.undo());assert.deepEqual(read(reopened),edited);
  assert.ok(reopened.redo());assert.deepEqual(read(reopened),plain);
  reopened.close();s.close();assert.deepEqual(readFileSync(join(root,file)),base);
});
test('adjacent readings remain independent of one another',()=>{
  const s=open(file,base);
  const second={...command,startOffset:2,endOffset:4};
  s.apply({...command,guide:'duì zhào'});
  s.apply({...second,guide:'hùn pái'});
  assert.deepEqual(read(s).runs.slice(0,2).map(r=>r.ruby.annotation),['duì zhào','hùn pái']);
  s.apply({...second,remove:true});
  assert.deepEqual(read(s).runs.filter(r=>r.ruby).map(r=>r.text),['对照']);
  assert.throws(()=>s.apply({...second,remove:true}));s.close();
});
test('UI-N207 per-character reading edits one base without affecting its two neighbours',()=>{
  const name='docx-01-operations-handbook.docx';
  const s=open(name,readFileSync(join(root,name)));
  const id=s.read({scope:'body',limit:1}).word.items[0].id;
  const get=session=>{const {nodeRef,...p}=session.read({scope:'paragraph',id}).word;assert.ok(nodeRef);return p};
  const details=session=>get(session).runs.filter(r=>r.ruby).map(r=>[r.text,r.ruby.annotation]);
  const original=get(s);
  const commands=['guān','cē','zhàn'].map((guide,i)=>({...command,paragraphId:id,guide,
    startOffset:2+i,endOffset:3+i,baseFontSize:26,alignment:'distributeSpace',fontSize:10}));
  s.apply({kind:'document.batch',commands});
  const readings=[['观','guān'],['测','cē'],['站','zhàn']];
  assert.deepEqual(details(s),readings);
  s.undo();assert.deepEqual(get(s),original);s.redo();
  s.apply({...commands[1],guide:'cè'});
  readings[1][1]='cè';
  assert.deepEqual(details(s),readings);
  const reopened=open(name,s.save());
  assert.deepEqual(details(reopened),readings);
  assert.equal(get(reopened).text,original.text);
  reopened.close();s.close();
});
