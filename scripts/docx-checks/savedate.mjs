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
const checkFiles = documentCheck('docx', 'savedate');
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync} from 'node:fs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {fieldsFixtures} from '../docx-field-cases.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const [name]=fieldsFixtures;
const bytes=readFileSync(join(checkFiles.fixtures,name));
const prior='2026-11-28T16:05:00Z';
const at=n=>'2026-12-20T14:'+n+':52.800Z';
const value=n=>at(n).slice(0,16).replace('T',' ');
const dates=s=>[s.ast().container.properties.core.modified,s.ast().word.fields.find(f=>f.instruction.startsWith('SAVEDATE')).result];
function fresh(input=bytes){
  let minute=10;
  const session=open(name,input,{clock:{now:()=>new Date(at(minute))}});
  return {session,advance(){minute+=1}};
}
const type=(s,mark)=>s.apply({kind:'word.editTextSelection',paragraphId:s.ast().word.blocks[0].id,startOffset:1,endOffset:1,text:mark});
const checkFile=(file,expected)=>{
  const cold=open(name,file);
  try{assert.deepEqual(dates(cold),expected)}finally{cold.close()}
};
test('Only the matching successful publication changes the last confirmed save time',()=>{
  const {session:s,advance}=fresh();
  try{
    type(s,'s');
    const before=s.ast(),draft=s.serialize();
    const failed=s.serializeForSave(),first=s.outputReceipt(failed);
    assert.equal(s.ast(),before);assert.equal(s.state().dirty,true);assert.deepEqual(s.serialize(),draft);
    assert.deepEqual(dates(s),[prior,'Pending']);checkFile(failed,[at(10),value(10)]);
    advance();
    const saved=s.serializeForSave();
    assert.deepEqual(dates(s),[prior,'Pending']);
    s.acceptSaved(s.outputReceipt(saved));assert.deepEqual(dates(s),[at(11),value(11)]);
    assert.equal(s.state().dirty,false);assert.equal(s.state().cursor,1);
    s.acceptSaved(first);assert.deepEqual(dates(s),[at(11),value(11)]);
    assert.deepEqual(s.serialize(),saved);
    s.undo();assert.equal(dates(s)[0],at(11));assert.equal(s.state().dirty,true);
    s.redo();assert.deepEqual(dates(s),[at(11),value(11)]);assert.equal(s.state().dirty,false);
    checkFile(s.serialize(),[at(11),value(11)]);
  }finally{s.close()}
});

test('Edits during a pending save remain dirty and are not lost when it succeeds',()=>{
  const {session:s,advance}=fresh();
  try{
    type(s,'a');const bytes=s.serializeForSave(),published=s.outputReceipt(bytes);
    type(s,'b');const later=s.ast().word.blocks[0].text;
    s.acceptSaved(published);
    assert.equal(s.ast().word.blocks[0].text,later);assert.equal(s.state().dirty,true);
    assert.equal(dates(s)[0],at(10));assert.equal(s.state().cursor,2);
    s.undo();assert.equal(s.state().dirty,false);assert.deepEqual(dates(s),[at(10),value(10)]);
    s.redo();assert.equal(s.ast().word.blocks[0].text,later);
    advance();
    const saveAs=s.serializeForSave();s.acceptSaved(s.outputReceipt(saveAs));
    assert.deepEqual(dates(s),[at(11),value(11)]);
    checkFile(bytes,[at(10),value(10)]);checkFile(saveAs,[at(11),value(11)]);
  }finally{s.close()}
});

test('Missing metadata is added through the package AST without changing a locked field',()=>{
  const pkg=unzipSync(bytes),doc='word/document.xml',core='docProps/core.xml';
  pkg[doc]=strToU8(strFromU8(pkg[doc]).replace('<w:fldSimple w:instr="SAVEDATE','<w:fldSimple w:fldLock="1" w:instr="SAVEDATE'));
  pkg[core]=strToU8(strFromU8(pkg[core]).replace(/<dcterms:modified[^>]*>[^<]*<\/dcterms:modified>/u,''));
  const {session:s}=fresh(zipSync(pkg));
  try{
    assert.deepEqual(dates(s),[undefined,'Pending']);
    assert.throws(()=>s.apply({kind:'word.setCoreProperty',name:'modified',value:at(22)}));
    const cancelled=new AbortController();cancelled.abort();
    assert.throws(()=>s.serializeForSave(undefined,cancelled.signal),{name:'AbortError'});
    const saved=s.serializeForSave();s.acceptSaved(s.outputReceipt(saved));
    assert.deepEqual(dates(s),[at(10),'Pending']);
    checkFile(saved,[at(10),'Pending']);
  }finally{s.close()}
});

test('A preview built before publication cannot roll back the confirmed field cache',()=>{
  const {session:s}=fresh();
  try {
    type(s,'a');
    const pending=s.serializeForSave();
    const plan=s.plan({kind:'word.editTextSelection',paragraphId:s.ast().word.blocks[0].id,startOffset:0,endOffset:0,text:'X'});
    const text=s.ast().word.blocks[0].text;
    assert.equal(plan.ast().word.blocks[0].text,'X'+text);
    s.acceptSaved(s.outputReceipt(pending));
    assert.throws(()=>plan.confirm(),{code:'docx-preview-closed'});
    assert.deepEqual(dates(s),[at(10),value(10)]);
    assert.equal(s.ast().word.blocks[0].text,text);
    assert.equal(s.state().dirty,false);
  }finally{s.close()}
});
