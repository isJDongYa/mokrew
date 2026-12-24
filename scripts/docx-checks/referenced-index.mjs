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
const checkFiles = documentCheck('docx', 'referenced-index');
import assert from 'node:assert/strict';
import { channel } from 'node:diagnostics_channel';
import { readFileSync, writeFileSync } from 'node:fs';
import { join} from 'node:path';
import { test } from 'node:test';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readWordLinkedField } = await installed('growth.document.docx/dist/engine/docxRuntime/wordLinkedFields.js');
import { main, sha } from '../docx-edition-inputs.mjs';
import { clearance, externalContents } from '../docx-linked-field-cases.mjs';
import { databaseFixtures, expectedRows } from '../docx-database-cases.mjs';
import { master, appendix, relative, indexPair, instruction, change, result } from '../docx-referenced-index.mjs';

const dir=checkFiles.fixtures;
const read=name=>readFileSync(join(dir,name));
const out=checkFiles.output;

const original=read(master),source=read(appendix);
const {target,donor}=indexPair(original,source);
const field=(doc,code)=>doc.ast().word.fields.find(f=>f.instruction.split(/\s/u)[0]===code);
const request=bytes=>({sourceName:appendix,sourceAddress:'./parts/./'+appendix,sourceSha256:sha(bytes),base64:bytes.toString('base64')});
function labels(word,donor){
  let number=1;
  const paragraphs={};
  for(const block of word.blocks.filter(b=>b.type==='paragraph')){
    if(donor&&block.text==='Valve inspection checkpoints')number=2;
    paragraphs[block.id]={physical:number,section:1,label:String(donor?40+number:number)};
  }
  return {paragraphs};
}
function linked(doc,code,bytes){
  const before=doc.ast(),rd=field(doc,'RD');
  assert.equal(rd.instruction,instruction);
  assert.equal(rd.result,'');
  const selected={...request(bytes),fieldId:rd.id,expectedInstruction:instruction};
  const preview=doc.previewReferencedWord(selected).word;
  assert.equal(preview.pageLayout.pageNumberStart,41);
  assert.deepEqual(preview.blocks.filter(b=>b.outlineLevel>=0).map(b=>b.text),externalContents.map(s=>s.split('\t')[0]));
  assert.strictEqual(doc.ast(),before);
  const id=code==='TOC'?{tableId:before.word.contentsTables[0].id}:{resultFieldId:field(doc,code).id};
  return {...selected,kind:'word.refreshReferencedContents',...id,pagination:labels(before.word,false),referencePagination:labels(preview,true)};
}
function cache(doc){
  const rd=field(doc,'RD');
  assert.equal(rd.instruction,instruction);
  assert.equal(rd.result,'');
  return doc.read({scope:'fields',id:rd.id}).word.field.cache.sha256;
}
for(const code of ['INDEX','TOA','TOC']){
  test('WF-050 '+code+' resolves only the selected appendix and persists its source without displaying RD',async()=>{
    const {target,donor}=indexPair(original,source,code==='TOA');
    const doc=open(master,target),command=linked(doc,code,donor);
    const verify=d=>{
      assert.equal(cache(d),sha(donor));
      if(code==='TOC'){
        const lines=d.ast().word.blocks.map(b=>b.text);
        for(const line of ['Route diagram\t1',...externalContents])assert.ok(lines.includes(line),line);
      }else assert.equal(field(d,code).result,code==='TOA'?'Gate\t1, 41\nValve\t42':result);
    };
    assert.ok(doc.apply(command).changed);
    verify(doc);
    assert.ok(doc.undo());
    assert.equal(cache(doc),undefined);
    if(code!=='TOC')assert.equal(field(doc,code).result,'OLD');
    assert.ok(doc.redo());
    verify(doc);
    if(code!=='TOC'){
      doc.apply({kind:'word.refreshFields',fieldIds:[field(doc,code).id],pagination:command.pagination});
      verify(doc);
    }
    const saved=doc.save(),reopened=open(master,saved);
    verify(reopened);
    assert.match(reopened.readPart(main).toString(),/w:instr="RD [^>]+><w:r><w:rPr><w:vanish/u);
    assert.equal((await reopened.validateSchema()).issueCount,0);
    assert.equal(doc.state().format,'docx');
    writeFileSync(join(out,code+'.docx'),saved);
    reopened.close();
    doc.close();
  });
}

function reject(doc,attempt,reason){
  const ast=doc.ast(),state=doc.state(),hash=sha(doc.serialize());
  assert.throws(attempt,reason);
  assert.strictEqual(doc.ast(),ast);
  assert.deepEqual(doc.state(),state);
  assert.equal(sha(doc.serialize()),hash);
}

test('WF-050 and FD-13 reject an absent, mismatched or changed source and cancel before publishing',()=>{
  const d=open(master,target),command=linked(d,'INDEX',donor);
  for(const [patch,reason] of [
    [{sourceAddress:appendix},/引用路径/u],
    [{sourceAddress:'parts/bay/../archive/'+appendix},/引用路径/u],
    [{sourceAddress:undefined},/引用路径/u],
    [{base64:undefined},/file data/u],
    [{base64:source.toString('base64')},/源文件版本/u],
    [{expectedInstruction:'RD "missing.docx"'},/域的来源/u],
    [{referencePagination:undefined},/分页/u],
    [{resultFieldId:command.fieldId},/索引/u],
    [{resultFieldId:undefined,tableId:d.ast().word.contentsTables[0].id,sourceAddress:'./'+appendix},/引用路径/u],
  ])reject(d,()=>d.apply({...command,...patch}),reason);
  const engine=channel('mokrew.docx.engine');
  for(const at of ['external-source-start','command-changed']){
    const stop=new AbortController(),stages=[];
    const observe=e=>{stages.push(e.stage);if(e.stage===at)stop.abort()};
    engine.subscribe(observe);
    try{reject(d,()=>d.apply(command,{signal:stop.signal}),{name:'AbortError'})}
    finally{engine.unsubscribe(observe)}
    assert.ok(stages.includes(at));
    assert.equal(stages.filter(s=>s==='external-source-start').length,1);
    assert.equal(stages.filter(s=>s==='external-source-end').length,1);
    assert.ok(!stages.includes('publish'));
  }
  assert.equal(field(d,'INDEX').result,'OLD');
  assert.equal(cache(d),undefined);
  assert.ok(d.apply(command).changed);
  assert.equal(cache(d),sha(donor));
  assert.equal(field(d,'INDEX').result,result);
  d.close();
  const missing=change(target,relative,'missing.docx');
  const unavailable=open(master,missing);
  const rd=field(unavailable,'RD');
  reject(unavailable,()=>unavailable.previewReferencedWord({...request(donor),fieldId:rd.id}),/named/u);
  unavailable.apply({kind:'word.refreshFields',pagination:labels(unavailable.ast().word,false)});
  assert.equal(field(unavailable,'INDEX').result,'OLD');
  assert.equal(field(unavailable,'RD').result,'');
  unavailable.close();
});

test('WF-050 resolves a return edge relative to the donor and ignores an unrelated same-name path',()=>{
  const doc=open(master,target),command=linked(doc,'INDEX',donor);
  for(const path of ['../'+master,'./'+appendix,'../parts/../'+master,'../other/'+master]){
    const bytes=change(donor,'<w:body>','<w:body><w:p><w:fldSimple w:instr="RD &quot;'+path+'&quot; \\p"/></w:p>');
    const next={...command,...request(bytes)};
    if(path.includes('other')){
      assert.equal(doc.previewReferencedWord(next).word.pageLayout.pageNumberStart,41);
    }else{
      reject(doc,()=>doc.previewReferencedWord(next),/循环引用/u);
      reject(doc,()=>doc.apply(next),/循环引用/u);
    }
  }
  doc.close();
  const locked=open(master,change(target,'w:instr="INDEX"','w:instr="INDEX" w:fldLock="1"'));
  reject(locked,()=>locked.apply({...command,resultFieldId:field(locked,'INDEX').id}),/可编辑/u);
  locked.close();
});

test('FD-13 verifies the original local address and retains authored DOS switches',()=>{
  const dos='C:\\\\North Gate\\\\'+appendix;
  const code='INCLUDETEXT "'+dos+'" ClearanceExtract \\!';
  assert.equal(readWordLinkedField(code).source,'C:\\North Gate\\'+appendix);
  for(const name of ['file://share.invalid/path/','https://share.invalid/path/','//share.invalid/','\\\\share.invalid\\']){
    assert.equal(readWordLinkedField('RD "'+name+appendix+'"'),undefined);
  }
  assert.equal(readWordLinkedField('RD "'+dos+'" \\p'),undefined);
  const doc=open(master,change(original,'INCLUDETEXT "'+appendix+'"','INCLUDETEXT "'+dos+'"'));
  const id=field(doc,'INCLUDETEXT').id;
  const command={...request(source),kind:'word.refreshLinkedField',fieldId:id,expectedInstruction:code};
  reject(doc,()=>doc.apply(command),/引用路径/u);
  reject(doc,()=>doc.apply({...command,sourceAddress:'D:/North Gate/'+appendix}),/引用路径/u);
  assert.ok(doc.apply({...command,sourceAddress:'c:/north gate/'+appendix}).changed);
  const cold=open(master,doc.save());
  assert.equal(field(cold,'INCLUDETEXT').result,clearance);
  assert.equal(field(cold,'INCLUDETEXT').instruction,code);
  cold.close();
  doc.close();
});

test('FD-13 chapter preview is independent and a changed source cannot be embedded',()=>{
  const name='docx-48-master-register.docx',chapter='docx-48-subdocument-chapter.docx';
  const parent=read(name),bytes=read(chapter);
  assert.equal(sha(parent),'d35f1ef6580a50abb9f7f5fe673640c57e90e3d8b6ccc9d8b7c113c78e2c5181');
  assert.equal(sha(bytes),'1a992ae90dcf8bea6d03cd1f18832f7624c428ecf828aece870ebf78a8437f4a');
  const doc=open(name,parent),before=doc.ast();
  const file={sourceName:chapter,sourceAddress:'./'+chapter,base64:bytes.toString('base64'),sourceSha256:sha(bytes)};
  const preview=f=>doc.previewReferencedWord({relationshipId:'rGateChapter',...f});
  reject(doc,()=>preview({...file,sourceAddress:'archive/'+chapter}),/引用路径/u);
  const marker=preview(file).word.blocks[1].text;
  assert.ok(marker);
  assert.strictEqual(doc.ast(),before);
  const count=d=>d.ast().word.blocks.filter(b=>b.text===marker).length;
  const initial=count(doc);
  const insert=f=>doc.apply({kind:'word.insertDocumentContent',afterParagraphId:before.word.blocks[0].id,...f});
  const stale={...file,base64:change(bytes,'<w:body>','<w:body><w:p/>').toString('base64')};
  reject(doc,()=>preview(stale),/源文件版本/u);
  reject(doc,()=>insert(stale),/源文件版本/u);
  assert.ok(insert(file).changed);
  assert.equal(count(doc),initial+1);
  assert.ok(doc.undo());
  assert.equal(count(doc),initial);
  assert.ok(doc.redo());
  const saved=doc.save(),cold=open(name,saved);
  assert.equal(count(cold),initial+1);
  assert.equal(sha(read(chapter)),file.sourceSha256);
  writeFileSync(join(out,'independent.docx'),saved);
  cold.close();
  doc.close();
});

test('FD-13 a database source uses the same relative-address and fresh-byte checks',()=>{
  const [name,csv]=databaseFixtures;
  const address='readings/'+csv;
  const doc=open(name,change(read(name),'"'+csv+'"','"'+address+'"'));
  const bytes=read(csv),[field]=doc.ast().word.databaseFields;
  assert.equal(field.source,address);
  const command={kind:'word.refreshDatabaseField',fieldId:field.id,expectedInstruction:field.instruction,
    sourceAddress:'./'+address,sourceName:csv,sourceSha256:sha(bytes),base64:bytes.toString('base64')};
  reject(doc,()=>doc.apply({...command,sourceAddress:'approved/'+csv}),/引用路径/u);
  reject(doc,()=>doc.apply({...command,sourceSha256:sha(Buffer.concat([bytes,Buffer.from('\n')]))}),/源文件版本/u);
  assert.ok(doc.apply(command).changed);
  const saved=doc.save(),cold=open(name,saved);
  const [record]=cold.ast().word.databaseFields;
  assert.equal(record.instruction,field.instruction);
  assert.equal(record.cache.sha256,sha(bytes));
  const table=cold.ast().word.blocks.find(b=>b.type==='table');
  assert.deepEqual(table.rows.map(r=>r.cells.map(cell=>cell.blocks[0].text)),expectedRows);
  writeFileSync(join(out,'relative-database.docx'),saved);
  cold.close();
  doc.close();
});

test('WF-050 bookmark ranges belong to the referenced document and ambiguous RD updates never overwrite the cache',()=>{
  const ranged=change(donor,'XE &quot;Valve&quot;','XE &quot;Valve&quot; \\r ClearanceExtract');
  const doc=open(master,target),command=linked(doc,'INDEX',ranged);
  const pagination=structuredClone(command.referencePagination);
  Object.values(pagination.paragraphs).forEach(p=>{p.label='bad\nvalue'});
  reject(doc,()=>doc.apply({...command,referencePagination:pagination}),/分页/u);
  assert.ok(doc.apply(command).changed);
  assert.equal(field(doc,'INDEX').result,'Gate, 1, 41\nValve, 41');
  doc.close();
  const two=change(target,'<w:body>','<w:body><w:p><w:fldSimple w:instr="RD &quot;missing.docx&quot;"/></w:p>');
  const ambiguous=open(master,two);
  const id=ambiguous.ast().word.fields.find(f=>f.instruction===instruction).id;
  reject(ambiguous,()=>ambiguous.apply({...command,fieldId:id,resultFieldId:field(ambiguous,'INDEX').id}),/索引/u);
  reject(ambiguous,()=>ambiguous.apply({...command,fieldId:id,resultFieldId:undefined,
    tableId:ambiguous.ast().word.contentsTables[0].id}),/one reference/u);
  assert.equal(field(ambiguous,'INDEX').result,'OLD');
  ambiguous.close();
});
