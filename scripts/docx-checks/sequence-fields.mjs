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
import { documentCheck, installed, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {createHash} from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const checkFiles = documentCheck('docx', 'sequence-fields');
// WF-056. Exercise both native representations through the same counter history.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { evaluateWordFieldResults } = await installed('growth.document.docx/dist/engine/docxRuntime/wordFieldEvaluation.js');
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');

const root=checkFiles.root;
const output=checkFiles.output;

const fixture='mokrew-docx-visual-placeholder-20261210-01.docx';
const bytes=readFileSync(join(root,'__echoink_document_fixtures__','docx',fixture));
const hash=value=>createHash('sha256').update(value).digest('hex');
const body='word/document.xml';
const options={locale:'en-US',now:'2026-12-02T08:14:16Z',timeZone:'UTC',
  userProfile:{name:'Test User',initials:'TU',address:'Somewhere'}};
const page={label:'7',section:2,sectionPages:2};
const report={tree:buildId(),fixture,sha256:hash(bytes),
  options,pageCount:3,page,cases:[]};
after(()=>writeFileSync(join(output,'sequence-fields.json'),JSON.stringify(report,null,2)+'\n'));

function edit(s,command,changed=true){
  const ast=s.ast(),original=s.serialize();
  const receipt=s.apply(command),after=s.ast();
  assert.equal(receipt.changed,changed,command.kind);
  if(changed){
    assert.ok(s.undo()&&s.ast()===ast);
    assert.ok(Buffer.from(s.serialize()).equals(original));
    assert.ok(s.redo()&&s.ast()===after);
  }else{
    assert.equal(ast,after);
    assert.ok(Buffer.from(s.serialize()).equals(original));
  }
  return receipt;
}
const fields=s=>s.ast().word.fields;
function probe(instructions,representation){
  // Replace the placeholder in the test copy before starting an editing session.
  const parts=unzipSync(bytes);
  const xml=strFromU8(parts[body]);
  assert.equal(xml.match(/<w:p>/gu).length,1);
  parts[body]=strToU8(xml.replace(/<w:p>[\s\S]*?<\/w:p>/u,'<w:p/>'.repeat(instructions.length)));
  const s=open('probe.docx',zipSync(parts,{mtime:new Date('2026-12-01T00:00:00Z')}));
  for(const [index,instruction] of instructions.entries()){
    const p=s.ast().word.blocks[index];
    assert.equal(p.text,'');
    edit(s,{kind:'word.insertField',paragraphId:p.id,offset:0,instruction,representation,result:'OLD'});
  }
  return s;
}
function inspect(s,representation,instructions,expected,locks){
  const fs=fields(s);
  assert.deepEqual(fs.map(f=>f.result),expected);
  assert.deepEqual(fs.map(f=>f.instruction),instructions);
  return fs.map((f,index)=>{
    const p=s.ast().word.blocks[index],locked=locks.includes(index);
    const {field,dependencies,syntax}=readDocxAgentView(s.ast(),{scope:'fields',id:f.id}).word;
    assert.equal(p.text,expected[index]);
    assert.deepEqual([p.id,f.ordinal,f.sourcePartPath,f.representation,!!f.locked],
      [f.paragraphId,0,body,representation,locked]);
    assert.deepEqual([field.id,field.paragraphId,field.instruction,field.result,field.representation,field.locked],
      [f.id,p.id,instructions[index],expected[index],representation,locked]);
    assert.ok(p.runs.some(r=>r.fieldId===f.id&&r.text===expected[index]));
    const boundaries=syntax.boundaries.map(b=>b.kind);
    assert.deepEqual(boundaries,representation==='complex'?['begin','separate','end']:[]);
    assert.deepEqual(dependencies.sources,locked?[]:[{type:'numbering',key:instructions[index].split(' ')[1].toLowerCase()}]);
    return {id:f.id,paragraphId:p.id,instruction:f.instruction,result:f.result,locked,dirty:!!f.dirty,
      sources:dependencies.sources,boundaries:syntax.boundaries};
  });
}
async function twice(s,entry,label,codes,expected,locks=[]){
  const snapshot=inspect(s,entry.representation,codes,expected,locks);
  const stage={label,snapshot,reopens:[]};
  for(const number of [1,2]){
    const file=[entry.representation,entry.name,label,number].join('-')+'.docx';
    const saved=s.save();
    s.close();
    writeFileSync(join(output,file),saved);
    s=open(file,readFileSync(join(output,file)));
    const current=inspect(s,entry.representation,codes,expected,locks);
    assert.deepEqual(current,snapshot);
    const validation=await s.validateSchema();
    assert.equal(validation.issueCount,0);
    stage.reopens.push({file,sha256:hash(saved),checked:validation.checkedParts,issues:validation.issueCount,
      references:current.map(f=>f.id),results:current.map(f=>f.result),locks:current.map(f=>f.locked)});
  }
  entry.stages.push(stage);
  return s;
}

function checkRefresh(s,entry,label,expected,{selected,unresolved=[],locks=[]}={}){
  const fs=fields(s),before=fs.map(f=>f.result);
  const ids=indices=>indices.map(i=>fs[i].id);
  const targets=selected??fs.map((_,i)=>i);
  const command={kind:'word.refreshFields',report:true,...options,
    pagination:{count:3,paragraphs:Object.fromEntries(fs.map(f=>[f.paragraphId,page]))},
    ...(selected?{fieldIds:ids(selected)}:{})};
  const plan=evaluateWordFieldResults(s.ast(),command);
  const changed=targets.filter(i=>!locks.includes(i)&&!unresolved.includes(i)&&expected[i]!==before[i]);
  assert.deepEqual(plan.writes,changed.map(i=>({paragraphId:fs[i].paragraphId,ordinal:0,instruction:fs[i].instruction,
    result:expected[i],dirty:false})));
  assert.deepEqual(plan.unresolved,ids(unresolved));
  assert.equal(plan.problems.size,0);
  assert.deepEqual(fields(s).map(f=>f.result),before);
  const receipt=edit(s,command,changed.length>0);
  const reasons=targets.map(i=>locks.includes(i)?'field-locked':unresolved.includes(i)?'field-unsupported-or-unresolved':
    changed.includes(i)?'field-updated':'field-unchanged');
  assert.deepEqual(receipt.diagnostics.map(d=>d.id),ids(targets));
  assert.deepEqual(receipt.diagnostics.map(d=>d.reason),reasons);
  assert.deepEqual(fields(s).map(f=>f.result),expected);
  if(changed.length) assert.deepEqual(receipt.changedParts,[body]);
  entry.plans.push({label,before,selection:ids(targets),writes:plan.writes,unresolved:plan.unresolved,reasons,expected,
    results:fields(s).map(f=>f.result)});
}

for(const representation of ['simple','complex']){
  test('WF-056 '+representation+' SEQ Item in fresh document, paragraph 1, offset 0',async()=>{
    const entry={name:'probe',representation,plans:[],stages:[]};
    const codes=['SEQ Item'];
    let s=probe(codes,representation);
    inspect(s,representation,codes,['OLD'],[]);
    checkRefresh(s,entry,'first',['1']);
    s=await twice(s,entry,'first',codes,['1']);
    checkRefresh(s,entry,'stable',['1']);
    s.close();
    report.cases.push(entry);
  });
  test('WF-056 '+representation+' independent counters, selective replay, restart, repeat, lock and invalid inputs',async()=>{
    const entry={name:'history',representation,plans:[],stages:[]};
    const codes=['SEQ Figure','SEQ Figure','SEQ Table','SEQ Figure \\r 12','SEQ Figure \\c','SEQ Figure','SEQ Table'];
    const partial=['OLD','OLD','OLD','OLD','OLD','13','OLD'];
    const all=['1','2','1','12','12','13','2'];
    let s=probe(codes,representation);
    const update=(index,changes)=>{
      edit(s,{kind:'word.updateField',fieldId:fields(s)[index].id,...changes});
      if(changes.instruction)codes[index]=changes.instruction;
    };
    inspect(s,representation,codes,codes.map(()=>'OLD'),[]);
    checkRefresh(s,entry,'selective',partial,{selected:[5]});
    s=await twice(s,entry,'selective',codes,partial);
    checkRefresh(s,entry,'full',all);
    s=await twice(s,entry,'full',codes,all);
    update(1,{instruction:'SEQ Table'});
    const renamed=['1','1','2','12','12','13','3'];
    checkRefresh(s,entry,'renamed',renamed);
    s=await twice(s,entry,'renamed',codes,renamed);
    update(1,{instruction:'SEQ Figure'});
    checkRefresh(s,entry,'original-names',all);
    update(4,{locked:true});
    update(3,{instruction:'SEQ Figure \\r 31'});
    const locked=['1','2','1','31','12','32','2'];
    checkRefresh(s,entry,'locked',locked,{locks:[4]});
    s=await twice(s,entry,'locked',codes,locked,[4]);
    const original=s.ast(),previous=s.serialize();
    assert.throws(()=>s.apply({kind:'word.updateField',fieldId:fields(s)[4].id,result:'99'}),/Unlock/u);
    assert.equal(s.ast(),original);
    assert.ok(Buffer.from(s.serialize()).equals(previous));
    entry.lockedOverrideRefused=true;
    update(4,{locked:false});
    const unlocked=['1','2','1','31','31','32','2'];
    checkRefresh(s,entry,'unlock',unlocked,{selected:[4]});
    s=await twice(s,entry,'unlock',codes,unlocked);
    update(3,{instruction:'SEQ Figure \\r bad',result:'OLD'});
    update(4,{instruction:'SEQ Figure \\c \\n',result:'OLD'});
    const invalid=['1','2','1','OLD','OLD','3','2'];
    checkRefresh(s,entry,'invalid',invalid,{unresolved:[3,4]});
    s=await twice(s,entry,'invalid',codes,invalid);
    checkRefresh(s,entry,'invalid-stable',invalid,{unresolved:[3,4]});
    update(3,{instruction:'SEQ Figure \\r 12'});
    update(4,{instruction:'SEQ Figure \\c'});
    checkRefresh(s,entry,'restored',all);
    s=await twice(s,entry,'restored',codes,all);
    checkRefresh(s,entry,'stable',all);
    s.close();
    report.cases.push(entry);
  });
}
