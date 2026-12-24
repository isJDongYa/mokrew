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
import { readFileSync, writeFileSync } from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {wrap,installFields,statisticsRows,advanceRows} from '../docx-field-engine-cases.mjs';

const checkFiles = documentCheck('docx', 'field-engine');
// Statistics, directives and field refresh on fresh fixture copies. Build only the test input
// in XML. Every edit uses a typed AST command, including the second session.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const root=checkFiles.root;
const input=join(root,'__echoink_document_fixtures__','docx'),out=checkFiles.output;
const main='word/document.xml';
const prompts='docx-59-interactive-field-register.docx';
const report={tree:buildId(),sources:{},cases:[]};
const sha=b=>createHash('sha256').update(b).digest('hex');
const load=name=>{const bytes=readFileSync(join(input,name));report.sources[name]=sha(bytes);return bytes};
const get=(parts,name=main)=>strFromU8(parts[name]);
const prepared=(input,change)=>{
  const parts=unzipSync(load(input));
  const xml=change(get(parts),parts);parts[main]=strToU8(xml);return zipSync(parts);
};
const update=(s,command)=>{
  const a=s.ast(),initial=s.serialize(),change=s.apply(command),b=s.ast();
  if(change.changed){
    assert.notEqual(a,b);assert.ok(s.undo());assert.equal(s.ast(),a);
    assert.deepEqual(s.serialize(),initial);assert.ok(s.redo());assert.equal(s.ast(),b);
  }else assert.equal(s.ast(),a);
  return change;
};
const refuse=(s,command,pattern)=>{
  const a=s.ast(),initial=s.serialize(),state=s.state();
  assert.throws(()=>s.apply(command),pattern);assert.equal(s.ast(),a);assert.deepEqual(s.serialize(),initial);assert.deepEqual(s.state(),state);
};
async function cold(s,id,read){
  const before=read(s),bytes=s.save(),issues=(await s.validateSchema()).issues;
  if(id.startsWith('WF'))assert.deepEqual(issues,[]);
  writeFileSync(join(out,id+'.docx'),bytes)
  const fresh=open(id+'.docx',readFileSync(join(out,id+'.docx')));
  assert.deepEqual(read(fresh),before);
  const after=(await fresh.validateSchema()).issues;assert.deepEqual(after,issues);
  report.cases.push({id,sha:sha(bytes),values:before,issues:issues.map(({part,detail})=>[part,detail])});
  s.close();return fresh;
}
after(()=>{writeFileSync(join(out,'engine.json'),JSON.stringify(report,null,2)+'\n')});
const state=s=>s.ast().word;
const fields=s=>state(s).fields;
const cache=s=>fields(s).map(f=>({code:f.instruction,kind:f.representation,locked:!!f.locked,result:f.result,form:f.legacyForm}));
const refresh=(s,extras={})=>update(s,{kind:'word.refreshFields',report:true,...extras}).diagnostics.map(d=>d.reason);
const fill=(s,value,i=0)=>({kind:'word.updateField',fieldId:fields(s)[i].id,result:value});
const result=s=>fields(s).map(f=>f.result);
const body=(rows,custom)=>prepared(prompts,(xml,parts)=>installFields(rows,xml,parts,custom));

for(const style of ['simple','complex'])test('WF-041 WF-043 count current revision and ignore old numeric caches '+style,async()=>{
  const id='WF041-043-'+style;
  let s=open(prompts,body(statisticsRows(style)));
  const snapshot=s=>[state(s).revisions.map(({id,text,type})=>[id,text,type]),cache(s)];
  const expect=(words,chars)=>assert.deepEqual(result(s),[String(words),'777',String(chars),'777',words?'':'Index marker']);
  expect(0,0);
  const initial=refresh(s);expect(4,8);
  assert.deepEqual(initial.slice(0,4),['field-updated','field-locked','field-updated','field-locked']);
  s=await cold(s,id+'-count',snapshot);
  const again=refresh(s);expect(4,8);assert.deepEqual(again.slice(0,4),initial.slice(0,4).map(i=>i.replace('updated','unchanged')));
  update(s,{kind:'word.setParagraph',paragraphId:state(s).blocks[1].id,runs:[{text:'XY  西'}]});
  expect(4,8);
  const next=refresh(s);expect(6,11);assert.deepEqual(next.slice(0,4),initial.slice(0,4));
  update(s,{kind:'word.resolveRevision',revisionId:'2',resolution:'reject'});
  expect(6,11);assert.deepEqual(refresh(s),next);expect(7,15);
  s=await cold(s,id+'-restored',snapshot);
  assert.deepEqual(refresh(s),again);expect(7,15);s.close();
  report.cases.push({id,initial,again,next});
});

for(const style of ['simple','complex']){
  test('WF-002 ADVANCE keeps directive caches while neighboring text fields update '+style,async()=>{
    let s=open(prompts,body(advanceRows(style)));
    const read=s=>cache(s).map((f,i)=>({...f,directive:fields(s)[i].directive}));
    const first=refresh(s);
    assert.deepEqual(first,['field-directive-preserved','field-locked','field-directive-preserved','field-updated']);
    assert.deepEqual(result(s),['OLD','HELD','UNCHANGED','5']);
    assert.equal(fields(s)[0].directive.horizontal,8);assert.equal(fields(s)[0].directive.vertical,-3);
    assert.equal(fields(s)[2].directive,undefined);
    s=await cold(s,'WF002-'+style+'-before',read);
    update(s,{kind:'word.updateField',fieldId:fields(s)[0].id,instruction:'ADVANCE \\l 4 \\d 5'});
    const again=refresh(s);assert.deepEqual(again,first.slice(0,3).concat('field-unchanged'));
    assert.equal(fields(s)[0].directive.horizontal,-4);assert.equal(fields(s)[0].directive.vertical,5);
    assert.deepEqual(result(s),['OLD','HELD','UNCHANGED','5']);
    s=await cold(s,'WF002-'+style+'-after',read);
    report.cases.push({id:'WF002-'+style,first,again});s.close();
  });

  test('FD-12 no implicit answers, printer, macro or file execution on refresh '+style,async()=>{
    const code=['ASK Mark "Question"','FILLIN "Desk"','PRINT "opaque instruction"','PRIVATE "store"',
      'MACROBUTTON LocalOnly Label','INCLUDETEXT "offline.txt"','ADVANCE \\r 2','XE "Index"','= 4 * 5'];
    const old=['','','printer','private','Label','current','position','index','0'];
    let s=open(prompts,body(code.map((op,i)=>wrap(op,old[i],{style}))));
    const first=refresh(s);
    assert.deepEqual(result(s),['','','printer','private','Label','current','position','','20']);
    assert.equal(state(s).bookmarks.length,0);
    assert.deepEqual(fields(s).map(f=>f.instruction),code);
    assert.deepEqual(first.slice(2),['field-directive-preserved','field-directive-preserved','field-unchanged',
      'field-unsupported-or-unresolved','field-directive-preserved','field-updated','field-updated']);
    assert.ok(first.slice(0,2).every(x=>x!=='field-updated'));
    const again=refresh(s);assert.deepEqual(again.slice(0,7),first.slice(0,7));
    const answer=(index,value)=>update(s,{kind:'word.answerFieldPrompt',fieldId:fields(s)[index].id,answer:value});
    answer(0,'Blue');answer(1,'East');
    assert.deepEqual(result(s).slice(0,2),['Blue','East']);
    assert.ok(state(s).bookmarks.some(m=>m.name==='Mark'));
    s=await cold(s,'FD12-'+style+'-approved',cache);
    refresh(s);assert.deepEqual(result(s),['Blue','East','printer','private','Label','current','position','','20']);
    s=await cold(s,'FD12-'+style+'-retained',cache);s.close();
    report.cases.push({id:'FD12-'+style,first,again});
  });
}
