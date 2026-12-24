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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'source-attributes');
import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures=checkFiles.fixtures;
const output=checkFiles.output;
const invalidFixtures=resolve(process.env.MOKREW_DOCX_INVALID_SAMPLES ?? fixtures);
const { RunningTree }=await installed('tree/dist/startup.js');
const name='docx-102-harbor-source-register.docx';
const invalid='docx-95-strict-invalid-lexicals.docx';
const documentPart='word/document.xml', customPart='fieldNotes/west-survey.xml', eastPart='fieldNotes/east-survey.xml';
const wordNs='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const addon='urn:echoink:sample:tidal-record';
const addition='The original station attributes were checked before archive handover.';
const authorValue='  North bank &amp; survey &#x5B;A&#x5D;  ';
const savedValue='  North bank &amp; survey [A]  ';
const expanded=(ns,local)=>`{${ns}}${local}`;
const text=(zip,part)=>new TextDecoder(part===customPart?'utf-16le':part===eastPart?'utf-16be':'utf-8').decode(zip[part]);

function position(source, authoredName) {
  const offset=source.indexOf(authoredName+'=');
  assert.ok(offset>=0,authoredName);
  const lines=source.slice(0,offset).split(/\r\n|\r|\n/u);
  return { position:offset,line:lines.length,column:lines.at(-1).length+1 };
}

test('DOCX-V002 reads every authored property, lexical value and exact package source location before and after native save',async()=>{
  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-docx-102-')));
  const path=join(root,name);
  copyFileSync(join(fixtures,name),path);
  copyFileSync(join(invalidFixtures,invalid),join(root,invalid));
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'default');
  const runtime=new RunningTree(join(root,'state'));
  try {
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Source XML register'});
    const call=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async filename=>(await call('document.open',{path:join(root,filename)})).id;
    const source=async(id,args={})=>(await call('document.preview',{id,view:'word-source-attributes',...args})).content;
    const validate=async(id,part)=>(await call('document.preview',{id,view:'word-schema-validation',part})).content;
    const before=unzipSync(readFileSync(path));
    const original=await open(name);
    async function check(id,zip,rewritten=false) {
      const index=await source(id);
      assert.equal(index.mainPart,documentPart);
      assert.equal(index.kind,'parts');
      assert.equal(index.working,false);
      assert.deepEqual(index.parts.map(part=>part.path),[documentPart,'_rels/.rels',eastPart,customPart,'word/_rels/document.xml.rels','[Content_Types].xml']);
      const page=await source(id,{part:documentPart});
      assert.equal(page.rows.length,page.pageSize);
      assert.ok(page.total>page.pageSize);
      const next=await source(id,{part:documentPart,offset:page.pageSize});
      assert.equal(next.offset,page.pageSize);
      assert.ok(next.rows.every(row=>row.position>page.rows.at(-1).position));
      const {rows,total}=await source(id,{part:documentPart,query:'@record:station &amp;'});
      assert.equal(total,1);
      const station=rows[0];
      assert.deepEqual([station.element,station.attribute,station.occurrence,station.preview,station.quote],
        [expanded(wordNs,'p'),expanded(addon,'station'),1,rewritten?savedValue:authorValue,rewritten?'"':"'"]);
      assert.deepEqual({position:station.position,line:station.line,column:station.column},position(text(zip,documentPart),'record:station'));
      const repeated=await source(id,{part:documentPart,query:'@w:pos'});
      assert.deepEqual(repeated.rows.map(row=>[row.occurrence,row.preview,row.quote]),[[1,'720',rewritten?'"':"'"],[2,'1440','"']]);
      assert.equal(repeated.rows[1].elementPath.endsWith('/w:tabs[1]/w:tab[2]'),true);
      const pathOnly=await source(id,{part:documentPart,query:repeated.rows[1].elementPath+' @w:pos'});
      assert.deepEqual(pathOnly.rows,repeated.rows.slice(1));
      const unqualified=await source(id,{part:'[Content_Types].xml',query:'@Extension'});
      assert.deepEqual(unqualified.rows.map(row=>[row.attribute,row.preview,row.occurrence]),[['Extension','rels',1],['Extension','xml',2]]);
      const external=await source(id,{part:customPart,query:'@record:sequence'});
      const long=external.rows[0];
      assert.deepEqual([long.element,long.attribute,long.occurrence],[expanded(addon,'entry'),expanded(addon,'sequence'),2]);
      assert.deepEqual({position:long.position,line:long.line,column:long.column},position(text(zip,customPart),'record:sequence'));
      const chunk=(valueOffset)=>source(id,{part:customPart,version:external.version,valuePosition:long.position,valueOffset});
      const first=await chunk(0), second=await chunk(first.nextOffset);
      assert.deepEqual([first.text.length,first.nextOffset,second.offset],[4095,4095,4095]);
      assert.equal(second.text.startsWith('🚢'),true);
      assert.equal(first.text+second.text,text(zip,customPart).match(/record:sequence='([^']*)'/u)[1]);
      const empty=await source(id,{part:customPart,query:'@record:empty'});
      assert.equal(empty.rows[0].preview,'');
      assert.equal(empty.rows[0].quote,'"');
      const east=await source(id,{part:eastPart,query:'@station'});
      assert.equal(east.rows[0].preview,'東の波止場&#x20;🚢');
      assert.deepEqual({ position:east.rows[0].position,line:east.rows[0].line,column:east.rows[0].column },
        position(text(zip,eastPart),'station'));
      const good=await validate(id,documentPart);
      assert.deepEqual([good.checkedParts,good.invalidParts],[1,0]);
      const foreign=await validate(id,customPart);
      assert.deepEqual([foreign.checkedParts,foreign.skippedParts],[0,1]);
      return { page,station };
    }
    const {page,station}=await check(original,before);
    await call('document.mode',{id:original,edit:true});
    await call('document.command',{id:original,command:{kind:'word.insertParagraph',text:addition}});
    assert.equal((await source(original,{part:documentPart})).working,true);
    await assert.rejects(()=>source(original,{part:documentPart,version:page.version,valuePosition:station.position}),/XML 已更改/u);
    await call('document.save',{id:original});
    const saved=unzipSync(readFileSync(path));
    assert.deepEqual(Object.keys(before).filter(part=>!Buffer.from(before[part]).equals(Buffer.from(saved[part]))),[documentPart]);
    assert.ok(text(saved,documentPart).includes(addition));
    assert.equal(text(saved,documentPart).includes(`record:station="${savedValue}"`),true);
    await call('document.discard',{id:original});
    await check(await open(name),saved,true);
    const badId=await open(invalid);
    const bad=await source(badId,{part:documentPart,query:'601% @w:val'});
    assert.equal(bad.rows[0].preview,'601%');
    const diagnostic=await validate(badId,documentPart);
    assert.deepEqual([diagnostic.family,diagnostic.checkedParts,diagnostic.invalidParts],['strict',1,1]);
    assert.ok(diagnostic.issues.some(issue=>issue.part===documentPart && issue.detail.includes('601%')));
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'docx-102-native-reopened.docx'));
  } finally {
    await runtime.close();
    rmSync(root,{recursive:true,force:true});
  }
});
