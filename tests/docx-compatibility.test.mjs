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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strToU8, strFromU8, unzipSync, zipSync } from 'fflate';
import { createDocxDocumentSession as open } from '../packages/growth.document.docx/dist/engine/docxRuntime/session.js';
import { rememberDocxLayout } from '../packages/growth.document.docx/dist/engine/docxRuntime/ast/layout.js';
import { readDocxAgentView } from '../packages/growth.document.docx/dist/engine/docxRuntime/ast/agentView.js';
import { docxCompatibility as review } from '../packages/growth.document.docx/dist/engine/docxRuntime/compatibility.js';
import { docxLayoutProfiles,docxLayoutTarget } from '../packages/growth.document.docx/libraries/docx-shared/dist/reflow.js';

const word='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relationships='http://schemas.openxmlformats.org/package/2006/relationships';
const mime='application/vnd.openxmlformats-officedocument.wordprocessingml.';
const types='http://schemas.openxmlformats.org/package/2006/content-types';
const settings='word/settings.xml';
const main='word/document.xml';
const location='word/header.xml';
const mode='<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="12"/>';
function sample(compat=mode) {
  return zipSync({
    '[Content_Types].xml':strToU8('<Types xmlns="'+types+'">'+
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+
      '<Override PartName="/'+main+'" ContentType="'+mime+'document.main+xml"/>'+
      '<Override PartName="/'+location+'" ContentType="'+mime+'header+xml"/>'+
      '<Override PartName="/'+settings+'" ContentType="'+mime+'settings+xml"/></Types>'),
    '_rels/.rels':strToU8('<Relationships xmlns="'+relationships+'"><Relationship Id="r1" Type="'+rel+'/officeDocument" Target="'+main+'"/></Relationships>'),
    'word/_rels/document.xml.rels':strToU8('<Relationships xmlns="'+relationships+'">'+
      '<Relationship Id="r1" Type="'+rel+'/header" Target="header.xml"/>'+
      '<Relationship Id="r2" Type="'+rel+'/settings" Target="settings.xml"/></Relationships>'),
    [main]:strToU8('<w:document xmlns:w="'+word+'" xmlns:r="'+rel+'"><w:body>'+
      '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="r1"/></w:sectPr></w:pPr>'+
      '<w:r><w:t>Digit 123</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p><w:sectPr/></w:body></w:document>'),
    [settings]:strToU8('<w:settings xmlns:w="'+word+'"><w:compat>'+compat+'</w:compat></w:settings>'),
    [location]:strToU8('<w:hdr xmlns:w="'+word+'"><w:p><w:r><w:t>Shared</w:t></w:r>'+
      '<w:fldSimple w:instr="PAGE"><w:r><w:t>99</w:t></w:r></w:fldSimple></w:p></w:hdr>'),
  });
}
const edit=(id,text='X')=>({kind:'word.editTextSelection',paragraphId:id,startOffset:1,endOffset:1,text});
function papers(s) {
  const ast=s.ast(),key='bound';
  const pages=ast.word.sections.map((section,i)=>({label:i?'17':'1',sectionId:section.id,storyType:'default',
    spans:[{paragraphId:ast.word.blocks[i].id,start:0}]}));
  const put=(viewId,serial,extra={})=>rememberDocxLayout(ast,key,{
    viewId,serial,environment:'device-'+viewId,revision:0,pages,...extra});
  const read=(viewId,page=2,scope='page')=>readDocxAgentView(ast,{scope,viewId,page},key).word;
  return {put,read,pages};
}

test('Two views can finish out of order and retire independently without overwriting shared field caches',async()=>{
  const bytes=sample(),s=open('two.docx',bytes),{put,read,pages}=papers(s);
  const snapshot=s.ast();
  assert.ok(put('alpha',1,{primary:true,complete:false,pages:pages.slice(0,1)}));
  assert.throws(()=>read('alpha'),e=>e.code==='docx-pagination-pending');
  assert.ok(put('beta',2,{primary:true,profile:'desktop'}));
  const stable=read('beta');
  assert.equal(read('alpha',1).pageCount,undefined);
  for(const [page,expected] of [[1,'1'],[2,'17']]){
    const f=read('beta',page,'fields').items[0];
    assert.equal(f.candidate,expected);
    assert.equal(f.cached,'99');
    assert.equal(f.storyId,stable.stories[0].storyId);
  }
  assert.ok(put('alpha',3));
  assert.equal(read().layoutId,stable.layoutId);
  const a=s.scheduleWordFieldLayout({kind:'word.refreshFields'},undefined,undefined,'alpha');
  const b=s.scheduleWordFieldLayout({kind:'word.refreshFields'},undefined,undefined,'beta');
  assert.ok(put('alpha',4,{primary:true,close:true,pages:[]}));
  s.closeLayoutView('alpha');
  await assert.rejects(a,{name:'AbortError'});
  await b;
  assert.equal(s.layoutStatus().cancelled,1);
  assert.equal(put('alpha',5),false);
  await assert.rejects(s.scheduleWordFieldLayout({kind:'word.refreshFields'},undefined,undefined,'alpha'),{code:'docx-view-closed'});
  assert.deepEqual(read(),stable);
  assert.throws(()=>read('alpha'),{code:'docx-layout-unavailable'});
  assert.strictEqual(s.ast(),snapshot);
  assert.deepEqual(Buffer.from(s.serialize()),Buffer.from(bytes));
  s.close();
});

test('A shared header instance requires approval bound to the same source, page and revision',()=>{
  const s=open('shared.docx',sample()),{put,read}=papers(s);
  put('one',1,{primary:true});
  const page=read('one'),use=page.stories[0];
  assert.equal(use.shared,true);
  assert.equal(use.references.length,2);
  const cmd={kind:'word.editPageStory',story:'header',type:use.slot,action:'editRange',
    sectionId:page.sectionId,pageInstance:use.pageInstance,paragraph:0,startOffset:0,endOffset:6,text:'Updated'};
  assert.throws(()=>s.apply(cmd),/共享/u);
  assert.throws(()=>s.apply({...cmd,confirmedScope:'unrelated'}),/共享/u);
  const valid={...cmd,confirmedScope:use.scope};
  s.apply(valid);
  const header=strFromU8(unzipSync(s.serialize())[location]);
  assert.equal(header.split('Updated').length,2);
  s.undo();
  assert.throws(()=>s.apply(valid),/过期/u);
  s.redo();
  assert.equal(strFromU8(unzipSync(s.serialize())[location]),header);
  s.close();
});

test('Changing just the device invalidates page-sensitive plans only in that view',()=>{
  const s=open('fields.docx',sample()),{put,read}=papers(s);
  put('a',1,{primary:true});
  const command={kind:'word.refreshFields'};
  const plan=s.plan(command,{viewId:'a'});
  put('b',2);
  assert.doesNotThrow(()=>plan.ast());
  put('a',3,{primary:true,missingFonts:true});
  assert.equal(read('a',1).precision,'font-substitution');
  assert.throws(()=>plan.confirm(),{code:'docx-layout-stale'});
  const next=s.plan(command,{viewId:'a'});
  s.apply(edit(s.ast().word.blocks[0].id));
  assert.throws(()=>next.confirm(),{code:'docx-revision-conflict'});
  s.close();
});

test('Normal save keeps the original mode declarations across edits and reopen',()=>{
  const declaration=value=>mode.replace('w:val="12"','w:val="'+value+'"');
  for(const [expected,xml] of [
    ...['11','12','13','14','15'].map(value=>[value,declaration(value)]),
    [undefined,''],['12',mode+mode],['14',mode+declaration('14')],
    [undefined,mode.replace('http://schemas.microsoft.com/office/word','urn:vendor')],
  ]) {
    const bytes=sample(xml),original=unzipSync(bytes),s=open('original.docx',bytes);
    const check=session=>{
      const ast=session.ast();
      assert.equal(ast.word.settings.compatibilityMode,expected);
      const info=readDocxAgentView(ast,{scope:'package',id:settings},'current').word.part;
      assert.equal(info.settings.compatibilityMode,expected);
      assert.equal(info.modified,false);
      for(const target of review.targets) {
        const result=review.review(session,{stage:'save',target,decisions:[]});
        assert.equal(result.local,'allowed');
        assert.ok(result.decisions.some(d=>d.rule==='compatibility-mode' && d.behavior===(expected??'standard')));
      }
      assert.strictEqual(session.ast(),ast);
    };
    check(s);
    review.checkSave(s,'save');
    assert.deepEqual(Buffer.from(s.save()),Buffer.from(bytes));
    const p=s.ast().word.blocks[0];
    s.apply(edit(p.id));
    check(s);
    assert.equal(s.undo(),true);
    assert.deepEqual(Buffer.from(s.serialize()),Buffer.from(bytes));
    assert.equal(s.redo(),true);
    assert.throws(()=>s.outputReceipt(bytes),/原件/u);
    review.checkSave(s,'save');
    const output=s.serializeForSave();
    assert.equal(s.state().dirty,true);
    s.acceptSaved(s.outputReceipt(output));
    assert.equal(s.state().dirty,false);
    const changed=unzipSync(output);
    assert.notDeepEqual(changed[main],original[main]);
    for(const [part,value] of Object.entries(original))if(part!==main)assert.deepEqual(changed[part],value,part);
    s.close();
    const cold=open('original.docx',output);
    check(cold);
    assert.equal(cold.ast().word.blocks[0].text,'DXigit 123');
    assert.deepEqual(Buffer.from(cold.save()),Buffer.from(output));
    cold.close();
  }
});

test('Observed line breaking is confined to the measured version, platform, language and font environment',()=>{
  const [desktop,other]=review.targets;
  const profile=target=>docxLayoutTarget(target);
  assert.strictEqual(profile(desktop),docxLayoutProfiles.desktop);
  for(const t of [other,{...desktop,version:desktop.version+'.1'},{...desktop,language:'en-US'},
    {...desktop,fonts:'other'},{...desktop,platform:'other'}])
    assert.strictEqual(profile(t),docxLayoutProfiles.standard);
});
