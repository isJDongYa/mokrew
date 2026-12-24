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
import { readFileSync, writeFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import {channel} from 'node:diagnostics_channel';

const checkFiles = documentCheck('docx', 'projection-edges');

// Fail at the actual compiler, independently of the diagnostics emitted by a session.
const gate=Symbol.for('mokrew.docx.test-compile');
let forbidden=false;
const calls=[];
globalThis[gate]=name=>{
  calls.push(name);
  if(forbidden)throw new Error('Unexpected DOCX compilation: '+name);
};
const hook=registerHooks({load(url,context,next){
  const result=next(url,context);
  if(!url.endsWith('/docxRuntime/compiler/package.js'))return result;
  const source=Buffer.from(result.source).toString().replace(/export function (compileDocx\w+)\([^\n]*?\) \{/gu,
    (header,name)=>header+'\nglobalThis[Symbol.for("mokrew.docx.test-compile")]("'+name+'");');
  return {...result,source};
}});
const { createDocxDocumentSession:open }=await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxAgentView }=await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');
hook.deregister();
const input=checkFiles.fixtures;
const file=name=>readFileSync(join(input,name));
const load=name=>open(name,file(name));
const output=checkFiles.output;
function record(name,data){

  writeFileSync(join(output,name),name.endsWith('.json')?JSON.stringify(data,null,2):data);
}
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const read=(s,q)=>readDocxAgentView(s.ast(),q).word;

test('DOCX-K-052 the renderer and scoped Agent resource IDs yield the same bytes with native compilation disabled',()=>{
  const picture='docx-23-valve-marker-pictures.docx',font='docx-14-embedded-font-and-paragraph-flow.docx';
  const s=load(picture),f=load(font),fresh=file('docx-72-berth-route.png');
  const archive=unzipSync(file(font)),values=[];
  function resource(doc,id,expected){
    const selected=read(doc,{scope:'resources'}).items.find(r=>r.path===id);
    assert.ok(selected,id);
    const a=doc.readPreviewResource(selected.id).bytes;
    const b=doc.readPreviewResource(id).bytes;
    assert.equal(digest(a),digest(expected));
    assert.equal(digest(b),digest(expected));
    a.fill(0);
    assert.equal(digest(doc.readPreviewResource(id).bytes),digest(b));
    values.push({id,bytes:b.length,sha256:digest(b)});
  }
  function image(drawingId,expected){
    const picture=read(s,{scope:'drawings',id:drawingId}).item;
    const painted=s.preview().word.blocks.flatMap(p=>p.runs??[]).find(r=>r.image?.drawingId===drawingId).image;
    assert.equal(painted.resourceId,picture.resourceId);
    resource(s,painted.resourceId,expected);
  }
  const first=unzipSync(file(picture))['word/media/image1.png'];
  calls.length=0;
  forbidden=true;
  try {
    image('1',first);
    const old=s.ast();
    const change={kind:'word.replaceImage',drawingId:'1',fileName:'fresh.png',mimeType:'image/png',base64:fresh.toString('base64')};
    s.apply(change);
    image('1',fresh); image('2',first);
    assert.ok(s.undo());assert.strictEqual(s.ast(),old);image('1',first);
    assert.ok(s.redo());image('1',fresh);
    const fonts=f.preview().word.fonts.flatMap(font=>font.embeddings??[]);
    assert.ok(fonts.length>=3);
    for(const {resourceId,fontKey} of fonts){
      const bytes=Buffer.from(archive[resourceId]);
      const key=Buffer.from(fontKey.replace(/[{}-]/gu,''),'hex').reverse();
      for(let i=0;i<32;i++)bytes[i]^=key[i%16];
      resource(f,resourceId,bytes);
    }
    assert.deepEqual(calls,[]);
  } finally { forbidden=false }
  const bytes=s.save();
  assert.ok(calls.includes('compileDocxArchive'),'probe must fire on save');
  record('k052-resource-reads.json',{values,compilerCallsDuringRead:[],save:[...calls]});
  s.close();f.close();
  const cold=open(picture,bytes);
  assert.equal(digest(cold.readPreviewResource(read(cold,{scope:'drawings',id:'1'}).item.resourceId).bytes),digest(fresh));
  cold.close();
});

test('DOCX-K-087 direct and inherited colors in body, table and header across a base style edit',()=>{
  const name='docx-18-named-style-inheritance.docx',source=load(name);
  source.apply({kind:'word.editPageStory',action:'setText',story:'header',sectionId:'word:section:0',type:'default',
    paragraph:0,slot:0,text:'表格同源页眉'});
  const firstCell=w=>w.blocks.find(b=>b.rows).rows[0].cells[0].blocks[0];
  source.apply({kind:'word.setParagraphFormat',paragraphId:firstCell(source.ast().word).id,paragraphFormat:{styleId:'TransferNote'}});
  const parts=unzipSync(source.save()),header='word/header1.xml';
  source.close();
  parts[header]=strToU8(strFromU8(parts[header]).replace('<w:p>','<w:p><w:pPr><w:pStyle w:val="TransferNote"/></w:pPr>'));
  const s=open(name,zipSync(parts));
  const snapshot=doc=>{
    const w=doc.ast().word;
    const affected=[...w.blocks.filter(b=>b.styleId==='TransferNote'),firstCell(w),w.sections[0].headers[0].blocks[0]];
    assert.equal(affected.length,4);
    assert.ok(affected.every(p=>p.styleId==='TransferNote'));
    return {runs:affected.map(p=>p.runs.map(r=>r.color)),other:w.blocks.filter(p=>p.styleId==='Heading1').map(p=>p.runs)};
  };
  const before=snapshot(s);
  assert.deepEqual(before.runs,[['#234E6E','#AD3131','#234E6E'],['#234E6E'],['#234E6E'],['#234E6E']]);
  const start=s.ast();
  s.apply({kind:'word.updateStyle',styleId:'MeasurementBase',runFormat:{color:'#B44918'}});
  const expected={...before,runs:before.runs.map(list=>list.map(c=>c==='#234E6E'?'#B44918':c))};
  assert.deepEqual(snapshot(s),expected);
  assert.ok(s.undo());assert.strictEqual(s.ast(),start);assert.deepEqual(snapshot(s),before);
  assert.ok(s.redo());assert.deepEqual(snapshot(s),expected);
  const bytes=s.save();
  s.close();
  const cold=open(name,bytes);
  assert.deepEqual(snapshot(cold),expected);cold.close();
  for(const path of ['word/document.xml',header])assert.deepEqual(unzipSync(bytes)[path],parts[path]);
  record('k087-styles.docx',bytes);
  record('k087-styles.json',{before,after:expected});
});

test('DOCX-K-231 freeze the save identity before a compiler callback switches documents and types',()=>{
  const name='docx-04-multilingual-formatting.docx',other=load(name);
  const first=doc=>doc.ast().word.blocks[1];
  const edit=(doc,text)=>doc.apply({kind:'word.editTextSelection',paragraphId:first(doc).id,startOffset:1,endOffset:1,text});
  const events=channel('mokrew.docx.engine'),results=[];
  for(const nested of [false,true]){
    const s=load(name),r=edit(s,'甲'), frozen=first(s).text;
    let newer,next;
    function during(message){
      if(message.stage!=='compile-archive')return;
      events.unsubscribe(during);
      edit(other,'丙');
      next=edit(s,'乙');
      if(nested)newer=s.serialize();
    }
    let output;
    events.subscribe(during);
    try{output=s.serialize()}finally{events.unsubscribe(during)}
    assert.ok(next && next.stateId!==r.stateId);
    const warm=first(s).text;
    const saved=open(name,output);
    assert.equal(first(saved).text,frozen);saved.close();
    assert.notEqual(frozen,warm);
    const savedRevision = s.outputReceipt(output);
    assert.throws(()=>other.acceptSaved(savedRevision),/Unknown DOCX output/u);
    if(nested){
      const current=open(name,newer);
      assert.equal(first(current).text,warm);current.close();
      s.acceptSaved(s.outputReceipt(newer));
    }
    s.acceptSaved(savedRevision);
    assert.equal(s.state().savedStateId,nested?next.stateId:r.stateId);
    assert.equal(s.state().dirty,!nested);
    assert.equal(first(s).text,warm);
    results.push({nested,frozen,live:warm,state:s.state(),frozenId:r.stateId,liveId:next.stateId});
    assert.ok(s.undo());assert.equal(s.state().dirty,nested);
    assert.ok(s.redo());assert.equal(s.state().dirty,!nested);
    s.close();
  }
  other.close();
  record('k231-frozen-save.json',results);
});

test('DOCX-K-091 insert, remove, promote and demote in an authored three-level list',()=>{
  const name='docx-19-operating-procedures-numbering.docx',s=load(name);
  const baseline=['1.','1.A)','i.','ii.','1.B)','2.','2.A)','iii.'];
  const traces=[];
  const inspect=(doc,markers)=>{
    const rows=doc.ast().word.blocks.slice(4,4+markers.length);
    assert.deepEqual(rows.map(p=>p.listMarker.text),markers);
    for(const p of rows){
      assert.equal(p.paragraphFormat.hangingIndent,21);
      assert.equal(p.paragraphFormat.leftIndent,(p.numberingLevel+1)*24);
      assert.equal(p.text,p.runs.map(r=>r.text).join(''));
      assert.equal(read(doc,{scope:'paragraph',id:p.id}).text,p.text);
      assert.ok(!p.text.startsWith(p.listMarker.text));
    }
    traces.push(rows.map(p=>[p.id,p.listMarker.text,p.numberingLevel,p.paragraphFormat.leftIndent,p.paragraphFormat.hangingIndent]));
  };
  const {blocks}=s.ast().word;
  const startParagraphId=blocks[5].id,paragraphId=blocks[6].id,newParagraphId='word:para:17200019';
  const promote=delta=>({kind:'word.editList',action:'level',startParagraphId,delta});
  let previous=baseline;
  inspect(s,baseline);
  for(const [command,markers] of [
    [{kind:'word.splitAtSelection',paragraphId,newParagraphId,startOffset:7,endOffset:7},
     ['1.','1.A)','i.','ii.','iii.','1.B)','2.','2.A)','iv.']],
    [{kind:'word.joinParagraphs',paragraphId,nextParagraphId:newParagraphId},baseline],
    [promote(-1),['1.','2.','i.','ii.','2.A)','3.','3.A)','iii.']],
    [promote(1),baseline],
    [promote(1),['1.','i.','ii.','iii.','1.A)','2.','2.A)','iv.']],
  ]){
    const old=s.ast();
    assert.ok(s.apply(command).changed);inspect(s,markers);
    assert.ok(s.undo());assert.strictEqual(s.ast(),old);inspect(s,previous);
    assert.ok(s.redo());inspect(s,markers);
    const file=s.save(), cold=open(name,file);
    inspect(cold,markers);cold.close();
    record('list-'+traces.length+'.docx',file);
    previous=markers;
  }
  record('k091-numbering.json',traces);
  s.close();
});
