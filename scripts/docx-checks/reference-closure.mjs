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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'reference-closure');
// WC-104/105/106/111. Exercise the real document and Agent routes against
// fixture copies. Only the negative stale-plan probe enters the native writer.
import assert from 'node:assert/strict';
import {before,after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import { join } from 'node:path';
import {unzipSync,zipSync} from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { prepareDocxCommand } = await installed('growth.document.docx/dist/engine/docxRuntime/editor/commands.js');
const { editDocxParts } = await installed('growth.document.docx/dist/engine/docxRuntime/editor/transaction.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const docs={D011:'docx-04-multilingual-formatting.docx',D012:'docx-05-tracked-changes-comments.docx'};
const source=checkFiles.fixtures;
const input=key=>readFileSync(join(source,docs[key]));
const sha=data=>createHash('sha256').update(data).digest('hex');
const main='word/document.xml';
const fixtures=Object.fromEntries(Object.keys(docs).map(k=>[k,{name:docs[k],sha:sha(input(k))}]));
const log={tree:buildId(),fixtures,edits:[],refused:[],plans:[]};
const text=s=>'<w:r><w:t>'+s+'</w:t></w:r>';
const para=content=>'<w:p>'+content+'</w:p>';
const start=(name,id)=>'<w:bookmarkStart w:name="'+name+'" w:id="'+id+'"/>';
const end=id=>'<w:bookmarkEnd w:id="'+id+'"/>';
const field=s=>para('<w:fldSimple w:instr="'+s+'">'+text('OLD')+'</w:fldSimple>');
const code=part=>'<w:r><w:instrText xml:space="preserve">'+part+'</w:instrText></w:r>';
const tag=type=>'<w:r><w:fldChar w:fldCharType="'+type+'"/></w:r>';
const link=(anchor,caption)=>'<w:hyperlink w:anchor="'+anchor+'">'+text(caption)+'</w:hyperlink>';
function sample(){
  const parts=unzipSync(input('D011'));
  const body=para(start('Gauge',410)+text('North')+end(410))+para(start('Reserve',411)+text('South')+end(411))
    +field('REF Reserve')+field('REF Gauge')
    +para(tag('begin')+code(' REF &quot;Ga')+code('uge&quot; \\h ')+tag('separate')+text('OLD')+tag('end'))
    +para(link('Gauge','Jump')+link('gAuGe','Mixed')+link('Reserve','Other'))
    +field('HYPERLINK \\l &quot;Gauge&quot;');
  const xml=Buffer.from(parts[main]).toString();
  assert.ok(xml.includes('<w:body>'));
  parts[main]=Buffer.from(xml.replace('<w:body>','<w:body>'+body));
  return Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
}
const fields=w=>w.fields.filter(f=>w.blocks.slice(2,7).some(p=>p.id===f.paragraphId));
const update={kind:'word.refreshFields',report:true};
const roleName='GaugeWest';

const workspaceDir=realpathSync(mkdtempSync(join(tmpdir(),'docx-refs-')));
const project=join(workspaceDir,'copies');
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
let runtime,workspace;
before(async()=>{
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(workspaceDir,'home');
  mkdirSync(project);
  runtime=new RunningTree(join(workspaceDir,'runtime'));
  workspace=(await runtime.dispatch('workspace.add',{path:project,name:'Reference copies'})).id;
});
after(async()=>{
  try{
    for(const [key,value] of Object.entries(fixtures))assert.equal(sha(input(key)),value.sha);
    {
      mkdirSync(checkFiles.output,{recursive:true});
      writeFileSync(join(checkFiles.output,'references.json'),JSON.stringify(log,null,2)+'\n');
    }
  }finally{
    await runtime?.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(workspaceDir,{recursive:true,force:true});
  }
});
const simpleMarks=items=>items.map(({id,name,startParagraphId,startOffset,endParagraphId,endOffset})=>
  ({id,name,startParagraphId,startOffset,endParagraphId,endOffset}));
const body=w=>w.blocks.map(p=>p.text);
const hrefs=p=>p.runs.filter(r=>r.href).map(r=>r.href);
const projectWord=w=>({
  text:body(w),markers:simpleMarks(w.bookmarks),
  fields:w.fields.map(f=>[f.id,f.instruction,f.result,f.href]),
  links:w.blocks.map(p=>p.runs?hrefs(p):[]),
  notes:w.comments.map(c=>[c.id,c.text,c.startParagraphId,c.startOffset,c.endParagraphId,c.endOffset]),
  revisions:w.revisions.map(r=>[r.id,r.type,r.text]),
});
const digest=data=>sha(JSON.stringify(data));

async function run(testId,bytes,scenario){
  for(const actor of ['editor','agent']){
    const path=join(project,testId+'-'+actor+'.docx');
    writeFileSync(path,bytes);
    const call=(action,args)=>runtime.dispatch('document.'+action,{workspace,...args});
    let id;
    const attach=async()=>{
      ({id}=await call('open',{path,editor:true}));
      await call('mode',{id,edit:true});
    };
    await attach();
    const native=()=>runtime.tree.startById('mokrew.document.docx').get(id).native;
    const status=()=>call('status',{id});
    const invoke=async(name,args)=>{
      let result=await runtime.dispatch('tool.invoke',{workspace,name,input:{id,...args}});
      if(result.detailResource)result=JSON.parse(runtime.resources.bytes(result.detailResource).toString());
      if(!result.ok)throw new Error(result.text);
      return JSON.parse(result.text);
    };
    const read=async(scope,key)=>{
      const obj=await invoke('document_read',{word:{scope,...(key?{id:key}:{limit:100})}});
      assert.deepEqual(obj.source,{kind:'session',id,revision:(await status()).revision});
      return obj.content.word;
    };
    const states=[];
    async function view(){
      const s=await status(),ast=native().ast(),w=ast.word;
      const editor=await call('preview',{id});
      assert.equal(editor.document.revision,s.revision);
      const projection=projectWord(w);
      assert.deepEqual(projectWord(editor.content.word),projection);
      const marks=await read('bookmarks');
      assert.deepEqual(simpleMarks(marks.items),projection.markers);
      const problems=[];
      if(testId!=='WC-104'){
        const visible=await read('fields');
        const p=await read('paragraph',w.blocks[5].id);
        assert.deepEqual(hrefs(p),hrefs(w.blocks[5]));
        for(const f of fields(w)){
          const item=visible.items.find(x=>x.id===f.id);
          assert.equal(item.instruction,f.instruction);
          const detail=await read('fields',item.id);
          assert.equal(detail.field.instruction,f.instruction);
          assert.equal(detail.field.result,f.result);
          if(detail.dependencies.problem)problems.push([f.id,detail.dependencies.problem]);
        }
      }
      assert.strictEqual(native().ast(),ast);
      states.push({revision:s.revision,cursor:s.cursor,dirty:s.dirty,digest:digest(projection),problems});
      return {body:(await read('body')).items,marks:marks.items,word:w,problems,ast};
    }
    try{
      const original=native().ast(),initial=await status();
      const edit=(command,revision=initial.revision)=>actor==='agent'
        ?invoke('document_edit',{command,revision}):call('command',{id,command,revision});
      const reject=async(command,pattern,revision=initial.revision)=>{
        const before=await status(),snapshot=native().ast();
        await assert.rejects(edit(command,revision),error=>{
          assert.match(error.message,pattern);
          log.refused.push({testId,actor,kind:command.kind,message:error.message.slice(0,160)});
          return true;
        });
        assert.strictEqual(native().ast(),snapshot);
        assert.deepEqual(await status(),before);
        assert.equal(sha(readFileSync(path)),sha(bytes));
      };
      const source=await view();
      const {command,check,xml,post}=await scenario(source,reject);
      const receipt=await edit(command);
      const live=await status(),changed=native().ast();
      assert.equal(receipt.change.origin,actor);
      assert.equal(receipt.change.baseRevision,initial.revision);
      assert.equal(live.cursor,initial.cursor+1);
      assert.equal(live.revision,initial.revision+1);
      assert.equal(live.dirty,true);
      assert.notStrictEqual(changed,original);
      const details=check(await view());
      if(post)await post(reject,live.revision);
      await reject(command,/版本|revision|过期/iu);
      const undo=await call('command',{id,direction:'undo',revision:live.revision});
      assert.strictEqual(native().ast(),original);
      assert.equal(undo.dirty,false);
      assert.equal(sha(native().serialize()),sha(bytes));
      await view();
      const redo=await call('command',{id,direction:'redo',revision:undo.revision});
      assert.strictEqual(native().ast(),changed);
      assert.deepEqual(check(await view()),details);
      const saved=await call('save',{id,revision:redo.revision});
      const disk=readFileSync(path);
      assert.equal(saved.version,sha(disk));
      const a=unzipSync(bytes),b=unzipSync(disk);
      const changes=[...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||sha(a[k])!==sha(b[k]));
      assert.deepEqual(changes,[main]);
      assert.deepEqual(receipt.change.changedParts,changes);
      xml(Buffer.from(b[main]).toString());
      await call('discard',{id});
      id=undefined;
      await attach();
      assert.notStrictEqual(native().ast(),changed);
      assert.deepEqual(check(await view()),details);
      assert.equal(states[0].digest,states[2].digest);
      assert.notEqual(states[0].digest,states[1].digest);
      for(const n of [3,4])assert.equal(states[n].digest,states[1].digest);
      assert.equal(states[4].dirty,false);
      log.edits.push({testId,actor,command,source:sha(bytes),output:sha(disk),states,details,changes});
    }finally{if(id)await call('discard',{id})}
  }
}

test('WC-104 reverse range, conflicting name and identity, out of bounds',()=>run('WC-104',input('D012'),async(source,reject)=>{
  const a=source.body[1].id,b=source.body[3].id;
  const command={kind:'word.insertBookmark',name:'ReviewRange',startParagraphId:b,startOffset:17,endParagraphId:a,endOffset:4};
  await reject({...command,endOffset:-1},/offset|范围/iu);
  await reject({...command,name:'1bad'},/invalid|名称/iu);
  const mark={id:'0',name:command.name,startParagraphId:a,startOffset:4,endParagraphId:b,endOffset:17};
  return {command,check({word}){
    assert.deepEqual(simpleMarks(word.bookmarks),[mark]);
    assert.deepEqual(projectWord(word),{...projectWord(source.word),markers:[mark]});
    return mark;
  },async post(fail,revision){
    for(const name of ['ReviewRange','reviewrange'])await fail({...command,name},/exists|重复/iu,revision);
    await fail({...command,name:'NewName',bookmarkId:'0'},/already|重复/iu,revision);
  },xml(raw){
    const start=raw.match(/<w:bookmarkStart\b[^>]*>/gu),end=raw.match(/<w:bookmarkEnd\b[^>]*>/gu);
    assert.equal(start.length,1);assert.equal(end.length,1);
    assert.ok(raw.indexOf(start[0])<raw.indexOf(end[0]));
    for(const tag of [start[0],end[0]])assert.match(tag,/w:id="0"/u);
    assert.match(start[0],/w:name="ReviewRange"/u);
  }};
}));

test('WC-105 rename simple and split REF, mixed-case internal anchors and local HYPERLINK',()=>run('WC-105',sample(),async(source,reject)=>{
  const command={kind:'word.renameBookmark',bookmarkId:source.marks[0].id,name:roleName};
  await reject({...command,name:'reserve'},/重复|exists/iu);
  await reject({...command,bookmarkId:'77'},/不存在|missing/iu);
  return {command,check({word,problems}){
    const output=simpleMarks(word.bookmarks),expected=simpleMarks(source.word.bookmarks);
    expected[0].name=roleName;
    assert.deepEqual(output,expected);
    assert.deepEqual(problems,[]);
    assert.deepEqual(body(word),body(source.word));
    const instructions=fields(word).map(f=>f.instruction);
    assert.deepEqual(instructions,['REF Reserve','REF GaugeWest','REF "GaugeWest" \\h','HYPERLINK \\l "GaugeWest"']);
    const links=hrefs(word.blocks[5]);
    assert.deepEqual(links,['#GaugeWest','#GaugeWest','#Reserve']);
    assert.deepEqual(fields(word).slice(2).map(f=>f.href),['#GaugeWest','#GaugeWest']);
    return {instructions,links};
  },xml(raw){
    assert.equal(raw.match(/w:anchor="GaugeWest"/gu).length,2);
    assert.equal(raw.match(/w:anchor="Reserve"/gu).length,1);
    assert.match(raw,/w:name="GaugeWest"/u);
    assert.doesNotMatch(raw,/w:name="Gauge"|w:anchor="gAuGe"/u);
  }};
}));

test('WC-106 delete a referenced bookmark preserving body and stale caches with missing target',()=>run('WC-106',sample(),async(source,reject)=>{
  const command={kind:'word.deleteBookmark',bookmarkId:source.marks[0].id};
  await reject({...command,bookmarkId:'28'},/missing|不存在/iu);
  return {command,check({word,problems,ast}){
    const before=projectWord(source.word);
    assert.deepEqual(projectWord(word),{...before,markers:before.markers.slice(1)});
    assert.deepEqual(problems,fields(word).slice(1,3).map(f=>[f.id,'field-bookmark-missing']));
    const data=prepareDocxCommand(ast,
      {...update,fieldIds:fields(word).slice(1,3).map(f=>f.id)});
    assert.ok(data.skipWrite);
    assert.deepEqual(data.diagnostics.map(d=>d.reason),['field-bookmark-missing','field-bookmark-missing']);
    return {retained:body(word).slice(0,7),missing:problems};
  },async post(fail,revision){
    await fail(command,/missing|不存在/iu,revision);
  },xml(raw){
    assert.doesNotMatch(raw,/<w:bookmark(?:Start|End)\b[^>]*w:id="410"/u);
    assert.match(raw,/w:bookmarkStart\b[^>]*w:id="411"/u);
    assert.match(raw,/w:anchor="Gauge"/u);
    assert.ok(raw.includes('North'));
  }};
}));

test('WC-111 editor and Agent must use public refresh, never submit internal plans',()=>run('WC-111',sample(),async(source,reject)=>{
  await reject({kind:'word.applyFieldEdits',edits:[]},/field edit or refresh|not permitted|不支持|未知|不允许|非法|未开放|unsupported/iu);
  return {command:update,check({word}){
    assert.deepEqual(simpleMarks(word.bookmarks),simpleMarks(source.word.bookmarks));
    const updated=fields(word);
    assert.deepEqual(updated.map(f=>f.result),['South','North','North','OLD']);
    assert.deepEqual(updated.map(f=>f.instruction),fields(source.word).map(f=>f.instruction));
    return updated.map(({id,instruction,result})=>({id,instruction,result}));
  },xml(raw){
    assert.ok(raw.includes('REF Gauge'));
    const native=raw.match(/<w:p(?: |>)[\s\S]*?<\/w:p>/gu).slice(0,7);
    assert.equal(native.length,7);
    for(const i of [0,3,4])assert.match(native[i],/>North</u);
    assert.match(native[2],/>South</u);
  }};
}));

test('WC-111 stale field plan is refused even for changed bookmark text without an instruction edit',()=>{
  const bytes=sample();
  for(const issue of ['new instruction','new source','detached']){
    const s=open('Stale.docx',bytes);
    try{
      const base=s.ast(),plan=prepareDocxCommand(base,update).writeCommand;
      assert.equal(plan.kind,'word.applyFieldEdits');
      assert.deepEqual(plan.edits.map(e=>e.changes.result),['South','North','North']);
      const unchanged=fields(base.word).map(f=>f.instruction);
      const change=issue==='new instruction'
        ? {kind:'word.updateField',fieldId:fields(base.word)[2].id,instruction:'REF Reserve'}
        : {kind:'word.editTextSelection',paragraphId:base.word.blocks[0].id,startOffset:1,endOffset:2,text:'A'};
      if(issue!=='detached'){
        assert.equal(s.apply(change).changed,true);
        assert.ok(s.undo()&&s.ast()===base);
        assert.ok(s.redo());
      }
      const snapshot=s.ast(),history=s.state(),prior=s.serialize();
      const codes=fields(snapshot.word).map(f=>f.instruction);
      if(issue==='new instruction')assert.equal(codes[2],'REF Reserve');
      else assert.deepEqual(codes,unchanged);
      const stale=issue==='detached'?structuredClone(plan):plan;
      assert.throws(()=>editDocxParts(snapshot,readOoxmlArchive(bytes),stale),/field edit plan is stale or invalid/u);
      assert.throws(()=>s.apply(stale),/field edit or refresh/u);
      assert.strictEqual(s.ast(),snapshot);
      assert.deepEqual(s.state(),history);
      assert.equal(sha(s.serialize()),sha(prior));
      const result=s.apply(update);
      assert.equal(result.changed,true);
      const current=s.ast();
      const expected=issue==='new instruction'?['South','North','South','OLD']
        : issue==='new source'?['South','NArth','NArth','OLD']:['South','North','North','OLD'];
      assert.deepEqual(fields(current.word).map(f=>f.result),expected);
      assert.ok(s.undo()&&s.ast()===snapshot);
      assert.ok(s.redo()&&s.ast()===current);
      const output=s.save();
      s.close();
      const cold=open('Reopen.docx',output);
      try{
        assert.deepEqual(fields(cold.ast().word).map(f=>f.instruction),codes);
        assert.deepEqual(fields(cold.ast().word).map(f=>f.result),expected);
        log.plans.push({issue,prior:sha(prior),refused:'stale or invalid',instructions:codes,outputs:expected,sha:sha(output)});
      }finally{cold.close()}
    }finally{s.close()}
  }
});
