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
import { installed } from './document-check.mjs';
import { fixtureFiles, fixtureTools } from './document-service-fixture.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import * as fs from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync,zipSync } from 'fflate';
const { createXlsxDocumentSession } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { Documents } = await installed('growth.documents/dist/documents.js');
const { Store, atomicWrite, atomicWriteNew } = await installed('storage/dist/index.js');
const { create } = await installed('growth.document.xlsx/dist/format.js');

const samples=join(resolve(process.argv[2] ?? '../../test_echo_code/test1'),'__echoink_document_fixtures__','xlsx');
const second='workbook:sheet:2';
const range={scope:'range',sheetId:second,range:'B4:B6',limit:1};
async function fixture(t, minimal=false) {
  const root=fs.mkdtempSync(join(tmpdir(),'mokrew-xlsx-race-'));
  const path=join(root,'current.xlsx');
  fs.copyFileSync(join(samples,'xlsx-05-formula-references-and-errors.xlsx'),path);
  const sourcePath=join(root,'source.xlsx');
  if(minimal==='transfer') {
    fs.copyFileSync(join(samples,'xlsx-104-worksheet-copy-target.xlsx'),path);
    fs.copyFileSync(join(samples,'xlsx-104-worksheet-copy-source.xlsx'),sourcePath);
  } else if (minimal) {
    const parts=unzipSync(fs.readFileSync(path));
    parts['xl/workbook.xml']=Buffer.from(Buffer.from(parts['xl/workbook.xml']).toString()
      .replace('name="Inputs"','name="明细"').replace('name="Calculations"','name="汇总"'));
    const sheet=xml=>Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">'+xml+'</row></sheetData></worksheet>');
    parts['xl/worksheets/sheet2.xml']=sheet('<c r="A1"><v>2</v></c><c r="B1"><f>A1*3</f><v>6</v></c>');
    parts['xl/worksheets/sheet1.xml']=sheet('<c r="A1"><f>明细!B1+1</f><v>7</v></c>');
    fs.writeFileSync(path,zipSync(parts));
  }
  const store=new Store(join(root,'data'));
  const  provider=create();
  const context={callId:'read',session:{id:'alice',workspaceId:'book',turns:[]},signal:new AbortController().signal};
  const documents=new Documents(store,{},{
    path:(_,file)=>{if(file!==path && file!==sourcePath) throw new Error('Outside authorization');return file;},
    plan:(_context,_retry,execute)=>({execute}),
  },fixtureFiles({...fs,atomicWrite,atomicWriteNew}),{},()=>provider,()=>context);
  const tools = fixtureTools(documents, 'xlsx');
  t.after(async()=>{await documents.close();store.close();fs.rmSync(root,{recursive:true,force:true})});
  const {id}=await documents.open({path},context);
  await documents.mode(id,true);
  const invoke=async(name,input,ctx=context)=>(await (await tools.get(name).prepare(input,ctx)).execute()).value;
  const read=(xlsx,ctx)=>invoke('document_read',{id,xlsx},ctx);
  const modify=(value,revision)=>documents.command(id,{revision,command:{kind:'sheet.setCell',sheet:second,cell:'B4',value}});
  return {documents,path,sourcePath,id,invoke,read,modify,context,provider};
}

function pauseProjection(provider) {
  const project=provider.project.bind(provider);
  const started=Promise.withResolvers(),resume=Promise.withResolvers();
  provider.project=async (...args)=>{
    const result=await project(...args);
    provider.project=project;
    started.resolve();
    await resume.promise;
    return result;
  };
  return {started:started.promise,resume:resume.resolve};
}

test('XLSX-K-152/156/157/159 live reads reject stale excerpts, other sessions, changed scopes and concurrent edits',async t=>{
  const {documents,path,id,read,modify,invoke,context,provider}=await fixture(t);
  const prior=await read(range);
  const reference={kind:'document',documentId:id,revision:prior.document.revision,version:prior.document.version,
    anchor:{format:'xlsx',sheet:second,ranges:['B4']}};
  const selected=await documents.readReferenceSelection(reference,context,true,true);
  assert.equal(selected.excerpt,'12');
  const foreign={...context,session:{...context.session,id:'bob'}};
  await assert.rejects(read(range,foreign),/当前会话/u);
  await assert.rejects(invoke('document_read',{path:join(path,'..','other.xlsx')}),/Outside authorization/u);
  await assert.rejects(read({...range,range:'B5:B6',cursor:prior.content.xlsx.nextCursor}),/重新读取第一页/u);
  const search={scope:'search',query:'1',limit:1};
  const matches=await read(search);
  assert.ok(matches.content.xlsx.nextCursor);
  await assert.rejects(read({...search,query:'2',cursor:matches.content.xlsx.nextCursor}),/重新读取第一页/u);
  const pause=pauseProjection(provider);
  const old=read(range);
  await pause.started;
  await modify(34,prior.document.revision);
  pause.resume();
  await assert.rejects(old,/版本已更改/u);
  await assert.rejects(documents.readReferenceSelection(selected,context,true,true),/选区已失效/u);
  const after=await read(range);
  assert.equal(after.content.xlsx.items[0].value,34);
  assert.equal(after.content.xlsx.origin.revision,after.document.revision);
  const saved=pauseProjection(provider);
  const disk=invoke('document_read',{path,xlsx:range});
  await saved.started;
  fs.copyFileSync(join(samples,'xlsx-04-tables-validation-review.xlsx'),path);
  saved.resume();
  await assert.rejects(disk,/已保存的工作簿已更改/u);
  assert.equal((await read(range)).content.xlsx.items[0].value,34);
});

test('XLSX-K-015/016/123/125 revision race, simultaneous retries, undo and redo across the tool and the editor',async t=>{
  const {read,modify,invoke,documents,id}=await fixture(t);
  const {revision}= (await read(range)).document;
  const race=await Promise.allSettled([modify(11,revision),modify(22,revision)]);
  assert.equal(race.filter(item=>item.status==='fulfilled').length,1);
  const first=await read(range);
  assert.equal(first.document.revision,revision+1);
  const change={id,revision:first.document.revision,requestId:'single',command:{kind:'sheet.setCell',sheet:second,cell:'B4',value:33}};
  const pair=await Promise.all([invoke('document_edit',change),invoke('document_edit',change)]);
  assert.equal(pair.filter(reply=>reply.replayed).length,1);
  assert.equal((await read(range)).document.revision,revision+2);
  await documents.command(id,{direction:'undo',revision:revision+2});
  assert.equal((await read(range)).content.xlsx.items[0].value,first.content.xlsx.items[0].value);
  await assert.rejects(invoke('document_edit',{...change,requestId:'stale'}),/当前文档版本/u);
  await documents.command(id,{direction:'redo',revision:revision+3});
  assert.equal((await read(range)).content.xlsx.items[0].value,33);
  await documents.command(id,{direction:'undo',revision:revision+4});
  await documents.command(id,{direction:'undo',revision:revision+5});
  assert.equal((await read(range)).content.xlsx.items[0].value,12);
  assert.equal((await read(range)).content.xlsx.origin.dirty,false);
});

test('XLSX-V01 two sheets, native editor and Agent use one workbook through redo, save and independent reopen',async t=>{
  const {read,id,path,documents,invoke,provider}=await fixture(t,true);
  const first='workbook:sheet:1';
  const original=fs.readFileSync(path);
  const source={scope:'cell',sheetId:second,cell:'A1'};
  const output={scope:'cell',sheetId:first,cell:'A1'};
  const set=value=>({kind:'sheet.setCell',sheet:second,cell:'A1',value});
  const verify=async (value)=>{
    const row=await read({scope:'range',sheetId:second,range:'A1:B1'});
    const total=await read({...output,snapshot:row.content.xlsx.snapshot});
    assert.deepEqual(row.content.xlsx.items.map(c=>c.value),[value,value*3]);
    assert.equal(total.content.xlsx.cell.formula.text,'明细!B1+1');
    assert.equal(total.content.xlsx.cell.value,value*3+1);
    const grid=await provider.project(id,{view:'grid',sheet:first,rowStart:1,rowCount:1,columnStart:1,columnCount:1});
    assert.equal(Number(grid.rows[0].cells[0].value),value*3+1);
    t.diagnostic(JSON.stringify({revision:row.document.revision,dirty:row.content.xlsx.origin.dirty,
      values:[value,value*3,total.content.xlsx.cell.value]}));
    return row.document.revision;
  };
  const revision=await verify(2);
  await documents.command(id,{revision,command:set(4)});
  const edited=await verify(4);
  assert.equal(edited,revision+1);
  const saved=await invoke('document_read',{path,xlsx:source});
  assert.equal(saved.content.xlsx.cell.value,2);
  assert.equal(saved.document.revision,undefined);
  await invoke('document_edit',{id,revision:edited,requestId:'set-five',command:set(5)});
  assert.equal(await verify(5),revision+2);
  await documents.command(id,{revision:revision+2,direction:'undo'});
  assert.equal(await verify(4),revision+3);
  await documents.command(id,{revision:revision+3,direction:'redo'});
  assert.equal(await verify(5),revision+4);
  assert.deepEqual(fs.readFileSync(path),original);
  await documents.save(id);
  await verify(5);
  const reopened=await invoke('document_read',{path,xlsx:output});
  assert.equal(reopened.content.xlsx.cell.value,16);
  assert.equal((await read(source)).content.xlsx.origin.dirty,false);
  const standalone=createXlsxDocumentSession('local.xlsx',original);
  standalone.apply(set(4));standalone.apply(set(5));
  assert.equal(standalone.readWorkbookView({view:'xlsx-agent-ast',selector:output}).xlsx.cell.value,16);
  assert.deepEqual(standalone.serialize(),fs.readFileSync(path));
});

test('XLSX-K-016 a receipt expires after 128 later successes without authorizing its old revision',async t=>{
  const {read,id,invoke}=await fixture(t);
  const revision=(await read(range)).document.revision;
  const first={id,revision,requestId:'original',command:{kind:'sheet.setCell',sheet:second,cell:'B4',value:42}};
  const committed=await invoke('document_edit',first);
  const replay=await invoke('document_edit',{...first,command:{value:42,cell:'B4',sheet:second,kind:'sheet.setCell'}});
  assert.equal(replay.replayed,true);
  for(let n=0;n<128;n++) {
    const noop=await invoke('document_edit',{...first,requestId:'no-op-'+n,revision:committed.revision});
    assert.equal(noop.revision,committed.revision);
  }
  await assert.rejects(invoke('document_edit',first),/当前文档版本/u);
  assert.equal((await read(range)).content.xlsx.items[0].value,42);
});
test('XLSX-K-079/129 copy between two open workbooks validates both revisions, isolates history and records actors',async t=>{
  const {documents,id,invoke,context,sourcePath,provider}=await fixture(t,'transfer');
  const {id:sourceId}=await documents.open({path:sourcePath},context);
  const revision=documents.get(id).revision, sourceRevision=documents.get(sourceId).revision;
  const command={kind:'workbook.copyWorksheetFrom',sourceId,sourceRevision,sheetId:'workbook:sheet:1'};
  await assert.rejects(invoke('document_edit',{id,revision,command:{...command,sourceRevision:sourceRevision+1}}),/来源工作簿已更改/u);
  await assert.rejects(invoke('document_edit',{id,revision:revision+1,command}),/当前文档版本/u);
  await invoke('document_edit',{id,revision,command});
  const names=async book=>(await provider.project(book,{view:'workbench'})).workbook.sheets.map(s=>s.name);
  assert.deepEqual(await names(id),['Local readings','Existing totals','Local readings (2)']);
  assert.equal(documents.get(sourceId).revision,sourceRevision);
  await documents.command(id,{revision:revision+1,direction:'undo'});
  assert.deepEqual(await names(id),['Local readings','Existing totals']);
  const events=documents.workbookAuditTrail(id);
  assert.deepEqual(events.map(e=>e.actor),['agent','human']);
  assert.equal(events.at(-1).kind,'undo');
  assert.ok(!JSON.stringify(events).includes('Local readings'));
  events.length=0;
  assert.equal(documents.workbookAuditTrail(id).length,2);
});

test('K005 K013 K018 K019 K036 K143 human, Agent and direct batch share types, rollback, no-op and saved parts',async t=>{
  const fields=[['M1','0012'],['M2',12],['M3','=2+3'],['M4',false]];
  const commands=fields.map(([cell,value])=>({kind:'sheet.setCell',sheet:second,cell,value}));
  commands.push({kind:'sheet.setCell',sheet:second,cell:'M5',value:null,formula:{kind:'normal',text:'2+3'}});
  const operation={kind:'document.batch',commands};
  const broken={kind:'document.batch',commands:[commands[1],{...commands[2],cell:'XFE1'}]};
  const selector={scope:'range',sheetId:second,range:'M1:M5'};
  const summarize=cells=>cells.map(c=>[c.reference,c.valueKind,c.value,c.formula?.text]);
  const local=createXlsxDocumentSession('direct.xlsx',fs.readFileSync(join(samples,'xlsx-05-formula-references-and-errors.xlsx')));
  const initial=local.state();
  assert.throws(()=>local.apply(broken),{commandIndex:1});
  assert.deepEqual(local.state(),initial);
  const plan=local.prepare(operation);
  assert.deepEqual(local.state(),initial);
  const applied=local.commit(plan.token);
  const expected=summarize(local.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx.items);
  assert.deepEqual(expected.map(cell=>cell[2]),['0012',12,'=2+3',false,5]);
  assert.equal(expected[2][3],undefined);
  assert.equal(expected[4][3],'2+3');
  const serialized=local.serialize();
  for(const actor of ['human','agent']){
    const {documents,id,invoke,path,read}=await fixture(t);
    const before=await read(selector);
    const execute=(command,revision)=>actor==='agent'?invoke('document_edit',{id,revision,command}):documents.command(id,{command,revision});
    await assert.rejects(execute(broken,before.document.revision),error=>{
      const failure=error.cause??error;
      assert.equal(failure.commandIndex,1);
      if(actor==='agent')assert.equal(error.result.value.error.commandIndex,1);
      return true;
    });
    assert.deepEqual(await read(selector),before);
    const changed=await execute(operation,before.document.revision);
    const after=await read(selector);
    assert.deepEqual(summarize(after.content.xlsx.items),expected);
    assert.equal(after.document.revision,before.document.revision+1);
    assert.equal(documents.workbookAuditTrail(id).at(-1).nodes,applied.summary.nodeCount);
    const noop=await execute(commands[0],after.document.revision);
    assert.equal(noop.revision,changed.revision);
    assert.equal((await read(selector)).document.revision,after.document.revision);
    await documents.command(id,{direction:'undo',revision:after.document.revision});
    assert.deepEqual((await read(selector)).content.xlsx.items,before.content.xlsx.items);
    await documents.command(id,{direction:'redo',revision:after.document.revision+1});
    if(actor==='agent')await invoke('document_save',{id,revision:after.document.revision+2});
    else await documents.save(id);
    assert.deepEqual(unzipSync(fs.readFileSync(path)),unzipSync(serialized));
    t.diagnostic(JSON.stringify({actor,revision:after.document.revision,kinds:expected.map(c=>c[1]),summary:applied.summary}));
  }
  local.close();
});

const firstSheet='workbook:sheet:1';
for (const [fixtureName,items] of [
  ['125-harbor-in-workbook-cube',[[firstSheet,'F2'],[firstSheet,'F6'],[firstSheet,'F10'],[second,'F2'],[second,'F7'],[second,'F11'],[second,'F13']]],
  ['127-native-realtime-quotes',[[firstSheet,'D4']]],
]) test('K2-039 revoke access while projecting each local provider and reject later reads · '+fixtureName,async t=>{
  const {documents,invoke,context,sourcePath,provider}=await fixture(t);
  fs.copyFileSync(join(samples,'xlsx-'+fixtureName+'.xlsx'),sourcePath);
  const {id}=await documents.open({path:sourcePath},context);
  const names=new Set();
  for(const [sheetId,cell] of items){
    const read=()=>invoke('document_read',{id,xlsx:{scope:'cell',sheetId,cell}});
    const accepted=(await read()).content.xlsx.cell;
    for(const p of accepted.providers)names.add(p.name);
    const gate=pauseProjection(provider);
    const pending=read();
    await gate.started;
    const owner=context.session.id;
    context.session.id='revoked';
    gate.resume();
    try{
      for(const attempt of [()=>pending,read]){
        await assert.rejects(attempt(),err=>{
          assert.match(err.message,/当前会话或工作区/u);
          assert.ok(!err.result?.value?.content);
          return true;
        });
      }
    }finally{context.session.id=owner}
    assert.deepEqual((await read()).content.xlsx.cell,accepted);
  }
  assert.equal(names.size,items.length);
  t.diagnostic([...names].join(','));
  await documents.discard(id);
  for(const [sheetId,cell] of items)await assert.rejects(invoke('document_read',{id,xlsx:{scope:'cell',sheetId,cell}}),/已关闭/u);
});

for(const cause of ['close','revision','destination','scope'])test('K2-047 source and destination remain isolated when transfer loses '+cause,async t=>{
  const {documents,id,invoke,context,sourcePath,provider}=await fixture(t,'transfer');
  const {id:sourceId}=await documents.open({path:sourcePath},context);
  await documents.mode(sourceId,true);
  const sourceRevision=documents.get(sourceId).revision, revision=documents.get(id).revision;
  const before=await documents.serialized(id);
  const command={kind:'workbook.copyWorksheetFrom',sourceId,sourceRevision,sheetId:firstSheet};
  await assert.rejects(documents.command(id,{revision,command:{kind:'workbook.importWorksheet',transfer:{}}}),/跨文件/u);
  const gate=pauseProjection(provider);
  const attempt=invoke('document_edit',{id,revision,command});
  await gate.started;
  const other=cause==='destination'?id:sourceId;
  if(cause==='close')await documents.discard(sourceId);
  else if(cause==='scope')documents.store.write(data=>{data.documents.find(d=>d.id===sourceId).sessionId='revoked';});
  else await documents.command(other,{command:{kind:'sheet.setCell',sheet:firstSheet,cell:'T40',value:92}});
  const prior=cause==='destination'?await documents.serialized(id):before;
  gate.resume();
  await assert.rejects(attempt,/已关闭|更改|版本/u);
  assert.deepEqual(await documents.serialized(id),prior);
  assert.equal(documents.get(id).revision,revision+Number(cause==='destination'));
  if(cause!=='close')assert.equal(documents.get(sourceId).revision,sourceRevision+Number(cause==='revision'));
});

test('C-005/C-008 read mode and saved-path probes cannot publish session preconditions',async t=>{
  const {documents,id,path,read,invoke}=await fixture(t);
  const probe={scope:'availability',commandKind:'sheet.setCell',sheetId:second,parameters:{cell:'B4',value:33}};
  const active=(await read(probe)).content.xlsx;
  assert.ok(active.precondition.locator);
  assert.equal(active.origin.documentId,id);
  const saved=async xlsx=>(await invoke('document_read',{path,xlsx})).content.xlsx;
  const file=await saved(probe);
  assert.equal(file.origin.kind,'saved');
  assert.ok(file.origin.version);
  assert.equal(file.generation,undefined);
  assert.equal(file.precondition,undefined);
  for(const scope of ['changeLog','changes'])await assert.rejects(saved({scope}),error=>error.result.value.error.code==='XLSX_NO_SESSION');
  await assert.rejects(saved({scope:'cell',sheetId:second,cell:'B4',locator:true}),error=>error.result.value.error.code==='XLSX_NO_SESSION');
  const first=await saved(range);
  const next=await saved({...range,cursor:first.nextCursor});
  assert.equal(first.snapshot,next.snapshot);
  assert.equal(next.items[0].reference,'B5');
  const before=(await read(range)).content.xlsx;
  for(const editing of [false,true]){
    await documents.mode(id,editing);
    const page=(await read(range)).content.xlsx;
    assert.deepEqual(page.items,before.items);
    assert.equal(page.origin.dirty,false);
  }
});

const input={scope:'cell',sheetId:second,cell:'A1'};
const result={scope:'cell',sheetId:'workbook:sheet:1',cell:'A1'};
const setInput=value=>({kind:'sheet.setCell',sheet:second,cell:'A1',value});
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
function reopenedValues(bytes){
  const session=createXlsxDocumentSession('detached.xlsx',bytes);
  try {
    return [input,result].map(selector=>session.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx.cell.value);
  } finally {session.close()}
}

test('C-122 independent drafts, detached copies, history restore, revoked references and a new session on the same path',async t=>{
  const {documents,id,path,context,read,invoke}=await fixture(t,true);
  const file=fs.readFileSync(path);
  const other={...context,session:{...context.session,id:'second-owner'}};
  const peer=await documents.open({path},other);
  assert.notEqual(peer.id,id);
  await documents.mode(peer.id,true);
  const view=()=>invoke('document_read',{id:peer.id,xlsx:input},other);
  const edit=async(id,owner,revision,value)=>invoke('document_edit',
    {id,revision,requestId:'same-id',command:setInput(value)},owner);
  await edit(id,context,(await read(input)).document.revision,4);
  await edit(peer.id,other,(await view()).document.revision,6);
  const copyA=await documents.serialized(id),copyB=await documents.serialized(peer.id);
  assert.deepEqual(reopenedValues(copyA),[4,13]);
  assert.deepEqual(reopenedValues(copyB),[6,19]);
  for (const key of [id,peer.id]) {
    await documents.command(key,{direction:'undo',revision:(await documents.status(key)).revision});
    assert.deepEqual(reopenedValues(await documents.serialized(key)),[2,7]);
    await documents.command(key,{direction:'redo',revision:(await documents.status(key)).revision});
  }
  const a=await read(input);
  const reference={kind:'document',documentId:id,revision:a.document.revision,version:a.document.version,
    anchor:{format:'xlsx',sheet:second,ranges:['A1']}};
  const selection=await documents.readReferenceSelection(reference,context,true,true);
  assert.equal(selection.excerpt,'4');
  assert.equal((await view()).content.xlsx.cell.value,6);
  await assert.rejects(invoke('document_read',{id:peer.id,xlsx:input},context),/当前会话/u);
  await documents.discard(id,a.document.revision);
  await assert.rejects(read(input),/已关闭/u);
  await assert.rejects(documents.readReferenceSelection(selection,context,true,true),/已关闭|已失效/u);
  await assert.rejects(edit(id,context,a.document.revision,8),/已关闭/u);
  const next=await documents.open({path},context);
  assert.notEqual(next.id,id);
  await assert.rejects(invoke('document_read',{id:next.id,xlsx:{...input,snapshot:a.content.xlsx.snapshot}}),/快照|失效|版本/u);
  assert.equal((await invoke('document_read',{id:next.id,xlsx:input})).content.xlsx.cell.value,2);
  assert.equal((await view()).content.xlsx.cell.value,6);
  await documents.discard(peer.id);
  await assert.rejects(view(),/已关闭/u);
  await documents.discard(next.id);
  assert.deepEqual(fs.readFileSync(path),file);
  assert.deepEqual(reopenedValues(copyA),[4,13]);
  assert.deepEqual(reopenedValues(copyB),[6,19]);
});


test('C-123 opened, saved and externally replaced versions remain distinct after conflict and save-as',async t=>{
  const {documents,id,path,sourcePath,context,read,invoke}=await fixture(t,true);
  const file=()=>fs.readFileSync(path);
  const versions=async()=>(await documents.preview(id,{view:'xlsx-source-version'})).content;
  const original=file();
  const opened=await versions();
  assert.equal(opened.loadedVersion,digest(original));
  assert.equal(opened.disk.file.version,digest(original));
  await documents.command(id,{command:setInput(4),revision:opened.revision});
  const saved=await documents.save(id,undefined,context);
  const published=file();
  assert.notEqual(saved.version,digest(original));
  assert.equal(saved.version,digest(published));
  assert.deepEqual(reopenedValues(published),[4,13]);
  const confirmed=await versions();
  assert.equal(confirmed.backup.version,digest(original));
  assert.equal(confirmed.loadedVersion,saved.version);
  assert.equal(confirmed.conflict,false);
  await invoke('document_edit',{id,requestId:'draft',revision:confirmed.revision,command:setInput(6)});
  const peer=createXlsxDocumentSession('peer.xlsx',published);
  try { peer.apply(setInput(8));fs.writeFileSync(path,peer.serialize()) } finally {peer.close()}
  const external=file();
  assert.deepEqual(reopenedValues(external),[8,25]);
  const conflict=await versions();
  assert.equal(conflict.conflict,true);
  assert.equal(conflict.dirty,true);
  assert.equal(conflict.loadedVersion,saved.version);
  assert.equal(conflict.source.version,saved.version);
  assert.equal(conflict.backup.version,digest(original));
  assert.equal(conflict.disk.file.version,digest(external));
  await assert.rejects(documents.save(id,undefined,context),{code:'xlsx-save-conflict'});
  assert.deepEqual(await versions(),conflict);
  assert.equal((await read(result)).content.xlsx.cell.value,19);
  assert.deepEqual(file(),external);
  fs.writeFileSync(sourcePath,original,{flag:'wx'});
  await assert.rejects(documents.save(id,sourcePath,context),/已存在/u);
  assert.deepEqual(fs.readFileSync(sourcePath),original);
  fs.unlinkSync(sourcePath);
  const copy=await documents.save(id,sourcePath,context);
  assert.equal(copy.version,digest(fs.readFileSync(sourcePath)));
  assert.equal(copy.path,sourcePath);
  assert.equal(copy.dirty,false);
  assert.deepEqual(reopenedValues(fs.readFileSync(sourcePath)),[6,19]);
  assert.deepEqual(file(),external);
  const after=await versions();
  assert.equal(after.loadedVersion,copy.version);
  assert.equal(after.disk.file.version,copy.version);
  assert.equal(after.conflict,false);
  t.diagnostic(JSON.stringify({opened:opened.loadedVersion,saved:saved.version,external:conflict.disk.file.version,copy:copy.version}));
});
