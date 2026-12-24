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
const checkFiles = documentCheck('docx', 'read-transactions');
import assert from 'node:assert/strict';
import {after,before,test} from 'node:test';
import {createHash} from 'node:crypto';
import {channel} from 'node:diagnostics_channel';
import {mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {resolve,join} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readChartWorkbookValues } = await installed('document/dist/drawing/chartWorkbook.js');
import {clearance,linkedFieldFixtures} from '../docx-linked-field-cases.mjs';

const fixtures=checkFiles.fixtures;
const out=join(checkFiles.output,'transactions');
const src=name=>readFileSync(join(fixtures,name));
const hash=data=>createHash('sha256').update(data).digest('hex');
const chart='docx-45-pressure-trends-during-drawdown.docx', pictures='docx-23-valve-marker-pictures.docx';
const png='docx-72-berth-route.png';
const image=()=>({fileName:'fresh.png',mimeType:'image/png',base64:src(png).toString('base64')});
const batch=(...commands)=>({kind:'document.batch',commands});
const insert=(paragraphId,text)=>({kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:0,text});
const engine=channel('mokrew.docx.engine'), sources=channel('mokrew.docx.source');
const q=(s,scope,args={})=>s.read({scope,...args}).word;
const snapshots=[];
const record=(key,details)=>snapshots.push({key,...details});
const root=realpathSync(mkdtempSync(join(tmpdir(),'docx-transaction-')));
const data=join(root,'runtime');
const previous=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
let tree;
before(()=>{
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  tree=new RunningTree(data);
});
after(async()=>{
  if(out){
    mkdirSync(out,{recursive:true});
    writeFileSync(join(out,'transactions.json'),JSON.stringify(snapshots,null,2)+'\n');
  }
  await tree?.close();
  if(previous===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
  rmSync(root,{force:true,recursive:true});
});
const restart=async()=>{await tree.close();tree=new RunningTree(data)};
async function workspaceFor(tag,name){
  const folder=join(root,tag),path=join(folder,name);
  mkdirSync(folder);
  const original=src(name);
  writeFileSync(path,original);
  const {id:workspace}=await tree.dispatch('workspace.add',{name:tag,path:folder});
  const call=(action,args={})=>tree.dispatch(action,{workspace,...args});
  const invoke=async(name,input)=>{
    let reply=await call('tool.invoke',{name,input});
    if(reply.detailResource)reply=JSON.parse(tree.resources.bytes(reply.detailResource).toString());
    if(!reply.ok)throw new Error(reply.text);
    return reply;
  };
  const read=async(target,word)=>JSON.parse((await invoke('document_read',{...target,word})).text);
  const {id}=await call('document.open',{path,editor:true});
  await call('document.mode',{id,edit:true});
  const status=()=>call('document.status',{id});
  const native=()=>tree.tree.startById('mokrew.document.docx').get(id).native;
  const edit=async(command,revision,requestId)=>JSON.parse((await invoke('document_edit',{id,revision,requestId,command})).text);
  const clean=()=>{
    assert.equal(hash(src(name)),hash(original));
    assert.equal(hash(readFileSync(path)),hash(original));
  };
  return {id,path,workspace,call,invoke,read,status,native,edit,clean};
}

const chartValues=s=>{
  const c=q(s,'charts',{id:'11'});
  const part=c.chart.workbook.partPath,bytes=s.readPart(part);
  const values=readChartWorkbookValues(bytes,c.items[0].valueFormula,3);
  assert.deepEqual(values,c.items[0].values);
  return {part,values,sha256:hash(bytes)};
};
const signature=s=>({
  digest:q(s,'digest'),table:chartValues(s),
  styles:q(s,'styles'),assets:q(s,'resources').items.map(({path})=>[path,hash(s.readPreviewResource(path).bytes)]),
  links:q(s,'package',{dependencies:true,limit:100}).items,
});
test('TX-06 same history and recovered state after stale targets anywhere in a mixed batch',async()=>{
  const {id,status,read,edit,native,call,clean,path}=await workspaceFor('atomic',chart);
  const [a,b]=(await read({id},{scope:'body'})).content.word.items;
  const base=await status();
  const initial=signature(native());
  const good=[insert(a.id,'核验'),{kind:'word.setRunFormat',paragraphId:a.id,startOffset:0,endOffset:2,format:{bold:true}},
    {kind:'word.updateChart',drawingId:'11',embeddedSeries:{plotIndex:0,seriesIndex:0,values:[42,48,52]}},
    {kind:'word.insertImage',paragraphId:b.id,offset:0,width:42,height:30,...image()}];
  const stale=insert('word:para:DEADC0DE','过期目标');
  const before=native().ast(),state=native().state();
  for(const index of [0,1,2,4]){
    const commands=good.slice();
    commands.splice(index,0,stale);
    for(const actor of ['editor','agent']){
      const command=batch(...commands);
      const rejected=await (actor==='agent'?edit(command,base.revision,'fail-'+index):
        call('document.command',{id,revision:base.revision,command})).then(()=>undefined,error=>error);
      assert.ok(rejected,'failed batch must not commit');
      const reason=rejected.cause??rejected;
      assert.match(reason.message,/paragraph|段落|目标|失效/u);
      assert.equal(reason.commandIndex??rejected.commandIndex,index);
      assert.strictEqual(native().ast(),before);
      assert.deepEqual(native().state(),state);
      assert.deepEqual(signature(native()),initial);
      assert.deepEqual(await status(),base);
      clean();
      record('TX-06.reject',{actor,index,reason:reason.message,revision:state.revision,cursor:state.cursor,
        digest:initial.digest,workbook:initial.table});
    }
  }
  await restart();
  await read({id},{scope:'digest'});
  assert.deepEqual(signature(native()),initial);
  const restored=await status();
  assert.equal(restored.cursor,base.cursor);
  assert.equal(restored.canUndo,false);
  assert.equal(restored.dirty,false);
  const receipt=await edit(batch(...good),restored.revision,'commit-all');
  const changed=signature(native());
  assert.notEqual(changed.digest.text,initial.digest.text);
  assert.notEqual(changed.digest.formatting,initial.digest.formatting);
  assert.notEqual(changed.digest.relationships,initial.digest.relationships);
  assert.equal(changed.assets.length,initial.assets.length+1);
  assert.deepEqual(changed.table.values,[42,48,52]);
  assert.equal((await status()).cursor,base.cursor+1);
  await call('document.command',{id,direction:'undo'});
  assert.deepEqual(signature(native()),initial);
  await call('document.command',{id,direction:'redo'});
  assert.deepEqual(signature(native()),changed);
  clean();
  await call('document.save',{id,revision:(await status()).revision});
  const bytes=readFileSync(path),cold=open(chart,bytes);
  assert.deepEqual(chartValues(cold),changed.table);
  assert.deepEqual(signature(cold).assets,changed.assets);
  assert.ok(q(cold,'paragraph',{id:a.id}).text.startsWith('核验'));
  assert.equal(q(cold,'paragraph',{id:a.id}).runs[0].bold,true);
  record('TX-06.success',{name:chart,digest:changed.digest,workbook:changed.table,changedParts:receipt.change.changedParts,
    saved:hash(bytes),historyDelta:1});
  cold.close();
});

test('TX-08 duplicate transport, reordered previews, abandoned branch and late compiled output',async()=>{
  const {call,id,read,edit,status,native,clean}=await workspaceFor('retry',pictures);
  const [p]=(await read({id},{scope:'body'})).content.word.items;
  const request=insert(p.id,'一次');
  const initial=await status();
  // Drop the transport after dispatch. The first receipt is seen only by
  // this harness so the client's retry must recover it by operation ID.
  let dropped;
  await assert.rejects(edit(request,initial.revision,'once').then(receipt=>{
    dropped=receipt;
    throw new Error('connection lost before delivery');
  }),/connection lost/u);
  const [one,two]=await Promise.all([edit(request,initial.revision,'once'),edit(request,initial.revision,'once')]);
  assert.deepEqual(one,dropped);
  assert.deepEqual(one,two);
  assert.equal((await status()).cursor,1);
  const current=async()=>(await read({id},{scope:'paragraph',id:p.id})).content.word.text;
  assert.equal(await current(),'一次'+p.preview);
  await assert.rejects(edit(insert(p.id,'冲突'),initial.revision,'once'),/请求 ID/u);
  // Hold the result on the actual bound driver. Replacing the engine would
  // exercise a provider change instead of the history race under test.
  const driver=tree.tree.startById('mokrew.document.docx').driver;
  const project=driver.projection;
  const entered=Promise.withResolvers(),gate=Promise.withResolvers();
  let blocked=true;
  driver.projection=async function(value,...args){
    const result=await project.call(this,value,...args);
    if(blocked && value.source.id===id){
      blocked=false;
      entered.resolve();
      await gate.promise;
    }
    return result;
  };
  try {
    const old=read({id},{scope:'paragraph',id:p.id});
    const check=old.then(r=>({success:r}),e=>({code:e.code,error:e.message}));
    assert.equal(await Promise.race([entered.promise,check]),undefined,'read must reach asynchronous projection boundary');
    await call('document.command',{id,direction:'undo'});
    assert.equal(await current(),p.preview);
    const revision=(await status()).revision;
    await edit(insert(p.id,'分支'),revision,'branch');
    assert.equal((await status()).canRedo,false);
    assert.equal(await current(),'分支'+p.preview);
    gate.resolve();const report=await check;
    const currentDriver=tree.tree.startById('mokrew.document.docx').driver;
    assert.strictEqual(currentDriver,driver,'history changed under the same provider');
    assert.equal(report.code,'DOCUMENT_STALE_RESULT');
    assert.equal(report.error,'文档版本或引擎绑定已更改，请重新读取');
    const branchRevision=(await status()).revision;
    assert.ok(branchRevision>revision);
    record('TX-08.rejected-preview',{message:report.error,code:report.code,revision:branchRevision,sameDriver:true});
    assert.deepEqual(await edit(request,initial.revision,'once'),one);
    assert.equal(await current(),'分支'+p.preview);
    clean();
  } finally {gate.resolve();driver.projection=project}
  const branch=await status();
  await restart();
  assert.equal(await current(),'分支'+p.preview);
  await assert.rejects(edit(request,initial.revision,'once'),/版本|过期/u);
  assert.equal((await status()).cursor,branch.cursor);
  const session=open(pictures,native().serialize());
  const delayed=session.serialize();
  const earlier=session.outputReceipt(delayed);
  session.apply(insert(p.id,'更新'));
  const latest=session.serialize();
  const confirmed=session.outputReceipt(latest);
  assert.throws(()=>session.acceptSaved(latest),/Unknown DOCX output/u);
  session.acceptSaved(confirmed);
  const saved=session.state();
  session.acceptSaved(earlier);
  assert.deepEqual(session.state(),saved);
  assert.equal(saved.dirty,false);
  session.undo();
  assert.equal(session.state().dirty,true);
  session.apply(insert(p.id,'第三版'));
  for(const receipt of [earlier,confirmed])
    assert.throws(()=>session.acceptSaved(receipt),/Unknown DOCX output/u);
  assert.equal(session.state().dirty,true);
  const next=session.save();
  assert.equal(session.state().dirty,false);
  const cold=open(pictures,next);
  assert.equal(q(cold,'paragraph',{id:p.id}).text,'第三版分支'+p.preview);
  clean();
  record('TX-08',{name:pictures,requestId:one.change.requestId,baseRevision:initial.revision,committed:one.change.revision,
    branchRevision:branch.revision,branchCursor:branch.cursor,late:hash(delayed),latest:hash(latest),branch:hash(next),reopens:true,recoveredLostReceipt:true});
  session.close();cold.close();
});

test('AS-08 TX-04 references, workbench, render summary and failures are tied to the authorized AST',async()=>{
  const {id,workspace,path,call,invoke,read,status,edit,clean}=await workspaceFor('access',pictures);
  const [first]=(await read({id},{scope:'body'})).content.word.items;
  const p=first.id;
  const stale='旧纸面',live='未存正文',external='外部副本';
  const replace=text=>({kind:'word.setParagraph',paragraphId:p,runs:[{text}]});
  const point=offset=>({paragraphId:p,offset});
  const anchor={format:'docx',start:point(0),end:point(live.length)};
  await call('document.command',{id,revision:(await status()).revision,command:replace(stale)});
  await call('document.preview',{id,view:'word-paper-positions',revision:(await status()).revision,
    serial:1,environment:'source-guard',pages:[{label:'1',spans:[{paragraphId:p,start:0}]}]});
  assert.equal((await read({id},{scope:'page',page:1})).content.word.items[0].text,stale);
  await edit(batch(replace(live),{kind:'word.replaceImage',drawingId:'1',...image()}),(await status()).revision,'new-state');
  const revision=(await status()).revision,selector={scope:'paragraph',id:p};
  const source={kind:'session',id,revision},fingerprint=hash(JSON.stringify(source));
  const validated=await call('reference.validate',{references:[{kind:'document',documentId:id,anchor,revision}]});
  assert.equal(validated[0].revision,revision);
  const saveDraft=slot=>call('workbench.save',{kind:'composer',slot,value:{text:'',references:[{...validated[0],excerpt:stale}]}});
  const invalid='source-check';
  await assert.rejects(saveDraft(invalid),/草稿位置与会话或工作区不匹配/u);
  assert.ok(!(await call('workbench.list')).some(x=>x.slot===invalid));
  const slot='new:workspace:'+workspace;
  await saveDraft(slot);
  const listing=async()=>{
    const list=await call('workbench.list');
    const value=list.find(x=>x.workspaceId===workspace&&x.slot===slot).value;
    assert.equal(value.references[0].excerpt,undefined);
    assert.ok(!JSON.stringify(value).includes(stale));
    assert.equal(value.references[0].documentId,id);
    assert.equal(value.references[0].revision,revision);
    return value.references;
  };
  const refs=await listing();
  const trace=[],capture=event=>trace.push(event);
  const excerpt=()=>call('document.preview',{id,view:'word-reference-selection',anchor,materialize:true});
  let asset;
  sources.subscribe(capture);
  try{
    const context=await read({id});
    assert.deepEqual(context.source,source);
    assert.equal(context.content.word.blocks[0].text,live);
    const validatedAgain=await call('reference.validate',{references:refs});
    assert.equal(validatedAgain[0].selectionVersion,validated[0].selectionVersion);
    assert.equal((await excerpt()).content.text,live);
    const hit=(await read({id},{scope:'search',query:live})).content.word.items[0];
    assert.equal(hit.paragraphId,p);
    assert.equal((await read({id},selector)).content.word.text.slice(hit.startOffset,hit.endOffset),live);
    const [drawing]=(await read({id},{scope:'drawings'})).content.word.items;
    asset=(await read({id},{scope:'resources'})).content.word.items.find(a=>a.path===drawing.resourceId);
    const resource=await call('document.resource',{id,revision,nodeRef:asset.nodeRef,resource:asset.path});
    assert.equal(hash(Buffer.from(resource.base64,'base64')),hash(src(png)));
    const render=await invoke('document_render',{id,revision,resource:asset.path});
    assert.deepEqual(render.summary.source,source);
    assert.equal(hash(tree.resources.bytes(render.resources[0])),hash(src(png)));
    assert.ok(trace.every(event=>event.snapshot===fingerprint));
    for(const route of ['document_read','preview','reference','document_render','resource'])
      assert.ok(trace.some(event=>event.route===route),route);
    assert.ok(!JSON.stringify(trace).includes(live));
    record('AS-08.indirect',{name:pictures,revision,fingerprint,trace,asset:hash(src(png)),selectionVersion:validated[0].selectionVersion});
  } finally {sources.unsubscribe(capture)}
  await assert.rejects(read({id},{scope:'page',page:1}),/纸面布局/u);
  assert.equal((await read({path},selector)).content.word.text,first.preview);
  clean();

  const untouched=await status();
  const entry=tree.tree.startById('mokrew.document.docx').get(id);
  const session=entry.native, pointer=session.ast();
  const rejects=[],calls=[];
  const fail=key=>()=>{calls.push(key);throw new Error('injected-'+key)};
  try {
    entry.native={...session,reviewAst:fail('ast'),ast:fail('ast'),entries:fail('archive'),preview:fail('paper'),
      readPart:fail('xml'),serialize:fail('serialize'),readPreviewResource:fail('asset')};
    const errors=[
      ['default',()=>read({id})],['paragraph',()=>read({id},selector)],['search',()=>read({id},{scope:'search',query:live})],
      ['reference',excerpt],['composer',()=>call('reference.validate',{references:refs})],
      ['resource',()=>call('document.resource',{id,revision,nodeRef:asset.nodeRef,resource:asset.path})],
      ['summary',()=>invoke('document_render',{id,revision,resource:asset.path})],
    ];
    for(const [name,check] of errors){
      await assert.rejects(check(),error=>{
        rejects.push([name,error.message]);return /injected-(ast|asset)/u.test(error.message);
      });
    }
    assert.ok(calls.every(c=>c==='ast'||c==='asset'));
  } finally {entry.native=session}
  assert.strictEqual(session.ast(),pointer);
  assert.deepEqual(await status(),untouched);
  clean();
  const externalSession=open(pictures,src(pictures));
  externalSession.apply(replace(external));
  const bytes=externalSession.save();
  externalSession.close();
  writeFileSync(path,bytes);
  assert.equal((await read({path},selector)).content.word.text,external);
  assert.equal((await read({id},selector)).content.word.text,live);
  const copyPath=join(root,'access','second.docx');
  writeFileSync(copyPath,bytes);
  const {id:peer}=await call('document.open',{path:copyPath,editor:true});
  assert.equal((await read({id:peer},selector)).content.word.text,external);
  await assert.rejects(call('document.resource',{id:peer,resource:asset.path,nodeRef:asset.nodeRef}),/nodeRef/u);
  await restart();
  assert.equal((await read({id},selector)).content.word.text,live);
  assert.equal((await read({id:peer},selector)).content.word.text,external);
  assert.equal((await excerpt()).content.text,live);
  assert.equal((await call('reference.validate',{references:await listing()}))[0].selectionVersion,validated[0].selectionVersion);
  await assert.rejects(call('document.save',{id}),{code:'word-save-conflict'});
  assert.equal(hash(readFileSync(path)),hash(bytes));
  await call('document.discard',{id});
  await assert.rejects(read({id},selector));
  await assert.rejects(call('reference.validate',{references:refs}));
  const {id:reopened}=await call('document.open',{path,editor:true});
  assert.notEqual(reopened,id);
  assert.equal((await read({id:reopened},selector)).content.word.text,external);
  // This is an isolated workspace created by this test, with no user files.
  await call('workspace.delete',{id:workspace});
  await assert.rejects(read({id:reopened},selector),/工作区|权限|授权|访问|会话/u);
  await assert.rejects(read({path},selector),/工作区|权限|授权|访问|会话/u);
  assert.equal(hash(readFileSync(path)),hash(bytes));
  record('AS-08.failures',{name:pictures,rejects,calls,afterRestart:live,external,previousPage:stale,
    closedReferenceRejected:true,revokedWorkspaceRejected:true,externalSha256:hash(bytes)});
});

test('TX-04 external field and embedded object input remain separate and rollback on cancellation',()=>{
  const [name,appendix]=linkedFieldFixtures;
  const doc=open(name,src(name));
  const field=q(doc,'fields').items.find(f=>f.instruction.includes(appendix)&&f.instruction.startsWith('INCLUDETEXT'));
  const command={kind:'word.refreshLinkedField',fieldId:field.id,sourceName:appendix,base64:src(appendix).toString('base64')};
  const before=doc.ast(),state=doc.state();
  const stages=[],stop=new AbortController();
  const observe=e=>{stages.push(e.stage);if(e.stage==='command-changed')stop.abort()};
  engine.subscribe(observe);
  try {
    assert.throws(()=>doc.apply({...command,base64:Buffer.from('invalid DOCX').toString('base64')}));
    assert.throws(()=>doc.apply(command,{signal:stop.signal}),{name:'AbortError'});
  } finally {engine.unsubscribe(observe)}
  assert.strictEqual(doc.ast(),before);assert.deepEqual(doc.state(),state);
  assert.equal(stages.filter(s=>s==='external-source-start').length,2);
  assert.equal(stages.filter(s=>s==='external-source-end').length,2);
  assert.equal(stages.includes('publish'),false);
  for(const stage of ['compile-parts','compile-archive','encode-xml'])assert.ok(!stages.includes(stage),stage);
  assert.ok(doc.apply(command).changed);
  assert.equal(q(doc,'fields',{id:field.id}).field.result,clearance);
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);assert.ok(doc.redo());
  const saved=doc.save(),cold=open(name,saved);
  assert.equal(q(cold,'fields',{id:field.id}).field.result,clearance);
  const sheet=open(chart,src(chart)),old=sheet.ast(),previous=signature(sheet),abort=new AbortController();
  const change={kind:'word.updateChart',drawingId:'11',embeddedSeries:{plotIndex:0,seriesIndex:0,values:[42,99,52]}};
  const events=[],cancel=e=>{events.push(e.stage);if(e.stage==='command-changed')abort.abort()};
  engine.subscribe(cancel);
  try {assert.throws(()=>sheet.apply(change,{signal:abort.signal}),{name:'AbortError'})}
  finally {engine.unsubscribe(cancel)}
  assert.strictEqual(sheet.ast(),old);
  assert.deepEqual(signature(sheet),previous);
  assert.ok(!events.includes('publish'));
  record('TX-04',{name,appendix,source:hash(src(appendix)),stages,events,restored:hash(saved),
    parentWorkbook:previous.table});
  doc.close();cold.close();sheet.close();
});

const embedded='word/embeddings/Microsoft_Excel_Sheet1.xlsx',chartPart='word/charts/inspection-pressure.xml';
function compiledSnapshot(s,inspect) {
  const bytes=s.serialize(),archive=unzipSync(bytes),cold=open(chart,bytes);
  try {
    const {container,sourceReferenceProblems}=cold.ast();
    assert.deepEqual(container.missingTargets,[]);
    assert.deepEqual(sourceReferenceProblems,[]);
    const links=container.relationshipSets.flatMap(set=>{
      if(set.sourcePart)assert.ok(archive[set.sourcePart],set.sourcePart);
      assert.ok(archive[set.relationshipPart],set.relationshipPart);
      return set.relationships.filter(link=>link.targetMode==='Internal').map(link=>{
        const target=link.resolvedTarget.split(/[?#]/u)[0];
        assert.ok(archive[target],target);
        return [set.sourcePart,link.id,target];
      });
    });
    const projected=inspect(s);
    assert.deepEqual(inspect(cold),projected);
    return {sha256:hash(bytes),links,projected,parts:Object.keys(archive).sort()};
  } finally {cold.close()}
}

test('TX-12 linked styles, numbering, comments, images, headers and chart workbooks move and undo as a unit',()=>{
  const s=open(chart,src(chart));
  const [a,b,c]=q(s,'body').items;
  const shared={startParagraphId:a.id,endParagraphId:b.id};
  const h={sectionId:s.ast().word.sections[0].id,story:'header',type:'default'};
  const initial=batch(
    {kind:'word.createStyle',styleId:'ReviewTag',name:'Review Tag',styleType:'paragraph',basedOn:'Title'},
    {kind:'word.setParagraphFormat',paragraphId:a.id,paragraphFormat:{styleId:'ReviewTag'}},
    {kind:'word.addComment',...shared,endParagraphId:a.id,startOffset:0,endOffset:2,text:'TAG',author:'A',date:'2026-12-13T09:00:00Z'},
    {kind:'word.editList',action:'set',listType:'number',scope:'selected',...shared},
    {kind:'word.setHeaderFooter',...h,text:'Dispatch',alignment:'left'},
    {kind:'word.insertImage',paragraphId:b.id,offset:0,width:32,height:20,...image()},
    {kind:'word.updateChart',drawingId:'11',embeddedSeries:{plotIndex:0,seriesIndex:0,values:[42,48,52]}});
  const move={kind:'word.moveParagraphs',paragraphIds:[a.id,b.id],targetParagraphId:c.id,position:'after'};
  const check=(step,session)=>{
    const w=session.ast().word,blocks=w.blocks.filter(p=>p.type==='paragraph'),[first,second]=[a,b].map(p=>blocks.find(n=>n.id===p.id));
    const positions=blocks.slice(0,3).map(p=>p.id);
    assert.deepEqual(positions,step<2?[a.id,b.id,c.id]:[c.id,a.id,b.id]);
    const active=step===1||step===2;
    assert.equal(first.styleId,active?'ReviewTag':'Title');
    const style=w.styleSheet.styles.find(s=>s.id==='ReviewTag');
    assert.ok(w.styleSheet.styles.some(s=>s.id==='Title'));
    assert.equal(style?.basedOn,active?'Title':undefined);
    const markers=[first,second].map(p=>p.listMarker?.text);
    assert.deepEqual(markers,active?['1.','2.']:[undefined,undefined]);
    if(active){
      const instance=w.numbering.instances.find(n=>n.id===first.numberingId);
      assert.equal(instance.id,second.numberingId);
      assert.ok(w.numbering.abstracts.some(n=>n.id===instance.abstractId));
    }
    const comments=w.comments.map(m=>[m.text,m.startParagraphId,m.startOffset,m.endParagraphId,m.endOffset,m.referenceParagraphId]);
    assert.deepEqual(comments,active?[['TAG',a.id,0,a.id,2,a.id]]:[]);
    const headers=w.sections[0].headers.map(h=>[h.partPath,h.editableText]);
    assert.deepEqual(headers,active?[['word/header1.xml','Dispatch']]:[]);
    const objects=q(session,'drawings').items;
    const images=objects.filter(d=>d.type==='image').map(d=>[d.paragraphId,d.resourceId,hash(session.readPreviewResource(d.resourceId).bytes)]);
    assert.deepEqual(images,active?[[b.id,'word/media/fresh.png',hash(src(png))]]:[]);
    const charts=objects.filter(d=>d.drawingKind==='chart').map(d=>[d.paragraphId,d.objectPartPath]);
    assert.deepEqual(charts,step===3?[]:[[c.id,chartPart]]);
    const workbook=step===3?undefined:chartValues(session);
    if(active)assert.deepEqual(workbook.values,[42,48,52]);
    return {positions,styleId:first.styleId,markers,comments,headers,images,charts,workbook};
  };
  const previous=[compiledSnapshot(s,d=>check(0,d))];
  for(const step of [1,2,3]) {
    const before=s.ast();
    const cmd=step===1?initial:step===2?move:batch(
      {kind:'word.deleteComment',commentId:before.word.comments[0].id},
      {kind:'word.editList',action:'set',listType:'none',scope:'selected',...shared},
      {kind:'word.setParagraphFormat',paragraphId:a.id,paragraphFormat:{styleId:'Title'}},
      {kind:'word.deleteStyle',styleId:'ReviewTag'},
      {kind:'word.deleteHeaderFooter',...h},
      {kind:'word.deleteDrawing',drawingId:q(s,'drawings').items.find(i=>i.type==='image').id},
      {kind:'word.deleteDrawing',drawingId:'11'});
    assert.ok(s.apply(cmd).changed);
    const after=s.ast(),snapshot=compiledSnapshot(s,d=>check(step,d));
    assert.ok(s.undo());assert.strictEqual(s.ast(),before);
    assert.deepEqual(compiledSnapshot(s,d=>check(step-1,d)),previous.at(-1));
    assert.ok(s.redo());assert.strictEqual(s.ast(),after);
    assert.deepEqual(compiledSnapshot(s,d=>check(step,d)),snapshot);
    previous.push(snapshot);
  }
  const removed=previous.at(-1).parts;
  for(const path of [chartPart,embedded,'word/header1.xml','word/media/fresh.png'])assert.ok(!removed.includes(path),path);
  record('TX-12',{name:chart,steps:previous});
  s.close();
});

test('TX-12 removing the last drawing keeps shared targets and original orphan attachments',()=>{
  for(const shared of ['workbook','chart','none']){
    const parts=unzipSync(src(chart));
    const orphan='word/embeddings/original-orphan.xlsx',vendor='word/embeddings/vendor.xlsx';
    const add=(path,relationship)=>{parts[path]=Buffer.from(Buffer.from(parts[path]).toString().replace('</Relationships>',relationship+'</Relationships>'))};
    parts[orphan]=parts[embedded];parts[vendor]=parts[embedded];
    add('word/charts/_rels/inspection-pressure.xml.rels','<Relationship Id="rVendor" Type="urn:vendor-retained" Target="../embeddings/vendor.xlsx"/>');
    if(shared!=='none'){
      const target=shared==='chart'?chartPart:embedded;
      add('word/_rels/document.xml.rels','<Relationship Id="rShared" Type="urn:vendor-retained" Target="/'+target+'#archive"/>');
    }
    const doc=open(chart,Buffer.from(zipSync(parts)));
    const before=doc.ast();
    assert.ok(doc.apply({kind:'word.deleteDrawing',drawingId:'11'}).changed);
    const check=session=>{
      assert.deepEqual(q(session,'drawings').items,[]);
      const rows=q(session,'package',{limit:100}).items.map(i=>i.path);
      for(const name of [vendor,orphan])assert.equal(hash(session.readPart(name)),hash(parts[name]));
      assert.equal(rows.includes(chartPart),shared==='chart');
      assert.equal(rows.includes(embedded),shared!=='none');
      if(shared!=='none')assert.equal(hash(session.readPart(embedded)),hash(parts[embedded]));
      return {shared,hasWorkbook:rows.includes(embedded),hasChart:rows.includes(chartPart),orphan:hash(parts[orphan]),vendor:hash(parts[vendor])};
    };
    const result=compiledSnapshot(doc,check);
    assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
    assert.equal(chartValues(doc).sha256,hash(parts[embedded]));
    assert.ok(doc.redo());
    assert.deepEqual(compiledSnapshot(doc,check),result);
    record('TX-12',{name:chart,retention:result});
    doc.close();
  }
});

test('TX-10 reads, repeated formatting, empty replacement and invalid internal plans leave history untouched',async()=>{
  const {id,read,native,edit,call,status,path}=await workspaceFor('noop',pictures);
  const [first]=(await read({id},{scope:'body'})).content.word.items;
  const paragraphId=first.id;
  const format={kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:2,format:{bold:true}};
  const para={kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{alignment:'center'}};
  await edit(batch(format,para),(await status()).revision,'prepare-noop');
  await call('document.save',{id,revision:(await status()).revision});
  await edit(insert(paragraphId,'redo'),(await status()).revision,'redo-marker');
  await call('document.command',{id,direction:'undo'});
  await call('document.mode',{id,edit:false});
  const readOnly=await status();
  await assert.rejects(call('document.command',{id,revision:readOnly.revision,command:insert(paragraphId,'只读写入')}),/只读/u);
  assert.deepEqual(await status(),readOnly);
  await call('document.mode',{id,edit:true});
  const before=await status(),pointer=native().ast(),state=native().state(),disk=hash(readFileSync(path));
  assert.ok(before.canRedo);assert.equal(before.dirty,false);
  const unchanged=async()=>{
    assert.deepEqual(await status(),before);
    assert.strictEqual(native().ast(),pointer);assert.deepEqual(native().state(),state);
    assert.equal(hash(readFileSync(path)),disk);
  };
  const stages=[],listen=event=>stages.push(event.stage);
  const blocked='applyListEdits applyFieldEdits writeCaption writeCaptionReference writeHeadingContents applyBibliographyStyle writeDatabaseCache writeLinkedFieldCache writeMailMergeRecipientRules flattenMailMergeFields'.split(' ');
  const invalid=[
    {kind:'word.editList',action:'unknown',startParagraphId:paragraphId},
    {kind:'word.unsupportedEdit'},
    ...blocked.map(kind=>({kind:'word.'+kind})),
  ];
  engine.subscribe(listen);
  try {
    const readback=await read({id},{scope:'paragraph',id:paragraphId});
    assert.equal(readback.content.word.text,first.preview);
    assert.ok(readback.content.word.runs[0].bold);
    await unchanged();
    for(const actor of ['editor','agent']){
      let count=0;
      const run=command=>actor==='agent'?edit(command,before.revision,'noop-'+(++count)):
        call('document.command',{id,revision:before.revision,command});
      for(const command of [format,para,insert(paragraphId,''),batch(format,para)]){
        await run(command);
        await unchanged();
      }
      const reasons=[];
      for(const command of invalid){
        for(const request of [command,batch(insert(paragraphId,'rollback'),command)]){
          await assert.rejects(run(request),error=>{
            reasons.push([command.kind,request.kind,error.message]);
            return !/stale|版本|过期|请求 ID/u.test(error.message);
          });
          await unchanged();
        }
      }
      record('TX-10',{actor,name:pictures,revision:state.revision,historyCursor:before.cursor,canRedo:before.canRedo,reasons,disk});
    }
  } finally {engine.unsubscribe(listen)}
  for(const key of ['compile-parts','compile-archive','encode-xml','publish'])assert.ok(!stages.includes(key),key);
  await call('document.command',{id,direction:'redo'});
  assert.equal((await read({id},{scope:'paragraph',id:paragraphId})).content.word.text,'redo'+first.preview);
});
