import assert from 'node:assert/strict';
import { readFileSync,writeFileSync } from 'node:fs';
import { unzipSync } from 'fflate';

export const edits=[];
const add=(id,key,body)=>edits.push([id,key,body]);
const hide=(slideId,hidden)=>({kind:'presentation.setSlideHidden',slideId,hidden});
const page1={scope:'slide',page:1,limit:4};
const readFirst=async ctx=>(await ctx.read(page1)).pptx.slide;
const onlyFirst=(result,first)=>{
  assert.deepEqual(result.changed,[first.sourcePart]);
  const xml=Buffer.from(unzipSync(result.bytes)[first.sourcePart]).toString();
  const attr=/<(?:\w+:)?sld\s[^>]*?\bshow=['"]([^'"]+)/u.exec(xml)?.[1];
  assert.equal(['0','false'].includes(attr),first.hidden);
};

for(const key of ['P046','P115'])add('A-01',key,async c=>{
  c.step='authorize';const started=c.now();
  await c.open();const first=await readFirst(c);c.checks.first=c.now()-started;
  assert.equal(first.page,1);const old=c.id;
  await c.close();c.step='discarded';
  await assert.rejects(()=>c.tool('document_read',{id:old,pptx:page1}));
  c.checks.reject=true;
});
for(const key of ['B30','B100','B300'])add('A-04',key,async c=>{
  await c.open();
  const first=await readFirst(c);
  let expected=first.hidden;
  const initial=c.revision;
  for(let i=0;i<c.editSequence;i++){
    // Pair complete preflight, commit and read-back operations. The wait
    // remains in elapsed wall time, outside each document call.
    if(c.pairedCommands)await c.turn('command-'+(i+1));
    c.step='edit-'+(i+1);expected=!expected;
    const op=hide(first.slideId,expected);
    await c.unchanged(()=>c.tool('document_edit',{revision:c.revision,dryRun:true,enterEdit:true,command:op},'preflight'));
    await c.edit(op);
    const live=await readFirst(c);
    assert.equal(live.slideId,first.slideId);assert.equal(live.hidden,expected);
    assert.equal(c.revision,initial+i+1);
    c.diskUnchanged();
  }
  c.checks.operations=c.editSequence;
});
for(const key of ['P046','P115'])add('A-12',key,async c=>{
  c.step='whole-task';const started=c.now();
  await c.open();const first=await readFirst(c);
  await c.edit(hide(first.slideId,!first.hidden));
  const live=await readFirst(c);assert.notEqual(live.hidden,first.hidden);c.diskUnchanged();
  const saved=await c.save();await c.reopen();const final=await readFirst(c);
  assert.equal(final.slideId,first.slideId);assert.equal(final.hidden,live.hidden);
  c.checks.wall=c.now()-started;c.checks.calls=c.trace.steps.length;c.checks.retries=0;c.checks.inference=0;
  onlyFirst(saved,final);
});
for(const mode of ['separate','combined'])for(const count of [4,5])add('A-15','B300',async c=>{
  c.checks.mode=mode;c.checks.final=count===4?'restored':'changed';
  await c.open();
  const first=await readFirst(c);
  const start=c.now();
  let last=first;
  for(let i=1;i<=4;i++){
    c.step=mode+'-'+i;
    const hidden=count===4||i<4?!last.hidden:!first.hidden;
    const op=count===5&&i===4?c.command('setShapeName',{slideId:first.slideId,
      shapeId:c.ast.slides[0].elements[0].id,name:'Checked at four'}):hide(first.slideId,hidden);
    await c.edit(op);
    last=await readFirst(c);
    assert.equal(last.hidden,hidden);
    if(mode==='separate'||i===4){
      const saved=await c.save();
      assert(saved.changed.every(path=>path===first.sourcePart));
      const confirmed=await readFirst(c);assert.equal(confirmed.hidden,hidden);
      if((count===5||i<4)&&!saved.changed.length)assert.fail('No effective write');
      if(saved.changed.length)onlyFirst(saved,last);
    }else c.diskUnchanged();
  }
  c.checks.untilSave=c.now()-start;
  await c.reopen();const replay=await readFirst(c);
  assert.equal(replay.hidden,count===4?first.hidden:!first.hidden);
  if(count===5)assert.equal(c.ast.slides[0].elements[0].name,'Checked at four');
  c.checks.total=c.now()-start;
});
import { changeSeries,childCenter } from './pptx-agent-bench-reads.mjs';
const uniform=value=>JSON.parse(JSON.stringify(value));
const versionError=/版本|修订|快照|刷新|过期/u;
async function walk(c,limit,detail,label,projection={}){
  let snapshot,offset=0,total;
  const rows=[];
  do{
    const result=await c.read({scope:'slides',snapshot,offset,limit,detail,...projection},undefined,label+(offset?'-more':'-first'));
    snapshot??=result.snapshot;
    assert.equal(result.snapshot,snapshot);
    const {slides}=result.pptx;
    total??=slides.total;
    assert.equal(slides.total,total);assert.equal(slides.offset,offset);
    rows.push(...slides.items);offset=slides.nextOffset;
    if(offset!==undefined)assert.equal(offset,rows.length);
  }while(offset!==undefined);
  assert.equal(rows.length,total);assert.equal(new Set(rows.map(i=>i.slideId)).size,total);
  assert.deepEqual(rows.map(i=>i.slideId),c.ast.slides.map(i=>i.id));
  return rows;
}

add('A-02','P046',async c=>{
  await c.open();
  for(const selector of [page1,{scope:'slides',limit:12,detail:true}])for(const pass of ['first','repeat']){
    c.step=selector.scope+'-'+pass;
    const options={view:'pptx-agent-ast',selector};
    const projected=await c.unchanged(()=>c.measure('session-query',()=>c.native.preview(options)));
    const encoded=await c.measure('serialize',()=>JSON.stringify(projected));
    c.trace.steps.at(-1).replyBytes=Buffer.byteLength(encoded);
    const decoded=await c.measure('consume',()=>JSON.parse(encoded));
    const direct=await c.unchanged(()=>c.direct('preview',options));
    const result=await c.read(selector);
    assert.deepEqual(decoded.pptx,result.pptx);assert.deepEqual(uniform(direct.content.pptx),result.pptx);
    c.checks[selector.scope+'-'+pass]=result.pptx.slides?.total??result.pptx.shapes.total;
  }
});
add('A-03','B300',async c=>{
  await c.open();
  // Only the optional business-equivalence comparison requests the new
  // selector. The original benchmark always returns complete slide summaries.
  const limit=c.slideWindow;
  const projection=c.slideIndex?{indexOnly:true}:{};
  const start=c.now();
  const old=await c.read({scope:'slides',limit,...projection},undefined,'before-change');
  const first=old.pptx.slides.items[0];
  c.step='manual';await c.edit(hide(first.slideId,!first.hidden),'command');c.diskUnchanged();
  c.step='stale';
  await assert.rejects(()=>c.read({scope:'slides',limit,offset:limit,snapshot:old.snapshot,...projection},undefined,'stale-window'),versionError);
  c.step='relocate';
  const current=await c.read({scope:'slide',slideId:first.slideId},undefined,'relocate');
  assert.notEqual(old.snapshot,current.snapshot);assert.notEqual(current.pptx.slide.hidden,first.hidden);
  c.step='walk';
  const rows=await walk(c,limit,false,'fresh',projection);
  assert.equal(rows.length,300);assert.equal(rows[0].hidden,current.pptx.slide.hidden);
  Object.assign(c.checks,{pages:rows.length,wall:c.now()-start,reads:c.trace.steps.filter(x=>x.action==='document_read').length,
    limit,indexOnly:!!c.slideIndex});
  const fields=({slideId,nodeId,page,name,hidden,sourcePart})=>({slideId,nodeId,page,name,hidden,sourcePart});
  for(const [index,item]of rows.entries()){
    const slide=c.ast.slides[index];
    assert.equal(item.slideId,slide.id);assert.equal(item.nodeId,'pptx:slide:'+slide.id);
    assert.equal(item.page,index+1);assert.equal(item.sourcePart,slide.partPath);
    assert.equal(item.hidden,slide.hidden===true);assert.equal(typeof item.name,'string');
    if(c.slideIndex)assert.deepEqual(item,fields(item));
    else assert(item.layout&&item.master&&item.theme&&item.background);
  }
  c.checks.indexDigest=c.hash(JSON.stringify(rows.map(fields)));
  if(!c.slideIndex)c.checks.summaryDigest=c.hash(JSON.stringify(rows));
  assert.equal(c.checks.reads,3+Math.ceil(rows.length/limit));c.diskUnchanged();
  if(c.slideIndex){
    c.step='index-verification';
    const detailed=await walk(c,limit,false,'complete');
    assert.deepEqual(rows,detailed.map(fields));
    assert(detailed.every(item=>item.layout&&item.master&&item.theme&&item.background));
    const all=await c.read({scope:'slides',limit});
    const explicit=await c.read({scope:'slides',limit,indexOnly:false});
    assert.deepEqual(explicit,all);assert.deepEqual(detailed.slice(0,limit),all.pptx.slides.items);
    const show=await c.read({scope:'slides',limit,detail:true});
    assert.deepEqual(all.pptx.slides,show.pptx.slides);assert(show.pptx.showOrder);
    c.step='invalid-index';
    for(const selector of [
      {scope:'slides',indexOnly:true,detail:true},
      {scope:'slides',indexOnly:'true'},
      {scope:'overview',indexOnly:true},
      {scope:'slides',indexOnly:true,offset:limit},
      {scope:'slides',indexOnly:true,offset:limit,snapshot:old.snapshot},
      {scope:'slides',indexOnly:true,limit:101},
    ])await assert.rejects(()=>c.unchanged(()=>c.tool('document_read',{pptx:selector},'invalid-index')));
    c.diskUnchanged();
  }
});
for(const variant of ['single','batch'])add('A-05','P046',async c=>{
  await c.open();c.checks.variant=variant;
  const commands=c.ast.slides.slice(0,4).map(s=>hide(s.id,true));
  const merged=c.batch(...commands);
  c.step='success';
  const started=c.now();
  if(variant==='batch')await c.edit(merged);
  else for(const op of commands)await c.edit(op);
  const elapsed=c.now()-started;
  c.checks.elapsed=elapsed;c.checks.operations=commands.length;c.checks.opsPerSecond=1000*commands.length/elapsed;
  assert(c.ast.slides.slice(0,4).every(s=>s.hidden));
  c.step='undo';const steps=variant==='batch'?1:commands.length;
  for(let i=0;i<steps;i++)await c.undo();
  assert(c.ast.slides.every(s=>!s.hidden));assert(!(await c.status()).canUndo);
  c.checks.undos=steps;c.step='rollback';
  await assert.rejects(()=>c.unchanged(()=>c.tool('document_edit',{revision:c.revision,
    command:c.batch(...commands,hide('987654321',true))},'bad-batch')));
  assert(c.ast.slides.every(s=>!s.hidden));c.diskUnchanged();
});
add('A-06','P046',async c=>{
  await c.open();const first=await readFirst(c);
  const requestId='deduplicate-1',command=hide(first.slideId,true),revision=c.revision;
  c.step='first';const accepted=await c.edit(command,'tool',{requestId});
  c.step='repeat';
  const replay=await c.unchanged(()=>c.tool('document_edit',{revision,requestId,command,enterEdit:true},'duplicate'));
  assert.equal(accepted.revision,replay.revision);
  // Exercise the bounded replay window separately from the timing samples.
  if(process.env.MOKREW_PPTX_AGENT_RETRY_CAPACITY==='1'){
    c.step='retry-capacity';
    await c.unchanged(async()=>{
      for(let n=1;n<128;n++){
        const result=await c.tool('document_edit',{revision:c.revision,requestId:'same-slide-'+n,
          enterEdit:true,command},'no-change');
        assert.equal(result.revision,c.revision);
      }
      const retry=()=>c.tool('document_edit',{revision,requestId,enterEdit:true,command},'oldest-accepted');
      assert.deepEqual(await retry(),replay);
      await assert.rejects(()=>c.tool('document_edit',{revision,requestId:'never-applied',enterEdit:true,
        command:hide('257',true)},'expired-at-capacity'),versionError);
      assert.deepEqual(await retry(),replay);
      const fresh={revision:c.revision,requestId:'never-applied',enterEdit:true};
      await assert.rejects(()=>c.tool('document_edit',{...fresh,command:hide('987654321',true)},'bad-target-at-capacity'));
      assert.deepEqual(await retry(),replay);
      const apply=()=>c.tool('document_edit',{...fresh,command},'valid-at-capacity');
      const [accepted,parallel]=await Promise.all([apply(),apply()]);
      assert.equal(accepted.revision,c.revision);
      assert.deepEqual(parallel,accepted);
      await assert.rejects(retry,versionError);
      assert.deepEqual(await apply(),accepted);
      await assert.rejects(()=>c.tool('document_edit',{...fresh,command:hide('257',true)},'conflict-at-capacity'),/已用于其他/u);
      c.checks.replayWindow=128;
    });
  }
  c.step='stale';
  await assert.rejects(()=>c.unchanged(()=>c.tool('document_edit',{revision,requestId:'deduplicate-2',enterEdit:true,
    command:hide('257',true)},'stale')),versionError);
  if(c.repeatRequests){
    const repeat=()=>c.tool('document_edit',{revision,requestId,enterEdit:true,command},'repeat-duplicate');
    const stale=()=>c.tool('document_edit',{revision,requestId:'deduplicate-2',enterEdit:true,
      command:hide('257',true)},'repeat-stale');
    c.step='repeat-window';
    await c.unchanged(async()=>{
      for(let i=0;i<c.repeatRequests;i++){
        assert.deepEqual(await repeat(),replay);
        await assert.rejects(stale,versionError);
      }
    });
    c.step='identity-checks';
    const both=await c.unchanged(()=>Promise.all([repeat(),repeat()]));
    assert.deepEqual(both,[replay,replay]);
    await assert.rejects(()=>c.unchanged(()=>c.tool('document_edit',{revision,requestId,enterEdit:true,
      command:hide('257',true)},'mismatched-id')),/已用于其他/u);
    c.checks.repeated=c.repeatRequests;
  }
  assert.equal((await readFirst(c)).hidden,true);await c.undo();
  assert.equal((await readFirst(c)).hidden,false);assert(!(await c.status()).canUndo);
  if(c.repeatRequests){
    c.step='retry-failed';
    await c.edit(hide('257',true),'tool',{requestId:'deduplicate-2'});
    assert.equal(c.ast.slides[1].hidden,true);await c.undo();
    assert(!c.ast.slides[1].hidden);assert(!(await c.status()).canUndo);
  }
  c.checks.replayedRevision=replay.revision;c.diskUnchanged();
});
add('A-07','P046',async c=>{
  await c.open();
  c.step='manual-write';const manual=c.now();await c.edit(hide('256',true),'command');
  c.step='agent-read';const live=await readFirst(c);
  assert(live.hidden);c.checks.toAgent=c.now()-manual;c.diskUnchanged();
  c.step='agent-write';const agent=c.now();await c.edit(hide('257',true),'tool');
  c.step='workbench-read';const view=await c.unchanged(()=>c.direct('preview',{view:'workbench'}));
  assert(view.content.presentation.slides.slice(0,2).every(s=>s.hidden));
  c.checks.toWorkbenchProjection=c.now()-agent;c.diskUnchanged();
});
add('A-08','P046',async c=>{
  await c.open();const initial=await readFirst(c);
  await c.edit(hide(initial.slideId,true));
  c.step='save';const before=c.revision,start=c.now(),saved=await c.save();c.checks.saveAndValidate=c.now()-start;
  assert.equal(saved.result.revision,c.revision);assert(!saved.result.dirty);
  assert.equal(saved.result.version,c.hash(saved.bytes));
  c.step='fresh';await c.reopen();
  const current=await readFirst(c);assert.equal(current.hidden,true);onlyFirst(saved,current);
  c.checks.revisions=[before,saved.result.revision,c.revision];
});
add('A-09','P046',async c=>{
  await c.open();const first=await readFirst(c);
  await c.edit(hide(first.slideId,true));const before=c.revision;
  const saved=await c.save();
  const valid=c.revision,started=c.now(),requestId='recover-intent';
  c.step='stale-write';
  await assert.rejects(()=>c.unchanged(()=>c.tool('document_edit',{revision:before,requestId,enterEdit:true,
    command:hide('257',true)},'stale-after-save')),versionError);
  c.step='relocate';
  const target=(await c.read({scope:'slide',slideId:'257'})).pptx.slide;
  assert(!target.hidden);assert.equal(target.page,2);
  c.step='retry';await c.edit(hide(target.slideId,true),'tool',{requestId});
  assert.equal(c.revision,valid+1);
  c.checks.elapsed=c.now()-started;assert(c.ast.slides[1].hidden);await c.undo();
  assert(!c.ast.slides[1].hidden&&c.ast.slides[0].hidden);
  assert.equal(c.hash(readFileSync(c.path)),c.hash(saved.bytes));
});
add('A-10','P046',async c=>{
  await c.open();c.step='manual';await c.edit(hide('256',true),'command');
  c.step='agent';await c.edit(hide('257',true),'tool');c.diskUnchanged();
  const replacement=c.readInput('P047');
  writeFileSync(c.path,replacement);
  if(c.saveRace){
    c.step='overlap';
    c.checks.race=await c.unchanged(c.saveRace);
    assert.deepEqual(readFileSync(c.path),replacement);
  }
  c.step='conflict';
  await assert.rejects(()=>c.unchanged(()=>c.tool('document_save',{revision:c.revision},'conflict')),/磁盘|外部/u);
  assert.deepEqual(readFileSync(c.path),replacement);
  assert((await c.status()).dirty);
  c.step='explicit-new-path';
  const copy=c.path+'.recovered.pptx';
  const saved=await c.tool('document_save',{revision:c.revision,path:copy},'save-copy');
  assert.deepEqual(readFileSync(c.path),replacement);assert(!saved.dirty);
  assert.equal(saved.version,c.hash(readFileSync(copy)));
  await c.close();c.step='fresh-path';
  for(const page of [1,2,3]){
    const restored=await c.tool('document_read',{path:copy,pptx:{scope:'slide',page}});
    assert.equal(restored.content.pptx.slide.hidden,page<3);
    assert.equal(restored.document.readSource,'saved');
  }
  c.checks.conflictingSource=c.hash(replacement);c.checks.recovered=saved.version;
});
add('A-11','P115',async c=>{
  await c.open();
  c.step='compact';const short=await c.read({scope:'slides',limit:1});
  assert.equal(short.pptx.slides.items.length,1);c.checks.compactDetail=c.trace.steps.at(-1).detailBytes;
  c.step='small';const small=await c.read({scope:'slides',limit:4,detail:true});
  const window=small.pptx.slides;
  assert.equal(window.items.length,4);assert.equal(window.nextOffset,4);
  c.step='full';const all=await walk(c,100,true,'large');
  assert.deepEqual(window.items,all.slice(0,4));assert.equal(all.length,160);
  c.checks.total=all.length;c.checks.next=window.nextOffset;
  c.checks.externalized=c.trace.steps.filter(x=>x.detailBytes).length;assert(c.checks.externalized>=2);
});
add('A-13','P130',async c=>{
  await c.open();const target={slideId:'258',shapeId:'71'};
  async function locate(phase){
    c.step=phase;
    const {snapshot}=await c.read({scope:'slide',slideId:target.slideId});
    const center=await c.measure('project-center',()=>childCenter(c));
    const region={x:center.x-2,y:center.y-2,width:4,height:4};
    const query={scope:'region',slideId:target.slideId,snapshot,region};
    const found=(await c.read(query)).pptx.hits.items.find(h=>h.shapeId===target.shapeId);
    assert.deepEqual(found.groupPath,['79','78']);
    const shape=(await c.read({scope:'shape',slideId:found.slideId??target.slideId,shapeId:found.shapeId})).pptx.shape;
    assert.deepEqual(shape.groupPath,found.groupPath);
    const image=await c.render({snapshot,page:3,width:960},'review');
    return {query,x:shape.bounds.x,bounds:shape.bounds,center,digest:image.digest};
  }
  const before=await locate('identify');
  c.step='verify';
  const caps=(await c.read({scope:'capabilities',...target})).pptx.capabilities;
  const op=c.command('setShapeTransform',{...target,bounds:{...before.bounds,x:before.x+127000}});
  assert(caps.operations.some(o=>o.command===op.kind&&o.status==='candidate'));
  const dry=await c.unchanged(()=>c.tool('document_edit',{revision:c.revision,dryRun:true,enterEdit:true,command:op},'preflight'));
  assert.equal(dry.preflight.valid,true);assert.equal(dry.preflight.wouldChange,true);
  c.step='write';await c.edit(op);
  await assert.rejects(()=>c.read(before.query,undefined,'stale'),versionError);
  const live=await locate('live');
  assert.equal(live.x,before.x+127000);assert.notDeepEqual(live.center,before.center);assert.notEqual(live.digest,before.digest);
  c.diskUnchanged();
  c.step='save';const saved=await c.save();
  assert.deepEqual(saved.changed,['ppt/slides/slide3.xml']);
  c.step='reopen';await c.reopen();const reopened=await locate('fresh');
  assert.deepEqual(reopened.center,live.center);assert.equal(reopened.digest,live.digest);
  c.checks.positions=[before.center,live.center,reopened.center];c.checks.png=[before.digest,live.digest];
});
for(const key of ['P078','P138'])add('A-14',key,async c=>{
  await c.open();
  const shared=key==='P138',value=shared?38:39;
  const target={slideId:'257',shapeId:shared?'5':'6'};
  async function checkPoint(slideId,expected){
    const base={scope:'chart',...target,slideId,seriesIndex:0,pointIndex:1};
    const p=(await c.read(base,undefined,'cache-'+slideId)).pptx.chart;
    assert.equal(p.series.selectedPoint.value,expected);
    const q=(await c.read({...base,detail:true},undefined,'workbook-'+slideId)).pptx.chart;
    assert.equal(q.source.kind,'embedded');assert.equal(q.pointSource.matchesCache,true);
    assert.equal(q.pointSource.reference,'B3');assert.equal(q.pointSource.value,expected);
    return q.source.partPath;
  }
  c.step='initial';const source=await checkPoint('257',value);
  if(shared)assert.equal(await checkPoint('258',value),source);
  const command=changeSeries(c,target);
  c.step='preflight';
  const dry=await c.unchanged(()=>c.tool('document_edit',{command,dryRun:true,enterEdit:true,revision:c.revision},'preflight'));
  assert.equal(dry.preflight.valid,true);assert.equal(dry.preflight.wouldChange,true);
  c.step='write';await c.edit(command);c.diskUnchanged();
  c.step='live';await checkPoint('257',71);
  if(shared)await checkPoint('258',value);
  c.step='save';const saved=await c.save();
  c.step='reopen';await c.reopen();
  const workbook=await checkPoint('257',71);
  assert(saved.changed.includes(workbook));
  if(shared){
    assert.equal(await checkPoint('258',value),source);assert.notEqual(source,workbook);
    assert.deepEqual(unzipSync(saved.bytes)[source],unzipSync(c.original)[source]);
  }
  const packed=unzipSync(saved.bytes)[workbook];
  const sheet=Buffer.from(unzipSync(packed)['xl/worksheets/sheet1.xml']).toString();
  assert.match(sheet,/<(?:\w+:)?c\b[^>]*?r="B3"[^>]*>\s*<(?:\w+:)?v>71(?:\.0+)?<\//u);
  Object.assign(c.checks,{source,workbook,old:value,written:71,neighbor:shared?value:null});
});
