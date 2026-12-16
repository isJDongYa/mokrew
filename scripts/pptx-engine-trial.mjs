// One fresh process per sample/version/round. No network or external Office process.
import assert from 'node:assert/strict';
import { profileEdits,profileMedia } from './pptx-engine-density.mjs';
import { basename, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createHash } from 'node:crypto';
import { closeSync, fsyncSync, openSync, readFileSync, statSync, writeFileSync } from 'node:fs';
const [tree,file,id,stem,firstMode,recovery]=process.argv.slice(2);
const probes=process.env.MOKREW_PPTX_ENGINE_PROBES==='1'?await import('./pptx-engine-probes.mjs'):undefined;
const sha=data=>createHash('sha256').update(data).digest('hex');
const load=(pkg,part)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',part)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx','engine/pptxRuntime/session.js');
const {readOoxmlArchive:archive}=await load('document','opc/opc/package.js');
const peak=()=>process.resourceUsage().maxRSS*1024;
const row={id,device:statSync(file).dev,events:[],saves:[]};
const clock=()=>performance.now();
global.gc();
const t0=clock();
function measure(name,fn) {
  probes?.setStage(name);
  const start=clock();
  try {return fn();}
  finally {
    const end=clock();
    probes?.setStage('outside');
    row.events.push({name,start:start-t0,ms:end-start,peak:peak(),memory:process.memoryUsage()});
  }
}
const close=doc=>{
  doc.close();
  assert.ok(Object.values(doc.retainedState()).every(n=>n===0));
};
const digestParts=entries=>Object.fromEntries([...entries].map(([p,b])=>[p,sha(b)]));
const chart=(d,i)=>d.ast().presentation.slides[i].elements.find(e=>e.type==='chart');
const pages={P046:12,P085:2,P097:2,P101:4,P115:160,P123:4,P126:1,P137:3,P138:3,B30:30,B100:100,B300:300};
function check(d,type,cmd) {
  const first=d.ast().presentation.slides[0];
  if(type==='shared'){
    for(const i of [1,2]){
      const e=chart(d,i);
      assert.equal(e.series[0].values[0],97);
      assert.equal(e.workbookAst.sheets[0].cells.B2.value,97);
      assert.equal(e.sourceWorkbook.partPath,chart(d,1).sourceWorkbook.partPath);
    }
    assert.equal(chart(d,1).partPath===chart(d,2).partPath,id==='P137');
  } else if(type==='hidden') assert.equal(first.hidden,cmd.hidden);
  else assert.equal(first.elements.find(e=>e.id===cmd.shapeId)?.name,cmd.name);
}
function saveTrial(source,type,mode) {
  const label=type+'.'+mode+'.';
  const run=(name,fn)=>measure(label+name,fn);
  const doc=run('open',()=>open(basename(file),source));
  try {
    const slides=doc.ast().presentation.slides;
    const first=slides[0],shape=first.elements.find(e=>e.type==='shape'&&!e.locks?.noSelect);
    const cmd=type==='shared'?{kind:'presentation.setEmbeddedWorkbookCells',slideId:slides[1].id,shapeId:chart(doc,1).id,
      dataScope:'shared',changes:[{sheet:'Chart Data',cell:'B2',expected:42,value:97}]}:
      type==='hidden'?{kind:'presentation.setSlideHidden',slideId:first.id,hidden:!first.hidden}:
      {kind:'presentation.setShapeName',slideId:first.id,shapeId:shape.id,name:'Engine trial'};
    assert.equal(run('commit',()=>doc.apply(cmd,{baseRevision:0})).changed,true);
    const revision=doc.state().revision;
    check(doc,type,cmd);
    const reused=slides.filter((s,i)=>s===doc.ast().presentation.slides[i]).length;
    assert.equal(reused,slides.length-(type==='shared'?2:1));
    const out=run('serialize',()=>doc.serialize({archiveMode:mode}));
    const compiled=doc.lastCompilation();
    assert.equal(compiled.revision,revision);
    assert.equal(compiled.archiveMode,mode);
    assert.equal(doc.state().dirty,true);
    const target=stem+'-'+type+'-'+mode+'.pptx';
    run('copy',()=>{
      const fd=openSync(target,'wx');
      try {writeFileSync(fd,out);fsyncSync(fd);} finally {closeSync(fd);}
    });
    doc.acceptSaved(revision);
    assert.equal(doc.state().dirty,false);
    const bytes=run('readback',()=>readFileSync(target));
    assert.ok(bytes.equals(out));
    const reopened=run('reopen',()=>open(basename(target),bytes));
    try {
      assert.equal(reopened.ast().presentation.slides.length,slides.length);
      check(reopened,type,cmd);
    } finally {close(reopened);}
    const before=archive(source),after=archive(bytes);
    const original=digestParts(before),parts=digestParts(after);
    assert.deepEqual(Object.keys(original).sort(),Object.keys(parts).sort());
    const changed=Object.keys(parts).filter(p=>parts[p]!==original[p]).sort();
    if(type!=='shared') assert.deepEqual(changed,[first.partPath]);
    else assert.deepEqual(changed,[...new Set([chart(doc,1).sourceWorkbook.partPath,chart(doc,1).partPath,chart(doc,2).partPath])].sort());
    row.saves.push({type,mode,revision,reused,compiled,bytes:bytes.length,sha256:sha(bytes),changed,
      changedBytes:changed.reduce((s,k)=>s+after.get(k).length,0),parts:after.size,
      logicalHash:sha(JSON.stringify(Object.entries(parts).sort(([a],[b])=>a.localeCompare(b))))});
    return parts;
  } finally {close(doc);}
}

function trial(){
  const source=measure('read',()=>readFileSync(file));
  row.bytes=source.length;
  row.sha256=measure('digest',()=>sha(source));
  if(process.env.MOKREW_PPTX_ENGINE_PROFILE==='media'){
    return profileMedia({id,stem,row,source,sha,open,close,measure,archive});
  }
  if(process.env.MOKREW_PPTX_ENGINE_PROFILE==='density'){
    return profileEdits({id,stem,row,source,sha,open,close,measure,archive});
  }
  if(id==='P115') assert.equal(sha(measure('reread',()=>readFileSync(file))),row.sha256);
  if(id==='P151'||id==='P153'){
    const immediate=process.env.MOKREW_PPTX_ENGINE_PROFILE==='immediate';
    assert.throws(()=>measure('reject',()=>open(basename(file),source)),err=>{
      row.rejected=err.message;
      row.failure=err.diagnostic;
      return err.name==='PptxParseError';
    });
    if(!immediate)measure('recoverMemory',()=>global.gc());
    let bytes;
    const next=measure('next',()=>open(basename(recovery),bytes=readFileSync(recovery)));
    try {
      row.recovery={pages:next.ast().presentation.slides.length,sha256:sha(bytes),immediate};
      assert.equal(row.recovery.pages,12);
    } finally {close(next)}
    if(immediate)measure('recoverMemory',()=>global.gc());
    const {code,location}=row.failure;
    if(id==='P151'){
      assert.equal(code,'broken-relationship');
      assert.equal(location.partPath,'package/dispatch.xml');
      assert.equal(location.target,'./hall/missing.xml');
      assert.ok(location.relationshipId);
    } else {
      assert.equal(code,'invalid-archive');
      assert.equal(location.byteEnd,source.length);
      assert.ok(location.byteStart>=0&&location.byteStart<location.byteEnd);
    }
    assert.equal(sha(readFileSync(file)),row.sha256);
    assert.equal(sha(readFileSync(recovery)),row.recovery.sha256);
    return;
  }
  const doc=measure('open',()=>open(basename(file),source));
  try {
    const request=(name,selector)=>measure(name,()=>doc.preview({view:'pptx-agent-ast',selector}));
    const head=request('overview',{scope:'overview'});
    const page=request('slide',{scope:'slide',page:1});
    const slides=doc.ast().presentation.slides,first=slides[0];
    const hide=hidden=>({kind:'presentation.setSlideHidden',slideId:first.id,hidden});
    const receipt=measure('preflight',()=>doc.preflight(hide(!first.hidden)));
    assert.ok(receipt.changed);
    assert.equal(head.revision,0);assert.equal(page.snapshot,head.snapshot);
    assert.equal(head.pptx.slides.total,pages[id]);assert.equal(slides.length,pages[id]);
    assert.equal(page.pptx.slide.slideId,first.id);
    assert.equal(page.pptx.slide.sourcePart,first.partPath);
    assert.ok(head.pptx.slides.items.length);
    assert.equal(head.pptx.slides.items[0].slideId,first.id);
    assert.equal(new Set(slides.map(s=>s.id)).size,slides.length);
    if(id.startsWith('B'))assert.equal(first.partPath,'ppt/slides/slide2.xml');
    if(id==='P115')assert.equal(first.partPath,'ppt/slides/slide1.xml');
    row.model={slides:slides.length,first:first.partPath,firstId:first.id,
      elements:slides.reduce((n,s)=>n+s.elements.length,0),notes:slides.filter(s=>s.notes).length,
      masters:head.pptx.masterCount,layouts:head.pptx.layoutCount,themes:head.pptx.themeCount};
    if(process.env.MOKREW_PPTX_ENGINE_PROFILE==='structure'){
      // Count identities from the live AST after opening, outside the timed
      // stages. Stop at binary resources and skip shared references.
      const seen=new WeakSet(),identified=new Set();
      const walk=value=>{
        if(!value||typeof value!=='object'||ArrayBuffer.isView(value)||seen.has(value))return;
        seen.add(value);
        if(typeof value.meta?.nodeId==='string')identified.add(value.meta.nodeId);
        for(const child of Object.values(value))walk(child);
      };
      walk(doc.ast().presentation);
      const paths=slides.map(s=>s.partPath);
      assert.equal(new Set(paths).size,slides.length);
      assert.ok(identified.size>=slides.length+row.model.elements);
      row.model.identified=identified.size;
      row.model.identityHash=sha(JSON.stringify([...identified].sort()));
      row.model.last=paths.at(-1);
      row.model.orderHash=sha(JSON.stringify(slides.map(s=>[s.id,s.partPath])));
      if(id.startsWith('B'))assert.equal(row.model.last,'ppt/slides/slide1.xml');
      return;
    }
    if(id==='P101'){
      doc.clearPageCache({fonts:true});
      const render=(name,width)=>measure(name,()=>doc.preview({view:'pptx-agent-page',
        selector:{page:1,width,...width===240&&{output:'thumbnail'}}}));
      const cold=render('cold',960),hot=render('hot',960),thumb=render('thumbnail',240);
      const cache=doc.pageCacheStats();
      row.render={cache,results:[cold,hot,thumb].map(p=>({sha256:sha(p.bytes),size:p.bytes.length,
        layoutHash:p.metadata.layoutHash,incomplete:p.metadata.incomplete}))};
      assert.equal(cache.hits,1);assert.deepEqual(cold.bytes,hot.bytes);
      for(const p of [hot,cold,thumb]){
        assert.equal(p.metadata.incomplete,false);assert.equal(p.metadata.layoutHash,cold.metadata.layoutHash);
      }
    }
    if(id==='P046'||id==='P115'){
      row.noops=[];
      for (const step of ['untouched','same','undone']){
        if(step==='same') assert.equal(measure('noChange',()=>doc.apply(hide(!!first.hidden))).changed,false);
        if(step==='undone'){
          assert.equal(doc.apply(hide(!first.hidden)).changed,true);assert.ok(doc.undo());
        }
        const data=measure('noop.'+step,()=>doc.serialize());
        const compiled=doc.lastCompilation();
        row.noops.push({step,compiled,dirty:doc.state().dirty,sha256:sha(data),bytes:data.length});
        assert.ok(source.equals(data));assert.equal(compiled.regeneratedCount,0);assert.equal(doc.state().dirty,false);
      }
    }
  } finally {measure('close',()=>close(doc));}
  const physical=[];
  const parts=archive(source,{packIri:true},path=>physical.push(path));
  const uncompressed=[...parts.values()].reduce((n,b)=>n+b.length,0);
  row.container={logical:parts.size,physical:physical.length,uncompressed,ratio:uncompressed/source.length};
  const types=['P137','P138'].includes(id)?['shared']:id.startsWith('B')?['hidden','rename']:id==='P115'?['hidden']:[];
  for(const type of types){
    const other=firstMode==='full'?'incremental':'full';
    const a=saveTrial(source,type,firstMode),b=saveTrial(source,type,other);
    assert.deepEqual(a,b);
  }
}
try {trial();row.success=true;}
catch (err){row.error=err.stack;console.error(err);process.exitCode=1;}
finally {
  row.elapsed=clock()-t0;
  row.peak=peak();
  row.stages=probes?.results;
  writeFileSync(stem+'.json',JSON.stringify(row));
}
