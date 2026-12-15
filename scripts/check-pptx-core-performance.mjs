// Run with node --expose-gc. Generate test inputs in memory from the authorized
// fixture; never duplicate a user's working document or open linked media.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { setImmediate } from 'node:timers/promises';
import { createCanvas } from '@napi-rs/canvas';
import { authorizedPptxSample } from './pptx-core-evidence.mjs';
import { derive } from './pptx-derive-performance.mjs';
import { unzipSync,zipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const directory=resolve(process.argv[2] ?? '../../test_echo_code/test1','__echoink_document_fixtures__/pptx');
const output=resolve(process.argv[3] ?? 'dist/test-results/pptx-performance');
const session=join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js');
const digest=data=>createHash('sha256').update(data).digest('hex');
const {createPptxDocumentSession:open}=await import(pathToFileURL(session));
const read=n=>readFileSync(join(directory,readdirSync(directory).find(name=>name.startsWith('pptx-'+n+'-') && name.endsWith('.pptx'))));
const ms=start=>Math.round((performance.now()-start)*100)/100;
const peak=()=>process.resourceUsage().maxRSS*1024;
function distribution(samples) {
  const sorted=[...samples].sort((a,b)=>a-b);
  const rank=q=>sorted[Math.ceil(q*sorted.length)-1];
  return {p50:rank(.5),p95:rank(.95),max:rank(1)};
}

async function trial(count,bytes,real=false) {
  await setImmediate();
  global.gc();
  const started=performance.now(),d=open('repeated.pptx',bytes), opened=ms(started);
  const queryStart=performance.now();
  const page=d.preview({view:'pptx-agent-ast',selector:{scope:'slide',page:1}});
  const query=ms(queryStart), readable=ms(started);
  assert.equal(d.ast().presentation.slides.length,count);
  if (!real) assert.ok(d.ast().presentation.slides.at(-1).elements.some(e=>e.type==='video'));
  const request={view:'pptx-agent-page',selector:{page:1,width:960}};
  d.clearPageCache({fonts:true});
  const time=performance.now(),first=d.preview(request),cold=ms(time),stable=ms(started);
  assert.equal(first.metadata.incomplete,false,'First page is incomplete');
  assert.ok(Object.keys(first.metadata.resources).every(p=>!/\.(mp4|wav)$/iu.test(p)));
  const supported = e=>e.type==='shape' && !e.locks?.noSelect && e.name!=='Bench';
  const slide=d.ast().presentation.slides.find(p=>p.elements.some(supported));
  if (!slide) throw new Error('No writable native shape');
  const target=slide.elements.find(supported);
  const change={kind:'presentation.setShapeName',slideId:slide.id,shapeId:target.id,name:'Bench'};
  const editStart=performance.now();
  assert.equal(d.preflight(change).changed,true);
  const preflight=ms(editStart),editable=ms(started);
  const warmStart=performance.now(),second=d.preview(request),warm=ms(warmStart);
  assert.deepEqual(first.bytes,second.bytes);
  assert.equal(d.pageCacheStats().hits,1);
  const smallStart=performance.now();
  const small=d.preview({...request,selector:{page:1,width:240,output:'thumbnail'}});
  const thumbnail=ms(smallStart);
  assert.equal(small.metadata.layoutHash,first.metadata.layoutHash);
  const before=d.ast().presentation.slides;
  const editTime=performance.now();
  d.apply(change);
  const edit=ms(editTime), firstCommit=ms(started);
  const reused=before.filter((s,index)=>d.ast().presentation.slides[index]===s).length;
  assert.equal(reused,count-1);
  const saveStart=performance.now();
  const written=d.serialize({archiveMode:'incremental'});
  const save=ms(saveStart);
  assert.notEqual(digest(written),digest(bytes));
  const original=unzipSync(bytes),saved=unzipSync(written);
  const changed=Object.keys(original).filter(k=>!saved[k] || digest(original[k])!==digest(saved[k]));
  assert.deepEqual(changed,[slide.partPath]);
  for(let i=1;i<20;i++)d.apply({...change,name:'Bench '+i});
  const undoStart=performance.now();
  for(let i=0;i<20;i++)assert.equal(d.undo(),true);
  const undo20=ms(undoStart);
  assert.equal(digest(d.serialize()),digest(bytes));
  const closeStart=performance.now();
  d.close();
  const close=ms(closeStart);
  assert.ok(Object.values(d.retainedState()).every(n=>n===0));
  return {opened,readable,query,stable,editable,firstCommit,edit,preflight,cold,warm,thumbnail,
    save,undo20,close,reused,pngBytes:first.bytes.length,thumbnailBytes:small.bytes.length,outputBytes:written.length,
    readBytes:Buffer.byteLength(JSON.stringify(page)),peakRssBytes:peak(),heapBytes:process.memoryUsage().heapUsed};
}
async function retention() {
  const bytes=read('07'),closed=[],refs=[],samples=[];
  for(let i=0;i<20;i++) {
    const d=open('history.pptx',bytes);
    refs.push(new WeakRef(d.ast()));
    const edits=i===0?100:1;
    for(let k=0;k<edits;k++)d.apply({kind:'presentation.setShapeName',slideId:'256',shapeId:'2',name:'Title '+k});
    d.preview({view:'pptx-agent-page',selector:{page:1,width:360}});
    for(let k=0;k<edits;k++)assert.equal(d.undo(),true);
    assert.deepEqual(d.serialize(),bytes);
    refs.push(new WeakRef(d.ast()));
    d.close();
    closed.push(d);
    assert.ok(Object.values(d.retainedState()).every(n=>n===0));
    assert.throws(()=>d.preview({view:'pptx-agent-page',selector:{page:1}}),/closed/u);
    assert.throws(()=>d.serialize(),/closed/u);
    await setImmediate();global.gc();
    const {heapUsed,rss,external}=process.memoryUsage();
    samples.push({cycle:i+1,edits,heapUsed,rss,external});
  }
  await setImmediate();global.gc();
  const live=refs.filter(r=>r.deref()!==undefined).length;
  assert.equal(live,0);
  return {closed:closed.length,retainedAst:live,samples};
}
async function budgets() {
  const { renderPage }=await import(pathToFileURL(join(session,'../render/pageRaster.js')));
  const records=[];
  function measure(kind,size,fn) {
    global.gc();
    const start=performance.now(),before=process.memoryUsage().rss;
    const info=fn();
    const {rss,heapUsed}=process.memoryUsage();
    records.push({kind,size,ms:ms(start),before,rss,heapUsed,peakRssBytes:peak(),...info});
  }
  for(const n of ['70','82']){
    const source=read(n),d=open(n+'.pptx',source),pages=d.ast().presentation.slides;
    for(const page of [1,Math.floor(pages.length/2),pages.length]) {
      measure(n,page,()=>{
        const image=d.preview({view:'pptx-agent-page',selector:{page,width:640}});
        assert.equal(image.metadata.slideId,pages[page-1].id);
        return {imageBytes:image.bytes.length,objects:image.metadata.drawingCount,failures:image.metadata.failures};
      });
    }
    if(n==='82'){
      const slide=pages[0],element=slide.elements[0];
      const snapshot={ast:d.ast(),entries:d.entries(),snapshot:'budget'};
      for(const count of [1000,10000,250000,250001])measure('segments',count,()=>{
        const drawing={...element,geometry:{paths:[{d:'M0 0 '+'L1 1 '.repeat(count-1)}]}};
        const value=renderPage(snapshot,{...slide,inheritedElements:[],elements:[drawing]},{width:240}).metadata;
        assert.equal(value.incomplete,count>250000,JSON.stringify({count,failures:value.failures}));
        if(value.incomplete)assert.equal(value.failures[0].reason,'geometry-budget');
        return {failures:value.failures};
      });
    }
    assert.equal(d.preview({view:'pptx-agent-ast',selector:{scope:'slide',page:2}}).pptx.slide.slideId,pages[1].id);
    assert.equal(digest(d.serialize()),digest(source));
    d.close();
  }
  for(const width of [1024,2048,4096,4097]){
    const path='ppt/media/image.png',parts=unzipSync(read('06'));
    // Valid encoded pixels at each increment, including the over-limit case.
    parts[path]=createCanvas(width,256).toBuffer('image/png');
    const source=zipSync(parts,{level:1});
    measure('png-width',width,()=>{
      const d=open('image.pptx',source);
      const page=p=>d.preview({view:'pptx-agent-page',selector:{page:p,width:480}}).metadata;
      const metadata=page(1);
      assert.equal(metadata.incomplete,width>4096);
      if(metadata.incomplete)assert.equal(metadata.failures[0].reason,'image-budget');
      assert.equal(page(2).incomplete,false);
      assert.equal(digest(d.serialize()),digest(source));
      d.close();
      return {failures:metadata.failures};
    });
  }
  return records;
}
if (process.argv[4]) {
  assert.ok(global.gc);
  if(process.argv[4]==='budgets') console.log(JSON.stringify(await budgets()));
  else if(process.argv[4]==='history') console.log(JSON.stringify(await retention()));
  else {
    const local=process.argv[4].startsWith('local-');
    let count=Number(process.argv[4]), bytes;
    if (local) {
      const manifest = JSON.parse(readFileSync(process.env.MOKREW_PPTX_LOCAL_CORPUS,'utf8'));
      const entry = manifest[Number(process.argv[4].slice(6))];
      if (!entry?.allowCopy || !entry.tags?.includes('large')) throw new Error('Large document is not authorized for a local editing trial');
      bytes=authorizedPptxSample(entry).bytes;
      const probe=open('local.pptx',bytes);
      count=probe.ast().presentation.slides.length;
      probe.close();
      if (count<100) throw new Error('Expected a large presentation');
    } else bytes=derive(count,read('55'));
    const samples=[];
    for(let run=0;run<5;run++)samples.push(await trial(count,bytes,local));
    const metrics=Object.fromEntries(Object.keys(samples[0]).map(k=>[k,distribution(samples.map(s=>s[k]))]));
    console.log(JSON.stringify({count,fixture:local?'authorized-local':'55',digest:digest(bytes),inputBytes:bytes.length,repetitions:samples.length,samples,metrics}));
  }
} else {
  mkdirSync(output,{recursive:true});
  const results={runtime:process.version,profile:'Engine only. Milliseconds from open to readable, stable PNG, editable (preflight), firstCommit. Separate query, preview cold/warm, thumbnail, edit, incremental save, undo20, close costs.',sessionSha256:digest(readFileSync(session)),
    platform:process.platform,arch:process.arch,samples:[]};
  const manifest=process.env.MOKREW_PPTX_LOCAL_CORPUS;
  const large=manifest ? JSON.parse(readFileSync(manifest,'utf8')).flatMap((row,i)=>
    row.tags?.includes('large') && row.allowCopy===true ? ['local-'+i] : []) : [];
  results.localTrials={requested:large.length, completed:0, incomplete:0};
  for(const name of ['budgets','history','30','100','300',...large]) {
    const result=spawnSync(process.execPath,['--expose-gc',process.argv[1],resolve(directory,'../..'),output,name],{encoding:'utf8',timeout:240000});
    if(name.startsWith('local-')) {
      if (result.status!==0) {
        // Do not put filenames or document content from local errors in the shared report.
        results.localTrials.incomplete++;
        writeFileSync(join(output,'performance.json'),JSON.stringify(results,null,2)+'\n');
        continue;
      }
      results.localTrials.completed++;
    }
    if(result.status!==0)throw result.error ?? new Error(result.stderr || result.signal);
    const row=JSON.parse(result.stdout);
    if(name==='budgets')results.budgets=row;
    else if(name==='history')results.history=row;
    else results.samples.push(row);
    writeFileSync(join(output,'performance.json'),JSON.stringify(results,null,2)+'\n');
    console.log(name,row.metrics?.opened ?? row.retainedAst ?? row.length);
  }
  assert.equal(results.localTrials.incomplete,0,'Some authorized local presentations did not complete the editing benchmark');
}
