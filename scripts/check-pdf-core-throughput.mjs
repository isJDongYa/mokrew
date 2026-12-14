import assert from 'node:assert/strict';
import test from 'node:test';
import {readFileSync,writeFileSync,mkdirSync,readdirSync,statSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {spawnSync} from 'node:child_process';
import {createRequire} from 'node:module';
import {engine,out,sample,sha,save,parse,read,compile} from './pdf-core-runtime.mjs';
import {raster} from './pdf-core-raster.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
const {atomicWrite}=await import(pathToFileURL(resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/storage/dist/index.js')));
const {createCanvas,loadImage}=createRequire(import.meta.url)('@napi-rs/canvas');
const long='pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf';
const files=[
  ['pdf-01-operations-report.pdf','Operations report'],
  ['pdf-21-scan-adjustments-and-export.pdf','Native manifest SCAN21 / intake sheet'],
  [long,'Parcel 0001'],
];
const round=x=>Math.round(x*1000)/1000;
const peak=()=>Math.max(process.resourceUsage().maxRSS*1024,process.memoryUsage().rss);
const stats=list=>{
  const sorted=list.toSorted((a,b)=>a-b);
  const pick=n=>sorted[Math.ceil(n*sorted.length)-1];
  return {n:sorted.length,median:pick(.5),p95:pick(.95),max:sorted.at(-1)};
};
const metrics=rows=>Object.fromEntries(Object.keys(rows[0]).filter(key=>typeof rows[0][key]==='number').map(
  key=>[key,stats(rows.map(row=>row[key]))]));
const text=(ast,page)=>read(ast,{scope:'text',page});

async function first(name,expected) {
  const t0=performance.now();
  const bytes=sample(name);
  const t1=performance.now();
  const doc=open(name,bytes);
  const ast=doc.ast();
  const t2=performance.now();
  const first=text(ast,1);
  const t3=performance.now();
  assert.ok(first.complete && first.items.some(r=>r.text===expected));
  const line=first.items.find(r=>r.text===expected);
  assert.ok(line.editTarget?.nodeId);
  const png=await raster(name,ast,1,2);
  const image=await loadImage(png);
  assert.ok(image.width>=540&&image.height>=540);
  const ctx=createCanvas(image.width,image.height).getContext('2d');
  ctx.drawImage(image,0,0);
  const data=ctx.getImageData(0,0,image.width,image.height).data;
  let ink=0;
  for(let p=0;p<data.length;p+=4) if(data[p+3]>80 && data[p]+data[p+1]+data[p+2]<620) ink++;
  assert.ok(ink>100);
  const t4=performance.now();
  const edited=doc.apply({operation:'replaceText',pageNumber:1,target:line.editTarget,text:expected.replace(/[A-Za-z]/,a=>a==='A'?'B':'A')});
  assert.ok(edited.changed);
  const t5=performance.now();
  const after=await raster(name,doc.ast(),1,2);
  const t6=performance.now();
  assert.notEqual(sha(after),sha(png));
  const decoded=await loadImage(after);
  assert.deepEqual([decoded.width,decoded.height],[image.width,image.height]);
  doc.undo();
  assert.deepEqual(text(doc.ast(),1).items.map(r=>r.text),first.items.map(r=>r.text));
  doc.close();
  const times={readMs:t1-t0,indexMs:t2-t1,queryMs:t3-t2,firstTextMs:t3-t0,paintAndVerifyMs:t4-t3,
    first144DpiMs:t4-t0,editMs:t5-t4,editedMs:t5-t0,repaintMs:t6-t5};
  return {bytes:bytes.length,objects:ast.objectNodes.size,pages:ast.pages.length,sha:sha(bytes),text:sha(JSON.stringify(first.items.map(r=>r.text))),
    image:sha(png),editedImage:sha(after),decodedRgbaBytes:data.byteLength,ink,pixels:[image.width,image.height],peak:peak(),...Object.fromEntries(Object.entries(times).map(([k,v])=>[k,round(v)]))};
}

function phase(fn) {
  const cpu=process.cpuUsage(),start=performance.now();
  const value=fn();
  const wall=performance.now()-start,cost=process.cpuUsage(cpu);
  return {value,times:{wall:round(wall),cpu:round((cost.user+cost.system)/1000),user:round(cost.user/1000),system:round(cost.system/1000)}};
}

function output(label,roundNumber,pages,mode) {
  const path=join(out,label);
  mkdirSync(path,{recursive:true});
  const dest=join(path,'document.pdf');
  const stages={};
  const step=(name,fn)=>{
    const {value,times}=phase(fn);
    stages[name]=times;
    return value;
  };
  const bytes=step('read',()=>sample(long));
  const doc=step('index',()=>open(long,bytes));
  const targets=step('resolve',()=>pages.map(pageNumber=>({operation:'replaceText',pageNumber,
    target:text(doc.ast(),pageNumber).items[0].editTarget,text:'Parcel '+(pageNumber+5000)})));
  const original=doc.ast();
  const edit=step('stage',()=>doc.apply(targets.length===1?targets[0]:{operation:'batch',edits:targets}));
  assert.ok(edit.changed);
  const ast=doc.ast();
  assert.notEqual(ast.model,original.model);
  assert.equal(ast.model.objects,original.model.objects);
  assert.equal(ast.model.objectReferences,original.model.objectReferences);
  assert.equal(ast.pages,original.pages);
  assert.throws(()=>ast.model.objects.clear(),/read-only/);
  assert.equal(ast.contentStreams.size,pages.length);
  assert.equal(original.contentStreams.size,0);
  assert.notEqual(text(original,pages[0]).items[0].text,targets[0].text);
  const target=step('plan',()=>plan(ast,mode));
  assert.ok(target.canCompile);
  const encoded=step('encode',()=>compile(ast,{mode}));
  if (mode==='incremental') assert.ok(encoded.subarray(0,bytes.length).equals(bytes));
  else assert.equal(target.preservePrefix,false);
  let tempBytes=0;
  const inspect=()=>{
    const files=readdirSync(path).filter(file=>file.endsWith('.tmp'));
    assert.equal(files.length,1);
    tempBytes=statSync(join(path,files[0])).size;
    assert.equal(tempBytes,encoded.length);
  };
  writeFileSync(dest,bytes);
  const stop=new AbortController();
  step('cancelAfterSync',()=>assert.throws(()=>atomicWrite(dest,encoded,0o600,()=>{
    inspect();
    stop.abort();
    stop.signal.throwIfAborted();
  }),{name:'AbortError'}));
  assert.deepEqual(readdirSync(path),['document.pdf']);
  assert.deepEqual(readFileSync(dest),bytes);
  step('syncAndPublish',()=>atomicWrite(dest,encoded,0o600,inspect));
  assert.deepEqual(readdirSync(path),['document.pdf']);
  const back=step('readBack',()=>readFileSync(dest));
  const recovered=step('verify',()=>{
    assert.deepEqual(back,encoded);
    const a=parse(back,{repairPageTree:false});
    assert.equal(a.pages.length,1000);
    assert.equal(a.model.objectReferences.unresolved.length,0);
    assert.equal(a.model.xref.revisions.length,mode==='incremental'?2:1);
    for(const target of targets) assert.equal(text(a,target.pageNumber).items[0].text,target.text);
    for(const page of [1,500,1000]) assert.equal(text(a,page).items[0].text,'Parcel '+String(page).padStart(4,'0'));
    return a;
  });
  doc.undo();
  assert.equal(text(doc.ast(),pages[0]).items[0].text,'Parcel '+String(pages[0]).padStart(4,'0'));
  doc.redo();
  assert.equal(text(doc.ast(),pages[0]).items[0].text,targets[0].text);
  doc.close();
  const totalMs=Object.entries(stages).filter(([id])=>id!=='cancelAfterSync').reduce((sum,[,cost])=>sum+cost.wall,0);
  const measured={round:roundNumber,pages:recovered.pages.length,edited:pages.length,objects:recovered.objectNodes.size,
    planned:target.objects.length,read:bytes.length,written:encoded.length,readBack:back.length,stagedAtCancel:tempBytes,
    tempPeak:tempBytes,peak:peak(),sha:sha(back),stages,totalMs:round(totalMs)};
  assert.ok(totalMs<30000&&measured.peak<=768*1024**2,JSON.stringify(measured));
  return measured;
}

if (process.argv[4]==='child') {
  const [name,expected]=files[Number(process.argv[5])];
  const cold=await first(name,expected);
  const hot=await first(name,expected);
  console.log(JSON.stringify({cold,hot}));
} else {
  test('PDF-K-211 independent new-process and reopened first text, real 144 dpi ink and edit',()=>{
    const data=[];
    for (const [idx,[name]] of files.entries()) {
      const results={cold:[],hot:[]},errors=[];
      for(let i=0;i<5;i++) {
        const child=spawnSync(process.execPath,[...process.argv.slice(1),'child',String(idx)],{timeout:60000,encoding:'utf8'});
        if (child.status!==0) {
          errors.push({status:child.status,signal:child.signal,reason:child.stderr.slice(0,560)});
          continue;
        }
        const {cold,hot}=JSON.parse(child.stdout.trim().split('\n').at(-1));
        for (const item of [cold,hot]) {
          assert.equal(item.image,cold.image);
          assert.equal(item.text,cold.text);
          assert.ok(item.editedMs<30000&&item.peak<=768*1024**2);
        }
        results.cold.push(cold);
        results.hot.push(hot);
      }
      const summary=Object.fromEntries(Object.entries(results).filter(([,rows])=>rows.length).map(([k,rows])=>[k,metrics(rows)]));
      data.push({name,results,errors,summary});
      save('first-page',data);
    }
    assert.deepEqual(data.flatMap(item=>item.errors),[]);
  });

  test('PDF-K-217 single vs batch vs rewrite, failed publish, retry, reopen',()=>{
    const twenty=Array.from({length:20},(_,i)=>25+i*50);
    const report=[];
    for (const [name,pages,mode] of [['one',[731],'incremental'],['many',twenty,'incremental'],['rewrite',twenty,'full']]) {
      const samples=[];
      for(let n=1;n<=5;n++) samples.push(output(name,n,pages,mode));
      const summary=metrics(samples);
      const breakdown=Object.fromEntries(Object.keys(samples[0].stages).map(k=>[k,metrics(samples.map(s=>s.stages[k]))]));
      report.push({name,pages,mode,summary,breakdown,samples});
      save('throughput',report);
    }
  });
}
