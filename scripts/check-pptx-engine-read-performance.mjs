// E-02. Count actual source reads, SHA-256 and session cache hits. Reuse
// exactly the same workspace path across a pair of independent host processes.
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {copyFileSync,existsSync,mkdirSync,readFileSync,renameSync,statSync,writeFileSync} from 'node:fs';
import {registerHooks} from 'node:module';
import {resolve,join} from 'node:path';
import {pathToFileURL,fileURLToPath} from 'node:url';
const hash=data=>createHash('sha256').update(data).digest('hex');
const [first,...args]=process.argv.slice(2);
if(first==='--trial')await trial(...args);
else {
  const [candidate,inputs,output,sequence='ABBAABBA']=args;
  assert(output&&/^[AB]+$/u.test(sequence));
  const trees={A:resolve(first),B:resolve(candidate)},reports=[];
  const source=resolve(inputs,'P115.pptx'),digest=hash(readFileSync(source));
  const base=resolve(output);
  mkdirSync(base,{recursive:true});
  for(const [index,side]of [...sequence].entries()){
    const folder=join(base,index+'-'+side);
    mkdirSync(folder);
    const path=join(folder,'source.pptx');
    copyFileSync(source,path);
    for(const phase of ['initial','restart']){
      const tree=trees[side],report=join(folder,phase+'.json');
      const child=spawnSync(process.execPath,[fileURLToPath(import.meta.url),'--trial',tree,folder,phase,resolve(inputs,'P046.pptx')],
        {encoding:'utf8',timeout:120000,env:{...process.env,MOKREW_DEFAULT_WORKSPACE_DIR:join(folder,phase+'-home')}});
      const entry={index,side,phase,status:child.status,signal:child.signal,
        ...(existsSync(report)?JSON.parse(readFileSync(report,'utf8')):{}),
        ...(child.error||child.status!==0?{error:child.error?.message??child.stderr.slice(-1800)}:{})};
      if(hash(readFileSync(path))!==digest)entry.error='Source changed';
      reports.push(entry);
      writeFileSync(join(base,'summary.json'),JSON.stringify({digest,node:process.version,sequence,reports}));
      console.log(index,side,phase,entry.error??entry.steps?.map(step=>step.reads.length));
    }
  }
  assert.equal(hash(readFileSync(source)),digest);
  assert.ok(reports.length&&reports.every(x=>!x.error&&x.status===0&&x.passed));
}

async function trial(tree,folder,phase,replacement){
  const source=join(folder,'source.pptx');
  const inputs=new WeakSet(),steps=[];
  const now=()=>performance.now();
  let current;
  globalThis.__pptxReadDigest=(bytes,fn)=>{
    if(!current||!inputs.has(bytes))return fn(bytes);
    const start=now(),result=fn(bytes);
    current.hashes.push({ms:now()-start,bytes:bytes.length,sha256:result});
    return result;
  };
  registerHooks({load(url,context,next){
    const loaded=next(url,context);
    if(!url.endsWith('/contracts/dist/file-text.js'))return loaded;
    const source=Buffer.from(loaded.source).toString('utf8').replace('export function versionOf(buffer) {',
      'export function versionOf(buffer) {return globalThis.__pptxReadDigest(buffer,computeVersion);} function computeVersion(buffer) {');
    return {...loaded,source};
  }});
  const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
  const runtime=new RunningTree(join(folder,phase+'-runtime'));
  const {id:workspace}=await runtime.dispatch('workspace.add',{path:folder});
  const service=runtime.tree.startById('mokrew.documents'),provider=runtime.tree.startById('mokrew.document.pptx');
  const files=service.files,stamps=service.sourceStamps,lookup=stamps.get;
  let swap;
  const report={steps,lock:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),
    device:statSync(source).dev,size:statSync(source).size};
  service.files={...files,readFileSync(path,...args){
    if(!current||path!==source)return files.readFileSync(path,...args);
    const start=now(),bytes=files.readFileSync(path,...args),ms=now()-start;
    inputs.add(bytes);
    current.reads.push({bytes:bytes.length,ms,mibPerSecond:bytes.length*1000/ms/2**20});
    return bytes;
  }};
  stamps.get=function(key){
    const start=now(),value=lookup.call(this,key);
    if(current)current.lookups.push({ms:now()-start,present:value!==undefined});
    return value;
  };
  const open=path=>runtime.dispatch('document.open',{path,workspace});
  const discard=id=>runtime.dispatch('document.discard',{id});
  const query=async(id,count)=>{
    const result=await runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',selector:{scope:'slide',page:1}});
    const ast=provider.get(id).native.ast();
    assert.equal(ast.presentation.slides.length,count);
    assert.equal(result.content.pptx.slide.slideId,ast.presentation.slides[0].id);
    return ast;
  };
  const step=async name=>{
    current={name,reads:[],hashes:[],lookups:[]};steps.push(current);
    const start=now(),{id}=await open(source);
    const ast=await query(id,160);
    current.ms=now()-start;current.peak=process.resourceUsage().maxRSS*1024;
    current.first=ast.presentation.slides[0].id;
    current.slides=ast.presentation.slides.length;
    current=undefined;
    return {ast,id};
  };
  try{
    const first=await step('first');
    for(const name of ['same','again']){
      const existing=await step(name);
      assert.equal(existing.id,first.id);
      assert.equal(existing.ast,first.ast);
    }
    await discard(first.id);
    const fresh=await step('afterDiscard');
    assert.notEqual(fresh.id,first.id);
    assert.notEqual(fresh.ast,first.ast);
    await discard(fresh.id);
    assert.equal(steps[0].reads.length,1);
    assert.equal(steps[3].reads.length,1);
    assert.ok(steps[1].lookups.length>0);
    assert.equal(steps[2].reads.length,0);
    for(const record of steps){
      assert.equal(record.reads.length,record.hashes.length);
      for(const d of record.hashes)assert.equal(d.sha256,hash(readFileSync(source)));
    }
    // Replace a separate authorized copy immediately after the original read,
    // while the provider still has to build the original AST.
    const race=join(folder,phase+'-race.pptx');
    copyFileSync(source,race);
    let replaced=false;
    service.files={...files,readFileSync(path,...args){
      const data=files.readFileSync(path,...args);
      if(path===race&&!replaced){
        replaced=true;
        swap=race+'.replacement';
        copyFileSync(replacement,swap);renameSync(swap,race);
      }
      return data;
    }};
    const a=await open(race);
    assert.ok(replaced);
    assert.equal(provider.get(a.id).native.ast().presentation.slides.length,160);
    const b=await open(race);
    assert.equal(b.id,a.id);
    await query(b.id,12);
    assert.equal(hash(readFileSync(race)),hash(readFileSync(replacement)));
    await discard(b.id);
    report.detectedConcurrentReplacement=true;
    report.passed=true;
  } finally {
    service.files=files;delete stamps.get;delete globalThis.__pptxReadDigest;
    await runtime.close();
    writeFileSync(join(folder,phase+'.json'),JSON.stringify(report));
  }
}
