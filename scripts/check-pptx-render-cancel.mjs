// Deterministic E07 native cancellation probes. The hooks request cancellation
// at a known point inside a stage. Product code decides where work stops.
// Keep these timings separate from UI runs and normal open benchmarks.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {registerHooks} from 'node:module';
import {spawnSync} from 'node:child_process';
import {readFileSync,appendFileSync,existsSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
const [old,next,inputs,out,rounds='4']=process.argv.slice(2);
if(!process.env.PPTX_CANCEL_TRIAL){
  assert(!existsSync(out));
  for(let round=0;round<Number(rounds);round++)for(const i of round%2?[1,0]:[0,1]){
    const {status}=spawnSync(process.execPath,['--expose-gc',fileURLToPath(import.meta.url),...process.argv.slice(2)],
      {stdio:'inherit',env:{...process.env,PPTX_CANCEL_TRIAL:JSON.stringify({round,i})},timeout:120000});
    if(status!==0)process.exit(status??1);
  }
}else{
  const {i,round}=JSON.parse(process.env.PPTX_CANCEL_TRIAL),tree=resolve(i?next:old);
  const fingerprint=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
  const input=readFileSync(join(inputs,'B300.pptx')),other=readFileSync(join(inputs,'P046.pptx'));
  const now=()=>performance.now();
  const samples=()=>({...process.memoryUsage(),highKiB:process.resourceUsage().maxRSS});
  registerHooks({ load(url,context,nextLoad){
    const result=nextLoad(url,context);
    const hooks=url.endsWith('/opc/readBudget.js')?[
      ['expand(part, size) {','globalThis.__renderCancel?.("expand",part);'],
      ['element(part, depth, number) {','if(number===1)globalThis.__renderCancel?.("parse",part);']
    ]:url.endsWith('/render/pageRaster.js')?[
      ['for (const shape of shapes ?? []) {','globalThis.__renderCancel?.("paint",shape.id);']
    ]:[];
    if(!hooks.length)return result;
    let source=Buffer.from(result.source).toString();
    for(const [anchor,code] of hooks){assert(source.includes(anchor));source=source.replace(anchor,anchor+code)}
    return {...result,source};
  }});
  if(process.env.PPTX_CANCEL_PROVIDER==='1'){
    const {create}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/format.js')));
    const engine=create();
    const id='test-open-cancellation',overview={view:'pptx-agent-ast',selector:{scope:'overview'}};
    const source=(name,bytes)=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
    const noSession=()=>assert.rejects(engine.project(id,overview),/文档未打开/u);
    for(const [phase,target] of [['pre',0],['expand',100],['parse',100],['paint',4]]){
      const controller=new AbortController();
      const trial={round,phase,target,fingerprint,route:'provider',input:hash(input),other:hash(other),started:now(),memory:{start:samples()}};
      let count=0;
      const abort=()=>{trial.requested=now();trial.memory.cancel=samples();controller.abort()};
      globalThis.__renderCancel=(kind,part)=>{
        if(kind!==phase||++count!==target)return;
        trial.part=part;
        abort();
      };
      try{
        if(phase==='pre')abort();
        await assert.rejects(async()=>{
          await engine.open(source('B300.pptx',input),controller.signal);
          assert.equal(phase,'paint','cancelled open registered a live document');
          await engine.project(id,{view:'pptx-agent-page',selector:{page:150,width:960}},controller.signal);
        },error=>{
          trial.stopped=now();
          assert.strictEqual(error,controller.signal.reason);
          assert.equal(error.name,'AbortError');
          return true;
        });
        trial.checks=count;
        assert.equal(count,target);
        trial.memory.stopped=samples();
        delete globalThis.__renderCancel;
        if(phase==='paint')engine.close(id);
        await noSession();
        trial.switch=now();
        const retry=new AbortController();
        await engine.open(source('P046.pptx',other),retry.signal);
        retry.abort(); // A completed open does not own future reads.
        const data=await engine.project(id,overview);
        assert.equal(data.revision,0);
        assert.equal(data.pptx.slides.total,12);
        const first=await engine.project(id,{view:'pptx-agent-ast',selector:{scope:'slide',page:1}});
        const page=await engine.project(id,{view:'pptx-agent-page',selector:{page:1,width:320}});
        assert.equal(page.metadata.slideId,first.pptx.slide.slideId);
        assert.equal(page.metadata.sha256,hash(page.bytes));
        trial.usable=now();trial.output=page.metadata.sha256;trial.pages=data.pptx.slides.total;
        trial.memory.active=samples();
        assert.equal(hash(await engine.serialize(id,true)),trial.other);
        assert.equal(hash(input),trial.input);
        engine.close(id);await noSession();global.gc();
        trial.memory.final=samples();trial.ok=true;
      }catch(error){trial.ok=false;trial.error=error.stack;console.error(error);process.exitCode=1}
      finally{delete globalThis.__renderCancel;engine.close(id)}
      appendFileSync(out,JSON.stringify(trial)+'\n');
      console.log(trial.route,round,phase,trial.part,trial.checks,trial.ok);
    }
  }else{
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  for(const [phase,target] of [['expand',100],['parse',100],['paint',4]]) {
    global.gc();
    const trial={round,phase,target,fingerprint,version:i?'after':'before',input:hash(input),other:hash(other),started:now(),memory:{start:samples()}};
    const controller=new AbortController();
    let count=0;
    globalThis.__renderCancel=(kind,name)=>{
      if(kind!==phase||++count!==target)return;
      trial.part=name;trial.memory.cancel=samples();trial.requested=now();controller.abort();
    };
    try{
      let doc;
      try{
        doc=open('B300.pptx',input,{signal:controller.signal});
        trial.opened=now();
        doc.preview({view:'pptx-agent-page',selector:{page:150,width:960},signal:controller.signal});
        assert.fail('operation ignored cancellation');
      }catch(e){
        trial.stopped=now();trial.memory.stopped=samples();trial.checks=count;
        assert.equal(e,controller.signal.reason);
        assert.equal(e.name,'AbortError');assert.equal(count,target);
      }finally{
        delete globalThis.__renderCancel;
        if(doc){assert.equal(doc.pageCacheStats().count,0);doc.close();assert(Object.values(doc.retainedState()).every(n=>n===0))}
      }
      trial.switch=now();
      const active=open('P046.pptx',other);
      const current=active.preview({view:'pptx-agent-page',selector:{page:1,width:320}});
      trial.usable=now();
      const page=active.ast().presentation.slides[0];
      assert.equal(current.metadata.slideId,page.id);assert.equal(current.metadata.sha256,hash(current.bytes));
      trial.memory.active=samples();trial.output=current.metadata.sha256;trial.pages=active.ast().presentation.slides.length;
      active.close();global.gc();
      trial.memory.final=samples();trial.ok=true;
    }catch(error){trial.ok=false;trial.error=error.stack;console.error(error);process.exitCode=1}
    appendFileSync(out,JSON.stringify(trial)+'\n');
    console.log(trial.version,round,phase,trial.part,trial.checks,trial.ok);
  }
  }
}
