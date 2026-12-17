// Compare actual document.save transactions in two isolated local runtime trees.
// Every target is a private test copy. Failure injection is restricted to its
// staging descriptor or pre-rename check, never the source or runtime store.
import assert from 'node:assert/strict';
import { createHash,randomUUID } from 'node:crypto';
import fs from 'node:fs';
import { installPptxSaveProbe,observePptxSave } from './pptx-save-probes.mjs';
import { basename,join,resolve } from 'node:path';
import { fileURLToPath,pathToFileURL } from 'node:url';
import { spawnSync } from 'node:child_process';

const [mode,...args]=process.argv.slice(2);
const hash=b=>createHash('sha256').update(b).digest('hex');
const lock=tree=>fs.readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const clock=()=>performance.now();
const peak=()=>process.resourceUsage().maxRSS*1024;
if(mode!=='--trial'){
  const [candidate,inputs,out,which='ABBAABBA',filter='.']=args;
  assert(out&&/^[AB]+$/.test(which),'baseline candidate inputs output [sequence] [filter]');
  const base=resolve(out);
  fs.mkdirSync(base,{recursive:true});
  const suite={builds:{A:lock(mode),B:lock(candidate)},node:process.version,which,filter,runs:[]};
  const program=fileURLToPath(import.meta.url);
  for (const id of ['P046','P115'].filter(x=>new RegExp(filter).test(x))) {
    const input=resolve(inputs,id+'.pptx');
    const digest=hash(fs.readFileSync(input));
    for(const [index,key] of [...which].entries()){
      const folder=join(base,id+'-'+index+'-'+key);
      fs.mkdirSync(folder);
      const trial=spawnSync(process.execPath,['--expose-gc',program,'--trial',resolve(key==='A'?mode:candidate),input,folder],
        {encoding:'utf8',timeout:150_000,env:{...process.env,MOKREW_DEFAULT_WORKSPACE_DIR:join(folder,'home')}});
      const stats=join(folder,'result.json');
      const result={id,index,key,status:trial.status,signal:trial.signal,digest,
        ...(fs.existsSync(stats)?JSON.parse(fs.readFileSync(stats,'utf8')):{}),
        ...(trial.error||trial.status!==0?{error:trial.error?.message??trial.stderr.slice(-2000)}:{})};
      suite.runs.push(result);
      fs.writeFileSync(join(base,'summary.json'),JSON.stringify(suite));
      console.log(id,index,key,result.status,result.events?.length,result.error?.slice(0,350)??'ok');
    }
    assert.equal(hash(fs.readFileSync(input)),digest);
  }
  assert.ok(suite.runs.length);
  if(suite.runs.some(r=>r.status!==0||r.error||!r.passed))process.exitCode=1;
}else await trial(...args);

async function trial(tree,input,folder){
  installPptxSaveProbe();
  const load=(pkg,part)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',part)));
  const {RunningTree}=await load('tree','startup.js');
  const {createPptxDocumentSession:open}=await load('growth.document.pptx','engine/pptxRuntime/session.js');
  const {readOoxmlArchive:archive}=await load('document','opc/opc/package.js');
  const original=fs.readFileSync(input);
  const sourceParts=archive(original);
  const path=join(folder,'source.pptx');
  const engine=new RunningTree(join(folder,'runtime'));
  const {id:workspace}=await engine.dispatch('workspace.add',{path:folder});
  const service=engine.tree.startById('mokrew.documents');
  const provider=engine.tree.startById('mokrew.document.pptx');
  const stats={events:[],files:[],rounds:[],recovery:[],unchanged:[]};
  let id;
  const call=(suffix,options={})=>engine.dispatch('document.'+suffix,{id,...options});
  const attach=async (filename,edit=true)=>{
    const view=await engine.dispatch('document.open',{workspace,path:filename});
    id=view.id;
    if(edit)await call('mode',{edit:true});
    else await call('preview',{view:'pptx-agent-ast',selector:{scope:'slide',page:1}});
    assert.equal((await call('status')).mode,edit?'edit':'read');
    return provider.get(id).native;
  };
  const start=async(edit=true)=>{
    fs.writeFileSync(path,original);
    return attach(path,edit);
  };
  const first=doc=>doc.ast().presentation.slides[0];
  const action=async(doc,hidden)=>call('command',{revision:(await call('status')).revision,
    command:{kind:'presentation.setSlideHidden',slideId:first(doc).id,hidden}});
  const clean=async(expected=true)=>{
    assert.equal((await call('status')).dirty,!expected);
    assert.equal(provider.get(id).native.state().dirty,!expected);
  };
  const audit=(target,hidden)=>{
    const bytes=fs.readFileSync(target),parts=archive(bytes),reopened=open(target,bytes);
    try {
      assert.equal(!!first(reopened).hidden,hidden);
      assert.deepEqual([...parts.keys()].sort(),[...sourceParts.keys()].sort());
      const changed=[...parts].filter(([p,v])=>Buffer.compare(sourceParts.get(p),v)!==0).map(([p])=>p);
      assert.ok(changed.every(p=>p===first(reopened).partPath));
      stats.files.push({name:basename(target),hidden,sha256:hash(bytes),changed,parts:parts.size,bytes:bytes.length,
        rels:[...parts.keys()].filter(k=>k.endsWith('.rels')).length,
        resources:hash(JSON.stringify([...parts].filter(([k])=>/^ppt\/(media|embeddings|fonts)\//.test(k))
          .map(([k,v])=>[k,hash(v)]).sort()))});
    } finally {reopened.close();}
    return bytes;
  };

  // stageWrite uses a random staging name, then rename or link. Resolve that
  // descriptor within this file's atomic callback, leaving all other I/O alone.
  async function save(label,options={},failure){
    const target=options.path??path;
    const revision=(await call('status')).revision;
    const event={label,transaction:randomUUID(),revision,stages:[],target:basename(target)};
    stats.events.push(event);
    const t0=clock();
    const probe=observePptxSave(service,target,event,t0,failure);
    try {
      event.request=clock()-t0;
      const result=await call('save',{revision,...options});
      event.reply=clock()-t0;
      assert.ok(!failure);
      event.resultRevision=result.revision;
      event.dirty=result.dirty;
      if(event.stages.some(x=>x.name==='atomic')){
        if (!options.copy) assert.ok(event.stages.some(x=>x.name==='acceptSaved'));
        assert.ok(event.stages.some(x=>x.name==='fsync'));
        assert.ok(event.stages.some(x=>x.name==='renameSync'||x.name==='linkSync'));
      }
      return result;
    } catch(err){
      event.reply=clock()-t0;
      event.code=err.code;
      if(!failure||!probe.hit()||!['ENOSPC','EACCES'].includes(err.code))throw err;
      assert.ok(!fs.readdirSync(folder).some(n=>n.endsWith('.tmp')));
      event.cleaned=clock()-t0;
    } finally {
      probe.close();
      event.peak=peak();event.memory=process.memoryUsage();
    }
  }

  try {
    let doc=await start(false);
    const originalHidden=!!first(doc).hidden;
    const edited=!originalHidden;
    for(const kind of ['fresh','same','undone']){
      if(kind==='same')await call('mode',{edit:true});
      const before=await call('status'),clockStart=clock(),prior=doc.ast();
      if(kind==='same')await action(doc,originalHidden);
      if(kind==='undone'){
        await action(doc,edited);
        await call('command',{direction:'undo',revision:(await call('status')).revision});
      }
      const actionMs=clock()-clockStart;
      const ready=await call('status');
      assert.equal(ready.dirty,false);
      assert.equal(doc.ast(),prior);
      const copy=join(folder,kind+'.pptx'),previous=doc.lastCompilation();
      await save(kind,{copy:'pptx-copy',path:copy});
      const persistedMs=clock()-clockStart;
      const compiled=doc.lastCompilation();
      if(previous!==compiled){
        assert.equal(compiled.archiveMode,'original');
        assert.equal(compiled.regeneratedCount,0);
        assert.equal(compiled.reusedCount,sourceParts.size);
      }
      assert.deepEqual(audit(copy,originalHidden),original);
      assert.deepEqual(fs.readFileSync(path),original);
      const after=await call('status');
      assert.equal(after.mode,before.mode);
      assert.equal(after.revision,ready.revision);
      assert.equal(doc.ast(),prior);
      stats.unchanged.push({kind,mode:before.mode,before:before.revision,ready:ready.revision,after:after.revision,
        actionMs,persistedMs,identicalAst:true,unchangedSource:true,sameBytes:true,dirty:after.dirty,
        compilation:previous===compiled?null:compiled,outputBytes:original.length});
      await clean();
    }
    await call('discard');
    if(basename(input)==='P046.pptx'){
      for(const failure of ['partial','replace']){
        doc=await start();
        await action(doc,edited);
        const pending=doc.ast(),t0=clock();
        await save('fault-'+failure,{},failure);
        const rejected=stats.events.at(-1);
        assert.deepEqual(fs.readFileSync(path),original);
        await clean(false);assert.equal(first(doc).hidden,edited);
        assert.equal(doc.ast(),pending);
        const available=clock()-t0;
        const sourceAgain=audit(path,originalHidden);
        assert.deepEqual(sourceAgain,original);
        const retryStart=clock()-t0;
        await save('retry-'+failure);
        const retry=stats.events.at(-1),written=clock()-t0;
        await clean();
        const bytes=audit(path,edited);
        stats.recovery.push({failure,failed:rejected.transaction,retry:retry.transaction,available,retryStart,written,
          verified:clock()-t0,original:hash(sourceAgain),output:hash(bytes),samePendingAst:true});
        if(failure==='partial')await call('discard');
      }
      await save('already-clean');await clean();audit(path,edited);
      // A clean cursor is not permission to ignore changes made by a peer.
      fs.writeFileSync(path,original);
      await assert.rejects(()=>save('external-while-clean'),/磁盘文件已外部修改/u);
      assert.deepEqual(fs.readFileSync(path),original);
      await call('discard');
      doc=await start();
      await action(doc,edited);
      const target=join(folder,'replacement.pptx');
      fs.writeFileSync(target,original);
      const previous=await save('confirm-copy',{copy:'pptx-copy',path:target});
      assert.ok(previous.existingVersion);
      assert.deepEqual(fs.readFileSync(target),original);
      await save('replace-copy',{copy:'pptx-copy',path:target,overwriteVersion:previous.existingVersion});
      audit(target,edited);await clean(false);
      assert.equal((await call('status')).path,path);
      const dest=join(folder,'save-as.pptx');
      await save('save-as',{path:dest});await clean();
      assert.equal((await call('status')).path,dest);
      audit(dest,edited);assert.deepEqual(fs.readFileSync(path),original);
      await call('discard');
    }
    doc=await start();
    for(let i=0;i<(basename(input)==='P115.pptx'?4:1);i++){
      const changed=!first(doc).hidden;
      await action(doc,changed);
      await save('round-'+i);await clean();
      await call('discard');
      const t=clock();
      doc=await attach(path);
      const ms=clock()-t;
      assert.equal(!!first(doc).hidden,changed);
      await clean();
      const bytes=audit(path,changed);
      stats.rounds.push({i,ms,sha256:hash(bytes),memory:process.memoryUsage(),peak:peak()});
    }
    await call('discard');
    stats.passed=true;
  } finally {
    await engine.close();
    fs.writeFileSync(join(folder,'result.json'),JSON.stringify(stats));
  }
}
