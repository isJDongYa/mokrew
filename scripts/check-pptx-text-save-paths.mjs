// Measure an actual body edit through all three PPTX save routes in local Hosts.
// One fresh process per trial, one of each route per deck, no writes to test1.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import fs from 'node:fs';
import {join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {installPptxSaveProbe,observePptxSave} from './pptx-save-probes.mjs';

const sha=data=>createHash('sha256').update(data).digest('hex');
const [a,b,folder,sequence='ABBAABBA']=process.argv.slice(2);
const tests=[['P046','pptx-01-operations-briefing.pptx',0],['P115','pptx-70-large-composite-geometry.pptx',2]];
const input=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx');
const treeHash=tree=>fs.readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const at=()=>performance.now();
const bytes=file=>fs.readFileSync(file);
const digest=file=>sha(bytes(file));
if(a!=='--trial'){
  assert.ok(a&&b&&folder&&/^[AB]+$/u.test(sequence));
  const report={sequence,node:process.version,trees:{A:treeHash(a),B:treeHash(b)},runs:[]};
  fs.mkdirSync(folder);
  const expected=new Map();
  for(const [index,key] of [...sequence].entries()){
    const dst=resolve(folder,index+'-'+key);
    fs.mkdirSync(dst);
    const child=spawnSync(process.execPath,[fileURLToPath(import.meta.url),'--trial',resolve(key==='A'?a:b),dst],
      {encoding:'utf8',timeout:150000,maxBuffer:1e6});
    const results=join(dst,'events.json');
    const run={key,index,status:child.status,signal:child.signal,error:child.error?.message??child.stderr?.slice(-620),
      ...(fs.existsSync(results)?JSON.parse(bytes(results)):{})};
    report.runs.push(run);
    fs.writeFileSync(join(folder,'summary.json'),JSON.stringify(report));
    console.log(index,key,child.status,run.events?.length,run.error||'verified');
    if(run.status===0&&run.ok){
      assert.equal(run.events.length,tests.length*3);
      for(const e of run.events){
        const prior=expected.get(e.label);
        if(prior)assert.deepEqual([e.source,e.output],[prior.source,prior.output],e.label+' differs across builds');
        expected.set(e.label,e);
      }
    }
  }
  assert.ok(report.runs.every(run=>run.ok&&run.status===0));
}else{
  installPptxSaveProbe();
  const load=(pkg,part)=>import(pathToFileURL(join(b,'node_modules/@mokrew',pkg,'dist',part)));
  const {RunningTree}=await load('tree','startup.js');
  const {createPptxDocumentSession:open}=await load('growth.document.pptx','engine/pptxRuntime/session.js');
  const {readOoxmlArchive:archive}=await load('document','opc/opc/package.js');
  const runtime=new RunningTree(join(folder,'runtime'));
  const service=runtime.tree.startById('mokrew.documents');
  const provider=runtime.tree.startById('mokrew.document.pptx');
  const state={events:[]};
  try{
    const project=join(folder,'test-project');
    fs.mkdirSync(project);
    const {id:workspace}=await runtime.dispatch('workspace.add',{path:project});
    for(const [code,sample,index] of tests){
      const original=bytes(join(input,sample)),source=sha(original);
      const originalParts=archive(original,{packIri:true});
      const field=doc=>doc.ast().presentation.slides[index].elements.find(el=>el.id==='2').textBody.paragraphs[0].runs[0].text;
      for(const route of ['save-as','in-place','copy']){
        const label=code+'-'+route;
        const path=join(project,label+'.pptx');
        const target=route==='in-place'?path:join(project,label+'-result.pptx');
        fs.writeFileSync(path,original,{flag:'wx'});
        const {id}=await runtime.dispatch('document.open',{workspace,path});
        const call=(method,args={})=>runtime.dispatch('document.'+method,{id,...args});
        await call('mode',{edit:true});
        const doc=provider.get(id).native;
        const page=doc.ast().presentation.slides[index];
        const text=field(doc),replacement='v'+text;
        const command={kind:'presentation.setShapeTextCharacters',slideId:page.id,shapeId:'2',
          replacements:[{paragraphIndex:0,runIndex:0,expected:text,text:replacement}]};
        const revision=(await call('status')).revision;
        const editStart=at();
        await call('command',{revision,command});
        const edited=at(),before=await call('status');
        assert.ok(before.dirty&&before.revision>revision);
        assert.equal(field(doc),replacement);
        const ast=doc.ast();
        assert.ok(ast.dirtyFields['pptx:shape:'+page.id+':2'].includes('nativeTextBody'));
        const event={label,code,route,source,revision:before.revision,editMs:edited-editStart,stages:[]};
        state.events.push(event);
        if(route==='save-as'){
          const occupied=join(project,label+'-occupied.pptx');
          fs.writeFileSync(occupied,original,{flag:'wx'});
          const t=at();
          await assert.rejects(call('save',{path:occupied,revision:before.revision}),/另存目标已存在/u);
          event.conflictMs=at()-t;
          assert.equal(doc.ast(),ast);assert.deepEqual(await call('status'),before);
          assert.equal(digest(occupied),source);
        }
        const start=at(),probe=observePptxSave(service,target,event,start);
        try{
          await call('save',{revision:before.revision,...(route==='in-place'?{}:{path:target}),...(route==='copy'?{copy:'pptx-copy'}:{})});
          event.confirmMs=at()-start;
        }finally{probe.close()}
        const saved=await call('status');
        event.after=saved.revision;event.dirty=saved.dirty;
        assert.equal(saved.path,route==='copy'?path:target);
        assert.equal(saved.dirty,route==='copy');
        assert.equal(doc.ast(),ast);
        assert.equal(doc.state().dirty,route==='copy');
        const required=['serializePackage','atomic','fsync',route==='in-place'?'renameSync':'linkSync'];
        for(const name of required)assert.ok(event.stages.some(s=>s.name===name),name);
        assert.equal(event.stages.some(s=>s.name==='acceptSaved'),route!=='copy');
        const output=bytes(target),parts=archive(output,{packIri:true});
        event.output=sha(output);event.bytes=output.length;
        event.changed=[...parts].filter(([k,v])=>!originalParts.has(k)||Buffer.compare(v,originalParts.get(k))!==0).map(([k])=>k);
        assert.deepEqual(event.changed,[page.partPath]);assert.equal(parts.size,originalParts.size);
        event.unchanged=parts.size-1;
        if(route!=='in-place')assert.equal(digest(path),source);
        const cold=at(),opened=open(target,output);
        try{
          assert.equal(field(opened),replacement);
          assert.equal(opened.ast().presentation.slides[index].id,page.id);
        }finally{opened.close()}
        event.reopenMs=at()-cold;
        await call('command',{direction:'undo',revision:saved.revision});
        assert.equal(field(doc),text);
        await call('command',{direction:'redo',revision:(await call('status')).revision});
        assert.equal(field(doc),replacement);
        assert.equal((await call('status')).dirty,route==='copy');
        assert.equal(digest(target),event.output);
        await call('discard');
        event.peakMiB=process.resourceUsage().maxRSS/1024;
        event.ok=true;
      }
      assert.equal(digest(join(input,sample)),source);
    }
    state.ok=true;
  }finally{
    await runtime.close();
    fs.writeFileSync(join(folder,'events.json'),JSON.stringify(state));
  }
}
