// E-09. This isolated runtime never uses the application's normal profile.
// Dirty or shared presentations must stay live. Closing a clean view may
// release its parsed tree, but never the persistent document or its history.
import assert from 'node:assert/strict';
import { randomUUID,createHash } from 'node:crypto';
import { readFileSync,writeFileSync,rmSync,mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
const [tree,fixtures,output]=process.argv.slice(2);
const {RunningTree}=await import(pathToFileURL(resolve(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const area=mkdtempSync(join(tmpdir(),'pptx-clean-release-'));
process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(area,'home');
const engine=new RunningTree(join(area,'state'));
const result={build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),samples:{},checks:[]};
const sample=file=>{
  const bytes=readFileSync(join(fixtures,file));
  result.samples[file]=createHash('sha256').update(bytes).digest('hex');return bytes;
};
const original=sample('pptx/pptx-01-operations-briefing.pptx');
const doc=(op,data)=>engine.dispatch('document.'+op,data);
try{
  const {id:workspace}=await engine.dispatch('workspace.add',{path:area});
  const provider=engine.tree.startById('mokrew.document.pptx');
  const check=async(label,act)=>{
    const path=join(area,label+'.pptx');writeFileSync(path,original);
    const open=client=>doc('open',{workspace,path,editor:true,pptxEditorClient:client});
    const client=randomUUID();
    const {id,revision}=await open(client);
    const instance=provider.get(id).native;
    const release=async(token,version=revision,expected=false)=>{
      const {released}=await doc('releasePptxEditor',{id,client:token,revision:version});
      assert.equal(released,expected,label);
      assert(engine.store.read().documents.some(d=>d.id===id));
      if(expected){
        assert.throws(()=>provider.get(id),/文档未打开/u);
        assert(Object.values(instance.retainedState()).every(value=>value===0));
      }else assert.equal(provider.get(id).native,instance);
    };
    const operation=(op,fields={})=>doc(op,{workspace,id,...fields});
    const edit=async()=>{
      await operation('mode',{edit:true});
      return operation('command',{command:{kind:'presentation.setSlideHidden',slideId:'256',hidden:true},
        revision:(await operation('status')).revision});
    };
    await act({id,path,client,open,release,operation,edit,revision});
    result.checks.push(label);
  };
  await check('two-windows',async({id,open,client,release,operation,revision})=>{
    const second=randomUUID();
    assert.equal((await open(second)).id,id);
    await release(randomUUID());await release(client);await release(client);
    await release(second,revision,true);
    assert.equal((await open(randomUUID())).id,id);
    assert.equal((await operation('status')).revision,revision);
    assert.equal((await operation('preview',{view:'pptx-agent-ast',selector:{scope:'slide',page:1}})).content.pptx.slide.slideId,'256');
  });
  await check('old-client',async({open,client,release})=>{await open();await release(client)});
  await check('stale',({revision,client,release})=>release(client,revision+1));
  await check('changed-source',async({path,client,release})=>{
    writeFileSync(path,sample('pptx/pptx-02-shapes-groups-and-layering.pptx'));await release(client);
  });
  await check('dirty',async({client,release,edit,operation})=>{
    const {revision}=await edit();await release(client,revision);assert((await operation('status')).dirty);
  });
  await check('redo-history',async({client,release,edit,operation})=>{
    const {revision}=await edit();
    await operation('command',{direction:'undo',revision});
    const state=await operation('status');assert(state.canRedo);assert(!state.dirty);
    await release(client,state.revision);
    await operation('command',{direction:'redo',revision:state.revision});assert((await operation('status')).dirty);
  });
  await check('saved-history',async({client,release,edit,operation})=>{
    const {revision}=await edit();await operation('save',{revision});
    const state=await operation('status');assert(!state.dirty&&state.canUndo);await release(client,state.revision);
  });
  await check('workspace',async({id,path,client,release})=>{
    await engine.dispatch('workbench.save',{kind:'editors',slot:'home:'+workspace,workspace,
      value:{files:[{type:'document',resource:id,name:'workspace.pptx',localFile:path,path,workspaceId:workspace}]}});
    await release(client);
  });
  // Observe an in-progress projection with an explicit gate, then allow the
  // real provider to finish. No benchmark includes the injected waiting time.
  const gate=async(toRun,checkWhileBusy)=>{
    const project=provider.driver.projection;
    const entered=Promise.withResolvers(),resume=Promise.withResolvers();
    provider.driver.projection=async function(...args){
      entered.resolve();await resume.promise;return project.apply(this,args);
    };
    try{
      const pending=toRun();await Promise.race([entered.promise,pending.then(()=>assert.fail("provider gate was not reached"))]);
      try{await checkWhileBusy()}finally{resume.resolve()}
      await pending;
    }finally{provider.driver.projection=project}
  };
  await check('projecting',async({operation,client,release})=>{
    await gate(()=>operation('preview',{view:'pptx-agent-page',selector:{page:1,width:320}}),()=>release(client));
  });
  await check('cross-document-assembly',async({id,revision,client,release})=>{
    const path=join(area,'another.pptx');writeFileSync(path,original);
    const second=await doc('open',{workspace,path,editor:true,pptxEditorClient:randomUUID()});
    const target=join(area,'assembled.pptx');
    await gate(()=>doc('save',{id:second.id,workspace,path:target,copy:'pptx-assembly',
      sources:[{id:second.id,revision:second.revision,pages:[1]},{id,revision,pages:[1]}]}),()=>release(client));
    const copy=await doc('open',{workspace,path:target});
    assert.equal((await doc('preview',{workspace,id:copy.id,view:'pptx-agent-ast',selector:{scope:'slide',page:2}})).document.id,copy.id);
  });
  for(const file of ['pdf/comparison-28-painted-stroke-styles.pdf','docx/comparison-31-native-book-fold-reverse.docx',
    'xlsx/comparison-28-rtl-worksheet-and-split-view.xlsx']){
    const type=file.split('/')[0],path=join(area,'other.'+type),client=randomUUID();writeFileSync(path,sample(file));
    const {id,revision}=await doc('open',{workspace,path,editor:true,pptxEditorClient:client});
    const before=await doc('status',{id});assert.equal(before.format,type);
    assert.deepEqual(await doc('releasePptxEditor',{id,client,revision}),{released:false});
    assert.deepEqual(await doc('status',{id}),before);await doc('discard',{id,revision});
    result.checks.push(type+'-unaffected');
  }
  writeFileSync(output,JSON.stringify(result,null,2)+'\n',{flag:'wx'});console.log(result.checks);
}finally{await engine.close();rmSync(area,{recursive:true,force:true})}
