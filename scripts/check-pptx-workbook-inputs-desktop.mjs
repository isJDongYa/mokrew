import assert from 'node:assert/strict';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync } from 'node:fs';
import { allowed, rejected, sourceSamples, prepareDependent, inspectChart, checkPackage } from './check-pptx-workbook-inputs.mjs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
export {sourceSamples,prepareDependent};

export async function checkWorkbookInputs(ctx){
  const {host,workspace,activeDocument,tree,project,shot,resize,evaluate,ui,until,savedChecklistSamples,saveDocument,reopenSavedOffice}=ctx;
  const guide=pptxGuideDesktopDriver(ctx);
  const name=sourceSamples[0],path=join(project,name),raw=readFileSync(path);
  const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
  const result={name,build:sha(readFileSync(join(tree,'tree-lock.json'))),input:sha(raw),events:[]};
  const log=(step,fields)=>{
    result.events.push({step,...fields});
    writeFileSync(join(savedChecklistSamples,'source.json'),JSON.stringify(result,null,2)+'\n');
    console.log('Workbook',step);
  };
  await resize(1610,1000);
  await guide.open(name);
  const select=async()=>{
    const page='.document-body .slide-surface[data-document-page="2"]:not([hidden])';
    if(!await evaluate('Boolean('+ui(page)+')'))await ctx.mouseClick('.office-nav [data-slide-number="2"]');
    await until(()=>evaluate('Boolean('+ui(page)+')'),'show the embedded chart on page two');
  };
  await select();
  const id=await activeDocument();
  const session=async()=>host.runtime.tree.startById('mokrew.document.pptx').get(await activeDocument()).native;
  const invoke=async(name,input)=>{
    let r=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{...input,id:await activeDocument()}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource).toString('utf8'));
    return r;
  };
  const inspect=async(step,changed)=>{
    const {revision,cursor,dirty}=await guide.status();
    const report=await invoke('document_read',{pptx:{scope:'chart',page:2,shapeId:'5',seriesIndex:1,detail:true}});
    assert.ok(report.ok,report.text.slice(0,150));
    const read=report.value??JSON.parse(report.text);
    assert.equal(read.document.revision,revision);
    const chart=inspectChart((await session()).ast(),changed);
    const agent=read.content.pptx.chart;
    assert.equal(agent.source.kind,'embedded');
    assert.equal(agent.series.index,1);
    assert.deepEqual(agent.series.points.items.map(p=>p.value),chart.series[1]);
    log(step,{revision,cursor,dirty,chart,agent});
  };
  await inspect('initial',false);
  const before=(await session()).ast(),initial=await guide.status();
  for(const [n,command]of rejected.entries()){
    let denied;
    try{
      denied=await invoke('document_edit',{command,requestId:'unsafe-'+n,revision:initial.revision});
    }catch(error){
      if(!error.result)throw error;
      denied=error.result;
    }
    assert.equal(denied.ok,false);
    assert.match(denied.text,/重算.*Chart Data!B3/u);
    const after=await guide.status();
    for(const field of ['cursor','revision','dirty','historyNode'])assert.equal(after[field],initial[field]);
    assert.equal((await session()).ast(),before);
    assert.equal(sha(readFileSync(path)),result.input);
    log('blocked-'+n,{message:denied.text,command});
  }
  const edit=await invoke('document_edit',{command:allowed,requestId:'unrelated',revision:initial.revision});
  assert.ok(edit.ok,edit.text.slice(0,180));
  await until(async()=>(await guide.status()).cursor===initial.cursor+1,'independent workbook change');
  inspectChart(before,false);
  await inspect('updated',true);
  await shot('source-new');
  for(const [action,delta,step]of [['撤销',0,'undo'],['重做',1,'redo']]){
    await guide.history(action);
    await until(async()=>(await guide.status()).cursor===initial.cursor+delta,step);
    await inspect(step,!!delta);
  }
  await saveDocument();
  const bytes=readFileSync(path);
  writeFileSync(join(savedChecklistSamples,'chart.pptx'),bytes);
  await reopenSavedOffice(name,'.document-body .slide-surface[data-document-page]:not([hidden])');
  assert.notEqual(await activeDocument(),id);
  assert.ok(!(await guide.status()).dirty);
  await select();
  await inspect('reopened',true);
  await shot('source-reopened');
  log('verified',checkPackage(raw,bytes));
}
