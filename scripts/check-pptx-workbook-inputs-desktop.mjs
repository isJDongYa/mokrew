/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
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

// Run against a real assembly without the workbook provider. A presentation
// still owns the chart's saved series and the unmodified attachment.
export async function checkChartAlone(ctx){
  const {host,workspace,activeDocument,project,tree,shot,until,ui,evaluate,saveDocument,reopenSavedOffice,savedChecklistSamples:out}=ctx;
  const {unzipSync}=await import('fflate');
  const {existsSync}=await import('node:fs');
  const hash=b=>createHash('sha256').update(b).digest('hex');
  const file=sourceSamples[0],path=join(project,file),input=readFileSync(path);
  const report={file,original:hash(input),build:hash(readFileSync(join(tree,'tree-lock.json'))),steps:[]};
  const guide=pptxGuideDesktopDriver(ctx);
  const page='.document-body .slide-surface[data-document-page="2"]:not([hidden])';
  assert.ok(!existsSync(join(tree,'node_modules/@mokrew/growth.document.xlsx')));
  await ctx.resize(1660,1010);
  await ctx.openOffice(file,'.document-body .slide-surface:not([hidden])');
  await ctx.hit('enter presentation editor','.document-mode[aria-label="编辑"]');
  await until(async()=>(await guide.status()).mode==='edit','editing');
  const rev=String((await guide.status()).revision);
  await until(()=>evaluate('!!'+ui('.document-body [data-document-revision="'+rev+'"]')),'active version');
  const tab='.office-nav [data-slide-number="2"]';
  await ctx.hit('open the chart page',tab);
  await until(()=>evaluate('!!'+ui(page)),'show chart').catch(async error=>{
    console.log('pages on failure',await evaluate('[...document.querySelectorAll(".document-body .slide-surface")].map(n=>[n.dataset.documentPage,n.dataset.documentRevision,n.hidden])'));
    await shot('missing-page-two');
    throw error;
  });
  const original=await activeDocument();
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{...input,id:await activeDocument()}});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource));
    return result;
  };
  const record=async tag=>{
    const id=await activeDocument();
    const {revision,cursor}=await guide.status();
    const body=host.runtime.tree.startById('mokrew.document.pptx').get(id).native.ast();
    const chart=inspectChart(body,false);
    const reply=await invoke('document_read',{pptx:{scope:'chart',page:2,shapeId:'5',seriesIndex:1,detail:true}});
    assert.ok(reply.ok,reply.text?.slice(0,140));
    const value=reply.value??JSON.parse(reply.text);
    assert.deepEqual(value.content.pptx.chart.series.points.items.map(c=>c.value),chart.series[1]);
    const {bounds}=body.presentation.slides[1].elements.find(s=>s.id==='5');
    const item={tag,id,revision,cursor,bounds,series:chart.series};
    report.steps.push(item);
    writeFileSync(join(out,'chart.json'),JSON.stringify(report,null,2));
    return item;
  };
  const before=await record('opened');
  await guide.tab('放映');
  await guide.tool('从当前页放映');
  const stage='.office-slideshow[open] .office-slideshow-stage';
  const shape=stage+' [data-presentation-shape="5"]';
  report.show=await until(()=>evaluate('(()=>{const e='+ui(shape)+';if(!e)return;const b=e.getBoundingClientRect();return b.width>0&&{width:b.width,height:b.height,labels:e.textContent,svg:e.querySelectorAll("svg").length}})()'),'play the chart');
  await shot('projected-chart');
  await guide.cancel();
  await until(()=>evaluate('!'+ui(stage)),'end presentation');
  let denial;
  try{denial=await invoke('document_edit',{command:rejected[0],revision:before.revision,requestId:'dependent-formula'})}
  catch(error){if(!error.result)throw error;denial=error.result}
  assert.equal(denial.ok,false);
  assert.match(denial.text,/重算.*Chart Data!B3/u);
  report.rejected=denial.text;
  assert.deepEqual(await record('blocked'),{...before,tag:'blocked'});
  const bounds={...before.bounds,x:before.bounds.x+127000};
  const edit=await invoke('document_edit',{command:{kind:'presentation.setShapeTransform',slideId:'257',shapeId:'5',bounds},
    requestId:'move-attached-chart',revision:before.revision});
  assert.ok(edit.ok,edit.text?.slice(0,160));
  for(const [tag,action,expected]of [['moved',null,bounds],['undone','撤销',before.bounds],['redone','重做',bounds]]){
    if(action)await guide.history(action);
    await until(async()=>(await guide.status()).cursor===before.cursor+(tag==='undone'?0:1),tag);
    const check=await record(tag);
    assert.deepEqual(check.bounds,expected);
    await shot(tag);
  }
  await saveDocument();
  const bytes=readFileSync(path);
  const src=unzipSync(input),dest=unzipSync(bytes);
  report.parts={};
  for(const part of ['ppt/embeddings/fixture-chart-1.xlsx','ppt/slides/charts/chart1.xml']){
    assert.ok(src[part].length>500);
    assert.deepEqual(dest[part],src[part]);
    report.parts[part]=hash(dest[part]);
  }
  report.output=hash(bytes);
  writeFileSync(join(out,'moved.pptx'),bytes);
  await reopenSavedOffice(file,page);
  const cold=await record('cold');
  assert.notEqual(cold.id,original);
  assert.deepEqual(cold.bounds,bounds);
  assert.ok(!host.runtime.tree.instances().some(v=>v.id==='mokrew.document.xlsx'));
  await shot('reopened-chart');
}
