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
import {createHash} from 'node:crypto';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';
import {chartFilterCase} from './pptx-chart-filter-cases.mjs';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

const filename='pptx-07-tables-and-charts.pptx';
export const pptxChartFilterFixtures=[filename];
const kinds=['area','horizontal','bubble','radar','scatter','surface'];
const sha=raw=>createHash('sha256').update(raw).digest('hex');
const page=n=>'.office-center .document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const paper=n=>page(n)+' [data-slide-shape="'+(9000+n)+'"] > canvas.office-chart';
const panel='.office-slide-chart-tool[data-chart-tool="filters"]';
const choice=id=>panel+' [data-chart-series="'+id+'"]';
const submit=panel+' button[aria-label="应用筛选"]';

async function createSample(tree,path){
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const doc=open(path,readFileSync(path));
  try{
    const {width,height}=doc.ast().presentation.slideSize;
    const bounds={x:Math.round(width*.1),y:Math.round(height*.11),width:Math.round(width*.8),height:Math.round(height*.78)};
    for(const [position,kind] of kinds.entries()){
      doc.apply({kind:'presentation.addSlide',position});
      const slideId=doc.ast().presentation.slides[position].id;
      doc.apply({kind:'presentation.addChart',slideId,shapeId:String(9001+position),bounds,...chartFilterCase(kind)});
    }
    writeFileSync(path,doc.serialize());
  }finally{doc.close()}
}

export async function checkPptxChartFiltersDesktop(context){
  const {activeDocument,evaluate,hit,host,mouseClick,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,tree,ui,until,passed}=context;
  const {deck,edit,history,nextFrame,open,status,tab,wait}=pptxGuideDesktopDriver(context);
  const path=join(project,filename);
  const report={source:sha(readFileSync(path)),cases:{},outputs:[]};
  await createSample(tree,path);
  const base=unzipSync(readFileSync(path));
  const read=async n=>(await deck()).slides[n-1].elements.find(s=>s.id===String(9000+n));
  const raster=async selector=>sha(await evaluate(ui(selector)+'.toDataURL()'));
  const painted=async n=>{
    const revision=String((await status()).revision);
    await until(()=>evaluate(ui(page(n))+'?.dataset.documentRevision==='+JSON.stringify(revision)),'show chart revision '+revision);
    await wait(paper(n),'paint native '+kinds[n-1]+' chart');
    await nextFrame();
  };
  const select=async n=>{
    await hit('select slide '+n,'.office-nav [data-slide-number="'+n+'"]');
    await painted(n);
  };
  const verify=async(n,hidden)=>{
    await until(async()=>JSON.stringify((await read(n)).seriesFilter?.hiddenSeries??[])===JSON.stringify(hidden),'apply chart filters '+hidden);
    await painted(n);
    const model=await read(n);
    for(let i=0;i<4;i++){
      const projection=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
        selector:{scope:'chart',slideId:(await deck()).slides[n-1].id,shapeId:model.id,seriesIndex:i,limit:1}});
      assert.equal(projection.content.pptx.chart.series.hidden,hidden.includes(i));
    }
    return raster(paper(n));
  };
  const show=async(n,hidden)=>{
    await mouseClick(paper(n));
    await tab('图表工具');
    await hit('open chart filters','.document-ribbon button[aria-label="图表筛选"]:not(:disabled)');
    await wait(panel,'open native filters');
    await evaluate('Promise.allSettled(document.getAnimations().filter(a=>a.animationName==="popup-in").map(a=>a.finished)).then(()=>true)');
    await nextFrame();
    for(let i=0;i<4;i++)assert.equal(await evaluate(ui(choice(i))+'.checked'),!hidden.includes(i));
  };
  const save=async label=>{
    await saveDocument();
    const bytes=readFileSync(path),archive=unzipSync(bytes);
    assert.deepEqual(Object.keys(archive).sort(),Object.keys(base).sort());
    const parts=new Set(Object.values(report.cases).map(v=>v.part));
    for(const name of Object.keys(base))if(!parts.has(name))assert.deepEqual(archive[name],base[name],name);
    for(const [kind,{part}] of Object.entries(report.cases)){
      const raw=Buffer.from(archive[part]).toString();
      const type=kind==='horizontal'?'bar':kind;
      const local='filtered'+type[0].toUpperCase()+type.slice(1)+'Series';
      assert.equal(raw.split('<c15:'+local).length-1,label==='filtered'?2:0);
      assert.equal(raw.split('<c:ser>').length-1,label==='filtered'?2:4);
    }
    const file='chart-families-'+label+'.pptx';
    if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,file));
    report.outputs.push({file,sha256:sha(bytes)});
    await reopenSavedOffice(filename,page(1));
    await edit();
  };
  await resize(1690,1040);
  await open(filename);
  for(const [position,kind] of kinds.entries()){
    const n=position+1;
    console.log('Filter '+kind);
    await select(n);
    const model=await read(n),before=await verify(n,[]);
    const cursor=(await status()).cursor;
    await show(n,[]);
    const preview=panel+' .office-slide-chart-filter-preview canvas';
    const all=await raster(preview);
    const buttonPosition=()=>evaluate('(() => {const button='+ui(submit)+';const box=button.getBoundingClientRect();return [box.x,box.y,box.width,box.height]})()');
    const initialButton=await buttonPosition();
    for(const series of [0,3])await mouseClick(choice(series));
    await nextFrame();
    const draft=await raster(preview);
    assert.notEqual(all,draft);
    assert.equal(await raster(paper(n)),before);
    const invalid=kind==='surface'?[2]:[1,2];
    for(const series of invalid)await mouseClick(choice(series));
    assert.equal(await evaluate(ui(submit)+'.disabled'),true);
    const warning=await evaluate(ui(panel+' output')+'.textContent');
    assert.match(warning,kind==='surface'?/至少显示两个/u:/至少显示一个/u);
    await nextFrame();
    assert.deepEqual(await buttonPosition(),initialButton);
    assert.equal(await evaluate('getComputedStyle('+ui(preview)+').visibility'),'hidden');
    if(kind==='surface')await shot('chart-filter-two-surface-rows-required');
    for(const series of invalid)await mouseClick(choice(series));
    assert.equal((await status()).cursor,cursor);
    assert.equal(await evaluate(ui(submit)+'.disabled'),false);
    await nextFrame();
    assert.deepEqual(await buttonPosition(),initialButton);
    assert.equal(await evaluate('getComputedStyle('+ui(preview)+').visibility'),'visible');
    if(kind==='bubble')await shot('chart-filter-bubble-draft');
    await mouseClick(submit);
    const hidden=await verify(n,[0,3]);
    assert.notEqual(hidden,before);
    assert.deepEqual((await read(n)).series,model.series);
    assert.equal((await status()).cursor,cursor+1);
    await history('撤销');
    assert.equal(await verify(n,[]),before);
    await history('重做');
    assert.equal(await verify(n,[0,3]),hidden);
    report.cases[kind]={page:n,id:model.id,part:model.partPath,before,hidden,draft,warning};
  }
  await save('filtered');
  for(const [position,kind] of kinds.entries()){
    const n=position+1;
    console.log('Restore '+kind);
    await select(n);
    const record=report.cases[kind];
    record.reopened=await verify(n,[0,3]);
    assert.equal(record.reopened,record.hidden);
    await show(n,[0,3]);
    if(kind==='area')await shot('chart-filter-area-reopened');
    for(const series of [0,3])await mouseClick(choice(series));
    await mouseClick(submit);
    assert.equal(await verify(n,[]),record.before);
    await history('撤销');
    assert.equal(await verify(n,[0,3]),record.hidden);
    await history('重做');
    assert.equal(await verify(n,[]),record.before);
  }
  await save('restored');
  for(const [position,kind] of kinds.entries()){
    await select(position+1);
    const record=report.cases[kind];
    record.restored=await verify(position+1,[]);
    assert.equal(record.restored,record.before);
  }
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'standard-chart-filters-desktop.json'),JSON.stringify(report,null,2)+'\n');
  passed('Filtered, reopened and restored six native chart families, including surface minimum');
}
