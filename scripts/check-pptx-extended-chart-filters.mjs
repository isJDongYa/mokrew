// Round-trip the filter through a new session, keeping a real local workbook.
import assert from 'node:assert/strict';
import {chartFilterCase} from './pptx-chart-filter-cases.mjs';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas} from '@napi-rs/canvas';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive,writeOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await load('document/dist/opc/ooxml/schemaValidation.js');
const {paintOfficeChart}=await load('document/dist/drawing/office-chart.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const fixture=join(fixtures,'pptx-07-tables-and-charts.pptx'),original=readFileSync(fixture);
const page=doc=>doc.ast().presentation.slides[0];
const chart=doc=>page(doc).elements.find(e=>e.id==='9001');
const filter=doc=>chart(doc).chartAppearance??chart(doc).seriesFilter;
const target=doc=>({slideId:page(doc).id,shapeId:'9001'});
const command=(doc,hiddenSeries)=>({kind:'presentation.setChartSeriesFilter',...target(doc),hiddenSeries});
const types=['area','bar','horizontal','bubble','line','radar','scatter','surface','doughnut'];
mkdirSync(out,{recursive:true});

function mutate(doc,cmd){
  const before=doc.ast();
  assert.ok(doc.preflight(cmd).changed);
  assert.strictEqual(doc.ast(),before);
  const result=doc.apply(cmd);
  assert.ok(result.changed);
  const after=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
  assert.equal(doc.state().legacyFallbackCount,0);
  return result.changedParts;
}

function check(doc,hidden){
  assert.ok(filter(doc).canFilterSeries);
  assert.deepEqual(filter(doc).hiddenSeries??[],hidden);
  const shape=chart(doc),series=shape.series;
  assert.equal(series.length,4);
  assert.deepEqual(series.map(s=>s.index),[0,1,2,3]);
  for(const [pos,item] of series.entries()){
    const agent=doc.preview({view:'pptx-agent-ast',selector:{scope:'chart',...target(doc),seriesIndex:pos,limit:1}}).pptx.chart;
    assert.equal(agent.series.hidden,hidden.includes(item.index));
    assert.ok(item.valueFormula&&item.nameFormula&&item.categoryFormula);
  }
  const visible=series.filter(s=>!hidden.includes(s.index)).map(s=>s.index);
  const scene=[],canvas=createCanvas(640,320);
  paintOfficeChart(canvas.getContext('2d'),shape,{},scene);
  const ids=[...new Set(scene.filter(x=>x.target.seriesIndex!==undefined).map(x=>x.target.seriesIndex))].sort();
  assert.deepEqual(ids,visible);
  return sha(canvas.toBuffer('image/png'));
}

function save(doc,log,label,hidden,source){
  const image=check(doc,hidden);
  const current=chart(doc);
  const before=source&&readOoxmlArchive(source);
  const writes=[];
  for(const archiveMode of ['full','incremental']){
    const file=log.kind+'-'+label+'-'+archiveMode+'.pptx',path=join(out,file);
    writeFileSync(path,doc.serialize({archiveMode}));
    const bytes=readFileSync(path),entries=readOoxmlArchive(bytes);
    const reopened=open(path,bytes);
    try{
      const shape=chart(reopened);
      assert.deepEqual(shape.series,current.series);
      assert.deepEqual({...shape.workbookAst.sheets[0].cells},{...current.workbookAst.sheets[0].cells});
      assert.equal(check(reopened,hidden),image);
      if(before){
        assert.deepEqual([...entries.keys()].sort(),[...before.keys()].sort());
        for(const [name,raw] of before)if(name!==log.part)assert.deepEqual(entries.get(name),raw,name);
      }
      const schema=validateOoxmlSchema(entries,[{path:log.part,contentType:'application/xml'}],'transitional');
      assert.equal(schema.checkedParts,1);
      assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues.slice(0,2)));
      writes.push({file,sha256:sha(bytes),chart:sha(entries.get(log.part)),workbook:sha(entries.get(log.workbook))});
    }finally{reopened.close()}
  }
  log.steps.push({label,hidden,image,writes});
  const path=join(out,writes[0].file);
  return readFileSync(path);
}

function openChangeSave(input,log,previous,hidden,label){
  const doc=open(fixture,input);
  try{
    check(doc,previous);
    const before=doc.ast(),shape=chart(doc);
    for(const invalid of [[0,1,2,3],[1,1],[99],['1'],...(log.kind==='surface'?[[0,1,2]]:[])]){
      assert.throws(()=>doc.apply(command(doc,invalid)),/visible|series filter/u);
      assert.strictEqual(doc.ast(),before);
    }
    assert.equal(doc.apply(command(doc,previous)).changed,false);
    assert.deepEqual(mutate(doc,command(doc,hidden.slice().reverse())),[log.part]);
    assert.deepEqual(chart(doc).series,shape.series);
    return save(doc,log,label,hidden,input);
  }finally{doc.close()}
}

for(const kind of types)test(kind+' filter, switch and restore',()=>{
  const scenario=chartFilterCase(kind);
  const doc=open(fixture,original);
  const log={kind,source:'P052',original:sha(original),steps:[]};
  let seed;
  try{
    mutate(doc,{kind:'presentation.addChart',...target(doc),...scenario,
      bounds:{x:400000,y:700000,width:5400000,height:2800000}});
    log.owner=page(doc).partPath;
    log.part=chart(doc).partPath;
    log.workbook=chart(doc).sourceWorkbook.partPath;
    seed=save(doc,log,'created',[]);
  }finally{doc.close()}
  const hidden=openChangeSave(seed,log,[],[0,3],'hidden');
  const switched=openChangeSave(hidden,log,[0,3],[1,2],'switched');
  openChangeSave(switched,log,[1,2],[],'restored');
  const [base,a,b,restored]=log.steps;
  assert.equal(base.image,restored.image);
  assert.equal(new Set([base.image,a.image,b.image]).size,3);
  const entries=readOoxmlArchive(hidden);
  const raw=Buffer.from(entries.get(log.part)).toString();
  for(const [i,mutated] of [
    raw.replaceAll(/<c15:ser\b/gu,'<c:ser').replaceAll('</c15:ser>','</c:ser>'),
    raw.replaceAll('02D57815','02D57816'),
    raw.replaceAll('http://schemas.microsoft.com/office/drawing/2012/chart','urn:wrong'),
  ].entries()){
    assert.notEqual(mutated,raw,i);
    entries.set(log.part,Buffer.from(mutated));
    const unknown=open(fixture,writeOoxmlArchive(entries));
    try{
      assert.deepEqual(chart(unknown).series.map(s=>s.index),[1,2]);
      assert.equal(filter(unknown).hiddenSeries,undefined);
    }finally{unknown.close()}
  }
  assert.deepEqual(readFileSync(fixture),original);
  writeFileSync(join(out,kind+'.json'),JSON.stringify(log)+'\n');
});
