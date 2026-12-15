import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas} from '@napi-rs/canvas';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const out=resolve(process.argv[2]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive,writeOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {paintOfficeChart}=await load('document/dist/drawing/office-chart.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const file=join(out,'labels.pptx'),original=readFileSync(file);
const metadata=JSON.parse(readFileSync(join(out,'labels.json')));
const slide=doc=>doc.ast().presentation.slides[0];
const chart=doc=>slide(doc).elements.find(e=>e.id==='9001');
const target=doc=>({slideId:slide(doc).id,shapeId:'9001'});
const label=(doc,seriesIndex,pointIndex)=>({kind:'presentation.setChartPointLabel',...target(doc),seriesIndex,pointIndex,text:'Only here'});
const probe=(doc,i)=>doc.preview({view:'pptx-agent-ast',selector:{scope:'chart',...target(doc),seriesIndex:i,pointIndex:0,limit:4}}).pptx.chart.series;
const source=readOoxmlArchive(original);
assert.equal(sha(original),metadata.sha256);

function verify(doc,order,overridden,rebound){
  const drawing=chart(doc),appearance=drawing.chartAppearance;
  assert.deepEqual(drawing.series.map(s=>s.index),order);
  const canvas=createCanvas(640,320),context=canvas.getContext('2d'),scene=[];
  paintOfficeChart(context,drawing,{},scene);
  for(const [pos,series] of drawing.series.entries()){
    const id=series.index;
    assert.equal(series.order,pos);
    const adjusted=overridden&&id===2;
    const color='#DB15F'+id;
    const code=String.fromCharCode(66+2*(rebound&&id===2?0:id));
    const formula='Sheet1!$'+code+'$2:$'+code+'$5';
    const style=appearance.series.find(s=>s.index===id);
    assert.equal(style.negativePaint.color,color);
    const negative=scene.find(r=>r.target.seriesIndex===id&&r.target.kind==='point'&&r.target.pointIndex===0);
    const {x,y,width,height}=negative.box;
    const pixels=context.getImageData(Math.floor(x+width/2),Math.floor(y+height*.75),1,1).data;
    assert.equal('#'+Buffer.from(pixels.slice(0,3)).toString('hex').toUpperCase(),color);
    const agent=probe(doc,pos);
    assert.equal(agent.selectedPoint.color,color);
    assert.deepEqual(agent.sources.values.references,{full:formula,formula});
    assert.equal(agent.sources.name.references.level,series.nameFormula);
    assert.equal(agent.sources.categories.references.level,series.categoryFormula);
    const {group,points,range}=series.labelExtensions;
    assert.deepEqual(group,{geometry:'roundRect',showRange:true,showLeaderLines:true,leaderLineWidth:String(12700+id),
      layout:{x:'0.2',y:'0.3',width:'0.15',height:'0.07'},text:'Team '+id});
    assert.equal(points[0].fields[0].formula,'Sheet1!$A$3');
    assert.equal(points[0].fields[0].points[0].value,'B');
    assert.equal(points[0].geometry,'ellipse');
    assert.deepEqual(points[0].layout,{width:'0.15',height:'0.07'});
    assert.equal(points[0].showRange,false);
    assert.equal(points[1].forSave,!adjusted);
    if(adjusted)assert.equal(points[1].showRange,false);
    assert.equal(agent.labelExtensions.points.items[0].fields.items[0].id,points[0].fields[0].id);
    assert.equal(agent.labelExtensions.group.text,group.text);
    assert.deepEqual(range.points.map(p=>p.value),['A','B','C','D']);
    const labels=scene.filter(item=>item.target.kind==='label'&&item.target.seriesIndex===id).map(item=>item.label);
    assert.deepEqual(labels,['A, Team '+id,'B',adjusted?'Only here':'C, Team '+id,'D, Team '+id]);
  }
  return sha(canvas.toBuffer('image/png'));
}

function step(report,input,kind,fields,order,overridden,rebound){
  const doc=open(file,input);
  try{
    const before=doc.ast();
    assert.throws(()=>doc.apply(label(doc,2,1)),/complex or linked/u);
    assert.strictEqual(doc.ast(),before);
    const command=kind==='label'?label(doc,2,2):{kind:'presentation.setChartSeriesSource',...target(doc),...fields};
    assert.ok(doc.preflight(command).changed);
    assert.strictEqual(doc.ast(),before);
    assert.deepEqual(doc.apply(command).changedParts,[metadata.part]);
    const after=doc.ast();
    assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
    assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
    assert.equal(doc.state().legacyFallbackCount,0);
    const image=verify(doc,order,overridden,rebound);
    const outputs=[];
    for(const archiveMode of ['incremental','full']){
      const name=kind+'-'+archiveMode+'.pptx',path=join(out,name);
      writeFileSync(path,doc.serialize({archiveMode}));
      const bytes=readFileSync(path),archive=readOoxmlArchive(bytes);
      const cold=open(path,bytes);
      try{
        for(const [part,raw] of source)if(part!==metadata.part)assert.deepEqual(archive.get(part),raw,part);
        assert.equal(verify(cold,order,overridden,rebound),image);
        assert.deepEqual(chart(cold).series,chart(doc).series);
        outputs.push({file:name,sha256:sha(bytes)});
      }finally{cold.close()}
    }
    report.steps.push({kind,command,order,image,outputs});
    return readFileSync(join(out,outputs[0].file));
  }finally{doc.close()}
}

test('workbook references and inherited labels follow native series IDs',()=>{
  const initial=open(file,original),report={...metadata,steps:[]};
  try{report.initial=verify(initial,[0,1,2,3],false,false)}finally{initial.close()}
  const moved=step(report,original,'move',{action:'earlier',seriesIndex:2},[0,2,1,3],false,false);
  const removed=step(report,moved,'delete',{action:'remove',seriesIndex:1},[0,2,3],false,false);
  const rebound=step(report,removed,'reference',{seriesIndex:2,sourceRange:'Sheet1!$B$2:$B$5'},[0,2,3],false,true);
  step(report,rebound,'label',{},[0,2,3],true,true);
  assert.equal(sha(readFileSync(file)),metadata.sha256);
  writeFileSync(join(out,'labels-result.json'),JSON.stringify(report)+'\n');
});

test('foreign extensions do not override native labels, references or colors',()=>{
  const archive=new Map(source);
  const raw=Buffer.from(archive.get(metadata.part)).toString();
  const xml=raw.replaceAll('CE6537A1','FFFF3333').replaceAll('02D57815','AAAAA000').replaceAll('6F2FDCE9','99990000');
  archive.set(metadata.part,Buffer.from(xml));
  const doc=open(file,writeOoxmlArchive(archive));
  try{
    for(const series of chart(doc).series){
      assert.equal(series.sources.values.references,undefined);
      assert.equal(series.labelExtensions,undefined);
      assert.equal(chart(doc).chartAppearance.series[series.index].negativePaint,undefined);
    }
  }finally{doc.close()}
});
