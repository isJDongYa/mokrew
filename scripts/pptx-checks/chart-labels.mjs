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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { createCanvas } from '@napi-rs/canvas';
import { chart, createPlot, target } from './support/chart-workbook.mjs';
import { installed } from '../document-check.mjs';
import { verifyParts } from './support/verify-parts.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, rejectEdit, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('chart-labels');
const { createPptxDocumentSession: open } = await runtime();
const {readOoxmlArchive,writeOoxmlArchive}=await installed('document/dist/opc/opc/package.js');
const {paintOfficeChart}=await installed('document/dist/drawing/office-chart.js');

const fixture='pptx-07-tables-and-charts.pptx';
const seedFile=sample(fixture);
assert.equal(sha(seedFile),'2848c1b6bf3726cfad31e26d04ef0b6180023d268b51a3ed388d892e17b3b40e');
// Derive the same four-series chart as the filter suite in this run.
const donor=open(fixture,seedFile);
let digest;
try {
  createPlot(donor,'bar');
  const node=chart(donor);
  const bytes=writeCopy(donor,join(out,'bar.pptx'),'full');
  digest=sha(bytes);
  writeFileSync(join(out,'bar.json'),JSON.stringify({
    build,sha256:digest,part:node.partPath,workbook:node.sourceWorkbook.partPath
  })+'\n');
} finally { donor.close(); }

for (const tracking of [true,false]) {
  const folder=join(out,tracking?'by-cell':'by-index');
  verifyParts('chart-label-parts',['plan',out,folder,String(tracking)],{ schemas:false });

  const file=join(folder,'labels.pptx'),original=readFileSync(file);
  const metadata=JSON.parse(readFileSync(join(folder,'labels.json')));
  const label=(doc,seriesIndex,pointIndex)=>({kind:'presentation.setChartPointLabel',...target(doc),seriesIndex,pointIndex,text:'Only here'});
  const probe=(doc,i)=>doc.preview({view:'pptx-agent-ast',selector:{scope:'chart',...target(doc),seriesIndex:i,pointIndex:0,limit:4}}).pptx.chart.series;
  const source=readOoxmlArchive(original);
  assert.equal(metadata.original, digest);
  assert.equal(sha(original),metadata.sha256);

  function verify(doc,order,overridden,rebound){
    assert.equal(doc.ast().presentation.chartTrackingRefBased,tracking);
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
      const detached=tracking && rebound && id===2;
      if (detached) {
        // No cell from F2:F5 belongs to B2:B5. Group and range extensions
        // survive. A later manual edit creates exactly one new point.
        const expected=adjusted?[{index:2,showRange:false}]:undefined;
        assert.deepEqual(points,expected);
        assert.deepEqual(agent.labelExtensions.points?.items,expected);
      } else {
        assert.equal(points[0].fields[0].formula,'Sheet1!$A$3');
        assert.equal(points[0].fields[0].points[0].value,'B');
        assert.equal(points[0].geometry,'ellipse');
        assert.deepEqual(points[0].layout,{width:'0.15',height:'0.07'});
        assert.equal(points[0].showRange,false);
        assert.equal(points[1].forSave,!adjusted);
        if(adjusted)assert.equal(points[1].showRange,false);
        assert.equal(agent.labelExtensions.points.items[0].fields.items[0].id,points[0].fields[0].id);
      }
      assert.equal(agent.labelExtensions.group.text,group.text);
      assert.deepEqual(range.points.map(p=>p.value),['A','B','C','D']);
      const labels=scene.filter(item=>item.target.kind==='label'&&item.target.seriesIndex===id).map(item=>item.label);
      assert.deepEqual(labels,['A, Team '+id,detached?'B, Team '+id:'B',adjusted?'Only here':'C, Team '+id,'D, Team '+id]);
    }
    return sha(canvas.toBuffer('image/png'));
  }

  function step(report,input,kind,fields,order,overridden,rebound){
    const doc=open(file,input);
    try{
      rejectEdit(doc,label(doc,0,1),/complex or linked/u);
      if (!tracking || kind!=='label') rejectEdit(doc,label(doc,2,1),/complex or linked/u);
      const command=kind==='label'?label(doc,2,2):{kind:'presentation.setChartSeriesSource',...target(doc),...fields};
      assert.deepEqual(applyWithHistory(doc,command).changedParts,[metadata.part]);
      const image=verify(doc,order,overridden,rebound);
      const outputs=[];
      for (const archiveMode of archiveModes){
        const name=kind+'-'+archiveMode+'.pptx',path=join(folder,name);
        const bytes=writeCopy(doc,path,archiveMode,metadata.part),archive=readOoxmlArchive(bytes);
        const cold=open(path,bytes);
        try{
          for(const [part,raw] of source)if(part!==metadata.part)assert.deepEqual(archive.get(part),raw,part);
          assert.equal(verify(cold,order,overridden,rebound),image);
          assert.deepEqual(chart(cold).series,chart(doc).series);
          outputs.push({file:name,sha256:sha(bytes)});
        }finally{cold.close()}
      }
      report.steps.push({kind,command,order,image,outputs});
      return readFileSync(join(folder,outputs[0].file));
    }finally{doc.close()}
  }

  await test('rebind an overlapping range with tracking='+tracking,()=>{
    const path=join(folder,'overlap.pptx');
    const input=readFileSync(path);
    assert.equal(sha(input),metadata.overlap);
    const doc=open(path,input);
    const series=d=>chart(d).series.find(row=>row.index===2);
    const before=series(doc).labelExtensions;
    assert.deepEqual(before.points.map(p=>p.index),[1,2]);
    const expected=before.points.map(p=>({...p,index:p.index-Number(tracking)}));
    const formula='Sheet1!$F$3:$F$6';
    function inspect(d) {
      const bound=series(d);
      assert.equal(bound.valueFormula,formula);
      assert.deepEqual(bound.values,[5,6,4,91]);
      assert.deepEqual(bound.labelExtensions,{...before,points:expected});
      const agent=probe(d,2);
      assert.deepEqual(agent.sources.values.references,{full:formula,formula});
      assert.equal(agent.labelExtensions.points.items[0].index,expected[0].index);
      assert.equal(agent.labelExtensions.points.items[0].fields.items[0].id,before.points[0].fields[0].id);
    }
    try {
      applyWithHistory(doc,{kind:'presentation.setChartSeriesSource',...target(doc),seriesIndex:2,sourceRange:formula});
      inspect(doc);
      const writes=[];
      for (const archiveMode of archiveModes) {
        const name='overlap-'+archiveMode+'.pptx';
        const bytes=writeCopy(doc,join(folder,name),archiveMode,metadata.part);
        const cold=open(name,bytes);
        try {
          inspect(cold);
          assert.deepEqual(chart(cold).series,chart(doc).series);
        } finally { cold.close(); }
        writes.push({file:name,sha256:sha(bytes)});
      }
      writeFileSync(join(folder,'overlap.json'),JSON.stringify({tracking,writes})+'\n');
    } finally { doc.close(); }
  });

  await test('series labels follow '+(tracking?'workbook cells':'point indices'),()=>{
    const initial=open(file,original),report={build,...metadata,steps:[]};
    try{report.initial=verify(initial,[0,1,2,3],false,false)}finally{initial.close()}
    const moved=step(report,original,'move',{action:'earlier',seriesIndex:2},[0,2,1,3],false,false);
    const removed=step(report,moved,'delete',{action:'remove',seriesIndex:1},[0,2,3],false,false);
    const rebound=step(report,removed,'reference',{seriesIndex:2,sourceRange:'Sheet1!$B$2:$B$5'},[0,2,3],false,true);
    step(report,rebound,'label',{},[0,2,3],true,true);
    assert.equal(sha(readFileSync(file)),metadata.sha256);
    writeFileSync(join(folder,'labels-result.json'),JSON.stringify(report)+'\n');
    verifyParts('chart-label-parts',['verify',folder]);
  });

  await test('foreign extensions cannot override tracked='+tracking+' labels, references or colors',()=>{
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
}
