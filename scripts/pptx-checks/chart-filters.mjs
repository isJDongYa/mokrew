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
import { chart, createPlot, page, target } from './support/chart-workbook.mjs';
import { installed } from '../document-check.mjs';
import { verifyParts } from './support/verify-parts.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, rejectEdit, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('chart-filters');
const { createPptxDocumentSession: open } = await runtime();
const {readOoxmlArchive,writeOoxmlArchive}=await installed('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await installed('document/dist/opc/ooxml/schemaValidation.js');
const {paintOfficeChart}=await installed('document/dist/drawing/office-chart.js');

const fixture='pptx-07-tables-and-charts.pptx';
const seedFile=sample(fixture);
assert.equal(sha(seedFile),'2848c1b6bf3726cfad31e26d04ef0b6180023d268b51a3ed388d892e17b3b40e');
const filter=doc=>chart(doc).chartAppearance??chart(doc).seriesFilter;
const command=(doc,hiddenSeries)=>({kind:'presentation.setChartSeriesFilter',...target(doc),hiddenSeries});
const types=['area','bar','horizontal','bubble','line','radar','scatter','surface','doughnut'];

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
  for (const archiveMode of archiveModes){
    const file=log.kind+'-'+label+'-'+archiveMode+'.pptx',path=join(out,file);
    const bytes=writeCopy(doc,path,archiveMode,source?log.part:undefined),entries=readOoxmlArchive(bytes);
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
      rejectEdit(doc,command(doc,invalid),/visible|series filter/u);
      assert.strictEqual(doc.ast(),before);
    }
    assert.equal(doc.apply(command(doc,previous)).changed,false);
    assert.deepEqual(applyWithHistory(doc,command(doc,hidden.slice().reverse())).changedParts,[log.part]);
    assert.deepEqual(chart(doc).series,shape.series);
    return save(doc,log,label,hidden,input);
  }finally{doc.close()}
}

for(const kind of types) await test(kind+' filter, switch and restore',()=>{
  const doc=open(fixture,seedFile);
  const log={build,kind,source:'P052',original:sha(seedFile),steps:[]};
  let seed;
  try{
    createPlot(doc,kind);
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
  assert.deepEqual(sample(fixture),seedFile);
  writeFileSync(join(out,kind+'.json'),JSON.stringify(log)+'\n');
});

verifyParts('chart-filter-parts',[out]);
