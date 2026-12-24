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
// Native pie labels. Optional argument is the saved comparison workbook.
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {resolve} from 'node:path';
import {readFileSync} from 'node:fs';
import {spawnSync} from 'node:child_process';
import {unzipSync,strFromU8} from 'fflate';
import {blank,open,sheet,range,set,sha} from '../xlsx-function-roundtrip.mjs';

import { xlsxReference, xlsxSchemaCheck } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';

const {renderOfficeChart}=await installed('growth.document.xlsx/dist/ui/sheet-chart-render.js');
const {schema}=xlsxSchemaCheck('pie-labels');
const file='pie.xlsx',reference=xlsxReference('pie', 'counts.xlsx');
const labels=['3, 43%','2, 28%','2, 29%'];
const names=['North Pier','Outer Bay','Tide Beacon'];
const add={kind:'sheet.addChart',sheetId:sheet,chartType:'pie',legend:true,seriesName:'重复计数',title:'重复计数',name:'重复项',
  categoriesFormula:'Sheet1!$A$2:$A$4',valuesFormula:'Sheet1!$B$2:$B$4',
  anchor:{kind:'oneCell',from:{row:1,column:3},width:456,height:256}};
const drawing=(s,id=sheet)=>s.ast().worksheets.get(id).drawings.find(d=>d.kind==='chart');
const prepare=strict=>{
  const s=blank(file);
  if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
  s.apply(range('A1',[['重复项','重复计数'],[names[0],3],[names[1],2],[names[2],2]]));
  return s;
};
function paint(c){
  const texts=[],hits=[],previous=globalThis.document;
  const context=new Proxy({measureText:text=>({width:text.length*7}),fillText:(text,x,y,width)=>texts.push({text,x,y,width})},
    {get:(o,k)=>o[k]??(()=>{})});
  globalThis.document={createElement:()=>({getContext:()=>context,dataset:{},
    setAttribute(k,v){this[k]=v},getAttribute(k){return this[k]??null},removeAttribute(k){delete this[k]}})};
  try{
    const canvas=renderOfficeChart(c,{},hits);
    return {texts,hits,description:canvas['aria-description']};
  }finally{
    if(previous===undefined)delete globalThis.document;
    else globalThis.document=previous;
  }
}
function check(s,id,expected){
  const d=drawing(s,id),chart=d.chart;
  const series=chart.plots[0].series[0],state=s.state();
  const agent=s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'object',sheetId:id,query:d.id}}).xlsx;
  assert.equal(agent.items[0].dataLabels.showPercent,true);
  assert.equal(chart.legend.position,'top');
  assert.equal(series.dataLabels.position,'outEnd');
  assert.equal(series.dataLabels.showValue,true);
  assert.equal(series.dataLabels.showPercent,true);
  assert.equal(series.dataLabels.showSeries,false);
  const {texts,hits,description}=paint(chart);
  assert.equal(description,expected.join(' · '));
  assert.equal(hits.filter(h=>h.kind==='point').length,3);
  assert.deepEqual(hits.filter(h=>h.kind==='legend').map(h=>h.label),names);
  const annotations=texts.filter(t=>t.text.endsWith('%'));
  assert.equal(annotations.length,3);
  assert.deepEqual(annotations.map(t=>t.text).sort(),expected.slice().sort());
  const plot=hits.find(h=>h.kind==='plot');
  const [left,top,width]=plot.box;
  const r=width/2;
  for(const label of annotations){
    assert.ok(Math.hypot(label.x-left-r,label.y-top-r)>r);
    assert.ok(label.x>0&&label.x<640&&label.y>0&&label.y<320&&label.width>0);
  }
  if(expected===labels){
    const y=text=>annotations.find(a=>a.text===text).y;
    assert.ok(y('2, 29%')<y('3, 43%')&&y('3, 43%')<y('2, 28%'));
  }
  assert.deepEqual(s.state(),state);
}
function round(s,id,expected,strict){
  check(s,id,expected);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const xml=strFromU8(unzipSync(bytes)[drawing(s,id).chartPartPath]);
    assert.match(xml,/<c:ser>.*?<c:dLbls>.*?<c:dLblPos val="outEnd".*?<c:showVal val="1".*?<c:showPercent val="1".*?<\/c:dLbls>.*?<c:cat>.*?<c:val>.*?<\/c:ser>/su);
    if(strict!==undefined){
      const path=resolve(schema,strict?'schema1':'schema4','dml-chart.xsd');
      const x=spawnSync('xmllint',['--nonet','--schema',path,'--noout','-'],{input:xml});
      assert.equal(x.status,0,x.stderr.toString());
    }
    const reopened=open(file,bytes);
    try{check(reopened,id,expected)}finally{reopened.close()}
  }
}
for(const strict of [false,true])test('series outEnd values + percentages, source updates and undo, strict='+strict,()=>{
  const s=prepare(strict);
  try{
    s.apply({...add,showPercentLabels:true});
    round(s,sheet,labels,strict);
    s.apply(set('B2',4));
    round(s,sheet,['4, 50%','2, 25%','2, 25%'],strict);
    assert.ok(s.undo());check(s,sheet,labels);
    assert.ok(s.undo());assert.equal(drawing(s),undefined);
    assert.ok(s.redo());check(s,sheet,labels);
  }finally{s.close()}
});
test('reject invalid opt-ins atomically, normal pie chart remains unchanged',()=>{
  const s=prepare(false);
  try{
    const before=s.ast();
    for(const fields of [{chartType:'bar',showPercentLabels:true},{showPercentLabels:1},{showPercentLabels:'true'}]){
      assert.throws(()=>s.apply({...add,...fields}),/showPercentLabels/u);
      assert.equal(s.ast(),before);
    }
    s.apply(add);
    const chart=drawing(s).chart;
    assert.equal(chart.plots[0].series[0].dataLabels,undefined);
    assert.equal(chart.legend.position,'bottom');
    assert.ok(!paint(chart).texts.some(t=>t.text.endsWith('%')));
  }finally{s.close()}
});
test('rounding, separator, hidden labels, zero slices and no legend',()=>{
  const s=prepare(false);
  try{
    s.apply({...add,legend:false,showPercentLabels:true});
    const c=structuredClone(drawing(s).chart);
    const series=c.plots[0].series[0];
    series.values=[0,2,0];
    assert.equal(paint(c).description,'2, 100%');
    assert.ok(!paint(c).hits.some(h=>h.kind==='legend'));
    series.values=[1,1,1];
    series.dataLabels.separator=' / ';
    assert.equal(paint(c).description,'1 / 33% · 1 / 34% · 1 / 33%');
    series.dataLabels.hidden=true;
    assert.equal(paint(c).description,undefined);
    series.values=[0,0,0];
    assert.ok(!paint(c).texts.some(t=>t.text.endsWith('%')));
  }finally{s.close()}
});
test('External duplicate counts, series percent overrides plot default after unrelated edit',()=>{
  const bytes=readFileSync(reference),s=open(file,bytes);
  try{
    const id='workbook:sheet:2';
    assert.equal(drawing(s,id).chart.plots[0].dataLabels.showPercent,false);
    check(s,id,labels);
    s.apply({...set('J2','unrelated'),sheet:id});
    round(s,id,labels);
    assert.equal(sha(bytes),sha(readFileSync(reference)));
  }finally{s.close()}
});
