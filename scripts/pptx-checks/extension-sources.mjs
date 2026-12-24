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
import { unzipSync, zipSync } from 'fflate';
import { verifyParts } from './support/verify-parts.mjs';
import { createCanvas } from '@napi-rs/canvas';
import { installed } from '../document-check.mjs';
import { changedParts, sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory as mutate, archiveModes, rejectEdit, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('extension-sources');
const { createPptxDocumentSession: open } = await runtime();
const {paintOfficeChart}=await installed('document/dist/drawing/office-chart.js');
const source=sample('regressions/pptx-98-native-chart-series-sources.pptx');
const diagram=sample('pptx-66-smartart-split-picture-relationships.pptx');
const stylePart='ppt/charts/chart1.xml', drawing='ppt/diagrams/drawing1.xml', model='ppt/diagrams/data1.xml';
const modern='http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const page=doc=>doc.ast().presentation.slides[1];
const chart=doc=>page(doc).elements.find(item=>item.type==='chart');
const access=(doc,pointIndex)=>doc.preview({view:'pptx-agent-ast',selector:{scope:'chart',slideId:page(doc).id,
  shapeId:chart(doc).id,seriesIndex:0,pointIndex}}).pptx.chart;
const cmd=(doc,name,fields)=>({kind:'presentation.'+name,slideId:page(doc).id,shapeId:chart(doc).id,...fields});
const point=(index,color)=>'<c:dPt><c:idx val="'+index+'"/><c:spPr><a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill></c:spPr></c:dPt>';

function fixture(bytes,part,transform,id){
  const parts=unzipSync(bytes);
  const old=Buffer.from(parts[part]).toString();
  const xml=transform(old);
  assert.notEqual(xml,old);
  parts[part]=Buffer.from(xml);
  const path=join(out,id+'.pptx');
  writeFileSync(path,zipSync(parts));
  return readFileSync(path);
}

function styleInput(id,primary,fallback,other=''){
  return fixture(source,stylePart,xml=>xml
    .replace('<c:chartSpace ','<c:chartSpace xmlns:v="'+modern+'" xmlns:z="'+mc+'" xmlns:unsupported="urn:unavailable" ')
    .replace('<c:style val="10"/>','<z:AlternateContent>'+other+'<z:Choice Requires="v"><v:style val="'+primary+'"/></z:Choice>'+
      (fallback===null?'':'<z:Fallback><c:style val="'+fallback+'"/></z:Fallback>')+'</z:AlternateContent>')
    .replace('<c:cat>',point(0,'880044')+point(1,'007788')+'<c:cat>'),id);
}

function paint(shape,ids){
  const canvas=createCanvas(640,320),scene=[];
  paintOfficeChart(canvas.getContext('2d'),shape,{dk1:'#12446A',tx1:'#352F41',accent1:'#007799',accent2:'#116622'},scene);
  assert.deepEqual([...new Set(scene.flatMap(item=>item.target.seriesIndex===undefined?[]:[item.target.seriesIndex]))].sort(),ids);
  return sha(canvas.toBuffer('image/png'));
}

function save(doc,id,input,allowed,check,extra={}){
  const result=check(doc);
  const writes=[];
  for(const archiveMode of archiveModes){
    const file=id+'-'+archiveMode+'.pptx',path=join(out,file);
    const disk=writeCopy(doc,path,archiveMode,allowed.length===1?allowed[0]:undefined);
    assert.deepEqual(changedParts(input,disk),[...allowed].sort());
    const cold=open(path,disk);
    try{assert.deepEqual(check(cold),result)}finally{cold.close()}
    writes.push({file,sha256:sha(disk)});
  }
  writeFileSync(join(out,id+'.json'),JSON.stringify({build,id,source:sha(input),allowed,result,writes,...extra},null,2)+'\n');
}

const unknown='<z:Choice Requires="unsupported"><unsupported:style val="121"/></z:Choice>';
for(let i=1;i<=48;i++)test('Office style '+(i+100)+' keeps the legacy pair and native point bindings',()=>{
  const id='style-'+i;
  const bytes=styleInput(id,100+i,i,i===1?unknown:'');
  const doc=open(id+'.pptx',bytes);
  try{
    const original=chart(doc).series;
    const previous=access(doc);
    assert.equal(previous.styleAccess.source,'office-2010');
    assert.equal(previous.styleAccess.primary,i+100);
    assert.equal(previous.styleAccess.fallback,i);
    assert.equal(previous.styleAccess.issue,undefined);
    assert.equal(previous.styleAccess.writable,true);
    assert.equal(chart(doc).chartAppearance.style,i);
    assert.equal(access(doc,1).series.selectedPoint.color,'#007788');
    const next=49-i;
    mutate(doc,cmd(doc,'setChartStyle',{style:next}));
    mutate(doc,cmd(doc,'setChartElementFill',{seriesIndex:0,pointIndex:1,color:null}));
    save(doc,id,bytes,[stylePart],cold=>{
      const model=chart(cold);
      assert.deepEqual(model.series,original);
      const {styleAccess}=access(cold);
      assert.equal(styleAccess.primary,next+100);
      assert.equal(styleAccess.fallback,next);
      assert.equal(styleAccess.issue,undefined);
      assert.equal(model.chartAppearance.style,next);
      assert.equal(access(cold,0).series.selectedPoint.color,'#880044');
      assert.notEqual(access(cold,1).series.selectedPoint.color,'#007788');
      return {styleAccess,image:paint(model,[0,1])};
    });
  }finally{doc.close()}
});

for(const [id,p,f,sourceName,issue] of [
  ['mismatch',110,20,'office-2010','fallback-disagrees'],
  ['low',100,10,'fallback','invalid-extension'],
  ['high',149,10,'fallback','invalid-extension'],
  ['missing',110,null,'office-2010','invalid-fallback'],
  ['bad-fallback',110,49,'office-2010','invalid-fallback'],
])test('Conflicting choice '+id+' keeps the inactive branch until an explicit repair',()=>{
  const bytes=styleInput(id,p,f);
  const doc=open(id+'.pptx',bytes);
  try{
    const prior=access(doc).styleAccess;
    assert.equal(prior.source,sourceName);
    assert.equal(prior.issue,issue);
    assert.equal(chart(doc).chartAppearance.style,10);
    assert.equal(prior.writable,id==='mismatch');
    const desired=cmd(doc,'setChartStyle',{style:10});
    if(prior.writable) mutate(doc,desired);
    else {
      rejectEdit(doc,desired,/alternate style/u);
      mutate(doc,cmd(doc,'setChartElementFill',{seriesIndex:0,pointIndex:1,color:null}));
    }
    save(doc,id,bytes,[stylePart],cold=>{
      const current=access(cold).styleAccess;
      if(prior.writable)assert.deepEqual(current,{...Object.fromEntries(Object.entries(prior).filter(([name])=>name!=='issue')),fallback:10});
      else assert.deepEqual(current,prior);
      return {styleAccess:current};
    },{prior});
  }finally{doc.close()}
});

for(const defect of ['idx','order'])test('Visible series wins duplicate hidden '+defect,()=>{
  const name='conflict-'+defect;
  const bytes=fixture(source,stylePart,xml=>{
    const member=xml.match(/<c:ser>([\s\S]*?)<\/c:ser>/u)[1]
      .replace('Measured','Stale').replace('<c:v>42</c:v>','<c:v>999</c:v>')
      .replace('<c:'+(defect==='idx'?'order':'idx')+' val="0"/>','<c:'+(defect==='idx'?'order':'idx')+' val="9"/>');
    return xml.replace('</c:barChart>','<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}">'+
      '<c15:filteredBarSeries xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:ser>'+member+
      '</c15:ser></c15:filteredBarSeries></c:ext></c:extLst></c:barChart>');
  },name);
  const doc=open(name+'.pptx',bytes);
  try{
    rejectEdit(doc,cmd(doc,'setChartSeriesFilter',{hiddenSeries:[1]}),/series filters/u);
    mutate(doc,cmd(doc,'setChartStyle',{style:45}));
    save(doc,name,bytes,[stylePart],cold=>{
      const shape=chart(cold);
      assert.equal(access(cold).filterIssue,'duplicate-filter-binding');
      assert.equal(shape.chartAppearance.canFilterSeries,false);
      assert.equal(shape.chartAppearance.hiddenSeries,undefined);
      assert.equal(shape.series[0].values[0],42);
      assert.equal(shape.series[0].name,'Measured');
      assert.equal(shape.series.length,2);
      return {image:paint(shape,[0,1]),reported:access(cold).filterIssue};
    });
  }finally{doc.close()}
});

for(const adjacent of [true,false])test('Stored diagram drawing differs from the data model, '+(adjacent?'adjacent':'direct')+' edit',()=>{
  const id=adjacent?'cache-adjacent':'cache-direct';
  const bytes=fixture(diagram,drawing,xml=>xml.replace('Pressure log','Stale record'),id);
  const doc=open(id+'.pptx',bytes);
  const get=d=>d.ast().presentation.slides[0].elements.find(s=>s.id==='31').diagram;
  const updated='Valve record 8';
  try{
    const node=get(doc).nodes.find(n=>n.text==='Pressure log'&&n.editable);
    assert.ok(node);
    assert.equal(get(doc).textConflicts.find(item=>item.nodeId===node.id).cachedText,'Stale record');
    assert.ok(get(doc).drawing.some(item=>item.text==='Pressure log'));
    const other=doc.ast().presentation.slides[1];
    mutate(doc,adjacent?{kind:'presentation.setSlideHidden',slideId:other.id,hidden:!other.hidden}:
      {kind:'presentation.setDiagramNodeText',slideId:'256',shapeId:'31',nodeId:node.id,text:updated});
    save(doc,id,bytes,adjacent?[other.partPath]:[model,drawing],cold=>{
      const expected=adjacent?'Pressure log':updated;
      const target=get(cold);
      assert.ok(target.drawing.some(s=>s.text===expected));
      assert.ok(target.nodes.some(n=>n.id===node.id&&n.text===expected));
      const projection=cold.preview({view:'pptx-agent-ast',selector:{scope:'diagram',slideId:'256',shapeId:'31',nodeId:node.id}}).pptx;
      assert.equal(projection.nodes.items[0].text,expected);
      assert.equal(target.textConflicts?.find(item=>item.nodeId===node.id)?.cachedText,adjacent?'Stale record':undefined);
      return {node:node.id,text:expected,parts:target.parts};
    });
  }finally{doc.close()}
});

test('verify chart alternatives and diagram cache ownership in every saved copy', () => {
  verifyParts('extension-source-parts',[out]);
});
