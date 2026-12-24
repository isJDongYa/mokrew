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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { createCanvas } from '@napi-rs/canvas';
import { installed } from '../document-check.mjs';
import { numericSource } from '../pptx-chart-numeric-source.mjs';
import { changedParts } from '../pptx-external-agent-roundtrip.mjs';
import { assertSlideCompilation, decks, session } from './support/deck.mjs';

const { read, output, build } = decks('chart-elements');
const { createPptxDocumentSession } = await session();
const { paintOfficeChart } = await installed('document/dist/drawing/office-chart.js');
const fixture = 'pptx-07-tables-and-charts.pptx';
const bytes = read(fixture);
const open=(input=bytes)=>createPptxDocumentSession(fixture,input);
const chart=session=>session.ast().presentation.slides[2].elements.find(shape=>shape.type==='chart');
const target=session=>({slideId:session.ast().presentation.slides[2].id,shapeId:chart(session).id});
const apply=(session,setting)=>session.apply({kind:'presentation.setChartLayout',mode:'element',...target(session),setting});
const dataChart = doc => doc.ast().presentation.slides[1].elements.find(entry => entry.type === 'chart');

// Check the compiler's declaration against the actual ZIP and the cold chart schema.
function serialize(doc, part, source = bytes) {
  const saved = doc.serialize({archiveMode:'full'});
  assertSlideCompilation(doc, 'full', part);
  assert.deepEqual(changedParts(source, saved), [part]);
  return saved;
}

async function validate(doc, part) {
  const result = await doc.validateSchema({part});
  assert.equal(result.checkedParts, 1);
  assert.equal(result.invalidParts, 0, JSON.stringify(result.issues));
}

const near=(a,b)=>assert.ok(Math.abs(a-b)<.001,a+' expected '+b);

function render(chart) {
  const context=createCanvas(640,320).getContext('2d');
  const calls=[],scene=[],keys=[];
  const tracked=new Proxy(context,{set(target,key,value){target[key]=value;return true},get(target,key){
    const value=target[key];
    if (typeof value!=='function') return value;
    return (...args)=>{
      if (['fillText','lineTo','moveTo','strokeRect','fillRect','setLineDash'].includes(key)) calls.push([key,...args]);
      if (key==='fillRect'&&args[2]===7&&args[3]===6) keys.push(target.fillStyle);
      return value.apply(target,args);
    };
  }});
  paintOfficeChart(tracked,chart,{},scene);
  return {scene,calls,keys};
}

test('PPTX chart element settings compile only chart2.xml, round-trip and paint the selected axes and series',async()=>{
  const session=open();
  const originalChart=chart(session);
  const observed=[];
  try {
    const settings=[
      {element:'axis',axis:'value',visible:true},{element:'axis',axis:'category',visible:false},
      {element:'axis',axis:'category',visible:true},
      ...['majorHorizontal','majorVertical','minorVertical'].map(grid=>({element:'grid',grid,visible:true})),
      ...['dropLines','hiLowLines',null].map(lines=>({element:'lines',lines})),
      ...[150,50,null].map(gap=>({element:'bars',gap})),
      ...['stdErr','percentage','stdDev','fixedVal',null].map(type=>({element:'errors',seriesIndex:1,errors:type?{
        type,value:type==='percentage'?5:1,direction:type==='fixedVal'?'minus':'both'}:null})),
      ...['linear','exp','movingAvg','linear',null].map((type,index)=>({element:'trend',seriesIndex:0,trend:type?{
        type,forward:index===3?2:0,period:2,equation:type!=='movingAvg'}:null})),
    ];
    assert.throws(()=>apply(session,{element:'axis',axis:'bogus',visible:false}));
    assert.throws(()=>apply(session,{element:'trend',seriesIndex:0,trend:{type:'movingAvg',period:9,forward:0,equation:false}}));
    assert.throws(()=>apply(session,{element:'errors',seriesIndex:1,errors:{type:'percentage',value:-1,direction:'both'}}));
    for (const setting of settings) {
      const result=apply(session,setting);
      assert.deepEqual(result.changedParts,[originalChart.partPath]);
      assert.equal(apply(session,setting).changed,false);
      const live=chart(session), saved=serialize(session,live.partPath);
      const reopened=open(saved);
      try {
        const cold=chart(reopened);
        assert.deepEqual(cold.chartAppearance,live.chartAppearance);
        assert.deepEqual(cold.series,originalChart.series);
        await validate(reopened, live.partPath);
        const {scene,calls}=render(cold);
        const plot=scene.find(region=>region.target.kind==='plot').box;
        assert.equal(scene.some(region=>region.target.kind==='axis' && region.target.axis==='category'),!cold.chartAppearance.hideCategory);
        const segments=calls.flatMap(([op,x,y],i)=>op==='moveTo' && calls[i+1]?.[0]==='lineTo'?[[x,y,...calls[i+1].slice(1)]]:[]);
        const lines=segments.filter(([x,y,right])=>x===right && x>plot.x && x<plot.x+plot.width && y>plot.y && y<plot.y+plot.height);
        if (setting.element==='bars' && setting.gap!==null) {
          const widths=calls.filter(([op])=>op==='strokeRect').map(row=>row[3]);
          assert.equal(widths.length,3);
          for (const width of widths) near(width,plot.width/3/(1+setting.gap/100));
        }
        if (setting.lines==='dropLines') assert.ok(lines.some(([,y,,bottom])=>bottom===plot.y+plot.height && bottom>y));
        if (setting.lines==='hiLowLines') assert.ok(lines.some(([,y,,bottom])=>bottom<plot.y+plot.height && bottom>y));
        if (setting.errors) {
          const amount={stdErr:Math.sqrt(91/3)/Math.sqrt(3),percentage:2,stdDev:Math.sqrt(91/3),fixedVal:1}[setting.errors.type];
          const length=plot.height*amount/Math.max(50,46+(setting.errors.type==="stdDev"?amount:0))*(setting.errors.direction==='minus'?1:2);
          assert.ok(lines.some(([x,a,,b])=>Math.abs(x-plot.x-plot.width/6)<.001 && Math.abs(Math.abs(a-b)-length)<.001),
            JSON.stringify({lines,setting,length,plot}));
        }
        if (setting.trend?.equation) assert.ok(calls.some(([op,s])=>op==='fillText' && String(s).startsWith('y = ')));
        observed.push({setting,plot,lines,formula:calls.find(([op,s])=>op==='fillText' && String(s).startsWith('y = '))?.[1]});
      } finally {reopened.close()}
    }
    writeFileSync(join(output,'chart-element-readings.json'),JSON.stringify({build,observed},null,2));
  } finally {session.close()}
});

test('PPTX chart titles, data labels, tables and legend positions use plotted values and leave the workbook intact',()=>{
  const session=open(), readings=[];
  const apply=(kind,fields)=>session.apply({kind:'presentation.'+kind,...target(session),...fields});
  function snapshot(code) {
    const live=chart(session);
    const cold=open(serialize(session,live.partPath));
    try {
      assert.deepEqual(chart(cold).chartAppearance,live.chartAppearance);
      assert.deepEqual(chart(cold).series,live.series);
      const {scene,calls}=render(chart(cold));
      const plot=scene.find(item=>item.target.kind==='plot').box;
      const labels=scene.filter(item=>item.target.kind==='label');
      const legend=scene.find(item=>item.target.kind==='legend')?.box;
      readings.push({code,plot,legend,labels});
      return {scene,calls,plot,labels,legend};
    } finally {cold.close()}
  }
  try {
    const original=chart(session);
    for (const [code,feature] of [[26,{text:''}],[27,{text:'Station readings',overlay:false}],[28,{text:'Station readings',overlay:true}]]) {
      apply('setChartTitle',feature);
      const {plot,scene}=snapshot(code);
      assert.equal(scene.some(item=>item.target.kind==='title'),Boolean(feature.text));
      assert.equal(plot.y,code===27?49:17);
    }
    apply('setChartTitle',{text:original.title,overlay:false});
    const labels=(position,showValue)=>apply('setChartDataLabels',{position,showValue,showSeries:false,showCategory:false,separator:', '});
    for (const [code,pos] of [[31,'ctr'],[32,'l'],[33,'r'],[34,'t'],[35,'b']]) {
      labels(pos,true);
      const {labels:tags,plot}=snapshot(code);
      assert.equal(tags.length,6);
      for (const label of tags) {
        const {seriesIndex,pointIndex}=label.target;
        const amount=original.series[seriesIndex].values[pointIndex];
        const x=plot.x+plot.width*(pointIndex+.5)/3,y=plot.y+plot.height*(1-amount/50);
        const rect=label.box;
        assert.equal(label.label,String(amount));
        if (pos==='ctr') near(rect.x+rect.width/2,x);
        if (pos==='l') near(rect.x+rect.width,x-6);
        if (pos==='r') near(rect.x,x+6);
        if (pos==='t') assert.ok(rect.y+rect.height<=y);
        if (pos==='b') assert.ok(rect.y>y);
      }
    }
    labels('b',false);
    const baseline=snapshot(30);
    assert.equal(baseline.labels.length,0);
    for (const [code,keys] of [[38,true],[39,false]]) {
      apply('setChartDataTable',{visible:true,keys});
      const {calls,plot}=snapshot(code);
      assert.ok(plot.height<baseline.plot.height);
      const values=calls.filter(call=>call[0]==='fillText' && call[3]>plot.y+plot.height).map(call=>call[1]);
      assert.deepEqual(values.slice(0,11),['North Pier','Outer Bay','Tide Beacon','Readings','42','38','50','Prior period','40','35','46']);
      assert.equal(calls.filter(([op,x,y,w,h])=>op==='fillRect' && w===7 && h===6).length,keys?2:0);
    }
    apply('setChartDataTable',{visible:false});
    assert.deepEqual(snapshot(37).plot,baseline.plot);
    for (const [code,position] of [[51,null],[52,'r'],[53,'t'],[54,'l'],[55,'b'],[56,'tr']]) {
      apply('setChartLegend',{position});
      const {calls,plot,legend}=snapshot(code);
      assert.equal(Boolean(legend),!!position);
      if (!legend) continue;
      assert.deepEqual(calls.filter(c=>c[0]==='fillText').slice(-2).map(c=>c[1]),['Readings','Prior period']);
      if (position.startsWith('r') || position==='tr') assert.ok(plot.x+plot.width<legend.x);
      if (position==='t') assert.ok(legend.y+legend.height<plot.y);
      if (position==='l') assert.ok(legend.x+legend.width<plot.x);
      if (position==='b') assert.ok(legend.y>plot.y+plot.height);
    }
    writeFileSync(join(output,'chart-text-readings.json'),JSON.stringify({build,readings},null,2));
  } finally {session.close()}
});

test('PPTX chart labels update existing series defaults and retain point exceptions', async () => {
  const parts = unzipSync(bytes), part = 'ppt/slides/charts/chart2.xml';
  const point = '<c:dLbl><c:idx val="1"/><c:delete/></c:dLbl>';
  const hidden = '<c:dLbls><c:delete val="1"/></c:dLbls>';
  const xml = Buffer.from(parts[part]).toString().replaceAll('<c:cat>', hidden + '<c:cat>')
    .replace('<c:dLbls>', '<c:dLbls>' + point);
  parts[part] = Buffer.from(xml);
  const source = zipSync(parts), doc = open(source);
  const labels = () => render(chart(doc)).scene.filter(item => item.target.kind === 'label')
    .map(({target:t}) => [t.seriesIndex, t.pointIndex]);
  const set = (position,seriesIndex) => doc.apply({kind:'presentation.setChartDataLabels', ...target(doc),
    position, seriesIndex, showValue:true, showSeries:false, showCategory:false, separator:' & '});
  const check = async () => {
    const cold = open(serialize(doc, part, source));
    try {
      assert.deepEqual(chart(cold).chartAppearance, chart(doc).chartAppearance);
      await validate(cold, part);
    } finally { cold.close() }
  };
  try {
    await validate(doc, part);
    const before = chart(doc).chartAppearance;
    assert.equal(labels().length, 0);
    assert.throws(() => set('b', 99));
    assert.equal(set('b', 1).changed, true);
    assert.deepEqual(labels(), [[1,0],[1,1],[1,2]]);
    assert.deepEqual(chart(doc).chartAppearance.series[0], before.series[0]);
    assert.deepEqual(chart(doc).chartAppearance.labels, before.labels);
    await check();
    assert.equal(set('t').changed, true);
    const after = chart(doc).chartAppearance;
    assert.deepEqual(after.series[0].points, before.series[0].points);
    assert.deepEqual(labels(), [[0,0],[0,2],[1,0],[1,1],[1,2]]);
    assert.ok(after.series.every(item => item.labels.position === 't' && item.labels.separator === ' & '));
    for (const defaults of [after.labels, ...after.series.map(item => item.labels)]) {
      assert.equal(defaults.showLegend, false);
      assert.equal(defaults.showPercent, false);
      assert.equal(defaults.showBubble, false);
    }
    assert.equal(set('t').changed, false);
    assert.ok(doc.undo());
    assert.deepEqual(labels(), [[1,0],[1,1],[1,2]]);
    assert.ok(doc.redo());
    assert.deepEqual(chart(doc).chartAppearance, after);
    await check();
    assert.equal(set('b', 0).changed, true);
    assert.equal(set('t').changed, true);
    assert.deepEqual(chart(doc).chartAppearance, after);
    await check();
    doc.apply({kind:'presentation.setChartPointLabel', ...target(doc), seriesIndex:0, pointIndex:1, text:'Harbor'});
    assert.equal(labels().length, 6);
    assert.equal(chart(doc).chartAppearance.series[0].points[0].text, 'Harbor');
    await check();
  } finally { doc.close() }
});

test('PPTX data label defaults inherit the plot flags and retain authored series flags', async () => {
  const parts = unzipSync(bytes), part = 'ppt/slides/charts/chart2.xml';
  const flags = value => '<c:dLbls><c:showLegendKey val="' + value + '"/><c:showVal val="0"/></c:dLbls>';
  const xml = Buffer.from(parts[part]).toString().replace('<c:cat>', flags(0) + '<c:cat>')
    .replace('<c:axId', flags(1) + '<c:axId');
  parts[part] = Buffer.from(xml);
  const source = zipSync(parts), doc = open(source);
  try {
    await validate(doc, part);
    const set = {kind:'presentation.setChartDataLabels', ...target(doc), position:'l',
      showValue:true, showSeries:false, showCategory:false, separator:', '};
    doc.apply(set);
    assert.equal(chart(doc).chartAppearance.series[1].labels, undefined);
    doc.apply({...set,seriesIndex:1,position:'r'});
    const after = chart(doc).chartAppearance;
    assert.equal(after.labels.showLegend, true);
    assert.deepEqual(after.series.map(item => item.labels.showLegend), [false,true]);
    const cold = open(serialize(doc, part, source));
    try {
      assert.deepEqual(chart(cold).chartAppearance, after);
      await validate(cold, part);
    } finally { cold.close() }
  } finally { doc.close() }
});

test('PPTX omitted plot size modes keep proportional geometry and selectable chart elements', async () => {
  const seed = open(), part = chart(seed).partPath;
  let packed, expected;
  try {
    seed.apply({kind:'presentation.setChartLayout', ...target(seed), mode:'compact'});
    seed.apply({kind:'presentation.setChartPointLabel', ...target(seed), seriesIndex:1, pointIndex:1, text:'Selected point'});
    expected = render(chart(seed));
    packed = unzipSync(serialize(seed, part));
  } finally { seed.close() }
  const xml = Buffer.from(packed[part]).toString();
  const plot = scene => scene.find(item => item.target.kind === 'plot').box;
  const box = plot(expected.scene);
  near(box.x,128); near(box.y,80); near(box.width,416); near(box.height,153.6);
  assert.ok(expected.scene.some(item => item.target.kind === 'label' && item.label === 'Selected point'));
  for (const [w,h] of [[undefined,undefined], ['factor',undefined], [undefined,'factor'], ['edge',undefined], [undefined,'edge']]) {
    const mode = (field,value) => value ? '<c:' + field + 'Mode val="' + value + '"/>' : '';
    const source = zipSync({...packed, [part]:Buffer.from(xml.replace(mode('w','factor'),mode('w',w))
      .replace(mode('h','factor'),mode('h',h)))});
    const doc = open(source);
    try {
      const layout = chart(doc).chartAppearance.layout;
      assert.equal(layout.wMode,w);
      assert.equal(layout.hMode,h);
      const live = render(chart(doc));
      if (w === 'edge' || h === 'edge') {
        assert.notDeepEqual(plot(live.scene),box);
        continue;
      }
      assert.deepEqual(live,expected);
      doc.apply({kind:'presentation.setChartLegend', ...target(doc), position:'l'});
      const cold = open(serialize(doc, part, source));
      try {
        assert.deepEqual(chart(cold).chartAppearance.layout,layout);
        assert.deepEqual(plot(render(chart(cold)).scene),box);
        await validate(cold,part);
      } finally { cold.close() }
    } finally { doc.close() }
  }
});

test('PPTX chart source gaps, cleared numbers and explicit zeros keep distinct identities across range edits',async()=>{
  const session=open();
  const initial=dataChart(session);
  const address={slideId:session.ast().presentation.slides[1].id,shapeId:initial.id};
  const part=initial.sourceWorkbook.partPath;
  const update=(doc,index,values)=>doc.apply({kind:'presentation.setChartData',...address,
    series:dataChart(doc).series.map(s=>s.index===index?{index,values}:{index:s.index,name:s.name})});
  const point=(doc,index,i)=>doc.preview({view:'pptx-agent-ast',selector:{...address,scope:'chart',seriesIndex:index,pointIndex:i}}).pptx.chart;
  function checkReopen() {
    const saved=session.serialize({archiveMode:'full'}),cold=open(saved);
    try {
      const actual=dataChart(cold),live=dataChart(session);
      for (const k of ['series','chartAppearance','workbookAst']) assert.deepEqual(actual[k],live[k],k);
      assert.deepEqual(changedParts(bytes,saved).sort(),[initial.partPath,part].sort());
      return saved;
    } finally { cold.close() }
  }
  function dataTable(displayBlanksAs='gap') {
    const {calls,scene}=render({...dataChart(session),displayBlanksAs});
    const box=scene.find(x=>x.target.kind==='plot').box;
    return calls.filter(([op,,,y])=>op==='fillText'&&y>box.y+box.height).map(call=>call[1]);
  }
  try {
    session.apply({kind:'presentation.setChartDataTable',...address,visible:true,keys:true});
    session.apply({kind:'presentation.setEmbeddedWorkbookCells',...address,appendRows:true,changes:
      [['A5','East Light'],['B5',48],['A6','South Rail']].map(([cell,value])=>({sheet:'Chart Data',cell,value,expected:null}))});
    for(const seriesIndex of [0,1]) {
      const col=seriesIndex?'C':'B';
      session.apply({kind:'presentation.setChartSeriesSource',...address,seriesIndex,
        categoryRange:"'Chart Data'!$A$2:$A$6",sourceRange:"'Chart Data'!$"+col+'$2:$'+col+'$6'});
      const view=dataChart(session).chartAppearance;
      assert.equal(view.canAddSeries,seriesIndex===1);
      assert.equal(view.logScaleAllowed,true);
      assert.deepEqual(view.series.map(x=>x.indices),[[0,1,2,3],[0,1,2]]);
      checkReopen();
    }
    const source=checkReopen();
    assert.equal(point(session,1,3).pointSource,undefined);
    assert.deepEqual(dataTable().slice(0,14),['North Pier','Outer Bay','Tide Beacon','East Light','South Rail','Readings','42','38','50','48','Prior period','40','35','46']);
    assert.deepEqual(dataTable('zero'),dataTable());
    const withPoint=[40,35,46,0,''];
    update(session,1,withPoint);
    const zero=point(session,1,3).pointSource;
    assert.deepEqual([zero.reference,zero.value,zero.writable,zero.matchesCache],['C5',0,true,true]);
    assert.equal(point(session,1,4).pointSource,undefined);
    assert.equal(dataChart(session).chartAppearance.logScaleAllowed,false);
    assert.deepEqual(dataChart(session).chartAppearance.series[1].indices,[0,1,2,3]);
    assert.deepEqual(dataTable().slice(10,15),['Prior period','40','35','46','0']);
    checkReopen();
    update(session,0,[42,'',50,48,32]);
    assert.deepEqual(dataTable('zero'),dataTable());
    const view=render({...dataChart(session),displayBlanksAs:'zero'}).scene;
    for (const [id,slots] of [[0,[0,2,3,4]],[1,[0,1,2,3]]]) {
      assert.deepEqual(view.filter(x=>x.target.kind==='point'&&x.target.seriesIndex===id).map(x=>x.target.pointIndex),slots);
    }
    const cleared=point(session,0,1).pointSource;
    assert.deepEqual([cleared.reference,cleared.value,cleared.matchesCache],['B3',undefined,true]);
    assert.deepEqual(dataChart(session).chartAppearance.series[0].indices,[0,2,3,4]);
    assert.equal(point(session,0,2).pointSource.reference,'B4');
    await validate(session,initial.partPath);
    checkReopen();
    for(const [needle,replacement,reason]of [
      ['</x:sheetData>','</x:sheetData><x:mergeCells count="1"><x:mergeCell ref="B5:C5"/></x:mergeCells>'],
      ['</x:sheetData>','</x:sheetData><x:tableParts count="1"/>'],
      ['</x:sheetData>','</x:sheetData><x:sheetProtection sheet="1"/>'],
      ['</x:row><x:row r="6">','<x:c r="C5"><x:f>B3</x:f><x:v>38</x:v></x:c></x:row><x:row r="6">',/no longer matches|not a writable|not editable/],
      ['</x:row><x:row r="6">','<x:c r="C5"><x:v>55</x:v></x:c></x:row><x:row r="6">',/no longer matches/],
      ['</x:row></x:sheetData>','<x:c r="D6"><x:f>C5+1</x:f><x:v>1</x:v></x:c></x:row></x:sheetData>',/C5/],
    ]) {
      const archive=unzipSync(source),book=unzipSync(archive[part]),sheet='xl/worksheets/sheet1.xml';
      const xml=Buffer.from(book[sheet]).toString();assert.ok(xml.includes(needle),needle);
      book[sheet]=Buffer.from(xml.replace(needle,replacement));archive[part]=zipSync(book);
      const guarded=open(zipSync(archive));
      try {
        const before=guarded.ast();
        assert.throws(()=>update(guarded,1,withPoint),reason??/protected|writable|editable/);
        assert.equal(guarded.ast(),before);
      } finally {guarded.close()}
    }
  } finally {session.close()}
});

test('PPTX transposition preserves group label overrides on retained series only',async()=>{
  const parts=unzipSync(bytes),part='ppt/slides/charts/chart1.xml';
  const label=flag=>'<c:dLbls><c:extLst><c:ext uri="{CE6537A1-D6FC-4F65-9D91-7224C49458BB}">'+
    '<c15:showLeaderLines xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" val="'+flag+'"/>'+
    '</c:ext></c:extLst></c:dLbls>';
  let index=0;
  const xml=Buffer.from(parts[part]).toString().replaceAll('<c:cat>',()=>label(index++)+'<c:cat>');
  parts[part]=Buffer.from(xml);
  const input=zipSync(parts),doc=open(input);
  const transpose=session=>session.apply({kind:'presentation.setChartSeriesSource',action:'transpose',seriesIndex:0,
    slideId:session.ast().presentation.slides[1].id,shapeId:dataChart(session).id});
  try {
    const before=dataChart(doc).series;
    for(const expected of [[false,true,undefined],[false,true]]){
      transpose(doc);
      const live=dataChart(doc).series;
      assert.deepEqual(live.map(s=>s.labelExtensions?.group?.showLeaderLines),expected);
      const cold=open(serialize(doc,part,input));
      try {
        assert.deepEqual(dataChart(cold).series,live);
        assert.deepEqual(dataChart(cold).chartAppearance,dataChart(doc).chartAppearance);
      } finally {cold.close()}
    }
    assert.deepEqual(dataChart(doc).series,before);
  } finally {doc.close()}
  const range='<c:extLst><c:ext uri="{02D57815-91ED-43CB-92C2-25804820EDAC}">'+
    '<c15:datalabelsRange xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">'+
    "<c15:f>'Chart Data'!$D$2:$D$4</c15:f></c15:datalabelsRange></c:ext></c:extLst>";
  parts[part]=Buffer.from(xml.replace('</c:ser>',range+'</c:ser>'));
  const bound=open(zipSync(parts));
  try {
    const initial=bound.ast();
    assert.equal(dataChart(bound).series[0].labelExtensions.range.formula,"'Chart Data'!$D$2:$D$4");
    assert.throws(()=>transpose(bound),/point-specific/);
    assert.equal(bound.ast(),initial);
  } finally {bound.close()}
});

test('PPTX line smoothing respects plot and series flags with shared paint and selection geometry',async()=>{
  const {chartHit}=await installed('document/dist/drawing/slide-chart-scene.js');
  const part='ppt/slides/charts/chart2.xml',parts=unzipSync(bytes);
  const segments=(view,id)=>view.scene.filter(q=>q.target.kind==='series'&&q.target.seriesIndex===id&&q.shape);
  for (const flag of [true,false]) {
    const xml=Buffer.from(unzipSync(bytes)[part]).toString()
      .replace('</c:ser>',(flag?'<c:smooth val="0"/>':'<c:smooth/>')+'</c:ser>')
      .replace('<c:axId ','<c:smooth val="'+Number(flag)+'"/><c:axId ');
    parts[part]=Buffer.from(xml);
    const input=zipSync(parts),doc=open(input);
    try {
      const item=chart(doc),data=doc.preview({view:'pptx-agent-ast',selector:{scope:'chart',...target(doc),seriesIndex:0}}).pptx.chart;
      assert.equal(data.appearance.smooth,flag);assert.equal(data.series.smooth,!flag);
      assert.deepEqual(item.chartAppearance.series.map(s=>s.smooth),[!flag,undefined]);
      const view=render(item),id=Number(flag),curve=segments(view,id);
      assert.equal(segments(view,1-id).length,2);assert.ok(curve.length>2);
      for (const {shape:{from,to}} of curve) {
        assert.ok(view.calls.some(([op,x,y])=>op==='lineTo'&&x===to.x&&y===to.y));
        const probe={x:(from.x+to.x)/2,y:(from.y+to.y)/2};
        assert.equal(chartHit(curve,probe,{x:.1,y:.1}).target.seriesIndex,id);
      }
      for (const values of [[42,40,50,48,32],[40,35,46,0,0]]) {
        const sample=render({...item,series:[{...item.series[id],values}]});
        const bounds=sample.scene.find(r=>r.target.kind==='plot').box;
        const parts=segments(sample,id);
        assert.ok(parts.length>values.length);
        for (const [i,part] of parts.entries()) {
          if (i) assert.deepEqual(parts[i-1].shape.to,part.shape.from);
          for (const {y} of [part.shape.from,part.shape.to]) assert.ok(y>=bounds.y && y<=bounds.y+bounds.height);
        }
      }
      const hole={...item,series:[{...item.series[id],values:[42,'',50]}]};
      assert.equal(segments(render({...hole,displayBlanksAs:'gap'}),id).length,0);
      assert.equal(segments(render({...hole,displayBlanksAs:'span'}),id).length,1);
      doc.apply({kind:'presentation.setChartSeriesSource',action:'earlier',seriesIndex:1,...target(doc)});
      const cold=open(serialize(doc,part,input));
      try {
        assert.deepEqual(chart(cold).chartAppearance,chart(doc).chartAppearance);
        assert.deepEqual(segments(render(chart(cold)),id),curve);
        await validate(cold,part);
      } finally {cold.close()}
    } finally {doc.close()}
  }
});

test('PPTX category axis tolerance yields to the data drawn on its baseline',async()=>{
  const {chartHit}=await installed('document/dist/drawing/slide-chart-scene.js');
  const doc=open();
  try {
    for(const item of [chart(doc),dataChart(doc)]){
      const series=[{...item.series[0],values:[40,0,0]}];
      const {scene}=render({...item,series,chartAppearance:{...item.chartAppearance,hideCategory:false}});
      const plot=scene.find(q=>q.target.kind==='plot').box;
      const target=(fraction,dy)=>chartHit(scene,{x:plot.x+plot.width*fraction,y:plot.y+plot.height+dy},{x:2,y:3}).target;
      assert.deepEqual(target(.5,-.9),{kind:'point',seriesIndex:0,pointIndex:1});
      if(item.chartAppearance.plot==='line')assert.deepEqual(target(2/3,-.8),{kind:'series',seriesIndex:0});
      assert.deepEqual(target(.5,10),{kind:'axis',axis:'category'});
    }
  } finally {doc.close()}
});

test('PPTX series colors follow native identities when rows are moved or filtered',()=>{
  const doc=open();
  try {
    const base=chart(doc);
    const table=Object.freeze({keys:true});
    const sample=(item,hiddenSeries=[],overrides={})=>render({...item,chartAppearance:{...item.chartAppearance,hiddenSeries,dataTable:table,
      series:item.chartAppearance.series.map(({index})=>({index,fillColor:overrides[index]}))}}).keys;
    const initial=sample(base);
    assert.equal(initial.length,2);assert.notEqual(initial[0],initial[1]);
    doc.apply({kind:'presentation.setChartSeriesSource',action:'earlier',seriesIndex:1,...target(doc)});
    const moved=chart(doc);
    assert.deepEqual(sample(moved),[initial[1],initial[0]]);
    assert.deepEqual(sample(moved,[0]),[initial[1]]);
    assert.deepEqual(sample(moved,[1]),[initial[0]]);
    assert.deepEqual(sample(moved,[],{1:'#ff0000'}),['#ff0000',initial[0]]);
  } finally {doc.close()}
});

test('PPTX selected data changes preserve category bindings and only rewrite chart series',async()=>{
  const session=open();
  try {
    const initial=dataChart(session);
    const action=(action,seriesIndex=0)=>session.apply({kind:'presentation.setChartSeriesSource',action,seriesIndex,
      slideId:session.ast().presentation.slides[1].id,shapeId:initial.id});
    assert.throws(()=>action('earlier'));
    assert.throws(()=>action('later',1));
    for (const [op,index] of [['later',0],['earlier',0],['transpose',0],['transpose',2],['remove',1]]) {
      const result=action(op,index);
      assert.deepEqual(result.changedParts,[initial.partPath]);
      const saved=serialize(session,initial.partPath);
      const cold=open(saved);
      try {
        const live=dataChart(session);
        assert.deepEqual(dataChart(cold).chartAppearance,live.chartAppearance);
        assert.deepEqual(dataChart(cold).series,live.series);
        await validate(cold, initial.partPath);
        if (op==='transpose' && index===0) {
          assert.deepEqual(live.series.map(row=>row.name),['North Pier','Outer Bay','Tide Beacon']);
          assert.deepEqual(live.series[2].values,[50,46]);
          assert.deepEqual(live.series[2].categories,['Readings','Prior period']);
        }
        if (op==='transpose' && index===2) assert.deepEqual(live.series,initial.series);
        if (op==='later') {
          assert.deepEqual(live.series.map(row=>row.index),[1,0]);
          assert.throws(()=>action('transpose'));
        }
      } finally {cold.close()}
    }
    assert.throws(()=>action('remove'));
  } finally {session.close()}
});

for (const chartType of ['horizontal','line','bar','radar','area','combo','pie','scatter','bubble','stock']) {
  test('PPTX chart family '+chartType+' retains references, generates a valid plot and reopens',async()=>{
    const source=['scatter','bubble','stock'].includes(chartType)?numericSource(bytes,chartType==='stock'):bytes;
    const session=open(source);
    const before=dataChart(session);
    const target={slideId:session.ast().presentation.slides[1].id,shapeId:before.id};
    const set=chartType=>session.apply({kind:'presentation.setChartType',...target,chartType});
    try {
      if (chartType==='pie') {
        for (const type of ['pie','scatter','bubble','stock']) assert.throws(()=>set(type),/cannot be safely converted/u);
        assert.deepEqual(dataChart(session),before);
        session.apply({kind:'presentation.setChartSeriesSource',...target,action:'remove',seriesIndex:1});
        assert.throws(()=>set('combo'),/cannot be safely converted/u);
      }
      if (chartType==='bar') set('line');
      const change=set(chartType);
      assert.deepEqual(change.changedParts,[before.partPath]);
      const live=dataChart(session),saved=serialize(session,before.partPath,source);
      const cold=open(saved);
      try {
        const after=dataChart(cold);
        await validate(cold, before.partPath);
        for (const key of ['chartType','direction','editableData','canChangeChartType','axes','plotAxisIds','plotOptions','plots','series','chartAppearance','seriesPaints']) {
          assert.deepEqual(after[key],live[key],key);
        }
        const selector={ ...target,scope:'chart',seriesIndex:0,pointIndex:0 };
        for (const doc of [session,cold]) {
          const agent=doc.preview({view:'pptx-agent-ast',selector}).pptx.chart;
          assert.equal(agent.series.selectedPoint.color,'#17685F');
          if (chartType==='combo') {
            const line=doc.preview({view:'pptx-agent-ast',selector:{...selector,plotIndex:1}}).pptx.chart;
            assert.equal(line.series.selectedPoint.color,'#E7BD80');
          }
        }
        if (chartType==='combo') {
          assert.deepEqual(after.plots.flatMap(plot=>plot.series),before.series);
          assert.deepEqual(after.plots.map(plot=>plot.type),['bar','line']);
        } else if (chartType==='bubble') {
          assert.deepEqual(after.series[0].xValues,[45101,45102,45103]);
          assert.deepEqual(after.series[0].bubbleSizes,[40,35,46]);
          assert.equal(after.series[0].bubbleFormula,before.series[1].valueFormula);
        } else if (chartType==='scatter') {
          assert.deepEqual(after.series.map(s=>s.values),before.series.map(s=>s.values));
          assert.deepEqual(after.series[0].xValues,[45101,45102,45103]);
        } else assert.deepEqual(after.series,chartType==='pie'?before.series.slice(0,1):before.series);
        const {scene}=render(after);
        assert.ok(scene.some(region=>region.target.kind==='point' || region.target.kind==='series'));
        writeFileSync(join(output,'plot-'+chartType+'.pptx'),saved);
      } finally {cold.close()}
    } finally {session.close()}
  });
}
