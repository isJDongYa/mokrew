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
// K231 / K278. Pass MOKREW_PPTX_VENDOR_EDITS to check-pptx-interop-evidence.
// Each entry identifies two pinned generations and a change performed by a
// real editor. The return trip uses the same Session and Editor as the client.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { chartData, readPlottedWorkbook, reconcilePlottedWorkbook } from './pptx-chart-workbook.mjs';

const sha = bytes=>createHash('sha256').update(bytes).digest('hex');
const field = {animation:'duration',master:'theme',chart:'c3',notes:'notes',table:'b2'};
export const requiredObjects = Object.freeze(Object.keys(field));

// Only editors explicitly in the current run gate acceptance. Keep earlier
// records, including those for deferred editors, in the evidence archive.
export function vendorCoverage(rounds, includePowerPoint=false) {
  const required = includePowerPoint ? ['External','PowerPoint'] : ['External'];
  const pending = [], results = {};
  for (const app of required) {
    results[app] = {};
    for (const kind of requiredObjects) {
      const matches = rounds.filter(row=>row.vendor===app && row.kind===kind &&
        row.status==='edited-and-reopened' && (kind!=='chart' || row.editedInChartDataWindow ||
          (row.chartRoute==='external-linked-plot' && row.workbooks?.length===2 &&
            row.generations.length===4 && row.generations[1].source==='external' &&
            row.generations[2].source==='embedded' && row.generations[3].source==='embedded')));
      results[app][kind] = matches.map(row=>row.generations.map(step=>step.sha256));
      if (!matches.length) pending.push([app,kind]);
    }
  }
  return {required,results,pending};
}

function snapshot(deck,kind) {
  const slide = deck.slides[kind==='chart'?1:0];
  const state = {slideId:slide.id};
  if (kind==='animation') {
    const effect=slide.animations.find(e=>e.preset==='fade' && e.targetShapeId==='2');
    assert.ok(effect,'The native fade on title 2 was lost');
    const target=slide.elements.find(e=>e.id===effect.targetShapeId);
    assert.ok(target,'Native animation target was removed');
    return {...state,duration:effect.durationMs,delay:effect.delayMs??0,trigger:effect.trigger,
      shapeId:target.id,text:target.text};
  }
  if (kind==='master') {
    const master=deck.masters.find(m=>m.partPath===slide.master.partPath);
    assert.equal(deck.masters.length,2);
    return {...state,name:master.name,theme:master.theme.name,font:master.theme.fonts.majorLatin,
      otherFont:deck.masters.find(m=>m!==master).theme.fonts.majorLatin};
  }
  if (kind==='notes') return {...state,notes:slide.notes?.text??''};
  if (kind==='table') {
    const table=slide.elements.find(e=>e.type==='table');
    return {...state,b2:table.rows[1].cells[1].text,last:table.rows.at(-1).cells[1].text};
  }
  const chart=slide.elements.find(e=>e.type==='chart'&&e.id==='5');
  assert.ok(chart?.editableData,'A fallback is not a native chart');
  const sheet=chart.workbookAst?.sheets.find(s=>s.name==='Chart Data');
  const cells=sheet?.cells;
  assert.ok(cells,'A cache without an embedded source cannot pass this check');
  const values=chart.series.map(s=>s.values);
  assert.equal(values.length,2);
  assert.equal(values[0][1],83);
  const formulas=[];
  for (const [col,i] of [['B',0],['C',1]]) {
    const series=chart.series[i];
    const cache=series.sources?.values?.cache;
    assert.equal(series.valueFormula,"'Chart Data'!$"+col+'$2:$'+col+'$4');
    formulas.push(series.valueFormula);
    assert.equal(cache?.count,3);
    assert.equal(values[i].length,3);
    assert.deepEqual(cache.levels[0].map(p=>[p.index,Number(p.value)]),values[i].map((v,j)=>[j,v]));
    for (const [j,value] of values[i].entries()) {
      assert.ok(Number.isFinite(value));
      assert.equal(cells[col+(j+2)]?.value,value);
    }
  }
  return {...state,shapeId:chart.id,source:chart.sourceWorkbook.kind,plot:chartData(chart),
    c3:cells.C3.value,b3:cells.B3.value,b4:cells.B4.value,values,formulas};
}

function reconcileRound({entry,load,open,out,initial,external,index}) {
  const {linkedPlot}=entry;
  assert.equal(entry.vendor,'External');
  assert.equal(entry.editedInChartDataWindow,false);
  const before=load(linkedPlot.before), saved=load(linkedPlot.saved);
  assert.notEqual(sha(before),sha(saved));
  const origin=readPlottedWorkbook(before);
  assert.deepEqual(origin,initial.plot,'Worksheet did not originate from this presentation plot');
  const expected=structuredClone(origin);
  expected.series[1].values[1]=entry.expected;
  assert.notEqual(entry.expected,initial.c3);
  const session=open('External.pptx',external);
  try {
    const state=session.ast();
    const {sha256,...baseline}=initial;
    assert.deepEqual(snapshot(state.presentation,'chart'),baseline,'The original control plot has changed');
    const id=linkedPlot.shapeId;
    const plots=ast=>ast.presentation.slides[1].elements.filter(e=>e.type==='chart');
    assert.deepEqual(plots(state).map(e=>e.id),[initial.shapeId,id]);
    const linked=plots(state)[1];
    const native=reconcilePlottedWorkbook(session,initial.slideId,initial.shapeId,id,linkedPlot.saved.file,saved);
    assert.deepEqual(native,expected);
    assert.deepEqual(plots(session.ast()).map(e=>e.id),[initial.shapeId]);
    const merged=snapshot(session.ast().presentation,'chart');
    assert.deepEqual(merged.plot,native);
    session.undo();
    assert.equal(session.ast(),state);
    session.redo();
    assert.deepEqual(snapshot(session.ast().presentation,'chart'),merged);
    const bytes=session.serialize({archiveMode:'full'});
    const name='External-chart-'+index+'-embedded.pptx';
    writeFileSync(join(out,name),bytes);
    const observed={sha256:sha(external),source:linked.sourceWorkbook.kind,
      shapeId:id,slideId:initial.slideId,plot:chartData(linked),c3:native.series[1].values[1]};
    return {observed,merged,bytes:readFileSync(join(out,name)),details:{
      chartRoute:'external-linked-plot',editedInChartDataWindow:false,embeddedOutput:name,
      workbooks:[{sha256:sha(before),plot:origin},{sha256:sha(saved),plot:native}]}};
  } finally { session.close() }
}

function edit(deck,kind) {
  const slide=deck.slides[kind==='chart'?1:0];
  const slideId=slide.id;
  if(kind==='animation')return {kind:'presentation.updateAnimation',slideId,
    animationId:slide.animations.find(e=>e.preset==='fade' && e.targetShapeId==='2').id,delayMs:370};
  if(kind==='master'){
    const master=deck.masters.find(m=>m.partPath===slide.master.partPath);
    return {kind:'presentation.setSlideMasterFonts',masterPartPath:master.partPath,
      name:'Mokrew font check',fonts:{...master.theme.fonts,majorLatin:'Cambria'}};
  }
  if(kind==='notes')return {kind:'presentation.setNotesText',slideId,
    paragraphs:[{runs:[{text:slide.notes.text+' / Mokrew'}]}]};
  if(kind==='table'){
    const table=slide.elements.find(e=>e.type==='table');
    return {kind:'presentation.setTableCellText',slideId,shapeId:table.id,
      cellId:table.rows.at(-1).cells[1].id,paragraphs:[{runs:[{text:'89'}]}]};
  }
  const chart=slide.elements.find(e=>e.type==='chart');
  const series=chart.series.map(({values},index)=>({index,values:[...values]}));
  series[0].values[2]=65;
  return {kind:'presentation.setChartData',slideId,shapeId:chart.id,series};
}

export function verifyVendorRounds(file,out,open) {
  const entries=JSON.parse(readFileSync(file,'utf8'));
  assert.ok(Array.isArray(entries));
  return entries.map((entry,i)=>{
    const {vendor,kind,version,observer,expected}=entry;
    assert.ok(['External','PowerPoint'].includes(vendor)&&Object.hasOwn(field,kind));
    assert.ok(typeof version==='string'&&/\d/u.test(version)&&observer?.trim());
    if(entry.linkedPlot)assert.equal(kind,'chart');
    else if(kind==='chart')assert.equal(entry.editedInChartDataWindow,true);
    const load=record=>{
      const bytes=readFileSync(resolve(dirname(file),record.file));
      assert.equal(sha(bytes),record.sha256,'Unexpected '+kind+' generation');
      return bytes;
    };
    const read=bytes=>{
      const session=open(kind+'.pptx',bytes);
      try { return {sha256:sha(bytes),...snapshot(session.ast().presentation,kind)} }
      finally { session.close() }
    };
    const initial=read(load(entry.before));
    const external=load(entry.saved);
    const handoff=entry.linkedPlot?reconcileRound({entry,load,open,out,initial,external,index:i}):null;
    const source=handoff?.bytes??external;
    const changed=read(source);
    if(handoff)assert.deepEqual(changed,{sha256:sha(source),...handoff.merged});
    const key=field[kind];
    assert.notEqual(initial[key],changed[key],'A re-save without an external '+key+' edit is insufficient');
    assert.equal(changed[key],expected);
    assert.equal(initial.slideId,changed.slideId);
    if(kind==='chart') {
      const wanted=structuredClone(initial.values);
      wanted[1][1]=expected;
      assert.deepEqual(changed.values,wanted,'Unexpected changes outside C3');
    }
    const d=open(kind+'.pptx',source);
    let bytes;
    try {
      const state=d.ast();
      const command=edit(state.presentation,kind);
      assert.equal(d.apply(command).changed,true);
      const staged=snapshot(d.ast().presentation,kind);
      d.undo();
      assert.equal(d.ast(),state);
      d.redo();
      bytes=d.serialize({archiveMode:'full'});
      const {sha256,...after}=read(bytes);
      assert.deepEqual(after,staged);
      assert.equal(after[key],kind==='notes'?expected+' / Mokrew':expected);
      if(kind==='animation')assert.equal(after.delay,370);
      if(kind==='chart'){
        const wanted=structuredClone(changed.values);
        wanted[0][2]=65;
        assert.deepEqual(after.values,wanted);
        assert.deepEqual(after.plot.series.map(s=>s.values),wanted);
        assert.equal(after.shapeId,initial.shapeId);
      }
      if(kind==='table')assert.equal(after.last,'89');
      if(kind==='master'){
        assert.equal(after.font,'Cambria');
        assert.equal(after.otherFont,initial.otherFont);
      }
    } finally { d.close() }
    const name=vendor+'-'+kind+'-'+i+'-returned.pptx';
    writeFileSync(join(out,name),bytes);
    const cold=read(readFileSync(join(out,name)));
    const generations=handoff?[initial,handoff.observed,changed,cold]:[initial,changed,cold];
    // Pin the exact file opened for a second vendor edit. An unrelated
    // document with a similar animation cannot stand in for this generation.
    if(entry.second){
      assert.equal(kind,'animation');
      const {before,saved,property,value}=entry.second;
      assert.ok(['trigger','text'].includes(property));
      assert.deepEqual(read(load(before)),cold,'The second round must start with the returned document');
      const last=read(load(saved));
      assert.notEqual(last[property],cold[property]);
      assert.deepEqual(last,{...cold,sha256:last.sha256,[property]:value},
        'The additional edit must preserve both duration and delay');
      generations.push(last);
    }
    const limitations=[];
    if(handoff)limitations.push('External-linked-chart-data-edited-in-spreadsheets','inline-data-window-unverified');
    if(kind==='master'&&changed.name!==initial.name)limitations.push('master-cSld-name-changed-by-vendor');
    return {vendor,kind,application:vendor+' '+version,observer,
      generations,limitations,output:name,...(handoff?.details??(kind==='chart'?{editedInChartDataWindow:true}:{})),
      ...(entry.second?{secondProperty:entry.second.property}:{})};
  });
}
