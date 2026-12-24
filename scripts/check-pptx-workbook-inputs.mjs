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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync,mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync,zipSync,strFromU8,strToU8 } from 'fflate';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');

const hash=data=>createHash('sha256').update(data).digest('hex');
const name='pptx-07-tables-and-charts.pptx';
const original=readFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx',name));
const book='ppt/embeddings/fixture-chart-1.xlsx';
const worksheet='xl/worksheets/sheet1.xml';
const chartFile='ppt/slides/charts/chart1.xml';
const target={slideId:'257',shapeId:'5'};
const chart=ast=>ast.presentation.slides[1].elements.find(v=>v.id===target.shapeId);
const cell=(cell,expected,value)=>({sheet:'Chart Data',cell,expected,value});
const edit=(...changes)=>({kind:'presentation.setEmbeddedWorkbookCells',...target,changes});
const unsafe=cell('B2',42,91);
const safe=cell('C2',40,78);
export const sourceSamples=[name];
export const allowed=edit(safe);
export const rejected=[
  edit(unsafe), edit(safe,unsafe),{kind:'document.batch',commands:[allowed,edit(unsafe)]},
  {kind:'presentation.setChartData',...target,series:[{index:0,values:[91,38,50]},{index:1,values:[40,35,46]}]},
];

function formulaInput(markup){
  const p=unzipSync(original),b=unzipSync(p[book]),xml=strFromU8(b[worksheet]);
  const first='<x:c r="B3" t="n"><x:v>38';
  assert.equal(xml.split(first).length,2);
  b[worksheet]=strToU8(xml.replace(first,'<x:c r="B3" t="n">'+markup+'<x:v>38'));
  const stable={mtime:new Date(2020,0,1)};
  p[book]=zipSync(b,stable);
  return zipSync(p,stable);
}

export function prepareDependent(project){
  writeFileSync(join(project,name),formulaInput('<x:f>B2-4</x:f>'));
}
export function inspectChart(ast,changed){
  const value=chart(ast),cells=value.workbookAst.sheets[0].cells;
  assert.equal(value.partPath,chartFile);
  assert.equal(value.sourceWorkbook.partPath,book);
  assert.ok(cells.B3.formula);
  const series=value.series.map(v=>v.values);
  assert.deepEqual(series,[[42,38,50],[changed?78:40,35,46]]);
  assert.deepEqual([cells.B2.value,cells.B3.value,cells.C2.value],[42,38,changed?78:40]);
  return {series,source:[cells.B2,cells.B3,cells.C2]};
}
function partDiff(before,after){
  const a=unzipSync(before),b=unzipSync(after);
  return [...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||hash(a[k])!==hash(b[k])).sort();
}
export function checkPackage(before,after){
  const prior=unzipSync(before),next=unzipSync(after);
  assert.deepEqual(partDiff(before,after),[book,chartFile].sort());
  assert.deepEqual(partDiff(prior[book],next[book]),[worksheet]);
  const data=strFromU8(unzipSync(next[book])[worksheet]);
  assert.match(data,/<x:f>B2-4<\/x:f><x:v>38<\/x:v>/u);
  assert.match(data,/<x:c r="C2"[^>]*><x:v>78<\/x:v>/u);
  const document=strFromU8(next[chartFile]);
  assert.match(document,/<(?:\w+:)?v>78<\/(?:\w+:)?v>/u);
  const cold=open(name,after);
  try{return {...inspectChart(cold.ast(),true),sha:hash(after),workbook:hash(next[book]),chart:hash(next[chartFile])}}
  finally{cold.close()}
}

if(import.meta.main){
  const dir=process.argv[2];
  mkdirSync(dir,{recursive:true});
  const trace={name,original:hash(original),build:buildId(),tests:[]};
  for(const [label,markup] of [
    ['simple','<x:f>B2-4</x:f>'],
    ['range',"<x:f>SUM('Chart Data'!$B$1:$B$2)-4</x:f>"],
    ['dynamic','<x:f>INDIRECT("B2")-4</x:f>'],
    ['shared','<x:f t="shared" si="1"/>'],
    ['unknown','<x:f>SomeName-4</x:f>'],
  ]){
    const input=formulaInput(markup),s=open(name,input);
    const start=s.ast(),state=s.state(),info={label,hash:hash(input),before:inspectChart(start,false),refusals:[],outputs:[]};
    writeFileSync(join(dir,label+'.pptx'),input);
    try{
      for(const command of rejected){
        assert.throws(()=>s.apply(command),error=>{
          info.refusals.push({command,message:error.message});
          return /重算.*Chart Data!B3/u.test(error.message);
        });
        assert.strictEqual(s.ast(),start);
        assert.deepEqual(s.state(),state);
        assert.equal(hash(s.serialize()),info.hash);
      }
      if(label==='simple'){
        assert.ok(s.apply(allowed).changed);
        const applied=s.ast();
        assert.notEqual(chart(applied).workbookAst,chart(start).workbookAst);
        inspectChart(start,false);inspectChart(applied,true);
        assert.ok(s.undo());assert.strictEqual(s.ast(),start);
        assert.ok(s.redo());assert.strictEqual(s.ast(),applied);
        for(const archiveMode of ['incremental','full']){
          const file=archiveMode+'.pptx';
          writeFileSync(join(dir,file),s.serialize({archiveMode}));
          const saved=readFileSync(join(dir,file));
          info.outputs.push({file,...checkPackage(input,saved)});
        }
      }
      trace.tests.push(info);
      console.log(label,info.refusals.length,info.outputs.length);
    }finally{s.close()}
  }
  writeFileSync(join(dir,'sources.json'),JSON.stringify(trace,null,2)+'\n');
}
