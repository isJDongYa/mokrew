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
// Publish no calculator or renderer object across the process boundary.
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createHash} from 'node:crypto';
import { installed, buildId } from './document-check.mjs';
const {create}=await installed('growth.document.xlsx/dist/format.js');
const folder=resolve(process.argv[2]),kind=process.argv[3];
const hash=data=>createHash('sha256').update(data).digest('hex');
const build=buildId();
if(!kind){
  const results={build,items:[]};
  for(const label of ['retain','recompute']){
    const read=order=>JSON.parse(execFileSync(process.execPath,[process.argv[1],folder,label,order],{encoding:'utf8'}));
    const one=read('grid'),two=read('graph');
    assert.notEqual(one.pid,two.pid);
    assert.deepEqual(one.details,two.details);
    const known=JSON.parse(readFileSync(join(folder,label+'.json')));
    assert.equal(known.build,build);
    assert.equal(one.details.digest,known.output);
    results.items.push({label,one,two});
  }
  writeFileSync(join(folder,'derived.json'),JSON.stringify(results,null,2)+'\n');
  console.log(results.items.map(({one})=>one.details));
}else{
  assert.ok(['retain','recompute'].includes(kind));
  assert.ok(['grid','graph'].includes(process.argv[4]));
  const name=kind+'.xlsx',path=join(folder,name),bytes=readFileSync(path),fmt=create(),sheet='workbook:sheet:1';
  await fmt.open({id:'cold',path,name,bytes,history:[],cleanCursor:0,cursor:0,isolatedRead:false});
  const session=fmt.get('cold').native;
  const query=(scope,cell)=>session.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,cell}}).xlsx;
  const grid=()=>session.readWorkbookView({view:'grid',sheet,rowStart:1,rowCount:1,columnStart:1,columnCount:3}).rows[0].cells.map(c=>c.value);
  const graph=()=>['B1','C1'].map(c=>query('precedents',c).items);
  const root=session.ast(),before=session.state();
  const observe=()=>['B1','C1'].map(cell=>{
    const report=query('calculation',cell);
    const entry=query('cell',cell).cell;
    assert.equal(report.evaluationEpoch,0);
    return {text:entry.formula.text,value:entry.value,source:report.source,issue:entry.calculationIssue?.state??null,pass:report.evaluationEpoch};
  });
  const initial=observe();
  if(process.argv[4]==='grid')grid();else graph();
  const rows=grid(),edges=graph();
  assert.deepEqual(rows,kind==='retain'?['618','418','836']:['618','619','1238']);
  assert.deepEqual(edges.map(items=>items.map(i=>i.left)),[[1],[2]]);
  assert.deepEqual(initial.map(c=>c.text),['A1+1','B1*2']);
  assert.deepEqual(initial.map(c=>c.issue),kind==='retain'?['cached','cached']:[null,null]);
  assert.deepEqual(observe(),initial);
  assert.equal(session.ast(),root);assert.deepEqual(session.state(),before);
  assert.equal(hash(session.serialize()),hash(bytes));
  fmt.close('cold');
  console.log(JSON.stringify({pid:process.pid,details:{digest:hash(bytes),rows,edges,initial}}));
}
