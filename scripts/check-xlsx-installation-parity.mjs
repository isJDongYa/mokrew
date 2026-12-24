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
import { workbookFiles } from './xlsx-revision-files.mjs';
// Two isolated sessions compare the same revision. Only the selected candidate may publish bytes.
import assert from 'node:assert/strict';
import {readFileSync as read,writeFileSync as write} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import { documentCheck, tree as candidate } from './document-check.mjs';
const sha=b=>createHash('sha256').update(b).digest('hex');
const {fixtures:source,output:target}=documentCheck('xlsx','installation-parity');
const reference=process.argv[2];
assert.ok(reference,'Pass a second independent installed document tree');
const [baseline,current]=await Promise.all([resolve(reference),candidate].map(async root=>{
  const build=sha(read(join(root,'tree-lock.json')));
  assert.equal(read(join(root,'tree-lock.sha256'),'utf8').trim(),build);
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(root,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  return {open,build};
}));
assert.notEqual(baseline.build,current.build);
const options={calculateOnOpen:false,preview:true};
const nameList=[
  [workbookFiles.X417,'A1',520],
  [workbookFiles.span,'A1',623],
  [workbookFiles.date1900,'D1',61],
  [workbookFiles.date1904,'D1',61],
  [workbookFiles.regroup,'A24',11],
  [workbookFiles.linked,'A4','A2'],
  [workbookFiles.table,'C6',10],
];
const run={build:current.build,baseline:baseline.build,environment:{node:process.version,...Intl.DateTimeFormat().resolvedOptions(),options},files:[]};
function record(s){
  const {revision,generation,dirty}=s.state();
  const sheets=[];
  for(const [sheet,data] of s.ast().worksheets){
    const region={sheet,rowStart:1,columnStart:1,rowCount:32,columnCount:26};
    const display=s.readWorkbookView({view:'grid',...region}).rows.flatMap(r=>r.cells)
      .filter(c=>c.occupied).map(({ref,rawValue,textKind,value,formula})=>({ref,rawValue:rawValue??(textKind==="text"?value:undefined),textKind,value:String(value),formula}));
    const formulas=[];
    for(const {reference:cell,formula,row,column} of data.cells){
      if(!formula||row>region.rowCount||column>region.columnCount)continue;
      const query=scope=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,cell}}).xlsx;
      const {formulaForms,valueKind,value}=query('cell').cell;
      assert.equal(typeof formulaForms?.effective,'string',cell);
      const dependencies=query('precedents').items.map(a=>JSON.stringify(a)).sort();
      formulas.push({cell,formula:formulaForms.effective,dependencies,valueKind,value});
    }
    sheets.push({sheet,name:data.name,display,formulas});
  }
  return {revision,generation,dirty,sheets};
}
for(const [name,cell,value] of nameList){
  const input=read(join(source,name)),original=sha(input);
  const command={kind:'sheet.setCell',sheet:'workbook:sheet:1',cell,value};
  const snapshots=[];
  for(const tree of [baseline,current]){
    const branch=tree.open(name,Buffer.from(input),options);
    try{
      const steps=[record(branch)];
      assert.ok(branch.apply(command).changed);
      steps.push(record(branch));assert.ok(branch.undo());steps.push(record(branch));
      assert.ok(branch.redo());steps.push(record(branch));
      assert.deepEqual(steps[0].sheets,steps[2].sheets);
      assert.deepEqual(steps[1].sheets,steps[3].sheets);
      assert.ok(steps[1].sheets[0].formulas.length);
      snapshots.push(steps);
    } finally {branch.close()}
  }
  assert.deepEqual(...snapshots,name);
  const rollback=baseline.open(name,Buffer.from(input),options);
  try{assert.deepEqual(record(rollback),snapshots[0][0])}finally{rollback.close()}
  const selected=current.open(name,Buffer.from(input),options);
  let disk;
  try{
    assert.ok(selected.apply(command).changed);
    assert.deepEqual(record(selected),snapshots[1][1]);
    const file='selected-'+name;
    write(join(target,file),selected.serialize(),{flag:'wx'});
    disk={file,digest:sha(read(join(target,file))),writer:current.build};
  } finally {selected.close()}
  const reopened=current.open(name,read(join(target,disk.file)),options);
  try{
    assert.deepEqual(record(reopened).sheets,snapshots[1][1].sheets);
    assert.ok(reopened.apply({kind:'sheet.setCell',sheet:command.sheet,cell:'J9',value:37}).changed);
    assert.ok(reopened.undo());
    assert.deepEqual(record(reopened).sheets,snapshots[1][1].sheets);
  } finally {reopened.close()}
  assert.equal(sha(read(join(source,name))),original);
  const lanes=snapshots.map((steps,i)=>{
    const file=(i?'current-':'baseline-')+name+'.json';
    write(join(target,file),JSON.stringify(steps,null,2));
    return {file,hash:sha(read(join(target,file)))};
  });
  assert.equal(lanes[0].hash,lanes[1].hash);
  const n=snapshots[1][1].sheets.reduce((sum,s)=>sum+s.formulas.length,0);
  console.log(name,n,lanes[0].hash);
  run.files.push({name,original,command,lanes,n,disk});
}
write(join(target,'parity.json'),JSON.stringify(run,null,2));
