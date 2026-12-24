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
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { open, sheet, set as put, sha as hash } from './xlsx-function-roundtrip.mjs';
import { buildId, documentCheck } from './document-check.mjs';

const {fixtures:dir,output:out}=documentCheck('xlsx','shared-references');
const name='arch07-X417-73b932fb.xlsx';
const original=readFileSync(join(dir,name)),part='xl/worksheets/sheet1.xml';
const control=open(name,original);
const ref="'Data'!$B$5:$B$7";
const commands=[
  ...[['A4','Place'],['B4','Quantity'],['A5','East'],['A6','West'],['A7','Central'],['B5',6],['B6',8],['B7',11]].map(([c,v])=>put(c,v)),
  {...put('C1',null),formula:{kind:'normal',text:'SUM(B5:B7)'}},
  {kind:'sheet.addTable',sheetId:sheet,name:'Facts',range:'A4:B7',columns:[{name:'Place'},{name:'Quantity'}]},
  {kind:'sheet.setDataValidation',sheetId:sheet,source:'base',type:'custom',ranges:['D5:D7'],formula1:'COUNT('+ref+')>0'},
  {kind:'sheet.setConditionalFormattingRule',sheetId:sheet,ranges:['F5:F7'],type:'expression',priority:1,formulas:['ROWS('+ref+')>0'],format:{fill:'#fff29a'}},
  {kind:'sheet.addChart',sheetId:sheet,name:'Quantity',title:'Quantity',chartType:'bar',categoriesFormula:"'Data'!$A$5:$A$7",valuesFormula:ref,seriesName:'Quantity',legend:true,anchor:{kind:'oneCell',from:{row:3,column:13},width:300,height:180}},
];
for(const command of commands)control.apply(command);
const bytes=control.serialize();
control.close();
const query=(s,scope,q={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...q}}).xlsx;
const insert={kind:'sheet.insertRows',sheetId:sheet,beforeRow:5,count:1};
const s=open(name,bytes);
const state=s=>query(s,'references',{limit:100}).items.filter(i=>['format','validation','table','chart-series','table-range'].includes(i.kind)).map(i=>[i.kind,i.address]);
const facts={build:buildId(),name,original:hash(original),steps:[],copies:[]};
const check=(s,row)=>{
  const ref=letter=>"'Data'!$"+letter+'$'+row+':$'+letter+'$'+(row+2);
  const range=letter=>letter+row+':'+letter+(row+2);
  const hosts=Object.fromEntries(state(s));
  assert.deepEqual(hosts.validation,{ranges:[range('D')],formula1:'COUNT('+ref('B')+')>0'});
  assert.deepEqual(hosts.format,{ranges:[range('F')],formulas:['ROWS('+ref('B')+')>0']});
  assert.deepEqual(hosts.table,{reference:'A4:B'+(row+2),filter:'A4:B'+(row+2)});
  assert.deepEqual(hosts['chart-series'],{categoryFormula:ref('A'),valueFormula:ref('B')});
  const current=(cell)=>query(s,'cell',{sheetId:sheet,cell}).cell;
  const c=current('C1');
  assert.equal(c.formula.text,'SUM('+range('B')+')');
  assert.equal(c.value,25);assert.equal(current('A1').value,417);
  assert.equal(current('B'+row).value,6);
  assert.equal(current('B'+(row+2)).value,11);
  assert.equal(current('B'+(row-1)).value,row===5?'Quantity':null);
  return {hosts,cached:c.value,formula:c.formula.text,revision:s.state().revision};
};
function persist(file,bytes){
  writeFileSync(join(out,file),bytes);
  const raw=readFileSync(join(out,file));
  return {file,digest:hash(raw)};
}
facts.source=persist('before.xlsx',bytes);
facts.steps.push(check(s,5));
const change=s.apply(insert);
assert.ok(change.changed);
facts.parts=change.changedParts;
facts.steps.push(check(s,6));
assert.equal(s.state().revision,1);
assert.ok(s.undo());facts.steps.push(check(s,5));
assert.ok(s.redo());facts.steps.push(check(s,6));
for(const mode of ['incremental','full']){
  const {bytes,report}=s.compile({mode});
  if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
  else assert.ok(report.unplanned.every(part=>part==='xl/theme/theme1.xml'));
  const info=persist(mode+'.xlsx',bytes);
  const again=open(info.file,readFileSync(join(out,info.file)));
  const cold=check(again,6);
  again.apply(put('B6',7));
  assert.equal(query(again,'cell',{sheetId:sheet,cell:'C1'}).cell.value,26);
  assert.ok(again.undo());check(again,6);
  facts.copies.push({...info,cold,changed:report.changed});
  again.close();
}
s.close();
// A nested fallback in B6 cannot be moved safely by the row command.
// A valid first command in the same transaction must not leak out on failure.
const parts=unzipSync(bytes);
const xml=strFromU8(parts[part]);
const nested=xml.replace(/<c\b[^>]* r="B6"[^>]*>.*?<\/c>/su,v=>
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:main="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><mc:Choice Requires="main">'+v+
  '</mc:Choice><mc:Fallback>'+v.replace('>8<','>98<')+'</mc:Fallback></mc:AlternateContent>');
assert.notEqual(xml,nested);
parts[part]=strToU8(nested);
const blocked=zipSync(parts,{mtime:new Date(2025,0,1)});
facts.negative=persist('negative.xlsx',blocked);
const b=open(name,blocked);
const before=check(b,5);
for(const cmd of [insert,{kind:'document.batch',commands:[put('A1',999),insert]}]){
  const initial=b.state(),root=b.ast();
  assert.throws(()=>b.apply(cmd),err=>{
    facts.steps.push({command:cmd.kind,error:err.code,part:err.path,cells:err.coordinates});
    return err.code==='XLSX_NESTED_GRID_BRANCH' && err.path===part &&
      err.coordinates?.length===1 && err.coordinates[0]==='B6';
  });
  assert.equal(root,b.ast());assert.deepEqual(b.state(),initial);
  assert.deepEqual(check(b,5),before);
  assert.equal(hash(b.serialize()),hash(blocked));assert.equal(b.undo(),false);
}
b.close();
writeFileSync(join(out,'hosts.json'),JSON.stringify(facts,null,2)+'\n');
console.log(facts.parts,facts.steps.slice(-2));

assert.equal(hash(readFileSync(join(dir,name))),facts.original);
