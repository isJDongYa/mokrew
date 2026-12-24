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
import { packageFile } from './document-check.mjs';
// Run at the root of a built checkout. No desktop or external connection is needed.
import assert from 'node:assert/strict';
import {writeFileSync,existsSync,mkdirSync} from 'node:fs';
import {vectors,consistent,cases} from './xlsx-third-round-cases.mjs';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
import {createHash} from 'node:crypto';
const root=process.cwd();
const req=createRequire(join(root,'package.json'));
const {zipSync,unzipSync}=req('fflate');
const toolsPath=packageFile('');
const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));

const sid='workbook:sheet:1';
const set=(cell,value,sheet=sid)=>({kind:'sheet.setCell',cell,value,sheet});
const formula=(cell,text,sheet=sid)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const run=(s,...commands)=>s.apply({kind:'document.batch',commands});
const read=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const cell=(s,cell,sheetId=sid)=>read(s,{scope:'cell',cell,sheetId}).cell;
const val=(b,address,sheet)=>cell(b,address,sheet).value;
const grid=(s,row=1,count=4,column=1,width=5,sheet=sid)=>s.readWorkbookView({view:'grid',sheet,rowStart:row,rowCount:count,columnStart:column,columnCount:width}).rows.flatMap(r=>r.cells);
const bytes=(s,mode='incremental')=>s.compile({mode}).bytes;
const reopen=(s,options)=>open('roundtrip.xlsx',s.serialize(),options);

const options={preview:false,clock:{now:()=>new Date(2026,11,13,12)},random:()=>.5,formulaEnvironment:{locale:'zh-CN',documentPath:'check.xlsx'}};
const output=resolve(process.argv[2]??'dist/test-results/xlsx-round-three');
mkdirSync(output,{recursive:true});
const write=(name,data)=>writeFileSync(join(output,name),typeof data==='string'||Buffer.isBuffer(data)?data:JSON.stringify(data,null,2)+'\n');
const saveJson=(s,keys)=>keys.map(address=>{
  const c=cell(s,address);
  return {address,kind:c.valueKind,value:c.value??null,formula:c.formula?.text,issue:c.calculationIssue?.code};
});
function seed(){
 const book=blank('check.xlsx',options);
 const cmds=[set('A1',1),formula('E2','SEQUENCE(2,1,1)'),formula('K2','1+2'),set('M2',true),set('M3','ABC'),
  {kind:'sheet.setRange',sheet:sid,startCell:'B2',values:[['No','Price'],[1,5],[2,7],[3,8],[4,9]]},
  {kind:'sheet.setRange',sheet:sid,startCell:'G2',values:[[1,1,1],[2,2,3],[3,2,1],[4,3,3],[5,5,1],[6,7,3]]}];
 run(book,...cmds);
 return book;
}

const Q=process.argv[3]??process.env.Q;
{
 const b=open('pivot.xlsx',readFileSync(join(Q,'xlsx-117-shared-harbor-pivot.xlsx')),options);
 const sheets=['workbook:sheet:2','workbook:sheet:3'];
 const source=b.ast().workbook.advancedData.pivotCacheDefinitions[0];
 const original=source.records.rows;
 const pivotId=read(b,{scope:'objects',sheetId:sheets[0]}).items.find(o=>o.kind==='pivot').id;
 const refresh=sourceRange=>({kind:'sheet.refreshPivotCache',sheetId:sheets[0],pivotId,sourceRange});
 function verify(s,rows){
  const cache=s.ast().workbook.advancedData.pivotCacheDefinitions[0];
  assert.equal(cache.source.reference,'A1:E'+(rows.length+1));
  assert.equal(cache.records.rows.length,rows.length);
  const total=rows.reduce((v,r)=>v+r[3],0);
  for(const [index,sheet] of sheets.entries()){
   const groups=new Map();
   for(const row of rows){
    const label=row[index*2];
    groups.set(label,(groups.get(label)??0)+row[3]);
   }
   for(let i=0;i<groups.size;i++)
    assert.equal(val(s,'B'+(4+i),sheet),groups.get(val(s,'A'+(4+i),sheet)));
   assert.equal(val(s,'B'+(4+groups.size),sheet),total);
   assert.equal(val(s,'A12',sheet),'Retain this unrelated report note');
  }
 }
 const added=['West','Gate 7','Dusk',17,46102];
 verify(b,original);
 b.apply(formula('Z1','GETPIVOTDATA("Amount",A3)',sheets[0]));
 assert.equal(val(b,'Z1',sheets[0]),210);
 run(b,{kind:'sheet.setRange',sheet:sid,startCell:'A8',values:[added]},refresh('A1:E8'));
 const extended=original.concat([added]);
 verify(b,extended);
 assert.equal(val(b,'Z1',sheets[0]),227);
 for(const mode of ['incremental','full']){
  const raw=bytes(b,mode),t=open('pivot.xlsx',raw,options);verify(t,extended);t.close();
  write('pivot-plus-'+mode+'.xlsx',raw);
 }
 const before=b.state(),snapshot=b.ast();
 assert.throws(()=>b.apply(refresh('A1:D8')));
 assert.throws(()=>run(b,set('A1','Wrong'),refresh('A1:E8')));
 assert.equal(b.ast(),snapshot);assert.deepEqual(b.state(),before);
 run(b,{kind:'sheet.setRange',sheet:sid,startCell:'A8',values:[[null,null,null,null,null]]},refresh('A1:E6'));
 verify(b,original.slice(0,5));
 assert.equal(val(b,'Z1',sheets[0]),150);
 b.undo();verify(b,extended);b.redo();verify(b,original.slice(0,5));
 for(const mode of ['incremental','full']){
  const raw=bytes(b,mode),t=open('pivot.xlsx',raw,options);
  verify(t,original.slice(0,5));t.close();
  write('pivot-minus-'+mode+'.xlsx',raw);
  for(const [path,data] of Object.entries(unzipSync(raw)))
    if(/pivotCache/iu.test(path)) assert.equal(Buffer.from(data).includes('West'),false);
 }
 b.close();console.log('2 reports × 1 shared cache, independent totals, expand, contract, rollback, undo, redo and reopen OK');
}
{
 const parts=unzipSync(readFileSync(join(Q,'xlsx-67-soundings-extension-register.xlsx')));
 const keys=[['Height','d','17.25'],['Active','b','1'],['Fault','e','#N/A'],['Internal','s','private'],['_Hidden','s','unavailable'],['1','s','number-name']];
 for(const [part,end,items] of [
   ['structures','</s></rvStructures>',keys.map(([n,t])=>'<k n="'+n+'" t="'+t+'"/>')],
   ['values','</rv></rvData>',keys.map(([,,v])=>'<v>'+v+'</v>')],
   ['flags','</keyFlags>',keys.map(([n])=>'<key name="'+n+'"><flag name="ShowInDotNotation" value="1"/>'+
     (n==='Internal'?'<flag name="ExcludeFromFile" value="1"/>':'')+'</key>')],
 ]){
  const path='xl/richData/source-'+part+'.xml';
  const xml=Buffer.from(parts[path]).toString();
  assert.ok(xml.includes(end));
  parts[path]=Buffer.from(xml.replace(end,items.join('')+end));
 }
 // Deliberately reuse local names from SpreadsheetML in an opaque namespace.
 const sheet='xl/worksheets/sheet1.xml';
 const extension='<x:extLst><x:ext uri="{89ABA958-1FCB-4452-88C5-2BA5F04D302B}">'+
  '<k:c xmlns:k="urn:mokrew:third:opaque" r="T1"><k:f t="array" ref="T1:U2">A1+2</k:f><k:v>sealed</k:v></k:c></x:ext></x:extLst>';
 parts[sheet]=Buffer.from(Buffer.from(parts[sheet]).toString().replace('</x:worksheet>',extension+'</x:worksheet>'));
 const raw=Buffer.from(zipSync(parts));
 write('rich-source.xlsx',raw);
 const b=open('rich.xlsx',raw,options);
 const tests=[['"Height"',17.25],['"ACTIVE"',true],['"Fault"','#N/A'],['"Internal"','#FIELD!'],['"_Hidden"','#FIELD!'],
  ['"1"','number-name'],['1','number-name'],['"Missing"','#FIELD!']];
 run(b,...tests.map(([name],i)=>formula('T'+(i+1),'FIELDVALUE(D2,'+name+')')));
 for(const mode of ['incremental','full']){
   const saved=bytes(b,mode);
   write('rich-'+mode+'.xlsx',saved);
   const t=open('rich.xlsx',saved,options);t.apply({kind:'workbook.recalculate'});
   for(const [i,[name,expected]] of tests.entries()){
    assert.equal(val(t,'T'+(i+1)),expected,name);
    assert.equal(val(b,'T'+(i+1)),expected,name);
   }
   t.close();
 }
 b.close();console.log('FIELDVALUE local numeric, text, boolean, error, hidden, excluded, missing and numeric key OK');
}
