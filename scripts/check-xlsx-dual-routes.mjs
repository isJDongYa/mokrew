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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {registerHooks} from 'node:module';
import {zipSync,unzipSync} from 'fflate';
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
if (!process.argv[2]) {
  const results=['source','domain'].map(route=>{
    const run=spawnSync(process.execPath,[fileURLToPath(import.meta.url),route],{encoding:'utf8'});
    assert.equal(run.status,0,run.stderr);
    const rows=run.stdout.trim().split('\n').map(line=>JSON.parse(line));
    assert.equal(rows.length,10);
    assert.ok(rows.every(item=>item.path===route));
    return rows.map(({kind,state,after})=>({kind,state,after}));
  });
  assert.deepEqual(results[0],results[1]);
  console.log('C-031 dual route comparisons',results[0].length);
  process.exit(0);
}
const source=process.argv[2]==='source';
assert.ok(source||process.argv[2]==='domain');
let switched,observed;
globalThis.observeXmlRoute=()=>{switched=true};
const hook=registerHooks({load(url,c,next){
  const ret=next(url,c);
  if(!url.endsWith('/editor/transaction.js'))return ret;
  const text=Buffer.from(ret.source).toString();
  const start=/function stageSourceEdit\([^\n]+\) \{/u;
  assert.match(text,start);
  observed=true;
  return {...ret,source:text.replace(start,m=>m+' globalThis.observeXmlRoute();')};
}});
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
hook.deregister();
assert.ok(observed);
const sheetId='workbook:sheet:1',read=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
function rollback(s,first,bytes) {
  const before=s.state();
  const bad={kind:'sheet.setCell',sheet:sheetId,cell:'XFE1',value:5};
  const batch={kind:'document.batch',commands:[first,bad]};
  for (const operation of [()=>s.prepare(batch),()=>s.apply(batch)]) {
    assert.throws(operation,e=>e.commandIndex===1 && e.cell==='XFE1');
    assert.deepEqual(s.state(),before);
    assert.deepEqual(s.serialize(),bytes);
  }
}
function assertScope(s,change,sourceBytes,output) {
  const old=unzipSync(sourceBytes),current=unzipSync(output);
  const allowed=new Set(change.summary.parts);
  assert.ok(!allowed.has('xl/k2-local.xml'));
  for(const path of new Set([...Object.keys(old),...Object.keys(current)])) {
    if(!allowed.has(path)) assert.deepEqual(current[path],old[path],path);
  }
  assert.deepEqual(s.compile({mode:'incremental'}).report.unplanned,[]);
}
const commands=[
  {kind:'sheet.setCell',sheet:sheetId,cell:'A1',value:9},
  {kind:'sheet.setTypedCell',sheetId,cell:'A1',content:{kind:'number',value:9}},
  {kind:'sheet.insertRows',sheetId,beforeRow:1,count:1},
  {kind:'sheet.insertColumns',sheetId,beforeColumn:1,count:1},
  {kind:'workbook.renameSheet',sheetId,name:'Review'},
  {kind:'sheet.setViewState',sheetId,workbookViewId:0,showGridLines:false},
  {kind:'sheet.setRangeStyle',sheetId,range:'A1',style:{numberFormat:'0.00',...source?{font:{bold:false}}:{}}}
];
for(const [idx,c] of commands.entries()){
  const b=blank();
  b.commit(b.prepare({kind:'sheet.setCell',sheet:sheetId,cell:'A1',...source&&idx<2?
    {value:null,formula:{kind:'normal',text:'SEQUENCE(1)'}}:{value:1}}).token);
  const file='xl/worksheets/sheet1.xml';
  const z=unzipSync(b.serialize());
  const opaque=Buffer.from('<data xmlns="urn:opaque"><![CDATA[Sheet1!A1]]></data>');
  z['xl/k2-local.xml']=opaque;
  let xml=Buffer.from(z[file]).toString();
  if(!source&&idx>=2&&idx<=4)xml=xml.replace(/<selection [^>]+\/>/gu,'');
  if(source&&idx===5)xml=xml.replace(/<sheetViews>[\s\S]*?<\/sheetViews>/u,'');
  if(source&&idx>=2&&idx<=4)xml=xml.replace('</worksheet>','<extLst><ext uri="urn:local"><k:keep xmlns:k="urn:k2">unchanged</k:keep></ext></extLst></worksheet>');
  z[file]=Buffer.from(xml);
  const bytes=Buffer.from(zipSync(z));
  const s=open('case.xlsx',bytes);
  assert.equal(read(s,'A1').value,1);
  rollback(s,c,bytes);
  switched=false;
  const change=s.apply(c);
  const path=switched?'source':'domain';
  const address=idx===2?'A2':idx===3?'B1':'A1';
  function describe(b){
    const a=read(b,address),sh=b.ast().worksheets.get(sheetId);
    return {cell:a.value,formatted:a.formattedValue,name:b.ast().workbook.sheets[0].name,grid:sh.views[0]?.showGridLines??true};
  }
  assert.ok(change.changed&&change.summary.nodeCount>0&&change.summary.partCount>0);
  const state=describe(s);
  assert.ok(s.undo());assert.deepEqual(s.serialize(),bytes);
  assert.ok(s.redo());
  const output=s.serialize();
  assert.deepEqual(Buffer.from(unzipSync(output)['xl/k2-local.xml']),opaque);
  assertScope(s,change,bytes,output);
  if (xml.includes('urn:k2')) assert.match(Buffer.from(unzipSync(output)[file]).toString(),/urn:k2[^>]*>unchanged</u);
  const copy=open('saved.xlsx',output);
  const after=describe(copy);
  copy.close();
  s.close();
  b.close();
  console.log(JSON.stringify({kind:c.kind,path,state,after,parts:change.summary.parts}));
  assert.deepEqual(after,state);
  assert.equal(path,source?'source':'domain',c.kind);
}

// A flat grid has two real sort implementations. Use identical worksheet
// bytes and select the loader explicitly, including in service replays.
{
  const z=unzipSync(blank().serialize());
  const rows=Array.from({length:3600},(_,i)=>'<row r="'+(i+1)+'"><c r="A'+(i+1)+'"><v>'+(3600-i)+'</v></c></row>').join('');
  z['xl/worksheets/sheet1.xml']=Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+rows+'</sheetData></worksheet>');
  const opaque=Buffer.from('<keep xmlns="urn:k2">Sheet1!A3</keep>');
  z['xl/k2-local.xml']=opaque;
  const bytes=Buffer.from(zipSync(z,{level:1}));
  const s=open('sort.xlsx',bytes,{paged:!source});
  assert.equal(!!s.ast().worksheets.get(sheetId).pages,!source);
  const command={kind:'sheet.sortRange',sheetId,range:'A1:A3600',keys:[{column:1,order:'ascending'}]};
  const describe=b=>b.ast().worksheets.get(sheetId).cells.map(c=>c.content.value);
  rollback(s,command,bytes);
  switched=false;
  const change=s.apply(command);
  const path=switched?'source':'domain';
  assert.equal(path,source?'source':'domain');
  const expected=Array.from({length:3600},(_,i)=>i+1);
  assert.deepEqual(describe(s),expected);
  assert.ok(change.changed&&change.summary.partCount);
  assert.ok(s.undo());
  assert.deepEqual(s.serialize(),bytes);
  assert.ok(s.redo());
  const out=s.serialize(),copy=open('sorted.xlsx',out,{paged:source});
  assertScope(s,change,bytes,out);
  assert.deepEqual(Buffer.from(unzipSync(out)['xl/k2-local.xml']),opaque);
  assert.deepEqual(describe(copy),expected);
  const describeResult=b=>[read(b,'A1').value,read(b,'A1800').value,read(b,'A3600').value];
  console.log(JSON.stringify({kind:command.kind,path,state:describeResult(s),after:describeResult(copy),parts:change.summary.parts}));
  s.close();copy.close();
}

// A 3D reference requires the source route. A fixed union stays in the
// domain model. After moving Center out of the interval both sums are 60.
{
  const seed=blank();
  const setup=command=>seed.commit(seed.prepare(command).token);
  for(const name of ['East','Center','West'])setup({kind:'workbook.addSheet',name});
  for(const i of [2,3,4])setup({kind:'sheet.setCell',sheet:'workbook:sheet:'+i,cell:'A1',value:10*i});
  const text=source?'SUM(East:West!A1)':'SUM(East!A1,West!A1)';
  setup({kind:'sheet.setCell',sheet:sheetId,cell:'A1',value:null,formula:{kind:'normal',text}});
  const parts=unzipSync(seed.serialize());
  seed.close();
  parts['xl/k2-local.xml']=Buffer.from('<keep xmlns="urn:k2">Center!A1</keep>');
  const bytes=Buffer.from(zipSync(parts));
  const s=open('move.xlsx',bytes);
  const command={kind:'workbook.moveSheet',sheetId:'workbook:sheet:3',position:3};
  const describe=session=>{
    const cell=read(session,'A1');
    assert.equal(cell.formula.text,text);
    return {value:cell.value,sheets:session.ast().workbook.sheets.map(tab=>[tab.id,tab.name,tab.position])};
  };
  const before=describe(s);
  assert.equal(before.value,source?90:60);
  rollback(s,command,bytes);
  switched=false;
  const change=s.apply(command);
  const path=switched?'source':'domain';
  assert.equal(path,source?'source':'domain');
  assert.ok(change.changed&&change.summary.partCount);
  const state=describe(s);
  assert.equal(state.value,60);
  assert.deepEqual(state.sheets,[0,1,3,2].map((i,position)=>[...before.sheets[i].slice(0,2),position]));
  assert.ok(s.undo());
  assert.deepEqual(s.serialize(),bytes);
  assert.deepEqual(describe(s),before);
  assert.ok(s.redo());
  const output=s.serialize();
  assertScope(s,change,bytes,output);
  const copy=open('moved.xlsx',output);
  const after=describe(copy);
  assert.deepEqual(after,state);
  console.log(JSON.stringify({kind:command.kind,path,state,after,parts:change.summary.parts}));
  copy.close();s.close();
}

// Date system changes rebind source serials. A code name alone stays in
// the domain AST. Reach the same properties and calculated date both ways.
{
  const seed=blank();
  seed.apply({kind:'workbook.setProperties',...(source?{codeName:'DateBook'}:{dateSystem:'1904'})});
  seed.apply({kind:'sheet.setCell',sheet:sheetId,cell:'A1',value:null,formula:{kind:'normal',text:'DATE(2024,2,29)'}});
  const parts=unzipSync(seed.serialize());
  seed.close();
  parts['xl/k2-local.xml']=Buffer.from('<keep xmlns="urn:k2">1900</keep>');
  const bytes=Buffer.from(zipSync(parts));
  const s=open('calendar.xlsx',bytes);
  const command={kind:'workbook.setProperties',commandVersion:1,...(source
    ?{dateSystem:'1904',argumentProfile:'dateSystem=1904'}
    :{codeName:'DateBook',argumentProfile:'codeName=string'})};
  const describe=book=>[book.ast().workbook.properties.codeName,book.ast().workbook.properties.dateSystem,read(book,'A1').value];
  const before=describe(s);
  assert.equal(before[2],source?45351:43889);
  rollback(s,command,bytes);
  switched=false;
  const change=s.apply(command);
  const path=switched?'source':'domain';
  assert.equal(path,source?'source':'domain');
  const state=describe(s);
  assert.deepEqual(state,['DateBook','1904',43889]);
  assert.ok(s.undo());
  assert.deepEqual(s.serialize(),bytes);
  assert.deepEqual(describe(s),before);
  assert.ok(s.redo());
  const output=s.serialize();
  assertScope(s,change,bytes,output);
  const copy=open('calendar.xlsx',output),after=describe(copy);
  assert.deepEqual(after,state);
  console.log(JSON.stringify({kind:command.kind,path,state,after,parts:change.summary.parts}));
  copy.close();s.close();
}
