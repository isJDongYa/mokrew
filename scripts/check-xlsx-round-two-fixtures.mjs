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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync, readdirSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
import {createHash} from 'node:crypto';
const root=process.cwd();
const req=createRequire(join(root,'package.json'));
const {zipSync,unzipSync}=req('fflate');
const toolsPath=packageFile('');
import {registerHooks} from 'node:module';
// This process can deliberately omit a changed worksheet from the compiler's
// declared plan. No compiled file on disk or product option is modified.
let faultInjected=false;
const hook=registerHooks({load(url,context,next){
  const data=next(url,context);
  if(!url.endsWith('/engine/xlsxRuntime/session.js'))return data;
  const src=Buffer.from(data.source).toString();
  const target=/report\s*=\s*xlsxCompileReport\(originalEntries,/u;
  if(!target.test(src))throw new Error('Missing compiler inspection site');
  faultInjected=true;
  return {...data,source:src.replace(target,'if(globalThis.omitXlsxPlan) planned.delete("xl/worksheets/sheet1.xml"); $&')};
}});
const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
hook.deregister();
const q=process.argv[2]??process.env.Q;
if(!q)throw new Error('Supply the local XLSX fixture directory');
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
const sample=(prefix,options)=>{let file=readdirSync(q).find(n=>n.startsWith('xlsx-'+prefix+'-')&&n.endsWith('.xlsx')); return open(file,readFileSync(join(q,file)),options)};
const makeGrid=(N=3400,row=(i)=>'<row r="'+i+'"><c r="A'+i+'"><v>'+i+'</v></c></row>')=>{
 const z=unzipSync(blank().serialize());
 const body=Array.from({length:N},(_,i)=>row(i+1)).join('');
 z['xl/worksheets/sheet1.xml']=Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+body+'</sheetData></worksheet>');
 return Buffer.from(zipSync(z,{level:1}));
};


test('K2-041 dates and display after transfer between epochs, export and two saves',()=>{
  const local=(name,opt)=>open(name+'.xlsx',readFileSync(join(q,'xlsx-'+name+'.xlsx')),opt);
const source=local('104-worksheet-copy-source'),target=local('104-worksheet-copy-target'),tx=source.readWorkbookView({view:'sheet-copy-package',sheet:sid});target.apply({kind:'workbook.importWorksheet',transfer:tx});
  const imported='workbook:sheet:3';
  for(const [book,id,system,raw,dates,leap] of [
    [source,sid,'1900',46023,['1900-02-28','1900-02-29','1900-03-01'],45351],
    [target,imported,'1904',44561,['1904-02-29','1904-03-01','1904-03-02'],43889]]){
    run(book,...[59,60,61,-1,1.5].map((v,i)=>set('L'+(i+1),v,id)),
      ...['L1:L4','L5','L6:L7'].map((range,i)=>({kind:'sheet.setRangeStyle',sheetId:id,range,style:{numberFormat:i===1?'[h]:mm':'yyyy-mm-dd'}})),
      formula('L6','DATE(2024,2,29)',id),formula('L7','DATE(2023,12,31)',id));
    for(const b of [book,reopen(reopen(book))]){
      assert.equal(b.ast().workbook.properties.dateSystem,system);
      assert.equal(val(b,'E4',id),raw);
      assert.equal(cell(b,'E4',id).formattedValue,'2026-01-01');
      assert.equal(b.exportDelimited({sheetId:id,range:'E4',formatted:true}).bytes.toString(),'"2026-01-01"\r\n');
      const series=[1,2,3,4,5,6,7].map(i=>cell(b,'L'+i,id));
      assert.deepEqual(series.map(c=>c.value),[59,60,61,-1,1.5,leap,leap-60]);
      // P4 §15.3.4 allows negative serials in the 1904 system. The
      // stored value stays -1 in both books, only the display changes.
      const text=[...dates,system==='1904'?'1903-12-31':'-1','36:00','2024-02-29','2023-12-31'];
      assert.deepEqual(series.map(c=>c.formattedValue),text);
      assert.equal(b.exportDelimited({sheetId:id,range:'L1:L7',formatted:true}).bytes.toString(),text.map(t=>'"'+t+'"\r\n').join(''));
    }
  }
});

test('K2-042 rename, insert, cross-sheet cut and sheet deletion preserve reference owners',()=>{
  const s=sample('112'),[source,target,report]=s.ast().workbook.sheets.map(x=>x.id);
const ops=[
{kind:'workbook.renameSheet',sheetId:source,name:'Meter 2026'},
{kind:'sheet.insertColumns',sheetId:source,beforeColumn:1,count:1},
{kind:'sheet.moveRange',sourceSheetId:source,destinationSheetId:target,range:'B3:B4',destinationCell:'D8'},
{kind:'workbook.deleteSheet',sheetId:target}];
  const refs=["'Meter 2026'!$A$3","'Meter 2026'!$B$3","'Reserve line'!$D$8","#REF!"];
  const check=(b,i)=>{
    const w=b.readWorkbookView({view:'workbench'}).workbook.sheets.find(x=>x.id===report);
    const absolute=refs[i],relative=absolute.replaceAll('$','');
    const name=b.ast().workbook.definedNames.find(n=>n.name==='ReadingPoints');
    assert.equal(cell(b,'A2',report).formula.text,absolute);
    assert.equal(val(b,'A2',report),i===3?'#REF!':20);
    assert.equal(val(b,'C2',report),i===3?'#REF!':150);
    assert.equal(w.dataValidations[0].formula1,absolute+'>15');
    assert.deepEqual(w.conditionalFormattingRules[0].formulas,[absolute+'>15']);
    assert.equal(b.ast().worksheets.get(report).hyperlinks[0].location,relative);
    assert.equal(w.sparklines[0].dataFormula,relative+[':A4',':B4',':D9',''][i]);
    assert.equal(cell(b,i===0?'C3':'D3',source).formula.text,['A3+$B$2','B3+$C$2',"'Reserve line'!D8+$C$2",'#REF!+$C$2'][i]);
    assert.ok(name.formula.includes(["'Meter 2026'!$A$2","'Meter 2026'!$B$2","'Reserve line'!$D$8",'#REF!'][i]));
    if(i<3)assert.deepEqual(w.drawings[0].chart.plots[0].series[0].values,[10,20,30,40,50]);
  };
  for(const [i,op] of ops.entries()){
    assert.ok(s.apply(op).changed);
    check(s,i);check(reopen(s),i);
  }
  for(let i=2;i>=0;i--){assert.ok(s.undo());check(s,i)}
  for(let i=1;i<=3;i++){assert.ok(s.redo());check(s,i)}
});

test('K2-043 legacy and shared groups coexist with retracted and blocked spills across sheets',()=>{
  const s=sample('109'),id='workbook:sheet:2';
  const edit=(groupKind,master,expression,range)=>({kind:'sheet.editFormulaGroup',sheetId:id,groupKind,master,expression,range});
  run(s,edit('shared','D3','$A3*$B$2+D$2','D3:E5'),edit('array','H3','TRANSPOSE(A8:C9)','H3:I5'));
  run(s,set('K1',4),formula('L1','SEQUENCE(K1)'),{kind:'workbook.upsertDefinedName',name:'SpilledData',formula:"'Field report'!$L$1#"},
    {kind:'workbook.upsertDefinedName',name:'NestedSpill',formula:'SpilledData'},formula('M1','SUM(NestedSpill)',id));
  assert.equal(val(s,'M1',id),10);
  s.apply(set('K1',2));assert.equal(val(s,'L4'),null);
  s.apply(set('L4',88));s.apply(set('K1',4));assert.equal(val(s,'L1'),'#SPILL!');
  assert.equal(val(s,'L4'),88);
  s.apply(set('K1',2));s.apply(set('L4',null));
  s.apply(edit('array','H3','TRANSPOSE(A8:B9)','H3:I4'));
  const pin=s.state();
  assert.throws(()=>s.readWorkbookView({view:'sheet-copy-package',sheet:sid}),/元数据|跨文件|依赖/u);
  assert.deepEqual(s.state(),pin);
  for(const b of [s,reopen(reopen(s))]){
    assert.equal(val(b,'I5',id),null);assert.equal(val(b,'E5',id),38);
    assert.equal(val(b,'M1',id),3);
    assert.equal(val(b,'L2'),2);assert.equal(val(b,'L3'),null);assert.equal(val(b,'L4'),null);
    assert.equal(b.readWorkbookView({view:'formula-group',sheet:id,cell:'E5'}).master,'D3');
    assert.equal(b.readWorkbookView({view:'formula-group',sheet:id,cell:'I4'}).master,'H3');
  }
});

test('K2-044 incremental graph agrees with fresh whole-book calculation after each input change',()=>{
  const b=blank(), def=(local,formula)=>({kind:'workbook.upsertDefinedName',name:'MeterRate',formula,...local?{scopeSheetId:sid}:{}}),mode={kind:'sheet.setAutoFilterColumn',sheetId:sid,reference:'A1:A3',columnId:0,criteria:{kind:'values',values:['7']}};
run(b,set('A1','Readings'),set('A2',7),set('A3',11),set('B1','A2'),set('B2',0),def(false,'3'),
formula('D1','INDIRECT(B1)'),formula('D2','OFFSET(A2,B2,0)'),formula('D3','SUBTOTAL(109,A2:A3)'),formula('D4','MeterRate'),formula('D5','D1+D2+D3+D4'),formula('E1','D5+1'),formula('F1','100+1'));
const ops=[set('B1','A3'),set('B2',1),mode,def(true,'13'),{kind:'workbook.deleteDefinedName',name:'MeterRate',scopeSheetId:sid},formula('D1','E1+1'),formula('D1','INDIRECT(B1)'),{...mode,criteria:null},set('A3',14)];
const result=s=>['D1','D2','D3','D4','D5','E1','F1'].map(a=>val(s,a));
  const expected=[39,43,32,42,32,'#NUM!',32,43,52];
  for(const [i,op] of ops.entries()){
    const change=b.apply(op);
    const full=reopen(b);full.apply({kind:'workbook.recalculate'});
    assert.deepEqual(result(b),result(full));
    assert.equal(val(b,'D5'),expected[i]);
    const deps=read(b,{scope:'precedents',sheetId:sid,cell:'D5'}).items;
    assert.deepEqual(deps.map(x=>[x.left,x.top]),[[4,1],[4,2],[4,3],[4,4]]);
    if(i===0||i===1||i===8)assert.ok(change.calculations[0].evaluatedFormulas<7);
    assert.equal(val(b,'F1'),101);
  }
});

test('K2-046 pivot source, fields, filter, cancelled refresh and shared snapshots are atomic',()=>{
  const s=sample('117',{preview:false}),ids=['workbook:sheet:2','workbook:sheet:3'];
  function reports(b,status){
    return ids.map(sheetId=>{
      const id=read(b,{scope:'objects',sheetId}).items.find(o=>o.kind==='pivot').id;
      const item=read(b,{scope:'object',sheetId,query:id});
      assert.equal(item.freshness,status);
      assert.equal(item.cacheId,1);assert.equal(item.total,2);
      return item;
    });
  }
  const pivotId=reports(s,'current')[0].id, args={sheetId:ids[0],pivotId},pin=s.state();
  assert.throws(()=>s.apply({kind:'sheet.deleteRows',sheetId:sid,startRow:1,count:1}),{code:'XLSX_BOUND_OBJECT'});
  assert.deepEqual(s.state(),pin);
  s.apply({kind:'sheet.insertRows',sheetId:sid,beforeRow:3,count:1});
  assert.equal(s.ast().workbook.advancedData.pivotCacheDefinitions[0].source.reference,'A1:E8');
  reports(s,'stale');
  assert.ok(s.undo());
  reports(s,'current');
  s.apply({kind:'sheet.filterPivotField',...args,filters:[{field:0,items:[0]}]});
  reports(s,'current');
  s.undo();
  s.apply({kind:'sheet.revisePivotFields',...args,rowField:1,columnField:2,valueField:3,subtotal:'average'});
  reports(s,'current');
  s.apply(set('D2',70));
  const stale=reports(s,'stale'),at=s.state(),refresh={kind:'sheet.refreshPivotCache',...args};
  const candidate=s.prepare(refresh);
  assert.ok(s.cancel(candidate.token));
  assert.throws(()=>s.commit(candidate.token));assert.deepEqual(s.state(),at);
  assert.deepEqual(reports(s,'stale'),stale);
  reports(reopen(s,{preview:false}),'stale');
  s.apply(refresh);reports(s,'current');
  s.undo();reports(s,'stale');s.redo();reports(reopen(s,{preview:false}),'current');
});

test('K2-051 opaque extension with CDATA, local attributes and relationship survives repeated saves',()=>{
  const src=blank();run(src,set('A1',1),set('B3',2));const w='xl/worksheets/sheet1.xml',z=unzipSync(src.serialize());let xml=Buffer.from(z[w]).toString();const prefix=xml.includes('<x:worksheet')?'x:':'';
const special='<'+prefix+'extLst><'+prefix+'ext uri="{7EBC8000-2026-0000-0000-000000000012}"><local:note local:label="Sheet1!A1"><![CDATA[Sheet1!A1 & <A>]]></local:note></'+prefix+'ext></'+prefix+'extLst>';
xml=xml.replace('<'+prefix+'worksheet ','<'+prefix+'worksheet xmlns:local="urn:mokrew:unchanged" local:pre="before" ').replace('</'+prefix+'worksheet>',special+'</'+prefix+'worksheet>').replace('r="A1"','r="A1" local:cell="original"');
z[w]=Buffer.from(xml);
  const rels='xl/worksheets/_rels/sheet1.xml.rels';
  const relation='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rLocal" Target="../local-material.xml" Type="urn:mokrew:extension"/></Relationships>';
  z[rels]=Buffer.from(relation);z['xl/local-material.xml']=Buffer.from('<extra xmlns="urn:mokrew:unchanged"><![CDATA[Sheet1!A1]]></extra>');const b=open('unknown.xlsx',Buffer.from(zipSync(z)));
  let s=b;
  for(const op of [set('A1',7),set('B3',9),{kind:'workbook.renameSheet',sheetId:sid,name:'Changed'}]){
    s.apply(op);
    const out=s.serialize(),p=unzipSync(out);
    const text=Buffer.from(p[w]).toString();
    assert.ok(text.includes(special));assert.ok(text.includes('local:pre="before"'));
    assert.ok(text.includes('local:cell="original"'));
    for(const path of [rels,'xl/local-material.xml'])assert.deepEqual(Buffer.from(p[path]),Buffer.from(z[path]));
    s=open('repeat.xlsx',out);
    assert.equal(val(s,'A1'),7);
  }
  assert.equal(val(s,'B3'),9);
});

test('K2-055 paged and eager filters, sort, insert, manual edit, history and reopen agree',()=>{
  const data=makeGrid(3600),a=open('a.xlsx',data,{paged:true}),b=open('b.xlsx',data,{paged:false});
  const filter={kind:'sheet.setAutoFilterColumn',sheetId:sid,reference:'A1:A3600',columnId:0};
  const ops=[{...filter,criteria:{kind:'values',values:['2','3']}},set('A3',77),{...filter,criteria:null},
    {kind:'sheet.insertRows',sheetId:sid,beforeRow:2,count:1},
    {kind:'sheet.sortRange',sheetId:sid,range:'A3:A3601',keys:[{column:1,order:'ascending'}]},set('A4',888)];
  const rows=book=>{
    const sh=book.ast().worksheets.get(sid);
    return {visible:sh.rows.filter(row=>row.hidden).map(row=>row.index),
      data:sh.cells.map(c=>[c.reference,c.content?.value,c.formula?.text])};
  };
  for(const op of ops){
    a.apply(op);b.apply(op);
    assert.deepEqual(rows(a),rows(b),op.kind);
  }
  for(const op of ['undo','redo','undo']){
    assert.equal(a[op](),b[op]());assert.deepEqual(rows(a),rows(b));
  }
  assert.deepEqual(rows(reopen(a)),rows(reopen(b)));
});

test('K2-062 read costs, leading empty pages, query binding and mutation isolation',async()=>{
  const {readWorkbookAst}=await import(pathToFileURL(join(toolsPath,'growth.documents/dist/xlsx-read.js')));
  const book=open('read.xlsx',makeGrid(20000),{paged:true,preview:false,compile:false});
  book.apply(set('A19800','unique-token'));
  const snapshot=book.state(),history=book.historyInfo();
  const active={id:'first',revision:3,version:'rev',cursor:1,cleanCursor:0};
  const query={scope:'search',query:'unique-token',target:'value',includeCost:true,limit:3};
  const get=(q,source=active)=>readWorkbookAst({xlsx:q},source,async request=>book.readWorkbookView(request));
  const first=(await get(query)).xlsx;
  assert.equal(first.items.length,0);assert.ok(first.nextCursor);
  assert.equal(first.cost.scanned,16384);
  assert.ok(first.cost.payloadBytes>0 && first.cost.truncated);
  const continuation={...query,cursor:first.nextCursor};
  const p=(await get(continuation)).xlsx;
  assert.equal(p.items.length,1);
  assert.equal(p.items[0].reference,'A19800');
  Reflect.set(p.items[0],'value','malicious');
  assert.equal((await get(continuation)).xlsx.items[0].value,'unique-token');
  for(const source of [{...active,id:'second'},{...active,revision:4},{id:'first',path:'other.xlsx',version:'rev'}])
    await assert.rejects(get(continuation,source),{code:'XLSX_STALE_READ'});
  await assert.rejects(get({...continuation,query:'different'}),{code:'XLSX_STALE_READ'});
  assert.deepEqual(book.state(),snapshot);assert.deepEqual(book.historyInfo(),history);
});

test('K2-019 protection, permissions and preflight are pinned to the same revision as execution',()=>{
  const filename='xlsx-53-intake-control-register.xlsm';
  const file=readFileSync(join(q,filename));
  const b=open(filename,file);
  b.apply({kind:'sheet.setProtectedRanges',sheetId:sid,ranges:[{name:'Gauge',ranges:['B5:B6','C7']}]});
  b.apply({kind:'sheet.setProtection',sheetId:sid,protection:{sheet:true,objects:true,scenarios:true}});
  const check=(s,cell)=>read(s,{scope:'availability',sheetId:sid,commandKind:'sheet.setCell',parameters:{cell,value:17}});
  const before=b.state();
  assert.equal(check(b,'A1').code,'XLSX_PROTECTED');
  assert.equal(read(b,{scope:'details',sheetId:sid,cell:'A1'}).protectedCell,true);
  assert.throws(()=>b.apply(set('A1',17)),{code:check(b,'A1').code});
  const plan=check(b,'B5');
  assert.notEqual(plan.status,'protected');
  assert.equal(read(b,{scope:'details',sheetId:sid,cell:'B5'}).protectedCell,false);
  assert.deepEqual(b.state(),before);
  b.apply({...set('B5',17),preconditions:[plan.precondition]});
  assert.throws(()=>b.apply({...set('B5',19),preconditions:[plan.precondition]}),{code:'XLSX_PRECONDITION'});
  const denied=open(filename,file,{authorize:()=>false});
  assert.equal(check(denied,'B5').code,'XLSX_FORBIDDEN');
  assert.throws(()=>denied.apply(set('B5',17)),{code:check(denied,'B5').code});
  for(const paged of [true,false]){
    const s=open('preflight.xlsx',makeGrid(3600),{paged,maxPromotionCells:100});
    const state=s.state(),p=check(s,'A5');
    assert.deepEqual(s.state(),state);
    assert.equal(p.loadMode,paged?'paged':'full');
    assert.equal(p.expansionCells,0);
    s.apply({...set('A5',17),preconditions:[p.precondition]});
    assert.equal(val(s,'A5'),17);
  }
});

test('K2-024 format source and explicit patches are mutually exclusive across replay and reopen',()=>{
  const s=blank();
  const edit={kind:'sheet.setRangeStyle',sheetId:sid};
  run(s,set('A1',12),set('B1',42),{...edit,range:'A1',style:{font:{bold:true}}});
  const bold=(session,address)=>session.ast().worksheets.get(sid).cellPresentations.get(address)?.resolvedStyle?.font?.bold===true;
  const copy={...edit,range:'B1',source:{cell:'A1',range:'A1',sheetId:sid}};
  for(const malformed of [{style:null},{style:{}},{source:{}},{source:{cell:'A1',range:1}},{source:{cell:9}},{source:{cell:'A1',sheetId:null}}]){
    const before=s.ast();
    assert.throws(()=>run(s,set('A1',7),{...copy,...malformed}),{code:'XLSX_INVALID_ARGUMENT',commandIndex:1});
    assert.equal(s.ast(),before);
  }
  assert.equal(bold(s,'A1'),true);
  assert.equal(bold(s,'B1'),false);
  s.apply(copy);
  assert.equal(bold(s,'B1'),true);
  assert.ok(s.undo());
  assert.equal(bold(s,'B1'),false);
  assert.ok(s.redo());
  const saved=reopen(s);
  assert.equal(bold(saved,'B1'),true);
  assert.equal(val(saved,'B1'),42);
  s.apply({...edit,range:'B1',style:null});
  assert.equal(bold(reopen(s),'B1'),false);
});

test('K2-024 local and explicit edits share validation and reject obsolete envelopes before mutation',()=>{
  const s=blank();
  const initial=s.ast();
  assert.throws(()=>s.apply({...set('A1',1),commandVersion:0}),{code:'XLSX_UNSUPPORTED_PROTOCOL'});
  const injected={...set('A1',1),sourceEntries:[]};
  assert.throws(()=>s.apply(injected),{code:'XLSX_OWNERSHIP_CONFLICT',fields:['sourceEntries'],commandIndex:0});
  const denied=blank(undefined,{authorize:()=>false});
  const original=denied.ast();
  for(const action of [injected,{kind:'document.batch',commands:[injected]}]){
    assert.throws(()=>denied.apply(action),{code:'XLSX_FORBIDDEN',commandIndex:0});
    assert.equal(denied.ast(),original);
  }
  assert.equal(s.ast(),initial);
  s.apply(set('A1',1));
  s.apply({...formula('B1','A1*3'),commandVersion:1,requires:['atomicBatches']});
  const before=s.state();
  for(const bad of [{...set('A1',1),formula:{kind:'normal',text:3}},
    {...set('B1',1),preconditions:[{sheetId:sid,cell:'A1',exists:'true'}]},
    {kind:'sheet.setRange',sheet:sid,startCell:'A2',values:[[1,2],[3]]},
    {kind:'sheet.sortRange',range:'A1:B2',sheetId:sid,keys:[{column:1,order:3}]},
    {kind:'sheet.setRangeStyle',range:'A1',sheetId:sid,style:{sourceTree:[]}},
    {kind:'workbook.renameSheet',sheetId:sid,name:78},
    {...set('B1',1),commandVersion:0}, {...set('B1',1),commandVersion:7}]){
    assert.throws(()=>s.apply({kind:'document.batch',commands:[set('A1',4),bad]}));
    assert.deepEqual(s.state(),before);
    assert.throws(()=>s.apply({kind:'document.batch',commandVersion:1,commands:[set('A1',4),bad]}));
    assert.deepEqual(s.state(),before);
  }
  assert.ok(s.undo());assert.ok(s.redo());assert.equal(val(reopen(s),'B1'),3);
});

test('K2-049 a lost dirty part blocks every incremental save path including encryption',()=>{
  assert.ok(faultInjected);
  const b=blank();
  b.apply(set('A1',1));
  const previous=b.save();b.apply(set('A1',2));
  const draft=b.state(),history=b.historyInfo();
  globalThis.omitXlsxPlan=true;
  try{
    for(const act of [()=>b.compile(),()=>b.serialize(),()=>b.save(),()=>b.saveAs('alt.xlsx'),
        ()=>b.serializeEncrypted({password:'local'}),()=>b.saveEncrypted({password:'local'})]){
      assert.throws(act,{code:'XLSX_UNPLANNED_PART'});
      assert.deepEqual(b.state(),draft);assert.deepEqual(b.historyInfo(),history);
    }
  }finally{delete globalThis.omitXlsxPlan}
  assert.equal(val(open('old.xlsx',previous),'A1'),1);
  assert.equal(val(reopen(b),'A1'),2);
});
import {Socket} from 'node:net';
import childProcess from 'node:child_process';
function guardOffline(t) {
  const stop=()=>{throw new Error('Unexpected external effect')};
  const hooks=[t.mock.method(Socket.prototype,'connect',stop),t.mock.method(globalThis,'fetch',stop)];
  for(const name of ['spawn','spawnSync','exec','execSync','execFile','execFileSync','fork'])hooks.push(t.mock.method(childProcess,name,stop));
  return ()=>{for(const hook of hooks)assert.equal(hook.mock.callCount(),0)};
}
test('K2-038 nine provider formulas are passive through copying, recovery replay and output',t=>{
  const checkOffline=guardOffline(t);
  const noExec=['DDE("local","book","cell")','_xlfn.PQSOURCE("local")','_xlfn._xlws.PY("local")','_xlfn.PYTHON_STR(1)','_xlfn.PYTHON_TYPE(1)','_xlfn.PYTHON_TYPENAME(1)','_xlfn.QUERYSTRING("local")','STOCKHISTORY("LOCAL",1)','_xlfn.WEBSERVICE("offline")'];
  const b=blank(),actions=noExec.map((text,i)=>({...formula('A'+(i+1),text),value:i+4}));
  run(b,...actions);
  const saved=b.save();
  const s=open('offline.xlsx',saved);
  const steps=[set('B1',42),{kind:'workbook.recalculate'},...noExec.map((_,i)=>({kind:'sheet.copyCell',paste:'formulas',
    sourceSheetId:sid,sourceCell:'A'+(i+1),destinationCell:'C'+(i+1),destinationSheetId:sid}))];
  for(const c of steps)s.apply(c);
  const restored=open('restored.xlsx',saved);
  for(const c of steps)restored.replay(c);
  for(const book of [s,restored,open('elsewhere.xlsx',s.saveAs('elsewhere.xlsx'))]){
    assert.equal(val(book,'B1'),42);
    for(const [i,text] of noExec.entries()){
      const row='A'+(i+1),a=cell(book,row),c=cell(book,'C'+(i+1));
      assert.equal(a.formula.text,text);
      assert.equal(c.formula.text,text);
      assert.equal(a.value,i+4);
      assert.equal(a.calculationIssue.state,'cached');
      for(const v of [a,c]){
        assert.equal(v.providers[0].status,'disabled');
        assert.equal(v.providers[0].network,false);
      }
    }
  }
  checkOffline();
});
test('K2-039 conditional results show origin and cached status without using another session',t=>{
  const checkOffline=guardOffline(t);
  const active=sample('125-harbor-in-workbook'),detached=sample('125-harbor-detached');
  const second='workbook:sheet:2';
  const addresses=[[sid,'F2'],[sid,'F6'],[sid,'F10'],[second,'F2'],[second,'F7'],[second,'F11'],[second,'F13']];
  const providers=new Set();
  const check=(s,prior=false)=>{
    for(const [sheet,ref] of addresses){
      const c=cell(s,ref,sheet);
      if(prior)assert.equal(c.resultSource,'part-cache');
      for(const src of c.providers){
        assert.equal(src.source,'local-cube');
        assert.equal(src.network,false);
        providers.add(src.name);
      }
    }
  };
  check(active,true);check(detached,true);
  assert.equal(providers.size,7);
  const pinned=cell(detached,'F2');
  assert.ok(pinned.calculationIssue);
  active.apply({kind:'workbook.recalculate'});check(active);
  assert.ok(!cell(active,'F2').calculationIssue);
  assert.deepEqual(cell(detached,'F2'),pinned);
  const current=val(active,'F2');assert.ok(active.undo());
  assert.equal(cell(active,'F2').resultSource,'part-cache');
  assert.ok(active.redo());assert.equal(val(reopen(active),'F2'),current);
  active.close();check(detached);assert.deepEqual(cell(detached,'F2'),pinned);
  const r=sample('127'),feed=JSON.stringify({program:'stockprice.rtd',server:'NASD',topics:[{arguments:['MSFT'],value:28}]});
  const saved=cell(r,'D4');
  assert.equal(saved.providers[0].source,'local-feed');
  r.readWorkbookView({view:'rtd-feed',connection:'fixture',payload:feed});
  assert.deepEqual(cell(r,'D4'),saved);
  r.apply({kind:'workbook.captureRtd',payload:feed});
  assert.equal(val(r,'D4'),28);assert.equal(val(reopen(r),'D4'),28);
  r.undo();r.readWorkbookView({view:'rtd-feed',connection:'fixture',payload:null});
  assert.deepEqual(cell(r,'D4'),saved);
  r.close();assert.throws(()=>cell(r,'D4'));
  checkOffline();
});

test('K2-045 deleting a combo series drops only its exclusive axes and preserves remaining references',()=>{
  const s=sample('91'),sheetId='workbook:sheet:2';
  const drawing=b=>b.readWorkbookView({view:'workbench'}).workbook.sheets[1].drawings.find(d=>d.chart);
  const snapshot=b=>drawing(b).chart.plots.map(p=>p.series.map(c=>[c.index,c.categoryFormula,c.valueFormula,c.values]));
  const remove={kind:'sheet.updateChartSeries',sheetId,drawingId:drawing(s).id,seriesIndex:1,remove:true};
  const start=s.state();
  assert.throws(()=>s.apply({...remove,seriesName:'ambiguous'}),/change and remove/u);
  assert.throws(()=>s.apply({...remove,remove:1}),/boolean/u);
  assert.deepEqual(s.state(),start);
  run(s,{kind:'sheet.insertRows',sheetId,beforeRow:3,count:1},
    {kind:'workbook.renameSheet',sheetId,name:'Chart revision'});
  const before=snapshot(s);
  assert.equal(before.length,2);
  s.apply(remove);
  assert.deepEqual(snapshot(s),before.slice(0,1));
  assert.throws(()=>s.apply({...remove,seriesIndex:0}),/at least one/u);
  s.undo();assert.deepEqual(snapshot(s),before);
  s.redo();
  s.apply({kind:'sheet.setColumnProperties',sheetId,min:3,max:3,hidden:true});
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes;
    const parts=unzipSync(bytes);
    const chart=Buffer.from(parts['xl/charts/chart1.xml']).toString();
    const names=key=>[...chart.matchAll(new RegExp('<(?:[a-zA-Z]+:)?'+key+'\\b[^>]*\\bval="([0-9]+)"','gu'))].map(m=>m[1]);
    const axes=new Set(names('axId'));
    assert.equal(axes.size,2);
    assert.deepEqual(new Set(names('crossAx')),axes);
    const restored=open('combo.xlsx',bytes);
    assert.deepEqual(snapshot(restored),before.slice(0,1));
    assert.equal(snapshot(restored)[0][0][2],"'Chart revision'!$B$5:$B$8");
    restored.close();
  }
  s.close();
});
