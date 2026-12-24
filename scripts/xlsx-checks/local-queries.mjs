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
import { documentCheck } from '../document-check.mjs';
import {readFileSync} from 'node:fs';
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {resolve} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'local-queries');
const file='local-queries.xlsx';
const original='workbook:sheet:1';
const hash=values=>createHash('sha256').update(JSON.stringify(values)).digest('hex');
const input=[['站点','读数'],['North',7],['South',9]];
const cmd=(kind='text',name='明细',values=input)=>({
  kind:'workbook.importDelimitedSheet',name,values,expectedColumns:2,sourceSha256:hash(values),
  localQuery:{name:'闸口 <A> & "校验"',spec:JSON.stringify({
    version:1,kind,name:({text:'readings.csv',workbook:'测量.xlsx',folder:'一月',range:'Sheet1'})[kind],
    header:0,columns:[0,1],types:['text','number'],
  })},
  commandVersion:1,requires:['argumentProfiles'],
  argumentProfile:'expectedColumns=number,localQuery=object,name=string,sourceSha256=string,values=arrayN',
});
const sources=doc=>doc.inspectPackage({view:'workbook-package',section:'data-sources'}).rows;
const agent=(doc,scope,fields={})=>doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...fields}}).xlsx;
const read=(doc,sheetId,cell)=>agent(doc,'cell',{sheetId,cell}).cell;
function refused(doc,command,error) {
  const before=doc.ast(),bytes=doc.serialize();
  assert.throws(()=>doc.apply(command),error);
  assert.equal(doc.ast(),before);
  assert.deepEqual(doc.serialize(),bytes);
}
function reopen(doc,mode='full') {
  return open(file,doc.compile({mode}).bytes,{preview:false});
}
async function check(doc,localQuery){
  const rows=sources(doc);
  const query=rows.find(r=>r.kind==='query');
  const connection=rows.find(r=>r.kind==='connection');
  assert.deepEqual(doc.ast().workbook.sheets.map(s=>s.name),['明细','Sheet1']);
  assert.equal(query.reference,'A1:B3');
  assert.equal(query.sheet,'明细');
  assert.equal(query.connection,connection.connection);
  assert.deepEqual(query.detail,['站点 · 1','读数 · 2']);
  for(const row of [query,connection]){
    assert.equal(row.title,localQuery.name);
    assert.equal(row.localSpec,localQuery.spec);
    assert.deepEqual(row.refresh,{onLoad:false,background:false,disabled:false});
  }
  const ast=agent(doc,'extensions',{limit:100}).items.filter(e=>['connection','query-table'].includes(e.kind));
  assert.equal(ast.length,2);
  assert.ok(ast.every(entry=>entry.localSpec===localQuery.spec));
  const bytes=doc.compile({mode:'full'}).bytes;
  const parts=unzipSync(bytes),xml=path=>strFromU8(parts[path]);
  assert.match(xml('xl/_rels/workbook.xml.rels'),/\/connections"/u);
  assert.match(xml('xl/tables/_rels/table1.xml.rels'),/\/queryTable"/u);
  assert.match(xml('xl/tables/table1.xml'),/tableType="queryTable"/u);
  assert.match(xml('xl/tables/table1.xml'),/queryTableFieldId="2"/u);
  assert.match(xml(query.part),/tableColumnId="2"/u);
  for(const path of [query.part,connection.part,'xl/_rels/workbook.xml.rels','xl/tables/_rels/table1.xml.rels']){
    assert.doesNotMatch(xml(path),/DataMashup|dbPr|sqlCommand|TargetMode="External"|file:\/\/|\/nocontact\//iu);
  }
  const validation=await doc.validateSchema({});
  assert.equal(validation.invalidParts,0,JSON.stringify(validation.issues));
  return query;
}

for(const [kind,path] of Object.entries({
  text:'/nocontact/readings.csv',workbook:'/nocontact/测量.xlsx',folder:'/nocontact/一月',range:'',
})){
  test('U-G41–45 '+kind+' query keeps its table, field IDs, inert connection and validated local snapshot',async()=>{
    const book=blank(file,{preview:false}),importer=cmd(kind);
    book.apply(importer);
    const query=await check(book,importer.localQuery);
    assert.ok(book.undo());assert.equal(sources(book).length,0);
    assert.ok(book.redo());
    for(const mode of ['full','incremental']) {
      const doc=reopen(book,mode);
      try{
        await check(doc,importer.localQuery);
        const sheet=doc.ast().workbook.sheets[0].id,fields=['读数','站点'],values=[[20,'0009'],[26,'=1+1']];
        const bind=(queryRefresh={},extra={})=>({kind:'sheet.setRange',sheet,startCell:'A2',values,queryRefresh:{
          sourceKind:kind,path,range:'A1:B3',part:query.part,connectionId:Number(query.connection),fields,...queryRefresh,
        },...extra});
        refused(doc,bind({path:kind==='range'?'/nocontact/file.xlsx':'relative'}),/已授权/u);
        refused(doc,bind({path:'https://invalid.example/source.csv'}),/已授权/u);
        refused(doc,bind({sourceKind:kind==='range'?'text':'range',path:kind==='range'?'/unused.csv':''}),/查询类型/u);
        refused(doc,bind({fields:['陌生字段','站点']}),/字段/u);
        refused(doc,bind({range:'A1:B4'}),/范围/u);
        refused(doc,bind({connectionId:9}),/连接/u);
        refused(doc,bind({sourceSha256:'0'.repeat(64)}),{code:'XLSX_SOURCE_CHANGED'});
        doc.apply(bind({sourceSha256:hash([fields,...values])}));
        assert.equal(read(doc,sheet,'A2').value,'0009');
        assert.equal(read(doc,sheet,'B2').value,20);
        assert.equal(read(doc,sheet,'A3').value,'=1+1');
        assert.equal(read(doc,sheet,'A3').formula,undefined);
        assert.ok(doc.undo());assert.equal(read(doc,sheet,'B2').value,7);
        assert.ok(doc.redo());
        const after=reopen(doc,mode);
        try{
          assert.equal(read(after,sheet,'B3').value,26);
          assert.deepEqual(sources(after),sources(doc));
          after.apply({kind:'sheet.setCell',sheet,cell:'A3',value:null,formula:{kind:'normal',text:'2+2'}});
          refused(after,bind(),/公式/u);
        }finally{after.close()}
      }finally{doc.close()}
    }
    book.close();
  });
}

test('U-G41–45 connection-only recipe survives reopening and can be removed without adding worksheets or tables',()=>{
  const book=blank(file,{preview:false});
  const query=cmd();
  query.localQuery.onlyConnection=true;
  book.apply(query);
  for(const mode of ['full','incremental']){
    const doc=reopen(book,mode);
    assert.deepEqual(doc.ast().workbook.sheets.map(s=>s.name),['Sheet1']);
    const rows=sources(doc);
    assert.equal(rows.length,1);assert.equal(rows[0].kind,'connection');
    assert.equal(rows[0].localSpec,query.localQuery.spec);
    assert.ok(!Object.keys(unzipSync(doc.serialize())).some(k=>/\/(?:queryTables|tables)\//u.test(k)));
    doc.apply({kind:'workbook.removeConnection',connectionId:Number(rows[0].connection)});
    assert.deepEqual(sources(doc),[]);
    assert.ok(doc.undo());assert.equal(sources(doc)[0].localSpec,query.localQuery.spec);
    doc.close();
  }
  book.close();
});

test('U-G41–45 existing ranges share connections.xml with new sheet queries and preserve requested table names',()=>{
  const doc=blank(file,{preview:false}),localQuery=cmd('range').localQuery;
  const add=(startCell,range,name)=>doc.apply({kind:'document.batch',commands:[
    {kind:'sheet.setRange',sheet:original,startCell,values:input},
    {kind:'sheet.addTable',sheetId:original,range,columns:input[0],localQuery,...(name?{name}:{})},
  ]});
  add('B4','B4:C6','StationData');
  add('F2','F2:G4');
  doc.apply(cmd('workbook'));
  const copy=reopen(doc);
  assert.deepEqual(copy.ast().worksheets.get(original).tables.map(t=>t.name),['StationData','闸口_A_校验_']);
  assert.equal(copy.ast().worksheets.get(copy.ast().workbook.sheets[0].id).tables[0].name,'闸口_A_校验__2');
  const queries=sources(copy).filter(r=>r.kind==='query');
  assert.equal(queries.length,3);
  assert.equal(new Set(queries.map(q=>q.connection)).size,3);
  assert.equal(new Set(queries.map(q=>q.title)).size,3);
  const target=queries.find(q=>q.reference==='B4:C6');
  copy.apply({kind:'sheet.setRange',sheet:original,startCell:'B5',values:[['S',14],['N',17]],queryRefresh:{
    path:'',sourceKind:'range',range:target.reference,part:target.part,connectionId:Number(target.connection),fields:input[0],
  }});
  assert.equal(read(copy,original,'C6').value,17);
  assert.equal(read(copy,original,'G4').value,9);
  refused(copy,{kind:'workbook.removeConnection',connectionId:Number(target.connection)},Error);
  copy.close();doc.close();
});

test('U-G41–45 malformed source recipes and non-unique table headers leave no parts or data behind',()=>{
  const doc=blank(file,{preview:false}),request=cmd();
  const spec=JSON.parse(request.localQuery.spec);
  for(const data of [{version:2},{kind:'remote'},{name:'file:///remote'},{name:'../host.xlsx'},{path:'/private/source'},
      {detail:{password:'not-a-setting'}},{detail:'x'.repeat(65536)}]){
    refused(doc,{...request,localQuery:{...request.localQuery,spec:JSON.stringify({...spec,...data})}},/参数/u);
  }
  refused(doc,cmd('text','明细',[['X','x'],[1,2]]),/unique/u);
  refused(doc,cmd('text','明细',[['','X'],[1,2]]),/列名/u);
  doc.apply({kind:'workbook.importDelimitedSheet',name:'旧入口',values:input});
  assert.deepEqual(doc.ast().workbook.sheets.map(s=>s.name),['Sheet1','旧入口']);
  assert.deepEqual(sources(doc),[]);
  doc.close();
});

test('U-G41–45 query displays generate legal, distinct table names without shadowing defined names',()=>{
  const doc=blank(file,{preview:false});
  doc.apply({kind:'workbook.upsertDefinedName',name:'North_Gate',formula:'Sheet1!$A$1'});
  const expected=['Station_values','station_values_2','北岸_水位','North_Gate_2','_R2C4','_A1','_3月','LocalQuery'];
  for(const [i,name] of ['Station values','station-values','北岸-水位','North Gate','R2C4','A1','3月','---'].entries()){
    const request=cmd('text','T'+i);
    request.localQuery.name=name;
    doc.apply(request);
  }
  const copy=reopen(doc);
  assert.deepEqual(copy.ast().workbook.sheets.slice(0,-1).map(s=>copy.ast().worksheets.get(s.id).tables[0].name),
    expected.reverse());
  copy.close();doc.close();
});

const fixtures=checkFiles.fixtures;
if(fixtures)for(const fixture of ['xlsx-87-harbor-linked-workbooks.xlsx','xlsx-36-strict-gate-ledger.xlsx']){
  test('U-G41–45 package profile and existing connection routing in '+fixture,async()=>{
    const doc=open(fixture,readFileSync(resolve(fixtures,fixture)),{preview:false});
    const baseline=await doc.validateSchema({});
    const before=sources(doc).filter(r=>r.kind==='connection'||r.kind==='query');
    const expectedParts=fixture.startsWith('xlsx-87')
      ?['xl/station-connections.xml','xl/queryTables/queryTable1.xml']
      :['records/connections.xml','records/queryTables/queryTable1.xml'];
    doc.apply(cmd('workbook'));
    for(const mode of ['full','incremental']){
      const after=reopen(doc,mode);
      const rows=sources(after).filter(r=>r.kind==='connection'||r.kind==='query');
      assert.deepEqual(rows.filter(r=>!r.localSpec),before);
      assert.deepEqual(rows.filter(r=>r.localSpec).map(r=>r.part),expectedParts);
      const schema=await after.validateSchema({});
      // Some source fixtures already carry unrelated style/theme schema issues.
      assert.deepEqual(schema.issues,baseline.issues);
      assert.equal(schema.invalidParts,baseline.invalidParts);
      after.close();
    }
    doc.close();
  });
}

test('U-G43 editing local query steps writes cells and both metadata copies atomically',()=>{
  const book=blank(file,{preview:false}),request=cmd('range');
  const source=JSON.parse(request.localQuery.spec);
  book.apply(request);
  const query=sources(book).find(r=>r.kind==='query'),sheet=book.ast().workbook.sheets[0].id;
  const spec=JSON.stringify({...source,steps:[{kind:'sort',column:'读数',descending:true}]});
  const update=(nextSpec,extra={})=>({kind:'sheet.setRange',sheet,startCell:'A2',values:[input[2],input[1]],queryRefresh:{
    sourceKind:'range',range:query.reference,fields:input[0],part:query.part,connectionId:Number(query.connection),
    path:'',nextSpec,...extra,
  }});
  for(const invalid of [{name:'Other'},{kind:'folder'},{header:7},{steps:[{kind:'sort'}]},
      {steps:[{kind:'unknown'}]},{steps:[{kind:'type',column:'站点',type:'unknown'}]},
      {steps:[{kind:'nonempty',path:'/tmp/hidden'}]}]){
    refused(book,update(JSON.stringify({...source,steps:[],...invalid})),/查询|来源/u);
  }
  refused(book,update(spec,{fields:['missing','读数']}),/字段/u);
  refused(book,update(spec,{range:'A1:B2'}),/范围/u);
  const check=(doc,next,first)=>{
    assert.equal(read(doc,sheet,'A2').value,first);
    assert.deepEqual(sources(doc).map(r=>r.localSpec),[next,next]);
    assert.deepEqual(agent(doc,'extensions',{limit:100}).items.filter(r=>['query-table','connection'].includes(r.kind))
      .map(r=>r.localSpec),[next,next]);
  };
  book.apply(update(spec));check(book,spec,'South');
  assert.ok(book.undo());check(book,request.localQuery.spec,'North');
  assert.ok(book.redo());check(book,spec,'South');
  for(const mode of ['full','incremental']){
    const after=reopen(book,mode);
    check(after,spec,'South');
    const onlySteps=JSON.stringify({...source,steps:[{kind:'nonempty'}]});
    after.apply(update(onlySteps));check(after,onlySteps,'South');
    const again=reopen(after,mode);check(again,onlySteps,'South');again.close();
    assert.ok(after.undo());check(after,spec,'South');
    after.close();
  }
  book.close();
});

test('U-G42/43 six local saves preserve result widths, hidden bindings, query table styles and text connection metadata',async()=>{
  let book=blank(file,{preview:false});
  const deliver=(kind,name,values,options={})=>{
    const request=cmd(kind,name,values);
    request.expectedColumns=values[0].length;
    request.localQuery={name,spec:JSON.stringify({
      version:1,kind,name:kind==='text'?'west.csv':name,header:1,columns:values[0].map((_,i)=>i),steps:[],
      ...(kind==='text'?{delimiter:','}:{}),
    }),...options};
    return request;
  };
  const station='Station values',same='Station_values',sample='转换示例文件-bxgrp16dir',merged='合并结果-bxgrp16dir';
  const stationData=flow=>[['Valve','Flow','Stage'],['Oak',10,'Morning'],['Cedar',flow,'Afternoon'],
    ['Pine',30,'Morning'],['Maple',40,'Evening'],['Spare',55,'Afternoon']];
  const expected=new Map([[station,[same,[95,79,140]]]]);
  const stage=async(flow,only=false)=>{
    for(const mode of ['full','incremental']){
      const bytes=book.compile({mode}).bytes;
      const copy=open(file,bytes,{preview:false});
      const {workbook,worksheets}=copy.ast(),rows=sources(copy);
      const parts=unzipSync(bytes),xml=key=>strFromU8(parts[key]);
      const styles=xml('xl/styles.xml'),connections=xml('xl/connections.xml');
      assert.equal(styles.match(/name="TableStylePreset3_Accent1"/gu)?.length,1);
      assert.equal(styles.match(/<(?:\w+:)?tableStyleElement\b/gu)?.length,7);
      assert.match(styles,/type="firstRowStripe"/u);
      assert.match(styles,/tint="0.799981688894314"/u);
      assert.equal(xml('xl/workbook.xml').match(/name="ExternalData_1"/gu)?.length,expected.size);
      assert.equal(rows.filter(r=>r.kind==='connection').length,expected.size+Number(only));
      assert.equal(rows.filter(r=>r.kind==='query').length,expected.size);
      assert.doesNotMatch(connections,/DataMashup|dbPr|\/nocontact\//iu);
      for(const [name,[table,widths]] of expected){
        const sheet=workbook.sheets.find(s=>s.name===name);
        const query=rows.find(r=>r.kind==='query'&&r.sheet===name);
        assert.equal(query.title,name);
        assert.equal(query.localSpec,rows.find(r=>r.kind==='connection'&&r.connection===query.connection).localSpec);
        assert.match(xml(query.part),/name="ExternalData_1"/u);
        assert.ok(connections.includes('name="查询 - '+name+'"'));
        assert.equal(worksheets.get(sheet.id).tables[0].name,table);
        const columns=[...xml(sheet.partPath).matchAll(/<(?:\w+:)?col\b[^>]*\bwidth="([^"]+)"/gu)];
        assert.deepEqual(columns.map(c=>Math.round(Number(c[1])*13)),widths);
        if(name===station)assert.equal(read(copy,sheet.id,'B3').value,flow);
      }
      if(only){
        assert.match(connections,/name="west" type="6"/u);
        assert.match(connections,/textPr\b[^>]*sourceFile=""[^>]*prompt="0"[^>]*tab="0"[^>]*comma="1"/u);
      }
      const schema=await copy.validateSchema({});
      assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
      copy.close();
    }
    const next=reopen(book);
    book.close();book=next;
  };
  try{
    book.apply(deliver('workbook',station,stationData(20)));
    await stage(20);
    for(const flow of [215,330]){
      const query=sources(book).find(r=>r.kind==='query'),data=stationData(flow);
      book.apply({kind:'sheet.setRange',sheet:book.ast().workbook.sheets[0].id,startCell:'A2',values:data.slice(1),
        queryRefresh:{sourceKind:'workbook',path:'/nocontact/bxgrp16out.xlsx',fields:data[0],
          range:query.reference,part:query.part,connectionId:Number(query.connection)}});
      await stage(flow);
    }
    book.apply(deliver('range',same,stationData(330)));
    expected.set(same,['Station_values3',[95,79,140]]);
    await stage(330);
    book.apply({kind:'document.batch',commands:[
      deliver('folder',sample,[['Key','Name','Qty'],['B1','East','3'],['B2','Pier','4']]),
      deliver('folder',merged,[['源名称','Key','Name','Qty'],['east.csv','B1','East',3],['east.csv','B2','Pier',4],
        ['west.csv','A1','Bay, West',10],['west.csv','A2','Reef',0]]),
    ]});
    expected.set(sample,['转换示例文件_bxgrp16dir',[67,92,65]]);
    expected.set(merged,['合并结果_bxgrp16dir',[113,67,134,65]]);
    await stage(330);
    book.apply(deliver('text','west',[['Key','Name','Qty'],['A1','Bay, West',10],['A2','Reef',0]],{onlyConnection:true}));
    await stage(330,true);
  }finally{book.close()}
});

test('U-G42/43 connection properties rebind only a detached local text source and retain its native wizard settings',async()=>{
  const book=blank(file,{preview:false});
  const request=cmd('text','west');
  const settings={quote:'"',collapse:false,delimiters:[','],breaks:[],fixed:false,trailingMinus:true,types:['auto','auto','auto']};
  const spec=(name,textOptions=settings,extra={})=>JSON.stringify({
    version:1,kind:'text',name,header:1,columns:[0,1,2],steps:[],encoding:'utf-8',delimiter:',',textOptions,...extra,
  });
  request.localQuery={name:'west',onlyConnection:true,spec:spec('west.csv')};
  book.apply(request);
  book.apply(cmd('workbook'));
  const conn=doc=>sources(doc).find(r=>r.kind==='connection'&&r.dataType==='6');
  const id=Number(conn(book).connection);
  const update=patch=>({kind:'workbook.setConnection',connectionId:id,...patch});
  const nextSpec=spec('east.csv');
  const check=(doc,title,description,localSpec)=>{
    const item=conn(doc);
    assert.equal(item.title,title);assert.equal(item.description,description);
    assert.equal(item.localSpec,localSpec);
    assert.equal(item.connection,String(id));
    assert.ok(!item.refresh.onLoad&&!item.refresh.background);
    const entry=agent(doc,'extensions',{limit:100}).items.find(row=>row.kind==='connection'&&row.localSpec===localSpec);
    assert.ok(entry);
    return strFromU8(unzipSync(doc.serialize())[item.part]);
  };
  const bound=sources(book).find(r=>r.kind==='query');
  refused(book,update({connectionId:Number(bound.connection),localSpec:nextSpec}),/referenced/u);
  for(const patch of [{name:' '},{name:'../east'},{name:'查询 - '+bound.title},{description:'/tmp/east.csv'},
      {description:'token = test'},{localSpec:spec('east.csv',settings,{path:'/tmp/east.csv'})},
      {localSpec:spec('east.csv',settings,{kind:'workbook'})},{localSpec:spec('east.xlsx')},{localSpec:null},
      {localSpec:spec('east.csv',{...settings,breaks:[4,1],fixed:true})},
      {localSpec:spec('east.csv',{...settings,types:['unexpected']})},
      {localSpec:spec('east.csv',{...settings,delimiters:[]})},{background:true},{refreshOnLoad:true}]){
    refused(book,update(patch),/查询|名称|文本|连接/u);
  }
  book.apply(update({localSpec:nextSpec}));
  assert.match(check(book,'west',undefined,nextSpec),/<textFields><textField\s*\/><\/textFields>/u);
  assert.ok(book.undo());check(book,'west',undefined,request.localQuery.spec);
  assert.ok(book.redo());check(book,'west',undefined,nextSpec);
  const fixed=spec('east.csv',{...settings,fixed:true,breaks:[4,10],types:['text','day-month-year','skip']},{header:2});
  book.apply(update({name:'东站',description:'East <A> & B',localSpec:fixed,commandVersion:1,requires:['argumentProfiles'],
    argumentProfile:'connectionId=number,description=string,localSpec=string,name=string'}));
  for(const mode of ['full','incremental']){
    const copy=reopen(book,mode);
    const xml=check(copy,'东站','East <A> & B',fixed);
    assert.match(xml,/textPr\b[^>]*sourceFile=""[^>]*delimited="0"[^>]*firstRow="2"/u);
    assert.match(xml,/type="DMY" position="4"/u);assert.match(xml,/type="skip" position="10"/u);
    assert.doesNotMatch(xml,/west\.csv|file:\/\/|dbPr/iu);
    copy.apply(update({description:''}));
    check(copy,'东站',undefined,fixed);
    const csv=spec('east.csv',{...settings,collapse:true,quote:"'",delimiters:[';','\t'],types:['auto','text','auto']},{delimiter:';'});
    copy.apply(update({localSpec:csv}));
    const final=reopen(copy,mode);
    const props=check(final,'东站',undefined,csv);
    assert.match(props,/<textFields><textField\s*\/><textField type="text"\s*\/><\/textFields>/u);
    assert.match(props,/textPr\b[^>]*tab="1"[^>]*semicolon="1"[^>]*consecutive="1"[^>]*qualifier="singleQuote"/u);
    const validation=await final.validateSchema({});
    assert.equal(validation.invalidParts,0,JSON.stringify(validation.issues));
    assert.equal(final.ast().workbook.sheets.length,2);
    assert.equal(sources(final).find(r=>r.kind==='query').localSpec,bound.localSpec);
    final.close();copy.close();
  }
  book.close();
});

test('U-G42/43 connection properties cannot redirect or rename text data already bound to a pivot cache',()=>{
  const doc=blank(file,{preview:false}),request=cmd('text','West');
  request.localQuery.onlyConnection=true;
  const spec=request.localQuery.spec;
  try{
    doc.apply({kind:'document.batch',commands:[request,{
      kind:'sheet.createPivotTable',sheetId:original,range:'A1:B3',name:'',rowField:0,columnField:null,
      valueField:1,subtotal:'sum',destination:'A1',querySource:{spec,values:input},
    }]});
    const id=Number(sources(doc).find(r=>r.kind==='connection').connection);
    for(const patch of [{name:'East'},{description:'Rebound'},{localSpec:spec.replace('readings.csv','east.csv')}]){
      refused(doc,{kind:'workbook.setConnection',connectionId:id,...patch},/referenced/u);
    }
  }finally{doc.close()}
});

test('U-G44 output to an unused part of an existing worksheet fits columns and switches the preset only for a query sort',async()=>{
  const book=blank(file,{preview:false}),name='west';
  const values=[['Key','Name','Qty'],['A1','Bay, West',10],['A2','Reef',0]];
  const details={version:1,kind:'text',name:'west.csv',header:1,columns:[0,1,2],encoding:'utf-8',delimiter:',',steps:[],sheet:name};
  try{
    book.apply({kind:'document.batch',commands:[
      {kind:'sheet.setCell',sheet:original,cell:'A1',value:'old'},
      {kind:'sheet.setRange',sheet:original,startCell:'M4',values},
      {kind:'sheet.addTable',sheetId:original,range:'M4:O6',columns:values[0],localQuery:{name,spec:JSON.stringify(details)}},
    ]});
    const sheet=doc=>doc.ast().worksheets.get(original);
    const preset=doc=>sheet(doc).tables[0].style.name;
    assert.equal(preset(book),'TableStylePreset3_Accent1');
    const query=sources(book).find(r=>r.kind==='query');
    const spec=JSON.stringify({...details,steps:[{kind:'sort',column:'Qty',descending:false}]});
    book.apply({kind:'sheet.setRange',sheet:original,startCell:'M5',values:[values[2],values[1]],queryRefresh:{
      path:'/nocontact/west.csv',sourceKind:'text',range:'M4:O6',part:query.part,connectionId:Number(query.connection),
      fields:values[0],nextSpec:spec,
    }});
    const check=doc=>{
      assert.equal(preset(doc),'TableStylePreset4_Accent1');
      assert.deepEqual(sheet(doc).columnRanges.map(c=>[c.min,c.max,c.width]),
        [[13,13,5.15384615384615],[14,14,10.3076923076923],[15,15,5]]);
      assert.equal(read(doc,original,'A1').value,'old');
      assert.equal(read(doc,original,'M5').value,'A2');
      assert.equal(read(doc,original,'O6').value,10);
      assert.deepEqual(sources(doc).map(row=>row.localSpec),[spec,spec]);
    };
    check(book);
    assert.ok(book.undo());assert.equal(preset(book),'TableStylePreset3_Accent1');
    assert.ok(book.redo());check(book);
    for(const mode of ['full','incremental']){
      const copy=reopen(book,mode);
      try{
        check(copy);
        const styles=strFromU8(unzipSync(copy.serialize())['xl/styles.xml']);
        assert.match(styles,/name="TableStylePreset4_Accent1" pivot="0" count="7"/u);
        assert.match(styles,/tint="0.599993896298105"/u);
        const schema=await copy.validateSchema({});
        assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
      }finally{copy.close()}
    }
  }finally{book.close()}
});
