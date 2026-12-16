import {readFileSync} from 'node:fs';
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {strFromU8,unzipSync} from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await import(pathToFileURL(resolve(tree,'session.js')));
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

const fixtures=process.argv[2]??process.env.MOKREW_XLSX_FIXTURES;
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
