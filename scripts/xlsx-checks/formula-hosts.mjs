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
import assert from 'node:assert/strict';
import {readFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'formula-hosts');
const dir=checkFiles.fixtures;
const sample=n=>readFileSync(join(dir,readdirSync(dir).find(f=>f.startsWith('xlsx-'+n+'-'))));
const agent=(s,scope,more={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...more,...(scope==='cell'?{}:{limit:100})}}).xlsx;
const sheet=i=>'workbook:sheet:'+i;
const [src,target,report]=[1,2,3].map(sheet);
const cell=(book,id,ref)=>agent(book,'cell',{sheetId:id,cell:ref}).cell;
const refs=book=>agent(book,'references').items;
const diag=book=>agent(book,'diagnostics').items;
const step1={kind:'sheet.insertRows',sheetId:src,beforeRow:2,count:1};
const step2={kind:'sheet.moveRange',sourceSheetId:src,destinationSheetId:target,range:'A4:A5',destinationCell:'D8'};
const step3={kind:'sheet.deleteRows',sheetId:target,startRow:8,count:2};

const named='xl/workbook.xml',forms='xl/worksheets/sheet3.xml',chart='xl/charts/chart1.xml';
function tableHost(b,id) {return b.ast().worksheets.get(id).tables[0]}
function addTable(b,id,ref) {
 b.apply({kind:'sheet.addTable',sheetId:id,name:'SampleData',range:'G1:H4',totalsRowCount:1,columns:[
  {name:'Units'},{name:'Amount',calculatedColumnFormula:{text:'  SUM('+ref+')+N("SampleData[Units]")  '},totalsRowFunction:'custom',totalsRowFormula:{text:'  SUM(SampleData[Units])+SUM('+ref+')  '}}]});
}
const qualified="'Measurement line'!$A$2:$A$6",point="'Measurement line'!$A$3";
const external="'[2]Measurement line'!$A$3";
function addName(book,name,formula,scopeSheetId){
 book.apply({kind:'workbook.upsertDefinedName',name,formula,...(scopeSheetId?{scopeSheetId}:{})});
}
function seed() {
 const b=open('t.xlsx',sample(112));
 addTable(b,report,qualified);
 addName(b,'LocalPoint',point,report);
 addName(b,'ExternalPoint',external);
 addName(b,'Literal',`"${point} & #REF! & ${external}"`);
 const table=tableHost(b,report).partPath;
 const pkg=unzipSync(b.serialize());
 b.close();
 return {pkg,table};
}

const sentinel='<x:ext uri="urn:sample:unknown"><vendor xmlns="urn:sample:unknown"><x:f>'+point+'</x:f><x:formula>'+qualified+'</x:formula></vendor></x:ext>';
const detached='xl/other/independent.xml';
function input112() {
 const {pkg,table}=seed();
 pkg[forms]=strToU8(strFromU8(pkg[forms]).replace('</x:extLst>',sentinel+'</x:extLst>'));
 pkg[table]=strToU8(strFromU8(pkg[table]).replace('<calculatedColumnFormula array="0">','<calculatedColumnFormula xml:space="preserve">'));
 const types='[Content_Types].xml';
 pkg[types]=strToU8(strFromU8(pkg[types]).replace('</Types>','<Override PartName="/'+detached+'" ContentType="application/xml"/></Types>'));
 const rels='xl/_rels/workbook.xml.rels';
 pkg[rels]=strToU8(strFromU8(pkg[rels]).replace('</Relationships>',
   '<Relationship Id="rPrivate" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="other/independent.xml"/></Relationships>'));
 pkg[detached]=strToU8('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="C2"><f>'+point+'</f></c></row></sheetData></worksheet>');
 return {table,pkg,bytes:zipSync(pkg)};
}
function copies(book,check){
 check(book,unzipSync(book.serialize()));
 for(const mode of ['incremental','full']){
  const {bytes}=book.compile({mode});
  const doc=open('copy.xlsx',bytes);
  try{check(doc,unzipSync(bytes))}finally{doc.close()}
 }
}
const split="('Measurement line'!$A$3:$A$3,'Reserve line'!$D$8:$D$9,'Measurement line'!$A$6:$A$7)";
const broken=split.replace('$D$8:$D$9','#REF!');
const issueCode='XLSX_BROKEN_FORMULA_REFERENCE';
const externalCode='XLSX_EXTERNAL_FORMULA_REFERENCE';
test('C-059 insert, cut across sheets, delete, undo and redo locate each host and preserve the external operand',t=>{
 const {table,pkg,bytes}=input112();
 const book=open('compound.xlsx',bytes);
 t.after(()=>book.close());
 const check=(step,area,single)=>copies(book,(session,parts)=>{
  const list=refs(session);
  const data=kind=>list.find(o=>o.kind===kind).address;
  const name=target=>list.find(o=>o.kind==='name'&&o.address.name===target);
  assert.equal(name('ReadingPoints').address.formula,area);
  assert.equal(name('LocalPoint').sheetId,report);
  assert.equal(name('LocalPoint').address.formula,single);
  assert.equal(name('ExternalPoint').address.formula,external);
  assert.equal(name('Literal').address.formula,`"${point} & #REF! & ${external}"`);
  assert.equal(data('validation').formula1,single+'>15');
  assert.deepEqual(data('format').formulas,[single+'>15']);
  assert.equal(data('chart-series').valueFormula,area);
  const column=data('table-formula');
  assert.equal(column.calculatedColumnFormula.text,`  SUM(${area})+N("SampleData[Units]")  `);
  assert.equal(column.calculatedColumnFormula.xmlSpace,'preserve');
  assert.equal(column.totalsRowFormula.text,`  SUM(SampleData[Units])+SUM(${area})  `);
  assert.equal(cell(session,report,'A2').value,step===3?'#REF!':20);
  for(const ref of ['B2','C2'])assert.equal(cell(session,report,ref).value,step===3?'#REF!':150);
  assert.ok(strFromU8(parts[forms]).includes(sentinel));
  assert.deepEqual(parts[detached],pkg[detached]);
  const issues=diag(session).filter(o=>o.kind==='formula-reference');
  const audit=session.readWorkbookView({view:'formulaAudit',direction:'errors'});
  assert.deepEqual(audit.referenceIssues,issues);
  const foreign=issues.filter(o=>o.code===externalCode);
  assert.equal(foreign.length,1);
  assert.equal(foreign[0].sourceNodeId,name('ExternalPoint').id);
  assert.equal(foreign[0].severity,'info');
  assert.ok(!JSON.stringify(issues).includes('Measurement line'));
  const failures=issues.filter(o=>o.code===issueCode);
  assert.equal(failures.length,step===3?12:0);
  if(step!==3)return;
  assert.deepEqual(failures.map(o=>o.ownerKind+'.'+o.field).sort(),['name.formula','name.formula',
    'table-formula.calculatedColumnFormula','table-formula.totalsRowFormula','chart-series.valueFormula',
    'validation.formula1','format.formulas','cell.formula','cell.formula','cell.formula','hyperlink.location','sparkline.dataFormula'].sort());
  const series=failures.find(o=>o.ownerKind==='chart-series');
  assert.equal(series.partPath,chart);
  assert.equal(broken.slice(series.offset,series.end),'#REF!');
  assert.equal(failures.find(o=>o.ownerKind==='format').component,0);
  assert.deepEqual(failures.filter(o=>o.ownerKind==='cell').map(o=>o.cell).sort(),['A2','B2','C4']);
  assert.ok(failures.every(o=>o.partPath&&o.sourceNodeId!==undefined&&o.slot!==undefined));
  assert.equal(failures.filter(o=>o.partPath===table).length,2);
  const scoped=agent(session,'diagnostics',{sheetId:report}).items.filter(o=>o.kind==='formula-reference');
  assert.deepEqual(scoped,failures.filter(o=>o.sheetId===report));
 });
 const cases=[[0,qualified,point],[1,"'Measurement line'!$A$3:$A$7","'Measurement line'!$A$4"],
   [2,split,"'Reserve line'!$D$8"],[3,broken,"'Reserve line'!#REF!"]];
 check(...cases[0]);
 for(const [index,step] of [step1,step2,step3].entries()){
  const change=book.apply(step);
  const changes=new Set(change.referenceChanges.map(o=>o.kind));
  for(const kind of ['name','chart-series','validation','format','table-formula'])assert.ok(changes.has(kind),kind);
  assert.ok(!change.changedParts.includes(detached));
  check(...cases[index+1]);
 }
 for(const expected of cases.slice(0,-1).reverse()){assert.ok(book.undo());check(...expected)}
 for(const expected of cases.slice(1)){assert.ok(book.redo());check(...expected)}
});

test('C-059 changing the moved segment updates chart points without showing stale data on #REF!',t=>{
 const book=open('points.xlsx',input112().bytes);
 t.after(()=>book.close());
 const check=(expected,cached=expected)=>copies(book,(doc,parts)=>{
   const series=doc.readWorkbookView({view:'workbench'}).workbook.sheets[2].drawings.find(o=>o.chart).chart.plots[0].series[0];
   assert.deepEqual(series.values,expected);
   const xml=strFromU8(parts[chart]).match(/<c:numCache>[\s\S]*?<\/c:numCache>/u)[0];
   assert.deepEqual([...xml.matchAll(/<c:v>([^<]*)<\/c:v>/gu)].map(m=>Number(m[1])),cached);
 });
 book.apply(step1);
 book.apply(step2);
 check([10,20,30,40,50]);
 book.apply({kind:'sheet.setCell',sheet:target,cell:'D8',value:77});
 const edited=[10,77,30,40,50];
 check(edited);
 book.apply(step3);
 check([],edited);
 assert.ok(book.undo());
 check(edited);
});

const pivotOwner=sheet(8);
function seed74() {
 const b=open('t.xlsx',sample(74));
 try {
 const all="'Shipment source'!$A$3:$C$11";
 addTable(b,src,all);
 addName(b,'Shipping',all);
 addName(b,'LocalShipping',all,src);
 b.apply({kind:'sheet.setDataValidation',sheetId:src,source:'base',type:'custom',ranges:['J2:J8'],formula1:'COUNT('+all+')>0'});
 b.apply({kind:'sheet.setConditionalFormattingRule',sheetId:src,ranges:['K2:K8'],type:'expression',priority:1,formulas:['ROWS('+all+')>0'],format:{fill:'#fff29a'}});
 b.apply({kind:'sheet.addChart',sheetId:src,name:'Shipment chart',title:'Shipment chart',chartType:'bar',categoriesFormula:"'Shipment source'!$A$4:$A$11",valuesFormula:"'Shipment source'!$B$4:$B$11",seriesName:'Shipments',legend:true,anchor:{kind:'oneCell',from:{row:3,column:13},width:300,height:180}});
 return b.serialize();
 } finally {b.close()}
}
const edits74=[{kind:'sheet.insertRows',sheetId:pivotOwner,beforeRow:2,count:2},
 {kind:'sheet.insertColumns',sheetId:pivotOwner,beforeColumn:1,count:3},
 {kind:'sheet.deleteRows',sheetId:pivotOwner,startRow:2,count:2},
 {kind:'sheet.deleteColumns',sheetId:pivotOwner,startColumn:1,count:3}];

test('C-068 name, validation, condition, table, chart and pivot source remain aligned after row and column edits',t=>{
 const b=open('shipment.xlsx',seed74());
 t.after(()=>b.close());
 const initial = b.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings[0].chart.plots[0].series[0].values;
 assert.equal(initial.length,8);
 const check=(first,amount,last,row)=>copies(b,doc=>{
  const list=refs(doc);
  const owner=kind=>list.find(o=>o.kind===kind).address;
  const area=first+row+':'+last+(row+8);
  const range="'Shipment source'!$"+first+'$'+row+':$'+last+'$'+(row+8);
  assert.deepEqual(list.filter(o=>o.kind==='name').map(o=>o.address.formula),[range,range]);
  assert.equal(owner('validation').formula1,'COUNT('+range+')>0');
  assert.deepEqual(owner('format').formulas,['ROWS('+range+')>0']);
  assert.equal(owner('table-formula').calculatedColumnFormula.text,`  SUM(${range})+N("SampleData[Units]")  `);
  assert.equal(owner('table-formula').totalsRowFormula.text,`  SUM(SampleData[Units])+SUM(${range})  `);
  const vector=col=>"'Shipment source'!$"+col+'$'+(row+1)+':$'+col+'$'+(row+8);
  assert.equal(owner('chart-series').categoryFormula,vector(first));
  assert.equal(owner('chart-series').valueFormula,vector(amount));
  assert.deepEqual(doc.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings[0].chart.plots[0].series[0].values,initial);
  assert.equal(owner('pivot-source').sheetName,'Shipment source');
  assert.equal(owner('pivot-source').reference,area);
  assert.equal(owner('pivot-source').cache,'current');
  assert.equal(owner('pivot-output').cache,'current');
  assert.deepEqual(diag(doc).filter(o=>o.kind==='formula-reference'),[]);
 });
 check('A','B','C',3);
 for(const [i,args] of [['A','B','C',5],['D','E','F',5],['D','E','F',3],['A','B','C',3]].entries()){
   const edit=b.apply(edits74[i]);
   assert.ok(edit.referenceChanges.some(change=>change.kind==='pivot-source'));
   check(...args);
 }
});

const extraXml='<ext uri="urn:vendor:test"><custom xmlns="urn:vendor:test"><f formula="SampleData[Units]">SampleData[Units]</f><f xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">SUM(SampleData[Units])</f></custom></ext>';
function seedStructured(mode) {
 const b=open('table.xlsx',sample(112));
 try {
 addTable(b,report,qualified);
 const validation='SUM(SampleData[Units])>1';
 b.apply({kind:'sheet.setConditionalFormattingRule',sheetId:report,type:'expression',ranges:['Q2'],priority:2,formulas:[validation],format:{fill:'#ffcc00'}});
 addName(b,'ScopedTotal','SUM(SampleData[Units])',report);
 addName(b,'ProtectedExternal',"SUM('[2]Other'!SampleData[Units])");
 const table=tableHost(b,report).partPath;
 const pkg=unzipSync(b.serialize());
 const declaration=mode?' xml:space="'+mode+'"':'';
 pkg[table]=strToU8(strFromU8(pkg[table])
    .replace(/<(calculatedColumnFormula|totalsRowFormula) array="0">/gu,'<$1'+declaration+'>')
    .replace('SUM(SampleData[Units])','SUM(Sample<!--owner-->Data[Units])')
    .replace('</extLst>',extraXml+'</extLst>'));
 pkg[named]=strToU8(strFromU8(pkg[named]).replace('SUM(SampleData[Units])','SUM(Sample<!--scope-->Data[Units])'));
 pkg[chart]=strToU8(strFromU8(pkg[chart]).replace(qualified,'SampleData[Units]'));
 return {table,bytes:zipSync(pkg)};
 } finally {b.close()}
}

for(const mode of ['preserve','default',undefined])test('C-068 CT_TableFormula resize and rename across split XML, xml:space '+(mode??'absent'),t=>{
 const {table,bytes}=seedStructured(mode);
 const b=open('rename.xlsx',bytes);
 t.after(()=>b.close());
 const tableId=tableHost(b,report).id;
 const verify=(name,column,range)=>copies(b,(doc,pkg)=>{
  const current=tableHost(doc,report);
  assert.equal(current.range,range);
  assert.equal(current.name,name);
  assert.equal(current.columns[0].name,column);
  const selector=name+'['+column+']';
  const {calculatedColumnFormula:calculated,totalsRowFormula:total}=current.columns[1];
  assert.equal(total.text,'  SUM('+selector+')+SUM('+qualified+')  ');
  assert.equal(calculated.text,'  SUM('+qualified+')+N("SampleData[Units]")  ');
  for(const entry of [total,calculated]){
    assert.equal(entry.array,false);
    assert.equal(entry.xmlSpace,mode);
  }
  const xml=strFromU8(pkg[table]);
  for(const tag of ['calculatedColumnFormula','totalsRowFormula'])
    assert.ok(xml.includes('<'+tag+(mode?' xml:space="'+mode+'"':'')+'>'));
  assert.ok(xml.includes(extraXml));
  assert.ok(xml.includes('<!--owner-->'));
  assert.ok(strFromU8(pkg[named]).includes('<!--scope-->'));
  const list=refs(doc);
  assert.equal(list.find(o=>o.address.name==='ScopedTotal').address.formula,'SUM('+selector+')');
  assert.equal(list.find(o=>o.address.name==='ProtectedExternal').address.formula,"SUM('[2]Other'!SampleData[Units])");
  assert.equal(list.find(o=>o.kind==='chart-series').address.valueFormula,selector);
  assert.deepEqual(list.find(o=>o.kind==='format'&&o.address.ranges[0]==='Q2').address.formulas,['SUM('+selector+')>1']);
 });
 verify('SampleData','Units','G1:H4');
 b.apply({kind:'sheet.updateTable',sheetId:report,tableId,name:'Totals',range:'G1:H6'});
 verify('Totals','Units','G1:H6');
 b.apply({kind:'sheet.manageStructuredTable',sheetId:report,tableId,action:'rename-column',column:0,name:'Cases'});
 verify('Totals','Cases','G1:H6');
 assert.ok(b.undo());
 verify('Totals','Units','G1:H6');
 assert.ok(b.redo());
 verify('Totals','Cases','G1:H6');
});

test('C-059 a missing sheet is distinct from a quoted literal and a UTF-16 custom worksheet remains untouched',t=>{
 const bytes=sample(54);
 const opaque='customXml/estuary-notes.data';
 const original=unzipSync(bytes)[opaque];
 assert.ok(original?.length);
 const book=open('calibration.xlsx',bytes);
 t.after(()=>book.close());
 const missing="'Missing sheet'!$Z$2";
 addName(book,'LostStation',missing);
 addName(book,'TextOnly','"'+missing+'"');
 addName(book,'Calibration',"'Field Notes'!$Z$2");
 const check=address=>copies(book,(doc,parts)=>{
   assert.deepEqual(parts[opaque],original);
   const names=refs(doc).filter(o=>o.kind==='name');
   assert.equal(names.find(o=>o.address.name==='Calibration').address.formula,address);
   const lost=names.find(o=>o.address.name==='LostStation');
   const issues=diag(doc).filter(o=>o.kind==='formula-reference'&&o.code===issueCode);
   assert.equal(issues.length,1);
   assert.equal(issues[0].sourceNodeId,lost.id);
   assert.equal(missing.slice(issues[0].offset,issues[0].end),"'Missing sheet'!");
 });
 check("'Field Notes'!$Z$2");
 book.apply({kind:'workbook.renameSheet',sheetId:target,name:'Station Log'});
 check("'Station Log'!$Z$2");
 book.apply({kind:'sheet.insertRows',sheetId:target,beforeRow:1,count:2});
 check("'Station Log'!$Z$4");
 assert.ok(book.undo());
 check("'Station Log'!$Z$2");
});
