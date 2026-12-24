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
import { readFileSync,mkdirSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { strFromU8,unzipSync } from 'fflate';

export const sortFilterFixture = 'xlsx-89-priority-sorting-and-filters.xlsx';
export const ruleSummary = [
  ['A','date','2025-12'],['B','color','#DD873C'],['C','icon','3Arrows'],
  ['D','rank','105'],['E','dynamic','46023'],
];
export const sortOrder = ['Log-D','Log-C','Log-A','Log-H','Log-E'];
export const singleOrder = ['Log-E','Log-A','Log-C','Log-D','Log-H'];
const sheetId = index => 'workbook:sheet:'+index;
const sheet = (session,index) => session.ast().worksheets.get(sheetId(index));
export const readGridCells = (session,index) => new Map(sheet(session,index).cells.map(cell => [cell.reference,cell]));
const rawPart = (bytes,member) => strFromU8(unzipSync(bytes)[member]);
const sortConditions = (session) => sheet(session,1).sortState.conditions.map(condition => [condition.reference,condition.descending]);
export const hiddenRows = (session,index) => sheet(session,index).rows.filter(row=>row.hidden).map(row=>row.index);
export const sampleCriteria = [{kind:'values',values:[],dateGroups:[{year:2025,month:12,grouping:'month'}],blank:false,calendarType:'gregorian'},
  {kind:'color',differentialFormatId:0,cellColor:true},{kind:'icon',iconSet:'3Arrows',iconId:2},
  {kind:'top10',top:true,percent:false,value:1,filterValue:105},{kind:'dynamic',type:'lastMonth',value:45992,maximumValue:46023}];

export function verifyWorkbook(session,original,bytes) {
  const cells = readGridCells(session,1);
  assert.deepEqual(sortConditions(session),[['A4:A8',false],['B4:B8',true],['C4:C8',true]]);
  for (const [index,label] of sortOrder.entries()) {
    const row = index+4;
    assert.equal(cells.get('C'+row).content.value.text,label);
    assert.equal(cells.get('D'+row).formula.text,'B'+row+'*2');
    assert.equal(cells.get('D'+row).content.value,cells.get('B'+row).content.value*2);
    assert.equal(cells.get('E'+row).content.value.text,'External notes '+row);
  }
  assert.equal(cells.get('C4').styleIndex,5);
  assert.equal(cells.get('C7').styleIndex,6);
  assert.deepEqual(hiddenRows(session,3),[5,6]);
  assert.equal(readGridCells(session,3).get('C9').content.value,979);
  assert.deepEqual(sheet(session,2).autoFilter.columns.map(column => column.criteria),sampleCriteria);
  assert.equal(rawPart(bytes,'xl/worksheets/sheet2.xml'),rawPart(original,'xl/worksheets/sheet2.xml'));
  assert.match(rawPart(bytes,'xl/worksheets/sheet3.xml'),/<(?:\w+:)?colorFilter dxfId="1" cellColor="1"/u);
  assert.match(rawPart(bytes,'xl/styles.xml'),/FF72BB7F/u);
  assert.deepEqual(session.ast().parseDiagnostics,[]);
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-sort-filter');
  const runtime=join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(runtime,'session.js')).href);
  const {xlsxFilterVisibility}=await import(pathToFileURL(join(runtime,'ast/worksheetFilters.js')).href);
  const path=join(fixtures,sortFilterFixture);
  const source=readFileSync(path);
  function persist(name,bytes) {
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,name),bytes);
  }
  const sorting = {kind:'sheet.sortRange',sheetId:sheetId(1),range:'A3:D8',hasHeader:true};
  const filter = {kind:'sheet.setAutoFilterColumn',sheetId:sheetId(3),reference:'A3:C7',columnId:1};
  test('worksheet sort uses pinyin, numeric labels and stable ties independently of the host locale',()=>{
    const book=open(path,source);
    const labels=['已复核','待跟进','待复核','a10','A2','a2','待复核'];
    const sheet=sheetId(1);
    book.apply({kind:'sheet.setRange',sheet,startCell:'H21',values:labels.map((label,i)=>[label,i])});
    const order=()=> {
      const cells=readGridCells(book,1);
      return labels.map((_,i)=>cells.get('I'+(21+i)).content.value);
    };
    book.apply({kind:'sheet.sortRange',sheetId:sheet,range:'H21:I27',hasHeader:false,keys:[{column:1,order:'ascending'}]});
    assert.deepEqual(order(),[2,6,1,0,4,5,3]);
    book.undo();
    assert.deepEqual(order(),[0,1,2,3,4,5,6]);
  });
  test('reject even a partial overlap with a PivotTable created earlier in the same transaction',()=>{
    const book=open(path,source);
    const sheet=sheetId(1);
    book.apply({kind:'sheet.setRange',sheet,startCell:'H21',values:[['Site','Reading'],['Canal',1],['Harbour',2]]});
    const create={kind:'sheet.createPivotTable',sheetId:sheet,sourceSheetId:sheet,range:'H21:I23',
      rowField:0,columnField:null,valueField:1,subtotal:'sum',name:'Stations',destination:'K21'};
    const filter=reference=>({kind:'sheet.setAutoFilter',sheetId:sheet,filter:{reference,columns:[]}});
    const blocked=error=>error.code==='XLSX_PIVOT_FILTER';
    assert.throws(()=>book.apply({kind:'document.batch',commands:[create,filter('J20:K21')]}),blocked);
    assert(!readGridCells(book,1).get('K21'));
    book.apply(create);
    assert.throws(()=>book.apply({kind:'sheet.setAutoFilterColumn',sheetId:sheet,reference:'K21:L24',
      columnId:0,criteria:{kind:'values',values:['Canal']}}),blocked);
    assert.throws(()=>book.apply({kind:'sheet.filterRange',sheetId:sheet,range:'K21:L24',column:1,
      acceptedValues:['Canal'],hasHeader:true}),blocked);
    book.apply(filter('H21:I23'));
    assert.equal(book.ast().worksheets.get(sheet).autoFilter.reference,'H21:I23');
  });
  test('sorting preserves formula identities, style and label across native row permutations',()=>{
    const book=open(path,source);
    assert.throws(()=>book.apply({...sorting,keys:[{column:2,order:'ascending'},{column:2,order:'descending'}]}),/重复/u);
    assert.equal(book.state().revision,0);
    book.apply({...sorting,keys:[{column:2,order:'ascending'}]});
    assert.deepEqual([...readGridCells(book,1).values()].filter(cell=>cell.column===3&&cell.row>=4).map(cell=>cell.content.value.text),singleOrder);
    book.apply({...sorting,keys:[{column:1,order:'ascending'},{column:2,order:'descending'},{column:3,order:'descending'}]});
    book.apply({...filter,criteria:{kind:'color',cellColor:true},color:'#72bb7f'});
    const bytes=book.save();
    const saved=open(path,bytes);
    verifyWorkbook(saved,source,bytes);
    const visibility=xlsxFilterVisibility(sheet(saved,3),saved.ast().sharedStrings,saved.ast().conditionalStyles);
    assert.deepEqual([...visibility.manual],[5]);
    assert.deepEqual([...visibility.excluded],[6]);
    persist('xlsx-89-sort-and-color-reopened.xlsx',bytes);
    saved.apply({...filter,criteria:null});
    const cleared=open(path,saved.save());
    assert.deepEqual(hiddenRows(cleared,3),[5]);
    assert.equal(sheet(cleared,3).autoFilter.columns.length,0);
    cleared.close();
    saved.close();
    book.close();
  });
  test('color and conditional formatting allocate references in transaction order',()=>{
    const book=open(path,source);
    const condition={kind:'sheet.setConditionalFormattingRule',sheetId:sheetId(1),ranges:['B4:B8'],
      type:'expression',priority:1,formulas:['B4>20'],format:{fill:'#fff29a'}};
    book.apply({kind:'document.batch',commands:[
      {...filter,criteria:{kind:'color',cellColor:true},color:'#72bb7f'},condition,
    ]});
    const saved=open(path,book.save());
    assert.equal(sheet(saved,1).conditionalFormattingRules[0].dxfId,2);
    assert.equal(sheet(saved,3).autoFilter.columns[0].criteria.differentialFormatId,1);
    assert.deepEqual(hiddenRows(saved,3),[5,6]);
    saved.close();
    book.close();
  });
}
