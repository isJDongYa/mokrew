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
import { xlsxReference, createXlsxDocumentSession as open } from '../xlsx-session.mjs';
import { documentCheck } from '../document-check.mjs';
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync} from 'node:fs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';

const fixtures=documentCheck('xlsx','pivot-missing-items').fixtures;
const cases=xlsxReference('pivot');
const original='xlsx-63-pivot-chart-slicers-and-timeline.xlsx';
const input=join(fixtures,original);
const returned=join(cases,'p132a1-sanitized.xlsx');
const recompiled=join(cases,'p132fd-sanitized.xlsx');
const native=[750,300,300,112.5,30,0.4,750];
const error='#REF!';
const expected=[750,error,error,112.5,30,0.4,750];
const pending=expected.map(()=>'Pending');
const checks='workbook:sheet:17';
const command=value=>({kind:'sheet.setCell',sheet:checks,cell:'E2',value});
const raw=(b,address)=>b.ast().worksheets.get(checks).cells.find(c=>c.reference===address);
const labels=expected.map((_,i)=>'D'+(5+i));
const formulas=b=>labels.map(cell=>raw(b,cell).formula.text);
const read=(b,cell)=>b.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',cell,sheetId:checks}}).xlsx.cell.value;
const results=b=>labels.map(cell=>read(b,cell));
const report=b=>b.ast().workbook.advancedData.pivotTables.find(t=>t.name==='ShipmentCompact');
function checkCopies(book,values,before){
  const check=doc=>{
    assert.deepEqual(results(doc),values);
    assert.deepEqual(formulas(doc),before);
  };
  check(book);
  for(const mode of ['incremental','full']){
    const copy=open(original,book.compile({mode}).bytes);
    try{check(copy)}finally{copy.close()}
  }
}

for(const [kind,file] of [['source',input],['External edit',returned],['External save after full compile',recompiled]])
  test('B12 GETPIVOTDATA '+kind+' activates, undoes and redoes D5:D11 without rewriting pivot parts',t=>{
    const bytes=readFileSync(file);
    const b=open(original,bytes);
    t.after(()=>b.close());
    const [first,activated]=kind==='source'?[pending,native]:[expected,expected];
    assert.deepEqual(results(b),first);
    const table=report(b);
    assert.equal(table.location.reference,'B4:C9');
    assert.equal(table.rowAxis.items.length,kind==='source'?5:0);
    assert.equal(Boolean(table.rowAxis.missingItems),kind!=='source');
    const cache=b.ast().workbook.advancedData.pivotCacheDefinitions.find(c=>c.partPath===table.cachePartPath);
    assert.deepEqual(cache.records.rows.map(row=>row[table.dataFields[0].field]),[100,200,150,300]);
    const before=formulas(b);
    b.apply(command(0));
    checkCopies(b,pending,before);
    b.apply(command(1));
    checkCopies(b,activated,before);
    assert.ok(b.undo());
    checkCopies(b,pending,before);
    assert.ok(b.redo());
    checkCopies(b,activated,before);
    const parts=unzipSync(bytes),saved=unzipSync(b.compile({mode:'incremental'}).bytes);
    for(const p in parts)if(!p.endsWith('/')&&/^xl\/(?:pivotTables|pivotCache)\//u.test(p))assert.deepEqual(saved[p],parts[p],p);

  });

const pivot='xl/pivotTables/pivotTable1.xml';
const cache='xl/pivotCache/pivotCacheDefinition1.xml';
const records='xl/pivotCache/pivotCacheRecords1.xml';
const summary='xl/worksheets/sheet3.xml';
const query='xl/worksheets/sheet1.xml';
const variants=[
  ['ignore an incorrect formula cache',750,[query,'</f><v>750</v>','</f><v>999</v>']],
  ['honor a report-specific caption',750,[pivot,'dataCaption="Values"','dataCaption="Values" grandTotalCaption="合计"'],
    [summary,'<c r="B9" s="8" t="s"><v>29</v></c>','<c r="B9" s="8" t="inlineStr"><is><t>合计</t></is></c>']],
  ['a changed native cache and report total replace the saved 750',761,
    [records,'<r><x v="0"/><x v="0"/><x v="0"/>','<r><x v="0"/><x v="0"/><n v="111"/>'],
    [summary,'<v>750</v>','<v>761</v>']],
  ['a grouped item cannot be inferred from display text',error,[query,"'Compact report'!$B$4))","'Compact report'!$B$4,&quot;Department&quot;,&quot;East&quot;))"]],
  ['disabled row totals',error,[pivot,'autoFormatId="1"','autoFormatId="1" rowGrandTotals="0"']],
  ['disabled column totals',error,[pivot,'autoFormatId="1"','autoFormatId="1" colGrandTotals="0"']],
  ['wrong data heading',error,[summary,'<v>26</v>','<v>19</v>']],
  ['wrong total label',error,[summary,'<v>29</v>','<v>19</v>']],
  ['mismatched explicit caption',error,[pivot,'dataCaption="Values"','dataCaption="Values" grandTotalCaption="合计"']],
  ['stale report total',error,[summary,'<v>750</v>','<v>749</v>']],
  ['formula instead of a report total',error,[summary,'<v>750</v>','<f>750</f><v>750</v>']],
  ['invalid cache',error,[cache,'recordCount="4"','recordCount="4" invalid="1"']],
  ['empty record set',error,[cache,'recordCount="4"','recordCount="0"'],
    [records,/count="4">[\s\S]*<\/pivotCacheRecords>/u,'count="0"/>']],
  ['row item hidden by a filter',error,[pivot,'<item x="0"/>','<item x="0" h="1"/>']],
  ['explicitly empty axis',error,[pivot,'</rowFields>','</rowFields><rowItems count="0"/>']],
  ['non-additive aggregation',error,[pivot,'fld="2" baseField','fld="2" subtotal="average" baseField']],
  ['percentage instead of raw amount',error,[pivot,'fld="2" baseField','fld="2" showDataAs="percentOfTotal" baseField']],
  ['more than one data field',error,[pivot,'<dataFields count="1">','<dataFields count="2">'],
    [pivot,'</dataFields>','<dataField name="Second" fld="2"/></dataFields>']],
  ['ambiguous report width',error,[pivot,'ref="B4:C9"','ref="B4:D9"']],
];
for(const [scenario,answer,...edits] of variants)test('B12 missing rowItems · '+scenario,t=>{
  const parts=unzipSync(readFileSync(returned));
  for(const [part,from,to] of edits){
    const xml=strFromU8(parts[part]);
    const updated=xml.replace(from,to);
    assert.notEqual(updated,xml,scenario);
    parts[part]=strToU8(updated);
  }
  const b=open(original,zipSync(parts));
  t.after(()=>b.close());
  assert.ok(report(b));
  b.apply(command(0));
  assert.equal(read(b,'D5'),'Pending');
  b.apply(command(1));
  assert.equal(read(b,'D5'),answer);
  assert.equal(read(b,'D6'),error);
  assert.equal(read(b,'D7'),error);
});
