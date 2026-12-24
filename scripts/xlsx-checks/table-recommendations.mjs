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
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import { createEmptyXlsxDocumentSession as empty, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'table-recommendations');
const name='xlsx-04-tables-validation-review.xlsx';
const original=readFileSync(resolve(checkFiles.fixtures,name));
const review=()=>open(name,original,{preview:false});
const sheets=s=>[...s.ast().worksheets.values()];
const address=s=>sheets(s).find(ws=>ws.name==='Review')??sheets(s)[0];
const table=s=>address(s).tables[0];
const source=(s,range='A3:F21')=>({sourceSheetId:address(s).id,sourceTableId:table(s).id,range});
const suggest=(s,range)=>s.readWorkbookView({view:'pivotSource',...source(s,range)});
const location='Sheet1';
const add={kind:'workbook.addSheet',name:location,position:0};
const pivot=(s,patch={})=>({kind:'sheet.createPivotTable',sheetId:'@new:'+location,name:'',...source(s),
  rowField:1,columnField:null,valueField:2,subtotal:'count',destination:'A3',...patch});
const report=s=>s.ast().workbook.advancedData.pivotTables[0];
const batch=(...commands)=>({kind:'document.batch',commands});
const edit=(s,action,props)=>s.apply({kind:'sheet.manageStructuredTable',sheetId:address(s).id,tableId:table(s).id,action,...props});
const read=(s,cell,sheet=address(s))=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet.id,cell}}).xlsx.cell.value;
const page=s=>sheets(s).find(ws=>ws.name===location);
function both(s,check){
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes,doc=open(name,bytes,{preview:false});
    try{check(doc,unzipSync(bytes))}finally{doc.close()}
  }
}

test('U-K07 hides and restores column labels without clearing source rows, applies a total to the last column only',()=>{
  const s=review();
  try{
    edit(s,'header',{show:false,clearLabels:true});
    assert.equal(table(s).range,'A4:F21');
    both(s,copy=>{
      assert.equal(table(copy).columns[0].name,'Record');
      assert.equal(read(copy,'A4'),'RV-1');
      assert.ok(!read(copy,'A3'));
      edit(copy,'header',{show:true});
      assert.equal(read(copy,'A3'),'Record');
    });
    s.undo();
    edit(s,'totals',{show:true,lastColumn:true,label:'汇总'});
    assert.equal(read(s,'F22'),18);
    assert.ok(!read(s,'C22'));
    assert.equal(suggest(s).cards[0].values.at(-1)[1],18);
    edit(s,'total-function',{column:2,function:'sum'});
    both(s,copy=>{
      assert.equal(read(copy,'F22'),18);
      assert.ok(Math.abs(read(copy,'C22')-397.8)<1e-9);
    });
  }finally{s.close()}
});

test('U-K12 aggregate previews read the selected AST table without writes and produce the same report on both compilation paths',()=>{
  const s=review();
  try{
    const before=s.ast();
    const recommendations=suggest(s);
    assert.equal(s.ast(),before);
    assert.equal(recommendations.table,'ReviewRecords');
    assert.deepEqual(recommendations.cards[0].values.slice(1),[['North Pier',6],['Outer Bay',6],['Tide Beacon',6],['总计',18]]);
    assert.deepEqual(recommendations.cards[1].values.at(-1),['总计',18]);
    assert.deepEqual(recommendations.cards[2].values,[['Severity','计数项:Reading'],[1,4],[2,4],[3,4],[4,3],[5,3],['总计',18]]);
    assert.deepEqual(recommendations.cards[3].values.at(-1),['总计',12,6,18]);
    s.apply(batch(add,pivot(s)));
    assert.equal(report(s).location.reference,'A3:B7');
    const check=doc=>{
      assert.equal(read(doc,'B7',page(doc)),18);
      assert.equal(doc.ast().workbook.advancedData.pivotCacheDefinitions[0].source.definedName,'ReviewRecords');
      const state=doc.readWorkbookView({view:'pivotRevision',cell:'B4',sheetId:page(doc).id});
      assert.equal(state.fields.length,6);
      assert.equal(read(doc,'C5'),17.6);
    };
    check(s);
    both(s,(copy,parts)=>{
      check(copy);
      assert.match(strFromU8(parts['xl/pivotCache/mokrewCache1.xml']),/worksheetSource name="ReviewRecords"/);
      copy.apply({kind:'sheet.setCell',sheet:address(copy).id,cell:'C5',value:null});
      copy.apply({kind:'sheet.refreshPivotCache',sheetId:page(copy).id,pivotId:report(copy).id});
      assert.equal(read(copy,'B7',page(copy)),17);
      assert.equal(read(copy,'A7',page(copy)),'总计');
    });
    s.undo();assert.equal(page(s),undefined);
    s.redo();check(s);
  }finally{s.close()}
});

test('U-K12 a bound report follows a renamed table, then a converted range excluding totals',()=>{
  const s=review();
  try{
    s.apply(batch(add,pivot(s)));
    s.apply({kind:'sheet.updateTable',sheetId:address(s).id,tableId:table(s).id,name:'Survey'});
    const cache=doc=>doc.ast().workbook.advancedData.pivotCacheDefinitions[0].source;
    both(s,copy=>assert.equal(cache(copy).definedName,'Survey'));
    edit(s,'totals',{show:true,lastColumn:true,label:'汇总'});
    edit(s,'convert');
    both(s,copy=>{
      assert.equal(cache(copy).definedName,undefined);
      assert.equal(cache(copy).sheetName,'Review');
      assert.equal(cache(copy).reference,'A3:F21');
      copy.apply({kind:'sheet.refreshPivotCache',sheetId:page(copy).id,pivotId:report(copy).id});
      assert.equal(read(copy,'B7',page(copy)),18);
    });
    s.undo();assert.equal(cache(s).definedName,'Survey');
  }finally{s.close()}
});

test('U-K12 reject unrelated or changed table source, ambiguous binding or existing target and roll back the new sheet',()=>{
  const s=review();
  try{
    for(const cmd of [batch(add,pivot(s,{sourceTableId:'other'})),batch(add,pivot(s,{range:'A3:E20'})),
      batch(add,pivot(s,{sheetId:'@new:Review'})),pivot(s),batch({...add,name:'Review'},pivot(s)),
      batch(add,pivot(s,{querySource:{}}))]){
      const ast=s.ast();
      assert.throws(()=>s.apply(cmd));
      assert.equal(s.ast(),ast);
    }
  }finally{s.close()}
});

test('U-K12 a native chart and cross-tab can share the new sheet, and are undone together',()=>{
  const s=review();
  try{
    const chart={kind:'sheet.createPivotChart',sheetId:'@new:'+location,cell:'A3',name:'Review totals',title:'Review totals',
      chartType:'bar',anchor:{kind:'oneCell',width:320,height:204,from:{row:3,column:6,rowOffset:0,columnOffset:0}}};
    s.apply(batch(add,pivot(s,{columnField:3,valueField:0}),chart));
    both(s,(doc,parts)=>{
      assert.equal(read(doc,'D8',page(doc)),18);
      assert.ok(Object.keys(parts).some(path=>path.startsWith('xl/charts/')&&path.endsWith('.xml')));
    });
    s.undo();assert.equal(page(s),undefined);
  }finally{s.close()}
});

test('U-K12 text-only sources support count, insufficient or empty fields offer no fabricated analysis',()=>{
  const s=empty(name,{preview:false});
  try{
    const id=address(s).id;
    s.apply({kind:'sheet.setRange',sheet:id,startCell:'A1',values:[['Stage','Gauge'],['Ready','A'],['Ready','B']]});
    s.apply({kind:'sheet.manageStructuredTable',sheetId:id,action:'create',name:'Stages',range:'A1:B3',header:true});
    const picks=suggest(s,'A1:B3');
    assert.ok(picks.cards.length>0&&picks.cards.every(c=>c.subtotal==='count'));
    assert.equal(picks.cards[0].values.at(-1)[1],2);
    for(const cell of ['B2','B3'])s.apply({kind:'sheet.setCell',sheet:id,cell,value:null});
    assert.throws(()=>suggest(s,'A1:B3'),/至少两列/);
  }finally{s.close()}
});
