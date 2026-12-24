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
import { join } from 'node:path';
import { xlsxPart, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'filter-refresh');

const home=checkFiles.fixtures;
const {refreshedFilter}=await xlsxPart('ast/filterRefresh.js');
const {xlsxIsoDateSerial}=await xlsxPart('spreadsheet/dateSerial.js');

function book(file,index){
  const name='xlsx-'+file+'.xlsx',input=readFileSync(join(home,name)),b=open(name,input,{preview:false});
  const id='workbook:sheet:'+index;
  const sheet=(session=b)=>session.ast().worksheets.get(id);
  const filter=sheet().autoFilter;
  const rule={kind:'sheet.setAutoFilterColumn',reference:filter.reference,sheetId:id,columnId:filter.columns[0].columnId};
  const apply={...rule,criteria:{kind:'reapply',asOf:'2026-12-16'}};
  const clear=(importedRowVisibility)=>b.apply({kind:'document.batch',commands:filter.columns.filter(c=>c.criteria).map(
    (c,i)=>({...rule,columnId:c.columnId,criteria:null,clearFilteredRows:true,...(!i&&importedRowVisibility?{importedRowVisibility}:{})}))});
  const set=(cell,value,formula)=>b.apply({kind:'sheet.setCell',sheet:id,cell,value,...(formula?{formula:{kind:'normal',text:formula}}:{})});
  const state=(s=b)=>({hidden:sheet(s).rows.filter(r=>r.hidden).map(r=>r.index),filter:sheet(s).autoFilter});
  const compare=()=>{
    const expected=state();
    for(const mode of ['incremental','full']){
      const {bytes,report}=b.compile({mode});
      if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
      const saved=open(name,bytes,{preview:false});
      try{assert.deepEqual(state(saved),expected);}finally{saved.close();}
    }
  };
  return {b,state,set,compare,clear,apply,refresh:()=>b.apply(apply).changed};
}

test('L090 • imported flags, both closed endpoints and one literal space',()=>{
  const {b,state,set,compare,clear,refresh}=book('29-pressure-register-filters',1);
  try{
    set('D5','Hold');
    assert.ok(refresh());
    assert.deepEqual(state().hidden,[2,5,6,7,8,11,12,14,16,18,21]);
    assert.equal(refresh(),false);
    set('F9',60);set('D10',' ');set('F13',90);set('D15',null);set('F15',59.95);
    assert.ok(refresh());
    assert.deepEqual(state().hidden,[2,5,6,7,8,10,11,12,14,15,16,18,21]);
    compare();
    const before=state();
    clear();
    // Unknown-origin rows stay hidden unless explicitly identified as filtered.
    assert.deepEqual(state().hidden,[2,6,7,8,11,12,14,16,18,21]);
    compare();assert.ok(b.undo());assert.deepEqual(state(),before);
    for(const filtered of [[2],[5],[8,8],[100]]){
      assert.throws(()=>clear({manual:[14],filtered}));
      assert.deepEqual(state(),before);
    }
    clear({manual:[14],filtered:[7,8,11,12,16,18]});
    assert.deepEqual(state().hidden,[2,6,14,21]);
    assert.equal(state().filter.columns.length,0);
    assert.ok(b.undo());assert.deepEqual(state(),before);assert.ok(b.redo());
    compare();
  }finally{b.close();}
});

test('L126 • value list excludes a blank, a formula returning empty text and a space',()=>{
  const {b,state,set,compare,clear,refresh}=book('57-retention-fill-series',2);
  try{
    set('C2','Excluded');refresh();
    assert.deepEqual(state().hidden,[2,4]);
    set('C3',null);set('C5','','""');set('C6',' ');
    assert.equal(refresh(),false);assert.deepEqual(state().hidden,[2,3,4,5,6]);
    compare();clear();assert.deepEqual(state().hidden,[4]);assert.ok(b.undo());
    clear({manual:[],filtered:[4]});set('C2','Ready');assert.deepEqual(state().hidden,[]);compare();
  }finally{b.close();}
});

test('L158 • five rules, dynamic half-open intervals, icon and differential style',()=>{
  const {b,state,set,compare,apply,refresh}=book('89-priority-sorting-and-filters',2);
  try{
    const before=state();
    for(const wrong of [{...apply,reference:'A3:E6'},{...apply,criteria:{kind:'reapply',asOf:'2026-02-29'}}]){
      assert.throws(()=>b.apply(wrong));assert.deepEqual(state(),before);
    }
    set('D4',120);set('A4',46022);set('E4',46356);
    const dirty=state();
    assert.ok(refresh());assert.deepEqual(state().hidden,[5]);
    const rules=state().filter.columns.map(c=>c.criteria);
    assert.deepEqual(rules.slice(0,3),before.filter.columns.slice(0,3).map(c=>c.criteria));
    assert.equal(rules[3].filterValue,120);
    assert.deepEqual(rules[4],{kind:'dynamic',type:'lastMonth',value:46327,maximumValue:46357});
    assert.equal(refresh(),false);assert.ok(b.undo());assert.deepEqual(state(),dirty);assert.ok(b.redo());compare();
    for(const [cell,value,hidden] of [['E4',46357,true],['E4',46327,false],['A4',46023,true],['A4',45992,false],
                                      ['C4',0,true],['C4',90,false]]){
      set(cell,value);refresh();assert.deepEqual(state().hidden,hidden?[4,5]:[5],cell+'='+value);
    }
    compare();
  }finally{b.close();}
});

function refreshed(rule,values=[],date='2024-02-29',system='1900'){
  const cells=values.map((value,i)=>({row:i+2,column:2,content:{kind:'number',value}}));
  const filter={reference:'A1:B12',columns:[{columnId:1,criteria:rule}]};
  return refreshedFilter({cells},filter,date,system).filter.columns[0].criteria;
}
test('Rank, ties, average and removing stale caches on empty inputs',()=>{
  const top={kind:'top10',value:2,top:true,filterValue:100};
  assert.equal(refreshed(top,[1,7,7,8]).filterValue,7);
  assert.equal(refreshed({...top,top:false},[1,3,7,8]).filterValue,3);
  assert.equal(refreshed({...top,percent:true,value:50},[1,3,7,8]).filterValue,7);
  assert.equal(refreshed(top).filterValue,undefined);
  for(const type of ['aboveAverage','belowAverage']){
    const rule={kind:'dynamic',type,value:4};
    assert.equal(refreshed(rule,[1,3,5]).value,3);
    assert.equal(refreshed(rule,Array(6).fill(1)).value,1);
    assert.equal(refreshed(rule).value,undefined);
  }
});
test('Leap day, ISO bounds, quarter rollover and both workbook calendars',()=>{
  for(const system of ['1900','1904'])for(const [type,from,to] of [
    ['today','2024-02-29','2024-03-01'],['lastQuarter','2023-10-01','2024-01-01'],
    ['nextYear','2025-01-01','2026-01-01'],['yearToDate','2024-01-01','2024-03-01']
  ]){
    const rule={kind:'dynamic',type,valueIso:'2023-01-01T00:00:00',value:0};
    const current=refreshed(rule,[],'2024-02-29',system);
    assert.deepEqual([current.valueIso,current.maximumValueIso],[from+'T00:00:00',to+'T00:00:00']);
    assert.deepEqual([current.value,current.maximumValue],[xlsxIsoDateSerial(from,system),xlsxIsoDateSerial(to,system)]);
  }
});
