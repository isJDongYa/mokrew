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
import { test } from 'node:test';
import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank } from '../xlsx-session.mjs';

const file = 'grid.xlsx', sheetId = 'workbook:sheet:1';
const agent = (s, scope, options = {}) => s.readWorkbookView({
  view: 'xlsx-agent-ast', selector: {scope, sheetId, ...options},
}).xlsx;
const read = (s, cell) => agent(s,'cell',{cell}).cell;
const action = (op,fields) => ({kind:'sheet.'+op,sheetId,...fields});
const edit = (s, op, fields) => s.apply(action(op,fields));
const set = (s, cell, value, formula) => s.apply({kind:'sheet.setCell',sheet:sheetId,cell,value,
  ...(formula && {formula:{kind:'normal',text:formula}})});
const style = (s, range, style) => edit(s,'setRangeStyle',{range,style});
const verifyBoth = (s, verify, opts={preview:false}) => {
  verify(s);
  for (const mode of ['incremental','full']) {
    const bytes = s.compile({mode}).bytes;
    const copy = open(file,bytes,opts);
    try { verify(copy); } finally { copy.close(); }
  }
};

const other='workbook:sheet:2';
const put=(s,sheet,cell,value,formula)=>s.apply({kind:'sheet.setCell',sheet,cell,value,...(formula &&
  {formula:{kind:'normal',text:formula}})});
const guards=(s,target,query,opts={})=>agent(s,'search',{query,target,locator:true,...opts});
const replace=hits=>({
  kind:'document.batch',preconditions:hits.map(hit=>hit.precondition),
  commands:hits.map(hit=>({kind:'sheet.setCell',sheet:hit.sheetId,cell:hit.reference,
    ...(!hit.matchedFormula?{value:hit.value.replace('Find','Keep')}:
      {value:null,formula:{kind:'normal',text:hit.formula.text.replace('+100','+200')}})}))
});

for(const preview of [true,false]) test('C-056 guarded search and replacement by value and formula, preview='+preview,()=>{
  const seed=blank(file);
  seed.apply({kind:'workbook.addSheet',name:'Other'});
  for(const id of [sheetId,other]){
    put(seed,id,'A1','Find 1');
    put(seed,id,'A2','Find 2');
    put(seed,id,'B1',null,'1+100');
    put(seed,id,'B2',null,'2+100');
  }
  const s=open(file,seed.serialize(),{preview});
  seed.close();
  const first=guards(s,'value','find');
  assert.equal(first.items.length,2);
  assert.deepEqual(first.items.map(hit=>hit.reference),['A1','A2']);
  assert.equal(first.items[0].precondition.locator,agent(s,'cell',{cell:'A1',locator:true}).precondition.locator);
  assert.equal(guards(s,'value','find',{limit:1,offset:1}).items[0].precondition.cell,'A2');
  assert.equal(guards(s,'value','find',{scanLimit:2}).items.length,1);
  assert.equal(agent(s,'search',{query:'find'}).items[0].precondition,undefined);
  const prior=s.ast(),batch=replace(first.items);
  s.apply(batch);
  verifyBoth(s,v=>{
    assert.deepEqual(['A1','A2'].map(c=>read(v,c).value),['Keep 1','Keep 2']);
    assert.equal(agent(v,'cell',{sheetId:other,cell:'A1'}).cell.value,'Find 1');
  });
  assert.ok(s.undo());
  assert.equal(s.ast(),prior);
  assert.throws(()=>s.apply(batch),{code:'XLSX_PRECONDITION'});
  assert.equal(s.ast(),prior);
  assert.ok(s.redo());
  const formulas=guards(s,'formula','+100');
  assert.equal(formulas.items.length,2);
  assert.equal(formulas.items.every(hit=>hit.matchedFormula),true);
  s.apply(replace(formulas.items));
  verifyBoth(s,v=>{
    assert.deepEqual(['B1','B2'].map(c=>read(v,c).value),[201,202]);
    assert.equal(read(v,'B2').formula.text,'2+200');
    assert.equal(agent(v,'cell',{sheetId:other,cell:'B1'}).cell.value,101);
  });
  assert.ok(s.undo());
  assert.deepEqual(['B1','B2'].map(c=>read(s,c).value),[101,102]);
  assert.throws(()=>guards(s,'value','find',{locator:'yes'}),TypeError);
  s.close();
});

test('C-056 same address and equal text cannot revive a hit after deleting and reinserting a row',()=>{
  const s=blank(file);
  set(s,'A1','Find 1');
  set(s,'A2','Find 2');
  const hit=guards(s,'value','find');
  const stale=replace(hit.items);
  edit(s,'deleteRows',{startRow:2,count:1});
  edit(s,'insertRows',{beforeRow:2,count:1});
  set(s,'A2','Find 2');
  const prior=s.ast();
  assert.throws(()=>s.apply(stale),{code:'XLSX_PRECONDITION'});
  assert.equal(s.ast(),prior);
  const current=guards(s,'value','find');
  const lastCondition=replace(current.items);
  lastCondition.preconditions[1]=hit.items[1].precondition;
  assert.throws(()=>s.apply(lastCondition),{code:'XLSX_PRECONDITION'});
  assert.equal(s.ast(),prior);
  s.apply(replace(current.items));
  assert.deepEqual(['A1','A2'].map(c=>read(s,c).value),['Keep 1','Keep 2']);
  assert.ok(s.undo());
  assert.equal(s.ast(),prior);
  s.close();
});

const smart=(s,accepted)=>s.readWorkbookView({view:'selection-smart-fill',sheet:sheetId,range:'B1:B7',accepted});
const suggestions=[{cell:'B2',value:'John'},{cell:'B3',value:'Lisa'},{cell:'B4',value:'Ann'}];
function smartBook(preview){
  const seed=blank(file);
  seed.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'A1',values:[
    ['Mary Chen','Mary'],['John Wang',null],['Lisa Zhang',null],['Ann Yang',null],
    ['Bob Lee',null],['Nina Xu',null],['Alice Bai',null],
  ]});
  edit(seed,'setRowProperties',{row:5,hidden:true});
  edit(seed,'mergeCells',{range:'B6:C6'});
  set(seed,'B7',null,'1+1');
  const s=open(file,seed.serialize(),{preview});
  seed.close();
  return s;
}

for(const preview of [true,false]) test('C-057 suggestions, cancel, conditional acceptance and stale writes, preview='+preview,()=>{
  const s=smartBook(preview),before=s.ast(),state=s.state();
  const plan=smart(s);
  assert.deepEqual(plan,{status:'ready',examples:1,proposals:suggestions});
  assert.deepEqual(smart(s,[]),{status:'cancelled',proposals:[]});
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
  assert.throws(()=>smart(s,[{cell:'A1',value:'forged'}]),TypeError);
  assert.throws(()=>smart(s,[suggestions[0],suggestions[0]]),TypeError);
  assert.equal(smart(s,[{cell:'B4',value:'forged'}]).command,undefined);
  assert.equal(s.ast(),before);
  const stale=smart(s,suggestions);
  set(s,'B2','manually filled');
  set(s,'A4','Anne Yang');
  const current=s.ast();
  assert.throws(()=>s.apply(stale.command),{code:'XLSX_PRECONDITION'});
  assert.equal(s.ast(),current);
  const fresh=smart(s,suggestions);
  assert.deepEqual(fresh.skipped,[{cell:'B2',reason:'occupied'},{cell:'B4',reason:'changed'}]);
  assert.deepEqual(fresh.proposals,[suggestions[1]]);
  assert.equal(s.ast(),current);
  s.apply(fresh.command);
  verifyBoth(s,v=>{
    assert.equal(read(v,'B2').value,'manually filled');
    assert.equal(read(v,'B3').value,'Lisa');
    assert.equal(read(v,'B4').value??null,null);
    assert.equal(read(v,'B5').value??null,null);
    assert.equal(read(v,'B6').value??null,null);
    assert.equal(read(v,'B7').formula.text,'1+1');
  });
  assert.ok(s.undo());
  assert.equal(s.ast(),current);
  assert.ok(s.redo());
  assert.equal(read(s,'B3').value,'Lisa');
  s.close();
});

test('C-057 protection changes between preview and acceptance, including a blank inheriting its column style',()=>{
  const s=smartBook(false);
  style(s,'D1',{protection:{locked:false}});
  edit(s,'setColumnProperties',{min:2,max:2,styleIndex:read(s,'D1').styleIndex});
  style(s,'B3',{protection:{locked:true}});
  const proposed=smart(s);
  assert.deepEqual(proposed.proposals,suggestions);
  edit(s,'setProtection',{protection:{sheet:true}});
  const prior=s.ast(),accepted=smart(s,proposed.proposals);
  assert.deepEqual(accepted.skipped,[{cell:'B3',reason:'protected'}]);
  assert.equal(accepted.command.commands.length,2);
  s.apply(accepted.command);
  verifyBoth(s,v=>{
    assert.equal(read(v,'B2').value,'John');
    assert.equal(read(v,'B3').value??null,null);
    assert.equal(read(v,'B4').value,'Ann');
  });
  assert.ok(s.undo());
  assert.equal(s.ast(),prior);
  s.close();
});
