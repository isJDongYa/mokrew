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
import {test} from 'node:test';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { planAdvancedSplit,sheetAdvancedSplit } = await installed('growth.document.xlsx/dist/ui/sheet-advanced-split.js');

const name='advanced-split.xlsx',options={preview:false},sheet='workbook:sheet:1',t=zh=>zh;
const read=s=>req=>s.readWorkbookView(req);
const plan=(s,fields)=>planAdvancedSplit(read(s),sheet,{mode:'fixed',range:'B4:B8',...fields},t);
const value=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell?.value??null;
const values=(s,refs)=>refs.split(' ').map(c=>value(s,c));
const contents=(s,range)=>read(s)({view:'foreign-clipboard',sheet,range}).content.cells;
const set=(startCell,values)=>({kind:'sheet.setRange',sheet,startCell,values});
const apply=(s,...commands)=>s.apply({kind:'document.batch',commands});
function roundTrip(s,verify){
  verify(s);
  for(const mode of ['incremental','full']){
    const reopened=open(name,s.compile({mode}).bytes,options);
    reopened.apply({kind:'workbook.recalculate'});
    verify(reopened);
    reopened.close();
  }
  s.close();
}

test('V020 fixed width shows all overwrites, retains right edge values and styles, and is one undoable operation',async()=>{
  const s=blank(name,options);
  apply(s,set('B4',[['nORTH pIER',20],['oUTER bAY',21],['tIDE bEACON',22],['nORTH pIER',23],['oUTER bAY',24]]),
    set('J5',[['unchanged']]),set('B9',[['unselected']]),
    {kind:'sheet.setCell',sheet,cell:'F4',value:null,formula:{kind:'normal',text:'C4+2'}},
    {kind:'sheet.setRangeStyle',sheetId:sheet,range:'C4:C8',style:{numberFormat:'0.00',font:{bold:true},fill:{pattern:'solid',foreground:{kind:'rgb',rgb:'FFFFCC80'}}}});
  const before=contents(s,'B4:K9');
  const result=await plan(s,{});
  assert.equal(result.range,'B4:K8');
  assert.equal(result.occupied,6);
  assert.deepEqual(result.rows.map(r=>r.range),['B4:J4','B5:I5','B6:K6','B7:J7','B8:I8']);
  assert.deepEqual(result.rows[0].occupied,['C4','F4']);
  assert.deepEqual(contents(s,'B4:K9'),before,'Preview is read-only');
  apply(s,...result.commands);
  const after=contents(s,'B4:K9');
  assert.deepEqual(after.map(c=>c.style),before.map(c=>c.style));
  s.undo();assert.deepEqual(contents(s,'B4:K9'),before,'undo restores data, formulas, styles and neighboring values');
  s.redo();assert.deepEqual(contents(s,'B4:K9'),after);
  roundTrip(s,saved=>{
    assert.deepEqual(values(saved,'B4 C4 D4 E4 F4 G4 H4 I4 J4'),[...'nORTHpIER']);
    assert.deepEqual(values(saved,'J5 K6 B9'),['unchanged','N','unselected']);
    const style=contents(saved,'C4')[0].style;
    assert.equal(style.numberFormat,'0.00');
    assert.equal(style.font.bold,true);
  });
});

test('V020 literal separators, consecutive delimiters, text resembling formulas and a custom target',async()=>{
  const s=blank(name,options);
  apply(s,set('A1',[['001|零.新，=2+3'],['ab::cd||🚲'],[null],['test']]),set('D3',[['preserve']]));
  const result=await plan(s,{range:'A1:A4',target:'D1',mode:'delimiter',delimiters:['|','.','，','::',';',',']});
  assert.equal(result.occupied,0);assert.equal(result.rows[2].range,'');
  apply(s,...result.commands);
  roundTrip(s,saved=>{
    assert.deepEqual(values(saved,'D1 E1 F1 G1 D2 E2 G2 D3 D4'),['001','零','新','=2+3','ab','cd','🚲','preserve','test']);
    assert.ok(!value(saved,'F2'));
    assert.equal(value(saved,'A1'),'001|零.新，=2+3');
    assert.equal(contents(saved,'G1')[0].formula,undefined);
  });
});

test('V020 type boundaries and Unicode graphemes are visible before applying',async()=>{
  const s=blank(name,options);
  apply(s,set('A1',[['Ab  001+!汉字z'],['É🚴🏽中A']]));
  const typed=await plan(s,{range:'A1',target:'B1',mode:'type'});
  assert.deepEqual(typed.rows[0].parts.map(p=>p.kind),['英文','空格','数字','符号','中文','英文']);
  apply(s,...typed.commands);
  const fixed=await plan(s,{range:'A2',target:'B2',width:2});
  apply(s,...fixed.commands);
  roundTrip(s,saved=>assert.deepEqual(values(saved,'B1 C1 D1 E1 F1 G1 B2 C2'),['Ab','  ','001','+!','汉字','z','É🚴🏽','中A']));
});

test('V020 multi-column and disjoint selections, invalid parameters and out-of-bounds output refuse to mutate the sheet',async()=>{
  const s=blank(name,options);
  apply(s,set('B4',[['abcd']]));
  const menu=sheetAdvancedSplit({label:([zh])=>zh,app:{act:fn=>fn()}},()=>({sheet,range:'B4',ranges:['B4','B7']}),read(s),async()=>assert.fail());
  await assert.rejects(menu.run(),/单列/u);
  await assert.rejects(plan(s,{range:'B4:C4'}),/单列/u);
  await assert.rejects(plan(s,{mode:'delimiter',delimiters:['','']}),/分隔符/u);
  await assert.rejects(plan(s,{width:0}),/整数/u);
  await assert.rejects(plan(s,{target:'XFD1'}),/边界/u);
  assert.equal(value(s,'B4'),'abcd');
  s.close();
});
