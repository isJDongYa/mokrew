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
import { installed, documentCheck } from '../document-check.mjs';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import assert from 'node:assert/strict';
import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'outline-visibility');

const {outlineChange,retainedOutlineDetails}=
  await installed('growth.document.xlsx/dist/ui/sheet-outline-notice.js');
const sheetId='workbook:sheet:1';
const snapshot=s=>s.readWorkbookView({view:'workbench'}).workbook.sheets[0];
const outline=(axis,action,fields={})=>({kind:'sheet.setOutline',sheetId,axis,action,...fields});
function apply(s,command){
  const before=snapshot(s),change=outlineChange(before,command);
  assert.ok(change);
  s.apply(command);
  return retainedOutlineDetails(change,snapshot(s));
}
const run=(axis,first,last=first,cause='manual')=>({axis,first,last,cause});

for(const axis of ['row','column'])test('U-G40 '+axis+' level changes report only released hidden details',()=>{
  const file='levels.xlsx',s=blank(file,{preview:false});
  const hide=n=>s.apply(axis==='row'?{kind:'sheet.setRowProperties',sheetId,row:n,hidden:true}
    :{kind:'sheet.setColumnProperties',sheetId,min:n,max:n,hidden:true});
  hide(2);hide(4);hide(8);
  const group=(first,last)=>apply(s,outline(axis,'group',{first,last}));
  const outer=run(axis,2),inner=run(axis,4);
  assert.deepEqual(group(2,6),[outer,inner]);
  assert.deepEqual(group(3,5),[inner]);
  assert.deepEqual(apply(s,outline(axis,'showLevel',{level:1})),[outer,inner]);
  for(const mode of ['incremental','full']){
    const copy=open(file,s.compile({mode}).bytes,{preview:false});
    try{
      assert.deepEqual(apply(copy,outline(axis,'showLevel',{level:2})),[outer]);
      assert.deepEqual(apply(copy,outline(axis,'showLevel',{level:3})),[inner]);
      assert.deepEqual(apply(copy,outline(axis,'showLevel',{level:2})),[inner]);
      assert.deepEqual(apply(copy,outline(axis,'clear')),[outer,inner]);
      const layout=snapshot(copy).layout;
      const visible=n=>axis==='row'?!layout.rows.find(r=>r.row===n)?.hidden:
        !layout.columns.find(c=>c.min<=n&&c.max>=n)?.hidden;
      assert.deepEqual([2,3,4,5,6,8].map(visible),[false,true,false,true,true,false]);
    }finally{copy.close()}
  }
  s.close();
});

test('U-G40 existing flags are distinct from filter results and dual ownership',()=>{
  const name='xlsx-29-pressure-register-filters.xlsx';
  const bytes=readFileSync(resolve(checkFiles.fixtures,name));
  const s=open(name,bytes,{preview:true});
  s.apply({kind:'sheet.setRowProperties',sheetId,row:10,hidden:true});
  s.apply({kind:'sheet.setAutoFilterColumn',sheetId,columnId:3,reference:'B4:H18',criteria:{kind:'values',values:['Mira']}});
  const expected=[run('row',6,8,'unknown'),run('row',9,9,'filter'),run('row',10,10,'both')];
  const rows={first:5,last:10};
  assert.deepEqual(apply(s,outline('row','group',rows)),expected);
  assert.deepEqual(apply(s,outline('row','collapse',{...rows,level:1})),expected);
  for(const mode of ['incremental','full']){
    const copy=open(name,s.compile({mode}).bytes,{preview:true});
    try{
      assert.deepEqual(apply(copy,outline('row','clear')),expected);
      const after=snapshot(copy);
      assert.ok(after.manualHiddenRows.includes(10));
      assert.ok(after.filteredHiddenRows.includes(10));
      assert.ok(!after.layout.rows.find(r=>r.row===5).hidden);
    }finally{copy.close()}
  }
  s.close();
});

test('U-G40 unrelated sheets, non-outline edits and fully visible groups do not generate reminders',()=>{
  const current={id:sheetId,layout:{rows:[{row:10,hidden:true}]}};
  const group=outline('row','group',{first:2,last:6});
  const details=outlineChange(current,group);
  assert.deepEqual(retainedOutlineDetails(details,current),[]);
  assert.deepEqual(retainedOutlineDetails(details,{...current,id:'other'}),[]);
  assert.equal(outlineChange(current,{...group,sheetId:'other'}),undefined);
  assert.equal(outlineChange(current,{kind:'document.batch',commands:[group,{kind:'sheet.setCell'}]}),undefined);
});
