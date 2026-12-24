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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {select,open,source,clean} from '../docx-session-command.mjs';
import {book,chart,grid,overlay,tableCopy,layer,verifyPart,edit,initial,checkTable} from '../docx-chart-table.mjs';

for(const [operation,id] of [['insertColumn',0],['moveRowUp',12],['moveRowDown',30],['copyRow',1]]){
  select('drawing-table','D069',operation,()=>{
    const command=edit(operation,id);
    return {
      command,archive:true,parts:[layer],invalid:[
        edit(operation,'12'),edit(operation,-1),edit('moveRowUp',30),edit('moveRowDown',1),
        {...command,userShape:{...command.userShape,id:'45'}},{...command,userShape:{...command.userShape,expectedName:'old'}},
        {...command,userShape:{...command.userShape,name:'combined'}},
      ],
      async read({w,ui,query}){
        const value=clean(overlay(chart(w)));
        assert.deepEqual(value,clean(overlay(chart(ui))));
        assert.deepEqual(value,overlay((await query('charts',{id:'11'})).chart));
        return value;
      },
      verify(a,b){
        assert.deepEqual(a.value.map(v=>v.id),['45','46','47']);
        assert.deepEqual(a.value.slice(0,2),b.value.slice(0,2));
        const after=b.value.at(-1).table;
        assert.deepEqual(a.value.at(-1).table,initial);
        checkTable(initial,after,operation,id);
        return {operation,id,after};
      },
      inspect(bytes,input){return verifyPart(input,bytes)},
    };
  },tableCopy);
}
const bytes=readFileSync(join(source,book[0]));
test('D069 chart table preserves its identities across repeated edits and validates after reopening',async()=>{
  const session=open(book[0],tableCopy(bytes));
  const current=()=>grid(chart(session.ast().word));
  try{
    assert.deepEqual(current(),initial);
    for(const [kind,id] of [['insertColumn',0],['moveRowUp',12],['copyRow',30],['moveRowDown',30],['copyRow',1],['insertColumn',4294967295]]){
      const a=current(),input=session.save();
      assert.deepEqual(session.apply(edit(kind,id)).changedParts,[layer]);
      const b=current(),output=session.save();
      checkTable(a,b,kind,id);verifyPart(input,output);
      const cold=open(book[0],output);
      try{
        assert.deepEqual(grid(chart(cold.ast().word)),b);
        const report=await cold.validateSchema(undefined,layer);
        assert.equal(report.checkedParts,1);assert.equal(report.issueCount,0);
      }finally{cold.close()}
      assert.ok(session.undo());assert.deepEqual(current(),a);
      assert.ok(session.redo());assert.deepEqual(current(),b);
      assert.equal(session.state().format,'docx');
    }
  }finally{session.close()}
});
test('D069 cannot edit ambiguous identifiers, foreign table carriers or merged cells',()=>{
  for(const alter of [
    s=>s.replace('val="12"','val="30"'),s=>s.replace('val="4294967295"','val="4294967296"'),
    s=>s.replace('9D8B030D-','ED8B030D-'),s=>s.replace('0D108BD9-','0D108BD8-'),
    s=>s.replace('/2014/main','/2014/other'),s=>s.replace('/2006/table','/2006/other'),
    s=>s.replace('<a:tc>','<a:tc hMerge="1">'),
  ]){
    const s=open(book[0],tableCopy(bytes,alter));
    try{
      const ast=s.ast();
      assert.equal(grid(chart(ast.word)),undefined);
      assert.throws(()=>s.apply(edit('copyRow',1)));assert.equal(s.ast(),ast);
    }finally{s.close()}
  }
});
