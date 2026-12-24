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
import { test } from 'node:test';
import { documentCheck, buildId } from '../document-check.mjs';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { sha as hash } from '../xlsx-function-roundtrip.mjs';
import assert from 'node:assert/strict';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

test('Separate manually hidden and filtered rows after reopening each compiler output', t => {
  const check=documentCheck('xlsx', 'filter-revisions');
  const directory=check.output;
  const name='xlsx-57-retention-fill-series.xlsx',root=check.fixtures;
  const raw=readFileSync(join(root,name)),s=open(name,raw),sheetId='workbook:sheet:2';
  t.after(()=>s.close());
  const facts={name,original:hash(raw),build:buildId(),steps:[]};
  const state=session=>{
    const current=session.readWorkbookView({view:'workbench'}).workbook.sheets.find(item=>item.id===sheetId);
    const sheet=session.ast().worksheets.get(sheetId);
    const cells=['C3','C5','C6'].map(cell=>{
      const entry=session.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
      return [entry.valueKind,entry.value,entry.formula?.text??null];
    });
    return {hidden:sheet.rows.filter(row=>row.hidden).map(row=>row.index),cells,
      manual:current.manualHiddenRows,filtered:current.filteredHiddenRows??[],unknown:current.unattributedHiddenRows,
      criteria:sheet.autoFilter?.columns.find(column=>column.columnId===2)?.criteria??null};
  };
  const edit=command=>{
    const before=state(s);
    assert.ok(s.apply(command).changed);
    const after=state(s);
    assert.ok(s.undo());assert.deepEqual(state(s),before);
    assert.ok(s.redo());assert.deepEqual(state(s),after);
    facts.steps.push({command,after});
    return after;
  };
  const set=(cell,value,formula)=>({kind:'sheet.setCell',sheet:sheetId,cell,value,...formula&&{formula:{kind:'normal',text:formula}}});
  const clear={kind:'sheet.setAutoFilterColumn',reference:'A1:C6',sheetId,columnId:2,criteria:null,clearFilteredRows:true};
  const initial=state(s);
  assert.deepEqual(initial.criteria.values,['Ready']);
  assert.deepEqual(initial.unknown,[4]);
  const manual=edit({kind:'sheet.setRowProperties',sheetId,row:5,hidden:true});
  assert.deepEqual(manual.manual,[5]);
  edit(set('C3',null));
  edit(set('C5','','""'));
  const both=edit(set('C6',' '));
  assert.deepEqual(both.manual,[5]);
  assert.deepEqual(both.filtered,[3,4,5,6]);
  assert.deepEqual(both.cells,[['blank',null,null],['formulaString','','""'],['inlineString',' ',null]]);
  const done=edit(clear);
  assert.deepEqual(done.hidden,[4,5]);
  assert.deepEqual(done.manual,[5]);
  assert.deepEqual(done.filtered,[]);
  assert.equal(done.criteria,null);
  facts.copies=[];
  for(const mode of ['incremental','full']){
    const file=mode+'.xlsx',path=join(directory,file);
    writeFileSync(path,s.compile({mode}).bytes);
    const saved=readFileSync(path);
    const again=open(file,saved);
    const cold=state(again);
    assert.deepEqual(cold.cells,done.cells);
    assert.deepEqual(cold.hidden,done.hidden);
    assert.equal(cold.criteria,null);
    assert.ok(again.apply({kind:'sheet.setRowProperties',sheetId,row:5,hidden:false}).changed);
    assert.deepEqual(state(again).hidden,[4]);
    assert.ok(again.undo());assert.deepEqual(state(again).hidden,[4,5]);
    again.close();
    facts.copies.push({file,output:hash(saved),cold});
  }
  assert.equal(hash(readFileSync(join(root,name))),facts.original);
  writeFileSync(join(directory,'visibility.json'),JSON.stringify(facts,null,2)+'\n');
  console.log(both,done);
});
