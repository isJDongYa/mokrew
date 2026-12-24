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
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'filter-controls');
const sheet='workbook:sheet:1';
const source=name=>open(name,readFileSync(join(checkFiles.fixtures,name)),{preview:false});
const page=b=>b.ast().worksheets.get(sheet);
const agent=(b,selector)=>b.readWorkbookView({view:'xlsx-agent-ast',selector:{sheetId:sheet,...selector}}).xlsx;
const cell=(b,ref)=>agent(b,{scope:'cell',cell:ref}).cell.value;
const rows=b=>agent(b,{scope:'sheet',limit:100}).items.filter(r=>r.hidden);
const criterion=b=>page(b).tables[0].filter.columns[0]?.criteria;
const series=(n,start=0)=>Array.from({length:n},(_,i)=>i+start);
function verify(b,check){
  check(b);
  for(const mode of ['incremental','full']){
    const {bytes,report}=b.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const reopened=open('saved.xlsx',bytes,{preview:false});
    try{check(reopened)}finally{reopened.close()}
  }
}
function review(run){
  const b=source('xlsx-04-tables-validation-review.xlsx');
  try{
    const tableId=page(b).tables[0].id,range='A3:F21';
    const apply=cmd=>b.apply({sheetId:sheet,...cmd});
    apply({kind:'sheet.updateTable',tableId,autoFilter:true});
    const filter=(criteria,extra={})=>apply({kind:'sheet.setAutoFilterColumn',tableId,reference:range,columnId:2,criteria,...extra});
    const view=()=>b.readWorkbookView({view:'filter-values',sheet,columnId:2,tableId});
    const sort=key=>apply({kind:'sheet.sortRange',tableId,range,hasHeader:true,keys:[{column:3,order:'ascending',...key}]});
    const visible=session=>series(18,4).filter(n=>!rows(session).some(r=>r.row===n));
    run({b,filter,apply,view,sort,visible});
  }finally{b.close()}
}

test('table rank includes ties, keeps percent and recomputes the threshold with the changed record',()=>review(({b,filter,apply,view,visible})=>{
  assert.equal(view().header,'Reading');
  assert.equal(view().choices.length,18);
  apply({kind:'sheet.setCell',sheet,cell:'C9',value:26});
  assert.equal(view().choices.find(c=>c.key==='26').count,2);
  const top={kind:'top10',value:3,top:true,percent:false};
  filter(top);
  verify(b,t=>{
    assert.deepEqual(criterion(t),{...top,filterValue:26});
    assert.deepEqual(visible(t),[9,19,20,21]);
  });
  for(const invalid of [{value:0},{value:501},{value:1.1},{value:101,percent:true}]){
    assert.throws(()=>filter({...top,...invalid}));
    assert.deepEqual(visible(b),[9,19,20,21]);
  }
  filter({...top,value:10,top:false,percent:true});
  verify(b,t=>{
    assert.equal(criterion(t).filterValue,17);
    assert.deepEqual(visible(t),[4]);
  });
  assert.ok(b.undo());
  apply({kind:'sheet.setCell',sheet,cell:'C21',value:8});
  apply({kind:'sheet.setCell',sheet,cell:'C20',value:7});
  filter({kind:'reapply',asOf:'2026-12-16'});
  verify(b,t=>{
    assert.equal(criterion(t).filterValue,25.4);
    assert.deepEqual(visible(t),[9,18,19]);
  });
}));

test('dynamic average and value criteria intersect and clear independently',()=>review(({b,filter,apply,visible})=>{
  apply({kind:'sheet.setCell',sheet,cell:'C9',value:26});
  filter({kind:'dynamic',type:'aboveAverage'});
  assert.deepEqual(visible(b),[9,...series(8,14)]);
  filter({kind:'values',values:['Pending']},{columnId:3});
  verify(b,t=>{
    assert.equal(criterion(t).type,'aboveAverage');
    assert.equal(visible(t).length,7);
    for(const n of visible(t))assert.equal(cell(t,'D'+n),'Pending');
  });
  filter(null,{clearFilteredRows:true});
  verify(b,t=>assert.equal(visible(t).length,12));
}));

test('conditional fill and font take precedence over the direct cell style for filtering and stable sort',()=>review(({b,filter,view,visible,sort})=>{
  assert.deepEqual(view().colors,{fill:['#FFFFFF','#F9D4BC'],font:['#18354B','#7B3500']});
  for(const [cellColor,color] of [[true,'#F9D4BC'],[false,'#7B3500'],[true,'#FFFFFF']]){
    filter({kind:'color',cellColor},{color});
    verify(b,t=>assert.deepEqual(visible(t),color==='#FFFFFF'?series(12,4):series(6,16)));
    assert.ok(b.undo());
  }
  for(const [sortBy,color] of [['cellColor','#F9D4BC'],['fontColor','#7B3500']]){
    sort({sortBy,color});
    verify(b,t=>{
      assert.equal(cell(t,'C4'),24.2);
      assert.deepEqual(series(18,4).map(n=>cell(t,'A'+n)),[...series(6,13),...series(12,1)].map(i=>'RV-'+i));
    });
    assert.ok(b.undo());
    assert.equal(cell(b,'C4'),17);
  }
}));

test('Agent can inspect paginated row ownership, resolve an imported ambiguity and reopen without changing known hides',()=>{
  const b=source('xlsx-29-pressure-register-filters.xlsx');
  try{
    const sources=(session,n)=>rows(session).find(r=>r.row===n)?.hiddenSources;
    assert.deepEqual(sources(b,14),{manual:false,filtered:false,unknown:true,outline:false});
    const f=page(b).autoFilter,rule={kind:'sheet.setAutoFilterColumn',sheetId:sheet,reference:f.reference,columnId:f.columns[0].columnId};
    b.apply({...rule,criteria:{kind:'reapply',asOf:'2026-12-16'}});
    assert.equal(sources(b,6).manual,true);
    verify(b,t=>{
      const page2=agent(t,{scope:'sheet',offset:10,limit:10});
      const unknown=page2.items.find(r=>r.row===14).hiddenSources;
      assert.equal(unknown.unknown,true);
      assert.equal(unknown.filtered,true);
    });
    const resolution={manual:[14],filtered:[7,8,11,12,16,18]};
    const clear={...rule,criteria:null,clearFilteredRows:true,importedRowVisibility:resolution};
    assert.throws(()=>b.apply({...clear,criteria:{kind:'reapply',asOf:'2026-12-16'}}));
    assert.throws(()=>b.apply({...clear,importedRowVisibility:{manual:[14],filtered:[14]}}));
    b.apply({kind:'document.batch',commands:f.columns.filter(c=>c.criteria).map((c,i)=>i?
      {...rule,columnId:c.columnId,criteria:null,clearFilteredRows:true}:clear)});
    verify(b,t=>{
      assert.deepEqual(rows(t).map(r=>r.row),[2,6,14,21]);
      for(const n of [6,14])assert.deepEqual(sources(t,n),{manual:true,filtered:false,unknown:false,outline:false});
    });
  }finally{b.close()}
});
