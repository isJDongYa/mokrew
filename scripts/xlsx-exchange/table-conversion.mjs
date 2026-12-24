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
import { xlsxReference } from '../xlsx-session.mjs';
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {blank,open,sheet as sheetId,range,set,read} from '../xlsx-function-roundtrip.mjs';

const runFiles=documentCheck('xlsx','table-conversion');
const fixtures=runFiles.fixtures;
const paired=xlsxReference('tables');
const page=s=>s.ast().worksheets.get(sheetId);
const styles=s=>s.ast().textResources.styles;
const action=(s,fields)=>s.apply({kind:'sheet.manageStructuredTable',sheetId,...fields});
const convert=(s,index=0)=>action(s,{action:'convert',tableId:page(s).tables[index].id});
const props=['color','backgroundColor','backgroundImage','fontWeight','fontFamily','fontSize','fontStyle',
  'borderLeft','borderRight','borderTop','borderBottom','textAlign','verticalAlign','whiteSpace','numberFormat'];
function appearance(s,include=()=>true) {
  const rows=s.preview().workbook.sheets[0].rows;
  return Object.fromEntries(rows.flatMap(row=>row.cells.filter(include).map(c=>{
    const paint={...c.style,...c.conditionalFormatting?.style};
    paint.backgroundImage??='none'; // Effective CSS default for solid fills.
    return [c.ref,{value:c.value,...Object.fromEntries(props.filter(k=>paint[k]!==undefined).map(k=>[k,paint[k]]))}];
  })));
}
function round(s,check,removed) {
  check(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    assert.ok(!Object.hasOwn(unzipSync(bytes),removed));
    const t=open('converted.xlsx',bytes);
    try{check(t);}finally{t.close();}
  }

}
function withFile(name,run,dir=fixtures) {
  const s=open(name,readFileSync(join(dir,name)));
  try{return run(s);}finally{s.close();}
}
const reviewCell=c=>c.column<=6&&c.row>=3&&c.row<=21;
const pairCell=c=>reviewCell(c)||c.column>=8&&c.column<=9&&c.row>=3&&c.row<=5;
const sheetState=s=>({
  rules:page(s).conditionalFormattingRules.map(r=>[r.ranges,r.operator,r.formulas,r.differentialStyle]),
  validation:page(s).dataValidations.map(v=>[v.ranges,v.type,v.formula1]),
  notes:page(s).comments.map(c=>[c.reference,c.author.name,c.text.text]),
  threads:page(s).reviewConversations.map(c=>[c.reference,c.messages.map(m=>m.text)]),
});

test('U-K13 · retain the header, band borders and live conditional formatting without changing shared records',()=>{
  withFile('xlsx-04-tables-validation-review.xlsx',s=>{
    const before=appearance(s,reviewCell),aux=sheetState(s);
    assert.equal(Object.keys(before).length,114);
    assert.equal(before.A3.backgroundColor,'#17685F');
    assert.equal(before.A3.borderLeft,'1px solid #46B1E1');
    assert.equal(before.A3.borderBottom,before.A3.borderLeft);
    assert.equal(before.C4.borderLeft,undefined);
    assert.equal(before.C4.borderTop,before.A3.borderBottom);
    assert.equal(before.C4.backgroundColor,'#FFFFFF');
    assert.equal(before.C16.backgroundColor,'#F9D4BC');
    const table=page(s).tables[0], prior=styles(s);
    const outside=page(s).cellPresentations.get('A22').effectiveStyleIndex;
    convert(s);
    const check=t=>{
      assert.equal(page(t).tables.length,0);
      assert.deepEqual(appearance(t,reviewCell),before);
      assert.deepEqual(sheetState(t),aux);
      assert.equal(page(t).cellPresentations.get('A22').effectiveStyleIndex,outside);
      for(const key of ['cellFormats','fonts','borders','fills','differentialFormats'])
        assert.deepEqual(styles(t)[key].slice(0,prior[key].length),prior[key]);
      const line=page(t).cellPresentations.get('A3').resolvedStyle.border.bottom;
      assert.equal(line.style,'thin');assert.equal(line.color.kind,'theme');assert.equal(line.color.index,4);
      assert.equal(line.color.rgb,'FF46B1E1');
    };
    round(s,check,table.partPath);
    assert.ok(s.undo());
    assert.equal(page(s).tables[0].name,table.name);
    assert.deepEqual(appearance(s,reviewCell),before);
    assert.deepEqual(styles(s).cellFormats,prior.cellFormats);
    assert.ok(s.redo());check(s);
    s.apply(set('C16',17));s.apply(set('C4',26));
    const changed=appearance(s,reviewCell);
    assert.equal(changed.C16.backgroundColor,'#FFFFFF');
    assert.equal(changed.C4.backgroundColor,'#F9D4BC');
    assert.equal(changed.C4.borderBottom,before.C4.borderBottom);
  });
});

test('U-K13 · preserve custom 2+1 band widths, the adjacent table, and explicit formatting',()=>{
  withFile('xlsx-51-intake-supplies-preset-styles.xlsx',s=>{
    const before=appearance(s),table=page(s).tables[1],other=page(s).tables[0];
    assert.equal(before.F3.backgroundColor,'#21475C');
    assert.deepEqual(['F4','F5','F6','F7'].map(ref=>before[ref].backgroundColor),
      ['#D4E7EC','#D4E7EC','#F3F8FA','#D4E7EC']);
    convert(s,1);
    round(s,t=>{
      assert.deepEqual(page(t).tables.map(x=>[x.name,x.range,x.style]),[[other.name,other.range,other.style]]);
      assert.deepEqual(appearance(t),before);
    },table.partPath);
  });
});

test('U-K13 · convert totals, stripe fills, and references while prioritizing direct fill, font, border and number format',()=>{
  const s=blank('totals.xlsx');
  try{
    s.apply(range('A1',[['Item','Units','Cost'],['A',2,1],['B',4,2],['C',5,3]]));
    action(s,{action:'create',range:'A1:C4',name:'Spares',header:true});
    const table=page(s).tables[0];
    action(s,{action:'totals',tableId:table.id,show:true,label:'Total',lastColumn:true});
    s.apply({kind:'sheet.setRangeStyle',sheetId,range:'B2',style:{
      font:{color:{kind:'rgb',rgb:'FF995611'},italic:true},
      fill:{pattern:'solid',foreground:{kind:'rgb',rgb:'FF883311'}},numberFormat:'0.00',
      border:{bottom:{style:'thick',color:{kind:'rgb',rgb:'FF11CCDD'}}}}});
    const before=appearance(s);
    assert.equal(before.A2.backgroundColor,'#DAE3F3');
    assert.equal(before.A3.backgroundColor,undefined);
    assert.equal(before.B2.value,'2.00');assert.equal(before.B2.backgroundColor,'#883311');
    assert.equal(before.B2.borderBottom,'3px solid #11CCDD');assert.equal(before.B2.fontStyle,'italic');
    assert.equal(before.C5.borderTop,'3px double #4472C4');
    convert(s);
    round(s,t=>{
      const after=appearance(t);
      for(const [ref,display] of Object.entries(before))assert.deepEqual(after[ref],display,ref);
      assert.equal(after.B5.borderTop,before.C5.borderTop);
      assert.equal(read(t,'C5').value,6);
      assert.match(read(t,'C5').formula.text,/\$C\$2:\$C\$4/);
    },table.partPath);
  }finally{s.close();}
});

test('U-K13 · sparse rows and absent cells use shared styles without shifting a following cell',()=>{
  const s=blank('sparse.xlsx');
  try{
    s.apply(range('A1',[['Item','Unit','Cost'],['A',2,1]]));
    s.apply(set('F800','outside'));
    s.apply(set('C1201','tail'));
    action(s,{action:'create',range:'A1:C1200',name:'Sparse',header:true});
    const table=page(s).tables[0];
    convert(s);
    round(s,t=>{
      assert.equal(page(t).cellPresentations.size,3602);
      assert.equal(read(t,'F800').value,'outside');assert.equal(read(t,'C1201').value,'tail');
      const at=ref=>page(t).cellPresentations.get(ref);
      assert.equal(at('B1200').effectiveStyleIndex,at('B2').effectiveStyleIndex);
      assert.notEqual(at('B1199').effectiveStyleIndex,at('B2').effectiveStyleIndex);
      assert.equal(at('C1200').resolvedStyle.border.right.style,'thin');
      assert.ok(styles(t).cellFormats.length<=10);
    },table.partPath);
  }finally{s.close();}
});

test('U-K13 · match External appearance for all 114 converted cells and all six cells of the second table',()=>{
  const reference=withFile('pairconverted.xlsx',s=>appearance(s,pairCell),paired);
  assert.equal(Object.keys(reference).length,120);
  withFile('pairrenamed.xlsx',s=>assert.deepEqual(appearance(s,pairCell),reference),paired);
  withFile('pair.xlsx',s=>{
    const table=page(s).tables[0];
    s.apply({kind:'sheet.updateTable',sheetId,tableId:table.id,name:'ReviewData'});
    assert.deepEqual(appearance(s,pairCell),reference);
    convert(s);
    round(s,t=>{
      assert.deepEqual(page(t).tables.map(x=>[x.name,x.range]),[['OtherTable','H3:I5']]);
      assert.deepEqual(appearance(t,pairCell),reference);
    },table.partPath);
  },paired);
});
