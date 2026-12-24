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
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
const sample=process.env.MOKREW_XLSX_GRID_RULER;
export const rulerFixtures=sample?[sample]:[];

// A calibration workbook has 19 explicit column widths, 27 row heights,
// a Normal typeface and a row of digits at A31. Keep published sizes in
// the file untouched while measuring the displayed cells and hit targets.
export async function checkSheetRuler(ctx){
  assert.ok(sample && /^[A-Za-z0-9-]+\.xlsx$/.test(sample),'Set MOKREW_XLSX_GRID_RULER to the test workbook');
  const t=await homeTools(ctx,'ruler',sample);
  await ctx.resize(1900,1090);await t.frame();await t.select('H20');
  const layout=async()=>(await t.preview('workbench')).workbook.sheets[0];
  const {grid,evaluate,ui}=t;
  const model=await layout();
  const declared=model.layout.rows.filter(row=>row.height!==undefined);
  const last=Math.max(...declared.map(row=>row.row))+1;
  const measure=async()=>{
    await t.wait(grid+' td[data-cell="S20"]');
    await t.wait(grid+' td[data-cell="H'+last+'"]');
    await t.frame();
    return evaluate(`(()=>{
      const g=${ui(grid)},pane=g.querySelector('.worksheet-panes');
      function dimension(cell,key){
        const node=g.querySelector('td[data-cell="'+cell+'"]'),r=node.getBoundingClientRect();
        if(cell==='H20'&&document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)?.closest('[data-cell]')?.dataset.cell!==cell)
          throw Error('selection centre missed the calibrated cell');
        return r[key];
      }
      return {dpr:devicePixelRatio,grid:getComputedStyle(g).zoom,pane:getComputedStyle(pane).zoom,
        columns:Array.from('ABCDEFGHIJKLMNOPQRST',c=>dimension(c+'20','width')),
        rows:Array.from({length:${last}},(_,i)=>dimension('H'+(i+1),'height'))};
    })()`);
  };
  const initial=await measure();assert.equal(initial.grid,'1');
  const normal=model.gridTypeface;
  assert.ok(normal?.size>0&&normal.name);
  assert.equal(model.layout.columns.length,19);
  const close=(actual,expected,limit)=>assert.ok(Math.abs(actual-expected)<=limit,actual+' != '+expected);
  if(last===28){
    close(initial.rows[26],86.4,1);
    close(initial.rows[22],43.2,1);
  }
  const digit=initial.columns[16]/17;
  for(const c of model.layout.columns)close(initial.columns[c.min-1],digit*c.width,1.1);
  for(const r of declared)close(initial.rows[r.row-1],Math.max(2,Math.round(Math.floor(r.height)*1.2)),0.05);
  await t.shot('grid-ruler');
  const read=async()=>(await t.read({sheet:'workbook:sheet:1',rowStart:20,rowCount:1,columnStart:8,columnCount:1})).H20?.value??'';
  await ctx.pressEnter(t.bar,'Units');await t.roundtrip('','Units',read);
  assert.deepEqual(await measure(),initial);
  await t.prove('ruler',{normal,initial,layout:model.layout});
  await t.finish(async native=>{
    assert.equal(native.layout.normalFont.name,normal.name);assert.equal(native.layout.normalFont.size,normal.size);
    assert.deepEqual(native.columnRanges,model.layout.columns);
    assert.deepEqual(native.rows.filter(r=>r.height!==undefined).map(r=>r.height),declared.map(r=>r.height));
    assert.equal(await read(),'Units');
    assert.deepEqual(await measure(),initial);
    return {normal,initial};
  });
}
