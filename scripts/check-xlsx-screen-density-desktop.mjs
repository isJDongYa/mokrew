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
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {homeFixtures};

export async function checkScreenDensity(ctx) {
  const t=await homeTools(ctx,'grid-density');
  const {click,select,grid,ui,shot,wait,frame,evaluate}=t;
  await ctx.resize(1728,1000);await frame();
  const label=caption=>'.worksheet-grid-controls button[aria-label="'+caption+'"]';
  await click('.document-ribbon [data-office-tab="view"]');await click(label('100%'));await select('H4');
  const measure=async()=>{
    await wait(grid+' td[data-cell="H4"]');await frame();
    return evaluate(`(()=>{
      const g=${ui(grid)},view=g.querySelector('.worksheet-scroll'),b=view.getBoundingClientRect();
      const scale=b.width/view.offsetWidth;
      const cells=Array.from(g.querySelectorAll('td[data-cell]')).filter(c=>{
        const r=c.getBoundingClientRect();return r.bottom>b.y&&r.right>b.x&&r.x<b.x+view.clientWidth*scale&&r.y<b.y+view.clientHeight*scale;
      });
      const cell=name=>g.querySelector('td[data-cell="'+name+'"]');
      const xy=name=>{const r=cell(name).getBoundingClientRect();return [r.x-b.x,r.y-b.y,r.width,r.height]};
      const ctx=document.createElement('canvas').getContext('2d');
      const fonts=['Arial','Carlito','Calibri','Helvetica','Times New Roman','Liberation Sans','monospace'].map(n=>{
        ctx.font='11pt "'+n+'",Arial';
        const m=ctx.measureText('0123456789');
        return {family:n,digit:m.width/10,ascent:m.fontBoundingBoxAscent,descent:m.fontBoundingBoxDescent,font:ctx.font};
      });
      const inch=document.createElement('span');inch.style.cssText='width:1in;height:1in;position:absolute;visibility:hidden';
      document.body.append(inch);const dpi=inch.getBoundingClientRect().width;inch.remove();
      const extents=cells.map(c=>[Number(c.dataset.column),Number(c.dataset.row)]);
      return {selected:g.querySelector('.worksheet-active-cell').dataset.cell,ratio:devicePixelRatio,dpi,fonts,
        sheetZoom:getComputedStyle(g).zoom,viewportScale:visualViewport.scale,screen:[innerWidth,innerHeight],
        frame:[b.x,b.y,b.width,b.height],paneScale:scale,body:[view.clientWidth*scale,view.clientHeight*scale],below:innerHeight-b.bottom,
        right:Math.max(...extents.map(p=>p[0])),bottom:Math.max(...extents.map(p=>p[1])),
        cells:Object.fromEntries(['A1','A2','A3','A4','F4','G4','H4'].map(n=>[n,xy(n)]))};
    })()`);
  };
  const original=await measure();
  const sheet=(await t.preview('workbench')).workbook.sheets[0];
  const {columnDigitWidth,defaultRowHeight,defaultColumnWidth,baseColumnWidth,columns}=sheet.layout;
  const layout={columnDigitWidth,defaultRowHeight,defaultColumnWidth,baseColumnWidth,columns};
  console.log('density',JSON.stringify({layout,original}));await shot('xlsx-screen-normal');
  assert.equal(original.dpi,96);assert.equal(original.sheetZoom,'1');assert.equal(original.viewportScale,1);
  assert.equal(original.selected,'H4');assert.ok(original.ratio>0);
  if(process.platform==='darwin'&&original.ratio===1){
    const c=original.cells;
    assert.ok(Math.abs(c.A1[2]-636)<=2);assert.ok(Math.abs(c.H4[0]-723)<=2);
    assert.ok(Math.abs(c.A1[3]-38)<=1);assert.ok(Math.abs(c.A3[3]-28)<=1);assert.ok(Math.abs(c.A4[3]-19)<=1);
    assert.equal(original.right,24);
  }
  // Align the visible pane as well as the outer window. The status and
  // formula bars belong to the workbench and are not part of the grid.
  await ctx.resize(1728,1000+718-Math.round(original.frame[3]));await frame();
  const matched=await measure();
  await shot('xlsx-screen-matched');
  if(process.platform==='darwin'&&original.ratio===1){
    assert.equal(matched.right,24);assert.equal(matched.bottom,35);
    assert.deepEqual(matched.cells,original.cells);
  }
  await ctx.resize(1728,1000);await frame();
  const value=async()=>(await t.read()).H4?.value??'';
  await ctx.pressEnter(t.bar,'Review');await t.roundtrip('','Review',value);await select('H4');
  const painted=await measure();assert.deepEqual(painted.cells,original.cells);
  await t.prove('U-O01',{layout,original,matched});
  await t.prove('U-O02',{layout,original,matched});
  await t.finish(async(native)=>{
    assert.equal(await value(),'Review');
    assert.equal(native.layout.defaultRowHeight,defaultRowHeight);assert.deepEqual(native.columnRanges,columns);assert.equal(native.layout.normalFont.name,"Carlito");assert.equal(native.layout.normalFont.size,11);
    const reopened=await measure();assert.deepEqual(reopened.cells,original.cells);
    return {cells:reopened.cells,columns};
  });
}
