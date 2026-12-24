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
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {readFileSync as read,writeFileSync} from 'node:fs';
const { sheetTextFont,sheetCellPresentation } = await installed('xlsx-shared/dist/text-layout.js');

const name='arch07-display-4f156944c48d.xlsx';
export const layoutValueFixtures=[name];
const sha=b=>createHash('sha256').update(b).digest('hex');
export async function checkValueLayout({activeDocument,host,openOffice,resize,tree,evaluate,ui,project,shot,savedChecklistSamples}){
  await resize(1710,956);
  await openOffice(name,'.worksheet-grid:not([hidden])');
  const sheet='workbook:sheet:1',id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const before=await status(),original=sha(read(join(project,name)));
  const preview=async request=>(await host.runtime.dispatch('document.preview',{id,...request})).content;
  const model=await preview({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:2,columnCount:7});
  const rows=model.rows.flatMap(row=>row.cells);
  const measurements=new Map(),trace=[];
  for(const ref of ['D1','D2','E1','E2','F1','F2','G1','G2']){
    const cell=rows.find(c=>c.ref===ref);
    const ast=(await preview({view:'xlsx-agent-ast',selector:{sheetId:sheet,scope:'cell',cell:ref}})).xlsx.cell;
    const painted=await evaluate(`(()=>{
      const target=${ui('.worksheet-grid td[data-cell="'+ref+'"]')};
      const zoom=Number(getComputedStyle(target.closest('.worksheet-grid')).zoom);
      const physical=target.getBoundingClientRect().width;
      return {width:physical/zoom,physical,zoom,text:target.querySelector('.worksheet-cell-text').textContent,
        overflow:target.dataset.cellDisplay==='width-overflow'};
    })()`);
    let plan;
    // Supply measured glyph widths, never the DOM's already formatted result.
    // This runs the same device-independent decision in the Node process.
    const absent=Symbol('uncached glyph');
    for(let attempts=0;attempts<96;attempts++){
      let pending;
      try{
        plan=sheetCellPresentation(cell,painted.width,(text,style)=>{
          const font=sheetTextFont(style),key=JSON.stringify([font,text]);
          if(!measurements.has(key)){pending={font,text,key,height:(style.fontSize??11)*4/3*1.15};throw absent}
          return measurements.get(key);
        });
        break;
      }catch(error){
        if(error!==absent)throw error;
        const width=await evaluate(`(()=>{
          const metrics=document.createElement('canvas').getContext('2d');
          metrics.font=${JSON.stringify(pending.font)};
          return metrics.measureText(${JSON.stringify(pending.text)}).width;
        })()`);
        measurements.set(pending.key,{width,height:pending.height});
      }
    }
    assert.ok(plan);
    const receipt={ref,astValue:ast.value,source:cell.rawValue,style:cell.style?.numberFormat,formatted:cell.value,
      planned:plan.value,kind:plan.kind,painted};
    console.log(ref,JSON.stringify(receipt));
    assert.equal(painted.text,plan.value,ref);
    assert.equal(painted.overflow,plan.kind==='width-overflow');
    trace.push(receipt);
  }
  const byRef=r=>trace.find(q=>q.ref===r);
  assert.equal(byRef('D2').painted.text,'1900-02-29');
  assert.equal(byRef('E1').kind,'compact');
  assert.equal(byRef('E2').kind,'compact');
  assert.ok(byRef('E2').planned.startsWith('-'));
  assert.equal(byRef('G1').planned,'-1254.56');
  assert.equal(byRef('F1').kind,'width-overflow');
  assert.equal(byRef('F2').kind,'width-overflow');
  assert.ok(byRef('G2').planned.length>byRef('E1').planned.length);
  assert.equal(byRef('E1').astValue,byRef('G2').astValue);
  const after=await status();
  assert.deepEqual([before.revision,before.cursor,before.dirty],[after.revision,after.cursor,false]);
  assert.equal(sha(read(join(project,name))),original);
  await shot('native-sheet-text-and-display');
  writeFileSync(join(savedChecklistSamples,'value-layout.json'),JSON.stringify({
    build:sha(read(join(tree,'tree-lock.json'))),name,original,revision:after.revision,trace,measurements:[...measurements],
  },null,2));
}
