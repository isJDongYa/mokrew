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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const filename='xlsx-120-native-chart-relocation.xlsx';
export const xlsxChartSheetFixtures=[filename];
const grid='.worksheet-grid:not([hidden])';
const old='Local readings';
const sheet='Pressure chart sheet';
const original='Nearby stations';
const tab=name=>'.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const chart=name=>grid+' .worksheet-drawing[data-drawing-name='+JSON.stringify(name)+']';
const canvas='.worksheet-chartsheet-chart .office-chart';
const drawingRibbon='.document-ribbon [role=tab][data-office-tab="chartDesign"]';
const tool='.document-ribbon button[aria-label="移动图表"]';
const control='.form-popover input[aria-label="图表工作表名"]';

export async function checkXlsxChartSheet({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,hit,resize,
  project,savedChecklistSamples,host,mouseClick,ui,passed}) {
  const wait=(selector,caption)=>until(()=>evaluate('Boolean('+ui(selector)+')'),caption);
  const clickable=async(selector,caption)=>{
    await until(()=>evaluate(`new Promise(resolve=>{
      const entry=${ui(selector)};
      requestAnimationFrame(()=>requestAnimationFrame(()=>{
        if (!entry?.isConnected || entry!==${ui(selector)}) {resolve(false);return;}
        const bounds=entry.getBoundingClientRect();
        const target=document.elementFromPoint(bounds.left+bounds.width/2,bounds.top+bounds.height/2);
        resolve(!!target && entry.contains(target));
      }));
    })`),caption+' is displayed and hit-testable');
    await mouseClick(selector);
  };
  const model=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets;
  async function showStandalone(){
    await wait(tab(sheet)+'[data-sheet-kind="chartSheet"][aria-selected="true"]','native chart sheet active');
    await wait(canvas,'standalone chart is painted');
    const result=await model();
    assert.equal(result.at(-1).name,sheet);
    assert.deepEqual(result.at(-1).drawings[0].chart.plots[0].series[0].values,[12,24,18]);
  }

  await resize(1740,1000);
  await openOffice(filename,grid);
  await wait(chart(original)+' .office-chart','original embedded chart visible in the worksheet');
  await hit('enter worksheet edit mode','.document-mode[aria-label="编辑"]');
  await clickable(chart(original),'select the embedded native chart');
  await wait(drawingRibbon+'[aria-selected=true]','chart contextual ribbon is active');
  await clickable(tool,'move chart to a new chart sheet');
  await wait(control,'new chart sheet name is editable');
  await evaluate(`(()=>{const v=document.querySelector('.form-popover [aria-label="放置图表"]');v.value="new";v.dispatchEvent(new Event("change",{bubbles:true}))})()`);
  await evaluate(`(() => {const field=${ui(control)}; field.value=${JSON.stringify(sheet)}; field.dispatchEvent(new Event('input',{bubbles:true}));})()`);
  await clickable('.form-popover button[type=submit]:not(:disabled)','confirm native chart sheet relocation');
  await showStandalone();
  await shot('xlsx-120-native-standalone-chart-sheet');
  await clickable(tab(old),'view source worksheet after chart relocation');
  await wait(chart('Secondary view')+' .office-chart','secondary chart remains available on the source worksheet');
  assert.equal(await evaluate('Boolean('+ui(chart(original))+')'),false);
  const source=(await model())[0];
  assert.deepEqual(source.drawings.map(item=>item.name),['Secondary view']);
  await clickable(tab(sheet),'return to the chart sheet');
  await showStandalone();
  await saveDocument();
  const saved=join(project,filename);
  const zip=unzipSync(readFileSync(saved));
  const chartsheet=Object.keys(zip).find(part=>part.startsWith('xl/chartsheets/') && !part.endsWith('.rels'));
  assert.ok(chartsheet);
  assert.match(Buffer.from(zip[chartsheet]).toString(),/<chartsheet.*<drawing r:id="rIdDrawing1"/u);
  await reopenSavedOffice(filename,'.worksheet-tab');
  await clickable(tab(sheet),'reopen native chart sheet');
  await showStandalone();
  await shot('xlsx-120-native-chart-sheet-reopened');
  if(savedChecklistSamples) copyFileSync(saved,join(savedChecklistSamples,'xlsx120-native-chart-sheet-reopened.xlsx'));
  passed('XLSX-E255');
}
