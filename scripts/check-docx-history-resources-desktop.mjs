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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
const { readChartWorkbookValues } = await installed('document/dist/drawing/chartWorkbook.js');
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {historySample,name,donor} from './docx-history-sample.mjs';

export const files=[name,donor];
export async function resourceHistory(c){
  const samples=join(c.mediaFixture,'__echoink_document_fixtures__','docx');
  const {source,media,sha,file,prepared,images,values,fonts,workbook,change,paragraphId,fontName,chartId,photoId}=historySample(samples);
  const path=join(c.project,name),t=probe(c,name),d=localDocxDriver(c);
  assert.notEqual(path,join(samples,name));
  assert.equal(sha(readFileSync(path)),sha(source));
  writeFileSync(path,prepared);
  if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,'input-'+name),prepared);
  const report={source:sha(source),media:sha(media),input:sha(prepared),events:[]};
  await t.open();
  const inspect=async(stage,n)=>{
    const status=await d.status();
    const drawing=async id=>(await t.read({scope:'drawings',id})).item;
    const image=await drawing(photoId),chart=await drawing(chartId);
    const heading=await t.read({scope:'paragraph',id:paragraphId});
    const run=heading.runs[0],series=chart.chart.plots[0].series[0];
    const {cursor,canUndo,canRedo,revision}=status;
    report.events.push({stage,n,cursor,canUndo,canRedo,revision,image:image.resourceId,
      values:series.values,font:run.asciiFont,bold:run.bold,italic:run.italic,workbook:chart.chart.workbook.partPath});
    t.report('resource-history',report);
    assert.equal(heading.text,'Gauge verification');
    assert.equal(image.resourceId,'word/media/'+file(n));
    assert.deepEqual(series.values,values(n));
    assert.equal(chart.chart.workbook.partPath,workbook);
    if(n){
      assert.equal(run.asciiFont,fontName);
      assert.equal(!!run.bold,!!(n&1));assert.equal(!!run.italic,!!(n&2));
    }
    if(stage!=='cold'){
      await d.observe('.document-ribbon:not([hidden]) button[aria-label="重做"]:'+(canRedo?'enabled':'disabled'));
      await c.until(async()=>{
        try {return (await t.read({scope:'page',page:1})).items.some(item=>item.paragraphId===paragraphId)}
        catch(e){if(!/布局|排版|页面|可见|分页/u.test(e.message))throw e}
      },'publish paper for revision '+revision);
    }
    return series.valueFormula;
  };
  const move=async(label,n)=>{
    const cursor=(await d.status()).cursor+(label==='撤销'?-1:1);
    await d.history(label);
    await c.until(async()=>(await d.status()).cursor===cursor,label+' grouped resource change');
    await inspect(label,n);
  };
  await inspect('initial',0);
  for(const i of [1,2,3,4]){
    await t.edit(change(i));await inspect('edit',i);
  }
  await c.shot('mixed-history');
  await move('撤销',3);await move('撤销',2);await move('重做',3);
  assert.ok((await d.status()).canRedo);
  await t.edit(change(9));await inspect('branch',9);
  assert.equal((await d.status()).canRedo,false);
  await move('撤销',3);await move('重做',9);
  await c.shot('mixed-branch');await t.reopen();
  const formula=await inspect('cold',9);
  const bytes=readFileSync(path),parts=unzipSync(bytes);
  assert.deepEqual(Object.keys(parts).filter(k=>k.startsWith('word/media/')),['word/media/'+file(9)]);
  assert.equal(sha(parts['word/media/'+file(9)]),sha(images[9]));
  assert.deepEqual(readChartWorkbookValues(parts[workbook],formula,3),values(9));
  for(const entry of fonts)assert.equal(sha(parts[entry.id]),entry.raw);
  assert.equal(sha(readFileSync(join(samples,name))),report.source);
  assert.equal(sha(readFileSync(join(samples,donor))),report.media);
  t.report('resource-history',{...report,fonts,saved:sha(bytes),workbook:sha(parts[workbook])});
  await c.shot('mixed-reopened');
  c.passed('TX-09');
}
