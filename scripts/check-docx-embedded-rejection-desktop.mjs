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
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';

export const chartFiles=['docx-45-pressure-trends-during-drawdown.docx'];
const drawingId='11',chart='word/charts/inspection-pressure.xml',book='word/embeddings/Microsoft_Excel_Sheet1.xlsx';
const links='word/charts/_rels/inspection-pressure.xml.rels',worksheet='xl/worksheets/sheet1.xml';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const chartParts=parts=>[book,chart,links].map(path=>hash(parts[path]));
const pointValues=[42,39,52];
const title='Do not commit this chart title';
const update=args=>({kind:'word.updateChart',drawingId,...args});

export async function checkWithoutCalculation(ctx){
  const {activeDocument,host,ui,evaluate,until,shot,passed,project}=ctx;
  const name=chartFiles[0],file=join(project,name);
  const {test,d,start,reopen,capture}=sample(ctx,name,'embedded-rejection');
  const owner=host.runtime.tree.startById('mokrew.documents');
  const {formatEngine,createXlsx}=owner;
  owner.formatEngine=format=>format==='xlsx'?undefined:formatEngine(format);
  owner.createXlsx=()=>undefined;
  try {
    assert.equal(owner.formatEngine('xlsx'),undefined);
    assert.equal(owner.createXlsx(),undefined);
    // Leave the source chart cache intact. Its alternate series needs uncached C3.
    test.prepare((xml,parts)=>{
      const sheets=unzipSync(parts[book]);
      const before=strFromU8(sheets[worksheet]);
      const after=before.replace('<c r="C3" t="n"><v>35</v></c>','<c r="C3" t="n"><f>B3*2</f></c>');
      assert.notEqual(before,after);
      sheets[worksheet]=strToU8(after);
      parts[book]=zipSync(sheets);
      return xml;
    });
    await start();
    const expected=chartParts(unzipSync(readFileSync(file)));
    const native=async()=>host.runtime.tree.startById('mokrew.document.docx').get(await activeDocument()).native;
    const inspect=async(label,position,problem)=>{
      const drawing=await until(async()=>{
        const asset=(await d.word()).blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId===drawingId)?.image;
        return asset?.placement===position&&asset;
      },'read chart placement '+label);
      const [primary,secondary]=await Promise.all([0,1].map(async seriesIndex=>
        (await test.read({scope:'charts',id:drawingId,plotIndex:0,seriesIndex,offset:0,limit:3})).items.map(item=>item.value)));
      const shown=await until(()=>evaluate(`(()=>{
        const chart=${ui(label==='cold'?'.office-page .word-chart:has(img[alt="Valve pressure by batch"])':'.office-page [data-word-chart="11"]')};
        const picture=chart?.querySelector('img');
        const bounds=picture?.getBoundingClientRect();
        if(!picture?.complete||!bounds?.width||!bounds.height)return;
        return {name:picture.alt,x:bounds.left,y:bounds.top,width:bounds.width,height:bounds.height};
      })()`),'the chart is rendered from the embedded cache '+label);
      assert.equal(shown.name,'Valve pressure by batch');
      assert.deepEqual(primary,pointValues);
      assert.deepEqual(secondary,[35,35,35]);
      const s=await native();
      const digests=[book,chart,links].map(path=>hash(s.readPart(path)));
      assert.deepEqual(digests,expected);
      assert.equal(s.ast().embeddedWorkbooks?.length??0,0);
      const {relationshipId,partPath,placement,horizontalOffset,verticalOffset}=drawing;
      const placementState={relationshipId,partPath,placement,horizontalOffset,verticalOffset};
      if(position==='floating')assert.deepEqual([horizontalOffset,verticalOffset],[68,90]);
      await capture(label,{primary,secondary,placementState,shown,digests,problem,xlsx:!!owner.formatEngine('xlsx')});
      return placementState;
    };
    const before=await inspect('initial','inline');
    await shot('chart-before-move');
    await test.edit({kind:'word.setImageProperties',drawingId,placement:'floating',horizontalOffset:68,verticalOffset:90});
    const moved=await inspect('moved','floating');
    const s=await native(),ast=s.ast(),state=s.state(),current=await d.status();
    const bytes=hash(s.serialize());
    let problem;
    await assert.rejects(test.edit({kind:'document.batch',commands:[update({title}),update({embeddedSeries:{
      plotIndex:0,seriesIndex:0,valueFormula:"'Review Data'!$C$2:$C$4"}})]}),error=>{
      problem=error.message;
      return /command 2.*saved numeric value at C3/iu.test(problem);
    });
    assert.equal(s.ast(),ast);assert.deepEqual(s.state(),state);
    assert.equal(hash(s.serialize()),bytes);
    assert.equal((await d.status()).revision,current.revision);
    assert.deepEqual(await inspect('declined','floating',problem),moved);
    await shot('chart-declined');
    await d.history('撤销');
    assert.deepEqual(await inspect('undo','inline'),before);
    await d.history('重做');
    assert.deepEqual(await inspect('redo','floating'),moved);
    await reopen();
    assert.deepEqual(chartParts(unzipSync(readFileSync(file))),expected);
    assert.deepEqual(await inspect('cold','floating'),moved);
    await shot('chart-reopened');
    passed('DOCX-07-BR-05');
  } finally {
    owner.formatEngine=formatEngine;owner.createXlsx=createXlsx;
  }
}
