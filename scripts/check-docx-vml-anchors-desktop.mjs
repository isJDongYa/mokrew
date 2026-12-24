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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas,loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const filename='docx-82-vml-anchor-survey.docx';
const paper='.document-body .office-page[data-document-page="1"]:not(.word-measure):not([hidden])';
const addition='The archival survey positions were retained during review.';
const main='word/document.xml';
const oldTemplate='file:///C:/Archive/Observations%20Register.dot';
export const wordVmlAnchorFixtures=[filename];

export async function checkDocxVmlAnchors(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,click,valueOf,toggleMax,project,savedChecklistSamples,
    ui,call,waitForForm,passed }=context;
  const path=join(project,filename);
  const original=unzipSync(readFileSync(path));
  const picture=paper+' [data-word-vml-image="through-photo"]';
  const shape=(id,mode)=>paper+' [data-word-vml-shape="'+id+'"][data-word-wrap="'+mode+'"]';
  const shown=(selector,value)=>until(()=>evaluate(ui(selector)+'?.innerText.includes('+JSON.stringify(value)+')'),'paint '+value);
  const placed=[
    [shape('square-marker','square'),208,112],
    [picture+'[data-word-wrap="through"]',448.8,180],
    [shape('tight-marker','tight'),352,860/3],
    [shape('top-band','top-bottom'),608,1052/3],
    [shape('behind-marker','none'),0,1360/3],
  ];
  const nearby=(actual,expected)=>Math.abs(actual-expected)<1.5;
  async function verifyPaint(mark) {
    for (const [selector] of placed) await until(()=>evaluate('Boolean('+ui(selector)+')'),'display the native VML placement');
    await until(()=>evaluate(ui(picture+' img')+'?.naturalWidth === 160'),'paint the historical VML image');
    await hit('set the Word page to its original zoom', '.word-zoom-controls button[aria-label="原始大小"]');
    await until(()=>evaluate('Math.abs('+ui(paper)+'.getBoundingClientRect().width - 816) < 1.5'),'display the complete 100% paper');
    const positions=await evaluate(`(() => {
      const requested=${JSON.stringify(placed.map(item=>item[0]))};
      return requested.map(selector=>{
        const figure=document.querySelector(selector);
        return [parseFloat(figure.style.left),parseFloat(figure.style.top),figure.closest('.word-floating-layer').dataset.wordFloatPlane];
      });
    })()`);
    for (const [index,[x,y,plane]] of positions.entries()) {
      assert.ok(nearby(x,placed[index][1]) && nearby(y,placed[index][2]),JSON.stringify(positions));
      assert.equal(plane,index===4?'behind':'front');
    }
    const nativeMargins=await evaluate(`(() => {
      const node=${ui(paper)};
      return ['left','right','top','bottom'].map(side=>parseFloat(node.style.getPropertyValue('--page-'+side)));
    })()`);
    // A negative bottom margin sets a fixed body edge. Preserve the signed
    // source value and check its absolute 6 pt distance at 96 px per inch.
    assert.match(Buffer.from(original[main]).toString(),/<w:pgMar\b[^>]*w:bottom="-6pt"/u);
    assert.deepEqual(nativeMargins,[144,96,68,8]);
    await shot(mark);
    const capture=await call('Page.captureScreenshot',{ format:'png' });
    const bitmap=await loadImage(Buffer.from(capture.data,'base64'));
    const canvas=createCanvas(bitmap.width,bitmap.height);
    const painter=canvas.getContext('2d');
    painter.drawImage(bitmap,0,0);
    const colors=[[55,91,115],[72,133,97],[182,132,69],[174,76,56],[117,72,111]];
    const pixels=painter.getImageData(180,85,bitmap.width-280,bitmap.height-150).data;
    const counts=colors.map(()=>0);
    for (let offset=0;offset<pixels.length;offset+=4) {
      for (const [index,color] of colors.entries()) {
        if (color.every((channel,i)=>Math.abs(pixels[offset+i]-channel)<=2)) counts[index]++;
      }
    }
    assert.ok(counts.every(count=>count>45),JSON.stringify(counts));
  }

  await context.resize(1560, 1150);
  await openOffice(filename,paper);
  await shown(paper,'Archival legacy anchor ledger');
  await verifyPaint('checklist-docx-82-vml-anchor-source');
  await hit('open the actual native editor','.document-mode[aria-label="编辑"]');
  await hit('open a Word insert command','[role=tab][aria-label="插入"]');
  await hit('append a native paragraph beside the original anchored shapes','.document-ribbon button[aria-label="插入段落"]');
  await until(()=>evaluate('Boolean('+ui('.form-popover textarea')+')'),'display the paragraph editor');
  await valueOf('.form-popover textarea',addition);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  await saveDocument();

  const written=unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(written).sort(),Object.keys(original).sort());
  assert.deepEqual(Object.keys(original).filter(key=>!Buffer.from(original[key]).equals(Buffer.from(written[key]))),[main]);
  const before=Buffer.from(original[main]).toString(), after=Buffer.from(written[main]).toString();
  for (const marker of [/<w:pgMar\b[^>]*\/>/u,/<w:pict>[\s\S]*?<\/w:pict>/u]) assert.equal(after.match(marker)[0],before.match(marker)[0]);

  await reopenSavedOffice(filename,paper);
  await shown(paper,addition);
  await verifyPaint('checklist-docx-82-vml-anchor-reopened');
  await hit('open the Word editor on the reopened document','.document-mode[aria-label="编辑"]');
  const fileMenu='.document-ribbon:not([hidden]) .office-file-menu';
  await hit('open File in the now visible Word ribbon',fileMenu);
  await hit('show the original attached-template relationship','[role=menuitem][aria-label="文档属性"]');
  await shown('.office-properties','关联模板');
  await shown('.office-properties',oldTemplate);
  await shot('checklist-docx-82-legacy-template-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'docx-82-saved-and-reopened.docx'));
  }
  await toggleMax(false);
  passed('DOCX-P186','DOCX-P187','DOCX-P188','DOCX-P193');
}
