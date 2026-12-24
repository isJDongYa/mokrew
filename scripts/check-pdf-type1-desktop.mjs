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
import { spawnSync } from 'node:child_process';
import { copyFileSync, mkdirSync, mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const file = 'pdf-63-legacy-type1-outline-font.pdf';
export const pdfType1Fixtures = [file];

export async function checkPdfType1Desktop({openOffice, activeDocument, reopenSavedOffice, saveDocument,
  evaluate, until, shot, passed, hit, valueOf, waitForForm, toggleMax, resize, project, savedChecklistSamples, host, ui}) {
  const paper = '.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const command = name=>ribbon+'button[aria-label='+JSON.stringify(name)+']:not(:disabled)';
  const source = join(project,file);
  const renderFolder = savedChecklistSamples ?? mkdtempSync(join(tmpdir(),'mokrew-pdf-type1-'));
  mkdirSync(renderFolder,{recursive:true});
  const referencePath = join(renderFolder,'type1-poppler-reference');
  const render = spawnSync('pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',source,referencePath]);
  assert.equal(render.status,0,String(render.stderr));
  const reference = await loadImage(referencePath+'.png');
  assert.deepEqual([reference.width,reference.height],[432,312]);
  const refCanvas = createCanvas(432,312).getContext('2d');
  refCanvas.drawImage(reference,0,0);
  const region = [42,79,382,204];
  const dark = (pixels,index) => pixels[index] < 115 && pixels[index+1] < 145 && pixels[index+2] < 150;
  const pixels=refCanvas.getImageData(0,0,432,312).data;
  const target=[];
  for(let y=region[1];y<region[3];y+=2) for(let x=region[0];x<region[2];x+=2) target.push(dark(pixels,(y*432+x)*4));
  assert.ok(target.filter(Boolean).length>500);

  const compareCanvas = () => until(async () => {
    const actual=await evaluate(`(() => {
      const page=${ui(paper)};
      if(!page?.width) return false;
      const bytes=page.getContext('2d').getImageData(0,0,page.width,page.height).data;
      const [left,top,right,bottom]=${JSON.stringify(region)};
      const mark=[];
      for(let y=top;y<bottom;y+=2) for(let x=left;x<right;x+=2){
        const offset=(Math.round(y*page.height/312)*page.width+Math.round(x*page.width/432))*4;
        mark.push(bytes[offset]<115 && bytes[offset+1]<145 && bytes[offset+2]<150 && bytes[offset+3]>240);
      }
      return mark;
    })()`);
    if (!actual) return false;
    const intersection=actual.filter((value,index)=>value&&target[index]).length;
    const union=actual.filter((value,index)=>value||target[index]).length;
    return intersection/union>.70 && actual;
  },'paint the encrypted Type 1 glyph silhouettes in the same positions as Poppler',15000);
  const get = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  await resize(1500,950);
  await openOffice(file,paper);
  const marks=await compareCanvas();
  assert.deepEqual((await get()).pages[0].textItems.slice(0,2).map(item=>[item.text,item.fontSource,item.glyphOutlineStatus]),[
    ['TYPE ONE','embedded','rendered'],['Harbor Glyphs','embedded','rendered'],
  ]);
  await shot('pdf-legacy-type1-font-native-outlines');
  await hit('switch to the PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('open the Edit ribbon',ribbon+'[role=tab][aria-label="编辑"]');
  await hit('edit native Catalog metadata',command('文档语言'));
  await valueOf('.form-popover input[aria-label="语言标记"]','en-AU');
  await hit('save the Catalog change','.form-popover button[type=submit]');
  await waitForForm();
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(source,join(renderFolder,'pdf-63-type1-native-desktop-reopened.pdf'));
  await reopenSavedOffice(file,paper);
  assert.equal((await get()).documentLanguage,'en-AU');
  assert.deepEqual(await compareCanvas(),marks);
  await shot('pdf-legacy-type1-font-after-native-save');
  await toggleMax(false);
  passed('PDF-P204');
}
