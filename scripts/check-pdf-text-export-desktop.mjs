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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
const columns='pdf-core-mokrew-k102-fragments-20261214-a62c.pdf';
import { textSample, ocrSampleName as ocr } from './pdf-checks/support/ocr-sample.mjs';
export const pdfCoreTextExportFixtures=[columns,ocr];
export async function checkPdfCoreTextExportDesktop({openOffice,ui,resize,hit,evaluate,until,shot,project,toggleMax,savedChecklistSamples}){
  await resize(1640,992);
  writeFileSync(join(project,ocr),textSample(ocr));
  for(const file of [columns,ocr]){
    const source=readFileSync(join(project,file));
    await openOffice(file,'.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page');
    await evaluate(`${ui('button.document-mode[aria-label="编辑"]')}?.click()`);
    await hit('open PDF conversion','[role=tab][aria-label="转换"]');
    await evaluate(`(()=>{
      const original=HTMLAnchorElement.prototype.click,make=URL.createObjectURL;
      const files=new Map();
      window.textFiles=[];
      URL.createObjectURL=function(blob){const key=make.call(URL,blob);files.set(key,blob);return key};
      HTMLAnchorElement.prototype.click=function(){
        if(!/\\.(txt|json)$/.test(this.download))return original.call(this);
        const name=this.download,blob=files.get(this.href);
        blob.text().then(value=>window.textFiles.push({name,value,type:blob.type}));
      };
      window.endExport=()=>{HTMLAnchorElement.prototype.click=original;URL.createObjectURL=make};
    })()`);
    await hit('download real structured text','button[aria-label="导出结构化文字"]');
    const json=await until(()=>evaluate('window.textFiles[0]'),'structured JSON downloaded');
    await hit('download matching plain text','button[aria-label="导出全文纯文本"]');
    const txt=await until(()=>evaluate('window.textFiles[1]'),'plain text downloaded');
    await evaluate('window.endExport()');
    assert.equal(txt.type,'text/plain');
    assert.equal(json.type,'application/json');
    const dest=savedChecklistSamples??project;
    for(const item of [json,txt])writeFileSync(join(dest,item.name),item.value,{flag:'wx'});
    const decoded=JSON.parse(readFileSync(join(dest,json.name),'utf8'));
    const content=readFileSync(join(dest,txt.name),'utf8');
    if(file===columns){
      assert.match(txt.name,/-partial\.txt$/);
      assert.match(json.name,/-partial\.json$/);
      assert.deepEqual(decoded.skipped.map(s=>s.page),[5]);
      assert.match(content,/第 5 页无法读取/);
      assert.match(content,/L1\nL2\nL3\nR1\nR2\nR3/);
      assert.equal(decoded.pages[1].spans.length,8);
      await shot('partial-text-export');
    }else{
      assert.equal(decoded.complete,true);
      assert.ok(decoded.pages[1].spans.some(r=>r.sourceType==='ocr-editable'&&r.text==='EDITABLE OCR TOKEN-27'));
      assert.match(content,/HIDDEN OCR TOKEN-27/);
    }
    assert.deepEqual(readFileSync(join(project,file)),source);
    await toggleMax(false);
  }
}
