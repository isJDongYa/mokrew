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
import {readFileSync,writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {tool,owner} from './check-pdf-core-metrics-desktop.mjs';

const truth=JSON.parse(readFileSync(new URL('./pdf-checks/support/vision-truth.json',import.meta.url)));
export const pdfCoreVisionFixtures=[truth.file];
export async function checkPdfCoreVisionDesktop(ctx){
  const {resize,hit,ui,until,evaluate,valueOf,openOffice,activeDocument,shot,host,saveDocument,reopenSavedOffice,project,savedChecklistSamples}=ctx;
  const {file,pages}=truth;
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const panel='.pdf-ocr-panel ';
  const field=name=>panel+'[aria-label="'+name+'"]';
  const path=join(project,file),bytes=readFileSync(path);
  const read=async (page,scope)=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{page,scope}})).content;
  const status=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  await resize(1550,1040);
  await owner(ctx);
  await openOffice(file,canvas);
  await hit('编辑原件的工作副本','button.document-mode[aria-label="编辑"]');
  const before=await status();
  await hit('工具','[role=tab][aria-label="工具"]');
  await hit('扫描识别','button[aria-label="扫描识别"]');
  await until(()=>evaluate('Boolean('+ui(field('识别语言')+' option[value="en-US"]')+')'),'本机识别语言');
  await valueOf(field('识别语言'),'en-US');
  await hit('保留原图，只增强识别输入',panel+'.pdf-recognition-input summary');
  const evidence=[];
  for(const page of [5,7,2]){
    const spec=pages[page-1],opt=spec.preprocess;
    await valueOf(field('页码范围'),String(page));
    await valueOf(field('识别方向'),String(opt.turn??0));
    await valueOf(field('纠偏角度'),String(opt.deskew??0));
    await valueOf(field('识别对比度'),String(opt.contrast??1));
    await valueOf(field('二值化阈值'),String(opt.threshold??0));
    if(await evaluate(ui(field('识别降噪'))+'.checked')!==!!opt.denoise)await hit('切换识别降噪',field('识别降噪'));
    await hit('识别选定页',field('识别指定页')+':enabled');
    const card=panel+'[data-ocr-page="'+page+'"][data-ocr-status="done"]';
    await until(()=>evaluate('Boolean('+ui(card)+')'),'确认输出识别候选 '+page,60000);
    const candidates=await read(page,'ocr-candidates');
    assert.deepEqual(candidates.items.map(i=>i.text),spec.lines.map(r=>r.text));
    assert.deepEqual(await evaluate('Array.from('+ui(card)+'.querySelectorAll("textarea"),t=>t.value)'),spec.lines.map(r=>r.text));
    const settings=candidates.details.preprocess;
    assert.equal(settings.sourceChanged,false);
    for(const [name,value] of Object.entries(opt))assert.equal(settings[name],value);
    assert.equal((await read(page,'text')).items.length,0);
    assert.equal(await status(),before);
    assert.deepEqual(readFileSync(path),bytes);
    await shot('pdf-vision-'+page);
    evidence.push({page,settings,lines:candidates.items.map(i=>[i.text,i.rect])});
  }
  const text=async()=>(await read(2,'text')).items.map(r=>r.text);
  const expected=pages[1].lines.map(r=>r.text);
  const check=async entries=>until(async()=>String(await text())===String(entries),'检查已确认文字层');
  await hit('写入已核对的英文列',field('写入可搜索文字层')+':enabled');
  await check(expected);
  for(const [label,items] of [['撤销',[]],['重做',expected]]){
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await check(items);
  }
  await saveDocument();
  await reopenSavedOffice(file,canvas);
  await check(expected);
  const destination=savedChecklistSamples??project;
  copyFileSync(path,join(destination,'vision-layer.pdf'));
  writeFileSync(join(destination,'recognition.json'),JSON.stringify(evidence));
  console.log('Measured PDF-K-163/170 deskew, orientation, contrast, threshold and noise removal on OCR input only. Confirmed hidden text reopens.');
}
