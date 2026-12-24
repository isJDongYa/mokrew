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
import {copyFileSync,existsSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {fixtures,run,verifyBook} from './check-docx-native-pdf-desktop.mjs';
import {sha,pdfSample,verifyFlow} from './docx-pdf-fixtures.mjs';

export const book=[fixtures[0]];
export const bookPdfImport=c=>convert(c,'bookPdfImport','V001');
export const localPdfImport=c=>convert(c,'localPdfImport','V051');
const q=JSON.stringify;
const dialog='dialog.word-pdf-import[open]',preview='dialog.pdf-docx-conversion[open]';
const button=(where,title)=>where+' button[aria-label='+q(title)+']';
const picker='.path-picker[open]',accept=picker+' .path-picker-accept:enabled';
const filename=picker+' .path-picker-details input';
const range=dialog+' input[aria-label="转换页码范围"]',layout=dialog+' select[aria-label="版面模式"]';
const submit=button(dialog,'预览 DOCX');
const paper='.document-body .office-page';
const active=name=>button('.tab[data-active=true]',name);
const hash=path=>sha(readFileSync(path));

async function convert(c,key,id){
  const local=id==='V051',d=await run(c,key);
  const source=join(c.project,book[0]),original=hash(source);
  let pdf;
  try{
    const state=await d.open('tools');
    assert.equal(state.count,6);
    pdf=await d.exportAs('source');
    verifyBook(pdf,[1,2,3,4,5,6]);
    await d.end();
  }finally{await d.check(()=>window.npDone())}
  const initial=await d.status();
  const files=[[source,original],[join(c.project,pdf.name),sha(pdf.bytes)]];
  const target=key+'.docx',output=join(c.project,target);
  const defaultName=pdf.name.replace(/\.pdf$/iu,'-转换.docx');
  const intact=async()=>{
    const now=await d.status();
    assert.ok(await d.has(active(book[0])));
    assert.deepEqual([now.id,now.revision,now.dirty,now.cursor],[initial.id,initial.revision,initial.dirty,initial.cursor]);
    assert.ok(!existsSync(output)&&!existsSync(join(c.project,defaultName)));
    for(const [path,before] of files)assert.equal(hash(path),before);
  };
  const open=async step=>{
    if(local)await d.action('tools','本机转换','PDF 转可编辑文稿',step);
    else {await d.tab('tools');await d.button('PDF 转 Word')}
    await d.observe(submit+':disabled');
    assert.match(await d.read(dialog,'textContent'),/Word 文档 \(\.docx\)/u);
    assert.ok(await d.has(range+':disabled'));
  };
  const ready=async(file,pages,selection)=>{
    await c.until(()=>d.has(range+':enabled'),'read '+file,60000);
    const text=await d.read(dialog,'textContent');
    assert.ok(text.includes(file+' · '+pages+' 页'));
    assert.equal(await d.read(range,'value'),selection);
    assert.equal(await d.read(layout,'value'),'flow');
    d.note('source',{file,pages,selection,text});
  };
  const choose=async(file,pages)=>{
    const path=join(c.project,file);
    await d.click(button(dialog,'选择本地 PDF'));
    await c.until(()=>c.evaluate('Boolean('+c.pickerAddress+')'),'local path picker');
    await c.evaluate('(()=>{const t='+c.pickerAddress+';t.value='+q(c.project)+';t.form.requestSubmit()})()');
    await c.waitForFolder(c.project);
    await c.until(()=>c.evaluate('Boolean('+c.pickerRow(path)+')'),'picker row '+path);
    await c.evaluate(c.pickerRow(path)+'.click()');
    assert.ok(await c.evaluate(c.pickerRow(path)+'.ariaSelected==="true"'));
    await d.click(accept);
    await c.until(()=>c.evaluate('!'+c.pathPicker),'path picker closed');
    await ready(file,pages,'1–'+pages);
  };
  const show=async(step,scan=false)=>{
    await d.click(submit+':enabled');
    const details=preview+' .pdf-conversion-details',viewport=preview+' .pdf-docx-conversion-pages';
    await c.until(()=>d.has(details),'native conversion '+step,120000);
    await d.click(details+' summary');
    const report=await d.read(details,'textContent'),text=await d.read(viewport,'textContent');
    d.note(step,{report,body:sha(text)});
    if(scan){
      assert.match(report,/整页图片 2/u);
      assert.equal(report.match(/扫描图像尚未识别/gu)?.length,2);
      assert.match(report,/原生段落 0，表格 0，单元格 0，图片 2/u);
    }else{
      assert.match(report,/原生段落 15，表格 1，单元格 36，图片 1/u);
      assert.match(report,/第 3 页按横线和文字位置推断出 9 行 4 列。空白 2 格/u);
      assert.match(text,/NB-001[\s\S]*NB-008/u);
      assert.ok(text.includes('数据核对')&&text.includes('巡检路线'));
    }
    await c.until(()=>d.check((s,n)=>{
      const images=[...document.querySelectorAll(s+' img[data-word-page-image]')];
      return images.length===n&&images.every(i=>i.naturalWidth>0&&i.naturalHeight>0);
    },viewport,scan?2:1),'render all converted pictures',60000);
    await d.shot(step);
  };
  const closePreview=async()=>{
    await d.click(button(preview,'关闭'));
    assert.ok(!await d.has(preview));
    await intact();
  };

await open('first');
  if(local){
    const root=process.env.MOKREW_TEST1_DIR;
    assert.ok(root,'Set MOKREW_TEST1_DIR to the local fixture root');
    const scan=pdfSample('scan',root),name='scan-local.pdf',path=join(c.project,name);
    writeFileSync(path,scan,{flag:'wx'});files.push([path,sha(scan)]);
    await choose(name,3);await d.change(range,'1–2','input');
    await show('scanned-pages',true);await closePreview();
  }
  await choose(pdf.name,6);
  await d.change(range,'6–3','input');await d.click(submit);
  assert.match(await d.read(dialog+' [role=status]','textContent'),/页码范围无效/u);
  assert.ok(!await d.has(preview));await d.shot('invalid');
  await d.change(range,'3–4','input');await d.shot('selected');
  await show('preview');
  if(local){
    await closePreview();await d.click(button(dialog,'取消'));
    assert.ok(!await d.has(dialog));await intact();
    await open('again');
    const recent=button(dialog,'最近选择');
    assert.equal(await d.read(recent,'title'),pdf.name+' · 3–4');
    await d.click(recent);await ready(pdf.name,6,'3–4');
    await d.shot('recalled');
    await show('recalled-preview');
  }
  const save=async()=>{
    await d.click(button(preview,'保存并打开'));
    await d.observe(picker+'[aria-label="保存转换后的 DOCX"]');
    await c.waitForFolder(c.project);
    assert.equal(await d.read(filename,'value'),defaultName);
    await d.change(filename,target,'input');
  };
  await save();await d.shot('destination');
  await d.click(button(picker,'取消'));
  assert.ok(await d.has(preview));await intact();
  await save();await d.click(accept);
  await c.until(()=>d.has(active(target)),'open converted native DOCX',90000);
  await d.observe(paper);await d.idle();
  assert.ok(!await d.has(dialog)&&!await d.has(preview)&&!await d.has(picker));
  const converted=await c.activeDocument();
  assert.notEqual(converted,initial.id);
  const first=await d.word(),flow=verifyFlow(first);
  const initialOutput=hash(output);
  copyFileSync(output,join(c.savedChecklistSamples,key+'-converted.docx'));
  d.note('converted',{flow,initialOutput});await d.shot('converted');
  const mode='button.document-mode[aria-label="编辑"]';
  if(await d.has(mode))await d.click(mode);
  await d.observe(paper+' p[data-paragraph='+q(first.blocks[0].id)+']');
  const p=await d.choose(0,1);assert.equal(p.text,'数据核对');
  const {after}=await d.edit('continued',()=>d.typing('测'));
  assert.equal(after.blocks[0].text,'数测据核对');
  await c.saveDocument();
  const saved=hash(output);assert.notEqual(saved,initialOutput);
  copyFileSync(output,join(c.savedChecklistSamples,key+'-edited.docx'));
  await c.reopenSavedOffice(target,paper);await d.idle();
  assert.notEqual(await c.activeDocument(),converted);
  const cold=await d.word();
  assert.equal(cold.blocks[0].text,'数测据核对');
  const expected=first.blocks.map(b=>b.type==='paragraph'?b.text:b.type);
  expected[0]='数测据核对';
  assert.deepEqual(cold.blocks.map(b=>b.type==='paragraph'?b.text:b.type),expected);
  const unchanged=verifyFlow({...cold,blocks:[first.blocks[0],...cold.blocks.slice(1)]});
  assert.deepEqual(unchanged.table,flow.table);
  assert.equal(unchanged.bodyHash,flow.bodyHash);
  for(const [path,before] of files)assert.equal(hash(path),before);
  d.note('reopened',{saved,edited:cold.blocks[0].text,unchanged,sources:files.map(([,digest])=>digest)});
  await d.shot('reopened');d.done(id);
}
