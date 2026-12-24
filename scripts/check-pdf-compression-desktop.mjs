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
import { press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,existsSync,statSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {join} from 'node:path';
import {editReady,action,tool} from './check-pdf-core-metrics-desktop.mjs';

const A='pdf-ui-visual-native-backgrounds-20261210.pdf';
export const pdfCompressionFixtures=[A,'pdf-01-operations-report.pdf','pdf-57-canal-shared-image-occurrences.pdf',
  'pdf-51-harbor-tag-table-controls.pdf','pdf-04-annotations-and-attachment.pdf','pdf-72-unused-resource-witness.pdf',
  'pdf-21-scan-adjustments-and-export.pdf'];

export async function checkPdfCompression(ctx){
  const {hit,call,openOffice,activeDocument,host,project,ui,evaluate,valueOf,until,shot,toggleMax,savedChecklistSamples:dir}=ctx;
  const inputs=pdfCompressionFixtures.map(file=>readFileSync(join(project,file)));
  await editReady(ctx,A,1);
  const id=await activeDocument();
  const text=async()=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content.items.map(row=>row.text);
  const native=await text();
  assert.ok(native.length);
  await hit('conversion tab','.document-ribbon [role=tab][aria-label="转换"]');
  await hit('compress original and local PDF files','.document-ribbon '+action('压缩 PDF'));
  const root='.pdf-office-batch[open] ',picker='.path-picker[open] ';
  const quality=root+'[aria-label="图像质量"]';
  const wait=()=>until(()=>evaluate(ui(root+action('检查输出'))+'?.disabled===false'),'batch idle',90000);
  const state=()=>evaluate(`[...document.querySelectorAll('.pdf-office-batch-files li')].map(n=>n.querySelector('.pdf-office-batch-state').textContent)`);
  await wait();
  await valueOf(root+'[aria-label="输出目录"]',project);
  const stem=n=>root+'li:nth-child('+n+') [aria-label="输出文件名"]';
  const execute=async(quality,n)=>{
    const label=quality==='half'?'减半':'保真';
    const path=i=>join(project,quality+(i+1)+'.pdf');
    for(let i=0;i<n;i++)await valueOf(stem(i+1),quality+(i+1));
    const run=async write=>{
      await press(ctx,root+action(write?'生成压缩副本':'检查输出')+':enabled');
      await wait();
      const results=await state();
      console.log(quality,write?'written':'estimated',results);
      assert.equal(results.length,n);
      return results;
    };
    const preview=await run(false);
    await shot('pdf-estimate-'+quality);
    for(let i=0;i<n;i++){
      assert.ok(preview[i].includes(path(i))&&preview[i].includes(label)&&preview[i].includes(inputs[i].length+' B → 预计 '),preview[i]);
      assert.equal(existsSync(path(i)),false);
    }
    const written=await run(true);
    for(let i=0;i<n;i++){
      const file=path(i),size=statSync(file).size;
      assert.ok(written[i].includes('已保存 · '+file)&&written[i].includes(label),written[i]);
      assert.ok(written[i].includes(inputs[i].length+' B → '+size+' B'));
      assert.ok(preview[i].includes('预计 '+size+' B'));
      copyFileSync(file,join(dir,quality+(i+1)+'.pdf'));
      assert.deepEqual(readFileSync(join(project,pdfCompressionFixtures[i])),inputs[i]);
    }
    await shot('pdf-saved-'+quality);
  };
  assert.match(await evaluate(ui(root+'.pdf-compression-scope')+'.textContent'),/重写文件结构.*文字.*表单.*附件.*不降采样/u);
  await execute('lossless',1);
  await valueOf(quality,'half');
  assert.match(await evaluate(ui(root+'.pdf-compression-scope')+'.textContent'),/不可逆.*细节/u);
  for(const name of pdfCompressionFixtures.slice(1)){
    await press(ctx,root+action('添加 PDF'));
    await hit('select '+name,picker+'.path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
    await hit('append file',picker+'.path-picker-accept:enabled');
    await until(()=>evaluate('!'+ui(picker.trim())),'return from picker');
    await wait();
  }
  await execute('half',inputs.length);
  await press(ctx,root+action('关闭'));
  await until(()=>evaluate('!'+ui(root.trim())),'return to original file');
  assert.equal(await activeDocument(),id);
  assert.equal((await host.runtime.dispatch('document.status',{id})).cursor,0);
  assert.deepEqual(await text(),native);
  await toggleMax(false);
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('refresh file tree','[role=menuitem][aria-label="刷新"]');
  for(const output of ['lossless1.pdf','half1.pdf']){
    if(output==='half1.pdf')await toggleMax(false);
    await openOffice(output,'canvas.pdf-page');
    assert.deepEqual(await text(),native);
    await until(()=>evaluate('!!'+ui('.pdf-stage[data-page="1"] .pdf-text span')),'live selectable text runs in compressed output');
    const point=await until(()=>evaluate(`(()=>{
      const w=[...document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span')].find(s=>s.textContent.startsWith('White native text'));
      if(!w?.firstChild)return;
      w.scrollIntoView({block:'nearest',inline:'nearest'});
      const r=document.createRange();r.setStart(w.firstChild,2);r.setEnd(w.firstChild,3);
      const b=r.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
      if(w.contains(document.elementFromPoint(x,y)))return {x,y};
    })()`),'native glyph available in output');
    for(const clickCount of [1,2])for(const type of ['mousePressed','mouseReleased'])
      await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount});
    await until(()=>evaluate('getSelection().toString()==="White"'),'double-click text in the reopened PDF');
    await shot('pdf-reopened-'+output.slice(0,-4));
  }
  console.log(execFileSync(process.env.MOKREW_PDF_PYTHON,['-c',`
import pikepdf as q,sys,pymupdf as f
from pathlib import Path
root=Path(sys.argv[1])
def images(p):
 return sorted([(im.Width,im.Height) for im in p.objects if isinstance(im,q.Stream) and im.get('/Subtype')=='/Image'])
def form(p):
 return len(p.Root.get('/AcroForm',{}).get('/Fields',[]))
def files(p):
 return {name:att.get_file().read_bytes() for name,att in p.attachments.items()}
for n,name in enumerate(sys.argv[2:],1):
 src=root/name
 dst=root/('half%d.pdf'%n)
 with q.open(src) as p,q.open(dst) as out:
  assert len(p.pages)==len(out.pages) and form(p)==form(out) and files(p)==files(out)
  old,new=images(p),images(out)
  print(name,'image dimensions',old,new,'forms',form(out),'attachments',len(files(out)))
  if n in (1,2,3,7):
   assert old and [(int((w+1)/2),int((h+1)/2)) for w,h in old]==new
  if n==1:
   with q.open(root/'lossless1.pdf') as full:
    assert images(full)==old
    def pixels(pdf):return [im.read_bytes() for im in pdf.objects if isinstance(im,q.Stream) and im.get('/Subtype')=='/Image']
    assert pixels(full)==pixels(p)
 with f.open(src) as a,f.open(dst) as b:
  for i in range(len(a)):assert a[i].get_text()==b[i].get_text()
`,project,...pdfCompressionFixtures],{encoding:'utf8'}));
}
