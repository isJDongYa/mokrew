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
import { hash } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,existsSync,readFileSync,writeFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {join} from 'node:path';
import {action,editReady,tool} from './check-pdf-core-metrics-desktop.mjs';

const a='pdf-ui-visual-native-backgrounds-20261210.pdf',scan='pdf-21-scan-adjustments-and-export.pdf';
export const scanCopyFixtures=[a,scan];
export async function checkScanCopy(ctx){
  const {activeDocument,host,hit,project,ui,until,evaluate,shot,valueOf,call,toggleMax,openOffice,saveDocument,
    reopenSavedOffice,savedChecklistSamples:out}=ctx;
  const proof=[];
  const send=async(method,args={})=>host.runtime.dispatch('document.'+method,{id:await activeDocument(),...args});
  const status=()=>send('status');
  const page=async n=>(await send('preview',{view:'workbench',page:n})).content.pages[0];
  const words=async n=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:n}})).content;
  const canvas='canvas.pdf-page';
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  for(const file of scanCopyFixtures){
    const ocr=file===scan;
    const tag=ocr?'21':'A';
    const pages=ocr?[2,1]:[1],dpi=ocr?144:96,color=ocr?'sRGB':'gray';
    const name=file.replace('.pdf','-scan.pdf'),copy=join(project,name);
    const original=readFileSync(join(project,file));
    if(file===a)await editReady(ctx,file,1);
    else{
      await toggleMax(false);
      await openOffice(file,canvas);
      if(await evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')))
        await hit('edit original','button.document-mode[aria-label="编辑"]');
    }
    const id=await activeDocument(),start=await status(),before=await words(1);
    const request={view:'scan-export',mode:'scan',pageNumbers:pages,textLayer:ocr,dpi,color};
    for(const invalid of [{pageNumbers:[1,1]},{pageNumbers:[540]},{textLayer:'yes'},{dpi:0},{background:'transparent'}])
      await assert.rejects(send('preview',{...request,...invalid}),/页面|扫描版|背景|分辨率|文字层/);
    const png=[];
    for(const n of pages){
      const output=await send('preview',{...request,mode:'page',pageNumbers:[n],imageFormat:'png',printComments:true,printForms:true});
      const path=join(out,'paper-'+tag+'-'+n+'.png');
      writeFileSync(path,Buffer.from(output.content.base64,'base64'));
      png.push(path);
    }
    const dialog='dialog.pdf-image-output[open] ',field=label=>dialog+'[aria-label="'+label+'"]';
    await hit('conversion commands','.document-ribbon [role=tab][aria-label="转换"]');
    await hit('scan PDF copy','.document-ribbon '+action('转为扫描版 PDF'));
    await until(()=>evaluate('!!'+ui(dialog+'img')+'?.naturalWidth'),'preview visible PDF paper');
    assert.match(await evaluate(ui(dialog.trim())+'.innerText'),/默认不能检索文字.*安全脱敏/);
    await valueOf(field('页码范围'),pages.join(','));
    await valueOf(field('分辨率 (dpi)'),String(dpi));
    await valueOf(field('输出颜色'),color);
    if(ocr)await hit('recognize the rendered copy',field('添加可搜索的 OCR 文字层'));
    const save=field('另存扫描版 PDF')+':enabled';
    await until(()=>evaluate('!!'+ui(save)),'validate the requested range');
    assert.deepEqual(readFileSync(png[0]),Buffer.from((await evaluate(ui(dialog+'img')+'.src')).split(',')[1],'base64'));
    await shot('scan-preview-'+tag);
    await hit('save independent scanned PDF',save);
    await until(()=>existsSync(copy)&&readFileSync(copy).length>0,'download '+name,45000)
      .catch(async e=>{throw new Error(e.message+' '+await evaluate(ui(dialog+'[role=status]')+'?.innerText'))});
    assert.deepEqual(await status(),start);
    assert.deepEqual(await words(1),before);
    assert.deepEqual(readFileSync(join(project,file)),original);
    copyFileSync(copy,join(out,name));
    const oracle=JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`
import json,pymupdf,sys
from PIL import Image
result=[]
with pymupdf.open(sys.argv[1]) as doc:
 assert len(doc)==len(sys.argv)-3
 for page,path in zip(doc,sys.argv[3:]):
  images=page.get_images()
  assert len(images)==1 and not list(page.annots() or []) and not list(page.widgets() or [])
  pixels=pymupdf.Pixmap(doc,images[0][0])
  with Image.open(path) as ref:
   raw=ref.convert('RGB')
   assert raw.size==(pixels.width,pixels.height)
   assert raw.tobytes()==pixels.samples
   assert abs(page.rect.width-pixels.width*72/int(sys.argv[2]))<.001
   assert abs(page.rect.height-pixels.height*72/int(sys.argv[2]))<.001
   if int(sys.argv[2])==96:
    r,g,b=raw.split()
    assert r.tobytes()==g.tobytes()==b.tobytes()
   result.append(dict(size=list(raw.size),words=page.get_text().strip()))
print(json.dumps(result))
`,copy,String(dpi),...png],{encoding:'utf8'}));
    if(!ocr){
      await send('pdfEdit',{revision:start.revision,edit:{operation:'appendText',pageNumber:1,x:105,y:105,text:'STILL EDITABLE',fontSize:14}});
      const added=async()=> (await page(1)).textItems.some(t=>t.text==='STILL EDITABLE');
      assert.ok(await added());
      await send('command',{direction:'undo'});assert.ok(!await added());
      await send('command',{direction:'redo'});assert.ok(await added());
      await saveDocument();
      await reopenSavedOffice(file,canvas);
      assert.ok(await added());
    }
    await toggleMax(false);
    await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
    await hit('refresh exports','[role=menuitem][aria-label="刷新"]');
    await openOffice(name,canvas);
    const scanId=await activeDocument();
    assert.notEqual(scanId,id);
    const inspect=async()=>{
      const values=[];
      for(const [i,info] of oracle.entries()){
        const sheet=await page(i+1),result=await words(i+1);
        assert.equal(sheet.images.length,1);
        assert.deepEqual([sheet.images[0].intrinsicWidth,sheet.images[0].intrinsicHeight],info.size);
        assert.notEqual(result.documentId,before.documentId);
        if(!ocr){assert.equal(info.words,'');assert.equal(result.items.length,0)}
        else{
          assert.match(info.words,/manifest/i);
          assert.ok(result.items.length>0&&result.items.every(t=>t.sourceType==='ocr-hidden'));
        }
        values.push(result.items.map(t=>t.text));
      }
      return values;
    };
    const result=await inspect();
    await reopenSavedOffice(name,canvas);
    assert.deepEqual(await inspect(),result);
    assert.deepEqual(readFileSync(copy),readFileSync(join(out,name)));
    await shot('scan-reopened-'+tag);
    proof.push({file,source:hash(original),name,output:hash(readFileSync(copy)),pages,dpi,color,ocr,id,scanId,oracle,result});
    writeFileSync(join(out,'scan-copy.json'),JSON.stringify(proof,null,2));
  }
}
