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
import {execFileSync} from 'node:child_process';
import {existsSync,readFileSync,renameSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {action,editReady} from './check-pdf-core-metrics-desktop.mjs';

const repeated='pdf-57-canal-shared-image-occurrences.pdf',masked='pdf-29-shared-image-and-soft-mask.pdf';
export const imageExtractFixtures=[repeated,masked];
export async function checkImageExtract(ctx){
  const {activeDocument,host,hit,project,ui,until,evaluate,shot,valueOf,call,toggleMax,savedChecklistSamples:out}=ctx;
  const proof=[];
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:out});
  const tab=label=>hit(label,'.document-ribbon [role=tab][aria-label="'+label+'"]');
  const download=async(name,label)=>{
    const path=join(out,name);
    await until(()=>existsSync(path)&&readFileSync(path).length>0,'download '+name);
    const bytes=readFileSync(path);
    renameSync(path,join(out,label+'-'+name));
    return bytes;
  };
  for(const file of imageExtractFixtures){
    if(file===repeated)await editReady(ctx,file,1);
    else{
      await ctx.openOffice(file,'canvas.pdf-page');
      if(await evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')))
        await hit('edit the masked sample','button.document-mode[aria-label="编辑"]');
    }
    const id=await activeDocument(),original=readFileSync(join(project,file));
    const send=(method,params={})=>host.runtime.dispatch('document.'+method,{id,...params});
    const initial=await send('status');
    const shared=file===repeated;
    const tag=shared?'57':'29';
    const pageNumbers=shared?[1,2]:[1,2,3,4,5];
    const query={view:'scan-export',mode:'original',pageNumbers,template:'p{page}-i{image}-n{index}'};
    await assert.rejects(send('preview',{...query,imageGrouping:'name'}),/出现位置/);
    const selected=[];
    if(shared){
      const dialog='.pdf-selection-output[open] ';
      for(const x of [90,280]){
        const where=await until(()=>evaluate(`(()=>{
          const c=${ui('.pdf-stage[data-page="1"] canvas.pdf-page')}?.getBoundingClientRect();
          if(!c?.width)return;
          const p={x:c.x+c.width*${x}/520,y:c.y+c.height*(1-208/370)};
          if(document.elementFromPoint(p.x,p.y)?.closest('.pdf-stage'))return p;
        })()`),'image '+x);
        for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',
          {type,...where,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
        await until(()=>evaluate(ui('.pdf-selection-status:not([hidden])')+'?.textContent==="图片"'),'selected original image');
        await tab('图片格式');
        await hit('extract this placement','.document-ribbon '+action('提取选中原图')+':enabled');
        await until(()=>evaluate(ui(dialog+'img')+'?.naturalWidth===100 && '+ui(dialog+'img')+'.naturalHeight===60'),'original dimensions');
        assert.match(await evaluate(ui(dialog+'header')+'.innerText'),/100 × 60 px.*裁剪范围外/u);
        await shot('pdf-original-'+x);
        await hit('download embedded image',dialog+action('下载所选内容'));
        selected.push(hash(await download(file.replace('.pdf','-p1-original.png'),'placed-'+x)));
      }
      assert.equal(selected[0],selected[1]);
    }
    await tab('工具');
    await hit('image extraction options','.document-ribbon '+action('扫描校正'));
    const panel='.pdf-scan-panel ',field=label=>panel+'[aria-label="'+label+'"]';
    await valueOf(field('页码范围'),pageNumbers.join(','));
    await evaluate(ui(field('页码范围'))+'.dispatchEvent(new Event("input",{bubbles:true}))');
    await valueOf(field('文件名模板'),query.template);
    for(const imageGrouping of ['resource','occurrence']){
      const run=tag+'-'+imageGrouping;
      await valueOf(field('原图提取方式'),imageGrouping);
      const expected=shared?(imageGrouping==='resource'?['1-1']:['1-1','1-2','2-1'])
        :(imageGrouping==='resource'?['1-1','3-1','5-1']:['1-1','2-1','3-1','4-1','5-1']);
      const files=expected.map((pair,index)=>'p'+pair.replace('-','-i')+'-n'+(index+1)+'.png');
      const data=(await send('preview',{...query,imageGrouping})).content;
      assert.deepEqual(data.entries,files);
      await hit('download '+imageGrouping,panel+action('提取原图'));
      const bytes=await download(data.name,run);
      // ZIP timestamps can change between the reader request and the click.
      const projected=Buffer.from(data.base64,'base64');
      const images=files.length>1?unzipSync(bytes):{[files[0]]:bytes};
      assert.deepEqual(Object.keys(images),files);
      assert.deepEqual(images,files.length>1?unzipSync(projected):{[files[0]]:projected});
      const digests=files.map(name=>{
        const buffer=Buffer.from(images[name]);
        assert.deepEqual([buffer.readUInt32BE(16),buffer.readUInt32BE(20)],shared?[100,60]:[420,168]);
        writeFileSync(join(out,run+'-'+name),buffer);
        return hash(buffer);
      });
      if(shared)assert.deepEqual([...new Set(digests)],selected.slice(0,1));
      if(!shared){
        if(files.length===5){
          assert.equal(digests[0],digests[1]);
          assert.equal(digests[2],digests[3]);
        }
        execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`
import pikepdf,sys
from PIL import Image
with pikepdf.open(sys.argv[1],attempt_recovery=False) as f:
 mask=f.pages[0].Resources.XObject.MainScan.SMask.read_bytes()
 assert min(mask)==0 and max(mask)==255 and len(set(mask))==3
 with Image.open(sys.argv[2]) as exported:
  assert exported.getchannel("A").tobytes()==mask
`,join(project,file),join(out,run+'-'+files[0])]);
      }
      await until(()=>evaluate(ui(panel+'[role=status]')+'?.textContent==="已导出 '+files.length+' 张图像"'),'report extraction count');
      await shot('pdf-extract-'+run);
      proof.push({file,source:hash(original),pageNumbers,imageGrouping,files,digests,selected});
      assert.deepEqual(readFileSync(join(project,file)),original);
      assert.deepEqual(await send('status'),initial);
    }
    await toggleMax(false);
  }
  writeFileSync(join(out,'image-extract.json'),JSON.stringify(proof,null,2));
}
