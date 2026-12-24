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
import { benchTab, draftFinalizeFixtures, hash, pageFixtures, prepare, press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,existsSync,renameSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {action} from './check-pdf-core-metrics-desktop.mjs';
import {exposePdfRibbonCommand as expose,key} from './check-pdf-local-desktop.mjs';

export {pageFixtures,draftFinalizeFixtures};
export const chosenPages=['pdf-59-canal-print-range-and-paper.pdf'];

async function exportsFor(ctx,compact,fixture) {
  const {host,activeDocument,savedChecklistSamples:dir,evaluate,ui,until,call,valueOf}=ctx;
  const {record,query,status,source,path}=await prepare(ctx,compact,fixture);
  const id=await activeDocument(),initial=await status();
  const {snapshot}=await query('overview');
  const archive=fixture===pageFixtures[0],name=fixture.slice(0,-4);
  const agent=async(page,dpi,pdfPageOutput,background='white')=>{
    const input={id,snapshot,page,dpi,imageMode:'page',background,pdfPageOutput};
    let result=await host.runtime.dispatch('tool.invoke',{name:'document_render',input,session:ctx.firstChat.id,workspace:ctx.workspace.id});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource));
    if(!result.ok)throw new Error(result.text);
    return host.runtime.resources.bytes(result.resources[0]);
  };
  for(const [imageFormat,quality,background] of [['png',60],['jpeg',0],['jpeg',101],['jpeg',42.5],['jpeg',88,'transparent'],['jpeg','24'],['other',10]])
    await assert.rejects(agent(1,144,{imageFormat,quality},background));
  const combinations=fixture===chosenPages[0]?[[96,'png',0,[2]],[144,'png',0,[2,3]]]:archive?[[96,'png',90,[1,3,6]],[144,'jpeg',270,[1,3,6]],[96,'jpeg',0,[6,1,3]]]:
    [[72,'png',0,[1]],[180,'png',0,[1]],[180,'jpeg',0,[1]]];
  const report={fixture,source,snapshot,outputs:[]};
  const d='dialog.pdf-image-output[open] ',input=label=>d+'[aria-label="'+label+'"]';
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dir});
  try {
    for(const [dpi,imageFormat,turn,pages] of combinations){
      const batch=pages.length>1;
      const jpeg=imageFormat==='jpeg',ext=jpeg?'jpg':'png',tag=imageFormat+'-'+dpi;
      await benchTab(ctx,'转换');
      await press(ctx,await expose(ctx,'当前页转图片'));
      await until(()=>evaluate('!!'+ui(d+'img')+'?.naturalWidth'),'initial image');
      await valueOf(input('页码范围'),pages.join(','));
      await valueOf(input('分辨率 (dpi)'),String(dpi));
      await valueOf(input('顺时针旋转'),String(turn));
      if(jpeg){
        await valueOf(input('页面背景'),'transparent');
        await valueOf(input('图像格式'),'jpeg');
        const background=ui(input('页面背景'));
        assert.ok(await evaluate(background+'.disabled && '+background+'.value==="white"'));
        await valueOf(input('图像格式'),'png');
        assert.ok(await evaluate('!'+background+'.disabled && '+background+'.value==="transparent"'));
        await valueOf(input('图像格式'),'jpeg');
        await valueOf(input('JPEG 品质'),'101');
        await until(()=>evaluate(ui(d+'[role=status]')+'.textContent.includes("100") && '+ui(d+'footer button')+'.disabled'),'invalid quality');
        await record(tag+'-invalid');
        await valueOf(input('JPEG 品质'),'92');
      }
      const accept=d+action('导出 '+imageFormat.toUpperCase())+':enabled';
      await until(()=>evaluate('!!'+ui(accept)+' && !!'+ui(d+'img')+'?.naturalWidth'),'configured output').catch(async e=>{
        console.log(await evaluate(ui(d.trim())+'?.innerText'));await ctx.shot('pdf-image-preview');throw e;
      });
      assert.equal(await evaluate('!!'+ui(input('JPEG 品质'))+'.offsetWidth'),jpeg);
      const prefix='data:image/'+imageFormat+';base64,',preview=await evaluate(ui(d+'img')+'.src');
      assert.ok(preview.startsWith(prefix));
      const bytes=Buffer.from(preview.slice(prefix.length),'base64');
      const label=await evaluate(ui(d+'figcaption')+'.textContent');
      assert.ok(label.includes(String(pages[0])));
      await record(tag+'-ready',undefined,{dpi,pages,turn,imageFormat,label});
      await press(ctx,accept);
      const downloaded=join(dir,name+(batch?'-images.zip':'-'+pages[0]+'.'+ext));
      await until(()=>existsSync(downloaded)&&readFileSync(downloaded).length>=bytes.length,'desktop download');
      const stored=tag+(batch?'.zip':'.'+ext);
      renameSync(downloaded,join(dir,stored));
      await until(()=>evaluate('!'+ui(d.trim())),'end output');
      if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
      const payload=readFileSync(join(dir,stored)),members=pages.map(page=>name+'-'+page+'.'+ext);
      const entries=batch?unzipSync(payload):{[members[0]]:payload};
      assert.deepEqual(Object.keys(entries),members);
      assert.equal(hash(entries[members[0]]),hash(bytes));
      const results=[];
      for(const [i,page] of pages.entries()){
        const options={turn,imageFormat,...(jpeg?{quality:92}:{})};
        const original=Buffer.from(entries[members[i]]),render=await agent(page,dpi,options);
        assert.equal(hash(render),hash(original));
        if(fixture===chosenPages[0]){
          const {width,height}=await query('page',{page});
          assert.deepEqual([original.readUInt32BE(16),original.readUInt32BE(20)],
            [Math.ceil(width*dpi/72),Math.ceil(height*dpi/72)]);
        }
        results.push({page,entry:members[i],sha256:hash(original),bytes:original.length});
      }
      report.outputs.push({dpi,stored,turn,imageFormat,label,results});
      console.log('exported',stored,label,members);
    }
  }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
  assert.equal(hash(readFileSync(path)),source);
  assert.equal((await query('overview')).snapshot,snapshot);
  assert.equal((await status()).revision,initial.revision);
  assert.equal((await status()).dirty,false);
  writeFileSync(join(dir,'published.json'),JSON.stringify(report,null,2));
}
export const archiveWide=ctx=>exportsFor(ctx,false,pageFixtures[0]);
export const archiveCompact=ctx=>exportsFor(ctx,true,pageFixtures[0]);
export const qualityWide=ctx=>exportsFor(ctx,false,draftFinalizeFixtures[0]);
export const qualityCompact=ctx=>exportsFor(ctx,true,draftFinalizeFixtures[0]);
export const chosenWide=ctx=>exportsFor(ctx,false,chosenPages[0]);
export const chosenCompact=ctx=>exportsFor(ctx,true,chosenPages[0]);
