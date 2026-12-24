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
import {join} from 'node:path';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {page,action,owner} from './check-pdf-core-metrics-desktop.mjs';

const source='pdf-26-native-removal-and-revisions.pdf';
export const releaseFixtures=[source];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export async function checkRelease(ctx){
  const {resize,tree,project,openOffice,activeDocument,host,until,ui,hit,evaluate,shot,savedChecklistSamples:out}=ctx;
  const folder=process.env.MOKREW_PDF_RELEASE_DIR;
  const evidence=JSON.parse(readFileSync(join(folder,'access.json')));
  assert.equal(evidence.build,hash(readFileSync(join(tree,'tree-lock.json'))));
  assert.equal(evidence.source,hash(readFileSync(join(project,source))));
  const file='released.pdf';
  copyFileSync(join(folder,file),join(project,file));
  assert.equal(evidence.delivered,hash(readFileSync(join(project,file))));
  const report={build:evidence.build,source:evidence.source,delivered:evidence.delivered};
  await resize(1620,1120);
  await owner(ctx);
  const scan=async(name,label)=>{
    await openOffice(name,page(1));
    const id=await activeDocument();
    const status=await host.runtime.dispatch('document.status',{id});
    const data={id,cursor:status.cursor,revision:status.revision,thumbnails:[]};
    const reader='.document-reading-controls:not([hidden]) ';
    const show=reader+action('缩略图');
    if(!await evaluate(ui(show)+'?.getAttribute("aria-pressed")==="true"'))await hit('read page thumbnails',show);
    for(const n of [1,2,3]){
      const thumb='.office-nav [data-office-pdf-page="'+n+'"]';
      await hit('display page '+n,thumb);
      await until(()=>evaluate(ui(thumb)+'?.getAttribute("aria-current")==="page"'),'page selected '+n);
      const image=await until(()=>evaluate(ui(thumb+' canvas')+'?.toDataURL()'),'native thumbnail '+n);
      const bytes=Buffer.from(image.split(',')[1],'base64');
      const filename=label+'-'+n+'.png';
      writeFileSync(join(out,filename),bytes);
      data.thumbnails.push({file:filename,digest:hash(bytes)});
    }
    const query=async needle=>(await host.runtime.dispatch('document.preview',{id,view:'search',query:needle})).content.matches.length;
    data.sensitive=await query('ARRAY SENSITIVE-26');
    assert.equal((await host.runtime.dispatch('document.status',{id})).cursor,0);
    if(label==='delivered'){
      assert.equal(data.sensitive,0);
      assert.ok(await query('LEFT SURVIVES'));
    }else assert.ok(data.sensitive);
    await shot(label+'-three-thumbnails');
    report[label+'Pages']=data;
    writeFileSync(join(out,'thumbnails.json'),JSON.stringify(report,null,2)+'\n');
    return data;
  };
  const first=await scan(source,'original');
  await ctx.toggleMax(false);
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('update local file list','[role=menuitem][aria-label="刷新"]');
  const copy=await scan(file,'delivered');
  assert.notEqual(copy.id,first.id);
  const differences=first.thumbnails.map((t,i)=>t.digest!==copy.thumbnails[i].digest);
  assert.deepEqual(differences,[true,true,false]);
  console.log('Cold copy navigation refreshed both affected thumbnails and retained the control page.');
}
