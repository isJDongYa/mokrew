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
import {copyFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';

const fixture='pdf-91-linked-contents-pages.pdf';
export const pdfLinkedContentsFixtures=[fixture];

export async function checkPdfLinkedContentsDesktop({openOffice,reopenSavedOffice,saveDocument,activeDocument,host,until,evaluate,ui,
  project,hit,valueOf,waitForForm,shot,toggleMax,resize,passed,savedChecklistSamples}) {
  const canvas=page=>'.pdf-stage[data-page='+JSON.stringify(String(page))+']:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const reader='.document-reading-controls:not([hidden]) ';
  const part=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench',page,pageOffset:page-1,pageLimit:1})).content.pages[0];
  const read=page=>until(()=>evaluate(String.raw`(() => {
    const canvas=${ui(canvas(page))};
    if(!canvas?.width || !canvas?.height) return false;
    const data=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
    let blue=0;
    for(let i=0;i<data.length;i+=4) if(data[i+3]>128&&data[i+2]>data[i]+25&&data[i]<70) blue++;
    return blue>250 && blue;
  })()`),'paint actual contents page '+page);
  const goto=async page=>{
    await until(()=>evaluate('Boolean('+ui(reader+'input[type=number]')+')'),'restore the PDF page input');
    await valueOf(reader+'input[type=number]',String(page));
    await until(()=>evaluate('Boolean('+ui(canvas(page))+')'),'mount target PDF page '+page);
  };
  await resize(1500,1000);
  await openOffice(fixture,canvas(1));
  await hit('switch to native PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('open the page organization tools',ribbon+'[role=tab][aria-label="页面"]');
  await hit('generate a visible linked table of contents',ribbon+'button[aria-label="生成链接目录"]');
  await until(()=>evaluate('!!'+ui('.form-popover input[aria-label="目录标题"]')),'open the PDF contents form');
  await valueOf('.form-popover input[aria-label="目录标题"]','巡检目录');
  await hit('create the native contents pages','.form-popover button[type=submit]');
  await waitForForm();
  const first=await part(1);
  assert.equal(first.textItems[0].text,'巡检目录');
  assert.equal(first.textItems[1].text,'港口巡检');
  assert.equal(first.annotations.length,27);
  await read(1);
  await shot('pdf-91-native-linked-contents-first-page');
  await saveDocument();
  await reopenSavedOffice(fixture,canvas(1));
  await hit('show one paper page at a time',reader+'button[aria-label="单页查看"]');
  await goto(2);
  await read(2);
  const second=await part(2);
  assert.equal(second.annotations.length,8);
  const link=second.annotations.at(-1);
  assert.equal(link.destination.pageNumber,6);
  assert.equal(link.destination.name,'Calibration target');
  await shot('pdf-91-reopened-linked-contents-second-page');
  await hit('follow the actual generated link after native save and reopen',
    '.pdf-stage:not([hidden]) [data-pdf-link='+JSON.stringify(link.id)+']');
  await until(()=>evaluate('Boolean('+ui(canvas(6))+')'),'jump to the original calibration page');
  assert.equal((await part(6)).textItems[0].text,'Calibration room');
  await shot('pdf-91-linked-contents-follow-to-original-page');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-91-linked-contents-desktop-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-E130');
}

export async function checkPdfContentsRevision(ctx) {
  const {activeDocument,evaluate,hit,host,openOffice,project,reopenSavedOffice,resize,saveDocument,
    savedChecklistSamples:out,shot,ui,until,valueOf}=ctx;
  const slide=n=>'.pdf-stage[data-page="'+n+'"]:not([hidden]) canvas.pdf-page';
  const menu=name=>'[role=menuitem][aria-label="'+name+'"]';
  const page=label=>hit(label,'.document-ribbon button[aria-label="'+label+'"]');
  const list=async()=>{
    const revision=(await view(1)).astRevision.revision;
    await until(()=>evaluate('Array.from(document.querySelectorAll(".pdf-stage:not([hidden]) .pdf-surface")).some(e=>e.dataset.pdfRevision==="'+revision+'")'),'fresh page before contents command');
    await page('生成链接目录');
  };
  const send=async(method,params={})=>host.runtime.dispatch('document.'+method,{id:await activeDocument(),...params});
  const view=async n=>(await send('preview',{view:'workbench',page:n,pageOffset:n-1,pageLimit:1})).content;
  const cursor=async ()=>(await send('status')).cursor;
  const state=async()=>{
    const doc=await view(1);
    const pages=[];
    for(let n=1;n<=doc.pageCount;n++){
      const p=(n===1?doc:await view(n)).pages[0];
      pages.push({text:p.textItems.map(t=>t.text),targets:p.annotations.filter(t=>t.subtype==='Link').map(t=>t.destination?.pageNumber)});
    }
    const outline=rows=>rows.map(r=>[r.title,r.pageNumber,outline(r.items??[])]);
    return {pages,outline:outline(doc.outline)};
  };
  const edit=async()=>{
    if(await evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')))await hit('edit PDF','button.document-mode[aria-label="编辑"]');
    await hit('page tools','.document-ribbon [role=tab][aria-label="页面"]');
  };
  const submit=()=>hit('accept the linked contents plan','.form-popover button[type=submit]');
  const capture=async(label,act)=>{
    const before=await state(),n=await cursor();
    await act();
    await until(async()=>await cursor()===n+1,'one '+label+' transaction');
    const result=await state();
    assert.notDeepEqual(result,before);
    for (const direction of ['undo','redo']) {
      await send('command',{direction});
      await until(async()=>await cursor()===(direction==='undo'?n:n+1),'history '+label+' '+direction);
      assert.deepEqual(await state(),direction==='undo'?before:result);
    }
    return result;
  };
  const save=async(label,result,link)=>{
    await saveDocument();
    copyFileSync(join(project,fixture),join(out,'91-'+label+'.pdf'));
    await reopenSavedOffice(fixture,'canvas.pdf-page');
    assert.deepEqual(await state(),result);
    if(link){
      await valueOf('.document-reading-controls:not([hidden]) input[type=number]','1');
      await until(()=>evaluate('!!'+ui(slide(1))),'open first page');
      const info=(await view(1)).pages[0];
      const target=info.annotations.at(-1);
      assert.equal(target.destination.name,'Calibration target');
      assert.equal(target.destination.pageNumber,link);
      assert.ok(info.textItems.some(t=>t.text===String(link)));
      await shot('pdf-91-'+label+'-reopened');
      await hit('follow page number '+link,'.pdf-stage:not([hidden]) [data-pdf-link="'+target.id+'"]');
      await until(()=>evaluate('!!'+ui(slide(link))),'jump to '+link);
      assert.equal((await view(link)).pages[0].textItems[0].text,'Calibration room');
    }
    await shot('pdf-91-'+label+'-after');
  };
  await resize(1460,980);
  await openOffice(fixture,slide(1));
  await edit();
  const root=await state();
  await assert.rejects(send('preview',{view:'contents-plan',action:'remove'}),/没有可更新/);
  const first=await capture('one-page',async()=>{
    await list();
    await until(()=>evaluate('!!'+ui('.form-popover input[aria-label="目录标题"]')),'show a title and bookmark depth');
    await valueOf('.form-popover input[aria-label="目录标题"]','码头检查');
    await valueOf('.form-popover select[aria-label="书签层级"]','top');
    await submit();
  });
  assert.deepEqual(first.pages.slice(1),root.pages);
  assert.deepEqual(first.pages[0].targets,[2,5]);
  assert.equal(first.pages[0].text[0],'码头检查');
  await save('top',first,5);
  await valueOf('.document-reading-controls:not([hidden]) input[type=number]','1');
  await until(()=>evaluate('!!'+ui(slide(1))),'select generated page');
  await edit();
  const inserted=await capture('blank',async()=>{
    await page('插入空白页');
    await hit('insert a sheet before the first body page','.pdf-page-import-preview[open] button[aria-label="确认页面变更"]:enabled');
  });
  assert.deepEqual(inserted.pages[1].text,[]);
  assert.deepEqual(inserted.pages.slice(2),root.pages);
  assert.deepEqual(inserted.pages[0].targets,[3,6]);
  assert.equal(inserted.pages[0].text.at(-1),'5');
  await assert.rejects(send('preview',{view:'contents-plan',title:'Duplicate',position:1}),/已有生成/);
  await edit();
  const prior=(await send('preview',{view:'contents-plan',action:'inspect'})).content;
  assert.deepEqual(prior,{title:'码头检查',pages:[1],topLevel:true});
  const refreshed=await capture('updated',async()=>{
    await list();
    await hit('refresh generated pages',menu('更新目录')).catch(async e=>{
      console.log('contents menu',await evaluate('Array.from(document.querySelectorAll(".menu,.form-popover"),x=>x.innerText)'));
      await shot('pdf-91-menu-failure');throw e;
    });
    await until(()=>evaluate(ui('.form-popover input[aria-label="目录标题"]')+'?.value==="码头检查"'),'persisted title');
    assert.equal(await evaluate(ui('.form-popover select[aria-label="书签层级"]')+'.value'),'top');
    await submit();
  });
  assert.deepEqual(refreshed.pages.slice(1),inserted.pages.slice(1));
  assert.deepEqual(refreshed.pages[0].targets,[3,6]);
  assert.deepEqual(refreshed.pages[0].text.filter(t=>/^[0-9]+$/.test(t)),['3','6']);
  assert.deepEqual(refreshed.outline,inserted.outline);
  await save('updated',refreshed,6);
  await edit();
  const removed=await capture('removed',async()=>{
    await list();
    await hit('remove just the generated contents',menu('删除目录页 1'));
    await shot('pdf-91-removal-scope');
    await hit('confirm the exact marked page',menu('确认删除目录页 1'));
  });
  assert.deepEqual(removed.pages,refreshed.pages.slice(1));
  const shift=rows=>rows.map(([title,n,items])=>[title,n?n+1:n,shift(items)]);
  assert.deepEqual(removed.outline,shift(root.outline));
  await save('removed',removed);
}
