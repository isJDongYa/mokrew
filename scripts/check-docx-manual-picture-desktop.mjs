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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {probe,floatFixtures} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';
export {floatFixtures};

const page=n=>'.document-body .office-page[data-document-page="'+n+'"]';
const input='docx-72-berth-route.png';
const preview='.word-text-box-placement > img';
const armed='.document-body[data-word-place-text-box="word.insertImage"]';
const near=(x,y)=>assert.ok(Math.abs(x-y)<.5,x+' expected '+y);
export async function manualPicture(c){
  const name=floatFixtures[0],d=pictures(c),t=probe(c,name);
  const media=join(c.mediaFixture,'__echoink_document_fixtures__','docx',input);
  copyFileSync(media,join(c.project,input));
  copyFileSync(media,join(c.savedChecklistSamples,input));
  copyFileSync(join(c.project,name),join(c.savedChecklistSamples,'input-'+name));
  await t.open();
  let pages=await t.pages('input');
  if(pages.length<2){
    const target=pages[0].items.find(p=>p.text.startsWith('Transfer the survey marker'))??pages[0].items.at(-2);
    await t.edit({kind:'word.setParagraphFormat',paragraphId:target.paragraphId,paragraphFormat:{pageBreakBefore:true}});
    await d.observe(page(2));pages=await t.pages('split');
  }
  const first=page(1)+' p[data-paragraph="'+pages[0].items[0].paragraphId+'"]';
  await d.clickGlyph(first,1);await d.idle();
  const before=await d.status();
  const list=async()=>(await t.read({scope:'drawings',limit:32})).items.map(q=>q.id);
  const ids=await list();
  const data={name,input,ids,pageCount:pages.length};
  const note=values=>{Object.assign(data,values);t.report('manual-placement',data)};
  const point=async(type,at)=>{
    await c.call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await d.idle();
  };
  const bounds=s=>d.node(s,'n.getBoundingClientRect().toJSON()');
  const restored=async()=>{
    await c.until(()=>d.node(armed+','+preview,'!n'),'leave manual placement');
    assert.notEqual(await d.node('.document-body','getComputedStyle(n).cursor'),'crosshair');
  };
  const choose=async()=>{
    if(!await d.node('[data-office-tab=insert]','n.ariaSelected==="true"'))await d.click('[data-office-tab=insert]');
    await d.tool('放置图片');await d.pick(input);await d.observe(armed);
    assert.equal(await d.node(armed,'getComputedStyle(n).cursor'),'crosshair');
  };
  const unchanged=async()=>{
    assert.equal((await d.status()).cursor,before.cursor);assert.deepEqual(await list(),ids);
  };
  await choose();
  await d.press('Escape','Escape',27);
  await restored();await unchanged();note({cancelled:true});
  const draw=async cancel=>{
    await choose();
    await d.node(page(1),'n.scrollIntoView({block:"end",behavior:"instant"})');
    const scroller=await d.node(page(1),`(()=>{
      let p=n.parentElement;
      while(p&&p.scrollHeight-p.clientHeight<=5)p=p.parentElement;
      if(p)p.scrollTop+=280;
      return p?.className;
    })()`);
    await d.idle();
    const startPage=await bounds(page(1)),endPage=await bounds(page(2));
    const start={x:Math.round(startPage.left+150),y:Math.round(startPage.bottom-53)};
    const end={x:Math.round(endPage.left+342),y:Math.round(endPage.top+148)};
    note({startPage,endPage,start,end,scroller});
    await point('mousePressed',start);
    await point('mouseMoved',end);
    await d.observe(preview);
    await c.until(()=>d.node(preview,'n?.complete&&n.naturalWidth>0'),'show decoded image preview');
    const ghost=await bounds(preview);
    note({ghost});
    await c.shot(cancel?'image-before-cancel':'image-before-release');
    if(cancel)await d.press('Escape','Escape',27);
    await point('mouseReleased',end);
    await restored();
    if(cancel)await unchanged();
    return {ghost,endPage};
  };
  await draw(true);
  const {ghost,endPage}=await draw(false);
  await c.until(async()=>(await d.status()).cursor===before.cursor+1,'single picture command');
  const remaining=(await list()).filter(id=>!ids.includes(id));
  assert.equal(remaining.length,1);
  const id=remaining[0];
  const read=async()=>(await t.read({scope:'drawings',id})).item;
  const after=await read();
  const img='[data-word-picture="'+id+'"]';
  await d.observe(img);
  const shown=await d.node(img,'({page:n.closest(".office-page").dataset.documentPage,box:n.getBoundingClientRect().toJSON()})');
  note({after,shown});
  assert.equal(shown.page,'2');assert.equal(after.name,input);assert.equal(after.placement,'floating');
  assert.ok(pages[1].items.some(p=>p.paragraphId===after.paragraphId));
  near(ghost.width,192);near(ghost.height,148);near(ghost.top,endPage.top);
  near(ghost.width,shown.box.width);near(ghost.height,shown.box.height);
  near(after.horizontalOffset,(ghost.left-endPage.left)*.75);near(after.verticalOffset,0);
  near(after.width,144);near(after.height,111);
  await c.shot('image-placed');
  await d.history('撤销');await c.until(async()=>(await d.status()).cursor===before.cursor,'undo image placement');
  await unchanged();await d.history('重做');await c.until(async()=>(await d.status()).cursor===before.cursor+1,'redo image placement');
  assert.deepEqual(await read(),after);
  await t.reopen();
  const cold=await read();assert.deepEqual(cold,after);
  await d.observe(page(2)+' '+img);
  const bytes=unzipSync(readFileSync(join(c.project,name)))[cold.resourceId];
  assert.ok(bytes);assert.deepEqual(Buffer.from(bytes),readFileSync(media));
  note({cold,mediaBytes:bytes.length});
  await d.node(img,'n.scrollIntoView({block:"center",behavior:"instant"})');
  await d.idle();await c.shot('image-reopened');
  c.passed('UI-T129');
}
