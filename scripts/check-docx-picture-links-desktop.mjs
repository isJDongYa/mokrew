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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {book,session} from './check-docx-shape-drawing-desktop.mjs';
export {book};

const picture='.document-body .office-page [data-word-picture="1"]';
const link='dialog.word-link-dialog[open]';
const caption='dialog.word-settings[open][aria-label="题注"]';
const menu=label=>'.menu [role^=menuitem][aria-label="'+label+'"]';
const url=link+' input[placeholder="网址"]';
const place=caption+' select[name=placement]';
const first='https://example.org/figure-A',last='https://example.org/figure-B?q=1&scale=2';
export async function checkPictureLink(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const {d,t,draw,wait,history,note}=await session(c,key);
  const file=join(c.project,book[0]);
  const source=readFileSync(file);
  const snapshot=async()=>{
    const blocks=(await t.read({scope:'body',limit:56})).items.filter(b=>b.type==='paragraph');
    const fields=(await t.read({scope:'fields',limit:60})).items.filter(f=>/^SEQ /u.test(f.instruction));
    const image=await draw('1');
    const photo=blocks.findIndex(b=>b.id===image.paragraphId);
    assert.ok(photo>=0);
    const number=blocks.findIndex(b=>b.id===fields[0]?.paragraphId);
    assert.equal(fields.length,1);
    assert.equal(blocks[number].preview,'图 1');
    assert.equal(fields[0].instruction,'SEQ Figure');
    assert.equal(fields[0].result,'1');
    assert.equal(blocks[photo].preview,'');
    assert.equal(Math.abs(photo-number),1);
    return {image,fields,caption:blocks[number],placement:photo>number?'before':'after'};
  };
  let current=await snapshot(),depth=(await d.status()).cursor;
  assert.equal(current.placement,'after');assert.equal(current.image.pictureLink,undefined);note('original',current);
  const escape=async()=>{
    await d.press('Escape','Escape',27);await d.idle();
    await wait(depth);assert.deepEqual(await snapshot(),current);assert.deepEqual(readFileSync(file),source);
  };
  const context=async(label,tag)=>{
    await d.selected();
    const p=await c.mousePoint(picture+' .word-picture-surface');
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...p,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await d.observe(menu(label));
    assert.match(await d.node(menu('超链接…'),'n.textContent'),/⌘K|Ctrl\+K/u);
    await c.shot(tag+'-menu');
    await d.click(menu(label));
  };
  const commit=async(tag,expected)=>{
    const before=current;
    await wait(depth+1);
    const after=await snapshot();note(tag,after);
    assert.deepEqual(after,expected);
    await history('撤销',depth);assert.deepEqual(await snapshot(),before);
    await history('重做',++depth);assert.deepEqual(await snapshot(),after);
    current=after;
    await d.selected();await c.shot(tag+'-redo');
  };
  const showLink=async(tag,shortcut=false)=>{
    if(shortcut){
      await d.selected();await d.click(picture);
      for(const type of ['keyDown','keyUp'])await c.call('Input.dispatchKeyEvent',
        {type,key:'k',code:'KeyK',windowsVirtualKeyCode:75,modifiers:process.platform==='darwin'?4:2});
    }else await context('超链接…',tag);
    await d.observe(url);
    assert.equal(await d.node(link+' input[placeholder="图片"]','n.readOnly'),true);
    assert.equal(await d.node(url,'n.value'),current.image.pictureLink?.href??'');
    await c.shot(tag+'-address');
  };
  const showCaption=async tag=>{
    await context('题注…',tag);
    await d.observe(place);
    for(const [name,value]of Object.entries({label:'图',number:'1',placement:current.placement}))
      assert.equal(await d.node(caption+' [name='+name+']','n?.value'),value);
    assert.equal(await d.node(caption+' .word-settings-preview','n.textContent'),'图 1');
    await c.shot(tag+'-caption');
  };
  if(key==='pictureLink'){
    await showLink('cancel');await d.change(url,first);await escape();
    for(const [tag,href,shortcut]of [['insert',first,false],['change',last,true],['remove',null,false],['restore',last,true]]){
      await showLink(tag,shortcut);
      const image={...current.image};
      if(href){
        await d.change(url,href);await d.click(link+' button[type=submit]');image.pictureLink={href};
      }else{
        await d.click(link+' .word-settings-footer button:first-child');delete image.pictureLink;
      }
      await commit(tag,{...current,image});
    }
    await showCaption('after-link');await escape();
  }else{
    await showCaption('cancel');await d.change(place,'before');await escape();
    for(const [tag,placement]of [['above','before'],['below','after'],['final','before']]){
      await showCaption(tag);await d.change(place,placement);await d.click(caption+' button[type=submit]');
      await commit(tag,{...current,placement});
    }
    await showLink('after-move',true);await escape();
  }
  await t.reopen();
  const reopened=await snapshot();note('reopened',reopened);assert.deepEqual(reopened,current);
  const edit='button.document-mode[aria-label="编辑"]';
  if(await d.node(edit,'!!n'))await d.click(edit);
  await d.observe('.document-body .office-page p[data-word-paper-text]');
  const pages=await t.pages('reopened');
  const title=pages[0].items.find(p=>p.text.trim().length>2);
  await d.clickGlyph('.document-body .office-page p[data-paragraph="'+title.paragraphId+'"]',1);
  await d.idle();
  if(key==='pictureLink')await showLink('reopened',true);else await showCaption('reopened');
  await d.press('Escape','Escape',27);await d.idle();
  const saved=unzipSync(readFileSync(file)),before=unzipSync(source);
  const rels=Buffer.from(saved['word/_rels/document.xml.rels']).toString();
  assert.equal(rels.includes(first),false);assert.equal(rels.includes('figure-B?q=1&amp;scale=2'),key==='pictureLink');
  assert.deepEqual(saved[current.image.resourceId],before[current.image.resourceId]);
  c.passed(key==='pictureLink'?'UI-O082':'UI-O075');
}
