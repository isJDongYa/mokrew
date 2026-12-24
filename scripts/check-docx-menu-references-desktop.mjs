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
import {book,session} from './check-docx-shape-drawing-desktop.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
export {book};
const paper='.document-body .office-page';
const modal='dialog.word-settings[open]';
const para=id=>paper+' p[data-paragraph="'+id+'"]';
const field=name=>modal+' [name="'+name+'"]';
const preview=modal+' .word-settings-preview';
const references=['脚注和尾注…','题注…','交叉引用…','目录…','索引…'];

export async function checkReferenceMenu(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const {d,t,wait,history,note}=await session(c,key);
  const state=async()=>{
    const body=(await t.read({scope:'body',limit:100})).items;
    const fields=(await t.read({scope:'fields',limit:100})).items;
    const stories=(await t.read({scope:'stories',limit:80})).items.filter(item=>['footnote','endnote'].includes(item.kind));
    const bookmarks=(await t.read({scope:'bookmarks',limit:90})).items;
    const {contents}=await t.read({scope:'overview'});
    return {body,fields,stories,bookmarks,contents};
  };
  let current=await state(),depth=(await d.status()).cursor;
  const original=current;
  const change=async(tag,run)=>{
    await run();await wait(depth+1);await d.idle();
    const applied=await state();note(tag,applied);await c.shot(tag);
    await history('撤销',depth);assert.deepEqual(await state(),current);
    await history('重做',++depth);assert.deepEqual(await state(),applied);
    current=applied;
    return applied;
  };
  const point=async(b,start=1)=>{
    const selector=para(b.id);await d.observe(selector);
    await d.node(selector,'n.scrollIntoView({block:"center",behavior:"instant"})');
    await d.idle();await d.clickGlyph(selector,1);await d.select(selector,selector,start,start);
    await d.idle();
  };
  const escape=async()=>{
    await d.press('Escape','Escape',27);await d.idle();
    await wait(depth);assert.deepEqual(await state(),current);
  };
  const reopen=async()=>{
    await t.pages('live');await t.reopen();const pages=await t.pages('reopened');
    const restored=await state();note('reopened',restored);
    assert.deepEqual(restored,current);
    return pages;
  };
  const click=async(selector,link=false)=>{
    await d.observe(selector);
    await d.node(selector,'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
    const p=await c.mousePoint(selector);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...p,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,modifiers:link?(process.platform==='darwin'?4:2):0});
    await d.idle();
  };
  const ribbon=key==='ribbonIndex';
  const id=ribbon?4:['Notes','Caption','Cross','Contents','Index'].indexOf(key.slice('nativeInsertRef'.length));
  const verify=async(press,rows)=>{

    const invoke=async n=>{
      if(ribbon)return d.command('插入索引');
      await press('引用',references[n]);
      assert.deepEqual(rows('引用').filter(row=>row.visible).map(row=>row.route.at(-1)),references);
      if(n!==4)await d.observe(modal);
    };
    if(id===0){
      const links=()=>c.evaluate(`[...document.querySelectorAll('${paper} [data-word-note-ref]')].map(el=>[el.dataset.wordNoteRef,el.textContent])`);
      const before=await links();assert.equal(before.length,1);assert.ok(before[0][0].startsWith('footnote:'));
      const setup=async phase=>{
        await point(original.body[1],5);await invoke(0);
        await d.observe(field('footnoteStart'));
        await d.click(modal+' [role=tab][aria-label="尾注"]');
        await d.fill('endnoteFormat','upperRoman');await d.fill('endnoteStart',3);
        await d.fill('endnoteScope','all');await d.fill('endnoteRestart','continuous');
        assert.match(await d.node(preview,'n.textContent'),/III/u);
        await c.shot('notes-'+phase);
      };
      await setup('cancel');await escape();
      await change('insert-note',async()=>{await setup('confirm');await d.click(modal+' [data-word-insert]')});
      assert.equal(current.stories.length,2);
      const after=await links();note('labels',{before,after});
      assert.ok(after.some(([id,text])=>id===before[0][0]&&text===before[0][1]));
      const [name,text]=after.find(([id])=>id.startsWith('endnote:'));
      assert.equal(text,'III');
      await reopen();assert.deepEqual(await links(),after);
      const mark='a[data-word-note-ref="'+name+'"]',back='a[data-word-note-back="'+name+'"]';
      for(const [from,to,tag]of [[mark,back,'body'],[back,mark,'ref']]){
        await click(from);await c.until(()=>d.node(to,'n===document.activeElement'),'note '+tag);
        await c.shot('jump-'+tag);
      }
    }else if(id===3){
      const setup=async phase=>{
        await point(original.body[1]);await invoke(3);
        await d.fill('depth','1');await d.fill('pages',true);
        await c.shot('contents-'+phase);
      };
      await setup('cancel');await escape();
      await change('insert-contents',async()=>{await setup('confirm');await d.submit()});
      const headings=original.body.filter(b=>b.styleId==='Heading1');
      assert.equal(current.contents.items.length,1);
      const pages=await reopen();
      const entries=current.body.filter(b=>b.type==='paragraph'&&b.styleId==='TOC1');
      assert.equal(entries.length,headings.length);
      const positions=[];
      for(const [i,h]of headings.entries()){
        const page=pages.find(p=>p.items.some(item=>item.paragraphId===h.id));
        const text=await d.node(para(entries[i].id),'n.textContent');
        assert.ok(text.startsWith(h.preview)&&text.trimEnd().endsWith(page.label));
        positions.push({heading:h.preview,text,page:page.label});
      }
      note('contents-order',{positions});
      await click(para(entries.at(-1).id)+' a[data-word-bookmark-ref]');
      await c.until(()=>d.node(para(headings.at(-1).id),'n.getBoundingClientRect().top>=0&&n.getBoundingClientRect().top<innerHeight/2'),'last heading reached');
      await c.shot('contents-jump');
    }
    else if(id===1||id===2){
      const caption='风向记录',description='图 1 — '+caption;
      const openCaption=async tag=>{
        await d.selected();await invoke(1);
        assert.equal(await d.node(field('label'),'n.value'),'图');
        await d.fill('text',caption);
        for(const placement of ['before','after']){
          await d.fill('placement',placement);
          assert.equal(await d.node(preview,'n.textContent'),description);
          await c.shot(tag+'-'+placement);
        }
      };
      await openCaption('cancel');await escape();
      const added=await change('new-caption',async()=>{await openCaption('picture');await d.submit()});
      const index=added.body.findIndex(b=>b.type==='image');
      const line=added.body[index+1];assert.equal(line.styleId,'Caption');assert.equal(line.preview,description);
      const findRef=state=>state.fields.find(f=>/^REF /u.test(f.instruction));
      const locate=async tag=>{
        const target=current.body.find(item=>item.id===line.id);
        const ref=findRef(current);
        assert.equal(ref.result,target.preview);
        const link=para(ref.paragraphId)+' a[data-word-bookmark-ref]';
        await click(link,true);
        await c.until(()=>c.evaluate('getSelection().toString()==='+JSON.stringify(target.preview)),'caption reference reaches target');
        await c.shot('jump-'+tag);
      };
      if(id===2){
        await point(original.body[1],5);
        await invoke(2);await d.fill('kind','caption');
        const value=await d.node(field('target'),'[...n.options].find(o=>o.textContent.endsWith("风向记录")).value');
        await d.fill('target',value);await d.fill('mode','text');await d.fill('link',true);
        assert.ok((await d.node(preview,'n.textContent')).endsWith(description));await c.shot('xref-preview');
        const inserted=await change('new-reference',d.submit);assert.equal(findRef(inserted).result,description);
        await locate('first');
      }else{
        await change('edit-description',async()=>{
          await point(line,line.length);await c.call('Input.insertText',{text:'表'});
        });
        assert.equal(current.body.find(b=>b.id===line.id).preview,description+'表');
      }
      await change('earlier-caption',async()=>{
        await point(original.body[4]);await invoke(1);await d.fill('text','设备示意');await d.submit();
      });
      await change('refresh',()=>d.command('更新所有正文域'));
      const final=current.body.find(item=>item.id===line.id);
      assert.equal(final.preview,'图 2 — '+caption+(id===1?'表':''));
      if(id===2)await locate('renumbered');
      await reopen();
      await d.node(para(line.id),'n.scrollIntoView({block:"center",behavior:"instant"})');
      await d.idle();await c.shot('caption-cold');
    }
    else if(id===4){
      const sources=[original.body[3],original.body[19]];
      const form='.form-popover form',submit=form+' button[type=submit]';
      const control=name=>form+' [aria-label="'+name+'"]';
      const insertPreview=form+' .word-index-preview';
      const openIndex=async()=>{
        await point(original.body[1],original.body[1].length);
        await invoke(4);await d.observe(insertPreview);
      };
      const entries=()=>d.node(insertPreview,'Array.from(n.children,row=>row.textContent)');
      await openIndex();assert.deepEqual(await entries(),[]);await c.shot('index-empty');await escape();
      for(const [i,source]of sources.entries()){
        await change('marker-'+i,async()=>{
          await point(source);
          assert.equal(await d.select(para(source.id),para(source.id),0,source.length),source.preview);
          await d.idle();await d.command('标记索引条目');await d.observe(control('主条目'));
          assert.equal(await d.node(control('主条目'),'n.value'),source.preview);
          await d.click(submit);
        });
      }
      const pages=await t.pages('marked');
      const expected=sources.map(p=>({text:p.preview,label:pages.find(page=>page.items.some(i=>i.paragraphId===p.id)).label}))
        .sort((a,b)=>a.text.localeCompare(b.text,'zh-CN-u-co-stroke'));
      await openIndex();await d.change(control('栏数'),'2');await d.change(control('排序依据'),'stroke');
      const actual=await entries();note('index-preview',{expected,actual});
      assert.deepEqual(actual,expected.map(p=>p.text+', '+p.label));
      assert.equal(await d.node(insertPreview,'n.style.columnCount'),'2');
      await c.shot('index-preview');await change('insert-index',()=>d.click(submit));
      const value=current.fields.find(f=>/^INDEX/u.test(f.instruction));
      assert.ok(value.instruction.includes('\\c "2"'));
      assert.deepEqual(value.result.split('\n'),actual);
      await reopen();
      const group=para(value.paragraphId)+' .word-index-columns';
      await d.observe(group);await d.node(group,'n.scrollIntoView({block:"center",behavior:"instant"})');
      const geometry=await d.node(group,`(()=>{
        const range=document.createRange(),walker=document.createTreeWalker(n,NodeFilter.SHOW_TEXT);
        const positions=[];
        while(walker.nextNode()){
          const text=walker.currentNode;if(!text.data.trim())continue;
          range.selectNodeContents(text);positions.push({text:text.data,x:range.getBoundingClientRect().left});
        }
        return {count:getComputedStyle(n).columnCount,width:n.getBoundingClientRect().width,positions,html:n.innerHTML.slice(0,900)};
      })()`);
      note('index-columns',geometry);assert.equal(geometry.count,'2');
      assert.ok(geometry.positions.at(-1).x-geometry.positions[0].x>geometry.width*.45);
      await c.shot('index-reopened');
    }
  };
  if(ribbon)await verify();else await runNativeMenu(c,key,verify);
  c.passed(ribbon?'UI-T228-columns':'UI-N'+(190+id));
}
