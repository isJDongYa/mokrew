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
import {createHash} from 'node:crypto';
import {unzipSync} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';

export const book=['docx-01-operations-handbook.docx'];
export const headers=['docx-69-tidal-intake-headers.docx'];
const paper='.document-body .office-page ';
const tab='.document-ribbon:not([hidden]) [data-office-tab="insert"]';
const menu='.word-cover-gallery[role=dialog] ';
const library=menu+'.word-cover-library';
const remove=menu+'button[aria-label="删除封面页"]';
const tile=id=>library+' [data-word-cover-template="'+id+'"]';
const paragraph=p=>paper+'p[data-paragraph="'+p.paragraphId+'"]';
const titles={lattice:'晶格型',checks:'格纹型',sunrise:'自然型',blocks:'色块型',standard:'标准型',minimal:'简约型',monochrome:'黑白型',note:'设计型'};
const texts=pages=>pages.map(p=>p.items.map(i=>i.text));

async function test(c,id,name=book[0]){
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  const t=probe(c,name),d=pictures({...c,evaluate}),file=join(c.project,name),events=[];
  copyFileSync(file,join(c.savedChecklistSamples,'input-'+name));
  await t.open();
  const note=(label,data)=>{
    events.push({label,...data});
    console.log(label,JSON.stringify(data).slice(0,300));
    t.report('covers',{name,id,events});
  };
  const snapshot=async label=>{
    await d.idle();
    const pages=await t.pages(label);
    const rows=(await t.read({scope:'drawings',limit:40})).items;
    const ast=await Promise.all(rows.map(async({id})=>(await t.read({scope:'drawings',id})).item));
    const {cursor,revision,dirty}=await d.status();
    note(label,{cursor,revision,dirty,text:texts(pages),ast});
    return {pages,ast,cursor};
  };
  const initial=await snapshot('original');
  const second=initial.pages[1]?.items.find(i=>i.paragraphId&&i.text.trim().length>3);
  if(id==='lattice'){
    assert.ok(second);
    await d.clickGlyph(paragraph(second),1);await d.idle();
    const caret=await d.cursor();
    note('second-page',{caret});
    assert.equal(caret.page,2);
  }
  const artByTemplate=new Map();
  const readHeaders=async()=>{
    const rows=(await t.read({scope:'stories',limit:100})).items.filter(i=>i.kind==='header');
    const parts=unzipSync(readFileSync(file));
    // Unnumbered paragraphs receive provisional IDs in document order.
    // Check the story address and content plus exact native bytes instead.
    return Promise.all(rows.map(async({id})=>{
      const items=(await t.read({scope:'stories',id})).items.map(({id,...item})=>item);
      const hash=createHash('sha256').update(parts[id.split(':').at(-1)]).digest('hex');
      return {id,items,hash};
    }));
  };
  if(id==='standard'){
    initial.outline=(await t.read({scope:'outline',limit:100})).items;
    note('original-outline',{outline:initial.outline});
  }
  if(id==='minimal'){
    initial.headers=await readHeaders();note('original-headers',{headers:initial.headers});
  }
  const show=async enabled=>{
    if(!await d.node(tab,'n?.ariaSelected==="true"'))await d.click(tab);
    await d.tool('封面选项');
    await d.observe(library);
    assert.equal(await d.node(remove,'!n.disabled'),enabled);
    const names=await d.node(library,'Array.from(n.querySelectorAll("[data-word-cover-template]"),b=>b.title)');
    assert.deepEqual(names,Object.values(titles));
    note('library',{enabled,names});
    const thumbnail=async key=>d.node(tile(key),`Array.from(n.querySelectorAll('[data-cover-paint]'),mark=>({
      shape:mark.dataset.coverPaint,fill:mark.style.backgroundColor,
      x:parseFloat(mark.style.left)*5.2,y:parseFloat(mark.style.top)*7.2,w:parseFloat(mark.style.width)*5.2,h:parseFloat(mark.style.height)*7.2
    }))`);
    for(const key of Object.keys(titles))artByTemplate.set(key,await thumbnail(key));
    if(id==='lattice'&&!enabled&&events.filter(e=>e.label==='library').length===1){
      const scroll=()=>d.node(library,`({
        top:n.scrollTop,limit:n.scrollHeight-n.clientHeight,body:document.querySelector('.document-body').scrollTop,
        groups:Array.from(n.querySelectorAll('.word-style-gallery-mixed'),g=>[g.textContent,...Array.from(g.nextElementSibling.children,b=>b.title)]),
        visible:Array.from(n.querySelectorAll('button')).filter(b=>b.getBoundingClientRect().top>=n.getBoundingClientRect().top-1&&b.getBoundingClientRect().bottom<=n.getBoundingClientRect().bottom+1).map(b=>b.title)
      })`);
      const first=await scroll();
      assert.ok(first.limit>0&&first.body>0&&first.top===0);
      const point=await c.mousePoint(library);
      for(const deltaY of [520,-520]){
        await c.call('Input.dispatchMouseEvent',{type:'mouseWheel',...point,deltaX:0,deltaY});
        const down=deltaY>0;
        const after=await c.until(async()=>{const result=await scroll();if(Math.abs(result.top-(down?result.limit:0))<1)return result},'scroll gallery');
        note(down?'last-category':'return-to-first',{first,after});
        assert.equal(after.body,first.body);
        assert.deepEqual(after.groups,[['商务',...names.slice(0,5)],['简历',...names.slice(5)]]);
        assert.ok(after.visible.includes(down?'设计型':'晶格型'));
        await c.shot(down?'cover-gallery-end':'cover-gallery-return');
      }
    }

  };
  const wait=target=>c.until(async()=>(await d.status()).cursor===target,'single cover operation '+target);
  async function choose(template,enabled=false){
    const depth=(await d.status()).cursor;
    await show(enabled);
    const selector=template?tile(template):remove;
    await d.node(selector,'n.scrollIntoView({block:"nearest",behavior:"instant"})');await d.idle();
    await c.shot('cover-gallery-'+(template||'remove'));
    await d.click(selector);
    await wait(depth+1);
    await c.until(()=>c.evaluate('document.querySelectorAll(".document-body .office-page[data-document-page]").length==='+ (initial.pages.length+(template?1:0))),'count after inserting '+template);
    if(template)await d.node(paper+'[data-word-picture], '+paper+'p','n.closest(".office-page").scrollIntoView({block:"start"})');
    await d.idle();
    const state=await snapshot(template||'remove');
    await c.shot('cover-applied-'+(template||'remove'));
    return state;
  }
  const original=texts(initial.pages);
  original[0].unshift(''); // Empty fragment of the explicit page break.
  const inspect=async(state,template,label)=>{
    assert.deepEqual(texts(state.pages.slice(1)),original);
    const [art]=state.ast;
    assert.equal(art.name,titles[template]);
    assert.ok(art.anchor?.behindText&&art.anchor.locked);
    const shapes=art.group.items[0].items;
    const thumbnail=artByTemplate.get(template);
    assert.equal(shapes.length,thumbnail.length);
    shapes.forEach((shape,index)=>{
      const mark=thumbnail[index];
      assert.equal(shape.geometry,mark.shape);
      assert.deepEqual(shape.fill.slice(1).match(/../g).map(v=>parseInt(v,16)),mark.fill.match(/\d+/g).map(Number));
      for(const [a,b] of [['x','x'],['y','y'],['width','w'],['height','h']])
        assert.ok(Math.abs(shape[a]/1000-mark[b])<.01);
    });
    note(label+'-thumbnail',{template,thumbnail});

    const selector=paper+'[data-word-shape-group="'+art.id+'"]';
    await d.observe(selector);
    const frame=await d.node(selector,`(()=>{
      const page=n.closest('.office-page'),p=page.getBoundingClientRect(),r=n.getBoundingClientRect();
      return {page:page.dataset.documentPage,x:r.x-p.x,y:r.y-p.y,w:r.width,h:r.height,
        count:document.querySelectorAll('[data-word-shape-group="'+n.dataset.wordShapeGroup+'"]').length};
    })()`);
    note(label+'-layout',{frame,count:shapes.length,colors:[...new Set(shapes.map(i=>i.fill))]});
    assert.equal(frame.page,'1');assert.equal(frame.count,1);
    assert.ok(Math.abs(frame.w-art.width*4/3)<2&&Math.abs(frame.h-art.height*4/3)<2);
    return selector;
  };
  const history=async(stage,depth,expected)=>{
    await d.history(stage);await wait(depth);
    await c.until(()=>c.evaluate('document.querySelectorAll(".document-body .office-page[data-document-page]").length==='+expected.pages.length),'history published '+stage);
    const actual=await snapshot(stage+'-'+depth);
    assert.deepEqual(texts(actual.pages),texts(expected.pages));
    assert.deepEqual(actual.ast,expected.ast);
  };
  const overwrite=async(selector,text,value)=>{
    await d.clickGlyph(selector,1);
    await d.idle();
    assert.equal(await d.select(selector,selector,0,text.length),text);
    await d.idle();await d.typing(value);await d.idle();
  };
  const first=id==='blocks'?'lattice':id;
  const state=await choose(first);
  const artSelector=await inspect(state,first,'insert');
  const title=state.pages[0].items.find(i=>i.text===(id==='minimal'?'姓名':id==='note'?'个人简历':'文档标题'));
  const box=id==='monochrome'?state.ast.find(i=>i.box):null;
  const selector=box?paper+'[data-word-text-box="'+box.id+'"] [data-word-box-paragraph="0"]':paragraph(title);
  if(id==='checks'){
    const pt=await d.node(artSelector,'({x:n.getBoundingClientRect().left+128,y:n.getBoundingClientRect().top+70})');
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,...pt,button:'left',clickCount:1});
    await d.idle();await c.shot('cover-decoration');
    await d.press('Escape','Escape',27);await d.idle();
    assert.equal((await d.status()).cursor,state.cursor);
  }
  const value=box?'观测员简历':id==='minimal'?'沈岚':id==='blocks'?'被替换的标题':'北湾核验';
  await overwrite(selector,box?'个人简历':title.text,value);
  await wait(state.cursor+1);
  let changed=await snapshot('changed');
  await c.shot('cover-changed');
  const verifyText=async (state,value)=>{
    if(!box){assert.ok(texts(state.pages)[0].includes(value));return}
    const target=state.ast.find(i=>i.id===box.id);
    assert.equal(target.box.direction,'eaVert');assert.equal(target.text,value);
    const normal=paragraph(state.pages[1].items.find(i=>i.text.trim().length));
    const direction=await d.node(normal,'getComputedStyle(n).writingMode');
    const vertical=await d.node(paper+'.word-text-box-story [data-word-box-paragraph="0"]',`(()=>{
      const w=document.createTreeWalker(n,NodeFilter.SHOW_TEXT);w.nextNode();
      const chars=Array.from(w.currentNode.textContent,(_,i)=>{
        const range=new Range();range.setStart(w.currentNode,i);range.setEnd(w.currentNode,i+1);
        return range.getBoundingClientRect().top;
      });
      return {chars,mode:getComputedStyle(n).writingMode};
    })()`);
    note('direction',{direction,vertical});
    assert.equal(direction,'horizontal-tb');assert.equal(vertical.mode,'vertical-rl');
    assert.equal(vertical.chars.length,value.length);
    assert.ok(vertical.chars.every((v,i,a)=>!i||v>a[i-1]));
  };
  await verifyText(changed,value);
  await history('撤销',state.cursor,state);
  await history('重做',changed.cursor,changed);
  if(id==='blocks'){
    const old=changed;
    changed=await choose(id,true);
    await inspect(changed,id,'replace');
    assert.equal(changed.ast.length,state.ast.length);
    assert.ok(!texts(changed.pages).flat().includes(value));
    await history('撤销',old.cursor,old);await history('重做',changed.cursor,changed);
  }
  if(id==='sunrise'||id==='note'){
    await d.clickGlyph(selector,value.length);await d.idle();
    if(id==='sunrise'){
      await d.press('Enter','Enter',13,8);await d.idle();await wait(changed.cursor+1);
      changed=await snapshot('second-line');
    }
    const prev=changed;
    await d.typing('记录');await d.idle();
    await wait(prev.cursor+1);
    changed=await snapshot('continued');
    assert.equal(texts(changed.pages)[0][1],value+(id==='sunrise'?'\n':'')+'记录');
    await history('撤销',prev.cursor,prev);await history('重做',changed.cursor,changed);
    await c.shot('cover-continued');
    if(id==='note'){
      const body=changed.pages[1].items.find(i=>i.text.trim().length);
      await d.clickGlyph(paragraph(body),1);await d.idle();
      const caret=await d.cursor();note('exit-to-body',{caret});
      assert.equal(caret.id,body.paragraphId);assert.equal(caret.page,2);
    }
  }
  await t.reopen();
  const reopened=await snapshot('reopened');
  assert.deepEqual(texts(reopened.pages),texts(changed.pages));
  assert.deepEqual(reopened.ast,changed.ast);
  await inspect(reopened,id,'reopened');
  if(box)await verifyText(reopened,value);
  await c.shot('cover-reopened');
  if(id==='standard'){
    const outline=(await t.read({scope:'outline',limit:100})).items;
    note('outline',{outline});assert.ok(outline.length>0);
    assert.deepEqual(outline,initial.outline);
  }
  if(id==='minimal'){
    const headers=await readHeaders();
    note('headers',{headers});assert.ok(headers.length>0);
    assert.deepEqual(headers,initial.headers);
  }
  if(id==='lattice'){
    const edit='button.document-mode[aria-label="编辑"]';
    if(await d.node(edit,'!!n'))await d.click(edit);
    const deleted=await choose(null,true);
    assert.deepEqual(texts(deleted.pages),texts(initial.pages));
    assert.deepEqual(deleted.ast,initial.ast);
    await history('撤销',deleted.cursor-1,reopened);
    await c.shot('cover-undo-remove');
    await history('重做',deleted.cursor,deleted);
    await show(false);
    await d.press('Escape','Escape',27);await d.idle();
    await t.reopen();
    const cold=await snapshot('removed-reopened');
    assert.deepEqual(texts(cold.pages),texts(initial.pages));
    assert.deepEqual(cold.ast,initial.ast);
    await c.shot('cover-removed-reopened');
    c.passed('UI-I011','UI-I012');
  }
  c.passed('UI-I'+String(Object.keys(titles).indexOf(id)+3).padStart(3,'0'));
}
export const coverLattice=c=>test(c,'lattice',book[0]);
export const coverChecks=c=>test(c,'checks',book[0]);
export const coverSunrise=c=>test(c,'sunrise',book[0]);
export const coverBlocks=c=>test(c,'blocks',book[0]);
export const coverStandard=c=>test(c,'standard',book[0]);
export const coverMinimal=c=>test(c,'minimal',headers[0]);
export const coverMonochrome=c=>test(c,'monochrome',book[0]);
export const coverNote=c=>test(c,'note',book[0]);
