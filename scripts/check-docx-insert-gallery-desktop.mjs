// Work through the ribbon, read the live AST, and compare the closed native file.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {open,q,book,ribbon,sha} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
export {book};

const insert=ribbon+' [data-office-tab="insert"]';
const paper='.document-body .office-page';
const xml='word/document.xml';

async function gallery(c,type,title,searchName) {
  const prefix='insert-'+type;
  const t=await open(c,book[0],prefix),{d}=t;
  const panel='.menu[data-word-gallery="'+type+'"]';
  const grid=panel+' .word-insert-grid',search=panel+' input[type=search]';
  const button=label=>panel+' button[aria-label='+q(label)+']';
  const probe=(selector,fn)=>c.evaluate('('+fn+')(document.querySelector('+q(selector)+'))');
  const key=async(name,code)=>{await d.press(name,name,code);await t.idle()};
  const shot=async label=>c.shot(prefix+'-'+label);
  const resize=async width=>{
    await c.resize(width,970);
    await t.idle();
    const metrics=await probe(ribbon,n=>({viewport:innerWidth,ribbon:n.clientWidth,scale:devicePixelRatio,
      theme:document.documentElement.dataset.theme,group:n.querySelectorAll('.office-group-slot[data-office-group="compact"]').length}));
    assert.equal(metrics.viewport,width);
    t.log('width',metrics);
  };
  const frame=async tag=>{
    const info=await probe(panel,n=>{
      const {x,y,right,bottom}=n.getBoundingClientRect(),grid=n.querySelector('.word-insert-grid');
      const active=[...n.querySelectorAll('[role=tab][aria-selected=true]')].map(b=>b.ariaLabel);
      return {x,y,right,bottom,viewport:[innerWidth,innerHeight],active,grid:[grid.scrollTop,grid.scrollHeight,grid.clientHeight],
        columns:getComputedStyle(grid).gridTemplateColumns.split(' ').length,overflow:n.scrollWidth-n.clientWidth};
    });
    assert.ok(info.x>=0 && info.y>=0 && info.right<=info.viewport[0]+1 && info.bottom<=info.viewport[1]+1,tag);
    assert.ok(info.overflow<=1,tag+' clipped controls');
    t.log(tag,info);return info;
  };
  const line=d.line(t.word.blocks[4].id.split(':').at(-1));
  await d.clickGlyph(line,2);await t.idle();
  const status=async()=>{
    const {id,cursor,revision,dirty}=await d.status();
    return {id,cursor,revision,dirty,hash:sha(readFileSync(join(c.project,book[0])))};
  };
  const before=await status();
  const drawings=async()=>(await t.test.read({scope:'drawings',limit:100})).items;
  const initial=await drawings();
  t.log('before',{before,paragraph:t.word.blocks[4].id,offset:2,drawings:initial.map(i=>i.id)});
  const launch=async()=>{
    if(!await probe(insert,n=>n?.ariaSelected==='true'))await t.click(insert);
    await clickWordRibbon(c,'button[aria-label='+q(title)+']:enabled');
    await d.observe(search);await t.idle();
    assert.deepEqual(await probe(search,n=>[n.placeholder,n.value]),[searchName,'']);
    await frame('open');
  };
  const cancel=async tag=>{
    await key('Escape',27);
    await c.until(()=>probe(panel,n=>!n),'dismiss the gallery');
    assert.ok(await c.evaluate('!document.querySelector("[data-word-place-text-box],.word-text-box-placement")'));
    assert.deepEqual(await status(),before);
    assert.deepEqual((await d.word()).blocks,t.word.blocks);
    assert.deepEqual(await drawings(),initial);
    t.log(tag,{after:await status()});
  };
  const find=async(text,label)=>{
    await t.click(search);await c.call('Input.insertText',{text});await t.idle();
    assert.deepEqual(await probe(search,n=>[n.value,n===document.activeElement]),[text,true]);
    await shot('search');
    await t.click(button(label));
    assert.deepEqual(await probe(search,n=>[n.value,n.placeholder]),['',searchName]);
    assert.ok(await probe(button(label),n=>n.ariaSelected==='true' && n===document.activeElement));
  };
  const hover=async(selector,tag)=>{
    const point=await c.mousePoint(selector);
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});await t.idle();
    const tile=await probe(selector,n=>{
      const a=n.getBoundingClientRect(),b=n.querySelector('svg').getBoundingClientRect();
      const at=document.elementFromPoint(a.x+a.width/2,a.y+a.height/2);
      return {label:n.ariaLabel,hint:n.dataset.hint,hover:n.matches(':hover'),focus:n===document.activeElement,
        hit:n.contains(at),size:[b.width,b.height],complete:b.width>0&&b.height>0&&b.x>=a.x-1&&b.y>=a.y-1&&b.right<=a.right+1&&b.bottom<=a.bottom+1};
    });
    t.log(tag,tile);
    assert.ok(tile.hover && tile.hit && tile.complete,tag);
    assert.equal(tile.hint,tile.label);
    return tile;
  };
  const result=async()=>{
    const added=(await drawings()).filter(x=>!initial.some(y=>y.id===x.id));
    assert.equal(added.length,1);
    return (await t.test.read({scope:'drawings',id:added[0].id})).item;
  };
  const finish=async(run,check)=>{
    await t.edit(run);
    assert.ok(!await probe(panel,n=>!!n));
    const live=await result();
    assert.equal((await status()).hash,before.hash);
    await check(live,'live');
    await t.round(async(phase,changed)=>{
      if(changed)assert.deepEqual(await result(),live);
      else {
        assert.deepEqual(await drawings(),initial);
        assert.deepEqual((await d.word()).blocks,t.word.blocks);
      }
      t.log(phase,{status:await status()});
    });
    const {b}=await t.save();
    const restored=await result();
    await check(restored,'reopened');
    t.log('after',{live,restored});
    d.record(prefix,book[0],t.report);
    return {b,restored,live};
  };
  return {...t,panel,grid,search,button,probe,key,shot,resize,launch,cancel,find,hover,frame,finish};
}

export async function icons(c){
  const g=await gallery(c,'icons','矢量图标','搜索图标');
  const {d,button,grid,panel,probe,key,shot,launch,cancel,hover}=g;
  const tile=name=>grid+' [data-icon-name='+q(name)+']';
  const first=tile('line-0'),last=tile('arrive-7'),favorites=button('我的收藏');
  await launch();
  const arrows=await g.frame('directions');
  assert.deepEqual(arrows.active,['箭头方向']);assert.equal(arrows.columns,6);
  assert.ok(arrows.grid[1]>arrows.grid[2]);
  assert.equal(await probe(grid,n=>n.querySelectorAll('[data-icon-name]').length),48);
  await g.click(favorites);
  await d.observe(panel+' .word-insert-empty:not([hidden])');
  assert.equal(await probe(panel+' .word-insert-empty',n=>n.textContent),'暂无收藏');
  await shot('empty');await g.click(favorites);
  await hover(first,'arrow-first');
  await g.click(button('添加收藏 · 向右箭头'));
  await g.click(favorites);
  assert.deepEqual(await probe(grid,n=>[...n.querySelectorAll('[data-icon-name]')].map(b=>b.ariaLabel)),['向右箭头']);
  await shot('starred');await cancel('favorite canceled');
  await launch();await g.click(favorites);
  await d.observe(first);
  await g.click(button('取消收藏 · 向右箭头'));await d.observe(panel+' .word-insert-empty:not([hidden])');
  await g.click(button('箭头方向'));
  await g.find('加号','字母');
  assert.equal(await probe(grid,n=>n.querySelectorAll('[data-icon-name]').length),26);
  assert.equal((await hover(tile('letter-A'),'letter')).label,'字母 A');
  await shot('letters');await cancel('letters canceled');

  await g.resize(640);await launch();
  await g.click(button('箭头方向'));
  await key('Tab',9);
  await d.observe(first+':focus');
  await key('End',35);await d.observe(last+':focus');
  assert.ok((await hover(last,'arrow-last')).focus);
  const narrow=await g.frame('last');
  assert.ok(narrow.grid[0]>0 && narrow.columns===6);
  await shot('narrow-end');
  await key('Home',36);await d.observe(first+':focus');
  assert.ok((await hover(first,'return to first')).focus);
  assert.equal((await g.frame('first')).grid[0],0);
  await g.click(button('基础形状'));
  assert.equal((await hover(tile('square'),'basic')).label,'方形');
  await g.click(button('箭头方向'));await d.observe(first);
  await g.click(button('动植物'));assert.deepEqual((await g.frame('nature')).active,['动植物']);
  await hover(tile('leaf'),'nature-first');await shot('nature');
  await cancel('narrow canceled');

  await g.resize(1790);await launch();await g.click(button('字母'));await key('ArrowRight',39);
  assert.deepEqual((await g.frame('symbols')).active,['公式符号']);
  const plus=tile('plus');
  const artwork=await probe(plus,n=>n.querySelector('svg').outerHTML);
  await shot('symbol');
  const {b,restored,live}=await g.finish(()=>g.click(plus),async(icon,stage)=>{
    assert.equal(icon.alt,'加号');assert.deepEqual([icon.width,icon.height],[42,42]);
    assert.ok(icon.vectorResourceId && icon.fallbackResourceId);
    const selector=paper+' [data-word-picture='+q(icon.id)+']';
    if(stage==='live')await d.observe(selector+'[data-selected]');
    await c.until(()=>probe(selector+' img',n=>n?.complete&&n.naturalWidth===24&&n.naturalHeight===24),'embedded plus artwork');
    assert.ok(await c.evaluate('!document.querySelector(".word-equation-editor,[data-word-place-text-box]")'));
    await shot(stage);
  });
  assert.deepEqual([restored.vectorResourceId,restored.fallbackResourceId],[live.vectorResourceId,live.fallbackResourceId]);
  assert.equal(Buffer.from(b[restored.vectorResourceId]).toString(),artwork);
  const fallback=Buffer.from(b[restored.fallbackResourceId]);
  assert.equal(fallback.toString('ascii',12,16),'IHDR');
  assert.deepEqual([fallback.readUInt32BE(16),fallback.readUInt32BE(20)],[48,48]);
  assert.equal((Buffer.from(b[xml]).toString().match(/<asvg:svgBlip\b/gu)??[]).length,1);
  c.passed('UI-I075','UI-I077','UI-I078','UI-I079','UI-I080','UI-I081','UI-I082');
}
