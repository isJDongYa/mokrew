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
    // Device emulation updates innerWidth before dispatching resize.
    if (await probe(panel,n=>!!n)) {
      await c.until(()=>probe(panel,n=>n?.getBoundingClientRect().right<=innerWidth+1),'gallery fits the resized viewport');
    }
    t.log('width',metrics);
  };
  const frame=async tag=>{
    const info=await probe(panel,n=>{
      const {x,y,right,bottom}=n.getBoundingClientRect(),grid=n.querySelector('.word-insert-grid');
      const active=[...n.querySelectorAll('[role=tab][aria-selected=true]')].map(b=>b.ariaLabel);
      return {x,y,right,bottom,viewport:[innerWidth,innerHeight],active,grid:[grid.scrollTop,grid.scrollHeight,grid.clientHeight],
        columns:getComputedStyle(grid).gridTemplateColumns.split(' ').length,overflow:n.scrollWidth-n.clientWidth};
    });
    assert.ok(info.x>=0 && info.y>=0 && info.right<=info.viewport[0]+1 && info.bottom<=info.viewport[1]+1,tag+JSON.stringify(info));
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

export async function boxes(c){
  const g=await gallery(c,'boxes','文本框','搜索文本框');
  const {d,panel,grid,probe,button,key,launch,shot,frame,hover,cancel}=g;
  const first=grid+' > button:first-child',last=grid+' > button:last-child';
  const commands=panel+' .word-box-commands';
  const direction=button('文本框方向');
  const menu='.menu.word-box-directions';
  const choose=async label=>{
    await g.click(button(label));
    assert.ok(await probe(button(label),n=>n.ariaSelected==='true'));
  };
  const cards=async(tag,labels)=>{
    const summary=await frame(tag);assert.equal(summary.columns,3);
    assert.deepEqual(summary.active,labels);
    const view=await probe(grid,n=>Array.from(n.children,b=>{
      const art=b.querySelector('svg'),box=art.viewBox.baseVal;
      const path=art.querySelector('path'),bbox=path.getBBox();
      return {key:b.dataset.boxPreset,name:b.ariaLabel,geometry:b.dataset.geometry,
        width:box.width,height:box.height,fill:path.getAttribute('fill'),stroke:path.getAttribute('stroke'),
        writing:art.querySelector('text').getAttribute('writing-mode'),
        inside:bbox.width>0&&bbox.height>0&&bbox.x>box.x&&bbox.y>box.y&&
          bbox.x+bbox.width<box.x+box.width&&bbox.y+bbox.height<box.y+box.height};
    }));
    g.log(tag+' cards',{view});
    assert.ok(view.length>0 && view.every(r=>r.inside),tag+' paths within preview bounds');
    assert.equal(new Set(view.map(r=>r.key)).size,view.length);
    return view;
  };
  const filters=()=>probe(panel+' .word-box-filters',n=>Array.from(n.children,b=>b.ariaLabel));
  await launch();
  assert.deepEqual(await probe(commands,n=>Array.from(n.children,b=>b.ariaLabel)),['横向','竖向','多行文字']);
  const original=await cards('featured',['形状','精选']);
  assert.equal(original.length,15);
  const names=['精选','线框','矩形','气泡','异形','圆形'];
  assert.deepEqual(await filters(),names);
  await g.find('气泡','风格');
  const styled=await cards('style',['风格','清新']);
  assert.notDeepEqual(styled,original);assert.deepEqual(await filters(),['清新','暖色','沉静']);
  await shot('styles');await choose('形状');
  assert.deepEqual(await filters(),names);
  assert.deepEqual(await cards('shape restored',['形状','精选']),original);
  await choose('用途');
  assert.equal((await cards('purpose',['用途','提示']))[0].geometry,'roundRect');
  await hover(first,'tip');
  const at=await c.mousePoint(button('用途'));
  await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});await g.idle();
  assert.ok(await probe(first,n=>!n.matches(':hover')));
  await choose('行业');await g.resize(640);
  await cards('industry',['行业','教育']);
  for(const name of ['行业','教育','医疗','工程','商务','文本框方向'])await c.mousePoint(button(name));
  await choose('工程');await shot('narrow-industry');
  await g.click(direction);
  assert.deepEqual(await probe(menu,n=>[...n.children].map(b=>[b.ariaLabel,b.ariaChecked])),[['横向','true'],['竖向','false']]);
  await shot('direction-options');await key('Escape',27);
  assert.ok(await probe(direction,n=>n.ariaExpanded==='false'&&n.textContent.includes('横向')));
  await g.click(direction);await key('ArrowDown',40);
  await d.observe(menu+' [role=menuitemradio][aria-label="竖向"]:focus');
  for(const type of ['keyDown','keyUp']) await c.call('Input.dispatchKeyEvent',{
    type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,...(type==='keyDown'?{text:'\r'}:{}),
  });
  await d.observe(grid+'[data-direction=eaVert]');
  const vertical=await cards('vertical',['行业','工程']);
  assert.ok(vertical.every(item=>item.writing==='vertical-rl'));
  assert.ok(vertical[0].height>vertical[0].width);
  await shot('narrow-vertical');
  await g.click(direction);await g.click(menu+' [aria-label="横向"]');
  await d.observe(grid+'[data-direction=horz]');
  await cancel('industry canceled');

  await launch();await choose('精选');
  await key('Tab',9);await d.observe(first+':focus');
  await hover(first,'featured first');
  await key('End',35);await d.observe(last+':focus');
  assert.ok((await hover(last,'featured last')).focus);
  const bottom=await frame('featured bottom');
  assert.ok(bottom.grid[0]>0 && bottom.grid[0]+bottom.grid[2]>=bottom.grid[1]-1);
  await shot('narrow-featured-bottom');
  await key('Home',36);await d.observe(first+':focus');
  assert.equal((await frame('featured top')).grid[0],0);
  await choose('线框');await d.observe(first);
  const outlines=await cards('outlines',['形状','线框']);
  assert.ok(outlines.every(v=>v.geometry==='rect' && v.fill==='#FFFFFF' && v.writing==='horizontal-tb'));
  assert.equal(outlines[0].stroke,'#206680');
  const picked=await probe(button('线框'),n=>getComputedStyle(n).backgroundColor);
  assert.notEqual(picked,await probe(button('矩形'),n=>getComputedStyle(n).backgroundColor));
  await choose('矩形');
  const rects=await cards('rectangles',['形状','矩形']);
  assert.ok(rects.every(v=>['rect','roundRect'].includes(v.geometry) && v.writing==='horizontal-tb'));
  assert.notEqual(rects[0].key,outlines[0].key);
  assert.equal(await probe(grid,n=>n.dataset.direction),'horz');
  await choose('气泡');
  assert.ok((await cards('bubble',['形状','气泡'])).every(r=>r.geometry==='wedgeRoundRectCallout'));
  await hover(first,'bubble');await shot('narrow-bubble');
  await choose('异形');
  assert.deepEqual([...new Set((await cards('other shapes',['形状','异形'])).map(item=>item.geometry))],['hexagon','snip2DiagRect']);
  await c.mousePoint(button('精选'));await shot('narrow-shapes');
  await choose('圆形');
  const circles=await cards('circles',['形状','圆形']);
  assert.ok(circles.length>=12&&circles.every(v=>v.geometry==='ellipse'&&v.width===v.height));
  await key('Tab',9);await key('End',35);await d.observe(last+':focus');
  await hover(last,'last circle');
  const circle=await probe(last,n=>n.querySelector('path').getBoundingClientRect().toJSON());
  assert.ok(circle.width>10 && Math.abs(circle.width-circle.height)<.5);
  assert.deepEqual((await frame('later circles')).active,['形状','圆形']);
  await shot('narrow-circles');await cancel('shape previews canceled');

  // Start a distinct edit after proving the preview-only route did not change the document.
  await g.resize(1790);await launch();await choose('圆形');
  const previous=await d.status();
  await g.edit(()=>g.click(first));
  const [disk]= (await d.word()).blocks.flatMap(block=>(block.runs??[]).map(run=>run.image)
    .filter(image=>image?.box?.geometry==='ellipse'));
  assert.ok(disk);assert.deepEqual([disk.width,disk.height,disk.box.direction],[112,112,'horz']);
  const ellipse=paper+' .word-text-box[data-word-text-box='+q(disk.drawingId)+']';
  const path=ellipse+' > .word-native-shape-outline path';
  await d.observe(path);
  await probe(ellipse,n=>n.scrollIntoView({block:'center',behavior:'instant'}));await g.idle();
  const outline=await probe(path,n=>{
    const r=n.getBoundingClientRect(),paint=getComputedStyle(n),frame=n.closest('.word-text-box');
    return {width:r.width,height:r.height,stroke:paint.stroke,fill:paint.fill,curve:n.getAttribute('d'),
      text:frame.querySelector('.word-text-box-story').innerText};
  });
  assert.ok(outline.width>20&&Math.abs(outline.width-outline.height)<1&&outline.text.includes('输入文字'));
  assert.match(outline.curve,/A/u);assert.equal(outline.stroke,'rgb(32, 102, 128)');
  assert.equal(outline.fill,'rgb(231, 244, 248)');
  g.log('circle on paper',{outline,id:disk.drawingId});await shot('circle-on-paper');
  await d.history('撤销');await g.wait(previous.cursor);
  assert.deepEqual((await d.word()).blocks,g.word.blocks);
  assert.equal((await d.status()).dirty,previous.dirty);
  assert.ok(await probe(ellipse,n=>!n));
  await launch();await choose('线框');await shot('wire');
  assert.equal(await probe(first,n=>n.ariaLabel),'湖蓝线框');
  let boxPage;
  const {b,live,restored}=await g.finish(()=>g.click(first),async(item,stage)=>{
    const word=await d.word();
    const [picture]=word.blocks.flatMap(block=>(block.runs??[]).map(run=>run.image)
      .filter(image=>image?.box && image.drawingId===item.id));
    assert.ok(picture);
    const {box}=picture;
    assert.deepEqual([picture.name,picture.width,picture.height,box.direction,box.geometry],['湖蓝线框',216,82,'horz','rect']);
    assert.deepEqual(box.insets,{left:12,right:12,top:9,bottom:9});
    assert.deepEqual([box.fill,box.border].map(color=>color.replace(/^#/u,'').toUpperCase()),['FFFFFF','206680']);
    assert.deepEqual(item.box.paragraphs.map(p=>p.text),['输入文字']);
    // The drawing block owns the story. Body paragraphs must remain intact.
    const stories=word.blocks.filter(p=>p.text?.includes('输入文字'));
    assert.deepEqual(stories.map(p=>[p.type,p.drawingId,p.text]),[['drawing',item.id,'输入文字']]);
    const body=blocks=>blocks.filter(p=>p.type==='paragraph' && p.text).map(p=>[p.id,p.text]);
    assert.deepEqual(body(word.blocks),body(g.word.blocks));
    const selector=paper+' .word-text-box[data-word-text-box='+q(item.id)+']';
    // The reader names a box, while editing also exposes its drawing ID.
    if (stage==='reopened') {
      const sheet=paper+'[data-document-page='+q(boxPage)+']';
      await d.observe(sheet);
      await probe(sheet,n=>n.scrollIntoView({block:'center',behavior:'instant'}));
      await g.idle();
      const preview=sheet+' .word-text-box[aria-label="湖蓝线框"] .word-text-box-story';
      await d.observe(preview);
      assert.equal(await probe(preview,n=>n.textContent),'输入文字');
      const edit='button.document-mode[aria-label="编辑"]';
      if(await probe(edit,n=>!!n)){await g.click(edit);await d.observe(ribbon)}
    }
    await d.observe(selector+' .word-text-box-story');
    const location=await probe(selector,n=>n.closest('[data-document-page]').dataset.documentPage);
    if(stage==='live') boxPage=location;
    else assert.equal(location,boxPage);
    await probe(selector,n=>n.scrollIntoView({block:'center',behavior:'instant'}));await g.idle();
    const paint=await probe(selector,n=>{
      const s=getComputedStyle(n),r=n.getBoundingClientRect();
      return {text:n.querySelector('.word-text-box-story').innerText,fill:s.backgroundColor,border:s.borderTopColor,width:r.width,height:r.height};
    });
    g.log(stage,{paint});
    assert.ok(paint.text.includes('输入文字')&&paint.width>50&&paint.height>20);
    assert.equal(paint.border,'rgb(32, 102, 128)');assert.equal(paint.fill,'rgb(255, 255, 255)');
    await shot(stage);
  });
  assert.deepEqual(restored,live);
  const document=Buffer.from(b[xml]).toString();
  const [saved]=[...document.matchAll(/<wsh:wsp\b[^>]*>.*?<\/wsh:wsp>/gsu)].map(m=>m[0]).filter(s=>s.includes('输入文字'));
  assert.ok(saved);
  assert.match(saved,/<a:prstGeom\b[^>]*prst="rect"/u);
  assert.match(saved,/<a:srgbClr\b[^>]*val="FFFFFF"/iu);
  assert.match(saved,/<a:ln\b[^>]*>.*?<a:srgbClr\b[^>]*val="206680"/isu);
  assert.match(saved,/<w:txbxContent\b/u);
  c.passed('UI-I087','UI-I088','UI-I089','UI-I090','UI-I091','UI-I092','UI-I093','UI-I094','UI-I095','UI-I096','UI-I097','UI-I098');
}
