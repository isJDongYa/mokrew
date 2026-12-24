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
import {controlDriver} from './check-docx-oc-controls-desktop.mjs';
import {book,tidal,values,ribbon} from './check-docx-story-paper-desktop.mjs';
import {facing,themeBook} from './check-docx-view-ribbon-desktop.mjs';
export {book,themeBook};
export const labelled=[...book,...facing],sections=[...book,'docx-10-section-columns-and-breaks.docx',...tidal];
const q=s=>'document.querySelector('+JSON.stringify(s)+')';
const node=key=>'.editor-status [data-word-status="'+key+'"]';
const paper='.document-body .office-page';
const title=block=>paper+' p[data-paragraph="'+block.id+'"]';
export async function setup(c,source,label,prepare){
  const t=await controlDriver(c,source,label,prepare),{d}=t;
  const snapshot=async()=>c.evaluate(`(()=>{
    const labels=Array.from(document.querySelectorAll('.editor-status [data-word-status]'),n=>[n.dataset.wordStatus,n.getClientRects().length?n.textContent:null]);
    const sheets=Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),n=>[n.dataset.documentPage,n.dataset.pageLabel,n.dataset.wordSection]);
    const selection=getSelection(),point=selection.focusNode;
    const paragraph=(point instanceof Element?point:point?.parentElement)?.closest('[data-paragraph]');
    const owner=paragraph?.closest('[data-word-section]');
    const focus=point&&{node:point.nodeName,offset:selection.focusOffset,html:(point instanceof Element?point:point.parentElement).outerHTML.slice(0,320),box:selection.rangeCount?selection.getRangeAt(0).getBoundingClientRect().toJSON():null};
    return {...Object.fromEntries(labels),focus,scroll:document.querySelector('.document-body').scrollTop,sheets,at:paragraph?.dataset.paragraph,sectionId:owner?.dataset.wordSection,selected:selection.toString()};
  })()`);
  const read=async name=>{
    await t.idle();const state=await snapshot();t.log(name,{state});return state;
  };
  let menus=0;
  const setting=async(feature,name,visible=true)=>{
    const point=await c.evaluate(`(()=>{const r=document.querySelector('.editor-status .document-format').getBoundingClientRect();return{x:r.left+r.width/2,y:r.top+r.height/2}})()`);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,button:'right',buttons:type==='mousePressed'?2:0,...point,clickCount:1});
    const item='[role=menuitemcheckbox][aria-label="'+feature+'"]';
    await d.observe(item);
    const checks=await c.evaluate('Array.from(document.querySelectorAll("[role=menuitemcheckbox]"),e=>[e.ariaLabel,e.ariaChecked,e.textContent])');
    t.log('menu '+feature,{checks});
    assert.equal(await t.read(item,'ariaChecked'),String(!visible));
    await t.shot('menu-'+(++menus)+'-'+name+'-'+visible);await t.click(item);
    const state=await read('setting '+feature);
    if(['tone','full','views'].includes(name)){
      const targets=name==='views'?['pages','outline','web','writing']:[name];
      for(const target of targets)assert.equal(await c.evaluate(q(shortcut(target))+'.getClientRects().length>0'),visible,target);
    }else assert.equal(state[name]!==null,visible);
    return state;
  };
  const block=prefix=>t.word.blocks.find(x=>x.type==='paragraph'&&x.text.startsWith(prefix));
  const place=async(b,offset=1)=>{
    assert.ok(b?.id);
    const s=title(b);await d.observe(s);await d.clickGlyph(s,offset);
    await t.idle();const cursor=await d.cursor();
    const state=await read('glyph '+b.id+'/'+offset);
    assert.equal(cursor?.id,b.id);assert.equal(cursor.offset,offset);assert.equal(state.at,b.id);
    return {...state,cursor};
  };
  const finish=async()=>{
    assert.deepEqual(values(await d.word()),values(t.word));assert.equal((await d.status()).cursor,0);assert.ok(!(await d.status()).dirty);
    await t.shot('unchanged');
  };
  return {...t,property:t.read,snapshot,read,setting,block,place,finish};
}

export async function statusNumbers(c){
  const a=await setup(c,book[0],'status-numeric');
  await a.focus();const original=await a.read('original');
  assert.equal(original.number,null);assert.equal(original.page,'第 1 / 6');
  await a.setting('页码','number');await a.finish();
  await c.toggleMax(false);
  const t=await setup(c,facing[0],'status-labelled');
  t.log('page settings',{layout:t.word.sections.map(s=>({id:s.id,start:s.pageLayout?.pageNumberStart,format:s.pageLayout?.pageNumberFormat}))});
  for(const [i,[prefix,label]] of [['Wide calibration','xix'],['Closing measurement','XXXI'],['Wide calibration','xix']].entries()){
    const point=await t.place(t.block(prefix));
    assert.equal(point.number,'页码 '+label);assert.ok(point.page.startsWith('第 '+point.cursor.page+' / '));
    await t.shot(i+'-'+label);
  }
  await t.finish();
  c.passed('UI-D033');
}
export async function statusSections(c){
  const a=await setup(c,book[0],'status-section');
  await a.focus();const enabled=await a.setting('节','section');
  assert.equal(enabled.section,'节 1/1');await a.finish();
  for(const [index,name] of sections.slice(1).entries()){
    await c.toggleMax(false);
    const t=await setup(c,name,'status-section-'+index);
    const targets=index?['West intake','East feeder']:['Calibration notebook','Column A'];
    t.log('sections',{parts:t.word.sections.map(s=>({id:s.id,mode:s.pageLayout?.sectionStart}))});
    for(const [i,n] of [0,1,0].entries()){
      const current=await t.place(t.block(targets[n]));
      assert.equal(current.section,'节 '+(n+1)+'/'+t.word.sections.length);
      await t.shot('section-'+i+'-'+n);
    }
    await t.finish();
  }
  c.passed('UI-D035');
}

export async function statusCount(c,menu){
  const open=menu??(()=>t.click(node('count')));
  const t=await setup(c,book[0],'status-count'),{d}=t;
  const first=await t.focus(),initial=await t.read('initial');
  const p=title(first);
  assert.equal(initial.count,'正文词数 1079');
  const missing=await t.setting('字数统计','count',false);
  assert.equal(missing.count,null);
  const again=await t.setting('字数统计','count',true);
  assert.equal(again.count,initial.count);
  const dialog='dialog.word-count-panel[open]';
  const value=async(mode,label,want)=>{
    await d.observe(dialog);
    const state=await c.evaluate(`(()=>{
      const el=${q(dialog)};
      return {scope:el.dataset.wordCountScope,words:Number(el.querySelector('[data-word-count=words]').textContent.replace(/,/g,'')),
        included:el.querySelector('input').checked,bar:${q(node('count'))}.textContent};
    })()`);
    t.log(label,{state});await t.shot(label);
    assert.equal(state.words,want);assert.equal(state.scope,mode);
    assert.equal(state.bar,mode==='document'?initial.count:'字数 3/1079');
    return state;
  };
  const close=async()=>{await t.click(dialog+' button[aria-label=关闭]');await t.idle()};
  const caret=await t.place(first,3);
  await open();
  assert.ok((await value('document','full',1082)).included);
  await t.click(dialog+' input[type=checkbox]');
  assert.ok(!(await value('document','main',1074)).included);
  await close();
  assert.deepEqual(await d.cursor(),caret.cursor);
  assert.equal(await d.select(p,p,2,5),'观测站');
  const selection=await t.read('selection');assert.equal(selection.count,'字数 3/1079');
  await open();await value('selection','part',3);await close();
  const retained=await t.read('close');assert.equal(retained.selected,'观测站');
  await t.place(first,1);
  assert.equal((await t.read('back')).count,initial.count);
  await t.finish();
  c.passed('UI-D039','UI-D052');
}

export async function statusOvertype(c){
  const t=await setup(c,book[0],'status-overtype'),{d}=t;
  const first=await t.focus(),before=await t.setting('改写','replace');
  assert.equal(before.replace,'改写 关闭');
  const capture=w=>w.blocks.find(b=>b.id===first.id).text;
  await t.place(first,2);
  const added=await t.step('insert',()=>d.typing('5'),capture);
  assert.equal(capture(added),'北湾5观测站运行手册');
  await d.history('撤销');await t.idle();assert.equal(capture(await d.word()),first.text);
  await t.place(first,2);await t.click(node('replace'));
  const enabled=await t.read('enabled');assert.equal(enabled.replace,'改写 开启');
  assert.equal((await d.cursor()).offset,2);
  const changed=await t.step('replace',()=>d.typing('5'),capture);
  assert.equal(capture(changed),'北湾5测站运行手册');
  await t.shot('overwritten');
  await t.click(node('replace'));assert.equal((await t.read('disabled')).replace,'改写 关闭');
  await t.cold('replaced',capture);
  c.passed('UI-D041');
}

export async function statusTrack(c){
  const t=await setup(c,book[0],'status-track'),{d}=t;
  const first=await t.focus(),before=await t.setting('修订','track');
  assert.equal(before.track,'修订 关闭');
  const state=w=>({active:!!w.trackChanges,marks:(w.revisions||[]).map(v=>[v.type,v.text,v.paragraphId])});
  const change=()=>t.press('修订','review');
  await t.step('start',change,state);
  assert.equal((await t.read('active')).track,'修订 开启');
  const hidden=await t.setting('修订','track',false);
  assert.equal(hidden.track,null);
  assert.ok(state(await d.word()).active);
  await t.place(first,2);
  const after=state(await t.step('typed',()=>d.typing('校'),state));
  assert.ok(after.active);assert.equal(after.marks.length,1);assert.equal(after.marks[0][1],'校');
  assert.equal((await t.setting('修订','track')).track,'修订 开启');
  const stopped=state(await t.step('stop',change,state));assert.ok(!stopped.active);
  assert.deepEqual(stopped.marks,after.marks);
  assert.equal((await t.read('inactive')).track,'修订 关闭');
  await t.cold('reviewed',state);
  c.passed('UI-D042');
}

export async function statusPosition(c){
  const combined='试A\tB测'+('观测班组港湾风速。'.repeat(14));
  const seed=xml=>xml.replace(/<w:t>这份测试手册[^<]*<\/w:t>/u,'<w:t>试A</w:t><w:tab/><w:t>'+combined.slice(3)+'</w:t>');
  const t=await setup(c,book[0],'status-position',seed),{d}=t;
  const first=await t.focus();
  const body=t.block('试A');assert.equal(body.text,combined);
  for(const [label,k] of [['垂直页位置','position'],['行号','line'],['列','column'],['单位','unit']])await t.setting(label,k);
  const initial=await t.place(first,1);
  assert.equal(initial.unit,'厘米');
  assert.match(initial.position,/厘米$/);
  assert.equal(initial.line,'行号 1');assert.equal(initial.column,'列 2');
  const s=title(body);
  for(const offset of [0,1,2,3,4,5]){
    const row=await t.place(body,offset);
    if(offset===0)t.log('line boxes',{rects:await c.evaluate(`Array.from(document.querySelector('.office-page[data-document-page="1"]').querySelectorAll('[data-paragraph]'),p=>{
      const r=new Range();r.selectNodeContents(p);
      return {id:p.dataset.paragraph,parent:p.parentNode.className,text:p.textContent.slice(0,32),boxes:Array.from(r.getClientRects(),b=>[b.top,b.height,b.width])}
    })`)});
    assert.equal(row.line,'行号 2');assert.equal(row.column,'列 '+(offset+1));
    assert.ok(parseFloat(row.position)>parseFloat(initial.position));
  }
  const offsets=await c.evaluate('('+((query)=>{
    const el=document.querySelector(query);
    const walker=document.createTreeWalker(el,NodeFilter.SHOW_TEXT);
    const range=new Range(),rows=[];
    let firstY=0,offset=0;
    while(walker.nextNode()){
      const n=walker.currentNode;
      for(let i=0;i<n.length;i++){
        range.setStart(n,i);range.setEnd(n,i+1);
        const {top,height}=range.getBoundingClientRect();
        if(!height)continue;
        if(!firstY||top-firstY>5){firstY=top;rows.push(offset+i)}
      }
      offset+=n.length;
    }
    return rows;
  }).toString()+')('+JSON.stringify(s)+')');
  t.log('wraps',{offsets});assert.ok(offsets.length>=2);
  const wrapped=await t.place(body,offsets[1]+1);
  assert.equal(wrapped.line,'行号 3');assert.equal(wrapped.column,'列 2');
  await t.shot('wrapped');
  await c.valueOf('.word-status-tools input[data-zoom]','135%');await t.idle();
  const enlarged=await t.place(body,offsets[1]+1);
  assert.ok(Math.abs(parseFloat(wrapped.position)-parseFloat(enlarged.position))<.03);
  const next=await t.place(t.block('设备交接'),1);
  assert.equal(next.cursor.page,2);
  // The hard break lives in a separate paragraph. Its empty final line
  // precedes the next heading and must participate in the physical count.
  const empty=await c.evaluate(`(()=>{
    const p=document.querySelector('.document-body .office-page[data-document-page="2"] p[data-paragraph]');
    return {id:p.dataset.paragraph,text:p.textContent.trim(),height:p.getBoundingClientRect().height};
  })()`);
  t.log('break line',{empty});assert.equal(empty.id,t.word.blocks[2].id);
  assert.equal(empty.text,'');assert.ok(empty.height>0);
  assert.equal(next.line,'行号 2');
  assert.ok(parseFloat(next.position)<parseFloat(wrapped.position));
  await t.shot('second');
  const before=t.word.sections.map(s=>s.pageLayout);
  await t.to('layout');
  await t.click('.document-ribbon:not([hidden]) .word-settings-launcher[aria-label="页面设置"]:enabled');
  const panel='dialog.word-settings[open][aria-label="页面设置"]';
  await d.observe(panel);
  const cm=await c.evaluate('Array.from('+q(panel)+'.querySelectorAll("input"),n=>n.ariaLabel)');
  t.log('units',{cm});assert.ok(cm.includes('上（厘米）'));await t.shot('cm');
  await d.press('Escape','Escape',27);await t.idle();
  await t.setting('单位','unit',false);await t.setting('行号','line',false);
  assert.deepEqual((await d.word()).sections.map(s=>s.pageLayout),before);
  await t.finish();c.passed('UI-D036','UI-D037','UI-D038','UI-D040');
}

export async function statusPages(c){
  const t=await setup(c,book[0],'status-pages'),{d}=t;
  const first=await t.focus();
  const initial=await t.read('first');
  assert.equal(initial.page,'第 1 / 6');
  const point=await d.cursor();
  const hidden=await t.setting('页面','page',false);
  assert.equal(hidden.page,null);
  const again=await t.setting('页面','page');
  assert.deepEqual(again.sheets,initial.sheets);assert.equal(again.page,initial.page);
  assert.deepEqual(await d.cursor(),point);
  await t.click(node('page'));
  await d.observe('[data-word-nav-tab=outline][aria-pressed=true]');
  await t.shot('navigation');
  await t.press('导航窗格','view');
  const second=title(t.block('设备交接'));
  await c.evaluate(q(second)+'.scrollIntoView({block:"start"})');await t.idle();
  await t.read('scroll requested');
  await c.until(async()=> (await t.snapshot()).page==='第 2 / 6','viewport settled on page 2');
  const scrolled=await t.read('scroll only');
  assert.equal(scrolled.at,first.id);
  assert.equal(scrolled.page,'第 2 / 6');
  const cursor=await t.place(t.block('设备交接'),1);assert.equal(cursor.page,'第 2 / 6');
  await t.place(first,3);
  const layout=w=>w.blocks.map(b=>[b.type,b.id,b.text]);
  await t.step('break',async()=>{
    await t.press('分页选项','insert');await t.click('[role^=menuitem][aria-label="分页符"]');
  },layout);
  const moved=await t.read('after break');assert.equal(moved.sheets.length,7);
  assert.equal(moved.page,'第 2 / 7');
  await t.cold('break',layout);
  const opened=await t.read('opened');assert.equal(opened.sheets.length,7);
  c.passed('UI-D034','UI-D051');
}

export const spelling=['docx-64-cedar-well-proofreading.docx'];
const spellButton=node('spell')+' button:first-child';
const spellMenu=node('spell')+' button[aria-label=拼写检查菜单]';
const spellCheck='[role=menuitemcheckbox][aria-label=输入时拼写检查]';
const showSkipped='[role=menuitemcheckbox][aria-label=显示拼写忽略单词]';
const options='[role=menuitem][aria-label="选项…"]';
async function spellDriver(c,name){
  const t=await setup(c,spelling[0],name);
  const p=t.word.blocks[1];
  assert.ok(p.text.startsWith('speling'));assert.ok(p.text.lastIndexOf('speling')>0);
  const marks=()=>c.evaluate(`(()=>{
    const probe=name=>Array.from(CSS.highlights.get(name)||[],r=>({
      word:r.toString(),id:r.startContainer.parentElement.closest('[data-paragraph]').dataset.paragraph,
      style:getComputedStyle(r.startContainer.parentElement,'::highlight('+name+')').textDecorationStyle
    })).filter(x=>x.word==='speling');
    return {bad:probe('word-spelling-error'),skipped:probe('word-spelling-ignored')};
  })()`);
  const verify=async(reason,bad,skipped=0)=>{
    await c.until(async()=>{const items=await marks();return items.bad.length===bad&&items.skipped.length===skipped},'live spelling '+reason);
    const state=await marks();t.log(reason,{state});
    assert.ok(state.bad.every(x=>x.style==='wavy'));
    assert.ok(state.skipped.every(x=>x.style==='dotted'));
    await t.shot(reason);
  };
  const menu=async(reason,on,seen=false)=>{
    await t.click(spellMenu);await t.d.observe(spellCheck);
    const items=await c.evaluate('Array.from(document.querySelectorAll("[role^=menuitem]"),n=>[n.ariaLabel,n.ariaChecked])');
    t.log('menu '+reason,{items});
    assert.deepEqual(items,[['输入时拼写检查',String(on)],['显示拼写忽略单词',String(seen)],['选项…',null]]);
    await t.shot('menu-'+reason);
  };
  const status=async checked=>{
    assert.equal(await t.property(spellButton,'ariaPressed'),String(checked));
    assert.ok((await t.property(spellButton,'textContent')).endsWith(checked?'打开':'关闭'));
  };
  await t.place(p,2);await status(true);await verify('initial',2);
  return {...t,p,verify,menu,status};
}

export async function statusSpelling(c){
  const t=await spellDriver(c,'status-spelling'),{d}=t;
  const before=await d.cursor();await t.click(spellButton);await t.status(false);await t.verify('disabled',0);
  await t.menu('off',false);await d.press('Escape','Escape',27);await t.idle();
  const active=await d.cursor();assert.equal(active.id,before.id);assert.equal(active.offset,before.offset);
  await t.menu('enable',false);await t.click(spellCheck);await t.status(true);await t.verify('enabled',2);
  await t.setting('拼写检查','spell',false);
  const target=t.word.blocks[2];
  await t.place(target,target.text.length);
  const excerpt=w=>w.blocks.map(b=>b.text);
  const edit=await t.step('typing hidden',()=>d.typing(' speling'),excerpt);
  assert.equal(edit.blocks[2].text,target.text+' speling');
  await t.verify('still-live',3);
  await t.setting('拼写检查','spell');await t.status(true);
  await t.to('review');
  const toggle='.document-ribbon:not([hidden]) button[aria-label=输入时拼写检查]';
  assert.equal(await t.property(toggle,'ariaPressed'),'true');
  await t.press('输入时拼写检查','review');await t.status(false);await t.verify('ribbon-off',0);
  const second=t.word.blocks[4];await t.place(second,second.text.length);
  const edited=await t.step('typing disabled',()=>d.typing(' speling'),excerpt);
  assert.equal(edited.blocks[4].text,second.text+' speling');
  await t.verify('no-live',0);
  await t.click(spellButton);await t.verify('live',4);
  assert.equal(await t.property(toggle,'ariaPressed'),'true');
  await t.cold('proofing',excerpt);
  if (await c.evaluate("Boolean(document.querySelector('button.document-mode[aria-label=编辑]'))")) {
    await t.verify('reader',0);await t.resume();
  }
  await t.verify('reopened',4);
  c.passed('UI-D043','UI-D053','UI-D056');
}

export async function statusIgnored(c){
  const t=await spellDriver(c,'status-ignore'),{d}=t;
  await t.press('拼写建议','review');
  await t.click('[role=menuitem][aria-label="忽略一次"]:enabled');
  await t.verify('ignored',1);
  await t.menu('default',true);await t.click(showSkipped);
  await t.verify('visible',1,1);
  await t.menu('visible',true,true);await t.click(options);
  const root='dialog.word-spelling-settings[open] ';
  const enabled=root+'input[aria-label=输入时拼写检查]',ignored=root+'input[aria-label=显示拼写忽略单词]';
  await d.observe(enabled);
  assert.equal(await t.property(enabled,'checked'),true);assert.equal(await t.property(ignored,'checked'),true);
  await t.click(enabled);assert.equal(await t.property(enabled,'checked'),false);
  await t.shot('draft');await t.click(root+'button[aria-label=取消]');
  await t.status(true);await t.verify('cancelled',1,1);
  await t.menu('after cancel',true,true);await t.click(showSkipped);await t.verify('hidden',1);
  await t.menu('back',true);await t.click(showSkipped);await t.verify('restored',1,1);
  await t.menu('restore default',true,true);await t.click(showSkipped);await t.verify('clean',1);
  await t.finish();
  c.passed('UI-D057','UI-D058');
}

const shortcut=name=>'.word-status-tools [data-word-view='+name+']';
export async function viewState(t,tag){
  const state=await t.read(tag);
  const rows=[];
  for(const name of ['tone','pages','outline','web','writing','full']){
    const on=await t.property(shortcut(name),'ariaPressed');
    assert.ok(['true','false'].includes(on),tag+' '+name);
    if(on==='true')rows.push(name);
  }
  const zoom=await t.property('.word-status-tools input[data-zoom]','value');
  const point=await t.d.cursor();
  t.log(tag+' view',{rows,point,zoom});
  return {rows,point,zoom,selected:state.selected};
}
async function leaveMode(t){await t.d.press('Escape','Escape',27);await t.idle()}
export async function statusTone(c){
  for(const [index,source] of themeBook.entries()){
    if(index)await c.toggleMax(false);
    const t=await setup(c,source,'status-tone-'+index);
    await t.focus();await t.to('view');
    const color=async(tag,sel=paper)=>{
      const info=await c.evaluate('('+function(s){
        const node=document.querySelector(s);
        return {bg:getComputedStyle(node).backgroundColor,ink:getComputedStyle(node.querySelector('p')).color,
          inline:node.style.backgroundColor,mode:document.querySelector('.office-workspace').dataset.wordPaperTone};
      }+')('+JSON.stringify(sel)+')');
      t.log(tag,{info});return info;
    };
    const check=async warm=>{
      const state=String(warm);
      assert.equal(await t.property(shortcut('tone'),'ariaPressed'),state);
      assert.equal(await t.property(ribbon+' button[aria-label="护眼模式"]','ariaPressed'),state);
    };
    const initial=await color('paper');
    assert.equal(initial.mode,'original');await check(false);
    await t.setting('护眼模式','tone',false);
    assert.deepEqual(await color('hidden'),initial);await t.shot('hidden');
    await t.setting('护眼模式','tone');
    await t.click(shortcut('tone'));await check(true);
    const tinted=await color('tinted');
    assert.equal(tinted.mode,'warm');assert.equal(tinted.inline,initial.inline);assert.equal(tinted.ink,initial.ink);
    if(index)assert.notEqual(tinted.bg,initial.bg);else assert.equal(tinted.bg,initial.bg);
    await t.shot('warm');
    for(const warm of [true,false]){
      if(!warm){
        await t.press('护眼模式','view');await check(false);
        assert.deepEqual(await color('restored'),initial);
      }
      await t.click('button.word-preview-button:enabled');
      const opt='.word-print-preview[open] [data-word-print-option=background]',sheet='.word-print-preview[open] .word-print-paper';
      await t.d.observe(sheet);
      if(!await t.property(opt,'checked'))await t.click(opt);
      await t.d.observe(sheet);
      assert.equal((await color('preview '+warm,sheet)).bg,initial.bg);
      await t.shot('preview-'+warm);await leaveMode(t);
    }
    await t.finish();
  }
  c.passed('UI-D046','UI-D059');
}

const position=point=>[point.id,point.offset];
export async function statusModes(c){
  const t=await setup(c,book[0],'status-modes'),{d}=t;
  const target=t.block('设备交接'),next=t.word.blocks.find(b=>b.text==='数据核对'&&b.outlineLevel===0);
  const before=await t.place(target,2);
  const original=await viewState(t,'default');
  assert.deepEqual(original.rows,['pages']);
  for(const show of [false,true]){
    await t.setting('视图快捷方式','views',show);
    assert.deepEqual(await viewState(t,'visibility '+show),original);
    await t.shot('visibility-'+show);
  }
  const measure=async label=>{
    const pages=await c.evaluate('('+function(query){
      const list=[...document.querySelectorAll(query)];
      return list.map((n,i)=>{
        const css=getComputedStyle(n);
        return {page:n.dataset.documentPage,label:n.dataset.pageLabel,footer:n.querySelector('footer')?.innerText,
          box:[n.offsetWidth,n.offsetHeight],padding:css.padding,shadow:css.boxShadow,
          gap:i?Math.round(n.getBoundingClientRect().top-list[i-1].getBoundingClientRect().bottom):0};
      });
    }+')('+JSON.stringify(paper)+')');
    t.log(label,{pages});return pages;
  };
  const main=await measure('pages');
  assert.equal(main.length,6);assert.ok(main.slice(1).every(p=>p.gap>0));
  assert.ok(main.every(p=>p.shadow!=='none'&&p.footer?.trim()));
  const verify=async label=>{
    await d.observe(paper+'[data-word-section]');
    const after=await viewState(t,label);
    assert.deepEqual(position(after.point),position(before.cursor));
    assert.deepEqual(after.rows,['pages']);assert.equal(after.zoom,original.zoom);
    assert.deepEqual(await measure(label),main);
    await t.shot(label);
  };
  const outline=async tag=>{
    await d.observe(paper+'[data-word-layout=outline]');
    const state=await viewState(t,tag);
    assert.deepEqual(state.rows,['outline']);assert.deepEqual(position(state.point),position(before.cursor));
    const headings=await c.evaluate('Array.from(document.querySelectorAll(".word-outline-select"),b=>[b.closest("[data-word-outline-heading]").dataset.wordOutlineHeading,b.dataset.level])');
    t.log(tag+' headings',{headings});
    assert.deepEqual(headings,t.word.blocks.filter(b=>b.outlineLevel===0).map(b=>[b.id,'1']));
    const visible=async()=>c.evaluate('Array.from(document.querySelectorAll(".word-flow p[data-paragraph]")).filter(n=>n.getClientRects().length).map(n=>n.dataset.paragraph)');
    const all=await visible();await t.press('折叠章节','word-outline');
    const rest=await visible();
    t.log(tag+' folded',{all,rest});assert.ok(rest.includes(next.id)&&rest.includes(target.id));
    assert.ok(t.word.blocks.slice(4,12).every(b=>all.includes(b.id)&&!rest.includes(b.id)));
    await t.shot(tag+'-fold');await t.press('展开章节','word-outline');assert.deepEqual(await visible(),all);
    await t.place(target,2);await t.shot(tag+'-open');
  };
  await t.click(shortcut('outline'));await outline('button');
  await t.click(shortcut('pages'));await verify('pages-button');
  await t.press('大纲视图','view');await outline('ribbon');
  await t.press('关闭大纲','word-outline');await verify('pages-ribbon');
  const web=async tag=>{
    await d.observe(paper+'[data-word-layout=web]');
    const state=await viewState(t,tag);
    assert.deepEqual(state.rows,['web']);assert.deepEqual(position(state.point),position(before.cursor));
    const sample=async width=>{
      await c.resize(width,1020);await t.idle();
      const m=await c.evaluate(`(()=>{
        const root=document.querySelector('.word-flow');
        return {width:root.clientWidth,lines:Array.from(root.querySelectorAll('p[data-word-paper-text]'),p=>p.offsetHeight)};
      })()`);
      t.log(tag+' '+width,{m});await t.shot(tag+'-'+width);return m;
    };
    const wide=await sample(1790),narrow=await sample(755);
    assert.ok(narrow.width<wide.width&&wide.lines.some((h,i)=>h<narrow.lines[i]));
    await c.resize(1790,1020);await t.idle();
  };
  await t.click(shortcut('web'));await web('status-web');
  await t.press('页面视图','view');await verify('return-ribbon');
  await t.press('网页布局','view');await web('ribbon-web');
  await t.click(shortcut('pages'));await verify('return-status');
  await t.finish();c.passed('UI-D047','UI-D060','UI-D061','UI-D062');
}

export async function statusWriting(c){
  const t=await setup(c,book[0],'status-writing'),{d}=t;
  const target=t.block('设备交接');
  await t.place(target,2);
  const after=await t.step('draft',()=>d.typing('核'),values);
  assert.equal(after.blocks[3].text,'设备核交接');
  const capture=async tag=>{
    await t.idle();
    const info=await c.evaluate(`(()=>{
      const seen=s=>!!document.querySelector(s)?.getClientRects().length;
      return {width:document.querySelector('.office-center').clientWidth,
        ribbon:seen('.document-ribbon:not([hidden])'),exit:seen('.word-writing-exit'),show:seen('.word-writing-reveal'),
        inspector:seen('.office-inspector'),nav:seen('.office-workspace>.office-nav')};
    })()`);
    t.log(tag,{info});assert.equal((await d.status()).cursor,1);
    assert.ok((await d.status()).dirty);
    assert.deepEqual(values(await d.word()),values(after));
    const state=await viewState(t,tag);assert.deepEqual(position(state.point),[target.id,3]);
    assert.equal(state.rows.includes('writing'),info.exit);
    return info;
  };
  await t.place(target,3);await t.to('view');
  const initial=await capture('original');
  assert.ok(initial.ribbon&&!initial.exit);
  let from;
  for(const entry of ['status','ribbon']){
    if(entry==='status')await t.click(shortcut('writing'));else await t.press('写作模式','view');
    await d.observe('[data-word-writing=paper]');
    const hidden=await capture(entry);
    assert.ok(!hidden.ribbon&&!hidden.inspector&&!hidden.nav&&hidden.exit&&hidden.show);
    assert.ok(hidden.width>=initial.width);
    if(from)assert.deepEqual(hidden,from);
    from=hidden;await t.shot(entry);
    if(entry==='status')await t.click('.word-writing-exit');else{
      t.log('before Escape',{focus:await c.evaluate(`(()=>{const n=document.activeElement;return {item:n.outerHTML.slice(0,180),inside:!!n.closest('[data-word-writing]'),dialog:!!document.querySelector('dialog[open]'),menu:document.querySelector('.menu[role=menu],.form-popover,.office-command-search')?.outerHTML.slice(0,200)}})()`)});
      await leaveMode(t);
      t.log('after Escape',{state:await c.evaluate('document.querySelector("[data-word-writing]")?.dataset.wordWriting')});
    }
    await c.until(()=>c.evaluate('!document.querySelector("[data-word-writing]")'),'writing exit');
    assert.deepEqual(await capture(entry+' exit'),initial);
    await t.shot(entry+'-normal');
  }
  await t.cold('draft',values);
  c.passed('UI-D063');
}

export async function statusScreen(c,native){
  const t=await setup(c,book[0],'status-screen'),{d}=t;
  const target=t.block('设备交接');
  const before=await t.place(target,2);
  const measure=async tag=>{
    const current=await c.evaluate(`(()=>{
      const seen=s=>!!document.querySelector(s)?.getClientRects().length;
      const bar=document.querySelector('.word-status-tools');
      const full=bar.querySelector('[data-word-view=full]');
      const host=document.fullscreenElement;
      return {width:innerWidth,height:innerHeight,mode:host?.dataset.wordFullScreen??'off',
        ribbon:seen('.document-ribbon:not([hidden])'),trigger:seen('.word-full-trigger'),
        status:seen('.editor-status'),active:!!host,inHost:!!host?.contains(bar),
        on:full.ariaPressed,last:bar.lastElementChild===full,shown:seen('[data-word-view=full]')};
    })()`);
    t.log(tag,{current,point:await d.cursor()});return current;
  };
  const original=await measure('normal');
  assert.ok(original.status&&original.last&&original.shown&&!original.active&&original.on==='false');
  await t.setting('全屏显示','full',false);
  assert.deepEqual(await measure('hidden'),{...original,shown:false});
  await t.shot('hidden');await t.setting('全屏显示','full');assert.deepEqual(await measure('restored'),original);
  if(native){
    await c.until(()=>c.evaluate('!navigator.userActivation.isActive'),'previous pointer activation expired');
    await native('全屏显示',{全屏显示:false});
  }else await t.click(shortcut('full'));
  await d.observe('[data-word-full-screen=paper]');
  const paper=await measure('entered');
  assert.ok(paper.active&&paper.trigger&&!paper.ribbon&&!paper.status&&paper.on==='true');
  await t.shot('full');await d.press('F10','F10',121);
  await d.observe('[data-word-full-screen=ribbon]');const tools=await measure('ribbon');assert.ok(tools.ribbon&&tools.status&&tools.shown);
  await t.shot('tools');await leaveMode(t);
  await c.until(()=>c.evaluate('!document.fullscreenElement'),'normal mode');
  await c.until(async()=>{const n=await measure('return');return n.width===original.width&&n.height===original.height},'original size');
  await t.idle();assert.deepEqual(await measure('final'),original);
  assert.deepEqual(position(await d.cursor()),[target.id,2]);
  const after=await t.read('returned scroll offset');
  assert.equal(after.scroll,before.scroll);
  await t.finish();
  await t.to('view');
  const key=ribbon+' button[aria-label="全屏显示"]:enabled';
  await d.observe(key);
  assert.ok(await c.evaluate(`(()=>{const b=${q(key)};b.focus();return document.activeElement===b})()`));
  await d.press(' ','Space',32);await d.observe('[data-word-full-screen=paper]');
  const point=await c.mousePoint('.word-full-trigger');
  await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...point,buttons:0});
  await d.observe('[data-word-full-screen=ribbon]');
  await t.shot('hover');
  await t.place(target,2);await d.observe('[data-word-full-screen=paper]');
  const edit=await t.step('edit',async()=>{
    await d.typing('验');await t.wait(1);
    await d.press('F10','F10',121);await d.observe('[data-word-full-screen=ribbon]');
  },values);
  assert.equal(edit.blocks[3].text,'设备验交接');await t.place(target,3);await t.shot('fullscreen-edit');
  await leaveMode(t);
  await c.until(()=>c.evaluate('!document.fullscreenElement'),'normal after edit');
  await c.until(async()=>{const n=await measure('edit restored');return n.width===original.width&&n.height===original.height},'restore size after edit');
  assert.deepEqual(position(await d.cursor()),[target.id,3]);assert.equal((await d.cursor()).page,2);
  await t.cold('fullscreen-edit',values);
  c.passed(native?'UI-N059':'UI-D050','UI-D069','UI-T268');
}

export async function statusBackup(c){
  const t=await setup(c,book[0],'status-backup'),{d}=t;
  const status='.editor-status .word-backup-status',dialog='.word-file-versions[open][aria-label="本地备份"]';
  const state=await c.evaluate('('+function(s){
    const node=document.querySelector(s);
    return {color:getComputedStyle(node,'::before').backgroundColor,text:node.textContent,hint:node.dataset.hint};
  }+')('+JSON.stringify(status)+')');
  const [r,g,b]=state.color.match(/\d+/g).map(Number);assert.ok(g>r&&g>b);
  assert.equal(state.text,'本地备份开');assert.ok(state.hint.includes('上一版'));t.log('backup indicator',{state});
  const versions=async()=>(await c.host.runtime.dispatch('document.preview',{id:await c.activeDocument(),view:'word-file-versions'})).content;
  const inspect=async(label,backup)=>{
    const v=await versions(),edit=await d.status(),word=values(await d.word());
    assert.equal(v.backup?.version,backup);
    await t.click(status);await d.observe(dialog+' [data-word-version=disk]');
    const data=await t.property(dialog,'innerText');
    assert.ok(data.includes(v.disk.file.version));assert.equal(data.includes('上次保存前备份'),!!backup);
    if(backup){assert.ok(data.includes(backup));await d.observe(dialog+' [data-word-version=backup]')}
    t.log(label,{versions:v,details:data});await t.shot(label);
    await t.click(dialog+' button[aria-label="关闭"]');
    await c.until(()=>c.evaluate('!'+q(dialog)),'close backups');
    assert.deepEqual(await versions(),v);
    assert.deepEqual(values(await d.word()),word);assert.equal((await d.status()).cursor,edit.cursor);
    assert.equal((await d.status()).dirty,edit.dirty);
    return v;
  };
  const target=t.block('设备交接');await t.place(target,2);
  const initial=await inspect('unchanged');
  assert.equal(initial.disk.file.version,t.report.initial);
  await t.place(target,2);
  const edited=await t.step('revision',()=>d.typing('新'),values);assert.equal(edited.blocks[3].text,'设备新交接');
  const dirty=await inspect('pending');assert.ok(dirty.dirty);assert.equal(dirty.disk.file.version,t.report.initial);
  await t.cold('revision',values);await t.resume();
  const reopened=await inspect('saved',t.report.initial);
  assert.ok(!reopened.dirty&&!reopened.conflict);assert.notEqual(reopened.disk.file.version,t.report.initial);
  c.passed('UI-D055');
}
