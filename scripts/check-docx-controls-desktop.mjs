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
import {constants,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {setupWordRibbon} from './check-docx-top-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {localDocxDriver,localCharacterFixtures,localTableStyleFixtures,localWordFixtures,paperFloatingFixtures,localCompareFixtures} from './check-docx-visual-desktop.mjs';

export {localWordFixtures,localTableStyleFixtures};
export {localTypographyFixtures,paperInsertFixtures} from './check-docx-visual-desktop.mjs';
export {paperFloatingFixtures,localCompareFixtures};
export {noteFlowFixtures} from './check-docx-top-desktop.mjs';
export const sortFixtures=['docx-43-east-canal-shift-register.docx'];
export const rhythmFixtures=[localCharacterFixtures[1]];
export const effectFixtures=[localCharacterFixtures[3]];
export const eastAsianFixtures=[localCharacterFixtures[4]];
const ribbon='.document-ribbon:not([hidden]) ';
const button=label=>'button[aria-label="'+label+'"]';
const tab=id=>ribbon+'[data-office-tab="'+id+'"]';
const item=label=>'[role^=menuitem][aria-label="'+label+'"]';
const action=label=>ribbon+button(label);
const settings='dialog.word-settings[open]';
const first=w=>w.blocks[4].runs[0];

export async function topEffects(context){
  const {shot,passed,saveDocument,reopenSavedOffice,until}=context;
  const {name,p,word,click,select,roundtrip,read,exit,status,submit,record}=await setupWordRibbon(context,effectFixtures[0]);
  const base=await word();
  const target=async()=>assert.equal(await select(p,p,0,5,true),'START');
  const check=key=>settings+' [name="'+key+'"]';
  const active=key=>read(check(key),'checked');
  const inspect=async(expected)=>{
    for(const key of ['allCaps','smallCaps','strike','doubleStrike','superscript','subscript','hidden']){
      assert.equal(await active(key),expected.includes(key),key);
    }
  };
  const font=async()=>{await target();await click(action('字体设置'))};
  const apply=async(label,option,from,to)=>{
    await target();
    await click(action(label));
    if(option)await click(item(option));
    await until(async()=>to(await word()),label+' changes only selected text');
    assert.equal(first(await word()).fontFamily,first(base).fontFamily);
    assert.equal(first(await word()).fontSize,first(base).fontSize);
    assert.equal(await context.evaluate('!!document.querySelector("[data-word-strike-sample]")'),false);
    await roundtrip(from,to);
  };
  const superOnly=w=>first(w).verticalAlign==='superscript'&&!first(w).strike&&!first(w).doubleStrike;
  const single=w=>first(w).strike&&!first(w).doubleStrike&&first(w).verticalAlign==='superscript';
  const double=w=>first(w).doubleStrike&&!first(w).strike&&first(w).verticalAlign==='superscript';
  await click(tab('home'));
  await apply('上标',null,w=>!first(w).verticalAlign,superOnly);
  await target();await click(action('删除线选项'));
  assert.equal(await read(item('无删除线'),'ariaChecked'),'true');
  assert.equal(await read('[data-word-strike-sample=none]','style.textDecorationLine'),'');
  await shot('t042-none');
  await exit('[data-word-strike-sample]');
  await apply('删除线',null,superOnly,single);
  await apply('删除线',null,single,superOnly);
  await apply('删除线选项','单删除线',superOnly,single);
  await apply('删除线选项','无删除线',single,superOnly);
  await apply('删除线选项','双删除线',superOnly,double);
  await apply('删除线',null,double,superOnly);
  await apply('删除线',null,superOnly,double);
  await target();await click(action('删除线选项'));
  assert.equal(await read(item('双删除线'),'ariaChecked'),'true');
  for(const kind of ['single','double']) assert.equal(await read('[data-word-strike-sample='+kind+']','style.textDecorationStyle'),kind==='single'?'solid':'double');
  await shot('t042-double');
  await click(item('单删除线'));
  await until(async()=>single(await word()),'replace double strike with single strike');
  await roundtrip(double,single);
  const cursor=(await status()).cursor;
  await font();await inspect(['strike','superscript']);
  assert.equal(await read(settings+' '+button('默认…'),'disabled'),true);
  const change=async()=>{
    for(const key of ['doubleStrike','subscript','allCaps','smallCaps','hidden']){
      const target=settings+' label:has([name="'+key+'"])';
      await context.evaluate('document.querySelector('+JSON.stringify(target)+').scrollIntoView({block:"nearest"})');
      await click(target);
    }
    await inspect(['doubleStrike','subscript','smallCaps','hidden']);
  };
  const effects=settings+'[aria-label="设置文本效果格式"]';
  const open=async()=>click(settings+' '+button('文本效果…'));
  const color=async()=>{
    const field=async(key,value)=>context.evaluate('(()=>{const input=document.querySelector('+JSON.stringify(effects+' [name="'+key+'"]')+');if(input.disabled)throw Error(input.name);input.value='+JSON.stringify(value)+';input.dispatchEvent(new Event("change",{bubbles:true}))})()');
    await field('fillMode','solid');await field('fillColor','#2455ba');
    await field('outlineMode','solid');await field('outlineColor','#bf2301');await field('outlineWidth','1.25');
  };
  await shot('t056-before');
  await change();await open();await color();await exit(effects);
  await inspect(['doubleStrike','subscript','smallCaps','hidden']);
  await open();
  assert.equal(await read(effects+' [name=outlineMode]','value'),'none');
  await color();await shot('t046-child');
  await click(effects+' button[type=submit]');
  await shot('t058-draft');await exit(settings);
  assert.equal((await status()).cursor,cursor);
  assert.ok(single(await word()));
  await font();await inspect(['strike','superscript']);await change();
  await open();await color();await click(effects+' button[type=submit]');
  await submit();
  const changed=w=>{
    const r=first(w);
    return r.doubleStrike&&!r.strike&&r.verticalAlign==='subscript'&&r.hidden&&r.capitalization==='small-caps'&&
      r.glyphFill?.toLowerCase()==='#2455ba'&&r.glyphOutline?.color?.toLowerCase()==='#bf2301'&&r.glyphOutline.width===1.25;
  };
  await roundtrip(single,changed);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();assert.ok(changed(final));
  assert.equal(first(final).fontSize,first(base).fontSize);
  assert.equal(first(final).fontFamily,first(base).fontFamily);
  assert.equal(final.blocks[4].text,base.blocks[4].text);
  assert.equal(final.blocks[4].runs[1].glyphOutline,undefined);
  await shot('t056-reopen');
  record('t-effects',name,{before:first(base),after:first(final)});
  passed('DOCX-T-041-042-046-056-058 independent strike and nested effect drafts');
}

export async function topInventory(context){
  const {evaluate,shot,passed}=context;
  const {name,p,click,select,status,record,read,exit,idle}=await setupWordRibbon(context);
  const before=(await status()).cursor;
  const selected=await select(p,p,0,4,true);
  const root='document.querySelector('+JSON.stringify(ribbon.trim())+')';
  const tabs=await evaluate('[...'+root+'.querySelectorAll("[data-office-tab]")].map(b=>[b.dataset.officeTab,b.ariaLabel])');
  assert.ok(tabs.length>=7);assert.ok(!tabs.some(([id])=>['mailings','draw'].includes(id)));
  const inventory={};
  for(const [id,label] of tabs){
    if(await read(tab(id),'inert')){
      await click(ribbon+'.office-tab-overflow');
      await click(item(label));
    }else await click(tab(id));
    assert.equal(await read(tab(id),'ariaSelected'),'true',id);
    const entry=await evaluate('(()=>{const root='+root+';const describe=b=>({name:b.ariaLabel||b.title||b.textContent.slice(0,32),disabled:b.matches(":disabled"),visible:!!b.offsetWidth&&!b.closest("[inert]")});return {width:root.clientWidth,buttons:[...root.querySelectorAll("button:not([role=tab])")].filter(b=>!b.closest(".office-group-slot")).map(describe),groups:[...root.querySelectorAll(".office-group-slot")].map(g=>({group:g.querySelector(".office-group-trigger").ariaLabel,mode:g.dataset.officeGroup,items:[...g.querySelectorAll(".office-tool-group :is(button,select,input)")].map(describe)}))}})()');
    assert.ok(entry.groups.length,id);
    inventory[id]=entry;
    record('inventory',null,inventory);
    await shot('ribbon-'+id);
  }
  await click(tab('home'));
  await select(p,p,0,4,true);
  await click(tab('reference'));
  await clickWordRibbon(context,button('打开邮件合并'));
  await context.until(async()=>await read(tab('mailings'),'ariaSelected')==='true','reference to mail merge');
  for(const label of ['首记录','尾记录','上一收件人','下一收件人']){
    assert.equal(await read(action(label),'disabled'),true,label);
  }
  await shot('t230-merge');
  assert.equal(await read(action('下一条记录域'),'disabled'),false);
  await clickWordRibbon(context,button('插入合并域'));
  await context.until(async()=>await read(settings,'ariaLabel')==='插入域','address fields without source');
  assert.equal(await read(settings+' [name=role]','value'),'Unique Identifier');
  for(const key of ['match','database'])assert.ok(await read(settings+' [name='+key+']','disabled'));
  await shot('t230-field');
  await exit(settings);
  await clickWordRibbon(context,button('关闭邮件合并'));
  await context.until(async()=>await read(tab('reference'),'ariaSelected')==='true','return to reference');
  assert.equal(await read(tab('mailings'),'ariaSelected'),undefined);
  await context.until(async()=>await evaluate('getSelection().toString()')===selected,'retain the selected paragraph after closing mail merge');
  await shot('t230-return');
  assert.equal((await status()).cursor,before);
  await click(tab('home'));
  const file=action('文件');
  if(await read(file,'offsetWidth')){
    await click(file);
    inventory.file=await evaluate('[...document.querySelectorAll("[role^=menuitem]")].map(b=>[b.ariaLabel,b.disabled])');
    await shot('ribbon-file');
    await exit('[role^=menuitem]');
  }
  await select(p,p,0,4,true);
  await click(action('查找命令'));
  await context.call('Input.insertText',{text:'段落设置'});
  const found='.office-command-search '+button('段落设置');
  await idle();
  inventory.search=await read('.office-command-search','innerText');
  await shot('t018-command');
  // Re-publish an unchanged search during a real press. Replacing the
  // pressed DOM node here would swallow the click and drop keyboard focus.
  const at=await context.mousePoint(found+':enabled');
  await context.call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:1});
  await evaluate('document.querySelector(".office-command-search input").dispatchEvent(new Event("input",{bubbles:true}))');
  await idle();
  await context.call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',buttons:0,clickCount:1});
  await context.until(async()=>await read(settings,'ariaLabel')==='段落设置','press survives an unchanged command refresh');
  assert.equal(await read(settings,'ariaLabel'),'段落设置');
  await exit(settings);
  await context.until(async()=>await evaluate('getSelection().toString()')===selected,'restore body selection on cancel');
  assert.equal((await status()).cursor,before);
  record('inventory',name,inventory);
  passed('DOCX-T-local-ribbon-inventory','DOCX-T-018 command search and selection','DOCX-T-230 mail merge preserves selection');
}

export async function topFootSteps(context){await noteSteps(context,true)}
async function noteSteps(context,foot){
  const {evaluate,resize,mouseClick,until,shot,passed,saveDocument,reopenSavedOffice}=context;
  const {clickGlyph,select,scenario,word,status,record,roundtrip,typing}=localDocxDriver(context);
  const name=foot?'docx-12-footnotes-across-pages.docx':'docx-52-caption-note-register.docx';
  await resize(1760,980);await scenario(name);
  const original=await word(),kind=foot?'footnote':'endnote',title=foot?'脚注':'尾注',collection=kind+'s';
  const p='.document-body p[data-paragraph="'+original.blocks[1].id+'"]';
  const active=()=>foot?evaluate(`(()=>{
    const s=getSelection();if(!s?.isCollapsed||!s.rangeCount)return;
    const n=s.anchorNode,p=(n.nodeType===1?n:n.parentElement).closest("p[data-paragraph]");
    if(!p)return;
    for(const marker of p.querySelectorAll("[data-word-note-ref]")){
      const r=s.getRangeAt(0).cloneRange();
      if(r.comparePoint(marker,0)<0)continue;
      r.setEndBefore(marker);
      if(!r.toString().replace(/[\\u200b\\ufeff]/g,""))return marker.dataset.wordNoteRef;
    }
  })()`):evaluate('getSelection()?.anchorNode?.parentElement?.closest("[data-word-note-key]")?.dataset.wordNoteKey');
  const goto=async(id)=>{
    const key=kind+':'+id;
    await until(async()=>await active()===key,'caret in '+key);
    await until(()=>evaluate('(()=>{const s=getSelection(),a=s.getRangeAt(0).getBoundingClientRect();const r=a.height?a:(s.anchorNode.nodeType===1?s.anchorNode:s.anchorNode.parentElement).closest("[data-word-note-key],p[data-paragraph]").getBoundingClientRect();const p=document.querySelector(".document-body").getBoundingClientRect();return r.bottom>=p.top && r.top<=p.bottom})()'),'caret visible '+key);
  };
  await clickGlyph(p,5);await select(p,p,5,5);await mouseClick(tab('reference'));
  let first='1',last='2';
  const command=label=>clickWordRibbon(context,button(label+title)+':enabled');
  if(!foot){
    last='7';
    await command('插入');
    const inserted=w=>w.endnotes.find(n=>!original.endnotes.some(e=>e.id===n.id));
    const note=await until(async()=>inserted(await word()),'new first endnote');
    first=note.id;assert.notEqual(first,last);
    await goto(first);
    await typing('跳转测试');
    await until(async()=>inserted(await word())?.text.includes('跳转测试'),'type in new endnote');
    await roundtrip(w=>!inserted(w).text.includes('跳转测试'),w=>inserted(w).text.includes('跳转测试'));
  }
  const saved=await word(),cursor=(await status()).cursor;
  const step=async(label,id)=>{
    await command(label);await goto(id);
    assert.equal((await status()).cursor,cursor);
    return await active();
  };
  const order=[];
  if(foot)order.push(await step('下一条',first));
  order.push(await step('下一条',last));
  await shot('note-step-forward');
  order.push(await step('上一条',first));
  await shot('note-step-backward');
  order.push(await step('下一条',last));
  assert.deepEqual((await word())[collection],saved[collection]);
  if(!foot){
    await saveDocument();await reopenSavedOffice(name,p);
    assert.deepEqual((await word())[collection].map(n=>n.text),saved[collection].map(n=>n.text));
    await shot('note-step-reopen');
  }
  record('note-steps',name,{order,cursor,kind});
  passed(foot?'DOCX-T-212-213':'DOCX-T-215-216');
}
export async function topEndSteps(context){await noteSteps(context,false)}

export async function topShade(context){
  const {shot,passed,until,saveDocument,reopenSavedOffice,evaluate}=context;
  const name=eastAsianFixtures[0];
  const {word,scenario,clickGlyph,select,roundtrip,fill,submit,record,press}=localDocxDriver(context);
  await context.resize(1760,980);await scenario(name);
  const read=(selector,key)=>evaluate('document.querySelector('+JSON.stringify(selector)+')?.'+key);
  const click=async selector=>{await context.mouseClick(selector);await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))')};
  const exit=async selector=>{await press('Escape','Escape',27);await until(async()=>!await read(selector,'open'),'dismiss dialog')};
  const original=await word();
  const line='.document-body p[data-paragraph="'+original.blocks[1].id+'"]';
  await clickGlyph(line,1);
  const target=async()=>assert.equal(await select(line,line,0,1,true),'记');
  const run=w=>w.blocks[1].runs[0];
  const shade=w=>run(w).shading?.fill?.toUpperCase()==='#D9D9D9';
  const clean=w=>!run(w).shading;
  const scale=n=>w=>shade(w)&&(run(w).scaling??100)===n;
  const apply=async(label,before,after)=>{
    await target();await click(action(label));await until(async()=>after(await word()),label);await roundtrip(before,after);
  };
  const samples=[];
  await click(tab('home'));
  const hint='.workbench-hint[role=tooltip]';
  for(const length of [0,3,1]){
    if(length)await select(line,line,0,length,true);else await clickGlyph(line,1);
    const point=await context.mousePoint(action('字符底纹'));
    await context.call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
    await until(async()=>!!(await read(hint,'textContent'))?.includes('字符底纹'),'character shading tooltip');
    const disabled=await read(action('字符底纹'),'disabled');
    assert.equal(disabled,false);
    samples.push({length,disabled,label:await read(hint,'textContent'),selected:await evaluate('getSelection().toString()')});
    await shot('t051-hint-'+length);
    await context.call('Input.dispatchMouseEvent',{type:'mouseMoved',x:650,y:470});
    await until(async()=>!await read(hint,'offsetWidth'),'tooltip gone');
  }
  assert.deepEqual(samples.map(x=>x.selected),['','记录竖','记']);
  await target();await click(action('拼音指南选项'));
  await click(item('带圈字符…'));
  assert.equal(await read(settings+' [name=action]','value'),'enclose');await shot('t035-enclosure');await exit(settings);
  await target();await click(action('中文版式选项'));await click(item('合并字符…'));
  assert.equal(await read(settings+' [name=action]','value'),'combine');await shot('t070-combine');await exit(settings);
  await select(line,line,0,3,true);
  const firstThree=w=>shade(w)&&run(w).text==='记录竖'&&!w.blocks[1].runs[1].shading;
  await click(action('字符底纹'));await until(async()=>firstThree(await word()),'three shaded characters');
  await roundtrip(clean,firstThree);
  await select(line,line,0,3,true);await click(action('字符底纹'));
  await until(async()=>clean(await word()),'clear three shaded characters');
  await roundtrip(firstThree,clean);
  await apply('字符底纹',clean,shade);
  const border=w=>shade(w)&&run(w).border?.style==='single'&&run(w).border.width===.5;
  const plain=w=>shade(w)&&!run(w).border;
  for(const [from,to] of [[plain,border],[border,plain],[plain,border]]){
    await target();await click(action('拼音指南选项'));await click(item('字符边框'));
    await until(async()=>to(await word()),'border independent of shading');
    await roundtrip(from,to);
  }
  assert.equal(await evaluate('getComputedStyle(document.querySelector('+JSON.stringify(line+' .word-run')+')).backgroundColor'),'rgb(217, 217, 217)');
  await apply('字符底纹',shade,clean);await apply('字符底纹',clean,shade);
  const choose=async value=>{
    await target();await click(action('中文版式选项'));await click(item('字符缩放'));
    await shot('t070-scale-'+value);
    await click(item(value));
  };
  const measure=()=>evaluate(`(()=>{
    const p=document.querySelector(${JSON.stringify(line)});
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),r=document.createRange(),rects=[];
    while(walker.nextNode()){
      const n=walker.currentNode;if(!n.parentElement.closest('.word-run'))continue;
      for(let i=0;i<n.length;i++){
        r.setStart(n,i);r.setEnd(n,i+1);
        const box=r.getBoundingClientRect();rects.push({width:box.width,top:box.top});
      }
    }
    return {width:rects[0]?.width,lines:new Set(rects.map(b=>Math.round(b.top))).size};
  })()`);
  const geometry=[await measure()];
  for(const [from,to] of [[100,80],[80,100]]){
    await choose(to+'%');
    await until(async()=>scale(to)(await word()),'scale '+to);
    await roundtrip(scale(from),scale(to));
    geometry.push(await measure());
  }
  await choose('其他…');
  assert.equal(await read(settings+' [role=tab][aria-label="字符间距"]','ariaSelected'),'true');
  await fill('scaling',87);await submit();
  await roundtrip(scale(100),scale(87));
  geometry.push(await measure());
  for(const [i,ratio] of [1,.8,1,.87].entries()){
    assert.ok(Math.abs(geometry[i].width/geometry[0].width-ratio)<.025,JSON.stringify(geometry));
    assert.equal(geometry[i].lines,geometry[0].lines);
  }
  await saveDocument();await reopenSavedOffice(name,line);
  const final=await word();
  assert.ok(scale(87)(final));assert.ok(border(final));
  assert.equal(run(final).fontSize,run(original).fontSize);
  assert.equal(run(final).highlightName,run(original).highlightName);
  assert.equal(final.blocks[1].text,original.blocks[1].text);
  assert.equal(final.blocks[1].runs[1].shading,undefined);
  await shot('t051-t070-reopen');
  record('character-shading-scale',name,{before:run(original),after:run(final),samples,geometry});
  passed('DOCX-T-035-051-070 character shading independent of highlight and scale');
}

export async function topConversion(context){
  const {shot,passed,saveDocument,reopenSavedOffice,until}=context;
  const {name,line,word,click,select,exit,roundtrip,read,status,record}=await setupWordRibbon(context,'docx-04-multilingual-formatting.docx');
  const p=line('E0000003'),base=(await word()).blocks[3];
  const styles=b=>b.runs.map(r=>[r.bold,r.italic,r.underlineStyle,r.fontFamily,r.fontSize]);
  const target=async()=>select(p,p,0,base.text.length,true);
  await target();await click(tab('review'));
  const run=async label=>clickWordRibbon(context,button(label)+':enabled');
  const before=(await status()).cursor;
  await run('简繁转换设置');
  assert.equal(await read(settings+' [name=scope]','value'),'selection');
  assert.equal(await read(settings+' [name=unit]','value'),'word');
  assert.equal(await read(settings,'ariaLabel'),'中文简繁转换');
  await shot('t262-settings');await exit(settings);
  assert.equal((await status()).cursor,before);
  let prior=base;
  for(const [label,pattern] of [['简转繁',/斜體.*下劃線/u],['繁转简',/斜体.*下划线/u]]){
    await target();await run(label);
    const changed=w=>pattern.test(w.blocks[3].text);
    await until(async()=>changed(await word()),label);
    await roundtrip(w=>w.blocks[3].text===prior.text,changed);
    prior=(await word()).blocks[3];assert.deepEqual(styles(prior),styles(base));
    await shot('t260-'+(label==='简转繁'?'traditional':'simplified'));
  }
  await run('画笔');await context.until(async()=>await read(tab('draw'),'ariaSelected')==='true','review to draw tab');
  await run('插入墨迹');await shot('t259-ink');await exit('dialog.word-ink-pad[open]');
  await run('关闭画笔');await context.until(async()=>await read(tab('review'),'ariaSelected')==='true','draw to review tab');
  assert.equal((await status()).cursor,before+2);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=(await word()).blocks[3];
  assert.equal(final.text,prior.text);assert.deepEqual(styles(final),styles(base));
  record('review-conversion',name,{before:base,after:final});
  passed('DOCX-T-259-260-261-262 Chinese conversion from Review');
}

export async function topGlyph(context){
  const {shot,saveDocument,reopenSavedOffice,until,passed}=context;
  const {name,p,word,select,click,read,status,roundtrip,record,exit}=await setupWordRibbon(context,effectFixtures[0]);
  const base=await word(),position=(await status()).cursor;
  const clean=w=>!first(w).glyphOutline&&!first(w).glyphFill;
  const outline=w=>first(w).glyphFill==='none'&&first(w).glyphOutline?.width===.75;
  const menu=async option=>{
    assert.equal(await select(p,p,0,5,true),'START');await click(action('文字效果'));await click(item(option));
  };
  await click(tab('home'));
  for(const [label,target] of [['文本填充…','填充颜色'],['文本轮廓…','描边颜色']]){
    await menu(label);
    const form='.form-popover form';
    await until(async()=>!!await read(form,'offsetWidth'),target+' popover');
    await shot(label.includes('填充')?'t046-fill':'t046-stroke');
    await exit(form);
    assert.equal((await status()).cursor,position);
  }
  assert.equal(await select(p,p,0,5,true),'START');
  await click(action('文字效果'));
  const at=await context.mousePoint(item('空心字'));
  await context.call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
  await until(()=>context.evaluate('!!document.querySelector(".word-font-hover-preview")'),'outline preview on selected text');
  assert.equal((await status()).cursor,position);
  await shot('t045-hover');
  await exit('[role=menu]');
  assert.equal(await context.evaluate('!!document.querySelector(".word-font-hover-preview")'),false);
  assert.equal(await context.evaluate('getSelection().toString()'),'START');
  const fill=w=>first(w).glyphFill?.toUpperCase()==='#2455BA';
  const stroke=w=>fill(w)&&first(w).glyphOutline?.color?.toUpperCase()==='#BF2301'&&first(w).glyphOutline.width===1.25;
  const changePaint=async(label,fields,from,to)=>{
    await menu(label);
    for(const [key,value] of Object.entries(fields))await context.valueOf('.form-popover [aria-label="'+key+'"]',value);
    await click('.form-popover form button[type=submit]');
    await until(async()=>to(await word()),label+' applied on START');
    await roundtrip(from,to);
  };
  await changePaint('文本填充…',{'填充颜色':'#2455ba'},clean,fill);
  await changePaint('文本轮廓…',{'描边颜色':'#bf2301','描边宽度（pt）':'1.25'},fill,stroke);
  const paint=await context.evaluate(`(()=>{
    const el=document.querySelector('${p} .word-run'),style=getComputedStyle(el);
    return {text:el.textContent,fill:style.webkitTextFillColor,stroke:style.webkitTextStrokeColor,width:style.webkitTextStrokeWidth}
  })()`);
  assert.equal(paint.text,'START');assert.equal(paint.fill,'rgb(36, 85, 186)');
  assert.equal(paint.stroke,'rgb(191, 35, 1)');assert.ok(parseFloat(paint.width)>1);
  await shot('t046-painted');
  const effectDialog=settings+'[aria-label="设置文本效果格式"]';
  const verifyInk=async()=>{
    for(const [key,value] of Object.entries({fillMode:'solid',fillColor:'#2455ba',outlineMode:'solid',outlineColor:'#bf2301',outlineWidth:'1.25'}))
      assert.equal(await read(effectDialog+' [name="'+key+'"]','value'),value);
    await exit(effectDialog);
  };
  await menu('更多设置…');await verifyInk();
  await select(p,p,0,5,true);await click(action('字体设置'));
  await click(settings+' '+button('文本效果…'));await verifyInk();await exit(settings);
  await menu('清除填充与轮廓');await until(async()=>clean(await word()),'remove customized text effects');
  await roundtrip(stroke,clean);
  for(const [label,key] of [['阴影','glyphShadow'],['倒影','glyphReflection'],['发光','glyphGlow'],['三维格式','glyphDepth']]){
    for(const next of [true,false]){
      const state=w=>!!first(w)[key]===next;
      await menu(label);
      if(label!=='三维格式')await click(item(next?{阴影:'右下阴影',倒影:'紧密倒影',发光:'深蓝 3 磅'}[label]:'无'+label));
      await until(async()=>state(await word()),label+' '+next);
      await roundtrip(w=>!state(w),state);
    }
  }
  for(const [before,after] of [[clean,outline],[outline,clean]]){
    assert.equal(await select(p,p,0,5,true),'START');
    await click(action('空心字效果'));
    await until(async()=>after(await word()),'outline text main button');
    await roundtrip(before,after);
  }
  for(const [label,before,after] of [['空心字',clean,outline],['清除填充与轮廓',outline,clean],['空心字',clean,outline]]){
    await menu(label);
    await until(async()=>after(await word()),label);
    await roundtrip(before,after);
    assert.equal(first(await word()).color,first(base).color);
  }
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(outline(final));
  assert.equal(final.blocks[4].text,base.blocks[4].text);
  assert.equal(first(final).color,first(base).color);
  assert.equal(final.blocks[4].runs[1].glyphOutline,undefined);
  await shot('t045-reopen');
  record('glyph-presets',name,{base:first(base),paint,after:first(final)});
  passed('DOCX-T-045-046 outline, clear, base color and reopen');
}

export async function topBlankPair(context){
  const {shot,until,saveDocument,reopenSavedOffice,passed,resize,mouseClick}=context;
  const name='docx-10-section-columns-and-breaks.docx';
  const {scenario,word,line,clickGlyph,record,history,status,roundtrip}=localDocxDriver(context);
  await resize(1760,980);await scenario(name);
  const initial=await word(),start=(await status()).cursor,p=line('E0000001');
  const has=w=>w.sections.length===initial.sections.length+2 && w.sections[1].pageLayout.orientation==='landscape' &&
    w.blocks[2].text===''&&w.blocks[1].text+w.blocks[3].text===initial.blocks[1].text;
  let state;
  for(const entry of ['insert','layout']){
    await clickGlyph(p,4);await mouseClick(tab(entry));await clickWordRibbon(context,button('空白页选项'));
    await shot('t183-'+entry+'-menu');await mouseClick(item('横向空白页'));
    await until(async()=>has(await word()),'landscape blank page from '+entry);
    await roundtrip(w=>w.sections.length===initial.sections.length&&w.blocks.length===initial.blocks.length,has);
    const after=await word();
    const current={blocks:after.blocks.slice(0,4).map(b=>b.text),layouts:after.sections.map(s=>s.pageLayout)};
    if(state)assert.deepEqual(current,state);
    else{
      state=current;await history('撤销');await until(async()=>(await status()).cursor===start,'reset sections');
    }
  }
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(has(await word()));await shot('t183-reopen');
  record('blank-equivalence',name,state);
  passed('DOCX-T-183 identical blank page insertion');
}

export async function topSort(context){
  const {shot,passed,until,saveDocument,reopenSavedOffice,resize,mouseClick,evaluate,valueOf,waitForForm}=context;
  const name=sortFixtures[0],{scenario,word,select,clickGlyph,status,record,roundtrip,press}=localDocxDriver(context);
  await resize(1760,980);await scenario(name);
  const baseline=await word(),current=(await status()).cursor;
  const p=b=>'.document-body p[data-paragraph="'+b.id+'"]';
  await clickGlyph(p(baseline.blocks[3]),2);await mouseClick(tab('home'));
  const open=async()=>{
    const doc=await word();
    await select(p(doc.blocks[3]),p(doc.blocks[5]),0,doc.blocks[5].text.length,true);
    await clickWordRibbon(context,button('排序段落')+':enabled');
    await until(()=>evaluate('!!document.querySelector(".form-popover form")'),'sort form');
  };
  const field=label=>'.form-popover [aria-label="'+label+'"]';
  await open();
  assert.equal(await evaluate('document.querySelector('+JSON.stringify(field('数据类型'))+').value'),'pinyin');
  await shot('t073-options');await press('Escape','Escape',27);await waitForForm();
  assert.equal((await status()).cursor,current);
  const order=w=>w.blocks.slice(3,6).map(p=>p.text[6]).join('');
  const run=async(headers,direction,from,to)=>{
    const previous=await word();
    assert.equal(order(previous),from);
    await open();await valueOf(field('列表'),headers);await valueOf(field('顺序'),direction);
    await evaluate('document.querySelector(".form-popover form").requestSubmit()');await waitForForm();
    await until(async()=>order(await word())===to,'sorted '+to);
    await roundtrip(w=>order(w)===from,w=>order(w)===to);
    const after=await word();
    for(const block of after.blocks.slice(3,6)){
      const before=previous.blocks.find(b=>b.text===block.text);
      assert.equal(block.styleId,before.styleId);
      assert.deepEqual(block.runs.map(r=>r.bold),before.runs.map(r=>r.bold));
    }
  };
  await run('first','descending','CAB','CBA');await run('none','ascending','CBA','ABC');
  await saveDocument();await reopenSavedOffice(name,'.document-body p[data-paragraph]');
  assert.equal(order(await word()),'ABC');
  await shot('t073-reopen');record('paragraph-sort',name,{order:['CAB','CBA','ABC']});
  passed('DOCX-T-073 sort paragraphs, exclude first, keep styles');
}

export async function topRhythm(context){
  const {shot,passed,saveDocument,reopenSavedOffice,until}=context;
  const {name,p,click,word,status,record,read,clickGlyph,roundtrip}=await setupWordRibbon(context,rhythmFixtures[0]);
  const format=w=>w.blocks[4].paragraphFormat;
  const original=await word(),next=original.blocks[5].paragraphFormat;
  const state=(w,space,scale)=>{
    const f=format(w);
    return (f.spaceAfter??0)===space&&(f.spaceBefore??0)===space&&f.lineSpacing===scale&&f.lineRule==='auto';
  };
  const relaxed=w=>state(w,6,1.5),compact=w=>state(w,0,1);
  await clickGlyph(p,2);
  await click('.word-paragraph-overlay:not([hidden]) .word-paragraph-grip:not([hidden])');
  await click('.word-paragraph-actions '+button('段落布局'));
  const mode=tab('paragraph-layout');
  for(const [label,before,after] of [['宽松',w=>JSON.stringify(format(w))===JSON.stringify(format(original)),relaxed],['紧凑',relaxed,compact]]){
    await clickWordRibbon(context,button(label)+':enabled');
    await until(async()=>after(await word()),label+' line spacing');
    await roundtrip(before,after);
    assert.equal(await read(mode,'ariaSelected'),'true');
    assert.deepEqual((await word()).blocks[5].paragraphFormat,next);
    await shot('t387-'+(label==='宽松'?'relaxed':'compact'));
  }
  const cursor=(await status()).cursor;
  await click(action('关闭段落布局'));
  assert.equal((await status()).cursor,cursor);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(compact(final));assert.deepEqual(final.blocks[5].paragraphFormat,next);
  record('paragraph-presets',name,{original:format(original),compact:format(final)});
  passed('DOCX-T-387 paragraph spacing and line height presets');
}

export async function topReturn(context){
  const {evaluate,until,shot,passed}=context;
  const {name,p,word,record,select,read,click,exit,status,idle}=await setupWordRibbon(context);
  const before=await status(),base=await word();
  await click(tab('home'));assert.equal(await select(p,p,2,3,true),'交');
  await click(action('字体设置'));
  assert.equal(await read(settings+' '+button('默认…'),'disabled'),true);
  const set=async key=>{
    const label=settings+' label:has([name="'+key+'"])';
    await evaluate('document.querySelector('+JSON.stringify(label)+').scrollIntoView({block:"nearest"})');
    await click(label);
  };
  const keys=['doubleStrike','subscript','smallCaps','hidden'];
  for(const key of keys)await set(key);
  const child=settings+'[aria-label="设置文本效果格式"]';
  await shot('t058-parent');await click(settings+' '+button('文本效果…'));
  await shot('t058-child');await exit(child);
  for(const key of keys)assert.equal(await read(settings+' [name="'+key+'"]','checked'),true);
  assert.equal(await read(settings+' '+button('默认…'),'disabled'),true);
  await exit(settings);
  await until(()=>evaluate('getSelection().toString()==="交"'),'restore the same CJK character');
  assert.equal((await status()).cursor,before.cursor);
  assert.deepEqual((await word()).blocks[4],base.blocks[4]);
  await shot('t058-body');
  for(const [variant,start,end] of [['caret',2,2],['mixed',0,10]]){
    const value=base.blocks[4].text.slice(start,end);
    assert.equal(await select(p,p,start,end,start!==end),value);
    if(variant==='mixed')await until(async()=>await read(action('加粗'),'ariaPressed')==='mixed','mixed font range');
    await click(action('字体设置'));
    assert.equal(await read(settings+' '+button('默认…'),'disabled'),true);
    for(const key of keys)await set(key);
    await click(settings+' '+button('文本效果…'));
    await exit(child);
    for(const key of keys)assert.equal(await read(settings+' [name="'+key+'"]','checked'),true);
    await shot('t058-return-'+variant);
    await exit(settings);
    await idle();
    await until(()=>evaluate('getSelection().toString()==='+JSON.stringify(value)),'return to '+variant+' range');
    assert.equal((await status()).cursor,before.cursor);
    assert.deepEqual((await word()).blocks[4],base.blocks[4]);
  }
  record('return-to-font',name,{keys,defaultDisabled:true,cursor:before.cursor});
  passed('DOCX-T-058 return with unchanged parent draft and disabled template');
}

export async function topUnits(context){
  const {shot,passed,saveDocument,reopenSavedOffice,until}=context;
  const name='docx-04-multilingual-formatting.docx';
  const {line,word,click,select,typing,fill,submit,roundtrip,history,status,record,modal,read,exit,observe}=await setupWordRibbon(context,name);
  const p=line('E0000003'),base=(await word()).blocks[3].text;
  const source='鼠标 软件 ABC',plain='鼠標 軟件 ABC',localized='滑鼠 軟體 ABC';
  const text=w=>w.blocks[3].text;
  await select(p,p,0,0);await typing(source);
  await until(async()=>text(await word())===source+base,'Chinese unit sample typed on paper');
  const before=await status(),start=before.cursor,prior=(await word()).blocks;
  await context.resize(2640,980);
  await until(()=>context.evaluate('innerWidth===2640'),'show conversion group in place');
  await click(tab('review'));
  const launcher=action('简繁转换设置')+'.word-settings-launcher:enabled';
  const dialog=()=>context.evaluate('('+function(s){
    const form=document.querySelector(s);
    return {name:form.ariaLabel,dialogs:document.querySelectorAll('dialog[open]').length,
      fields:[...form.querySelectorAll('select')].map(n=>({name:n.ariaLabel,value:n.value,
        visible:!!n.getClientRects().length,options:[...n.options].map(o=>[o.value,o.text])}))};
  }+')('+JSON.stringify(modal)+')');
  const verifyInitial=async()=>{
    await observe(modal);
    assert.equal(await read(modal+' [name=action]','value'),'traditional');
    assert.equal(await read(modal+' [name=unit]','value'),'word');
    assert.equal(await read(modal+' [name=scope]','value'),'selection');
  };
  await select(p,p,0,source.length,true);
  await observe(launcher);
  const point=await until(()=>context.mousePoint(launcher),'visible group launcher');
  assert.equal(await read(launcher,'getAttribute("aria-haspopup")'),'dialog');
  await context.call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
  await until(async()=>await read('[role=tooltip]','textContent')==='简繁转换设置','conversion launcher tooltip');
  const hint=await read('[role=tooltip]','textContent');
  await shot('t262-tooltip');
  await clickWordRibbon(context,button('简繁转换设置')+':enabled');
  await verifyInitial();
  const first=await dialog();
  assert.equal(first.name,'中文简繁转换');assert.equal(first.dialogs,1);
  assert.deepEqual(first.fields.map(f=>[f.name,f.visible]),[['转换方向',true],['转换单位',true],['范围',true]]);
  assert.deepEqual(first.fields[0].options,[['traditional','简体转繁体'],['simplified','繁体转简体']]);
  assert.deepEqual(first.fields[1].options,[['character','按字转换'],['word','按词转换']]);
  await fill('action','simplified');
  await fill('unit','character');
  const draft=await dialog();
  assert.deepEqual(draft.fields.map(f=>f.value),['simplified','character','selection']);
  await shot('t262-cancel');
  await exit(modal);
  const cancelled=await status();
  assert.deepEqual([cancelled.cursor,cancelled.revision,cancelled.dirty],[start,before.revision,before.dirty]);
  assert.deepEqual((await word()).blocks,prior);
  assert.equal(text(await word()),source+base);
  for(const [unit,result] of [['character',plain],['word',localized]]){
    assert.equal(await select(p,p,0,source.length,true),source);
    await clickWordRibbon(context,button('简繁转换设置')+':enabled');
    await verifyInitial();
    await fill('unit',unit);await shot('t262-'+unit);await submit();
    await roundtrip(w=>text(w)===source+base,w=>text(w)===result+base);
    if(unit==='character'){
      await history('撤销');
      await until(async()=>(await status()).cursor===start && await context.evaluate('document.querySelector('+JSON.stringify(p)+').textContent.startsWith('+JSON.stringify(source)+')'),'undo is visible before selecting the same text again');
    }
  }
  await saveDocument();await reopenSavedOffice(name,p);
  assert.equal(text(await word()),localized+base);
  await shot('t262-word-reopen');
  record('conversion-unit',name,{hint,first,draft,start,cancelled:cancelled.cursor,source,plain,localized});
  passed('DOCX-T-262 compare character and phrase conversion','UI-T262');
}

export async function topCellFill(context){
  const {resize,call,mouseClick,evaluate,until,shot,passed,saveDocument,reopenSavedOffice,waitForForm}=context;
  const {scenario,word,line,clickGlyph,observe,roundtrip,status,record}=localDocxDriver(context);
  await resize(1760,1002);
  const name=localTableStyleFixtures[0];
  await scenario(name);
  const p=line('00007310');
  await clickGlyph(p,3);
  await mouseClick(tab('table-style'));
  const table=w=>w.blocks.find(t=>t.type==='table');
  const selector='table[data-word-table="'+table(await word()).id+'"]';
  const colors=()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector+' [data-word-cell]')+'),td=>td.style.backgroundColor)');
  const direct=w=>table(w).rows.flatMap(row=>row.cells.map(c=>c.directCellProperties?.shading?.fill?.toLowerCase()??null));
  await mouseClick('.word-table-gallery [data-word-table-style="LightShading-Accent1"]');
  await until(async()=>table(await word()).styleId==='LightShading-Accent1','apply banded shading');
  await until(async()=>!!(await colors())[3],'banded row is painted');
  const fills=direct(await word()),banded=await colors();
  assert.equal(fills.length,9);
  assert.ok(banded[3] && banded[3]!==banded[6]);
  const affected=[3,4,6,7];
  assert.ok(affected.every(i=>!fills[i]));
  const paint=async(mode,before,after)=>{
    const [a,b]=await evaluate('(()=>{const t=document.querySelector('+JSON.stringify(selector)+');t.scrollIntoView({block:"center"});return [t.rows[1].cells[0],t.rows[2].cells[1]].map((c,i)=>{const r=c.getBoundingClientRect();return {x:r.x+(i?r.width/2:7),y:r.y+r.height/2}})})()');
    const move=(type,point,buttons)=>call('Input.dispatchMouseEvent',{type,...point,buttons,button:'left',clickCount:1});
    await move('mousePressed',a,1);await move('mouseMoved',b,1);await move('mouseReleased',b,0);
    await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(selector+' [data-word-cell-selected]')+').length===4'),'selected 2x2');
    await mouseClick(tab('table'));
    await clickWordRibbon(context,button('单元格底纹')+':enabled');
    const panel='.form-popover form';
    await observe(panel);
    const set=async(label,value)=>evaluate('(()=>{const c=document.querySelector('+JSON.stringify(panel+' [aria-label="'+label+'"]')+');c.value='+JSON.stringify(value)+';c.dispatchEvent(new Event("change",{bubbles:true}));return c.value})()');
    assert.equal(await set('填充方式',mode),mode);
    if(mode==='solid')assert.equal(await set('底纹颜色','#d6e4c7'),'#d6e4c7');
    const cursor=(await status()).cursor;
    await shot('t356-'+mode+'-form');
    await mouseClick(panel+' button[type=submit]');
    await waitForForm();
    await until(async()=>(await status()).cursor===cursor+1 && after(await word()),'one cell shading command');
    await roundtrip(before,after);
    await shot('t356-'+mode);
  };
  const changed=fills.map((v,i)=>affected.includes(i)?'#d6e4c7':v);
  const matches=values=>w=>JSON.stringify(direct(w))===JSON.stringify(values);
  await paint('solid',matches(fills),matches(changed));
  assert.deepEqual(await colors(),banded.map((v,i)=>affected.includes(i)?'rgb(214, 228, 199)':v));
  await paint('none',matches(changed),matches(fills));
  assert.deepEqual(await colors(),banded);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.equal(table(await word()).styleId,'LightShading-Accent1');
  assert.deepEqual(direct(await word()),fills);
  assert.deepEqual(await colors(),banded);
  await shot('t356-reopen');
  record('cell-fill',name,{banded,affected,fills,changed});
  passed('DOCX-T-356 direct shading and style fallback after clearing four cells');
}

export const controlPictureFixtures=['docx-39-west-reach-calibration-release.docx'];
export async function topControlImage(context){
  const {resize,mouseClick,evaluate,until,shot,passed,saveDocument,reopenSavedOffice,project}=context;
  const {scenario,word,observe,roundtrip,status,record,pick,picker}=localDocxDriver(context);
  const [name]=controlPictureFixtures;
  const filename='t308-control-replacement.png';
  copyFileSync(join(project,'files','monalisa-500x500.png'),join(project,filename),constants.COPYFILE_EXCL);
  await resize(1760,980);
  await scenario(name);
  const run=w=>w.blocks.flatMap(b=>b.runs??[]).find(r=>r.image&&r.contentControl?.type==='picture');
  const source=w=>run(w)?.image?.resourceId;
  const identity=w=>{
    const {image,contentControl:control}=run(w);
    const {width,height,drawingId}=image;
    const {type,id,title,tag,dataBinding}=control;
    return {width,height,drawingId,type,id,title,tag,dataBinding};
  };
  const original=await word();
  const initial=identity(original);
  assert.equal(source(original),'word/media/calibration-seal.png');
  const picture='.document-body [data-word-picture="'+initial.drawingId+'"]';
  const choose=async()=>{
    await observe(picture);
    await evaluate('document.querySelector('+JSON.stringify(picture)+').scrollIntoView({block:"center"})');
    await mouseClick(picture);
    await observe(picture+'[data-selected]');
    await observe(tab('picture')+'[aria-selected=true]');
    await clickWordRibbon(context,button('替换图片')+':enabled');
    await observe(picker);
  };
  const before=(await status()).cursor;
  await choose();
  await mouseClick(picker+' .path-picker-action:not(.path-picker-accept)');
  await until(()=>evaluate('!document.querySelector(".path-picker[open]")'),'cancel replacement');
  assert.equal((await status()).cursor,before);
  assert.deepEqual(identity(await word()),initial);
  assert.equal(source(await word()),source(original));
  await shot('t308-cancel');
  await choose();
  await pick(filename);
  const replaced=w=>!!source(w)&&source(w)!==source(original);
  await until(async()=>replaced(await word()),'new content control picture');
  const replacement=source(await word());
  assert.deepEqual(identity(await word()),initial);
  await roundtrip(w=>source(w)===source(original),w=>source(w)===replacement);
  await saveDocument();await reopenSavedOffice(name,picture);
  assert.equal(source(await word()),replacement);
  assert.deepEqual(identity(await word()),initial);
  await until(()=>evaluate('document.querySelector('+JSON.stringify(picture+' img')+')?.naturalWidth===500'),'reopened picture belongs to original control');
  await shot('t308-reopen');
  record('picture-control',name,{initial,original:source(original),replacement});
  passed('DOCX-T-308 cancel, replace, undo, redo and reopen the original picture control');
}

export async function topNewDraft(context){
  const {activeDocument,evaluate,until,shot,hit,passed,valueOf}=context;
  const {name,p,select,word,typing,observe,status,record,roundtrip,click,idle}=await setupWordRibbon(context);
  const id=await activeDocument(),initial=(await word()).blocks[4].text;
  await select(p,p,2,2);await typing('草稿');
  const expected=initial.slice(0,2)+'草稿'+initial.slice(2);
  await until(async()=>(await word()).blocks[4].text===expected,'pending local edit');
  await idle();
  const baseline=await status();
  assert.equal(baseline.dirty,true);
  const titles=()=>evaluate('Array.from(document.querySelectorAll(".tab button.title"),n=>n.ariaLabel)');
  const before=await titles();
  assert.ok(before.includes(name));
  await context.toggleMax(false);
  await idle();
  const draft='T004-本地空白稿';
  const panel='.file-list[aria-label]';
  await observe(panel);
  await evaluate('(()=>{const tree=document.querySelector('+JSON.stringify(panel)+');const r=tree.getBoundingClientRect();tree.dispatchEvent(new MouseEvent("contextmenu",{bubbles:true,cancelable:true,clientX:r.x+18,clientY:r.y+30,button:2}))})()');
  await hit('new local Word draft',item('新建 Word 文档'));
  await observe('.form-popover input');
  await valueOf('.form-popover input',draft);
  await click('.form-popover form button[type=submit]');
  const title=n=>'.tab button.title[aria-label="'+n+'"]';
  await observe(title(draft+'.docx'));
  await until(async()=>await activeDocument()!==id && await evaluate('!!document.querySelector(".document-body .office-page")'),'show new tab');
  assert.ok((await word()).blocks.every(b=>!b.text?.trim()));
  assert.equal((await titles()).indexOf(name),before.indexOf(name));
  await shot('t004-new');
  await click(title(draft+'.docx')+' ~ .tab-close');
  await until(async()=>await activeDocument()===id,'return to the original file');
  await observe(p);
  assert.deepEqual(await titles(),before);
  assert.equal((await word()).blocks[4].text,expected);
  assert.equal((await status()).cursor,baseline.cursor);
  assert.equal((await status()).dirty,true);
  const edit='button.document-mode[aria-label="编辑"]';
  if(await evaluate('!!document.querySelector('+JSON.stringify(edit)+')'))await click(edit);
  await observe(title(name)+' ~ .tab-dirty:not([hidden])');
  assert.equal(await select(p,p,2,4,true),'草稿');
  await click(title(name)+' ~ .tab-close');
  const dialog='.editor-close-dialog[open]';
  await observe(dialog);await shot('t001-close-dirty');await click(dialog+' '+button('取消'));
  assert.equal(await activeDocument(),id);
  assert.equal((await status()).cursor,baseline.cursor);
  const restored=()=>evaluate('(()=>{const s=getSelection();return s.toString()==="草稿"&&s.focusNode===s.getRangeAt(0).startContainer&&s.focusOffset===s.getRangeAt(0).startOffset})()');
  await until(restored,'cancel restores the backward range');
  const selection=await evaluate('getSelection().toString()');
  await shot('t001-cancel');
  await click(title(name)+' ~ .tab-close');
  await observe(dialog);await context.call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await context.call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!document.querySelector(".editor-close-dialog[open]")'),'escape cancels close');
  await until(restored,'escape restores the backward range');
  await roundtrip(w=>w.blocks[4].text===initial,w=>w.blocks[4].text===expected);
  record('new-draft',name,{before,selection,dirty:baseline.dirty,cursor:baseline.cursor});
  passed('DOCX-T-004 local draft creation keeps the source tab and undo stack');
}

export async function topLayoutOptions(context){
  const {shot,resize,mouseClick,until,evaluate,passed}=context;
  const {scenario,word,record,observe,status,select,press}=localDocxDriver(context);
  const name=eastAsianFixtures[0];
  await resize(1760,980);await scenario(name);
  const original=await word(),before=(await status()).cursor;
  const line='.document-body p[data-paragraph="'+original.blocks[1].id+'"]';
  const lists={};
  for(const [label,expected] of [['段落整理','line'],['中文版式','enclose']]){
    assert.equal(await select(line,line,0,1,true),'记');
    await mouseClick(tab('tools'));
    await clickWordRibbon(context,button(label)+':enabled');
    await observe(settings+'[aria-label="'+label+'"]');
    const control=settings+' select[name=action]';
    await observe(control);
    const state=await evaluate('(()=>{const select=document.querySelector('+JSON.stringify(control)+');return {current:select.value,items:Array.from(select.options,o=>o.text),scope:select.closest("dialog").querySelector("[name=scope]")?.value}})()');
    assert.equal(state.current,expected);
    lists[label]=state;
    await shot('t116-'+expected);
    await press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector("dialog.word-settings[open]")'),'exit '+label);
    await until(()=>evaluate('getSelection().toString()==="记"'),'restore selection for '+label);
  }
  assert.equal((await status()).cursor,before);
  assert.deepEqual((await word()).blocks,original.blocks);
  record('layout-options',name,lists);
  passed('DOCX-T-116 independent paragraph and typography panels preserve selection');
}

const topCommand=(context,label)=>clickWordRibbon(context,button(label)+':enabled');
export async function topDraftPlus(context){
  const {activeDocument,until,shot,passed,evaluate}=context;
  const {click,word,name,p,select,typing,status,observe,idle,record,press,clickGlyph}=await setupWordRibbon(context);
  const id=await activeDocument(),old=(await word()).blocks[4].text;
  await select(p,p,2,2);await typing('未保存');
  const text=old.slice(0,2)+'未保存'+old.slice(2);
  await until(async()=>(await word()).blocks[4].text===text,'original edit');
  const cursor=(await status()).cursor;
  const titles=()=>evaluate('Array.from(document.querySelectorAll(".tab button.title"),n=>n.ariaLabel)');
  const originalTitles=await titles();
  for(const label of ['plus','file','shortcut']){
    if(label==='plus')await click('[data-word-new-draft]');
    else if(label==='shortcut'){await clickGlyph(p,5);await press('n','KeyN',78,process.platform==='darwin'?4:2)}
    else {await click(action('文件'));await click(item('新建…'))}
    await until(async()=>await activeDocument()!==id && await evaluate('!!document.querySelector(".document-body .office-page")'),'new blank tab');
    assert.ok((await word()).blocks.every(b=>!b.text?.trim()));
    assert.equal((await titles()).indexOf(name),originalTitles.indexOf(name));
    await shot('t004-'+label);
    await click('.tab[data-active=true] .tab-close');
    await until(async()=>await activeDocument()===id,'return to original tab');await observe(p);await idle();
    assert.equal((await word()).blocks[4].text,text);
    assert.equal((await status()).cursor,cursor);assert.equal((await status()).dirty,true);
  }
  assert.deepEqual(await titles(),originalTitles);
  await click(tab('home'));await click(action('撤销'));
  await until(async()=>(await word()).blocks[4].text===old,'original undo after file and + and keyboard');
  await click(action('重做'));
  await until(async()=>(await word()).blocks[4].text===text,'original redo after file and + and keyboard');
  record('new-unfiled',name,{cursor,text,originalTitles});passed('DOCX-T-001-004');
}
export async function topSetGallery(context){
  const {click,word,select,p,roundtrip,record,name,exit,idle}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice,evaluate}=context;
  const initial=await word(),before=initial.styleSheet.styles;
  await select(p,p,0,4,true);await click(tab('home'));
  for(const label of ['样式集','版式','排列']){
    assert.equal(await evaluate('document.querySelector('+JSON.stringify(action(label))+').closest(".office-group-slot").dataset.officeGroup'),'inline',label);
  }
  for(const label of ['排列','版式']){
    await topCommand(context,label);await shot(label==='排列'?'t117':'t116');await exit('[role=menu]');
  }
  await topCommand(context,'样式集');await idle();
  assert.equal(await evaluate('document.querySelectorAll(".word-set-grid button").length'),6);
  await shot('t102-gallery');await click('.word-set-grid '+button('通用办公'));
  const style=w=>w.styleSheet.styles.find(s=>s.id==='Heading1')?.runFormat?.fontSize;
  const changed=w=>style(w)===16&&JSON.stringify(w.styleSheet.styles)!==JSON.stringify(before)&&w.blocks[3].runs[0].fontSize===16;
  await until(async()=>changed(await word()),'apply named style set');
  await roundtrip(w=>style(w)===style(initial),changed);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(changed(await word()));assert.equal((await word()).blocks[4].text,initial.blocks[4].text);
  await shot('t102-reopen');record('style-set',name,{before:style(initial),after:style(await word())});
  passed('DOCX-T-102-116-117');
}
export async function topFitWidth(context){
  const {click,word,select,p,roundtrip,record,name,submit,read,exit,typing,press,idle,clickGlyph,observe}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice,valueOf}=context;
  const initial=await word();
  await click(tab('home'));await select(p,p,0,0);
  assert.equal(await read(action('拼音指南'),'disabled'),true);
  await typing('文A');
  await until(async()=>(await word()).blocks[4].text==='文A'+initial.blocks[4].text,'mixed reading sample');
  await select(p,p,1,2,true);
  assert.equal(await read(action('拼音指南'),'disabled'),true);
  await select(p,p,0,2,true);
  await topCommand(context,'拼音指南');
  await shot('t035-mixed');await exit('.form-popover');
  await press('z','KeyZ',90,process.platform==='darwin'?4:2);
  await until(async()=>(await word()).blocks[4].text===initial.blocks[4].text,'restore reading sample');
  await until(async()=>await read(p,'textContent')===initial.blocks[4].text,'paper repainted after undo');
  await idle();await clickGlyph(p,2);
  const target=()=>select(p,p,0,3,true);
  await target();await click(tab('home'));
  await topCommand(context,'中文版式选项');await click(item('调整宽度…')+':enabled');
  await observe(settings+' [name=chars]');
  await valueOf(settings+' [name=chars]','4');await shot('t070-fit');await submit();
  const changed=w=>first(w).fitWidth===4*(first(initial).fontSize||11);
  await until(async()=>changed(await word()),'independent fitText width');
  await roundtrip(w=>!first(w).fitWidth,changed);
  await target();await topCommand(context,'删除线选项');await click(item('着重号'));
  await until(async()=>first(await word()).emphasis==='underDot','emphasis below the text from strike menu');
  await roundtrip(w=>!first(w).emphasis,w=>first(w).emphasis==='underDot');
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(changed(final));assert.equal(first(final).scaling,first(initial).scaling);
  assert.equal(first(final).emphasis,'underDot');
  const edit='button.document-mode[aria-label="编辑"]';
  if(await read(edit,'isConnected'))await click(edit);
  await target();await click(tab('home'));await topCommand(context,'拼音指南');
  await shot('t035');assert.ok(await read('.form-popover input','isConnected'));
  record('fit',name,{before:first(initial),after:first(final)});passed('DOCX-T-035-042-070');
}
export async function topSectionFlow(context){
  const {name,p,word,roundtrip,click,record}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice}=context;
  const flow=w=>w.sections.map(s=>s.pageLayout?.textDirection);
  const before=flow(await word());
  await click(tab('layout'));await topCommand(context,'文字方向');await shot('t164-menu');await click(item('竖排'));
  const changed=w=>flow(w).filter((d,i)=>d!==before[i]&&d==='tbRl').length===1;
  await until(async()=>changed(await word()),'one section uses vertical flow');
  await roundtrip(w=>flow(w).join()===before.join(),changed);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(changed(await word()));await shot('t164-reopen');
  const visual=await context.evaluate('(()=>{const pages=document.querySelectorAll(".document-body .office-page");const lines=[...document.querySelectorAll(".word-vertical-band > p")].slice(0,2).map(n=>n.getBoundingClientRect());return {pages:pages.length,lines:lines.map(p=>[p.left,p.top,p.width,p.height])}})()');
  assert.equal(visual.lines.length,2);assert.ok(visual.lines[0][0]>visual.lines[1][0],JSON.stringify(visual));
  assert.ok(visual.pages<15,JSON.stringify(visual));
  record('section-direction',name,{before,after:flow(await word()),visual});passed('DOCX-T-164');
}
export async function topSeparators(context){
  const {name,p,word,roundtrip,click,record,submit}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice,valueOf}=context;
  const stories=w=>(w.noteSpecialStories??[]).map(s=>[s.noteType,s.kind,s.blocks.map(b=>b.text).join('')]);
  const before=stories(await word());
  await click(tab('reference'));await topCommand(context,'脚注和尾注分隔线');
  await valueOf(settings+' [name=footnotecontinuation-notice]','续接下页');await shot('t217');await submit();
  const changed=w=>stories(w).some(([t,k,v])=>t==='footnote'&&k==='continuation-notice'&&v==='续接下页');
  await until(async()=>changed(await word()),'write footnote continuation notice');
  await roundtrip(w=>!changed(w),changed);await saveDocument();await reopenSavedOffice(name,p);
  const after=stories(await word());assert.ok(changed(await word()));
  assert.deepEqual(after.filter(a=>a[0]==='endnote'),before.filter(a=>a[0]==='endnote'));
  record('note-separators',name,{before,after});passed('DOCX-T-217');
}
export async function topContentsPage(context){
  const {name,p,word,roundtrip,click,record}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice}=context;
  const before=await word();
  await click(tab('layout'));await topCommand(context,'目录页');await click(item('经典目录页'));
  const changed=w=>(w.contentsTables?.length??0)===(before.contentsTables?.length??0)+1;
  await until(async()=>changed(await word()),'insert contents page');await shot('t184');
  await roundtrip(w=>!changed(w),changed);await saveDocument();await reopenSavedOffice(name,p);
  const after=await word();assert.ok(changed(after));assert.ok(after.blocks.some(b=>b.text==='目录'&&b.paragraphFormat?.pageBreakBefore));
  record('contents-page',name,{tables:after.contentsTables});passed('DOCX-T-184');
}
export async function topInkPage(context){
  const {name,p,word,click,record,roundtrip,read,select,typing}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice,evaluate,call,valueOf}=context;
  const count=w=>w.blocks.filter(d=>d.drawingKind==='ink').length;
  const before=count(await word());
  await click(tab('review'));await topCommand(context,'画笔');
  await until(()=>read('.document-body','hasAttribute("data-word-pen")'),'direct drawing active');
  await valueOf(ribbon+'select[aria-label="笔宽"]','4');
  await evaluate('(()=>{const picker=document.querySelector(\'input[aria-label="画笔颜色"]\');picker.value="#8c2345";picker.dispatchEvent(new Event("input",{bubbles:true}))})()');
  const pages=[];
  for(const i of [1,2]){
    const target=i===1?p:p.replace('E0000004','E000000D');
    await evaluate('document.querySelector('+JSON.stringify(target)+').scrollIntoView({block:"center"})');
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
    const xy=await evaluate('(()=>{const node=document.querySelector('+JSON.stringify(target)+'),r=node.getBoundingClientRect();return {x:r.left+120,y:r.top+5,page:node.closest(".office-page").dataset.documentPage}})()');
    pages.push(xy.page);
    record('target-'+i,null,xy);
    const point=async(type,dx,dy)=>call('Input.dispatchMouseEvent',{type,x:xy.x+dx,y:xy.y+dy+25*i,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await point('mousePressed',0,0);await point('mouseMoved',45,10);
    assert.ok(await read('.word-live-ink polyline','getAttribute("points")'));
    await point('mouseMoved',65,-4);await point('mouseReleased',80,3);
    await until(async()=>count(await word())===before+i,'paper stroke '+i);
    await shot('t403-'+i);
    await roundtrip(w=>count(w)===before+i-1,w=>count(w)===before+i);
  }
  assert.equal(new Set(pages).size,2);
  await topCommand(context,'关闭画笔');
  assert.equal(await read('.document-body','hasAttribute("data-word-pen")'),false);
  await select(p,p,0,0);await typing('落笔结束');
  await until(async()=>(await word()).blocks[4].text.startsWith('落笔结束'),'typing after pen');
  await saveDocument();await reopenSavedOffice(name,p);const final=await word();
  assert.equal(count(final),before+2);assert.ok(final.blocks.filter(d=>d.ink).every(d=>d.placement==='floating'));
  assert.ok(final.blocks[4].text.startsWith('落笔结束'));
  for(const d of final.blocks.filter(d=>d.ink)){
    assert.equal(d.anchor.horizontal.relativeFrom,'page');assert.equal(d.anchor.vertical.relativeFrom,'page');
    assert.ok(d.ink.brushes.some(brush=>brush.color==='#8C2345'&&brush.width===4));
  }
  await shot('t403-reopen');record('ink-strokes',name,{before,after:count(final),pages,strokes:final.blocks.filter(d=>d.ink).map(d=>({anchor:d.anchor,brushes:d.ink.brushes}))});passed('DOCX-T-259-403');
}

export async function topQuickPrint(context){
  const {until,shot,passed,valueOf}=context;
  const {click,read,word,status,record,exit,name}=await setupWordRibbon(context);
  const start=(await status()).cursor;
  await click('[data-word-direct-print]');
  const dlg='.word-print-preview[open]';
  await until(async()=>await read(dlg,'ariaLabel')==='打印','separate print surface');
  assert.equal(await read(dlg+' [data-word-print-export-pdf]','offsetWidth'),undefined);
  await valueOf('[data-word-print-scope]','range');await valueOf('[data-word-print-range]','1-2');
  await valueOf('[data-word-print-duplex]','longEdge');
  await shot('t009');await exit(dlg);
  assert.equal((await status()).cursor,start);assert.ok((await word()).blocks.length);
  for(const page of ['developer','tools']){
    await click(tab(page));
    for(const label of ['运行宏','宏安全性','加载项'])assert.equal(await read(action(label),'disabled'),true);
    await shot('t300-'+page);
  }
  await topCommand(context,'本地安全说明');await shot('t300');record('print-cancel',name,{cursor:start});
  passed('DOCX-T-009-300');
}
export async function topCapture(context){
  const {call,evaluate,until,shot,passed,saveDocument,reopenSavedOffice}=context;
  const {click,read,p,word,name,select,press,status,roundtrip,record}=await setupWordRibbon(context);
  const total=w=>w.blocks.flatMap(b=>b.runs??[]).filter(r=>r.image?.drawingKind==='picture'||r.image?.mimeType==='image/png'||r.image?.name==='Screenshot.png').length;
  const before=total(await word()),cursor=(await status()).cursor;
  const open=async()=>{
    await select(p,p,0,0);await click(tab('insert'));await topCommand(context,'截屏');await click(item('截取当前文档区域'));
    await until(()=>read('.document-body','hasAttribute("data-word-clipping")'),'clipping active');
  };
  await open();await press('Escape','Escape',27);
  assert.equal((await status()).cursor,cursor);assert.equal(await read('.document-body','hasAttribute("data-word-clipping")'),false);
  await open();
  const pos=await evaluate('(()=>{const r=document.querySelector('+JSON.stringify(p)+').getBoundingClientRect();return {x:r.left,y:r.top}})()');
  for(const [type,x,y] of [['mousePressed',0,0],['mouseMoved',166,36],['mouseReleased',166,36]]){
    await call('Input.dispatchMouseEvent',{type,x:pos.x+x,y:pos.y+y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    if(type==='mouseMoved')await shot('t131-rect');
  }
  await until(async()=>total(await word())===before+1,'clip inserted on current paper');
  await roundtrip(w=>total(w)===before,w=>total(w)===before+1);await saveDocument();await reopenSavedOffice(name,p);
  assert.equal(total(await word()),before+1);await shot('t131-reopen');record('capture',name,{before,after:total(await word())});passed('DOCX-T-131');
}
export async function topWindows(context){
  const {evaluate,until,shot,passed,call}=context;
  const {name,p,word,status,click,read,record,select,typing,idle,press,cursor:caret}=await setupWordRibbon(context);
  const viewport=async()=>({
    caret:await caret(),size:await evaluate('[innerWidth,innerHeight]'),
    scroll:await read('.document-body','scrollTop'),
    zoom:await read('.word-zoom-controls input[data-zoom]','value'),
  });
  const old=(await word()).blocks[4].text;
  await select(p,p,0,0);await typing('窗口共享');
  await until(async()=>(await word()).blocks[4].text==='窗口共享'+old,'dirty before window');
  const cursor=(await status()).cursor;
  await idle();
  const before=await viewport();
  assert.equal(before.caret?.offset,4);
  await click(tab('view'));
  assert.ok(await read(action('重设位置'),'disabled'));
  await topCommand(context,'全屏显示');
  await until(()=>evaluate('!!document.fullscreenElement'),'full screen on');
  await until(async()=>await read('.document-pane[data-word-full-screen]','dataset.wordFullScreen')==='paper','full screen hides toolbar');
  await shot('t268-full');
  await press('F10','F10',121);
  await until(async()=>await read('.document-pane[data-word-full-screen]','dataset.wordFullScreen')==='ribbon','reveal top commands');
  await shot('t268-toolbar');
  await topCommand(context,'重排窗口');
  await until(()=>evaluate('!!document.querySelector("[data-word-full-overlays] [role=menu]")'),'visible menu inside fullscreen');
  await shot('t268-reveal');
  const fullState=()=>evaluate(`(()=>{
    const root=document.fullscreenElement;
    return {active:document.activeElement?.className,mode:root?.dataset.wordFullScreen,full:!!root,
      dialogs:root?.querySelectorAll('dialog[open]').length,
      menus:root?.querySelectorAll('[data-word-full-overlays] [role=menu]').length,
      overlays:[...root?.querySelectorAll('[data-word-full-overlays] > *')??[]].map(e=>[e.className,e.getAttribute('role')])};
  })()`);
  const fullSteps=[await fullState()];
  await press('Escape','Escape',27);
  await until(async()=> (await fullState()).menus===0,'escape closes the arrange menu before leaving fullscreen');
  fullSteps.push(await fullState());
  assert.equal(fullSteps.at(-1).mode,'ribbon');
  await press('F10','F10',121);
  await until(async()=> (await fullState()).mode==='paper','F10 hides the fullscreen ribbon');
  fullSteps.push(await fullState());
  await press('Escape','Escape',27);
  try {
    await until(()=>evaluate('!document.fullscreenElement'),'escape restores editing');
  } finally {
    fullSteps.push(await fullState());
    record('t268-fullscreen',null,fullSteps);
  }
  await idle();
  assert.equal(await evaluate('!!document.fullscreenElement'),false);
  await until(()=>evaluate('!document.querySelector("[data-word-full-screen]")'),'fullscreen overlay removed');
  await idle();
  const restored=await viewport();
  assert.deepEqual(restored,before);
  assert.equal((await status()).cursor,cursor);
  await shot('t268-restored');
  record('t268-position',null,{before,restored});
  await evaluate('(()=>{const open=window.open.bind(window);window.open=(...args)=>{const child=open(...args);if(args[1]?.startsWith("mokrew-word-"))window.testDocxWindow=child;return child}})()');
  await click(tab('view'));await topCommand(context,'新建窗口');
  const windows=async()=>(await call('Target.getTargets')).targetInfos.filter(t=>t.type==='page'&&t.url==='about:blank');
  await until(async()=>!!(await windows()).length,'native child window');
  await until(async()=>await read(action('重设位置'),'disabled')===false,'position reset enabled');
  const peerText=()=>evaluate('window.testDocxWindow?.document.querySelector('+JSON.stringify(p)+')?.textContent');
  await until(async()=>await peerText()==='窗口共享'+old,'private draft in second window');
  const history=async label=>{
    await evaluate('window.testDocxWindow.document.querySelector('+JSON.stringify(button(label))+').click()');
  };
  await history('撤销');await until(async()=>await peerText()===old&&(await word()).blocks[4].text===old,'shared undo');
  await history('重做');await until(async()=>await peerText()==='窗口共享'+old,'shared redo');
  await topCommand(context,'重排窗口');await shot('t285');await click(item('垂直平铺'));await idle();
  await topCommand(context,'重设位置');await idle();
  const titles=(await windows()).map(w=>w.title);
  await topCommand(context,'关闭文档窗口');await until(async()=>!(await windows()).length,'native child closed');
  await until(async()=>await read(action('重设位置'),'disabled')===true,'reset inactive');
  assert.equal((await status()).cursor,cursor);assert.equal((await word()).blocks[4].text,'窗口共享'+old);
  const saved=(await word()).blocks[4];
  await context.saveDocument();
  await context.reopenSavedOffice(name,p);
  const reopened=(await word()).blocks[4];
  assert.equal(reopened.text,'窗口共享'+old);
  assert.equal(reopened.styleId,saved.styleId);
  assert.equal(await read(p,'textContent'),reopened.text);
  await shot('t286-reopen');
  record('child-window',name,{titles,cursor,sharedUndoRedo:true,reopened});
  passed('DOCX-T-268-285-286-290');
}

export async function topLocalDiagrams(context){
  const {name,p,word,roundtrip,click,record,clickGlyph,read,exit,status}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice,evaluate,valueOf}=context;
  const dialog='.word-diagram-editor[open]',ok=dialog+' button[type=submit]';
  const all=w=>w.blocks.filter(b=>b.diagram&&b.name?.startsWith('Mokrew '));
  const start=(await status()).cursor;
  for(const [label,kind,num] of [['SmartArt','process',138],['流程图','flow',139],['思维导图','mind',140]]){
    await clickGlyph(p,2);await click(tab('insert'));await topCommand(context,label);
    await exit(dialog);
    assert.equal((await status()).cursor,start+num-138);
    await topCommand(context,label);
    await click(dialog+' '+button('添加节点'));await valueOf(dialog+' input[aria-label="节点文字 4"]','复核'+num);
    if(kind==='mind')await click(dialog+' .word-diagram-inputs>div:last-child '+button('降低'));
    if(kind==='flow')await valueOf(dialog+' select[aria-label="形状 4"]','rect');
    await shot('t'+num+'-draft');await click(ok);
    const diagram=w=>all(w).find(b=>b.name==='Mokrew '+kind)?.diagram;
    const changed=w=>diagram(w)?.nodes.some(n=>n.text==='复核'+num)&&diagram(w).cachedDrawing.length>=4;
    await until(async()=>changed(await word()),'insert '+kind);
    await roundtrip(w=>!diagram(w),changed);
    const d=diagram(await word());assert.equal(Object.keys(d.parts).length,5);
    if(kind==='process')assert.ok(d.canAppendNode);
    if(kind==='flow')assert.ok(d.nodes.some(n=>n.geometry==='diamond'));
    await shot('t'+num+'-paper');
  }
  const selectDiagram='.document-body .word-diagram[aria-label*="复核140"]';
  await evaluate('document.querySelector('+JSON.stringify(selectDiagram)+')?.scrollIntoView({block:"center"})');
  await click(selectDiagram);await click(tab('word-diagram'));await topCommand(context,'文本窗格');
  assert.equal(await read(dialog+' input[aria-label="节点文字 4"]','value'),'复核140');
  await valueOf(dialog+' input[aria-label="节点文字 4"]','重开验证');await click(ok);
  const edited=w=>all(w).some(b=>b.diagram.nodes.some(n=>n.text==='重开验证'));
  await until(async()=>edited(await word()),'edit nested node');await roundtrip(w=>!edited(w),edited);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();assert.equal(all(final).length,3);assert.ok(edited(final));
  await shot('t140-reopen');record('charts',name,all(final).map(b=>({type:b.name,parts:b.diagram.parts,nodes:b.diagram.nodes.filter(n=>n.type==='node')})));
  passed('DOCX-T-138-139-140');
}
export async function topFigures(context){
  const {name,p,word,roundtrip,click,record,clickGlyph,fill,submit,read}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice}=context;
  const tables=w=>w.contentsTables??[];
  for(const label of ['图','表']){
    await clickGlyph(p,2);await click(tab('reference'));await topCommand(context,'题注');
    await fill('label',label);await fill('text',label+'条目');await submit();
    await until(async()=>(await word()).blocks.some(b=>b.text?.includes(label+'条目')),'create '+label+' caption');
  }
  for(const label of ['图','表']){
    await clickGlyph(p,2);await click(tab('reference'));await topCommand(context,'插入表目录');
    for(const key of ['right','links','pages'])assert.equal(await read(settings+' [name='+key+']','checked'),true);
    await fill('caption',label);await shot('t224-'+(label==='图'?'figure':'table'));await submit();
    const find=w=>tables(w).find(t=>t.headingOptions?.caption===label);
    await until(async()=>!!find(await word()),'caption category '+label);
    await roundtrip(w=>!find(w),w=>!!find(w));
    const doc=await word();
    const rows=doc.blocks.filter(b=>find(doc).paragraphIds.includes(b.id)).map(b=>b.text).join();
    assert.ok(rows.includes(label+'条目'));assert.ok(!rows.includes((label==='图'?'表':'图')+'条目'));
  }
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.deepEqual(tables(final).map(t=>t.headingOptions.caption).sort(),['图','表']);
  record('figures',name,tables(final));await shot('t224-reopen');passed('DOCX-T-224');
}
export async function topPaint(context){
  const {name,p,word,roundtrip,click,record,select,fill,submit}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice,evaluate}=context;
  await select(p,p,0,4,true);await click(tab('home'));await topCommand(context,'字体设置');
  await click(settings+' '+button('文本效果…'));
  const child=settings+'[aria-label="设置文本效果格式"]';
  for(const [name,value] of Object.entries({fillMode:'gradient',fillEnd:'#1122cc',fillAlpha:25,outlineMode:'gradient',outlineEnd:'#ff0000',
    outlineWidth:18,outlineAlpha:30,glyphShadow:true,glyphGlow:true,glyphDepth:true,glyphReflection:true})){
    if(name==='glyphShadow')await click(child+' [role=tab]:nth-child(2)');
    await evaluate('(()=>{const e=document.querySelector('+JSON.stringify(child+' [name='+name+']')+');if(e.disabled)throw Error(e.name);if(e.type==="checkbox")e.checked=true;else e.value='+JSON.stringify(value)+';e.dispatchEvent(new Event("change",{bubbles:true}))})()');
  }
  await shot('t046-gradient');await click(child+' button[type=submit]');await submit();
  const changed=w=>{const r=first(w);return r.glyphFill?.endColor?.toLowerCase()==='#1122cc'&&r.glyphFill.transparency===25&&
    r.glyphOutline?.endColor?.toLowerCase()==='#ff0000'&&r.glyphOutline.width===18&&r.glyphOutline.transparency===30&&r.glyphGlow&&r.glyphDepth&&r.glyphShadow&&r.glyphReflection};
  await until(async()=>changed(await word()),'gradient opacity and four effects');
  await roundtrip(w=>!first(w).glyphGlow,changed);await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();assert.ok(changed(final));
  const filter=await evaluate('document.querySelector(".document-body [data-word-outline-filter]")?.dataset.wordOutlineFilter');
  assert.match(filter,/-ff0000[0-9a-f]{2}-12-wide-/i);
  const paper=await evaluate('(()=>{const s=document.querySelector(".document-body [data-word-outline-filter]"),f=document.getElementById(s.dataset.wordOutlineFilter);s.scrollIntoView({block:"center"});return [getComputedStyle(s).webkitTextStrokeWidth,f.querySelectorAll("feMorphology").length,f.querySelectorAll("feImage").length]})()');
  assert.deepEqual(paper,['24px',0,2]);await shot('t046-paper');
  record('paint',name,first(final));passed('DOCX-T-046');
}
export async function topStops(context){
  const {name,p,word,roundtrip,click,record,select,exit}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice,valueOf}=context;
  const original=await word(),form='.word-stop-editor';
  const open=async()=>{await select(p,p,1,1);await click(tab('home'));await topCommand(context,'制表位')};
  const set=async position=>{await valueOf(form+' input[aria-label="制表位位置（pt）"]',String(position));await click(form+' '+button('设置'))};
  await open();await set(63);await click(form+' '+button('全部清除'));await exit(form);
  assert.equal((await word()).defaultTabStop,original.defaultTabStop);
  await open();await set(63);await set(122);
  await valueOf(form+' input[aria-label="默认制表位（字符）"]','4');
  await shot('t074-set');await click(form+' [type=submit]');
  const changed=w=>w.defaultTabStop!==original.defaultTabStop&&w.blocks[4].paragraphFormat.tabStops.some(s=>s.position===122);
  await until(async()=>changed(await word()),'two stops and document interval');
  await roundtrip(w=>w.defaultTabStop===original.defaultTabStop,changed);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(changed(await word()));const after=await word();
  record('stops',name,{distance:after.defaultTabStop,stops:after.blocks[4].paragraphFormat.tabStops});passed('DOCX-T-074');
}
export async function topSortKeys(context){
  const {name,p,word,roundtrip,click,record,select,line,typing}=await setupWordRibbon(context);
  const {until,shot,passed,saveDocument,reopenSavedOffice,valueOf,evaluate,waitForForm}=context;
  const values=['2,9,2025-03-01','1,6,2026-01-01','2,9,2024-03-01'];
  for(let i=0;i<3;i++){
    const row=line('E000000'+(i+4));await select(row,row,0,(await word()).blocks[i+4].text.length);
    await typing(values[i]);await until(async()=>(await word()).blocks[i+4].text===values[i],'write sortable row');
  }
  await select(p,line('E0000006'),0,values[2].length,true);await click(tab('home'));await topCommand(context,'排序段落');
  const form='.word-sort-keys';
  await click(form+' summary');
  for(const [label,value] of [['域分隔符','comma'],['主要关键字','1'],['数据类型','number'],['次要关键字','2'],['类型 2','number'],['第三关键字','3'],['类型 3','date']])
    await valueOf(form+' [aria-label="'+label+'"]',value);
  await shot('t073-three');await evaluate('document.querySelector(".word-sort-keys").requestSubmit()');await waitForForm();
  const order=w=>w.blocks.slice(4,7).map(b=>values.indexOf(b.text)).join('');
  await until(async()=>order(await word())==='120','three-key date tie break');
  await roundtrip(w=>order(w)==='012',w=>order(w)==='120');
  await saveDocument();await reopenSavedOffice(name,p);assert.equal(order(await word()),'120');
  record('multi-key',name,{values,order:'120'});passed('DOCX-T-073');
}

export async function topArrange(context){
  const {mouseClick:click,resize,until,shot,saveDocument,reopenSavedOffice,passed}=context;
  const {scenario,observe,word,roundtrip,record,press}=localDocxDriver(context);
  const name=paperFloatingFixtures[0];
  const image=(w,id)=>w.blocks.find(b=>b.type==='image'&&b.drawingId===id);
  const raised=w=>image(w,'3').anchor.relativeHeight>image(w,'4').anchor.relativeHeight;
  await resize(1760,1002);await scenario(name);
  const show=async()=>{
    await click(tab('home'));await topCommand(context,'排列');
    await observe(item('选择窗格'));
  };
  await show();await observe(item('文字环绕')+':disabled');await click(item('选择窗格'));
  const choose=async id=>{
    const row='[data-word-object="'+id+'"] .word-object-name';
    await observe(row);await click(row);
    await observe(tab('picture')+'[aria-selected=true]');
  };
  await choose('5');await show();
  await observe(item('上移一层')+':disabled');await observe(item('下移一层')+':disabled');
  await shot('t117-no-peer');await press('Escape','Escape',27);
  await choose('3');await show();
  await observe(item('上移一层')+':enabled');await shot('t117-float');await click(item('上移一层'));
  await until(async()=>raised(await word()),'raise selected floating picture from Home');
  await roundtrip(w=>!raised(w),raised);
  await choose('4');await show();
  await click(item('文字环绕'));await observe(item('嵌入型'));await click(item('嵌入型'));
  const inline=w=>image(w,'4').placement==='inline';
  await until(async()=>inline(await word()),'wrap from Home');
  await roundtrip(w=>!inline(w),inline);
  await choose('4');await show();
  for(const label of ['上移一层','下移一层','请先将嵌入型改为浮动环绕'])await observe(item(label)+':disabled');
  await shot('t117-inline');await click(item('选择窗格'));
  await saveDocument();await reopenSavedOffice(name,'.document-body .office-page');
  const after=await word();assert.ok(inline(after));
  await shot('t117-reopen');record('arrange',name,{wrap:image(after,'4').placement,height:image(after,'3').anchor.relativeHeight});
  passed('DOCX-T-117 Home arrangement, floating and inline pictures');
}

export async function topTwoWindows(context){
  const {mouseClick:click,resize,until,shot,toggleMax,evaluate,activeDocument,passed}=context;
  const {scenario,observe,record,status,press}=localDocxDriver(context);
  const [north,south]=localCompareFixtures;
  await resize(1670,990);await scenario(north);const first=await activeDocument();
  await toggleMax(false);await scenario(south);const second=await activeDocument();
  const current=(await status()).cursor;
  await evaluate('(()=>{const open=window.open.bind(window);window.open=(...args)=>{const child=open(...args);if(args[1]?.startsWith("mokrew-word-"))window.testDocxWindow=child;return child}})()');
  const geometry=()=>evaluate('[window,window.testDocxWindow].map(w=>[w.screenX,w.screenY,w.outerWidth,w.outerHeight])');
  const before=await evaluate('[window.screenX,window.screenY,window.outerWidth,window.outerHeight]');
  await click(tab('view'));await topCommand(context,'重排窗口');
  await observe(item(north));await click(item(north));await shot('t285-two');
  await press('ArrowDown','ArrowDown',40);
  assert.equal(await evaluate('document.activeElement.ariaLabel'),'水平平铺');
  await click(item('水平平铺')+':focus');
  await until(()=>evaluate('window.testDocxWindow?.document.querySelector(".office-page")?.textContent.includes("North")'),'north in its own window')
    .catch(async e=>{throw new Error(e.message+JSON.stringify(await evaluate('({child:!!window.testDocxWindow,title:window.testDocxWindow?.document.title,body:window.testDocxWindow?.document.body.innerText.slice(0,120),err:document.querySelector("#notice")?.innerText})')))});

  await until(async()=>{const [a,b]=await geometry();return a[1]<b[1]&&a[0]===b[0]},'stacked windows');
  const stacked=await geometry();
  assert.equal(stacked[0][1]+stacked[0][3],stacked[1][1],'minimum window height must not overlap the lower sheet');
  const childLayout = () => evaluate(`(() => {
    const child = window.testDocxWindow, doc = child.document;
    const body = doc.querySelector('.word-paired-body');
    return { height: body.clientHeight, total: body.scrollHeight, overflow: child.getComputedStyle(body).overflowY,
      viewport: child.innerHeight, page: body.querySelector('.office-page')?.getBoundingClientRect().height,
      styles: [...doc.querySelectorAll('link[rel=stylesheet],style[data-document-ui]')].map(n => [n.dataset.documentUi ?? n.href, !!n.sheet]) };
  })()`);
  const layout = await childLayout();
  assert.ok(layout.styles.length && layout.styles.every(([, loaded]) => loaded),
    'the first visible child page must already have all styles');
  assert.ok(layout.styles.some(([name]) => name === 'docx'));
  assert.ok(['auto', 'scroll'].includes(layout.overflow) && layout.height > 0 && layout.total > layout.height,
    'the first visible child page is scrollable');
  await evaluate('window.testDocxWindow.document.querySelector(".word-paired-body").scrollTop=150');
  const readOffset=()=>evaluate('window.testDocxWindow.document.querySelector(".word-paired-body").scrollTop');
  const offset=await readOffset();
  await topCommand(context,'重设位置');
  await until(async()=>JSON.stringify((await geometry())[0])===JSON.stringify(before),'restore original bounds');
  const after=await geometry();const offsetAfter=await readOffset();
  assert.ok(offset>0);assert.equal(offsetAfter,offset);
  await topCommand(context,'关闭文档窗口');
  await until(()=>evaluate('window.testDocxWindow.closed'),'close remote view');
  assert.equal(await activeDocument(),second);assert.equal((await status()).cursor,current);
  await click('.tab button.title[aria-label="'+north+'"]');await until(async()=>await activeDocument()===first,'activate north');
  await click('.tab button.title[aria-label="'+south+'"]');await until(async()=>await activeDocument()===second,'return to south');
  assert.equal((await status()).cursor,current);
  record('two-windows',south,{north,before,stacked,after,layout,offset,offsetAfter,current});passed('DOCX-T-001-285-290 two local documents');
}

export async function topFontEffectsD027(context) {
  const {readFileSync}=await import('node:fs');
  const {createHash}=await import('node:crypto');
  const {strFromU8,unzipSync}=await import('fflate');
  const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
  const {shot,passed,evaluate,until,saveDocument,reopenSavedOffice,project}=context;
  const {name,line,word,select,clickGlyph,status,observe,record,submit,roundtrip,idle}=await setupWordRibbon(context,effectFixtures[0]);
  const click=async selector=>{await observe(selector);await context.mouseClick(selector)};
  const file=join(project,name),original=readFileSync(file);
  const paragraph=line('E0000002');
  const source=await word(),initial=await status();
  const text=source.blocks[2].text;
  const tests=[
    ['allCaps','Record','smallCaps'],['smallCaps','transferred','allCaps'],
    ['strike','gauge','doubleStrike'],['doubleStrike','before','strike'],
    ['superscript','next','subscript'],['subscript','reading','superscript'],['hidden','Review'],
  ];
  const keys=tests.map(([key])=>key);
  const flags=r=>({allCaps:r.capitalization==='uppercase',smallCaps:r.capitalization==='small-caps',
    strike:!!r.strike,doubleStrike:!!r.doubleStrike,superscript:r.verticalAlign==='superscript',
    subscript:r.verticalAlign==='subscript',hidden:!!r.hidden});
  const attrs=w=>w.blocks[2].runs.flatMap(r=>Array.from(r.text,c=>[c,...keys.filter(k=>flags(r)[k])]));
  const initialEffects=attrs(source);
  assert.ok(initialEffects.every(a=>a.length===1));
  const data={id:'UI-T056',name,text,choices:[],history:[],print:[]};
  const log=()=>record('top-font-effects-d027',null,data);
  const measure=(node)=>{
    const c=getComputedStyle(node),r=node.getBoundingClientRect();
    return {text:node.textContent,ink:node.innerText,transform:c.textTransform,caps:c.fontVariantCaps,
      strike:c.textDecorationLine,style:c.textDecorationStyle,align:c.verticalAlign,size:c.fontSize,
      dy:new DOMMatrix(c.transform==='none'?undefined:c.transform).m42,opacity:c.opacity,hidden:node.hidden,
      border:c.borderBottomStyle,display:c.display,width:r.width,height:r.height,top:r.top};
  };

  const checkText=(run,key)=>{
    assert.equal(run.transform,key==='allCaps'?'uppercase':'none');
    assert.equal(run.caps,key==='smallCaps'?'small-caps':'normal');
    assert.equal(run.strike,['strike','doubleStrike'].includes(key)?'line-through':'none');
    assert.equal(run.style,key==='doubleStrike'?'double':'solid');
    if(key==='allCaps')assert.equal(run.ink,run.text.toUpperCase());
  };
  const checkSample=(sample,enabled)=>{
    assert.equal(sample.length,1);
    const [key]=enabled,run=sample[0];
    checkText(run,key);
    assert.equal(run.opacity,key==='hidden'?'0.45':'1');
    assert.equal(Math.sign(run.dy),key==='superscript'?-1:key==='subscript'?1:0);
    assert.ok(run.height>0 && run.width>0);
  };
  const checkPaper=(page,hiddenVisible,editing=false)=>{
    assert.equal(page.text,text);
    for(const [key,token] of tests) {
      const run=page.runs[key];
      assert.equal(run.text,token);
      checkText(run,key);
      assert.equal(run.align,key==='superscript'?'super':key==='subscript'?'sub':'baseline');
      assert.equal(run.height>0 && run.width>0,key!=='hidden'||hiddenVisible);
    }
    const {hidden,allCaps,superscript,subscript}=page.runs;
    assert.equal(hidden.hidden,!hiddenVisible);
    assert.equal(hidden.border,editing?'dotted':'none');
    assert.equal(page.ink.includes('Review'),hiddenVisible);
    assert.ok(parseFloat(superscript.size)<parseFloat(allCaps.size));
    assert.equal(superscript.size,subscript.size);
    assert.ok(superscript.top<subscript.top);
  };
  const choice=async (key,expected)=>{
    const label=settings+' label:has(input[name="'+key+'"])';
    await evaluate('document.querySelector('+JSON.stringify(label)+').scrollIntoView({block:"nearest"})');
    await context.mouseClick(label);
    const state=await evaluate('(()=>{const d=document.querySelector('+JSON.stringify(settings)+');'+
      'const enabled='+JSON.stringify(keys)+'.filter(k=>d.querySelector("[name="+k+"]").checked);'+
      'const sample=[...d.querySelectorAll(".word-font-sample > span")].map('+measure.toString()+');return {enabled,sample}})()');
    data.choices.push({key,...state});log();
    assert.deepEqual(state.enabled,expected);
    checkSample(state.sample,expected);
  };
  const expected=structuredClone(initialEffects);
  const same=(w,rows)=>w.blocks[2].text===text && JSON.stringify(attrs(w))===JSON.stringify(rows);
  await click(tab('home'));
  for(const [key,token,other] of tests) {
    const start=text.indexOf(token);
    assert.ok(start>=0 && start===text.lastIndexOf(token));
    const end=start+token.length;
    await clickGlyph(paragraph,start);
    assert.equal(await select(paragraph,paragraph,start,end,true),token);
    await click(action('字体设置'));
    await observe(settings+' .word-font-sample > span');
    const before=structuredClone(expected);
    if(other)await choice(other,[other]);
    await choice(key,[key]);
    await choice(key,[]);
    await choice(key,[key]);
    await shot('top-056-d027-'+key);
    assert.ok(same(await word(),before));
    await submit();
    for(let i=start;i<end;i++)expected[i].push(key);
    assert.ok(same(await word(),expected),key);
    await roundtrip(w=>same(w,before),w=>same(w,expected));
    data.history.push({key,token,start,end,cursor:(await status()).cursor-initial.cursor});
    log();
  }
  function paperState(selector,tests,probe) {
    const p=document.querySelector(selector);
    if(!p)return;
    const runs=Array.from(p.querySelectorAll('span'));
    const result=Object.fromEntries(tests.map(([key,token])=>{
      const node=runs.find(r=>r.textContent===token);
      return [key,node && probe(node)];
    }));
    return {text:p.textContent,ink:p.innerText,runs:result};
  }
  const measurePaper=selector=>evaluate('('+paperState.toString()+')('+JSON.stringify(selector)+','+JSON.stringify(tests)+','+measure.toString()+')');
  checkPaper(await measurePaper(paragraph),false);
  await click(action('显示格式标记'));
  data.edited=await measurePaper(paragraph);log();
  checkPaper(data.edited,true,true);
  await shot('top-056-d027-paper');
  const preview='.word-print-preview[open]';
  const printed=preview+' .word-print-sheets .word-print-paper p[data-paragraph="'+source.blocks[2].id+'"]';
  const toggle=preview+' input[data-word-print-option=hidden]';
  await click(action('打印预览'));
  await observe(printed);
  await observe(toggle);
  for(const include of [false,true,false]) {
    if(data.print.length)await click(toggle);
    const enabled=await evaluate('document.querySelector('+JSON.stringify(toggle)+').checked');
    assert.equal(enabled,include);
    const sample=await until(async()=>{
      const result=await measurePaper(printed);
      return result && (result.runs.hidden?.width>0)===include && result;
    },'print preview hidden text '+include);
    data.print.push({include,...sample});log();
    checkPaper(sample,include);
    await shot('top-056-d027-print-'+data.print.length);
  }
  await click(preview+' '+button('关闭'));
  await until(()=>evaluate('!document.querySelector(".word-print-preview[open]")'),'print preview closed');
  await idle();
  assert.equal((await status()).cursor,initial.cursor+tests.length);
  assert.deepEqual(readFileSync(file),original);
  await saveDocument();
  await reopenSavedOffice(name,paragraph);
  const final=await word();
  assert.ok(same(final,expected));
  data.reopened=await measurePaper(paragraph);
  checkPaper(data.reopened,false);
  const output=readFileSync(file);
  assert.notDeepEqual(output,original);
  const selected=unzipSync(output),before=unzipSync(original);
  assert.deepEqual(Object.keys(selected).sort(),Object.keys(before).sort());
  const changed=Object.keys(before).filter(k=>!Buffer.from(before[k]).equals(selected[k]));
  assert.deepEqual(changed,['word/document.xml']);
  const xml=strFromU8(selected['word/document.xml']);
  const body=xml.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/gu)?.[2];
  assert.ok(body);
  const content=Array.from(body.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/gu),m=>m[1]).join('');
  assert.equal(content,text);
  data.saved={source:digest(original),result:digest(output),changed,body};
  const elements=body.match(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/gu);
  const properties=['caps','smallCaps','strike','dstrike','vertAlign','vertAlign','vanish'];
  for(const [i,[key,token]] of tests.entries()) {
    const run=elements.find(r=>r.includes('>'+token+'</w:t>'));
    const value=properties[i]==='vertAlign'?' w:val="'+key+'"':'';
    assert.ok(run?.includes('<w:'+properties[i]+value+'/>'),key);
  }
  data.runs=final.blocks[2].runs.map(r=>({text:r.text,...flags(r)}));
  await shot('top-056-d027-reopen');
  record('top-font-effects-d027',name,data);
  passed('UI-T056');
}
