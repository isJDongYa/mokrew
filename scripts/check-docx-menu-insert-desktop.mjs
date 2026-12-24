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
// macOS Insert routes are exercised through the owning window's actual menu.
import assert from 'node:assert/strict';
import {strFromU8} from 'fflate';
import {originXml} from './docx-origin-fixture.mjs';
import {checkFormat} from './check-docx-menu-format-desktop.mjs';
import {legacyExitFixture} from './docx-exit-fixture.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {book,setup} from './check-docx-status-reading-desktop.mjs';
export {book};
const dialog='dialog.word-settings[open]';
const line=p=>'.document-body .office-page p[data-paragraph="'+p.id+'"]';
const byId=(w,p)=>w.blocks.find(row=>row.id===p.id);
const fields=(w,p)=>w.fields.filter(f=>f.paragraphId===p.id).map(f=>[f.instruction.trim(),f.result,f.representation]);
const texts=w=>w.blocks.map(p=>[p.text,p.styleId,p.listMarker?.text]);
const styles=p=>p.runs.map(r=>[r.text,r.fontFamily,r.fontSize,r.bold,r.italic,r.color,r.symbol]);
const quote=JSON.stringify;

export async function checkNativeInsert(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,id=key.slice('nativeInsert'.length);
  const t=await setup(c,book[0],key,id==='History'?legacyExitFixture:id==='Script'?originXml:undefined),{d}=t;
  const select=async(p,start=2,end=start)=>{
    const q=line(p);await d.observe(q);await d.clickGlyph(q,1);
    assert.equal(await d.select(q,q,start,end),p.text.slice(start,end));await t.idle();
    const row=await t.read('selected');assert.equal(row.at,p.id);return row;
  };
  // List editing moves focus between the paper, dialog and ribbon. Resolve
  // each native press against the isolated app's active window.
  if(id==='Lists')return checkFormat(c,t,select,name=>runNativeMenu(c,key,press=>press('格式菜单',name)),id);
  await runNativeMenu(c,key,async(press,rows,send)=>{
    const direct=name=>press('插入菜单',name);
    if(['Font','Paragraph','Script','Stops','Initial','Style','Case','Columns','Borders','Asian','HeadingList','Direction','PaperInk'].includes(id))return checkFormat(c,t,select,name=>press('格式菜单',name),id,send,press,rows);
    if(id==='History')return formExit(c,t,select,direct);
    if(['Bookmark','Link','CellLink'].includes(id))return bookmarks(c,t,select,direct,id);
    if(id==='Date'||id==='Dynamic')return date(c,t,select,direct,id==='Dynamic');
    if(id==='Symbol')return symbol(c,t,select,direct);
    if(id==='Number')return number(c,t,select,direct);
    if(id==='References')return references(c,t,select,press,rows);
    if(id==='Field')return field(c,t,select,direct);
    if(id==='Comment')return comment(c,t,select,direct);
    assert.fail(id);
  });
}

async function date(c,t,select,press,dynamic){
  const {d}=t,p=t.word.blocks[1];
  const state=w=>[texts(w),fields(w,p)];
  const format=dynamic?'MM/dd/yyyy':'yyyy年M月d日';
  await select(p,4);await press('日期和时间…');await d.observe(dialog+' [name=mask]');
  await d.fill('locale',dynamic?'en-US':'zh-CN');await d.fill('mask',format);await d.fill('update',dynamic);
  const preview=await d.text('.word-settings-preview'),date=preview.split(' · ')[0];
  assert.match(date,dynamic?/^\d\d\/\d\d\/\d{4}$/u:/^\d{4}年\d+月\d+日$/u);
  t.log('date',{dynamic,format,preview});await t.shot('preview');
  const changed=await t.step('date',d.submit,state);
  const expected=p.text.slice(0,4)+date+p.text.slice(4);
  assert.equal(byId(changed,p).text,expected);
  assert.deepEqual(fields(changed,p),dynamic?[[String.raw`DATE \@ "${format}"`,date,'simple']]:[]);
  await t.cold('date',state);await t.resume();
  if(dynamic){
    const target=line(p)+' [data-word-field-id]';await t.click(target);
    await t.press('显示域代码','reference');await d.observe(line(p)+' [data-word-field-code]');
    assert.ok((await d.text(line(p))).includes(format));await t.shot('code');
    await t.press('显示域代码','reference');await t.idle();
    assert.equal(await d.text(line(p)),expected);assert.ok(!(await d.status()).dirty);
  }else{
    await select(byId(changed,p),5);
    const typed=await t.step('plain text editing',()=>d.typing('甲'),state);
    assert.equal(byId(typed,p).text,expected.slice(0,5)+'甲'+expected.slice(5));
    assert.deepEqual(fields(typed,p),[]);await t.cold('typed',state);
  }
  c.passed(dynamic?'UI-N066-dynamic':'UI-N066-static');
}

async function symbol(c,t,select,press){
  const {d}=t,[p,body]=t.word.blocks;
  const read=w=>[styles(byId(w,p)),styles(byId(w,body)),texts(w)];
  await select(p,p.text.length);await press('符号…');await d.observe(dialog+' [name=font]');
  await d.fill('font','Arial');await d.fill('subset','greek');await d.fill('common','Ω');
  assert.match(await d.text('.word-settings-preview'),/Ω.*U\+03A9/u);await t.shot('symbol');
  const changed=await t.step('insert symbol',d.submit,read);
  assert.equal(byId(changed,p).text,p.text+'Ω');
  const paint=await c.evaluate(`(async()=>{
    await document.fonts.ready;
    const host=document.querySelector(${quote(line(p))}),r=[...host.querySelectorAll('span')].find(e=>e.textContent==='Ω');
    return r&&{font:getComputedStyle(r).fontFamily,width:r.getBoundingClientRect().width,loaded:document.fonts.check('20px Arial','Ω')};
  })()`);
  t.log('glyph',{paint});assert.match(paint.font,/Arial/u);assert.ok(paint.loaded&&paint.width>0);
  await select(body,4);const entered=await t.step('next paragraph',()=>d.typing('甲'),read);
  const now=byId(entered,body);assert.equal(now.text,body.text.slice(0,4)+'甲'+body.text.slice(4));
  const typed=now.runs.find(r=>r.text.includes('甲'));
  assert.equal(typed.symbol,undefined);assert.equal(typed.fontSize,body.runs[0].fontSize);
  assert.equal(typed.fontFamily,body.runs[0].fontFamily);
  await t.cold('symbol',read);c.passed('UI-N068');
}

async function number(c,t,select,press){
  const {d}=t,p=t.word.blocks[1],next=t.word.blocks[3];
  await select(p,4);await press('编号');await d.observe(dialog+' [name=number]');
  const options=await c.evaluate('(()=>{const s=document.querySelector("dialog[open] [name=kind]");return [s.value,...Array.from(s.options,o=>o.value)]})()');
  const kinds=['plain','upperLetter','lowerLetter','upperRoman','lowerRoman','stem','branch',
    'legal','count','currency','dot','paren','circle','ideograph','default'];
  assert.deepEqual(options,['plain',...kinds]);
  assert.equal(await t.property(dialog+' [name=number]','value'),'');
  const previews=[];
  await d.fill('number','4');
  for(const kind of kinds){
    await d.fill('kind',kind);previews.push(await d.text('.word-settings-preview'));
  }
  t.log('number formats',{options,previews});
  assert.deepEqual(previews,['4','D','d','IV','iv','丁','卯','肆','四','肆元整','⒋','⑷','④','㈣','4']);
  await d.fill('kind','paren');await d.fill('number','21');
  assert.equal(await t.property(dialog+' button[type=submit]','disabled'),true);
  await d.fill('number','4');
  assert.equal(await d.text('.word-settings-preview'),'⑷');await t.shot('preview');
  const after=await t.step('number',d.submit,texts);
  const expected=texts(t.word);expected[1][0]=p.text.slice(0,4)+'⑷'+p.text.slice(4);
  assert.deepEqual(texts(after),expected);
  assert.equal(byId(after,next).listMarker,undefined);
  const current=w=>[texts(w),fields(w,p)];
  assert.deepEqual(fields(after,p),[['= 4 \\* GB2 \\* MERGEFORMAT','⑷','complex']]);
  const {zip}=await t.cold('number',current);
  assert.ok(strFromU8(zip['word/document.xml']).includes('⑷'));c.passed('UI-N070');
}

async function references(c,t,select,press,rows){
  const p=t.word.blocks[0];await select(p,2,5);await press('引用','dismiss');
  const names=rows('引用').filter(r=>r.visible&&r.type!=='separator').map(r=>r.route[2]);
  t.log('references',{names});assert.deepEqual(names,['脚注和尾注…','题注…','交叉引用…','目录…','索引…']);
  assert.equal((await t.read('returned')).selected,'观测站');await t.finish();c.passed('UI-N071');
}

async function comment(c,t,select,press){
  const {d}=t,p=t.word.blocks[0],note='值班交接核对观测站';
  const state=w=>[texts(w),w.comments.map(e=>[e.id,e.text,e.startParagraphId,e.startOffset,e.endParagraphId,e.endOffset])];
  const draft=async cancel=>{
    await select(p,2,5);await press('批注');const editor='.form-popover textarea';
    await d.observe(editor);await t.idle();
    assert.ok(await c.evaluate('document.activeElement===document.querySelector('+quote(editor)+')'));
    await c.valueOf(editor,cancel?'不提交':note);await t.shot(cancel?'cancel':'draft');
  };
  await draft(true);await d.press('Escape','Escape',27);await t.idle();
  assert.deepEqual(state(await d.word()),state(t.word));assert.equal((await d.status()).cursor,0);
  assert.ok(!(await d.status()).dirty);await draft(false);
  const after=await t.step('add comment',()=>t.click('.form-popover button[type=submit]'),state);
  const id=after.comments[0].id;
  assert.deepEqual(state(after)[1],[[id,note,p.id,2,p.id,5]]);
  const visit=async label=>{
    const card='[data-word-comment-locate="'+id+'"]';
    await t.click('[data-word-comment-marker="'+id+'"]');await t.click(card);
    const ranges=await c.evaluate(`Array.from(CSS.highlights.get("word-comment-selected")??[],r=>{
      const range=new Range();range.setStart(r.startContainer,r.startOffset);range.setEnd(r.endContainer,r.endOffset);
      return [r.startContainer.parentElement.closest('[data-paragraph]').dataset.paragraph,range.toString()];
    })`);
    t.log(label,{ranges});assert.deepEqual(ranges,[[p.id,'观测站']]);await t.shot(label);
  };
  await visit('locate');await t.cold('comment',state);await visit('reopened');c.passed('UI-N069');
}

async function field(c,t,select,press){
  const {d}=t,[title,p]=t.word.blocks,code='PAGE \\* ROMAN';
  const state=w=>[texts(w),fields(w,p)];
  await select(p,4);await press('域…');await d.observe(dialog+' [name=category]');
  await d.fill('category','pages');await d.fill('fieldName','PAGE');
  await d.fill('numberFormat','ROMAN');await d.fill('complex',true);
  const preview=await d.text('.word-settings-preview');t.log('format',{preview});
  assert.ok(preview.includes(code)&&preview.endsWith('I'));await t.shot('settings');
  const added=await t.step('page field',d.submit,state);assert.deepEqual(fields(added,p),[[code,'I','complex']]);
  const painted=line(p)+' [data-word-page-field="PAGE"]';
  const visible=async label=>{
    await d.observe(painted);const text=await d.text(painted);
    const page=await c.evaluate('document.querySelector('+quote(painted)+').closest("[data-document-page]").dataset.documentPage');
    t.log(label,{page,text});await t.shot(label);return [page,text];
  };
  assert.deepEqual(await visible('first'),['1','I']);
  await t.press('显示域代码','reference');await d.observe(line(p)+' [data-word-field-code]');
  assert.ok((await d.text(line(p)+' [data-word-field-code]')).includes(code));await t.shot('code');
  await t.press('显示域代码','reference');assert.deepEqual(await visible('result'),['1','I']);
  await select(title,3);
  const paged=await t.step('insert break',()=>t.press('分页符','insert'),state);
  assert.deepEqual(fields(paged,p),[[code,'I','complex']]);
  assert.deepEqual(await visible('second'),['2','II']);
  const field=paged.fields.find(f=>f.paragraphId===p.id);
  await t.press('更新选定域','reference');const list='.form-popover select';await d.observe(list);
  await c.valueOf(list,field.id);assert.equal(await t.property(list,'value'),field.id);
  const refreshed=await t.step('refresh',()=>t.click('.form-popover button[type=submit]'),state);
  assert.deepEqual(fields(refreshed,p),[[code,'II','complex']]);
  await t.cold('updated',state);assert.deepEqual(await visible('reopened'),['2','II']);c.passed('UI-N067');
}

async function bookmarks(c,t,select,press,id){
  const {d}=t,name='Cross',title=t.word.blocks[0],body=t.word.blocks[1];
  const go=()=>c.evaluate('getSelection()?.toString()');
  const popup='.form-popover form ',input=popup+'input[aria-label="书签名"]',ok=popup+'button[type=submit]';
  const read=w=>[texts(w),w.bookmarks.map(m=>[m.name,m.startParagraphId,m.startOffset,m.endParagraphId,m.endOffset])];
  const show=async()=>{await press('书签…');await d.observe(input);await t.idle()};
  const type=async text=>{await c.valueOf(input,text);await t.idle()};
  await select(title,2,5);
  await show();
  await type(name);
  await t.shot('create');
  const added=await t.step('add',()=>t.click(ok+':enabled'),read);
  const mark=read(added)[1].find(b=>b[0]===name);
  assert.deepEqual(mark,[name,title.id,2,title.id,5]);
  if(id==='Bookmark'){
    await select(body,3,7);await show();
    const before=await d.status();
    for(const [value,expected] of [['cROSS',/同名/u],['1invalid',/开头/u],['A B',/开头/u]]){
      await type(value);
      assert.equal(await t.property(ok,'disabled'),true);
      const reason=await d.text(popup+'[role=alert]');
      assert.match(reason,expected);
      await t.shot('rejected-'+value.replace(' ','-'));
      assert.equal((await d.status()).cursor,before.cursor);
      t.log('rejected',{value,reason});
    }
    const list=popup+'select.word-bookmark-list';
    await d.observe(list);
    const names=await c.evaluate('Array.from(document.querySelector('+quote(list)+').options,o=>o.value)');
    assert.ok(names.includes(name));
    await c.valueOf(list,name);await t.click(popup+'button[aria-label="定位"]');
    await c.until(async()=>(await go())==='观测站','selected bookmark text');
    const row=await t.read('located');assert.equal(row.at,title.id);
    await t.shot('located');await t.cold('mark',read);await t.resume();
    await select(body,3,7);await show();await c.valueOf(list,name);await t.click(popup+'button[aria-label="定位"]');
    await c.until(async()=>(await go())==='观测站','reopened bookmark text');await t.shot('reopened');
    return c.passed('UI-N078');
  }
  const cellMode=id==='CellLink';
  const rows=w=>w.blocks.filter(b=>b.type==='table').flatMap(b=>b.rows);
  const cells=w=>rows(w).flatMap(row=>row.cells).flatMap(cell=>cell.blocks);
  const targetRow=rows(added).find(row=>row.cells.some(cell=>cell.blocks.some(p=>p.text==='NB-008')));
  const source=cellMode?targetRow.cells.flatMap(cell=>cell.blocks).find(p=>p.text==='浮标'):body;
  assert.ok(source);
  const start=cellMode?0:2,end=cellMode?2:5,result=source.text.slice(start,end);
  const contents=w=>[...read(w),cells(w).map(p=>[p.id,p.text]),(cellMode?cells(w):w.blocks)
    .find(p=>p.id===source.id).runs.map(r=>[r.text,r.href])];
  const modal='dialog.word-link-dialog[open] ',display=modal+'input[aria-label="要显示的文字"]';
  const open=async()=>{
    await select(source,start,end);
    if(cellMode){
      const pos=await c.evaluate('(()=>{const b=getSelection().getRangeAt(0).getBoundingClientRect();return{x:b.x+b.width/2,y:b.y+b.height/2}})()');
      for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1,...pos});
      const menu='.overlay-layer [role=menu] [role^=menuitem]';
      await d.observe(menu);await t.idle();await t.shot('cell-menu');
      const choices=await c.evaluate('Array.from(document.querySelectorAll('+quote(menu)+'),b=>[b.ariaLabel,b.textContent,b.disabled])');
      t.log('menu',{choices});
      assert.ok(choices.some(([a,b,disabled])=>!disabled&&(a==='超链接'||b.startsWith('超链接'))),JSON.stringify(choices));
      await t.click(menu+'[aria-label="超链接"]');
    }else await press('超链接…');
    await d.observe(display);assert.equal(await t.property(display,'value'),result);
  };
  await open();
  await t.click(modal+'button[aria-label="本文档中的位置"]');
  const options=modal+'select';
  await d.observe(options);
  const index=await c.evaluate('Array.from(document.querySelector('+quote(options)+').options).find(o=>o.text==="Cross")?.value');
  assert.ok(index);await c.valueOf(options,index);await t.shot('link');
  const changed=await t.step('linked',()=>t.click(modal+'button[type=submit]:enabled'),contents);
  assert.deepEqual(contents(changed).slice(0,-1),contents(added).slice(0,-1));
  assert.deepEqual(contents(changed).at(-1).filter(([,link])=>link),[[result,'#Cross']]);
  const row=rows(changed).find(row=>row.cells.some(cell=>cell.blocks.some(p=>p.id===source.id)));
  if(cellMode) {
    assert.ok(row.cells.some(cell=>cell.blocks.some(p=>p.text==='21.91')));
    assert.equal(cells(changed).filter(p=>p.text==='浮标'&&p.runs.some(r=>r.href==='#Cross')).length,1);
  }
  if(!cellMode){
    await open();
    await c.valueOf(display,'discarded');await t.click(modal+'button[aria-label="取消"]');
    assert.deepEqual(contents(await d.word()),contents(changed));assert.equal((await d.status()).cursor,2);
    await t.shot('cancel');
  }
  const {zip}=await t.cold('link',contents);
  const xml=strFromU8(zip['word/document.xml']);assert.match(xml,/<w:hyperlink [^>]*w:anchor="Cross"/u);
  const anchor=line(source)+' a[data-word-bookmark-ref=Cross]';
  await d.observe(anchor);assert.equal(await d.text(anchor),result);
  await c.evaluate('document.querySelector('+quote(anchor)+').scrollIntoView({block:"center"})');
  await t.idle();await t.shot('source');await t.click(anchor);
  await c.until(async()=>(await go())==='观测站','link destination');
  t.log('jump',{result,selection:await go()});await t.shot('jump');
  return c.passed(cellMode?'UI-B014':'UI-N079');
}

async function formExit(c,t,select,press){
  const {d}=t,field=t.word.fields[0],local=t.word.blocks[7];
  const values=w=>w.fields.slice(0,6).map(f=>f.result);
  const state=w=>[values(w),...w.blocks.slice(5,8).map(p=>p.runs.map(r=>[r.text,r.href,r.linkTip,r.linkHistory]))];
  assert.ok(field.legacyForm.calcOnExit);
  assert.deepEqual(values(t.word),['3','13','3','held','locked','Entry']);
  const input='.form-popover form ',text=input+'input[aria-label="填写内容"]';
  await t.press('填写表单域','reference');
  await d.observe(input+'select[aria-label="表单域"]');
  await c.valueOf(input+'select[aria-label="表单域"]',field.id);
  await d.observe(text);await c.valueOf(text,'12');await t.shot('draft');
  assert.deepEqual(values(await d.word()),values(t.word));
  const changed=await t.step('answer',()=>t.click(input+'button[type=submit]:enabled'),state);
  assert.deepEqual(values(changed),['12','22','12','56','locked','Entry']);
  await t.shot('exit');
  const modal='dialog.word-link-dialog[open] ',show=modal+'input[aria-label="要显示的文字"]',tip=modal+'input[aria-label="屏幕提示"]',
    history=modal+'input[type=checkbox]';
  await select(local,1,4);await press('超链接…');await d.observe(show);
  assert.equal(await t.property(show,'value'),'Internal');assert.equal(await t.property(history,'checked'),false);
  await t.click(modal+'button[aria-label="屏幕提示…"]');assert.equal(await t.property(tip,'value'),'View field');
  await c.valueOf(show,'Revised');await c.valueOf(tip,'Now checked');await t.click(history);
  await t.shot('link-dialog');
  const after=await t.step('update',()=>t.click(modal+'button[type=submit]:enabled'),state);
  assert.deepEqual(state(after).at(-1),[['Revised','#Reading','Now checked',true]]);
  assert.deepEqual(state(after).slice(0,-1),state(changed).slice(0,-1));
  const {w,zip}=await t.cold('form-edit',state);
  const src=strFromU8(zip['word/document.xml']);
  assert.match(src,/w:anchor="Reading"[^>]*w:history="1"/u);
  for(const [i,target] of ['Go to entry','Open register','Now checked'].entries()){
    const href=line(w.blocks[i+5])+' a';await d.observe(href);
    assert.equal(await t.property(href,'title'),target);
  }
  await t.click(line(w.blocks[5])+' a');
  await c.until(()=>c.evaluate('getSelection().toString()==="12"'),'field result link targets updated bookmark');
  await t.shot('local-target');t.log('jump',{selected:'12'});
  c.passed('WM-34');
}
