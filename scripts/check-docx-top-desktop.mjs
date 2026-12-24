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
import {readFileSync,existsSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {localDocxDriver,localWordFixtures,paperReviewNavigationFixtures,paperTableHandleFixtures} from './check-docx-visual-desktop.mjs';
export {localWordFixtures,paperReviewNavigationFixtures,paperTableHandleFixtures};

export const topFindFixtures=['docx-50-cedar-well-find-replace.docx'];
export const topSizeFixtures=['docx-16-character-formatting.docx'];
export const topImageFixtures=[localWordFixtures[0],'docx-23-valve-marker-pictures.docx'];
const ribbon='.document-ribbon:not([hidden])';
const action=name=>ribbon+' button[aria-label="'+name+'"]';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const button=name=>'button[aria-label="'+name+'"]';
export { setup as setupWordRibbon };
async function setup(context, name=localWordFixtures[0]) {
  const driver=localDocxDriver(context);
  const {resize,evaluate,mouseClick,until,call}=context;
  await resize(1760,980);
  await driver.scenario(name);
  const p=driver.line('E0000004');
  await driver.clickGlyph(p,2);
  const read=(selector,expression)=>evaluate('document.querySelector('+JSON.stringify(selector)+')?.'+expression);
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async selector=>{await driver.observe(selector);await mouseClick(selector);await idle()};
  const exit=async selector=>{
    await driver.press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector('+JSON.stringify(selector)+')'),'dismiss '+selector);
  };
  const type=async (selector,text)=>{
    await click(selector); await call('Input.insertText',{text}); await idle();
  };
  return {...driver,read,click,idle,exit,type,name,p};
}

export async function checkDocxTopLinks(context) {
  const {saveDocument,reopenSavedOffice,passed,shot,until}=context;
  const {name,p,word,click,read,exit,status,roundtrip,select,type,record,clickGlyph}=await setup(context);
  const base=(await word()).blocks[4];
  const first=(await status()).cursor;
  const form='dialog.word-link-dialog[open]';
  const addr=form+' input[aria-label="网址"]', display=form+' input[aria-label="要显示的文字"]';
  const ok=form+' button[type=submit]';
  const open=async()=>{await click(tab('insert'));await click(action('链接')+':enabled')};
  const href='https://example.org/reference';
  await open();
  assert.equal(await read(ok,'disabled'),true);
  await type(addr,href);
  assert.equal(await read(display,'value'),href);
  await click(form+' '+button('本文档中的位置'));
  assert.equal(await read(ok,'disabled'),true);
  assert.ok((await read(form+' select','textContent')).includes('设备交接'));
  await shot('top-146-places');
  await click(form+' '+button('电子邮件地址'));
  assert.equal(await read(ok,'disabled'),true);
  await type(form+' input[type=email]','qa@example.org');
  await type(form+' input[aria-label="主题"]','手册');
  assert.match(await read(display,'value'),/^mailto:qa@example.org\?subject=/);
  await shot('top-147-email');
  await exit(form);
  assert.equal((await status()).cursor,first);
  await clickGlyph(p,2);
  await open();
  await type(display,'跳转');
  await type(addr,href);
  await click(form+' '+button('屏幕提示…'));
  await type(form+' input[aria-label="屏幕提示"]','查阅原文');
  await shot('top-144-insert');
  await click(ok+':enabled');
  const inserted=w=>w.blocks[4].text===base.text.slice(0,2)+'跳转'+base.text.slice(2)&&w.blocks[4].runs.some(r=>r.text==='跳转'&&r.href===href&&r.linkTip==='查阅原文');
  await until(async()=>inserted(await word()),'insert link at caret with tooltip');
  await roundtrip(w=>w.blocks[4].text===base.text,inserted);
  const other=(await word()).blocks[5], q='.document-body p[data-paragraph="'+other.id+'"]';
  const selected=await select(q,q,2,9,true);
  await open();
  assert.equal(await read(display,'value'),selected);
  await type(addr,href);
  await shot('top-145-selection');
  await click(ok+':enabled');
  const wrapped=w=>w.blocks[5].runs.filter(r=>r.href===href).map(r=>r.text).join('')===selected;
  await until(async()=>wrapped(await word()),'link the original mixed selection');
  await roundtrip(w=>!wrapped(w),wrapped);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(inserted(final)&&wrapped(final));
  assert.equal(final.blocks[5].text,other.text);
  const styles=p=>p.runs.flatMap(r=>[...r.text].map(()=>[r.bold,r.italic,r.fontSize,r.fontFamily,r.color,r.eastAsiaFont,r.asciiFont,r.complexScriptFont,r.complexScriptFontSize,r.kerning,r.characterSpacing]));
  assert.deepEqual(styles(final.blocks[5]),styles(other));
  await shot('top-links-reopen');
  await click('button.document-mode[aria-label="编辑"]');
  await context.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  await clickGlyph(p+' .office-word-link',1);
  await until(()=>context.evaluate('getSelection()?.anchorNode?.parentElement?.closest("a")?.classList.contains("office-word-link")'),'caret inside existing link');
  await open();
  assert.equal(await read(form,'ariaLabel'),'编辑超链接');
  assert.equal(await read(addr,'value'),href);
  assert.equal(await read(display,'value'),'跳转');
  await shot('top-link-edit');
  await click(form+' '+button('删除链接'));
  const removed=w=>w.blocks[4].text===final.blocks[4].text && !w.blocks[4].runs.some(r=>r.href||r.linkTip);
  await until(async()=>removed(await word()),'remove hyperlink without affecting display text');
  await roundtrip(inserted,removed);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(removed(await word())&&wrapped(await word()));
  record('top-links',name,{href,selected,inserted:final.blocks[4].text,linked:final.blocks[5].runs.filter(r=>r.href===href)});
  passed('DOCX-T-144-145 roundtrip, T-146-147 target lists and cancellation');
}

export async function checkDocxTopPanels(context) {
  const {passed,shot,until,saveDocument,reopenSavedOffice}=context;
  const {p,name,click,clickGlyph,exit,read,type,status,word,roundtrip,submit,fill,record}=await setup(context);
  const before=(await status()).cursor;
  await click(tab('home'));
  await click(action('查找'));
  const find='dialog.word-advanced-find[open]';
  const query=find+' [aria-label="查找内容"]';
  assert.equal(await read(find,'ariaLabel'),'查找和替换');
  assert.equal(await read(find+' '+button('下一处匹配'),'disabled'),true);
  assert.equal(await read(find+' '+button('上一处匹配'),'disabled'),true);
  await type(query,'设备交接');
  await click(find+' summary');
  assert.equal(await read(find+' [aria-label="区分全半角"]','checked'),true);
  assert.equal(await read(find+' [aria-label="全字匹配"]','disabled'),true);
  for (const label of ['词首','词尾']) assert.equal(await read(find+' [aria-label="'+label+'"]','disabled'),true);
  for (const label of ['区分大小写','忽略空格','使用通配符','忽略标点']) {
    assert.equal(await read(find+' [aria-label="'+label+'"]','checked'),false);
  }
  assert.equal(await read(find+' [aria-label="查找方向"]','value'),'all');
  assert.equal(await read(find+' [aria-label="查找范围"]','value'),'main');
  const total=await read(find+' [data-word-find-count]','dataset.wordFindCount');
  assert.equal(total,'7');
  await shot('top-108-advanced');
  await click(find+' [aria-label="使用通配符"]');
  for (const label of ['区分大小写','区分全半角','全字匹配','词首','词尾']) {
    const field=find+' [aria-label="'+label+'"]';
    assert.equal(await read(field,'disabled'),true);
    assert.equal(await read(field,'checked'),false);
  }
  assert.equal(await read(find+' [data-word-find-count]','dataset.wordFindCount'),'7');
  await click(find+' '+button('下一处匹配'));
  await shot('top-110-zh-wildcard');
  await click(find+' [aria-label="使用通配符"]');
  assert.equal(await read(find+' [aria-label="区分全半角"]','checked'),false);
  await click(find+' [aria-label="区分全半角"]');
  await click(find+' '+button('替换'));
  assert.equal(await read(query,'value'),'设备交接');
  await exit(find);
  const search='.office-command-search';
  await click(action('查找命令'));
  assert.ok(await context.evaluate('document.activeElement.matches(".office-command-search input")'));
  await context.call('Input.insertText',{text:'表格属性'});
  assert.equal(await read(search+' input','value'),'表格属性');
  assert.equal((await status()).cursor,before);
  await until(async()=>await read(search+' '+button('表格属性'),'disabled')===true,'table requires a cell');
  assert.match(await read(search,'innerText'),/单元格/);
  await shot('top-018-disabled');
  await exit(search);
  await click(action('查找命令'));
  await context.call('Input.insertText',{text:'段落设置'});
  const command=search+' '+button('段落设置');
  await until(async()=>await read(command,'innerText'),'paragraph search result');
  assert.match(await read(command,'innerText'),/开始.*段落/s);
  await click(command);
  assert.equal(await read('dialog.word-settings[open]','ariaLabel'),'段落设置');
  await exit('dialog.word-settings');
  assert.equal((await status()).cursor,before);
  await click(action('查找替换选项'));
  await shot('top-109-find-menu');
  await click('[role=menuitem][aria-label="替换"]');
  assert.equal(await read(query,'value'),'设备交接');
  assert.equal(await read(find+' details','open'),true);
  assert.equal(await read(find+' .word-settings-tabs '+button('替换'),'ariaPressed'),'true');
  await exit(find);
  await click(tab('view'));
  const zoom='dialog.word-zoom-dialog[open]';
  await click(action('显示比例')+':enabled');
  await click(zoom+' '+button('200%'));
  await shot('top-279-zoom');
  await exit(zoom);
  const scale='.word-status-tools input[data-zoom]';
  await click(action('100%'));
  assert.equal(await read(scale,'value'),'100%');
  await click(action('页宽'));
  const wide=await read(scale,'value');
  assert.notEqual(wide,'100%');
  await shot('top-281-width');
  await click(action('100%'));
  await clickGlyph(p,3);
  await click(tab('reference'));
  assert.equal((await status()).cursor,before);
  await click(action('题注')+':enabled');
  const dialog='dialog.word-settings[open]';
  assert.equal(await read(dialog+' [name=placement]','disabled'),true);
  await fill('text','本地测试');
  await shot('top-222-caption');
  await submit();
  const target=w=>w.blocks[5].styleId==='Caption' && w.blocks[5].text.includes('本地测试') && w.fields.some(f=>/^SEQ 图/.test(f.instruction));
  await until(async()=>target(await word()),'caption after body paragraph');
  await roundtrip(w=>!target(w),target);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(target(await word()));
  await shot('top-caption-reopen');
  record('top-dialogs',name,{total,wide,caption:(await word()).blocks[5].text});
  passed('DOCX-T-108-109-110-222-279-280-281');
}

export async function checkDocxTopCount(context) {
  const {shot,evaluate,passed,until,saveDocument,reopenSavedOffice,project}=context;
  const {click,status,exit,select,p,name,record,clickGlyph,word,read,history,typing,idle}=await setup(context);
  const before=(await status()).cursor;
  const form='dialog.word-count-panel[open]';
  const values=()=>evaluate('Array.from(document.querySelectorAll("[data-word-count]"),el=>Number(el.textContent.replace(/,/g,"")))');
  const bar=()=>evaluate('document.querySelector(".word-count-status").textContent');
  await click(tab('review'));
  const initial=await bar();
  await click(action('字数统计'));
  const columns=await evaluate('Array.from(document.querySelectorAll("dialog.word-count-panel[open] dt"),el=>el.textContent)');
  assert.deepEqual(columns,['页数','字数','字符数（不计空格）','字符数（计空格）','段落数','非中文单词','中文字符']);
  assert.equal(await read(form+' strong','textContent'),'全文');
  assert.equal(await read(form+' label','textContent'),'包括文本框、脚注和尾注');
  const full=await values();
  await shot('top-236-count-all');
  const toggle=form+' input[type=checkbox]';
  assert.equal(await read(toggle,'checked'),true);
  await click(toggle);
  assert.equal(await read(toggle,'checked'),false);
  const body=await values();
  await shot('top-237-count-body');
  const toggles=[{value:body[1],bar:await bar()}];
  await click(toggle);
  assert.deepEqual(await values(),full);
  toggles.push({value:full[1],bar:await bar()});
  assert.equal(await bar(),initial);
  await click(toggle);
  assert.deepEqual(await values(),body);
  toggles.push({value:body[1],bar:await bar()});
  assert.deepEqual(toggles,[1074,1082,1074].map(value=>({value,bar:initial})));
  await click(toggle);
  await exit(form);
  await select(p,p,0,4,true);
  await click(action('字数统计'));
  assert.equal(await read(form+' strong','textContent'),'选区');
  const excerpt=await values();
  await shot('top-236-count-selection');
  await click(toggle);
  assert.deepEqual(await values(),excerpt);
  await exit(form);
  assert.equal(await bar(),'字数 4/1079');
  await select(p,p,0,50);
  await click(action('字数统计'));
  const paragraph=await values();
  await exit(form);
  const ranges=[];
  const second='.document-body p[data-paragraph="word:para:E0000005"]';
  const end=(await word()).blocks[5].text.length;
  for(const [last,offset,expected] of [[p,16,[1,14,14,16,0,0,14]],[second,end,[1,93,93,97,2,0,93]]]){
    for(const backward of [true,false]){
      await select(p,last,0,offset,backward);
      const statusText=await bar();
      assert.equal(statusText,'字数 '+expected[1]+'/1079');
      await click(action('字数统计'));
      const actual=await values();
      assert.deepEqual(actual,expected);
      if(backward)await shot('top-238-handbook-'+expected[1]);
      await exit(form);
      assert.equal(await bar(),statusText);
      assert.equal(await evaluate('getSelection().direction'),backward?'backward':'forward');
      ranges.push({backward,statusText,actual});
    }
  }
  await clickGlyph(p,2);
  await until(()=>evaluate('document.querySelector(".word-count-status").textContent==='+JSON.stringify(initial)),'restore handbook denominator');
  assert.deepEqual(paragraph,[1,48,48,50,1,0,48]);
  assert.deepEqual(full,[6,1082,1203,1258,75,30,1052]);
  assert.deepEqual(body,[6,1074,1155,1202,74,22,1052]);
  assert.deepEqual(excerpt,[1,4,4,4,0,0,4]);
  assert.equal(initial,'正文词数 1079');
  assert.equal((await status()).cursor,before);

  const copy=join(project,name), originalBytes=readFileSync(copy);
  const original=(await word()).blocks[4].text;
  const edited=original.slice(0,2)+'验收'+original.slice(2);
  const checks=[];
  const inspect=async (stage,changed)=>{
    const text=changed?edited:original;
    await until(async()=>(await word()).blocks[4].text===text,'word count source '+stage);
    const cursor=(await status()).cursor;
    if(stage!=='reopened')assert.equal(cursor,before+Number(changed));
    const count=changed?1081:1079;
    const expected=values=>values.map((value,index)=>value+(changed&&[1,2,3,6].includes(index)?2:0));
    await until(async()=>await bar()==='正文词数 '+count,'word count status '+stage);
    const statusText=await bar();
    await click(action('字数统计'));
    assert.equal(await read(form+' strong','textContent'),'全文');
    assert.equal(await read(toggle,'checked'),true);
    const all=await values();
    await shot('top-236-'+stage+'-all');
    assert.deepEqual(all,expected(full));
    await click(toggle);
    assert.equal(await read(toggle,'checked'),false);
    const main=await values();
    await shot('top-236-'+stage+'-body');
    assert.deepEqual(main,expected(body));
    await click(form+' button.primary-button');
    assert.equal(await bar(),statusText);
    const selected=await select(p,p,2,4,true);
    assert.equal(selected,text.slice(2,4));
    await click(action('字数统计'));
    assert.equal(await read(form+' strong','textContent'),'选区');
    const part=await values();
    assert.deepEqual(part,[1,2,2,2,0,0,2]);
    await exit(form);
    const partialStatus=await bar();
    assert.equal(partialStatus,'字数 2/'+count);
    await clickGlyph(p,9);
    await until(async()=>await bar()===statusText,'clear selection '+stage);
    assert.equal((await status()).cursor,cursor);
    checks.push({stage,text,cursor,statusText,all,main,selected,part,partialStatus});
  };
  await typing('验收');
  await inspect('edited',true);
  await history('撤销');
  await inspect('undo',false);
  await history('重做');
  await inspect('redo',true);
  assert.ok(readFileSync(copy).equals(originalBytes));
  await saveDocument();
  assert.ok(!readFileSync(copy).equals(originalBytes));
  await inspect('saved',true);
  await reopenSavedOffice(name,p);
  await click('button.document-mode[aria-label="编辑"]');
  await idle();
  await clickGlyph(p,2);
  await click(tab('review'));
  await inspect('reopened',true);
  record('top-count',name,{initial,columns,full,body,excerpt,paragraph,ranges,checks,toggles});
  passed('DOCX-T-236-237 seven statistics, selection, status, edit, undo, redo, save and reopen');
}

export async function checkDocxTopCountSelection(context) {
  const {shot,evaluate,passed}=context;
  const {click,status,exit,select,line,clickGlyph,word,name,record}=await setup(context,topSizeFixtures[0]);
  const original=await word();
  const before=(await status()).cursor;
  const form='dialog.word-count-panel[open]';
  const bar=()=>evaluate('document.querySelector(".word-count-status").textContent');
  const cases=[];
  await click(tab('review'));
  const inspect=async(label,expected)=>{
    const denominator=expected[1]===91 ? '91' : expected[1]+'/91';
    const current=await bar();
    assert.equal(current.slice(current.lastIndexOf(' ')+1),denominator,label+' status bar');
    await click(action('字数统计'));
    const values=await evaluate('Array.from(document.querySelectorAll("[data-word-count]"),el=>Number(el.textContent.replace(/,/g,"")))');
    assert.deepEqual(values,expected,label+' dialog');
    await shot('top-238-'+label);
    await exit(form);
    assert.equal(await bar(),current,label+' closing the dialog keeps the original selection');
    assert.equal((await status()).cursor,before);
    cases.push({label,current,values});
  };
  const station=line('E0000001'),body=line('E0000002'),time=line('E000000A');
  await inspect('english',[1,91,541,614,20,91,0]);
  assert.equal(await select(station,station,0,14,true),'Station 17 • E');
  await inspect('backward',[1,4,11,14,0,4,0]);
  assert.equal(await evaluate('getSelection().direction'),'backward');
  assert.equal(await select(station,station,0,31),original.blocks[1].text);
  await inspect('bullet',[1,5,27,31,1,5,0]);
  const span=await select(station,body,0,62);
  assert.equal(span.replace(/[\r\n]/g,''),original.blocks[1].text+original.blocks[2].text.slice(0,62));
  await inspect('two-paragraphs',[1,15,80,93,1,15,0]);
  assert.equal(await select(time,time,0,5),'18:15');
  await inspect('time',[1,1,5,5,1,1,0]);
  await clickGlyph(body,2);
  await inspect('collapsed',[1,91,541,614,20,91,0]);
  assert.deepEqual((await word()).blocks,original.blocks);
  record('top-count-selection',name,{cases});
  passed('DOCX-T-236-238 Counts for standalone bullet, time in table, 14 and 93 characters, reset');
}

export const topCountLanguages=['docx-04-multilingual-formatting.docx'];
export async function checkDocxTopCountMultilingual(context) {
  const {evaluate,shot,passed}=context;
  const {click,exit,select,line,word,name,status,record,clickGlyph}=await setup(context,topCountLanguages[0]);
  const source=await word();
  const before=(await status()).cursor;
  const form='dialog.word-count-panel[open]';
  const bar=()=>evaluate('document.querySelector(".word-count-status").textContent');
  const cases=[];
  await click(tab('review'));
  for (const [index,expected] of [[0,[3,237,450,522,28,48,189]],[4,[1,24,43,49,1,4,20]],[6,[1,3,18,20,1,3,0]]]) {
    if(index){
      const p=line('E000000'+index);
      const text=source.blocks[index].text;
      await select(p,p,0,text.length,true);
      // Selection.toString() is layout-dependent and omits inline tab stops.
      // Compare the complete DOM range to the AST, including both tabs.
      assert.equal(await evaluate('getSelection().getRangeAt(0).toString()'),text);
    }
    const current=await bar();
    assert.equal(current,index?'字数 '+expected[1]+'/237':'正文词数 237');
    await click(action('字数统计'));
    const values=await evaluate('Array.from(document.querySelectorAll("[data-word-count]"),el=>Number(el.textContent.replace(/,/g,"")))');
    assert.deepEqual(values,expected);
    await shot('top-238-multilingual-'+index);
    await exit(form);
    assert.equal(await bar(),current);
    if(index)assert.equal(await evaluate('getSelection().direction'),'backward');
    cases.push({index,current,values});
  }
  await clickGlyph(line('E0000004'),2);
  assert.equal(await bar(),'正文词数 237');
  assert.equal((await status()).cursor,before);
  assert.deepEqual((await word()).blocks,source.blocks);
  record('top-count-languages',name,{cases});
  passed('DOCX-T-236-238 multilingual selection, decomposed accent, tabs and list labels');
}

export const countRevisionFixtures=['docx-25-relief-valve-review.docx'];
export async function checkDocxTopCountRevision(context) {
  const {shot,evaluate,passed}=context;
  const {click,status,exit,select,clickGlyph,word,name,record,p}=await setup(context,countRevisionFixtures[0]);
  const before=(await status()).cursor, original=await word(), paragraph=original.blocks[4];
  const runs=paragraph.runs;
  const insertion=runs.find(r=>r.revision?.type==='insert').text;
  assert.equal(insertion,'Midday window 11:45');
  assert.ok(runs.some(r=>r.revision?.type==='delete' && r.text==='Dawn window 06:10'));
  const bar=()=>evaluate('document.querySelector(".word-count-status").textContent');
  const cases=[];
  await click(tab('review'));
  const inspect=async(label,expected,expectedBar)=>{
    const current=await bar();
    await click(action('字数统计'));
    const values=await evaluate('Array.from(document.querySelectorAll("[data-word-count]"),el=>Number(el.textContent.replace(/,/g,"")))');
    await shot('top-238-revision-'+label);
    assert.deepEqual({current,values},{current:expectedBar,values:expected},label+' revision statistics');
    await exit('dialog.word-count-panel[open]');
    assert.equal(await bar(),current);
    assert.equal((await status()).cursor,before);
    cases.push({label,current,values});
  };
  const full=[2,204,1152,1334,27,204,0];
  await inspect('all',full,'正文词数 207');
  assert.equal(await select(p,p,0,paragraph.text.length,true),paragraph.text);
  await inspect('both',[1,12,64,75,1,12,0],'字数 12/207');
  assert.equal(await evaluate('getSelection().direction'),'backward');
  const start=paragraph.text.indexOf(insertion);
  assert.equal(await select(p,p,start,start+insertion.length),insertion);
  await inspect('insert',[1,3,17,19,0,3,0],'字数 3/207');
  await clickGlyph(p,2);
  await inspect('reset',full,'正文词数 207');
  const after=await word();
  assert.deepEqual(after.revisions,original.revisions);
  assert.deepEqual(after.blocks,original.blocks);
  record('top-count-revision',name,{cases});
  passed('DOCX-T-238 final text only, deleted paragraph mark, insertion, reverse selection, restored totals and untouched revisions');
}

export async function checkDocxTopStyles(context) {
  const {shot,evaluate,passed,saveDocument,reopenSavedOffice,until}=context;
  const {click,status,word,clickGlyph,roundtrip,name,p,record,read,select}=await setup(context);
  const before=(await status()).cursor;
  const initial=await word();
  const pane='.word-style-pane:not([hidden])';
  const show=()=>click(action('样式窗格'));
  await click(tab('home'));
  const geometry=()=>evaluate('(()=>{const b=document.querySelector(".document-body").getBoundingClientRect();const p=document.querySelector(".word-style-pane:not([hidden])")?.getBoundingClientRect();return {width:b.width,right:b.right,pane:p?.left}})()');
  const closed=await geometry();
  const selected=await select(p,p,1,9,true);
  const checkRange=async()=>{
    assert.equal(await evaluate('getSelection().toString()'),selected);
    assert.equal(await evaluate('getSelection().direction'),'backward');
  };
  await show();
  const open=await geometry();
  await checkRange();
  assert.ok(open.width<closed.width && open.right<=open.pane+1,JSON.stringify({closed,open}));
  for(const label of ['新建样式','清除格式','显示','显示预览']){
    assert.ok(await read(pane+' [aria-label="'+label+'"]','getClientRects().length'),label);
  }
  const current=()=>read(pane+' [aria-pressed=true]','dataset.wordPaneStyle');
  assert.equal(await current(),'Normal');
  assert.equal(await read(pane+' [aria-label="显示预览"]','checked'),true);
  await click(pane+' [aria-label="显示预览"]');
  assert.equal(await read(pane+' .word-style-options','hasAttribute("data-preview")'),false);
  await click(pane+' [aria-label="显示预览"]');
  await shot('top-103-styles');
  await show();
  assert.equal(await evaluate('!!document.querySelector("'+pane+'")'),false);
  assert.equal((await geometry()).width,closed.width);
  await checkRange();
  await show();
  const next='.document-body p[data-paragraph="'+initial.blocks[5].id+'"]';
  await clickGlyph(next,4);
  assert.equal((await status()).cursor,before);
  await click(pane+' [data-word-pane-style="Heading1"]');
  const changed=w=>w.blocks[5].styleId==='Heading1' && w.blocks[4].styleId===initial.blocks[4].styleId;
  await until(async()=>changed(await word()),'right style pane follows the new target');
  await until(async()=>await current()==='Heading1','style pane shows selected heading');
  await shot('top-103-applied');
  await roundtrip(w=>w.blocks[5].styleId===initial.blocks[5].styleId,changed);
  await click(pane+' '+button('关闭样式窗格'));
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(changed(await word()));
  await shot('top-103-reopen');
  record('top-styles',name,{closed,open,selected,source:initial.blocks[5].text,style:'Heading1'});
  passed('DOCX-T-103 style pane toggle, preview, retarget, undo redo and reopen');
}

export async function checkDocxTopFont(context) {
  const {shot,passed,saveDocument,reopenSavedOffice,until}=context;
  const {click,status,word,roundtrip,select,name,p,record,read,exit,fill,submit}=await setup(context);
  const before=(await status()).cursor;
  const initial=await word();
  const modal='dialog.word-settings[open]';
  const readKey=k=>read(modal+' [name="'+k+'"]','value');
  const panel = () => context.evaluate('('+ (() => {
    const dialog=document.querySelector('dialog.word-settings[open]');
    const sample=dialog.querySelector('.word-font-sample');
    const footer=dialog.querySelector('.word-settings-footer');
    return { title:dialog.ariaLabel, tabs:[...dialog.querySelectorAll('[role=tab]')].filter(t=>t.offsetWidth).map(t=>t.ariaLabel),
      focus:dialog.contains(document.activeElement), active:document.activeElement.ariaLabel,
      locked:footer.querySelector('button[aria-label^=默认]')?.disabled,
      confirm:!footer.querySelector('button[type=submit]').disabled,
      text:sample.textContent, faces:[...sample.querySelectorAll('[data-word-font-role]')].map(e=>({
        role:e.dataset.wordFontRole, family:e.dataset.wordDeclaredFont, text:e.textContent, css:getComputedStyle(e).fontFamily
      })) };
  }).toString()+')()');
  await click(tab('home'));
  await click(action('字体设置'));
  const opened=await panel();
  assert.equal(opened.title,'字体设置');
  assert.deepEqual(opened.tabs,['字体','字符间距']);
  assert.ok(opened.focus && opened.locked && opened.confirm);
  assert.deepEqual(await context.evaluate('(()=>{const el=document.activeElement;return [el.name,el.selectionStart,el.selectionEnd]})()'),
    ['eastAsiaFont',0,'Arial Unicode MS'.length]);
  assert.ok(opened.faces.some(f=>f.role==='eastAsia' && f.family==='Arial Unicode MS'),JSON.stringify(opened));
  await shot('top-052-open');
  const keys=['eastAsiaFont','face','fontSize','asciiFont','complexScriptFont','complexFace','complexScriptFontSize'];
  const first=await Promise.all(keys.map(readKey));
  assert.deepEqual(first,['Arial Unicode MS','bold','11','Arial',initial.blocks[4].runs[0].complexScriptFont,'normal','11']);
  await fill('eastAsiaFont','Mokrew Missing Face Probe');
  const warning=await read(modal+' .word-font-availability','textContent');
  assert.match(warning,/Mokrew Missing Face Probe/);
  assert.equal(await read(modal+' button[type=submit]','disabled'),false);
  await shot('top-057-font-missing');
  await click(modal+' [aria-label="字符间距"]');
  await click(modal+' [aria-label="字体"]');
  assert.equal(await readKey('eastAsiaFont'),'Mokrew Missing Face Probe');
  await exit(modal);
  assert.equal((await status()).cursor,before);
  await context.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  assert.equal(await select(p,p,0,10,true),initial.blocks[4].text.slice(0,10));
  await until(()=>context.evaluate('document.querySelector(".document-ribbon [aria-label=加粗]")?.ariaPressed==="mixed"'),'mixed weight on original selection');
  await click(action('字体设置'));
  assert.equal(await readKey('face'),'');
  assert.equal(await readKey('complexFace'),'normal');
  await fill('complexFace','italic');
  await fill('complexScriptFontSize','16');
  await fill('asciiFont','Georgia');
  const mixedPreview=await panel();
  assert.equal(mixedPreview.text,initial.blocks[4].text.slice(0,10).trim());
  assert.ok(mixedPreview.faces.some(f=>f.role==='ascii' && f.family==='Georgia'));
  assert.ok(mixedPreview.faces.some(f=>f.role==='eastAsia' && f.family==='Arial Unicode MS'));
  assert.deepEqual((await word()).blocks,initial.blocks,'preview does not mutate the AST');
  await shot('top-053-font-selection');
  await submit();
  const changed=w=>w.blocks[4].runs.slice(0,2).every(r=>r.complexItalic && r.complexScriptFontSize===16 && r.fontSize===11 && r.asciiFont==='Georgia');
  await until(async()=>changed(await word()),'apply complex script settings independently');
  await roundtrip(w=>!changed(w),changed);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(changed(final));
  const style=p=>p.runs.flatMap(r=>Array.from(r.text,()=>[r.eastAsiaFont,r.fontSize,r.bold,r.italic]));
  assert.deepEqual(style(final.blocks[4]),style(initial.blocks[4]));
  assert.equal(final.blocks[4].runs.at(-1).asciiFont,'Arial');
  await shot('top-054-font-reopened');
  record('top-font',name,{keys,first,warning,opened,mixedPreview,selected:initial.blocks[4].text.slice(0,10),after:final.blocks[4].runs.slice(0,2)});
  passed('DOCX-T-052-053-054-057 mixed fonts, missing face, complex script sizes');
}

export async function checkDocxTopSplit(context) {
  const {shot,passed,until,evaluate,saveDocument,reopenSavedOffice}=context;
  const {name,p,select,status,word,click,roundtrip,record}=await setup(context);
  const initial=await word();
  const q='.document-body p[data-paragraph="'+initial.blocks[5].id+'"]';
  const mark=(w,i=4)=>w.blocks[i].runs[0];
  const menu=name=>'[role=menuitem][aria-label="'+name+'"]';
  const actions=[];
  async function apply(index,main,option,expected,was,shotId) {
    const line=index===4?p:q;
    await select(line,line,0,2,true);
    const cursor=(await status()).cursor;
    await click(action(main)+':enabled');
    if(option) {
      assert.equal((await status()).cursor,cursor);
      if(shotId)await shot(shotId);
      await click(option);
    }
    const ok=w=>expected(mark(w,index));
    await until(async()=>(await status()).cursor===cursor+1&&ok(await word()),'one edit '+main);
    assert.equal(await evaluate('!!document.querySelector(".word-font-palette,[role=menuitem]")'),false);
    await roundtrip(w=>was(mark(w,index)),ok);
    actions.push({main,option,index,cursor});
  }
  await click(tab('home'));
  const double=r=>r.underlineStyle==='double',clear=r=>!r.underlineStyle||r.underlineStyle==='none';
  await apply(4,'下划线样式','[role=menuitemradio][aria-label="双线"]',double,clear,'top-040-underlines');
  await apply(4,'下划线',null,clear,double);
  await apply(4,'下划线',null,double,clear);
  const sup=r=>r.verticalAlign==='superscript'&&r.fontSize===11;
  const sub=r=>r.verticalAlign==='subscript'&&r.fontSize===11;
  const base=r=>!r.verticalAlign||r.verticalAlign==='baseline';
  await apply(4,'上标',null,sup,base);
  await apply(4,'上下标选项',menu('下标'),sub,sup,'top-044-script');
  assert.equal(await evaluate('document.querySelector(".word-command-split [aria-label=上下标选项]").previousElementSibling.ariaLabel'),'下标');
  await apply(4,'下标',null,base,sub);
  await apply(4,'下标',null,sub,base);
  const red=r=>/c00000/i.test(r.color);
  const green=r=>r.highlightName==='green'||/00ff00/i.test(r.highlight);
  await apply(4,'字体颜色选项','.word-font-palette [aria-label="#C00000"]',red,r=>!red(r),'top-050-palette');
  await apply(5,'字体颜色',null,red,r=>!red(r));
  await apply(4,'文字高亮选项',menu('绿色'),green,r=>!green(r),'top-048-highlight');
  await apply(5,'文字高亮',null,green,r=>!green(r));
  await apply(5,'文字高亮选项',menu('无高亮'),r=>!green(r),green);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(red(mark(final))&&green(mark(final))&&double(mark(final))&&sub(mark(final)));
  assert.ok(red(mark(final,5))&&!green(mark(final,5)));
  assert.equal(final.blocks[4].text,initial.blocks[4].text);
  assert.equal(final.blocks[5].text,initial.blocks[5].text);
  await shot('top-039-050-reopen');
  record('top-split',name,{actions,runs:[mark(final),mark(final,5)]});
  passed('DOCX-T-039-040-043-044-047-048-049-050 separate arrow and main operations');
}

export async function checkDocxTopBullets(context) {
  const {shot,passed,until,saveDocument,reopenSavedOffice}=context;
  const {name,p,select,status,word,click,roundtrip,record,exit}=await setup(context);
  const initial=await word();
  const end='.document-body p[data-paragraph="'+initial.blocks[6].id+'"]';
  const group=w=>w.blocks.slice(4,7);
  const is=kind=>w=>group(w).every(block=>block.listType===kind);
  const plain=w=>group(w).every(block=>!['number','bullet'].includes(block.listType));
  await click(tab('home'));
  const open=async name=>{
    await select(p,end,0,4,true);
    await click(action(name));
  };
  const menu='.word-numbering-menu';
  const cursor=(await status()).cursor;
  await open('项目符号选项');
  await shot('top-061-bullets');
  await exit(menu);
  assert.equal((await status()).cursor,cursor);
  await open('项目符号选项');
  await click(menu+' '+button('方形项目符号'));
  await until(async()=>is('bullet')(await word()),'three paragraphs in one list');
  await roundtrip(plain,is('bullet'));
  await open('项目符号');
  await until(async()=>plain(await word()),'toggle off three bullets');
  await roundtrip(is('bullet'),plain);
  await open('编号');
  await until(async()=>is('number')(await word()),'create a continuous numbered list');
  await roundtrip(plain,is('number'));
  await open('编号选项');
  await shot('top-063-numbers');
  const before=(await status()).cursor;
  await click(menu+' '+button('中文编号'));
  await until(async()=>(await status()).cursor===before+1,'one list numbering change');
  const changed=await word();
  const id=changed.blocks[4].numberingId;
  assert.ok(id&&group(changed).every(b=>b.numberingId===id));
  await roundtrip(w=>w.blocks[4].numberingId!==id,w=>w.blocks[4].numberingId===id);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(group(final).every(b=>b.numberingId===id));
  assert.deepEqual(final.blocks.slice(3,8).map(b=>b.text),initial.blocks.slice(3,8).map(b=>b.text));
  await shot('top-060-063-reopen');
  record('top-lists',name,{id,paragraphs:group(final).map(b=>({id:b.id,marker:b.listMarker,level:b.numberingLevel}))});
  passed('DOCX-T-060-063 independent lists with reverse selections and roundtrip');
}

export async function checkDocxTopMargins(context) {
  const {evaluate,passed,shot,until,saveDocument,reopenSavedOffice,call}=context;
  const {name,p,word,click,press,roundtrip,record,select,clickGlyph,observe,status}=await setup(context);
  const input=i=>'.word-centimeters input[aria-label="'+'上下左右'[i]+'（厘米）"]';
  const margins=w=>['top','bottom','left','right'].map(key=>Number((w.sections[0].pageLayout.margins[key]*2.54/72).toFixed(2)));
  const start=await word();
  const values=margins(start);
  assert.deepEqual(values,[1.98,1.73,2.16,2.16]);
  await click(tab('layout'));
  assert.equal((await select(p,p,0,14,true)).length,14);
  for(let i=0;i<4;i++)await observe(input(i)+':disabled');
  await shot('top-160-selection');
  await clickGlyph(p,2);
  for(let i=0;i<4;i++)await observe(input(i)+':enabled');
  const checks=[];
  const match=expected=>w=>margins(w).every((v,i)=>v===expected[i]);
  const apply=async(i,value)=>{
    const before=margins(await word());
    const cursor=(await status()).cursor;
    const after=before.slice();
    after[i]=value??Number((before[i]+.1).toFixed(2));
    await click(input(i));
    if(value===undefined) await press('ArrowUp','ArrowUp',38);
    else {
      await evaluate('document.querySelector('+JSON.stringify(input(i))+').select()');
      await call('Input.insertText',{text:value.toFixed(2)});
      await press('Enter','Enter',13);
    }
    await until(async()=>match(after)(await word()),'single margin '+i+' to '+after[i]);
    assert.equal((await status()).cursor,cursor+1);
    await roundtrip(match(before),match(after));
    checks.push({i,before,after});
  };
  for(let i=0;i<4;i++) await apply(i);
  await apply(0,2.10);await apply(0);
  await apply(1,2.00);await apply(2,2.50);
  await apply(3,2.32);
  await shot('top-156-159-changed');
  const expected=[2.2,2,2.5,2.32];
  await saveDocument();
  await reopenSavedOffice(name,p);
  const final=await word();
  assert.deepEqual(margins(final),expected);
  assert.equal(final.blocks[4].text,start.blocks[4].text);
  await click('button.document-mode[aria-label="编辑"]');
  await click(tab('layout'));
  for(let i=0;i<4;i++)assert.equal(await evaluate('document.querySelector('+JSON.stringify(input(i))+').valueAsNumber'),expected[i]);
  await shot('top-156-159-reopen');
  record('top-margins',name,{values,checks,expected});
  passed('DOCX-T-156-160 four independent 0.10 cm steps, precise input, locked selection and roundtrip');
}

export async function checkDocxTopBorders(context) {
  const {passed,shot,evaluate,until,saveDocument,reopenSavedOffice}=context;
  const {name,p,word,click,fill,submit,record,read,roundtrip,status,exit}=await setup(context);
  const form='dialog.word-settings[aria-label="边框和底纹"]';
  const child='dialog.word-settings[aria-label="选项…"]';
  const preview=form+' .word-border-preview';
  const border=w=>w.sections[0].pageLayout.pageBorders;
  const blank=w=>!border(w);
  const before=(await status()).cursor;
  const start=await word();
  assert.ok(blank(start));
  const open=async()=>{
    await click(tab('layout'));
    await click(action('页面边框')+':enabled');
    assert.equal(await read(form+' [role=tab][aria-selected=true]','textContent'),'页面边框');
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".word-settings-tabs [role=tab]"),b=>b.textContent)'),['边框','页面边框','底纹']);
  };
  const field=(key,parent=form)=>parent+' [name="'+key+'"]';
  const options=()=>click(form+' '+button('选项…'));
  const spaces=()=>Promise.all(['top','left','bottom','right'].map(side=>read(field('gap'+side,child),'valueAsNumber')));
  await open();
  assert.equal(await read(field('bmode'),'value'),'none');
  assert.equal(await read(field('bwidth'),'value'),'0.5');
  assert.equal(await read(field('scope'),'value'),'all');
  await shot('top-171-page-borders');
  await options();
  assert.deepEqual(await spaces(),[1,4,1,4]);
  await fill('offset','page');
  assert.deepEqual(await spaces(),[24,24,24,24]);
  await shot('top-173-border-options');
  await exit(child);
  await options();
  assert.deepEqual(await spaces(),[1,4,1,4]);
  await exit(child);
  await fill('bmode','box');
  await exit(form);
  assert.equal((await status()).cursor,before);
  await open();
  await fill('bmode','box');
  await click(preview+' [data-side=top]');
  assert.equal(await read(field('bmode'),'value'),'custom');
  for(const side of ['left','bottom','right']){
    const key=preview+' [data-side='+side+']';
    await click(key);assert.equal(await read(key,'ariaPressed'),'false');
    await click(key);assert.equal(await read(key,'ariaPressed'),'true');
  }
  await fill('bcolor','#316689');
  await fill('bwidth','1.5');
  await fill('bstyle','double');
  await fill('scope','firstPage');
  await options();
  await fill('offset','page');
  await click(child+' button[type=submit]');
  await until(()=>evaluate('document.querySelectorAll("dialog.word-settings").length===1'),'return to parent draft');
  assert.equal((await status()).cursor,before);
  await shot('top-172-border-custom');
  await submit();
  const changed=w=>{
    const b=border(w),e=b?.edges;
    return b?.display==='firstPage'&&b.offsetFrom==='page'&&!e.top&&['left','bottom','right'].every(s=>
      e[s]?.size===1.5&&e[s]?.space===24&&e[s]?.color==='316689'&&e[s]?.style==='double');
  };
  assert.ok(changed(await word()),JSON.stringify(border(await word())));
  await roundtrip(blank,changed);
  await open();
  assert.equal(await read(field('bmode'),'value'),'custom');
  await fill('bmode','none');
  await submit();
  await roundtrip(changed,blank);
  await context.mouseClick(action('撤销'));
  await until(async()=>changed(await word()),'restore one page border');
  await saveDocument();
  await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(changed(final));
  assert.equal(start.blocks[4].text,final.blocks[4].text);
  const frames=await evaluate('Array.from(document.querySelectorAll(".document-body .office-page .word-page-border"),el=>[el.closest("[data-document-page]").dataset.documentPage,getComputedStyle(el).borderLeftColor])');
  assert.deepEqual(frames,[['1','rgb(49, 102, 137)']]);
  await shot('top-171-reopen');
  record('top-borders',name,{settings:border(final),frames});
  passed('DOCX-T-171-173 Default page tab, draft options, custom edges, clear and reopen');
}

export async function checkDocxTopPresets(context) {
  const {passed,shot,until,evaluate,saveDocument,reopenSavedOffice}=context;
  const {name,p,word,click,roundtrip,record,read,exit,status}=await setup(context);
  const cm=w=>['top','bottom','left','right'].map(s=>Number((w.sections[0].pageLayout.margins[s]*2.54/72).toFixed(2)));
  const eq=a=>w=>cm(w).every((v,i)=>v===a[i]);
  await click(tab('layout'));
  const initial=await word();
  const values=[];
  const open=()=>click(action('页边距预设'));
  const before=(await status()).cursor;
  await open();
  await shot('top-155-margin-menu');
  await click('[role=menuitem][aria-label="自定义页边距"]');
  assert.equal(await read('dialog.word-settings [role=tab][aria-selected=true]','textContent'),'页边距');
  await exit('dialog.word-settings');
  assert.equal((await status()).cursor,before);
  for(const [label,y,x] of [['普通',2.54,3.18],['窄',1.27,1.27],['适中',2.54,1.91],['宽',2.54,5.08]]){
    const prev=cm(await word()),next=[y,y,x,x];
    await open();
    await click('[role=menuitemradio][aria-label^="'+label+' "]');
    await until(async()=>eq(next)(await word()),'four margins '+label);
    await roundtrip(eq(prev),eq(next));
    const quick=await evaluate('Array.from(document.querySelectorAll(".word-centimeters input"),n=>n.valueAsNumber)');
    assert.deepEqual(quick,next);
    values.push({label,quick});
  }
  await shot('top-155-wide');
  await saveDocument();
  await reopenSavedOffice(name,p);
  const final=await word();
  assert.deepEqual(cm(final),[2.54,2.54,5.08,5.08]);
  assert.equal(initial.blocks[4].text,final.blocks[4].text);
  await shot('top-155-reopen');
  record('top-presets',name,{values});
  passed('DOCX-T-155 four observed presets, custom dialog, undo/redo and reopen');
}

export async function checkDocxTopNotes(context) {
  const {passed,shot,until,evaluate,saveDocument,reopenSavedOffice}=context;
  const {name,p,click,clickGlyph,select,record,roundtrip,status,word,read,fill,exit,submit,typing}=await setup(context);
  const source=await word();
  const form='dialog.word-settings[aria-label="脚注和尾注"]';
  const sourceCursor=(await status()).cursor;
  const open=async()=>{
    await clickGlyph(p,3);await click(tab('reference'));
    await click(action('脚注和尾注'));
  };
  await open();
  const apply=form+' button[type=submit]:not([data-word-insert])';
  const insert=form+' button[data-word-insert]';
  assert.equal(await read(apply,'disabled'),true);
  assert.equal(await read(insert,'disabled'),false);
  assert.equal(await read(form+' [name=footnoteScope]','value'),'all');
  await fill('footnoteMark','※');
  assert.equal(await read(form+' [name=footnoteStart]','disabled'),true);
  assert.equal(await read(form+' [name=footnoteFormat]','disabled'),true);
  assert.equal(await read(apply,'disabled'),true);
  await shot('top-218-custom');
  await exit(form);
  assert.equal((await status()).cursor,sourceCursor);
  await open();
  await fill('footnoteStart','4');
  await shot('top-218-rules');
  await submit();
  const rule=w=>w.sections[0].noteNumbering?.footnote?.start===4 && w.footnotes.length===source.footnotes.length;
  await roundtrip(w=>!rule(w),rule);
  const checks=[];
  for(const [kind,label,text,n] of [['footnote','插入脚注','脚注验证',2],['endnote','插入尾注','尾注验证',4]]){
    const collection=kind+'s';
    const original=await word();
    const added=w=>w[collection].find(entry=>!original[collection].some(n=>n.id===entry.id));
    await clickGlyph(p,n);await select(p,p,n,n);
    await click(tab('reference'));await click(action(label));
    await until(async()=>!!added(await word()),'create '+kind);
    const id=added(await word()).id;
    const key=kind+':'+id;
    const input='[data-word-note-key="'+key+'"] [data-word-paper-text]';
    const active=()=>evaluate('getSelection()?.anchorNode?.parentElement?.closest("[data-word-note-key]")?.dataset.wordNoteKey||getSelection()?.anchorNode?.dataset?.wordNoteKey');
    await until(async()=>await active()===key,'insert moves focus to '+key);
    await shot('top-'+kind+'-entry');
    await typing(text);
    const changed=w=>added(w)?.text?.includes(text);
    await until(async()=>changed(await word()),'edit newly inserted note');
    await roundtrip(w=>!!added(w)&&!changed(w),changed);
    const back='[data-word-note-back="'+key+'"]';
    await evaluate('document.querySelector('+JSON.stringify(input)+').scrollIntoView({block:"center"})');
    await click(back);
    assert.equal(await evaluate('document.activeElement.dataset.wordNoteRef'),key);
    checks.push({kind,id,text});
  }
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  for(const {id,kind,text} of checks)assert.ok(final[kind+'s'].some(n=>n.id===id&&n.text.includes(text)));
  assert.equal(final.blocks[4].text,source.blocks[4].text);
  await shot('top-notes-reopen');
  record('top-notes',name,{checks});
  passed('DOCX-T-211-214-218-220 insert blank notes, direct input, back reference and independent rules');
}

export const agentOriginals=['docx-16-character-formatting.docx'];
export const agentCopyName='agent-copy-character-formatting.docx';
export async function checkDocxTopAgent(context) {
  const {host,workspace,activeDocument,passed,until,saveDocument,reopenSavedOffice,shot}=context;
  const {name,p,click,select,history,scenario,record}=await setup(context,agentOriginals[0]);
  assert.deepEqual(readFileSync(join(context.project,name)),readFileSync(join(context.project,agentCopyName)));
  const invoke=async (name,input)=>{
    let response=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input});
    if(response.detailResource)response=JSON.parse(host.runtime.resources.bytes(response.detailResource).toString());
    assert.equal(response.ok,true,response.text);
    return JSON.parse(response.text);
  };
  const paragraphId='word:para:E0000004';
  const read=async()=>{
    const id=await activeDocument();
    const result=await invoke('document_read',{id,word:{scope:'paragraph',id:paragraphId}});
    assert.equal(result.content.kind,'docx.ast-selection');
    assert.equal(result.source.revision,result.document.revision);
    const {text,runs}=result.content.word;
    assert.ok(text.startsWith('START  alpha'));
    return {revision:result.source.revision,cursor:result.document.cursor,text,
      groups:runs.map(r=>[r.text,!!r.bold,!!r.italic,r.fontSize,r.asciiFont,r.eastAsiaFont,r.color])};
  };
  const base=await read();
  await click(tab('home'));
  await select(p,p,0,5,true);
  await click(action('加粗'));
  await until(async()=>(await read()).cursor===base.cursor+1,'human format AST');
  const human=await read();
  assert.deepEqual(human.groups[0].slice(0,3),['START',false,false]);
  await shot('top-417-human');
  await history('撤销');
  await until(async()=>(await read()).cursor===base.cursor,'restore original for agent');
  assert.deepEqual((await read()).groups,base.groups);
  await history('重做');
  await until(async()=>(await read()).cursor===human.cursor,'redo human edit');
  await saveDocument();await reopenSavedOffice(name,p);
  const humanSaved=await read();
  assert.deepEqual(humanSaved.groups,human.groups);
  const humanId=await activeDocument();
  await context.toggleMax(false);
  await scenario(agentCopyName);
  assert.notEqual(await activeDocument(),humanId);
  const reset=await read();
  assert.deepEqual(reset.groups,base.groups);
  assert.equal(reset.cursor,base.cursor);
  await invoke('document_edit',{id:await activeDocument(),revision:reset.revision,
    command:{kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:5,format:{bold:false}}});
  await until(async()=>(await read()).cursor===human.cursor,'agent format AST');
  const agent=await read();
  assert.equal(agent.text,human.text);
  assert.deepEqual(agent.groups,human.groups);
  await shot('top-417-agent');
  await history('撤销');
  await until(async()=>(await read()).cursor===base.cursor,'undo agent change');
  assert.deepEqual((await read()).groups,base.groups);
  await history('重做');
  await until(async()=>(await read()).cursor===human.cursor,'redo agent change');
  assert.deepEqual((await read()).groups,human.groups);
  await saveDocument();await reopenSavedOffice(agentCopyName,p);
  const final=await read();
  assert.deepEqual(final.groups,human.groups);
  assert.equal(final.text,base.text);
  await shot('top-417-reopen');
  record('top-human-agent',name,{paragraphId,agentCopyName,base,human,humanSaved,agent,final});
  passed('DOCX-T-417 identical toolbar and document_edit formatting on the original AST selection');
}

export async function checkDocxTopHistory(context) {
  const {until,passed,shot,saveDocument,reopenSavedOffice}=context;
  const {p,word,record,name,click,fill,submit,select,exit,status,history,observe,typing,clickGlyph,idle,cursor:caret}=await setup(context);
  await click(tab('home'));
  const form='dialog.word-settings';
  const first=w=>w.blocks[4].runs[0].fontSize;
  const gap=w=>w.blocks[4].paragraphFormat.spaceAfter;
  const base=await word();
  const cursor=(await status()).cursor;
  const log=[];
  async function state(n,size,space){
    await until(async()=>{
      const w=await word();
      return (await status()).cursor===cursor+n && first(w)===size && gap(w)===space;
    },'history '+[n,size,space]);
    log.push({n,size,space});
  }
  await select(p,p,0,4,true);
  await click(action('增大字号'));
  await state(1,12,7);
  await until(()=>context.evaluate('getComputedStyle(document.querySelector('+JSON.stringify(p+' .word-run')+')).fontSize === "16px"'),
    'the first run is painted at 12 pt before opening paragraph settings');
  await idle();
  await click(action('段落设置'));
  await fill('spaceAfter','15');
  await exit(form);
  await state(1,12,7);
  await click(action('段落设置'));
  await fill('spaceAfter','15');
  await submit();
  await state(2,12,15);
  await history('撤销');await state(1,12,7);
  await history('撤销');await state(0,11,7);
  await observe(action('撤销')+':disabled');
  await shot('top-011-empty-history');
  await history('重做');await state(1,12,7);
  await history('重做');await state(2,12,15);
  await observe(action('重做')+':disabled');
  await select(p,p,0,10,true);
  await click(action('增大字号'));
  await state(3,14,15);
  const mixed=w=>w.blocks[4].runs.flatMap(r=>Array.from(r.text,()=>r.fontSize)).slice(0,11);
  assert.deepEqual(mixed(await word()),[14,14,14,14,12,12,12,12,12,12,11]);
  await select(p,p,0,10,true);
  await click(action('减小字号'));
  await state(4,12,15);
  assert.deepEqual(mixed(await word()),[12,12,12,12,11,11,11,11,11,11,11]);
  await history('撤销');await state(3,14,15);
  await history('重做');await state(4,12,15);
  await history('撤销');await state(3,14,15);
  // Wait for the paper to show the restored run before aiming at its glyph.
  await idle();
  await clickGlyph(p,2);
  await idle();
  const beforeTyping=await caret();
  assert.equal(beforeTyping?.id,base.blocks[4].id);
  assert.equal(beforeTyping.offset,2);
  assert.ok(beforeTyping.visible);
  await typing('新');
  const target=base.blocks[4].text.slice(0,2)+'新'+base.blocks[4].text.slice(2);
  await until(async()=>(await word()).blocks[4].text===target,'typing after undo');
  await observe(action('重做')+':disabled');
  const afterTyping=await until(async()=>{
    const c=await caret();
    return c?.offset===3&&c.id===beforeTyping.id&&c.visible&&c;
  },'caret at typed character');
  assert.equal(afterTyping.page,beforeTyping.page);
  await shot('top-012-branched');
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.equal(final.blocks[4].text,target);
  assert.equal(first(final),14);
  assert.equal(gap(final),15);
  await shot('top-033-034-reopen');
  record('top-history',name,{log,target,mixed:mixed(final),beforeTyping,afterTyping});
  passed('DOCX-T-011-012-033-034 single-step history, cancel, mixed font steps, invalidated redo');
}

export async function checkDocxTopRows(context){
  const {passed,resize,until,shot,saveDocument,reopenSavedOffice,mouseClick}=context;
  const {scenario,word,line,clickGlyph,observe,record,roundtrip}=localDocxDriver(context);
  await resize(1950,1002);
  const name=paperTableHandleFixtures[0];
  await scenario(name);
  const p=line('E0000026');
  const table=w=>w.blocks.filter(b=>b.type==='table').at(-1);
  const first=w=>w.blocks.find(b=>b.type==='table').rows.map(r=>r.cells.map(c=>c.blocks[0].text));
  const cell=w=>table(w).rows.flatMap((r,y)=>r.cells.map((c,x)=>({x,y,split:!!r.cantSplit,text:c.blocks[0]?.text})))
    .find(c=>c.text==='Inspect the longest exposed flange');
  const shape=w=>[table(w).rows.length,table(w).rows[0].cells.length,cell(w)?.x,cell(w)?.y,cell(w)?.split];
  const matches=a=>w=>shape(w).every((v,i)=>v===a[i]);
  const before=await word();
  const checks=[];
  const mutate=async(label,axis,shift)=>{
    await clickGlyph(p,2);
    await mouseClick(tab('table'));
    const prev=shape(await word());
    const next=prev.slice();
    if(axis===4)next[axis]=!prev[axis];
    else {next[axis]++;if(shift)next[3-axis]++}
    await observe(action(label)+':enabled');
    await mouseClick(action(label));
    await until(async()=>matches(next)(await word()),label+' updates the original cell in the intended direction');
    await roundtrip(matches(prev),matches(next));
    assert.deepEqual(first(await word()),first(before));
    checks.push({label,prev,next});
  };
  await mutate('允许行跨页',4);
  await mutate('上方插入行',0,true);
  await mutate('下方插入行',0,false);
  await shot('top-321-322-row');
  await mutate('左侧插入列',1,true);
  await mutate('右侧插入列',1,false);
  await shot('top-324-325-col');
  await saveDocument();await reopenSavedOffice(name,p);
  assert.deepEqual(shape(await word()),checks.at(-1).next);
  assert.deepEqual(first(await word()),first(before));
  await shot('top-321-325-reopened');
  record('top-rows',name,{checks});
  passed('DOCX-T-321-322-324-325-335 table row split, four directional inserts on same source cell');
}

export async function checkDocxTopParagraph(context) {
  const {passed,until,evaluate,shot,saveDocument,reopenSavedOffice}=context;
  const {name,p,word,click,clickGlyph,read,status,record,exit,roundtrip}=await setup(context);
  const original=await word();
  const form='dialog.word-settings[open]';
  const modalKey=k=>form+' [name="'+k+'"]';
  const prior=(await status()).cursor;
  const fmt=w=>w.blocks[4].paragraphFormat;
  const spacing=w=>fmt(w).lineSpacing;
  const align=w=>fmt(w).alignment||'left';
  const para=()=>click(action('段落设置'));
  await click(tab('home'));
  await para();
  const initial={};
  for(const k of ['alignment','outlineLevel','leftIndent','rightIndent','special','spaceBefore','spaceAfter','lineRule','lineSpacing'])
    initial[k]=await read(modalKey(k),'value');
  assert.deepEqual(initial,{alignment:'left',outlineLevel:'9',leftIndent:'0',rightIndent:'0',special:'none',spaceBefore:'0',spaceAfter:'7',lineRule:'auto',lineSpacing:'1.18'});
  await shot('top-085-initial');
  await click(form+' '+button('换行和分页'));
  const flags={};
  for(const k of ['widowControl','keepWithNext','keepLines','pageBreakBefore','kinsoku','wordWrap','overflowPunctuation','topLinePunctuation','autoSpaceEastAsianLatin','autoSpaceEastAsianNumber']){
    flags[k]=await read(modalKey(k),'checked');
  }
  assert.deepEqual(flags,{widowControl:true,keepWithNext:false,keepLines:false,pageBreakBefore:false,kinsoku:true,wordWrap:false,overflowPunctuation:true,topLinePunctuation:false,autoSpaceEastAsianLatin:true,autoSpaceEastAsianNumber:true});
  await shot('top-090-initial');
  await click(form+' .word-settings-footer '+button('制表位'));
  assert.equal(await read(form,'ariaLabel'),'制表位');
  await context.valueOf(modalKey('tab0'),'126');
  await context.valueOf(modalKey('tab1'),'234');
  await context.mouseClick(form+' '+button('取消'));
  await context.until(async()=>await read(form,'ariaLabel')!=='制表位','return from tabs without committing');
  assert.equal(await read(modalKey('tab0'),'value'),'0');
  assert.equal(await evaluate('document.activeElement.ariaLabel'),'制表位');
  assert.equal(await read(form+' [role=tab][aria-selected=true]','ariaLabel'),'换行和分页');
  await shot('top-085-return');
  await exit('dialog.word-settings');
  await click(action('行距'));
  const item=s=>'[role=menuitemradio][aria-label="'+s+'"]';
  assert.equal(await read(item('1.18'),'ariaChecked'),'true');
  const presets=await evaluate('Array.from(document.querySelectorAll(\'[role=menuitemradio]\'),e=>e.getAttribute("aria-label"))');
  assert.deepEqual(presets.slice(0,5),['1.0','1.5','2.0','2.5','3.0']);
  assert.ok(await read(item('1.18')+' .icon','getBoundingClientRect().width')>0,'visible current spacing mark');
  await shot('top-080-spacing');
  await click('[role=menuitem][aria-label="其他…"]');
  assert.equal(await read(modalKey('lineSpacing'),'value'),'1.18');
  await exit('dialog.word-settings');
  assert.equal((await status()).cursor,prior);
  const q='.document-body p[data-paragraph="'+original.blocks[5].id+'"]';
  const lineHeight=()=>evaluate('document.querySelector('+JSON.stringify(q)+').getBoundingClientRect().top-document.querySelector('+JSON.stringify(p)+').getBoundingClientRect().top');
  const measureRows=()=>evaluate(`(()=>{
    const para=document.querySelector(${JSON.stringify(p)});
    const walk=document.createTreeWalker(para,NodeFilter.SHOW_TEXT),range=document.createRange();
    let last;const lines=[];
    while(walk.nextNode()){
      const n=walk.currentNode;
      if(n.parentElement.closest('button,[aria-hidden=true],[hidden],rt'))continue;
      for(let i=0;i<n.length;i++){
        range.setStart(n,i);range.setEnd(n,i+1);
        const rect=range.getBoundingClientRect();
        if(!rect.width||!rect.height)continue;
        if(!last||rect.top>last.bottom-2)lines.push({text:'',top:rect.top});
        lines.at(-1).text+=n.data[i];last=rect;
      }
    }
    return lines;
  })()`);
  const height=await lineHeight(),initialRows=await measureRows();
  await click(action('行距'));await click(item('1.5'));
  await until(async()=>spacing(await word())===1.5,'1.5 lines');
  await roundtrip(w=>spacing(w)===spacing(original),w=>spacing(w)===1.5);
  const changed=await lineHeight();
  assert.ok(changed>height,JSON.stringify({height,changed}));
  const finalRows=await measureRows();
  assert.ok(initialRows.length>0);
  assert.deepEqual(finalRows.map(r=>r.text),initialRows.map(r=>r.text),'only vertical leading changes');
  await click(action('行距'));
  assert.equal(await read(item('1.5'),'ariaChecked'),'true');
  assert.ok(await read(item('1.5')+' .icon','getBoundingClientRect().width')>0,'visible applied spacing mark');
  await shot('top-080-applied');await exit('[role=menu]');
  await saveDocument();await reopenSavedOffice(name,p);
  const reopenedSpacing=await word();
  assert.equal(spacing(reopenedSpacing),1.5);
  assert.equal(fmt(reopenedSpacing).spaceAfter,7);
  assert.equal(reopenedSpacing.blocks[4].text,original.blocks[4].text);
  await shot('top-080-reopened');
  await click('button.document-mode[aria-label="编辑"]');
  await click(tab('home'));
  const {cursor}=localDocxDriver(context);
  await clickGlyph(p,2);
  await context.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const indentTarget=await cursor();
  assert.equal(indentTarget?.id,original.blocks[4].id,JSON.stringify(indentTarget));
  assert.equal(indentTarget?.offset,2);
  await shot('top-080-before-indent');
  await click(action('增加缩进'));
  const indented=w=>fmt(w).leftChars===1 && !fmt(w).leftIndent;
  await until(async()=>indented(await word()),'indent one character');
  await roundtrip(w=>!fmt(w).leftIndent&&!fmt(w).leftChars,indented);
  await click(action('增加缩进'));
  await until(async()=>fmt(await word()).leftChars===2,'indent second character');
  await click(action('减少缩进'));
  await until(async()=>indented(await word()),'decrease by one character');
  await roundtrip(w=>fmt(w).leftChars===2,indented);
  await para();
  assert.equal(await read(modalKey('leftIndentUnit'),'value'),'chars');
  assert.equal(await read(modalKey('leftIndent'),'value'),'1');
  await shot('top-068-069-indent');
  await exit('dialog.word-settings');
  const after=[];
  for(const [label,key] of [['居中','center'],['左对齐','left'],['右对齐','right'],['两端对齐','justify'],['分散对齐','distribute']]){
    await clickGlyph(p,2);
    const was=align(await word());
    await click(action(label));
    await until(async()=>align(await word())===key,'paragraph alignment '+key);
    await roundtrip(w=>align(w)===was,w=>align(w)===key);
    assert.equal(await read(action(label),'ariaPressed'),'true');
    assert.ok(indented(await word()));
    if(key==='left'){
      assert.equal(await read(action('居中'),'ariaPressed'),'false');
      await saveDocument();await reopenSavedOffice(name,p);
      const confirmed=await word();
      assert.equal(align(confirmed),'left');
      assert.ok(indented(confirmed));
      assert.equal(confirmed.blocks[4].text,original.blocks[4].text);
      await click('button.document-mode[aria-label="编辑"]');
      await clickGlyph(p,2);
      await click(tab('home'));
      await shot('top-075-left-reopen');
    }
    after.push({label,key});
  }
  await shot('top-075-079-distribute');
  await click(tab('reference'));
  await click(action('目录级别'));
  await click(item('第 2 级'));
  const heading=w=>w.blocks[4].outlineLevel===1;
  await until(async()=>heading(await word()),'assign level two');
  await roundtrip(w=>!heading(w),heading);
  await click(action('目录级别'));
  assert.equal(await read(item('第 2 级'),'ariaChecked'),'true');
  await shot('top-210-level');
  await click(item('不收录'));
  await until(async()=>!heading(await word()),'body text');
  await roundtrip(heading,w=>!heading(w));
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.equal(spacing(final),1.5);
  assert.ok(indented(final)&&!heading(final));
  assert.equal(align(final),'distribute');
  assert.equal(final.blocks[4].text,original.blocks[4].text);
  assert.deepEqual(final.blocks[4].runs.map(r=>[r.text,r.characterSpacing]),original.blocks[4].runs.map(r=>[r.text,r.characterSpacing]));
  await shot('top-paragraph-reopen');
  record('top-paragraph',name,{initial,flags,presets,height,changed,initialRows,finalRows,after,final:fmt(final)});
  passed('DOCX-T-069-075-080-085-091-210 paragraph defaults, menu feedback, spacing, alignment and contents levels');
}

export async function checkDocxTopFiles(context){
  const {project,shot,passed,until,evaluate,call,activeDocument,saveDocument}=context;
  const {name,p,click,read,select,record,pick,status,press,observe}=await setup(context);
  const file=ribbon+' .office-file-menu';
  const open=async label=>{await click(file);await click('[role=menuitem][aria-label="'+label+'"]')};
  const browse=async()=>{await open('打开');await click('.word-open-document[open] button[aria-label="浏览"]')};
  const picker='.path-picker[open]';
  const filename=picker+' .path-picker-details input';
  const confirm=picker+' .path-picker-accept:enabled';
  const original=readFileSync(join(project,name));
  const source=await activeDocument(),before=(await status()).cursor;
  await click(file);
  await shot('top-002-file-menu');
  await press('Escape','Escape',27);
  await browse();
  await observe(picker);
  await press('Escape','Escape',27);
  assert.equal(await activeDocument(),source);
  await open('另存为');
  await observe(filename);
  assert.equal(await read(filename,'value'),name);
  await press('Escape','Escape',27);
  assert.equal((await status()).cursor,before);
  const basename='local-docx-top-007';
  const path=join(project,basename+'.docx');
  assert.ok(!existsSync(path));
  await open('另存为');
  await observe(picker+' .path-picker-list[aria-busy=false]');
  assert.equal(await read(picker+' .path-picker-toolbar input','value'),project);
  await evaluate('document.querySelector('+JSON.stringify(filename)+').select()');
  const collision=basename+'-occupied';
  const existing=join(project,collision+'.docx');
  const archived=readFileSync(join(project,localWordFixtures[1]));
  writeFileSync(existing,archived,{flag:'wx'});
  await call('Input.insertText',{text:collision});
  await click(confirm);
  const dialog='dialog.word-replace-file[open]';
  await until(async()=>{
    const error=await read(picker+' .path-picker-error:not([hidden])','textContent');
    if (error) return error;
    return evaluate('!!document.querySelector("dialog.word-replace-file[open]")');
  },'same-name replacement confirmation').then(result=>assert.equal(result,true)).catch(async error=>{await shot('top-007-prompt-error');throw error});
  assert.ok((await read(dialog,'textContent')).includes(existing));
  assert.equal(await evaluate('document.activeElement.ariaLabel'),'取消');
  await shot('top-007-occupied');
  await press('Escape','Escape',27);
  await observe(confirm);
  assert.equal(await read(filename,'value'),collision);
  assert.deepEqual(readFileSync(existing),archived);
  assert.equal((await status()).cursor,before);
  await click(confirm);
  await observe(dialog);
  // Simulate a different writer changing the throwaway copy while the question is open.
  const changed=Buffer.concat([archived,Buffer.from('changed-while-asking')]);
  writeFileSync(existing,changed);
  await click(dialog+' button[aria-label="替换"]');
  await observe(picker+' .path-picker-error:not([hidden])');
  assert.match(await read(picker+' .path-picker-error','textContent'),/已变更/);
  assert.deepEqual(readFileSync(existing),changed);
  await shot('top-007-stale');
  await click(confirm);
  await observe(dialog);
  await click(dialog+' button[aria-label="替换"]');
  await until(()=>evaluate('!document.querySelector(".path-picker[open]")'),'confirmed save as');
  await until(async()=>(await status()).path===existing,'new document path after replacement');
  assert.deepEqual(readFileSync(existing),original);
  await shot('top-007-replaced');
  await open('另存为');
  await observe(picker+' .path-picker-list[aria-busy=false]');
  await evaluate('document.querySelector('+JSON.stringify(filename)+').select()');
  await call('Input.insertText',{text:basename});
  await shot('top-007-copy');
  await click(confirm);
  await until(()=>existsSync(path),'save as with docx extension');
  const first=readFileSync(path);
  await observe(p);
  await click(tab('home'));
  await select(p,p,0,2,true);
  await click(action('斜体'));
  await until(async()=>(await status()).dirty,'dirty new target');
  await saveDocument();
  assert.notDeepEqual(readFileSync(path),first);
  assert.deepEqual(readFileSync(join(project,name)),original);
  assert.deepEqual(readFileSync(existing),original);
  await browse();await pick(localWordFixtures[1]);
  await until(async()=>await activeDocument()!==source,'other document from file menu');
  await shot('top-005-other');
  if(!await evaluate('!!document.querySelector(".document-ribbon:not([hidden]) .office-file-menu")')){
    await click('button.document-mode[aria-label="编辑"]');
  }
  await browse();await pick(basename+'.docx');
  await until(async()=>await activeDocument()===source,'already open copy comes back to front');
  assert.equal(await evaluate('Array.from(document.querySelectorAll(".tab button.title")).filter(n=>n.ariaLabel==="local-docx-top-007.docx").length'),1);
  await shot('top-005-duplicate');
  record('top-files',name,{source,other:localWordFixtures[1],copy:basename+'.docx',originalUnchanged:true,collision:{cancelled:true,staleRefused:true,confirmed:true}});
  passed('DOCX-T-002-005-007 file menu, cancellation, save as extension, retarget and deduplicate');
}

export async function checkDocxTopImages(context){
  const {call,mousePoint,mouseClick,project,passed,shot,until,saveDocument,reopenSavedOffice}=context;
  const {name,p,word,click,select,record,status,roundtrip,press,picker,observe}=await setup(context);
  const images=['a-source.png','b-marker.png'];
  const files=[name,'docx-23-valve-marker-pictures.docx'].map(f=>unzipSync(readFileSync(join(project,f)))['word/media/image1.png']);
  assert.notDeepEqual(files[0],files[1]);
  for(const [i,file] of images.entries())writeFileSync(join(project,file),files[i],{flag:'wx'});
  const first=await word(),start=(await status()).cursor;
  const pictures=w=>w.blocks[4].runs.filter(r=>r.image).map(r=>r.image);
  const none=w=>pictures(w).length===0;
  assert.ok(none(first));
  await select(p,p,2,2);
  await click(tab('insert'));await click(action('图片'));
  await observe(picker);
  await press('Escape','Escape',27);
  assert.equal((await status()).cursor,start);
  await select(p,p,2,2);await click(action('图片'));
  const row=n=>picker+' .path-picker-list[aria-busy=false] .path-picker-row[data-path='+JSON.stringify(join(project,images[n]))+']';
  await observe(row(0));await mouseClick(row(0));
  const position=await mousePoint(row(1));
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...position,button:'left',modifiers:4,buttons:type==='mousePressed'?1:0,clickCount:1});
  for(const i of [0,1])await observe(row(i)+'[aria-selected=true]');
  await shot('top-128-two-files');
  await click(picker+' .path-picker-accept:enabled');
  const changed=w=>pictures(w).length===2;
  await until(async()=>changed(await word()),'two inline images at the original offset');
  assert.equal((await status()).cursor,start+1);
  await roundtrip(none,changed);
  const check=w=>{
    assert.equal(w.blocks[4].runs[0].text,'设备');
    assert.equal(w.blocks[4].text,first.blocks[4].text);
    const drawings=pictures(w);
    assert.ok(drawings.every(b=>b.placement==='inline'));
    return drawings.map(d=>d.resourceId);
  };
  const ids=check(await word());
  await shot('top-128-inline');
  await saveDocument();await reopenSavedOffice(name,p);
  const archive=unzipSync(readFileSync(join(project,name)));
  assert.deepEqual(check(await word()),ids);
  assert.deepEqual(ids.map(id=>archive[id].length),files.map(file=>file.length));
  ids.forEach((id,i)=>assert.deepEqual(archive[id],files[i]));
  await shot('top-128-reopen');
  record('top-images',name,{images,ids});
  passed('DOCX-T-128 multiple local images, one history step, verify media bytes, order and inclusion');
}

export async function checkDocxTopBreaks(context) {
  const {shot,evaluate,passed,saveDocument,reopenSavedOffice,until}=context;
  const {name,p,word,click,select,roundtrip,history,record,read,idle}=await setup(context);
  const first=await word(),para=first.blocks[4],original=para.text;
  const pages=()=>evaluate('document.querySelectorAll(".document-body .office-page[data-document-page]").length');
  const startPages=await pages();
  const fragments=()=>evaluate('[...document.querySelectorAll('+JSON.stringify(p)+')].map(e=>({page:e.closest("[data-document-page]").dataset.documentPage,text:e.textContent,caret:e.contains(getSelection().focusNode)}))');
  const before=w=>w.blocks[4].text===original;
  const after=(w,n)=>w.blocks[4].text===original.slice(0,1)+'\n'.repeat(n)+original.slice(1) &&
    w.blocks[4].runs.filter(r=>r.break?.kind==='page').length===n && w.sections.length===first.sections.length;
  const check=(w,n)=>{
    assert.ok(after(w,n),w.blocks[4].text);
    const styles=block=>block.runs.filter(r=>!r.break).flatMap(r=>[...r.text].map(c=>[c,r.bold,r.fontSize,r.italic,r.asciiFont,r.eastAsiaFont]));
    assert.deepEqual(styles(w.blocks[4]),styles(para));
  };
  const result=[];
  await click(tab('insert'));
  for(const [menuName,item,n] of [['空白页选项','普通空白页',2],['','分页符',1],['分页选项','分页符',1]]){
    await select(p,p,1,1);
    if(menuName){
      await click(action(menuName));
      if(n===1)assert.equal(await read('[role=menuitem][aria-label="分栏符"]','disabled'),true);
      await shot(n===2?'top-118-menu':'top-122-menu');
      await click('[role=menuitem][aria-label="'+item+'"]');
    } else await click(action(item));
    await until(async()=>after(await word(),n),'actual page break at offset 1');
    await until(async()=> (await fragments()).length>1,'paint moved fragment').catch(async error=>{
      console.error({pages:await pages(),fragments:await fragments()});
      throw error;
    });
    await idle();
    const detail={menuName,item,pages:await pages(),content:await fragments()};
    check(await word(),n);
    const head=detail.content.find(f=>f.text.trim()==='设');
    const tail=detail.content.find(f=>f.text.startsWith('备交接'));
    assert.ok(head&&tail);
    assert.equal(Number(tail.page)-Number(head.page),n);
    assert.equal(detail.pages,startPages+n);
    assert.ok(detail.content.some(f=>f.caret&&Number(f.page)===Number(head.page)+1));
    result.push(detail);
    await shot('top-break-'+result.length);
    await roundtrip(before,w=>after(w,n));
    if(n===2){
      const {typing}=localDocxDriver(context);
      await typing('空页');
      await until(async()=>(await word()).blocks[4].text.startsWith('设\n空页\n备'),'insert on blank page');
      await until(async()=>(await fragments()).some(f=>f.text==='空页' && f.caret),'blank page input stayed on page');
      await shot('top-118-type');
      await history('撤销');
      await until(async()=>after(await word(),2),'undo typing only');
    }
    if(result.length<3){
      await history('撤销');await until(async()=>before(await word()),'base paragraph restored');
      await idle();
    }
  }
  await saveDocument();await reopenSavedOffice(name,p);
  check(await word(),1);
  assert.equal(await pages(),startPages+1);
  await shot('top-break-reopened');
  record('top-breaks',name,{startPages,result});
  passed('DOCX-T-118-122 page breaks, blank page, caret, run properties, undo and reopen');
}

export async function checkDocxTopAccept(context) {
  const {saveDocument,reopenSavedOffice,until,shot,passed,evaluate}=context;
  const {word,name,click,history,roundtrip,observe,record,idle}=await setup(context,countRevisionFixtures[0]);
  const initial=await word();
  const ids=w=>w.revisions.map(r=>r.id);
  const without=(...done)=>ids(initial).filter(id=>!done.includes(id));
  const first=w=>w.blocks[4].text;
  const expected=first(initial).replace('Dawn window 06:10','');
  const format=w=>w.blocks.find(p=>p.id==='word:para:E000001A');
  const pane='.word-local-review';
  const locate=async id=>{
    await click(pane+' [data-change="'+id+'"]');
    await observe('[data-word-revision-located][data-word-revision="'+id+'"]');
  };
  const settled=async text=>{
    await until(()=>evaluate('!document.querySelector("[data-word-revision-located]") && getSelection().toString()==='+JSON.stringify(text)),'resolved range '+text);
    await idle();
    assert.equal(await evaluate('getSelection().toString()'),text);
    assert.equal(await evaluate('document.querySelector(".word-local-review [data-change][aria-pressed=true]")?.dataset.change ?? null'),null);
  };
  const sameIds=(w,idsWanted)=>JSON.stringify(ids(w))===JSON.stringify(idsWanted);
  const deleted=w=>first(w)===expected && sameIds(w,without('410'));
  await click(tab('review'));
  await until(()=>evaluate(`(()=>{
    const el=document.querySelector('${action('审阅窗格')}');
    if(!el)return false;
    const r=el.getBoundingClientRect();
    return el.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2));
  })()`),'review pane reachable after tab layout');
  await click(action('审阅窗格'));
  await locate('410');
  await click(action('接受'));
  await until(async()=>deleted(await word()),'only accept the deletion');
  await settled('');
  await roundtrip(w=>sameIds(w,ids(initial))&&first(w)===first(initial),deleted);
  await settled('');
  const removed=await word();
  assert.equal(await evaluate('getSelection().isCollapsed'),true);
  assert.equal(await evaluate('document.querySelector(".word-count-status").textContent'),'正文词数 204');
  await shot('top-252-deletion');
  const checkFormat=async (caption,bold)=>{
    await locate('417');
    assert.equal(await evaluate('getSelection().toString()'),'signal plate');
    const after=w=>sameIds(w,without('410','417')) && first(w)===expected &&
      format(w).text===format(initial).text && format(w).runs.some(r=>r.text.includes('signal plate')&&Boolean(r.bold)===bold);
    await click(action(caption));
    await until(async()=>after(await word()),caption+' format without disturbing surrounding text');
    await settled('signal plate');
    await roundtrip(deleted,after);
    await settled('signal plate');
    await shot(bold?'top-252-format':'top-254-format');
    return await word();
  };
  const rejected=await checkFormat('拒绝',false);
  await history('撤销');
  await until(async()=>deleted(await word()),'restore formatting revision');
  const accepted=await checkFormat('接受',true);
  await saveDocument();await reopenSavedOffice(name,'.office-page');
  const final=await word();
  assert.deepEqual(ids(final),without('410','417'));
  assert.equal(first(final),expected);
  assert.ok(format(final).runs.some(r=>r.text==='signal plate' && r.bold));
  assert.deepEqual(final.comments.map(c=>c.text),initial.comments.map(c=>c.text));
  assert.equal(await evaluate('document.querySelector(".word-count-status").textContent'),'正文词数 204');
  await shot('top-252-accepted-reopen');
  const summary=w=>({ids:ids(w),first:first(w),signal:format(w).runs.map(r=>[r.text,!!r.bold])});
  record('top-accept',name,{initial:summary(initial),removed:summary(removed),rejected:summary(rejected),accepted:summary(accepted),reopened:summary(final)});
  passed('DOCX-T-252-254 accept deletion, reject and accept run formatting, retain result, undo, redo and reopen');
}

export async function checkDocxTopReview(context){
  const {saveDocument,reopenSavedOffice,resize,until,shot,passed,toggleMax,evaluate,mouseClick}=context;
  const {word,scenario,roundtrip,observe,press,record}=localDocxDriver(context);
  await resize(1850,1020);
  const click=async selector=>{await observe(selector);await mouseClick(selector)};
  const [name,threads]=paperReviewNavigationFixtures;
  await scenario(name);
  const initial=await word();
  const paragraph=w=>w.blocks.find(p=>p.runs?.some(r=>r.text==='Dawn window 06:10'));
  const expected=paragraph(initial).runs.find(r=>r.text==='Dawn window 06:10');
  const restored=w=>w.revisions.every(r=>r.id!=='410') && paragraph(w)?.text.includes('Dawn window 06:10');
  const located=id=>'[data-word-revision-located][data-word-revision="'+id+'"]';
  await click(tab('review'));
  assert.equal(initial.comments.length,1);
  await click(action('下一条修订'));
  await observe(located('410'));
  const retained=async value=>{
    await until(()=>evaluate('!document.querySelector("[data-word-revision-located]") && getSelection().toString()==='+JSON.stringify(value)), 'kept revision text '+value);
    assert.equal(await evaluate('document.querySelector("[data-word-revision-located]")?.dataset.wordRevision ?? null'),null);
  };
  await click(action('拒绝'));
  await until(async()=>restored(await word()),'restore only 410');
  await retained(expected.text);
  await roundtrip(w=>w.revisions.some(r=>r.id==='410'),restored);
  await retained(expected.text);
  assert.equal(await evaluate('document.querySelector(".word-count-status").textContent'),'字数 3/206');
  await shot('top-254-reject');
  await click(action('下一条修订'));
  await observe(located('411'));
  assert.equal(await evaluate('getSelection().toString()'),'Midday window 11:45');
  await click(action('接受'));
  const both=w=>restored(w)&&w.revisions.every(r=>r.id!=='411');
  await until(async()=>both(await word()),'accept only 411');
  await retained('Midday window 11:45');
  await roundtrip(w=>restored(w)&&!both(w),both);
  await retained('Midday window 11:45');
  await shot('top-252-accept-insertion');
  await saveDocument();await reopenSavedOffice(name,'.office-page');
  const final=await word();
  assert.ok(both(final));
  const accepted=paragraph(final).runs.find(r=>r.text==='Dawn window 06:10');
  for(const key of ['bold','italic','color','fontSize','fontFamily','underlineStyle'])assert.equal(accepted[key],expected[key]);
  await shot('top-252-254-reopened');
  record('top-review-resolved',name,{restored:expected.text,accepted:'Midday window 11:45',
    originalIds:initial.revisions.map(r=>r.id),remainingIds:final.revisions.map(r=>r.id)});
  await toggleMax(false);await scenario(threads);
  await click(tab('review'));
  await click(action('批注窗格'));await click('.word-comments button[aria-label=全部]');
  await click('[data-word-comment-locate="42"]');
  await click('[data-word-comment-reply="43"] .word-comment-text');
  await observe('[data-word-comment-reply="43"] [aria-pressed=true]');
  await click(action('删除当前批注'));
  const ids=w=>w.comments.map(c=>c.id).sort().join(',');
  const reduced=w=>ids(w)==='14,18,42,44,7,90';
  await until(async()=>reduced(await word()),'delete selected reply');
  await roundtrip(w=>ids(w)==='14,18,42,43,44,7,90',reduced);
  await click('[data-word-comment-locate="42"]');
  const confirm='[role=menuitem][aria-label^="确认删除线程"]';
  await click(action('删除当前批注'));
  await observe(confirm);
  await shot('top-242-thread');
  await press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector('+JSON.stringify(confirm)+')'),'cancel delete thread');
  assert.ok(reduced(await word()));
  await click(action('删除当前批注'));
  await click(confirm);
  const remaining=w=>ids(w)==='14,18,7,90';
  await until(async()=>remaining(await word()),'delete only 42 and reply 44');
  await roundtrip(reduced,remaining);
  await saveDocument();await reopenSavedOffice(threads,'.office-page');
  assert.ok(remaining(await word()));
  await shot('top-242-reopen');
  record('top-review',threads,{name,deleted:[43,42,44],restored:expected.text,accepted:'411'});
  passed('DOCX-T-242-252-254 delete reply, cancel thread, reject and retain, explicit next change, accept and reopen');
}

export async function checkDocxTopComments(context){
  const {shot,until,passed,saveDocument,reopenSavedOffice}=context;
  const {name,p,click,word,select,record,observe,roundtrip,type,exit,status}=await setup(context);
  const prior=await status();
  await click(tab('review'));
  await observe(action('删除当前批注')+':disabled');
  const pop='.form-popover';
  const before=w=>w.comments.length===0;
  assert.ok(before(await word()));
  for(const [which,label] of [['review','新建批注'],['insert','批注']]){
    await select(p,p,0,7,true);
    await click(tab(which));
    await click(action(label));
    await type(pop+' textarea','核对手册');
    await shot('top-143-'+which);
    await exit(pop);
    assert.equal((await status()).cursor,prior.cursor);
  }
  await select(p,p,0,7,true);await click(action('批注'));
  await type(pop+' textarea','核对手册');await click(pop+' button[type=submit]');
  const added=w=>w.comments.length===1&&w.comments[0].text==='核对手册';
  await until(async()=>added(await word()),'add comment from insert');
  const comment=(await word()).comments[0];
  const range=c=>[c.startParagraphId,c.startOffset,c.endParagraphId,c.endOffset,c.referenceOffset];
  assert.deepEqual(range(comment),['word:para:E0000004',0,'word:para:E0000004',7,7]);
  await roundtrip(before,added);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(added(final));
  assert.deepEqual(range(final.comments[0]),range(comment));
  await shot('top-143-reopened');
  record('top-comment',name,{comment});
  passed('DOCX-T-143-241 insert and review comments share the original text anchor');
}

export async function checkDocxTopReplace(context){
  const {shot,evaluate,until,passed,saveDocument,reopenSavedOffice}=context;
  const {name,p,click,word,type,record,exit,roundtrip,read,observe}=await setup(context);
  const original=await word();
  const dialog='dialog.word-advanced-find[open]';
  const rows=dialog+' .word-find-hit';
  const selected=rows+'[aria-selected=true]';
  const caption=s=>dialog+' '+button(s);
  const list=()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(rows)+'),el=>el.textContent)');
  await click(tab('home'));await click(action('查找替换选项'));
  await click('[role=menuitem][aria-label="替换"]');
  await type(dialog+' input[aria-label="查找内容"]','设备交接');
  await type(dialog+' input[aria-label="替换为"]','值班交接表');
  const options=await list();
  const index=options.findIndex((s,i)=>i>0&&s.includes('接班后')&&i+1<options.length);
  assert.ok(index>0);
  await click(rows+':nth-child('+(index+1)+')');
  await shot('top-112-before');
  await click(caption('替换所选'));
  await observe(selected);
  await until(async()=>(await list()).length===options.length-1,'one fewer match');
  assert.equal(await read(selected,'textContent'),options[index+1]);
  await shot('top-112-after');
  const modified=(await word()).blocks.find(b=>b.text?.startsWith('值班交接表'));
  assert.ok(modified);
  const before=original.blocks.find(b=>b.id===modified.id);
  const current=w=>w.blocks.find(b=>b.id===modified.id);
  const changed=w=>current(w).text==='值班交接表'+before.text.slice(4)&&current(w).runs[0].bold===before.runs[0].bold;
  assert.ok(changed(await word()));
  await click(dialog+' .word-settings-tabs '+button('查找'));
  assert.equal(await read(dialog+' input[aria-label="查找内容"]','value'),'设备交接');
  await exit(dialog);
  await roundtrip(w=>current(w).text===before.text,changed);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(changed(await word()));
  await shot('top-112-reopen');
  record('top-replace',name,{id:modified.id,index,options});
  passed('DOCX-T-112 single replacement, advance, style, return to find, undo and reopen');
}

export async function checkDocxTopColumns(context){
  const {shot,until,passed,saveDocument,reopenSavedOffice}=context;
  const {name,p,click,word,record,read,exit,history,status,roundtrip,select,observe,idle}=await setup(context);
  const first=await word();
  const current=w=>w.sections[0].pageLayout.columns;
  const initial=w=>w.sections.length===1&&current(w).count===1&&!current(w).items?.length&&w.blocks.length===first.blocks.length;
  assert.ok(initial(first));
  const prior=(await status()).cursor;
  const details=[];
  await click(tab('layout'));
  const menu=()=>click(action('分栏'));
  for(const [title,count,ratio] of [['两栏',2],['三栏',3],['偏左',2,.5],['偏右',2,2],['一栏',1]]){
    await select(p,p,1,1);
    await menu();
    const item='[role=menuitemradio][aria-label="'+title+'"]';
    await observe(item);
    if(count===2&&!ratio)await shot('top-163-menu');
    const was=current(await word());
    await click(item);
    const match=w=>current(w).count===count && (ratio
      ? Math.abs((current(w).items?.[0]?.width||0)/(current(w).items?.[1]?.width||1)-ratio)<.005
      : !current(w).items?.length);
    await until(async()=>match(await word()),'whole section '+title);
    await roundtrip(w=>JSON.stringify(current(w))===JSON.stringify(was),match);
    const active=current(await word());
    assert.equal(active.spacing,36);
    details.push({title,active});
  }
  const text=await select(p,p,2,9,true);
  await menu();await click('[role=menuitem][aria-label="更多分栏"]');
  const modal='dialog.word-settings[open]';
  assert.equal(await read(modal+' [name=scope]','value'),'selection');
  await shot('top-163-scope');await exit('dialog.word-settings');
  assert.equal((await status()).cursor,prior+5);
  await select(p,p,2,9,true);await menu();
  await click('[role=menuitemradio][aria-label="两栏"]');
  const changed=w=>w.sections.length===3&&w.sections.map(s=>s.pageLayout.columns.count).join(',')==='1,2,1'
    && w.blocks[w.sections[1].startBlockIndex].text===text;
  await until(async()=>changed(await word()),'selection only uses continuous boundaries').catch(async error=>{
    const result=await word();console.error(result.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout.columns]),result.blocks.slice(4,7).map(b=>b.text));throw error;
  });
  assert.equal((await status()).cursor,prior+6);
  await roundtrip(initial,changed);
  await idle();
  await shot('top-163-selection');
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(changed(final));
  assert.equal(final.blocks.slice(4,7).map(b=>b.text).join(''),first.blocks[4].text);
  for(const section of final.sections.slice(1))assert.equal(section.pageLayout.sectionStart,'continuous');
  await shot('top-163-reopen');
  record('top-columns',name,{details,text});
  passed('DOCX-T-163 five presets, gap and selected range via two continuous breaks in one transaction');
}

export const topViewFixtures=[localWordFixtures[0],'docx-02-mixed-sections.docx','docx-08-long-document-breaks.docx'];
export async function checkDocxTopView(context) {
  const {evaluate,shot,resize,toggleMax,passed,call,until}=context;
  const {click,clickGlyph,cursor,word,record,observe,status,idle,scenario}=await setup(context);
  const paragraph=id=>'.document-body p[data-paragraph='+JSON.stringify(id)+']';
  const spot=async()=>({
    ...await cursor(),...await evaluate(`(()=>{
      const selection=getSelection(), node=selection.focusNode;
      const p=(node instanceof Element?node:node?.parentElement)?.closest('[data-paragraph]');
      const body=p?.closest('.document-body'), box=body?.getBoundingClientRect();
      const caret=selection.rangeCount && selection.getRangeAt(0).getBoundingClientRect();
      return {focused:!!body && document.activeElement===body,
        visible:!!box && caret.height>0 && caret.bottom>box.top && caret.top<box.bottom && caret.left>=box.left && caret.right<=box.right,
        section:p?.closest('[data-word-section]')?.dataset.wordSection};
    })()`)
  });
  const paper=async()=>({
    caret:await spot(),...await evaluate(`(()=>{
      const stack=document.querySelector('.document-body .document-pages');
      const pixels=n=>Math.round(n*10)/10; // Scaled page edges depend on subpixel scroll rounding.
      const pages=[...stack.querySelectorAll('.office-page[data-document-page]')];
      return {statusPage:document.querySelector('.word-page-status').textContent,zoom:document.querySelector('.word-zoom-controls input[data-zoom]').value,
        trimmed:stack.hasAttribute('data-word-trim-whitespace'),pages:pages.map((p,i)=>{
          const box=p.getBoundingClientRect(), style=getComputedStyle(p), first=p.querySelector(':scope > [data-paragraph]');
          return {section:p.dataset.wordSection,width:pixels(box.width),height:pixels(box.height),
            top:parseFloat(style.paddingTop),bottom:parseFloat(style.paddingBottom),
            gap:i?pixels(box.top-pages[i-1].getBoundingClientRect().bottom):null,
            first:first?.dataset.paragraph,fragment:Number(first?.dataset.wordFragmentStart??0),
            clip:style.clipPath};
        })};
    })()`)
  });
  const objects=()=>evaluate(`Array.from(document.querySelectorAll('.document-body .office-page :is(table[data-word-table],[data-word-picture])'),node=>{
    const {left,right,top,bottom}=node.getBoundingClientRect(), box=node.closest('.office-page').getBoundingClientRect();
    const anchor=node.closest('p[data-paragraph]');
    return {table:node.dataset.wordTable,picture:node.dataset.wordPicture,anchor:anchor?.dataset.paragraph,
      page:node.closest('.office-page').dataset.documentPage, x:left-box.left,y:top-box.top,
      width:right-left,height:bottom-top,inside:left>=box.left && right<=box.right && top>=box.top && bottom<=box.bottom,
      aligned:!anchor || Math.abs(anchor.getBoundingClientRect().left-left)<1};
  })`);
  const flow=async id=>evaluate(`(()=>{
    const blocks=document.querySelectorAll(${JSON.stringify(paragraph(id))}), p=blocks[0], body=p.closest('.document-body');
    const range=new Range();range.selectNodeContents(p);
    // Runs with different fonts can have different bounds on the same baseline.
    let lines=0, middle=-Infinity;
    for(const r of range.getClientRects())if(r.width && r.top>middle){lines++;middle=r.top+r.height/2}
    return {copies:blocks.length,text:p.textContent,lines,
      pages:body.querySelectorAll('.office-page').length,width:p.clientWidth,height:p.clientHeight,
      bodyWidth:body.clientWidth,overflow:body.scrollWidth-body.clientWidth};
  })()`);
  for(const [index,name] of topViewFixtures.entries()){
    if(index){await toggleMax(false);await scenario(name)}
    const tag=name.slice(5,7), snapshot=await word(), before=await status();
    const heading=snapshot.blocks.find(p=>p.styleId==='Heading1' && (tag!=='02'||p.text==='横向设备台账'));
    const text=tag==='08'?snapshot.blocks.find(p=>p.text?.length>1000):snapshot.blocks.find(p=>p.text?.startsWith('设备交接  '));
    const log={};
    const unchanged=async()=>{
      const after=await word();
      assert.deepEqual(after.blocks,snapshot.blocks);
      assert.deepEqual(after.sections,snapshot.sections);
      assert.deepEqual(await status(),before);
    };
    if(tag==='02')await click('.word-zoom-controls '+button('放大'));
    assert.ok(text && (tag==='08'||heading));
    for(const mode of tag==='08'?['web']:['outline','web']){
      const outline=mode==='outline',target=outline||tag==='02'?heading:text;
      const current=log[mode]={};
      await clickGlyph(paragraph(target.id),2);await idle();
      const start=current.start=await paper();
      assert.equal(start.caret.id,target.id);
      assert.equal(start.caret.offset,2);
      assert.ok(start.caret.focused && start.caret.visible);
      assert.equal(start.trimmed,false);
      assert.ok(start.pages.length>1 && start.pages.every((p,i)=>p.top>0 && p.bottom>0 && p.clip==='none' && (!i||p.gap>0)));
      assert.equal(start.caret.section,start.pages[start.caret.page-1].section);
      assert.equal(start.statusPage,'第 '+start.caret.page+' / '+start.pages.length);
      if(tag==='02'){
        assert.equal(start.caret.page,2);
        assert.deepEqual(start.pages.map(p=>p.section),snapshot.sections.map(s=>s.id));
        assert.deepEqual(start.pages.map(p=>p.width>p.height),[false,true,false]);
        assert.ok(parseInt(start.zoom)>100);
        if(outline)await shot('top-270-02-landscape');
      }
      if(!outline && tag==='01')current.sourceObjects=await objects();
      await click(tab('view'));
      await click(action(outline?'大纲视图':'网页布局'));
      await observe('.word-flow[data-word-layout="'+mode+'"]');
      const caret=current.flowCaret=await spot();
      assert.deepEqual([caret.id,caret.offset,caret.focused,caret.visible],[target.id,2,true,true]);
      if(outline){
        await observe(tab('word-outline')+'[aria-selected=true]');
        await observe(action('关闭大纲')+':enabled');
        const marks=current.marks=await evaluate(`Array.from(document.querySelectorAll('.word-flow .word-outline-summary'),s=>{
          const p=s.querySelector('p[data-paragraph]');
          return {id:s.parentElement.dataset.wordOutlineHeading,text:p.textContent,level:Number(p.dataset.wordOutlineLevel),
            disclosure:getComputedStyle(s).display==='list-item' && getComputedStyle(s).listStyleType!=='none',
            marker:getComputedStyle(p,'::before').content,open:s.parentElement.open};
        })`);
        const headings=snapshot.blocks.filter(p=>p.outlineLevel!=null && p.type==='paragraph');
        assert.deepEqual(marks.map(m=>[m.id,m.text,m.level]),headings.map(p=>[p.id,p.text,p.outlineLevel+1]));
        assert.ok(marks.length>=2 && marks.every(m=>m.disclosure && m.open && m.marker==='"'+m.level+'"'));
        const width=current.outlineText=await flow(text.id);
        assert.equal(width.text,text.text);
        assert.ok(width.pages===1 && width.width>width.bodyWidth*.85 && width.lines===1);
        await shot('top-271-'+tag+'-outline');
        if(tag==='01')await click(action('关闭大纲'));
        else {await click(tab('view'));await click(action('页面视图'))}
      }else{
        await observe(action('网页布局')+'[aria-pressed=true]');
        for(const [key,width] of [['wide',1760],['narrow',716],['restored',1760]]){
          if(key!=='wide'){await resize(width,980);await idle()}
          const measure=current[key]=await flow(text.id);
          assert.equal(measure.pages,1);
          assert.equal(measure.copies,1);
          assert.equal(measure.text,text.text);
          assert.equal(measure.overflow,0);
          if(tag==='01'){
            const items=measure.objects=await objects();
            assert.deepEqual(items.map(o=>[o.table,o.picture,o.anchor]),current.sourceObjects.map(o=>[o.table,o.picture,o.anchor]));
            assert.equal(items[0].table,snapshot.blocks.find(p=>p.type==='table').id);
            assert.ok(items[1].picture && items[1].anchor && items[1].y>=items[0].y+items[0].height);
            assert.ok(items.every(o=>o.width>0 && o.height>0 && o.inside && o.aligned));
          }
          if(key!=='restored'){
            if(tag==='01')await evaluate('document.querySelector(".word-flow table[data-word-table]").scrollIntoView({block:"start"})');
            else await evaluate('document.querySelector('+JSON.stringify(paragraph(text.id))+').scrollIntoView({block:"center"})');
            await idle();await shot('top-272-'+tag+'-'+key);
          }
        }
        const {wide,narrow,restored}=current;
        assert.ok(narrow.width<wide.width && narrow.lines>wide.lines && narrow.height>wide.height);
        assert.deepEqual(restored,wide);
        if(tag==='01')assert.ok(narrow.objects[1].y>wide.objects[1].y && narrow.objects[0].width<wide.objects[0].width);
        await evaluate('document.querySelector('+JSON.stringify(paragraph(target.id))+').scrollIntoView({block:"center"})');
        await click(action('页面视图'));
      }
      await observe(action('页面视图')+'[aria-pressed=true]');
      await idle();
      current.returned=await paper();
      assert.deepEqual(current.returned,start);
      if(current.sourceObjects)assert.deepEqual(await objects(),current.sourceObjects);
      await shot('top-270-'+tag+'-return-'+mode);
      if(tag==='02' && !outline){
        // Reading uses the page at the viewport edge, even when the caret is still on page two.
        const point=await evaluate(`(()=>{
          const r=document.querySelector('.document-body').getBoundingClientRect();
          return {x:r.x+r.width/2,y:r.y+r.height/2};
        })()`);
        await call('Input.dispatchMouseEvent',{type:'mouseWheel',...point,deltaX:0,deltaY:-260});
        await until(()=>evaluate('document.querySelector(".word-page-status").textContent==="第 1 / 3"'),'scroll up to read page one');
        current.reading=await paper();
        assert.equal(current.reading.caret.page,2);
        await shot('top-270-02-scroll');
        await clickGlyph(paragraph(target.id),2);await idle();
        current.refocused=await paper();
        assert.deepEqual(current.refocused,start);
      }
      await unchanged();
      record('top-view-'+tag,name,log);
    }
  }
  passed('DOCX-T-270','DOCX-T-271','DOCX-T-272');
}

export async function checkDocxTopStory(context) {
  const {evaluate,shot,until,passed,resize,mouseClick,saveDocument,reopenSavedOffice}=context;
  const {word,record,observe,status,roundtrip,clickGlyph,scenario,select,typing,press}=localDocxDriver(context);
  const name=localWordFixtures[1];
  await resize(1760,980);
  await scenario(name);
  const click=async selector=>{await observe(selector);await mouseClick(selector);await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))')};
  const before=await word();
  const header='header[data-word-story-active]';
  const open=async (id,index)=>{
    await clickGlyph('.document-body [data-paragraph="word:para:E000000'+index+'"]',2);
    await click(tab(id));
    await click(action('页眉页脚'));
    await click('[role=menuitem][aria-label="页眉"]');
    await observe(tab('story')+'[aria-selected=true]');
    await observe(header);
    return evaluate('document.querySelector('+JSON.stringify(header)+').closest("[data-word-section]").dataset.wordSection');
  };
  const start=(await status()).cursor;
  assert.equal(await open('insert',0),before.sections[0].id);
  await observe(action('页眉同前节')+':disabled');
  await shot('top-124-first');
  await click(action('返回正文'));
  await observe(tab('insert')+'[aria-selected=true]');
  assert.equal((await status()).cursor,start);
  assert.equal(await open('layout',3),before.sections[1].id);
  const variant=await evaluate('document.querySelector('+JSON.stringify(header)+').dataset.wordStoryType');
  const story=w=>w.sections[1].headers.find(h=>h.type===variant);
  const linked=w=>story(w).inherited;
  assert.ok(linked(before));
  await observe(action('页眉同前节')+'[aria-pressed=true]');
  await shot('top-192-current');
  await click(action('页眉同前节'));
  await until(async()=>!linked(await word()),'unlink only selected header variant');
  await roundtrip(linked,w=>!linked(w));
  const p=header+' p:first-of-type';
  const text=w=>story(w).blocks[0].text;
  await observe(p);await select(p,p,0,0);
  await typing('本节');
  const changed=w=>text(w)==='本节'+text(before);
  await until(async()=>changed(await word()),'type in newly independent header');
  await roundtrip(w=>text(w)===text(before),changed);
  await click(tab('story'));
  await click(action('页眉同前节'));
  const ask='[role=menuitem][aria-label="用上一节替换本节页眉"]';
  await observe(ask);
  await shot('top-195-confirm');
  await press('Escape','Escape',27);
  assert.ok(changed(await word()));
  await click(action('页眉同前节'));
  await click(ask);
  await until(async()=>linked(await word())&&text(await word())===text(before),'confirmed relink');
  await roundtrip(changed,linked);
  await click(action('撤销'));
  await until(async()=>changed(await word()),'retain independent header');
  await click(tab('story'));await click(action('返回正文'));
  await observe(tab('layout')+'[aria-selected=true]');
  await saveDocument();await reopenSavedOffice(name,'.office-page');
  const final=await word();
  assert.ok(changed(final)&&!linked(final));
  const summary=h=>h.map(s=>[s.type,s.inherited,s.blocks.map(b=>b.text)]);
  assert.deepEqual(summary(final.sections[0].headers),summary(before.sections[0].headers));
  for(const i of [0,1])assert.deepEqual(summary(final.sections[i].footers),summary(before.sections[i].footers));
  await shot('top-195-reopen');
  record('top-story',name,{variant,previous:text(before),new:text(final)});
  passed('DOCX-T-124-192-195 enter story in active section, protect first section, unlink, confirm relink, restore tab');
}

export async function checkDocxTopEquation(context){
  const {evaluate,shot,until,passed,saveDocument,reopenSavedOffice}=context;
  const {name,p,select,click,word,record,observe,roundtrip,clickGlyph,press,idle,typing,exit}=await setup(context);
  const current=w=>w.blocks[4].runs.find(r=>r.math)?.math;
  const none=w=>!current(w);
  assert.ok(none(await word()));
  await select(p,p,2,2);
  await click(tab('insert'));
  await click(action('公式'));
  await observe('.form-popover input');
  await exit('.form-popover');
  await select(p,p,2,2);
  await click(action('公式结构库'));
  const first='.word-math-menu '+button('分式');
  await observe(first);
  await shot('top-142-menu');
  await click(first);
  const frame=p+' [data-word-equation-ordinal="0"]';
  const numerator=frame+' mfrac > :first-child [data-word-math-slot][tabindex]';
  await observe(numerator);
  await idle();
  const active=()=>evaluate('document.activeElement?.getAttribute("data-word-math-slot")');
  assert.ok(await evaluate('document.activeElement?.matches('+JSON.stringify(numerator)+')'),'numerator focused, got '+await active());
  const focus=await active();
  await press('Tab','Tab',9);
  assert.ok(await active()&&await active()!==focus);
  await shot('top-142-denominator');
  await roundtrip(none,w=>!!current(w));
  await clickGlyph(p,1);
  await observe(numerator);
  await click(numerator);
  await observe('.form-popover input[aria-label="公式项内容"]');
  await typing('z');
  await click('.form-popover button[type=submit]');
  const changed=w=>current(w)?.linear?.includes('z');
  await until(async()=>changed(await word()),'enter numerator after returning to the fraction');
  await roundtrip(w=>!!current(w)&&!changed(w),changed);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(changed(await word()));
  await shot('top-142-reopen');
  record('top-equation',name,{focus,linear:current(await word()).linear});
  passed('DOCX-T-142 equation gallery, first slot, Tab, re-enter, undo and reopen');
}

export const topCrossFixtures=[localWordFixtures[0],'docx-49-reference-handbook.docx'];
export async function checkDocxTopCross(context){
  const {toggleMax,passed,shot,evaluate,resize,mouseClick,until}=context;
  const {scenario,status,clickGlyph,word,record,observe,line,fill,press}=localDocxDriver(context);
  const dialog='dialog.word-settings[open]';
  const field=k=>dialog+' [name="'+k+'"]';
  const value=k=>evaluate('document.querySelector('+JSON.stringify(field(k))+').value');
  const target=field('target');
  const insert=dialog+' button[type=submit]';
  await resize(1760,980);
  for (const [i,name] of topCrossFixtures.entries()){
    if(i)await toggleMax(false);
    await scenario(name);
    await clickGlyph(line('E0000004'),2);
    const before=await status(),source=await word();
    await mouseClick(tab('reference'));
    await mouseClick(action('交叉引用'));
    await observe(insert+':disabled');
    assert.equal(await value('kind'),'list');
    assert.equal(await value('mode'),'page');
    assert.equal(await value('target'),'');
    assert.equal(await evaluate('document.querySelector('+JSON.stringify(field('link'))+').checked'),true);
    assert.equal(await evaluate('document.querySelector('+JSON.stringify(insert)+').textContent'),'插入');
    await shot('top-225-default-'+i);
    const observations=[];
    for (const [kind,mode] of [['heading','text'],['bookmark','text'],['footnote','note'],['endnote','note']]) {
      await fill('kind',kind);
      const items=await evaluate('Array.from(document.querySelector('+JSON.stringify(target)+').options).filter(o=>o.value).map(o=>[o.value,o.textContent])');
      assert.equal(await value('mode'),mode);
      const count=kind==='heading'?source.blocks.filter(b=>typeof b.outlineLevel==='number'&&b.outlineLevel<9).length
        :kind==='bookmark'?source.bookmarks.length:source[kind+'s'].length;
      assert.equal(items.length,count,kind+' target count');
      if(!i&&kind==='heading')assert.deepEqual(items.map(([id,name])=>name),['设备交接','数据核对','巡检路线','异常复核','结案归档']);
      assert.equal(await value('target'),items[0]?.[0]??'');
      await observe(insert+(items.length?':enabled':':disabled'));
      if(kind==='heading'||kind==='bookmark')await shot('top-225-'+kind+'-'+i);
      await fill('target','');
      await observe(insert+':disabled');
      observations.push({kind,mode,items});
    }
    await press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector("dialog.word-settings")'),'cross reference closed');
    assert.equal((await status()).cursor,before.cursor);
    assert.deepEqual((await word()).blocks,source.blocks);
    record('top-cross-'+i,name,{observations});
  }
  passed('DOCX-T-225 numbered items, headings, bookmark and note defaults, empty and populated targets');
}

export const mixedFontFixtures=['docx-04-multilingual-formatting.docx'];
export async function checkDocxTopCrossEmphasis(context) {
  const {shot,until,evaluate,saveDocument,reopenSavedOffice,passed}=context;
  const {name,word,p,line,select,history,click,status,record,observe,idle}=await setup(context);
  const q=line('E0000005'), initial=await word();
  const stop=initial.blocks[5].text.length;
  assert.ok(initial.blocks[6].text.startsWith('巡检路线'));
  const shape=w=>w.blocks.slice(4,7).map(block=>block.runs.flatMap(r=>[...r.text].map(c=>[c,!!r.bold,!!r.italic,r.fontSize])));
  const before=shape(initial), cursor=(await status()).cursor;
  const expected=(from,step)=>before.map((block,i)=>block.map((char,j)=>{
    if(step===0||i===2||(i===0&&j<from))return char;
    return [char[0],step===1?char[1]:!before[0][from][1],true,char[3]];
  }));
  const samples=[];
  await click(tab('home'));
  for(const from of [8,2]){
    const selected=await select(p,q,from,stop,true);
    const inside=initial.blocks[4].text.slice(from)+initial.blocks[5].text;
    assert.equal(selected.replace(/[\r\n]/g,''),inside);
    const verify=async step=>{
      await until(async()=> (await status()).cursor===cursor+step,'one history entry per cross-paragraph command');
      await idle();
      assert.deepEqual(shape(await word()),expected(from,step),'run-by-run emphasis beginning at '+from+' step '+step);
      const range=await evaluate(`(()=>{
        const s=getSelection();
        const point=(node,n)=>{
          const owner=node.parentElement.closest('[data-paragraph]');
          const prefix=document.createRange();
          prefix.setStart(owner,0);
          prefix.setEnd(node,n);
          return [owner.dataset.paragraph,prefix.toString().length];
        };
        return [s.direction,point(s.anchorNode,s.anchorOffset),point(s.focusNode,s.focusOffset),s.toString()];
      })()`);
      assert.deepEqual(range,['backward',[initial.blocks[5].id,stop],[initial.blocks[4].id,from],selected]);
      await observe(action('斜体')+'[aria-pressed="'+String(step>0)+'"]');
      await observe(action('加粗')+'[aria-pressed="'+(step===2?String(!before[0][from][1]):'mixed')+'"]');
    };
    await verify(0);
    await click(action('斜体'));await verify(1);
    await shot('top-038-italic-'+from);
    await click(action('加粗'));await verify(2);
    samples.push({from,stop,after:shape(await word())});
    await shot('top-038-bold-'+from);
    for(const step of [1,0]){await history('撤销');await verify(step)}
    for(const step of [1,2]){await history('重做');await verify(step)}
    if(from===8)for(const step of [1,0]){await history('撤销');await verify(step)}
  }
  await saveDocument();await reopenSavedOffice(name,p);
  const reopened=shape(await word());
  assert.deepEqual(reopened,expected(2,2));
  await shot('top-038-reopened');
  record('top-cross-emphasis',name,{before,samples,reopened});
  passed('DOCX-T-038 backward cross-paragraph italic and bold, two start weights, untouched boundaries, history and reopen');
}

export async function checkDocxTopUnderline(context) {
  const {shot,until,saveDocument,reopenSavedOffice,evaluate,passed,call}=context;
  const {name,word,p,select,click,observe,exit,roundtrip,press,status,record,idle}=await setup(context,topSizeFixtures[0]);
  const styles=['single','double','thick','dotted','dash','dotDash','dotDotDash','wave'];
  const labels=['单线','双线','粗线','点线','虚线','点划线','双点划线','波浪线'];
  const chars=w=>w.blocks[4].runs.flatMap(r=>[...r.text].map(c=>[c,r.underlineStyle||'none',r.underlineColor||'',r.fontSize,!!r.bold,!!r.italic,r.color||'',r.href||'']));
  const original=chars(await word());
  const expected=style=>original.map((row,i)=>i>=7&&i<24?[row[0],style,...row.slice(2)]:row);
  const matches=style=>w=>JSON.stringify(chars(w))===JSON.stringify(expected(style));
  const arrow=action('下划线样式'),main=action('下划线');
  await click(tab('home'));
  const selection=await select(p,p,7,24);
  assert.equal(selection,'alpha gauge omega');
  const menu='[role=menu]:has(.word-underline-sample)';
  const inspect=async style=>{
    const cursor=(await status()).cursor;
    await click(arrow);
    await observe(menu);
    const items=await evaluate(`Array.from(document.querySelector('${menu}').querySelectorAll('button'),b=>{
      const swatch=b.querySelector('.word-underline-sample');
      return [b.ariaLabel,b.ariaChecked,swatch?.dataset.underline,swatch?.getBoundingClientRect().width>30]
    })`);
    assert.deepEqual(items.slice(0,8),styles.map((s,i)=>[labels[i],String(s===style),s,true]));
    assert.deepEqual(items.slice(8).map(item=>item[0]),['其他下划线…','下划线颜色']);
    assert.equal((await status()).cursor,cursor);
  };
  const readings=[];
  const measure=async style=>{
    const link=await evaluate(`(()=>{
      const p=document.querySelector('${p}'),a=p.querySelector('a.office-word-link'),r=a.querySelector('.word-run');
      return [a.getAttribute('href'),getComputedStyle(a).textDecorationLine,
        getComputedStyle(r).color===getComputedStyle(p.querySelector('.word-run')).color];
    })()`);
    assert.deepEqual(link,['#CalibrationProcedure','none',true],'a bookmark target adds no extra styling over the source run');
    const out=await evaluate(`Array.from(document.querySelector('${p}').querySelectorAll('.word-run'),run=>{
      const css=getComputedStyle(run), nested=run.querySelector('span[style*="gradient"]');
      return [run.textContent,css.textDecorationLine,css.textDecorationStyle,css.textDecorationThickness,css.color,nested?.style.backgroundImage||'']
    })`);
    assert.equal(out.map(r=>r[0]).join(''),'START  alpha gauge omega  END');
    assert.equal(out[0][1],'none');assert.equal(out.at(-1)[1],'none');
    assert.equal(out.slice(1,-1).map(r=>r[0]).join(''),selection);
    for(const row of out.slice(1,-1)){
      if(style==='none'){
        assert.equal(row[1],'none');assert.equal(row[5],'');
      }else if(style==='dotDash'||style==='dotDotDash'){
        assert.ok(row[5].includes('repeating-linear-gradient'));
        assert.equal(row[5].includes('14px'),style==='dotDotDash');
      }else{
        assert.ok(row[1].includes('underline'),style+' '+row[0]);
        assert.equal(row[2],({single:'solid',double:'double',thick:'solid',wave:'wavy',dash:'dashed',dotted:'dotted'})[style]);
        if(style==='thick')assert.ok(parseFloat(row[3])>1);
      }
    }
    return out;
  };
  await inspect('none');
  await press('End','End',35);
  assert.equal(await evaluate('document.activeElement.ariaLabel'),'下划线颜色');
  await exit(menu);
  await idle();
  assert.equal(await evaluate('getSelection().toString()'),selection);
  let current='none';
  const apply=async(style,primary=false)=>{
    const pos=(await status()).cursor;
    if(primary)await click(main);
    else{
      await inspect(current);
      if(style==='wave'||style==='single'){
        const home=style==='single';
        await press(home?'Home':'End',home?'Home':'End',home?36:35);
        if(!home)for(let n=0;n<2;n++)await press('ArrowUp','ArrowUp',38);
        assert.equal(await evaluate('document.activeElement.ariaLabel'),labels[styles.indexOf(style)]);
        const enter={key:'Enter',code:'Enter',windowsVirtualKeyCode:13};
        await call('Input.dispatchKeyEvent',{...enter,type:'keyDown',text:'\r',unmodifiedText:'\r'});
        await call('Input.dispatchKeyEvent',{...enter,type:'keyUp'});
      }else await click(menu+' [aria-label="'+labels[styles.indexOf(style)]+'"]');
    }
    await until(async()=> (await status()).cursor===pos+1 && matches(style)(await word()),'one change to '+style);
    await idle();
    assert.equal(await evaluate('!!document.querySelector("'+menu+'")'),false);
    assert.equal(await evaluate('getSelection().toString()'),selection);
    const paint=await measure(style);
    await shot('top-0'+(primary?'39':'40')+'-'+style);
    readings.push({style,primary,paint,chars:chars(await word())});
    await roundtrip(matches(current),matches(style));
    current=style;
  };
  for(const style of ['wave','single','thick','dotted','dash','dotDash','dotDotDash','double'])await apply(style);
  await inspect('double');await shot('top-040-menu');await exit(menu);await idle();
  await apply('none',true);await apply('double',true);
  await click(action('字体设置'));
  const dialog='dialog.word-settings[open]';
  await observe(dialog);
  const values=await evaluate(`Array.from(document.querySelector('${dialog} [name=underlineStyle]').options,o=>o.value)`);
  for(const item of [...styles,'none','words','wavyDouble','dashLong'])assert.ok(values.includes(item),item);
  assert.equal(await evaluate(`document.querySelector('${dialog} [name=underlineStyle]').value`),'double');
  await shot('top-040-font-settings');
  await exit(dialog);
  await saveDocument();await reopenSavedOffice(name,p);
  const reopened=chars(await word());
  assert.deepEqual(reopened,expected('double'));
  await measure('double');
  await shot('top-039-reopened');
  record('top-underline',name,{original,readings,reopened});
  passed('DOCX-T-039-040 native eight underline styles, swatches, current item, toggle twice, history, link, reopen');
}

export async function checkDocxTopCharacterSpacing(context) {
  const {shot,evaluate,saveDocument,reopenSavedOffice,passed}=context;
  const {name,p,word,select,read,observe,click,fill,submit,exit,roundtrip,record,status,modal}=await setup(context,topSizeFixtures[0]);
  const initial=(await word()).blocks[4],base=(await status()).cursor;
  const field=k=>modal+' [name="'+k+'"]';
  const preview=()=>read(modal+' .word-font-sample > span','style.cssText');
  const start=async()=>{
    assert.equal(await select(p,p,0,5,true),'START');
    await click(action('字体设置'));
    await click(modal+' [role=tab][aria-label="字符间距"]');
    await observe(field('scaling'));
  };
  const draft=async()=>{
    await fill('spacingMode','expanded');await fill('characterSpacing',1.5);
    await fill('scaling',85);await fill('position',-2);
    assert.equal(await read(field('kerning'),'value'),'13');
    await fill('kernEnabled',false);
    assert.equal(await read(field('kerning'),'disabled'),true);
    await fill('kernEnabled',true);await fill('kerning',30);
    assert.match(await preview(),/font-kerning: none/);
    await fill('kerning',9);
    const css=await preview();
    for(const s of ['font-kerning: normal','letter-spacing: 1.5pt','translateY(2pt)','scaleX(0.85)'])assert.ok(css.includes(s),css);
    await fill('position',2);
    await click(modal+' [role=tab][aria-label="字体"]');
    assert.match(await preview(),/translateY\(-2pt\)/);
    await click(modal+' [role=tab][aria-label="字符间距"]');
    for(const [key,n] of [['scaling',85],['characterSpacing',1.5],['position',2],['kerning',9]])
      assert.equal(await read(field(key),'value'),String(n));
    return css;
  };
  await click(tab('home'));await start();
  const css=await draft();
  await shot('top-059-expanded');await exit(modal);
  assert.equal((await status()).cursor,base);
  assert.deepEqual((await word()).blocks[4],initial);
  await start();await draft();await submit();
  const changed=threshold=>w=>{
    const r=w.blocks[4].runs[0];
    return r.text==='START'&&r.fontSize===initial.runs[0].fontSize&&r.position===2&&r.kerning===threshold&&r.characterSpacing===1.5&&r.scaling===85;
  };
  await roundtrip(w=>!changed(9)(w),changed(9));
  const checkPaper=async expected=>{
    const result=await evaluate(`(()=>{
      const r=document.querySelector('${p} .word-run');
      return [r.textContent,r.style.letterSpacing,r.style.top,getComputedStyle(r).fontKerning,r.querySelector('[data-word-scale]')?.dataset.wordScale];
    })()`);
    assert.deepEqual(result,['START','1.5pt','-2pt',expected,'85']);
    return result;
  };
  const enabled=await checkPaper('normal');
  await start();await fill('kernEnabled',false);await submit();
  await roundtrip(changed(9),changed(0));const disabled=await checkPaper('none');
  await saveDocument();await reopenSavedOffice(name,p);
  const reopened=await word();assert.ok(changed(0)(reopened));
  assert.equal(reopened.blocks[4].text,initial.text);
  assert.equal(reopened.blocks[4].runs.at(-1).scaling,initial.runs.at(-1).scaling);
  await checkPaper('none');await shot('top-059-reopen');
  record('font-spacing',name,{css,enabled,disabled,after:reopened.blocks[4].runs[0]});
  passed('DOCX-T-059 spacing draft, threshold, cancel, separate history, saved kerning and baseline');
}

export async function checkDocxTopLineColor(context) {
  const {shot,until,evaluate,saveDocument,reopenSavedOffice,passed}=context;
  const {name,p,word,select,read,observe,click,fill,submit,exit,roundtrip,record,status,modal}=await setup(context,topSizeFixtures[0]);
  const main=action('下划线'), arrow=action('下划线样式'), menu='[role=menu]:has(.word-underline-sample)';
  const palette='.word-font-palette[aria-label="下划线颜色"]';
  const snapshot=w=>w.blocks[4].runs.flatMap(r=>[...r.text].map(c=>[c,r.underlineStyle||'none',
    (r.underlineColor||'').toUpperCase(),(r.color||'').toUpperCase(),r.emphasis||'none',r.fontSize,!!r.bold,!!r.italic,r.href||'']));
  const initial=snapshot(await word()),steps=[];
  const same=rows=>w=>JSON.stringify(snapshot(w))===JSON.stringify(rows);
  const choose=async(label)=>{
    await click(arrow);await click(menu+' [aria-label="'+label+'"]');
  };
  const target=async()=>assert.equal(await select(p,p,7,24,true),'alpha gauge omega');
  const transition=async(id,apply,verify)=>{
    await target();
    const before=snapshot(await word()), cursor=(await status()).cursor;
    await apply();
    await until(async()=>(await status()).cursor===cursor+1,'single '+id+' change');
    const next=snapshot(await word());
    assert.deepEqual(next.slice(0,7),initial.slice(0,7));assert.deepEqual(next.slice(24),initial.slice(24));
    for(let i=7;i<24;i++){
      assert.deepEqual(next[i].slice(5),initial[i].slice(5));
      assert.equal(next[i][0],initial[i][0]);
      verify(next[i],before[i]);
    }
    await shot('top-line-'+id);
    await roundtrip(same(before),same(next));
    steps.push({id,cursor,after:next});
  };
  await click(tab('home'));
  const more=async()=>{await choose('其他下划线…');await observe(modal)};
  const color=async name=>{await choose('下划线颜色');await click(palette+' [aria-label="'+name+'"]')};
  await target();
  const start=(await status()).cursor;
  await more();
  assert.equal(await evaluate('document.activeElement.name'),'underlineStyle');
  assert.equal(await read(modal+' [name=underlineColor]','disabled'),true);
  await fill('underlineStyle','double');await fill('underlineColor','#00ff00');
  await exit(modal);
  assert.equal((await status()).cursor,start);
  await transition('words',async()=>{
    await more();
    await fill('underlineStyle','words');await fill('underlineColor','#0070c0');await shot('top-line-preview');
    await submit();
  },(r,b)=>assert.deepEqual(r.slice(1,5),['words','#0070C0',b[3],b[4]]));
  const readPaint=()=>evaluate(`(()=>{
    const p=document.querySelector('${p}'),w=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    const content=[];
    while(w.nextNode()){
      const n=w.currentNode,el=n.parentElement;
      if(!el.closest('.word-run'))continue;
      const css=getComputedStyle(el);
      content.push(...Array.from(n.textContent,c=>[c,css.textDecorationLine,css.textDecorationColor]));
    }
    return content.slice(7,24);
  })()`);
  const painted=await readPaint();
  assert.equal(painted.map(x=>x[0]).join(''),'alpha gauge omega');
  for(const [c,line,ink] of painted){
    assert.equal(line,c===' '?'none':'underline');
    if(c!==' ')assert.equal(ink,'rgb(0, 112, 192)');
  }
  await select(p,p,2,24);
  assert.equal(await read(main,'ariaPressed'),'mixed');
  await click(arrow);await observe(menu);
  assert.equal(await evaluate(`document.querySelectorAll('${menu} [aria-checked=true]').length`),0);
  await shot('top-line-mixed');await exit(menu);
  await target();await choose('下划线颜色');await observe(palette);
  await shot('top-line-palette');
  await click(palette+' [aria-label="更多颜色"]');
  await exit('.word-font-palette');
  assert.equal((await status()).cursor,start+1);
  await transition('red',()=>color('#FF0000'),(r,b)=>assert.deepEqual(r.slice(1,5),['words','#FF0000',b[3],b[4]]));
  await transition('off',()=>click(main),r=>assert.equal(r[1],'none'));
  await transition('remember',()=>click(main),(r,b)=>assert.deepEqual(r.slice(1,5),['words','#FF0000',b[3],b[4]]));
  await transition('auto',()=>color('自动'),(r,b)=>assert.deepEqual(r.slice(1,5),['words','',b[3],b[4]]));
  await transition('effects',async()=>{
    await more();
    for(const [k,v] of Object.entries({underlineStyle:'double',underlineColor:'#0070c0',color:'#ff0000',emphasis:'dot'}))await fill(k,v);
    await shot('top-line-effects-preview');await submit();
  },r=>assert.deepEqual(r.slice(1,5),['double','#0070C0','#FF0000','dot']));
  await transition('clear-emphasis',async()=>{
    await more();await fill('emphasis','none');await submit();
  },r=>assert.deepEqual(r.slice(1,5),['double','#0070C0','#FF0000','none']));
  await transition('clear-text',async()=>{
    await click(action('字体颜色选项'));await click('.word-font-palette [aria-label="无色"]');
  },r=>assert.deepEqual(r.slice(1,5),['double','#0070C0','','none']));
  await transition('clear-line',async()=>{
    await more();await fill('underlineStyle','none');
    assert.equal(await read(modal+' [name=underlineColor]','disabled'),true);await submit();
  },r=>assert.equal(r[1],'none'));
  await transition('reapply',()=>click(main),r=>assert.deepEqual(r.slice(1,5),['double','#0070C0','','none']));
  await saveDocument();await reopenSavedOffice(name,p);
  const reopened=snapshot(await word());
  assert.deepEqual(reopened,steps.at(-1).after);
  await shot('top-line-reopen');record('top-line-color',name,{initial,steps,painted,reopened});
  passed('DOCX-T-040-055 underline dialog, mixed ranges, word gaps, color memory, independent resets and reopen');
}

export async function checkDocxTopBoldMixed(context) {
  const {shot,until,passed,saveDocument,reopenSavedOffice,call,evaluate}=context;
  const {name,word,line,click,select,history,roundtrip,status,record,observe,idle}=await setup(context,mixedFontFixtures[0]);
  const p=line('E0000003'), initial=await word(), src=initial.blocks[3].text;
  const selected='普通文字 Normal  加粗';
  assert.equal(src.slice(0,selected.length),selected);
  const shape=w=>w.blocks[3].runs.flatMap(r=>[...r.text].map(c=>[c,!!r.bold,!!r.italic,r.underlineStyle||'none',r.fontSize]));
  const original=shape(initial);
  const paint=value=>original.map((row,i)=>i<selected.length?[row[0],value,...row.slice(2)]:row);
  const on=paint(true),off=paint(false);
  const typed=[...off.slice(0,2),['你',true,false,'none',11],...off.slice(2)];
  const matches=rows=>w=>JSON.stringify(shape(w))===JSON.stringify(rows);
  const button=action('加粗');
  const checkState=async value=>{
    await observe(button+'[aria-pressed="'+value+'"]');
    assert.equal(await evaluate('getSelection().toString()'),selected);
    assert.equal(await evaluate('getSelection().direction'),'backward');
  };
  await click(tab('home'));
  assert.equal(await select(p,p,0,selected.length,true),selected);
  const start=(await status()).cursor;
  await checkState('mixed');
  await shot('top-037-mixed');
  const change=async (fn,rows,delta,pressed)=>{
    await fn();
    await until(async()=> (await status()).cursor===start+delta && matches(rows)(await word()),'bold coverage at history step '+delta);
    await checkState(pressed);
  };
  await change(()=>click(button),on,1,true);
  await shot('top-037-on');
  await change(()=>click(button),off,2,false);
  await shot('top-037-off');
  await change(()=>history('撤销'),on,1,true);
  await change(()=>history('撤销'),original,0,'mixed');
  await change(()=>history('重做'),on,1,true);
  await change(()=>history('重做'),off,2,false);
  await select(p,p,2,2);
  await click(button);
  await observe(button+'[aria-pressed=true]');
  assert.equal((await status()).cursor,start+2);
  await call('Input.imeSetComposition',{text:'ni',selectionStart:2,selectionEnd:2});
  await idle();
  assert.ok(matches(off)(await word()),'preedit never writes the AST');
  await call('Input.insertText',{text:'你'});
  await until(async()=> (await status()).cursor===start+3 && matches(typed)(await word()),'only the IME commit is bold');
  await roundtrip(matches(off),matches(typed));
  await saveDocument();
  await reopenSavedOffice(name,p);
  const reopened=shape(await word());
  assert.deepEqual(reopened,typed);
  await shot('top-037-reopened');
  record('top-bold-mixed',name,{original,on,off,reopened});
  passed('DOCX-T-037 mixed bold selection, repeated undo and redo, IME preedit and one-character commit, save and reopen');
}

export async function checkDocxTopMixed(context) {
  const {shot,passed,saveDocument,reopenSavedOffice}=context;
  const {name,word,line,click,select,fill,submit,roundtrip,read,record}=await setup(context,mixedFontFixtures[0]);
  const p=line('E0000003'),initial=await word();
  const block=w=>w.blocks[3];
  const format=w=>block(w).runs.flatMap(r=>[...r.text].map(c=>[c,r.bold,r.italic,r.fontSize,r.asciiFont,r.eastAsiaFont,
    r.complexScriptFont,r.highAnsiFont,r.language,r.eastAsiaLanguage,r.bidiLanguage,r.underlineStyle]));
  const colors=w=>block(w).runs.flatMap(r=>[...r.text].map(()=>r.color?.toLowerCase()));
  const changed=w=>colors(w).every(c=>c?.endsWith('2060c0'));
  const original=colors(initial);
  const form='dialog.word-settings[open]';
  await select(p,p,0,block(initial).text.length,true);
  await click(tab('home'));
  await click(action('字体设置'));
  assert.equal(await read(form+' [name=face]','value'),'');
  await fill('color','#2060c0');
  await shot('top-054-mixed');
  await submit();
  assert.ok(changed(await word()));
  assert.deepEqual(format(await word()),format(initial));
  await roundtrip(w=>JSON.stringify(colors(w))===JSON.stringify(original),changed);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(changed(final));
  assert.deepEqual(format(final),format(initial));
  await shot('top-054-reopened');
  record('top-mixed',name,{text:block(initial).text,colors:colors(final)});
  passed('DOCX-T-054 mixed weight, italic, language and fonts survive a color-only change');
}

export const topTabFixtures=['docx-17-paragraph-surfaces-and-tabs.docx'];
export async function checkDocxTopTabs(context){
  const {shot,until,passed,saveDocument,reopenSavedOffice}=context;
  const {name,p,word,click,select,fill,submit,roundtrip,read,record,exit,press,status}=await setup(context,topTabFixtures[0]);
  const initial=await word();
  const fmt=w=>w.blocks[4].paragraphFormat;
  const stops=w=>fmt(w).tabStops;
  const start=(await status()).cursor;
  const form='dialog.word-settings[open]';
  const open=()=>click(form+' .word-settings-footer '+button('制表位'));
  const first=()=>click(action('段落设置'));
  const add=async()=>{
    await fill('delete1',true);
    await fill('tab3',340);await fill('align3','decimal');await fill('leader3','dot');
    await fill('tab4',390);await fill('align4','right');
  };
  await click(tab('home'));await select(p,p,1,1);
  await first();await fill('spaceAfter',17);
  await open();await add();await press('Escape','Escape',27);
  const restored=async()=>await read(form,'ariaLabel')!=='制表位';
  await until(restored,'return to parent');
  assert.equal(await read(form+' [name=spaceAfter]','value'),'17');
  assert.equal(await read(form+' [name=tab3]','value'),'0');
  await open();await add();await click(form+' button[type=submit]');
  assert.equal(await read(form+' [name=tab3]','value'),'340');
  await exit(form);
  assert.equal((await status()).cursor,start);
  assert.deepEqual(fmt(await word()),fmt(initial));
  await select(p,p,1,1);await first();await open();await add();
  await shot('top-091-stops');
  await click(form+' button[type=submit]');
  assert.equal((await status()).cursor,start);
  await submit();
  const changed=w=>stops(w).length===4&&stops(w)[2].position===340&&stops(w)[2].alignment==='decimal'&&stops(w)[2].leader==='dot'
    &&stops(w)[3].position===390&&stops(w)[3].alignment==='right'&&!stops(w).some(s=>s.position===284);
  assert.ok(changed(await word()));
  await roundtrip(w=>stops(w)[1].position===284,changed);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(changed(final));
  assert.equal(fmt(final).spaceAfter,fmt(initial).spaceAfter);
  await shot('top-091-reopened');
  record('top-tabs',name,{initial:stops(initial),final:stops(final)});
  passed('DOCX-T-091 nested Cancel, private tab stops draft, outer Cancel, apply and reopen');
}

export const longTopFixtures=['docx-08-long-document-breaks.docx'];
export async function checkDocxTopLong(context){
  const {passed,evaluate,shot,until,mouseClick,resize}=context;
  const {word,record,observe,scenario,clickGlyph,status,press}=localDocxDriver(context);
  const name=longTopFixtures[0];
  await resize(1760,980);
  await scenario(name);
  const initial=await word();
  const start=(await status()).cursor;
  const dialog='dialog.word-settings[open]';
  const pages=await evaluate('document.querySelectorAll(".document-body .office-page").length');
  const timings=[];
  await mouseClick(tab('home'));
  // Sample the same lead-in and text style in the first, middle and last batch.
  for(const index of [3,66,132]){
    const b=initial.blocks[index],p='.document-body p[data-paragraph="'+b.id+'"]';
    await observe(p);
    await clickGlyph(p,2);
    const page=await evaluate('Number(document.querySelector('+JSON.stringify(p)+').closest(".office-page").dataset.documentPage)');
    for(const label of ['字体设置','段落设置'])for(let trial=0;trial<2;trial++) {
      const target=action(label);
      await observe(target+':enabled');
      // Measure within the renderer. Exclude host round trips and the screenshot.
      await evaluate(`(()=>{
        window.wordTopFrame=null;
        document.querySelector(${JSON.stringify(target)}).addEventListener('click',()=>{
          const t=performance.now();
          const visibility=document.visibilityState, focused=document.hasFocus();
          let domMs=null;
          const opened=()=>document.querySelector('dialog.word-settings[open]');
          const observer=new MutationObserver(()=>{
            if(!opened())return;
            domMs=performance.now()-t;
            observer.disconnect();
          });
          observer.observe(document.body,{childList:true,subtree:true,attributes:true,attributeFilter:['open']});
          requestAnimationFrame(function sample(){
            const box=opened();
            if(box?.getBoundingClientRect().width>0){
              observer.disconnect();
              window.wordTopFrame={ms:performance.now()-t,domMs,visibility,focused,title:box.ariaLabel};
            }else if(performance.now()-t<3000) requestAnimationFrame(sample);
            else observer.disconnect();
          });
        },{once:true,capture:true});
      })()`);
      await mouseClick(target);
      const frame=await until(()=>evaluate('window.wordTopFrame'),'first frame with visible settings');
      assert.equal(await evaluate('document.querySelectorAll("dialog.word-settings").length'),1);
      assert.equal(frame.title,label);
      const size=await evaluate('document.querySelector("dialog.word-settings [name=fontSize]")?.value');
      if(label==='字体设置'&&b.runs[0].fontSize)assert.equal(Number(size),b.runs[0].fontSize);
      timings.push({paragraph:b.id,page,label,trial,...frame});
      if(label==='段落设置'&&!trial)await shot('top-421-'+index);
      await press('Escape','Escape',27);
      await until(()=>evaluate('!document.querySelector("dialog.word-settings")'),'no residual settings');
      assert.equal((await status()).cursor,start);
    }
  }
  assert.ok(new Set(timings.map(t=>t.page)).size===3);
  assert.deepEqual((await word()).blocks,initial.blocks);
  record('top-long',name,{pages,timings});
  passed('DOCX-T-421 12 click-to-first-visible-frame samples on three pages, no accumulated dialogs');
}

export async function checkDocxTopSelectionLink(context){
  const {passed,shot,until,saveDocument,reopenSavedOffice}=context;
  const {name,p,word,click,read,status,exit,roundtrip,type,select,record}=await setup(context);
  const original=(await word()).blocks[4];
  const text=original.text.slice(0,original.text.indexOf('便于下')+3);
  assert.equal(text.length,45);
  const url='https://example.org/reference', hint='查阅原文';
  const form='dialog.word-link-dialog[open]';
  const field=label=>form+' input[aria-label="'+label+'"]';
  const open=async(start,end,title)=>{
    const selected=await select(p,p,start,end);
    await click(tab('insert'));await click(action('链接')+':enabled');
    assert.equal(await read(form,'ariaLabel'),title);
    return selected;
  };
  const styles=b=>b.runs.flatMap(r=>Array.from(r.text,c=>[c,r.bold,r.italic,r.fontSize,r.asciiFont,r.eastAsiaFont,r.color,r.underlineStyle]));
  const clean=w=>w.blocks[4].text===original.text&&!w.blocks[4].runs.some(r=>r.href||r.linkTip);
  const linked=w=>{
    const runs=w.blocks[4].runs;
    return w.blocks[4].text===original.text && runs.filter(r=>r.href===url&&r.linkTip===hint).map(r=>r.text).join('')===text
      && !runs.at(-1).href&&!runs.at(-1).linkTip;
  };
  assert.equal(await open(0,text.length,'插入超链接'),text);
  await type(field('网址'),url);
  assert.equal(await read(field('要显示的文字'),'value'),text);
  await click(form+' '+button('屏幕提示…'));await type(field('屏幕提示'),hint);
  await shot('top-145-range');
  await click(form+' button[type=submit]:enabled');
  await until(async()=>linked(await word()),'link spans bold and regular but not the following characters');
  await roundtrip(clean,linked);
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.ok(linked(final));
  assert.deepEqual(styles(final.blocks[4]),styles(original));
  await click('button.document-mode[aria-label="编辑"]');
  const cursor=(await status()).cursor;
  await open(text.length,text.length,'插入超链接');
  assert.equal(await read(field('网址'),'value'),'');
  assert.equal(await read(form+' button[type=submit]','disabled'),true);
  await shot('top-145-end');await exit(form);
  await open(text.length-1,text.length-1,'编辑超链接');
  assert.equal(await read(field('网址'),'value'),url);
  assert.equal(await read(field('要显示的文字'),'value'),text);
  await click(form+' '+button('屏幕提示…'));
  assert.equal(await read(field('屏幕提示'),'value'),hint);
  assert.equal((await status()).cursor,cursor);
  await shot('top-145-inside');await click(form+' '+button('删除链接'));
  await until(async()=>clean(await word()),'link removed, original text kept');
  await roundtrip(linked,clean);
  await saveDocument();await reopenSavedOffice(name,p);
  const cleared=await word();
  assert.ok(clean(cleared));
  assert.deepEqual(styles(cleared.blocks[4]),styles(original));
  await shot('top-145-cleared');
  record('top-selection-link',name,{text,url,hint,linked:final.blocks[4].runs,removed:cleared.blocks[4].runs});
  passed('DOCX-T-145 selected line, tip, preserved styles, exclusive end, edit, unlink and both roundtrips');
}

export async function checkDocxTopScript(context){await verifyScript(context,localWordFixtures[0])}
export async function checkDocxTopScriptMixed(context){await verifyScript(context,mixedFontFixtures[0])}
async function verifyScript(context,file){
  const {passed,shot,until,call,saveDocument,reopenSavedOffice,evaluate}=context;
  const {name,p,click,select,word,roundtrip,record,idle,press}=await setup(context,file);
  const original=(await word()).blocks[4], offset=10;
  const prefix=original.text.slice(0,offset),suffix=original.text.slice(offset);
  const text=w=>w.blocks[4].text;
  const positions=w=>w.blocks[4].runs.flatMap(r=>Array.from(r.text,c=>[c,r.fontSize,r.verticalAlign||'baseline']));
  const check=(w,position,tail='')=>text(w)===prefix+'H2'+tail+suffix&&JSON.stringify(positions(w).slice(offset,offset+2+tail.length))===
    JSON.stringify([['H',11,'baseline'],['2',11,position],...Array.from(tail,c=>[c,11,'baseline'])]);
  const baseline=w=>check(w,'baseline'),sup=w=>check(w,'superscript'),sub=w=>check(w,'subscript');
  await click(tab('home'));await select(p,p,offset,offset);
  await call('Input.insertText',{text:'H2'});
  await until(async()=>baseline(await word()),'type two plain characters');
  await until(async()=> (await evaluate('document.querySelector('+JSON.stringify(p)+').textContent')).includes(prefix+'H2'),'typed text painted before selecting the digit');
  const apply=async(main,option,was,now)=>{
    assert.equal(await select(p,p,offset+1,offset+2),'2');
    await click(action(main)+':enabled');
    if(option){
      const menuItems=()=>evaluate(`Array.from(document.querySelector('[role=menuitem][aria-label="下标"]').closest('[role=menu]').querySelectorAll('[role^=menuitem]'),item=>item.ariaLabel)`);
      assert.deepEqual(await menuItems(),['上标','下标']);
      if(file===mixedFontFixtures[0]){
        const checkKey=async (key,code,expected)=>{
          await press(key,key,code);
          assert.equal(await evaluate('document.activeElement.ariaLabel'),expected);
        };
        await checkKey('Home',36,'上标');
        await checkKey('ArrowDown',40,'下标');
        await checkKey('End',35,'下标');
        await shot('top-044-position');
        // Native button activation uses the Enter keypress following keydown.
        const enter={key:'Enter',code:'Enter',windowsVirtualKeyCode:13};
        await call('Input.dispatchKeyEvent',{...enter,type:'keyDown',text:'\r',unmodifiedText:'\r'});
        await call('Input.dispatchKeyEvent',{...enter,type:'keyUp'});
      }else{
        await shot('top-044-position');
        await click('[role=menuitem][aria-label="'+option+'"]');
      }
    }
    await until(async()=>now(await word()),'only the digit changes position');
    await roundtrip(was,now);
  };
  await apply('上标',null,baseline,sup);
  await shot('top-043-superscript');
  await apply('上下标选项','下标',sup,sub);
  await shot('top-044-subscript');
  assert.equal(await evaluate('document.querySelector(".word-command-split [aria-label=上下标选项]").previousElementSibling.ariaLabel'),'下标');
  await apply('下标',null,sub,baseline);
  await apply('下标',null,baseline,sub);
  await select(p,p,offset+2,offset+2);await click(action('下标'));
  await idle();
  await call('Input.insertText',{text:'O'});
  const formula=w=>check(w,'subscript','O');
  await until(async()=>formula(await word()),'O resumes baseline without rewriting the digit');
  await roundtrip(sub,formula);
  await saveDocument();await reopenSavedOffice(name,p);
  const result=await word();
  assert.ok(formula(result));
  await shot('top-044-restored');
  record('top-script',name,{offset,position:positions(result).slice(offset,offset+3)});
  passed('DOCX-T-043-044 H2O digit, mutual exclusion, last command, baseline typing and reopening');
}

export async function checkDocxTopSectionMargins(context){
  const {passed,shot,evaluate,until,saveDocument,reopenSavedOffice}=context;
  const {name,click,select,clickGlyph,word,record,status,observe,press,roundtrip}=await setup(context,localWordFixtures[1]);
  const input=i=>'.word-centimeters input[aria-label="'+'上下左右'[i]+'（厘米）"]';
  const original=await word();
  const values=async()=>Promise.all([0,1,2,3].map(i=>evaluate('document.querySelector('+JSON.stringify(input(i))+').valueAsNumber')));
  const readMargins=(w,i)=>['top','bottom','left','right'].map(key=>Number((w.sections[i].pageLayout.margins[key]*2.54/72).toFixed(2)));
  const left='.document-body p[data-paragraph="'+original.blocks[0].id+'"]';
  const right='.document-body p[data-paragraph="'+original.blocks[3].id+'"]';
  await clickGlyph(right,1);
  await click(tab('layout'));
  const start=readMargins(original,0),end=readMargins(original,1);
  assert.deepEqual(await values(),end);
  const target=end.slice();target[0]=Number((target[0]+.10).toFixed(2));
  await click(input(0));await press('ArrowUp','ArrowUp',38);
  const changed=w=>readMargins(w,1)[0]===target[0]&&readMargins(w,0)[0]===start[0];
  await until(async()=>changed(await word()),'only section two is changed');
  await roundtrip(w=>readMargins(w,1)[0]===end[0],changed);
  const at=async(p,expected)=>{
    await clickGlyph(p,1);
    for(let i=0;i<4;i++)await observe(input(i)+':enabled');
    assert.deepEqual(await values(),expected);
  };
  const cursor=(await status()).cursor;
  await at(right,target);
  for(const reverse of [true,false]){
    const text=await select(left,right,0,14,reverse);
    assert.ok(text.includes('West intake')&&text.includes('East feeder'));
    for(let i=0;i<4;i++)await observe(input(i)+':disabled');
    await shot('top-160-cross-'+reverse);
    await at(reverse?left:right,reverse?start:target);
  }
  assert.equal((await status()).cursor,cursor);
  await saveDocument();await reopenSavedOffice(name,left);
  const final=await word();
  assert.deepEqual(readMargins(final,0),start);
  assert.deepEqual(readMargins(final,1),target);
  assert.deepEqual(final.blocks.map(p=>p.text),original.blocks.map(p=>p.text));
  record('top-section-margins',name,{start,end,target});
  passed('DOCX-T-160 two distinct sections, reverse and forward selection, reactivation and persistence');
}

export const noteFlowFixtures=['docx-12-footnotes-across-pages.docx','docx-52-caption-note-register.docx'];
async function checkNoteFlow(context,foot){
  const {passed,shot,evaluate,until,mouseClick,resize,saveDocument,reopenSavedOffice}=context;
  const {word,record,observe,scenario,select,clickGlyph,history,status,typing}=localDocxDriver(context);
  const kind=foot?'footnote':'endnote', name=noteFlowFixtures[foot?0:1];
  const collection=kind+'s',other=foot?'endnotes':'footnotes';
  const command=foot?'插入脚注':'插入尾注',text=foot?'脚注验证':'尾注验证';
  await resize(1760,980);await scenario(name);
  const original=await word();
  const p='.document-body p[data-paragraph="'+original.blocks[1].id+'"]';
  const before=(await status()).cursor;
  const added=w=>w[collection].find(n=>!original[collection].some(e=>e.id===n.id));
  const changed=w=>added(w)?.text?.includes(text);
  await clickGlyph(p,5);await select(p,p,5,5);
  await mouseClick(tab('reference'));await observe(action(command)+':enabled');
  await mouseClick(action(command));
  await until(async()=>!!added(await word()),command);
  const note=added(await word()),key=kind+':'+note.id;
  const ref='[data-word-note-ref="'+key+'"]',back='[data-word-note-back="'+key+'"]';
  assert.equal(note.paragraphId,original.blocks[1].id);
  const placement=()=>evaluate('(()=>{const marker=document.querySelector('+JSON.stringify(ref)+'),back=document.querySelector('+JSON.stringify(back)+');'+
    'const page=el=>Number(el.closest("[data-document-page]").dataset.documentPage);'+
    'return {marker:marker.textContent,number:back.textContent,page:page(marker),notePage:page(back),last:page([...document.querySelectorAll(".document-body .office-page")].at(-1)),align:getComputedStyle(marker).verticalAlign}})()');
  await until(()=>evaluate('getSelection()?.anchorNode?.parentElement?.closest("[data-word-note-key]")?.dataset.wordNoteKey==='+JSON.stringify(key)),'caret in new note');
  const pos=await placement();
  const continuation=async()=>{
    if(!foot)return null;
    const info=await evaluate(`(()=>{
      const entries=[...document.querySelectorAll('[data-word-note-key="footnote:2"]')];
      return {pages:entries.map(n=>Number(n.closest('[data-document-page]').dataset.documentPage)),
        continued:entries.filter(n=>n.hasAttribute('data-word-footnote-continuation')).length,
        text:entries.map(n=>n.querySelector('.word-note-content').textContent).join('')};
    })()`);
    assert.ok(new Set(info.pages).size>1&&info.continued>0);
    for(const text of ['START-OF-LONG-NOTE.','END-OF-LONG-PARAGRAPH.','Continuation paragraph 5.','END-OF-LONG-NOTE.']){
      assert.equal(info.text.split(text).length,2,text);
    }
    return {pages:info.pages,continued:info.continued,length:info.text.length};
  };
  const longNote=await continuation();
  assert.equal(pos.align,'super');
  assert.equal(pos.marker,foot?'1':'i');
  assert.ok(pos.marker&&pos.marker===pos.number);
  assert.equal(pos.notePage,foot?pos.page:pos.last);
  await shot('top-'+kind+'-focus');
  await typing(text);
  await until(async()=>changed(await word()),'new note accepts Chinese');
  assert.equal((await status()).cursor,before+2);
  await history('撤销');await until(async()=>!!added(await word())&&!changed(await word()),'undo note typing');
  await history('撤销');await until(async()=>!added(await word())&&(await status()).cursor===before,'undo note creation');
  assert.deepEqual((await word())[collection],original[collection]);
  await until(()=>evaluate('!document.querySelector('+JSON.stringify(ref+','+back)+')'),'marker and note body removed on undo');
  await history('重做');await until(async()=>!!added(await word())&&!changed(await word()),'redo note creation');
  await history('重做');await until(async()=>changed(await word()),'redo note input');
  await until(()=>evaluate('document.querySelector('+JSON.stringify(back)+')?.parentElement.textContent.includes('+JSON.stringify(text)+')'),'note text rendered on redo');
  await evaluate('document.querySelector('+JSON.stringify(back)+').scrollIntoView({block:"center"})');
  await mouseClick(back);
  await until(()=>evaluate('document.activeElement.dataset.wordNoteRef==='+JSON.stringify(key)),'back to matching marker');
  await shot('top-'+kind+'-reference');
  await saveDocument();await reopenSavedOffice(name,p);
  const result=await word();
  assert.ok(changed(result));
  assert.equal(added(result).paragraphId,original.blocks[1].id);
  assert.equal(result.blocks[1].text,original.blocks[1].text);
  assert.deepEqual(result[other].map(r=>[r.id,r.text]),original[other].map(r=>[r.id,r.text]));
  for(const old of original[collection])assert.equal(result[collection].find(n=>n.id===old.id)?.text,old.text);
  const reopened=await placement();
  assert.equal(reopened.align,'super');
  assert.deepEqual(await continuation(),longNote);
  assert.equal(reopened.marker,pos.marker);
  assert.equal(reopened.notePage,foot?reopened.page:reopened.last);
  await shot('top-'+kind+'-reopened');
  record('top-'+kind+'-flow',name,{key,pos,reopened,text,longNote});
  passed(foot?'DOCX-T-211 footnote input, marker and backlink with two-step history':'DOCX-T-214 endnote last page, independent collection and two-step history');
}
export async function checkDocxTopFootFlow(context){await checkNoteFlow(context,true)}
export async function checkDocxTopEndFlow(context){await checkNoteFlow(context,false)}

export const countExtraFixtures=['docx-71-spillway-textbox-dispatch.docx','docx-52-caption-note-register.docx',
  'docx-81-spillway-review-count-and-anchors.docx','docx-25-relief-valve-review.docx'];
export async function checkDocxTopCountExtras(context){
  const {passed,shot,resize,mouseClick,evaluate,until}=context;
  const {observe,word,clickGlyph,scenario,status,record,press}=localDocxDriver(context);
  await resize(1760,980);
  const form='dialog.word-count-panel[open]';
  const bar=()=>evaluate('document.querySelector(".word-count-status").textContent');
  const values=()=>evaluate('Array.from(document.querySelectorAll("[data-word-count]"),el=>Number(el.textContent.replace(/,/g,"")))');
  const toggle=form+' input[type=checkbox]';
  for(const [i,name] of countExtraFixtures.entries()){
    if(i)await context.toggleMax(false);
    await scenario(name);
    const source=await word();
    const before=(await status()).cursor;
    const p='.document-body p[data-paragraph="'+source.blocks[1].id+'"]';
    await clickGlyph(p,2);
    await mouseClick(tab('review'));await observe(action('字数统计'));
    const initial=await bar();
    await mouseClick(action('字数统计'));await observe(form);
    if(i===1)assert.equal(initial,'正文词数 72');
    const extra=i?[...source.footnotes,...source.endnotes].map(n=>n.text):
      source.blocks.flatMap(b=>b.runs?.flatMap(r=>r.image?.box?.paragraphs?.map(p=>p.text)||[])||[]);
    assert.equal(extra.length,[6,3,0,0][i]);
    if(i===3)assert.ok(source.revisions.length&&source.comments.length);
    const expectedWords=extra.reduce((sum,line)=>sum+line.trim().split(/\s+/u).length,0);
    const marks=i?extra.length:0;
    const expected=[0,expectedWords,extra.join('').replaceAll(' ','').length+marks,extra.join('').length+marks,extra.length,expectedWords,0];
    const full=await values();
    if (i===1) {
      assert.deepEqual(full,[1,72,420,478,17,72,0]);
      const placement=await evaluate(`(()=>{
        const ref=document.querySelector('[data-word-note-ref="endnote:7"]');
        const back=document.querySelector('[data-word-note-back="endnote:7"]');
        const end=back.closest('[data-word-note-key]');
        const sheet=ref.closest('[data-document-page]');
        const last=ref.closest('p').getBoundingClientRect();
        const foot=sheet.querySelector('.word-page-notes').getBoundingClientRect();
        const box=end.getBoundingClientRect();
        return [ref.textContent,back.textContent,sheet.contains(end),
          box.top>=last.bottom-.5,box.bottom<=foot.top+.5,!!end.previousElementSibling?.matches('[data-word-note-separator]')];
      })()`);
      assert.deepEqual(placement,['i','i',true,true,true,true]);
    }
    await mouseClick(toggle);
    const body=await values();
    const delta=full.map((n,j)=>n-body[j]);
    assert.ok(body[1]>0);
    assert.deepEqual(delta,expected);
    assert.equal(await bar(),initial);
    await shot('top-237-body-'+i);
    await mouseClick(toggle);
    assert.deepEqual(await values(),full);
    assert.equal(await bar(),initial);
    await shot('top-237-extras-'+i);
    await mouseClick(toggle);
    assert.deepEqual(await values(),body);
    assert.equal(await bar(),initial);
    await press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector("dialog.word-count-panel")'),'exit statistics');
    assert.equal((await status()).cursor,before);
    assert.deepEqual((await word()).blocks,source.blocks);
    record('top-count-extra-'+i,name,{full,body,delta,initial,extra});
  }
  passed('DOCX-T-237 isolated extras counts for text boxes, notes and reference marks');
}

export async function checkDocxTopRibbon(context){
  const {shot,passed,evaluate,resize,mousePoint,call,until}=context;
  const {p,word,click,name,status,select,record,press,observe,idle}=await setup(context);
  const source=await word(),cursor=(await status()).cursor;
  const selection=await select(p,p,0,14,true);
  const all=['home','insert','layout','reference','review','view','tools'];
  const measurements=[];
  const inBounds=async selector=>{
    const bounds=await evaluate('(()=>{const b=document.querySelector('+JSON.stringify(selector)+')?.getBoundingClientRect();'+
      'return b&&[b.x,b.y,b.width,b.height,innerWidth-b.right,innerHeight-b.bottom]})()');
    assert.ok(bounds&&bounds[2]>0&&bounds[3]>0&&bounds.every(v=>v>=-1),selector+' bounds '+bounds);
  };
  const popup='.office-group-popup';
  const snapshot=()=>evaluate(`(()=>{
    const ribbon=document.querySelector('.document-ribbon:not([hidden])');
    const dock=ribbon.closest('.dock').getBoundingClientRect();
    const usable=e=>!e.closest('[inert]')&&e.offsetWidth>0&&getComputedStyle(e).visibility==='visible';
    const rect=e=>{
      const r=e.getBoundingClientRect();
      return [r.x,r.y,r.width,r.height].map(Math.round);
    };
    const tabs=[...ribbon.querySelectorAll('[data-office-tab]')];
    const active=tabs.filter(e=>e.ariaSelected==='true');
    const groups=[...ribbon.querySelectorAll('.office-group-slot')].map(g=>({
      name:g.querySelector('[role=group]')?.ariaLabel,rect:rect(g),mode:g.dataset.officeGroup,
      buttons:[...g.querySelectorAll('button[aria-label],input[aria-label]')].filter(usable).map(b=>[b.ariaLabel,...rect(b)])
    }));
    const clipped=[...ribbon.querySelectorAll('.word-command-split > button:first-child')].filter(usable).filter(b=>{
      const label=b.querySelector('.office-action-label');
      if(!label||!usable(label)) return false;
      const r=b.getBoundingClientRect(),l=label.getBoundingClientRect();
      return l.x<r.x-1||l.right>r.right+1;
    }).map(b=>[b.ariaLabel,...rect(b)]);
    return {clipped,dock:[dock.left,dock.right,dock.width],active:active.map(t=>t.dataset.officeTab),
      visible:tabs.filter(usable).map(t=>t.dataset.officeTab),all:tabs.map(t=>t.ariaLabel),
      top:rect(document.querySelector('.document-body'))[1],
      more:usable(ribbon.querySelector('.office-group-overflow')),groups};
  })()`);
  for(const width of [1760,1440,1280,464]){
    await resize(width,980);await idle();
    if(width===464){
      await until(async()=>(await snapshot()).dock[2]===416,'416 pixel dock');
      await click(action('更多选项卡'));
      await shot('top-016-all-tabs');
      await click('[role=menuitem][aria-label="开发工具"]');
      const last=await snapshot();
      assert.deepEqual(last.active,['developer']);
      assert.ok(last.visible.includes('developer'));
      await shot('top-016-developer');
      await click(ribbon+' .office-group-trigger[aria-label="内容控件"]');
      await inBounds(popup);
      await shot('top-017-compact');
      await press('Escape','Escape',27);
      await until(()=>evaluate('!document.querySelector(".office-group-popup")'),'compact menu dismissed');
      measurements.push({width,...last});
      await click(action('更多选项卡'));await click('[role=menuitem][aria-label="开始"]');
    }
    const top=await snapshot();
    for(const id of width===464?['home']:[...all,'home']){
      await click(tab(id));
      const result=await snapshot();
      assert.deepEqual(result.active,[id]);
      assert.deepEqual(result.clipped,[],JSON.stringify({width,id,clipped:result.clipped}));
      assert.ok(result.visible.includes(id));
      assert.equal(result.top,top.top);
      for(const group of result.groups.filter(g=>g.mode!=='hidden')){
        const [x,,w]=group.rect;
        assert.ok(x>=result.dock[0]-1&&x+w<=result.dock[1]+1,JSON.stringify({width,id,group}));
      }
      measurements.push({width,...result});
      if(width===1760&&id!=='home'||id==='home'&&!measurements.slice(0,-1).some(m=>m.width===width&&m.active[0]==='home'))await shot('top-014-'+width+'-'+id);
    }
    if(width===464){
      await click(action('更多功能组'));await observe('[role=menuitem]');
      await shot('top-017-overflow');
      await click('[role=menuitem][aria-label="编辑"]');
      await inBounds(popup);
      await click(popup+' '+button('查找替换选项'));
      await observe('[role=menuitem]');
      await inBounds('[role=menu]');
      await shot('top-017-submenu');
      await press('Escape','Escape',27);
      if(await evaluate('!!document.querySelector(".office-group-popup")'))await press('Escape','Escape',27);
      await click(action('更多功能组'));
      await click('[role=menuitem][aria-label="编辑"]');
      await inBounds(popup);
    }
  }
  await resize(1760,980);await idle();
  await until(()=>evaluate('!document.querySelector(".office-group-popup")'),'resizing restores inline controls');
  await mousePoint(action('查找替换选项'));
  assert.equal(await evaluate('document.querySelectorAll(".document-ribbon:not([hidden]) button[aria-label=查找替换选项]").length'),1);
  const pos=await mousePoint(tab('home'));
  for(const clickCount of [1,2])for(const type of ['mousePressed','mouseReleased']){
    await call('Input.dispatchMouseEvent',{type,...pos,button:'left',buttons:type==='mousePressed'?1:0,clickCount});
  }
  await observe(action('展开功能区')+'[aria-expanded=false]');
  await shot('top-015-collapsed');
  const paperPosition=()=>evaluate('(()=>{const page=document.querySelector(".document-body");return [page.getBoundingClientRect().top,page.scrollTop]})()');
  const folded=await paperPosition();
  await click(tab('home'));
  await observe(action('固定功能区')+'[aria-expanded=true]');
  assert.deepEqual(await paperPosition(),folded);
  await shot('top-015-peek');
  await click(action('字体设置'));
  await observe('dialog.word-settings[open]');
  await press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector("dialog.word-settings")'),'font dialog cancelled');
  assert.equal(await evaluate('getSelection().toString()'),selection);
  await press('Escape','Escape',27);
  await observe(action('展开功能区')+'[aria-expanded=false]');
  await click(tab('insert'));
  await observe(action('固定功能区')+'[aria-expanded=true]');
  await context.mouseClick(p);
  await observe(action('展开功能区')+'[aria-expanded=false]');
  await click(tab('home'));await click(action('固定功能区'));
  await observe(action('折叠功能区')+'[aria-expanded=true]');
  await select(p,p,0,14,true);
  assert.equal(await evaluate('getSelection().toString()'),selection);
  assert.equal(await evaluate('getSelection().direction'),'backward');
  assert.equal((await status()).cursor,cursor);
  assert.deepEqual((await word()).blocks,source.blocks);
  record('top-ribbon',name,{selection,measurements});
  passed('DOCX-T-014-017-404-405 tab clicks at three widths, 416 Dock, real double click and reverse selection');
}

export async function checkDocxTopSizeSteps(context) {
  const {until,passed,shot,saveDocument,reopenSavedOffice,resize}=context;
  const {word,line,history,clickGlyph,typing,select,record,scenario,observe,status,press}=localDocxDriver(context);
  const [name]=topSizeFixtures;
  await resize(1760,980);
  await scenario(name);
  const p=line('E0000002');
  await clickGlyph(p,13);
  const initial=(await word()).blocks[2],offset=initial.text.indexOf('transferred')+2;
  assert.equal(initial.text[offset],'a');
  const sizes=w=>w.blocks[2].runs.flatMap(r=>Array.from(r.text,()=>r.fontSize));
  const steps=[];
  const at=async size=>{
    await until(async()=>sizes(await word())[offset]===size,'size '+size);
    const rendered=await until(()=>context.evaluate(`(()=>{
      let offset=${offset};
      for(const b of document.querySelectorAll(${JSON.stringify(p)})){
        const w=document.createTreeWalker(b,NodeFilter.SHOW_TEXT);
        while(w.nextNode()){
          const n=w.currentNode,run=n.parentElement.closest('.word-run');
          if(!run)continue;
          if(offset>=n.length){offset-=n.length;continue}
          const pixels=parseFloat(getComputedStyle(n.parentElement).fontSize);
          if(n.data[offset]!=='a'||Math.abs(pixels*0.75-${size})>0.02)return false;
          return {pixels,height:b.getBoundingClientRect().height,page:b.closest("[data-document-page]")?.dataset.documentPage};
        }
      }
      return false;
    })()`),'paper catches up with '+size+'pt');
    steps.push({size,cursor:(await status()).cursor,rendered});
  };
  const click=async selector=>{
    await observe(selector);await context.mouseClick(selector);
    await context.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  };
  const combo=ribbon+' input[aria-label="字号"]',query='.word-font-combo-menu input';
  const choose=async (value,end='Enter')=>{
    await select(p,p,offset,offset+1,true);
    await click(combo+':enabled');await observe(query);
    await typing(value);await press(end,end,{Enter:13,Escape:27,Tab:9}[end]);
  };
  const step=async (up,size)=>{
    await select(p,p,offset,offset+1,true);
    await click(action(up?'增大字号':'减小字号')+':enabled');
    await at(size);
  };
  await click(tab('home'));
  const start=(await status()).cursor;
  const limit='dialog.word-size-limit[open]';
  const dismissLimit=async (id,escape=false)=>{
    await observe(limit);
    assert.match(await context.evaluate('document.querySelector("dialog.word-size-limit").textContent'),/1638/);
    await shot(id);
    if (escape) await press('Escape','Escape',27);
    else await click(limit+' button[aria-label="确定"]');
    await until(()=>context.evaluate('!document.querySelector("dialog.word-size-limit")'),'dismiss size limit');
    assert.equal(await context.evaluate('getSelection().toString()'),'a');
    assert.equal(await context.evaluate('getSelection().direction'),'backward');
  };
  for (const invalid of ['0','1639']) {
    await choose(invalid);
    await dismissLimit('top-031-invalid-'+invalid,invalid==='1639');
    assert.equal((await status()).cursor,start);
  }
  await choose('一号','Escape');await at(11);
  await choose('10.5','Tab');await at(11);
  assert.equal((await status()).cursor,start);
  await choose('一号');await at(26);
  await step(false,24);await step(true,26);
  await choose('10.5');await at(10.5);
  await step(false,10);await step(true,10.5);await step(true,11);
  await choose('1');await at(1);
  for (const upper of [false,true]){
    if (upper) {await choose('1638');await at(1638)}
    const cursor=(await status()).cursor;
    await step(upper,upper?1638:1);
    assert.equal((await status()).cursor,cursor);
    await dismissLimit(upper?'top-033-upper':'top-034-lower');
    if (!upper) await step(true,2);
  }
  await step(false,1630);await step(true,1638);
  await history('撤销');await at(1630);
  await history('重做');await at(1638);
  await choose('401');await at(401);
  await shot('top-034-above-400');
  await choose('14');await at(14);
  for(const size of [16,18,20,22,24,26,28,30,36,48,56,72,96,100,110])await step(true,size);
  await choose('11');await at(11);await step(false,10.5);
  await history('撤销');await at(11);await history('重做');await at(10.5);
  await saveDocument();await reopenSavedOffice(name,p);
  const w=await word();
  assert.equal(w.blocks[2].text,initial.text);
  assert.deepEqual(sizes(w),Array.from(initial.text,(_,i)=>i===offset?10.5:11));
  await shot('top-031-034-reopened');
  record('top-size-steps',name,{offset,steps});
  passed('DOCX-T-031-033-034 point size, limits, cancel, tab, undo, redo and reopen');
}

export async function checkDocxTopFindOptions(context) {
  const {mouseClick,resize,shot,evaluate,passed,until,saveDocument,reopenSavedOffice}=context;
  const {scenario,word,line,clickGlyph,typing,press,status,roundtrip,observe,record,select}=localDocxDriver(context);
  const [name]=topFindFixtures;
  await resize(1760,980);
  await scenario(name);
  const p=line('00005003'),title=line('00005001');
  const start=(await status()).cursor;
  const text='Cross left: valve // valve // valve.';
  const changedText=text.replace('valve','pump');
  const original=await word();
  assert.equal(original.blocks[2].text,text);
  const d='dialog.word-advanced-find[open] ';
  const field=label=>d+'[aria-label="'+label+'"]';
  const dialog=d.trim(),go=d+'.word-find-goto:not([hidden])';
  const click=async selector=>{await observe(selector);await mouseClick(selector)};
  const read=(s,prop)=>evaluate('document.querySelector('+JSON.stringify(s)+')?.'+prop);
  const quit=async s=>{
    await press('Escape','Escape',27);
    await until(()=>evaluate('!document.querySelector('+JSON.stringify(s)+')'),'close '+s);
  };
  const mac=await evaluate('navigator.platform.startsWith("Mac")');
  const mod=mac?4:2;
  const enter=async (label,value)=>{
    await click(field(label));
    await context.call('Input.dispatchKeyEvent',{type:'keyDown',key:'a',code:'KeyA',windowsVirtualKeyCode:65,modifiers:mod,commands:['selectAll']});
    await context.call('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',windowsVirtualKeyCode:65,modifiers:mod});
    await typing(value);
    assert.equal(await read(field(label),'value'),value);
  };
  const counts=[];
  const expectCount=async n=>{
    const count=await read(d+'[data-word-find-count]','dataset.wordFindCount');
    assert.equal(count,String(n));
    counts.push(n);
  };
  const menu=async label=>{
    await click(action('查找替换选项'));
    await observe('[role="menuitem"][aria-label="查找"]');
    const items=await evaluate('Array.from(document.querySelectorAll(\'[role="menuitem"][aria-label="查找"]\')[0].closest(\'[role="menu"]\').querySelectorAll(\'[role="menuitem"]\'),n=>[n.getAttribute("aria-label"),n.querySelector("kbd")?.textContent])');
    assert.deepEqual(items,[['查找',mac?'⌘F':'Ctrl+F'],['替换',mac?'⌃H':'Ctrl+H'],['定位',mac?'⌘G':'Ctrl+G']]);
    await click('[role=menuitem][aria-label="'+label+'"]');
  };
  await clickGlyph(title,1);
  await click(tab('home'));
  await menu('查找');
  await observe(dialog);
  await enter('查找内容','valve');
  await click(d+'details:first-of-type summary');
  assert.equal(await read(field('查找方向'),'value'),'all');
  assert.equal(await read(field('区分全半角'),'checked'),true);
  await expectCount(7);
  await click(field('全字匹配'));await expectCount(6);
  await click(field('词首'));await click(field('词尾'));await expectCount(6);
  for(const label of ['词首','词尾','全字匹配'])assert.equal(await read(field(label),'checked'),true);
  await click(field('全字匹配'));await click(field('词尾'));await expectCount(7);
  await click(field('区分大小写'));await expectCount(4);
  await click(field('使用通配符'));await expectCount(4);
  for (const label of ['区分大小写','区分全半角','全字匹配','词首','词尾']) {
    assert.equal(await read(field(label),'disabled'),true);
    assert.equal(await read(field(label),'checked'),false);
  }
  for(const label of ['忽略标点','忽略空格'])assert.equal(await read(field(label),'disabled'),false);
  await enter('查找内容','V?lve');await expectCount(3);
  await shot('top-110-wildcard');
  await click(field('使用通配符'));
  for(const label of ['区分大小写','区分全半角'])assert.equal(await read(field(label),'checked'),false);
  await click(field('区分全半角'));
  await enter('查找内容','valve');await expectCount(7);
  await quit(dialog);
  await menu('定位');await observe(go);
  assert.equal(await read(go+' [name=kind]','value'),'page');
  const number=go+' [name=value]';
  assert.equal(await evaluate('document.activeElement.name'),'value');
  await typing('1');
  assert.equal(await read(number,'value'),'1');
  await press('Enter','Enter',13);
  await shot('top-109-enter');
  assert.match(await read(go+' output','textContent'),/^P1 · /u,'go to page 1 without dismissing the window');
  await shot('top-109-locate');
  await click(d+'.word-settings-tabs '+button('查找'));
  assert.equal(await read(field('查找内容'),'value'),'valve');
  await click(d+'.word-settings-tabs '+button('定位'));
  assert.equal(await read(number,'value'),'1');
  await typing('5555');
  assert.equal(await read(number,'value'),'5555');
  await quit(dialog);
  for(const [key,mode] of [['f','查找'],['h','替换'],['g','定位']]) {
    await clickGlyph(p,1);
    await press(key,'Key'+key.toUpperCase(),key.toUpperCase().charCodeAt(0),key==='h'?2:mod);
    if(mode==='定位') {
      await observe(go);
      assert.equal(await read(number,'value'),'1','a cancelled page number is not remembered');
      await quit(dialog);
      continue;
    }
    await observe(d+'.word-settings-tabs '+button(mode)+'[aria-pressed=true]');
    assert.equal(await read(field('查找内容'),'value'),'valve','shortcut '+key+' recalls the previous query');
    await quit(dialog);
  }
  const first=line('00005002');
  assert.equal(await select(first,first,0,5,true),'Valve');
  assert.equal(await evaluate('getSelection().toString()'),'Valve','the new paper selection survives closing Locate');
  await menu('替换');await observe(dialog);
  assert.equal(await read(field('查找方向'),'value'),'down');
  assert.equal(await read(field('查找内容'),'value'),'Valve');
  assert.equal(await read(field('查找内容'),'selectionStart'),0);
  assert.equal(await read(field('查找内容'),'selectionEnd'),5);
  await shot('top-109-prefill');
  await enter('查找内容','valve');
  await quit(dialog);
  await clickGlyph(title,1);
  await menu('替换');await observe(dialog);
  assert.equal(await read(field('查找内容'),'value'),'valve');
  await enter('替换为','pump');
  await expectCount(7);
  for(let i=0;i<4;i++)await click(field('下一处匹配'));
  const active=d+'.word-find-hit[aria-selected=true]';
  assert.ok(await read(active,'matches(":nth-child(4)")'));
  await shot('top-112-fourth');
  assert.equal((await status()).cursor,start);
  await click(field('替换所选'));
  await until(async()=> (await word()).blocks[2].text===changedText,'replace fourth match');
  await observe(d+'[data-word-find-count="6"]');
  await observe(active);
  await expectCount(6);
  assert.equal(await read(active,'matches(":nth-child(4)")'),true);
  assert.equal((await status()).cursor,start+1);
  const selected=()=>evaluate('(()=>{const s=getSelection(),n=s.anchorNode?.parentElement?.closest("p[data-paragraph]");if(!n||!s.rangeCount)return [];const r=s.getRangeAt(0).cloneRange();r.setStart(n,0);return [n.dataset.paragraph,r.toString().length-s.toString().length,s.toString()]})()');
  const next=['word:para:00005003',changedText.indexOf('valve'),'valve'];
  assert.deepEqual(await selected(),next);
  await click(d+'.word-settings-tabs '+button('查找'));
  assert.equal(await read(field('查找内容'),'value'),'valve');
  await expectCount(6);
  await shot('top-112-return');
  await quit(dialog);
  await until(()=>evaluate('!CSS.highlights.has("echo-word-find")&&!CSS.highlights.has("echo-word-find-all")'),'search highlights removed');
  assert.deepEqual(await selected(),next);
  const changed=w=>w.blocks[2].text===changedText && w.blocks[2].runs.every(r=>r.fontSize===11&&(r.asciiFont??r.fontFamily)==='Cambria')
    && w.blocks.every((b,i)=>i===2||b.text===original.blocks[i].text);
  assert.ok(changed(await word()));
  await roundtrip(w=>w.blocks[2].text===text,changed);
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(changed(await word()));
  await shot('top-112-50-reopened');
  record('top-find-options',name,{counts,text,changedText,next});
  passed('DOCX-T-109/110/112 menu, shortcuts, option dependencies and single replacement on sample 50');
}

export async function checkDocxTopSizeMenu(context) {
  const {mouseClick,resize,shot,evaluate,passed,until,saveDocument,reopenSavedOffice}=context;
  const {scenario,word,line,clickGlyph,press,status,roundtrip,observe,record,select}=localDocxDriver(context);
  const [name]=topSizeFixtures;
  await resize(1760,980);
  await scenario(name);
  const p=line('E0000002'),other=line('E0000001'),combo=ribbon+' input[aria-label="字号"]';
  const size=()=>evaluate('document.querySelector('+JSON.stringify(combo)+').value');
  const menu='.word-font-combo-menu',q=menu+' input';
  const open=async()=>{
    await select(p,p,13,14,true);
    await until(()=>evaluate('getSelection().toString()==="a"'),'one selected glyph');
    await mouseClick(combo);
    await observe(q);
  };
  const sample=await word();
  const sizes=w=>w.blocks[2].runs.flatMap(r=>Array.from(r.text,()=>r.fontSize));
  const single=(w,n)=>w.blocks[2].text===sample.blocks[2].text&&sizes(w).every((v,i)=>v===(i===13?n:11));
  const choose=async(which)=>{
    const old=(await status()).cursor;
    await press('Enter','Enter',13);
    await until(async()=>single(await word(),which)&&(await status()).cursor===old+1,'one size from the list, '+which);
    await until(()=>evaluate('!document.querySelector(".word-font-combo-menu")'),'dismiss sizes');
  };
  await clickGlyph(p,13);
  await mouseClick(tab('home'));
  await open();
  const options=await evaluate('Array.from(document.querySelectorAll(".word-font-combo-menu [role=option]"),o=>o.textContent.trim())');
  const named=['初号','小初','一号','小一','二号','小二','三号','小三','四号','小四','五号','小五','六号','小六','七号','八号'];
  assert.deepEqual(options.slice(0,16).map(x=>x.split('·')[0].trim()),named);
  assert.deepEqual(options.slice(16),[5,5.5,6.5,7.5,8,9,10,10.5,11,12,14,16,18,20,22,26,28,36,48,56,72].map(String));
  const pointed=()=>evaluate('document.querySelector("[data-word-font-option-current]")?.textContent.trim()');
  const key=async(k,c,text)=>{await press(k,k,c);assert.equal((await pointed()).split('·')[0].trim(),text)};
  const cursor=(await status()).cursor;
  await key('End',35,'72');
  await key('ArrowUp',38,'56');
  await shot('top-032-end');
  await press('Escape','Escape',27);
  assert.equal((await status()).cursor,cursor);
  assert.ok(single(await word(),11));
  await open();
  await key('ArrowDown',40,'12');
  await choose(12);
  await open();
  assert.equal(await evaluate('document.querySelectorAll(".word-font-combo-menu [aria-selected=true]").length'),1);
  await key('Home',36,'初号');
  for (const name of named.slice(1,4)) await key('ArrowDown',40,name);
  await key('ArrowUp',38,'一号');
  await shot('top-032-named');
  await choose(26);
  await roundtrip(w=>single(w,12),w=>single(w,26));
  await clickGlyph(other,2);
  await until(async()=>await size()==='11','other paragraph is 11 pt');
  await select(p,p,13,14,true);
  await until(async()=>await size()==='一号','selection shows the named size');
  await saveDocument();await reopenSavedOffice(name,p);
  assert.ok(single(await word(),26));
  await shot('top-032-reopened');
  record('top-size-menu',name,{options,offset:13});
  passed('DOCX-T-032 size menu order, named and numeric options, keyboard, selection, undo/redo and reopen');
}

export async function checkDocxTopRevisionScopes(context) {
  const {until,shot,passed,saveDocument,reopenSavedOffice,valueOf,resize}=context;
  const {click,select,p,roundtrip,read,clickGlyph,history,record,exit,typing,observe,word,name,idle}=await setup(context,countRevisionFixtures[0]);
  await resize(2200,1060);
  const initial=await word();
  const ids=w=>w.revisions.map(r=>r.id).sort().join(',');
  const original=ids(initial);
  const wait=async (test,desc)=>until(async()=>test(await word()),desc);
  const form='.form-popover ';
  const scope=form+'select[aria-label="处理范围"]';
  const submit=form+'button[type="submit"]';
  const plan=async(label,key,count)=>{
    await idle();
    await click(action(label+'修订')+':enabled');
    await observe(scope);
    await valueOf(scope,key);
    assert.equal(await read(scope,'value'),key);
    assert.equal(await read(submit,'textContent'),'确认'+label+' · '+count);
    assert.equal(await read(form+'select[aria-label="修订"]','disabled'),true);
  };
  await click(tab('review'));
  await click(action('审阅窗格选项'));
  await click('[role=menuitem][aria-label="水平审阅窗格"]');
  await observe('.word-local-review[data-orientation=horizontal]');
  await click(action('审阅窗格选项'));
  await click('[role=menuitem][aria-label="垂直审阅窗格"]');
  await observe('.word-local-review[data-orientation=vertical]');
  await click(action('审阅窗格选项'));
  await click('[role=menuitem][aria-label="关闭审阅窗格"]');
  await click(action('修订选项'));
  await click('[role=menuitem][aria-label="更改用户名…"]');
  await valueOf(form+'input[aria-label="本机修订作者"]','Local Editor');
  await click(submit);
  await click(action('修订'));
  await wait(w=>w.trackChanges,'tracking active');
  await observe(action('修订')+'[aria-pressed=true]');
  await idle();
  await clickGlyph(p,2);
  await idle();
  await typing('QX');
  const added=w=>w.trackChanges && w.revisions.length===9 && w.revisions.some(r=>r.author==='Local Editor'&&r.text==='QX');
  const tracked=w=>w.trackChanges && ids(w)===original;
  await wait(added,'new insertion uses local author');
  await roundtrip(tracked,added);
  await shot('top-248-author');
  await history('撤销');
  await wait(tracked,'undo typed text');
  await click(tab('review'));
  await click(action('修订作者'));
  await click('.office-word-review-authors input[aria-label="Marta Chen"]');
  await exit('.office-word-review-authors');
  const text=initial.blocks[4].text;
  await select(p,p,text.indexOf('Dawn')+1,text.indexOf('11:45')+3,true);
  await plan('拒绝','selection',1);
  await shot('top-255-reject-selection');
  await click(submit+':enabled');
  const rejected=w=>ids(w)===original.replace('411,','') && w.blocks[4].text===text.replace('Midday window 11:45','');
  await wait(rejected,'only the visible selected insertion is rejected');
  await roundtrip(tracked,rejected);
  await history('撤销');
  await wait(tracked,'restore revisions to test visible batch');
  await observe('[data-word-revision="411"][data-word-revision-visible=true]');
  await plan('接受','visible',4);
  await shot('top-253-visible');
  await click(submit+':enabled');
  const visible=w=>ids(w)==='410,412,414,417' && w.revisions.every(r=>r.author==='Marta Chen');
  await wait(visible,'hidden revisions retained');
  await roundtrip(tracked,visible);
  await click(action('修订类型'));
  await click('.word-review-filter '+button('显示所有标记'));
  await exit('.word-review-filter');
  await plan('拒绝','all',4);
  await click(submit+':enabled');
  const all=w=>w.trackChanges && !w.revisions.length;
  await wait(all,'reject all leaves tracking active');
  await roundtrip(visible,all);
  await history('撤销');
  await wait(visible,'restore hidden author for stop tracking');
  await observe('[data-word-revision="410"][data-word-revision-visible=true]');
  await plan('接受','stop',4);
  await shot('top-253-stop');
  await click(submit+':enabled');
  const finished=w=>!w.trackChanges && !w.revisions.length && !w.blocks[4].text.includes('Dawn window') && w.blocks[4].text.includes('Midday window');
  await wait(finished,'accept all + stop tracking');
  await roundtrip(visible,finished);
  await saveDocument();await reopenSavedOffice(name,p);
  const after=await word();
  assert.ok(finished(after));
  assert.deepEqual(after.comments.map(c=>[c.id,c.text]),initial.comments.map(c=>[c.id,c.text]));
  await shot('top-253-reopen');
  record('top-revision-scopes',name,{original,accepted:'Luis Reed',selection:'411',resolved:ids(after),tracking:after.trackChanges,comments:after.comments.length});
  passed('DOCX-T248-author','DOCX-T251-orientation','DOCX-T253-visible-stop','DOCX-T255-selection-all');
}

export async function checkDocxTopSplitKeyboard(context) {
  const {evaluate,shot,until,passed,saveDocument,reopenSavedOffice}=context;
  const {p,word,status,select,observe,read,record,roundtrip,name,press,idle}=await setup(context);
  const initial=await word(),cursor=(await status()).cursor;
  const {accessible}=await import('./check-docx-gallery-states-desktop.mjs');
  const controls=[];
  const scene={d:{observe},log:(stage,data)=>{controls.push(data);record('top-split-keyboard',null,{controls})}};
  const inspect=(selector,caption)=>accessible(context,scene,selector,caption);
  await observe(action('复制')+':disabled');
  const copy=await inspect(action('复制'),'复制');
  assert.equal(copy.role,'button');assert.ok(copy.properties.disabled&&copy.surface.opacity<.6);
  const selection=await select(p,p,0,4,true);
  await observe(action('复制')+':enabled');
  const available=await inspect(action('复制'),'复制');
  assert.ok(!available.properties.disabled&&available.surface.opacity>copy.surface.opacity);
  const main=action('下划线'),arrow=action('下划线样式');
  const focus=async selector=>{
    await observe(selector+':enabled');
    await evaluate('document.querySelector('+JSON.stringify(selector)+').focus({preventScroll:true})');
    await idle();
  };
  const active=async selector=>until(()=>evaluate('document.activeElement.matches('+JSON.stringify(selector)+')'),'keyboard focus on '+selector);
  const key=async (...args)=>{
    if(args[0]==='Enter') {
      for(const type of ['keyDown','keyUp']) await context.call('Input.dispatchKeyEvent',{
        type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,...(type==='keyDown'?{text:'\r'}:{})});
    } else await press(...args);
    await idle();
  };
  await key('F6','F6',117);await active(tab('home'));
  const home=await inspect(tab('home'),'开始');
  assert.equal(home.role,'tab');assert.ok(home.properties.focused&&home.properties.selected);
  await key('ArrowRight','ArrowRight',39);await active(tab('insert'));
  const insert=await inspect(tab('insert'),'插入');
  assert.equal(insert.role,'tab');assert.ok(insert.properties.focused&&insert.properties.selected);
  await key('ArrowLeft','ArrowLeft',37);await active(tab('home'));
  await focus(main);
  await key('ArrowRight','ArrowRight',39);await active(arrow);
  await key('ArrowLeft','ArrowLeft',37);await active(main);
  await key('Tab','Tab',9);await active(arrow);
  const collapsed=await inspect(arrow,'下划线样式');
  assert.equal(collapsed.role,'button');assert.ok(collapsed.properties.focused);
  assert.equal(collapsed.properties.expanded,false);
  await key('Tab','Tab',9,8);await active(main);
  const primary=await inspect(main,'下划线');
  assert.equal(primary.role,'button');assert.ok(primary.properties.focused);
  assert.deepEqual(primary.surface.outline.slice(0,2),['solid','2px']);
  await key('ArrowDown','ArrowDown',40);
  const option='[role=menuitemradio][aria-label="双线"]';
  await observe(option);
  assert.equal(await read(arrow,'ariaExpanded'),'true');
  const expanded=await inspect(arrow,'下划线样式');
  assert.equal(expanded.properties.expanded,true);
  await shot('top-419-keyboard');
  await key('Escape','Escape',27);
  await active(arrow);
  assert.equal(await read(arrow,'ariaExpanded'),'false');
  const restored=await inspect(arrow,'下划线样式');
  assert.equal(restored.properties.expanded,false);assert.ok(restored.properties.focused);
  assert.equal((await status()).cursor,cursor);
  await key('Enter','Enter',13);
  await observe(option);
  for(let i=0;i<12&&!await evaluate('document.activeElement.matches('+JSON.stringify(option)+')');i++)
    await key('ArrowDown','ArrowDown',40);
  await active(option);
  const choice=await inspect(option,'双线');
  assert.equal(choice.role,'menuitemradio');assert.ok(choice.properties.focused);
  await key('Enter','Enter',13);
  const applied=w=>w.blocks[4].runs[0].underlineStyle==='double' && w.blocks[4].runs[0].text===selection;
  await until(async()=>applied(await word())&&(await status()).cursor===cursor+1,'double underline on selected text only');
  await roundtrip(w=>w.blocks[4].runs[0].underlineStyle===initial.blocks[4].runs[0].underlineStyle,applied);
  await focus(main);
  await key(' ','Space',32);
  const off=w=>!w.blocks[4].runs[0].underlineStyle||w.blocks[4].runs[0].underlineStyle==='none';
  await until(async()=>off(await word())&&(await status()).cursor===cursor+2,'space toggles once');
  await roundtrip(applied,off);
  await saveDocument();await reopenSavedOffice(name,p);
  const saved=await word();
  assert.ok(off(saved));
  assert.equal(saved.blocks[4].text,initial.blocks[4].text);
  await shot('top-419-reopen');
  record('top-split-keyboard',name,{selection,controls,steps:['F6','arrows','Tab','Shift+Tab','down','Escape','Enter','Space'],edits:2});
  passed('DOCX-T040-keyboard','DOCX-T419-keyboard','UI-T419');
}

export async function checkDocxTopOriginalMarkup(context) {
  const {until,evaluate,shot,passed}=context;
  const {name,word,status,record,select,p,click,read,observe,idle}=await setup(context,countRevisionFixtures[0]);
  const initial=await word(),cursor=(await status()).cursor;
  const selected=await select(p,p,4,14,true);
  const pages=()=>evaluate('document.querySelectorAll(".document-body .office-page[data-document-page]").length');
  const body=()=>evaluate('Array.from(document.querySelectorAll(".document-body .office-page p[data-paragraph]"),n=>n.textContent).join("|")');
  const snapshot={};
  const choose=async(label,mode)=>{
    await click(action('修订显示'));
    await click('[role=menuitem][aria-label="'+label+'"]');
    await observe('.document-body[data-word-review-mode="'+mode+'"] .office-page[data-document-page="2"]');
    await idle();
    assert.equal((await status()).cursor,cursor);
    snapshot[mode]={pages:await pages(),text:await body()};
  };
  await click(tab('review'));
  await choose('最终稿','final');
  await choose('原稿','original');
  await choose('显示标记的原始状态','original-markup');
  const original=snapshot.original;
  assert.deepEqual(snapshot['original-markup'],original);
  assert.ok(original.text.includes('Dawn window')&&!original.text.includes('Midday window'));
  assert.ok(snapshot.final.text.includes('Midday window')&&!snapshot.final.text.includes('Dawn window'));
  assert.equal(await read(action('接受'),'disabled'),true);
  const pane='.word-local-review';
  await observe(pane);
  const ids=await evaluate('Array.from(document.querySelectorAll(".word-local-review [data-change]"),n=>n.dataset.change)');
  assert.deepEqual(ids,initial.revisions.map(r=>r.id));
  for(const id of ['410','411','413','414','417']){
    await click(pane+' [data-change="'+id+'"]');
    await observe('[data-word-original-visible][data-word-revision-located][data-word-original-changes~="'+id+'"]');
  }
  await shot('top-249-original-markup');
  await choose('标记视图','markup');
  assert.equal(await evaluate('document.querySelectorAll("[data-word-original-visible]").length'),0);
  await until(()=>evaluate('getSelection().toString()==='+JSON.stringify(selected)),'restore markup selection');
  assert.deepEqual((await word()).revisions,initial.revisions);
  assert.equal((await status()).cursor,cursor);
  await shot('top-249-markup-restored');
  record('top-original-markup',name,{ids,cursor,selected,snapshot});
  passed('DOCX-T249-four-projections','DOCX-T256-original-locations');
}

export const topSizeInputD011Fixtures=['docx-04-multilingual-formatting.docx'];
export const topSizeMenuD008Fixtures=['docx-01-operations-handbook.docx'];

async function sizeSample(context,name,index,from,to){
  const {resize,evaluate,mouseClick,until,saveDocument,reopenSavedOffice}=context;
  const d=localDocxDriver(context);
  await resize(1760,980);
  await d.scenario(name);
  const p=d.line('E000000'+index);
  await d.clickGlyph(p,from);
  await mouseClick(tab('home'));
  const original=await d.word(),paragraph=original.blocks[index];
  const text=paragraph.text.slice(from,to);
  const flatten=p=>p.runs.flatMap(run=>Array.from(run.text,ch=>
    [ch,run.fontSize,run.fontFamily,run.bold,run.italic,run.underline]));
  const initial=flatten(paragraph);
  assert.equal(initial.slice(from,to).map(a=>a[0]).join(''),text);
  assert.ok(initial.slice(from,to).every(a=>a[1]===11));
  const matches=(w,pt)=>{
    const b=w.blocks[index];
    if(!b||b.text!==paragraph.text||w.blocks.length!==original.blocks.length)return false;
    const after=flatten(b);
    return initial.length===after.length&&initial.every((item,i)=>item.every((v,j)=>
      after[i][j]===(j===1&&i>=from&&i<to?pt:v)));
  };
  const combo=ribbon+' input[aria-label="字号"]',menu='.word-font-combo-menu';
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const display=()=>evaluate('document.querySelector('+JSON.stringify(combo)+')?.value');
  const select=async()=>{
    assert.equal(await d.select(p,p,from,to,true),text);
    assert.equal(await evaluate('getSelection().direction'),'backward');
  };
  const open=async(arrow=false)=>{
    await select();
    await d.observe(combo+':enabled');
    let at;
    if(arrow){
      // The caret is a decoration. Its pointer hit must land on the input.
      at=await evaluate(`(()=>{
        const input=document.querySelector(${JSON.stringify(combo)});
        const b=input.nextElementSibling.getBoundingClientRect();
        const x=b.left+b.width/2,y=b.top+b.height/2;
        if(!input.nextElementSibling.matches('.word-font-combo-caret')||document.elementFromPoint(x,y)!==input)
          throw new Error('size caret does not route pointer events to the input');
        return {x,y};
      })()`);
      for(const type of ['mousePressed','mouseReleased'])await context.call('Input.dispatchMouseEvent',
        {type,...at,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    }else await mouseClick(combo);
    await d.observe(menu+' input');
    return at;
  };
  const closed=()=>until(()=>evaluate('!document.querySelector(".word-font-combo-menu")'),'size list dismissed');
  const save=async pt=>{
    await saveDocument();await reopenSavedOffice(name,p);
    assert.ok(matches(await d.word(),pt),'saved size and neighboring formats');
    assert.equal((await d.status()).dirty,false);
  };
  return {...d,p,combo,menu,display,idle,open,closed,matches,select,save,text};
}

export async function checkDocxTopSizeInputD011(context){
  const {evaluate,mouseClick,shot,until,passed}=context;
  const [name]=topSizeInputD011Fixtures;
  const d=await sizeSample(context,name,3,5,11);
  assert.equal(d.text,'Normal');
  const checks=[],limit='dialog.word-size-limit[open]';
  let pt=11;
  for(const [value,target] of [['10.5',10.5],['11',11],['一号',26],['0',null],['1639',null]]){
    for(const end of ['Escape','paper','Enter']){
      const old=await d.status(),before=pt;
      await d.open();await d.typing(value);
      assert.equal(await evaluate('document.querySelector(".word-font-combo-menu input").value'),value);
      if(end==='paper')await d.clickGlyph(d.line('E0000001'),3);
      else await d.press(end,end,end==='Enter'?13:27);
      await d.closed();
      const commit=end==='Enter'&&target!==null;
      if(end==='Enter'&&target===null){
        await d.observe(limit);
        const message=await evaluate('document.querySelector("dialog.word-size-limit").textContent');
        assert.match(message,/1\D+1638/u);
        await shot('top-031-d011-limit-'+value);
        if(value==='0')await mouseClick(limit+' button[aria-label="确定"]');
        else await d.press('Escape','Escape',27);
        await until(()=>evaluate('!document.querySelector("dialog.word-size-limit")'),'size alert closed');
        assert.equal(await evaluate('getSelection().toString()'),d.text);
        assert.equal(await evaluate('getSelection().direction'),'backward');
      }else assert.equal(await evaluate('!!document.querySelector("dialog.word-size-limit")'),false);
      if(commit){
        pt=target;
        await until(async()=>d.matches(await d.word(),pt)&&(await d.status()).cursor===old.cursor+1,'one size input '+value);
      }
      await d.idle();
      const after=await d.status();
      assert.equal(after.cursor,old.cursor+Number(commit));
      if(!commit)assert.equal(after.revision,old.revision);
      assert.ok(d.matches(await d.word(),pt));
      await d.select();
      const expected=pt===10.5?'五号':pt===26?'一号':'11';
      await until(async()=>await d.display()===expected,'size control '+expected);
      checks.push({value,end,before,pt,cursor:after.cursor,display:await d.display(),commit});
      if(commit){
        await shot('top-031-d011-enter-'+value);
        await d.roundtrip(w=>d.matches(w,before),w=>d.matches(w,pt));
      }
    }
  }
  await d.save(26);
  await shot('top-031-d011-reopened');
  d.record('top-size-input-d011',name,{id:'UI-T031',selection:d.text,checks,reopened:26});
  passed('UI-T031');
}

export async function checkDocxTopSizeMenuD008(context){
  const {evaluate,mouseClick,shot,until,passed}=context;
  const [name]=topSizeMenuD008Fixtures;
  const d=await sizeSample(context,name,4,8,12);
  const initial=await d.status();
  const arrow=await d.open(true);
  const options=await evaluate('Array.from(document.querySelectorAll(".word-font-combo-menu [role=option]"),o=>o.textContent.trim())');
  const named=['初号','小初','一号','小一','二号','小二','三号','小三','四号','小四','五号','小五','六号','小六','七号','八号'];
  const namedPt=[42,36,26,24,22,18,16,15,14,12,10.5,9,7.5,6.5,5.5,5];
  const points=[5,5.5,6.5,7.5,8,9,10,10.5,11,12,14,16,18,20,22,26,28,36,48,56,72];
  assert.deepEqual(options.slice(0,named.length).map(x=>x.replace(/\s+/gu,'')),named.map((v,i)=>v+'·'+namedPt[i]+'磅'));
  assert.deepEqual(options.slice(named.length),points.map(String));
  await d.press('Home','Home',36);
  await d.idle();
  const sample=await evaluate(`(()=>{
    const preview=document.querySelector('.word-font-combo-preview'),range=new Range();
    range.selectNodeContents(preview);
    const rect=range.getBoundingClientRect(),panel=preview.getBoundingClientRect();
    const menu=preview.closest('.word-font-combo-menu').getBoundingClientRect();
    return {text:preview.textContent,size:parseFloat(getComputedStyle(preview).fontSize),
      top:rect.top-Math.max(panel.top,menu.top),bottom:Math.min(panel.bottom,menu.bottom)-rect.bottom};
  })()`);
  assert.equal(sample.text,d.text);
  assert.ok(sample.size>33&&sample.top>=0&&sample.bottom>=0,'initial size preview fits '+JSON.stringify(sample));
  await shot('top-032-d008-named');
  assert.equal((await d.status()).cursor,initial.cursor);
  const third='.word-font-combo-menu button[role=option]:nth-of-type(3)';
  assert.match(await evaluate('document.querySelector('+JSON.stringify(third)+').textContent'),/^一号/u);
  await mouseClick(third);await d.closed();
  await until(async()=>d.matches(await d.word(),26)&&(await d.status()).cursor===initial.cursor+1,'一号 at chosen range');
  const feedback=[];
  const point=async(paragraph,offset,expected)=>{
    await d.clickGlyph(paragraph,offset);
    await until(async()=>await d.display()===expected,'insertion size '+expected);
    assert.equal(await evaluate('getSelection().isCollapsed'),true);
    feedback.push({offset,expected,actual:await d.display()});
  };
  await point(d.p,10,'一号');
  await point(d.line('E0000005'),8,'11');
  await shot('top-032-d008-other');
  await point(d.p,10,'一号');
  assert.equal((await d.status()).cursor,initial.cursor+1);
  await d.roundtrip(w=>d.matches(w,11),w=>d.matches(w,26));
  await d.save(26);
  await shot('top-032-d008-reopened');
  d.record('top-size-menu-d008',name,{id:'UI-T032',selection:d.text,arrow,sample,options,feedback,reopened:26});
  passed('UI-T032');
}

export const topFoldD015Fixtures=['docx-08-long-document-breaks.docx'];
export async function checkDocxTopFoldD015(context) {
  const {call,evaluate,mouseClick,mousePoint,passed,project,resize,shot,until}=context;
  const {scenario,clickGlyph,select,word,status,observe,press,record,cursor}=localDocxDriver(context);
  const [name]=topFoldD015Fixtures;
  const file=join(project,name),original=readFileSync(file);
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async selector=>{await observe(selector);await mouseClick(selector);await idle()};
  await resize(1760,980);
  await scenario(name);
  const source=await word(),initial=await status();
  const marker=source.blocks.findIndex(p=>p.text?.includes('MANUAL BREAK AFTER'));
  assert.ok(marker>0);
  const middle=source.blocks[marker+2];
  assert.match(middle.text,/设备交接/u);
  const target='.document-body .office-page p[data-paragraph="'+middle.id+'"]';
  await clickGlyph(target,2);
  await idle();
  const selection=await select(target,target,0,14,true);
  assert.equal(selection,middle.text.slice(0,14));
  const data={id:'UI-T015',name,paragraphId:middle.id,selection,steps:[]};
  function measure(selector) {
    const body=document.querySelector('.document-body');
    const box=body.getBoundingClientRect();
    const para=document.querySelector(selector);
    const page=para.closest('[data-document-page]');
    const r=para.getBoundingClientRect();
    const bar=document.querySelector('.document-ribbon:not([hidden])');
    const toggle=bar.querySelector('button[aria-label$="功能区"][aria-expanded]');
    const sel=getSelection();
    return {toggle:toggle?.ariaLabel,expanded:toggle?.ariaExpanded,
      tab:bar.querySelector('[data-office-tab][aria-selected=true]')?.dataset.officeTab,
      pages:body.querySelectorAll('.office-page[data-document-page]').length,
      page:Number(page.dataset.documentPage),top:box.top,height:box.height,scrollTop:body.scrollTop,
      maxScroll:body.scrollHeight-body.clientHeight,relativeY:r.top-box.top,
      visible:r.top>=box.top && r.bottom<=box.bottom,text:sel.toString(),direction:sel.direction};
  }
  const inspect=async (step,label,expanded)=>{
    await observe(action(label)+'[aria-expanded='+expanded+']');
    await idle();
    const state=await evaluate('('+measure.toString()+')('+JSON.stringify(target)+')');
    data.steps.push({step,...state});
    record('top-fold-d015',null,data);
    assert.equal(state.toggle,label);
    assert.equal(state.expanded,String(expanded));
    assert.ok(state.visible && state.page>1 && state.page<state.pages);
    assert.ok(state.scrollTop>0 && state.scrollTop<state.maxScroll);
    return state;
  };
  const expanded=()=>inspect('initial','折叠功能区',true);
  const folded=step=>inspect(step,'展开功能区',false);
  const peek=step=>inspect(step,'固定功能区',true);
  const anchor=state=>[state.page,state.scrollTop,state.relativeY];
  const first=await expanded();
  assert.equal(first.direction,'backward');
  data.point=await mousePoint(tab('home'));
  for(const clickCount of [1,2])for(const type of ['mousePressed','mouseReleased']){
    await call('Input.dispatchMouseEvent',{type,...data.point,button:'left',buttons:type==='mousePressed'?1:0,clickCount});
  }
  const closed=await folded('double-click');
  await shot('top-015-d015-folded');
  await click(tab('home'));
  const preview=await peek('home');
  assert.deepEqual(anchor(preview),anchor(closed));
  assert.equal(preview.top,closed.top);
  await shot('top-015-d015-home');
  await click(action('字体设置'));
  await observe('dialog.word-settings[open]');
  await shot('top-015-d015-font');
  await press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector("dialog.word-settings")'),'font dialog cancelled');
  await idle();
  assert.equal(await evaluate('getSelection().toString()'),selection);
  await press('Escape','Escape',27);
  const dismissed=await folded('cancel-command');
  await click(tab('insert'));
  const insert=await peek('insert');
  await shot('top-015-d015-insert');
  await click(target);
  const paper=await folded('paper-click');
  data.caret=await cursor();
  assert.equal(data.caret.id,middle.id);
  assert.equal(data.caret.page,first.page);
  await shot('top-015-d015-paper');
  await click(tab('home'));
  await click(action('固定功能区'));
  const pinned=await inspect('pin','折叠功能区',true);
  await click(action('折叠功能区'));
  const byButton=await folded('fold-button');
  await click(action('展开功能区'));
  const open=await inspect('expand-button','折叠功能区',true);
  for(const state of [closed,preview,dismissed,insert,paper,pinned,byButton,open]) assert.deepEqual(anchor(state),anchor(first),state.toggle);
  assert.equal(closed.height,byButton.height);
  assert.ok(closed.height>first.height);
  assert.equal(open.height,first.height);
  const final=await status();
  assert.equal(final.cursor,initial.cursor);
  assert.equal(final.revision,initial.revision);
  assert.deepEqual((await word()).blocks,source.blocks);
  assert.deepEqual(readFileSync(file),original);
  data.unchanged={cursor:initial.cursor,revision:initial.revision,blocks:source.blocks.length,fileBytes:original.length};
  record('top-fold-d015',null,data);
  passed('UI-T015');
}
