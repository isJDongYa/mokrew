import assert from 'node:assert/strict';
import {readFileSync,existsSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {localDocxDriver,localWordFixtures,paperReviewNavigationFixtures,paperTableHandleFixtures} from './check-docx-visual-desktop.mjs';
export {localWordFixtures,paperReviewNavigationFixtures,paperTableHandleFixtures};

export const topImageFixtures=[localWordFixtures[0],'docx-23-valve-marker-pictures.docx'];
const ribbon='.document-ribbon:not([hidden])';
const action=name=>ribbon+' button[aria-label="'+name+'"]';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const button=name=>'button[aria-label="'+name+'"]';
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
  await click(find+' '+button('替换'));
  assert.equal(await read(query,'value'),'设备交接');
  await exit(find);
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
  const {shot,evaluate,passed}=context;
  const {click,status,exit,select,p,name,record}=await setup(context);
  const before=(await status()).cursor;
  const form='dialog.word-count-panel[open]';
  const values=()=>evaluate('Array.from(document.querySelectorAll("[data-word-count]"),el=>Number(el.textContent.replace(/,/g,"")))');
  const bar=()=>evaluate('document.querySelector(".word-count-status").textContent');
  await click(tab('review'));
  const initial=await bar();
  await click(action('字数统计'));
  const full=await values();
  await shot('top-236-count-all');
  const toggle=form+' input[type=checkbox]';
  await click(toggle);
  const body=await values();
  await shot('top-237-count-body');
  await click(toggle);
  assert.deepEqual(await values(),full);
  assert.equal(await bar(),initial);
  await click(toggle);
  assert.deepEqual(await values(),body);
  await click(toggle);
  await exit(form);
  await select(p,p,0,4,true);
  await click(action('字数统计'));
  const excerpt=await values();
  await shot('top-236-count-selection');
  await exit(form);
  await select(p,p,0,50);
  await click(action('字数统计'));
  const paragraph=await values();
  await exit(form);
  record('top-count',name,{initial,full,body,excerpt,paragraph});
  assert.deepEqual(paragraph,[1,48,48,50,1,0,48]);
  assert.deepEqual(full,[6,1082,1203,1258,75,30,1052]);
  assert.deepEqual(body,[6,1074,1155,1202,74,22,1052]);
  assert.deepEqual(excerpt,[1,4,4,4,0,0,4]);
  assert.match(initial,/1079/);
  assert.equal((await status()).cursor,before);
  passed('DOCX-T-236-237 seven WPS statistics, body only, selection and status');
}

export async function checkDocxTopStyles(context) {
  const {shot,evaluate,passed,saveDocument,reopenSavedOffice,until}=context;
  const {click,status,word,clickGlyph,roundtrip,name,p,record,read}=await setup(context);
  const before=(await status()).cursor;
  const initial=await word();
  const pane='.word-style-pane:not([hidden])';
  const show=()=>click(action('样式窗格'));
  await click(tab('home'));
  const geometry=()=>evaluate('(()=>{const b=document.querySelector(".document-body").getBoundingClientRect();const p=document.querySelector(".word-style-pane:not([hidden])")?.getBoundingClientRect();return {width:b.width,right:b.right,pane:p?.left}})()');
  const closed=await geometry();
  await show();
  const open=await geometry();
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
  record('top-styles',name,{closed,open,source:initial.blocks[5].text,style:'Heading1'});
  passed('DOCX-T-103 style pane toggle, preview, retarget, undo redo and reopen');
}

export async function checkDocxTopFont(context) {
  const {shot,passed,saveDocument,reopenSavedOffice,until}=context;
  const {click,status,word,roundtrip,select,name,p,record,read,exit,fill,submit}=await setup(context);
  const before=(await status()).cursor;
  const initial=await word();
  const modal='dialog.word-settings[open]';
  const readKey=k=>read(modal+' [name="'+k+'"]','value');
  await click(tab('home'));
  await click(action('字体设置'));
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
  record('top-font',name,{keys,first,warning,selected:initial.blocks[4].text.slice(0,10),after:final.blocks[4].runs.slice(0,2)});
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
  await apply(4,'下划线样式',menu('双线'),double,clear,'top-040-underlines');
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
  passed('DOCX-T-171-173 WPS default page tab, draft options, custom edges, clear and reopen');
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
  const {p,word,record,name,click,fill,submit,select,exit,status,history,observe,typing,clickGlyph}=await setup(context);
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
  await clickGlyph(p,2);await select(p,p,2,2);
  await typing('新');
  const target=base.blocks[4].text.slice(0,2)+'新'+base.blocks[4].text.slice(2);
  await until(async()=>(await word()).blocks[4].text===target,'typing after undo');
  await observe(action('重做')+':disabled');
  await shot('top-012-branched');
  await saveDocument();await reopenSavedOffice(name,p);
  const final=await word();
  assert.equal(final.blocks[4].text,target);
  assert.equal(first(final),14);
  assert.equal(gap(final),15);
  await shot('top-033-034-reopen');
  record('top-history',name,{log,target,mixed:mixed(final)});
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
  await exit('dialog.word-settings');
  await click(action('行距'));
  const item=s=>'[role=menuitemradio][aria-label="'+s+'"]';
  assert.equal(await read(item('1.18'),'ariaChecked'),'true');
  await shot('top-080-spacing');
  await click('[role=menuitem][aria-label="其他行距…"]');
  assert.equal(await read(modalKey('lineSpacing'),'value'),'1.18');
  await exit('dialog.word-settings');
  assert.equal((await status()).cursor,prior);
  const q='.document-body p[data-paragraph="'+original.blocks[5].id+'"]';
  const lineHeight=()=>evaluate('document.querySelector('+JSON.stringify(q)+').getBoundingClientRect().top-document.querySelector('+JSON.stringify(p)+').getBoundingClientRect().top');
  const height=await lineHeight();
  await click(action('行距'));await click(item('1.5'));
  await until(async()=>spacing(await word())===1.5,'1.5 lines');
  await roundtrip(w=>spacing(w)===spacing(original),w=>spacing(w)===1.5);
  const changed=await lineHeight();
  assert.ok(changed>height,JSON.stringify({height,changed}));
  await click(action('增加缩进'));
  const indented=w=>fmt(w).leftIndent===22;
  await until(async()=>indented(await word()),'indent two characters');
  await roundtrip(w=>!fmt(w).leftIndent,indented);
  const after=[];
  for(const [label,key] of [['居中','center'],['左对齐','left'],['右对齐','right'],['两端对齐','justify'],['分散对齐','distribute']]){
    await clickGlyph(p,2);
    const was=align(await word());
    await click(action(label));
    await until(async()=>align(await word())===key,'paragraph alignment '+key);
    await roundtrip(w=>align(w)===was,w=>align(w)===key);
    assert.equal(await read(action(label),'ariaPressed'),'true');
    assert.ok(indented(await word()));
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
  record('top-paragraph',name,{initial,flags,height,changed,after,final:fmt(final)});
  passed('DOCX-T-069-075-080-085-091-210 paragraph defaults, menu feedback, spacing, alignment and contents levels');
}

export async function checkDocxTopFiles(context){
  const {project,shot,passed,until,evaluate,call,activeDocument,saveDocument}=context;
  const {name,p,click,read,select,record,pick,status,press,observe}=await setup(context);
  const file=ribbon+' .office-file-menu';
  const open=async label=>{await click(file);await click('[role=menuitem][aria-label="'+label+'"]')};
  const picker='.path-picker[open]';
  const filename=picker+' .path-picker-details input';
  const confirm=picker+' .path-picker-accept:enabled';
  const original=readFileSync(join(project,name));
  const source=await activeDocument(),before=(await status()).cursor;
  await click(file);
  await shot('top-002-file-menu');
  await press('Escape','Escape',27);
  await open('打开');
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
  await observe(picker+' .path-picker-error:not([hidden])');
  assert.match(await read(picker+' .path-picker-error','textContent'),/已存在/);
  assert.deepEqual(readFileSync(existing),archived);
  assert.equal((await status()).cursor,before);
  await shot('top-007-occupied');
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
  await open('打开');await pick(localWordFixtures[1]);
  await until(async()=>await activeDocument()!==source,'other document from file menu');
  await shot('top-005-other');
  if(!await evaluate('!!document.querySelector(".document-ribbon:not([hidden]) .office-file-menu")')){
    await click('button.document-mode[aria-label="编辑"]');
  }
  await open('打开');await pick(basename+'.docx');
  await until(async()=>await activeDocument()===source,'already open copy comes back to front');
  assert.equal(await evaluate('Array.from(document.querySelectorAll(".tab button.title")).filter(n=>n.ariaLabel==="local-docx-top-007.docx").length'),1);
  await shot('top-005-duplicate');
  record('top-files',name,{source,other:localWordFixtures[1],copy:basename+'.docx',originalUnchanged:true});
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
  await click(action('拒绝'));
  await observe(located('411'));
  assert.ok(restored(await word()));
  await roundtrip(w=>w.revisions.some(r=>r.id==='410'),restored);
  await observe(located('411'));
  await shot('top-254-reject');
  await click(action('接受'));
  const both=w=>restored(w)&&w.revisions.every(r=>r.id!=='411');
  await until(async()=>both(await word()),'accept only 411');
  await roundtrip(w=>restored(w)&&!both(w),both);
  await saveDocument();await reopenSavedOffice(name,'.office-page');
  const final=await word();
  assert.ok(both(final));
  const accepted=paragraph(final).runs.find(r=>r.text==='Dawn window 06:10');
  for(const key of ['bold','italic','color','fontSize','fontFamily','underlineStyle'])assert.equal(accepted[key],expected[key]);
  await shot('top-252-254-reopened');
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
  passed('DOCX-T-242-252-254 delete reply, cancel thread, reject and advance, accept and reopen');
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

export async function checkDocxTopView(context) {
  const {evaluate,shot,until,passed}=context;
  const {name,p,select,click,word,read,record,observe,status,idle}=await setup(context);
  await select(p,p,2,2);
  const snapshot=await word();
  const before=await status();
  const where=()=>evaluate('(()=>{const s=getSelection();const p=s.focusNode?.parentElement?.closest("[data-paragraph]");const pg=p?.closest(".office-page");return [p?.dataset.paragraph,s.focusOffset,pg?.dataset.documentPage,pg?.dataset.section,document.querySelectorAll(".document-body .office-page").length]})()');
  const start=await where(),samples=[];
  assert.equal(start[0],snapshot.blocks[4].id);
  assert.ok(start[4]>1);
  await click(tab('view'));
  for(const [label,mode] of [['网页布局','web'],['大纲视图','outline']]){
    await click(action(label));
    await observe('.word-flow[data-word-layout="'+mode+'"]');
    await shot('top-270-'+mode);
    await click(tab('view'));
    await click(action('页面视图'));
    await observe(action('页面视图')+'[aria-pressed=true]');
    await idle();
    const here=await where();
    assert.deepEqual(here,start);
    assert.equal((await status()).cursor,before.cursor);
    assert.equal((await status()).dirty,before.dirty);
    await shot('top-270-return-'+mode);
    samples.push({mode,here});
  }
  assert.deepEqual((await word()).blocks,snapshot.blocks);
  record('top-view',name,{start,samples});
  passed('DOCX-T-270 return from outline and web to paginated view, caret, section and unchanged AST');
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
  const {name,p,click,select,word,roundtrip,record,idle}=await setup(context,file);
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
  const apply=async(main,option,was,now)=>{
    assert.equal(await select(p,p,offset+1,offset+2),'2');
    await click(action(main)+':enabled');
    if(option){
      await shot('top-044-position');
      await click('[role=menuitem][aria-label="'+option+'"]');
    }
    await until(async()=>now(await word()),'only the digit changes position');
    await roundtrip(was,now);
  };
  await apply('上标',null,baseline,sup);
  await apply('上下标选项','下标',sup,sub);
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
  assert.equal(pos.marker,'1');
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
    const extra=i?[...source.footnotes,...source.endnotes].map(n=>n.text):
      source.blocks.flatMap(b=>b.runs?.flatMap(r=>r.image?.box?.paragraphs?.map(p=>p.text)||[])||[]);
    assert.equal(extra.length,[6,3,0,0][i]);
    if(i===3)assert.ok(source.revisions.length&&source.comments.length);
    const expectedWords=extra.reduce((sum,line)=>sum+line.trim().split(/\s+/u).length,0);
    const marks=i?extra.length:0;
    const expected=[0,expectedWords,extra.join('').replaceAll(' ','').length+marks,extra.join('').length+marks,extra.length,expectedWords,0];
    const full=await values();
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
    return {dock:[dock.left,dock.right,dock.width],active:active.map(t=>t.dataset.officeTab),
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
      measurements.push({width,...last});
      await click(action('更多选项卡'));await click('[role=menuitem][aria-label="开始"]');
    }
    const top=await snapshot();
    for(const id of width===464?['home']:[...all,'home']){
      await click(tab(id));
      const result=await snapshot();
      assert.deepEqual(result.active,[id]);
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
      await shot('top-017-overflow');await press('Escape','Escape',27);
    }
  }
  await resize(1760,980);await idle();
  const pos=await mousePoint(tab('home'));
  for(const clickCount of [1,2])for(const type of ['mousePressed','mouseReleased']){
    await call('Input.dispatchMouseEvent',{type,...pos,button:'left',buttons:type==='mousePressed'?1:0,clickCount});
  }
  await observe(action('展开功能区')+'[aria-expanded=false]');
  await shot('top-015-collapsed');
  await click(tab('home'));
  await observe(action('折叠功能区')+'[aria-expanded=true]');
  assert.equal(await evaluate('getSelection().toString()'),selection);
  assert.equal(await evaluate('getSelection().direction'),'backward');
  assert.equal((await status()).cursor,cursor);
  assert.deepEqual((await word()).blocks,source.blocks);
  record('top-ribbon',name,{selection,measurements});
  passed('DOCX-T-014-017-404-405 tab clicks at three widths, 416 Dock, real double click and reverse selection');
}
