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
import {localDocxDriver, localWordFixtures, paperEquationSlotFixtures, paperLinkedBoxFixtures} from './check-docx-visual-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export const paragraphLayoutAlignmentFixtures=[localWordFixtures[0]];
export const equationAlignmentFixtures=paperEquationSlotFixtures;
export const textBoxAlignmentFixtures=paperLinkedBoxFixtures;

const ribbon='.document-ribbon:not([hidden]) ';
const paper='.document-body .office-page ';
const button=label=>'button[aria-label='+JSON.stringify(label)+']';
const tab=name=>ribbon+'[data-office-tab="'+name+'"]';

function setup(context) {
  const driver=localDocxDriver(context);
  const {evaluate,mouseClick}=context;
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const node=(selector,expr)=>evaluate('(()=>{const n=document.querySelector('+JSON.stringify(selector)+');return '+expr+'})()');
  const click=async selector=>{
    await driver.observe(selector);
    await idle();
    await mouseClick(selector);
    await idle();
  };
  const tool=async label=>{
    await clickWordRibbon(context,button(label)+':enabled');
    await idle();
  };
  const change=async (selector,value)=>{
    await driver.observe(selector+':enabled');
    await node(selector,'(n.value='+JSON.stringify(String(value))+',n.dispatchEvent(new Event("change",{bubbles:true})))');
    await idle();
  };
  return {...driver,node,click,tool,idle,change};
}

export async function paragraphLayoutAlignment(context) {
  const {resize,until,saveDocument,reopenSavedOffice,shot,passed}=context;
  const {scenario,line,clickGlyph,click,node,tool,change,word,observe,status,select,roundtrip,record}=setup(context);
  const name=paragraphLayoutAlignmentFixtures[0];
  await resize(1760,1000);
  await scenario(name);
  const first=line('E0000004'),second=line('E0000005');
  await clickGlyph(first,1);
  await click('.word-paragraph-overlay:not([hidden]) .word-paragraph-grip:not([hidden])');
  await click('.word-paragraph-actions '+button('段落布局'));
  const progress=ribbon+'.word-layout-progress';
  const amount=ribbon+'input[aria-label="多倍行距"]';
  const active=tab('paragraph-layout')+'[aria-selected=true]';
  const before=(await status()).cursor;
  const start=await word();
  const read=async index=>{
    await observe(active);
    await observe(progress+'[data-word-layout-paragraph="'+start.blocks[index].id+'"]');
    await observe('.word-paragraph-overlay:not([hidden]) .word-paragraph-band:not([hidden])');
    assert.equal(await node(amount,'n.valueAsNumber'),Number(start.blocks[index].paragraphFormat.lineSpacing.toFixed(2)));
    return node(progress,'n.textContent');
  };
  const sequence=[await read(4)];
  await tool('上一段');
  sequence.push(await read(3));
  await tool('下一段');
  sequence.push(await read(4));
  assert.notEqual(sequence[0],sequence[1]);
  assert.equal(sequence[0],sequence[2]);
  assert.equal((await status()).cursor,before);
  assert.equal(await node(amount,'n.valueAsNumber'),1.18);
  const grid=ribbon+button('显示网格线');
  if(await node(grid,'n.disabled'))await observe(grid+'[aria-description]');
  await shot('paragraph-385-locator');
  const spacing=(w,i)=>Number(w.blocks[i].paragraphFormat.lineSpacing.toFixed(2));
  let expected=1.18;
  for(const [label,result] of [['减小行距',1.08],['增大行距',1.18],['手输',1.32]]) {
    if(label==='手输')await change(amount,result);
    else await tool(label);
    const changed=w=>spacing(w,4)===result && spacing(w,5)===1.18;
    await until(async()=>changed(await word()),'apply '+label);
    await roundtrip(w=>spacing(w,4)===expected,changed);
    await observe(active);
    await until(()=>node(amount,'n.valueAsNumber==='+result),'synchronize spacing field');
    expected=result;
  }
  await select(first,second,1,2);
  await observe(amount+'[placeholder=混合]');
  assert.equal(await node(amount,'n.value'),'');
  await shot('paragraph-386-mixed');
  await change(amount,1.5);
  const unified=w=>spacing(w,4)===1.5&&spacing(w,5)===1.5&&spacing(w,6)===spacing(start,6);
  await until(async()=>unified(await word()),'apply spacing once to both selected paragraphs');
  await roundtrip(w=>spacing(w,4)===1.32&&spacing(w,5)===1.18,unified);
  const done=(await status()).cursor;
  await tool('关闭段落布局');
  await until(()=>node(tab('paragraph-layout'),'!n'),'layout mode closed');
  await clickGlyph(second,2);
  assert.equal(await node('.word-paragraph-overlay','Array.from(n.querySelectorAll("[data-word-layout-handle]")).filter(b=>b.getClientRects().length).length'),0);
  assert.equal((await status()).cursor,done);
  await saveDocument();
  await reopenSavedOffice(name,first);
  assert.ok(unified(await word()));
  record('paragraph-layout-alignment',name,{sequence,before,done,spacing:[1.18,1.08,1.18,1.32,1.5]});
  passed('DOCX-T-384–386 layout selection, navigation, mixed spacing and reopen');
}

export async function equationAlignment(context) {
  const {resize,until,saveDocument,reopenSavedOffice,shot,passed,evaluate,call}=context;
  const {scenario,line,clickGlyph,click,node,tool,word,observe,press,status,typing,roundtrip,record}=setup(context);
  const name=equationAlignmentFixtures[0];
  await resize(1760,1000);
  await scenario(name);
  const paragraph=line('E0000001');
  const frame=paragraph+' [data-word-equation-ordinal="0"]';
  const formula=w=>w.blocks[1].runs.filter(run=>run.math).map(run=>run.math);
  const current=w=>formula(w)[0]?.linear;
  const paths=[];
  const focus=async (row,col)=>{
    const id=[0,row,col,0,0].join('.');
    await until(()=>evaluate('document.activeElement?.getAttribute("data-word-math-slot")==='+JSON.stringify(id)),'focus native matrix cell '+id);
    paths.push(id);
  };
  const insert=async(label)=>{
    await clickGlyph(paragraph,3);
    await click(tab('insert'));
    await tool('公式结构库');
    await click('.word-math-menu '+button(label));
  };
  const before=(await status()).cursor;
  await insert('矩阵');
  await observe(frame+' mtable');
  await focus(0,0);
  assert.equal(await node(frame,'n.querySelectorAll("mtd").length'),4);
  await press('ArrowDown','ArrowDown',40);
  await focus(1,0);
  await press('ArrowUp','ArrowUp',38);
  await focus(0,0);
  await observe(tab('equation'));
  if(!await node(tab('equation'),'n.ariaSelected==="true"'))await click(tab('equation'));
  await tool('公式符号');
  await observe('.word-math-symbols');
  assert.ok(await node('.word-math-symbols','n.textContent.includes("插入到当前公式项末尾")'));
  await shot('equation-391-symbols');
  await click('.word-math-symbols '+button('α'));
  const values=['α','乙','丙','丁'];
  const matrix=n=>'\\matrix('+values.map((s,i)=>i<n?s:'□').join('&').replace(/^([^&]*&[^&]*)&/u,'$1@')+')';
  await until(async()=>current(await word())===matrix(1),'insert symbol in existing term');
  assert.equal(formula(await word()).length,1);
  await focus(0,0);
  for(let i=1;i<4;i++){
    await press('Tab','Tab',9);
    await focus(Math.floor(i/2),i%2);
    await press('Enter','Enter',13);
    const field='.form-popover input[aria-label="公式项内容"]';
    await observe(field);
    if(i===1){
      const cursor=(await status()).cursor;
      await call('Input.imeSetComposition',{text:'yi',selectionStart:2,selectionEnd:2});
      assert.equal((await status()).cursor,cursor);
    }
    await typing(values[i]);
    await click('.form-popover button[type=submit]');
    await until(async()=>current(await word())===matrix(i+1),'commit term '+i);
    await focus(Math.floor(i/2),i%2);
  }
  assert.equal((await status()).cursor,before+5);
  await shot('equation-394-matrix');
  await press('Tab','Tab',9);
  await until(()=>evaluate('!document.activeElement.closest("[data-word-equation-ordinal]")'),'leave the last matrix cell');
  await roundtrip(w=>current(w)===matrix(3),w=>current(w)===matrix(4));
  await clickGlyph(line('E0000002'),2);
  await click(tab('insert'));
  await tool('公式结构库');
  await click('.word-math-menu '+button('带指数根式'));
  const root=line('E0000002')+' mroot';
  await observe(root);
  const rootSlots=await node(root,'Array.from(n.querySelectorAll("[data-word-math-slot][tabindex]")).filter(t=>!t.querySelector("[data-word-math-slot]")).map(t=>t.getAttribute("data-word-math-slot"))');
  assert.equal(rootSlots.length,2);
  await press('Tab','Tab',9);
  assert.equal(await evaluate('document.activeElement?.getAttribute("data-word-math-slot")'),rootSlots[1]);
  await shot('equation-392-root');
  const indexed=w=>w.blocks[2].runs.some(r=>r.math?.linear==='√(□&□)');
  await roundtrip(w=>!indexed(w),indexed);
  await saveDocument();
  await reopenSavedOffice(name,paragraph);
  const saved=await word();
  assert.equal(current(saved),matrix(4));
  assert.ok(indexed(saved));
  record('equation-alignment',name,{paths,rootSlots,matrix:current(saved)});
  passed('DOCX-T-391,392,394 categorized symbols, native matrix cells and radical degree');
}

export async function textBoxAlignment(context) {
  const {resize,until,saveDocument,reopenSavedOffice,shot,passed}=context;
  const {scenario,line,clickGlyph,click,node,tool,change,word,observe,press,status,typing,roundtrip,record}=setup(context);
  const name=textBoxAlignmentFixtures[0];
  await resize(1760,1000);
  await scenario(name);
  const frame=id=>paper+'[data-word-text-box="'+id+'"]';
  const box=(w,id='73')=>w.blocks.find(b=>b.drawingId===id);
  const shape=async id=>{
    const selector=frame(id);
    await observe(selector);
    await node(selector,'n.scrollIntoView({block:"center",inline:"center"})');
    if(!await node(selector,'n.hasAttribute("data-selected")')){
      await click(selector);
      if(await node(selector,'n.hasAttribute("data-word-text-edit")'))await press('Escape','Escape',27);
    }
    await observe(selector+'[data-selected]');
    await observe(tab('word-text-box'));
    if(!await node(tab('word-text-box'),'n.ariaSelected==="true"'))await click(tab('word-text-box'));
    await observe(tab('word-text-box')+'[aria-selected=true]');
  };
  const start=await word();
  assert.equal(box(start).box.story,9);
  const cursor=(await status()).cursor;
  const cm=pt=>Number((pt*2.54/72).toFixed(2));
  const dimensions=[];
  for(const [id,axis,label,value] of [
    ['73','width','文本框宽度（厘米）',5.4],
    ['73','height','文本框高度（厘米）',3.6],
    ['72','height','文本框高度（厘米）',4.1],
  ]){
    await shape(id);
    if(id==='72'){
      await observe(ribbon+button('链接到空文本框')+':disabled');
      await observe(ribbon+button('竖排文字')+':disabled');
    }
    const old=box(await word(),id)[axis];
    await change(ribbon+'input[aria-label="'+label+'"]',value);
    const changed=w=>cm(box(w,id)[axis])===value;
    await until(async()=>changed(await word()),'resize box '+id+' '+axis);
    await roundtrip(w=>box(w,id)[axis]===old,changed);
    dimensions.push([id,axis,value]);
  }
  for(const [label,direction] of [['横排文字','horz'],['竖排文字','eaVert'],['横排文字','horz']]){
    await shape('73');
    const prior=box(await word()).box.direction;
    await tool(label);
    const changed=w=>box(w).box.direction===direction && box(w).box.story===9;
    await until(async()=>changed(await word()),'direction of a standalone box with a story id');
    await roundtrip(w=>box(w).box.direction===prior,changed);
  }
  await shot('text-box-396-direction');
  const inside=frame('73')+' [data-word-paper-text]';
  await observe(inside);
  await clickGlyph(inside,2);
  await observe(frame('73')+'[data-word-text-edit]');
  await typing('班');
  const typed=w=>box(w).text==='Wa班tcher';
  await until(async()=>typed(await word()),'edit text in the reshaped box');
  await clickGlyph(line('E0000001'),2);
  await roundtrip(w=>box(w).text==='Watcher',typed);
  assert.equal((await status()).cursor,cursor+7);
  const verify=w=>{
    assert.ok(typed(w));
    for(const [id,axis,value] of dimensions)assert.equal(cm(box(w,id)[axis]),value);
    assert.equal(box(w).box.direction,'horz');
    assert.equal(box(w,'71').text,box(start,'71').text);
    assert.equal(box(w,'72').box.sequence,1);
  };
  verify(await word());
  await saveDocument();
  await reopenSavedOffice(name,frame('73'));
  verify(await word());
  await shot('text-box-397-linked-size-reopen');
  record('text-box-alignment',name,{dimensions,story:9,direction:'horz',text:box(await word()).text});
  passed('DOCX-T-396,397 independent text box direction and continuation dimensions');
}

export const insertAlignmentFixtures=['docx-20-reservoir-table-register.docx','docx-98-pumping-station-wordart.docx'];
export async function insertAlignment(context) {
  const {resize,until,mousePoint,call,toggleMax,saveDocument,reopenSavedOffice,shot,passed}=context;
  const {scenario,line,clickGlyph,node,click,tool,change,word,status,observe,press,roundtrip,record}=setup(context);
  const [tables,art]=insertAlignmentFixtures;
  await resize(1760,1000);
  await scenario(tables);
  const paragraph=line('E0000001');
  const source=await word();
  const start=(await status()).cursor;
  await clickGlyph(paragraph,source.blocks[1].text.length);
  await click(tab('insert'));
  await tool('表格');
  const grid='.word-table-picker-grid';
  const hover=async selector=>call('Input.dispatchMouseEvent',{type:'mouseMoved',...await mousePoint(selector)});
  const cell=grid+' [aria-label="3 行 × 4 列"]';
  await observe(cell);
  await hover(cell);
  const marked=n=>node(grid,'n.querySelectorAll("[data-preview]").length==='+n);
  await until(()=>marked(12),'preview a three-by-four grid');
  await shot('insert-125-grid');
  const more='.word-table-picker '+button('更多行列');
  await hover(more);
  await until(()=>marked(0),'clear grid highlight on pointer leave');
  await click(more);
  const form='.word-table-dimensions ';
  const number=key=>form+'input[aria-label="'+key+'"]';
  await change(number('行数'),0);
  await change(number('列数'),64);
  assert.equal(await node(form.trim(),'n.checkValidity()'),false);
  assert.equal((await status()).cursor,start);
  await change(number('行数'),3);
  await change(number('列数'),4);
  const mode=form+'select';
  await change(mode,'window');
  await observe(number('列宽（厘米）')+':disabled');
  await change(mode,'contents');
  await observe(number('列宽（厘米）')+':disabled');
  await change(mode,'fixed');
  await change(number('列宽（厘米）'),2.54);
  await shot('insert-126-fixed');
  await click(form+'button[type=submit]');
  const fixed=w=>w.blocks[2].type==='table' && w.blocks[2].layout==='fixed' &&
    w.blocks[2].rows.length===3 && w.blocks[2].width.value===288 && w.blocks[2].columnWidths.every(x=>x===72);
  await until(async()=>fixed(await word()),'insert 3x4 native table with exact 72pt columns');
  await roundtrip(w=>w.blocks[2].id===source.blocks[2].id,fixed);
  const first=paper+'table[data-word-table] :is(td,th) p:first-child';
  await click(first);
  await click(tab('insert'));
  await tool('插入段落');
  const confirm='.form-popover button[type=submit]';
  await observe(confirm+':disabled');
  await press('Escape','Escape',27);
  assert.equal((await status()).cursor,start+1);
  await click(first);
  await click(tab('insert'));
  await tool('插入段落');
  await change('.form-popover textarea','单元格第二段');
  await click(confirm+':enabled');
  const inside=w=>fixed(w) && w.blocks[2].rows[0].cells[0].blocks[1]?.text==='单元格第二段' && w.blocks.length===source.blocks.length+1;
  await until(async()=>inside(await word()),'insert paragraph into its own cell');
  await roundtrip(w=>fixed(w)&&!inside(w),inside);
  await saveDocument();
  await reopenSavedOffice(tables,paragraph);
  assert.ok(inside(await word()));
  record('insert-table-alignment',tables,{columns:(await word()).blocks[2].columnWidths,initial:start});
  await toggleMax(false);
  await scenario(art);
  await clickGlyph(paragraph,2);
  await click(tab('insert'));
  await tool('插入艺术字');
  const field=(kind,name)=>'.form-popover '+kind+'[aria-label="'+name+'"]';
  await change(field('input','艺术字正文'),'Station');
  await change(field('select','形态'),'textArchUp');
  await click(confirm);
  const initial=w=>w.blocks.find(b=>b.box?.wordArtPreset==='textArchUp'&&b.text==='Station');
  await until(async()=>initial(await word()),'insert native WordArt');
  const id=initial(await word()).drawingId;
  const frame=paper+'[data-word-text-box="'+id+'"]';
  await node(frame,'n.scrollIntoView({block:"center"})');
  await click(frame);
  await observe(tab('word-text-box'));
  if(!await node(tab('word-text-box'),'n.ariaSelected==="true"'))await click(tab('word-text-box'));
  await tool('编辑艺术字');
  await change(field('input','艺术字正文'),'闸站 98');
  await change(field('select','形态'),'textWave1');
  await change(field('input','文字颜色'),'#a1159d');
  await click(confirm);
  const changed=w=>w.blocks.some(b=>b.drawingId===id && b.text==='闸站 98' && b.box.wordArtPreset==='textWave1' &&
    b.box.paragraphs[0].runs[0].color.toUpperCase()==='#A1159D');
  await until(async()=>changed(await word()),'update text, color and warp in one edit');
  await roundtrip(w=>!!initial(w),changed);
  await saveDocument();
  await reopenSavedOffice(art,paper.trim());
  assert.ok(changed(await word()));
  await observe(paper+'[data-word-art=textWave1] textPath');
  await shot('insert-398-art');
  record('insert-art-alignment',art,{id,preset:'textWave1',color:'#A1159D'});
  passed('DOCX-T-125,126,136,154,398 table insertion, in-cell paragraph and WordArt formatting');
}

export const controlAlignmentFixtures=['docx-06-content-controls.docx'];
export async function controlAlignment(context) {
  const {resize,until,saveDocument,reopenSavedOffice,shot,passed}=context;
  const {scenario,line,clickGlyph,node,click,tool,change,word,status,observe,press,typing,roundtrip,record}=setup(context);
  const name=controlAlignmentFixtures[0];
  await resize(1760,1000);
  await scenario(name);
  const developer=tab('developer');
  const first=line('E0000001');
  const field=label=>'.form-popover [aria-label="'+label+'"]';
  const submit='.form-popover button[type=submit]';
  const ctl=title=>paper+'[data-word-fill-control][aria-label="'+title+'"]';
  const get=(w,title)=>w.contentControls.find(c=>c.title===title);
  const open=async()=>{
    if(!await node(developer,'n.ariaSelected==="true"'))await click(developer);
  };
  const focus=async selector=>{
    await observe(selector);
    await node(selector,'n.scrollIntoView({block:"center"})');
  };
  const start=(await status()).cursor;
  const date='复核日期',picker='.word-date-picker ';
  await focus(ctl(date));
  await click(ctl(date));
  await click(picker+button('清空日期'));
  const clear=w=>get(w,date)?.showingPlaceholder&&!get(w,date).date.fullDate;
  const dated=w=>get(w,date)?.date.fullDate?.startsWith('2024-02-29');
  await until(async()=>clear(await word()),'restore native date prompt');
  await roundtrip(w=>get(w,date).text==='2026-11-25',clear);
  await focus(ctl(date));
  await click(ctl(date));
  await observe(picker+button('清空日期')+':disabled');
  await change(picker+'input[type=date]','2024-02-29');
  await until(async()=>dated(await word()),'refill the same date field');
  await roundtrip(clear,dated);
  const checkbox='检验复核';
  await clickGlyph(first,2);
  await open();
  const map=ribbon+button('XML 映射窗格');
  if(await node(map,'n.disabled'))await observe(map+'[aria-description]');
  await tool('复选框控件');
  await change(field('标题'),checkbox);
  await click(submit);
  await until(async()=>!!get(await word(),checkbox),'insert checkbox');
  await focus(ctl(checkbox));
  await click(ctl(checkbox));
  await until(()=>node(ctl(checkbox),'n===document.activeElement&&n.getAttribute("aria-checked")==="true"'),'retain checkbox focus after click');
  await press(' ','Space',32);
  await until(async()=>get(await word(),checkbox).checked===false,'toggle checkbox with space');
  await roundtrip(w=>get(w,checkbox).checked,w=>!get(w,checkbox).checked);
  await shot('controls-307-check');
  const prompts=[];
  for(const [title,label,rich] of [['值班人','文本控件',false],['交接记录','富文本控件',true]]){
    await clickGlyph(first,2);
    await open();
    await tool(label);
    await change(field('标题'),title);
    await click(submit);
    await until(async()=>get(await word(),title)?.showingPlaceholder,'enter a new blank native control');
    const prompt='请输入'+title;
    await open();
    await tool('控件设计模式');
    await observe(ctl(title)+'[data-word-control-design]');
    await tool('编辑占位文字');
    const id=get(await word(),title).contentControlId;
    await change(field('内容控件'),id);
    await change(field('占位文字'),prompt);
    await click(submit+':enabled');
    const configured=w=>get(w,title)?.text===prompt && get(w,title).showingPlaceholder;
    await until(async()=>configured(await word()),'save native glossary prompt');
    await roundtrip(w=>get(w,title).text!==prompt,configured);
    await open();
    await tool('控件设计模式');
    await until(()=>node(paper+'[data-word-control-design]','!n'),'leave design mode');
    await focus(ctl(title));
    await clickGlyph(ctl(title),2);
    await click(tab('home'));
    await observe(ribbon+'input[aria-label="字号"]'+(rich?':enabled':':disabled'));
    await clickGlyph(ctl(title),2);
    await typing('站内测试');
    const filled=w=>get(w,title).text==='站内测试'&&!get(w,title).showingPlaceholder;
    await until(async()=>filled(await word()),'replace the whole prompt with Chinese text');
    await roundtrip(configured,filled);
    prompts.push({id,title,prompt,rich});
    await shot('controls-304-'+Number(rich));
  }
  await saveDocument();
  await reopenSavedOffice(name,first);
  const saved=await word();
  for(const {title} of prompts) {
    assert.equal(get(saved,title).text,'站内测试');
    assert.ok(get(saved,title).placeholderDocumentPart);
  }
  assert.ok(dated(saved));
  assert.equal(get(saved,checkbox).checked,false);
  record('controls-alignment',name,{start,prompts,date:get(saved,date).date,checkbox});
  passed('DOCX-T-304,305,307,310,311 native control prompts, dates, keyboard checkbox, design and reopen');
}

export const manuscriptAlignmentFixtures=['docx-68-south-reach-grid-and-floating-table.docx'];
export async function manuscriptAlignment(context) {
  const {resize,until,saveDocument,reopenSavedOffice,shot,passed}=context;
  const {scenario,word,observe,line,clickGlyph,click,node,tool,change,roundtrip,record}=setup(context);
  const name=manuscriptAlignmentFixtures[0];
  await resize(1760,1002);
  await scenario(name);
  const initial=await word();
  const layout=w=>w.sections[1].pageLayout;
  const source=layout(initial);
  const p=line('00006806');
  const field=title=>'.form-popover [aria-label="'+title+'"]';
  const type=field('网格类型');
  const submit='.form-popover button[type=submit]';
  const open=async()=>{
    await clickGlyph(p,2);
    await click(ribbon+'[role=tab][aria-label="页面"]');
    await tool('稿纸与网格');
    await observe(type);
  };
  const sheet=paper+'svg[data-word-manuscript-grid="20x24"]';
  const manuscript=w=>{
    const a=layout(w),g=a.grid?.manuscript;
    return a.orientation==='portrait' && a.textDirection==='tbRl' && a.grid?.type==='linesAndChars' &&
      g?.rows===24 && g.columns===20 && g.color==='297A56' && a.grid.linePitch>0;
  };
  const verifySheet=async()=>{
    await observe(sheet);
    assert.equal(await node(sheet,'n.querySelector("path").getAttribute("stroke").toUpperCase()'),'#297A56');
    assert.equal(await node(sheet,'n.querySelector("path").getAttribute("d").split("M").length-1'),46);
    assert.ok(await node(sheet,'n.getBoundingClientRect().width>0&&n.getBoundingClientRect().height>0&&getComputedStyle(n).pointerEvents==="none"'));
    await node(sheet,'n.scrollIntoView({block:"center"})');
  };
  await open();
  assert.equal(await node(type,'n.value'),'lines');
  await change(type,'manuscript');
  await change(field('稿纸行数'),24);
  await change(field('稿纸列数'),20);
  await change(field('稿纸颜色'),'#297a56');
  await change(field('稿纸文字方向'),'tbRl');
  await change(field('稿纸页面方向'),'portrait');
  await shot('docx-t178-settings');
  await click(submit);
  await until(async()=>manuscript(await word()),'apply manuscript settings to the annex');
  await roundtrip(w=>layout(w).grid?.type===source.grid.type&&!layout(w).grid.manuscript,manuscript);
  await verifySheet();
  await saveDocument();
  await reopenSavedOffice(name,paper.trim());
  const after=await word();
  assert.ok(manuscript(after));
  assert.deepEqual(after.sections[0].pageLayout,initial.sections[0].pageLayout);
  assert.deepEqual(after.blocks.map(b=>b.text),initial.blocks.map(b=>b.text));
  await verifySheet();
  await shot('docx-t178-manuscript-reopen');
  await click('button.document-mode[aria-label="编辑"]');
  await observe(ribbon.trim());
  await open();
  assert.equal(await node(type,'n.value'),'manuscript');
  assert.equal(await node(field('稿纸行数'),'n.valueAsNumber'),24);
  assert.equal(await node(field('稿纸颜色'),'n.value.toLowerCase()'),'#297a56');
  await change(type,'default');
  await click(submit);
  const plain=w=>!layout(w).grid && layout(w).orientation===source.orientation &&
    (layout(w).textDirection||'lrTb')===(source.textDirection||'lrTb');
  await until(async()=>plain(await word()),'plain paper restores orientation and writing direction');
  await roundtrip(manuscript,plain);
  await saveDocument();
  await reopenSavedOffice(name,paper.trim());
  assert.ok(plain(await word()));
  await observe(p);
  assert.equal(await node(sheet,'!!n'),false);
  await node(p,'n.scrollIntoView({block:"center"})');
  await shot('docx-t178-plain-reopen');
  record('docx-t178-grid',name,{initial:source,manuscript:layout(after),plain:layout(await word())});
  passed('DOCX-T178-manuscript');
}

export async function paragraphLayoutEnds(context){
  const {resize,until,shot,passed,evaluate,call}=context;
  const {scenario,clickGlyph,click,node,tool,word,observe,status,idle,record}=setup(context);
  await resize(1760,1000);
  await scenario(paragraphLayoutAlignmentFixtures[0]);
  const initial=await status(),start=await word();
  const paras=start.blocks.filter(p=>p.type==='paragraph');
  const line=i=>paper+'p[data-paragraph="'+paras[i].id+'"]';
  const title=paras.findIndex(p=>p.text==='设备交接');
  assert.ok(title>0);
  const progress=ribbon+'.word-layout-progress';
  const band='.word-paragraph-overlay:not([hidden]) .word-paragraph-band:not([hidden])';
  const grip='.word-paragraph-overlay:not([hidden]) .word-paragraph-grip:not([hidden])';
  const target=tab('paragraph-layout')+'[aria-selected=true]';
  const events=[];
  const log=data=>{events.push(data);record('paragraph-layout-ends',null,{events})};
  const geometry=async i=>evaluate('('+function(sel,band,progress){
    const para=document.querySelector(sel),rect=para.getBoundingClientRect();
    const strip=document.querySelector(band)?.getBoundingClientRect();
    const grips=Array.from(document.querySelectorAll('.word-paragraph-overlay [data-word-layout-handle]'))
      .filter(n=>n.getClientRects().length).map(n=>{
        const r=n.getBoundingClientRect();
        return {name:n.dataset.wordLayoutHandle,x:r.left+r.width/2,y:r.top+r.height/2};
      });
    return {page:para.closest('[data-document-page]').dataset.documentPage,top:rect.top,
      visible:rect.bottom>140&&rect.top<innerHeight-40,bandTop:strip?.top,delta:strip&&Math.max(Math.abs(rect.top-strip.top),Math.abs(rect.left-strip.left)),
      grips,position:document.querySelector(progress)?.textContent,spacing:document.querySelector('.document-ribbon:not([hidden]) input[aria-label="多倍行距"]')?.valueAsNumber};
  }.toString()+')('+[line(i),band,progress].map(s=>JSON.stringify(s)).join(',')+')');
  const expect=async i=>{
    await observe(target);await observe(progress+'[data-word-layout-paragraph="'+paras[i].id+'"]');
    await until(async()=>{const a=await geometry(i);return a.visible&&a.delta<1.5},'band follows '+i);
    const a=await geometry(i);
    log({stage:'at',i,...a});
    assert.equal(a.grips.length,6);
    assert.equal(a.position,'第 '+(i+1)+' / '+paras.length+' 段');
    assert.equal(await node(ribbon+button('上一段'),'n.disabled'),i===0);
    assert.equal(await node(ribbon+button('下一段'),'n.disabled'),i===paras.length-1);
    const format=paras[i].paragraphFormat;
    assert.equal(a.spacing,Number((format?.lineRule&&format.lineRule!=='auto'?null:((format?.lineSpacing||1).toFixed(2)))));
    return a;
  };
  const enter=async i=>{
    await clickGlyph(line(i),1);
    await click(grip);
    await observe('.word-paragraph-actions '+button('段落布局'));
    await idle();if(i===title)await shot('paragraph-384-actions');
    await click('.word-paragraph-actions '+button('段落布局'));
    return expect(i);
  };
  const close=async()=>{
    await tool('关闭段落布局');
    await until(()=>node(tab('paragraph-layout'),'!n'),'leave paragraph layout');
    assert.ok(await node('.word-paragraph-overlay','!Array.from(n.querySelectorAll("[data-word-layout-handle]")).some(b=>b.getClientRects().length)'));
  };
  const a=await enter(title);await shot('paragraph-384-handles');
  const free=async state=>{
    const blocked=await evaluate('('+function(points){return points.filter(p=>document.elementFromPoint(p.x,p.y)?.closest('[data-word-layout-handle]'))}.toString()+')('+JSON.stringify(state.grips)+')');
    assert.deepEqual(blocked,[]);
  };
  await clickGlyph(line(title+1),3);
  const b=await expect(title+1);
  await close();await free(b);
  const points=await evaluate('('+function(sel){
    const p=document.querySelector(sel),walk=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    while(walk.nextNode()){
      const t=walk.currentNode;if(t.length<7)continue;
      return [1,3,5].map(i=>{const r=new Range();r.setStart(t,i);r.collapse(true);const pos=r.getBoundingClientRect();return {x:pos.left,y:pos.top+pos.height/2}});
    }
  }.toString()+')('+JSON.stringify(line(title+1))+')');
  const send=(type,i)=>call('Input.dispatchMouseEvent',{type,button:'left',buttons:type==='mouseReleased'?0:1,...points[i],clickCount:1});
  await send('mousePressed',0);await send('mouseMoved',1);await send('mouseMoved',2);await send('mouseReleased',2);await idle();
  const selection=await evaluate('getSelection().toString()');
  assert.ok(selection.length>1&&paras[title+1].text.includes(selection));log({stage:'drag after close',selection});
  const first=await enter(0);await shot('paragraph-385-first');
  let next;
  for(let i=1;i<=title;i++){await tool('下一段');next=await expect(i)}
  assert.notEqual(first.page,next.page);assert.equal(next.page,a.page);
  for(let i=title-1;i>=0;i--){await tool('上一段');await expect(i)}
  await close();
  await enter(paras.length-1);await shot('paragraph-385-last');await close();
  const after=await status();
  assert.equal(after.revision,initial.revision);assert.equal(after.cursor,initial.cursor);assert.equal(after.dirty,false);
  passed('UI-T384','UI-T385');
}
