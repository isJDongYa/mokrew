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
// Exercise list and style controls against actual file-tree copies. Model and
// history reads come from the desktop session, not exported document XML.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {book,open,ribbon,action,sha,q} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
export {book};
export const named=['docx-18-named-style-inheritance.docx'];
const menu='.overlay-layer .word-numbering-menu',gallery='.word-paragraph-gallery[role=dialog]';
const button=v=>' button[aria-label="'+v+'"]';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const item=v=>'.menu [role^=menuitem][aria-label="'+v+'"]';
const paper='.document-body .office-page';
const p=b=>paper+' p[data-paragraph="'+b.id+'"]';
const ui=s=>'document.querySelector('+q(s)+')';
const tile=id=>gallery+' [data-word-paragraph-style="'+id+'"]';
const pane='.word-style-pane:not([hidden])';
const dialog='dialog.word-settings[open]';
const shape=b=>({text:b.text,style:b.styleId,level:b.numberingLevel,num:b.numberingId,type:b.listType,
  label:b.listMarker?.text,font:b.listMarker?.textStyle?.fontFamily,outline:b.outlineLevel,
  left:b.paragraphFormat?.leftIndent,hanging:b.paragraphFormat?.hangingIndent,format:b.numberingDefinition?.format});
const model=w=>w.blocks.map(shape);
const digest=v=>sha(JSON.stringify(v));
const styles=w=>w.styleSheet.styles;
const style=(w,id)=>styles(w).find(s=>s.id===id);
const styleModel=w=>({blocks:model(w),styles:styles(w).map(s=>[s.id,s.basedOn,s.next,s.runFormat,s.paragraphFormat])});
async function start(c,key,name=book[0]){
  const t=await open(c,name,key),{d,idle,log,click}=t;
  const {evaluate,until}=c;
  const shot=label=>c.shot(key+'-'+label);
  const press=async label=>{await clickWordRibbon(c,'button[aria-label="'+label+'"]:enabled');await idle()};
  const tabTo=async id=>{if(!await evaluate(ui(tab(id))+'?.ariaSelected==="true"'))await click(tab(id));await d.observe(tab(id)+'[aria-selected=true]')};
  const home=async label=>{await tabTo('home');await press(label)};
  const choose=async(i,j=i,a=0,b,reverse=false)=>{
    const w=await d.word(),first=w.blocks[i],last=w.blocks[j];
    const end=b??last.text.length;
    await d.clickGlyph(p(first),Math.min(2,first.text.length));
    const text=await d.select(p(first),p(last),a,end,reverse);await idle();
    if(i===j&&a<end)assert.equal(text,first.text.slice(a,end));
    log('range',{i,j,a,end,reverse,text});return text;
  };
  const caret=async(i,offset=2)=>choose(i,i,offset,offset);
  const list=async(kind,title)=>{
    await home(kind+'选项');await d.observe(menu);
    if(title)await pick(title);
  };
  const pick=async title=>{
    const selector=menu+button(title);
    await d.observe(selector+':enabled');
    await evaluate(ui(selector)+'.scrollIntoView({block:"nearest"})');await idle();await click(selector);
  };
  const escape=async()=>{await d.press('Escape','Escape',27);await idle()};
  const enter=()=>d.press('Enter','Enter',13);
  const step=async(label,work,read=model)=>{
    const before=read(await d.word()),depth=(await d.status()).cursor;
    await work();await t.wait(depth+1);
    const w=await d.word(),after=read(w);
    assert.notDeepEqual(after,before);
    log(label,{depth:depth+1,before:digest(before),after:digest(after)});
    await t.round(async(stage,n)=>{
      const live=read(await d.word());assert.deepEqual(live,n?after:before,label+' '+stage);
      log(label+' '+stage,{depth:(await d.status()).cursor,actual:digest(live)});
    });
    return w;
  };
  const save=async(label,read=model)=>{
    const before=read(await d.word()),status=await d.status();
    assert.equal(status.dirty,true);await c.saveDocument();
    const bytes=readFileSync(join(c.project,name)),output=sha(bytes);
    await c.reopenSavedOffice(name,'.office-page');await idle();
    const now=await d.status(),w=await d.word();
    assert.notEqual(now.id,status.id);assert.ok(!now.dirty);
    assert.deepEqual(read(w),before,label+' cold');
    const source=sha(readFileSync(join(c.mediaFixture,'__echoink_document_fixtures__','docx',name)));
    assert.equal(source,t.report.source);log(label+' cold',{output,source,model:digest(before)});
    d.record(key+'-output',name,{digest:output});await shot(label+'-cold');
    return {w,zip:unzipSync(bytes)};
  };
  const resume=async()=>{await click('button.document-mode[aria-label=编辑]');await d.observe(tab('home'));await idle()};
  const paperMarks=async(label,i,expected)=>{
    const rows=(await d.word()).blocks.slice(i,i+expected.length);
    const marks=await evaluate('('+function(selectors){
      return selectors.map(s=>{
        const node=document.querySelector(s),mark=node?.querySelector('.word-list-marker');
        return {label:mark?.dataset.listMarker??null,drawn:mark?.textContent??null,
          font:mark?getComputedStyle(mark).fontFamily:null,left:node?.style.marginLeft};
      });
    }+')('+q(rows.map(p))+')');
    log(label,{rows:rows.map(shape),marks});
    assert.deepEqual(rows.map(b=>b.listMarker?.text??null),expected);
    assert.deepEqual(marks.map(m=>m.label),expected);
    return rows;
  };
  return {...t,shot,press,tabTo,home,choose,caret,list,pick,escape,enter,step,save,resume,paperMarks};
}

const bullets=[
  ['项目符号','•'],['方形项目符号','▪'],['菱形','◆'],['四菱形','❖'],['箭头','➢'],['对勾','✓'],['空心星形','✧'],
];
const numbers=[
  ['中文编号','一、 二、 三、 四、 五、'],['中文括号编号','（一） （二） （三） （四） （五）'],
  ['编号','1. 2. 3. 4. 5.'],['括号编号','（1） （2） （3） （4） （5）'],['圆圈编号','① ② ③ ④ ⑤'],
  ['右括号编号','1) 2) 3) 4) 5)'],['罗马数字','I. II. III. IV. V.'],['大写字母编号','A. B. C. D. E.'],['字母编号','a. b. c. d. e.'],
];
async function cards(c,bullet){
  const t=await start(c,bullet?'h034':'h039'),{d}=t;
  const kind=bullet?'项目符号':'编号';
  const cases=bullet?bullets:numbers;
  for(const [i,[name,sequence]] of cases.entries()){
    const labels=bullet?Array(4).fill(sequence):sequence.split(' ');
    const key='card-'+(i+1);
    if(i)await t.resume();
    await t.choose(4,6,0,6);
    await t.list(kind);
    const selector=menu+button(name);
    const preview=await c.evaluate('Array.from('+ui(selector)+'.querySelectorAll(".word-numbering-preview"),n=>n.textContent)');
    t.log('choose',{name,preview});assert.deepEqual(preview,labels.slice(0,3));
    if(!i)await t.shot('presets');
    await t.step(key,()=>t.pick(name));
    const rows=await t.paperMarks(name,4,labels.slice(0,3));
    assert.ok(rows[0].numberingId&&rows.every(b=>b.numberingId===rows[0].numberingId&&b.paragraphFormat.leftIndent===24&&b.paragraphFormat.hangingIndent===18));
    assert.deepEqual(rows.map(b=>b.text),t.word.blocks.slice(4,7).map(b=>b.text));
    await t.caret(6,rows[2].text.length);
    await t.step(key+' enter',t.enter);
    await t.paperMarks(name+' enter',4,labels.slice(0,4));
    if(!bullet){
      await t.step(key+' type',()=>d.typing('续项'));
      await t.caret(7,2);await t.step(key+' second enter',t.enter);
      await t.paperMarks(name+' second enter',4,labels);
    }
    await t.shot(key);
    await t.save(key);await t.paperMarks(name+' reopened',4,labels);
  }
  c.passed(bullet?'UI-H034':'UI-H039');
}
export const bulletCards=c=>cards(c,true);
export const numberCards=c=>cards(c,false);

export async function listRemove(c){
  const t=await start(c,'h033-038'),{d,word}=t;
  const texts=w=>w.blocks.map(b=>b.text);
  const choose=async(kind,choice)=>{await t.list(kind);await t.pick(choice)};
  await t.choose(4,7,0,8);
  await t.step('separate bullets',()=>choose('项目符号','菱形'));
  const own=(await d.word()).blocks.slice(4,8).map(shape);
  await t.choose(8,10,0,5);
  await t.list('项目符号');await t.shot('real-list');await t.step('remove',()=>t.pick('无'));
  const after=await d.word();assert.deepEqual(texts(after),texts(word));assert.deepEqual(after.blocks.slice(4,8).map(shape),own);
  await t.paperMarks('remove original only',8,[null,null,null]);
  await t.save('removed');await t.resume();
  await t.choose(4,7,0,8);
  await t.step('four numbers',()=>choose('编号','编号'));
  const previous=(await d.word()).blocks[4].numberingId;
  await t.choose(5,6,0,5,true);await t.list('编号');await t.shot('reverse');
  await t.step('remove reverse middle',()=>t.pick('无'));
  const check=async stage=>{
    const rows=await t.paperMarks(stage,4,['1.',null,null,'2.']);
    assert.deepEqual(rows.map(b=>b.numberingId??null),[previous,null,null,previous]);
    assert.deepEqual(texts(await d.word()),texts(word));
  };
  await check('remaining');await t.shot('result');await t.save('number');await check('cold numbering');
  c.passed('UI-H033','UI-H038');
}

export async function listHierarchy(c){
  const t=await start(c,'h040-041'),{d}=t;
  await t.caret(3);await t.list('编号');
  const disabled=menu+button('更改编号级别');
  await d.observe(disabled+':disabled');
  const entries=await c.evaluate('Array.from(document.querySelectorAll("[data-word-list-choice=outline]"),b=>[b.ariaLabel,b.textContent])');
  t.log('outlines',{entries});assert.equal(entries.length,10);assert.ok(entries.some(([,v])=>v.includes('H3')));
  await c.evaluate(ui(disabled)+'.scrollIntoView({block:"nearest"})');await t.shot('options');await t.escape();
  const set=async name=>{
    await t.choose(3,7,0,4);
    await t.list('编号');
    await t.step(name,()=>t.pick(name));
  };
  const change=async (position,n)=>{
    await t.caret(position);await t.list('编号');await t.pick('更改编号级别');
    await d.observe(item('第 9 级'));
    if(position===4)await t.shot('list-levels');
    await t.step('level '+position+' to '+n,()=>t.click(item('第 '+n+' 级')));
    const b=(await d.word()).blocks[position];
    t.log('level',{position,b:shape(b)});assert.equal(b.numberingLevel,n-1);assert.equal(b.styleId,'Heading'+n);
    assert.equal(b.outlineLevel,n-1);assert.equal(b.paragraphFormat.leftIndent,24*n);
  };
  await set('数字标题分级');
  await change(4,2);await change(5,3);await change(7,2);
  const nums=['1.','1.1.','1.1.1.','2.','2.1.'];
  await t.paperMarks('initial hierarchy',3,nums);
  await change(5,2);await t.paperMarks('promote',3,['1.','1.1.','1.2.','2.','2.1.']);
  await change(5,3);await t.paperMarks('nested again',3,nums);await t.shot('linked');
  await set('章、节、条');await t.paperMarks('chapter',3,['第一章','第一节','第一条','第二章','第一节']);await t.shot('different');
  await set('多级编号');await t.paperMarks('decimal',3,['1','1.1','1.1.1','2','2.1']);
  await set('数字标题分级');await t.paperMarks('restore heading links',3,nums);
  await t.caret(1);await t.tabTo('reference');await t.press('目录');
  await t.step('insert outline TOC',()=>t.click(item('3 级目录')));
  const toc=w=>{
    const table=w.contentsTables[0];assert.ok(table);
    const rows=table.paragraphIds.map(id=>w.blocks.find(b=>b.id===id));
    const sample=rows.slice(0,5).map(shape);
    t.log('TOC',{sample});assert.deepEqual(sample.map(p=>p.style?.toUpperCase()),['TOC1','TOC2','TOC3','TOC1','TOC2']);
    for(const [i,b] of sample.entries())assert.ok(b.text.includes(t.word.blocks[3+i].text.slice(0,4)));
  };
  toc(await d.word());await t.shot('toc');
  const {w,zip}=await t.save('multilevel');toc(w);
  const xml=strFromU8(zip['word/numbering.xml']);for(const level of [1,2,3])assert.ok(xml.includes('w:pStyle w:val="Heading'+level+'"'));
  c.passed('UI-H040','UI-H041');
}

export async function listCustom(c){
  const t=await start(c,'h035-037-042'),{d}=t;
  await t.choose(8,10,0,4);await t.list('项目符号');
  const extra=await c.evaluate('Array.from(document.querySelectorAll("[data-word-list-choice=other]"),b=>[b.ariaLabel,b.querySelector(".word-numbering-preview").textContent,b.disabled])');
  assert.equal(extra.length,15);assert.ok(extra.every(([,g,disabled])=>g.trim()&&!disabled));t.log('local presets',{extra});
  const originalSelection=await c.evaluate('getSelection().toString()'),history=(await d.status()).cursor;
  await t.pick('更多项目符号');await d.observe(menu+'[aria-label=更多项目符号]');await t.shot('local');
  await t.escape();assert.equal((await d.status()).cursor,history);
  const restored=await c.evaluate('getSelection().toString()');assert.ok(restored.includes('比对报警记录'));assert.equal(restored,originalSelection);
  t.log('restored selection',{originalSelection,restored});
  await t.list('项目符号');await t.pick('更多项目符号');
  await t.step('local choice',()=>t.pick('★'));
  await t.paperMarks('target',8,['★','★','★']);assert.equal((await d.word()).blocks[7].listType,undefined);
  await t.list('项目符号');await t.pick('更多项目符号');
  await d.observe(menu+button('★')+'[aria-checked=true]');await t.escape();
  const custom=async(kind,fields,expected,apply)=>{
    const before=await d.word(),cursor=(await d.status()).cursor;
    await t.list(kind,'自定义列表');
    for(const [key,value] of Object.entries(fields))await d.fill(key,value);
    const sample=await c.evaluate('Array.from(document.querySelectorAll("dialog.word-settings .word-numbering-preview span"),e=>[e.textContent,e.style.fontFamily])');
    assert.equal(sample[0][0],expected);t.log('preview '+kind,{fields,sample,apply});
    await t.shot((kind==='编号'?'number':'glyph')+(apply?'-apply':'-cancel'));
    if(apply)await t.step(kind,d.submit);
    else{
      await t.escape();
      assert.equal((await d.status()).cursor,cursor);assert.deepEqual((await d.word()).numbering,before.numbering);
    }
  };
  const glyph={pattern1:'✦',font1:'Tahoma'};
  await t.choose(8,10,0,4);await custom('项目符号',glyph,'✦',false);
  await t.choose(8,10,0,4);await custom('项目符号',glyph,'✦',true);
  const rows=await t.paperMarks('custom marker',8,['✦','✦','✦']);
  for(const [i,b] of rows.entries()){
    assert.equal(b.listMarker.textStyle.fontFamily,'Tahoma');
    assert.deepEqual(b.runs,t.word.blocks[8+i].runs);
  }
  const fields={start1:7,pattern1:'第%1项',align1:10,indent1:42};
  await t.choose(4,6,0,4);await custom('编号',fields,'第7项',false);
  await t.choose(4,6,0,4);await custom('编号',fields,'第7项',true);
  const nums=await t.paperMarks('custom number',4,['第7项','第8项','第9项']);
  for(const b of nums)assert.deepEqual([b.paragraphFormat.leftIndent,b.paragraphFormat.hangingIndent],[42,32]);
  await t.save('custom');await t.paperMarks('numbers reopened',4,['第7项','第8项','第9项']);
  await t.paperMarks('bullets reopened',8,['✦','✦','✦']);
  c.passed('UI-H036','UI-H037','UI-H042');
}

const form='.form-popover form';
const field=name=>form+' [aria-label="'+name+'"]';
const submit=form+' button[type=submit]';
async function openStyle(t){
  await t.tabTo('home');await t.click(ribbon+' .word-quick-styles'+button('样式图库')+':enabled');await t.d.observe(gallery);
}
async function chooseTile(c,t,id){
  const selector=tile(id);
  await t.d.observe(selector);
  await c.evaluate(ui(selector)+'.scrollIntoView({block:"center"})');await t.idle();await t.click(selector);
}
async function createStyle(c,t,viaPane,name,base,conflict){
  const {d}=t,initial=styleModel(await d.word()),cursor=(await d.status()).cursor;
  let attempt=0;
  const show=async()=>{
    if(!viaPane){
      await openStyle(t);await t.shot('gallery-actions-'+(++attempt));
      assert.ok(await c.evaluate(ui(gallery+button('新建样式'))+'.textContent.includes("…")'));
    }
    await t.click((viaPane?pane:gallery)+button('新建样式'));await d.observe(field('样式名称'));
  };
  await show();await c.valueOf(field('样式名称'),conflict);await d.observe(submit+':disabled');
  const warning=await c.evaluate(ui(form+' output')+'.textContent');
  assert.match(warning,/同名/);t.log('duplicate blocked',{conflict,warning});await t.shot('duplicate');
  await c.valueOf(field('样式名称'),'取消创建');await d.observe(submit+':enabled');
  await t.escape();assert.deepEqual(styleModel(await d.word()),initial);assert.equal((await d.status()).cursor,cursor);
  await show();await c.valueOf(field('样式名称'),name);await c.valueOf(field('父样式'),base);
  await c.valueOf(field('后续段落样式'),'Normal');await c.valueOf(field('创建后'),'apply');await t.shot('create');
  const w=await t.step('create and apply',()=>t.click(submit+':enabled'),styleModel);
  const id=name.replaceAll(' ','');const entry=style(w,id);
  t.log('created',{entry,paragraph:shape(w.blocks[4])});
  assert.equal(entry.basedOn,base);assert.equal(entry.next,'Normal');assert.equal(entry.name,name);assert.equal(w.blocks[4].styleId,id);
  return id;
}
export async function styleCreate(c){
  const t=await start(c,'h073');
  await t.choose(4,4,0,4,true);
  const id=await createStyle(c,t,false,'北湾 交接提示','Normal','Normal');
  await t.caret(4);await openStyle(t);await t.d.observe(tile(id)+'[aria-checked=true]');await t.shot('new-card');await t.escape();
  const {w,zip}=await t.save('created',styleModel);
  assert.ok(strFromU8(zip['word/styles.xml']).includes('w:styleId="'+id+'"'));
  assert.equal(w.blocks[4].styleId,id);
  c.passed('UI-H073');
}
function appearance(w){
  return w.blocks.slice(3,7).map(b=>({text:b.text,style:b.styleId,align:b.paragraphFormat?.alignment,
    direct:b.directParagraphFormat,runs:b.runs.map(r=>[r.text,r.bold,r.fontSize,r.directFormat])}));
}
export async function styleClear(c){
  const t=await start(c,'h074'),{d}=t;
  await t.choose(4,5,0,5);
  const centered=await t.step('center two',()=>t.home('居中'),appearance);
  const before=appearance(centered);assert.ok(before[1].runs[0][1]&&before[2].runs[0][1]);
  assert.equal(before[1].align,'center');assert.equal(before[2].align,'center');
  await t.choose(4,5,0,2,true);await openStyle(t);await t.shot('selection');
  await t.step('clear mixed',()=>t.click(gallery+button('清除格式')),appearance);
  const after=appearance(await d.word());
  t.log('direct formatting',{before,after});
  assert.deepEqual(before.map(b=>b.text),after.map(b=>b.text));
  assert.deepEqual(before.map(b=>b.style),after.map(b=>b.style));
  assert.deepEqual([after[0],after[3]],[before[0],before[3]]);
  assert.notEqual(after[1].align,'center');assert.ok(!after[1].runs[0][1]);
  assert.equal(after[2].align,'center');assert.ok(!after[2].runs[0][1]&&after[2].runs[1][1]);
  assert.equal(after[2].runs[0][0],before[2].text.slice(0,2));
  await t.shot('mixed');await t.save('cleared',appearance);
  c.passed('UI-H074');
}

export async function styleCards(c){
  const t=await start(c,'h072-075'),{d}=t;
  const rows=w=>w.blocks.slice(4,6);
  const original=rows(t.word).map(b=>b.text);
  const names=['Heading1','Heading2','Heading3','Heading4','Caption','List','ListNumber','ListBullet','ListContinue','Header','Footer','Subtitle','Normal','Heading7'];
  const grid=gallery+' .word-style-gallery-tiles';
  for(const [i,id] of names.entries()){
    if(i)await t.resume();
    await t.choose(4,5,0,4,true);await openStyle(t);
    if(!i){
      const cards=await c.evaluate('('+function(g){
        const el=document.querySelector(g);
        return {columns:getComputedStyle(el).gridTemplateColumns.split(' ').length,overflow:el.scrollHeight-el.clientHeight,
          ids:[...el.children].map(b=>b.dataset.wordParagraphStyle)};
      }+')('+q(grid)+')');
      t.log('presets',{cards});assert.equal(cards.columns,5);assert.ok(cards.overflow>0);
      for(const id of names.slice(0,-1))assert.ok(cards.ids.slice(0,25).includes(id),id);
      assert.ok(!cards.ids.includes('Heading7'));await t.shot('gallery');
    }
    if(id==='Heading7'){
      await t.click(gallery+' .word-style-gallery-more');
      await d.observe(tile(id));await c.evaluate(ui(tile(id))+'.scrollIntoView({block:"nearest"})');await t.idle();
      const top=await c.evaluate(ui(grid)+'.scrollTop');t.log('more styles',{top});assert.ok(top>0);await t.shot('more');
    }
    const after=await t.step(id,()=>chooseTile(c,t,id));
    const def=style(after,id),head=id.startsWith('Heading')?Number(id.at(-1))-1:undefined;
    const inspect=w=>{
      const group=rows(w);assert.deepEqual(group.map(b=>b.text),original);
      for(const b of group){
        assert.equal(b.styleId,id,id);assert.equal(b.outlineLevel,head,id);
      }
      assert.equal(w.blocks[3].styleId,t.word.blocks[3].styleId);
      assert.equal(w.blocks[6].styleId,t.word.blocks[6].styleId);
      assert.deepEqual(style(w,id),style(t.word,id));if(def.basedOn)assert.ok(style(w,def.basedOn));
    };
    inspect(after);t.log('applied',{id,basedOn:def.basedOn,sample:rows(after).map(shape)});
    await t.shot(id);const {w}=await t.save(id);inspect(w);
  }
  await t.resume();await t.caret(4);await openStyle(t);
  await d.observe(tile('Heading7')+'[aria-checked=true]');await t.shot('current');await t.escape();
  assert.equal((await d.cursor()).id,t.word.blocks[4].id);
  c.passed('UI-H072','UI-H075');
}

export async function namedPane(c){
  const t=await start(c,'t104-105-107',named[0]),{d}=t;
  await t.choose(4,4,0,8);await t.home('样式窗格');
  const id=await createStyle(c,t,true,'Desk Summary','MeasurementBase','TransferNote');
  const paneCard=pane+' [data-word-pane-style='+id+'][aria-pressed=true]';
  await d.observe(paneCard);await t.shot('applied');
  const list=pane+' .word-style-options',filter=pane+' select[aria-label=显示]',preview=pane+' input[aria-label=显示预览]';
  const inspect=async label=>{
    const state=await c.evaluate('('+function(s){
      const root=document.querySelector(s),sample=root.querySelector('[data-word-pane-style=Heading1]');
      const css=getComputedStyle(sample);
      return {top:root.scrollTop,max:root.scrollHeight-root.clientHeight,preview:root.hasAttribute('data-preview'),
        filter:root.closest('.word-style-pane').querySelector('select').value,size:css.fontSize,weight:css.fontWeight,
        ids:[...root.children].map(n=>[n.dataset.wordPaneStyle,n.innerText])};
    }+')('+q(list)+')');
    t.log(label,{state});return state;
  };
  await c.evaluate(ui(list)+'.scrollTop=81');await t.idle();
  const before=await inspect('before');assert.ok(before.preview&&before.top>0&&before.max>81);
  await t.click(preview);
  const plain=await inspect('off');assert.deepEqual(before.ids,plain.ids);assert.equal(plain.top,before.top);
  assert.ok(!plain.preview&&(before.size!==plain.size||before.weight!==plain.weight));await t.shot('plain');
  await c.valueOf(filter,'used');await t.idle();const used=await inspect('used');
  assert.ok(used.ids.length<plain.ids.length&&used.ids.some(([s])=>s===id)&&!used.ids.some(([s])=>s==='SpareJacket'));
  await t.click(preview);const sample=await inspect('used and preview');
  assert.equal(sample.filter,'used');assert.equal(sample.size,before.size);await t.shot('used');
  await t.click(pane+button('关闭样式窗格'));await t.caret(4);await openStyle(t);
  await d.observe(tile(id)+'[aria-checked=true]');await t.shot('gallery');await t.escape();
  await t.save('new',styleModel);await t.resume();await t.caret(4);await t.home('样式窗格');
  await d.observe(paneCard);const fresh=await inspect('reopened');assert.deepEqual(fresh.ids,used.ids);
  assert.equal(fresh.filter,'used');assert.ok(fresh.preview);await t.click(pane+button('关闭样式窗格'));
  await t.tabTo('design');await t.press('删除未使用样式');
  const choose=label=>c.valueOf(field('要删除的样式'),label);
  for(const [name,reason] of [['Normal',/内置/],['MeasurementBase',/继承/],[id,/正文/],['FooterGuard',/页脚/]]){
    await choose(name);await d.observe(submit+':disabled');
    const warning=await c.evaluate(ui(form+' output')+'.textContent');assert.match(warning,reason);t.log('protected',{name,warning});
  }
  await t.shot('protected');await choose('SpareJacket');await t.step('delete unused',()=>t.click(submit+':enabled'),styleModel);
  assert.ok(!style(await d.word(),'SpareJacket'));const {w}=await t.save('deleted',styleModel);
  assert.ok(!style(w,'SpareJacket')&&style(w,id)&&style(w,'MeasurementBase'));
  c.passed('UI-T104','UI-T105','UI-T107');
}

export async function namedUpdate(c){
  const t=await start(c,'t106',named[0]),{d}=t;
  const read=w=>({base:style(w,'MeasurementBase').runFormat,
    rows:w.blocks.slice(4,8).map(b=>[b.styleId,b.text,b.runs.map(r=>[r.text,r.fontSize,r.directFormat])])});
  await t.choose(6,7,0,6);await openStyle(t);
  await t.step('two base paragraphs',()=>chooseTile(c,t,'MeasurementBase'),read);
  await t.choose(7,7,0,4);await t.step('local size',()=>t.home('增大字号'),read);
  await t.choose(7,7,0,4);
  const before=await d.word(),old=style(before,'MeasurementBase').runFormat.fontSize;
  const size=before.blocks[7].runs[0].fontSize;assert.ok(size>old);
  const selected=ribbon+' [data-word-style-tile=MeasurementBase][aria-pressed=true]';
  await d.observe(selected);const point=await c.mousePoint(selected);
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,...point,button:'right',clickCount:1});
  await d.observe(item('根据选区更新样式'));await t.shot('update');
  const w=await t.step('update base',()=>t.click(item('根据选区更新样式')),read);
  t.log('local and inherited',{before:read(before),after:read(w)});
  assert.equal(style(w,'MeasurementBase').runFormat.fontSize,size);
  for(let i=4;i<=7;i++){
    const b=w.blocks[i];
    assert.equal(b.styleId,i<6?'TransferNote':'MeasurementBase');
    for(const [j,run] of b.runs.entries()){
      const prev=before.blocks[i].runs[j];
      assert.deepEqual(run.directFormat,prev.directFormat);
      if(!run.styleId)assert.equal(run.fontSize,prev.directFormat?.fontSize??size);
    }
  }
  await t.shot('after');await t.save('updated',read);
  c.passed('UI-T106');
}

export const setBooks=[...book,...named];
export async function styleSets(c){
  const t=await start(c,'h076-079');
  const setPanel='.word-style-sets';
  const local='.word-local-sets';
  const pick=local+' select';
  const saveName='保存此文档为我的样式集';
  const presetIds=['Normal','Title','Heading1','Heading2'];
  const letters=w=>w.blocks.filter(b=>b.type==='paragraph').map(b=>[b.text,b.styleId,b.outlineLevel,b.runs.map(r=>[r.text,r.directFormat])]);
  const formats=w=>presetIds.map(id=>style(w,id).runFormat);
  const names=['简洁','中文标题','分级标题','通用办公','行政公文','论文'];
  const sizes=[[11,24,18,15],[12,22,16,14],[11,22,17,14],[12,22,16,14],[16,22,16,16],[12,18,15,14]];
  const visible=async title=>{await t.home('样式集');await t.d.observe(setPanel+button(title))};
  const save=async(which,name,conflict=false)=>{
    const before=await t.d.word(),status=await t.d.status();
    if(which==='gallery')await openStyle(t);else await visible(saveName);
    await t.click((which==='gallery'?gallery:setPanel)+button(saveName));
    await t.d.observe(field('样式集名称'));
    await c.valueOf(field('样式集名称'),name);
    if(conflict){
      await t.d.observe(submit+':disabled');
      const text=await c.evaluate(ui(form+' output')+'.textContent');assert.match(text,/同名/);
      t.log('duplicate',{which,text});await t.shot(which+'-duplicate');
      await c.valueOf(field('样式集名称'),'临时测试');
      await t.d.observe(submit+':enabled');await t.escape();
    }else{
      await t.shot(which+'-name');await t.click(submit+':enabled');
    }
    const current=await t.d.status();assert.equal(current.cursor,status.cursor);assert.equal(current.dirty,status.dirty);
    assert.deepEqual(styleModel(await t.d.word()),styleModel(before));
  };
  await t.choose(3,3,0,4,true);
  for(const [i,name] of names.entries()){
    await visible(name);
    if(!i){
      const titles=await c.evaluate('Array.from(document.querySelectorAll(".word-set-grid button"),e=>e.ariaLabel)');
      assert.deepEqual(titles,names);await t.shot('presets');
    }
    const after=await t.step('whole document '+name,()=>t.click(setPanel+button(name)),styleModel);
    const sample=formats(after);t.log('theme',{name,sample,first:after.blocks[3].runs[0].fontSize,body:after.blocks[4].runs[0].fontSize});
    assert.deepEqual(sample.map(f=>f.fontSize),sizes[i]);
    assert.deepEqual(letters(after),letters(t.word));
    assert.equal(after.blocks[3].runs[0].fontSize,sizes[i][2]);assert.equal(after.blocks[4].runs[0].fontSize,sizes[i][0]);
    await t.shot('preset-'+i);
  }
  await save('sets','北湾标题');await save('gallery','北湾标题',true);
  const localPreview=async()=>{
    await visible('更多本机样式集');await t.click(setPanel+button('更多本机样式集'));
    await t.d.observe(pick);
    const options=await c.evaluate('Array.from('+ui(pick)+'.options,o=>o.text)');
    t.log('available',{options});assert.deepEqual(options,[...names,'我的 · 北湾标题']);
  };
  await t.choose(3,3,0,4,true);const before=styleModel(await t.d.word()),cursor=(await t.d.status()).cursor;
  await localPreview();assert.equal(await c.evaluate(ui(pick)+'.value'),'5');
  await c.valueOf(pick,'0');
  const preview=await c.evaluate('Array.from(document.querySelectorAll(".word-set-preview p"),p=>[p.dataset.styleId,p.textContent,p.firstElementChild?.style.fontSize])');
  assert.ok(preview.some(row=>row[0]==='Heading1'&&row[2]==='18pt'));
  assert.equal(preview.length,t.word.blocks.filter(b=>b.type==='paragraph'&&b.text.trim()).length);
  t.log('preview',{preview});await t.shot('preview');await t.click(local+button('取消'));
  assert.equal((await t.d.status()).cursor,cursor);assert.deepEqual(styleModel(await t.d.word()),before);
  assert.equal(await c.evaluate('getSelection().toString()'),t.word.blocks[3].text);
  await localPreview();await c.valueOf(pick,'0');
  const chosen=await t.step('confirm preview',()=>t.click(local+button('应用样式集')),styleModel);
  assert.deepEqual(formats(chosen).map(f=>f.fontSize),sizes[0]);
  await save('gallery','北湾简洁');await save('sets','北湾简洁',true);
  const markup=await t.save('first',styleModel);assert.deepEqual(formats(markup.w),formats(chosen));
  await c.toggleMax(false);
  const second=await start(c,'t102',named[0]);
  await second.choose(4,4,0,8);
  await openStyle(second);const paragraph=await second.step('single paragraph',()=>chooseTile(c,second,'Heading2'),styleModel);
  assert.deepEqual(formats(paragraph),formats(second.word));assert.equal(paragraph.blocks[4].styleId,'Heading2');
  await second.home('样式集');await second.click(setPanel+button('更多本机样式集'));await second.d.observe(pick);
  const list=await c.evaluate('Array.from('+ui(pick)+'.options,o=>o.text)');
  assert.deepEqual(list,[...names,'我的 · 北湾标题','我的 · 北湾简洁']);
  await c.valueOf(pick,'7');await second.shot('preview');
  const applied=await second.step('apply saved set',()=>second.click(local+button('应用样式集')),styleModel);
  assert.deepEqual(letters(applied),letters(paragraph));
  const result=formats(applied);second.log('mapped',{list,presetIds,result});
  assert.deepEqual(result.map(v=>v.fontSize),sizes[0]);
  assert.equal(applied.blocks[4].runs[0].fontSize,sizes[0][3]);
  assert.equal(applied.blocks[3].runs[0].fontSize,sizes[0][2]);
  assert.equal(applied.blocks[8].runs[0].fontSize,sizes[0][2]);
  await second.shot('mapped');await second.save('applied',styleModel);
  c.passed('UI-H076','UI-H077','UI-H078','UI-H079','UI-T102');
}

export async function listOffline(c){
  const t=await start(c,'h035'),{d}=t;
  // No remote shelf or fetch is needed to populate the 15 other cards. Inspect
  // the first menu with a clean profile, then only this renderer offline.
  await t.choose(8,10,0,5);
  const before=await d.word(),depth=(await d.status()).cursor;
  const inspect=async stage=>{
    const state=await c.evaluate('('+function(){
      const root=document.querySelector('.word-numbering-menu');
      const nodes=Array.from(root.querySelectorAll('[data-word-list-choice=other]'));
      return {online:navigator.onLine,recent:root.querySelectorAll('[data-word-list-choice=recent]').length,
        columns:getComputedStyle(root).gridTemplateColumns.split(' ').length,
        cards:nodes.map(b=>({label:b.ariaLabel,disabled:b.disabled,top:b.offsetTop,left:b.offsetLeft,
          lines:Array.from(b.querySelectorAll('.word-numbering-preview'),sample=>sample.textContent)}))};
    }+')()');
    t.log(stage,{state});assert.equal(state.columns,5);assert.equal(state.cards.length,15);
    assert.equal(new Set(state.cards.map(b=>b.left)).size,5);assert.equal(new Set(state.cards.map(b=>b.top)).size,3);
    for(const b of state.cards){
      assert.equal(b.disabled,false);assert.equal(b.lines.length,3);assert.ok(b.lines.every(g=>g.trim()));
    }
    return state;
  };
  await t.list('项目符号');
  const first=await inspect('empty recent library');assert.equal(first.recent,0);await t.shot('local');await t.escape();
  await c.call('Network.enable');
  try{
    await c.call('Network.emulateNetworkConditions',{offline:true,latency:0,downloadThroughput:0,uploadThroughput:0});
    await c.until(()=>c.evaluate('!navigator.onLine'),'only test document is offline');
    await t.list('项目符号');const offline=await inspect('offline');
    assert.equal(offline.online,false);assert.deepEqual(offline.cards,first.cards);await t.shot('offline');await t.escape();
  }finally{
    await c.call('Network.emulateNetworkConditions',{offline:false,latency:0,downloadThroughput:-1,uploadThroughput:-1});
    await c.call('Network.disable');
  }
  assert.deepEqual(model(await d.word()),model(before));assert.equal((await d.status()).cursor,depth);
  await t.choose(8,10,0,5);await t.list('项目符号');
  await t.step('local glyph',()=>t.pick('☐'));await t.paperMarks('changed',8,['☐','☐','☐']);
  await t.save('local-symbol');await t.paperMarks('reopened',8,['☐','☐','☐']);
  c.passed('UI-H035');
}

export async function listAuto(c){
  const t=await start(c,'h043'),{d}=t;
  const toggle=async enabled=>{
    const title='输入时应用自动编号',selector=menu+button(title);
    const before=model(await d.word()),history=await d.status();
    await t.list('编号');await d.observe(selector+'[aria-checked='+(!enabled)+']');
    await t.pick(title);await d.observe(selector+'[aria-checked='+enabled+']');
    await t.shot(enabled?'enabled':'disabled');await t.escape();
    assert.deepEqual(model(await d.word()),before);assert.equal((await d.status()).cursor,history.cursor);
    assert.equal((await d.status()).dirty,history.dirty);t.log('preference only',{enabled,cursor:history.cursor});
  };
  const match=async(i,enabled)=>{
    await t.choose(i,i);await t.step('type 1.',()=>d.typing('1.'));
    await t.caret(i,2);
    const w=await t.step('space '+String(enabled),()=>d.typing(' '));
    t.log('delimiter',{i,enabled,result:shape(w.blocks[i])});
    if(!enabled){
      assert.equal(w.blocks[i].text,'1. ');assert.ok(!w.blocks[i].numberingId);await t.shot('literal');
      return;
    }
    assert.equal(w.blocks[i].text,'');assert.equal(w.blocks[i].listMarker.text,'1.');
    const anchor=await d.cursor();assert.equal(anchor.id,w.blocks[i].id);assert.equal(anchor.offset,0);
    await t.step('first item',()=>d.typing('首项'));await t.caret(i,2);
    await t.step('continue',t.enter);await t.paperMarks('continued',i,['1.','2.']);
  };
  await t.caret(4);await toggle(false);await match(4,false);
  await t.caret(5);await toggle(true);await match(5,true);
  await t.shot('numbered');const {w}=await t.save('automatic');
  assert.equal(w.blocks[4].text,'1. ');assert.equal(w.blocks[5].text,'首项');
  assert.equal(w.blocks[5].numberingId,w.blocks[6].numberingId);
  await t.paperMarks('reopened',5,['1.','2.']);c.passed('UI-H043');
}
