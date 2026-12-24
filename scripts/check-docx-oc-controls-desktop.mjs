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
import {strFromU8,unzipSync} from 'fflate';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {book,open,ribbon,action,sha,q} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
const form='docx-06-content-controls.docx',release='docx-39-west-reach-calibration-release.docx',
  register='docx-43-east-canal-shift-register.docx',guard='docx-76-protected-inspection-form.docx',
  xml='docx-76-xml-control-mapping.docx',pictures='docx-23-valve-marker-pictures.docx';
export const ocTextFixtures=[form,release],ocDesignFixtures=[form,guard,xml],ocEntryFixtures=[form,guard],
  ocDateFixtures=[form],ocDropFixtures=[form],ocCheckFixtures=[release,guard],ocPhotoFixtures=[release,pictures],ocPhotoPromptFixtures=[...book,pictures],
  ocBlockFixtures=[...book,release,register],ocRepeatFixtures=[register,xml,guard],ocNamespaceFixtures=[register],ocGridFixtures=book;
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const btn=label=>'button[aria-label="'+label+'"]';
const popup='.form-popover form',field=label=>popup+' [aria-label="'+label+'"]';
const paper='.document-body .office-page';
const node=id=>paper+' [data-word-control-id="'+id+'"]';
const info=(w,label)=>w.contentControls.find(v=>v.title===label);
const para=b=>paper+' p[data-paragraph="'+b.id+'"]';
const ui=s=>'document.querySelector('+q(s)+')';
const model=w=>w.contentControls.map(({title,text,checked,type,showingPlaceholder,lock,selectedValue,listItems,date})=>({title,text,type,checked,showingPlaceholder,lock,selectedValue,listItems,date}));
const digest=o=>sha(JSON.stringify(o));
const tables=w=>w.blocks.filter(b=>b.type==='table');
// The form fixture has only inline fill targets. Ordinary body paragraphs
// are intentionally not exposed as paper editors in this mode.
async function limited(c,file,key){
  const d=localDocxDriver(c);
  const source=sha(readFileSync(join(c.mediaFixture,'__echoink_document_fixtures__','docx',file)));
  assert.equal(sha(readFileSync(join(c.project,file))),source);
  const report={name:file,source,events:[]};
  const log=(stage,data)=>{report.events.push({stage,...data});d.record(key,null,report)};
  const idle=async()=>{await c.evaluate('document.body.offsetWidth');await new Promise(resolve=>setTimeout(resolve,120))};
  const click=async s=>{await d.observe(s);await c.mouseClick(s);await idle()};
  const wait=async n=>{await c.until(async()=>(await d.status()).cursor===n,'history '+n);await idle()};
  const round=async check=>{
    const n=(await d.status()).cursor;
    await d.history('撤销');await wait(n-1);await check('undo',0);
    await d.history('重做');await wait(n);await check('redo',1);
  };
  await c.resize(1790,1020);await d.scenario(file);
  await d.observe(paper+' [data-word-fill-control]');await idle();
  return {d,word:await d.word(),report,log,idle,click,wait,round};
}
export {start as controlDriver};
async function start(c,file,key,prepare){
  const t=await (file===guard?limited:open)(c,file,key,prepare),{click,idle,log,d}=t;
  log('before',{controls:model(t.word),blocks:t.word.blocks.map(b=>[b.id,b.type,b.text?.slice(0,42)])});
  const shot=label=>c.shot(key+'-'+label);
  const read=async(s,prop)=>c.evaluate(ui(s)+'?.'+prop);
  const to=async(id='developer')=>{
    if(await read(tab(id),'ariaSelected')!=='true')await click(tab(id));
    await d.observe(tab(id)+'[aria-selected=true]');
  };
  const press=async(label,id='developer')=>{await to(id);await clickWordRibbon(c,btn(label)+':enabled');await idle()};
  const fill=async fields=>{for(const [k,v] of Object.entries(fields)){await d.observe(field(k));await c.valueOf(field(k),v)}};
  const show=async s=>{await d.observe(s);await c.evaluate(ui(s)+'.scrollIntoView({block:"center"})');await idle()};
  const step=async(label,run,extract=model)=>{
    const before=extract(await d.word()),depth=(await d.status()).cursor;
    await run();await t.wait(depth+1);
    const w=await d.word(),after=extract(w);
    log(label,{after,depth:depth+1,beforeHash:digest(before),afterHash:digest(after)});
    assert.notDeepEqual(after,before,label);
    await t.round(async(stage,n)=>{
      const actual=extract(await d.word());assert.deepEqual(actual,n?after:before,label+' '+stage);
      log(label+' '+stage,{actual:digest(actual),depth:(await d.status()).cursor});
    });
    return w;
  };
  const submit=async(label,values,extract)=>{
    await press(label);await d.observe(popup);await fill(values);await shot(label);
    return step(label,()=>click(popup+' button[type=submit]:enabled'),extract);
  };
  const resume=async()=>{await click('button.document-mode[aria-label=编辑]');await d.observe(ribbon)};
  const cold=async(label,extract=model)=>{
    const before=extract(await d.word()),status=await d.status();
    assert.equal(status.dirty,true);await c.saveDocument();
    const bytes=readFileSync(join(c.project,file)),output=sha(bytes);
    await c.reopenSavedOffice(file,'.office-page');await idle();
    const w=await d.word(),now=await d.status();
    assert.notEqual(now.id,status.id);assert.ok(!now.dirty);
    assert.deepEqual(extract(w),before,label+' reopened');
    const source=sha(readFileSync(join(c.mediaFixture,'__echoink_document_fixtures__','docx',file)));
    assert.equal(source,t.report.source);log(label+' reopened',{output,source,read:digest(before)});
    d.record(key+'-'+label+'-output',file,{digest:output});await shot(label+'-cold');
    return {w,zip:unzipSync(bytes)};
  };
  const focus=async()=>{const b=t.word.blocks.find(b=>b.type==='paragraph'&&b.text&&!b.parentContentControlId);
    await d.clickGlyph(para(b),1);await idle();return b};
  return {...t,click,shot,read,to,press,fill,show,step,submit,resume,cold,focus};
}
export async function ocText(c){
  const clip=await installMemoryClipboard(c);
  try{
    for(const [rich,file] of ocTextFixtures.entries()){
      const t=await start(c,file,'oc-text-'+rich),{d}=t,title=rich?'作业提示':'编号提示';
      await t.focus();
      const w=await t.submit(rich?'富文本控件':'文本控件',{'标题':title});
      const x=info(w,title),s=node(x.contentControlId);
      assert.equal(x.showingPlaceholder,true);assert.equal(x.text,'请在此处输入文字');
      await t.show(s);await t.shot('prompt');
      await d.clickGlyph(s,3);
      const typed=info(await t.step('中文',()=>d.typing('机组')),title);
      assert.equal(typed.text,'机组');assert.ok(!typed.showingPlaceholder);
      await d.clickGlyph(s,2);await t.to('home');
      await clip.write({'text/html':'<b>粗</b><i>斜</i>','text/plain':'粗斜'});
      const read=w=>w.blocks.filter(b=>b.parentContentControlId===x.contentControlId).map(b=>b.runs.map(r=>[r.text,!!r.bold,!!r.italic]));
      const pasted=await t.step('paste',()=>t.press('粘贴','home'),read);
      const check=w=>{
        assert.equal(info(w,title).text,'机组粗斜');
        const runs=read(w).flat();
        assert.equal(runs.some(([text,b])=>text.includes('粗')&&b),!!rich);
        assert.equal(runs.some(([text,,i])=>text.includes('斜')&&i),!!rich);
      };
      check(pasted);await t.shot('mixed');
      check((await t.cold('mixed',w=>[model(w),read(w)])).w);
      await c.toggleMax(false);
    }
  }finally{await clip.dispose()}
  c.passed('UI-T304');
}
export async function ocDesign(c){
  const t=await start(c,form,'oc-design'),{d}=t;
  await t.focus();await t.press('表格','insert');
  const table=await t.step('新表格',()=>t.click('.word-table-picker '+btn('2 行 × 2 列')),w=>tables(w).map(b=>b.rows.length));
  const cell=tables(table)[0].rows[0].cells[1];
  await t.click(para(cell.blocks[0]));
  const title='复核编号';
  const created=await t.submit('文本控件',{'标题':title});
  const x=info(created,title),s=node(x.contentControlId);
  const loc=w=>tables(w)[0].rows[0].cells[1].blocks.find(b=>b.parentContentControlId===x.contentControlId);
  t.log('target',{x,cell:tables(created)[0].rows[0].cells[1]});
  assert.ok(loc(created),'control must stay in the selected cell');
  await t.show(s);await d.clickGlyph(s,2);
  await t.press('控件设计模式');await d.observe(s+'[data-word-control-design]');
  await t.shot('design');
  await t.press('编辑占位文字');await d.observe(field('内容控件'));
  const picked=await t.read(field('内容控件'),'value');
  t.log('selected',{picked,expected:x.contentControlId});assert.equal(picked,x.contentControlId);
  assert.equal(await t.read(field('占位文字'),'value'),'请在此处输入文字');
  const prompt='填写复核单号';
  await t.fill({'占位文字':prompt});await t.shot('prompt');
  const changed=await t.step('placeholder',()=>t.click(popup+' button[type=submit]:enabled'));
  assert.equal(loc(changed).text,prompt);
  await d.clickGlyph(s,1);await t.press('控件设计模式');
  assert.ok(await c.evaluate('!document.querySelector("[data-word-control-design]")'));
  const cursor=await d.cursor();t.log('back to fill',{cursor});assert.equal(cursor.id,loc(changed).id);
  await t.shot('back');
  const filled=await t.step('fill',()=>d.typing('复核03'));assert.equal(loc(filled).text,'复核03');
  assert.ok(!info(filled,title).showingPlaceholder);
  const {w,zip}=await t.cold('design');
  assert.equal(loc(w).text,'复核03');assert.ok(strFromU8(zip['word/glossary/document.xml']).includes(prompt));
  await c.toggleMax(false);await readonlyCheck(c,'design');await mapping(c,'design');
  c.passed('UI-T310');
}
import {launch,cmSelector,action as tableAction,cell} from './check-docx-table-ribbon-desktop.mjs';
export async function ocGrid(c){
  const d=await launch(c,8);
  const row=d.get(d.original).rows[8],b=row.cells[0].blocks[0];
  assert.equal(b.text,'NB-008');assert.ok(!row.height);
  d.note('authored',{row});
  const read=async(label)=>{
    const state=await c.evaluate('('+function(p,h,w,m,r){
      const $=s=>document.querySelector(s);
      const prop=el=>{
        const css=getComputedStyle(el);
        return Object.fromEntries(['height','width','lineHeight','paddingTop','paddingBottom','fontFamily','fontSize','marginTop','marginBottom','borderTopWidth','borderBottomWidth'].map(key=>[key,css[key]]));
      };
      const tr=$(p).closest('tr');
      return {height:$(h).value,width:$(w).value,merge:$(m).disabled,repeat:$(r).disabled,
        direction:$('.document-ribbon:not([hidden]) [aria-label="单元格文字方向"]').disabled,
        metrics:[...tr.cells].map(td=>({cell:prop(td),para:prop(td.querySelector('p')),run:prop(td.querySelector('span')||td)}))};
    }+')('+[cell(d.get(d.original),8,0),cmSelector('行高'),cmSelector('列宽'),tableAction('合并单元格'),tableAction('重复标题行')].map(q).join(',')+')');
    const cursor=await d.cursor();
    if(!label.endsWith('two')) {assert.equal(cursor.id,b.id);assert.equal(cursor.offset,6)}
    d.note(label,{...state,cursor});await c.shot('oc-grid-'+label);return state;
  };
  const heights=[];
  for(const target of ['pages','web','return','zoom']){
    const web=target==='web';
    if(target==='zoom'){
      await c.valueOf('.word-zoom-controls input[data-zoom]','128%');await d.idle();
      await c.until(()=>c.evaluate('document.querySelector(".word-zoom-controls input[data-zoom]").value==="128%"'),'zoom to 128%');
    }else if(target!=='pages'){
      await d.click(tab('view'));await d.tool(web?'网页布局':'页面视图');await d.idle();
    }

    await d.choose(8,0,6);await d.selectTable();const a=await read(target+'-last');
    await d.drag(8,0,8,1,2);const b=await read(target+'-two');
    await d.choose(8,0,6);await d.selectTable();const back=await read(target+'-back');
    assert.deepEqual(back,a);assert.ok(!b.merge);assert.equal(a.direction,web);assert.ok(a.repeat&&a.merge);
    assert.equal(a.width,'4.32');heights.push(a.height,b.height,back.height);
  }
  assert.ok(!(await d.status()).dirty);assert.deepEqual(heights,Array(12).fill('1.04'));c.passed('UI-B033');
}
async function readonlyCheck(c,key){
  const t=await start(c,guard,'oc-limited-'+key),{d}=t;
  const user=info(t.word,'Shift operator'),locked=info(t.word,'Supervisory approval');
  const a=node(user.contentControlId),b=node(locked.contentControlId);
  await t.to();await t.show(a);await t.click(a);
  await d.observe(action('填写允许编辑的控件')+':enabled');
  const scope=async(selector,label)=>{
    const state=await c.evaluate('('+function(s){
      const n=document.querySelector(s);
      return {fill:n.hasAttribute('data-word-fill-control'),editable:n.isContentEditable,text:n.textContent,
        title:n.title,commands:Array.from(document.querySelectorAll('.document-ribbon:not([hidden]) button[data-office-command-id]'),b=>b.ariaLabel)};
    }+')('+q(selector)+')');
    t.log(label,state);await t.shot(label);
    assert.ok(!state.commands.includes('文本控件')&&!state.commands.includes('控件设计模式'));
    return state;
  };
  const allowed=await scope(a,'allowed');assert.ok(allowed.fill&&allowed.editable);
  await t.click(b);const denied=await scope(b,'locked');assert.ok(!denied.fill&&!denied.editable);
  assert.match(denied.title,/锁定/);
  await t.press('填写允许编辑的控件');
  const names=await c.evaluate('Array.from(document.querySelectorAll(".menu [role^=menuitem]"),i=>i.ariaLabel)');
  assert.ok(names.includes('Shift operator')&&names.includes('Handover complete')&&!names.includes('Supervisory approval'));
  t.log('allowed list',{names});await t.shot('fillable');
  await d.press('Escape','Escape',27);await t.idle();
  assert.ok(!(await d.status()).dirty);assert.deepEqual(model(await d.word()),model(t.word));
  await c.toggleMax(false);
}
async function mapping(c,key){
  const t=await start(c,xml,'oc-xml-'+key),{d}=t;
  const bound=info(t.word,'Dispatch reference'),free=info(t.word,'Inspection station');
  const pane='.word-xml-mapping ',control=pane+'select[aria-label=内容控件]',path=pane+'[data-word-xml-bound-path]';
  await d.clickGlyph(node(bound.contentControlId),1);await t.press('XML 映射窗格');await d.observe(control);
  for(const item of [bound,free]){
    await c.valueOf(control,item.contentControlId);
    const actual=await t.read(path,'textContent'),store=await t.read(pane+'select[aria-label="XML 部件"]','value');
    const options=await c.evaluate('Array.from('+ui(pane+'select[aria-label=绑定目标]')+'.options,o=>o.value)');
    t.log(item.title,{item,actual,store,options});
    if(item===bound){
      assert.equal(actual,'/fac:inspection[1]/fac:dispatch[1]/fac:reference[1]');
      assert.equal(actual,item.dataBinding.xpath);assert.equal(store,item.dataBinding.storeItemId);assert.ok(options.includes(item.dataBinding.targetPath));
      const focused=await t.read(pane+'select[aria-label=绑定目标]','value');
      const preview=await t.read(pane+'.word-xml-target-preview','textContent');
      assert.equal(focused,item.dataBinding.targetPath);assert.equal(focused,'/n1:inspection[1]/n1:dispatch[1]/n1:reference[1]');
      assert.equal(preview,item.dataBinding.value);assert.equal(preview,'HK-2601');t.log('matching node',{focused,preview});
    }else {assert.equal(item.dataBinding,undefined);assert.equal(actual,'尚未绑定')}
    await t.shot(item===bound?'bound':'unbound');
  }
  await t.click(pane+btn('关闭'));assert.equal((await d.status()).cursor,0);
  assert.deepEqual((await d.word()).contentControls,t.word.contentControls);await c.toggleMax(false);
}
export async function ocEntry(c){
  await c.resize(1790,1020);await c.openOffice(form,'.office-page');
  const before=await c.evaluate('!!'+ui(tab('developer')));
  assert.ok(!before);await c.shot('oc-entry-read');
  await c.toggleMax(false);
  const t=await start(c,form,'oc-entry'),{d}=t,x=info(t.word,'站点编号');
  await d.clickGlyph(node(x.contentControlId),2);await t.press('开发工具','tools');await d.observe(tab('developer')+'[aria-selected=true]');
  await t.shot('from-tools');await t.press('修改控件内容');await d.observe(field('内容控件'));
  const picked=await t.read(field('内容控件'),'value');
  t.log('entry',{before,picked,x});assert.equal(picked,x.contentControlId);
  assert.equal(await t.read(field('值'),'value'),'NB-012');await t.shot('selected');await d.press('Escape','Escape',27);
  await t.to('home');await t.to();await d.observe(action('文本控件')+':enabled');
  assert.ok(!(await d.status()).dirty);
  await c.toggleMax(false);await readonlyCheck(c,'entry');c.passed('UI-T301');
}
export async function ocDate(c){
  const t=await start(c,form,'oc-date'),{d}=t;
  const title='巡检日期',first='2028-01-23',chosen='2028-02-29';
  await t.focus();const initial=await t.submit('日期控件',{'标题':title,'日期':first});
  const x=info(initial,title),s=node(x.contentControlId),picker='.word-date-picker ';
  const inspect=async(w,day)=>{
    const item=info(w,title);t.log('date',{day,item});
    assert.equal(item.date.format,'yyyy-MM-dd');
    assert.equal(item.date.fullDate,day?day+'T00:00:00Z':undefined);
    assert.equal(item.text,day||'请选择日期');assert.equal(!!item.showingPlaceholder,!day);
    await d.expect(s,item.text);
  };
  const calendar=async day=>{
    await t.show(s);await t.click(s);await d.observe(picker+'input[type=date]');
    assert.equal(await t.read(picker+'input','value'),day);
  };
  await inspect(initial,first);await calendar(first);
  const n=(await d.status()).cursor;
  await t.click(picker+btn('下个月'));await d.observe(picker+btn(chosen));await t.shot('february');
  assert.equal((await d.status()).cursor,n);
  const applied=await t.step('leap day',()=>t.click(picker+btn(chosen)));await inspect(applied,chosen);
  const saved=await t.cold('chosen');await inspect(saved.w,chosen);
  assert.ok(strFromU8(saved.zip['word/document.xml']).includes(chosen+'T00:00:00Z'));
  await t.resume();await calendar(chosen);await t.shot('chosen');
  const cleared=await t.step('clear',()=>t.click(picker+btn('清空日期')));await inspect(cleared,'');
  await calendar('');assert.ok(await t.read(picker+btn('清空日期'),'disabled'));await t.click(picker+btn('取消'));
  const restored=await t.cold('clear');await inspect(restored.w,'');
  assert.ok(!strFromU8(restored.zip['word/document.xml']).includes(chosen));c.passed('UI-T305');
}
export async function ocDrop(c){
  const t=await start(c,form,'oc-drop'),{d}=t;
  const title='人工复核',edit='编辑下拉选项',items='每行一个选项，值=显示文字';
  await t.focus();
  const initial=await t.submit('下拉控件',{'标题':title,'选项（逗号分隔）':'草稿,提交,完成'});
  const x=info(initial,title),s=node(x.contentControlId);
  const inspect=async(w,choices,value)=>{
    const item=info(w,title);
    assert.deepEqual(item.listItems.map(v=>[v.value,v.displayText]),choices);
    assert.equal(item.selectedValue,value);assert.equal(item.text,Object.fromEntries(choices)[value]);
    await d.expect(s,item.text);t.log('list',{choices,value,item});
  };
  const update=async(choices,selected)=>{
    await t.press(edit);await d.observe(field('内容控件'));await t.fill({'内容控件':x.contentControlId});
    const prev=await t.read(field('选中值'),'value');
    await t.fill({[items]:choices.map(p=>p.join('=')).join('\n'),...selected?{'选中值':selected}:{}});
    t.log('draft',{prev,selected,choices});await t.shot(selected?'options':'remove');
    return t.step('edit '+prev,()=>t.click(popup+' button[type=submit]'));
  };
  const all=[['done','已完成'],['sent','已提交'],['new','待提交'],['hold','待复核']];
  const options=await update(all,'sent');await inspect(options,all,'sent');
  await t.show(s);await t.click(s);const choice='[role=menuitemradio]';
  await d.observe(choice+'[aria-label="已提交"][aria-checked=true]');await t.shot('menu');
  const chosen=await t.step('choose hold',()=>t.click(choice+'[aria-label="待复核"]'));await inspect(chosen,all,'hold');
  const next=[all[2],all[0],all[1]];
  const removed=await update(next);await inspect(removed,next,'new');
  const saved=await t.cold('list');await inspect(saved.w,next,'new');
  assert.ok(strFromU8(saved.zip['word/document.xml']).includes('w:lastValue="new"'));
  c.passed('UI-T306');
}
export async function ocCheck(c){
  for(const [index,file] of ocCheckFixtures.entries()){
    const t=await start(c,file,'oc-check-'+index),{d}=t;
    const name=index?'Handover complete':'Isolation gate',x=info(t.word,name),s=node(x.contentControlId);
    const rest=w=>model(w).filter(v=>v.title!==name);
    const toggle=async(enabled,keyboard)=>{
      const stage=keyboard?'space':'click';
      const changed=await t.step(stage,async()=>{
        if(keyboard)await d.press(' ','Space',32);
        else {await t.show(s);await t.click(s)}
        await c.until(async()=>info(await d.word(),name).checked===enabled,'checkbox value');
        await t.idle();
        const state=await c.evaluate('('+function(sel){
          const n=document.querySelector(sel);
          return {focus:document.activeElement===n,glyph:n.textContent,checked:n.ariaChecked,label:n.ariaLabel};
        }+')('+q(s)+')');
        t.log('focus after '+stage,state);
        assert.ok(state.focus);assert.equal(state.checked,String(enabled));assert.equal(state.label,name);
        assert.equal(state.glyph,enabled?'☒':'☐');await t.shot(stage);
      });
      assert.deepEqual(rest(changed),rest(t.word));
      assert.equal(info(changed,name).checked,enabled);
    };
    await toggle(!x.checked,false);
    if(!index){
      const cursor=(await d.status()).cursor;
      // Return to the paper control with the keyboard after ribbon history.
      await t.show(s);await c.evaluate(ui(s)+'.focus()');assert.equal((await d.status()).cursor,cursor);
      await toggle(x.checked,true);
    }
    const {w}=await t.cold('toggle');assert.deepEqual(rest(w),rest(t.word));await c.toggleMax(false);
  }
  c.passed('UI-T307');
}
export async function ocPhoto(c){
  const source=await start(c,pictures,'oc-photo-source');
  const media='word/media/image1.png',file='oc-valve-marker.png';
  const bytes=unzipSync(readFileSync(join(c.project,pictures)))[media];
  const placed=source.word.blocks.flatMap(b=>b.type==='image'?[b]:(b.runs??[]).map(r=>r.image).filter(Boolean));
  assert.ok(placed.some(b=>b.resourceId===media));
  writeFileSync(join(c.project,file),bytes,{flag:'wx'});
  source.log('image',{media,sha256:sha(bytes)});await source.shot('source');await c.toggleMax(false);
  const prompt=process.env.MOKREW_DOCX_SCENARIO==='ocPhotoPrompt';
  const t=await start(c,prompt?book[0]:release,prompt?'d016':'oc-photo'),{d}=t;
  const photo=w=>{
    const owner=w.contentControls.find(x=>x.type==='picture');
    if(!owner)return null;
    const block=w.blocks.find(b=>b.parentContentControlId===owner.contentControlId || b.id===owner.paragraphId);
    const image=block.runs.find(r=>r.image&&(owner.level==='block'||r.contentControl?.id===owner.contentControlId)).image;
    const {width,height,drawingId,resourceId,crop}=image;
    const {type,contentControlId:id,title,tag,lock,showingPlaceholder,level}=owner;
    return {size:[width,height],id,title,tag,type,drawingId,resourceId,crop,lock,showingPlaceholder,level};
  };
  let original=photo(t.word);
  if(prompt){
    const p=t.word.blocks[4];await d.clickGlyph(para(p),1);
    const insert=await t.step('insert',()=>t.press('图片内容控件'),photo);
    original=photo(insert);assert.ok(original.showingPlaceholder);assert.equal(original.level,'block');
    assert.equal(insert.blocks[5].parentContentControlId,original.id);
    await t.show('.word-picture-placeholder');await t.shot('placeholder');
  }else{assert.equal(original.title,'Calibration seal');assert.equal(original.level,'inline')}
  const picture=paper+' [data-word-picture="'+original.drawingId+'"]';
  const activate=async()=>{
    await t.show(picture);await t.click(picture);await d.observe(picture+'[data-selected]');
    await d.observe(tab('picture')+'[aria-selected=true]');
  };
  if(!prompt){
    await activate();const tagged=await t.submit('控件属性',{'标记':'Gate-39'},photo);
    original=photo(tagged);assert.equal(original.tag,'Gate-39');
  }
  const openPicker=async()=>{
    if(prompt)await t.click('.word-picture-placeholder');
    else {await activate();await t.press('替换图片','picture')}
    await d.observe(d.picker);
  };
  const depth=(await d.status()).cursor;
  await openPicker();await t.click(d.picker+' .path-picker-action:not(.path-picker-accept)');
  if(prompt)await d.observe('.word-picture-placeholder');
  else {await d.observe(picture+'[data-selected]');await d.observe(tab('picture')+'[aria-selected=true]')}
  assert.deepEqual(photo(await d.word()),original);assert.equal((await d.status()).cursor,depth);
  await t.shot('cancel');t.log('cancel',{original});
  await openPicker();const changed=await t.step('replace',()=>d.pick(file),photo);
  const actual=photo(changed);assert.notEqual(actual.resourceId,original.resourceId);
  assert.ok(!actual.showingPlaceholder);
  assert.deepEqual({...actual,crop:undefined,showingPlaceholder:false},
    {...original,resourceId:actual.resourceId,crop:undefined,showingPlaceholder:false});
  const top=prompt?0:2;
  assert.deepEqual(actual.crop??{left:0,top:0,right:0,bottom:0},{left:0,top,right:0,bottom:top});
  assert.ok(await c.evaluate('!document.querySelector(".word-picture-placeholder")'));
  await activate();await t.shot('replace');
  const size=await c.evaluate('(()=>{const n='+ui(picture)+',image=n.querySelector("img");const rect=image.getBoundingClientRect();'+
    'return {ratio:rect.width/rect.height,w:image.naturalWidth,h:image.naturalHeight,frame:[n.offsetWidth,n.offsetHeight]}})()');
  assert.ok(Math.abs(size.ratio-256/160)<.001);assert.deepEqual([size.w,size.h],[256,160]);
  assert.ok(actual.size.every((v,i)=>Math.abs(v*4/3-size.frame[i])<1));t.log('aspect',{size});
  await t.press('控件属性');await d.observe(popup);await t.fill({'编辑内容':'true'});await t.shot('lock');
  const locked=await t.step('lock',()=>t.click(popup+' button[type=submit]:enabled'),photo);
  assert.equal(photo(locked).lock,'content');
  await activate();await d.observe(action('替换图片')+':disabled');await t.shot('locked');
  const saved=await t.cold('photo',photo);assert.equal(sha(saved.zip[actual.resourceId]),sha(bytes));
  if(prompt)assert.ok(!saved.zip[original.resourceId]);
  await t.resume();await activate();await d.observe(action('替换图片')+':disabled');await t.shot('locked-again');
  t.log('parts',{mediaHash:sha(bytes),resourceId:actual.resourceId});
  c.passed(...(prompt?['UI-D016-prompt']:['UI-T308','UI-D016-replace']));
}
export async function ocBlock(c){
  const label='构建基块控件';
  const choose=async(t,value,caption,phase)=>{
    await t.press(label);
    const select=field('文档部件');
    await t.d.observe(select);
    const parts=await c.evaluate('Array.from('+ui(select)+'.options,n=>[n.value,n.label])');
    t.log('local parts',{parts});
    assert.deepEqual(parts,[[value,caption]]);
    await t.shot('parts-'+phase);
  };
  const blank=await start(c,book[0],'oc-empty-library');
  const heading=await blank.focus();
  assert.equal(blank.word.glossary.length,0);
  const empty='无可用文档部件，插入空白块 · Quick Parts / General';
  await choose(blank,'blank',empty,'cancel');
  await blank.d.press('Escape','Escape',27);await blank.idle();
  assert.deepEqual((await blank.d.word()).blocks,blank.word.blocks);
  assert.equal((await blank.d.status()).cursor,0);
  await choose(blank,'blank',empty,'insert');
  await blank.fill({'标题':'交接记录'});
  const created=await blank.step('empty part',()=>blank.click(popup+' button[type=submit]:enabled'));
  const block=w=>{
    const parent=w.contentControls.find(v=>v.type==='building-block'&&v.title==='交接记录');
    assert.deepEqual(parent.buildingBlock,{gallery:'Quick Parts',category:'General',unique:false});
    const child=w.contentControls.find(v=>v.parentContentControlId===parent.contentControlId);
    assert.equal(child.type,'plain-text');assert.ok(child.showingPlaceholder);
    assert.equal(child.text,'请填写构建基块内容');
    assert.ok(w.glossary.some(entry=>entry.name===child.placeholderDocumentPart));
    const at=w.blocks.findIndex(p=>p.id===heading.id)+1;
    assert.equal(w.blocks[at].parentContentControlId,parent.contentControlId);
    assert.equal(w.blocks[at].text,parent.title);assert.ok(w.blocks[at].runs[0].bold);
    assert.equal(w.blocks[at+1].parentContentControlId,child.contentControlId);
    assert.equal(w.blocks[at+1].text,child.text);
    assert.deepEqual(w.blocks.filter((_,i)=>i!==at&&i!==at+1),blank.word.blocks);
    return {parent,child};
  };
  const pair=block(created);
  await blank.show(node(pair.child.contentControlId));await blank.shot('inserted');
  const reopened=await blank.cold('blank');
  assert.deepEqual(block(reopened.w),pair);
  assert.ok(strFromU8(reopened.zip['word/glossary/document.xml']).includes(pair.child.text));
  await blank.resume();await blank.focus();await choose(blank,'blank',empty,'reopen');
  await blank.d.press('Escape','Escape',27);await blank.idle();
  assert.ok(!(await blank.d.status()).dirty);
  await c.toggleMax(false);
  const plain=await start(c,release,'oc-nolibrary');
  const x=info(plain.word,'Release instruction'),s=para(plain.word.blocks.find(b=>b.parentContentControlId===x.contentControlId));
  await plain.show(s);await plain.click(s);await plain.to();
  const title=await plain.read(action(label),'title');
  plain.log('missing glossary',{x,title});assert.ok(await plain.read(action(label),'disabled'));
  assert.equal(x.buildingBlock.gallery,'quickParts');assert.match(title,/没有构建基块库/);
  assert.equal(x.text,'Signed release copy retained for seven days.');
  await plain.d.expect(s,x.text);await plain.shot('retained');assert.ok(!(await plain.d.status()).dirty);await c.toggleMax(false);
  const t=await start(c,register,'oc-block'),{d}=t,name='Gate release note';
  const old=unzipSync(readFileSync(join(c.project,register)))['word/glossary/document.xml'];
  await t.focus();await choose(t,name,'autoText / Shift handover / '+name,'local');
  await t.fill({'文档部件':name});
  const next=await t.step(label,()=>t.click(popup+' button[type=submit]:enabled'));
  const check=w=>{
    const control=info(w,name);assert.deepEqual(control.buildingBlock,{gallery:'autoText',category:'Shift handover',unique:false});
    const group=w.blocks.filter(p=>p.parentContentControlId===control.contentControlId);
    assert.ok(group.find(p=>p.text===name)?.runs[0].bold);assert.ok(group.some(p=>p.text?.startsWith('Dispatch confirms')));
    return {control,group:group.map(p=>p.text)};
  };
  const inserted=check(next),id=inserted.control.contentControlId;
  t.log('inserted',inserted);const paragraphs=next.blocks.filter(p=>p.parentContentControlId===id);await t.show(para(paragraphs[0]));
  const state=await c.evaluate('Array.from(document.querySelectorAll('+q(paragraphs.map(para).join(','))+'),p=>[p.textContent,p.isContentEditable])');
  t.log('scope',{state});assert.ok(state.length>=2&&state.every(([,editable])=>editable));
  await t.shot('inserted');
  const {w,zip}=await t.cold('insert');assert.deepEqual(check(w),inserted);
  assert.equal(sha(zip['word/glossary/document.xml']),sha(old));t.log('glossary',{sha256:sha(old)});
  await t.resume();
  const body=w.blocks.filter(p=>p.parentContentControlId===id);
  await d.clickGlyph(para(body[1]),body[1].text.length);
  const read=w=>w.blocks.filter(b=>b.type==='paragraph').map(b=>[b.parentContentControlId,b.text]);
  const edited=await t.step('instance text',()=>d.typing(' 已复核'),read);
  const expected=read(w);const target=expected.find(p=>p[0]===id&&p[1]===body[1].text);target[1]+=' 已复核';
  assert.deepEqual(read(edited),expected);
  const updated=check(edited);
  assert.equal(updated.control.contentControlId,id);
  assert.deepEqual(updated.group,[inserted.group[0],target[1]]);
  const saved=await t.cold('instance',read);assert.deepEqual(check(saved.w),updated);
  assert.equal(sha(saved.zip['word/glossary/document.xml']),sha(old));
  await t.resume();
  const original=saved.w.blocks.find(p=>p.id===body[1].id);
  const phrase='returned to service',at=original.text.indexOf(phrase),replacement='opened after inspection';
  assert.ok(at>0);await t.show(para(original));await d.clickGlyph(para(original),at);
  assert.equal(await d.select(para(original),para(original),at,at+phrase.length),phrase);
  const replaced=await t.step('replace in block',()=>d.typing(replacement),read);
  const verify=w=>{
    const instance=check(w);
    assert.equal(instance.control.contentControlId,id);
    assert.deepEqual(instance.group,[inserted.group[0],original.text.replace(phrase,replacement)]);
    const untouched=value=>value.blocks.filter(p=>p.id!==original.id);
    assert.deepEqual(untouched(w),untouched(saved.w));
    assert.deepEqual(w.blocks.filter(p=>p.parentContentControlId!==id),t.word.blocks);
    assert.deepEqual(w.contentControls.filter(v=>v.contentControlId!==id),t.word.contentControls);
    return instance;
  };
  const result=verify(replaced);await t.shot('replaced');
  const final=await t.cold('replaced',read);
  assert.deepEqual(verify(final.w),result);
  assert.equal(sha(final.zip['word/glossary/document.xml']),sha(old));
  c.passed('UI-T309','UI-D017');
}
// Combine qualified WML properties with unrelated elements/attributes of
// the same local name. Only the workspace copy is edited.
export async function ocNamespace(c){
  const title='Follow up assignments';
  const shape=w=>({section:info(w,title).repeatingSection,
    values:w.contentControls.filter(x=>x.title==='Assigned zone').map(x=>x.text)});
  const extension='<lab:repeatingSection><lab:doNotAllowInsertDeleteSection lab:val="1"/></lab:repeatingSection>';
  const settings='<w15:sectionTitle lab:val="Other" w:val="Assignment"/>'+
    '<w15:doNotAllowInsertDeleteSection lab:val="1" w:val="0"/>';
  const t=await start(c,register,'oc-namespace',source=>source
    .replace('mc:Ignorable="w14 w15"','xmlns:lab="urn:docx-test" mc:Ignorable="w14 w15 lab"')
    .replace('<w15:repeatingSection><w15:sectionTitle w15:val="Assignment"/>',extension+'<w15:repeatingSection>'+settings));
  const section=info(t.word,title);
  assert.deepEqual(shape(t.word),{section:{title:'Assignment',allowInsertDelete:true,itemCount:2},
    values:['North intake','South intake']});
  await t.show(node(info(t.word,'Assigned zone').contentControlId));
  const changed=await t.submit('添加重复记录',{
    '重复区域':section.contentControlId,'在第几条记录后':'1','新记录内容':'copy'},shape);
  assert.deepEqual(shape(changed),{section:{title:'Assignment',allowInsertDelete:true,itemCount:3},
    values:['North intake','North intake','South intake']});
  const cold=await t.cold('orders',shape);
  const stored=strFromU8(cold.zip['word/document.xml']);
  assert.ok(stored.includes(extension));assert.ok(stored.includes(settings));
  t.log('qualified order properties',{...shape(cold.w),extension,settings});
  c.passed('DOCX-repeat-qualified-values');
}
export async function ocRepeat(c){
  const t=await start(c,register,'oc-repeat'),{d}=t;
  const zones=w=>w.contentControls.filter(x=>x.title==='Assigned zone'),values=w=>zones(w).map(x=>x.text);
  const before=['North intake','South intake'];assert.deepEqual(values(t.word),before);
  const set=info(t.word,'Follow up assignments');
  await t.show(node(zones(t.word)[1].contentControlId));
  const added=await t.submit('添加重复记录',{'重复区域':set.contentControlId,'在第几条记录后':'2','新记录内容':'copy'});
  assert.deepEqual(values(added),[...before,before[1]]);
  const ids=zones(added).map(x=>x.contentControlId);assert.equal(new Set(ids).size,3);
  const s=node(ids[2]);await t.show(s);await d.clickGlyph(s,1);
  assert.equal(await d.select(s,s,0,before[1].length),before[1]);
  const changed=await t.step('third zone',()=>d.typing('西侧水闸'));
  const check=w=>{
    assert.deepEqual(values(w),[...before,'西侧水闸']);assert.deepEqual(zones(w).map(x=>x.contentControlId),ids);
    assert.equal(info(w,set.title).repeatingSection.itemCount,3);
  };
  check(changed);await t.shot('zones');check((await t.cold('zone')).w);
  await c.toggleMax(false);await mapping(c,'repeat');
  const p=await start(c,guard,'oc-write'),x=info(p.word,'Shift operator'),user=node(x.contentControlId);
  const archive=unzipSync(readFileSync(join(c.project,guard))),part='customXml/item76.xml';
  await p.click(user);const modifiers=process.platform==='darwin'?4:2;
  for(const type of ['keyDown','keyUp'])await c.call('Input.dispatchKeyEvent',{type,key:'a',code:'KeyA',windowsVirtualKeyCode:65,modifiers,...type==='keyDown'?{commands:['selectAll']}:{}});
  assert.equal(await c.evaluate('getSelection().toString()'),'Initial operator');
  const confirmed=await p.step('operator',()=>p.d.typing('陈工'));
  const validate=w=>{
    const active=info(w,x.title);
    assert.equal(active.text,'陈工');assert.equal(active.dataBinding.value,'陈工');
    assert.deepEqual(model(w).filter(y=>y.title!==x.title),model(p.word).filter(y=>y.title!==x.title));
  };
  validate(confirmed);await p.shot('operator');
  const saved=await p.cold('operator');validate(saved.w);
  const expected=strFromU8(archive[part]).replace('Initial operator','陈工');
  assert.equal(strFromU8(saved.zip[part]),expected);
  const changedParts=Object.keys(archive).filter(k=>sha(archive[k])!==sha(saved.zip[k])).sort();
  p.log('write scope',{changedParts,operator:info(saved.w,x.title)});assert.deepEqual(changedParts,[part,'word/document.xml']);
  c.passed('UI-T311');
}

export const ocMetricsFixtures=['mokrew-docx-visual-table-font-metrics-20261216-45fea8.docx','mokrew-docx-visual-table-font-sizes-20261216-7a4e.docx'];
export async function ocMetrics(c){
  const samples=[[1.04,.80,.68,.44,1.04,.84,1.04],[.55,.68,.74,.98,1.23,.81,.92,1.45]];
  for(const [i,name] of ocMetricsFixtures.entries()){
    const t=await start(c,name,'oc-metrics-'+i),{d}=t;
    const table=tables(t.word)[0],rows=table.rows.slice(1),first=para(rows[0].cells[0].blocks[0]);
    await t.show(first);await d.clickGlyph(first,1);await t.to('table');await t.idle();
    const read=()=>c.evaluate('('+function(s){
      const tr=document.querySelector(s).closest('table');
      const page=tr.closest('.office-page');
      const factor=page.offsetWidth/page.getBoundingClientRect().width;
      const ctx=document.createElement('canvas').getContext('2d');
      return [...tr.rows].slice(1).map(row=>{
        const td=row.cells[1],p=td.querySelector('p'),run=td.querySelector('span'),style=getComputedStyle(run);
        ctx.font='2048px '+style.fontFamily;const m=ctx.measureText('中');
        return {text:td.textContent,scale:1/factor,face:style.fontFamily,size:style.fontSize,line:style.lineHeight,
          applied:p.hasAttribute('data-word-east-asian-cell-line'),para:p.getBoundingClientRect().height*factor,
          fontBox:[m.fontBoundingBoxAscent,m.fontBoundingBoxDescent],
          height:row.getBoundingClientRect().height*factor*2.54/96};
      });
    }+')('+q(first)+')');
    const displayed=async()=>{
      const values=[];
      for (const row of rows) {
        const label=row.cells[0].blocks[0],selector=para(label);
        await d.clickGlyph(selector,1);await t.idle();await t.to('table');
        const at=await d.cursor();
        assert.equal(at?.id,label.id);
        values.push(Number(await t.read(cmSelector('行高'),'value')));
      }
      return values;
    };
    const report=await read(),controls=await displayed();t.log('metrics',{report,controls,reference:samples[i],compatibility:t.word.settings.legacyCompatibility});
    await t.shot('original');
    await c.valueOf('.word-zoom-controls input[data-zoom]','128%');await t.idle();await t.show(first);
    const scaled=await read(),zoomed=await displayed();t.log('scaled',{scaled,zoomed});await t.shot('scaled');
    assert.equal(report.length,samples[i].length);
    assert.ok(Math.abs(scaled[0].scale-1.28)<.005);
    for(const [j,row] of report.entries()){
      const han=/\p{Script=Han}/u.test(row.text);
      assert.equal(row.applied,han);
      assert.ok(Math.abs(row.height-scaled[j].height)<.01);
      if(han){
        assert.equal(controls[j],samples[i][j],name+' row '+(j+1));
        assert.equal(zoomed[j],samples[i][j],name+' zoomed row '+(j+1));
      }else {
        assert.equal(controls[j],zoomed[j]);
        assert.equal(controls[j],Number(row.height.toFixed(2)));
      }
    }
    assert.ok(!(await d.status()).dirty);await c.toggleMax(false);
  }
  c.passed('DOCX-OC-METRICS');
}

export async function ocWrapRich(c){
  const t=await start(c,book[0],'d014'),{d}=t,title='观测交接';
  const [prior,first,second,following]=t.word.blocks.slice(3,7);
  const owner=w=>info(w,title)?.contentControlId;
  const group=w=>owner(w)?w.blocks.filter(b=>b.parentContentControlId===owner(w)):[];
  const runs=p=>p.runs.map(r=>[r.text,!!r.bold,r.color]);
  const project=w=>[model(w),group(w).map(b=>[b.id,b.text,runs(b)])];
  const around=w=>w.blocks.filter(b=>[prior.id,following.id].includes(b.id)).map(b=>[b.id,b.text,b.parentContentControlId]);
  await t.show(para(first));await d.clickGlyph(para(first),1);await t.to();
  await d.select(para(first),para(second),0,second.text.length,true);await t.idle();
  const made=await t.submit('富文本控件',{'标题':title},project);
  assert.deepEqual(group(made).map(p=>p.id),[first.id,second.id]);
  assert.deepEqual(group(made).map(runs),[runs(first),runs(second)]);
  assert.deepEqual(group(made).map(p=>runs(p).map(r=>r[1])),[[true,false],[true,false]]);
  assert.equal(info(made,title).text,first.text+'\n'+second.text);
  await t.shot('wrapped');await t.to('home');
  const offset=second.text.indexOf('读数');assert.ok(offset>1);
  await d.clickGlyph(para(second),offset);assert.equal(await d.select(para(second),para(second),offset,offset+2),'读数');
  await t.press('字体颜色选项','home');
  const red='.word-font-palette[aria-label="字体颜色"] fieldset:nth-of-type(2) '+btn('#C00000');
  const colored=await t.step('red',()=>t.click(red),project);
  assert.deepEqual(runs(group(colored)[0]),runs(first));
  const painted=w=>group(w).flatMap(runs).filter(r=>r[2]==='#C00000');
  assert.deepEqual(painted(colored),[['读数',false,'#C00000']]);await t.shot('color');
  const split=second.text.indexOf('整点');assert.ok(split>offset);
  await d.clickGlyph(para(second),split);await d.select(para(second),para(second),split,split);
  const changed=await t.step('split',()=>d.press('Enter','Enter',13),project);
  assert.deepEqual(group(changed).map(b=>b.text),[first.text,second.text.slice(0,split),second.text.slice(split)]);
  assert.equal(info(changed,title).text,group(changed).map(b=>b.text).join('\n'));
  assert.deepEqual(painted(changed),painted(colored));assert.deepEqual(around(changed),around(t.word));
  const last=group(changed).at(-1);
  await d.clickGlyph(para(last),1);await d.select(para(last),para(last),0,0);
  const typed=await t.step('third',()=>d.typing('核'),project);
  assert.equal(group(typed)[2].text,'核'+last.text);
  assert.deepEqual(painted(typed),painted(colored));await t.shot('third');
  const {w}=await t.cold('rich',project);assert.deepEqual(around(w),around(t.word));
  c.passed('UI-D014');
}

export async function ocPasteText(c){
  const multi=process.env.MOKREW_DOCX_SCENARIO==='ocMultiline';
  const t=await start(c,book[0],multi?'d015-multi':'d015-single'),{d}=t;
  const title=multi?'多行观测':'单行观测',p=t.word.blocks[4];
  const project=w=>[model(w),w.blocks.filter(b=>b.parentContentControlId).map(b=>[b.id,b.text,b.runs.map(r=>[r.text,!!r.bold,r.fontFamily])])];
  const clip=await installMemoryClipboard(c);
  try{
    await d.clickGlyph(para(p),1);await t.to();
    const created=await t.submit('文本控件',{'标题':title,'允许回车':String(multi)},project);
    const x=info(created,title);assert.equal(!!x.multiline,multi);assert.ok(x.showingPlaceholder);
    const s=node(x.contentControlId),text=multi?'北港\n值班':'北港 值班';
    const check=async(label)=>{
      await t.show(s);await d.clickGlyph(s,2);
      await clip.write({'text/plain':'北港\r\n值班','text/html':'<b style="font-family:Georgia">北港</b><br><i style="font-family:Arial">值班</i>'});
      const after=await t.step(label,()=>t.press('粘贴','home'),project);
      assert.equal(info(after,title).text,text);assert.ok(!info(after,title).showingPlaceholder);
      const b=after.blocks.find(b=>b.parentContentControlId===x.contentControlId);
      assert.equal(b.text,text);assert.ok(b.runs.every(r=>!r.bold&&!r.italic));
      assert.equal(new Set(b.runs.map(r=>r.fontFamily)).size,1);await t.shot(label);
      return b;
    };
    const b=await check('paste');
    const depth=(await d.status()).cursor;
    for(const [offset,key,code] of [[0,'Backspace',8],[text.length,'Delete',46]]){
      await d.clickGlyph(para(b),1);await d.select(para(b),para(b),offset,offset);
      await d.press(key,key,code);await t.idle();assert.equal((await d.status()).cursor,depth);
      assert.equal(info(await d.word(),title).text,text);t.log('boundary',{key,offset,depth});
    }
    await d.select(para(b),para(b),0,b.text.length);
    const cleared=await t.step('clear',()=>d.press('Backspace','Backspace',8),project);
    assert.ok(info(cleared,title).showingPlaceholder);assert.equal(info(cleared,title).text,x.text);
    await t.shot('restored');await check('refill');
    const {w}=await t.cold('text',project);
    assert.equal(info(w,title).text,text);assert.equal(!!info(w,title).multiline,multi);
    assert.deepEqual(w.blocks.filter(b=>!b.parentContentControlId).map(b=>b.text),t.word.blocks.map(b=>b.text));
  }finally{await clip.dispose()}
  c.passed('UI-D015-'+(multi?'multi':'single'));
}
