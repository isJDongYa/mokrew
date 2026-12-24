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
// Use independent test1 copies, visible form commands and the rendered control.
import assert from 'node:assert/strict';
import {strFromU8} from 'fflate';
import {controlDriver} from './check-docx-oc-controls-desktop.mjs';
import {setup} from './check-docx-region-transfer-desktop.mjs';
export {interactiveFieldFixtures as promptFiles} from './docx-interactive-field-cases.mjs';
const handbook='docx-01-operations-handbook.docx';
export const boxFiles=[handbook,'docx-39-west-reach-calibration-release.docx'];
export const dateFiles=[handbook,'docx-06-content-controls.docx'];
const node=id=>'.document-body .office-page [data-word-control-id="'+id+'"]';
const menu='[role=menuitemradio]',form='.form-popover form',field=name=>form+' [aria-label="'+name+'"]';
const item=label=>menu+'[aria-label="'+label+'"]';
const byTitle=(w,name)=>w.contentControls.find(c=>c.title===name);
const model=(w,id)=>w.contentControls.find(c=>c.contentControlId===id);
const mark=s=>'document.querySelector('+JSON.stringify(s)+')';
const dismiss=async(t,c,selector)=>{
  const before=await t.d.status();await t.d.press('Escape','Escape',27);
  await c.until(()=>c.evaluate('!'+mark(selector)),'popup dismissed');await t.idle();
  const after=await t.d.status();assert.equal(after.revision,before.revision);assert.equal(after.cursor,before.cursor);
};
async function each(c,files,key,run){
  for(const [index,file] of files.entries()){
    if(index)await c.toggleMax(false);
    const t=await controlDriver(c,file,key+'-'+index);
    await t.focus();await run(t);
  }
  c.passed(key);
}
async function lock(t,c,id){
  const w=await t.submit('锁定控件内容',{'内容控件':id,'内容锁定':'true'});
  assert.equal(model(w,id).lock,'content');
  const s=node(id);await t.show(s);
  assert.equal(await t.read(s,'contentEditable'),'false');
  assert.equal(await t.read(s,'hasAttribute("data-word-fill-control")'),false);
  const before=await t.d.status();await t.click(s);await t.idle();
  assert.equal(await c.evaluate('!!document.querySelector(".word-date-picker")'),false);
  const after=await t.d.status();assert.equal(after.revision,before.revision);
  await t.shot('locked');t.log('blocked',{cursor:after.cursor,revision:after.revision,id});
}
export async function qsCheck(c){
  await each(c,boxFiles,'D018',async t=>{
    const title='现场复核';
    const w=await t.submit('复选框控件',{'标题':title,'初始状态':'false'});
    const id=byTitle(w,title).contentControlId,s=node(id);
    const check=async(w,expected)=>{
      const x=model(w,id),text=expected?'☒':'☐';
      assert.equal(x.type,'checkbox');assert.equal(x.checked,expected);assert.equal(x.text,text);
      await t.d.expect(s,text);
      const fonts=await c.evaluate('Array.from('+mark(s)+'.querySelectorAll("*"),n=>getComputedStyle(n).fontFamily)');
      t.log('symbol',{text,fonts,checked:x.checked,checkedState:x.checkedState,uncheckedState:x.uncheckedState});
      assert.ok(fonts.some(f=>f.includes('Segoe UI Symbol')));
    };
    await t.show(s);await check(w,false);
    const clicked=await t.step('click',()=>t.click(s));await check(clicked,true);await t.shot('checked');
    await t.show(s);await c.evaluate(mark(s)+'.focus()');assert.equal(await c.evaluate(mark(s)+'===document.activeElement'),true);
    const keyed=await t.step('space',()=>t.d.press(' ','Space',32));await check(keyed,false);
    await lock(t,c,id);
    const saved=await t.cold('unchecked');await check(saved.w,false);assert.equal(model(saved.w,id).lock,'content');
    const xml=strFromU8(saved.zip['word/document.xml']);
    assert.match(xml,/w14:checkedState[^>]*w14:val="2612"[^>]*w14:font="Segoe UI Symbol"/u);
    assert.match(xml,/w14:uncheckedState[^>]*w14:val="2610"[^>]*w14:font="Segoe UI Symbol"/u);
  });
}
export async function qsDate(c){
  await each(c,dateFiles,'D021',async t=>{
    const title='复查日期',first='2028-01-24',last='2028-02-29',mask='yyyy年M月d日';
    const w=await t.submit('日期控件',{'标题':title,'日期':first,'日期格式':mask});
    const id=byTitle(w,title).contentControlId,s=node(id),picker='.word-date-picker ';
    const button=label=>picker+'button[aria-label="'+label+'"]';
    const open=async iso=>{
      await t.show(s);await t.click(s);await t.d.observe(button(iso)+'[aria-pressed=true]');
      assert.equal(await t.read(picker+'input','value'),iso);
    };
    assert.equal(model(w,id).text,'2028年1月24日');await open(first);await t.click(button('下个月'));
    await t.d.observe(button(last));await t.shot('cross-month');
    const set=await t.step('day',()=>t.click(button(last)));
    assert.equal(model(set,id).text,'2028年2月29日');
    await open(last);await t.shot('leap');const rev=(await t.d.status()).revision;
    await t.click(button('下个月'));await t.click(button('取消'));assert.equal((await t.d.status()).revision,rev);
    await open(last);await t.click(button('取消'));await lock(t,c,id);
    const {w:saved}=await t.cold('leap');
    const x=model(saved,id);assert.equal(x.lock,'content');assert.equal(x.date.fullDate,last+'T00:00:00Z');assert.equal(x.date.format,mask);
    assert.equal(x.text,'2028年2月29日');
  });
}

async function options(c,combo){
  const name=combo?'组合框控件':'下拉控件',title='处理意见';
  await each(c,combo?boxFiles:dateFiles,combo?'D019':'D020',async t=>{
    const initial=await t.submit(name,{'标题':title,'选项（逗号分隔）':'草稿,确认'});
    const id=byTitle(initial,title).contentControlId,s=node(id);
    const open=async()=>{await t.show(s);await t.click(s);await t.d.observe(item('已复核'))};
    function expect(w,key,text){
      const x=model(w,id);assert.equal(x.type,combo?'combo-box':'dropdown');assert.equal(x.selectedValue,key);assert.equal(x.text,text);
    }
    const fields={'内容控件':id,'每行一个选项，值=显示文字':'N=待复核\nY=已复核','选中值':'N'};
    let w=await t.submit('编辑下拉选项',fields);expect(w,'N','待复核');
    if(!combo){
      fields['每行一个选项，值=显示文字']='Y=已复核\nN=待复核';
      w=await t.submit('编辑下拉选项',fields);
      assert.deepEqual(model(w,id).listItems.map(x=>x.value),['Y','N']);expect(w,'N','待复核');
    }
    await open();await t.shot('choices');await dismiss(t,c,menu);expect(await t.d.word(),'N','待复核');
    await open();const chosen=await t.step('mouse',()=>t.click(item('已复核')));expect(chosen,'Y','已复核');
    if(combo){
      const custom='待值班主任补签';
      const draft=async text=>{
        await t.press('修改控件内容');await t.d.observe(field('内容控件'));await t.fill({'内容控件':id});
        await t.click(field('值'));await c.evaluate(mark(field('值'))+'.select()');
        await c.call('Input.insertText',{text});assert.equal(await t.read(field('值'),'value'),text);
      };
      await draft(custom);await t.shot('draft');
      w=await t.step('fill',()=>t.click(form+' button[type=submit]'));expect(w,custom,custom);
      await draft('撤销草稿');await dismiss(t,c,form);expect(await t.d.word(),custom,custom);
      const final=await t.cold('custom');expect(final.w,custom,custom);
      assert.equal(model(final.w,id).listItems.length,2);
    }else{
      await open();await t.step('reset',()=>t.click(item('待复核')));await open();
      await t.d.press('Home','Home',36);assert.equal(await c.evaluate('document.activeElement.ariaLabel'),'已复核');
      const keyboard=await t.step('keyboard',()=>t.d.press(' ','Space',32));expect(keyboard,'Y','已复核');
      const before=await t.d.status();
      await t.show(s);await c.evaluate(mark(s)+'.focus()');assert.equal(await t.read(s,'contentEditable'),'false');
      await c.call('Input.insertText',{text:'未定义'});await t.idle();
      assert.equal((await t.d.status()).revision,before.revision);expect(await t.d.word(),'Y','已复核');
      const final=await t.cold('selected');expect(final.w,'Y','已复核');
      assert.ok(strFromU8(final.zip['word/document.xml']).includes('w:lastValue="Y"'));
    }
  });
}
export const qsCombo=c=>options(c,true);
export const qsDrop=c=>options(c,false);

export async function qsPrompt(c){
  const key='qs-prompt',name='docx-59-interactive-field-register.docx',d=await setup(c,name,key);
  const read=w=>({fields:w.fields.map(f=>[f.instruction,f.result]),marks:w.bookmarks.map(m=>[m.name,m.startParagraphId,m.endParagraphId])});
  const before=read(d.original);
  await c.mouseClick('[role=tab][aria-label="引用"]');
  const draft=async(i,answer)=>{
    await d.command('回答域提示');await d.observe(field('域提示'));
    await c.valueOf(field('域提示'),d.original.fields[i].id);await c.valueOf(field('回答'),answer);
    assert.equal(await c.evaluate(mark(field('回答'))+'.value'),answer);
  };
  await draft(0,'Week 27');await c.mouseClick(form+' button[type=submit]');await d.count(1);
  const answered=read(await d.word());
  assert.deepEqual(answered.fields.slice(0,4).map(f=>f[1]),['Week 27','Week 27','Week 27','Signed earlier']);
  assert.ok(answered.marks.some(m=>m[0]==='RoutingPeriod'));
  await d.back('撤销',0);assert.deepEqual(read(await d.word()),before);
  await d.back('重做',1);assert.deepEqual(read(await d.word()),answered);
  const revision=(await d.status()).revision;
  const cancel=async selector=>{
    await d.press('Escape','Escape',27);await c.until(()=>c.evaluate('!'+mark(selector)),'close '+selector);
    assert.equal((await d.status()).revision,revision);assert.deepEqual(read(await d.word()),answered);
  };
  for(const index of [0,4]){
    await draft(index,'Discard draft');await c.shot(key+'-'+index);await cancel(form);
  }
  const selector='[data-word-auto-text-field]';
  await c.evaluate(mark(selector)+'.dispatchEvent(new MouseEvent("contextmenu",{bubbles:true,cancelable:true,button:2}))');
  const choice='[role="menuitem"][aria-label="Inspect central landing"]';
  await d.observe(choice);await c.shot(key+'-options');await cancel(choice);
  await d.step('discard all three edits retaining bookmark and REF values',{before,answered,revision});
  await d.save(/^word\/document\.xml$/u);assert.deepEqual(read(await d.word()),answered);c.passed('qsPrompt');
}

export const repeatFiles=[...dateFiles,'docx-43-east-canal-shift-register.docx'];
export async function qsRepeat(c){
  await each(c,repeatFiles,'D022',async t=>{
    const file=t.report.name,existing=file===repeatFiles[2],dates=file===repeatFiles[1];
    const title=existing?'Follow up assignments':'轮班分区',key=existing?'Assigned zone':'站点编号';
    const rows=w=>w.contentControls.filter(x=>x.title===key);
    const values=w=>rows(w).map(x=>x.text);
    const datesOf=w=>w.contentControls.filter(x=>x.title==='复核日期');
    const check=(w,n)=>{
      const owners=rows(w).map(x=>x.parentContentControlId);
      assert.equal(rows(w).length,n);assert.equal(new Set(owners).size,n);assert.ok(owners.every(Boolean));
      assert.equal(new Set(w.contentControls.map(x=>x.contentControlId)).size,w.contentControls.length);
      const group=byTitle(w,title);assert.equal(group.repeatingSection.itemCount,n);assert.equal(group.repeatingSection.allowInsertDelete,true);
      for(const x of rows(w))assert.equal(x.lock,undefined);
      if(dates)assert.deepEqual(datesOf(w).map(x=>x.parentContentControlId),owners);
      t.log('record order',{values:values(w),owners,dates:datesOf(w).map(x=>[x.text,x.date.fullDate]),
        children:rows(w).map(x=>x.contentControlId),permissions:group.repeatingSection});
    };
    const n=existing?2:1;
    let w=t.word;
    if(!existing){
      if(!dates)w=await t.submit('文本控件',{'标题':key,'初始内容':'NB-012'});
      const first=byTitle(w,key).contentControlId,last=dates?byTitle(w,'复核日期').contentControlId:first;
      w=await t.submit('重复分区内容控件',{'标题':title,'起始控件':first,'结束控件':last});
    }
    check(w,n);
    const before=values(w),id=byTitle(w,title).contentControlId;
    const added=await t.submit('添加重复记录',{'重复区域':id,'在第几条记录后':String(n),'新记录内容':existing?'copy':'empty'});
    check(added,n+1);assert.deepEqual(values(added),[...before,existing?before[1]:'']);
    if(dates){
      assert.equal(datesOf(added)[1].date.fullDate,undefined);
      assert.equal(datesOf(added)[1].text,'');
    }
    const replace=(id,text)=>t.submit('修改控件内容',{'内容控件':id,'值':text});
    const next=existing?'West intake':'NB-104';
    w=await replace(rows(added)[n].contentControlId,next);
    if(dates){
      w=await replace(datesOf(w)[1].contentControlId,'2028-02-29');
      assert.deepEqual(datesOf(w).map(c=>c.text),['2026-11-25','2028-02-29']);
    }
    check(w,n+1);assert.deepEqual(values(w),[...before,next]);await t.shot('both');
    const after=await t.submit('删除重复记录',{'重复区域':id,'记录序号':'1'});
    check(after,n);assert.deepEqual(values(after),[...before.slice(1),next]);
    if(dates)assert.equal(datesOf(after)[0].date.fullDate,'2028-02-29T00:00:00Z');
    const final=await t.cold('removed');check(final.w,n);
    assert.deepEqual(values(final.w),values(after));
    assert.ok(strFromU8(final.zip['word/document.xml']).includes('repeatingSectionItem'));
  });
}
