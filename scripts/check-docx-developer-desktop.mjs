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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {book,action,ribbon,values,sha} from './check-docx-story-paper-desktop.mjs';
export {book};
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const query=s=>'document.querySelector('+JSON.stringify(s)+')';
const palettes={
  content:['富文本控件','文本控件','图片内容控件','构建基块控件','复选框控件','组合框控件','下拉控件','日期控件','重复分区内容控件'],
  legacy:['命令按钮','复选框','列表框','组合框','选项按钮','文本框','标签','切换按钮','滚动条','数值调节按钮'].map(v=>'旧式'+v),
};
async function hover(c,t,name,label){
  const scope=ribbon+' [data-word-control-set="'+name+'"]';
  const button=scope+' button[aria-label="'+label+'"]';
  const state=await c.evaluate(`(()=>{
    const b=${query(button)},box=b.getBoundingClientRect(),icon=b.querySelector('.icon');
    return {x:box.left+box.width/2,y:box.top+box.height/2,visible:box.width>0&&box.height>0,
      disabled:b.disabled,icon:icon?.style.getPropertyValue('--icon'),hint:b.dataset.hint};
  })()`);
  t.log('icon',{name,label,...state});
  assert.ok(state.visible,label);
  assert.ok(state.icon?.includes('.svg'),label);
  assert.ok(state.hint.includes(label));
  if(name==='legacy'){
    assert.ok(state.disabled);
    assert.ok(state.hint.includes('不新建旧式控件'));
  }
  const {x,y}=state;
  await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',x,y});
  await c.until(()=>c.evaluate(query('[role=tooltip]')+'?.textContent==='+JSON.stringify(state.hint)),'hover '+label);
  t.log('tooltip',{name,label,hint:state.hint});
}
export async function developer(c){
  const t=await controlDriver(c,book[0],'control-palette'),{d}=t;
  const first=await t.focus();
  const changed=await t.step('initial edit',()=>d.typing('草稿'),values);
  const title=changed.blocks.find(b=>b.id===first.id);
  assert.ok(title.text.includes('草稿'));
  const selector='.document-body .office-page p[data-paragraph="'+title.id+'"]';
  const depth=(await d.status()).cursor;
  for(const stage of ['initial','reopen']){
    const selected=await d.select(selector,selector,1,4);
    assert.equal(selected,title.text.slice(1,4));
    await t.press('开发工具','tools');await d.observe(tab('developer')+'[aria-selected=true]');
    await t.idle();
    assert.equal(await t.read(action('控件设计模式'),'disabled'),false);
    assert.equal(await t.read(action('控件属性'),'disabled'),true);
    assert.equal(await c.evaluate('getSelection().toString()'),selected);
    t.log(stage,{selected,depth});await t.shot(stage);
    if(stage==='initial'){
      for(const [name,labels] of Object.entries(palettes)){
        const actual=await c.evaluate('Array.from('+query(ribbon+' [data-word-control-set="'+name+'"]')+'.querySelectorAll("button"),n=>n.ariaLabel)');
        assert.deepEqual(actual,labels);
        for(const label of labels)await hover(c,t,name,label);
        await t.shot('tooltip-'+name);
      }
    }
    await t.press('关闭开发工具');
    await d.observe(tab('tools')+'[aria-selected=true]');
    assert.ok(!await c.evaluate(query(tab('developer'))));
    const status=await d.status();
    const selection=await c.evaluate('getSelection().toString()');
    await d.press('ArrowRight','ArrowRight',39);
    await t.idle();
    const cursor=await d.cursor();
    t.log('closed '+stage,{cursor,selection,depth:status.cursor,dirty:status.dirty});
    assert.equal(status.cursor,depth);assert.ok(status.dirty);
    assert.equal(cursor.id,title.id);assert.equal(cursor.offset,4);
    assert.equal(selection,selected);
    assert.deepEqual(values(await d.word()),values(changed));await t.shot('returned-'+stage);
  }
  await t.cold('developer',values);
  c.passed('UI-D001','UI-D013');
}

export {files} from './check-docx-control-links-desktop.mjs';
import {form} from './docx-control-links-fixture.mjs';
import {strFromU8,unzipSync} from 'fflate';

// This probes the preparation boundary only. A disabled palette does not
// establish behavior of any embedded object. Keep each missing exercise open.
export async function legacyPreconditions(c){
  const file=book[0],key='legacy-preconditions';
  const t=await controlDriver(c,file,key),{d}=t;
  const parts=unzipSync(readFileSync(join(c.project,file)));
  assert.ok(t.report.source.startsWith('07aca519153f'));
  assert.deepEqual(Object.keys(parts).filter(p=>/\/(?:activeX\/|vbaProject\.)/iu.test(p)),[]);
  assert.doesNotMatch(strFromU8(parts['word/document.xml']),/<w:(?:control|sdt)\b/u);
  assert.doesNotMatch(strFromU8(parts['word/_rels/document.xml.rels']),/\/(?:control|vbaProject)"/u);
  const pending=[
    '设计选取、移动、标题、对象尺寸和禁用外观',
    '标注、初值、保护时勾选权限、保存值与类型',
    '条目行数和滚动范围、键盘选项、保护与保存',
    '下拉条目、文本可编辑性、取消回显与对象保留',
    '同组互斥、另一组选值、禁用反馈与组名保留',
    '中文光标、长度限制、只读、正文与对象位置',
    '标题字体、换行和外框、静态保护与标签类型',
    '按下状态、保存值、禁用和退出设计后防误拖',
    '初值范围、朝向、独立拖动、保护和边界保留',
    '上下步进、到界反馈、停按、禁用和重开值域',
  ];
  const origin=await d.status(),target=await t.focus();
  await t.press('开发工具','tools');await t.press('控件设计模式');
  await d.observe(action('控件设计模式')+'[aria-pressed=true]');
  const set=ribbon+' [data-word-control-set=legacy]';
  const buttons=await c.evaluate('Array.from('+query(set)+'.querySelectorAll("button"),b=>b.ariaLabel)');
  assert.deepEqual(buttons,palettes.legacy);assert.equal(buttons.length,pending.length);
  for(const [index,label] of buttons.entries()){
    const s=set+' button[aria-label="'+label+'"]';
    await hover(c,t,'legacy',label);
    const reason=await t.read(s,'getAttribute("aria-description")');
    assert.match(reason,/不新建旧式控件或运行其事件/u);
    t.log('precondition',{id:'UI-D'+String(23+index).padStart(3,'0'),label,reason,designMode:true,
      paragraph:target.id,hasObject:false,pending:pending[index]});
  }
  await t.shot('design');
  await t.press('控件设计模式');await d.observe(action('控件设计模式')+'[aria-pressed=false]');
  const now=await d.status();
  assert.deepEqual([now.cursor,now.revision,now.dirty],[origin.cursor,origin.revision,false]);
  assert.deepEqual((await d.word()).blocks,t.word.blocks);
  assert.equal(sha(readFileSync(join(c.project,file))),t.report.source);
  assert.equal(sha(readFileSync(join(c.mediaFixture,'__echoink_document_fixtures__','docx',file))),t.report.source);
  t.log('exit',{cursor:now.cursor,dirty:now.dirty,pending:pending.length});
  c.passed('DOCX legacy palette prerequisites only');
}

export async function designer(c){
  const prepare=xml=>xml.replace(/<w:sdt><w:sdtPr>(.*?)<\/w:sdtPr><w:sdtContent>(.*?)<\/w:sdtContent><\/w:sdt>/gs,(node,props,contents)=>
    props.includes('fixture-700')?node.replace('<w:id','<w:lock w:val="sdtContentLocked"/><w:id'):contents);
  const t=await controlDriver(c,form,'control-focus',prepare),{d}=t;
  const locked=t.word.contentControls[0];
  assert.equal(t.word.contentControls.length,1);assert.equal(locked.lock,'both');
  const title='复核单号',prompt='555',value='7';
  const get=w=>w.contentControls.find(x=>x.title===title);
  const node=v=>'.document-body .office-page [data-word-control-id="'+v.contentControlId+'"]';
  const other=node(locked);
  await t.focus();
  const created=await t.submit('文本控件',{'标题':title});
  const sample=get(created),s=node(sample);
  assert.equal(created.contentControls.length,2);
  assert.ok(sample.showingPlaceholder);
  await t.show(s);await d.clickGlyph(s,1);await t.press('控件设计模式');
  const frame=async selector=>c.evaluate(`(()=>{
    const n=${query(selector)};
    return {label:n.dataset.wordControlDesign,stroke:getComputedStyle(n).outlineStyle,caption:getComputedStyle(n,'::before').content};
  })()`);
  const frames=await Promise.all([frame(s),frame(other)]);
  t.log('frames',{frames});await t.shot('frames');
  assert.deepEqual(frames.map(x=>x.label),[title,locked.title]);
  for(const row of frames){assert.equal(row.stroke,'dashed');assert.ok(row.caption.includes(row.label))}
  await t.press('编辑占位文字');
  const popup='.form-popover form',picker=popup+' select[aria-label=内容控件]';
  await d.observe(picker);
  assert.deepEqual(await c.evaluate('Array.from('+query(picker)+'.options,n=>n.value)'),[sample.contentControlId]);
  await t.fill({'占位文字':prompt});await t.shot('prompt');
  const changed=await t.step('prompt',()=>t.click(popup+' button[type=submit]:enabled'));
  assert.equal(get(changed).text,prompt);assert.ok(get(changed).showingPlaceholder);
  await d.clickGlyph(s,1);await t.press('控件设计模式');
  assert.ok(!await c.evaluate('document.querySelector("[data-word-control-design]")'));
  const cursor=await d.cursor();t.log('ordinary mode',{cursor});await t.shot('focus');
  assert.ok(cursor?.id);
  const filled=await t.step('fill',()=>d.typing(value));
  assert.equal(get(filled).text,value);assert.ok(!get(filled).showingPlaceholder);
  assert.equal(await t.read(other,'contentEditable'),'false');
  await t.click(other);await t.idle();await t.shot('locked');
  const {w,zip}=await t.cold('designer');
  assert.equal(get(w).text,value);
  assert.ok(strFromU8(zip['word/glossary/document.xml']).includes(prompt));
  const before=w.contentControls.find(x=>x.title===locked.title);
  assert.equal(before.text,locked.text);assert.equal(before.lock,'both');
  c.passed('UI-D007');
}
