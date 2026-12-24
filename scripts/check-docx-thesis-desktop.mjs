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
import {statSync} from 'node:fs';
import {join} from 'node:path';
import {book,open,q,ribbon,sha,values} from './check-docx-story-paper-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export {book};
const title='论文排版',dialog='dialog.word-settings.word-thesis[open]';
const sheet=dialog+' .word-thesis-sheet';
const button=text=>' button[aria-label="'+text+'"]';
const field=name=>dialog+' [name="'+name+'"]';
const item=name=>'.menu [role=menuitem][aria-label="'+name+'"]';
const ok=dialog+' button[type=submit]:enabled';
const ids=['Normal','Title','Heading1','Heading2'];
const formats=w=>ids.map(id=>w.styleSheet.styles.find(s=>s.id===id).runFormat);
const identity=w=>sha(q([values(w),w.styleSheet.styles,w.contentsTables,w.bibliography]));
const school='北湾测试学院',major='海洋观测',other='机电工程';
function inspect(selector){
  const node=document.querySelector(selector),preview=node.querySelector('.word-thesis-sheet');
  const view=name=>node.querySelector('[name="'+name+'"]');
  const options=name=>[...view(name).options].map(o=>[o.value,o.text]);
  const lines=[...preview.querySelectorAll('p')].map(p=>({
    style:p.dataset.styleId,text:p.textContent,size:p.firstElementChild?.style.fontSize,
    family:p.firstElementChild?.style.fontFamily,bold:p.firstElementChild?.style.fontWeight,
  }));
  return {scope:preview.dataset.scope,caption:preview.ariaLabel,lines,text:preview.textContent,
    action:view('action').value,description:preview.nextElementSibling.textContent,
    school:view('school').value,schools:options('school'),major:view('major').value,majors:options('major'),
    style:view('style').value,locked:view('style').disabled,styles:options('style'),
    canSubmit:!node.querySelector('button[type=submit]').disabled};
}

async function session(c,key){
  const name=book[0],source=assertTestCopy(c.project,name);
  const stamp=path=>{const {dev,ino,size,mtimeMs}=statSync(path);return {dev,ino,size,mtimeMs}};
  const files=()=>({source:stamp(join(c.mediaFixture,'__echoink_document_fixtures__','docx',name)),
    copy:stamp(join(c.project,name)),sourceHash:source.hash,copyHash:source.check()});
  const t=await open(c,name,key),{d,word,click,idle,log}=t;
  const initial=files(),status=await d.status(),model=identity(word);
  const shot=label=>c.shot(key+'-'+label);
  const select=async()=>{
    const head=d.line('E0000000');
    await d.clickGlyph(head,2);await idle();
    assert.equal(await d.select(head,head,2,5,true),'观测站');await idle();
  };
  const check=async(stage,selection=true)=>{
    const w=await d.word(),now=await d.status(),disk=files(),text=await c.evaluate('getSelection()?.toString()');
    log(stage,{id:now.id,revision:now.revision,dirty:now.dirty,cursor:now.cursor,text,disk,model:identity(w)});
    assert.deepEqual(disk,initial);assert.equal(now.dirty,false);
    for(const k of ['id','cursor','revision'])assert.equal(now[k],status[k]);
    assert.equal(identity(w),model);assert.deepEqual(w.blocks,word.blocks);
    if(selection)assert.equal(text,'观测站');
  };
  const menu=async label=>{
    const home=ribbon+' [data-office-tab=home]';
    if(!await c.evaluate('document.querySelector('+q(home)+').ariaSelected==="true"'))await click(home);
    await clickWordRibbon(c,'button[aria-label="版式"]:enabled');await d.observe(item(label)+':enabled');
    await click(item(label));
  };
  const launch=async press=>{
    await select();
    if(press)await press('排版',title);
    else await menu(title);
    await d.observe(sheet);await idle();
  };
  const dismiss=async method=>{
    if(method==='esc')await d.press('Escape','Escape',27);
    else await click(method==='ok'?ok:dialog+button('取消'));
    await c.until(()=>c.evaluate('!document.querySelector('+q(dialog)+')'),'close thesis layout');
    await idle();
  };
  const inspectDraft=async label=>{
    await idle();
    const state=await c.evaluate('('+inspect+')('+q(dialog)+')');
    log(label,{state});return state;
  };
  const scope=async(value,tag)=>{
    await d.fill('scope',value);
    const state=await inspectDraft(tag);
    assert.equal(state.scope,value);await shot(tag);return state;
  };
  const preview=async label=>{
    const first=await inspectDraft(label+'-first');
    assert.equal(first.scope,'first');assert.equal(first.style,'Thesis');
    assert.match(first.description,/全文.*正文.*文档标题.*一级和二级标题.*直接格式/u);
    const lead=word.blocks.slice(0,word.sections[0].endBlockIndex).filter(b=>b.type==='paragraph'&&b.text.trim());
    assert.match(first.caption,/首节/u);assert.ok(first.caption.includes(lead.length+' 个非空段落'));
    assert.deepEqual(first.lines.map(p=>p.text),lead.slice(0,30).map(p=>p.text));
    assert.deepEqual(first.lines.slice(0,3).map(p=>[p.style,p.size]),[['Title','18pt'],['Normal','12pt'],['Heading1','15pt']]);
    assert.ok(first.lines.slice(0,3).every(p=>p.family==='宋体'));
    assert.equal(first.lines[3].bold,'bold');await shot(label+'-first');
    const contents=await scope('contents',label+'-contents');
    assert.match(contents.caption,/未插入目录.*不新建目录/u);
    const headings=word.blocks.filter(p=>p.styleId==='Heading1').map(p=>p.text);
    assert.equal(headings.length,5);assert.deepEqual(contents.lines.map(row=>row.text),headings);
    const references=await scope('references',label+'-references');
    assert.match(references.caption,/0 条来源.*保留引文/u);
    assert.match(references.text,/未识别.*不会自动生成/u);
    assert.deepEqual(references.lines,[]);
    await check(label+'-before-exit',false);
    return {first,contents,references};
  };
  await select();await check('before');
  return {...t,shot,select,check,menu,launch,dismiss,inspectDraft,scope,preview};
}

export async function nativeFlowThesis(c){
  await runNativeMenu(c,'nativeFlowThesis',async press=>{
    const s=await session(c,'nativeFlowThesis');
    await s.launch();
    const ribbon=await s.preview('ribbon');await s.dismiss();await s.check('ribbon-cancel');
    await s.launch(press);
    const native=await s.preview('native');assert.deepEqual(native,ribbon);
    await s.dismiss('esc');await s.check('native-esc');await s.shot('native-restored');
    c.passed('UI-N217');
  });
}

export async function thesis(c){
  const s=await session(c,'thesis');
  const {d,click,word,select,check,menu,launch,dismiss,inspectDraft,shot}=s;
  await launch();await s.preview('general');
  await dismiss();await check('general-cancel');
  await select();await menu('段落整理');
  const simple='dialog.word-settings[open][aria-label="段落整理"]';
  await d.observe(simple);
  assert.deepEqual(await c.evaluate('[...document.querySelectorAll('+q(simple+' select')+')].map(n=>n.name)'),['action','scope']);
  await shot('paragraphs');await d.press('Escape','Escape',27);await s.idle();await check('paragraphs-cancel');

  const register=async(program,style,duplicate=false)=>{
    await launch();await d.fill('action','register');
    await d.observe(dialog+' button[type=submit]:disabled');
    await d.fill('schoolName',school);await d.fill('majorName',program);await d.fill('style',style);
    const draft=await inspectDraft('register-'+style);
    assert.match(draft.description,/只在本机/u);assert.ok(draft.canSubmit);
    if(duplicate){
      await click(ok);
      const message=await c.evaluate('document.querySelector('+q(dialog+' .word-settings-error')+').textContent');
      assert.match(message,/已有模板/u);await shot('duplicate');await dismiss('esc');
    }else{
      await shot('register-'+style);await dismiss('ok');
    }
    await check('registration-'+style);
  };
  await register(major,'Thesis');await register(other,'Simple');await register(major,'Simple',true);
  await launch();await d.fill('school',school);
  const first=await inspectDraft('school');
  assert.deepEqual(first.majors,[[major,major],[other,other]]);
  assert.equal(first.major,major);assert.equal(first.style,'Thesis');assert.ok(first.locked);
  await d.fill('major',other);
  const second=await inspectDraft('alternate');
  assert.equal(second.major,other);assert.equal(second.style,'Simple');assert.ok(second.locked);
  assert.deepEqual(second.lines.map(p=>p.text),first.lines.map(p=>p.text));
  assert.deepEqual(second.lines.slice(0,3).map(p=>p.size),['24pt','11pt','18pt']);
  await shot('alternate');await d.fill('major',major);
  await s.preview('school');await dismiss('esc');await check('school-esc');
  await launch();await d.fill('action','remove');await d.fill('major',other);
  const dropping=await inspectDraft('remove');
  assert.equal(dropping.style,'Simple');assert.match(dropping.description,/保留样式集和原文/u);
  await dismiss('ok');await check('removed');
  await launch();await d.fill('school',school);
  const chosen=await inspectDraft('apply');
  assert.equal(chosen.style,'Thesis');assert.deepEqual(chosen.majors,[[major,major]]);
  assert.deepEqual(chosen.lines,first.lines);
  await s.edit(d.submit);
  const updated=await d.word();
  assert.deepEqual(values(updated),values(word));
  assert.deepEqual(updated.contentsTables,word.contentsTables);assert.deepEqual(updated.bibliography,word.bibliography);
  assert.deepEqual(formats(updated).map(f=>f.fontSize),[12,18,15,14]);
  assert.equal(updated.blocks[4].runs[0].directFormat.bold,true);
  assert.deepEqual(updated.blocks[4].runs[0].directFormat,word.blocks[4].runs[0].directFormat);
  assert.deepEqual([0,1,3].map(i=>updated.blocks[i].runs[0].fontSize),[18,12,15]);
  const inspectState=async(stage,applied)=>{
    const live=await d.word(),expected=applied?updated:word;
    s.log(stage,{identity:identity(live),sets:formats(live)});
    assert.equal(identity(live),identity(expected));assert.deepEqual(values(live),values(word));
  };
  await inspectState('applied',true);await shot('applied');
  await s.round(inspectState);
  const {changed}=await s.save();
  assert.ok(changed.includes('word/styles.xml'));
  assert.ok(!changed.includes('word/document.xml'));
  await inspectState('cold',true);await shot('cold');
  c.passed('UI-H093','UI-V040','UI-V065');
}
