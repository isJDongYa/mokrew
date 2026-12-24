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
import {randomBytes} from 'node:crypto';
import {spawn} from 'node:child_process';
import {once} from 'node:events';
import {createInterface} from 'node:readline';
import {copyFileSync,renameSync,readFileSync,mkdirSync,readdirSync,statSync} from 'node:fs';
import {join,relative} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {book,sha,q} from './check-docx-story-paper-desktop.mjs';
export {book as fixtures};
const name=book[0];
const mark=['〔稿甲〕','〔稿乙〕'];
const tag=id=>'.tab[data-document-id='+q(id)+']';
const menu='.menu[role=menu]';
const btn=(root,label)=>root+' button[aria-label='+q(label)+']';
const p='.document-body .office-page p[data-paragraph="word:para:E0000001"]';
export const checkSave=context=>check(context,false);
export const checkSaveAs=context=>check(context,true);
export const checkProperties=context=>check(context,false,'z030');
export const checkImages=context=>check(context,false,'z027');
export const checkLocation=context=>check(context,false,'z026');
export const checkAccess=context=>check(context,false,'z001');
export const checkHistory=context=>check(context,false,'z029');
async function check(ctx,as,inspect){
  const d=localDocxDriver(ctx);
  const {project,mediaFixture,call,resize,evaluate,mousePoint,mouseClick,shot,activeDocument,until,host,passed,waitForFolder}=ctx;
  const src=join(mediaFixture,'__echoink_document_fixtures__','docx',name);
  const original=sha(readFileSync(src));
  const key=inspect??(as?'z022':'z021');
  const report={source:original,events:[]};
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  const log=(stage,extra)=>{report.events.push({stage,...extra});d.record(key,null,report)};
  const suffix=inspect==='z026'?'-'+randomBytes(6).toString('hex'):'';
  const ids=[],folders=['First'+suffix,'Second'+suffix],files=folders.map(f=>join(project,f,name));
  const disk=()=>files.map(path=>sha(readFileSync(path)));
  const tree=()=>folders.map(f=>readdirSync(join(project,f)).sort());
  const before=unzipSync(readFileSync(src));
  for(const [i,file] of files.entries()){
    mkdirSync(join(project,folders[i]));
    copyFileSync(join(project,name),file);
    assert.notEqual(statSync(file).ino,statSync(src).ino);
  }
  const clean=tree();
  const badge=i=>tag(ids[i])+' .tab-dirty:not([hidden])';
  const visible=selector=>evaluate('!!document.querySelector('+q(selector)+')?.offsetWidth');
  const click=async selector=>{await d.observe(selector);await mouseClick(selector);await idle()};
  const show=async i=>{
    const file=files[i],row='.file-row[data-path='+q(file)+']';
    if(!await visible('.file-list'))await click('#activity [data-rail-view=files]');
    await evaluate('document.querySelector("[aria-label=文件工作区]").dispatchEvent(new Event("change",{bubbles:true}));true');
    await idle();
    if(!await visible(row))await ctx.hit(folders[i],'.file-row[aria-label='+q(folders[i])+']');
    await ctx.hit(name+' in '+folders[i],row);
    await until(async()=>await visible(p)&&(await d.status()).path===file,'opened '+folders[i]+' in tree');
    await idle();
    const id=await activeDocument();
    log('file tree',{id,relative:relative(project,file),sha:disk()[i]});
    return id;
  };
  const titles=()=>evaluate('Array.from(document.querySelectorAll(".tab[data-document-id]"),t=>[t.dataset.documentId,t.dataset.active,t.querySelector(".title").ariaLabel,t.querySelector(".tab-dirty").hidden])');
  const right=async i=>{
    const selector=tag(ids[i])+' button.title';
    const point=await mousePoint(selector);
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await d.observe(btn(menu,'保存'));await idle();
    const actions=await evaluate(q(['保存','另存为'].map(label=>btn(menu,label)))+
      '.map(s=>{const {x,y,width,height}=document.querySelector(s).getBoundingClientRect();return {x,y,width,height}})');
    const [left,right]=actions;
    assert.ok(left.width>0&&right.width>0&&right.x>=left.x+left.width);
    assert.ok(Math.abs(left.y+left.height/2-right.y-right.height/2)<1);
    log('menu',{target:i,point,actions,titles:await titles()});assert.equal(await activeDocument(),ids.at(-1));
  };
  await resize(1690,1000);
  const details='.word-file-details[open]',field=details+' input[aria-label="标题"]';
  const preview=async(id,view='workbench')=>(await host.runtime.dispatch('document.preview',{id,view})).content;
  const metadata=async id=>(await preview(id)).wordPackage.properties.core;
  const title=i=>'北湾观测站运行手册'+mark[i];
  const selection=()=>evaluate('({text:getSelection().toString(),direction:getSelection().direction,owner:getSelection().focusNode?.parentElement?.closest("[data-paragraph]")?.dataset.paragraph})');
  const rename=async i=>{
    const original=await metadata(ids[i]);
    await right(i);await click(btn(menu,'属性'));await d.observe(field);
    await evaluate('document.querySelector('+q(field)+').select()');
    await d.typing(title(i));await click(btn(details,'确定'));
    const changed=async()=>(await metadata(ids[i])).title===title(i);
    await until(changed,'new title in the active tab');
    await d.roundtrip(async()=>(await metadata(ids[i])).title===original.title,changed);
    log('rename',{i,original,updated:await metadata(ids[i]),undoRedo:true});
  };
  const properties=async i=>{
    await right(i);await shot(key+'-target-'+i);await click(btn(menu,'属性'));
    const bytes=statSync(files[i]).size;
    await d.observe(details+' [data-word-file-bytes="'+bytes+'"]');
    const rows=await evaluate('Object.fromEntries(Array.from(document.querySelectorAll('+q(details+' dt')+'),dt=>[dt.innerText,dt.nextElementSibling.querySelector("input")?.value??dt.nextElementSibling.innerText]))');
    const core=await metadata(ids[i]);
    log('properties',{i,rows,bytes,core});
    assert.equal(rows.文件名,name);assert.equal(rows.位置,files[i]);assert.equal(rows.格式,'DOCX');
    assert.equal(rows.标题,title(i));assert.equal(rows.主题,core.subject);assert.equal(rows.作者,core.creator);
    assert.equal(rows.保存状态,i===0?'已保存':'有未保存的修改');
    assert.equal(await visible(field),i===1);
    await shot(key+'-details-'+i);await click(btn(details,'关闭'));
  };
  const versions='.word-file-versions[open]',compare='.word-compare-dialog[open]';
  const draft='〔乙待保存〕';
  const history=async i=>{
    await right(i);await click(btn(menu,'历史版本'));
    const pick=kind=>versions+' [data-word-version='+q(kind)+']';
    await d.observe(pick('backup'));
    const state=await preview(ids[i],'word-file-versions');
    assert.equal(state.source.path,files[i]);assert.equal(state.dirty,i===1);
    assert.equal(state.backup.version,original);assert.equal(state.disk.file.version,disk()[i]);
    const list=await evaluate('document.querySelector('+q(versions)+').innerText');
    for(const value of [files[i],original,disk()[i],'文件时间'])assert.ok(list.includes(value),list);
    log('versions',{i,state,list});await shot(key+'-versions-'+i);
    for(const kind of i===1?['disk','backup']:['backup']){
      await click(pick(kind));await click(btn(versions,'预览所选版本'));
      await d.observe(compare+' .word-compare-row');
      const rows=await evaluate('Array.from(document.querySelectorAll(".word-compare-row"),r=>Array.from(r.children,c=>c.textContent))');
      const current=initial.text+mark[i]+(i===1?draft:'');
      const previous=initial.text+(kind==='disk'?mark[i]:'');
      log('compared',{i,kind,current,previous,rows:rows.filter(([left])=>left.includes(mark[i]))});
      assert.deepEqual(rows.find(([left])=>left.includes(mark[i])),[current,previous]);
      await shot(key+'-'+kind+'-'+i);await click(btn(compare,'关闭比对'));
    }
    await click(btn(versions,'恢复备份副本'));await waitForFolder(join(project,folders[i]));
    await shot(key+'-cancel-'+i);await click(btn(d.picker,'取消'));
    await d.observe(versions);await click(btn(versions,'关闭'));
    assert.deepEqual(await preview(ids[i],'word-file-versions'),state);
  };
  const recover=async hashes=>{
    const folder=join(project,folders[0]),restored=name.replace('.docx','-restored.docx');
    const path=join(folder,restored),occupied='existing-'+name,target=join(folder,occupied);
    const picker=d.picker,input=picker+' .path-picker-details input',save=picker+' .path-picker-accept:enabled';
    const assertDraft=async()=>{
      const state=await preview(ids[1],'word-file-versions');
      assert.ok(state.dirty);assert.equal((await preview(ids[1])).word.blocks[1].text,initial.text+mark[1]+draft);
      assert.deepEqual(disk(),hashes);
    };
    await right(0);await click(btn(menu,'历史版本'));await click(btn(versions,'恢复备份副本'));
    await waitForFolder(folder);
    assert.equal(await evaluate('document.querySelector('+q(input)+').value'),restored);
    await click(save);
    await until(async()=>(await d.status()).path===path,'restored backup in a new tab');
    await d.observe(p);assert.equal(sha(readFileSync(path)),original);assert.equal((await d.word()).blocks[1].text,initial.text);
    await assertDraft();await shot(key+'-restored');
    copyFileSync(path,join(ctx.savedChecklistSamples,restored));
    copyFileSync(files[0],target);
    ids.push(await activeDocument());
    await right(2);await click(btn(menu,'另存为'));await waitForFolder(folder);
    await evaluate('document.querySelector('+q(input)+').select()');await d.typing(occupied);
    const confirmation='dialog.word-replace-file[open]';
    for(const answer of ['取消','替换']){
      await click(save);await d.observe(confirmation);
      assert.ok((await evaluate('document.querySelector('+q(confirmation)+').innerText')).includes(target));
      assert.equal(await evaluate('document.activeElement.ariaLabel'),'取消');await shot(key+'-'+answer);
      assert.equal(sha(readFileSync(target)),hashes[0]);await click(btn(confirmation,answer));
      await until(async()=>!await visible(confirmation),'replacement dismissed');await assertDraft();
      log('replacement',{answer,path,target,source:hashes,original});
    }
    await until(async()=>(await d.status()).path===target,'saved restored tab as a separate replacement');
    await d.observe(p);assert.equal((await d.word()).blocks[1].text,initial.text);
    assert.notEqual(sha(readFileSync(target)),hashes[0]);assert.equal(sha(readFileSync(path)),original);
    await right(2);await click(btn(menu,'关闭'));ids.pop();
    await click(tag(ids[1])+' button.title');await d.observe(p);await assertDraft();
    log('draft-preserved',{target:sha(readFileSync(target)),restored:sha(readFileSync(path)),draft:(await d.word()).blocks[1].text});
    await shot(key+'-draft');
  };
  const locationErrors=async()=>{
    const button=btn(menu,'打开文件位置');
    const error=async(type,index,message)=>{
      await right(index);await click(button);
      await until(()=>evaluate('document.getElementById("notice").textContent==='+q(message)),type+' feedback');
      log(type,{id:ids[index],message,active:await activeDocument()});
      assert.equal(await activeDocument(),ids.at(-1));
      await shot(key+'-'+type);
    };
    await click('[data-word-new-draft]');
    await until(async()=>!!await activeDocument() && await activeDocument()!==ids[1] &&
      await visible('.document-body .office-page'),'new draft');
    ids.push(await activeDocument());
    assert.ok(!(await d.status()).path);
    await error('unsaved',2,'请先保存这份文稿，再打开文件位置。');
    await click(tag(ids.pop())+' .tab-close');
    await until(async()=>await activeDocument()===ids[1],'return from unsaved draft');await d.observe(p);
    const away=files[0]+'.moved';
    renameSync(files[0],away);
    try {await error('missing',0,'文件已移走或无法读取。')}
    finally {renameSync(away,files[0])}
  };
  const location=async i=>{
    const button=btn(menu,'打开文件位置');
    const helper=process.env.MOKREW_DOCX_LOCATION_HELPER;
    assert.ok(helper&&process.platform==='darwin'&&process.env.MOKREW_DOCX_SCENARIO_ONLY==='1'&&
      process.env.MOKREW_DOCX_SCENARIO==='wordTabLocation'&&process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1',
      'Run wordTabLocation alone with a visible window and the compiled check-docx-location-macos.swift helper');
    await right(i);await shot(key+'-menu-'+i);
    const watcher=spawn(helper,[files[i],String(ctx.desktopPid)],{stdio:['pipe','pipe','inherit'],timeout:18000});
    const output=createInterface({input:watcher.stdout})[Symbol.asyncIterator]();
    const done=once(watcher,'close');
    try{
      assert.equal((await output.next()).value,'ready');
      await click(button);watcher.stdin.end('check\n');
      const result=(await output.next()).value;
      log('finder',{i,relative:relative(project,files[i]),result});
      assert.ok(result?.startsWith('selected '+folders[i]+' '),result);
      assert.equal((await done)[0],0);
      await until(()=>evaluate('document.hasFocus()'),'returned to isolated desktop');
      await idle();
    }finally{if(!watcher.stdin.writableEnded)watcher.stdin.end()}
  };
  const images=inspect==='z027'?(await import('./check-docx-export-images-desktop.mjs')).tabImages(ctx,
    {d,click,log,idle,selection,right,visible,marks:mark,ids,folders,files}):undefined;
  let initial;
  for(const i of [0,1]){
    ids[i]=await show(i);
    if(await visible('button.document-mode[aria-label="编辑"]'))await click('button.document-mode[aria-label="编辑"]');
    await d.observe('.document-ribbon:not([hidden])');
    if(inspect==='z030')await rename(i);
    const origin=(await d.word()).blocks[1];initial??=origin;
    assert.deepEqual(origin,initial);
    const n=origin.text.length,after=origin.text+mark[i];
    await d.clickGlyph(p,n);await d.select(p,p,n,n);await d.typing(mark[i]);await d.expect(p,after);
    await until(async()=>(await d.status()).dirty,'dirty');
    await d.roundtrip(w=>w.blocks[1].text===origin.text,w=>w.blocks[1].text===after);
    await d.observe(badge(i));log('edit',{i,after,undoRedo:true,titles:await titles()});
    if(i===0)await images?.activeFile();
  }
  assert.deepEqual(disk(),[original,original]);
  if(inspect==='z001'){
    const {verifyAccess}=await import('./check-docx-tab-access-desktop.mjs');
    await verifyAccess(ctx,{d,click,log,idle,selection,visible,ids,files,folders,paragraph:p,marks:mark});
  }else if(images)await images.tabs(p);
  else if(inspect){
    await right(0);await click(btn(menu,'保存'));
    await until(async()=>disk()[0]!==original&&!await visible(badge(0)),'background tab saved');
    if(inspect==='z029'){
      await ctx.saveDocument();await until(async()=>!await visible(badge(1)),'active tab saved');
      const edited=initial.text+mark[1],end=edited.length;
      await d.clickGlyph(p,end);await d.select(p,p,end,end);await d.typing(draft);
      await d.expect(p,edited+draft);await d.roundtrip(w=>w.blocks[1].text===edited,w=>w.blocks[1].text===edited+draft);
    }
    const hashes=disk();
    if(inspect==='z026')await locationErrors();
    for(const i of [1,0]){
      await d.clickGlyph(p,1);await d.select(p,p,0,4,true);
      const expected=await selection();
      assert.deepEqual(expected,{text:initial.text.slice(0,4),direction:'backward',owner:'word:para:E0000001'});
      if(inspect==='z026')await location(i);
      else if(inspect==='z030')await properties(i);else await history(i);
      await idle();
      log('returned',{i,selection:await selection(),active:await activeDocument(),disk:disk(),tabs:await titles()});
      assert.deepEqual(await selection(),expected);
      assert.deepEqual(disk(),hashes);assert.equal(await activeDocument(),ids[1]);await d.observe(badge(1));
      await shot(key+'-closed-'+i);
    }
    if(inspect==='z029')await recover(hashes);
    copyFileSync(files[0],join(ctx.savedChecklistSamples,key+'-saved.docx'));
    await right(0);await click(btn(menu,'关闭'));
    await until(async()=>!await visible(tag(ids[0])),'background tab closed');
    assert.equal(await activeDocument(),ids[1]);await d.observe(badge(1));
    await host.runtime.dispatch('document.discard',{id:ids[0]});
    const reopened=await show(0);assert.notEqual(reopened,ids[0]);
    assert.equal((await d.word()).blocks[1].text,initial.text+mark[0]);
    if(inspect==='z030')assert.equal((await metadata(reopened)).title,title(0));
    log('reopened',{id:reopened,metadata:await metadata(reopened),hashes});
    await shot(key+'-reopened');assert.equal(sha(readFileSync(src)),original);
    passed('UI-'+key.toUpperCase());return;
  }
  await right(0);await shot(key+'-target');
  await click(btn(menu,as?'另存为':'保存'));
  if(as){
    const input=d.picker+' .path-picker-details input';
    await waitForFolder(join(project,folders[0]));
    await d.observe(input);await idle();
    assert.equal(await evaluate('document.querySelector('+q(input)+').value'),name);
    log('save as',{folder:folders[0],name});
    await shot(key+'-picker');
    await click(btn(d.picker,'取消'));
    await until(async()=>!await visible(d.picker),'close save as');
    assert.deepEqual(tree(),clean);
    assert.deepEqual(disk(),[original,original]);
    await d.observe(badge(0));
  }else{
    await until(async()=>disk()[0]!==original&&!await visible(badge(0)),'saved target tab only');
    const bytes=readFileSync(files[0]),parts=unzipSync(bytes);
    const changed=Object.keys({...before,...parts}).filter(k=>!before[k]||!parts[k]||sha(before[k])!==sha(parts[k]));
    assert.deepEqual(changed,['word/document.xml']);
    const xml=strFromU8(parts['word/document.xml']);
    assert.equal(xml.split(mark[0]).length,2);assert.ok(!xml.includes(mark[1]));
    log('saved',{sha:sha(bytes),changed});
    if(ctx.savedChecklistSamples)copyFileSync(files[0],join(ctx.savedChecklistSamples,key+'-saved.docx'));
  }
  assert.equal(await activeDocument(),ids[1]);
  await d.observe(badge(1));
  assert.equal((await d.word()).blocks[1].text,initial.text+mark[1]);assert.equal(disk()[1],original);
  for(const [i,id] of ids.entries()){
    const info=await host.runtime.dispatch('document.status',{id});
    assert.equal(info.path,files[i]);assert.equal(info.dirty,as||i===1);
    log('check',{id,relative:relative(project,info.path),dirty:info.dirty,tabs:await titles(),disk:disk()});
  }
  await shot(key+'-after');
  if(!as){
    await right(0);await click(btn(menu,'关闭'));
    await until(async()=>!await visible(tag(ids[0])),'close saved background tab');
    assert.equal(await activeDocument(),ids[1]);
    const status=await host.runtime.dispatch('document.status',{id:ids[0]});
    assert.equal(status.dirty,false);
    await host.runtime.dispatch('document.discard',{id:ids[0],revision:status.revision});
    const reopened=await show(0);assert.notEqual(reopened,ids[0]);
    const saved=(await d.word()).blocks[1];
    assert.equal(saved.text,initial.text+mark[0]);
    assert.deepEqual(saved.paragraphFormat,initial.paragraphFormat);
    assert.equal(saved.runs[0].fontSize,initial.runs[0].fontSize);
    await d.expect(p,saved.text);await d.observe(badge(1));await shot(key+'-reopened');
    log('reopen',{id:reopened,text:saved.text,format:saved.paragraphFormat,tabs:await titles()});
  }
  assert.equal(sha(readFileSync(src)),original);
  if(inspect==='z001')passed('UI-Z001','UI-F001','UI-F003','UI-F004','UI-F021');
  else if(images)passed('UI-Z027','UI-Z028');else passed(as?'UI-Z022':'UI-Z021');
}
