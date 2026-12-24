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
import { nativeWordCommands } from './docx-native-command.mjs';
import assert from 'node:assert/strict';
import {chmodSync,copyFileSync,existsSync,mkdirSync,readFileSync,statSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,strFromU8} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {useMacInput} from './check-pdf-ime-desktop.mjs';
import {monitorLocalWriting} from './check-docx-local-writing-desktop.mjs';

export const fixtures=['docx-01-operations-handbook.docx','docx-21-valve-handover-table-layout.docx'];
export async function checkMenus(c){
  const d=localDocxDriver(c),[name,other]=fixtures;
  const helper=process.env.MOKREW_DOCX_NATIVE_MENU_HELPER;
  assert.ok(helper&&process.platform==='darwin'&&process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1');
  const path=join(c.savedChecklistSamples,'menu-items.json');
  const menu=()=>existsSync(path)?JSON.parse(readFileSync(path,'utf8')):[];
  const rows=[];
  const find=(label,enabled=true)=>c.until(async()=>menu().find(item=>item.route.at(-1)===label&&item.enabled===enabled&&item.visible),
    'native menu '+label+' enabled='+enabled);
  const snapshot=()=>c.evaluate('({text:getSelection().toString(),direction:getSelection().direction})');
  const bytes=()=>readFileSync(join(c.project,name));
  const xml=()=>strFromU8(unzipSync(bytes())['word/document.xml']);
  const control=readFileSync(join(c.project,other));
  await monitorLocalWriting(c.evaluate);
  await d.scenario(name);
  const line=d.line('E0000000');
  await d.clickGlyph(line,1);
  const original=await d.text(line),before=await d.status(),prior=await d.word();
  const block=word=>word.blocks.find(x=>x.id==='word:para:E0000000');
  assert.equal(original,'北湾观测站运行手册');
  const title=value=>'北湾'+value+'运行手册';
  const styles=b=>(b.runs??[]).map(r=>[r.text,r.bold,r.fontSize,r.color,r.eastAsiaFont]);
  let updated,formatted,flags;
  const restored=await useMacInput(helper,c.desktopPid,async send=>{
    async function invoke(command,label,shortcut){
      const item=await find(label),id=rows.length+1;
      if(shortcut)assert.equal(item.accelerator,'Command+'+shortcut);
      rows.push({id,...item,command});
      d.record('native-dispatch',null,rows);
      await send(command);
    }
    await find('无法撤销',false);await find('无法重做',false);
    d.record('native-initial',null,menu());
    await d.select(line,line,2,5,true);
    const selection=await snapshot();
    assert.deepEqual(selection,{text:'观测站',direction:'backward'});
    await d.typing('值班台');await d.expect(line,title('值班台'));
    for(const method of ['menu','shortcut']){
      await invoke(method+'Undo','撤销','Z');
      await d.expect(line,original);await find('无法撤销',false);
      assert.equal((await d.status()).cursor,before.cursor);
      assert.deepEqual(styles(block(await d.word())),styles(block(prior)));
      assert.deepEqual(await snapshot(),selection);
      await invoke(method+'Redo','重做','Y');
      await d.expect(line,title('值班台'));await find('无法重做',false);
      assert.equal((await d.status()).cursor,before.cursor+1);
      await c.shot('native-'+method+'-redo');
    }
    await invoke('shortcutUndo','撤销','Z');await d.expect(line,original);await find('重做');
    await d.typing('巡检站');updated=title('巡检站');await d.expect(line,updated);
    await find('无法重做',false);
    await send('shortcutRedo');await d.expect(line,updated);assert.equal((await d.status()).cursor,before.cursor+1);
    const caret=await d.cursor();
    await invoke('shortcutSave','保存','S');
    await c.until(async()=>!(await d.status()).dirty,'keyboard saved');
    assert.deepEqual(await d.cursor(),caret);
    assert.ok(xml().includes('巡检站'));assert.ok(!xml().includes('值班台'));
    await d.select(line,line,2,5,true);
    const beforeFormat=await d.word();
    const firstStyle=block(beforeFormat).runs[0]?.bold;
    const cursor=(await d.status()).cursor;
    await invoke('menuBold','加粗');
    await c.until(async()=>(await d.status()).cursor===cursor+1,'toggle selected glyphs');
    formatted=block(await d.word());
    flags=formatted.runs.flatMap(r=>Array.from(r.text,()=>!!r.bold));
    assert.deepEqual(flags.slice(1,6),[!!firstStyle,!firstStyle,!firstStyle,!firstStyle,!!firstStyle]);
    await c.shot('native-menu-bold');
    await invoke('menuUndo','撤销');await c.until(async()=>(await d.status()).cursor===cursor,'native undo');
    await invoke('menuRedo','重做');await c.until(async()=>(await d.status()).cursor===cursor+1,'native redo');
    await find('无法重做',false);const range=await snapshot();
    await invoke('menuSave','保存','S');await c.until(async()=>!(await d.status()).dirty,'menu saved');
    assert.deepEqual(await snapshot(),range);
  });
  await c.reopenSavedOffice(name,line);
  await d.expect(line,updated);
  const saved=await d.word();
  assert.deepEqual(styles(block(saved)),styles(formatted));
  assert.deepEqual(saved.blocks.slice(1).map(styles),prior.blocks.slice(1).map(styles));
  assert.deepEqual(readFileSync(join(c.project,other)),control);
  await c.shot('native-menu-reopened');
  const requests=await c.evaluate('(()=>{const {actions,blocked,restore}=window.docxLocalWriting;restore();return {actions,blocked}})()');
  assert.deepEqual(requests.blocked,[]);
  d.record('native-execution',null,{name,rows,original,updated,flags,restored,requests});
  c.passed('UI-N016','UI-N030','UI-N031');
}

export async function checkLifecycle(c){
  const helper=process.env.MOKREW_DOCX_NATIVE_MENU_HELPER;
  assert.ok(helper&&process.platform==='darwin'&&process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1');
  const d=localDocxDriver(c),[name]=fixtures;
  const path=join(c.savedChecklistSamples,'menu-items.json'),rows=[];
  const menus=()=>existsSync(path)?JSON.parse(readFileSync(path,'utf8')):[];
  const active=()=>c.until(async()=>menus().some(m=>m.route.at(-1)==='撤销'&&m.enabled),'menu ready');
  const line=d.line('E0000000');
  const original=readFileSync(join(c.project,name));
  await monitorLocalWriting(c.evaluate);await d.scenario(name);
  await d.clickGlyph(line,2);await d.select(line,line,2,5,true);
  await d.typing('巡检站');const value='北湾巡检站运行手册';await d.expect(line,value);
  await d.select(line,line,2,5,true);
  await active();
  const snapshot=async()=>{
    const {id,revision,dirty,cursor}=await d.status();
    const selection=await c.evaluate('({text:getSelection().toString(),direction:getSelection().direction,paper:!!document.activeElement.closest(".document-body")})');
    return {id,revision,dirty,cursor,selection};
  };
  const before=await snapshot();assert.ok(before.dirty);
  assert.deepEqual(before.selection,{text:'巡检站',direction:'backward',paper:true});
  const initial=menus();
  d.record('lifecycle-menu',null,initial);
  const emit=(command,data)=>{rows.push({command,...data});d.record('lifecycle',null,rows)};
  const check=async command=>{
    await active();const after=await snapshot();emit(command,{before,after});assert.deepEqual(after,before);
    await d.expect(line,value);assert.deepEqual(readFileSync(join(c.project,name)),original);
  };
  const restored=await useMacInput(helper,c.desktopPid,async send=>{
    const esc=async()=>send('cancel');
    const close=async selector=>c.until(()=>c.evaluate('!document.querySelector('+JSON.stringify(selector)+')'),'dismiss '+selector);
    const preferences=[];
    for(const command of ['menuSettings','shortcutSettings']){
      await active();assert.equal(menus().find(m=>m.route.at(-1)==='设置…')?.accelerator,'Command+,');
      await send(command);
      const selector='.management-settings .settings-tabs';
      await d.observe(selector);await c.shot(command);
      const labels=await c.evaluate('Array.from(document.querySelectorAll(".settings-tabs button")).map(el=>el.textContent)');
      const general=await c.evaluate('(()=>{const options=document.querySelector(".management-settings .theme-options");return {themes:[...options.querySelectorAll("button")].map(b=>b.ariaLabel),current:options.querySelector("[aria-pressed=true]").ariaLabel,language:document.querySelector(".management-settings select").value}})()');
      assert.equal(general.themes.length,2);assert.ok(general.language&&general.current);
      assert.ok(labels.includes('常规'));preferences.push({labels,general});emit(command,{labels,general});
      await c.mouseClick('.management-settings .theme-options button[aria-pressed=false]');
      await d.observe('.management-settings [data-management-focus=preferences-save]:enabled');
      await esc();await close(selector);await check(command);
    }
    assert.deepEqual(preferences[0],preferences[1]);
    await send('menuHelp');const help='dialog.word-shortcuts[open]';await d.observe(help);
    const text=await d.text(help);assert.match(text,/⌘ Command/);assert.match(text,/⇧ Shift/);
    assert.match(text,/⌘S/);assert.match(text,/⌘Z/);emit('help',{text});
    await c.shot('keyboard-shortcuts');await esc();await close(help);await check('menuHelp');
    await send('menuSearch');const search='.office-command-search';await d.observe(search+' input');
    await d.typing('页码');const match=search+' button[aria-label*="页码"]';await d.observe(match);
    const query=await c.evaluate('Array.from(document.querySelectorAll(".office-command-search button")).map(el=>({path:el.innerText,enabled:!el.disabled}))');
    assert.ok(query.some(e=>e.path.includes('页码')&&e.path.includes('·')&&e.enabled));
    await d.press('ArrowDown','ArrowDown',40);
    const target=()=>c.evaluate('(()=>{const id=document.activeElement.getAttribute("aria-activedescendant"),option=id&&document.getElementById(id);return {id,label:option?.innerText,active:option?.hasAttribute("data-command-active")}})()');
    const focus=await target();assert.ok(focus.active);assert.equal(focus.label,query[0].path);
    await d.press('ArrowDown','ArrowDown',40);
    const next=await target();assert.ok(next.active);assert.equal(next.label,query[1].path);assert.notEqual(next.id,focus.id);
    emit('menuSearch',{query,focus,next});await c.shot('keyboard-search');await esc();await close(search);await check('menuSearch');
    for(const command of ['menuHide','shortcutHide']){
      await send(command);
      await c.until(()=>c.evaluate('document.hasFocus()'),'same test application focus restored');
      await check(command);
    }
    await send('menuQuit');
    const prompt='dialog[data-word-exit][open]';await d.observe(prompt);
    const question=await d.text(prompt);
    assert.ok(question.includes(name)&&question.includes('取消')&&question.includes('不保存'));
    await c.shot('cancel-exit');emit('quit',{question});
    await c.mouseClick(prompt+' button[aria-label="取消"]');await close(prompt);await check('menuQuit');
    await send('shortcutUndo');await d.expect(line,'北湾观测站运行手册');
    await send('shortcutRedo');await d.expect(line,value);
    await send('shortcutSave');await c.until(async()=>!(await d.status()).dirty,'saved after cancelled exit');
  });
  await c.reopenSavedOffice(name,line);await d.expect(line,value);await c.shot('lifecycle-reopened');
  const monitor=await c.evaluate('(()=>{const {actions,blocked,restore}=window.docxLocalWriting;restore();return {actions,blocked}})()');
  assert.deepEqual(monitor.blocked,[]);
  d.record('lifecycle-result',name,{rows,restored,monitor});
  c.passed('UI-N004','UI-N007','UI-N010','UI-N143','UI-N144');
}

export async function checkFiles(c){
  const helper=process.env.MOKREW_DOCX_NATIVE_MENU_HELPER;
  assert.ok(helper&&process.platform==='darwin'&&process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1');
  const d=localDocxDriver(c),[name]=fixtures,source=join(c.project,name);
  const bytes=readFileSync(source),dir=join(c.project,'待重试');
  mkdirSync(dir);
  const files=[join(dir,'甲.docx'),join(c.project,'乙.docx')],names=['甲.docx','乙.docx'];
  for(const file of files){copyFileSync(source,file);assert.notEqual(statSync(file).ino,statSync(source).ino)}
  const menu=join(c.savedChecklistSamples,'menu-items.json'),events=[];
  const log=(stage,extra={})=>{events.push({stage,...extra});d.record('native-files',null,events)};
  const invoke=async(send,command,title)=>{
    await c.until(async()=>existsSync(menu)&&JSON.parse(readFileSync(menu,'utf8')).some(m=>m.route[1]===title&&m.enabled),title+' native');
    log(command);await send(command);
  };
  const tabs=()=>c.evaluate('Array.from(document.querySelectorAll(".tab[data-document-id]"),t=>({id:t.dataset.documentId,name:t.querySelector("button.title").ariaLabel,dirty:!!t.querySelector(".tab-dirty:not([hidden])"),active:t.dataset.active==="true"}))');
  const disk=i=>strFromU8(unzipSync(readFileSync(files[i]))['word/document.xml']);
  const visible=selector=>c.evaluate('!!document.querySelector('+JSON.stringify(selector)+')?.offsetWidth');
  const line=d.line('E0000000'),id=[],original='北湾观测站运行手册',expected=[original,original];
  const open=async i=>{
    if(id[i]){
      assert.ok(!(await tabs()).some(t=>t.id===id[i]));
      const current=await c.host.runtime.dispatch('document.status',{id:id[i]});
      assert.equal(current.dirty,false);
      assert.ok(disk(i).includes(expected[i].slice(2,5)));
      // Release only the clean session after the menu close, as in reopenSavedOffice.
      await c.host.runtime.dispatch('document.discard',{id:id[i],revision:current.revision});
      log('release saved',{id:id[i],name:names[i],revision:current.revision});
    }
    const row='.file-row[data-path='+JSON.stringify(files[i])+']';
    if(await visible('[data-window=editor] .dock-nav-menu') && await c.evaluate('document.querySelectorAll(".dock").length===1'))
      await c.toggleMax(false);
    if(!await visible('.file-list'))await c.mouseClick('#activity [data-rail-view=files]');
    await c.evaluate('document.querySelector("[aria-label=文件工作区]").dispatchEvent(new Event("change",{bubbles:true}));true');
    if(i===0&&!await visible(row))await c.hit('show target folder','.file-row[aria-label="待重试"]');
    await c.hit('open '+names[i]+' from file tree',row);
    await c.until(async()=>await visible(line)&&(await d.status()).path===files[i],'target '+names[i]);
    const fresh=await c.activeDocument();if(id[i])assert.notEqual(fresh,id[i]);id[i]=fresh;
    if(await visible('button.document-mode[aria-label="编辑"]'))await c.mouseClick('button.document-mode[aria-label="编辑"]');
    await d.observe('.document-ribbon:not([hidden])');await d.expect(line,expected[i]);await d.clickGlyph(line,1);
    log('file-tree',{name:names[i],id:fresh,value:expected[i]});
  };
  const activate=async i=>{
    await c.mouseClick('.tab button.title[aria-label="'+names[i]+'"]');
    await c.until(async()=>(await d.status()).id===id[i],'active tab '+i);
    await d.expect(line,expected[i]);await d.clickGlyph(line,1);
  };
  const edit=async(i,tag)=>{
    const old=expected[i];expected[i]='北湾'+tag+'运行手册';
    await d.select(line,line,2,5,true);await d.typing(tag);await d.expect(line,expected[i]);
    await d.roundtrip(w=>w.blocks[0].text===old,w=>w.blocks[0].text===expected[i]);
    assert.equal((await d.status()).dirty,true);await d.select(line,line,2,5,true);
    log('edited',{i,old,tag,undoRedo:true});
  };
  const expectTabs=async (stage,indices,dirty)=>{
    const current=await c.until(async()=>{
      const list=await tabs();
      return list.length===indices.length&&indices.every((i,n)=>list[n].id===id[i]&&list[n].dirty===dirty.includes(i))?list:false;
    },stage);
    log(stage,{tabs:current});return current;
  };
  const modal='dialog.editor-close-dialog[open][data-word-close]';
  const reply=async(i,label)=>{
    await c.until(async()=>await visible(modal)&&(await d.text(modal+' li'))===names[i],'prompt '+i);
    log('prompt',{name:names[i],label,tabs:await tabs()});
    await c.mouseClick(modal+' button[aria-label="'+label+'"]');
    await c.until(async()=>!await visible(modal)||(await d.text(modal+' li'))!==names[i],'answer '+label);
  };
  await c.resize(1780,990);await open(0);await edit(0,'甲首稿');await open(1);await edit(1,'乙首稿');
  await expectTabs('initial',[0,1],[0,1]);
  const restored=await useMacInput(helper,c.desktopPid,async send=>{
    const saveAll=()=>invoke(send,'menuSaveAll','保存所有文档');
    const closeAll=()=>invoke(send,'menuCloseAll','关闭所有文档');
    await saveAll();await expectTabs('both saved',[0,1],[]);
    assert.ok(disk(0).includes('甲首稿')&&disk(1).includes('乙首稿'));
    await activate(0);await edit(0,'甲次稿');await activate(1);await edit(1,'乙次稿');
    const mode=statSync(dir).mode&0o777,fileMode=statSync(files[0]).mode&0o777;
    try{
      chmodSync(dir,0o555);chmodSync(files[0],0o444);
      assert.throws(()=>writeFileSync(join(dir,'probe'),'x',{flag:'wx'}),e=>e.code==='EACCES'||e.code==='EPERM');
      await saveAll();await expectTabs('first target read only',[0,1],[0]);
      assert.ok(disk(0).includes('甲首稿')&&!disk(0).includes('甲次稿')&&disk(1).includes('乙次稿'));
      await c.shot('native-save-all-retry');
    }finally{chmodSync(dir,mode);chmodSync(files[0],fileMode)}
    await saveAll();await expectTabs('retry saved',[0,1],[]);assert.ok(disk(0).includes('甲次稿'));
    // Invoke the same guard as the desktop close event without quitting the
    // test runner. At the moment permission is granted the edited bytes must
    // already be on disk, even for the active panel.
    await edit(1,'乙复核');
    const answer=async()=>{
      const guard='dialog[data-word-exit][open]';
      await d.observe(guard);
      assert.equal(await d.text(guard+' li'),names[1]);
      await c.mouseClick(guard+' button[aria-label="保存"]');
    };
    const [exit]=await Promise.all([c.evaluate('window.confirmMokrewWordExit()'),answer()]);
    assert.equal(exit,true);
    assert.ok(disk(1).includes('乙复核'));
    assert.equal((await d.status()).dirty,false);
    await expectTabs('exit after active save',[0,1],[]);
    await d.clickGlyph(line,1);
    await edit(1,'乙三稿');await invoke(send,'menuClose','关闭');await reply(1,'取消');
    await expectTabs('cancel close',[0,1],[1]);await d.expect(line,expected[1]);
    const state=await c.evaluate('({selection:getSelection().toString(),direction:getSelection().direction,paper:!!document.activeElement.closest(".document-body")})');
    log('cancel selection',state);assert.deepEqual(state,{selection:'乙三稿',direction:'backward',paper:true});
    await invoke(send,'shortcutClose','关闭');await reply(1,'保存');
    await expectTabs('close saved one',[0],[]);assert.ok(disk(1).includes('乙三稿'));
    await activate(0);await edit(0,'甲四稿');await open(1);await edit(1,'乙四稿');
    await closeAll();await reply(0,'取消');await expectTabs('cancel first',[0,1],[0,1]);
    await closeAll();await reply(0,'保存');await reply(1,'取消');await expectTabs('cancel second',[1],[1]);
    assert.ok(disk(0).includes('甲四稿')&&disk(1).includes('乙三稿'));
    await d.expect(line,expected[1]);await c.shot('native-close-all-partial');
    await closeAll();await reply(1,'保存');await expectTabs('all saved',[],[]);
    assert.ok(disk(1).includes('乙四稿'));
  });
  for(const i of [0,1]){
    await open(i);assert.equal((await d.status()).dirty,false);
    copyFileSync(files[i],join(c.savedChecklistSamples,names[i]));
    await c.shot('native-files-reopened-'+i);
  }
  assert.deepEqual(readFileSync(source),bytes);
  d.record('native-files-result',null,{restored,events,names,expected});
  c.passed('UI-N014','UI-N015','UI-N017');
}

export const createFixtures=[...fixtures,'docx-41-identity.dotx','docx-41-identity.dotm'];
export async function checkCreate(c){
  const helper=process.env.MOKREW_DOCX_NATIVE_MENU_HELPER;
  assert.ok(helper&&process.platform==='darwin'&&process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1');
  const [name,other,template,macro]=createFixtures;
  const d=localDocxDriver(c),title=d.line('E0000000'),menu=join(c.savedChecklistSamples,'menu-items.json');
  const location=n=>join(c.project,n),bytes=n=>readFileSync(location(n));
  const fingerprint=n=>{
    const {ino,size,mtimeMs,ctimeMs}=statSync(location(n));
    return {ino,size,mtimeMs,ctimeMs,sha256:createHash('sha256').update(bytes(n)).digest('hex')};
  };
  const sources=()=>createFixtures.map(fingerprint);
  const starting=sources(),events=[];
  const log=(stage,fields={})=>{events.push({stage,...fields});d.record('native-create',null,events)};
  const choice=label=>' button[aria-label='+JSON.stringify(label)+']';
  const click=async selector=>{await d.observe(selector);await c.mouseClick(selector)};
  const exists=selector=>c.evaluate('!!document.querySelector('+JSON.stringify(selector)+')?.offsetWidth');
  const range=()=>c.evaluate('({text:getSelection().toString(),direction:getSelection().direction,page:getSelection().focusNode?.parentElement?.closest("[data-document-page]")?.dataset.documentPage})');
  const tabs=()=>c.evaluate('Array.from(document.querySelectorAll(".tab[data-document-id]"),t=>({id:t.dataset.documentId,name:t.querySelector("button.title").ariaLabel,dirty:!!t.querySelector(".tab-dirty:not([hidden])")}))');
  const ribbon='.document-ribbon:not([hidden])',newLabel='本机上的模板…';
  const hasTemplateCommand=()=>existsSync(menu)&&JSON.parse(readFileSync(menu,'utf8')).some(m=>
    m.route.length===2&&m.route[0]==='文件'&&m.route[1]===newLabel&&m.enabled&&m.visible);
  const ready=()=>c.until(async()=>hasTemplateCommand()&&await c.evaluate(
    'document.hasFocus()&&!document.querySelector("dialog[open]")'),'document file commands available');
  const skipped='非模板.dotx';copyFileSync(location(macro),location(skipped));
  const originals=unzipSync(bytes(template));
  await c.resize(1700,970);await d.scenario(name);
  const owner=await c.activeDocument(),initial=await d.text(title);
  await d.clickGlyph(title,2);await d.select(title,title,2,5,true);await d.typing('换班站');
  const value='北湾换班站运行手册';await d.expect(title,value);
  await d.roundtrip(w=>w.blocks[0].text===initial,w=>w.blocks[0].text===value);
  await d.select(title,title,2,5,true);
  const selection=await range(),primary=await d.status();
  assert.ok(selection.page&&primary.dirty);
  const ownsMenu=()=>JSON.parse(readFileSync(menu,'utf8')).some(m=>
    m.route[0]==='窗口'&&m.checked&&m.enabled&&m.route.at(-1).endsWith(' '+name));
  const actions=await nativeWordCommands(c);
  const origin=async stage=>{
    await d.observe(title);await d.expect(title,value);await ready();
    await c.until(ownsMenu,'the native menu belongs to the original document');
    await c.evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
    const active=await d.status(),current=await range();
    log(stage,{id:active.id,revision:active.revision,dirty:active.dirty,selection:current,tabs:await tabs()});
    assert.equal(active.id,owner);assert.equal(active.revision,primary.revision);
    assert.equal(active.dirty,true);assert.deepEqual(current,selection);
  };
  const switchBack=async stage=>{
    await click('.tab[data-document-id='+JSON.stringify(owner)+'] button.title[aria-label='+JSON.stringify(name)+']');
    await c.until(async()=>await c.activeDocument()===owner,'origin document');await origin(stage);
  };
  const saveAs=async(send,target)=>{
    await ready();const status=await d.status();
    await send('menuSaveAs');
    const field=d.picker+' .path-picker-details input';
    await d.observe(field);await c.waitForFolder(c.project);
    const input=await c.evaluate('document.querySelector('+JSON.stringify(field)+').value');
    assert.equal(input,status.name);assert.ok(input.endsWith('.docx'));
    await c.evaluate('document.querySelector('+JSON.stringify(field)+').select()');
    await d.typing(target);await click(d.picker+' .path-picker-accept:enabled');
    await c.until(async()=>!await exists(d.picker)&&(await d.status()).path===location(target),'saved '+target);
    assert.equal(await c.activeDocument(),status.id);
    assert.equal((await d.status()).dirty,false);
    const label=target+' · mokrew';
    await c.until(async()=>await c.evaluate('document.title')===label,'updated title after renaming '+target);
    const fileActions=['关闭','关闭所有文档','保存所有文档'];
    const actions=await c.until(async()=>{
      const rows=JSON.parse(readFileSync(menu,'utf8')).filter(m=>m.route[0]==='文件'&&m.visible&&m.enabled);
      return fileActions.every(action=>rows.some(m=>m.route[1]===action))&&rows.map(m=>m.route[1]);
    },'file commands remain bound to '+target);
    const current=(await tabs()).filter(item=>item.id===status.id);
    assert.deepEqual(current,[{id:status.id,name:target,dirty:false}]);
    const persisted=await c.until(async()=>{
      const lists=(await c.host.runtime.dispatch('workbench.list')).filter(item=>item.kind==='editors');
      return lists.flatMap(item=>item.value.files).find(tab=>tab.resource===status.id&&tab.name===target&&tab.path===location(target));
    },'the persisted tab owns the new path');
    log('save as',{id:status.id,from:input,target,hash:fingerprint(target).sha256,label,actions,persisted});
  };
  const built=[];
  const result=await useMacInput(helper,c.desktopPid,async send=>{
    await origin('initial');
    for(const action of ['menuNew','shortcutNew']){
      await send(action);await c.until(async()=>await c.activeDocument()!==owner&&await exists(ribbon),'new blank');
      const info=await d.status();assert.equal(info.path,undefined);
      const first=(await d.word()).blocks[0];assert.equal(first.text,'');
      log(action,{id:info.id,name:info.name,blank:first.text});
      if(action==='menuNew'){
        const marker='空白稿另存见证',target='空白新稿.docx';
        await c.until(()=>c.evaluate('document.activeElement?.classList.contains("document-body")'),'new draft input focus');
        await d.typing(marker);await d.expect('.document-body .office-page p[data-paragraph]',marker);
        assert.ok((await d.status()).dirty);
        await saveAs(send,target);
        const text=strFromU8(unzipSync(bytes(target))['word/document.xml']);
        assert.ok(text.includes(marker));assert.equal((await d.word()).blocks[0].text,marker);
        await c.shot('native-blank-renamed');
        await send('menuClose');
        await c.until(async()=>!(await tabs()).some(tab=>tab.id===info.id),'close the renamed blank draft');
        assert.equal(await c.activeDocument(),owner);
        d.record('native-new-draft',target,{id:info.id,marker,target,closed:true});
      }
      await switchBack(action+' returned');
    }
    await send('menuOpen');const open='.word-open-document[open]';
    try { await click(open+choice('取消')); }
    catch (error) {
      log('open failed',await c.evaluate('({dialogs:[...document.querySelectorAll("dialog[open]")].map(d=>d.className),notice:document.querySelector("#notice")?.textContent,focus:document.activeElement?.className})'));
      throw error;
    }
    await origin('open cancelled');
    await send('shortcutOpen');await click(open+choice('浏览'));await d.pick(other);
    await c.until(async()=>(await d.status()).path===location(other),'second document open');
    await d.observe(title);const first=await d.text(title);
    assert.ok(first.includes('Valve handover'));
    const top=await c.evaluate('document.querySelector(".document-body").scrollTop');
    assert.ok(top<40);log('opened second',{id:await c.activeDocument(),first,top});
    await switchBack('opened returned');
    for(const route of ['menu','file']){
      const choose=async()=>{
        await ready();
        if(route==='menu'){
          await actions.ready(newLabel,()=>hasTemplateCommand()&&ownsMenu());
          log('template command',{receipts:await actions.press(send,'menuTemplate')});
        }
        else{
          await click(ribbon+' .office-file-menu');
          await click('.word-file-commands'+choice('新建…')+' + .word-file-expand');
          await click('.word-file-submenu'+choice(newLabel));
        }
        try {
          await c.waitForFolder(c.project);
          // The desktop owns a different menu while a modal is active. Observe
          // that transition so ready() cannot match the preceding snapshot.
          await c.until(()=>!hasTemplateCommand(),'template picker suspends document commands');
        } catch (error) {
          log('template picker failed',{route,enabled:hasTemplateCommand(),state:await c.evaluate(
            '({focused:document.hasFocus(),focus:document.activeElement?.className,dialogs:[...document.querySelectorAll("dialog[open]")].map(d=>d.className),notice:document.querySelector("#notice")?.textContent})')});
          throw error;
        }
        const row=f=>d.picker+' .path-picker-row[data-path='+JSON.stringify(location(f))+']';
        await d.observe(row(template));assert.ok(!await exists(row(macro))&&!await exists(row(name)));
        return row;
      };
      const count=await tabs();await choose();await click(d.picker+choice('取消'));
      await origin(route+' cancelled');assert.deepEqual(await tabs(),count);
      if(route==='menu'){
        const row=await choose();await click(row(skipped));await click(d.picker+' .path-picker-accept:enabled');
        const error=d.picker+' .path-picker-error:not([hidden])';
        await d.observe(error);log('invalid template',{message:await d.text(error)});await click(d.picker+choice('取消'));
        assert.deepEqual(await tabs(),count);await origin('invalid cancelled');
      }
      await choose();await d.pick(template);await d.observe(title);
      await c.until(async()=>await c.activeDocument()!==owner&&await exists(ribbon),'new template document');
      const status=await d.status();assert.equal(status.path,undefined);assert.notEqual(status.id,owner);
      const source=await d.word(),heading=source.blocks[0];
      assert.equal(heading.text,'Package Custody Register');assert.equal(heading.styleId,'Title');
      const target='模板新稿-'+route+'.docx';
      await saveAs(send,target);
      const parts=unzipSync(bytes(target));assert.deepEqual(Object.keys(parts).sort(),Object.keys(originals).sort());
      const changed=Object.keys(parts).filter(k=>!Buffer.from(parts[k]).equals(Buffer.from(originals[k])));
      assert.deepEqual(changed,['[Content_Types].xml']);
      assert.match(strFromU8(parts['[Content_Types].xml']),/wordprocessingml\.document\.main\+xml/);
      log('template',{route,id:status.id,title:heading.text,style:heading.styleId,changed});built.push(target);
      await d.clickGlyph(title,3);await d.select(title,title,0,7,true);await d.typing('Dock');
      await d.expect(title,'Dock Custody Register');
      await d.roundtrip(w=>w.blocks[0].text===heading.text,w=>w.blocks[0].text==='Dock Custody Register');
      await send('shortcutSave');await c.until(async()=>!(await d.status()).dirty,'template saved');
      assert.deepEqual(sources(),starting);await c.shot('template-'+route);await switchBack(route+' created');
    }
    const target='文稿另存.docx';await saveAs(send,target);
    await d.clickGlyph(title,2);await d.select(title,title,2,5,true);await d.typing('巡检站');
    await d.expect(title,'北湾巡检站运行手册');await d.roundtrip(w=>w.blocks[0].text===value,w=>w.blocks[0].text==='北湾巡检站运行手册');
    await send('shortcutSave');await c.until(async()=>!(await d.status()).dirty,'save as target saved');
    assert.deepEqual(sources(),starting);built.push(target);
  });
  for(const file of [...built].reverse()){
    await click('.tab button.title[aria-label='+JSON.stringify(file)+']');
    await c.until(async()=>(await d.status()).path===location(file),'reopen '+file);
    await c.reopenSavedOffice(file,title);
    const first=(await d.word()).blocks[0];
    assert.equal(first.text,file===built[2]?'北湾巡检站运行手册':'Dock Custody Register');
    if(file!==built[2])assert.equal(first.styleId,'Title');
    d.record('native-reopen-'+file.slice(0,-5),file,{file,first:first.text,hash:fingerprint(file).sha256});
  }
  assert.deepEqual(sources(),starting);
  d.record('native-create-result',null,{result,events,starting,ending:sources(),built});
  c.passed('UI-N011','UI-N012','UI-N013','UI-N018','UI-F016');
}
