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
import {createHash,randomBytes} from 'node:crypto';
import {readFileSync,existsSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {setupWordRibbon} from './check-docx-top-desktop.mjs';

export const files=['docx-01-operations-handbook.docx'];
const root='.word-file-menu',list=root+' .word-file-commands',sub=root+' .word-file-submenu:not([hidden])';
const item=(s,name)=>s+' button[role=menuitem][aria-label="'+name+'"]';
const button=(s,name)=>s+' button[aria-label="'+name+'"]';
const sha=p=>createHash('sha256').update(readFileSync(p)).digest('hex');
const details='.word-file-details[open]',versions='.word-file-versions[open]';
const encrypted='.word-protection-dialog[open]',unlock='.word-unlock-dialog[open]';
const history='备份与恢复',security='文档加密',password='密码加密';
const names={[history]:['本地备份','备份管理','本地历史版本'],[security]:[security,password,'属性…']};
async function ready(c){
  const d=await setupWordRibbon(c);
  const path=join(c.project,d.name),base=sha(path),initial=await d.word(),entries=[];
  const key=async(k,code)=>{await d.press(k,k,code);await d.idle()};
  const snap=async tag=>{
    const {revision,cursor,dirty}=await d.status();
    const row=await c.evaluate('('+function(){
      const selection=getSelection();
      return {selection:selection.toString(),direction:selection.direction,focus:document.activeElement.ariaLabel,
        owner:selection.focusNode?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph,
        modal:[...document.querySelectorAll('dialog[open]')].map(n=>n.ariaLabel),
        submenu:[...document.querySelectorAll('.word-file-submenu:not([hidden]) button')].map(n=>n.ariaLabel)};
    }+')()');
    entries.push({tag,...row,revision,cursor,dirty,file:sha(path)});
    console.log(tag,JSON.stringify(row),revision,cursor,dirty);
    await c.shot('files-'+tag);
    return row;
  };
  const range=async()=>{
    await d.clickGlyph(d.p,1);
    assert.equal(await d.select(d.p,d.p,0,4,true),'设备交接');
  };
  const active=async tag=>{
    const row=await snap(tag);
    assert.deepEqual([row.selection,row.direction,row.owner],['设备交接','backward','word:para:E0000004']);
    assert.deepEqual(row.modal,[]);
  };
  const branch=async(label,tag)=>{
    await d.click('.document-ribbon:not([hidden]) .office-file-menu');
    const selector=item(list,label);
    await d.observe(selector);
    await c.evaluate(c.ui(selector)+'.scrollIntoView({block:"nearest"})');
    await d.idle();
    await c.evaluate('Promise.all([...document.querySelectorAll(".popup-enter")].flatMap(e=>e.getAnimations()).map(a=>a.finished.catch(()=>{}))).then(()=>true)');
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await c.mousePoint(selector)});
    await d.observe(item(sub,names[label][0]));
    assert.equal(await d.read(selector,'getAttribute("aria-current")'),'true');
    const row=await snap(tag);
    assert.deepEqual(row.submenu,names[label]);
    assert.deepEqual(row.modal,[]);
  };
  const select=async name=>{await d.click(item(sub,name));await c.until(()=>c.evaluate('!document.querySelector(".word-file-menu")'),'file menu dismissed')};
  return {...d,initial,path,base,entries,key,snap,range,active,branch,invoke:select};
}

export async function checkDetails(c){
  const d=await ready(c);
  const before=await d.status();
  await d.range();await d.branch(security,'encryption');
  await d.key('ArrowLeft',37);
  await c.evaluate(c.ui(item(list,security))+'.focus()');
  await d.key('ArrowRight',39);
  for(const [i,name] of names[security].entries()){
    if(i)await d.key('ArrowDown',40);
    assert.equal(await c.evaluate('document.activeElement.ariaLabel'),name);
    assert.equal(await d.read('dialog[open]','ariaLabel'),undefined);
    assert.deepEqual(await d.word(),d.initial);assert.equal(sha(d.path),d.base);
  }
  await d.key('Escape',27);await d.observe(root);
  assert.equal(await d.read(root+' .word-file-submenu','hidden'),true);
  await d.exit(root);await d.active('encryption-escape');
  for(const [i,name] of names[security].entries()){
    await d.range();await d.branch(security,'security-'+i);
    await d.invoke(name);
    const panel=name===password?encrypted:details;
    await d.observe(panel);
    const text=await d.read(panel,'innerText');assert.ok(text.includes(d.name));
    if(panel===details){
      for(const label of ['常规','打开密码','未设置','限制编辑','未限制','保护状态'])assert.ok(text.includes(label),text);
      if(i===2)for(const label of ['摘要','标题','统计','创建时间'])assert.ok(text.includes(label),text);
    }
    await d.snap('details-'+i);
    if(panel===details)await d.click(button(details,'取消'));else await d.exit(panel);
    await d.idle();await d.active('return-'+i);
    assert.deepEqual(await d.word(),d.initial);assert.equal(sha(d.path),d.base);
    assert.equal((await d.status()).revision,before.revision);
  }
  d.record('file-details',d.name,d.entries);
  c.passed('UI-F053','UI-F054','UI-F056');
}

export const checkHistory=c=>historyView(c);
export const checkRecovery=c=>historyView(c,'recover');
export async function checkNativeHistory(c){
  const {runNativeMenu}=await import('./check-docx-menu-pages-desktop.mjs');
  const key=process.env.MOKREW_DOCX_SCENARIO;
  await runNativeMenu(c,key,press=>historyView(c,key,press));
}
async function historyView(c,route,press){
  const d=await ready(c);
  const source=join(c.mediaFixture,'__echoink_document_fixtures__','docx',d.name);
  const backup=d.base,entry=d.initial.blocks[4].text;
  const note='备份管理测试',writing='尚未保存的内容';
  const edit=async(prefix,prior)=>{
    await d.clickGlyph(d.p,0);await d.typing(prefix);
    const updated=w=>w.blocks[4].text===prefix+prior;
    await c.until(async()=>updated(await d.word()),'new text '+prefix);
    await d.roundtrip(w=>w.blocks[4].text===prior,updated);
  };
  await edit(note,entry);
  await c.saveDocument();const disk=sha(d.path);
  assert.notEqual(disk,backup);assert.equal(sha(source),backup);
  await c.reopenSavedOffice(d.name,d.p);
  await d.click('button.document-mode[aria-label="编辑"]');
  await d.observe('.document-ribbon:not([hidden])');
  assert.equal((await d.word()).blocks[4].text,note+entry);
  await edit(writing,note+entry);
  const before=await d.status(),word=await d.word();
  const preview=async()=>(await c.host.runtime.dispatch('document.preview',{id:await c.activeDocument(),view:'word-file-versions'})).content;
  const version=await preview();
  assert.equal(version.backup.version,backup);assert.equal(version.disk.file.version,disk);
  assert.ok(version.dirty&&!version.conflict&&version.backup.modifiedAt&&version.disk.file.modifiedAt);
  const untouched=async()=>{
    assert.deepEqual(await preview(),version);assert.deepEqual(await d.word(),word);
    assert.equal((await d.status()).cursor,before.cursor);
    assert.equal(sha(d.path),disk);assert.equal(sha(source),backup);
  };
  const compare='.word-compare-dialog[aria-label="本地版本预览"][open]';
  const summaries=[];
  const pick=kind=>versions+' [data-word-version="'+kind+'"]';
  const restore=button(versions,'恢复备份副本');
  const show=async(kind,step)=>{
    await d.click(pick(kind));
    assert.equal(await d.read(pick(kind),'ariaPressed'),'true');
    assert.equal(await d.read(restore,'hidden'),kind==='disk');
    const expected=kind==='backup'?entry:note+entry;
    const versionId=kind==='backup'?backup:disk;
    const stamp=await d.read(pick(kind),'innerText');
    assert.ok(stamp.includes(versionId.slice(0,12)));assert.ok(stamp.includes(' B'));
    await d.click(button(versions,'预览所选版本'));
    await d.observe(compare+' .word-compare-row');
    const columns=await c.evaluate('Array.from(document.querySelectorAll(".word-compare-row"),r=>Array.from(r.children,c=>c.textContent))');
    const target=columns.find(([left])=>left.includes(writing));
    assert.ok(target,JSON.stringify(columns).slice(0,290));
    assert.deepEqual(target,[writing+note+entry,expected]);
    assert.equal(await d.read(compare+' .word-compare-columns span:last-child','title'),versionId);
    summaries.push({step,kind,current:target[0],previous:target[1],stamp,versionId});
    await d.snap(step+'-'+kind);
    await d.exit(compare);await d.observe(versions);
    assert.equal(await d.read(pick(kind),'ariaPressed'),'true');
    await untouched();
  };
  const paths={
    nativeFileBackup:[[0,'文件']],nativeFileManage:[[1,'文件']],nativeToolBackup:[[0,'工具'],[0]],
    recover:[[0]],all:[[0],[1],[2]],
  };
  const observations=[];
  for(const [i,menu] of paths[route??'all']){
    const label=names[history][i],tag=menu?menu+'-'+i:i;
    await d.clickGlyph(d.p,1);await d.select(d.p,d.p,0,writing.length,true);
    if(menu)await press(menu,label+'…');
    else {
      await d.branch(history,'history-hover-'+tag);
      await untouched();await d.invoke(label);
    }
    await d.observe(pick('backup'));
    assert.equal(await d.read(versions,'ariaLabel'),label);
    const text=await d.read(versions,'innerText');
    for(const piece of ['编辑器有未保存的修改',d.name,backup,disk,'文件时间'])assert.ok(text.includes(piece),piece);
    observations.push({menu:menu??'文档文件菜单',label,text});
    await d.snap('history-list-'+tag);
    if(i===1||route==='recover')await show('disk','history-'+tag);
    await show('backup','history-'+tag);
    if(i===1){
      const picker='.path-picker[open]';
      await d.click(restore);await d.observe(picker);
      assert.equal(await d.read(picker+' .path-picker-details input','value'),d.name.replace('.docx','-restored.docx'));
      await d.snap('history-copy-cancel');await d.exit(picker);
      assert.ok(!existsSync(d.path.replace('.docx','-restored.docx')));
      await untouched();
    }
    if(route==='recover'){
      const originalId=await c.activeDocument();
      const occupied='existing-'+d.name,recovered='backup-'+d.name;
      const output=join(c.project,recovered),protectedFile=join(c.project,occupied);
      assert.ok(!existsSync(output)&&!existsSync(protectedFile));
      copyFileSync(d.path,protectedFile);
      await d.click(restore);await c.waitForFolder(c.project);
      const picker='.path-picker[open]',field=picker+' .path-picker-details input';
      const choose=async(name,error)=>{
        await c.evaluate(c.ui(field)+'.select()');await d.typing(name);
        assert.equal(await d.read(field,'value'),name);
        await d.click(picker+' .path-picker-accept:enabled');
        if(!error)return;
        await c.until(()=>c.evaluate(c.ui(picker+' .path-picker-error')+'.textContent.includes('+JSON.stringify(error)+')'),error);
        await d.snap(name===occupied?'occupied':'active-path');
        assert.equal(sha(protectedFile),disk);assert.equal(sha(d.path),disk);
        await untouched();
      };
      await choose(d.name,'请选择与当前文档不同的副本路径');
      await choose(occupied,'已有同名文件');
      await choose(recovered);
      await c.until(async()=>(await d.status()).path===output,'restored a separate copy');
      await d.observe(d.p);assert.equal(sha(output),backup);assert.equal((await d.word()).blocks[4].text,entry);
      copyFileSync(output,join(c.savedChecklistSamples,recovered));
      await d.snap('recovered');
      await d.click('.tab button.title[aria-label="'+d.name+'"]');
      await c.until(async()=>await c.activeDocument()===originalId,'restore original dirty tab');
      await d.observe(d.p);await d.idle();await untouched();assert.ok((await d.status()).dirty);
      assert.equal(sha(protectedFile),disk);await d.snap('draft-preserved');
      observations.push({recovered,output:sha(output),occupied:sha(protectedFile),draft:(await d.word()).blocks[4].text});
      continue;
    }
    await d.exit(versions);await d.idle();
    const after=await d.snap('history-close-'+tag);
    assert.equal(after.selection,writing);assert.equal(after.direction,'backward');
    assert.equal(after.focus,d.name);assert.deepEqual(after.modal,[]);
    await untouched();
  }
  d.record('file-history',d.name,{events:d.entries,comparisons:summaries,observations,version,baseline:backup,saved:disk});
  if(route==='nativeToolBackup')assert.equal(observations[0].text,observations[1].text);
  if(route)c.passed(...{nativeFileBackup:['UI-N019'],nativeFileManage:['UI-N020'],nativeToolBackup:['UI-N105'],recover:['UI-V067']}[route]);
  else c.passed('UI-F057','UI-F058','UI-F059','UI-F060');
}

export async function checkReviewPassword(c){
  let opened=0;
  return checkPassword({...c,passed:()=>c.passed('UI-T265')},async()=>{
    const tab='.document-ribbon:not([hidden]) [data-office-tab="review"]';
    const selected=()=>c.evaluate('document.querySelector('+JSON.stringify(tab)+')?.ariaSelected==="true"');
    if(!await selected())await c.mouseClick(tab);
    await c.until(selected,'review tab');
    await clickWordRibbon(c,'button[aria-label="文档加密"]');
    const control=button(details,password);
    await c.until(()=>c.evaluate('!!document.querySelector('+JSON.stringify(control)+')'),'local password copy');
    await c.shot('review-protection-'+(++opened));
    await c.mouseClick(control);
  });
}

export async function checkPassword(c,native){
  const d=await ready(c),target=d.name.replace(/\.docx$/, '-protected.docx'),path=join(c.project,target);
  const temp=randomBytes(16).toString('hex'),mismatch='Z'+temp;
  const set=label=>encrypted+' input[aria-label="'+label+'"]';
  const save=button(encrypted,'保存受保护副本'),picker='.path-picker[open]';
  const marker='副本内的测试内容',text=d.initial.blocks[4].text;
  const inserted=w=>w.blocks[4].text===marker+text;
  assert.ok(!existsSync(path));
  await d.clickGlyph(d.p,0);await d.typing(marker);await c.until(async()=>inserted(await d.word()),'test copy content');
  await d.roundtrip(w=>w.blocks[4].text===text,inserted);
  const before=await d.status();
  if(native){
    await native();await d.observe(encrypted);
    await c.valueOf(set('新打开密码'),temp);await d.exit(encrypted);
    assert.ok(!existsSync(path));assert.equal(sha(d.path),d.base);
    await d.snap('cancel-protection');
    await native();
  }else{
    await d.branch(security,'password-menu');await d.invoke(password);
  }
  await d.observe(encrypted);
  await c.valueOf(set('新打开密码'),temp);await c.valueOf(set('重复打开密码'),mismatch);await d.click(save);
  assert.ok((await d.read(encrypted+' [role=status]','innerText')).includes('两次密码'));
  assert.equal(await d.read(picker,'open'),undefined);assert.ok(!existsSync(path));
  assert.equal((await d.status()).cursor,before.cursor);assert.equal(sha(d.path),d.base);
  await d.snap('password-mismatch');
  await c.valueOf(set('重复打开密码'),temp);await d.click(save);
  await d.observe(picker);
  assert.equal(await d.read(picker+' .path-picker-details input','value'),target);
  await d.click(picker+' .path-picker-accept:enabled');
  await d.observe(unlock);
  const copy=sha(path);
  assert.equal(readFileSync(path).subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');
  assert.ok(!readFileSync(path).includes(Buffer.from(marker)));
  assert.equal(sha(d.path),d.base);await c.shot('files-password-prompt');
  await d.exit(unlock);
  assert.equal((await d.status()).id,before.id);
  assert.equal((await d.status()).revision,before.revision);
  assert.ok(inserted(await d.word()));assert.equal(sha(path),copy);
  await c.toggleMax(false);
  const file='.file-row[aria-label="'+target+'"]';
  await d.observe(file);await c.hit('open the password test copy from the tree',file);
  await d.observe(unlock);
  const unlockWith=async value=>{
    await c.valueOf(unlock+' input[aria-label="打开密码"]',value);
    await d.click(button(unlock,'解锁'));
  };
  await unlockWith(mismatch);
  await c.until(async()=>(await d.read(unlock+' [role=status]','innerText'))?.includes('密码不正确'),'incorrect test password message');
  await c.shot('files-password-incorrect');assert.equal(sha(path),copy);
  await unlockWith(temp);
  await d.observe('.tab[data-active=true] button[aria-label="'+target+'"]');
  await c.toggleMax(true);
  await d.observe(d.p);assert.ok(inserted(await d.word()));
  await c.shot('files-password-opened');
  if(await d.read('button.document-mode[aria-label="编辑"]','offsetWidth'))await d.click('button.document-mode[aria-label="编辑"]');
  await d.observe('.document-ribbon:not([hidden]) .office-file-menu');
  await d.branch(security,'protected-menu');await d.invoke(security);await d.observe(details);
  const info=await d.read(details,'innerText');
  assert.ok(info.includes(target)&&info.includes('已设置')&&info.includes('未限制'));
  await c.shot('files-password-state');await d.exit(details);
  assert.equal(sha(path),copy);assert.equal(sha(d.path),d.base);
  d.record('file-password',d.name,{original:d.base,target,copy,events:d.entries,steps:['mismatch','save-copy','cancel','file-tree','incorrect','open','inspect']});
  if(native)copyFileSync(path,join(c.savedChecklistSamples,target));
  c.passed(native?'UI-N028':'UI-F055');
}
