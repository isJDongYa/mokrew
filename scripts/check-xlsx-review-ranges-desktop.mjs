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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

const filename='xlsx-29-pressure-register-filters.xlsx',sheet='Pressure register';
const manager='.sheet-allowed-ranges',list=manager+'[data-step=list]';
const form=manager+' .allowed-editor',protection='.sheet-protection[data-kind=sheet]';
const ribbon='.document-ribbon:not([hidden]) ',picker='.worksheet-filter-picker';
const nav='.worksheet-formula > input:first-child',formula='.worksheet-formula-input';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const by=(root,label)=>root+' [aria-label='+JSON.stringify(label)+']';
const tool=label=>ribbon+'button.office-action[aria-label='+JSON.stringify(label)+']';
export const reviewRangesFixtures=[filename];

export async function checkReviewRanges({host,activeDocument,openOffice,reopenSavedOffice,saveDocument,gridValue,
  shot,mouseClick,pressEnter,valueOf,ui,until,evaluate,resize,call,project,savedChecklistSamples}){
  const bytes=()=>readFileSync(join(project,filename));
  const trace={input:sha(bytes()),screens:[],saves:{},buttons:{}};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'ranges.json'),JSON.stringify(trace,null,2)+'\n')};
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const rev=async()=>(await status()).revision;
  const read=(s,p='value')=>evaluate(ui(s)+'?.'+p);
  const visible=s=>evaluate('!!'+ui(s)+'?.getClientRects().length');
  const wait=s=>until(()=>visible(s),'show '+s);
  const gone=s=>until(async()=>!await visible(s),'dismiss '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const command=name=>tap(tool(name)+':not(:disabled)');
  const click=(root,name)=>tap(by(root,name)+':not(:disabled)');
  const tab=name=>tap('[role=tab][aria-label='+JSON.stringify(name)+']');
  const edit=async()=>{if(!await visible('.worksheet-formula-editing'))await tap('.document-mode[aria-label="编辑"]')};
  const locate=async ref=>{
    await pressEnter(nav,ref);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==='+JSON.stringify(ref)),'active '+ref);
  };
  const pic=async name=>{
    await frames();
    if(await visible(manager)){
      const [width,overflow,step]=await evaluate('(()=>{const p='+ui(manager)+';return [p.offsetWidth,p.scrollWidth-p.clientWidth,p.dataset.step]})()');
      assert.ok(width>=(step==='list'?395:278)&&overflow<=1,name+' width '+width+' overflow '+overflow);
    }
    await shot('ranges-'+name);trace.screens.push(name);archive();console.log('review ranges',name);
  };
  const save=async name=>{
    await saveDocument();
    const data=bytes(),{cursor,revision}=await status();
    trace.saves[name]={sha256:sha(data),cursor,revision};
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),data);
    archive();
  };
  const changed=async(action,why)=>{
    const before=await status();
    await action();
    const after=await until(async()=>{const now=await status();return now.revision!==before.revision&&now},why);
    assert.equal(after.cursor,before.cursor+1,why);
    await until(()=>evaluate(ui('.worksheet-grid:not([hidden])')+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'repaint '+why);
    await frames();
  };
  const open=async()=>{
    await tab('审阅');await command('允许编辑区域');await wait(list);
    assert.equal(await read(list,'getAttribute("aria-label")'),'允许用户编辑区域');
  };
  const find=title=>list+' [data-range-name='+JSON.stringify(title)+']';
  const field=name=>by(form,name);
  const fill=(name,value)=>valueOf(field(name),value);
  const accept=()=>tap(form+' button[type=submit]');
  const switchProtection=async(flags=[])=>{
    for(const name of ['sort','autoFilter']){
      const box=protection+' input[name='+name+']';
      if(await read(box,'checked')!==flags.includes(name)){
        await evaluate(ui(box)+'.scrollIntoView({block:"center",behavior:"instant"})');
        await tap(box);
      }
      assert.equal(await read(box,'checked'),flags.includes(name),name);
    }
    if(flags.length)await pic('settings-'+flags.join('-'));
    await changed(()=>tap(protection+' button[type=submit]'),'protect '+flags);
    await gone(protection);
  };
  const release=async()=>{
    await tab('审阅');await changed(()=>command('取消工作表保护'),'unprotect');
    await wait(tool('允许编辑区域')+':not(:disabled)');
  };
  const controls=async(name,locked,sort=false,filter=false)=>{
    await locate('B5');await tab('数据');
    const values={};
    for(const label of ['排序','排序选项','自动筛选','筛选选项','全部显示','重新应用']){
      const selector=ribbon+'button[aria-label='+JSON.stringify(label)+']';
      await wait(selector);
      values[label]=!await read(selector,'disabled');
      assert.equal(values[label],!locked||(label.startsWith('排序')&&sort),name+' '+label);
    }
    const header='td[data-cell="E4"] button[aria-label="筛选 E 列"]';
    await wait(header);
    values.header=!await read(header,'disabled');
    assert.equal(values.header,!locked||filter,name+' header');
    trace.buttons[name]=values;
    await pic(name);
  };
  const value=(cell,want)=>gridValue(sheet,cell,want);
  try{
    await resize(1780,975);await openOffice(filename,'.worksheet-grid');
    await value('B5','WU-023');await edit();await locate('B5');
    await controls('initial',false);
    const initial=await rev();
    await open();
    for(const label of ['新建','修改','删除'])assert.equal(await read(by(list,label),'disabled'),label!=='新建');
    await pic('empty');
    await click(list,'新建');await wait(form);
    assert.equal(await read(field('区域名称')),'区域1');
    assert.equal(await read(field('范围')),'$B$5');
    await fill('区域名称','ValveEdit');await pic('new');
    await click(form,'从工作表选择');await wait('.sheet-setup-picker input');
    await tap('td[data-cell="C10"]');
    await until(async()=>await read('.sheet-setup-picker input')==='=$C$10','C10 selected on sheet');
    await pic('picked');await click('.sheet-setup-picker','确定');
    await fill('范围','=$B$5:$B$9');await accept();await wait(find('ValveEdit'));await pic('added');
    if(process.env.MOKREW_REVIEW_OVERLAP==='1'){
      await click(list,'新建');await fill('区域名称','Overlap');await fill('范围','=$B$8:$B$11');
      await pic('overlap-input');await accept();await wait(find('Overlap'));await pic('overlap-added');
      const both=async()=>{
        assert.equal(await visible(manager+' [role=alert]'),false,'distinct overlapping exceptions are valid');
        for(const [title,ref] of [['ValveEdit','$B$5:$B$9'],['Overlap','$B$8:$B$11']])
          assert.ok((await read(find(title),'textContent')).includes(ref),title+' keeps its full reference');
      };
      await both();assert.equal(await rev(),initial,'overlap acceptance is staged');
      await changed(()=>click(list,'确定'),'commit overlapping ranges');await save('overlap');
      await reopenSavedOffice(filename,'.worksheet-grid');await value('B5','WU-023');await edit();await open();
      await wait(find('Overlap'));await both();await pic('overlap-reopen');
      await click(list,'保护工作表');await wait(protection);await switchProtection();
      for(const [ref,v] of [['B5','FIRST'],['B9','BOTH'],['B10','SECOND']]){
        await locate(ref);await until(async()=>await read(formula,'readOnly')===false,'editable '+ref);
        await pressEnter(formula,v);await value(ref,v);
      }
      await locate('B13');await until(()=>read(formula,'readOnly'),'B13 outside both exceptions');
      const before=await rev();await call('Input.insertText',{text:'OUT'});await value('B13','WU-131');
      assert.equal(await rev(),before);await pic('overlap-edits');await save('overlap-edits');
      return;
    }
    await click(list,'修改');await fill('范围','B5:B9,C10');await pic('modified');await accept();
    await until(()=>evaluate(ui(find('ValveEdit'))+'?.textContent.includes("$B$5:$B$9,$C$10")'),'absolute multiple ranges');
    await click(list,'新建');await fill('区域名称','valveedit');await fill('范围','H5');await accept();
    await wait(manager+' [role=alert]');await pic('duplicate');
    await fill('区域名称','Scratch');await fill('区域密码',crypto.randomUUID());
    const secret=await read(field('区域密码'));
    await accept();await wait(manager+'[data-step=confirm]');await pic('confirm');
    await fill('重新输入密码',secret);await accept();await wait(find('Scratch'));await pic('two');
    await click(list,'删除');await gone(find('Scratch'));await pic('deleted');
    assert.equal(await rev(),initial,'draft is not a document edit');
    await changed(()=>click(list,'确定'),'commit exceptions');
    await save('ranges');
    await open();await wait(find('ValveEdit'));
    await click(list,'删除');await gone(find('ValveEdit'));await click(list,'取消');await gone(manager);
    await open();await wait(find('ValveEdit'));await pic('reopen');
    await click(list,'保护工作表');await wait(protection);await pic('protect');
    await switchProtection();await save('locked');await controls('blocked',true);
    await tab('审阅');assert.equal(await read(tool('允许编辑区域'),'disabled'),true);
    await command('管理允许编辑区域');await wait(find('ValveEdit'));
    for(const label of ['新建','修改','删除'])assert.equal(await read(by(list,label),'disabled'),true);
    await pic('locked-list');await click(list,'取消');
    for(const [ref,v] of [['B5','WU-025'],['C10','Harbour']]){
      await locate(ref);await until(async()=>await read(formula,'readOnly')===false,'editable '+ref);
      await pressEnter(formula,v);await value(ref,v);
    }
    await locate('C5');await until(()=>read(formula,'readOnly'),'C5 locked');
    const before=await rev();await call('Input.insertText',{text:'9'});await value('C5','Seaward');
    assert.equal(await rev(),before);await pic('edited');await save('edited');
    await release();await command('保护工作表');await wait(protection);
    await switchProtection(['sort','autoFilter']);await save('grants');await controls('allowed',true,true,true);
    const lockedRevision=await rev();
    await tap(ribbon+'button[aria-label="排序选项"]');await pic('sort-options');
    await tap('[role=menuitem][aria-label="降序"]');
    await until(()=>evaluate(ui('#notice')+'?.innerText.includes("保护")'),'locked body denied');
    await value('B5','WU-025');assert.equal(await rev(),lockedRevision);await pic('sort-blocked');
    await tap('td[data-cell="E4"] button[aria-label="筛选 E 列"]');
    await wait(by(picker,'仅选 Mira'));await pic('header');
    await click(picker,'仅选 Mira');await pic('mira');
    await changed(()=>click(picker,'确定'),'filter by Inspector');
    await gone(picker);await pic('filtered');await save('filtered');
    for(const [name,flags] of [['filterSingle',['autoFilter']],['sortSingle',['sort']]]){
      await release();await command('保护工作表');await wait(protection);
      assert.equal(await read(protection+' input[name=autoFilter]','checked'),true,'remember AutoFilter');
      assert.equal(await read(protection+' input[name=sort]','checked'),name==='filterSingle','remember sorting');
      await switchProtection(flags);await save(name);await controls(name,true,flags.includes('sort'),flags.includes('autoFilter'));
    }
    await release();await controls('restored',false);await save('unprotected');
    await reopenSavedOffice(filename,'.worksheet-grid');await value('B5','WU-025');await edit();await open();
    await wait(find('ValveEdit'));await pic('verified');await click(list,'删除');
    await changed(()=>click(list,'确定'),'remove last exception');await save('empty');
    await reopenSavedOffice(filename,'.worksheet-grid');await edit();await open();
    assert.equal(await read(by(list,'删除'),'disabled'),true);await pic('empty-reopened');await click(list,'取消');
  }catch(error){
    await shot('ranges-failure').catch(()=>{});
    throw error;
  }
}
