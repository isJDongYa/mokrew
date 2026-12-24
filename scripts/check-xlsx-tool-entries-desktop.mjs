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
import {copyFileSync,mkdirSync,readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {sha} from './xlsx-function-roundtrip.mjs';

const file='xlsx-04-tables-validation-review.xlsx';
export const toolEntryFixtures=[file];
const grid='.worksheet-grid:not([hidden])',name='.worksheet-formula-editing > input:first-child';
const beauty='.sheet-beautify-pane',output='.sheet-book-output',split='.sheet-workbook-split',editor='.sheet-query-editor[open]';
const match='.sheet-match-tools[open]',formula='.sheet-formula-tool[open]';
const command=label=>'.document-ribbon button.office-action[aria-label='+JSON.stringify(label)+']';
const label=(scope,title)=>scope+' [aria-label='+JSON.stringify(title)+']';
const items=['数据查询','拆分表格','合并表格','表格美化','便捷公式'];
const splits=['工作表按内容拆分','工作簿按工作表拆分'];
const combine=['合并成一个工作表','按相同表名合并工作表','按相同列内容匹配两表数据','整合成一个工作簿','按相同表名整合工作簿'];
const helpers=['条件判断','条件统计','算式求值','合并内容','计算日期差','计算排名','查找录入'];
const stations=['North Pier','Outer Bay','Tide Beacon'];

export async function checkToolEntries({openOffice,activeDocument,host,ui,shot,until,evaluate,pressEnter,project,
  savedChecklistSamples,saveDocument,resize,mouseClick,passed}){
  const read=(s,property='value')=>evaluate(ui(s)+'?.'+property);
  const shown=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length && !'+ui(s)+'.closest("[inert]"))');
  const wait=s=>until(()=>shown(s),'visible '+s);
  const gone=s=>until(async()=>!await shown(s),'closed '+s);
  const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const tap=async s=>{
    await wait(s);
    await until(async()=>!await read(s,'disabled'),'enabled '+s);
    await evaluate(ui(s)+'.scrollIntoView({block:"nearest"})');
    // Geometry can change after a debounced formula preview or a popover resize.
    await evaluate('new Promise(done=>setTimeout(done,230))');
    await mouseClick(s);
    await evaluate('new Promise(done=>setTimeout(done,115))');
  };
  const input=async(s,text)=>{
    await wait(s);
    await evaluate(`(()=>{const field=${ui(s)};field.value=${JSON.stringify(text)};
      for(const type of ['input','change'])field.dispatchEvent(new Event(type,{bubbles:true}))})()`);
    await frames();
  };
  const tab=id=>tap('.document-ribbon [data-office-tab="'+id+'"]');
  const invoke=async title=>{
    if(!await shown(command(title))){
      const trigger='.office-group-trigger[aria-label="表格工具"]';
      if(await shown(trigger))await tap(trigger);
      else{
        await tap('button[aria-label="更多功能组"]');
        await tap(label('[role=menu]','表格工具'));
      }
      await tap(label('.office-group-popup',title));
    }else await tap(command(title));
  };
  const active=async cell=>{
    await pressEnter(name,cell);
    await wait(grid+' td[data-cell="'+cell+'"].worksheet-active-cell');
  };
  const status=async()=>{
    const {revision,cursor,dirty}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return {revision,cursor,dirty};
  };
  const source=join(project,file),trace={source:file,sha256:sha(readFileSync(source)),steps:[],menus:{}};
  const picture=async(id,surface)=>{
    await evaluate('new Promise(done=>setTimeout(done,275))');
    const bounds=surface&&await evaluate(`(()=>{const el=${ui(surface)};const rect=el.getBoundingClientRect();
      return {overflow:el.scrollWidth-el.clientWidth,width:rect.width,height:rect.height,
        inside:rect.left>=-1&&rect.right<=innerWidth+1&&rect.top>=-1&&rect.bottom<=innerHeight+1}})()`);
    await shot('tools-'+id);
    if(bounds)assert.ok(bounds.overflow<=1&&bounds.inside,JSON.stringify({id,bounds}));
    trace.steps.push({id,active:await read(name),bounds,...await status()});
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'tools.json'),JSON.stringify(trace,null,2)+'\n');
  };
  const menu=async(title,expected,leaf,proof)=>{
    await invoke(title);
    await wait(label('[role=menu]',leaf));
    const names=await evaluate('[...document.querySelectorAll(\'[role="menu"] [role^="menuitem"]\')].filter(b=>b.getClientRects().length).map(b=>b.ariaLabel)');
    assert.deepEqual(names,expected);
    assert.doesNotMatch(names.join(' '),/身份|开通|会员|VIP|云端|AI\s/u);
    if(proof){trace.menus[proof]=names;await picture(proof,'[role=menu]')}
    await tap(label('[role=menu]',leaf));
  };
  const byName=(scope,title)=>tap(label(scope,title));
  const close=async(scope,title='取消')=>{await byName(scope,title);await gone(scope)};
  const waitValue=(s,value)=>until(async()=>await read(s)===value,'value '+value+' in '+s);
  const waitRevision=async previous=>{
    const next=await until(async()=>{const value=await status();return value.revision>previous&&value},'new AST revision');
    await until(async()=>await read(grid,'dataset.documentRevision')===String(next.revision),'rendered revision '+next.revision);
    return next;
  };
  const verifyHelper=async (page,index)=>{
    const expected=[null,null,null,{'内容区域':'C5','输出位置':'D5'},
      {'开始日期':'C5','结束日期':'D5','输出位置':'E5'},{'排名区域':'C5','输出位置':'D5'}][index];
    if(expected){
      for(const [caption,value] of Object.entries(expected))await waitValue(label(formula,caption),value);
    }else if(index===6){
      await input(label(formula,'查找表区域'),'A3:B7');
      await input(label(formula,'录入表区域'),'D3:F7');
      await byName(formula,'下一步');
      await waitValue(label(formula,'录入字段'),'1');
      const mapped=await read(label(formula,'录入字段'),'selectedOptions[0].text');
      assert.equal(mapped,'E · Severity');
      await waitValue(label(formula,'查找字段'),'1');
    }
    if(expected||index===6){
      (trace.parameters??={})[page+'-'+helpers[index]]=expected??{source:'A3:B7',destination:'D3:F7',target:'E · Severity'};
    }
  };
  const picker='.path-picker[open]';
  const chooseDirectory=async folder=>{
    await byName(output,'选择目录');
    const address=picker+' .path-picker-toolbar input';
    await wait(address);
    await evaluate('(()=>{const box='+ui(address)+';box.value='+JSON.stringify(folder)+';box.form.requestSubmit()})()');
    await until(async()=>await read(address,'title')===folder&&await shown(picker+' .path-picker-list[aria-busy="false"]'),'load output directory');
    await tap(picker+' .path-picker-accept:not(:disabled)');await gone(picker);
    await waitValue(label(output,'保存文件夹'),folder);
  };
  const previewSplit=async proof=>{
    await menu('拆分表格',splits,splits[0],proof?'split-menu':undefined);
    await waitValue(label(split,'源范围'),'A3:F21');
    await input(label(split,'拆分的依据'),'2');
    await byName(split,'预览分拆');
    await wait(split+' output[data-split-groups="3"]');
    assert.deepEqual(await evaluate('[...document.querySelectorAll(".sheet-workbook-split li")].map(e=>e.dataset.splitSheet)'),stations);
    if(proof)await picture('split-preview',split);
  };
  try{
    await resize(1728,1080);
    await openOffice(file,grid);
    if(!await shown(name))await tap('.document-mode[aria-label="编辑"]');
    await active('C5');
    await tab('tools');
    const start=await status();
    const order=await evaluate('[...document.querySelectorAll(".document-ribbon .office-action")].map(b=>b.ariaLabel).filter(label=>'+JSON.stringify(items)+'.includes(label))');
    assert.deepEqual(order,items);
    trace.order=order;
    trace.geometry=await evaluate('('+((labels)=>labels.map(label=>{
      const button=document.querySelector('.document-ribbon button.office-action[aria-label='+JSON.stringify(label)+']');
      const glyph=button.querySelector('.icon').getBoundingClientRect();
      const caption=button.querySelector('.office-action-label').getBoundingClientRect();
      return {left:glyph.left,top:glyph.top,size:Math.min(glyph.width,glyph.height),captionBelow:glyph.bottom<=caption.top};
    }))+')('+JSON.stringify(items)+')');
    for(const [i,box] of trace.geometry.entries()){
      assert.ok(box.size>=18&&box.captionBelow,JSON.stringify({item:items[i],box}));
      if(i)assert.ok(box.left>trace.geometry[i-1].left&&Math.abs(box.top-trace.geometry[0].top)<=1,JSON.stringify(trace.geometry));
    }
    await picture('tools','.document-ribbon');
    await invoke('数据查询');
    await wait(editor);
    await picture('local-query',editor);
    await close(editor,'关闭');
    assert.deepEqual(await status(),start);
    assert.equal(await read(name),'C5');
    await invoke('表格美化');
    const range=label(beauty,'美化范围');
    await waitValue(range,'A3:F21');
    await wait(beauty+' .sheet-beautify-preview td');
    await picture('beauty',beauty);
    await byName(beauty,'橙色');
    await input(range,'B3:F13');
    await wait(beauty+' .sheet-beautify-preview td');
    await tab('layout');
    await tap(command('表格美化'));
    await waitValue(range,'B3:F13');
    await wait(label(beauty,'橙色')+'[aria-pressed=true]');
    assert.equal(await evaluate('document.querySelectorAll(".sheet-beautify-pane").length'),1);
    await picture('layout-draft',beauty);
    await tab('formulas');
    for(const index of [4,5,6,3]){
      await menu('便捷公式',helpers,helpers[index],index===4?'formula-menu':undefined);
      await wait(formula);
      await verifyHelper('formulas',index);
      await picture('formula-'+(index+1),formula);
      await close(formula);
    }
    await tab('tools');
    await invoke('表格美化');
    await waitValue(range,'B3:F13');
    await picture('tools-draft',beauty);
    await close(beauty);
    assert.equal(await read(name),'C5');
    assert.deepEqual(await status(),start);
    for(const [i,helper] of helpers.entries()){
      await menu('便捷公式',helpers,helper,i===0?'tools-formula-menu':undefined);
      await wait(formula);
      assert.equal(await read(formula,'ariaLabel'),helper);
      await verifyHelper('tools',i);
      await picture('helper-'+(i+1),formula);
      await close(formula);
    }
    assert.deepEqual(await status(),start);
    await invoke('表格美化');
    await wait(beauty+' .sheet-beautify-preview td');
    await byName(beauty,'橙色');
    await byName(beauty,'紧凑');
    await byName(beauty,'应用 · 深色表头');
    const styled=await waitRevision(start.revision);
    await until(async()=>/样式应用成功/u.test(await read(beauty+' output','textContent')),'applied cell styles');
    assert.equal(styled.cursor,start.cursor+1);
    await picture('applied',beauty);
    await close(beauty,'关闭');
    await tap('.office-quick-actions button[aria-label="撤销"]');
    const reverted=await waitRevision(styled.revision);
    assert.equal(reverted.cursor,start.cursor);
    await picture('undo');
    await active('C5');
    await previewSplit(true);
    await close(split,'关闭');
    const actions=[[splits[1],'split'],[combine[0],'append'],[combine[1],'same'],[combine[3],'combine'],[combine[4],'regroup']];
    for(const [leaf,operation] of actions){
      if(operation==='split')await menu('拆分表格',splits,leaf);
      else await menu('合并表格',combine,leaf,operation==='append'?'merge-menu':undefined);
      await waitValue(label(output,'处理方式'),operation);
      await byName(output,'预览结果');
      await wait(output+' .sheet-book-preview strong');
      await picture('mode-'+operation,output);
      await close(output);
    }
    await menu('合并表格',combine,combine[2]);
    await input(label(match,'区域 1'),'A3:B21');
    await input(label(match,'区域 2'),'A3:C21');
    await wait(match+' button.primary-button:not(:disabled)');
    await picture('mode-match',match);
    await close(match);
    assert.deepEqual(await status(),reverted);
    assert.equal(await read(name),'C5');
    assert.equal(sha(readFileSync(source)),trace.sha256);
    await previewSplit(false);
    await byName(split,'创建工作表');
    await gone(split);
    const changes=await waitRevision(reverted.revision);
    for(const title of stations)await wait('.worksheet-tab[aria-label="'+title+'"]');
    await picture('split-result');
    assert.equal(changes.cursor,reverted.cursor+1);
    await saveDocument();
    if(savedChecklistSamples)copyFileSync(source,join(savedChecklistSamples,'split.xlsx'));
    const saved=await waitRevision(changes.revision);
    await frames();
    await picture('split-saved');
    await tab('tools');
    await menu('合并表格',combine,combine[0]);
    await waitValue(label(output,'处理方式'),'append');
    await frames();
    for(const title of ['Review',...stations]){
      const check=label(output,title);
      await wait(check);
      const checked=stations.slice(0,2).includes(title);
      if((await read(check,'checked'))!==checked)await tap(check);
      await until(async()=>await read(check,'checked')===checked,'sheet selection '+title);
    }
    await frames();
    await input(label(output,'文件名'),'Joined');
    await waitValue(label(output,'文件名'),'Joined');
    await byName(output,'预览结果');
    await wait(output+' .sheet-book-preview strong');
    const details=await read(output+' .sheet-book-preview','textContent');
    assert.match(details,/North Pier.*B1:G9.*Outer Bay.*B10:G18/u);
    await picture('merge-preview',output);
    const directory=join(project,'ToolOutput');mkdirSync(directory);
    await chooseDirectory(directory);
    await byName(output,'导出副本');
    await until(async()=>/已导出/u.test(await read(output+' [role=status]','textContent')),'merged workbook written',25000);
    assert.deepEqual(readdirSync(directory),['Joined.xlsx']);
    if(savedChecklistSamples)copyFileSync(join(directory,'Joined.xlsx'),join(savedChecklistSamples,'joined.xlsx'));
    await picture('merge-result',output);
    await close(output);
    assert.deepEqual(await status(),saved);
    passed('U-J01','U-J04','U-J05','X01');
  }catch(error){
    console.error('Active status',await status().catch(()=>null),await read(name));
    console.error('Panel',await evaluate('[...document.querySelectorAll("dialog[open],.menu[role=dialog],.sheet-beautify-pane")].map(el=>[el.ariaLabel,el.innerText.slice(-300)])'));
    await shot('tools-failure');
    throw error;
  }
}
