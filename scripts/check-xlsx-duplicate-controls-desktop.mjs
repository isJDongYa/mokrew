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
import { selectNameBoxRange } from './xlsx-name-box-selection.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';

const file='xlsx-04-tables-validation-review.xlsx';
export const duplicateFixtures=[file];
const grid='.worksheet-grid:not([hidden])';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const name='.worksheet-formula-editing > input:first-child';
const ribbon='.document-ribbon:not([hidden]) ';
const label=s=>'[aria-label="'+s+'"]';
const tool=s=>ribbon+'button'+label(s);
const titles=['设置高亮重复项…','清除高亮重复项','统计重复次数…','拒绝录入重复项…','清除拒绝录入限制','删除重复项'];
const dialog='.sheet-duplicate-dialog ',menu='[role=menuitem]',source=dialog+'input'+label('源范围');
const submit=dialog+'button[type=submit]:not(:disabled)';
const warning='.sheet-validation-alert[data-severity=warning] ';
const view=tab=>ribbon+'[data-office-tab="'+tab+'"]';
const status=dialog+'.sheet-duplicate-feedback';
const key=i=>dialog+'[data-data-key-column="'+i+'"]';
const hash=b=>createHash('sha256').update(b).digest('hex');
export const checkDupRules=ctx=>exercise(ctx,'rules');
export const checkDupReport=ctx=>exercise(ctx,'stats');
export const checkDupRows=ctx=>exercise(ctx,'rows');
async function exercise({project,tree,activeDocument,host,ui,evaluate,until,openOffice,call,resize,gridValue,mouseClick,pressEnter,
  shot,saveDocument,savedChecklistSamples},part) {
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const bytes=()=>readFileSync(join(project,file));
  const report={original:hash(bytes()),part,actions:[],saved:[]};
  const persist=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'duplicates-'+part+'.json'),JSON.stringify(report,null,2)+'\n')};
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),s);
  const gone=s=>until(async()=>!await visible(s),'closed '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{
    await wait(s);
    await frames();
    await until(()=>evaluate(`(()=>{const el=`+ui(s)+`;if(!el)return false;
      const r=el.getBoundingClientRect();return el.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2))})()`),'reachable '+s);
    await mouseClick(s);
  };
  const read=(s,k='value')=>evaluate(ui(s)+'?.'+k);
  const enter=async()=>{
    const key={key:'Enter',code:'Enter',windowsVirtualKeyCode:13};
    await call('Input.dispatchKeyEvent',{type:'keyDown',...key,text:'\r'});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...key});
  };
  const change=async(title,fn,delta=1)=>{
    const before=await state();
    await fn();
    const after=await until(async()=>{const s=await state();return s.revision!==before.revision&&s},title);
    assert.equal(after.cursor-before.cursor,delta,title);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'grid '+title);
    await frames();
    report.actions.push({title,revision:after.revision,anchor:await read(name)});
    persist();console.log(part,title);
  };
  const save=async(tag,verify)=>{
    await saveDocument();
    const data=bytes(),doc=open(file,data,{preview:false});
    try{verify([...doc.ast().worksheets.values()],doc)}finally{doc.close()}
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,tag+'.xlsx'),data);
    report.saved.push({tag,sha256:hash(data)});persist();
  };
  const choose=address=>selectNameBoxRange({pressEnter,evaluate,ui,until},name,address);
  const pick=async(index,screen)=>{
    await tap(tool('重复项'));
    await wait(menu+label(titles[index]));
    assert.deepEqual(await evaluate('[...document.querySelectorAll("[role=menuitem]")].filter(x=>x.getClientRects().length).map(x=>x.ariaLabel)'),titles);
    if(screen)await shot(screen);
    await tap(menu+label(titles[index]));
    if([0,2,3,5].includes(index)){
      await wait(source);
      assert.ok(await evaluate('(()=>{const e='+ui(dialog.trim())+';return e.scrollWidth<=e.clientWidth+1})()'));
    }
  };
  const cancel=async()=>{await tap(dialog+'button'+label('取消'));await gone(dialog.trim())};
  const undo=()=>change('撤销',()=>tap('.office-quick-actions button[aria-label="撤销"]:not(:disabled)'),-1);
  const color=ref=>evaluate('getComputedStyle('+ui(cell(ref))+').backgroundColor');
  const write=async (address,value)=>{
    await tap(cell(address));
    await call('Input.insertText',{text:value});await enter();
  };
  const anchor='重复项统计';
  const tab=n=>'.worksheet-tab'+label(n);
  await resize(1728,1000);await openOffice(file,grid);
  if(!await visible(name))await tap('.document-mode[aria-label="编辑"]');
  await wait(name);await tap(view('data'));
  await wait(tool('重复项'));
  await choose('C5');
  const start=await state();
  if(part==='rows'){
    await pick(5,'du-menu');
    const summary=(n,m)=>until(async()=>String(await read(status,'textContent')).includes(n+' 条重复项，删除后将保留 '+m+' 条唯一项'),'count '+n+'/'+m);
    await summary(0,18);
    assert.equal(await read(source),'A3:F21');
    assert.deepEqual(await evaluate('[...document.querySelectorAll(".sheet-duplicate-keys [data-data-key-column]")].filter(c=>c.checked).map(c=>c.ariaLabel)'),
      ['Record','Station','Reading','Status','Severity','Remarks']);
    await shot('du-all');
    const title=dialog+'input'+label('数据包含标题'),all=dialog+'input'+label('全选');
    await tap(title);await summary(0,19);await shot('du-nohead');
    await tap(title);await summary(0,18);
    await tap(all);await wait(dialog+'button[type=submit]:disabled');
    await tap(key(2));await summary(15,3);await shot('du-one');
    await tap(key(4));await summary(15,3);await shot('du-two');
    await cancel();assert.equal((await state()).revision,start.revision);
    const finish=async tag=>{
      await shot('du-before-'+tag);
      assert.equal(await read(submit,'disabled'),false);
      await change('删除 '+tag,()=>tap(submit));await wait('.sheet-duplicate-result');
      assert.match(await read('.sheet-duplicate-result','textContent'),/15.*3/u);
      await shot('du-'+tag);
      await tap('.sheet-duplicate-result button'+label('确定'));
      await gridValue('Review','A6','RV-3');await gridValue('Review','A7','');
      await save('du-'+tag,([page])=>{
        assert.equal(page.tables[0].range,'A3:F6');
        assert.deepEqual(page.conditionalFormattingRules[0].ranges,['C4:C6']);
        assert.deepEqual(page.dataValidations[0].ranges,['D4:D6']);
        assert.equal(page.comments[0].reference,'F4');
      });
      await undo();await gridValue('Review','A21','RV-18');await shot('du-'+tag+'-undo');
    };
    await choose('C5');await pick(5);await summary(0,18);await tap(all);await tap(key(2));await tap(key(4));await summary(15,3);
    await finish('multi');
    await choose('C5');await tap(view('table'));await tap(tool('删除重复项'));
    await summary(0,18);await tap(all);await tap(key(2));await summary(15,3);await shot('du-table');
    await finish('single');return;
  }
  const exact=dialog+'input'+label('精确匹配15位以上的长数字');
  if(part==='stats'){
    const chart=dialog+'input'+label('将统计内容生成图表插入');
    await pick(2);assert.equal(await read(source),'=$C$5');assert.equal(await read(chart,'checked'),true);
    assert.equal(await read(exact,'checked'),false);await shot('du-count-single');
    await tap(submit);await until(async()=>!!await read(dialog+'.sheet-duplicate-notice','textContent'),'one cell warning');
    await cancel();assert.equal((await state()).revision,start.revision);
    await choose('B4:B10');await pick(2);await shot('du-count');
    await change('统计和饼图',()=>tap(submit));
    await wait(tab(anchor)+'[aria-selected=true]');
    const size=await evaluate('(() => { const cell='+ui(cell('A4'))+';return {width:cell.offsetWidth,overflow:cell.scrollWidth-cell.clientWidth} })()');
    assert.ok(size.width>90,'report width in worksheet CSS pixels');
    assert.equal(size.overflow,0,'the complete label fits the visible column');
    for(const [i,site] of ['North Pier','Outer Bay','Tide Beacon'].entries()){
      await gridValue(anchor,'A'+(i+2),site);await gridValue(anchor,'B'+(i+2),i===0?'3':'2');
    }
    const canvas=grid+' .worksheet-drawing[data-chart-preview=painted] canvas';
    await wait(canvas);await shot('du-count-chart');
    await save('du-chart',sheets=>{
      assert.equal(sheets[1].name,anchor);assert.equal(sheets[1].cells.length,8);
      assert.equal(sheets[1].layout.columns.get(1).width,14);
      assert.equal(sheets[0].cells.length,168);
    });
    await undo();await gone(tab(anchor));await gridValue('Review','C5','17.6');
    await tap(view('data'));
    const values=['12345678901234567','12345678901234568','12345678901234567'];
    for(const [i,id] of values.entries())await change('长数字 '+i,()=>write('J'+(4+i),"'"+id));
    await choose('J4:J6');await pick(0);await tap(exact);await shot('du-long');
    await change('长数字高亮',()=>tap(submit));
    assert.equal(await color('J4'),await color('J6'));assert.notEqual(await color('J4'),await color('J5'));
    await shot('du-long-matches');
    await save('du-long',([page])=>assert.ok(page.conditionalFormattingRules.some(rule=>rule.formulas?.[0]?.includes('SUMPRODUCT'))));
    await choose('J4:J6');await change('清除长数字高亮',()=>pick(1));
    await choose('J4:J6');await pick(2);
    await tap(chart);await tap(exact);await shot('du-text-only');
    await change('统计长数字',()=>tap(submit));
    await wait(tab(anchor)+'[aria-selected=true]');
    await gridValue(anchor,'A2',values[0]);await gridValue(anchor,'B2','2');await gridValue(anchor,'A3','');
    assert.ok(!await visible(canvas));
    await shot('du-count-long');
    await save('du-nochart',sheets=>assert.equal(sheets[1].cells.length,4));
    return;
  }
  await pick(0);assert.equal(await read(source),'=$C$5');await shot('du-hl-cell');
  await tap(dialog+'button'+label('从工作表选择'));
  const picker='.sheet-setup-picker ';
  await wait(picker+'input');await tap(cell('B4'));
  await until(async()=>await read(picker+'input')==='B4','reselect from grid');
  await tap(picker+'button'+label('确定'));await gone(picker+'input');
  assert.match(await read(source),/^=?\$?B\$?4$/u);await cancel();
  assert.equal((await state()).revision,start.revision);
  await choose('B4:B10');
  const points=Array.from({length:8},(_,i)=>'B'+(4+i));
  const colors=()=>Promise.all(points.map(color));
  const original=await colors();
  await pick(0,'du-inside');
  assert.equal(await read(source),'=$B$4:$B$10');await shot('du-hl');
  await change('高亮三次和两次',()=>tap(submit));
  const marked=await colors();
  assert.equal(new Set(marked.slice(0,7)).size,1);
  assert.notEqual(marked[0],original[0]);
  assert.equal(marked[7],original[7]);
  console.log('highlight',marked[0]);
  await shot('du-orange');
  await save('du-highlight',([page])=>assert.ok(page.conditionalFormattingRules.some(r=>r.type==='duplicateValues'&&r.ranges[0]==='B4:B10')));
  await choose('B4:B10');
  await change('清除高亮',()=>pick(1));
  assert.deepEqual(await colors(),original);await shot('du-restored');
  await choose('H4:H10');await pick(3,'du-outside');
  assert.equal(await read(source),'=$H$4:$H$10');await shot('du-restrict');
  await change('拒绝输入',()=>tap(submit));
  await change('首个值',()=>write('H4','77'));
  const before=await state();
  await write('H5','77');await wait(warning.trim());
  assert.match(await read(warning.trim(),'textContent'),/拒绝重复输入/u);
  assert.equal((await state()).revision,before.revision);
  await frames();
  assert.ok(await evaluate('(()=>{const a='+ui(warning.trim())+'.getBoundingClientRect(),c='+ui(cell('H5'))+
    '.getBoundingClientRect();return Math.abs(a.left-c.left)<10&&Math.abs(a.top-c.bottom)<10})()'),'warning by the input cell');
  await shot('du-warning');
  await tap(warning+'button'+label('重试'));await gone(warning.trim());
  await wait(grid+' .worksheet-cell-input');
  await change('更正',()=>pressEnter(grid+' .worksheet-cell-input','88'));
  await gridValue('Review','H5','88');
  await save('du-restrict',([page])=>assert.ok(page.dataValidations.some(r=>r.formula1==='COUNTIF($H$4:$H$10,H4)<2'&&r.errorStyle==='warning')));
  await write('H6','77');await wait(warning.trim());
  await until(()=>evaluate('document.activeElement==='+ui(warning+'button'+label('仍然输入'))),'focus the confirmation button');
  await shot('du-confirm');
  await change('再次按 Enter 确认',enter);
  await gridValue('Review','H6','77');
  await choose('H4:H10');await change('解除限制',()=>pick(4));
  await change('重复值不再提示',()=>write('H7','77'));await gridValue('Review','H7','77');
  await save('du-allowed',([page])=>assert.deepEqual(page.dataValidations.map(r=>r.ranges),[['D4:D21']]));
  await choose('D4:D7');
  const overlap=async()=>{
    await pick(3);await tap(submit);
    await until(async()=>String(await read(dialog+'.sheet-duplicate-notice','textContent')).includes('数据有效性'),'validation conflict');
  };
  const prior=await state();await overlap();await shot('du-overlap');await cancel();
  assert.equal((await state()).revision,prior.revision);
  await overlap();await change('替换部分规则',()=>tap(submit));
  await save('du-overlap',([page])=>assert.deepEqual(page.dataValidations.map(r=>r.ranges[0]).sort(),['D4:D7','D8:D21']));
  await choose('D4:D7');await change('仅解除重复限制',()=>pick(4));
  await save('du-left',([page])=>assert.deepEqual(page.dataValidations.map(r=>r.ranges[0]),['D8:D21']));
  await undo();await undo();await gridValue('Review','D4','Reviewed');
}
