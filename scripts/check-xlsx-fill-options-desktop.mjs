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
import {join} from 'node:path';
import {fillFixture} from './xlsx-fill-fixture.mjs';
import {read,open,sha} from './xlsx-function-roundtrip.mjs';

const file='fill-options.xlsx';
export const fillControlsFixtures=[{name:file,create:path=>writeFileSync(path,fillFixture())}];
export const checkFillDirections=context=>exercise(context,'directions');
export const checkFillDialog=context=>exercise(context,'series');
export const checkAcrossSheets=context=>exercise(context,'group');
const grid='.worksheet-grid:not([hidden])', ribbon='.document-ribbon:not([hidden]) ';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const title=s=>'[aria-label="'+s+'"]';
const tab=s=>'.worksheet-tab'+title(s);
const address='.worksheet-formula-editing > input:first-child';
const menu=s=>'[role=menuitem]'+title(s);
const dialog='.sheet-series-dialog ', choice=s=>dialog+'input'+title(s);
const submit=dialog+'button[type=submit]:not(:disabled)';
const captions=['向下填充','向右填充','向上填充','向左填充','录入123序列…','计算并录入排名',
  '填充空白单元格…','批量插入文本到单元格','录入当前日期','至同组工作表…','序列…','智能填充'];

async function exercise({activeDocument,host,call,ui,evaluate,until,resize,openOffice,mouseClick,mousePoint,pressEnter,
    shot,saveDocument,project,savedChecklistSamples},part){
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const get=(s,property='value')=>evaluate(ui(s)+'?.'+property);
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),'show '+s);
  const closed=s=>until(async()=>!await visible(s),'close '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const shots=(s)=>shot('fill-'+s);
  const log={part,original:sha(readFileSync(join(project,file))),actions:[],saves:[]};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'fill-'+part+'.json'),JSON.stringify(log,null,2)+'\n')};
  const highlight=ref=>evaluate('getComputedStyle('+ui(cell(ref))+').backgroundColor');
  const value=(ref,want)=>until(async()=>String(await get(cell(ref),'textContent')).trim()===String(want),ref+' displays '+want);
  const pick=async ref=>{
    await selectNameBoxRange({ pressEnter, evaluate, ui, until }, address, ref);
    await frames();
  };
  const mutate=async (action,fn,delta=1)=>{
    const before=await status();
    await fn();
    const after=await until(async()=>{const state=await status();return state.revision!==before.revision&&state},action);
    assert.equal(after.cursor,before.cursor+delta,action+' one transaction');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'grid '+action);
    await frames();
    log.actions.push({action,revision:after.revision,selection:await get(address)});
    console.log(action);archive();
  };
  const undo=()=>mutate('撤销',()=>tap('.office-quick-actions button'+title('撤销')+':not(:disabled)'),-1);
  const save=async(tag,check)=>{
    await saveDocument();
    const data=readFileSync(join(project,file)),s=open(file,data,{preview:false});
    try{check((ref,index=1)=>read(s,ref,'workbook:sheet:'+index),s)}finally{s.close()}
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,tag+'.xlsx'),data);
    log.saves.push({tag,sha256:sha(data)});archive();
  };
  const openMenu=async (grouped=false)=>{
    await tap(ribbon+'button'+title('填充'));
    await wait(menu(captions[0]));
    const items=await evaluate('[...document.querySelectorAll("[role=menuitem]")].filter(e=>e.getClientRects().length).map(e=>[e.ariaLabel,e.querySelector("kbd")?.textContent??"",e.disabled])');
    assert.deepEqual(items.map(row=>row[0]),captions);
    assert.deepEqual(items.map(row=>row[1]),['⌘D','⌘R','','','','','','','','','','⌘E']);
    assert.equal(items[9][2],!grouped);assert.equal(items[11][2],grouped);
  };
  const trigger=async index=>{
    await openMenu(index===9);await tap(menu(captions[index]));
    await wait(dialog.trim());
    assert.ok(await evaluate('(()=>{const p='+ui(dialog.trim())+';return p.scrollWidth<=p.clientWidth+1})()'));
  };
  const shortcut=async key=>{
    const keyCode=key.toUpperCase().charCodeAt(0);
    for(const type of ['rawKeyDown','keyUp'])await call('Input.dispatchKeyEvent',{
      type,key,windowsVirtualKeyCode:keyCode,code:'Key'+key.toUpperCase(),modifiers:process.platform==='darwin'?4:2,
    });
  };
  const cancel=async()=>{await tap(dialog+'button'+title('取消'));await closed(dialog.trim())};
  await resize(1728,1000);await openOffice(file,grid);
  if(!await visible(address))await tap('.document-mode[aria-label="编辑"]');
  await wait(address);await tap(ribbon+'[data-office-tab="data"]');await value('C2',32);
  const base=await status();
  if(part==='directions'){
    await pick('C5');await openMenu();await shots('menu');
    await mutate('向下取相邻单格',()=>tap(menu(captions[0])));
    await value('C5','');await shots('single');await undo();await value('C5',35);
    for(const [i,target,ref,expected,key] of [[0,'C2:D5','C3',33,'fd'],[2,'C2:D5','D4',68,'fu'],
      [1,'G2:J3','H2',102,'fr'],[3,'G2:J3','H2','#REF!','fl']]){
      await pick(target);const source=i===0?'C2':i===2?'C5':i===1?'G2':'J2';
      const color=await highlight(source);
      await openMenu();await mutate(captions[i],()=>tap(menu(captions[i])));
      await value(ref,expected);
      if(i===0||i===2)assert.equal(await highlight(ref),color);
      await until(()=>evaluate(ui(grid)+'.contains(document.activeElement)'),'focus restored to the grid');
      await shots(key);
      await save(key,get=>{
        assert.equal(get(ref).value,expected);
        assert.equal(get(ref).formula.text,i===0?'B3+$B$1+C$1':i===2?'C4*2':i===1?'C2+H$1':'#REF!+H$1');
      });
      await undo();await value(ref,'');
    }
    for(const [key,target,ref,expected] of [['d','C2:D5','C4',34],['r','G2:J3','H2',102]]){
      await pick(target);
      await mutate('⌘'+key,()=>shortcut(key));
      await value(ref,expected);await undo();await value(ref,'');
    }
    await shots('direction-undo');return;
  }
  if(part==='group'){
    // Select the two destination sheets first. The last click is the source.
    await tap(tab('Other'));
    for(const key of ['Mirror','Sheet1']){
      const at=await mousePoint(tab(key));
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...at,
        button:'left',buttons:type==='mousePressed'?1:0,modifiers:process.platform==='darwin'?4:2,clickCount:1});
      await frames();await wait(tab(key)+'[aria-selected=true]');
    }
    assert.equal(await evaluate('document.querySelectorAll(".worksheet-tab[data-grouped]").length'),3);
    for(const [row,caption] of [[16,'全部'],[17,'内容'],[18,'格式']]){
      await pick('B'+row+':C'+row);await trigger(9);
      assert.equal(await get(choice('全部'),'checked'),true);
      if(row===16){
        await shots('group-cancel');await cancel();assert.equal((await status()).revision,base.revision);
        await trigger(9);
      }else await tap(choice(caption));
      await shots('group-'+row);
      await mutate('成组工作表 '+caption,()=>tap(submit));await closed(dialog.trim());
    }
    await save('ftallout',get=>{
      for(const [i,b16,b17] of [[2,212,213],[3,112,113]]){
        assert.equal(get('C16',i).value,b16);assert.equal(get('C17',i).value,b17);
        assert.equal(get('C17',i).formula.text,'B17+$B$1');
        assert.equal(get('B16',i).formattedValue,'112.00');assert.equal(get('B17',i).formattedValue,'113');
      }
      assert.equal(get('B18',2).formattedValue,'71.00');assert.equal(get('C18',2).value,72);
      assert.equal(get('B18',3).value,null);
    });
    await tap(tab('Mirror'));await value('B18','71.00');await shots('group-result');return;
  }
  const numeric=async(label,v)=>evaluate('(()=>{const control='+ui(choice(label))+';control.value='+JSON.stringify(String(v))+
    ';control.dispatchEvent(new Event("input",{bubbles:true}));return true})()');
  const start=async(ref)=>{
    await pick(ref);await trigger(10);
    assert.equal(await get(choice('等差序列'),'checked'),true);
    assert.equal(await get(choice('步长值')),'1');assert.equal(await get(choice('终止值')),'');
    assert.ok(await evaluate(ui(choice('日'))+'.matches(":disabled")'));
  };
  const apply=async tag=>{
    await wait(submit);await shots(tag);
    await mutate(tag,()=>tap(submit));await closed(dialog.trim());
  };
  await start('B7:F7');assert.equal(await get(choice('行'),'checked'),true);await shots('series');
  await numeric('步长值',3);await numeric('终止值',9);await wait(submit);
  await cancel();assert.equal((await status()).revision,base.revision);await value('C7','');
  await start('B7:F7');await numeric('步长值',3);await numeric('终止值',9);await apply('linear');
  await value('D7',8);await value('E7','');
  await start('B8:F8');await tap(choice('等比序列'));await numeric('步长值',2);await numeric('终止值',24);
  await apply('growth');await value('E8',24);await value('F8','');
  await start('H7:H12');assert.equal(await get(choice('列'),'checked'),true);
  await numeric('步长值',-2);await numeric('终止值',-1);await apply('column');await value('H10',-1);
  for(const [i,name,id] of [[9,'月','month'],[10,'工作日','weekday']]){
    await start('B'+i+':F'+i);
    await tap(choice('日期'));await tap(choice(name));await apply(id);
  }
  await start('B11');await numeric('步长值',3);await numeric('终止值',13);await apply('stop');await value('E11',13);
  await start('B12:F12');await tap(choice('预测趋势'));assert.ok(await get(choice('步长值'),'disabled'));await apply('trend');
  await start('B13:F13');await tap(choice('自动填充'));assert.ok(await get(choice('终止值'),'disabled'));await apply('auto');
  await value('F13','Part09');await shots('series-result');
  await save('fser',get=>{
    assert.equal(get('F9').value,45443);assert.equal(get('C10').value,45327);
    assert.ok(Math.abs(get('F12').value-50/3)<1e-11);
    assert.equal(get('F13').value,'Part09');
  });
  await undo();await value('F13','');await value('C13','Part03');
}
