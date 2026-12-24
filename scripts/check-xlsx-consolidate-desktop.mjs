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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {open,read,sha,sheet} from './xlsx-function-roundtrip.mjs';

const file='xlsx-73-harbor-analysis-and-model.xlsx';
export const consolidateFixtures=[file];
const grid='.worksheet-grid:not([hidden])',ribbon='.document-ribbon:not([hidden]) ',box='.worksheet-formula-editing > input:first-child';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const label=name=>'[aria-label="'+name+'"]';
const dialog='.sheet-consolidate';
const field=name=>dialog+' '+label(name);
const ref=field('引用位置'),list=field('所有引用位置'),ok=dialog+' button[type=submit]';
const add=field('添加(A)'),remove=field('删除(D)');
const one="'Intake Ledger'!$B$5:$C$6",two="'Intake Ledger'!$B$7:$C$8";
export async function checkConsolidate({activeDocument,host,call,ui,evaluate,until,resize,openOffice,mouseClick,mousePoint,
    pressEnter,valueOf,shot,saveDocument,project,savedChecklistSamples}){
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const get=(s,key='value')=>evaluate(ui(s)+'?.'+key);
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),'visible '+s);
  const gone=s=>until(async()=>!await visible(s),'closed '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{await wait(s);await frames();await mouseClick(s)};
  const pic=async s=>{
    await evaluate('Promise.all(document.getAnimations().filter(a=>a.effect.getTiming().duration<=300&&a.effect.getTiming().iterations===1).map(a=>a.finished.catch(()=>{}))).then(()=>true)');
    await frames();await shot('consolidate-'+s);
  };
  const history={source:sha(readFileSync(join(project,file))),steps:[],saves:[]};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'consolidate.json'),JSON.stringify(history,null,2)+'\n')};
  const options=s=>evaluate('[...'+ui(s)+'.options].map(o=>o.value)');
  const select=async address=>{
    await pressEnter(box,address);await frames();
    await until(async()=>await get(box)===address,'selection '+address);
  };
  const show=async(address,expected=[])=>{
    await select(address);
    await tap(ribbon+'button'+label('合并计算'));
    await wait(ref);await frames();
    await until(async()=>JSON.stringify(await options(list))===JSON.stringify(expected),'previous references '+expected);
    assert.ok(await evaluate('(()=>{const p='+ui(dialog)+';return p.scrollWidth<=p.clientWidth+1})()'),'dialog fits without horizontal scrolling');
  };
  const drag=async (from,to,expected)=>{
    const a=await mousePoint(cell(from)),b=await mousePoint(cell(to));
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
    for(let i=1;i<=6;i++)
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:a.x+(b.x-a.x)*i/6,y:a.y+(b.y-a.y)*i/6,button:'left',buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',buttons:0,clickCount:1});
    await frames();
    assert.equal(await get(ref),expected);
    assert.equal(await get(add,'disabled'),false);
  };
  const preview=async (address,v)=>until(async()=>await get(dialog+' [data-analysis-cell="'+address+'"]','textContent')===String(v),'preview '+address+' = '+v);
  const change=async(title,action,delta=1)=>{
    const before=await status();await action();
    const after=await until(async()=>{const s=await status();return s.revision!==before.revision&&s},title);
    assert.equal(after.cursor,before.cursor+delta,title+' is atomic');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'grid '+title);
    await frames();
    history.steps.push({title,revision:after.revision,selection:await get(box)});
    archive();console.log(title);
  };
  const commit=async(title,address)=>{
    await change(title,async()=>{await tap(ok+':not(:disabled)');await gone(dialog)});
    await until(async()=>await get(box)===address,'focus '+address);
  };
  const save=async(name,expected,refs,labels=false)=>{
    await saveDocument();
    const bytes=readFileSync(join(project,file)),doc=open(file,bytes,{preview:false});
    try{
      const settings=doc.ast().worksheets.get(sheet).dataConsolidate;
      assert.equal(settings.link,false);
      assert.equal(settings.startLabels,labels);assert.equal(settings.topLabels,labels);
      assert.deepEqual(settings.refs.map(r=>[r.sheet,r.ref]),refs.map(r=>['Intake Ledger',r]));
      for(const [address,value] of Object.entries(expected)){
        const cell=read(doc,address);
        assert.equal(cell?.value??null,value,address);
        assert.ok(!cell?.formula,address+' is a value');
      }
      assert.equal(read(doc,'D9').value,94);
      history.saves.push({name,hash:sha(bytes),expected,settings});
    }finally{doc.close()}
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),bytes);
    archive();
  };
  const undo=()=>change('撤销合并计算',()=>tap('.office-quick-actions button'+label('撤销')+':not(:disabled)'),-1);
  await resize(1728,1000);await openOffice(file,grid);
  if(!await visible(box))await tap('.document-mode[aria-label="编辑"]');
  await wait(box);await tap(ribbon+'[data-office-tab="data"]');
  const base=await status();
  await show('J5');
  const fn=field('函数');
  assert.equal(await get(fn),'SUM');
  assert.deepEqual(await options(fn),['SUM','COUNTA','AVERAGE','MAX','MIN','PRODUCT','COUNT','STDEV','STDEVP','VAR','VARP']);
  assert.equal(await get(add,'disabled'),true);assert.equal(await get(remove,'disabled'),true);
  await pic('initial');
  await tap(field('浏览(B)…'));await wait('.path-picker[open]');await pic('browse');
  await tap('.path-picker[open] button'+label('取消'));await wait(ref);
  await drag('B5','C6',one);await pic('picked');await tap(add);await preview('J5',14);await pic('single');
  await tap(field('关闭'));await gone(dialog);assert.equal((await status()).revision,base.revision);
  await show('J5');
  await drag('B5','C6',one);await tap(add);await preview('J5',14);
  await commit('单一区域','J5');await pic('one');
  await save('merone',{J5:14,K5:18,J6:9,K6:12},['B5:C6']);
  await undo();
  await show('J5',[one]);
  await drag('B7','C8',two);await tap(add);await preview('J5',25);
  assert.deepEqual(await options(list),[one,two]);
  await tap(remove);await preview('J5',14);assert.deepEqual(await options(list),[one]);await pic('delete');
  await drag('B7','C8',two);await tap(add);await preview('J5',25);
  await valueOf(fn,'AVERAGE');await preview('J5',12.5);
  await valueOf(fn,'SUM');await preview('J5',25);
  await tap(dialog+' summary');await pic('preview');await tap(dialog+' summary');
  await commit('两区域按位置求和','J5');await pic('two');
  const position={J5:25,K5:33,J6:17,K6:19};
  await save('mertwo',position,['B5:C6','B7:C8']);
  await show('J12',[one,two]);
  for(const name of [one,two]){await valueOf(list,name);await tap(remove)}
  assert.deepEqual(await options(list),[]);
  await drag('A4','B8',"'Intake Ledger'!$A$4:$B$8");await tap(add);
  await drag('A4','C8',"'Intake Ledger'!$A$4:$C$8");await tap(add);
  await tap(field('首行(T)'));await tap(field('最左列(L)'));await preview('K13',28);await preview('L16',7);
  await pic('labels');await commit('按首行及最左列合并','J12');await pic('label-output');
  const labels={J12:null,K12:'North gate',L12:'South gate',J13:'Tide gauge',J14:'Flow meter',J15:'Gate pressure',J16:'Thermometer',
    K13:28,K14:18,K15:22,K16:16,L13:18,L14:12,L15:15,L16:7};
  await save('mertable',{...position,...labels},['A4:B8','A4:C8'],true);
  await undo();await gone(dialog);
  const first="'Intake Ledger'!$A$4:$B$8",second="'Intake Ledger'!$A$4:$C$8";
  await show('J20',[first,second]);
  for(const name of [first,second]){await valueOf(list,name);await tap(remove)}
  await tap(field('首行(T)'));await tap(field('最左列(L)'));
  const foreign='xlsx-06-frozen-panes-merged-grid.xlsx';
  const foreignBefore=sha(readFileSync(join(project,foreign)));
  await tap(field('浏览(B)…'));await wait('.path-picker[open]');
  await tap('.path-picker-row[data-path$="/'+foreign+'"]');
  await tap('.path-picker-accept:not(:disabled)');await gone('.path-picker[open]');await wait(ref);
  assert.equal(await get(ref),"'["+foreign+"]Readings'!$A$1");
  await valueOf(ref,"'["+foreign+"]Readings'!$D$4:$D$5");await tap(add);await preview('J20',43);
  await drag('B5','B6',"'Intake Ledger'!$B$5:$B$6");await tap(add);await preview('J20',57);await preview('J21',53);
  await tap(dialog+' summary');await pic('local-book');await tap(dialog+' summary');
  await commit('选择本地工作簿并与当前表合并','J20');
  await saveDocument();
  const bytes=readFileSync(join(project,file)),doc=open(file,bytes,{preview:false});
  try{
    assert.equal(read(doc,'J20').value,57);assert.equal(read(doc,'J21').value,53);
    assert.ok(!read(doc,'J20').formula);
  }finally{doc.close()}
  assert.equal(sha(readFileSync(join(project,foreign))),foreignBefore,'external workbook stays read only');
  history.saves.push({name:'merbook',hash:sha(bytes),foreignSource:foreignBefore,expected:{J20:57,J21:53}});
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'merbook.xlsx'),bytes);
  archive();await undo();
  console.log('U-G25 consolidation, references, preview, cancellation, labels, local workbook, undo and native saves verified');
}
