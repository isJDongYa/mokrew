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

const file='xlsx-34-transfer-rollups-and-cleanup.xlsx';
export const subtotalFixtures=[file];
const panel='.sheet-subtotal';
const ribbon='.document-ribbon:not([hidden]) ';
const grid='.worksheet-grid:not([hidden])';
const box='.worksheet-formula-editing > input:first-child';
const label=name=>'[aria-label="'+name+'"]';
const field=name=>panel+' '+label(name);
const columns=panel+' .sheet-subtotal-columns';
const fn=field('汇总方式'),group=field('分类字段'),replace=field('替换当前分类汇总');
const page=field('每组数据分页'),below=field('汇总结果显示在数据下方');

export async function checkSubtotal({activeDocument,host,ui,evaluate,until,resize,openOffice,mouseClick,
  pressEnter,valueOf,shot,saveDocument,project,savedChecklistSamples}){
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const history={source:sha(readFileSync(join(project,file))),steps:[],saves:[]};
  const archive=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'subtotal.json'),JSON.stringify(history,null,2)+'\n')};
  const get=(selector,key='value')=>evaluate(ui(selector)+'?.'+key);
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),'show '+s);
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const tap=async s=>{
    await wait(s);await evaluate(ui(s)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
    await frames();await mouseClick(s);
  };
  const pic=async name=>{await frames();await shot('subtotal-'+name)};
  const openPanel=async(range,operation='SUM',checked=true,pages=false)=>{
    await tap(ribbon+'button'+label('分类汇总'));
    await wait(panel+'[data-range]');
    assert.equal(await evaluate(ui(panel)+'.dataset.range'),range,'selected subtotal area');
    assert.ok(await evaluate('['+ui(panel)+','+ui(columns)+'].every(p=>p.scrollWidth<=p.clientWidth+1)'),'no horizontal scrolling');
    assert.equal(await get(fn),operation);
    assert.equal(await get(group),'1');
    assert.equal(await get(below,'checked'),checked);
    assert.equal(await get(page,'checked'),pages);
    assert.equal(await get(replace,'checked'),true);
    assert.deepEqual(await evaluate('[...'+ui(group)+'.options].map(o=>o.textContent)'),['Depot','Family','Pieces','Hours','Batch']);
    assert.deepEqual(await evaluate('[...'+ui(columns)+'.querySelectorAll("input:checked")].map(o=>o.ariaLabel)'),['Batch']);
  };
  const change=async(title,fn,delta=1)=>{
    const before=await status();await fn();
    const after=await until(async()=>{const s=await status();return s.revision!==before.revision&&s},title);
    assert.equal(after.cursor,before.cursor+delta,title+' atomic');
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'grid '+title);
    await frames();
    history.steps.push({title,revision:after.revision,cursor:after.cursor,active:await get(box)});
    archive();console.log(title);
  };
  const submit=async(name,remove=false)=>{
    await change(name,async()=>{
      await tap(remove?field('全部删除'):panel+' button[type=submit]:not(:disabled)');
      await until(async()=>{
        if(!await visible(panel))return true;
        const error=await get(panel+' [role=status]','textContent');
        if(error && !error.startsWith('正在'))throw Error(error);
      },'submit '+name);
    });
    await pic(name);
  };
  const toggle=async(...names)=>{for (const name of names)await tap(field(name))};
  const save=async(name,levels,summaryBelow,breaks,values,formulas)=>{
    await saveDocument();
    const bytes=readFileSync(join(project,file));
    const doc=open(file,bytes,{preview:false});
    try{
      const model=doc.ast().worksheets.get(sheet);
      assert.equal(model.views[0].selections[0].activeCell,'B4');
      assert.deepEqual(model.views[0].selections[0].ranges,[history.steps.at(-1).active],name+' selection');
      const outline=model.rows.filter(r=>r.outlineLevel).map(r=>[r.index,r.outlineLevel]);
      const active=levels.flatMap((level,i)=>level?[[5+i,level]]:[]);
      assert.deepEqual(outline,active,name+' levels');
      assert.equal(model.properties?.summaryBelow!==false,summaryBelow,name+' position');
      assert.deepEqual((model.rowBreaks?.breaks??[]).map(b=>b.position),breaks,name+' breaks');
      for(const [address,v] of Object.entries(values)){
        const actual=read(doc,address)?.value??null;
        if(typeof v==='number')assert.ok(Math.abs(actual-v)<1e-12,name+' '+address);
        else assert.equal(actual,v,name+' '+address);
      }
      for(const [address,text] of Object.entries(formulas))assert.equal(read(doc,address)?.formula?.text,text,name+' '+address);
      history.saves.push({name,hash:sha(bytes),outline,summaryBelow,breaks,values,formulas});
    }finally{doc.close()}
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,name+'.xlsx'),bytes);
    archive();
  };
  const outside='Outside original range',original='"  keep   formula  "';
  const upper=[0,1,2,1,2,1,2,1,2,1,2,1,2];
  await resize(2100,1080);await openOffice(file,grid);
  if(!await visible(box))await tap('.document-mode'+label('编辑'));
  await wait(box);await tap(ribbon+'[data-office-tab="data"]');
  await pressEnter(box,'B4:F10');await frames();
  const before=await status();
  await openPanel('B4:F10');await pic('initial');
  assert.deepEqual(await evaluate('[...'+ui(fn)+'.options].map(o=>o.value)'),
    ['SUM','COUNTA','AVERAGE','MAX','MIN','PRODUCT','COUNT','STDEV','STDEVP','VAR','VARP']);
  await toggle('Batch');assert.equal(await get(panel+' button[type=submit]','disabled'),true);
  await toggle('取消');assert.equal((await status()).revision,before.revision);
  await openPanel('B4:F10');await toggle('Batch','Pieces','Hours','每组数据分页');await pic('sum');
  await submit('subone');
  await save('subone',[...upper].reverse(),true,[6,8,10,12,14,17],
    {B6:'Cedar 汇总',D6:7,E6:1.5,G7:outside,B8:'Ash 汇总',B10:'Cedar 汇总',B17:'总计',D17:35,E17:21.5},
    {D6:'SUBTOTAL(9,D5)',D17:'SUBTOTAL(9,D5:D15)',E17:'SUBTOTAL(9,E5:E15)',F13:original});
  await openPanel('B4:F17','SUM',true,true);
  await valueOf(group,'2');await valueOf(fn,'AVERAGE');
  await toggle('Batch','Hours','每组数据分页','汇总结果显示在数据下方');await pic('average');
  await submit('subtwo');
  await save('subtwo',upper,false,[],
    {C5:'总平均值',E5:21.5/6,C6:'Priority 平均值',E6:1.5,B7:'Cedar',G9:outside},
    {E5:'SUBTOTAL(1,E7:E17)',E6:'SUBTOTAL(1,E7)',F15:original});
  await openPanel('B4:F17','AVERAGE',false);await pic('delete');await submit('subdel',true);
  await save('subdel',[],false,[],{B5:'Cedar',D5:7,G6:outside,F6:'007',B11:null},{F9:original});
  await openPanel('B4:F10','AVERAGE',false);await valueOf(fn,'SUM');await toggle('Batch','Pieces','替换当前分类汇总');
  assert.equal(await get(below,'disabled'),false);
  await pic('keep');await submit('subplus');
  await save('subplus',upper,false,[],{B5:'总计',D5:35,G9:outside},{D5:'SUBTOTAL(9,D7:D17)',F15:original});
  await openPanel('B4:F17','SUM',false);await toggle('Batch','Hours','替换当前分类汇总');
  assert.equal(await get(below,'disabled'),true);
  await pic('append');await submit('submore');
  await save('submore',[0,0,...Array(6).fill([1,1,3]).flat()],false,[],
    {B5:'总计',D5:35,B6:'总计',E6:21.5,B7:'Cedar 汇总',B8:'Cedar 汇总',G12:outside},
    {D5:'SUBTOTAL(9,D9:D24)',E6:'SUBTOTAL(9,E7:E24)',D7:'SUBTOTAL(9,D9)',E8:'SUBTOTAL(9,E9)',F21:original});
  await openPanel('B4:F24','SUM',false);await submit('clear',true);
  await openPanel('B4:F10','SUM',false);await valueOf(fn,'COUNTA');await toggle('Batch','Depot');
  await pic('count');await submit('subcount');
  await save('subcount',upper,false,[],{C4:'Depot',B5:'总计数',C5:6,B6:'Cedar 计数',C6:1,C7:'Cedar',H9:outside},
    {C5:'SUBTOTAL(3,C7:C17)',C6:'SUBTOTAL(3,C7)',G15:original});
  await change('undo',()=>tap('.office-quick-actions button'+label('撤销')+':not(:disabled)'),-1);
  await until(async()=>await get(grid+' td[data-cell="B5"]','textContent')==='Cedar','undo restored source');
  await pic('undo');
  console.log('U-G38 in-place subtotals passed');
}
