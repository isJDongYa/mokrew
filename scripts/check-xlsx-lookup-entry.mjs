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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {lookupWorkbook} from './check-xlsx-lookup-entry-desktop.mjs';
import {open,sheet,batch,read,range,formula} from './xlsx-function-roundtrip.mjs';
const { defaultFields,lookupTables,planEntry } = await installed('growth.document.xlsx/dist/ui/sheet-lookup-plan.js');

const t=zh=>zh;
const withBook=async run=>{
  const doc=open('look.xlsx',lookupWorkbook(),{preview:false});
  const get=r=>doc.readWorkbookView(r);
  const pair=(a,b)=>lookupTables(get,a,b,sheet,t);
  try{await run({doc,get,pair})}finally{doc.close()}
};
const values=(doc,refs)=>refs.split(' ').map(ref=>read(doc,ref).value??null);
const roundTrip=(doc,refs,expected)=>{
  assert.deepEqual(values(doc,refs),expected);
  for(const mode of ['incremental','full']){
    const result=open('look.xlsx',doc.compile({mode}).bytes,{preview:false});
    try{assert.deepEqual(values(result,refs),expected)}finally{result.close()}
  }
};
const key={from:0,to:0},site={from:1,to:1},score={from:2,to:2};
const result=(tables,keys=[key,site],outputs=[score],mode='replace',choices=[])=>planEntry(
  tables.left,tables.right,keys,outputs,mode,new Map(choices),t);
const refs='G16 G17 G18 G19 G20';
for(const [name,keys,mode,count,expected,choices]of[
  ['first of repeated keys',[key],'replace',4,[10,30,77,40,0]],
  ['choose a candidate',[key],'replace',4,[20,30,77,40,0],[[16,2]]],
  ['compound fields and blanks',[key,site],'blanks',2,[20,99,77,null,0]],
  ['insert to the left',[key,site],'insert',3,[20,30,null,null,0]],
])test('U-G24 '+name,()=>withBook(async({doc,pair})=>{
  const tables=await pair('A15:C20','E15:G20');
  assert.deepEqual(defaultFields(tables.left,tables.right),{keys:[key,site],outputs:[score]});
  const plan=result(tables,keys,[score],mode,choices);
  assert.equal(plan.written,count);assert.equal(plan.duplicates,keys.length===1?1:0);
  batch(doc,...plan.commands);
  if(mode==='insert')roundTrip(doc,refs+' G15 H15 H17 H18 J15 K15',[...expected,null,'Score',99,77,'Key','Score']);
  else roundTrip(doc,refs,expected);
  doc.undo();assert.deepEqual(values(doc,refs),[null,99,77,null,null]);
  doc.redo();assert.deepEqual(values(doc,refs),expected);
}));

test('U-G24 cross-sheet names, stable source and no matches',()=>withBook(async({doc,pair})=>{
  const none=await pair('A15:C20','I15:J17');
  const empty=result(none,[key],[{from:2,to:1}],'insert');
  assert.deepEqual(empty.commands,[]);assert.equal(empty.unmatched,2);
  const two=await pair("='Extra Cases'!$A$1:$B$3",'=Cases!$D$8:$E$12');
  batch(doc,...result(two,[key],[site]).commands);
  roundTrip(doc,'E9 E10 E11 E12 A9 B9',['Beta','Alpha',null,null,'K1','One']);
}));

test('U-G24 multi-output blanks protect formulas and typed zeroes',()=>withBook(async({doc,pair})=>{
  batch(doc,range('A25',[['A','B','C'],['K',0,false],['M',2,true]]),
    range('E25',[['A','B','C'],['M',null,null],['K',null,null]]),formula('F26','1+1'));
  const pairOfTables=await pair('A25:C27','E25:G27');
  const plan=result(pairOfTables,[key],[site,score],'blanks');
  assert.equal(plan.written,3);assert.equal(plan.occupied,1);
  batch(doc,...plan.commands);
  roundTrip(doc,'F26 G26 F27 G27',[2,true,0,false]);
  assert.equal(read(doc,'F26').formula.text,'1+1');
}));

test('U-G24 reject overlap, protection, duplicate mappings and stale reads',()=>withBook(async({doc,get,pair})=>{
  await assert.rejects(pair('A8:B12','B9:C12'),/不能重叠/u);
  await assert.rejects(pair('A8:A12','D8:E12'),/两行两列/u);
  await assert.rejects(pair('A1:BM8','A11:C16'),/64 列/u);
  await assert.rejects(pair('A1:B1002','E1:F10'),/1000 条记录/u);
  await assert.rejects(pair('Missing!A8:B12','D8:E12'),/找不到/u);
  const tables=await pair('A15:C20','E15:G20');
  assert.throws(()=>result(tables,[key],[key]),/选择不同字段/u);
  assert.throws(()=>result(tables,[],[key]),/添加查找字段/u);
  doc.apply({kind:'sheet.setProtection',sheetId:sheet,protection:{sheet:true}});
  assert.throws(()=>get({view:'sheet-organization',expected:tables.expected}),/版本已更改/u);
  await assert.rejects(pair('A8:B12','D8:E12'),/受保护/u);
}));

if(process.env.XLSX_TEST_CHROME)test('U-G24 dialog layout and editable mapping at narrow and full widths',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-lookup-entry',async function exercise(){
    try{
      const check=(ok,reason)=>{if(!ok)throw new Error(reason)};
      const label=name=>document.querySelector('[aria-label="'+name+'"]');
      const fit=()=>{
        const dlg=document.querySelector('dialog[open]');
        check(dlg&&dlg.scrollWidth<=dlg.clientWidth+1,'horizontal overflow');
        for(const part of dlg.querySelectorAll('.sheet-lookup-area,.sheet-lookup-pair,.sheet-lookup-map,.sheet-lookup-illustrations'))
          check(part.scrollWidth<=part.clientWidth+1,part.className+' overflow');
      };
      const names=[{id:'one',name:'Test'}];
      const read=async request=>{
        if(request.view==='sheet-organization')return {sheets:names,expected:{}};
        const left=request.range==='A1:C2',data=left?['Key','Site','Score','K','West','Blue']:['Key','Site','Score','K','West',''];
        return {content:{cells:data.map((value,i)=>({row:1+Math.floor(i/3),column:i%3+(left?1:5),content:{kind:'inlineString',value:{text:value}}}))}};
      };
      const app={popups:{closeAll(){}}};
      tools.openLookupEntry({app,label:pair=>pair[0]},'one',names,()=>{},read);
      fit();
      label('查找表区域').value='A1:C2';label('录入表区域').value='E1:G2';label('下一步').click();
      await new Promise(done=>setTimeout(done,25));fit();
      const group=document.querySelector('.sheet-lookup-map');
      check(group.querySelectorAll('.sheet-lookup-pair').length===2,'compound key');
      group.querySelector('[aria-label="清空"]').click();
      check(label('开始录入').disabled,'missing key');
      group.querySelector('[aria-label="添加"]').click();
      check(!label('开始录入').disabled,'add key');
      label('查找字段 1 · 录入表').value='2';
      label('查找字段 1 · 录入表').dispatchEvent(new Event('change'));
      check(label('开始录入').disabled,'duplicate target');fit();
      label('上一步').click();check(label('查找表区域').value==='A1:C2','back');
      label('取消').click();check(!document.querySelector('dialog'),'canceled');
      document.body.textContent='UI_OK';
    }catch(error){document.body.textContent=error.message}
  });
});
