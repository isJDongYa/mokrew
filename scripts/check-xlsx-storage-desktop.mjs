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
import { workbookFiles } from './xlsx-revision-files.mjs';
// Exercise equivalent worksheet gestures and authorized AST commands on the built workbench.
import assert from 'node:assert/strict';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';
const scalar={
  syntax:['arch07-syntax-fe4741dde0b1.xlsx','D3',8,9],
  cycle:['arch07-input-2c48c867e20f.xlsx','A1',4,12],
  group:[workbookFiles.group,'D24',44,66],
  spill:['xlsx-130-already-blocked-dynamic-array.xlsx','E11','Occupied cell',60],
  remote:[workbookFiles['row-pages'],'A1048576',1048576,4],
  row:[workbookFiles['rich-pair'],'C3',12,27],
  shared:[workbookFiles['rich-pair'],'A1',' ALPHA  417 ','revised'],
  blank:[workbookFiles['blank-kinds'],'A3',null,25],
};
const tag=process.env.MOKREW_XLSX_STORAGE;
const intents={
  copy:['A6',null,17,'A3*2',34,35],
  move:['A6',null,17,'A6*2',34,35],
  insert:['A4',25,17,'A4*2',34,35],
  delete:['A3',17,25,'#REF!*2','#REF!','#REF!'],
  clear:['A3',17,null,'A3*2',0,1],
};
assert.ok(Object.hasOwn(scalar,tag) || Object.hasOwn(intents,tag),'Set MOKREW_XLSX_STORAGE to the case to exercise');
const [key,ref,initial,changed]=scalar[tag]??[workbookFiles['row-intent'],...(intents[tag]??[])];
const page=['cycle','group'].includes(tag)?'Results':tag==='spill'?'Spill Lab':'Data';
export const storageFixtures=[key];
export async function checkStorage(ctx){
  const {until,pressEnter,evaluate,ui,gridValue,hit,mouseClick,call}=ctx;
  const select=async cell=>{
    const {revision}=await ctx.host.runtime.dispatch('document.status',{id:await ctx.activeDocument()});
    await until(()=>evaluate(ui('.worksheet-grid:not([hidden])')+'?.dataset.documentRevision==='+JSON.stringify(String(revision))),
      'paint the committed revision before changing the active cell');
    await pressEnter('.worksheet-formula > input:first-child',cell);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==='+JSON.stringify(cell)),'select '+cell);
  };
  const send=async(key,code,windowsVirtualKeyCode,modifiers=0)=>{
    for(const type of ['rawKeyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  };
  assert.ok(scalar[tag]||intents[tag]);
  await checkSessionDesktop(ctx,{
    name:storageFixtures[0],surface:'.worksheet-grid:not([hidden])',initial,changed,
    async show(expected){
      if(['remote','group','spill'].includes(tag))await select(ref);
      await gridValue(page,ref,String(expected??'').trim());
      if(tag==='spill'){
        await gridValue(page,'E10',expected===changed?'50':'#SPILL!');
        if(expected===changed)await gridValue(page,'E12','70');
      }
      if(tag==='cycle')await gridValue(page,'H1',expected===changed?'10075':'9035');
      if(tag==='row'||tag==='shared')await gridValue(page,'A2','ALPHA  417');
      if(intents[tag]){
        const [,b,c]=expected===changed?intents[tag].slice(3):['A3*2',34,35];
        await gridValue(page,'B1',String(b));
        await gridValue(page,'C1',String(c));
      }
    },
    async query(read){
      const sheetId=(await read({})).content.xlsx.items.find(v=>v.name===page).id;
      const query=cell=>read({xlsx:{scope:'cell',sheetId,cell}});
      const reply=await query(ref),value=reply.content.xlsx.cell.value;
      const neighbors={};
      const control=tag==='spill'?'E10 E12 G10 I10':tag==='cycle'?'H1 D24 G132':tag==='group'?'D3 D23 D25 D26 D132':
        tag==='syntax'?'B1 C1':tag==='blank'?'A1 B1 C1 D1 E1 A2 B2 C2 D2 E2':intents[tag]?'A2 A3 A4 A6 B1 C1':tag==='remote'?'A1 B1048576':'A2';
      for(const cell of control.split(' ')){
        const result=await query(cell);
        assert.equal(result.document.revision,reply.document.revision);
        neighbors[cell]=result.content.xlsx.cell;
      }
      if(tag==='spill')assert.deepEqual(Object.values(neighbors).map(n=>n.value),
        value===changed?[50,70,50,7]:['#SPILL!',null,'#SPILL!',7]);
      if(tag==='cycle')assert.deepEqual(Object.values(neighbors).map(n=>n.value),
        value===changed?[10075,66,142]:[9035,66,134]);
      if(tag==='group'){
        assert.deepEqual(Object.values(neighbors).map(n=>n.value),[2,42,46,48,260]);
        assert.equal(neighbors.D3.formula.range,value===changed?'D3:D23':'D3:D132');
        assert.equal(neighbors.D26.formula.masterCell,value===changed?'D25':'D3');
        assert.equal(reply.content.xlsx.cell.formulaForms.effective,value===changed?'A24*3':'A24*2');
      }
      if(tag==='syntax')assert.deepEqual(Object.values(neighbors).map(n=>n.value),['a"b421',423]);
      if(intents[tag])assert.deepEqual([neighbors.B1.formula.text,neighbors.B1.value,neighbors.C1.value],
        value===changed?intents[tag].slice(3):['A3*2',34,35]);
      if(tag==='blank')assert.deepEqual(Object.values(neighbors).map(n=>n.value),[null,null,'','',0,true,true,false,false,false]);
      if(tag==='row'||tag==='shared')assert.equal(neighbors.A2.value,' ALPHA  417 ');
      if(tag==='remote')assert.equal(neighbors.B1048576.value,1048577);
      return {reply,value,sheetId,neighbors};
    },
    async manual(){
      await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'editable cell');
      await select(scalar[tag]?ref:'A3');
      if(tag==='spill'){await mouseClick('td[data-cell="E11"]');return send('Delete','Delete',46)}
      if(tag==='group')return pressEnter('.worksheet-formula-input','=A24*3');
      if(scalar[tag])return pressEnter('.worksheet-formula-input',String(changed));
      if(tag==='insert'||tag==='delete'){
        await hit('open row actions','.document-ribbon [data-office-command="插入与删除"]:not(:disabled)');
        await hit(tag,'[role=menuitem][aria-label="'+(tag==='insert'?'插入行':'删除行')+'"]:not(:disabled)');
        return;
      }
      await mouseClick('td[data-cell="A3"]');
      if(tag==='clear')return send('Delete','Delete',46);
      await evaluate(`(()=>{let items=[];Object.defineProperty(navigator,'clipboard',{configurable:true,value:{
        write:async value=>{items=value},read:async()=>items,readText:async()=>items.length?(await items[0].getType('text/plain')).text():''
      }})})()`);
      await mouseClick('.document-ribbon button[aria-label="'+(tag==='copy'?'复制选区':'剪切选区')+'"]');
      await until(()=>evaluate("navigator.clipboard.read().then(items=>items.some(item=>item.types.includes('web application/x-mokrew-sheet-selection')))"),'sheet clipboard payload');
      await select('A6');await mouseClick('td[data-cell="A6"]');
      await send('v','KeyV',86,process.platform==='darwin'?4:2);
    },
    agent({sheetId}){
      if(tag==='group')return {kind:'sheet.setCell',sheet:sheetId,cell:ref,value:null,formula:{kind:'normal',text:'A24*3'}};
      if(tag==='spill')return {kind:'sheet.setCell',sheet:sheetId,cell:ref,value:null};
      if(scalar[tag]||tag==='clear')return {kind:'sheet.setCell',sheet:sheetId,cell:ref,value:changed};
      if(tag==='delete')return {kind:'sheet.deleteRows',sheetId,startRow:3,count:1};
      if(tag==='insert')return {kind:'sheet.insertRows',sheetId,beforeRow:3,count:1};
      return {kind:tag==='copy'?'sheet.copyRange':'sheet.moveRange',sourceSheetId:sheetId,destinationSheetId:sheetId,
        range:'A3',destinationCell:'A6',...(tag==='copy'?{paste:'all'}:{})};
    },
    compare(a,b){
      for(const ref of Object.keys(a.neighbors))assert.deepEqual(a.neighbors[ref].value,b.neighbors[ref].value);
    },
  });
}
