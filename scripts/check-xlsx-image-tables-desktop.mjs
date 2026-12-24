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
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {homeFixtures,homeTools} from './check-xlsx-home-tools-desktop.mjs';
export const imageTableFixtures=homeFixtures;

export async function checkImageTables(ctx) {
  const {select,status,click,tool,menu,button,wait,gone,shot,evaluate,ui,until,type,preview,roundtrip,prove,finish}=await homeTools(ctx,'image-tables');
  await select('G24');
  const start=await status();
  await click('.document-ribbon [data-office-tab=tools]');
  const panel='.sheet-picture-ocr[open]';
  const control=label=>panel+' [aria-label='+JSON.stringify(label)+']';
  const insert=async(label,raw)=>{await click(control(label));await type(raw)};
  const entries=async()=>{
    await click(tool('图片识别'));
    const items=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),item=>item.ariaLabel)');
    assert.deepEqual(items,['图片提取文字','图片转为表格']);
    return items;
  };
  const open=async label=>{
    const items=await entries();await click(menu(label));await wait(panel);return items;
  };
  const load=async(images,key)=>{
    const input=control('添加本机图片');
    const contents=await evaluate(`(()=>{
      const picker=${ui(input)}, files=new DataTransfer(),data=[];
      for(const table of ${JSON.stringify(images)}) {
        const canvas=document.createElement('canvas'); canvas.width=690; canvas.height=235;
        const c=canvas.getContext('2d');c.fillStyle='#fff';c.fillRect(0,0,690,235);
        c.fillStyle='#142036';c.font='32px Arial, "PingFang SC"';
        table.forEach((row,r)=>row.forEach((value,col)=>c.fillText(value,25+col*225,55+r*64)));
        const png=canvas.toDataURL().split(',')[1];
        data.push(png);
        files.items.add(new File([Uint8Array.from(atob(png),c=>c.charCodeAt(0))],String(data.length)+'.png',{type:'image/png'}));
      }
      picker.files=files.files;picker.dispatchEvent(new Event('change',{bubbles:true}));
      return data;
    })()`);
    if(ctx.savedChecklistSamples)contents.forEach((data,i)=>writeFileSync(join(ctx.savedChecklistSamples,key+'-'+i+'.png'),Buffer.from(data,'base64')));
    await click(control('开始本机识别'));
    await until(()=>evaluate('!'+ui(control('开始本机识别'))+'.disabled'),'image recognition complete',30000);
    const hint=await evaluate(ui(panel+' output')+'.textContent');
    assert.equal(hint,'');
  };
  const textSource=[[['First line'],['Second line']]];
  const text=()=>evaluate(ui(control('校对文字'))+'.value');
  const items=await open('图片提取文字');
  await load(textSource,'source-text');
  const raw=await text();assert.match(raw,/First line/i);
  await insert('校对文字','Cancelled');await click(control('取消'));await gone(panel);
  assert.equal((await status()).revision,start.revision);
  await open('图片提取文字');await load(textSource,'source-text');
  await insert('校对文字','Checked');
  assert.equal(await evaluate(ui(control('插入位置'))+'.value'),'G24');
  await shot('image-ocr-reviewed');
  const lookup=async(sheetId,cell)=>(await preview('xlsx-agent-ast',{selector:{scope:'cell',sheetId,cell}})).xlsx.cell.value;
  const target=async()=>String(await lookup('workbook:sheet:1','G24')??'');
  const previous=await target();
  await click(control('确认插入'));await gone(panel);
  await roundtrip(previous,'Checked',target);
  await prove('X06',{items,raw,previous,saved:await target()});
  await prove('X18',{items,raw,previous,saved:await target()});
  const table1=[['Key','Batch','Score'],['Zinc','A','3'],['River','B','8']];
  const table2=[['姓名','编号'],['陈明','0012'],['李清','0065']];
  const rows=()=>evaluate(`Array.from(document.querySelectorAll('.sheet-picture-ocr[open] table tr'),r=>Array.from(r.querySelectorAll('input'),n=>n.value))`);
  const name='OCR';
  const result=async()=>(await preview('workbench')).workbook.sheets.find(sheet=>sheet.name===name);
  await open('图片转为表格');await load([table1,table2],'source-table');
  const raw1=await rows();
  console.log('recognized #1',raw1);
  assert.deepEqual(raw1,table1);
  await insert('A1','Key + Batch');await insert('B1','');await insert('合并区域','A1:B1');
  await click(control('合并'));
  assert.equal(await evaluate(ui(panel+' td')+'.colSpan'),2);
  await click(control('下一页'));
  const raw2=await rows();
  console.log('recognized #2',raw2);
  assert.deepEqual(raw2[0],table2[0]);
  assert.equal(raw2.length,3);assert.ok(raw2.every(row=>row.length===2));
  await shot('image-table-two');
  for(let r=1;r<3;r++)for(let c=0;c<2;c++)await insert('AB'[c]+(r+1),table2[r][c]);
  await insert('新工作表名',name);
  await click(control('上一页'));
  assert.equal(await evaluate(ui(control('A1'))+'.value'),'Key + Batch');
  await click(control('写入新工作表'));await gone(panel);
  await roundtrip(false,true,async()=>Boolean(await result()));
  const check=async()=>{
    const sheet=await result();assert.ok(sheet);
    assert.equal(sheet.merges[0].reference,'A1:B1');
    const expected={A1:'Key + Batch',A2:'Zinc',B2:'A',C2:3,A3:'River',C3:8,A4:'姓名',B4:'编号',A5:'陈明',B5:'0012',A6:'李清',B6:'0065'};
    for(const [ref,value] of Object.entries(expected))assert.equal(await lookup(sheet.id,ref),value,ref);
    assert.equal(await target(),'Checked');
    return {id:sheet.id,expected};
  };
  const combined=await check();
  await prove('X07',{raw1,raw2,combined,items});
  await prove('X08',{raw2,combined,items});
  await finish(async()=>check());
}
