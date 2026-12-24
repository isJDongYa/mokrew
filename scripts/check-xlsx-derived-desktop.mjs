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
import {checkSessionDesktop} from './check-document-session-desktop.mjs';

const key=process.env.MOKREW_XLSX_BOOK_CASE;
const rows={
  merge:['xlsx-25-merge-anchors-and-edit-policy.xlsx','Layout','B5','P1 transfer clearance','Approved transfer'],
  table:['arch07-table-05abd2abc358.xlsx','Data','H1',28,36],
  chart:['arch07-chart-63d60c56bf11.xlsx','Data','B2',2,11],
};
const [name,sheet,ref,initial,changed]=rows[key];
const a='workbook:sheet:1',b='workbook:sheet:2';
const grid='.worksheet-grid:not([hidden])';
export const derivedFixtures=[name];

export async function checkDerived(ctx){
  const {until,evaluate,ui,gridValue,pressEnter,host,activeDocument,valueOf,hit,click}=ctx;
  const ready=async()=>{
    const {revision}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(revision))),'paint committed workbook revision');
  };
  const select=async (address,anchor=address)=>{
    await pressEnter('.worksheet-formula > input:first-child',address);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==='+JSON.stringify(anchor)),'select '+address+' at '+anchor);
  };
  const renderer=async()=>evaluate(`(()=>{
    const canvas=${ui(grid+' .worksheet-drawing[data-chart-preview="painted"] canvas')};
    if(!canvas||canvas.width<100)return;
    return [canvas.width,canvas.height,canvas.toDataURL()];
  })()`);
  const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const paints=new Map();
  await checkSessionDesktop(ctx,{
    name,surface:grid,initial,changed,
    async show(expected){
      await ready();
      if(key==='chart'){
        await gridValue(sheet,'A1','417');
        await frames();
        const hash=async ()=>{
          const data=await renderer();
          if(!data)return;
          const [width,height,png]=data;
          return {width,height,hash:createHash('sha256').update(png).digest('hex')};
        };
        const chart=await until(async()=>{
          const image=await hash();
          if(!image||paints.get(expected===initial?changed:initial)?.hash===image.hash)return;
          return image;
        },'series cache and rendered chart agree');
        console.log('Chart',expected,JSON.stringify(chart));
        if(paints.has(expected))assert.deepEqual(chart,paints.get(expected));
        else paints.set(expected,chart);
        if(paints.size===2)assert.notEqual(paints.get(initial).hash,paints.get(changed).hash);
      } else if(key==='table'){
        await gridValue(sheet,'H1',String(expected));
        await gridValue(sheet,'H2','Count');await gridValue(sheet,'H3',String(expected));
        await gridValue(sheet,'D6','24');await gridValue(sheet,'D7','32');
        await gridValue(sheet,'D8',expected===initial?'56':'16');
        if(expected===changed)await gridValue(sheet,'D9','72');
      } else {
        await gridValue(sheet,ref,expected);
        assert.equal(await evaluate('document.querySelectorAll(\'td[data-cell="B5"]\').length'),1);
      }
    },
    async query(read){
      const query=(cell,sheetId=a)=>read({xlsx:{scope:'cell',cell,sheetId}});
      const reply=await query(ref,key==='chart'?b:a),value=reply.content.xlsx.cell.value;
      const lookup=async cell=>{
        const item=await query(cell);assert.equal(item.document.revision,reply.document.revision);
        return item.content.xlsx.cell;
      };
      const controls=[];
      if(key==='chart'){
        const objects=await read({xlsx:{scope:'objects',sheetId:a}});
        const drawing=objects.content.xlsx.items.find(obj=>obj.kind==='drawing');
        const projection=await read({xlsx:{scope:'object',sheetId:a,query:drawing.id}});
        assert.equal(projection.document.revision,reply.document.revision);
        const series=projection.content.xlsx.items[0];
        assert.deepEqual(series.values,[value,8,4,6]);
        assert.equal((await lookup('A1')).value,417);controls.push(series);
      }else if(key==='table'){
        const end=value===initial?8:9;
        const column=await lookup('D'+(end-1)),total=await lookup('C'+end);
        assert.equal(column.formula.text,'Orders[[#This Row],[Count]]*2');
        assert.equal(total.formula.text,'SUBTOTAL(109,Orders[Count])');
        assert.equal(total.value,value);
        assert.equal((await lookup('H2')).value,'Count');assert.equal((await lookup('H3')).value,value);
        controls.push(column,total,await lookup('H2'),await lookup('H3'));
      }else{
        for(const child of ['C6','D7']){
          const item=await lookup(child);assert.equal(item.value,null);assert.equal(item.styleIndex,8);
          controls.push(item);
        }
        assert.equal((await lookup('A1')).value,'Berth clearance board');
      }
      return {reply,value,controls};
    },
    async manual(){
      await ready();
      if(key==='table'){
        await hit('data ribbon','.document-ribbon-tabs [role=tab][aria-label="数据"]');
        await hit('new data form','[data-office-command="录入记录单"]');
        const field=label=>'.sheet-record-form [aria-label='+JSON.stringify(label)+']';
        await until(()=>evaluate('Boolean('+ui(field('数据范围'))+')'),'data form');
        await valueOf(field('数据范围'),'B5:D8');
        await click(field('读取区域'));
        await until(()=>evaluate('Boolean('+ui(field('新记录'))+')'),'editable records');
        await click(field('新记录'));
        await valueOf(field('Category'),'South');await valueOf(field('Count'),'8');
        return hit('add a record','.sheet-record-form button[type=submit]:not(:disabled)');
      }
      if(key==='chart'){
        await gridValue('Other',ref,'2');
        await select(ref);
      }else await select('D7','B5');
      await pressEnter('.worksheet-formula-input',String(changed));
    },
    agent(){
      if(key==='table')return {kind:'sheet.appendRecord',sheetId:a,range:'B5:D8',destination:'B8',values:['South','8']};
      return {kind:'sheet.setCell',sheet:key==='chart'?b:a,cell:ref,value:changed};
    },
    compare(left,right){assert.deepEqual(left.controls,right.controls)},
  });
}
