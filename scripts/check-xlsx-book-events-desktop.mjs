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
import {checkSessionDesktop} from './check-document-session-desktop.mjs';

const key=process.env.MOKREW_XLSX_BOOK_CASE;
const cases={
  span:['arch07-span-ae7a693c1c1a.xlsx','D1',47,40],
  iteration:['arch07-iteration-5c87d71efed6.xlsx','E1',false,true,'#NUM!','0.9921875'],
  date1900:['arch07-date1900-974f909fdd51.xlsx','D1',60,61,'1900-02-29','1900-03-01'],
  date1904:['arch07-date1904-75b61a2c3089.xlsx','D1',60,61,'1904-03-01','1904-03-02'],
};
const [name,address,initial,changed,firstText,lastText]=cases[key];
export const workbookEventFixtures=[name];

export async function checkWorkbookEvents(ctx) {
  const {until,evaluate,ui,gridValue,pressEnter,host,activeDocument,hit,call,valueOf}=ctx;
  const grid='.worksheet-grid:not([hidden])';
  let firstDocument;
  const painted=async()=>{
    const {revision}=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(revision))),
      'committed workbook revision is on screen');
  };
  const tabPoint=async (label,fraction=.5)=>{
    const selector='.worksheet-tab[aria-label='+JSON.stringify(label)+']';
    return evaluate(`(()=>{
      const box=${ui(selector)}.getBoundingClientRect();
      return {x:box.left+box.width*${fraction},y:box.top+box.height*.5};
    })()`);
  };
  await checkSessionDesktop(ctx,{
    name,surface:grid,initial,changed,
    async show(expected){
      await painted();
      firstDocument??=await activeDocument();
      const automaticReload=key==='iteration' && await activeDocument()!==firstDocument;
      // At this column width General fits seven significant digits. The
      // second pass is compacted for display only. Check the exact AST below.
      const text=automaticReload?'0.9960938':(expected===changed?lastText:firstText)??String(expected);
      console.log(key,expected,await gridValue('Data',address));
      await gridValue('Data',address,text);
      await gridValue('Data','B1','418');
      if(key==='span'){
        await gridValue('Data','E1','12');
        const order=expected===changed?['Data','West','Center']:['Data','Center','West'];
        assert.deepEqual(await evaluate("Array.from(document.querySelectorAll('.worksheet-tabs .worksheet-tab'),t=>t.getAttribute('aria-label'))"),order);
      }
      if(key==='iteration')await gridValue('Data','F1',expected===changed?'0':'#NUM!');
    },
    async query(read){
      const overview=(await read({})).content.xlsx.items;
      const sheetId=overview.find(v=>v.name==='Data').id;
      const query=(cell,id=sheetId)=>read({xlsx:{scope:'cell',sheetId:id,cell}});
      const reply=await query(address),point=reply.content.xlsx.cell;
      const value=key==='iteration'?typeof point.value==='number':point.value;
      const more={control:(await query('B1')).content.xlsx.cell};
      assert.equal(more.control.value,418);
      if(key==='span'){
        assert.deepEqual(overview.map(r=>r.name),['Data','Far East',...(value===changed?['West','Center']:['Center','West'])]);
        assert.equal(overview[1].id,'workbook:sheet:2');
        assert.equal(overview[1].state,'veryHidden');
        more.direct=(await query('E1')).content.xlsx.cell;
        assert.equal(more.direct.formula.text,"'Far East'!A1");
        assert.equal(more.direct.value,12);
        assert.equal(point.formula.text,"SUM('Far East:West'!A1)");
      }else if(key==='iteration'){
        // fullCalcOnLoad starts a fresh pass from the saved result. A first
        // step with a change of 1/256 is already within the 0.01 tolerance.
        const first=await activeDocument()===firstDocument;
        assert.equal(point.value,value?(first ? .9921875 : .99609375):'#NUM!');
        more.limit=(await query('F1')).content.xlsx.cell;
        assert.equal(more.limit.value,value===changed?0:'#NUM!');
        assert.equal(more.limit.formula.text,'1-F1');
      }else{
        assert.equal(overview[1].state,'veryHidden');
        more.hidden=(await query(address,overview[1].id)).content.xlsx.cell;
        assert.equal(more.hidden.value,60);
        assert.equal(more.hidden.formattedValue,firstText);
        assert.equal(point.formattedValue,value===changed?lastText:firstText);
      }
      return {reply,value,sheetId,overview,more};
    },
    async manual(){
      await painted();
      if(key==='iteration'){
        await hit('formula commands','.document-ribbon [role=tab][aria-label="公式"]');
        await hit('iteration settings','.document-ribbon button[aria-label="迭代计算"]');
        const form='.form-popover:not(.sheet-formula-steps)';
        await valueOf(form+' select[aria-label="启用循环计算"]','yes');
        await valueOf(form+' input[aria-label="最大迭代次数"]','12');
        await valueOf(form+' input[aria-label="最大变化量"]','0.01');
        return hit('apply iteration limit and tolerance',form+' button[type=submit]');
      }
      if(key==='span'){
        const from=await tabPoint('Center'),to=await tabPoint('West',.9);
        await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
        await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
        return call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
      }
      await pressEnter('.worksheet-formula > input:first-child',address);
      await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==='+JSON.stringify(address)),'select '+address);
      await pressEnter('.worksheet-formula-input',String(changed));
    },
    agent({sheetId,overview}){
      if(key==='iteration')return {kind:'workbook.setCalculation',iterate:true,iterationCount:12,iterationDelta:.01};
      if(key==='span')return {kind:'workbook.moveSheet',sheetId:overview.find(r=>r.name==='Center').id,position:3};
      return {kind:'sheet.setCell',sheet:sheetId,cell:address,value:changed};
    },
    compare(a,b){
      assert.deepEqual(a.overview,b.overview);
      assert.deepEqual(a.more,b.more);
    },
  });
}
