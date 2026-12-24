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

// The editor and the tool operate on independent branches of the same live revision.
const cases={
  shrink:['A1',3,1],
  indirect:['A4','A3','A2'],
  distant:['Z1048576',null,31],
  circle:['H1',null,'#NUM!','Other!A1+1'],
  regroup:['D24',66,44,'A24*2'],
  offline:['B5',14,24],
};
const key=process.env.MOKREW_XLSX_LINKED??'shrink';
const name=key==='regroup'?'arch07-regroup-a7209fe0405e.xlsx':
  key==='offline'?'xlsx-94-offline-formulas.xlsx':'arch07-linked-240889f1e97c.xlsx';
const page=key==='regroup'?'Results':key==='offline'?'Intake Ledger':'Data';
export const linkedFixtures=[name];

export async function checkLinked(ctx) {
  const {until,evaluate,ui,gridValue,pressEnter}=ctx;
  const [address,initial,changed,formula]=cases[key];
  const select=async cell=>{
    const {revision}=await ctx.host.runtime.dispatch('document.status',{id:await ctx.activeDocument()});
    await until(()=>evaluate(ui('.worksheet-grid:not([hidden])')+'?.dataset.documentRevision==='+JSON.stringify(String(revision))),
      'paint the committed revision before changing the active cell');
    await pressEnter('.worksheet-formula > input:first-child',cell);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell==='+JSON.stringify(cell)),'select '+cell);
  };
  const dependent=edited=>{
    if(key==='regroup')return {D23:42,D25:46};
    if(key==='offline')return {F2:27.625,F8:edited?36:26};
    const size=key==='shrink' && edited?1:3;
    return {B1:size+1,C1:(size+1)*2,D1:key==='indirect'&&edited?17:9,E1:1,F1:size===3?6:1,
      G1:key==='distant'&&edited?33:2,I1:74};
  };
  await checkSessionDesktop(ctx,{
    name,surface:'.worksheet-grid:not([hidden])',initial,changed,
    async show(value){
      if(key==='regroup'||key==='distant')await select(address);
      await gridValue(page,address,String(value??''));
      if(key==='distant')await select('A1');
      for(const [cell,expected]of Object.entries(dependent(value===changed)))
        await gridValue(page,cell,String(expected));
    },
    async query(read){
      const sheetId=(await read({})).content.xlsx.items.find(s=>s.name===page).id;
      const query=cell=>read({xlsx:{scope:'cell',sheetId,cell}});
      const reply=await query(address);
      const value=reply.content.xlsx.cell.value;
      const controls={};
      const expected=dependent(value===changed);
      for(const ref of Object.keys(expected)){
        const point=await query(ref);
        assert.equal(reply.document.revision,point.document.revision);
        controls[ref]=point.content.xlsx.cell;
        assert.equal(controls[ref].value,expected[ref],ref);
      }
      if(controls.I1){
        assert.equal(controls.I1.calculationIssue?.state,'cached');
        assert.equal(controls.I1.formulaForms.stored,'_xlfn.DEMONSTRATE(A1,"7")');
      }
      if(key==='offline')assert.equal(controls.F2.calculationIssue?.code,'#BLOCKED!');
      if(key==='shrink'){
        const tail=(await query('E3')).content.xlsx.cell;
        assert.equal(tail.value,value===3?3:null);
        assert.equal(tail.formulaMembership?.masterCell,value===3?'E1':undefined);
        controls.E3=tail;
      }
      if(formula && value===changed) assert.equal(reply.content.xlsx.cell.formulaForms.effective,formula);
      return {reply,value,sheetId,controls};
    },
    async manual(){
      await until(()=>evaluate('Boolean('+ui('.worksheet-formula-input:not([readonly]):not(:disabled)')+')'),'enter sheet editing');
      await select(address);
      await pressEnter('.worksheet-formula-input',formula?'='+formula:String(changed));
    },
    agent:({sheetId})=>({kind:'sheet.setCell',sheet:sheetId,cell:address,value:formula?null:changed,
      ...(formula?{formula:{kind:'normal',text:formula}}:{})}),
    compare(a,b){
      assert.deepEqual(a.controls,b.controls);
      assert.deepEqual(a.reply.content.xlsx.cell.formula,b.reply.content.xlsx.cell.formula);
    },
  });
}
