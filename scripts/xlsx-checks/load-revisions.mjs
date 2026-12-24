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
import { test } from 'node:test';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { documentCheck, installed, buildId } from '../document-check.mjs';
// Exercise the production format entry, its agent projections and real compiled packages.
import assert from 'node:assert/strict';
import { sha as hash } from '../xlsx-function-roundtrip.mjs';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {strFromU8,unzipSync} from 'fflate';

const { create } = await installed('growth.document.xlsx/dist/format.js');

test('Reopen recalculated, copied and moved cells and verify dependent values', async () => {
  const check=documentCheck('xlsx', 'load-revisions');
  const out=check.output, root=check.fixtures;
  const build=buildId();
  const first='workbook:sheet:1',second='workbook:sheet:2';
  const query=(s,cell,sheetId=first)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
  const set=(cell,value,sheet=first)=>({kind:'sheet.setCell',sheet,cell,value});
  const xml=(raw,part='xl/worksheets/sheet1.xml')=>strFromU8(unzipSync(raw,{filter:p=>p.name===part})[part]);
  const save=(name,object)=>writeFileSync(join(out,name+'.json'),JSON.stringify(object,null,2)+'\n');
  async function open(name,bytes,isolatedRead=false) {
    const format=create();
    await format.open({id:'book',path:join(out,name),name,bytes,history:[],cleanCursor:0,cursor:0,isolatedRead});
    return {s:format.get('book').native,close:()=>format.close('book')};
  }
  async function scenario(label,source,actions,observe,verify=()=>{}) {
    const name='arch07-input-'+source+'.xlsx',file=join(root,name),input=readFileSync(file);
    assert.ok(hash(input).startsWith(source));
    const report={name,build,original:hash(input),steps:[]};
    const {s,close}=await open(name,input);
    try {
      const step=phase=>{
        const value=observe(s,phase);
        report.steps.push({phase,value});
        return value;
      };
      const initial=step('open');
      assert.equal(hash(s.serialize()),hash(input),'unchanged source');
      for (const [title,command] of actions) {
        const before=observe(s);
        assert.ok(s.apply(command).changed,title);
        const after=step(title);
        assert.ok(s.undo());
        assert.deepEqual(step(title+'-undo'),before);
        assert.ok(s.redo());
        assert.deepEqual(step(title+'-redo'),after);
      }
      const raw=s.serialize();
      assert.notEqual(hash(raw),report.original);
      writeFileSync(join(out,label+'.xlsx'),raw);
      report.output=hash(raw);
      const {s:again,close:finish}=await open(name,readFileSync(join(out,label+'.xlsx')));
      try {
        const current=observe(again,'reopen');
        report.steps.push({phase:'reopen',value:current});
        verify({s,again,input,raw,report,initial,current});
        assert.ok(again.apply(set('M1',89)).changed);
        assert.equal(query(again,'M1').value,89);
        assert.ok(again.undo());
        assert.deepEqual(observe(again),current);
        assert.equal(hash(readFileSync(file)),report.original);
      } finally {finish()}
      save(label,report);
      console.log('Verified',label,report.output);
    } finally {close()}
  }
  const small='2c48c867e20f',large='b5c6407dfdfe';
  const values=(s,...addresses)=>addresses.map(ref=>{
    const c=query(s,ref);
    return {ref,kind:c.valueKind,value:c.value,display:c.formattedValue,expression:c.formulaForms?.effective};
  });
  {
    const name='arch07-input-'+small+'.xlsx',input=readFileSync(join(root,name));
    const {s,close}=await open(name,input,true);
    try{
      const stale=xml(input).match(/<v>9876<\/v>/gu);
      assert.equal(stale.length,917);
      const expected={B1:3,C1:-5,D1:-3,E1:1,F1:-1,G1:64,H1:9035};
      for(let i=3;i<=132;i++){
        const a=i-2;
        for(const [offset,n] of [a+4,2*a,(i===24?3:2)*a,37,7*a,a+4,Math.floor(100*a/8+0.5)/100].entries())
          expected['BCDEFGH'[offset]+i]=n;
      }
      const rows=Object.entries(expected).map(([ref,n])=>{
        const c=query(s,ref);
        assert.equal(c.value,n,ref);
        assert.equal(c.valueKind,'number',ref);
        assert.equal(c.resultSource,'calculated',ref);
        assert.equal(c.calculationIssue,undefined,ref);
        return {ref,expected:n,actual:c.value,kind:c.valueKind,source:c.resultSource,expression:c.formulaForms.effective};
      });
      assert.equal(rows.length,917);
      assert.equal(hash(s.serialize()),hash(input));
      save('load',{build,name,original:hash(input),stale:stale.length,rows});
    }finally{close()}
    await scenario('calc',small,[['zero',set('A1',0)]],s=>values(s,'A1','B1','C1','H1'),({raw,current,report})=>{
      assert.deepEqual(current.map(c=>c.value),[0,'#DIV/0!',-.25,8515]);
      assert.equal(current[1].kind,'error');
      assert.deepEqual(current,report.steps.at(-2).value);
      assert.match(xml(raw),/<c [^>]*r="B1"[^>]*t="e"[^>]*>[^]*?<v>#DIV\/0!<\/v>/u);
    });
  }
  await scenario('round',small,[['negative',set('A3',-1)],
    ['format',{kind:'sheet.setRangeStyle',sheetId:first,range:'H3:H132',style:{numberFormat:'0.0000'}}]],
    s=>values(s,'A3','H3','H4'),({current,initial,report})=>{
      assert.equal(initial[1].value,.13);
      assert.equal(report.steps[1].value[1].value,-.13);
      assert.equal(current[1].value,-.13);
      assert.equal(current[1].display,'-0.1300');
      assert.equal(current[2].display,'0.2500');
    });
  const copy=(range,destinationCell)=>({kind:'sheet.copyRange',sourceSheetId:first,destinationSheetId:first,range,destinationCell,paste:'all'});
  await scenario('copy',small,[['right',copy('B3:G3','J3')],['down',copy('J3:O3','J5')]],
    s=>values(s,'B3','G3','J3','O3','J5','O5'),({current,report})=>{
      assert.deepEqual(current.map(c=>c.expression),['A3+$A$1','$A3+A$1','I3+$A$1','$A3+I$1','I5+$A$1','$A5+I$1']);
      assert.deepEqual(current,report.steps.at(-2).value);
    });
  await scenario('cross',large,[['move',{kind:'workbook.moveSheet',sheetId:second,position:0}],
    ['rename',{kind:'workbook.renameSheet',sheetId:second,name:'New Rates'}]],
    s=>({order:s.ast().workbook.sheets.map(sh=>[sh.id,sh.name]),cell:values(s,'B3','C3')}),({current,report})=>{
      assert.deepEqual(current.order,[[second,'New Rates'],[first,'Data']]);
      assert.equal(current.cell[1].expression,"B3*'New Rates'!$B$1");
      assert.equal(current.cell[1].value,1254);
      assert.equal(report.steps[1].value.cell[1].expression,'B3*Rates!$B$1');
    });
  await scenario('threshold',large,[['boundary',set('A1',500)],['above',set('A1',501)]],
    s=>values(s,'A1','C1','D1','E1'),({report,current})=>{
      for(const step of report.steps) {
        const [a,c,d,e]=step.value.map(v=>v.value);
        assert.equal(c,(a+1)*3);
        assert.equal(d,a>500?c:-c);
        assert.ok(Math.abs(e-(a===417?-99:1/(a-417)))<1e-15);
        assert.ok(step.value.every(c=>c.kind==='number'));
      }
      assert.equal(current[0].value,501);
    });
  await scenario('rate',large,[['raise',set('B1',7,second)]],
    s=>values(s,'C1','D1','F1','C3','C16002','D16002'),({current,report})=>{
      assert.equal(current[0].value,2926);
      assert.deepEqual(current,report.steps.at(-2).value);
      assert.equal(current[2].value,(417*16000+16000*16001/2)*7);
    });
  // Read the saved XML in a separate implementation, including cells off screen.
  execFileSync(process.env.MOKREW_XMLSCHEMA_PYTHON ?? 'python3',
    [fileURLToPath(new URL('./verify-formula-cache.py', import.meta.url)), out, build], { stdio: 'inherit' });
});
