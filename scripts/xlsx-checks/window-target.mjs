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
import { documentCheck, installed, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { sha as digest } from '../xlsx-function-roundtrip.mjs';
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
const { create } = await installed('growth.document.xlsx/dist/format.js');
import {unzipSync,strFromU8} from 'fflate';

test('Preserve worksheet display windows for an explicit presentation target', async () => {
  const check=documentCheck('xlsx', 'window-target');
  const out=check.output,name='arch07-X417-73b932fb.xlsx';
  const fixture=join(check.fixtures,name);
  const input=readFileSync(fixture),sheet='workbook:sheet:1',id='sheet';
  const target={product:'desktop-sheets',version:'12.1.29182',platform:'macos',language:'zh-CN',fonts:'local',purpose:'display'};
  const base={...target,product:'standard'};
  const file={name,original:digest(input),build:buildId(),runs:[]};
  const format=create();
  const formula=(cell,text)=>({kind:'sheet.setCell',cell,sheet,value:null,formula:{kind:'normal',text}});
  const pane={kind:'sheet.setViewState',sheetId:sheet,workbookViewId:0,
    pane:{state:'frozen',xSplit:1,ySplit:2,topLeftCell:'M19',activePane:'bottomRight'},
    selections:[{pane:'bottomRight',activeCell:'M19',ranges:['M19']}]};
  const query=(target,options={})=>format.project(id,{view:'grid',sheet,rowStart:1,columnStart:1,rowCount:21,columnCount:15,target,...options});
  const decide=target=>format.project(id,{view:'document-policy',target});
  const open=async bytes=>{
    await format.open({id,path:join(out,name),name,bytes,history:[],cursor:0,cleanCursor:0});
    return format.get(id).native;
  };
  const step=async(doc,label)=>{
    const root=doc.ast(),state=doc.state(),before=doc.serialize(),receipt=doc.outputReceipt();
    const saved=()=>root.worksheets.get(sheet).cells.filter(v=>['D1','E1'].includes(v.reference)).map(v=>[v.reference,v.formula.text,v.content]);
    const formulas=saved(),checks=[
      [base,false],[base,true],[target,false],[target,true],[base,false],[{...target,version:'next'},false],
      [{...target,language:'en-US'},false],[{...target,platform:'linux'},false],[target,false],[{...target,fonts:'changed'},false],
    ];
    const first=await query(undefined);
    assert.ok(!first.window);
    const baseline=first.rows.flatMap(r=>r.cells).map(({compatibility,...rest})=>rest);
    const entries=[];
    for(const [t,hit]of checks){
      const p=await query(t),w=p.window,cells=p.rows.flatMap(r=>r.cells);
      assert.equal(w.cacheHit,hit);
      assert.deepEqual(w.target,t);
      assert.equal(w.calculation,root.workbook.calculation.mode);
      assert.equal(w.references,root.workbook.calculation.referenceMode);
      assert.equal(w.pending,root.workbook.calculation.calculationCompleted===false);
      assert.equal(w.calculateOnSave,root.workbook.calculation.calculateOnSave);
      const issues=cells.filter(c=>c.compatibility).map(c=>[c.ref,c.compatibility.map(i=>i.risk)]);
      assert.deepEqual(issues.map(t=>t[0]),t===target||t.fonts==='changed'?['D1','E1']:[]);
      const rules=await decide(t);
      assert.equal(rules.decisions.find(r=>r.rule==='functions').behavior,w.functions);
      assert.deepEqual(cells.map(({compatibility,...rest})=>rest),baseline);
      assert.deepEqual(w.position.panes.map(p=>[p.name,p.column,p.row]),[
        ['topLeft',1,1],['topRight',13,1],['bottomLeft',1,19],['bottomRight',13,19]]);
      assert.equal(w.position.active,'bottomRight');
      assert.ok(w.position.panes[3].x>0&&w.position.panes[3].y>0);
      if(entries.length)assert.deepEqual(w.position,entries[0].window.position);
      entries.push({window:structuredClone(w),issues,decisions:rules.decisions});
      w.position.panes[3].x=-100;
      assert.equal(doc.ast(),root);
      assert.deepEqual(doc.state(),state);
      assert.deepEqual(saved(),formulas);
      assert.deepEqual(doc.outputReceipt(),receipt);
    }
    const shifted=await query(target,{rowStart:12,columnStart:8});
    assert.equal(shifted.window.cacheHit,false);
    assert.ok(shifted.window.position.bounds.x>0&&shifted.window.position.bounds.y>0);
    const again=await query(target,{rowStart:12,columnStart:8});
    assert.equal(again.window.cacheHit,true);
    await assert.rejects(query({...target,purpose:'compatible-copy'}));
    await assert.rejects(query({...target,version:''}));
    const bytes=doc.serialize();
    assert.equal(digest(bytes),digest(before));
    const xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.match(xml,/ERF\.PRECISE\(1\)/u);
    assert.match(xml,/FORMULATEXT\(D1\)/u);
    assert.match(xml,/topLeftCell="M19"/u);
    assert.deepEqual(doc.state(),state);
    assert.equal(doc.ast(),root);
    writeFileSync(join(out,label+'.xlsx'),bytes);
    file.runs.push({label,entries,shifted:shifted.window,state,formulas,before:digest(before),after:digest(bytes)});
    return bytes;
  };
  let doc=await open(input);
  try{
    doc.apply({kind:'document.batch',commands:[formula('D1','ERF.PRECISE(1)'),formula('E1','FORMULATEXT(D1)'),pane]});
    assert.ok(doc.undo()&&doc.redo());
    const bytes=await step(doc,'auto');
    doc.apply({kind:'workbook.setCalculation',mode:'manual'});
    doc.apply({kind:'workbook.setCalculation',referenceMode:'R1C1'});
    doc.apply({kind:'sheet.setCell',sheet,cell:'A1',value:97});
    assert.equal((await query(target,{rowStart:12,columnStart:8})).window.cacheHit,false);
    await step(doc,'manual');
    await format.close(id);
    doc=await open(bytes);
    assert.equal(doc.state().dirty,false);
    await step(doc,'cold');
    assert.equal(digest(readFileSync(fixture)),file.original);
    writeFileSync(join(out,'target.json'),JSON.stringify(file,null,2)+'\n');
    console.log('Verified spreadsheet display windows',file.runs.map(c=>[c.label,c.entries.length,c.after]));
  }finally{await format.close(id)}
});
