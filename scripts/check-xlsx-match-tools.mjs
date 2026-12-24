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
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { planSheetMatch,sheetMatchTools } = await installed('growth.document.xlsx/dist/ui/sheet-match-tools.js');

const name='match.xlsx',options={preview:false},sheet='workbook:sheet:1',second='workbook:sheet:2',zh=cn=>cn;
const read=s=>fields=>s.readWorkbookView(fields);
const set=(s,startCell,values,id=sheet)=>s.apply({kind:'sheet.setRange',sheet:id,startCell,values});
const plan=(s,req={})=>planSheetMatch(read(s),sheet,{first:'A1:B5',second:'G8:H12',...req},zh);
const apply=(s,result)=>s.apply({kind:'document.batch',commands:result.commands});
const sheets=s=>s.ast().workbook.sheets;
const values=(s,refs,sheetId=sheets(s).at(-1).id)=>refs.split(' ').map(cell=>
  read(s)({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell?.value??null);
function roundTrip(s,verify){
  verify(s);
  for(const mode of ['incremental','full']){
    const saved=open(name,s.compile({mode}).bytes,options);
    saved.apply({kind:'workbook.recalculate'});verify(saved);saved.close();
  }
  s.close();
}

test('V013 two disjoint areas match shuffled keys, append Units, and create one undoable new worksheet',async()=>{
  const s=blank(name,options);
  assert.equal(sheetMatchTools({label:([cn])=>cn}).label,'按相同列内容匹配两表数据');
  set(s,'A1',[['Key','Score'],['K1',90],['K2',80],['K3',80],['K4',60]]);
  set(s,'G8',[['Key','Units'],['K3',13],['K1',11],['K4',14],['K2',12]]);
  s.apply({kind:'workbook.addSheet',name:'Notes'});
  const result=await plan(s,{first:'=Sheet1!$A$1:$B$5',second:'=Sheet1!$G$8:$H$12'});
  assert.equal(result.matched,4);assert.deepEqual(result.warnings,[]);
  assert.deepEqual(result.values,[['Key','Score','Units'],['K1',90,11],['K2',80,12],['K3',80,13],['K4',60,14]]);
  assert.equal(sheets(s).length,2);
  apply(s,result);s.undo();assert.equal(sheets(s).length,2);s.redo();
  roundTrip(s,saved=>{
    assert.equal(sheets(saved).at(-1).name,'Sheet3');
    assert.deepEqual(values(saved,'A1 B1 C1 A2 C2 C3 C4 C5'),['Key','Score','Units','K1',11,12,13,14]);
    assert.deepEqual(values(saved,'G9 H9 B2 B3',sheet),['K3',13,90,80]);
  });
});

test('V013 non-first keys in both tables, duplicate and empty keys, missing rows, header collisions, exact long identifiers',async()=>{
  const s=blank(name,options);
  const a='12345678901234561',b='12345678901234562';
  set(s,'A1',[['Score','Key'],[90,a],[80,b],[70,'Unknown'],[60,''],[50,a]]);
  set(s,'G8',[['Score','Units','Key'],['first',13,a],['other',11,b],['last',14,a],['orphan',12,'X'],['blank',55,'']]);
  const request={first:'A1:B6',second:'G8:I13'};
  const skip=await plan(s,request);
  assert.deepEqual([skip.left,skip.right],[1,2]);
  assert.deepEqual(skip.values[0],['Score','Key','Score_2','Units']);
  assert.equal(skip.matched,1);assert.deepEqual(skip.values[1],[90,a,null,null]);
  for(const expected of ['同名字段','空键','区域 1 · 重复键','区域 2 · 重复键','未匹配','多余行'])
    assert.ok(skip.warnings.some(w=>w.includes(expected)),expected);
  const first=await plan(s,{...request,duplicates:'first'});
  assert.deepEqual(first.values[1],[90,a,'first',13]);
  const last=await plan(s,{...request,duplicates:'last',name:'Results'});
  assert.equal(last.matched,3);
  apply(s,last);
  roundTrip(s,saved=>{
    assert.deepEqual(values(saved,'B2 C2 D2 B3 D3 D4 D5 D6'),[a,'last',14,b,11,null,null,14]);
  });
});

test('V013 cross-sheet qualified names, multiple common fields, manual key pairing and stale input detection',async()=>{
  const s=blank(name,options);
  set(s,'A1',[['ID','Name'],['001','Lucy'],['002','Lily'],['003','Sam']]);
  s.apply({kind:'workbook.addSheet',name:"Other's data"});
  set(s,'B2',[['ID','Name','Age'],['001','Lucy',10],['002','Tom',15],['003','Sam',12]],second);
  const req={first:'A1:B4',second:"='Other''s data'!B2:D5"};
  const explicit=await plan(s,{...req,left:1,right:1});
  assert.equal(explicit.matched,2);
  const combined=await plan(s,{...req,common:true});
  assert.deepEqual(combined.values,[['ID','Name','Age'],['001','Lucy',10],['002','Lily',null],['003','Sam',12]]);
  await assert.rejects(plan(s,{...req,name:'sheet1'}),/不重复/u);
  await assert.rejects(plan(s,{...req,second:'A1'}),/标题/u);
  await assert.rejects(plan(s,{...req,second:'Missing!A1:C4'}),/找不到/u);
  let changed=false;
  await assert.rejects(planSheetMatch(async query=>{
    if(query.view==='foreign-clipboard'&&!changed){changed=true;set(s,'B2',[['Revised']])}
    return read(s)(query);
  },sheet,req,zh));
  assert.equal(sheets(s).length,2);s.close();
});
