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
const { createXlsxDocumentSession: open,createEmptyXlsxDocumentSession: blank } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { planAdvancedSplit } = await installed('growth.document.xlsx/dist/ui/sheet-advanced-split.js');
const { sheetFormulaTools } = await installed('growth.document.xlsx/dist/ui/sheet-formula-tools.js');
const { planFormulaTool,lookupHeaders } = await installed('growth.document.xlsx/dist/ui/sheet-formula-plan.js');
const t=zh=>zh,name='local-tools.xlsx',sheet='workbook:sheet:1',options={preview:false};
const set=(startCell,values)=>({kind:'sheet.setRange',sheet,startCell,values});
const read=s=>r=>s.readWorkbookView(r);
const plan=(s,request)=>planFormulaTool(read(s),sheet,request,t);
const run=(s,commands)=>s.apply(commands.length===1?commands[0]:{kind:'document.batch',commands});
const cell=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
const values=(s,refs)=>refs.split(' ').map(ref=>cell(s,ref)?.value??null);
const base=()=>{
  const s=blank(name,options);
  run(s,[set('A2',[
    ['K1',90,'Red','2+3',45292,45295],['K2',80,'Blue','3*4',45292,45299],
    ['K3',80,'Red','(2+3)*4',45292,45323],['K4',60,'Blue','18/3',45292,45352],
  ])]);
  return s;
};
function roundTrip(s,verify) {
  verify(s);
  for(const mode of ['incremental','full']){
    const saved=open(name,s.compile({mode}).bytes,options);
    saved.apply({kind:'workbook.recalculate'});verify(saved);saved.close();
  }
  s.close();
}

test('Local formula menu exposes seven distinct commands',()=>{
  assert.deepEqual(sheetFormulaTools({label:([zh])=>zh}).map(item=>item.label),
    ['条件判断','条件统计','算式求值','合并内容','计算日期差','计算排名','查找录入']);
});
test('V001 ordered rules generate live row-relative IF formulas, preserving boundary decisions',async()=>{
  const s=base(),range='B2:B5';
  const request={kind:'condition',range,target:'I2',rules:[{range,op:'=',value:'80',result:'YES'}],fallback:'NO'};
  const output=await plan(s,request);
  assert.equal(output.preview[1][1],'=IF(B3=80,"YES","NO")');
  run(s,output.commands);
  run(s,[set('G2',[[59],[60],[80],[90]])]);
  const more=await plan(s,{...request,range:'G2:G5',target:'J2',rules:[
    {range:'G2:G5',op:'>=',value:'80',result:'A"B'},{range:'G2:G5',op:'>=',value:'60',result:'Pass'}]});
  run(s,more.commands);
  roundTrip(s,reopened=>{
    assert.deepEqual(values(reopened,'I2 I3 I4 I5'),['NO','YES','YES','NO']);
    assert.deepEqual(values(reopened,'J2 J3 J4 J5'),['NO','Pass','A"B','A"B']);
    run(reopened,[set('G2',[[60]])]);
    assert.equal(cell(reopened,'J2').value,'Pass');reopened.undo();
  });
});
test('V002 SUMIFS, COUNTIFS and AVERAGEIFS retain conditions and write exactly one cell',async()=>{
  const s=base();
  const request={kind:'stats',range:'B2:B5',target:'M8',rules:[{range:'C2:C5',op:'=',value:'Red'}]};
  run(s,(await plan(s,request)).commands);
  run(s,(await plan(s,{...request,option:'average',target:'N8'})).commands);
  run(s,[set('B10',Array.from({length:18},(_,i)=>[i%3===0?'North Pier':'Other',i]))]);
  const rules=[{range:'B10:B27',op:'=',value:'North Pier'}];
  run(s,(await plan(s,{...request,range:'C10:C27',rules,target:'O8'})).commands);
  run(s,(await plan(s,{...request,range:'B10:B27',rules,target:'P8',option:'count'})).commands);
  run(s,(await plan(s,{...request,range:'B10:B27',rules:[...rules,{range:'C10:C27',op:'>',value:'6'}],target:'Q8',option:'count'})).commands);
  roundTrip(s,saved=>assert.deepEqual(values(saved,'M8 M9 N8 O8 P8 Q8'),[170,null,85,45,6,3]));
});
test('V003 arithmetic expressions use the formula parser, reject references and calls and support all three destinations',async()=>{
  const s=base(),request={kind:'evaluate',range:'D2:D5',target:'K8'};
  run(s,(await plan(s,request)).commands);
  run(s,[set('D6',[['1/0'],['(2+3'],['B2+1'],['HYPERLINK("https://invalid")']])]);
  const bad=await plan(s,{...request,range:'D6:D9',target:'M8'});
  assert.equal(bad.warnings.length,4);
  run(s,bad.commands);
  run(s,(await plan(s,{...request,mode:'overwrite'})).commands);
  assert.deepEqual(values(s,'D2 D3 D4 D5'),[5,12,20,6]);
  s.undo();
  run(s,(await plan(s,{...request,mode:'insert'})).commands);
  assert.deepEqual(values(s,'D2 E2 F2'),['2+3',5,45292]);
  s.undo();
  await assert.rejects(plan(s,{...request,target:'D3'}),/覆盖源数据/u);
  roundTrip(s,saved=>{
    assert.deepEqual(values(saved,'K8 K9 K10 K11'),[5,12,20,6]);
    assert.deepEqual(values(saved,'D2 D3 D4 D5'),['2+3','3*4','(2+3)*4','18/3']);
    assert.deepEqual(values(saved,'M8 M9 M10 M11'),['#DIV/0!','无效算式','无效算式','无效算式']);
  });
});
test('V004 combine contents by row, column or entire area without merging cells',async()=>{
  const s=base(),request={kind:'join',range:'A2:B5',target:'K2'};
  run(s,(await plan(s,request)).commands);
  for(const [option,target] of [['row','L2'],['column','M2'],['all','N2']])
    run(s,(await plan(s,{...request,range:'A2:B3',option,target,separator:'/'})).commands);
  roundTrip(s,saved=>assert.deepEqual(values(saved,'A2 B2 K2 K3 K4 K5 L2 L3 M2 M3 N2'),
    ['K1',90,'K190','K280','K380','K460','K1/90','K2/80','K1/K2','90/80','K1/90/K2/80']));
});
test('V005 date difference retains actual serials and diagnoses reversed dates and invalid calendar entries',async()=>{
  const s=base();
  run(s,[set('E6',[['2024/02/28','2024/02/29'],['2024/03/01','2024/02/29'],['2023/02/29','2023/03/01']])]);
  const request={kind:'interval',range:'E2:E8',second:'F2:F8',target:'L2'};
  const result=await plan(s,request);
  assert.equal(result.warnings.length,2);
  run(s,result.commands);
  run(s,(await plan(s,{...request,option:'months',target:'M2'})).commands);
  roundTrip(s,saved=>assert.deepEqual(values(saved,'L2 L3 L4 L5 L6 L7 L8 E5 M4 M5'),[3,7,31,60,1,'结束日期早于开始日期','日期无效',45292,1,2]));
});
test('X01 removed helper rejects stale actions before reading any data and leaves leading zeros intact',async()=>{
  const s=base();
  const original='000001000002000003';
  run(s,[set('G20',[[original]])]);
  await assert.rejects(planFormulaTool(()=>assert.fail('retired operation read source data'),sheet,
    {kind:'identity',range:'G20',target:'I20'},t),/不支持的便捷公式操作/u);
  const split=await planAdvancedSplit(read(s),sheet,{mode:'fixed',range:'G20',target:'I20',width:6},t);
  assert.deepEqual(values(s,'G20 I20 J20 K20'),[original,null,null,null]);
  run(s,split.commands);
  roundTrip(s,saved=>assert.deepEqual(values(saved,'G20 I20 J20 K20'),[original,'000001','000002','000003']));
});
test('V007 ascending, descending and dense rankings with adjacent ties',async()=>{
  const s=base(),request={kind:'rank',range:'B2:B5',target:'I8'};
  run(s,(await plan(s,request)).commands);
  run(s,[set('B2',[[90],[85],[85],[80]])]);
  run(s,(await plan(s,{...request,target:'J8',mode:'dense'})).commands);
  run(s,(await plan(s,{...request,target:'K8',option:'asc'})).commands);
  roundTrip(s,saved=>assert.deepEqual(values(saved,'I8 I9 I10 I11 J8 J9 J10 J11 K8 K9 K10 K11'),[1,2,2,4,1,2,2,3,4,2,2,1]));
});
test('V008 match two tables, report duplicate and missing keys, skip occupied cells unless explicitly replaced',async()=>{
  const s=base(),range='A8:B12',second='D8:E12';
  run(s,[set('A8',[['Key','Label'],['K1','One'],['K2','Two'],['K3','Three'],['K4','Four']]),
    set('D8',[['Key','Label'],['K2','Old'],['K1',null],['K4',null],['K9',null]])]);
  const headers=await lookupHeaders(read(s),sheet,[range,second],t);
  assert.deepEqual(headers.map(area=>area.map(col=>col.column)),[['A','B'],['D','E']]);
  const request={kind:'lookup',range,second,columns:[0,1,0,1]};
  assert.equal((await plan(s,request)).written,2);
  run(s,[set('A11',[['K1']])]);
  const ambiguous=await plan(s,request);
  assert.equal(ambiguous.written,1);assert.match(ambiguous.warnings.join(''),/重复键.*K1.*未匹配.*K9/u);
  s.undo();
  const result=await plan(s,{...request,mode:'replace'});
  assert.equal(result.written,3);
  run(s,result.commands);
  roundTrip(s,saved=>assert.deepEqual(values(saved,'E8 E9 E10 E11 E12'),['Label','Two','One','Four',null]));
});
