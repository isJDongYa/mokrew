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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {unzipSync,zipSync} from 'fflate';
import {createXlsxDocumentSession as open,createEmptyXlsxDocumentSession as blank} from '../xlsx-session.mjs';

const sample = process.env.MOKREW_XLSX_WHAT_IF_SAMPLES;
const sheet='workbook:sheet:1',name='table.xlsx',options={preview:false};
const set=(cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
const column={range:'B18:C20',orientation:'column',input1:'A18'};
const two={range:'D18:F20',orientation:'two',input1:'C2',input2:'A18'};
const parts='xl/worksheets/sheet1.xml';
const query=(session,scope,cell)=>session.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,cell}}).xlsx;
const values=(s,cells)=>cells.split(' ').map(c=>query(s,'cell',c).cell.value);

function specimen(hasTwo) {
  // Keep the same input cells for both constructed and externally saved tables.
  const s=blank(name,options);
  s.apply({kind:'document.batch',commands:[set('A18',3),set('B19',7),set('B20',9),formula('C18','A18*2'),set('C2',90),
    formula('D18','A18+C2'),set('D19',4),set('D20',7),set('E18',2),set('F18',5)]});
  for(const spec of hasTwo?[column,two]:[column]){
    s.apply({kind:'sheet.createWhatIfTable',sheetId:sheet,...spec});
  }
  const files=unzipSync(s.compile({mode:'full'}).bytes);
  s.close();
  if(hasTwo)files[parts]=Buffer.from(Buffer.from(files[parts]).toString().replace('dt2D="1" dtr="0"','dt2D="1" dtr="1"'));
  return zipSync(files);
}

function verify(s,hasTwo,changed) {
  assert.deepEqual(values(s,'A18 C2 C18 C19 C20'),changed?[15,4,30,16,18]:[3,90,6,14,18]);
  const info=query(s,'diagnostics').items.filter(d=>d.code==='XLSX_DATA_TABLE_IGNORED_DTR');
  assert.equal(info.length,hasTwo?1:0);
  if(hasTwo){
    assert.deepEqual(values(s,'D18 E19 F19 E20 F20'),changed?[19,12,19,9,16]:[93,6,9,9,12]);
    const {partPath,cell,range,input1,input2}=info[0];
    assert.deepEqual([partPath,cell,range,input1,input2],[parts,'E19','E19:F20','C2','A18']);
  }
}
for(const external of sample?[false,true]:[false])for(const hasTwo of [false,true]){
  const file=hasTwo?'after154b.xlsx':'after154a.xlsx';
  test((external?'External ':'generated ')+file+' recalculates after input and header edits, preserving table metadata',()=>{
    const data=external?readFileSync(join(sample,file)):specimen(hasTwo);
    const s=open(name,data,options);
    verify(s,hasTwo,false);
    s.apply({kind:'document.batch',commands:[set('A18',15),set('C2',4),set('B19',8),set('D19',10),set('F18',9)]});
    verify(s,hasTwo,true);
    s.undo();verify(s,hasTwo,false);s.redo();verify(s,hasTwo,true);
    for(const mode of ['incremental','full']){
      const raw=s.compile({mode}).bytes;
      const saved=open(name,raw,options);
      verify(saved,hasTwo,true);
      saved.apply({kind:'workbook.recalculate'});
      verify(saved,hasTwo,true);
      if(hasTwo)assert.match(Buffer.from(unzipSync(raw)[parts]).toString(),/<(?:\w+:)?f\b(?=[^>]*dt2D="1")(?=[^>]*dtr="1")[^>]*>/u);
      saved.close();
    }
    s.close();
  });
}

test('row input and two-dimensional tables preserve input order for asymmetric models and scenario changes',()=>{
  const s=blank(name,options);
  s.apply({kind:'document.batch',commands:[set('A18',3),set('C2',9),formula('D18','C2*10+A18'),set('D19',4),set('D20',7),
    set('E18',2),set('F18',5),set('E22',1),set('F22',3),formula('D23','C2*10+A18')]});
  for(const [name,a,c] of [['Original','3','9'],['Adjusted','6','12']])
    s.apply({kind:'sheet.saveWhatIfScenario',sheetId:sheet,name,inputs:[{reference:'A18',value:a},{reference:'C2',value:c}]});
  const scenario=name=>s.apply({kind:'sheet.applyWhatIfScenario',sheetId:sheet,name});
  scenario('Adjusted');assert.deepEqual(values(s,'A18 C2 D18'),[6,12,126]);
  scenario('Original');assert.deepEqual(values(s,'A18 C2 D18'),[3,9,93]);
  const row={range:'D22:F23',orientation:'row',input1:'C2'};
  for(const spec of [two,row])s.apply({kind:'sheet.createWhatIfTable',sheetId:sheet,...spec});
  const refs='E19 F19 E20 F20 E23 F23';
  assert.deepEqual(values(s,refs),[24,54,27,57,13,33]);
  scenario('Adjusted');
  s.undo();assert.deepEqual(values(s,refs),[24,54,27,57,13,33]);
  s.redo();assert.deepEqual(values(s,'A18 C2 D18'),[6,12,126]);
  assert.deepEqual(values(s,refs),[24,54,27,57,16,36]);
  const saved=open(name,s.save(),options);
  assert.deepEqual(values(saved,refs),[24,54,27,57,16,36]);
  assert.deepEqual(saved.readWorkbookView({view:'what-if',action:'scenarios',sheetId:sheet}).items.map(x=>x.name),['Original','Adjusted']);
  for(const ref of ['D18','D23'])assert.equal(query(saved,'cell',ref).cell.formula.text,'C2*10+A18');
  saved.close();s.close();
});

test('goal seek previews are read only, reject false candidates and verify by substitution before acceptance',()=>{
  const s=blank(name,options);
  s.apply({kind:'document.batch',commands:[set('A1',2),formula('B1','A1^2+2')]});
  const fields={sheetId:sheet,input:'A1',target:'B1',goal:20,minimum:0,maximum:10};
  const preview=extra=>s.readWorkbookView({view:'what-if',action:'seek',...fields,...extra});
  const result=preview();
  assert.equal(result.found,true);
  assert.ok(Math.abs(result.proposed**2+2-20)<1e-9);
  assert.ok(Math.abs(result.residual)<1e-9);
  // Dismissing the preview sends no apply command.
  assert.deepEqual(values(s,'A1 B1'),[2,6]);
  assert.equal(preview({goal:-20}).found,false);
  assert.deepEqual(values(s,'A1 B1'),[2,6]);
  const apply=proposed=>s.apply({kind:'sheet.applyGoalSeek',...fields,proposed});
  assert.throws(()=>apply(4),/重新预览/u);
  assert.deepEqual(values(s,'A1 B1'),[2,6]);
  apply(result.proposed);
  assert.ok(Math.abs(values(s,'B1')[0]-20)<1e-9);
  s.undo();assert.deepEqual(values(s,'A1 B1'),[2,6]);s.redo();
  const saved=open(name,s.save(),options);
  assert.ok(Math.abs(values(saved,'B1')[0]-20)<1e-9);
  saved.close();s.close();
});
