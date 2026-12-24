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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve,sep} from 'node:path';
import {batch,blank,formula,open,range,read,recalc,round,set,sha,sheet} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'information-functions');
// ECMA-376-1 §18.17.7.34, 110, 168, 185, 224 and MS-XLSX §2.2.3.

const file='information.xlsx',settings={preview:false};
const output=checkFiles.output + '/report.json';
const report={};
const bad='#VALUE!',ref='#REF!',na='#N/A';
const cases=rows=>rows.map(([expr,value],i)=>['H'+(i+1),expr,value]);
const install=(s,rows)=>batch(s,...rows.map(([cell,expr])=>formula(cell,expr)));

test('CELL categories and blanks, ISREF versus ISFORMULA, error-carrying and literal cells',()=>{
  const s=blank(file,settings);
  const examples=(value,type,hasFormula)=>cases([
    ['CELL("address",A2:B4)','$A$2'],['CELL("contents",A2:B4)',value],['CELL("CoL",B3)',2],['CELL("row",B3)',3],
    ['CELL("type",A2)',type],['CELL("type",B2)','l'],['CELL("type",C2)','b'],['CELL("prefix",B2)',"'"],
    ['CELL("contents",C2)',0],['CELL("protect",A2)',1],['CELL("width",A2)',8],['CELL("filename",A2)',''],
    ['CELL("format",B3)','F2'],['CELL("color",B3)',0],['CELL("parentheses",B3)',0],['CELL("bad",B3)',bad],
    ['CELL("address",23)',bad],['CELL()',bad],['CELL("row",A1,B1)',bad],
    ['ISREF(A2)',true],['ISREF(C2)',true],['ISREF(B1:B3)',true],['ISREF("A2")',false],['ISREF(#REF!)',false],
    ['ISREF(NA())',false],['ISREF(OFFSET(B3,-1,0))',true],['ISREF(INDIRECT("A2"))',true],
    ['ISREF(INDEX(A2:B3,1,2))',true],['ISREF(5)',false],['ISREF(A1,B2)',bad],['ISREF()',bad],
    ['_xlfn.ISFORMULA(A2)',hasFormula],['_xlfn.ISFORMULA(B2)',false],['_xlfn.ISFORMULA(C2)',false],
    ['_xlfn.ISFORMULA(C3)',true],['_xlfn.ISFORMULA(C4)',true],['_xlfn.ISFORMULA(23)',bad],
    ['_xlfn.ISFORMULA()',bad],['_xlfn.ISFORMULA(#REF!)',ref],
    ['ISBLANK(C2)',true],['ISBLANK(C3)',false],['CELL("contents",C3)',''],['CELL("contents",C4)','#DIV/0!'],
  ]);
  try{
    batch(s,range('A2',[[2,'=1+1'],[3,4]]),formula('C3','""'),formula('C4','1/0'),
      {kind:'sheet.setRangeStyle',sheetId:sheet,range:'B3',style:{numberFormat:'0.00'}});
    install(s,examples(2,'v',false));
    report.cells=[];
    for(const [edit,value,type,flag] of [[set('A2',2),2,'v',false],[formula('A2','1+1'),2,'v',true],
      [set('A2','=1+1'),'=1+1','l',false],[set('A2',null),0,'b',false],[set('A2',2),2,'v',false]]){
      s.apply(edit);
      report.cells.push({edit,...round(s,file,settings,examples(value,type,flag))});
    }
  }finally{s.close()}
});

test('CELL format changes refresh before saving, with a separate manual calculation pass',()=>{
  const s=blank(file,settings);
  const format=code=>({kind:'sheet.setRangeStyle',sheetId:sheet,range:'B3',style:{numberFormat:code}});
  const checks=(code,width,mode)=>cases([
    ['CELL("format",B3)',code],['CELL("width",B3)',width],
    ['H1&"/"&H2',code+'/'+width],['INFO("recalc")',mode],
  ]);
  try{
    s.apply(set('B3',4));
    install(s,checks('G',8,'Automatic'));
    assert.equal(read(s,'H3').value,'G/8');
    s.apply(format('0.00'));
    assert.equal(read(s,'H3').value,'F2/8');
    assert.equal(read(s,'B3').formattedValue,'4.00');
    s.apply({kind:'sheet.setColumnProperties',sheetId:sheet,min:2,max:2,width:16});
    assert.equal(read(s,'H3').value,'F2/16');
    // The first open must already have the new value, without a recalc request.
    for(const mode of ['incremental','full']){
      const saved=open(file,s.compile({mode}).bytes,settings);
      try{assert.equal(read(saved,'H3').value,'F2/16')}finally{saved.close()}
    }
    report.format=[round(s,file,settings,checks('F2',16,'Automatic'))];
    s.apply({kind:'workbook.setCalculation',mode:'manual'});
    s.apply(format('0%'));
    const pending=read(s,'H1');
    assert.equal(pending.value,'F2');
    assert.equal(pending.calculationIssue?.state,'cached');
    report.manual={cached:pending.value,issue:pending.calculationIssue};
    report.format.push(round(s,file,settings,checks('P0',16,'Manual')));
    s.apply({kind:'workbook.setCalculation',mode:'auto'});
    s.apply(format('0.00'));
    assert.equal(read(s,'H3').value,'F2/16');
    report.format.push(round(s,file,settings,checks('F2',16,'Automatic')));
  }finally{s.close()}
});

test('CELL without a recent edit reads the active frozen quadrant after reopen',()=>{
  const s=blank(file,settings);
  try{
    s.apply(formula('H1','CELL("address")'));
    s.apply({kind:'sheet.setViewState',sheetId:sheet,workbookViewId:0,
      pane:{state:'frozen',xSplit:2,ySplit:3,activePane:'bottomRight',topLeftCell:'C4'},
      selections:[{pane:'topLeft',activeCell:'A1',ranges:['A1']},{pane:'bottomRight',activeCell:'D7',ranges:['D7']}]});
    for(const mode of ['incremental','full']){
      const reopened=open(file,s.compile({mode}).bytes,settings);
      try{
        recalc(reopened);
        assert.equal(read(reopened,'H1').value,'$D$7');
      }finally{reopened.close()}
    }
  }finally{s.close()}
});

test('omitting CELL reference uses the most recent scalar edit',()=>{
  const s=blank(file,settings);
  try{
    batch(s,formula('H1','CELL("address")'),formula('H2','CELL("contents")'));
    report.recent=[];
    for(const [cell,value,address] of [['A3',11,'$A$3'],['B4',4,'$B$4'],['A3',9,'$A$3']]){
      s.apply(set(cell,value));
      recalc(s);
      const row=[read(s,'H1').value,read(s,'H2').value];
      assert.deepEqual(row,[address,value]);
      report.recent.push(row);
    }
  }finally{s.close()}
});

test('all eight ERROR.TYPE codes, error propagation, NA and omitted LAMBDA arguments',()=>{
  const s=blank(file,settings);
  const codes=['#NULL!','#DIV/0!','#VALUE!','#REF!','#NAME?','#NUM!','#N/A','#GETTING_DATA'];
  const examples=(code,missing)=>cases([
    ['ERROR.TYPE(A1)',code],['ERROR.TYPE(1/0)',2],['ERROR.TYPE(NA())',7],['ERROR.TYPE("'+na+'")',na],
    ['ERROR.TYPE(123)',na],['ERROR.TYPE()',bad],['ERROR.TYPE(A1,A2)',bad],
    ...codes.map((v,i)=>['ERROR.TYPE('+v+')',i+1]),
    ['NA()',na],['ISNA(NA())',true],['NA(1)',bad],['IF(ISNA(NA()),"T","F")','T'],['IF(B1,NA(),7)',missing?na:7],
    ['_xlfn.LAMBDA(_xlpm.xx,_xlpm.yy,_xlfn.ISOMITTED(_xlpm.yy))(1,)',true],
    ['_xlfn.LAMBDA(_xlpm.xx,_xlpm.yy,_xlfn.ISOMITTED(_xlpm.yy))(1,"")',false],
    ['_xlfn.LAMBDA(_xlpm.xx,_xlpm.yy,_xlfn.ISOMITTED(_xlpm.yy))(1,C1)',false],
    ['_xlfn.LAMBDA(_xlpm.xx,_xlpm.yy,IF(_xlfn.ISOMITTED(_xlpm.yy),_xlpm.xx,_xlpm.xx+_xlpm.yy))(B2,)',missing?13:21],
    ['_xlfn.LAMBDA(_xlpm.xx,_xlpm.yy,IF(_xlfn.ISOMITTED(_xlpm.yy),_xlpm.xx,_xlpm.xx+_xlpm.yy))(B2,5)',missing?18:26],
    ['_xlfn.ISOMITTED()',bad],['_xlfn.ISOMITTED(1,2)',bad],
  ]);
  try{
    install(s,examples(2,true).map(([r,text])=>[r,text.replaceAll('_xlpm.','')]));
    report.errors=[];
    for(const [expr,code,missing] of [['1/0',2,true],['NA()',7,false],['1/0',2,true]]){
      batch(s,formula('A1',expr),set('B1',missing),set('B2',missing?13:21));
      report.errors.push({expr,missing,...round(s,file,settings,examples(code,missing))});
    }
  }finally{s.close()}
});

test('SHEET and SHEETS recalculate across insertion, hidden worksheets and a changed 3-D span',()=>{
  const s=blank(file,settings);
  const examples=(total,target)=>cases([
    ['_xlfn.SHEET()',1],['_xlfn.SHEETS()',total],['_xlfn.SHEET("target")',target],['_xlfn.SHEET(Target!B1)',target],
    ['_xlfn.SHEETS(Sheet1:Target!B1)',target],['_xlfn.SHEETS(Target!A1:B3)',1],['INFO("numfile")',total],
    ['_xlfn.SHEET("absent")',na],['_xlfn.SHEET(Missing!A1)',ref],['_xlfn.SHEETS(Missing!A1)',ref],
    ['_xlfn.SHEET(#REF!)',ref],['_xlfn.SHEETS(#REF!)',ref],['_xlfn.SHEETS("Sheet1")',ref],['_xlfn.SHEETS(1)',ref],
    ['_xlfn.SHEETS(A1,A2)',bad],['_xlfn.SHEET(A1,A2)',bad],
  ]);
  try{
    s.apply({kind:'workbook.addSheet',name:'Target'});
    install(s,examples(2,2));
    report.sheets=[];
    for(const [edit,total,target] of [[null,2,2],[{kind:'workbook.addSheet',name:'Third'},3,2],
      [{kind:'workbook.setSheetState',sheetId:'workbook:sheet:2',state:'hidden'},3,2],
      [{kind:'workbook.moveSheet',sheetId:'workbook:sheet:3',position:1},3,3],
      [{kind:'workbook.moveSheet',sheetId:'workbook:sheet:3',position:2},3,2]]){
      if(edit)s.apply(edit);
      report.sheets.push({edit,...round(s,file,settings,examples(total,target))});
    }
  }finally{s.close()}
});

test('INFO uses the authorized environment, local origin and recalculation mode',()=>{
  const path=sep+'audit'+sep;
  const environment={documentPath:path+file,release:'fixture-release',openWorksheetCount:()=>4};
  const opts={...settings,formulaEnvironment:environment};
  const s=blank(file,opts);
  const system=process.platform==='darwin'?'macintosh':process.platform==='win32'?'pcdos':process.platform;
  const examples=value=>cases([
    ['INFO(A1)',value],['INFO("rEcALc")','Automatic'],['INFO("origin")','$A:$A$1'],['INFO("numfile")',4],
    ['INFO("directory")',path],['CELL("filename",A2)',path+'[information.xlsx]Sheet1'],['INFO("release")','fixture-release'],
    ['INFO("system")',system],['INFO("other")',bad],['INFO(1)',bad],['INFO()',bad],['INFO(A1,A2)',bad],
    ['LEN(INFO("osversion"))>0',true],['INFO("memavail")>=0',true],['INFO("memused")>0',true],['INFO("totmem")>0',true],
  ]);
  try{
    install(s,examples('fixture-release'));
    report.environment=[];
    for(const [key,value] of [['release','fixture-release'],['numfile',4],['release','fixture-release']]){
      s.apply(set('A1',key));
      report.environment.push({key,...round(s,file,opts,examples(value))});
    }
  }finally{s.close()}
});

test('restricted metadata and STOCKHISTORY stay unavailable without a supplied result',()=>{
  const s=blank(file,settings);
  const rows=cases([['INFO("system")',null],['INFO("directory")',null],['INFO("release")',null],
    ['_xlfn.STOCKHISTORY("LOCAL",44440)',null],['CELL("filename",A2)','']]);
  try{
    install(s,rows);
    const verify=t=>{
      for(const [r] of rows.slice(0,4)){
        const c=read(t,r);
        assert.equal(c.resultSource,'missing');
        assert.equal(c.calculationIssue?.state,'pending');
        assert.equal(c.calculationIssue?.code,'#BLOCKED!');
      }
      assert.deepEqual(read(t,'H4').providers,[{name:'STOCKHISTORY',source:'blocked',status:'disabled',network:false}]);
    };
    s.apply(set('C22',42));
    report.restricted=round(s,file,settings,rows,verify);
    report.restricted.diagnostics=rows.slice(0,4).map(([r])=>read(s,r).calculationIssue);
    report.restricted.providers=read(s,'H4').providers;
  }finally{s.close()}
});

test('STOCKHISTORY retains an imported value and its offline diagnostic after an unrelated edit',()=>{
  const path=resolve(checkFiles.fixtures,'xlsx-94-offline-formulas.xlsx');
  const bytes=readFileSync(path),s=open(path,bytes,settings);
  try{
    const expr='INDEX(_xlfn.STOCKHISTORY("MSFT",DATE(2025,1,2),DATE(2025,1,2),0,0,1),1,1)';
    const verify=t=>{
      const c=read(t,'F5');
      assert.equal(c.formula.text,expr);
      assert.equal(c.value,424.32);
      assert.equal(c.resultSource,'part-cache');
      assert.equal(c.calculationIssue.code,'#BLOCKED!');
      assert.equal(c.calculationIssue.state,'cached');
      assert.deepEqual(c.providers,[{name:'STOCKHISTORY',source:'blocked',status:'disabled',network:false}]);
    };
    verify(s);
    s.apply(set('K30','local note'));
    report.cached={source:sha(bytes),...round(s,path,settings,[['F5',expr,424.32]],t=>{
      verify(t);
      assert.equal(read(t,'K30').value,'local note');
    }),diagnostic:read(s,'F5').calculationIssue,providers:read(s,'F5').providers};
  }finally{s.close()}
});
after(()=>{if(output&&report.format?.length===3&&report.recent?.length===3&&report.cached&&report.restricted&&report.environment?.length===3&&report.sheets?.length===5&&report.errors?.length===3&&report.cells?.length===5)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
