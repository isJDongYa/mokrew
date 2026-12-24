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
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {lookupRows,xlsxLookupSheets} from '../xlsx-lookup-cases.mjs';
import {singleRtd,tripleRtd,rtdFixture,rtdFeedFile,feedFor,firstValues,updatedValues} from '../check-xlsx-rtd.mjs';
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {batch,blank,formula,open,range,read,roundMatrices,set,sha,sheet} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'lookup-functions');
// Local lookup/reference functions. No network, external Excel or file converters.

const settings={preview:false}, report={}, output=checkFiles.output + '/report.json';
const bad='#VALUE!',ref='#REF!',na='#N/A',div='#DIV/0!';
const column=(cases,letter='N')=>cases.map(([expr,value],i)=>[letter+(i+1),expr,value]);
const install=(s,cases)=>batch(s,...cases.map(([r,expr])=>formula(r,expr)));
const run=(s,cases,matrices,extra,options=settings)=>roundMatrices(s,file,options,cases,matrices,extra);
function scenario(name,fn,options=settings){
  test(name,()=>{const s=blank(file,options);try{fn(s)}finally{s.close()}});
}

const file='lookup.xlsx';
const fixture=name=>readFileSync(resolve(checkFiles.fixtures,name));
const data=[[1,'a',10,'x'],[2,'b',20,'y'],[2,'c',30,'y'],[5,'d',40,'x'],[8,'z',50,'y']];

scenario('exact, approximate, duplicates, wildcards, unsorted keys, invalid modes and bounds',s=>{
  const cases=column([
    ['_xlfn.XLOOKUP(,G1:G3,H1:H3)','blank'],['_xlfn.XLOOKUP(0,G1:G3,H1:H3)','zero'],
    ['VLOOKUP(2,A1:B5,2,FALSE)','b'],['VLOOKUP(2,A1:B5,2)','c'],['VLOOKUP(3,A1:B5,2,TRUE)','c'],
    ['VLOOKUP(0,A1:B5,2)',na],['VLOOKUP(3,A1:B5,2,FALSE)',na],['VLOOKUP(2,A1:B5,0)',bad],['VLOOKUP(2,A1:B5,3)',ref],
    ['VLOOKUP(2,{4,42;2,21;1,9},2,FALSE)',21],['VLOOKUP("A?C",{"aBc",8;"ace",7},2,0)',8],
    ['HLOOKUP(2,A8:E9,2,FALSE)','b'],['HLOOKUP(2,A8:E9,2)','c'],['HLOOKUP(3,A8:E9,2,TRUE)','c'],
    ['HLOOKUP(0,A8:E9,2)',na],['HLOOKUP(3,A8:E9,2,FALSE)',na],['HLOOKUP(2,A8:E9,0)',bad],['HLOOKUP(2,A8:E9,3)',ref],
    ['HLOOKUP(2,{4,2,1;42,21,9},2,FALSE)',21],['HLOOKUP("abc*",{"abc","def";1,2},2,FALSE)',1],
    ['LOOKUP(2,A1:A5,B1:B5)','c'],['LOOKUP(3,A1:A5,B1:B5)','c'],['LOOKUP(2,A8:E9)','c'],
    ['LOOKUP(3,A1:B5)','c'],['LOOKUP(5,{1,2,4,9})',4],['LOOKUP("bump",{"a",1;"b",2;"c",3})',2],
    ['LOOKUP(1,A1:A5,B1:B4)',na],['LOOKUP(0,A1:B5)',na],['LOOKUP(9,A1:A5)',8],
    ['MATCH(2,A1:A5,0)',2],['MATCH(2,A1:A5)',3],['MATCH(4,A1:A5)',3],['MATCH(4,{9,8,6,2,1},-1)',3],
    ['MATCH(2,{3,2,8},0)',2],['MATCH(2,{1,2},2)','#NUM!'],['MATCH(0,A1:A5)',na],
    ['MATCH("a~*b",{"ab","a*b"},0)',2],['MATCH("B",B1:B5,0)',2],['MATCH(2,A1:B5,0)',na],
    ['_xlfn.XMATCH(2,A1:A5)',2],['_xlfn.XMATCH(2,A1:A5,0,-1)',3],['_xlfn.XMATCH(3,{7,1,2,9},-1)',3],
    ['_xlfn.XMATCH(3,{7,1,2,9},1)',1],['_xlfn.XMATCH(4,{1,3,5,8},1,2)',3],['_xlfn.XMATCH(3,{8,5,3,1},0,-2)',3],
    ['_xlfn.XMATCH("*B",{"ab","b","a"},2,-1)',2],['_xlfn.XMATCH(6,A1:A5)',na],
    ['_xlfn.XMATCH(3,A1:A5,8)',bad],['_xlfn.XMATCH(3,A1:A5,0,0)',bad],
    ['_xlfn.XLOOKUP(2,A1:A5,B1:B5)','b'],['_xlfn.XLOOKUP(2,A1:A5,B1:B5,,0,-1)','c'],
    ['_xlfn.XLOOKUP(3,A1:A5,B1:B5)',na],['_xlfn.XLOOKUP(3,A1:A5,B1:B5,"miss")','miss'],
    ['_xlfn.XLOOKUP(2,A1:A5,B1:B5,1/0)','b'],['_xlfn.XLOOKUP(4,{7,1,2,9},{70,10,20,90},,-1)',20],
    ['_xlfn.XLOOKUP(4,{7,1,2,9},{70,10,20,90},,1)',70],['_xlfn.XLOOKUP("B*",B1:B5,A1:A5,,2)',2],
    ['_xlfn.XLOOKUP(5,A1:A5,B1:B5,,0,2)','d'],['_xlfn.XLOOKUP(5,{9,5,1},{90,50,10},,0,-2)',50],
    ['_xlfn.XLOOKUP(2,A1:A5,B1:B3)',bad],['_xlfn.XLOOKUP(1,A1:A5,B1:B5,,3)',bad],
    ['_xlfn.XLOOKUP(1,A1:A5,B1:B5,,0,0)',bad],['_xlfn.XLOOKUP(1/0,A1:A5,B1:B5)',div],
    ['HLOOKUP(2,A8:E9)',bad],['VLOOKUP(2,A1:B5)',bad],['LOOKUP(1)',bad],['MATCH(2)',bad],
    ['_xlfn.XLOOKUP(1,A1:A5)',bad],['_xlfn.XMATCH(1)',bad]
  ]);
  batch(s,range('A1',data),range('A8',[data.map(r=>r[0]),data.map(r=>r[1])]),range('G1',[[0,'zero'],[null,'blank'],[1,'one']]));
  install(s,cases);
  report.matching=run(s,cases);
});

scenario('addressing, omitted axes, error classes and noncontiguous references',s=>{
  batch(s,range('A1',data));
  const cases=column([
    ['ROW()',1],['COLUMN()',14],['ROW(A3)',3],['COLUMN(C1)',3],
    ['ROWS(A1:C4)',4],['COLUMNS(A1:C4)',3],['ROWS({1,2;3,4})',2],['COLUMNS({1,2,3})',3],
    ['ROWS((A1,C3))','#NULL!'],['COLUMNS((A1,C3))','#NULL!'],['ROW((A1,C3))',ref],['COLUMN((A1,C3))',ref],
    ['ROW(A1,B2)',bad],['COLUMN(A1,B2)',bad],['ROWS()',bad],['COLUMNS()',bad],
    ['ADDRESS(3,2)','$B$3'],['ADDRESS(3,2,2)','B$3'],['ADDRESS(3,2,3)','$B3'],['ADDRESS(3,2,4)','B3'],
    ['ADDRESS(2,3,2,FALSE,"My Data")',"'My Data'!R2C[3]"],['ADDRESS(2,4,4,FALSE)','R[2]C[4]'],
    ['ADDRESS(1048576,16384)','$XFD$1048576'],['ADDRESS(0,1)','#NUM!'],['ADDRESS(1,16385)','#NUM!'],
    ['ADDRESS(1,1,5)','#NUM!'],['ADDRESS(2)',bad],['ADDRESS(1/0,2)',div],
    ['AREAS(A1:B5)',1],['AREAS((A1:A3,C1:D4,A5))',3],['AREAS(A1 C2)','#NULL!'],['AREAS(2)',bad],['AREAS()',bad],
    ['CHOOSE(2.9,7,9)',9],['CHOOSE(1,42,1/0)',42],['CHOOSE(3,7,9)',bad],['CHOOSE(0,7,9)',bad],
    ['CHOOSE(1)',bad],['CHOOSE(1/0,1,2)',div],['ISREF(CHOOSE(2,1,A3))',true],
    ['INDEX({1,2;3,4},2,1)',3],['SUM(INDEX({1,2;3,4},0,2))',6],['INDEX({1,2;3,4},3,1)',ref],
    ['INDEX(A1:C5,3,2)','c'],['INDEX(A1:C5,6,1)',ref],['SUM(INDEX(A1:C5,,3))',150],
    ['INDEX((A1:A5,C1:C5),2,1,2)',20],['INDEX((A1:A5,C1:C5),1,1,3)',ref],
    ['ISREF(INDEX({1,2;3,4},1,1))',false],['ISREF(INDEX((B1:B3,A1:A3),2,1,2))',true],
    ['ROW(INDEX((B1:B3,A1:A3),2,1,2))',2],['COLUMNS(INDEX(A1:C5,2,0))',3],['INDEX(A1)',bad],
    ['INDIRECT("R2C2",FALSE)','b'],['INDIRECT("A3")',2],['INDIRECT("XFE1")',ref],['INDIRECT("=A1")',ref],
    ['INDIRECT("no-such-address")',ref],['INDIRECT()',bad],['SUM(INDIRECT("C1:C5"))',150],
    ['OFFSET(A1,2,0)',2],['SUM(OFFSET(A1,1,2,3))',90],['ROWS(OFFSET(A1:B5,0,1))',5],
    ['OFFSET(A1,-1,0)',ref],['OFFSET(A1,0,-1)',ref],['OFFSET(A1,0,0,0,1)',bad],
    ['OFFSET((A1,C3),1,1)',bad],['OFFSET(A1,1)',bad],['OFFSET(A1,1/0,1)',div],
    ['HYPERLINK("#B3","local")','local'],['HYPERLINK("doc.xlsx")','doc.xlsx'],['HYPERLINK("#A1",1/0)',div],
    ['HYPERLINK()',bad],['_xlfn.FORMULATEXT(H1)',na],['_xlfn.FORMULATEXT()',bad],
    ['GETPIVOTDATA("Amount",A1)',ref],['GETPIVOTDATA("Amount")',bad],['GETPIVOTDATA("Amount",A1,"Port")',bad]
  ]);
  install(s,cases);
  report.addressing=run(s,cases);
});

scenario('changing a lookup key and a reference selector, including preserved reference identity',s=>{
  batch(s,range('A1',data),range('A8',[data.map(r=>r[0]),data.map(r=>r[1])]),set('F1',2),set('F2',2),
    formula('J1','A1+2'));
  const cases=(r,source)=>{
    const letter=r===2?'b':'d', addr='$B$'+r;
    return column([
      ['ADDRESS(F1,2)',addr],['AREAS(CHOOSE(F1/2,A1,(A1,C3)))',r/2],['CHOOSE(F1/2,"b","d")',letter],
      ['ROW(OFFSET(A1,F1-1,0))',r],['COLUMN(OFFSET(A1,0,F1-1))',r],
      ['ROWS(OFFSET(A1,0,0,F1,1))',r],['COLUMNS(OFFSET(A1,0,0,1,F1))',r],
      ['INDEX(B1:B5,F1)',letter],['INDEX({10;20;30;40;50},F1)',10*r],
      ['INDEX((B1:B5,C1:C5),F1,1,F1/2)',r===2?'b':40],
      ['INDIRECT(ADDRESS(F1,2))',letter],['ROW(INDIRECT(ADDRESS(F1,2)))',r],
      ['OFFSET(A1,F1-1,1)',letter],['SUM(OFFSET(C1,0,0,F1))',r===2?30:100],
      ['ISREF(OFFSET(A1,F1-1,1))',true],['ISREF(INDIRECT(ADDRESS(F1,2)))',true],
      ['ISREF(INDEX(A1:D5,F1,2))',true],['COLUMN(INDEX(A1:D5,1,F1))',r],
      ['VLOOKUP(F2,A1:B5,2,FALSE)',letter],['HLOOKUP(F2,A8:E9,2,FALSE)',letter],
      ['LOOKUP(F2,A1:A5,B1:B5)',r===2?'c':'d'],['LOOKUP(F2,A8:E9)',r===2?'c':'d'],
      ['MATCH(F2,A1:A5,0)',r],['_xlfn.XMATCH(F2,A1:A5)',r],
      ['_xlfn.XLOOKUP(F2,A1:A5,B1:B5)',letter],['ISREF(_xlfn.XLOOKUP(F2,A1:A5,B1:B5))',true],
      ['ROW(_xlfn.XLOOKUP(F2,A1:A5,B1:B5))',r],['COLUMNS(_xlfn.XLOOKUP(F2,A1:A5,B1:D5))',3],
      ['COLUMN(_xlfn.XLOOKUP(F2,A8:E8,A8:E9))',r],['ROW(CHOOSE(F1/2,B2,B4))',r],
      ['HYPERLINK("#"&ADDRESS(F1,2),INDEX(B1:B5,F1))',letter],['_xlfn.FORMULATEXT(J1)',source],
      ['_xlfn.FORMULATEXT(J1:J2)',source]
    ]);
  };
  install(s,cases(2,'=A1+2'));
  report.edits=[];
  for(const [r,source] of [[2,'=A1+2'],[4,'=1/0'],[4,na],[2,'=A1+2']]){
    if(report.edits.length)batch(s,set('F1',r),set('F2',r===2?2:5),source===na?set('J1',8):formula('J1',source.slice(1)));
    const record=run(s,cases(r,source),{},t=>{
      assert.equal(read(t,'J1').value,source===na?8:source==='=1/0'?div:3);
      const view=t.readWorkbookView({view:'grid',sheet,rowStart:31,rowCount:1,columnStart:14,columnCount:1});
      const target=view.rows[0].cells[0].hyperlink;
      assert.equal(target?.kind,'internal');
      assert.equal(target.location,'$B$'+r);
    },{preview:true});
    report.edits.push({r,source,...record});
  }
},{preview:true});

scenario('rectangular and vector results, ordinary versus explicit array formula owners',s=>{
  const cases=value=>[
    ['E1','TRANSPOSE(A1:A3)',1], ['E4','TRANSPOSE(A1:B3)',1], ['E8','TRANSPOSE(A1:B3)',1],
    ['E12','CHOOSE({1,2},B1:B3,A1:A3)','a'], ['E16','COLUMN(A1:C1)',1],['E18','ROW(A1:A3)',1],
    ['E22','INDEX(A1:B3,0,1)',1], ['E26','INDEX({1,2;3,4},0,2)',2],
    ['E29','_xlfn.XLOOKUP(A2,A1:A3,A1:C3)',value], ['E31','_xlfn.XLOOKUP(A2,D38:F38,D38:F39)',value],
    ['E34','TRANSPOSE({1,#N/A;3,4})',1],['E40','TRANSPOSE(A1:A3)',1],['E42','TRANSPOSE(A1:A3)',1],
    ['E44','TRANSPOSE()',bad],['E45','TRANSPOSE(A1,A2)',bad]
  ];
  const plan={E4:'E4:G5',E8:'E8:G9',E12:'E12:F14',E16:'E16:G16',E18:'E18:E20',E22:'E22:E24',
    E26:'E26:E27',E29:'E29:G29',E31:'E31:E32',E34:'E34:F35',E40:'E40:G40',E42:'E42:G42'};
  const kind=r=>['E4','E12','E16','E22','E40'].includes(r)?'array':'dynamicArray';
  batch(s,range('A1',[[1,'a','x'],[2,'b','x'],[3,'a','y']]),range('D38',[[1,2,3],['a','b','c']]),
    ...cases(2).map(([r,expr])=>!plan[r]
      ? {kind:'sheet.setTypedCell',sheetId:sheet,cell:r,content:{kind:'blank'},formula:{kind:'normal',text:expr}}
      : !['E29','E31'].includes(r)?{...set(r,null),formula:{kind:kind(r),text:expr,range:kind(r)==='dynamicArray'?r:plan[r]}}:formula(r,expr)));
  report.arrays=[];
  for(const value of [2,7,2]){
    if(report.arrays.length)batch(s,set('A2',value),set('E38',value));
    const transpose=[[1,value,3],['a','b','a']];
    const record=run(s,cases(value),{
      E1:[[1,null,null]],E4:transpose,E8:transpose,E12:[['a',1],['b',value],['a',3]],E16:[[1,2,3]],E18:[[1],[2],[3]],
      E22:[[1],[value],[3]],E26:[[2],[4]],E29:[[value,'b','x']],E31:[[value],['b']],E34:[[1,3],[na,4]],E40:[[1,value,3]],E42:[[1,value,3]]
    },t=>{
      assert.equal(read(t,'E1').formula.kind,'normal');
      for(const [r,rect] of Object.entries(plan))assert.deepEqual([read(t,r).formula.kind,read(t,r).formula.range],[kind(r),rect],r);
    });
    report.arrays.push({value,...record});
  }
});

test('GETPIVOTDATA with an actual pivot, item restriction and cache refresh',()=>{
  const src=fixture('xlsx-117-shared-harbor-pivot.xlsx');
  const s=open(file,src,settings), id='workbook:sheet:2';
  try{
    const cases=delta=>[
      ['Z1','GETPIVOTDATA("Amount",A3)',210+delta,id],
      ['Z2','GETPIVOTDATA("Amount",A3,"Port","North")',80+delta,id],
      ['Z3','GETPIVOTDATA("Amount",B4,"Port","South")',130,id],
      ['Z4','GETPIVOTDATA("Amount",A3,"Port","Missing")',ref,id],
      ['Z5','GETPIVOTDATA("Missing",A3)',ref,id],
      ['Z6','GETPIVOTDATA("Amount",A3,"Missing","North")',ref,id],
      ['Z7','GETPIVOTDATA("Amount",A12)',ref,id]
    ];
    batch(s,...cases(0).map(([r,text])=>({...formula(r,text),sheet:id})));
    const pivotId=s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'objects',sheetId:id}}).xlsx.items.find(o=>o.kind==='pivot').id;
    report.pivot={source:sha(src),checks:[]};
    for(const delta of [0,7,0]){
      if(report.pivot.checks.length)batch(s,set('D2',10+delta),{kind:'sheet.refreshPivotCache',sheetId:id,pivotId,sourceRange:'A1:E7'});
      report.pivot.checks.push({delta,...run(s,cases(delta),{},t=>{
        const rows=t.ast().workbook.advancedData.pivotCacheDefinitions[0].records.rows;
        assert.equal(rows[0][3],10+delta);
        assert.equal(rows.reduce((a,r)=>a+r[3],0),210+delta);
        assert.equal(read(t,'A12',id).value,'Retain this unrelated report note');
      })});
    }
  }finally{s.close()}
});

test('RTD explicitly supplied local data, updates, disconnection and stale caches',()=>{
  const raw=fixture(rtdFixture), s=open(file,raw,settings);
  try{
    const feed=fixture(rtdFeedFile).toString(), live=payload=>s.readWorkbookView({view:'rtd-feed',connection:'proof',payload});
    const cases=arr=>[['D4',singleRtd,arr[0]],['D5',tripleRtd,arr[0]],['D6','SUM(D5:F5)',arr.reduce((a,v)=>a+v,0)],
      ['D7','RTD("stockprice.rtd","NASD","UNKNOWN")',na],['D8','RTD("foreign.rtd","NASD","MSFT")','#NAME?']];
    const disabled=t=>{
      const c=read(t,'D4');
      assert.equal(c.providers?.[0]?.network,false);
      assert.equal(c.providers[0].status,'missing-source');
      assert.equal(c.calculationIssue?.code,'#BLOCKED!');
      assert.equal(c.calculationIssue.state,'cached');
      return c.calculationIssue;
    };
    report.rtd={source:sha(raw),missing:disabled(s),checks:[]};
    s.apply(formula('D5',tripleRtd));
    for(const values of [firstValues,updatedValues,firstValues]){
      const payload=report.rtd.checks.length?feedFor(values):feed;
      assert.equal(live(payload).connected,true);
      assert.throws(()=>live('{invalid'),SyntaxError);
      s.apply({kind:'workbook.captureRtd',payload});
      assert.equal(live(null).connected,false);
      const stale=disabled(s);
      const roundTrip=run(s,cases(values),{D5:[values]},disabled);
      report.rtd.checks.push({values,stale,...roundTrip});
    }
  }finally{s.close()}
});

scenario('IMAGE preserves the stored spelling and display cache, never supplies stale input',s=>{
  const expr='_xlfn.IMAGE(A1,"sample",3,24,32)';
  const cases=[
    ['B1',expr,'saved display'],['C1','B1&"!"',null],['C2','IFERROR(B1,"fallback")',null],
    ['B3','_xlfn.IMAGE()',bad],['B4','_xlfn.IMAGE(1)',bad],['B5','_xlfn.IMAGE(A1,2)',bad],
    ['B6','_xlfn.IMAGE(A1,,4)',bad],['B7','_xlfn.IMAGE(A1,,3)',bad],
    ['B8','_xlfn.IMAGE(A1,,3,0,4)',bad],['B9','_xlfn.IMAGE(A1,,1,20)',bad],
    ['B10','_xlfn.IMAGE(A1,,3,,14)',null],['B11','_xlfn.IMAGE(A1)',null],
    ['B12','_xlfn.IMAGE(A1,,,,,1)',bad],['B13','_xlfn.IMAGE(1/0)',div]
  ];
  const url=n=>'https://example.invalid/asset-'+n+'.png';
  batch(s,set('A1',url(1)),...cases.map(([cell,text])=>({...formula(cell,text),value:cell==='B1'?'saved display':null})));
  report.image=[];
  for(const n of [1,2,1]){
    if(report.image.length)s.apply(set('A1',url(n)));
    const check=t=>{
      assert.equal(read(t,'A1').value,url(n));
      const c=read(t,'B1');
      assert.equal(c.calculationIssue?.state,'cached');
      assert.equal(c.calculationIssue.code,'#BLOCKED!');
      assert.deepEqual(c.providers,[{name:'IMAGE',source:'blocked',status:'disabled',network:false}]);
      for(const r of ['B10','B11','C1','C2']){
        const issue=read(t,r).calculationIssue;
        assert.equal(issue?.state,'pending',r);
        assert.equal(issue.code,'#BLOCKED!',r);
        if(r.startsWith('C'))assert.equal(issue.dependency,'Sheet1!B1');
      }
      return {cache:c.calculationIssue,providers:c.providers,dependent:read(t,'C2').calculationIssue};
    };
    report.image.push({n,...run(s,cases,{},check),...check(s)});
  }
});

scenario('ENTITY scalar, shaped fields, duplicate case-insensitive names, nested and blank fields',s=>{
  const fields=[['Name','Ada'],['Team','Design'],['Size',3],['Vacancy',null]];
  batch(s,range('A1',fields));
  const pairs=n=>Array.from({length:n},(_,i)=>'"key'+i+'",'+i).join(',');
  const cases=size=>[
    ['D1','_xlfn.ENTITY(B1,A1:A4,B1:B4)','Ada'],
    ['D2','_xlfn.ENTITY("Studio","Lead",D1,"Size",0,"size",B3,"Active",TRUE,5,"five")','Studio'],
    ['D3','_xlfn.ENTITY("Array","Series",{1,2,3})','Array'],
    ['D4','_xlfn.ENTITY("Explicit","empty","")','Explicit'],
    ...column([
      ['_xlfn.FIELDVALUE(D1,"TEAM")','Design'],['_xlfn.FIELDVALUE(D1,"Size")',size],
      ['_xlfn.FIELDVALUE(D1,"Vacancy")',0],['ISBLANK(_xlfn.FIELDVALUE(D1,"Vacancy"))',true],
      ['_xlfn.FIELDVALUE(D1,"Unavailable")','#FIELD!'],['_xlfn.FIELDVALUE(D2,"Size")',size],
      ['_xlfn.FIELDVALUE(D2,5)','five'],['_xlfn.FIELDVALUE(D2,"Active")',true],
      ['_xlfn.FIELDVALUE(_xlfn.FIELDVALUE(D2,"Lead"),"size")',size],
      ['SUM(_xlfn.FIELDVALUE(D3,"Series"))',6],['_xlfn.FIELDVALUE(D4,"empty")',''],
      ['ISBLANK(_xlfn.FIELDVALUE(D4,"empty"))',false],['_xlfn.VALUETOTEXT(D2)','Studio'],['"Lead "&D1',bad],
      ['_xlfn.FIELDVALUE(_xlfn.ENTITY("Inline","name","Sky"),"name")','Sky'],
      ['_xlfn.FIELDVALUE(B1,"Name")','#FIELD!'],['_xlfn.FIELDVALUE(D2)',bad],
      ['_xlfn.ENTITY("Shape",A1:A3,B1:B2)',bad],['_xlfn.ENTITY("Shape",A1:A2,A1:B1)',bad],
      ['_xlfn.ENTITY("Key","",1)',bad],['_xlfn.ENTITY("Key",REPT("X",256),2)',bad],
      ['_xlfn.ENTITY("Key",REPT("X",255),2)','Key'],['_xlfn.ENTITY("Missing")',bad],
      ['_xlfn.ENTITY("Missing","Name",1,"Team")',bad],['_xlfn.ENTITY("Max",'+pairs(126)+')','Max'],
      ['_xlfn.ENTITY("Too many",'+pairs(127)+')',bad],
    ]),
    ['E7','_xlfn.FIELDVALUE(D3,"Series")',1]
  ];
  batch(s,...cases(3).map(([r,expr])=>r==='E7'?{...set(r,null),formula:{kind:'dynamicArray',text:expr,range:'E7:G7'}}:formula(r,expr)));
  report.entity=[];
  for(const size of [3,5,3]){
    if(report.entity.length)s.apply(set('B3',size));
    report.entity.push({size,...run(s,cases(size),{E7:[[1,2,3]]})});
  }
});

test('FIELDVALUE on persisted, explicitly visible worksheet metadata with an empty string and hidden field',()=>{
  const raw=fixture('xlsx-67-soundings-extension-register.xlsx'), parts=unzipSync(raw);
  const entries=[['Height','d','17.25'],['Enabled','b','1'],['Empty','s',''],['Hidden','s','private']];
  for(const [part,end,body] of [
    ['structures','</s></rvStructures>',entries.map(([name,type])=>'<k n="'+name+'" t="'+type+'"/>')],
    ['values','</rv></rvData>',entries.map(([,,v])=>'<v>'+v+'</v>')],
    ['flags','</keyFlags>',entries.map(([name])=>'<key name="'+name+'"><flag name="ShowInDotNotation" value="'+(name==='Hidden'?0:1)+'"/></key>')]
  ]){
    const key='xl/richData/source-'+part+'.xml', text=strFromU8(parts[key]);
    assert.ok(text.includes(end));
    parts[key]=strToU8(text.replace(end,body.join('')+end));
  }
  const sample=zipSync(parts,{mtime:new Date(2026,11,16)});
  const s=open(file,sample,settings);
  try{
    const cases=value=>[
      ['T1','_xlfn.FIELDVALUE(D2,U1)',value],['T2','_xlfn.FIELDVALUE(D2,"Enabled")',true],
      ['T3','_xlfn.FIELDVALUE(D2,"Empty")',''],['T4','_xlfn.FIELDVALUE(D2,"Unknown")','#FIELD!'],
      ['T5','_xlfn.FIELDVALUE(D2,"Hidden")','#FIELD!'],['T6','_xlfn.FIELDVALUE(D2,1/0)',div]
    ];
    batch(s,set('U1','Height'),...cases(17.25).map(([r,expr])=>formula(r,expr)));
    report.fields={source:sha(raw),derived:sha(sample),checks:[]};
    for(const [key,value] of [['Height',17.25],['empty',''],['Unknown','#FIELD!'],['height',17.25]]){
      if(report.fields.checks.length)s.apply(set('U1',key));
      report.fields.checks.push({key,...run(s,cases(value),{},t=>{
        assert.equal(read(t,'U1').value,key);
        assert.equal(t.ast().worksheets.get(sheet).cells.find(c=>c.reference==='D2').metadata.richValue.type,'_sourceattribution');
      })});
    }
  }finally{s.close()}
});

scenario('grouping, subtotals and percent denominators, empty crossing versus genuine blank',s=>{
  batch(s,range('A1',[[1,'a','x'],[2,'b','x'],[3,'a','y']]),
    range('A8',[['Value','Group','Code'],[1,'aa',2],[3,'ab',1],[5,'aa',3]]));
  const matrices=n=>[
    ['_xlfn.GROUPBY(B1:B3,A1:A3,_xleta.SUM,0,0)',[['a',1+n],['b',2]]],
    ['_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,_xleta.SUM,0,0,,0)',[['','x','y'],['a',1,n],['b',2,'']]],
    ['_xlfn.GROUPBY(B1:B3,A1:A3,_xleta.SUM)',[['a',1+n],['b',2],['总计',3+n]]],
    ['_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,_xleta.SUM)',[['','x','y','总计'],['a',1,n,1+n],['b',2,'',2],['总计',3,n,3+n]]],
    ['_xlfn.GROUPBY(B1:B3,A1:A3,_xlfn.LAMBDA(_xlpm.rr,SUM(_xlpm.rr)),0,0,,A1:A3>1)',[['a',n],['b',2]]],
    ['_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,_xleta.SUM,0,0,-1,0,-1,A1:A3>1)',[['','y','x'],['b','',2],['a',n,'']]],
    ['_xlfn.GROUPBY(B1:C3,A1:A3,_xleta.SUM,0,2)',[['a','x',1],['a','y',n],['a','小计',n+1],['b','x',2],['b','小计',2],['总计','',3+n]]],
    ['_xlfn.GROUPBY(B8:B11,A8:A11,_xleta.SUM,3,-1,-2)',[['Group','Value'],['总计',9],['aa',6],['ab',3]]],
    ['_xlfn.GROUPBY(B9:C11,A9:A11,_xleta.SUM,0,0,2,,1)',[['ab',1,3],['aa',2,1],['aa',3,5]]],
    ['_xlfn.GROUPBY(B9:C11,A9:A11,_xleta.SUM,0,0,{1,-2},,0)',[['aa',3,5],['aa',2,1],['ab',1,3]]],
    ['_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,PERCENTOF,0,0,,0,,,0)',[['','x','y'],['a',1/3,1],['b',2/3,'']]],
    ['_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,_xlfn.LAMBDA(_xlpm.part,_xlpm.all,SUM(_xlpm.part)/SUM(_xlpm.all)),0,0,,0,,,1)',[['','x','y'],['a',1/(n+1),n/(n+1)],['b',1,'']]],
    ['_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,PERCENTOF,0,0,,0,,,2)',[['','x','y'],['a',1/(n+3),n/(n+3)],['b',2/(n+3),'']]],
    ['_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,PERCENTOF,0,0,,0,,,3)',[['','x','y'],['a',1/(n+1),n/(n+1)],['b',1,'']]],
    ['_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,PERCENTOF,0,0,,0,,,4)',[['','x','y'],['a',1/3,1],['b',2/3,'']]],
  ].map(([expr,values],i)=>['E'+(1+i*8),expr,values]);
  const cases=n=>[
    ...matrices(n).map(([r,expr,grid])=>[r,expr,grid[0][0]]),
    ...column([
      ['TYPE(G11)',2],['ISBLANK(G11)',false],['COUNT(F10:G11)',3],['COUNTA(F10:G11)',4],
      ['COUNTBLANK(F10:G11)',1],['SUM(F10:G11)',3+n],['ISBLANK(G12)',true],
      ['INDEX(_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,_xleta.SUM,0,0,,0),3,3)',''],
      ['SUM(_xlfn.GROUPBY(B1:B3,A1:A2,_xleta.SUM))',bad],['SUM(_xlfn.GROUPBY(B1:B3,A1:A3,_xleta.SUM,0,0,,{FALSE;FALSE;FALSE}))','#CALC!'],
      ['SUM(_xlfn.GROUPBY(B1:B3,A1:A3,_xleta.SUM,0,0,,{TRUE,FALSE,TRUE}))',bad],
      ['SUM(_xlfn.GROUPBY(B1:B3,A1:A3,_xleta.SUM,0,2))',bad],
      ['SUM(_xlfn.GROUPBY(B1:B3,A1:A3,_xleta.SUM,0,0,,,,1))',bad],
      ['SUM(_xlfn.GROUPBY(B1:B3,A1:A3,_xleta.SUM,0,0,,,2))',bad],
      ['SUM(_xlfn.PIVOTBY(B1:B3,C1:C2,A1:A3,_xleta.SUM))',bad],
      ['SUM(_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,_xleta.SUM,0,0,,0,,,6))',bad],
      ['SUM(_xlfn.PIVOTBY(B1:B3,C1:C3,A1:A3,_xleta.SUM,0,0,,0,,,,1))',bad]
    ])
  ];
  install(s,cases(3).map(([r,text])=>[r,text.replaceAll('_xlpm.','')]));
  report.groups=[];
  for(const n of [3,7,3]){
    if(report.groups.length)s.apply(set('A3',n));
    const shapes=Object.fromEntries(matrices(n).map(([r,,grid])=>[r,grid]));
    report.groups.push({n,...run(s,cases(n),shapes,t=>{
      for(const [r,grid] of Object.entries(shapes)){
        const end=String.fromCharCode(68+grid[0].length)+(Number(r.slice(1))+grid.length-1);
        assert.equal(read(t,r).formula.range,r+':'+end);
      }
    })});
  }
});

scenario('TRIMRANGE four modes on both axes with an interior gap, values and errors',s=>{
  batch(s,range('B2',[[1,null,4],[null,null,null],[2,null,5]]));
  const expected=(n,r,c)=>{
    const seed=[[0,0,0,0,0],[0,1,0,4,0],[0,0,0,0,0],[0,n,0,5,0],[0,0,0,0,0]];
    return seed.slice([0,1,0,1][r],[5,5,4,4][r]).map(row=>row.slice([0,1,0,1][c],[5,5,4,4][c]));
  };
  const groups=n=>Array.from({length:16},(_,i)=>{
    const r=i>>2,c=i%4;
    return ['G'+(1+i*7),'_xlfn.TRIMRANGE(A1:E5,'+r+','+c+')',expected(n,r,c)];
  }).concat([['G113','_xlfn.TRIMRANGE(A1:E5)',expected(n,3,3)]]);
  const cases=n=>[...groups(n).map(([r,expr,grid])=>[r,expr,grid[0][0]]),
    ...column([['SUM(_xlfn.TRIMRANGE(A1:E5,4))',bad],['SUM(_xlfn.TRIMRANGE(A1:E5,0,-1))',bad],
      ['SUM(_xlfn.TRIMRANGE(A1:E5,1,2,3))',bad],['SUM(_xlfn.TRIMRANGE())',bad],
      ['SUM(_xlfn.TRIMRANGE(C1:C5))',ref],['ROWS(_xlfn.TRIMRANGE(A1:E5))',3],['COLUMNS(_xlfn.TRIMRANGE(A1:E5))',3]])];
  install(s,cases(2));
  report.trim=[];
  for(const n of [2,10,2]){
    if(report.trim.length)s.apply(set('B4',n));
    report.trim.push({n,...run(s,cases(n),Object.fromEntries(groups(n).map(([r,,values])=>[r,values])))});
  }
});
test('catalog workbook with uncached cross-sheet reference and lookup examples',()=>{
  const bytes=fixture('xlsx-21-lookup-and-reference.xlsx');
  const s=open(file,bytes,settings);
  try{
    const cases=xlsxLookupSheets.flatMap(([title,groups])=>{
      const id=[...s.ast().worksheets.values()].find(item=>item.name===title).id;
      return lookupRows(groups).flatMap(([,rows])=>rows.map(({row,formula,expected})=>{
        const cell='C'+row;
        const stored=read(s,cell,id).formula.text;
        assert.equal(stored.replaceAll('_xlfn.',''),formula);
        return [cell,stored,expected,id];
      }));
    });
    report.fixture={source:sha(bytes),...run(s,cases)};
  }finally{s.close()}
});

scenario('new extension spellings and local calculation survive serialization',s=>{
  const cases=[['A1','_xlfn.ENTITY("Ada","Team","Design")','Ada'],['A2','_xlfn.XMATCH(2,{1,2,3})',2],
    ['A3','_xlfn.IMAGE("https://example.invalid/one.jpg")',null],['A4','_xlfn.FIELDVALUE(A1,"Team")','Design']];
  install(s,cases.map(([r,expr])=>[r,expr.replaceAll('_xlfn.','')]));
  report.authored=run(s,cases);
});
after(()=>{
  if(output&&report.fixture&&report.authored&&report.matching&&report.addressing&&report.edits?.length===4&&report.arrays?.length===3
      &&report.pivot?.checks.length===3&&report.rtd?.checks.length===3&&report.image?.length===3
      &&report.entity?.length===3&&report.fields?.checks.length===4&&report.groups?.length===3&&report.trim?.length===3)
    writeFileSync(output,JSON.stringify(report,null,2)+'\n');
});
