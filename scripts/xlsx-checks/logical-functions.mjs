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
import {writeFileSync} from 'node:fs';
import {batch,blank,formula,range,read,roundMatrices,set} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'logical-functions');
// ECMA-376-1 §§18.17.7.9,117,147,233,246,331 and modern logical functions.

const settings={preview:false}, report={}, output=checkFiles.output + '/report.json';
const bad='#VALUE!',na='#N/A',div='#DIV/0!';
const column=(cases,letter='N')=>cases.map(([expr,value],i)=>[letter+(i+1),expr,value]);
const install=(s,cases)=>batch(s,...cases.map(([r,expr])=>formula(r,expr)));
const run=(s,cases,matrices,extra,options=settings)=>roundMatrices(s,file,options,cases,matrices,extra);
function scenario(name,fn){
  test(name,()=>{const s=blank(file,settings);try{fn(s)}finally{s.close()}});
}

const file='logical.xlsx';
scenario('truth tables, dropped arguments, eager aggregates and selected branches',s=>{
  batch(s,range('A1',[['unused'],[null],[1],[-3],[true],[false]]),formula('B2','1/0'));
  const cases=column([
    ['TRUE()',true],['FALSE()',false],['TRUE(0)',bad],['FALSE(1)',bad],
    ['AND(TRUE)',true],['AND(TRUE,FALSE)',false],['AND(10>5,3=1+2,5)',true],
    ['AND({10,5,6,7},TRUE,A4:A5)',true],['AND(A1:A2)',bad],['AND(A1:A5)',true],
    ['AND(TRUE,A1,A2)',true],['AND(FALSE,B2)',div],['AND("bad",TRUE)',bad],['AND("false",TRUE)',false],
    ['OR(TRUE)',true],['OR(FALSE,FALSE)',false],['OR(10=5,3=1+2,0)',true],
    ['OR({10,5,6,7},TRUE,A6)',true],['OR(A1:A2)',bad],['OR(FALSE,A1,A2)',false],
    ['OR(TRUE,B2)',div],['OR("TRUE",FALSE)',true],['OR("bad",FALSE)',bad],
    ['_xlfn.XOR({TRUE,FALSE,TRUE})',false],['_xlfn.XOR(A1:A5)',true],['_xlfn.XOR(A1:A2)',bad],
    ['_xlfn.XOR(A1,FALSE,"TRUE")',true],['_xlfn.XOR(FALSE,B2)',div],['_xlfn.XOR("bad")',bad],
    ['NOT(0)',true],['NOT(16.567)',false],['NOT(TRUE)',false],['NOT("false")',true],
    ['NOT("text")',bad],['NOT(A2)',true],['NOT(B2)',div],['NOT(1,2)',bad],['NOT()',bad],
    ['IF(10>5,"Yes","No")','Yes'],['IF(10>5,"Yes")','Yes'],['IF(10>5,"Yes",)','Yes'],
    ['IF(10<5,"Yes")',false],['IF(10<5,"Yes",)',0],['IF(10>5,,"No")',0],['IF(10>5,,)',0],
    ['IF(10>5,"Yes",20)','Yes'],['IF(10<5,"Yes",20)',20],['IF(,"a","b")','b'],
    ['IF(A2,1,2)',2],['IF(TRUE,A2,7)',0],['IF("FALSE",2,3)',3],['IF("x",1,2)',bad],
    ['IF(FALSE,1/0,8)',8],['IF(B2,1,2)',div],['IF(TRUE,IF(TRUE,7,B2),B2)',7],
    ['IF(1)',bad],['IF(1,2,3,4)',bad],['SUM(IF({TRUE,FALSE},{1,2},{3,4}))',5],
    ['_xlfn.IFS(FALSE,1,TRUE,2)',2],['_xlfn.IFS(FALSE,1,FALSE,2)',na],
    ['_xlfn.IFS(TRUE,,FALSE,2)',0],['_xlfn.IFS(TRUE,9,B2,7)',9],['_xlfn.IFS(FALSE,1,B2,7)',div],
    ['_xlfn.IFS("bad",1)',bad],['_xlfn.IFS(TRUE,1,2)',bad],['_xlfn.IFS(TRUE)',bad],
    ['_xlfn.SWITCH(2,1,"a",2,"b")','b'],['_xlfn.SWITCH(2,1,7)',na],
    ['_xlfn.SWITCH(2,1,7,8)',8],['_xlfn.SWITCH(2,2,1,2,3)',1],
    ['_xlfn.SWITCH(2,1,B2,2,3,B2)',3],['_xlfn.SWITCH(1,"1",7,8)',8],
    ['_xlfn.SWITCH("a","A",3)',3],['_xlfn.SWITCH(B2,1,2)',div],['_xlfn.SWITCH(1,1)',bad],
    ['_xlfn.SWITCH(1,1,,2)',0],
    ...['AND','OR','_xlfn.XOR'].flatMap(name=>[[name+'()',bad],[name+'('+Array(255).fill('1')+')',true],[name+'('+Array(256).fill('1')+')',bad]]),
    ['_xlfn.IFS('+Array(127).fill('TRUE,7')+')',7],['_xlfn.IFS('+Array(128).fill('TRUE,7')+')',bad],
    ['_xlfn.SWITCH(0,'+Array(126).fill('1,2')+',3)',3],['_xlfn.SWITCH(0,'+Array(127).fill('1,2')+')',bad]
  ]);
  install(s,cases);
  report.scalar=run(s,cases);
});

scenario('toggle and restore all ten functions, elementwise decision and 1-based MAKEARRAY',s=>{
  const cases=value=>[
    ...column([
      ['AND(A1,TRUE())',!!value],['OR(A1,FALSE())',!!value],['_xlfn.XOR(A1,TRUE())',!value],
      ['IF(A1,FALSE(),TRUE())',!value],['NOT(A1)',!value],['_xlfn.IFS(A1,3,TRUE(),4)',value?3:4],
      ['_xlfn.SWITCH(A1,0,8,1,6,4)',value?6:8],
      ['INDEX(_xlfn.MAKEARRAY(2,2,_xlfn.LAMBDA(_xlpm.rr,_xlpm.cc,_xlpm.rr+_xlpm.cc)),2,2)',4],
      ['SUM(_xlfn.MAKEARRAY(2,3,_xlfn.LAMBDA(_xlpm.rr,_xlpm.cc,_xlpm.rr+_xlpm.cc)))',21],
      ['SUM(_xlfn.MAKEARRAY(0,2,_xlfn.LAMBDA(_xlpm.rr,_xlpm.cc,_xlpm.rr+_xlpm.cc)))',bad],
      ['SUM(_xlfn.MAKEARRAY(2,-1,_xlfn.LAMBDA(_xlpm.rr,_xlpm.cc,_xlpm.rr+_xlpm.cc)))',bad],
      ['SUM(_xlfn.MAKEARRAY(2,2,_xlfn.LAMBDA(_xlpm.rr,_xlpm.rr)))',bad],['SUM(_xlfn.MAKEARRAY(1,1))',bad],
      ['SUM(_xlfn.MAKEARRAY(1,1,3))',bad],['SUM(_xlfn.MAKEARRAY(1/0,1,3))',div],
      ['SUM(_xlfn.MAKEARRAY(1,1,_xlfn.LAMBDA(_xlpm.rr,_xlpm.cc,{1,2})))','#CALC!']
    ]),
    ['D1','_xlfn.MAKEARRAY(2,3,_xlfn.LAMBDA(_xlpm.rr,_xlpm.cc,_xlpm.rr*10+_xlpm.cc+A1))',11+value],
    ['D5','IF({TRUE,FALSE;FALSE,TRUE},{1,2;3,4},{5,6;7,8})',1],
    ['D8','_xlfn.IFS({TRUE;FALSE},{1,2},TRUE,{3,4})',1],
    ['D11','_xlfn.SWITCH({1,2;3,1},1,2,2,3,4)',2],['D14','NOT({TRUE,0;FALSE,#N/A})',false],
    ['D17','_xlfn.MAKEARRAY(2,2,_xlfn.LAMBDA(_xlpm.rr,_xlpm.cc,IF(_xlpm.rr=_xlpm.cc,1/0,_xlpm.rr+_xlpm.cc)))',div]
  ];
  const plan={D5:'D5:E6',D8:'D8:E9',D11:'D11:E12',D14:'D14:E15'};
  batch(s,set('A1',1),...cases(1).map(([r,expr])=>plan[r]?{...set(r,null),formula:{kind:r==='D5'?'array':'dynamicArray',text:expr,range:plan[r]}}:formula(r,expr.replaceAll('_xlpm.',''))));
  report.edits=[];
  for(const value of [1,0,1]){
    if(report.edits.length)s.apply(set('A1',value));
    report.edits.push({value,...run(s,cases(value),{
      D1:[[11,12,13],[21,22,23]].map(row=>row.map(x=>x+value)),
      D5:[[1,6],[7,4]],D8:[[1,2],[3,4]],D11:[[2,3],[4,2]],D14:[[false,true],[true,na]],D17:[[div,3],[3,div]]
    },t=>{
      assert.equal(read(t,'A1').value,value);
      assert.equal(read(t,'D1').formula.range,'D1:F2');
    })});
  }
});
after(()=>{if(output&&report.scalar&&report.edits?.length===3)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
