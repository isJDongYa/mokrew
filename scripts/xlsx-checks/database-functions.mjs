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
import {resolve} from 'node:path';
import {batch,blank,formula,open,range,read,round,set,sha,sheet} from '../xlsx-function-roundtrip.mjs';
import {xlsxDatabaseSheets,databaseRows} from '../xlsx-database-cases.mjs';

const checkFiles = documentCheck('xlsx', 'database-functions');
// ECMA-376-1 §18.17.7.77–103. Run on a built tree with [output.json].

const file='database.xlsx',settings={preview:false};
const output=checkFiles.output + '/report.json';
const report={};
const bad='#VALUE!',num='#NUM!',div='#DIV/0!',na='#N/A';
const orchard=[
  ['Tree','Height','Age','Yield','Profit','Height'],['=Apple','>10',null,null,null,'<16'],['=Pear'],
  ['Tree','Height','Age','Yield','Profit'],['Apple',18,20,14,105],['Pear',12,12,10,96],
  ['Cherry',13,14,9,105],['Apple',14,15,10,75],['Pear',9,8,8,76.8],['Apple',8,9,6,45],
].map(row=>row.concat(Array(6-row.length).fill(null)));
const names=['DAVERAGE','DCOUNT','DCOUNTA','DGET','DMAX','DMIN','DPRODUCT','DSTDEV','DSTDEVP','DSUM','DVAR','DVARP'];
const columns=(rows,column='N')=>rows.map(([expr,value],i)=>[column+(i+1),expr,value]);
function install(s,cases){batch(s,...cases.map(([cell,expr])=>formula(cell,expr)))}

test('all 14 published examples and 12 database functions with changed criteria and source records',()=>{
  const s=blank(file,settings);
  const common=['A4:E10,"Yield",A1:B2','A4:E10,3,A4:E10','A4:E10,"Age",A1:F2','A4:E10,"Profit",A1:F2',
    'A4:E7,"Yield",A1:A2','A4:E10,"Profit",A1:A3','A4:E10,"Profit",A1:B2','A4:E10,"Yield",A1:B2',
    'A4:E10,"Yield",A1:A3','A4:E10,"Yield",A1:A3','A4:E10,"Profit",A1:A2','A4:E10,"Profit",A1:F2',
    'A4:E10,"Yield",A1:A3','A4:E10,"Yield",A1:A3'];
  const order=[0,0,1,2,3,4,5,6,7,8,9,9,10,11];
  const standard=[12,13,1,1,14,105,75,140,Math.sqrt(8.8),Math.sqrt(7.04),225,75,8.8,7.04];
  const example=columns(common.map((args,i)=>[names[order[i]]+'('+args+')',standard[i]]),'M');
  const base=[34/3,3,3,num,14,10,1400,Math.sqrt(16/3),Math.sqrt(32/9),34,16/3,32/9];
  const cherry=[9.5,2,2,9,10,9,90,Math.sqrt(.5),.5,19,.5,.25];
  const changed=[34/3,3,3,num,15,9,1350,Math.sqrt(31/3),Math.sqrt(62/9),34,31/3,62/9];
  const none=[div,0,0,bad,0,0,0,div,div,0,div,div];
  const cases=expected=>columns(names.map((name,i)=>[name+'(A4:E10,'+(i%2?'4':'"Yield"')+','+(name==='DGET'?'G1:I2':'G1:I3')+')',expected[i]]));
  try{
    batch(s,range('A1',orchard),range('G1',[['Tree','Height','Height'],['=Apple','>10','<20'],['=Pear','>9','<16']]));
    install(s,example);
    report.example=round(s,file,settings,example);
    // Remove the reference examples before editing their input cells.
    batch(s,...example.map(([ref])=>set(ref,null)));
    install(s,cases(base));
    report.edits=[];
    for(const [edits,expected] of [[[],base],[[['G2','=Cherry']],cherry],
      [[['G2','=Plum'],['G3','=Plum']],none],[[['G2','=Apple'],['G3','=Pear']],base],
      [[['D5',15],['D8',9]],changed],[[['D5',14],['D8',10]],base]]){
      if(edits.length)batch(s,...edits.map(args=>set(...args)));
      for(const [cell,v] of edits)assert.equal(read(s,cell).value,v);
      report.edits.push({edits,...round(s,file,settings,cases(expected))});
    }
    // The database criteria are independent of worksheet filter/visibility.
    s.apply({kind:'sheet.setRowProperties',sheetId:sheet,row:6,hidden:true});
    s.apply({kind:'sheet.setAutoFilterColumn',sheetId:sheet,reference:'A4:E10',columnId:0,criteria:{kind:'values',values:['Cherry']}});
    report.filtered=round(s,file,settings,cases(base),doc=>{
      assert.deepEqual(doc.ast().worksheets.get(sheet).rows.filter(r=>r.hidden).map(r=>r.index),[5,6,8,9,10]);
    });
  }finally{s.close()}
});

test('mixed data, duplicate headings, literal wildcards, formula criteria, blanks and errors',()=>{
  const s=blank(file,settings);
  const source=[['Label','Value','Value'],['Pea',2,21],['Peach',3,31],['Pear',null,41],
    ['Pea*','5',51],['Pea?',true,61],['Pea~',null,71],['Plum',null,81],['Other',0,91]];
  const rules=['Pea','=Pea','Pea~*','Pea~?','Pea~~','=Pea?','Plum','Peer','Other','=Pear',null];
  const rows=[
    ['DSUM(A1:C9,"Value",G1:G2)',5],['DSUM(A1:C9,3,G1:G2)',276],['DCOUNT(A1:C9,"vALue",G1:G2)',2],
    ['DCOUNTA(A1:C9,2,G1:G2)',5],['DCOUNT(A1:C9,,G1:G2)',6],['DCOUNTA(A1:C9,,G1:G2)',6],
    ['DGET(A1:C9,2,H1:H2)',2],['DGET(A1:C9,"Value",I1:I2)','5'],['DGET(A1:C9,2,J1:J2)',true],
    ['DGET(A1:C9,2,K1:K2)',''],['DGET(A1:C9,2,P1:P2)',0],['DGET(A1:C9,2,O1:O2)',0],
    ['DCOUNT(A1:C9,,L1:L2)',4],['DGET(A1:C9,2,M1:M2)',na],['DGET(A1:C9,2,N1:N2)',bad],
    ['DCOUNT(A1:C9,2,Q1:Q2)',3],['DCOUNTA(A1:C9,2,Q1:Q2)',7],
    ['DCOUNT(A1:C9,,G1:G3)',8],['DSUM(A1:C9,3,R1:R2)',61+71+81+91],
    ['DCOUNT(A1:C9,,T1:T2)',4],['DCOUNT(A1:C9,,U1:U2)',2],['DCOUNT(A1:C9,,V1:V2)',6],
    ['DSTDEVP(A1:C9,2,H1:H2)',0],['DVARP(A1:C9,2,H1:H2)',0],['DVAR(A1:C9,2,H1:H2)',div],
    ['DSTDEV(A1:C9,2,H1:H2)',div],['DAVERAGE(A1:C9,2,O1:O2)',0],
    ...names.filter(n=>!['DCOUNT','DCOUNTA','DGET'].includes(n)).map(n=>[n+'(A1:C9,2,Q1:Q2)',na]),
  ];
  try{
    batch(s,range('A1',source),formula('B7','""'),formula('B8','NA()'),
      range('G1',[rules.map(()=>'Label'),rules]),set('R1','Calculated'),set('S1',60),formula('R2','C2>$S$1'),
      range('T1',[['Label','Value','Value'],['=Pea?','=','<>']]));
    const cases=columns(rows,'X');
    install(s,cases);
    report.mixed=round(s,file,settings,cases);
  }finally{s.close()}
});

test('invalid arity, field and reference arguments for every name',()=>{
  const s=blank(file,settings);
  try{
    batch(s,range('A1',orchard),range('G1',[['Unknown'],['xyz']]));
    const args=['A4:E10,4','A4:E10,4,A1:B2,1','A4:E10,"Absent",A1:B2','A4:E10,0,A1:B2','A4:E10,6,A1:B2',
      'A4:E10,4,A1:A1','A4:E10,4,G1:G2','A4:E10,4,A4:A5','A4:E10,4,{"Tree";"=Apple"}','{"Tree","Yield";"Apple",1},2,A1:A2'];
    const cases=columns(names.flatMap(n=>[
      ...args.map(a=>[n+'('+a+')',bad]),[n+'(A4:E10,#REF!,A1:A2)','#REF!'],
      [n+'(A4:E10,,A1:A2)',n==='DCOUNT'||n==='DCOUNTA'?3:bad],
    ]));
    install(s,cases);
    report.invalid=round(s,file,settings,cases);
  }finally{s.close()}
});

test('recalculate original workbook with named and cross-sheet criteria',()=>{
  const path=resolve(checkFiles.fixtures,'xlsx-20-database-functions.xlsx');
  const bytes=readFileSync(path),s=open(path,bytes,settings);
  try{
    const cases=xlsxDatabaseSheets.flatMap(([title,groups])=>{
      const sheetId=[...s.ast().worksheets.values()].find(item=>item.name===title).id;
      return databaseRows(groups).flatMap(([,rows])=>rows.map(({row,formula,expected})=>['C'+row,formula,expected,sheetId]));
    });
    report.fixture={source:sha(bytes),...round(s,path,settings,cases)};
  }finally{s.close()}
});
after(()=>{if(output&&report.fixture&&report.invalid&&report.mixed&&report.filtered)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
