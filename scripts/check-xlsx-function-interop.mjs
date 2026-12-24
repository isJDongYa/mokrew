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
import {xlsxFutureFunctionCases} from './xlsx-future-function-cases.mjs';
import {readFileSync, writeFileSync,existsSync} from 'node:fs';
import {join} from 'node:path';
import assert from 'node:assert/strict';
import {localFunctions,legacyNames,sha} from './xlsx-regression-contract.mjs';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { xlsxFunctionInventory } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/functionInventory.js');
const { parseXlsxFormula,visitXlsxFormula } = await installed('document/dist/xlsx/formula-language.js');
const [output,mode='check']=process.argv.slice(2);
const file=name=>join(output,name);
const manual={
  ANCHORARRAY:'SUM(_xlfn.ANCHORARRAY(E2))',AREAS:'AREAS(B3:B6)',AVERAGEIF:'AVERAGEIF(B3:B6,">2")',
  AVERAGEIFS:'AVERAGEIFS(C3:C6,B3:B6,">2")',BYCOL:'INDEX(BYCOL(B3:C6,LAMBDA(v,SUM(v))),1,1)',
  BYROW:'INDEX(BYROW(B3:C6,LAMBDA(v,SUM(v))),1,1)',CELL:'CELL("contents",B3)',CHITEST:'CHITEST(B3:C4,B5:C6)',
  CHOOSE:'CHOOSE(2,5,8)',COUNTBLANK:'COUNTBLANK(B3:B7)',COUNTIF:'COUNTIF(B3:B6,">2")',
  COUNTIFS:'COUNTIFS(B3:B6,">2",C3:C6,">5")',FTEST:'FTEST(B3:B6,C3:C6)',GETPIVOTDATA:'ISERROR(GETPIVOTDATA("Price",B3))',
  HYPERLINK:'HYPERLINK("#B3","local")',INDIRECT:'INDIRECT("B3")',INFO:'LEN(INFO("recalc"))>0',
  ISBLANK:'ISBLANK(B7)',ISERR:'ISERR(1/0)',ISERROR:'ISERROR(1/0)',ISNA:'ISNA(NA())',LAMBDA:'LAMBDA(t,t*3)(4)',
  LET:'LET(t,4,t*3)',MAP:'SUM(MAP(B3:B6,LAMBDA(v,v+1)))',MAXIFS:'MAXIFS(C3:C6,B3:B6,">2")',
  MINIFS:'MINIFS(C3:C6,B3:B6,">2")',NA:'NA()',NOW:'NOW()>1',OFFSET:'OFFSET(B3,1,0)',RAND:'INT(RAND())',
  RANDBETWEEN:'RANDBETWEEN(5,5)',RANK:'RANK(3,B3:B6)',REDUCE:'REDUCE(0,B3:B6,LAMBDA(t,v,t+v))',
  SCAN:'SUM(SCAN(0,B3:B6,LAMBDA(t,v,t+v)))',SUBTOTAL:'SUBTOTAL(9,B3:B6)',SUMIF:'SUMIF(B3:B6,">2")',
  SUMIFS:'SUMIFS(C3:C6,B3:B6,">2")',TODAY:'TODAY()>1',TRANSPOSE:'SUM(TRANSPOSE(B3:C4))',
  TTEST:'TTEST(B3:B6,C3:C6,2,1)',VLOOKUP:'VLOOKUP(3,B3:C6,2,0)',TEXTAFTER:'TEXTAFTER("甲::乙::丙","::",-1)',
  TEXTBEFORE:'TEXTBEFORE("甲::乙::丙","::",2)',TEXTSPLIT:'INDEX(TEXTSPLIT("甲::乙::丙","::"),1,2)',
  UNICODE:'UNICODE("中")',UNICHAR:'UNICHAR(20013)',NUMBERVALUE:'NUMBERVALUE("1.234,56",",",".")',
  ...Object.fromEntries('DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP'.split(' ')
    .map(name=>[name,name+'(B2:C6,"Price",F2:F3)'])),
};
const sheet='workbook:sheet:1';
const set=(cell,value,text)=>({kind:'sheet.setCell',sheet,cell,value,...(text && {formula:{kind:'normal',text}})});
const options={clock:{now:()=>new Date(2026,11,13,12)},random:()=>.5,formulaEnvironment:{locale:'zh-CN',documentPath:'check.xlsx'}};
const path=file('External-函数复算.xlsx'),input=file('Mokrew-函数输入.xlsx');
// Freeze the historical 477-row fixture. New names have separate round-three vectors.
const local=localFunctions(xlsxFunctionInventory).filter(item=>legacyNames.includes(item.name));
const grid=book=>new Map(book.ast().worksheets.get(sheet).cells.map(c=>[c.reference,c]));
const value=(map,cell)=>{
  const v=map.get(cell)?.content;
  return v?.value?.text??v?.value??v?.code??null;
};
if(mode==='prepare'){
  const examples=new Map();
  for(const line of readFileSync(file('公式样例.jsonl'),'utf8').trim().split('\n')){
    for(const [name,candidates] of Object.entries(JSON.parse(line).examples)){
      examples.set(name,[...new Set([...(examples.get(name)??[]),...candidates])].sort((a,b)=>a.length-b.length || (a<b?-1:a>b?1:0)));
    }
  }
  for(const [token,expr] of xlsxFutureFunctionCases){
    const name=token.toUpperCase().replace(/^_XLFN\.(?:_XLWS\.)?/u,'');
    if(!examples.has(name))examples.set(name,[expr]);
  }
  const rows=local.map(({name,arrayMode},index)=>{
    const example=examples.get(name)?.[0];
    const formula=manual[name]??(example && (arrayMode==='array' ? 'INDEX('+example+',1,1)' : example));
    assert.ok(formula,name);
    visitXlsxFormula(parseXlsxFormula(formula),node=>{
      assert.ok(!node.scope?.workbook && !/^(?:CUBE.*|RTD|DDE|WEBSERVICE|STOCKHISTORY|PY)$/iu.test(node.name??''));
      return true;
    });
    return [name,'C'+(index+10),formula];
  });
  const s=blank('check.xlsx',options);
  const grid=(startCell,values)=>({kind:'sheet.setRange',sheet,startCell,values});
  s.apply({kind:'document.batch',commands:[set('A1',0),grid('B2',[['No','Price'],[1,5],[2,7],[3,8],[4,9]]),
    set('E2',null,'SEQUENCE(2,1,1)'),grid('F2',[['No'],['>2']]),grid('B9',[['Function','Result']]),
    grid('B10',rows.map(([name])=>[name])),...rows.map(([,cell,formula])=>set(cell,null,'IF($A$1=0,0,'+formula+')'))]});
  const bytes=s.serialize();
  const before=gridOf(s);
  assert.ok(rows.every(([,ref])=>value(before,ref)===0));
  assert.ok(!existsSync(path),'Never overwrite a External result');
  writeFileSync(input,bytes);
  writeFileSync(path,bytes,{flag:'wx'});
  writeFileSync(file('函数输入.json'),JSON.stringify(rows,null,2)+'\n');
}
function gridOf(book){return grid(book);}
const rows=JSON.parse(readFileSync(file('函数输入.json'),'utf8'));
const s=open('check.xlsx',readFileSync(input),options);
s.apply(set('A1',1));
s.apply({kind:'workbook.recalculate'});
const actual=grid(s);
if(mode==='k1'){
  assert.equal(sha(readFileSync(file('函数输入.json'))),'54ce317fb79b57f1d8050d00de0b0606e56f4257c72ae482a533ca3a97f68e46');
  assert.equal(sha(readFileSync(input)),'17f3d06e739a1bb3acee6db3b869677b43bbfc1eb4485853271269d25eb118b8');
  assert.equal(sha(readFileSync(path)),'87e3493409e99c913e77f1c986698efca503b33ff38c48304e54045b4852fbb4');
  assert.ok(rows.length===424&&rows.every(([name])=>legacyNames.includes(name)));
}else assert.deepEqual(rows.map(([name])=>name),local.map(row=>row.name));
if(mode==='prepare'){
  const bad=rows.filter(([,cell])=>!actual.get(cell)?.content || actual.get(cell)?.content?.kind==='error');
  console.log('local',rows.length,'errors',bad.map(([name,ref])=>[name,value(actual,ref)]));
} else {
  const external=open('External.xlsx',readFileSync(path),options);
  const w=grid(external);
  assert.equal(value(w,'A1'),1,'External must change the driver cell before this check');
  const before=grid(open('check.xlsx',readFileSync(input),options));
  const lines=[['函数','位置','表达式','初始值','本机计算','External 重开','类型和值一致','差值']];
  const delta=[];
  for(const [name,cell,formula] of rows){
    const a=value(actual,cell),b=value(w,cell);
    const difference=typeof a==='number' && typeof b==='number' ? Math.abs(a-b) : null;
    const same=!!w.get(cell)?.formula && actual.get(cell)?.content?.kind===w.get(cell)?.content?.kind &&
      a!==null && (a===b || difference!==null && difference<=1e-9*Math.max(1,Math.abs(a),Math.abs(b)));
    if(!same) delta.push([name,a,b]);
    lines.push([name,cell,formula,value(before,cell),JSON.stringify(a),JSON.stringify(b),same?'是':'否',difference]);
  }
  writeFileSync(file('WPS函数逐格.tsv'),lines.map(row=>row.map(x=>String(x??'').replaceAll('\n','\\n').replaceAll('\t','\\t')).join('\t')).join('\n')+'\n');
  console.log(JSON.stringify({rows:rows.length,matched:rows.length-delta.length,delta},null,2));
}
