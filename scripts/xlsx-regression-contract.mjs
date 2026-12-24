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
// Round two has a fixed set of independent External examples. Local coverage grows
// separately. A new local name needs a real call and a reviewed expected value.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import expressions from './xlsx-k2-expressions.json' with {type:'json'};
export const legacyNames=Object.keys(expressions).sort();
assert.equal(legacyNames.length,477);
export const additions=new Map([
  ['EUROCONVERT', {round:7,expression:'EUROCONVERT(1.2,"DEM","EUR")',value:0.61}],
  ['FORMATNUMBER', {round:7,expression:'_xlfn.FORMATNUMBER(12.5,"0.00")',value:12.5}],
  ['ENTITY', {round:6,expression:'ENTITY("Ada","Team","Design")',value:'Ada'}],
  ['AMORDEGRC', {round:4,expression:'AMORDEGRC(2400,39679,39813,300,1,0.15,1)',value:776}],
  ['AMORLINC', {round:4,expression:'AMORLINC(2400,39679,39813,300,1,0.15,1)',value:360}],
  ['ARRAYTOTEXT', {round:4,expression:'ARRAYTOTEXT({1,2})',value:"1, 2"}],
  ['VALUETOTEXT', {round:4,expression:'VALUETOTEXT(8)',value:"8"}],
  ['ENCODEURL', {round:4,expression:'ENCODEURL("a b")',value:"a%20b"}],
  ['FINDB', {round:4,expression:'FINDB("A","中A")',value:3}],
  ['SEARCHB', {round:4,expression:'SEARCHB("a","中A")',value:3}],
  ['REPLACEB', {round:4,expression:'REPLACEB("中A",1,2,"n")',value:"nA"}],
  ['JIS', {round:5,expression:'JIS("Aｶﾞ")',value:'Ａガ'}],
  ['REGEXTEST', {round:5,expression:'REGEXTEST("abc","^a")',value:true}],
  ['REGEXEXTRACT', {round:5,expression:'REGEXEXTRACT("ab12","[0-9]+")',value:'12'}],
  ['REGEXREPLACE', {round:5,expression:'REGEXREPLACE("a1","[0-9]","x")',value:'ax'}],
  ['WIDECHAR', {round:4,expression:'WIDECHAR("A1")',value:"Ａ１"}],
  ['REGEXP', {round:4,expression:'REGEXP("ab123","[0-9]+")',value:"123"}],
  ['REPTARRAY', {round:4,expression:'REPTARRAY(42,1)',value:42}],
  ['NUMBERSTRING', {round:4,expression:'NUMBERSTRING(1234,2)',value:"壹仟贰佰叁拾肆"}],
  ['PERCENTOF', {round:4,expression:'PERCENTOF(2,4)',value:0.5}],
  ['ROUNDBANK', {round:4,expression:'ROUNDBANK(2.5,0)',value:2}],
  ['SUBSTITUTES', {round:4,expression:'SUBSTITUTES("a.b",".","-")',value:"a-b"}],
  ['GROUPBY', {round:4,expression:'GROUPBY("A",5,SUM,0,0)',value:"A"}],
  ['PIVOTBY', {round:4,expression:'INDEX(PIVOTBY("A","B",5,SUM,0,0,,0),2,2)',value:5}],
  ['TRIMRANGE', {round:4,expression:'TRIMRANGE(B3:B3)',value:1}],
  ['MDETERM', {round:4,expression:'MDETERM({2,1;1,1})',value:1}],
  ['MINVERSE', {round:4,expression:'MINVERSE({2})',value:0.5}],
  ['MMULT', {round:4,expression:'MMULT({2},{3})',value:6}],
  ['FREQUENCY', {round:4,expression:'FREQUENCY({1,2,3},{2})',value:2}],
  ['GROWTH', {round:4,expression:'GROWTH({2,4,8},{1,2,3},4)',value:16}],
  ['LINEST', {round:4,expression:'LINEST({2,4,6},{1,2,3})',value:2}],
  ['LOGEST', {round:4,expression:'LOGEST({2,4,8},{1,2,3})',value:2}],
  ['PROB', {round:4,expression:'PROB({1,2},{0.5,0.5},1)',value:0.5}],
  ['TREND', {round:4,expression:'TREND({2,4,6},{1,2,3},4)',value:8}],
  ['BESSELI', {round:4,expression:'BESSELI(0,0)',value:1}],
  ['BESSELJ', {round:4,expression:'BESSELJ(0,0)',value:1}],
  ['BESSELK', {round:4,expression:'BESSELK(1,0)',value:0.42102443824}],
  ['BESSELY', {round:4,expression:'BESSELY(1,0)',value:0.0882569642157}],
  ['CONVERT', {round:4,expression:'CONVERT(1,"km","m")',value:1000}],
  ['BOOKNAME', {round:4,expression:'BOOKNAME()',value:"check.xlsx"}],
  ['SHEETSNAME', {round:4,expression:'SHEETSNAME(B3)',value:"Sheet1"}],
  ['MIDB',     {round:3,expression:'MIDB("A中B",2,2)',value:'中'}],
  ['PHONETIC', {round:3,expression:'PHONETIC(B3)',value:''}],
  ['RIGHTB',   {round:3,expression:'RIGHTB("A中B",3)',value:'中B'}],
]);
export const modes=['原始','省略','错误','空白','引用','数组','易变'];
export const sha=data=>createHash('sha256').update(data).digest('hex');

export function formulaMatrixInput(blank,options){
  const sheet='workbook:sheet:1';
  const s=blank('check.xlsx',options);
  try{
    s.apply({kind:'sheet.setRange',sheet,startCell:'B2',values:[['No','Price'],[1,5],[2,7],[3,8],[4,9]]});
    return s.serialize();
  } finally {s.close();}
}

export function localFunctions(inventory) {
  assert.equal(new Set(inventory.map(r=>r.name)).size,inventory.length,'duplicate catalog name');
  const local=inventory.filter(x=>x.support==='recalculate');
  assert.deepEqual(local.map(x=>x.name).sort(),[...legacyNames,...additions.keys()].sort(),'local coverage changed');
  for(const item of local)assert.equal(item.introduced,additions.get(item.name)?.round,item.name+' introduction');
  return local;
}

export function expressionFor(item,mode,legacy=false){
  const {name}=item;
  if(mode==='原始')return expressions[name]??additions.get(name).expression;
  const before={'ECMA.CEILING':1,'FORECAST.ETS.SEASONALITY':3,'FORECAST.ETS.STAT':4};
  const min=(legacy?before[name]:undefined)??item.minimumArguments??1;
  const arg={省略:'',错误:'1/0',空白:'B7',引用:'B3',数组:'{1;2}',易变:'RAND()'}[mode];
  assert.notEqual(arg,undefined,mode);
  return name+'('+[arg,...Array(Math.max(min-1,0)).fill('1')].join(',')+')';
}

// Storage expectations for the local parameters in the nine authored
// examples. Do not strip arbitrary parameter markers to compare formulas.
const storedLocals=new Map([
  ['BYCOL','INDEX(BYCOL(B3:C6,LAMBDA(_xlpm.v,SUM(_xlpm.v))),1,1)'],
  ['BYROW','INDEX(BYROW(B3:C6,LAMBDA(_xlpm.v,SUM(_xlpm.v))),1,1)'],
  ['ISOMITTED','LAMBDA(_xlpm.item,ISOMITTED(_xlpm.item))(1)'],
  ['LAMBDA','LAMBDA(_xlpm.t,_xlpm.t*3)(4)'],
  ['LET','LET(_xlpm.t,4,_xlpm.t*3)'],
  ['MAKEARRAY','INDEX(MAKEARRAY(2,2,LAMBDA(_xlpm.rr,_xlpm.cc,_xlpm.rr+_xlpm.cc)),2,2)'],
  ['MAP','SUM(MAP(B3:B6,LAMBDA(_xlpm.v,_xlpm.v+1)))'],
  ['REDUCE','REDUCE(0,B3:B6,LAMBDA(_xlpm.t,_xlpm.v,_xlpm.t+_xlpm.v))'],
  ['SCAN','SUM(SCAN(0,B3:B6,LAMBDA(_xlpm.t,_xlpm.v,_xlpm.t+_xlpm.v)))'],
]);

export function checkMatrix(rows,local,{legacy=false}={}){
  const items=legacy?local.filter(x=>legacyNames.includes(x.name)):local;
  const expected=new Map(items.map((item,i)=>[item.name,{item,address:'P'+(10+i)}]));
  const remaining=new Set(items.flatMap(x=>modes.map(mode=>x.name+'/'+mode)));
  const normalize=f=>f?.replace(/_(?:xlfn|xlws|wpsfn|xleta)\./giu,'');
  for(const r of rows){
    const key=r.name+'/'+r.mode;
    assert.ok(remaining.delete(key),'unexpected or repeated call '+key);
    const {item,address}=expected.get(r.name);
    assert.equal(r.address,address,key);
    assert.equal(r.expression,expressionFor(item,r.mode,legacy),key+' expression');
    assert.ok(r.evaluation?.type&&Array.isArray(r.evaluation.nodes)&&r.evaluation.nodes.length===r.evaluation.count,key+' direct call');
    const stored=!legacy && r.mode==='原始' ? storedLocals.get(r.name) : undefined;
    assert.equal(normalize(r.canonical),stored??normalize(r.expression),key+' AST');
    assert.equal(r.saved,r.canonical,key+' saved formula');
    assert.ok(Object.hasOwn(r,'value')&&Object.hasOwn(r,'reopened')&&r.same===true,key+' round trip');
    assert.deepEqual(r.reopened,r.value,key+' saved result');
    if(r.mode==='原始'&&additions.has(r.name)){
      assert.notEqual(r.evaluation.type,'error',key);
      const expected=additions.get(r.name).value;
      if (typeof expected==='number') assert.ok(typeof r.value==='number' && Math.abs(r.value-expected)<1e-9,key+' '+r.value+' reference '+expected);
      else assert.equal(r.value,expected,key+' reference');
    }
  }
  assert.equal(remaining.size,0,'missing calls '+[...remaining].slice(0,8).join(', '));
}

export function checkTrace(trace,inventory,legacy){
  const names=new Set();
  for(const row of trace){
    assert.ok(row.length===6&&Number(row[4])>0,'invalid transaction row '+row);
    assert.ok(!['forbidden','bytes'].includes(row[3]),'prohibited operation '+row);
    if(row[2]==='function')names.add(row[1]);
  }
  // Names introduced after K2 are exercised by the separate seven-mode matrix.
  // Do not filter arbitrary unknown names from the observed set.
  const expected=inventory.filter(x=>x.observedResult&&!additions.has(x.name)).map(x=>x.name).sort();
  if(!legacy)for(const name of additions.keys())names.delete(name);
  assert.deepEqual([...names].sort(),expected,'missing or unregistered non-error evaluations');
  return expected.length;
}
