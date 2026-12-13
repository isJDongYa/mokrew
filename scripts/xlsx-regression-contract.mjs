// Round two has a fixed set of independent WPS examples. Local coverage grows
// separately. A new local name needs a real call and a reviewed expected value.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import expressions from './xlsx-k2-expressions.json' with {type:'json'};
export const legacyNames=Object.keys(expressions).sort();
assert.equal(legacyNames.length,477);
export const additions=new Map([
  ['MIDB',     {round:3,expression:'MIDB("A中B",2,2)',value:'中'}],
  ['PHONETIC', {round:3,expression:'PHONETIC(B3)',value:''}],
  ['RIGHTB',   {round:3,expression:'RIGHTB("A中B",3)',value:'中B'}],
]);
export const modes=['原始','省略','错误','空白','引用','数组','易变'];
export const sha=data=>createHash('sha256').update(data).digest('hex');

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

export function checkMatrix(rows,local,{legacy=false}={}){
  const items=legacy?local.filter(x=>legacyNames.includes(x.name)):local;
  const expected=new Map(items.map((item,i)=>[item.name,{item,address:'P'+(10+i)}]));
  const remaining=new Set(items.flatMap(x=>modes.map(mode=>x.name+'/'+mode)));
  const normalize=f=>f?.replace(/_xlfn\.|_xlws\./giu,'');
  for(const r of rows){
    const key=r.name+'/'+r.mode;
    assert.ok(remaining.delete(key),'unexpected or repeated call '+key);
    const {item,address}=expected.get(r.name);
    assert.equal(r.address,address,key);
    assert.equal(r.expression,expressionFor(item,r.mode,legacy),key+' expression');
    assert.ok(r.evaluation?.type&&Array.isArray(r.evaluation.nodes)&&r.evaluation.nodes.length===r.evaluation.count,key+' direct call');
    assert.equal(normalize(r.canonical),normalize(r.expression),key+' AST');
    assert.equal(r.saved,r.canonical,key+' saved formula');
    assert.ok(Object.hasOwn(r,'value')&&Object.hasOwn(r,'reopened')&&r.same===true,key+' round trip');
    assert.deepEqual(r.reopened,r.value,key+' saved result');
    if(r.mode==='原始'&&additions.has(r.name)){
      assert.notEqual(r.evaluation.type,'error',key);
      assert.equal(r.value,additions.get(r.name).value,key+' reference');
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
