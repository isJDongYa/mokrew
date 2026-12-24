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
import {after} from 'node:test';
import {verify as verifyFiles} from './support/standard-verify.mjs';
import {installed} from '../document-check.mjs';
import {witness} from './support/standard-sources.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {inflateSync} from 'node:zlib';
import {parse, compile, sha, save, out} from './support/runtime.mjs';
import {ref, obj, apply, store, dict, open, name} from './support/standard-session.mjs';

const {createPdfIncrementalUpdate:fixture}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const raw=stem=>witness(stem);
const options={repairPageTree:false,strictSyntax:true,strictPageTree:true};
const strict=bytes=>parse(bytes,{...options,strictContainers:true});
const bytes=store('F167',raw('F167'));
const source=strict(bytes);
const entry=(tree,id)=>tree.objectNodes.get(id+' 0');
const fields=(tree,id)=>entry(tree,id).value.dict.entries;
const generations=tree=>tree.model.xref.revisions.map(s=>s.startOffset);

function verify(ast) {
  const font=ast.model.resolve(ast.model.resolve(ast.model.getPages()[0].dict.entries.Resources).entries.Font.entries.F);
  assert.equal(font.entries.BaseFont.value,'Helvetica');
  const inner=entry(ast,4),outer=entry(ast,10);
  assert.equal(outer.value.entries.ca,0.3);
  const sources=[inner.source,outer.source];
  const links=sources.map(t=>[t.kind,t.objectStreamNumber,t.objectStreamIndex]);
  assert.deepEqual(links,[['compressed',7,0],['compressed',8,0]]);
  return {sources,values:[inner.value,outer.value]};
}
const base=verify(source);
function snapshot(tree,n,key) {
  const node=entry(tree,n);
  const field=fields(tree,n)[key];
  const linked=tree.model.resolve(field);
  if (field?.kind==='ref') assert.ok(linked);
  return {version:tree.source.effectiveVersion,field,source:node.source,hash:sha(node.value.data),
    target:linked?.kind==='dict'?Object.keys(linked.entries).sort():linked?.kind==='stream'?sha(linked.data):undefined};
}

function literal(x) {
  if (x?.kind==='name') return '/'+x.value;
  if (x?.kind==='ref') return x.objectNumber+' '+x.generationNumber+' R';
  if (Array.isArray(x))return '['+x.map(literal).join(' ')+']';
  if (x?.kind==='dict') return '<<'+Object.entries(x.entries).map(([k,v])=>'/'+k+' '+literal(v)).join('')+'>>';
  return String(x);
}
function variant(n,key,value) {
  const span=entry(source,n).source.valueSpan;
  const entries={...fields(source,n)};
  if (value===undefined) delete entries[key];
  else entries[key]=value;
  const text=literal(dict(entries)).replaceAll(' /','/').replaceAll(' [','[').replaceAll(' <<','<<');
  const width=span.endOffset-span.startOffset;
  assert.ok(text.length<=width,'slot '+n+' too small for '+text);
  const input=Buffer.from(bytes);
  input.write(text.padEnd(width),span.startOffset,'ascii');
  return input;
}
function check(id,n,key,tag,replacement,valid=false) {
  const data=store(id+'-'+tag,variant(n,key,replacement));
  const outcome={tag,replacement,sha256:sha(data)};
  let tree;
  try {tree=parse(data,options)}
  catch(error) {
    assert.ok(!valid && (error instanceof Error));
    assert.ok(error.objectStreamNumber===n || error.offset!==undefined || /(?:xref|stream|catalog|page|filter|compressed|resolve)/iu.test(error.message),error.message);
    assert.throws(()=>strict(data));
    return {...outcome,rejected:true,error:{reason:error.message,code:error.code,offset:error.offset??error.containerOffset,
      objectStreamNumber:error.objectStreamNumber}};
  }
  assert.deepEqual(tree.source.crossReferenceRepairs,[]);
  const issues=tree.source.containerIssues;
  if (valid) {
    assert.deepEqual(issues,[]);
    strict(data);
    assert.deepEqual(verify(tree).values,base.values);
    const actual=fields(tree,n)[key];
    assert.deepEqual(actual,replacement);
    assert.deepEqual(compile(tree),data);
    return {...outcome,valid:true};
  }
  assert.ok(issues.length,'no diagnosis for '+key+' '+tag);
  assert.ok(issues.some(d=>d.field===key || ['Filter','F','FFilter'].includes(key) &&
    ['DecodeParms','FDecodeParms','FFilter'].includes(d.field)),JSON.stringify(issues));
  assert.throws(()=>strict(data),e=>e.code===issues[0].code);
  return {...outcome,issues};
}

test('F167 native edit, history, storage, reparse and cold member lookups',()=>{
  const session=open('F167.pdf',bytes);
  const title='Physical stream probe';
  try {
    const check=()=>assert.deepEqual(verify(session.ast()).values,base.values);
    const info=()=>session.ast().model.resolve(session.ast().model.trailer.entries.Info)?.entries.Title;
    check();const old=info();
    assert.ok(session.apply({operation:'setMetadata',values:{Title:title}}).changed);
    check();assert.equal(info(),title);
    assert.ok(session.undo());check();assert.equal(info(),old);
    assert.ok(session.redo());check();assert.equal(info(),title);
    const written=store('F167-edited',session.serialize());
    session.close();
    const after=strict(written);
    assert.equal(after.model.resolve(after.model.trailer.entries.Info).entries.Title,title);
    assert.deepEqual(written.subarray(0,bytes.length),bytes);
    assert.deepEqual(verify(after).values,base.values);
    assert.deepEqual(generations(after).slice(1),generations(source));
    save('storage',{base,original:sha(bytes),output:sha(written),generations:generations(after),history:true});
  } catch(e) {session.close();throw e;}
});

const specs=[
  [55,7,'DL',-1,true],[56,7,'DecodeParms',7,true],[57,8,'Extends',ref(8),true],
  [58,8,'F',name('Bad')],[59,8,'FDecodeParms',7,true],[60,8,'FFilter',name('Unknown')],
  [61,7,'Filter',name('Unknown')],[62,7,'First',-1],[63,7,'Length',0],[64,7,'N',-1],[65,7,'Type',name('Bad')],
  [117,12,'DL',-1,true],[118,12,'DecodeParms',7,true],[124,12,'Filter',name('Unknown')],
  [128,12,'Length',0],[130,12,'Root',ref(99)],[131,12,'Size',0],[132,12,'Type',name('Bad')],[133,12,'W',[0,0,0]],
];
for (const [num,n,key,bad,optional] of specs) {
  const id='S11-'+String(num).padStart(3,'0');
  test(id+' '+n+' /'+key,()=>{
    const edited=strict(readFileSync(join(out,'F167-edited.pdf')));
    const before=snapshot(source,n,key),after=snapshot(edited,n,key);
    assert.ok(before.field!=null);
    assert.deepEqual({...before,source:null},{...after,source:null});
    assert.equal(before.source.offset,after.source.offset);
    const stream=entry(source,n).value;
    const changed={...stream,dict:dict({...stream.dict.entries,[key]:bad})};
    assert.throws(()=>apply(source,{objects:[obj(n,changed)]}),{code:'pdf-container.managed'});
    const results=[check(id,n,key,'omit',undefined,optional),check(id,n,key,'type',false),check(id,n,key,'bad',bad)];
    if (n===12) results.push(check(id,n,key,'indirect',ref(6)));
    if (key==='Extends') results.push(check(id,n,key,'direct',dict({})),check(id,n,key,'wrong-target',ref(6)));
    if (key==='W') results.push(check(id,n,key,'wide',[1,6,2]),check(id,n,key,'short',[1,4]),check(id,n,key,'negative',[1,-1,2]));
    save(id,{n,key,managed:true,before,after,results});
  });
}


test('S11-126 declared and implicit ranges',()=>{
    const id='S11-126',n=12,key='Index';
    const set=[0,13];
    const on=store(id+'-set',variant(n,key,set));
    const tree=strict(on);
    assert.deepEqual([...tree.model.xref.entries.keys()],[...source.model.xref.entries.keys()]);
    assert.deepEqual(verify(tree).values,base.values);
    const stream=entry(tree,n).value;
    assert.throws(()=>apply(tree,{objects:[obj(n,{...stream,dict:dict({...stream.dict.entries,Index:[1]})})]}),
      {code:'pdf-container.managed'});
    const session=open('ranges.pdf',on);
    const command={operation:'setMetadata',values:{Title:'Range check'}};
    assert.ok(session.apply(command).changed && session.undo() && session.redo());
    const output=store(id+'-output',session.serialize());
    session.close();
    const again=strict(output);
    assert.deepEqual(fields(again,n).Index,set);
    assert.deepEqual(verify(again).values,base.values);
    const results=[check(id,n,key,'omit',undefined,true),check(id,n,key,'type',false),
      check(id,n,key,'bad',[0,1,2]),check(id,n,key,'overlap',[0,1,0,1]),check(id,n,key,'overflow',[0,14]),
      check(id,n,key,'indirect',ref(6))];
    save(id,{n,key,managed:true,results,before:snapshot(tree,n,key),after:snapshot(again,n,key)});
});

function stream(props,data) {return {kind:'stream',dict:dict({...props,Length:data.length}),data}}
function bareXref(data,patch) {
  const x=entry(source,12);
  const original=x.source.valueSpan.startOffset;
  const extra={...x.value.dict.entries,Length:data.length,...patch};
  for (const k of Object.keys(extra)) if (extra[k]===undefined) delete extra[k];
  return Buffer.concat([bytes.subarray(0,original),Buffer.from(literal(dict(extra))+'\nstream\n','latin1'),data,
      Buffer.from('\nendstream\nendobj\nstartxref\n'+x.source.offset+'\n%%EOF\n','latin1')]);
}
test('raw storage when the filter is absent and paired arrays when present',()=>{
  const seven=entry(source,7).value, ext=entry(source,8).value;
  const binary=entry(source,11).value,table=entry(source,12).value;
  const rawInner=inflateSync(seven.data),rawEmbedded=inflateSync(binary.data);
  const rawTable=inflateSync(table.data);
  const remove=(o,keys)=>Object.fromEntries(Object.entries(o).filter(([k])=>!keys.includes(k)));
  const body=remove(seven.dict.entries,['Filter','DecodeParms']);
  const file=remove(ext.dict.entries,['FFilter','FDecodeParms']);
  const external=stream({...binary.dict.entries,Params:dict({Size:rawEmbedded.length})},rawEmbedded);
  const inputs={
    'raw-inline':fixture(source.model,{objects:[obj(7,stream(body,rawInner))]}),
    'raw-embedded':fixture(source.model,{objects:[obj(11,external),obj(8,stream(file,ext.data))]}),
    'inline-switch':fixture(source.model,{objects:[obj(8,stream(remove(file,['F']),rawEmbedded))]}),
    'raw-table':bareXref(rawTable,{Filter:undefined,DecodeParms:undefined}),
    'paired-table':bareXref(table.data,{Filter:[name('FlateDecode')],DecodeParms:[dict({Predictor:1})]}),
    'paired-objects':fixture(source.model,{objects:[
      obj(7,stream({...body,Filter:[name('FlateDecode')],DecodeParms:[dict({Predictor:1})]},seven.data)),
      obj(8,stream({...file,FFilter:[name('FlateDecode')],FDecodeParms:[dict({Predictor:1})]},ext.data)),
    ]}),
  };
  const controls={};
  for (const [id,data] of Object.entries(inputs)) {
    const copy=store(id,data);
    const tree=strict(copy);
    assert.deepEqual(verify(tree).values,base.values);
    assert.deepEqual(compile(tree),copy);
    controls[id]={sha256:sha(copy),fields:[7,8,12].map(n=>fields(tree,n))};
  }
  for(const [n,key] of [[7,'DecodeParms'],[8,'FDecodeParms'],[12,'DecodeParms']]) {
    const input=n===12 ? bareXref(table.data,{Filter:[name('FlateDecode')],DecodeParms:[null,null]}) :
      fixture(source.model,{objects:[obj(n,stream({...fields(source,n),[n===8?'FFilter':'Filter']:[name('FlateDecode')],
        [key]:[null,null]},entry(source,n).value.data))]});
    const copy=store('wrong-arity-'+n,input);
    const tree=parse(copy,options);
    assert.ok(tree.source.containerIssues.some(d=>d.field===key && d.code==='pdf-container.filter-arity'));
    assert.throws(()=>strict(copy),{code:'pdf-container.filter-arity'});
    controls['arity-'+n]={sha256:sha(copy),issues:tree.source.containerIssues};
  }
  save('storage-controls',controls);
});

test('object stream descriptor values resolve through ordinary indirect objects',()=>{
    const more=[obj(13,1),obj(14,4),obj(15,name('ObjStm'))];
    const entry7=entry(source,7).value;
    const props={...entry7.dict.entries,N:ref(13),First:ref(14),Type:ref(15)};
    const alt=store('indirect-object',fixture(source.model,{objects:[obj(7,stream(props,entry7.data)),...more]}));
    const tree=strict(alt);
    assert.deepEqual(verify(tree).values,base.values);
    for(const k of ['N','First','Type']) assert.deepEqual(tree.model.resolve(fields(tree,7)[k]),fields(source,7)[k]);
});

after(() => verifyFiles('physical', out));
