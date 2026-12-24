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
import {verify} from './support/standard-verify.mjs';
import {installed} from '../document-check.mjs';
import {witness} from './support/standard-sources.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {deflateSync} from 'node:zlib';
import {out, engine, parse, compile, save, sha} from './support/runtime.mjs';
import {dict, ref, obj, name, apply, store, open} from './support/standard-session.mjs';

const {createPdfIncrementalUpdate:fixture}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {inspectPdfFontFields:inspect}=await engine('font/pdfFontFields');
const {pdfFontFileStreamForDescriptor:select}=await engine('font/pdfFontDescriptors');
const {decodePdfEmbeddedStreamData:decode}=await engine('filters/pdfEmbeddedStreamData');
const raw=stem=>witness(stem);
const options={strictSyntax:true,strictPageTree:true,repairPageTree:false};
const tree=(bytes,n)=>parse(bytes,{...options,...(n?{fontChecks:[ref(n)]}:{})});
const read=(d,n)=>d.model.resolve(ref(n));
const entries=v=>(v.kind==='stream'?v.dict:v).entries;
const stream=(data,marks={})=>({kind:'stream',dict:dict({...marks,Length:data.length}),data});
const delta = join(out, 'delta.ttf');
verify('font-fields', 'fixture', delta);
const only=readFileSync(delta);
const records={};
function change(ast,n,patch) {
  const value=read(ast,n);
  const fields=dict(Object.fromEntries(Object.entries({...entries(value),...patch}).filter(([,v])=>v!==undefined)));
  return obj(n,value.kind==='stream'?{...value,dict:fields}:fields);
}
function edit(stem,bytes,num) {
  const before=tree(store(stem,bytes),num);
  assert.deepEqual(compile(before),bytes);
  const snapshot=d=>inspect(d.model,ref(num));
  const base=snapshot(before);
  assert.deepEqual(base.issues,[]);
  const s=open(stem+'.pdf',bytes);
  try {
    const title='Font selection '+stem;
    assert.ok(s.apply({operation:'setMetadata',values:{Title:title}}).changed);
    assert.deepEqual(snapshot(s.ast()),base);
    assert.ok(s.undo());assert.deepEqual(snapshot(s.ast()),base);
    assert.ok(s.redo());assert.deepEqual(snapshot(s.ast()),base);
    const output=store(stem+'-out',s.serialize());s.close();
    const reopened=tree(output,num);
    assert.deepEqual(snapshot(reopened),base);
    assert.equal(reopened.model.resolve(reopened.model.trailer.entries.Info).entries.Title,title);
    assert.deepEqual(output.subarray(0,bytes.length),bytes);
    save(stem,{input:sha(bytes),output:sha(output),num,base,history:true});
    return {before,base,num,reopened};
  }catch(error){s.close();throw error;}
}
for (const [stem,num] of [['F091',8],['F165',11],['F057',6],['F121',17],['F116',10],['F112',7]])
  test(stem+' font and file survive storage',()=>{records[stem]=edit(stem,raw(stem),num)});

function trial(code,base) {
  const {before,num}=records[base],results=[];
  return {results,check(label,objects,expected) {
    const bytes=store(code+'-'+label,fixture(before.model,{objects}));
    const actual=inspect(tree(bytes).model,ref(num));
    results.push({label,base,num,sha256:sha(bytes),expected,actual});
    if (expected) {
      const failure={code:'pdf-font.'+expected};
      assert.throws(()=>tree(bytes,num),failure);
      assert.throws(()=>apply(before,{objects}),failure);
      return;
    }
    assert.deepEqual(actual.issues,[]);
    const after=compile(apply(before,{objects}));
    assert.deepEqual(inspect(tree(after,num).model,ref(num)),actual);
    return actual;
  }};
}

for (const [id,stem,glyph] of [[61,'F165','X'],[85,'F057','A'],[109,'F121','A'],[151,'F091','H']]) {
  const code='S12-'+String(id).padStart(3,'0');
  test(code+' Latin repertoire, alternate script and /CapHeight',()=>{
    const {before,base}=records[stem];
    const n=base.descriptor.objectNumber;
    assert.equal(base.glyph.character,glyph);assert.ok(base.cap>0);
    const {check,results}=trial(code,stem);
    const drop=change(before,n,{CapHeight:undefined});
    check('omit',[drop],'missing-required');
    check('type',[change(before,n,{CapHeight:'height'})],'type');
    assert.equal(check('adjusted',[change(before,n,{CapHeight:base.cap+1})]).cap,base.cap+1);
    const objects=[drop];
    if(stem==='F165') {
      const data=Buffer.from(read(before,10).data.toString('latin1').replace('<0058>','<0394>').replace('<0059>','<0398>'),'latin1');
      objects.push(obj(10,stream(data)));
    } else if(stem==='F091') {
      const data=Buffer.from(read(before,7).data.toString('latin1').replace('<0048>','<0394>'),'latin1');
      objects.push(obj(7,stream(data)),change(before,8,{Encoding:dict({Type:name('Encoding'),Differences:[72,name('Delta')]}),
        CharProcs:dict({Delta:ref(5)})}));
    } else if(stem==='F121') {
      objects.push(obj(23,stream(only,{Length1:only.length})));
    } else {
      objects.push(obj(13,stream(only,{Subtype:name('OpenType')})));
    }
    const inactive=check('greek',objects);
    assert.equal(inactive.glyph,undefined);
    assert.equal(inactive.cap,undefined);
    save(code,{stem,n,base,results});
  });
}

test('S12-049 Identity and stream mapping, required only for version 2.0 with FontFile2',()=>{
  const code='S12-049';
  const target=records.F057.before;
  const first=trial(code,'F057'),second=trial(code,'F116');
  const id=read(target,10).entries.CIDToGIDMap;
  assert.deepEqual(id,ref(12));
  const map=read(target,12);
  assert.equal(map.data.length,208);
  first.check('wrong-name',[change(target,10,{CIDToGIDMap:name('Other')})],'identity');
  first.check('type',[change(target,10,{CIDToGIDMap:4})],'identity');
  first.check('odd',[obj(12,stream(map.data.subarray(1)))],'word-count');
  const other=records.F116.before;
  assert.equal(read(other,14).entries.CIDToGIDMap.value,'Identity');
  const promote=ast=>change(ast,ast.model.trailer.entries.Root.objectNumber,{Version:name('2.0')});
  first.check('open-type',[promote(target),change(target,10,{CIDToGIDMap:undefined})]);
  const missing=change(other,14,{CIDToGIDMap:undefined});
  second.check('legacy',[missing]);
  second.check('required',[promote(other)]);
  second.check('absent',[promote(other),missing],'missing-required');
  save(code,{first:first.results,second:second.results,hash:sha(map.data)});
});

test('S12-186 decoded font size belongs to the owner type',()=>{
  const code='S12-186',first=trial(code,'F116'),second=trial(code,'F121');
  for(const [t,k,n] of [[first,'F116',21],[second,'F121',23]]) {
    const {before}=records[k],v=read(before,n),length=decode(before.model.objects,v).length;
    assert.equal(length,v.dict.entries.Length1);
    t.check(k+'-remove',[change(before,n,{Length1:undefined})],k==='F121'?'missing-required':undefined);
    for(const [label,value] of [['wrong',length+1],['negative',-1],['type',false]])
      t.check(k+'-'+label,[change(before,n,{Length1:value})],'decoded-length');
  }
  save(code,{first:first.results,second:second.results});
});

test('S12-131 signed Type 1, exact byte string and deprecated use',()=>{
  const code='S12-131',n=285;
  const bytes=store('F005',raw('F005'));
  const source=tree(bytes,n);
  const result=inspect(source.model,ref(n));
  assert.equal(result.role,'Type1');
  assert.equal(result.descriptor.objectNumber,279);
  assert.ok(result.charSet.includes('/M/P/'));
  assert.throws(()=>open('F005.pdf',bytes),{code:'PDF_SIGNED_EDITING_BLOCKED'});
  assert.deepEqual(store('F005-retained',compile(source)),bytes);
  const simple=records.F112.before;
  const make=(CharSet,version=false)=>fixture(simple.model,{objects:[
    change(simple,6,{CharSet}),change(simple,7,{Subtype:name('Type1')}),
    ...(version?[change(simple,simple.model.trailer.entries.Root.objectNumber,{Version:name('2.0')})]:[]),
  ]});
  const variants=[];
  for(const [label,value,v2] of [['ascii','/H'],['bytes','/H/\xe9'],['omitted',undefined],['legacy','/H',true]]) {
    const key=code+'-'+label;
    const {base}=edit(key,make(value,v2),7);
    assert.equal(base.charSet,value);
    assert.equal(Boolean(base.deprecated),Boolean(v2));
    variants.push({key,base});
  }
  assert.throws(()=>tree(store(code+'-type',make(false)),7),{code:'pdf-font.type'});
  save(code,{variants,result,signed:true,source:sha(bytes)});
});

const keys=['DL','DecodeParms','F','FDecodeParms','FFilter','Filter','Length','Length1','Length2','Length3','Metadata','Subtype'];
function fontProgram(key) {
  const basic=read(records.F112.before,5);
  const lengths={...basic.dict.entries};
  const packed=deflateSync(basic.data);
  if (key==='DL') return stream(basic.data,{...lengths,DL:basic.data.length});
  if (['Filter','DecodeParms'].includes(key))
    return stream(packed,{...lengths,Filter:[name('FlateDecode')],DecodeParms:[dict({Predictor:1})]});
  if (['F','FFilter','FDecodeParms'].includes(key))
    return stream(Buffer.alloc(0),{...lengths,F:ref(112),FFilter:[name('FlateDecode')],FDecodeParms:[dict({Predictor:1})]});
  if (key==='Metadata') return stream(basic.data,{...lengths,Metadata:ref(114)});
  if (key==='Subtype') return stream(basic.data,{...lengths,Subtype:name('Type1C')});
  return stream(basic.data,lengths);
}
const extra=key=>['F','FFilter','FDecodeParms'].includes(key)?[
    obj(112,dict({Type:name('Filespec'),F:'Letter.pfb',UF:'Letter.pfb',EF:dict({F:ref(113),UF:ref(113)})})),
    obj(113,stream(deflateSync(read(records.F112.before,5).data),{Type:name('EmbeddedFile')})),
  ]:key==='Metadata'?[obj(114,stream(Buffer.from('<x:xmpmeta xmlns:x="adobe:ns:meta/"/>'),{Type:name('Metadata'),Subtype:name('XML')}))]:[];
for (const [index,key] of keys.entries()) {
  const code='S12-'+(167+index);
  test(code+' /'+key+' cannot make /FontFile a CID embedding',()=>{
    const body=fontProgram(key);
    const rawValue=body.dict.entries[key];
    assert.ok(rawValue!=null);
    const expected=sha(read(records.F112.before,5).data);
    const rows=[];
    for (const [stem,n,font,slot] of [['F165',8,11,'FontFile3'],['F116',18,10,'FontFile2']]) {
      const base=tree(raw(stem));
      const root=read(base,n);
      const original=select(base.model.objects,root,read(base,font));
      assert.equal(original.sourceKind,slot);
      const probe=code+'-'+stem;
      const replacements=keep=>[change(base,n,{[slot]:keep?root.entries[slot]:undefined,FontFile:ref(111)}),
        obj(111,body),...extra(key)];
      const invalid=objects=>fixture(base.model,{objects});
      const reject=error=>error.code==='pdf-field.invalid-context' && error.detail.path[0]==='FontFile';
      // Validate both a conflict and a sole invalid program. The exclusion
      // of the invalid slot cannot depend on a second program being present.
      for (const keep of [false,true]) {
        const objects=replacements(keep);
        assert.throws(()=>apply(base,{objects}),reject);
        const token=probe+(keep?'-both':'-only');
        const input=store(token,invalid(objects));
        const imported=tree(input);
        assert.deepEqual(compile(imported),input);
        const issue=imported.diagnostics.find(d=>d.code==='pdf-field.invalid-context' && d.detail.path[0]==='FontFile');
        assert.ok(issue);
        assert.throws(()=>parse(input,{...options,strictFields:true}),e=>e.code===issue.code);
        const selected=select(imported.model.objects,read(imported,n),read(imported,font));
        assert.equal(selected?.sourceKind,keep?slot:undefined);
        const program=read(imported,111);
        assert.deepEqual(program.dict.entries[key],rawValue);
        const modified=change(imported,111,{[key]:false});
        assert.throws(()=>apply(imported,{objects:[modified]}),reject);
        const mutation=change(imported,imported.model.trailer.entries.Root.objectNumber,{XXAudit:code});
        const revised=store(token+'-preserve',compile(apply(imported,{objects:[mutation]})));
        const reopened=tree(revised);
        assert.deepEqual(read(reopened,111).dict.entries[key],rawValue);
        assert.deepEqual(read(reopened,111).data,program.data);
        const repair=change(reopened,n,{FontFile:undefined,[slot]:root.entries[slot]});
        const clean=store(token+'-corrected',compile(apply(reopened,{objects:[repair]})));
        const fixed=parse(clean,{...options,strictFields:true,fontChecks:[ref(font)]});
        assert.deepEqual(read(fixed,n),root);
        assert.equal(select(fixed.model.objects,read(fixed,n),read(fixed,font)).sourceKind,slot);
        rows.push({stem,n,font,slot,keep,token,source:sha(input),preserved:sha(revised),corrected:sha(clean),
          diagnostic:issue.detail,selected:selected?.sourceKind,offset:imported.objectNodes.get('111 0').source.offset});
      }
    }
    // Compare the permitted representation for the same physical field.
    if(key!=='Subtype') {
      const {before}=records.F112;
      const font=tree(store(code+'-legal',compile(apply(before,{objects:[obj(5,body),...extra(key)]}))),7);
      const selected=select(font.model.objects,read(font,6),read(font,7));
      assert.equal(selected.sourceKind,'FontFile');
      assert.equal(sha(decode(font.model.objects,selected.stream)),expected);
      assert.deepEqual(selected.stream.dict.entries[key],rawValue);
    } else {
      const {before}=records.F165;
      assert.equal(read(before,7).dict.entries.Subtype.value,'CIDFontType0C');
      assert.equal(read(before,8).entries.FontFile3.objectNumber,7);
    }
    save(code,{key,rawValue,rows,expected});
  });
}

after(() => verify('font-fields', out));
