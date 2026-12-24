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
import {out, engine, save, parse, compile, sha} from './support/runtime.mjs';
import {open, dict, obj, patch, ref, name, store, apply} from './support/standard-session.mjs';

const {inspectPdfImageFields:inspect}=await engine('image/pdfImageFields');
const {decodePdfImagePixels:decode}=await engine('image/pdfImagePixels');
const {resolvePdfImageMask:mask}=await engine('image/pdfImages');
const {createPdfImageEncodingContext:context}=await engine('content/pdfStreamContexts');
const {createPdfIncrementalUpdate:fixture}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const docs={};
const read=(d,n)=>d.model.resolve(ref(n));
const entries=v=>(v.dict??v).entries;
const tree=(b,ns=[])=>parse(b,{repairPageTree:false,strictPageTree:true,strictSyntax:true,imageChecks:ns.map(n=>ref(n))});
function pixels(d,n) {
  const ctx=context(d.model.objects),stream=read(d,n);
  const stencil=mask(ctx,stream);
  if (!stencil) return decode(ctx,stream).rgba;
  return Buffer.concat([Buffer.of(stencil.opaqueBit),stencil.data]);
}
function record(d,n) {
  const detail=inspect(d.model,ref(n));
  const stream=read(d,n);
  return {detail,fields:entries(stream),raw:sha(stream.data),pixels:sha(pixels(d,n))};
}
const witnesses={F001:[5],F005:[6,7],F087:[5,6,7],F088:[5],F093:[6,7,8],F120:[13,14],
  F163:[5,7],F173:[10,13,16],F183:[21]};
for (const [file,ns] of Object.entries(witnesses)) test(file+' strict image resources and retention',()=>{
  const input=store(file,witness(file));
  const ast=tree(input,ns);
  docs[file]=ast;
  const snapshot=d=>Object.fromEntries(ns.map(n=>[n,record(d,n)]));
  assert.deepEqual(input,compile(ast));
  const original=snapshot(ast);
  if (file==='F005') {
    assert.throws(()=>open(file+'.pdf',input),{code:'PDF_SIGNED_EDITING_BLOCKED'});
    const output=store(file+'-out',compile(ast));
    assert.deepEqual(input,output);
    assert.deepEqual(original,snapshot(tree(output,ns)));
    save(file,{original,signed:true,input:sha(input),output:sha(output)});
    return;
  }
  const editor=open(file+'.pdf',input);
  try {
    assert.ok(editor.apply({operation:'setMetadata',values:{Title:'Image test '+file}}).changed);
    assert.deepEqual(original,snapshot(editor.ast()));
    assert.ok(editor.undo());assert.deepEqual(original,snapshot(editor.ast()));
    assert.ok(editor.redo());assert.deepEqual(original,snapshot(editor.ast()));
    const output=store(file+'-out',editor.serialize());
    editor.close();
    assert.deepEqual(output.subarray(0,input.length),input);
    const opened=tree(output,ns);
    assert.equal(opened.model.resolve(opened.model.trailer.entries.Info).entries.Title,'Image test '+file);
    assert.deepEqual(original,snapshot(opened));
    save(file,{original,input:sha(input),output:sha(output),undo:true,redo:true});
  } catch(error) { editor.close();throw error; }
});

function replace(d,n,fields) {
  const old=read(d,n);
  const next=dict(Object.fromEntries(Object.entries({...entries(old),...fields}).filter(([,v])=>v!==undefined)));
  return obj(n,old.kind==='stream'?{...old,dict:next}:next);
}

function field(id,file,num,key,body) {
  const code='S13-'+id;
  test(code+' '+file+' '+num+' /'+key,()=>{
    const cases=[];
    const original=record(docs[file],num);
    assert.notEqual(original.fields[key],undefined);
    const variant=(stem,n,label,fields,expected,extra=[],sample=n)=>{
      const d=docs[stem];
      const objects=[replace(d,n,fields),...extra];
      const variant=store(code+'-'+label,fixture(d.model,{objects}));
      const imported=tree(variant);
      const detail=inspect(imported.model,ref(n));
      const result={label,stem,n,hash:sha(variant),expected,detail,fields:entries(read(imported,n))};
      cases.push(result);
      if (expected) {
        const error={code:'pdf-image.'+expected};
        assert.equal(detail.issues[0].reason,expected);
        assert.throws(()=>tree(variant,[n]),error);
        const selected=tree(d.model.originalBytes,[n]);
        assert.throws(()=>apply(selected,{objects}),error);
      } else {
        assert.deepEqual(detail.issues,[]);
        const actual=compile(apply(d,{objects}));
        const reopened=tree(actual,[n]);
        assert.deepEqual(detail,inspect(reopened.model,ref(n)));
        assert.deepEqual(entries(read(reopened,n)),result.fields);
        const before=pixels(d,sample),after=pixels(reopened,sample);
        result.sample=sample;
        result.old=sha(before);result.new=sha(after);
        result.pixel=after.subarray(0,16).toString('hex');
        result.changed=result.old!==result.new;
        assert.deepEqual(pixels(imported,sample),after);
      }
      return result;
    };
    body(original,variant);
    assert.ok(cases.length);
    save(code,{file,num,key,original,cases});
  });
}

field(415,'F001',5,'BitsPerComponent',(base,run)=>{
  assert.equal(base.fields.BitsPerComponent,8);
  for (const [v,r] of [[undefined,'missing-required'],['8','type'],[3,'depth']])
    run('F001',5,r,{BitsPerComponent:v},r);
  run('F120',14,'jpeg',{BitsPerComponent:4},'byte-depth');
  run('F088',5,'version',{BitsPerComponent:16},'depth');
  assert.equal(run('F087',5,'stencil',{BitsPerComponent:undefined}).changed,false);
  const jpeg=run('F093',6,'jpx',{BitsPerComponent:undefined});
  assert.equal(jpeg.changed,false);
  assert.ok(inspect(docs.F093.model,ref(6)).ignored.includes('BitsPerComponent'));
});
field(416,'F001',5,'ColorSpace',(base,run)=>{
  assert.equal(base.detail.channels,3);
  run('F001',5,'omit',{ColorSpace:undefined},'missing-required');
  run('F001',5,'type',{ColorSpace:123},'space');
  run('F001',5,'name',{ColorSpace:name('Absent')},'space');
  run('F087',5,'stencil',{ColorSpace:name('DeviceGray')},'stencil');
  assert.equal(run('F001',5,'array',{ColorSpace:[name('DeviceRGB')]}).changed,false);
  assert.equal(run('F093',7,'jpx',{ColorSpace:undefined}).changed,false);
});
field(418,'F005',7,'Decode',(base,run)=>{
  assert.deepEqual(base.fields.Decode,[0,1,0,1,0,1]);
  run('F087',7,'type',{Decode:false},'numbers');
  run('F087',7,'short',{Decode:[0,1]},'components');
  assert.equal(run('F087',7,'omit',{Decode:undefined}).changed,false);
  assert.equal(run('F087',7,'reverse',{Decode:[1,0,0,1,1,0]}).pixel.slice(0,8),'eb5a2140');
  assert.equal(run('F093',6,'jpx',{Decode:[0,1,0,1,0,1]}).changed,false);
  assert.ok(inspect(docs.F093.model,ref(6)).ignored.includes('Decode'));
});
field(430,'F163',7,'ImageMask',(base,run)=>{
  assert.equal(base.detail.role,'stencil');
  run('F163',7,'type',{ImageMask:1},'type');
  run('F163',7,'omit',{ImageMask:undefined},'missing-required');
  run('F163',7,'depth',{BitsPerComponent:8},'single-bit');
  run('F163',7,'color',{ColorSpace:name('DeviceGray')},'stencil');
  run('F163',7,'mask',{Mask:ref(8)},'stencil');
  assert.equal(run('F163',7,'optional-bits',{BitsPerComponent:undefined}).changed,false);
  assert.equal(run('F001',5,'default',{ImageMask:false}).detail.role,'image');
});
field(431,'F120',14,'Intent',(base,run)=>{
  assert.equal(base.detail.intent,'Saturation');
  assert.equal(run('F120',14,'absent',{Intent:undefined}).detail.intent,undefined);
  run('F120',14,'type',{Intent:'Perceptual'},'type');
  assert.equal(run('F120',14,'present',{Intent:name('Perceptual')}).detail.intent,'Perceptual');
  const stencil=run('F163',7,'ignored',{Intent:name('Saturation')});
  assert.equal(stencil.changed,false);assert.ok(stencil.detail.ignored.includes('Intent'));
});
field(434,'F173',16,'Mask',(base,run)=>{
  assert.deepEqual(base.fields.Mask,ref(13));
  assert.equal(run('F173',16,'absent',{Mask:undefined}).changed,true);
  run('F173',16,'type',{Mask:false},'invalid-stencil');
  run('F173',16,'ordinary',{Mask:ref(19)},'invalid-stencil');
  run('F173',16,'length',{Mask:[1,2]},'components');
  run('F173',16,'out-of-range',{Mask:[0,256,0,0,0,0]},'range');
  run('F173',16,'order',{Mask:[4,3,0,0,0,0]},'range');
  assert.equal(run('F173',16,'color-key',{Mask:[213,213,71,71,40,40]}).pixel.slice(6,8),'00');
  const override=run('F087',7,'soft-wins',{Mask:[20,20,90,90,222,222]});
  assert.equal(override.changed,false);assert.ok(override.detail.ignored.includes('Mask'));
  assert.equal(override.pixel.slice(6,8),'40');
});
field(439,'F088',5,'OPI',(base,run)=>{
  assert.deepEqual(base.detail.opi,['1.3']);
  run('F088',5,'type',{OPI:false},'type');
  assert.equal(run('F088',5,'omit',{OPI:undefined}).changed,false);
  assert.ok(run('F088',5,'deprecated',{},undefined,[patch(docs.F088,1,{Version:name('2.0')})]).detail.deprecated.includes('OPI'));
  const stencil=run('F087',5,'ignored',{OPI:base.fields.OPI});
  assert.ok(stencil.detail.ignored.includes('OPI'));assert.equal(stencil.changed,false);
});
field(441,'F005',7,'SMask',(base,run)=>{
  assert.deepEqual(base.fields.SMask,ref(6));
  run('F087',7,'type',{SMask:0},'invalid-alpha');
  run('F087',7,'stencil',{SMask:ref(5)},'invalid-alpha');
  run('F087',7,'self',{SMask:ref(7)},'invalid-alpha');
  assert.equal(run('F087',7,'opaque',{SMask:undefined}).pixel.slice(6,8),'ff');
  run('F093',7,'embedded',{SMask:ref(6)},'conflicting-alpha');
  run('F087',6,'gray',{ColorSpace:name('DeviceRGB')},'soft-gray');
});

for (const [id,n] of [[443,16],[471,10]]) field(id,'F173',10,'StructParent',(base,run)=>{
  assert.ok(base.detail.paired);
  assert.deepEqual(base.detail.owners,['22:0']);
  const d=docs.F173;
  const extra=n===16?[patch(d,22,{K:dict({Type:name('OBJR'),Pg:ref(3),Obj:ref(16)})}),replace(d,10,{StructParent:undefined})]:[];
  const linked=run('F173',n,'linked',{StructParent:1},undefined,extra);
  assert.equal(linked.detail.role,id===443?'image':'stencil');
  assert.equal(linked.detail.paired,true);
  run('F173',n,'missing',{StructParent:undefined},'missing-required',extra);
  run('F173',n,'type',{StructParent:'1'},'type',extra);
  run('F173',n,'unlinked',{StructParent:2},'structure-link',extra);
  run('F173',n,'other-parent',{StructParent:1},'structure-link',[...extra,patch(d,23,{Nums:[1,ref(21)]})]);
  assert.equal(run('F173',n,'unstructured',{StructParent:undefined},undefined,[replace(d,22,{K:undefined}),patch(d,23,{Nums:[]}),...(n===16?[replace(d,10,{StructParent:undefined})]:[])]).detail.paired,false);
});
field(459,'F087',5,'ImageMask',(base,run)=>{
  assert.equal(base.fields.ImageMask,true);
  for (const [label,v] of [['missing',undefined],['false',false],['type',1]])
    run('F173',13,label,{ImageMask:v},label==='type'?'type':'required-stencil');
  run('F087',5,'wrong-depth',{BitsPerComponent:4},'single-bit');
  run('F087',5,'invalid-decode',{Decode:[1,1]},'polarity');
  assert.equal(run('F087',5,'reverse',{Decode:[1,0]}).changed,true);
});
field(460,'F173',10,'Intent',(base,run)=>{
  assert.equal(base.fields.Intent.value,'RelativeColorimetric');
  assert.ok(base.detail.ignored.includes('Intent'));
  run('F173',10,'type',{Intent:6},'type');
  assert.equal(run('F173',10,'omit',{Intent:undefined}).changed,false);
  assert.equal(run('F173',13,'rename',{Intent:name('Saturation')},undefined,[],16).changed,false);
});
field(467,'F183',21,'OPI',(base,run)=>{
  assert.equal(base.fields.OPI.entries['1.3'].entries.F.objectNumber,20);
  assert.ok(base.detail.ignored.includes('OPI'));
  run('F183',21,'type',{OPI:123},'type');
  assert.equal(run('F183',21,'omit',{OPI:undefined}).changed,false);
  assert.equal(run('F183',21,'v2',{},undefined,[patch(docs.F183,1,{Version:name('2.0')})]).detail.deprecated[0],'OPI');
});
field(476,'F005',6,'BitsPerComponent',(base,run)=>{
  assert.equal(base.detail.role,'softMask');
  assert.equal(base.fields.BitsPerComponent,8);
  run('F087',6,'absent',{BitsPerComponent:undefined},'missing-required');
  run('F087',6,'type',{BitsPerComponent:'8'},'type');
  run('F087',6,'depth',{BitsPerComponent:7},'depth');
  run('F087',6,'byte',{BitsPerComponent:4,Filter:name('RunLengthDecode')},'byte-depth');
  run('F087',6,'single',{Filter:[name('CCITTFaxDecode')]},'single-bit');
  assert.equal(run('F087',6,'explicit',{BitsPerComponent:8},undefined,[],7).pixel.slice(6,8),'40');
});
field(487,'F087',6,'Intent',(base,run)=>{
  assert.equal(base.fields.Intent.value,'RelativeColorimetric');
  assert.ok(base.detail.ignored.includes('Intent'));
  run('F087',6,'type',{Intent:7},'type');
  for (const [label,Intent] of [['omit',undefined],['other',name('Saturation')]]) {
    const result=run('F087',6,label,{Intent},undefined,[],7);
    assert.equal(result.changed,false);
    assert.equal(result.pixel,'145ade40145adec0145ade40145adec0');
  }
});
for(const [id,key,original] of [[485,'Height',410],[495,'Width',1475]]) field(id,'F005',6,key,(base,run)=>{
  assert.equal(base.fields[key],original);
  for (const [label,value] of [['omit',undefined],['type','2'],['zero',0],['fraction',1.5]])
    run('F087',6,label,{[key]:value},'dimension');
  for (const [label,size] of [['match',2],['scaled',1]]) {
    const result=run('F087',6,label,{[key]:size},undefined,[],7);
    assert.equal(result.detail.role,'softMask');
  }
  run('F087',6,'matte-mismatch',{[key]:1,Matte:[0,0,0]},'matte-size');
  assert.equal(run('F087',6,'matte',{Matte:[0,0,0]},undefined,[],7).changed,true);
});

after(() => verify('images', out));
