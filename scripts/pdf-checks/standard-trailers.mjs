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
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {deflateSync, inflateSync} from 'node:zlib';
import {sample, parse, compile, engine, sha, save, out} from './support/runtime.mjs';
import {ref, obj, apply, store, dict, open, name} from './support/standard-session.mjs';

const {createPdfFile}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {PdfExternalXrefRequired}=await engine('document/pdfXref');
const file=key=>witness(key);
const options={repairPageTree:false,strictSyntax:true,strictPageTree:true};
const strict=(bytes,extra={})=>parse(bytes,{...options,...extra,strictContainers:true});
const id=['0102030405060708','1112131415161718'];
const toHex=x=>Buffer.from(x,'latin1').toString('hex');
const table=tree=>tree.model.xref.sections[0];
const trailer=tree=>table(tree).trailer.entries;
const info=a=>a.model.resolve(a.model.trailer.entries.Info)?.entries;
const report=tree=>({version:tree.source.effectiveVersion,pages:tree.model.getPages().length,
    sections:tree.model.xref.sections.map(x=>({kind:x.kind,offset:x.startOffset,side:x.externalFile})),
    trailer:trailer(tree),issues:tree.source.containerIssues,info:info(tree)});

function literal(value) {
  if (Array.isArray(value)) return '['+value.map(literal).join(' ')+']';
  if (value?.kind==='ref') return value.objectNumber+' '+value.generationNumber+' R';
  if (value?.kind==='dict') return '<< '+Object.entries(value.entries).filter(([,v])=>v!==undefined)
      .map(([k,v])=>'/'+k+' '+literal(v)).join(' ')+' >>';
  if (value?.kind==='name') return '/'+value.value.replaceAll('/','#2F');
  if (typeof value==='string') return '<'+toHex(value)+'>';
  return String(value);
}
// These replacements are invalid-input fixtures. They only touch the final
// dictionary, leaving every object offset and the stream data unchanged.
function replace(bytes,tree,patch) {
  const x=table(tree),start=bytes.indexOf('<<',x.startOffset);
  assert.ok(start>x.startOffset);
  const end=x.kind==='table'? x.endOffset : bytes.lastIndexOf('>>',bytes.indexOf('stream',start))+2;
  assert.equal(bytes.toString('ascii',end-2,end),'>>');
  return Buffer.concat([bytes.subarray(0,start),Buffer.from(literal(dict({...trailer(tree),...patch})),'latin1'),bytes.subarray(end)]);
}
function control(stem,bytes,tree,key,value,ok=false,extra={}) {
  const data=store(stem,replace(bytes,tree,{[key]:value}));
  const outcome={stem,key,sha256:sha(data),value};
  let actual;
  try {actual=strict(data,extra)} catch(error) {
    assert.ok(!ok,error.stack);
    assert.ok(error instanceof Error && !(error instanceof TypeError),error.stack);
    assert.match(error.message,/PDF|reference|stream|xref|offset|decod|filter|invalid|pages/iu);
    return {...outcome,code:error.code,detail:error.detail,message:error.message,offset:error.offset,rejected:true};
  }
  assert.ok(ok,'unexpected acceptance '+stem);
  assert.deepEqual(actual.source.crossReferenceRepairs,[]);
  assert.deepEqual(trailer(actual)[key],value);
  assert.deepEqual(compile(actual),data);
  return {...outcome,accepted:true,state:report(actual)};
}
function edit(stem,bytes,extra={},retained=[]) {
  const before=parse(store(stem,bytes),{...options,...extra});
  assert.deepEqual(compile(before),bytes);
  const session=open(stem+'.pdf',bytes,extra);
  const title='New revision '+stem;
  try {
    const old=info(session.ast());
    const change={operation:'setMetadata',values:{Title:title}};
    assert.ok(session.apply(change).changed);assert.equal(info(session.ast()).Title,title);
    const revised=info(session.ast());
    assert.ok(session.undo());assert.deepEqual(info(session.ast()),old);
    assert.ok(session.redo());assert.deepEqual(info(session.ast()),revised);
    const output=store(stem+'-edited',session.serialize());
    session.close();
    const after=parse(output,{...options,...extra,strictContainers:!retained.length});
    assert.deepEqual(after.source.containerIssues,retained);
    assert.equal(info(after).Title,title);
    assert.deepEqual(info(after),revised);
    assert.deepEqual(output.subarray(0,bytes.length),bytes);
    assert.deepEqual(after.model.xref.sections.slice(1).map(section=>section.startOffset),
      before.model.xref.sections.map(section=>section.startOffset));
    assert.deepEqual(after.model.xref.sections[1].trailer.entries,trailer(before));
    assert.equal(trailer(after).Prev,table(before).startOffset);
    assert.equal(after.model.getPages().length,before.model.getPages().length);
    assert.deepEqual(trailer(after).Root,trailer(before).Root);
    const prior=before.model.resolve(trailer(before).ID);
    if (prior) {
      assert.equal(trailer(after).ID[0],before.model.resolve(prior[0]));
      assert.notEqual(trailer(after).ID[1],before.model.resolve(prior[1]));
    }
    save(stem,{original:sha(bytes),output:sha(output),before:report(before),after:report(after),history:true});
    return {bytes,before,after,output};
  } catch(error) {session.close();throw error;}
}
const cases={};
for (const stem of ['F001','F002','F003','F020','F123','F167','F205','F233','F235']) {
  test(stem+' metadata edit history',()=>{cases[stem]=edit(stem,file(stem))});
}
function managed(tree,key,invalid) {
    assert.throws(()=>apply(tree,{trailerEntries:{[key]:invalid}}),error=>
      /^pdf-container\./u.test(error.code) && error.field===key);
}

test('classic trailer, stream, hybrid and incremental chain',()=>{
  for(const [code,source,key,bad,omit,indirect] of [
    ['040','F001','Root',ref(99),false,dict({Type:name('Catalog'),Pages:ref(2)})],
    ['041','F001','Size',0,false,ref(1)],
    ['039','F003','Prev',-1,false,ref(1)],
    ['042','F233','XRefStm',-1,true,ref(1)],
    ['129','F123','Prev',-1,false,ref(1)],
  ]) {
    const {before,bytes,after}=cases[source],x=table(before);
    const changes=[];
    const change=(tag,value,ok=false)=>changes.push(control('S11-'+code+'-'+tag,bytes,before,key,value,ok));
    managed(before,key,bad);
    change('type',false);change('wrong',bad);change('representation',indirect);change('omit',undefined,omit);
    if (key==='Size') change('small',2);
    if (key==='Root') change('wrong-owner',ref(2));
    if (key==='Prev'||key==='XRefStm') {
      const value=trailer(before)[key];
      assert.equal(value,before.model.xref.sections[1].startOffset);
      assert.equal(value,after.model.xref.sections[2].startOffset);
      change('overflow',bytes.length+1);change('self',x.startOffset);
    }
    if (key==='Prev') {
      const other=cases[x.kind==='stream'?'F167':'F001'];
      assert.equal(trailer(other.before).Prev,undefined);
      assert.equal(trailer(other.after).Prev,table(other.before).startOffset);
    }
    if (key==='XRefStm') {
      assert.equal(before.model.xref.sections[1].kind,'stream');
      assert.equal(before.objectNodes.get('12 0').source.kind,'compressed');
      assert.equal(after.objectNodes.get('12 0').source.kind,'compressed');
      const fallback=strict(readFileSync(join(out,'S11-042-omit.pdf')));
      assert.ok(!fallback.model.xref.sections.some(x=>x.kind==='stream'));
      assert.notEqual(fallback.objectNodes.get('12 0')?.source?.kind,'compressed');
    }
    save('S11-'+code,{source,key,changes,managed:true});
  }
});

test('private trailer extension is preserved in the original revision only',()=>{
  const {bytes,before,after}=cases.F205;
  const {AdditionalStreams:pair,DocChecksum}=trailer(before);
  assert.equal(pair.length,2);
  assert.equal(pair[0].value,'application/vnd.oasis.opendocument.text');
  const extra=before.model.resolve(pair[1]);
  assert.equal(extra.kind,'stream');
  const end=bytes.indexOf('trailer',table(before).startOffset);
  const prefix=createHash('md5').update(bytes.subarray(0,end)).digest('hex');
  assert.equal(DocChecksum.value.toLowerCase(),prefix);
  assert.equal(sha(after.model.resolve(pair[1]).data),sha(extra.data));
  for(const [code,key,bad] of [
    ['033','AdditionalStreams',[[pair[0]],['mime',pair[1]],[ref(1),pair[1]],[pair[0],dict({})],[pair[0],ref(17)],[]]],
    ['035','DocChecksum',[name('Z'),name('0'.repeat(32))]],
  ]) {
    managed(before,key,false);
    assert.equal(trailer(after)[key],undefined);
    const changes=[undefined,false,ref(1),...bad].map((v,i)=>control('S11-'+code+'-'+i,bytes,before,key,v,i===0));
    const {bytes:stream,before:x}=cases.F167;
    const rejected=control('S11-'+(code==='033'?115:119)+'-context',stream,x,key,code==='033'?[pair[0],ref(11)]:DocChecksum);
    assert.equal(rejected.code,'pdf-container.classic-only');
    const alien=parse(readFileSync(join(out,rejected.stem+'.pdf')),options);
    assert.deepEqual(compile(alien),alien.model.originalBytes);
    assert.deepEqual(trailer(alien)[key],rejected.value);
    const preserved=edit(rejected.stem+'-preserved',alien.model.originalBytes,{},alien.source.containerIssues);
    assert.ok(!Object.hasOwn(trailer(preserved.after),key));
    save('S11-'+code,{key,source:'F205',prefix,hash:sha(extra.data),changes,rejected});
  }
});

function mini(kind,{version='1.7',piece=false,present=true,date=true,direct=false,ids=id,indirect=false}={}) {
  const when='D:20261216090203Z';
  const fields=dict({Author:'Retained Author',...(date?{ModDate:when}:{})});
  const pieces=piece?{PieceInfo:dict({XXNote:dict({LastModified:when,Private:'annotation'})})}:{};
  const objects=[obj(1,dict({Type:name('Catalog'),Pages:ref(2),...pieces})),
      obj(2,dict({Type:name('Pages'),Count:1,Kids:[ref(3)]})),
      obj(3,dict({Type:name('Page'),Parent:ref(2),MediaBox:[0,0,50,50],Resources:dict({})})),
      obj(4,fields),obj(5,id[0]),obj(6,id[1]),obj(7,[ref(5),ref(6)])];
  const base=createPdfFile(objects,ref(1),ref(4),version);
  const tree=parse(base);
  const x=table(tree),extra={Info:present?(direct?fields:ref(4)):undefined,ID:indirect?ref(7):(ids||undefined)};
  if (kind==='table') return replace(base,tree,extra);
  const offsets=[0,...objects.map(o=>tree.objectNodes.get(o.ref.objectNumber+' 0').source.offset),x.startOffset];
  const body=Buffer.alloc(offsets.length*7);
  offsets.forEach((at,i)=>{
    body[7*i]=i?1:0;
    body.writeUInt32BE(at,i*7+1);body.writeUInt16BE(i?0:65535,i*7+5);
  });
  const header=dict({Type:name('XRef'),Root:ref(1),W:[1,4,2],Size:offsets.length,Length:body.length,...extra});
  return Buffer.concat([base.subarray(0,x.startOffset),Buffer.from('8 0 obj\n'+literal(header)+'\nstream\n'),body,
      Buffer.from('\nendstream\nendobj\nstartxref\n'+x.startOffset+'\n%%EOF\n')]);
}
test('signed original preserved and ordinary editing blocked',()=>{
  const bytes=store('F005',file('F005'));
  const tree=strict(bytes);
  assert.equal(table(tree).kind,'stream');assert.equal(info(tree) instanceof Object,true);
  assert.equal(trailer(tree).ID.length,2);
  assert.deepEqual(compile(tree),bytes);
  assert.throws(()=>open('F005.pdf',bytes),{code:'PDF_SIGNED_EDITING_BLOCKED'});
  save('F005',{sha256:sha(bytes),state:report(tree),protected:true});
});

for (const kind of ['table','stream']) {
  test(kind+' file identifiers for initial and later revisions',()=>{
    const key='ID',code=kind==='table'?'S11-037':'S11-125';
    const original=kind==='table'?'F001':'F123';
    const {bytes,before}=cases[original];
    const changes=[];
    const check=(tag,value,ok=false)=>changes.push(control(code+'-'+tag,bytes,before,key,value,ok));
    managed(before,key,id);
    check('type',false);check('excess',[...id,id[1]]);
    for (const i of [0,1]) {
      check('short-'+i,id.with(i,'123456789012345'));
      check('wrong-'+i,id.with(i,4));
      check('omit-'+i,id.filter((_,j)=>j!==i));
    }
    const scenarios=[
      ['optional',{ids:null},true],['new',{version:'2.0'},true],
      ['missing',{version:'2.0',ids:null},false],
      ['indirect',{indirect:true},true],
      ...(kind==='table'?[['too-early',{version:'1.0'},false]]:[]),
    ];
    for (const [label,args,ok] of scenarios) {
      const stem=code+'-'+label;
      const data=store(stem,mini(kind,args));
      if (ok) {
        const base=strict(data);assert.equal(table(base).kind,kind);
        const {after}=edit(stem,data);
        if(label==='optional') assert.equal(trailer(after).ID,undefined);
        else assert.equal(trailer(after).ID[0],id[0]);
        changes.push({stem,accepted:true});
      } else {
        assert.throws(()=>strict(data),e=>e.detail?.field==='ID');
        changes.push({stem,rejected:true});
      }
    }
    save(code,{original,kind,key,changes});
  });

  test(kind+' conditional metadata, editability and required modification date',()=>{
    const key='Info',code=kind==='table'?'S11-038':'S11-127';
    const original=kind==='table'?'F002':'F123';
    const {before,bytes}=cases[original];
    const changes=[];
    managed(before,key,false);
    changes.push(control(code+'-type',bytes,before,key,false));
    const casesToCheck=[
      ['optional',{present:false},true],['required',{piece:true},true],
      ['missing',{piece:true,present:false},false],['no-date',{piece:true,date:false},false],
      ['direct',{piece:true,direct:true,version:'2.0'},true],
      ['early-direct',{direct:true},false],
      ...(kind==='table'?[['v13',{piece:true,version:'1.3',present:false},true]]:[]),
    ];
    for(const [label,args,ok] of casesToCheck) {
      const stem=code+'-'+label;
      const data=store(stem,mini(kind,args));
      if(!ok) {
        assert.throws(()=>strict(data),e=>e.detail?.field==='Info');
        if(label!=='early-direct') {
          const {after}=edit(stem,data);
          assert.match(info(after).ModDate,/^D:\d{14}Z$/u);
        }
        changes.push({stem,rejected:true});continue;
      }
      const base=strict(data);
      assert.equal(table(base).kind,kind);
      const {after}=edit(stem,data);
      if(args.piece && label!=='v13') {
        assert.equal(info(after).Author,'Retained Author');
        assert.equal(info(after).ModDate,info(base).ModDate);
        assert.deepEqual(after.model.catalog.entries.PieceInfo,base.model.catalog.entries.PieceInfo);
        const r=after.model.trailer.entries.Info;
        const drop=obj(r,dict({Title:'missing date'}));
        assert.throws(()=>apply(after,{objects:[drop]}),{code:'pdf-container.missing-modification-date'});
      }
      changes.push({stem,accepted:true});
    }
    assert.match(info(cases.F235.after).ModDate,/^D:\d{14}Z$/u);
    assert.deepEqual(cases.F235.before.source.containerIssues.map(x=>x.field),['Info','ID']);
    save(code,{original,key,kind,changes});
  });
}

test('external xref is bound to the exact supplied companion and predictor',()=>{
  const data=sample('arlington-v002-external-xref/pdf-1.5/offset-table.bin');
  const bytes=file('F179'),base='offset-table.bin';
  writeFileSync(join(out,base),data);
  const grant=d=>({externalXrefFiles:new Map([[base,d]])});
  const extra=grant(data);
  assert.throws(()=>strict(bytes),PdfExternalXrefRequired);
  const {before,after,output}=edit('F179',bytes,extra);
  const x=table(before),e=trailer(before);
  assert.deepEqual([x.externalFile,after.model.xref.sections[1].externalFile],[base,base]);
  assert.throws(()=>strict(output),PdfExternalXrefRequired);
  const changes=[];
  for (const [code,k,bad] of [
    ['121','F',['../offset-table.bin',ref(1),dict({FS:name('URL'),F:base}),dict({F:base,UF:'other.bin'})]],
    ['122','FDecodeParms',[[],[e.FDecodeParms],dict({Predictor:12,Columns:8}),ref(2)]],
    ['123','FFilter',[name('Crypt'),name('Unknown'),ref(2),[]]],
  ]) {
    for(const [i,v] of [undefined,false,...bad].entries())
        changes.push(control('S11-'+code+'-'+i,bytes,before,k,v,false,extra));
  }
  const params=e.FDecodeParms;
  const packed=inflateSync(data);
  const plain=Buffer.alloc(x.entries.size*7);
  for(let i=0;i<x.entries.size;i++) {
    assert.equal(packed[8*i],2);
    for(let j=0;j<7;j++) plain[7*i+j]=packed[8*i+1+j]+(i?plain[7*i-7+j]:0);
  }
  const controls=[
    ['filespec',{F:dict({Type:name('Filespec'),F:base,UF:base})},data],
    ['pairs',{FFilter:[e.FFilter],FDecodeParms:[params]},data],
    ['raw',{FFilter:undefined,FDecodeParms:undefined},plain],
    ['nopredictor',{FDecodeParms:undefined},deflateSync(plain)],
  ];
  for(const [stem,patch,sidecar] of controls) {
    const copy=replace(bytes,before,patch);
    const other=edit('external-'+stem,copy,grant(sidecar));
    assert.deepEqual([...other.before.model.xref.entries],[...before.model.xref.entries]);
    writeFileSync(join(out,stem+'.bin'),sidecar);
  }
  const over=Buffer.from(bytes);
  over.write('2.0',5);
  assert.throws(()=>strict(store('external-version',over),extra),/PDF 1\.5 to 1\.7/u);
  save('F179-controls',{original:sha(data),changes,fields:e,offsets:[...before.model.xref.entries]});
});

const crypto=await import('node:crypto');
const environmentBonds={requireById:k=>k==='mokrew.trait.environment.cryptography'?crypto:undefined};
const protection=[
  ['F011','v001-v002-increment','table',true],['F211','storage-atlas','stream',true],['F032','protected-edit','stream',false],
];
for(const [stem,seed,kind,mac] of protection) {
  test(stem+' protected trailer declarations, revision identity and integrity',()=>{
    const bytes=file(stem);
    const password='synthetic-'+seed+'-owner';
    const opts={password,environmentBonds};
    const {before,after,output}=edit(stem,bytes,opts);
    assert.equal(table(before).kind,kind);
    const e=trailer(before);
    assert.ok(!output.includes('New revision '+stem));
    const changes=[];
    for(const tree of [before,after]) {
      const fields=trailer(tree);
      assert.deepEqual(fields.Encrypt,e.Encrypt);
      assert.deepEqual(tree.model.resolve(fields.Encrypt),before.model.resolve(e.Encrypt));
      assert.equal(tree.model.security.decryption.authenticatedAs,'owner');
      assert.equal(tree.model.security.version,5);
      assert.equal(tree.model.security.revision,6);
      assert.equal(tree.model.security.integrity?.status,mac?'validated':undefined);
      if (mac) {
        const fact=tree.model.security.integrity;
        assert.equal(fields.AuthCode.kind,'dict');
        assert.equal(fact.byteRange[2]+fact.byteRange[3],tree.model.originalBytes.length);
        assert.ok(tree.source.extensions.some(x=>x.prefix==='ISO_'&&x.level===32004&&x.versionMatches&&x.revisionMatches));
      }
    }
    for(const key of ['ID','Encrypt','AuthCode']) {
      managed(before,key,false);
      const list=key==='ID'?[undefined,ref(1),[ref(1),e.ID[1]],[e.ID[0],ref(1)]]:
          key==='Encrypt'?[false,ref(9988),dict({})]:mac?[false,ref(1),undefined,dict({})]:[];
      for (const [i,value] of list.entries()) {
        const label=stem+'-'+key+'-'+i;
        const bad=store(label,replace(bytes,before,{[key]:value}));
        // Inspect the locked physical input. Never publish edits for a broken envelope.
        let failure;
        try { parse(bad,{strictContainers:true,repairPageTree:false}); }
        catch(error) {failure={code:error.code,message:error.message,detail:error.detail};}
        assert.ok(failure && (failure.detail?.field.startsWith(key) ||
          /^(?:PDF |Invalid PDF |Encrypted )/u.test(failure.message)),label);
        changes.push({label,key,failure});
      }
    }
    if (mac) {
      const invalid=store(stem+'-low',replace(bytes,before,{Encrypt:dict({Filter:name('Standard'),V:4})}));
      assert.ok(parse(invalid).source.containerIssues.some(d=>d.field==='AuthCode'&&d.reason==='encryption-version'));
      const off=Buffer.from(bytes);
      const entry=off.indexOf('/ExtensionLevel 32004');
      assert.ok(entry>0);
      off.write('/ExtensionLevel 32003',entry,'latin1');
      const inactive=store(stem+'-ext-off',off);
      assert.throws(()=>strict(inactive,opts));
      assert.throws(()=>open(stem+'.pdf',inactive,opts));
      assert.notEqual(trailer(after).AuthCode.entries.MAC,e.AuthCode.entries.MAC);
    } else {
      // Legal direct dictionary alongside the reference form used in this PDF.
      const enc=before.model.resolve(e.Encrypt);
      const direct=replace(bytes,before,{Encrypt:enc});
      const span=before.objectNodes.get(e.Encrypt.objectNumber+' 0').source.valueSpan;
      direct.fill(32,span.startOffset,span.endOffset);direct.write('null',span.startOffset);
      const other=edit(stem+'-direct',direct,opts);
      assert.deepEqual(trailer(other.before).Encrypt,enc);
      assert.deepEqual(trailer(other.after).Encrypt,enc);
    }
    save(stem+'-security',{kind,mac,changes,input:before.model.security.integrity,result:after.model.security.integrity});
  });
}

after(() => verify('trailers', out));
