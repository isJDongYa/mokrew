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
import {readFileSync as rs} from 'node:fs';
import {join} from 'node:path';
import * as crypto from 'node:crypto';
import {out, fixtures, engine, parse, compile, sha, save, sample} from './support/runtime.mjs';
import {open, ref, dict, obj, name, store, apply} from './support/standard-session.mjs';

const {createPdfDocumentAst:make}=await engine('document/pdfDocumentAst');
const {writePdfWithFullCrossReference:build}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {protectPdfPassword:protect,pdfPermissionBits:bits}=await engine('document/pdfPasswordProtection');
const {loadCertificateProtectedPdf:loadCert,loadProtectedPdfForReading:loadStd,summarizePdfAccess:access}=await engine('document/pdfDocumentAccess');
const {openPdf2CertificateProtectedSession:openCert}=await engine('editing/pdfDocumentSession');
const {inspectPdfProtectionFields:inspect}=await engine('document/pdfProtectionFields');
const environmentBonds={requireById:key=>key==='mokrew.trait.environment.cryptography'?crypto:undefined};
const identity={bundle:sample('certificate-85/alina.p12'),password:'synthetic-only-85'};
const passwords={F011:'synthetic-v001-v002-increment-owner',F101:'fixture-reorder-owner',
  F161:'synthetic-survey-owner-96',F190:'synthetic-v002-signed-mac-owner',
  F210:'synthetic-storage-atlas-owner',F211:'synthetic-storage-atlas-owner',F032:'synthetic-protected-edit-owner'};
const file=id=>witness(id);
const sources=Object.keys(passwords).concat(['F132','F191','F203','F204']);
const roots={},base={};
const title=m=>m.resolve(m.trailer.entries.Info)?.entries?.Title;
const fields=m=>m.resolve(m.trailer.entries.Encrypt).entries;
const physical=b=>parse(b,{repairPageTree:false,strictSyntax:true});
const validate=b=>parse(b,{repairPageTree:false,strictSyntax:true,strictContainers:true});
const owner=(b,id)=>passwords[id]?loadStd(b,passwords[id]):loadCert(b,identity);
const strict=m=>{
  const ast=make(m,{repairPageTree:false});
  assert.deepEqual(ast.source.containerIssues,[]);
  return ast;
};
const safe=v=>JSON.parse(JSON.stringify(v,(key,value)=>typeof value==='string' && !['kind','value','sha'].includes(key)?
    {length:value.length,sha:sha(Buffer.from(value,'latin1'))}:value));
const pages=m=>m.getPages().map(p=>p.pageRef.objectNumber);
const editor=async(id,b)=>passwords[id]?open(id+'.pdf',b,{environmentBonds,password:passwords[id]}):
  (await openCert(id+'.pdf',b,identity,{environmentBonds})).native;
const macs=new Set(['F011','F190','F191','F211']);
for (const id of sources) test(id+' real authentication, protected lifecycle and opaque fields',async()=>{
  const input=store(id,file(id));
  const locked=validate(input);
  const ast=strict(await owner(input,id));
  const m=ast.model;
  assert.equal(m.security.decryption.status,'authenticated');
  assert.equal(locked.model.security.decryption.status,'unsupported');
  assert.deepEqual(fields(locked.model),fields(m));
  assert.deepEqual(compile(ast),input);
  const encryption=m.trailer.entries.Encrypt;
  const span=m.objectSources.get(encryption.objectNumber+' 0').objectSpan;
  const original=fields(m);
  assert.throws(()=>apply(ast,{objects:[obj(encryption,dict({...original,XXChanged:true}))]}),{code:'pdf-container.managed'});
  const detail=inspect(m);
  assert.deepEqual(detail.issues,[]);
  if (macs.has(id)) {
    assert.equal(m.security.integrity.status,'validated');
    assert.equal(locked.model.security.integrity.status,'declared');
    assert.ok(ast.source.extensions.some(x=>x.level===32004 && x.versionMatches && x.revisionMatches));
    const changed=Buffer.from(input);
    const comment=changed.indexOf(10)+1;
    assert.equal(changed[comment],37);changed[comment+1]^=1;
    await assert.rejects(async()=>owner(store(id+'-integrity-control',changed),id),/integrity MAC|完整性/u);
  }
  roots[id]=ast;
  let output;
  const history=[];
  if (id==='F190') {
    await assert.rejects(()=>editor(id,input),/writable security context/u);
    output=store(id+'-out',compile(ast));
    assert.deepEqual(output,input);
  } else {
    const s=await editor(id,input);
    const legacy=['F101','F204'].includes(id);
    const snapshot=()=>legacy?pages(s.ast().model):title(s.ast().model);
    const cmd=legacy?{operation:'movePage',pageNumber:1,position:2}:
      {operation:'setMetadata',values:{Title:'Assessed '+id}};
    try {
      const start=snapshot();
      assert.equal(s.apply(cmd).changed,true);const end=snapshot();
      assert.notDeepEqual(start,end);assert.ok(s.undo());assert.deepEqual(snapshot(),start);
      assert.ok(s.redo());assert.deepEqual(snapshot(),end);history.push(cmd.operation,'undo','redo');
      output=store(id+'-out',s.serialize());s.close();
      assert.deepEqual(output.subarray(0,input.length),input);
      assert.ok(output.length>input.length);
      const reopened=strict(await owner(output,id));
      assert.deepEqual(legacy?pages(reopened.model):title(reopened.model),end);
      assert.deepEqual(inspect(reopened.model),detail);
      if (macs.has(id)) assert.equal(reopened.model.security.integrity.status,'validated');
      if (detail.strings && detail.strings!=='Identity') assert.ok(!output.includes('Assessed '+id));
    }catch(e){s.close();throw e;}
  }
  const saved=validate(output);
  assert.deepEqual(fields(saved.model),original);
  assert.deepEqual(saved.model.trailer.entries.Encrypt,encryption);
  base[id]={input:sha(input),output:sha(output),history,detail,encryption,span,entries:safe(original),
    declared:locked.model.security.integrity,integrity:m.security.integrity,protection:access(m),pages:pages(m)};
  save(id,base[id]);
});

const standard='CF/StdCF/',recipient='CF/DefaultCryptFilter/';
function change(root,path,v) {
  const [key,...more]=path.split('/');
  const entries={...root.entries};
  if(more.length) entries[key]=change(root.entries[key],more.join('/'),v);
  else if(v===undefined)delete entries[key];
  else entries[key]=v;
  return dict(entries);
}
function valueOf(dictionary,path){
  return path.split('/').reduce((v,key)=>v?.entries?.[key],dictionary);
}

// Isolate a single field in a dictionary-only test document. No content is
// copied into a negative case and no authentication is inferred from it.
function structural(id,parts) {
  const d=roots[id],m=d.model;
  let encrypted=dict(fields(m));
  for(const [path,value] of parts)encrypted=change(encrypted,path,value);
  const trailer={Root:ref(1),Encrypt:ref(4),ID:m.trailer.entries.ID};
  const auth=m.trailer.entries.AuthCode?.entries;
  if(auth)trailer.AuthCode=dict({...auth,MAC:{kind:'hex-bytes',data:Buffer.from(auth.MAC,'latin1')},
    ByteRange:[0,100000000,200000000,300000000]});
  const catalog={Type:name('Catalog'),Pages:ref(2)};
  if(m.catalog.entries.Extensions)catalog.Extensions=m.catalog.entries.Extensions;
  const bytes=build([obj(1,dict(catalog)),obj(2,dict({Type:name('Pages'),Kids:[ref(3)],Count:1})),
    obj(3,dict({Type:name('Page'),Parent:ref(2),MediaBox:[0,0,10,10],Resources:dict({})})),obj(4,encrypted)],trailer,m.header.version);
  if (!auth) return bytes;
  const start=bytes.lastIndexOf('/MAC <')+5;
  const end=bytes.indexOf(62,start)+1;
  assert.ok(start>5 && end>start);
  return sameSize(bytes,'[0 100000000 200000000 300000000]','[0 '+start+' '+end+' '+(bytes.length-end)+']');
}

function evaluate(tag,id,path,raw,expected,match=path) {
  const input=store(tag,raw);
  const original=physical(input);
  const data=inspect(original.model);
  const container=original.source.containerIssues;
  const where=match.startsWith('AuthCode/')?match:'Encrypt/'+match;
  const issue=container.find(i=>i.field===where && (!expected || i.reason===expected));
  if(expected) {
    assert.ok(issue,tag+' '+JSON.stringify(container));
    assert.throws(()=>validate(input),e=>e.code?.startsWith('pdf-container.'));
  } else {
    assert.equal(issue,undefined,tag);
    assert.deepEqual(container,[],tag);
    validate(input);
  }
  const dictionary=path.startsWith('AuthCode/')?original.model.trailer:dict(fields(original.model));
  const value=valueOf(dictionary,path);
  const retained=compile(original);
  assert.deepEqual(retained,input);
  return {tag,id,path,hash:sha(input),expected,issue,detail:data,owner:original.model.trailer.entries.Encrypt,
    objectOffset:original.model.objectSources.get(original.model.trailer.entries.Encrypt.objectNumber+' 0').objectSpan,
    ...(value===undefined?{absent:true}:{actual:safe(value)})};
}
function group(number,id,path,steps) {
  const code='S15-'+String(number).padStart(3,'0');
  test(code+' '+path,()=>{
    const cases=[];
    const entry=fields(roots[id].model);
    const raw=valueOf(dict(entry),path);
    if(number!==66)assert.ok(raw!==undefined,code);
    if (number===45 || number===57) {
      const bytes=sameSize(file(id),'/ExtensionLevel 32004','/ExtensionLevel 32001');
      cases.push(evaluate(code+'-undeclared',id,path,bytes,'extension'));
    }
    const trial=(label,v,reason,source=id,other=[],match=path)=>{
      const item=evaluate(code+'-'+label,source,path,structural(source,[[path,v],...other]),reason,match);
      if(v===undefined)assert.ok(item.absent);else assert.deepEqual(item.actual,safe(v));
      cases.push(item);
      return item.detail;
    };
    assert.throws(()=>apply(roots[id],{objects:[obj(roots[id].model.trailer.entries.Encrypt,change(dict(entry),path,raw===false?true:false))]}),{code:'pdf-container.managed'});
    steps(trial,base[id].detail,raw);
    save(code,{id,path,value:raw==null?null:safe(raw),cases,span:base[id].span});
  });
}
for (const [number,id,filter] of [[14,'F011','StdCF'],[21,'F132','DefaultCryptFilter']]) {
  const path='CF/'+filter+'/';
  group(number,id,path+'AuthEvent',(check,d)=>{
    assert.equal(d.filters[filter].event,'DocOpen');
    assert.equal(check('default').filters[filter].event,'DocOpen');
    check('type',false,'type');check('value',name('Failure'),'value');
    check('event',name('EFOpen'),'document-filter');
    assert.equal(base.F203.detail.filters.DefEmbeddedFile.event,'EFOpen');
  });
  group(number+1,id,path+'CFM',(check,d)=>{
    assert.equal(d.filters[filter].method,id==='F011'?'AESV3':'AESV2');
    assert.equal(check('omit',undefined,'method').filters[filter].method,'None');
    check('type',false,'type');check('value',name('NoSuchMethod'),'value');
    check('context',name(id==='F011'?'AESV2':'AESV3'),id==='F011'?'method':'version');
  });
  group(id==='F011'?16:24,id,path+'Length',(check,d)=>{
    const reason=id==='F011'?'key-bytes':'key-bits';
    assert.equal(d.filters[filter].lengthBytes,id==='F011'?32:16);
    check('omit',undefined,'missing-required');check('type',false,'type');
    check('units',id==='F011'?256:16,reason);
    check('length',id==='F011'?16:256,reason);
    const alternate=id==='F011'?'F161':'F191';
    check('other',id==='F011'?16:256,undefined,alternate);
  });
}
for(const [id,file,prefix] of [[17,'F210','CF/Identity/'],[26,'F132',recipient]]) {
  group(id,file,prefix+'Type',(check,d,v)=>{
    assert.equal(v.value,'CryptFilter');
    check('absent');check('type',1,'type');check('wrong',name('NotFilter'),'value');
  });
}
group(19,'F210','CF/Identity',(check,d,v)=>{
  assert.equal(d.filters.Identity.method,'None');
  check('omit');check('type',false,'type');
  check('redefine',dict({...v.entries,CFM:name('AESV3')}),'identity','F210',[],'CF/Identity/CFM');
});
group(20,'F011','CF/StdCF',(check,d,v)=>{
  assert.equal(d.filters.StdCF.event,'DocOpen');
  check('missing',undefined,'unknown-filter','F011',[],'StmF');
  check('type',true,'type');
  check('event',dict({...v.entries,AuthEvent:name('EFOpen')}),'document-filter','F011',[],'CF/StdCF/AuthEvent');
});
group(23,'F132',recipient+'EncryptMetadata',(check,d,v)=>{
  assert.equal(v,false);assert.equal(d.filters.DefaultCryptFilter.metadata,false);
  assert.equal(check('default').filters.DefaultCryptFilter.metadata,true);
  check('type',1,'type');assert.equal(check('on',true).filters.DefaultCryptFilter.metadata,true);
});
group(25,'F132',recipient+'Recipients',(check,d,v)=>{
  assert.equal(v.length,2);
  check('omit',undefined,'missing-required');check('type',true,'envelopes');
  check('single',v[0],'envelopes');check('empty',[],'envelopes');check('cms',['not-cms'],'cms');
  assert.equal(base.F203.entries.CF.entries.DefEmbeddedFile.entries.Recipients.length,456);
});
for (const [n,id,key] of [[28,'F203','DefEmbeddedFile'],[29,'F132','DefaultCryptFilter']]) {
  group(n,id,'CF/'+key,(check,d,v)=>{
    assert.ok(d.filters[key]);check('type',7,'type');
    check('omit',undefined,'unknown-filter',id,[],n===28?'EFF':'StmF');
    check('conflict',v,'handler',id,[['CF/StdCF',dict({CFM:name('None')})]],'CF/StdCF');
  });
}

for(const [pub,id] of [[true,'F132'],[false,'F011']]){
  const legacy=pub?'F204':'F101';
  group(pub?41:53,id,'CF',(check,d,v)=>{
    assert.ok(Object.keys(v.entries).length);
    check('absent',undefined,'unknown-filter',id,[],'StmF');check('type',false,'type');
    assert.ok(check('inactive',dict({Identity:dict({CFM:name('None')})}),undefined,legacy).ignored.includes('CF'));
  });
  for (const [k,number,property] of [['EFF',pub?42:54,'embedded'],['StmF',pub?49:64,'streams'],['StrF',pub?50:65,'strings']]) {
    const source=number===54?'F161':id;
    group(number,source,k,(check,d,v)=>{
      assert.equal(d[property],pub?'DefaultCryptFilter':'StdCF');
      assert.equal(check('default')[property],k==='EFF'?d.streams:'Identity');
      check('type',false,'type');check('missing',name('UndefinedFilter'),'unknown-filter');
      assert.equal(check('identity',name('Identity'))[property],'Identity');
      assert.ok(check('legacy',v,undefined,legacy).ignored.includes(k));
    });
  }
  group(pub?43:55,id,'EncryptMetadata',(check,d,v)=>{
    assert.equal(v,!pub);assert.equal(check('default').metadata,true);
    check('type',1,'type');assert.equal(check('reverse',!v).metadata,!v);
    assert.ok(check('inactive',true,undefined,legacy).ignored.includes('EncryptMetadata'));
  });
  group(pub?44:56,id,'Filter',(check,d,v)=>{
    assert.equal(v.value,pub?'Adobe.PubSec':'Standard');
    check('absent',undefined,'missing-required');check('type',7,'type');
    check('value',name('UnknownHandler'),'unknown-handler');
  });
  group(pub?45:57,pub?'F191':'F011','KDFSalt',(check,d,v)=>{
    assert.equal(v.length,32);
    check('absent',undefined,'missing-required');check('type',false,'type');
    check('short',v.slice(0,-1),'byte-count');check('indirect',ref(3),'direct');
    assert.equal(base[pub?'F132':'F032'].entries.KDFSalt,undefined);
    assert.ok(roots[pub?'F191':'F011'].model.catalog.entries.Extensions);
    const changed=check('older-version',v,'extension',pub?'F132':'F161');
    assert.equal(changed.version,1.7);
  });
  group(pub?46:58,pub?'F132':'F101','Length',(check,d,v)=>{
    assert.equal(v,128);
    const defaults=check('default');if (!pub) assert.equal(defaults.legacyKeyBits,40);
    check('type',false,'type');check('below',32,'key-bits');check('odd',41,'key-bits');
    check('long',136,'key-bits');assert.equal(check('lower',40,undefined,legacy).legacyKeyBits,40);
    if(pub)assert.ok(d.ignored.includes('Length'));else assert.ok(base.F011.detail.ignored.includes('Length'));
  });
  group(pub?47:61,id,'P',(check,d,v)=>{
    assert.ok(Number.isSafeInteger(v));
    if(pub) {assert.equal(v,0);check('default');check('high',4096,'reserved-bits');}
    else {
      check('required',undefined,'missing-required');check('low',v|1,'reserved-bits');
      check('bit7',v&~64,'reserved-bits');check('bit10',v&~512,'reserved-bits');
      check('bit14',v&~8192,'reserved-bits');
      check('no-mac',-4,undefined,'F032');
    }
    check('type',false,'type');
  });
  group(pub?52:69,id,'V',(check,d,v)=>{
    assert.equal(v,pub?4:5);
    check('required',undefined,'missing-required');check('type',true,'type');
    check('value',8,'value');check('version',6,'version');
    assert.equal(base[legacy].detail.v,2);
  });
}
group(48,'F204','Recipients',(check,d,v)=>{
  assert.equal(v.length,2);assert.equal(d.protocol,'adbe.pkcs7.s4');
  check('absent',undefined,'missing-required');check('wrong',v[0],'envelopes');
  check('empty',[],'envelopes');check('cms',['malformed'],'cms');
  check('s3',undefined,'missing-required','F204',[['SubFilter',name('adbe.pkcs7.s3')]]);
  check('s5',undefined,undefined,'F132');
});
group(51,'F132','SubFilter',(check,d)=>{
  assert.equal(d.protocol,'adbe.pkcs7.s5');
  check('omit');check('type',true,'type');check('unknown',name('other'),'value');
  check('s3',name('adbe.pkcs7.s3'),undefined,'F204');
  assert.equal(base.F204.detail.protocol,'adbe.pkcs7.s4');
});
group(66,'F032','SubFilter',(check,d)=>{
  assert.equal(d.protocol,undefined);
  check('misplaced',name('adbe.pkcs7.s5'),'unsupported-context');
  check('type',true,'type');
});
for (const [n,key,length] of [[59,'O',48],[67,'U',48],[60,'OE',32],[68,'UE',32],[62,'Perms',16]]){
  group(n,'F011',key,(check,d,v)=>{
    assert.equal(v.length,length);
    check('absent',undefined,'missing-required');check('type',false,'type');
    check('short',v.slice(1),'byte-count');check('long',v+'x','byte-count');
    if(key==='O' || key==='U'){
      assert.equal(base.F161.entries[key].length,32);
      check('r4',v,'byte-count','F161');
    } else {
      check('r4',undefined,undefined,'F161');
      check('r5',undefined,'missing-required','F011',[['R',5]]);
    }
  });
}
group(63,'F011','R',(check,d,v)=>{
  assert.equal(v,6);check('absent',undefined,'missing-required');check('type',false,'type');
  check('wrong',4,'revision');check('unsupported',8,'revision');check('legacy',6,'revision','F161');
  assert.equal(base.F101.detail.r,3);assert.equal(base.F161.detail.r,4);
});

function sameSize(input,pattern,text) {
  const raw=input.toString('latin1');
  const index=raw.lastIndexOf(pattern);
  assert.ok(index>=0 && pattern.length>=text.length,pattern);
  const result=Buffer.from(input);
  result.write(text.padEnd(pattern.length),index,pattern.length,'latin1');
  return result;
}
for (const [number,id,key] of [[67,'F011','ByteRange'],[68,'F011','MAC'],[69,'F011','MACLocation'],[70,'F190','SigObjRef']]) {
  const code='S21-0'+number;
  test(code+' '+key+' standalone and signature attachment',async()=>{
    const source=file(id);
    const path='AuthCode/'+key;
    const fields=roots[id].model.trailer.entries.AuthCode.entries;
    const other=id==='F011'?'F190':'F011';
    const expected=roots[other].model.trailer.entries.AuthCode.entries;
    if(key!=='MACLocation') assert.equal(expected[key],undefined);
    assert.equal(roots.F011.model.security.integrity.location,'Standalone');
    assert.equal(roots.F190.model.security.integrity.location,'AttachedToSig');
    const cases=[];
    const trial=(label,from,to,reason,match=path)=>{
      const changed=sameSize(source,from,to);
      const item=evaluate(code+'-'+label,id,path,changed,reason,match);
      cases.push(item);
      return changed;
    };
    assert.throws(()=>apply(roots[id],{trailerEntries:{AuthCode:dict({})}}),{code:'pdf-container.managed'});
    const token='/'+key+' ';
    const missing=trial('missing',token,'/X'+key.slice(1),'missing-required');
    await assert.rejects(async()=>owner(missing,id));
    if (key==='ByteRange') {
      const range=fields.ByteRange;
      const raw='['+range.join(' ')+']';
      for (const [label,value] of [['offset','[1 20 22 1]'],['empty','[0 0 1 1]'],['overlap','[0 7 7 1]'],['tail','[0 1 2 -1]'],['partial','[0 1 3 1]']])
        trial(label,raw,value,'coverage');
      trial('indirect',raw,'3 0 R','direct');trial('type',raw,'1','type');
    } else if(key==='MAC') {
      const value=/<[a-fA-F0-9]+>/u.exec(source.toString('latin1').slice(source.lastIndexOf('/MAC <')))[0];
      trial('type',value,'false','type');trial('indirect',value,'3 0 R','direct');trial('bad-token',value,'<00>','cms');
    } else if(key==='MACLocation'){
      trial('type','/Standalone','false','type');trial('indirect','/Standalone','3 0 R','direct');
      trial('wrong','/Standalone','/Other','value');
    } else {
      const ref=fields.SigObjRef.objectNumber+' 0 R';
      trial('direct',ref,'<<>>','indirect');trial('wrong-object',ref,'1 0 R','signature');
      trial('generation',ref,fields.SigObjRef.objectNumber+' 1 R','signature');
    }
    const unregistered=trial('extension','/ExtensionLevel 32004','/ExtensionLevel 32001','extension','KDFSalt');
    await assert.rejects(async()=>owner(unregistered,id),/integrity MAC|完整性/u);
    save(code,{id,path,cases,other,span:roots[id].model.xref.sections[0].startOffset,active:base[id].integrity});
  });
}

const {decodePdfEmbeddedStreamData:decode}=await engine('filters/pdfEmbeddedStreamData');
const content=m=>m.getPages().map(page=>sha(decode(m.objects,m.resolve(page.dict.entries.Contents))));
const packet=m=>m.resolve(m.catalog.entries.Metadata).data;
const name34='pdf-34-calibration-packet-protection.pdf';
const currentPassword='synthetic-owner-34';
const plan={currentPassword,userPassword:'synthetic-audit-reader-34',ownerPassword:'synthetic-audit-owner-34',permissions:['print','copy','form']};
const role=(data,password)=>parse(data,{environmentBonds,password,strictSyntax:true,strictPageTree:true,strictContainers:true,repairPageTree:false});
for(const id of ['S05-004','S05-005']) test(id+' protection applied to active AST, physical packet and access',()=>{
  const input=store(id+'-in',sample(name34));
  const s=open(name34,input,{environmentBonds,password:currentPassword});
  try {
    const source=s.ast();
    const original=title(source.model);
    const expected=content(source.model);
    const issues=source.source.containerIssues.map(x=>x.field);
    assert.ok(issues.includes('Encrypt/V') && issues.includes('Encrypt/P'));
    const edited='Reissued calibration '+id;
    assert.ok(s.apply({operation:'setMetadata',values:{Title:edited}}).changed);
    assert.equal(title(s.ast().model),edited);
    assert.ok(s.undo());assert.equal(title(s.ast().model),original);
    assert.ok(s.redo());assert.equal(title(s.ast().model),edited);
    const selected=s.ast();
    const metadata=packet(selected.model);
    const copies=[];
    assert.throws(()=>protect(selected,{...plan,currentPassword:'synthetic-reader-34',encryptMetadata:true}),/owner/i);
    for(const encryptMetadata of id==='S05-004'?[true,false]:[true]){
      const stem=id+(encryptMetadata?'-protected':'-visible');
      const data=store(stem,protect(selected,{...plan,encryptMetadata}));
      assert.deepEqual(content(selected.model),expected);
      assert.equal(s.ast(),selected);
      assert.equal(data.includes(metadata),!encryptMetadata);
      assert.equal(data.includes(edited),false);
      assert.equal(data.includes(selected.model.resolve(ref(28)).data),false);
      copies.push({stem,encryptMetadata,hash:sha(data)});
    }
    s.close();
    for (const row of copies) {
      const data=rs(join(out,row.stem+'.pdf'));
      for(const old of [currentPassword,'synthetic-reader-34'])assert.throws(()=>role(data,old),/Invalid PDF Standard security password/);
      const user=role(data,plan.userPassword).model;
      const root=role(data,plan.ownerPassword).model;
      assert.equal(access(root).authenticatedAs,'owner');
      const userRights=access(user);
      assert.equal(userRights.authenticatedAs,'user');
      assert.equal(userRights.modify,false);assert.equal(userRights.printHigh,false);
      assert.deepEqual(userRights.permissions,plan.permissions);
      for(const m of [root,user]){
        assert.deepEqual(content(m),expected);
        assert.deepEqual(packet(m),metadata);
        assert.equal(m.security.permissions,bits(plan.permissions));
        assert.equal(m.security.encryptMetadata,row.encryptMetadata);
        assert.equal(title(m),edited);
      }
      Object.assign(row,{permissions:userRights,permissionWord:user.security.permissions,contents:content(user),
        metadata:sha(packet(user)),title:edited,oldRejected:true});
    }
    save(id,{input:sha(input),sourceIssues:source.source.containerIssues,original,expected,edited,copies,undo:true,redo:true});
  }catch(error){s.close();throw error;}
});

after(() => verify('protection', out, join(fixtures, 'certificate-85')));
