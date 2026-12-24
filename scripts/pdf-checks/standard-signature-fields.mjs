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
import {openssl, signTestData} from './support/identity.mjs';
import {installed} from '../document-check.mjs';
import {witness} from './support/standard-sources.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import * as crypto from 'node:crypto';
import {engine, save, sha, read, parse, compile, sample, out} from './support/runtime.mjs';
import {open, ref, dict, name, obj, store, apply} from './support/standard-session.mjs';

const {inspectPdfFormConstraints:inspect}=await engine('document/pdfFormConstraints');
const {createPdfIncrementalUpdate:fixture}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {readPdfFdfDocument:parseFdf}=await engine('document/pdfFdfFormData');
const {previewPdfFormImport:preview}=await engine('editing/pdfFormInterchange');
const {locatePdfSignatureFields:locate,pdfSignatureRules:rules}=await engine('document/pdfSignatureDeclarations');
const {inspectPdfSignatures:trust}=await engine('document/pdfSignatureInspection');
const {readPdfValidationStore:validation}=await engine('document/pdfSignatureValidationStore');
const bonds={requireById:key=>key==='mokrew.trait.environment.cryptography'?crypto:undefined};
const auth=id=>id==='F032'?{password:'synthetic-protected-edit-owner',environmentBonds:bonds}:{};
const tree=(id,data,strict=true)=>parse(data,{strictPageTree:true,strictSyntax:true,strictFormFields:strict,repairPageTree:false,...auth(id)});
const pageFields=ast=>read(ast,{scope:'fields',limit:100}).items;
const field=(ast,n)=>pageFields(ast).find(f=>f.ref===n+':0');
const get=(ast,n)=>ast.model.resolve(ref(n));
const entries=(ast,n)=>get(ast,n).entries;
const project=ast=>pageFields(ast).map(f=>({id:f.ref,name:f.name,answer:f.value,default:f.defaultValue,
  status:f.signatureStatus,active:f.signatureRef,initial:f.defaultSignatureRef,action:f.additionalActions,lock:f.signatureLock}));
const docs={},summary={};
const edits={
  F032:[9,'P','R',{operation:'setFormFieldValue',fieldName:'status',value:'R'}],
  F037:[7,'APR-042','APR-117',{operation:'setFormFieldValue',fieldName:'approval-number',value:'APR-117'}],
  F073:[10,'Desk 08','Bay 72',{operation:'setFormFieldValue',fieldName:'WatchDesk',value:'Bay 72'}],
  F182:[8,'Desk 14','Desk 08',{operation:'executeFormAction',fieldName:'ResetDesk',widgetId:'annot:9:0'}],
};
for (const id of ['F182','F032','F037','F073','F072','F156','F006','F008','F199']) {
  test(id+' original fields, history or signed refusal and closed-file reopen',async()=>{
    const input=store(id,witness(id));
    const d=tree(id,input);
    docs[id]=d;
    const original=inspect(d.model);
    assert.deepEqual(original.issues,[]);
    const before=project(d);
    assert.deepEqual(compile(d),input);
    let output,after,originalSignatures;
    if(edits[id]){
      const [n,old,changed,cmd]=edits[id];
      const s=open(id+'.pdf',input,auth(id));
      try {
        assert.equal(field(s.ast(),n).value,old);
        if(id==='F182')assert.throws(()=>s.apply({operation:'setFormFieldValue',fieldName:'ResetDesk',value:'IgnoredCurrent'}));
        assert.ok(s.apply(cmd).changed);
        after=project(s.ast());
        assert.equal(field(s.ast(),n).value,changed);
        assert.ok(s.undo());assert.deepEqual(project(s.ast()),before);
        assert.ok(s.redo());assert.deepEqual(project(s.ast()),after);
        output=store(id+'-out',s.serialize());
        s.close();
      } catch(e){s.close();throw e;}
    } else {
      assert.throws(()=>open(id+'.pdf',input),{code:'PDF_SIGNED_EDITING_BLOCKED'});
      assert.throws(()=>compile(d,{mode:'full'}),{code:'signature'});
      originalSignatures=(await trust(d.model,{trustAnchors:[]})).entries.map(s=>({kind:s.kind,integrity:s.integrity}));
      assert.ok(originalSignatures.some(s=>s.integrity==='valid'));
      after=before;
      output=store(id+'-out',compile(d));
      assert.deepEqual(output,input);
    }
    const reopened=tree(id,output);
    assert.deepEqual(project(reopened),after);
    assert.deepEqual(inspect(reopened.model),original);
    assert.deepEqual(output.subarray(0,input.length),input);
    if (originalSignatures) {
      const check=(await trust(reopened.model,{trustAnchors:[]})).entries;
      assert.deepEqual(check.map(s=>({kind:s.kind,integrity:s.integrity})),originalSignatures);
    }
    const state={original,input:sha(input),output:sha(output),history:!!edits[id],originalSignatures,before,after,
      offsets:Object.fromEntries([...d.model.objectSources].map(([id,node])=>[id,node.objectSpan??{...node,container:d.model.objectSources.get(node.objectStreamNumber+' 0')?.objectSpan}]))};
    save(id,state);summary[id]=state;
  });
}
function changing(d,n,values) {
  const result={...entries(d,n),...values};
  for(const key of Object.keys(result))if(result[key]===undefined)delete result[key];
  return obj(n,dict(result));
}
function edit(id,n,values) {return changing(docs[id],n,values);}
const catalog=(id,n,v)=>edit(id,n,{Version:name(v)});
function group(num,source,owner,key,run) {
  const code='S15-'+String(num).padStart(3,'0');
  test(code+' '+source+' '+owner+' '+key,()=>{
    const cases=[];
    const trial=(label,id,objects,problem,version)=>{
      const original=docs[id];
      assert.notEqual(id,'F032');
      const data=Buffer.isBuffer(objects)?objects:objects.length?fixture(original.model,{objects}):Buffer.from(original.model.originalBytes);
      if (version) data.write(version,5,'latin1');
      const bytes=store(code+'-'+label,data);
      const imported=tree(id,bytes,false);
      const detail=inspect(imported.model);
      const item={label,id,sha:sha(bytes),problem,detail};
      cases.push(item);
      assert.deepEqual(compile(imported),bytes);
      if (problem) {
        assert.ok(detail.issues.some(x=>x.reason===problem),label+JSON.stringify(detail.issues));
        assert.throws(()=>tree(id,bytes),{code:'pdf-form.'+detail.issues[0].reason});
        if (!version && !Buffer.isBuffer(objects) && !summary[id].originalSignatures) assert.throws(()=>apply(original,{objects}),{code:'pdf-form.'+detail.issues[0].reason});
      } else {
        assert.deepEqual(detail.issues,[],label);
        tree(id,bytes);
        if (!version && !Buffer.isBuffer(objects) && !summary[id].originalSignatures) {
          const result=compile(apply(original,{objects}));
          assert.deepEqual(inspect(tree(id,result).model),detail);
        }
      }
      return imported;
    };
    const result=run(docs[source],trial);
    const span=summary[source].offsets[owner+' 0'];
    assert.ok(span);
    save(code,{source,owner,key,span,result,cases});
  });
}

for(const [n,k] of [[95,'DV'],[105,'V']])group(n,'F182',9,k,(d,trial)=>{
  const item=entries(d,9);
  const ignore=ast=>{
    const row=field(ast,9);
    assert.equal(row.value,undefined);assert.equal(row.defaultValue,undefined);
    assert.equal(row.inheritedValue,undefined);assert.equal(row.widgets[0].action.type,'ResetForm');
  };
  ignore(d);
  assert.ok(inspect(d.model).ignored.some(x=>x.owner==='9 0'&&x.field===k));
  ignore(trial('omit','F182',[edit('F182',9,{[k]:undefined})]));
  trial('type','F182',[edit('F182',9,{[k]:false})],'name');
  const updated=trial('rename','F182',[edit('F182',9,{[k]:name('Alternate')})]);
  assert.equal(entries(updated,9)[k].value,'Alternate');ignore(updated);
  const parent=obj(38,dict({FT:name('Btn'),Ff:65536,T:'Group',Kids:[ref(9)],[k]:item[k]}));
  const inherited=trial('inherited','F182',[parent,edit('F182',6,{Fields:[ref(7),ref(8),ref(38)]}),
    edit('F182',9,{[k]:undefined,FT:undefined,Ff:undefined,Parent:ref(38)})]);
  ignore(inherited);
  assert.equal(field(inherited,9).name,'Group.ResetDesk');
  return {raw:item[k],action:'ResetForm',target:'Desk'};
});

group(121,'F032',9,'AA',(d,trial)=>{
  const value=entries(d,9).AA;
  const expected=field(d,9).additionalActions;
  assert.equal(expected[0].event,'C');assert.equal(expected[0].action.type,'JavaScript');
  const pos=trial('calculation','F182',[edit('F182',7,{AA:value})]);
  assert.deepEqual(field(pos,7).additionalActions,expected);
  assert.equal(field(trial('none','F182',[edit('F182',7,{AA:undefined})]),7).additionalActions,undefined);
  trial('type','F182',[edit('F182',7,{AA:3})],'type');
  trial('bad-action','F182',[edit('F182',7,{AA:dict({C:dict({JS:'missing action type'})})})],'action');
  return expected;
});

function names(id,trial,change){
  const rows=[];
  for(const Action of ['All','Include','Exclude']) {
    const allowed=Action==='All';
    trial(Action+'-empty',id,change(name(Action),undefined),allowed?undefined:'missing-required');
    if (!allowed) trial(Action+'-names',id,change(name(Action),['Reference','Counter']));
    rows.push(Action);
  }
  trial('type',id,change(name('Include'),'Field'),'text-array');
  trial('item',id,change(name('Exclude'),[7]),'text-array');
  return rows;
}
group(139,'F072',17,'Fields',(d,trial)=>{
  const signature=get(d,17);
  const rule=rules(d.model,'17 0',signature,true).fieldLocks[0];
  assert.deepEqual(rule.fields,['Release.Seal','Release.Account']);assert.equal(rule.action,'Include');
  const e=entries(d,17).Reference[0].entries;
  names('F072',trial,(Action,Fields)=>{
    const next={...e.TransformParams.entries,Action,Fields};if(!Fields)delete next.Fields;
    return [edit('F072',17,{Reference:[dict({...e,TransformParams:dict(next)})]})];
  });
  return rule;
});
for(const [n,id,owner,key,pointer] of [[145,'F073',9,'DV',8],[157,'F006',6,'V',11]])group(n,id,owner,key,(d,trial)=>{
  const def=key==='DV';
  const row=field(d,owner);
  const prop=def?'defaultSignatureRef':'signatureRef';
  assert.equal(row[prop],pointer+':0');
  assert.equal(row.signatureStatus,def?'unsigned':'signed');
  const missing=trial('omit',id,[edit(id,owner,{[key]:undefined})]);
  assert.equal(field(missing,owner).signatureStatus,'unsigned');
  trial('type',id,[edit(id,owner,{[key]:'bad'})],'signature');
  trial('target',id,[edit(id,owner,{[key]:ref(3)})],'signature');
  const tree=entries(d,def?6:9);
  const parent=obj(108,dict({T:'Department',FT:name('Sig'),Kids:[ref(owner)],[key]:ref(pointer)}));
  const inherited=trial('parent',id,[parent,edit(id,def?6:9,{Fields:[ref(108),...tree.Fields.slice(1)]}),
    edit(id,owner,{[key]:undefined,Parent:ref(108),FT:undefined})]);
  const inheritedRow=field(inherited,owner);
  assert.equal(inheritedRow[prop],pointer+':0');
  assert.equal(inheritedRow.signatureStatus,def?'unsigned':'signed');
  assert.equal(locate(inherited.model)[0].value?.objectNumber,def?undefined:pointer);
  const stamped=dict({Type:name('DocTimeStamp'),Filter:name('Adobe.PPKLite'),SubFilter:name('ETSI.RFC3161')});
  trial('before',id,[edit(id,owner,{[key]:stamped}),catalog(id,1,'1.6')],'version','1.6');
  trial('timestamp',id,[edit(id,owner,{[key]:stamped}),catalog(id,1,'1.7')],undefined,'1.7');
  return {prop,ref:row[prop],status:row.signatureStatus};
});
group(148,'F156',6,'Kids',(d,trial)=>{
  const widgets=field(d,6).widgets;
  assert.equal(widgets[0].ref,'13:0');
  assert.equal(widgets[0].parentRef,'6:0');
  assert.equal(field(trial('omit','F156',[edit('F156',6,{Kids:undefined})]),6).widgets,undefined);
  trial('type','F156',[edit('F156',6,{Kids:7})],'type');
  for(const [label,Kids] of [['duplicate',[ref(13),ref(13)]],['wrong-parent',[ref(14)]],['missing',[ref(300)]],['cycle',[ref(6)]]])
    trial(label,'F156',[edit('F156',6,{Kids})],'ownership');
  return {ref:widgets[0].ref,owner:widgets[0].parentRef};
});
group(176,'F032',23,'Fields',(d,trial)=>{
  const observed=field(d,22).signatureLock;
  assert.deepEqual(observed.fieldNames,['inspection.memo','station']);
  names('F037',trial,(Action,Fields)=>[edit('F037',12,{Action,Fields})]);
  return observed;
});
for(const [n,id,owner,key] of [[177,'F032',23,'P'],[186,'F037',11,'LockDocument']])group(n,id,owner,key,(d,trial)=>{
  const target=key==='P'?12:11;
  const raw=entries(d,owner)[key];
  const values=key==='P'?[1,2,3]:[name('true'),name('auto'),name('false')];
  assert.deepEqual(raw,key==='P'?2:name('false'));
  for (const [index,v] of values.entries()) trial('accepted-'+index,'F037',[edit('F037',target,{[key]:v})]);
  trial('omit','F037',[edit('F037',target,{[key]:undefined})]);
  for(const wrong of [0,4,true])trial('wrong-'+String(wrong),'F037',[edit('F037',target,{[key]:wrong})],key==='P'?'permission':'mode');
  for(const level of [0,2,3]){
    const Extensions=level?dict({ADBE:dict({BaseVersion:name('1.7'),ExtensionLevel:level})}):undefined;
    const objects=[edit('F037',1,{Version:name('1.7'),Extensions}),edit('F037',target,{[key]:raw}),
      edit('F037',target===12?11:12,{[target===12?'LockDocument':'P']:undefined})];
    trial('extension-'+level,'F037',objects,level===3?undefined:'version','1.7');
  }
  return raw;
});

function replaceBytes(input,text,value,limit=input.length){
  const bytes=Buffer.from(input);
  const offset=bytes.lastIndexOf(text,limit);
  assert.ok(offset>=0 && value.length<=text.length,text);
  bytes.write(value.padEnd(text.length),offset,text.length,'latin1');
  return bytes;
}
for(const [n,owner,index,key] of [[243,10,0,'DigestLocation'],[244,10,0,'DigestMethod'],[245,10,0,'DigestValue'],
  [250,10,1,'DigestLocation'],[251,10,1,'DigestMethod'],[252,10,1,'DigestValue'],[264,11,0,'DigestMethod']]) {
  group(n,'F199',owner,key,(d,trial)=>{
    const fields=entries(d,owner).Reference[index].entries;
    const bytes=d.model.originalBytes;
    const order=owner===11?2:index;
    const descriptor=inspect(d.model).references[order];
    assert.ok(descriptor.located);assert.equal(descriptor.digestMethod,'SHA1');
    const [start,length]=fields.DigestLocation;
    const end=start+length+20;
    const token=bytes.toString('latin1',start,start+length);
    assert.deepEqual(Buffer.from(token.slice(1,-1),'hex'),Buffer.from(fields.DigestValue,'latin1'));
    const drop=replaceBytes(bytes,'/'+key,'/X'+key.slice(1),end);
    const absent=trial('optional','F199',drop);
    trial('v15','F199',[],undefined,'1.5');
    if(key==='DigestMethod'){
      assert.equal(inspect(absent.model).references[order].digestMethod,'MD5');
      const change=v=>replaceBytes(bytes,' /DigestMethod /SHA1 ','/DigestMethod'+v,end);
      trial('type','F199',change(' 3'),'type');
      trial('unknown','F199',change('/XYZ'),'version');
      trial('early','F199',change('/SHA256'),'version');
      const legal=trial('sha256','F199',change('/SHA256'),undefined,'2.0');
      assert.equal(inspect(legal.model).references[order].digestMethod,'SHA256');
      const ext=dict({ISO_:[dict({BaseVersion:name('2.0'),ExtensionLevel:32001,ExtensionRevision:':2022'})]});
      const c=fixture(d.model,{objects:[edit('F199',1,{Version:name('2.0'),Extensions:ext})]});
      const defaults=trial('default','F199',replaceBytes(c,'/'+key,'/X'+key.slice(1),end));
      assert.equal(inspect(defaults.model).references[order].digestMethod,'SHA256');
      const noext=trial('none','F199',drop,undefined,'2.0');
      assert.equal(inspect(noext.model).references[order].digestMethod,undefined);
    } else {
      trial('required','F199',Buffer.from(drop),'missing-required','1.5');
      if(key==='DigestValue'){
        trial('type','F199',replaceBytes(bytes,token,'false',end),'type');
        trial('empty','F199',replaceBytes(bytes,token,'<>',end),'value-span');
      } else {
        const value='['+String(start).padStart(10,'0')+' '+length+']';
        for(const [label,v,problem] of [['type','false','pair'],['short','[1]','pair'],['negative','[-2 5]','pair'],
          ['past','[99999 42]','bounds'],['offset','['+(start-1)+' 42]','value-span']])
          trial(label,'F199',replaceBytes(bytes,value,v,end),problem);
        trial('old-revision','F199',[edit('F199',owner,{XXCheck:1})],'bounds');
      }
    }
    return {descriptor,start,length,hex:token};
  });
}

for (const [n,id,owner,key] of [[289,'F008',18,'TS'],[290,'F006',17,'TU']])group(n,id,owner,key,(d,trial)=>{
  const original=validation(d.model).vri[0];
  if(key==='TS') {
    assert.equal(original.timestamp.reference,'17 0');assert.equal(original.timestamp.bytes,2450);
    trial('direct',id,[edit(id,owner,{TS:'invalid'})],'stream');
    trial('dangling',id,[edit(id,owner,{TS:ref(205)})],'stream');
    trial('wrong-kind',id,[edit(id,owner,{TS:ref(12)})],'time-token');
    trial('conflict',id,[edit(id,owner,{TU:'D:20260317093012Z'})],'time-conflict');
    const ext=dict({ESIC:dict({BaseVersion:name('1.7'),ExtensionLevel:2})});
    trial('pades',id,[edit(id,1,{Extensions:ext})],undefined,'1.7');
    trial('pre',id,[],'version','1.7');
  } else {
    assert.equal(original.updated,'D:20261203094315Z');
    for(const [label,v] of [['impossible','D:20260230'],['number',100],['syntax','morning']]){
      const broken=trial(label,id,[edit(id,owner,{TU:v})],'date');
      assert.equal(validation(broken.model).vri[0].updated,undefined);
    }
    trial('conflict',id,[edit(id,owner,{TS:ref(12)})],'time-conflict');
    trial('pre',id,[edit(id,1,{Extensions:undefined})],'version');
    trial('modern',id,[edit(id,1,{Extensions:undefined,Version:name('2.0')})]);
  }
  const absent=trial('optional',id,[edit(id,owner,{[key]:undefined})]);
  assert.equal(validation(absent.model).vri[0][key==='TS'?'timestamp':'updated'],undefined);
  return {vri:original.key,updated:original.updated,timestamp:original.timestamp};
});

// FDF has its own catalog. The Identity reference is an import-only legacy
// declaration. The CMS covers the file byte ranges and is checked independently;
// neither a usable reference nor a valid CMS proves the old object digest.
const fdfName='form-73-harbor-exchange.fdf';
const exchange=sample(fdfName);
const target='pdf-73-saved-calculated-fields.pdf';
const command=bytes=>({operation:'importFormData',dataBase64:bytes.toString('base64'),fieldNames:['quantity']});
const legacy=sample(target);

const rawFdf=(id,bytes)=>{
  const path=join(out,id+'.fdf');
  writeFileSync(path,bytes);const stored=readFileSync(path);assert.deepEqual(stored,bytes);
  return stored;
};
function signedFdf(){
  const text=exchange.toString('latin1').replace('%FDF-1.2','%FDF-1.5').replace('<< /FDF','<< /Sig 9 0 R /FDF');
  const header=text.slice(0,text.indexOf('trailer'));
  const refDict='<< /Type /SigRef /TransformMethod /Identity /Data 7 0 R /DigestMethod /SHA1 >>';
  const prefix=header+'9 0 obj\n<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Reference ['+refDict+'] ';
  const range='[0 1000000000 2000000000 3000000000]';
  const begin=prefix+'/ByteRange '+range+' /Contents ';
  const end=' >>\nendobj\n'+text.slice(text.indexOf('trailer'));
  const slot=16384;
  const values=[0,begin.length,begin.length+slot+2,end.length];
  const before=begin.replace(range,('['+values.join(' ')+']').padEnd(range.length));
  const data=Buffer.from(before+end,'latin1');
  const { der, root } = signTestData(data);
  writeFileSync(join(out, 'test-root.pem'), root);
  assert.ok(der.length*2<=slot);
  writeFileSync(join(out,'identity.cms'),der);
  writeFileSync(join(out,'identity-covered.bin'),data);
  const actual=Buffer.from(before+'<'+der.toString('hex').padEnd(slot,'0')+'>'+end,'latin1');
  return rawFdf('identity',actual);
}
const importSource=signedFdf();
const quantity=ast=>pageFields(ast).find(f=>f.name==='quantity').value;
test('FDF independent CMS and signed exchange import to the existing PDF form',()=>{
  const covered=execFileSync(openssl,['cms','-verify','-binary','-inform','DER','-in',join(out,'identity.cms'),
    '-content',join(out,'identity-covered.bin'),'-CAfile',join(out,'test-root.pem'),'-purpose','any'],{stdio:['ignore','pipe','pipe']});
  assert.deepEqual(covered,readFileSync(join(out,'identity-covered.bin')));
  const bytes=store('exchange',legacy);
  const s=open(target,bytes);
  try {
    const first=s.ast(),before=quantity(first);
    assert.notEqual(before,'7');
    const plan=preview(first.model,command(importSource));
    assert.ok(plan.ready);assert.equal(plan.signature.state,'unverified');
    assert.equal(plan.signature.entries[0].method,'Identity');
    assert.equal(plan.signature.entries[0].digestMethod,'SHA1');
    assert.ok(s.apply(command(importSource)).changed);assert.equal(quantity(s.ast()),'7');
    assert.ok(s.undo());assert.equal(quantity(s.ast()),before);
    assert.ok(s.redo());assert.equal(quantity(s.ast()),'7');
    const output=store('exchange-out',s.serialize());s.close();
    const after=quantity(tree('form',output));assert.equal(after,'7');
    assert.deepEqual(readFileSync(join(out,'identity.fdf')),importSource);
    assert.equal(output.includes('/TransformMethod /Identity'),false);
    save('identity',{original:sha(exchange),data:sha(importSource),cms:sha(readFileSync(join(out,'identity.cms'))),
      input:sha(bytes),output:sha(output),before,after,history:true,signature:plan.signature});
  }catch(error){s.close();throw error;}
});

for(const [n,key] of [[256,'Data'],[257,'DigestLocation'],[258,'DigestMethod'],[259,'DigestValue'],[260,'TransformMethod'],[261,'Type']]) {
  const code='S15-'+n;
  test(code+' Identity /'+key+' only belongs to the FDF catalog',()=>{
    const s=open(target,legacy);
    const cases=[];
    try {
      const ast=s.ast();
      const trial=(label,replace,problem)=>{
        const content=Buffer.from(replace(importSource.toString('latin1')),'latin1');
        const bytes=rawFdf(code+'-'+label,content);
        const view=parseFdf(bytes,ast.model);
        assert.equal(view.signature.entries.length,1);
        const action=command(bytes);
        if (problem){
          assert.ok(view.signature.issues.some(x=>x.reason===problem),label+JSON.stringify(view.signature));
          assert.throws(()=>preview(ast.model,action),{code:'pdf-fdf.signature-reference'});
          assert.throws(()=>s.apply(action),{code:'pdf-fdf.signature-reference'});
        } else {
          assert.equal(view.signature.state,'unverified');
          assert.equal(preview(ast.model,action).ready,true);
        }
        assert.equal(s.ast(),ast);
        cases.push({label,sha:sha(bytes),problem,detail:view.signature,version:view.version});
        return view.signature.entries[0];
      };
      const omit=str=>key==='Type'?str.replace('/Type /SigRef','/Xype /SigRef'):str.replace('/'+key+' ','/X'+key.slice(1)+' ');
      const other=(from,to)=>str=>str.replace(from,to);
      if (key==='Data'){
        trial('absent',omit,'missing-required');
        for (const [label,v] of [['array','[]'],['bool','true'],['dict','<<>>'],['int','7'],['name','/Catalog'],['text','(field)'],
          ['other','8 0 R'],['generation','7 1 R']])
          trial(label,other('/Data 7 0 R','/Data '+v),'catalog');
        trial('stream',s=>s.replace('/Data 7 0 R','/Data 12 0 R').replace('trailer','12 0 obj\n<< /Length 2 >>\nstream\nxx\nendstream\nendobj\ntrailer'),'catalog');
      } else if (key==='TransformMethod') {
        trial('absent',omit,'missing-required');
        trial('type',other('/Identity','true'),'type');
        trial('method',other('/Identity','/DocMDP'),'container');
        assert.ok(trial('legacy',other('%FDF-1.5','%FDF-1.7')).legacy);
      } else if (key==='Type') {
        trial('omit',omit);
        trial('type',other('/Type /SigRef','/Type 7'),'signature-reference');
        trial('value',other('/Type /SigRef','/Type /Sig'),'signature-reference');
      } else if (key==='DigestMethod') {
        assert.equal(trial('default',omit).digestMethod,'MD5');
        trial('type',other('/DigestMethod /SHA1','/DigestMethod 1'),'type');
        trial('value',other('/DigestMethod /SHA1','/DigestMethod /Unknown'),'version');
        trial('extension',other('/DigestMethod /SHA1','/DigestMethod /SHA3-256'),'extension');
      } else {
        trial('omit',str=>str);
        const declare=(str,v,location)=>{
          const src=str.replace('/Data 7 0 R','/Data 7 0 R /DigestValue '+v+' /DigestLocation '+location);
          return src.replace('99999',String(src.indexOf(v)).padStart(5,'0'));
        };
        const sample='<0123456789abcdef0123456789abcdef01234567>';
        const ok=trial('location',str=>declare(str,sample,'[99999 42]'));
        assert.equal(ok.located,true);assert.equal(ok.valueLength,20);
        if(key==='DigestLocation'){
          trial('type',str=>declare(str,sample,'false'),'pair');
          trial('negative',str=>declare(str,sample,'[-1 42]'),'pair');
          trial('bad-location',str=>declare(str,sample,'[1 42]'),'value-span');
        } else {
          trial('type',str=>declare(str,'false','[0 5]'),'type');
          trial('literal',str=>declare(str,'(octets)','[99999 8]'));
        }
      }
      const pdf=docs.F199;
      const reference=dict({Type:name('SigRef'),Data:ref(1),TransformMethod:name('Identity')});
      const control=fixture(pdf.model,{objects:[edit('F199',10,{Reference:[reference]})]});
      assert.throws(()=>tree('F199',store(code+'-pdf',control)),{code:'pdf-form.container'});
      save(code,{key,file:fdfName,hash:sha(importSource),cases,pdf:sha(control)});
    }finally{s.close()}
  });
}

after(() => verify('signature-fields', out));
