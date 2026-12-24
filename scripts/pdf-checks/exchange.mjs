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
import { compile, engine, out, parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:preview}=await engine('editing/pdfDocumentSession');
const source=file=>open(file,sample(file));
const fields=ast=>Object.fromEntries(read(ast,{scope:'fields',limit:100}).items.map(f=>[f.name,f]));
const fill=(fieldName,value)=>({operation:'setFormFieldValue',fieldName,value});
const ann=(ast,page)=>read(ast,{scope:'annotations',page,limit:100}).items.map(i=>i.annotation);
const inspect=(file,code)=>JSON.parse(execFileSync(verifier,['-c','import sys,pikepdf as p,json\nd=p.open(sys.argv[1],attempt_recovery=False)\nassert not d.check_pdf_syntax()\n'+code,file],{encoding:'utf8'}));
function apply(s,edit){
  const before=s.ast(),plan=preview(before,edit);
  assert.equal(before,s.ast());
  s.apply(edit);
  const after=s.ast();
  assert.notEqual(before,after);
  assert.deepEqual(plan.pages.map(p=>p.pageRef),after.pages.map(p=>p.pageRef));
  s.undo();assert.equal(s.ast(),before);
  s.redo();assert.equal(s.ast(),after);
  return after;
}
function blocked(s,edit,problem){
  const before=s.ast(),hash=sha(compile(before));
  assert.throws(()=>s.apply(edit),problem);
  assert.equal(s.ast(),before);
  assert.equal(sha(compile(s.ast())),hash);
}
function reopen(s,tag) {
  const file=join(out,tag+'.pdf');
  const bytes=compile(s.ast(),{mode:'full',preservePageTree:false});
  writeFileSync(file,bytes);s.close();
  const ast=parse(readFileSync(file));
  assert.deepEqual(ast.model.objectReferences.unresolved,[]);
  return {ast,file,digest:sha(bytes)};
}
const atlas='pdf-core-mokrew-k151-private-reviews-20261214-998b.pdf';
const reviews='pdf-19-annotation-exchange.pdf';
const exchange='pdf-19-review-exchange.xfdf';
const form='pdf-17-field-data-and-flatten.pdf';
const formData='pdf-17-field-import.xfdf';
const {exportPdfAnnotations:exportNotes,previewPdfAnnotationImport:plan}=await engine('editing/pdfAnnotationInterchange');
const {previewPdfFormImport:planFields}=await engine('editing/pdfFormInterchange');
const {serializePdfXfdfFields:serialize}=await engine('document/pdfXfdf');
const xf=(bytes,pageNumbers)=>({operation:'importAnnotations',dataBase64:Buffer.from(bytes).toString('base64'),pageNumbers});
const formEdit=(bytes,fieldNames)=>({operation:'importFormData',dataBase64:Buffer.from(bytes).toString('base64'),fieldNames});
const exp=(ast,pageNumbers,annotationIds)=>exportNotes({objects:ast.model.objects,model:ast.model,pages:ast.model.getPages()},
    {pageNumbers,annotationIds},reviews);
const all=(ast,page)=>read(ast,{scope:'annotations',page,limit:100}).items;
const translate=(rect,x,y)=>rect.map((v,i)=>v+(i%2?y:x));

test('PDF-K-151 native coordinates, anchors, calibrated shapes, private keys, attachments and artwork after copying',()=>{
  const d=source(atlas);
  const offsets=[[-8,-5],[8,5],[-5,8]];
  const counts=[12,6,2];
  const records=[];
  for(const pageNumber of [1,2,3]){
    const rotation=[90,270,180][pageNumber-1];
    apply(d,{operation:'setPageGeometry',pageNumber,rotation,cropBox:[20,80,580,740]});
    const before=all(d.ast(),pageNumber);
    const copy=pageNumber+3;
    apply(d,{operation:'duplicatePage',pageNumber,position:copy});
    const initial=ann(d.ast(),copy);
    assert.equal(initial.length,counts[pageNumber-1]);
    const edits=initial.filter(a=>a.subtype!=='Popup').map(a=>({operation:'moveAnnotation',pageNumber:copy,
        annotationId:a.id,x:a.rect[0]+5,y:a.rect[1]-8}));
    apply(d,{operation:'batch',edits});
    const changed=all(d.ast(),copy);
    for(const [i,entry] of before.entries()){
      const old=entry.annotation,next=changed[i].annotation;
      assert.notEqual(old.id,next.id);
      assert.equal(old.subtype,next.subtype);
      assert.ok(next.dictionaryKeys.includes('PortAudit'));
      assert.deepEqual(next.measurementScale,old.measurementScale);
      if(old.subtype==='Popup')continue;
      assert.deepEqual(next.rect,translate(old.rect,5,-8));
      assert.deepEqual(changed[i].rect,translate(entry.rect,...offsets[pageNumber-1]));
      for(const key of ['linePoints','vertices','quadPoints'])if(old[key])assert.deepEqual(next[key],translate(old[key],5,-8));
      if(old.inkList)assert.deepEqual(next.inkList,old.inkList.map(path=>translate(path,5,-8)));
      records.push({rotation,subtype:old.subtype,native:next.rect,page:changed[i].rect});
    }
    assert.deepEqual(ann(d.ast(),pageNumber),before.map(a=>a.annotation));
  }
  const {file,ast,digest}=reopen(d,'review-copies');
  for(const n of [1,2,3])assert.deepEqual(ann(ast,n).map(a=>a.subtype),ann(ast,n+3).map(a=>a.subtype));
  const proof=inspect(file,`
import hashlib
def appearances(a):
 if '/AP' not in a:return []
 return [hashlib.sha256(a.AP.N.read_bytes()).hexdigest()]
kinds=[]
for i,n in enumerate([12,6,2]):
 orig,copy=d.pages[i],d.pages[i+3]
 assert len(orig.Annots)==len(copy.Annots)==n
 for j,(a,b) in enumerate(zip(orig.Annots,copy.Annots)):
  assert a.objgen!=b.objgen and b.P.objgen==copy.objgen
  for note in [a,b]:
   w=note.PortAudit
   assert (w.Sheet,w.Index,str(w.Flag))==(i+1,j+1,'/Keep') and list(w.Original)==list(a.Rect)
  assert appearances(a)==appearances(b)
  if '/FS' in a:assert a.FS.EF.F.read_bytes()==b.FS.EF.F.read_bytes()
  if '/Measure' in a:assert str(a.Measure.R)==str(b.Measure.R)
  kinds.append(str(a.Subtype))
print(json.dumps(kinds))`);
  save('coordinates',{records,proof,digest});
});
test('PDF-K-151/152/158 XFDF round trip preserves groups, nested replies, dates and popup ownership without duplicate imports',()=>{
  const msg='<text name="second" rect="78,60,95,77" page="0" inreplyto="nd-reply" title="审阅"><contents>Reply 2</contents></text>';
  const group='<text name="group" rect="40,60,57,77" page="0" inreplyto="nd-anchor" replyType="Group"/>';
  const xml=sample(exchange).toString().replace('</annots>',msg+group+'</annots>');
  const d=source(reviews);
  const initial=d.ast(),before=ann(initial,2);
  const command=xf(xml,[1]);
  assert.ok(plan(initial.model,command).ready);
  assert.equal(d.ast(),initial);
  apply(d,{operation:'setPageGeometry',pageNumber:1,rotation:90,cropBox:[12,20,584,747]});
  apply(d,command);
  assert.deepEqual(ann(d.ast(),2),before);
  const original=d.ast();
  const output=exp(original,[1]);
  assert.equal(d.ast(),original);
  assert.match(output,/<ids original=/);
  assert.match(output,/inreplyto="nd-reply"/);
  writeFileSync(join(out,'notes.xfdf'),output);
  const recipients=source(reviews);
  const imported=apply(recipients,xf(output));
  const check=(ast,page)=>{
    const items=ann(ast,page);
    const byName=Object.fromEntries(items.map(a=>[a.name,a]));
    const root=byName['nd-anchor'],reply=byName['nd-reply'],popup=byName['nd-popup'];
    assert.equal(items.length,13);assert.equal(Object.keys(byName).length,13);
    assert.equal(reply.inReplyToRef,root.ref);assert.equal(reply.modifiedAt,undefined);
    assert.equal(reply.createdAt,undefined);assert.equal(byName.second.inReplyToRef,reply.ref);
    assert.equal(byName.second.title,'审阅');
    assert.equal(byName.group.replyType,'Group');assert.equal(byName.group.inReplyToRef,root.ref);
    assert.equal(popup.parentRef,root.ref);assert.equal(root.popupRef,popup.ref);
    assert.equal(byName['nd-state'].state,'Completed');assert.equal(root.modifiedAt,'D:20261125133000Z');
    return items.map(a=>[a.name,a.inReplyToRef,a.modifiedAt,a.replyType]);
  };
  check(imported,1);
  recipients.apply(xf(output));assert.equal(imported,recipients.ast());
  blocked(recipients,{operation:'deleteAnnotation',pageNumber:1,annotationId:ann(imported,1).find(n=>n.name==='nd-anchor').id},/references/);
  for(const [source,problem] of [
    [output.replace('inreplyto="nd-reply"','inreplyto="missing"'),/Unknown/],
    [output.replace('inreplyto="nd-reply"','inreplyto="second"'),/itself/],
    [output.replace('inreplyto="nd-anchor"','inreplyto="second"'),/Circular/],
    [output.replace('name="second"','name="group"'),/Ambiguous/],
    [output.replace(/modified="[^"]+"/u,'modified="00"'),/版本/],
  ])blocked(recipients,xf(source),problem);
  apply(recipients,{operation:'duplicatePage',pageNumber:1,position:3});
  const {ast,digest}=reopen(recipients,'replies');
  const left=check(ast,1),right=check(ast,3);
  assert.notEqual(ann(ast,1).find(a=>a.name==='nd-reply').inReplyToRef,ann(ast,3).find(a=>a.name==='nd-reply').inReplyToRef);
  const complete=source(reviews);
  apply(complete,xf(xml));
  const full=exp(complete.ast(),[1,2]);
  const copied=source(reviews);apply(copied,xf(full));
  const arr=ann(copied.ast(),2);
  assert.equal(arr.length,9);
  assert.ok(arr.some(a=>a.subtype==='FileAttachment'));
  const saved=reopen(copied,'attachments');
  assert.equal(ann(saved.ast,2).length,9);
  const anonymous=source(reviews),noid=xf(output.replace('name="group"',''));
  const first=apply(anonymous,noid);
  anonymous.apply(noid);assert.equal(anonymous.ast(),first);
  save('discussions',{digest,left,right,full:saved.digest,xml:sha(output)});
  d.close();complete.close();anonymous.close();
});

const localOpen=open;

test('PDF-K-158 atomic selected fields, encoding, identity, conflicts, repetition and declared versions',()=>{
  const s=source(form);
  const original=s.ast(),data=sample(formData);
  const prior=fields(original);
  const plan=planFields(original.model,formEdit(data));
  assert.ok(plan.ready);assert.equal(plan.rows.find(r=>r.name==='other.unknown').result,'unmatched');
  assert.equal(s.ast(),original);
  const picked=['intake.manifestRef','destination'];
  const utf16=Buffer.concat([Buffer.from([255,254]),Buffer.from(data.toString().replace('UTF-8','UTF-16'),'utf16le')]);
  const next=apply(s,formEdit(utf16,picked)),after=fields(next);
  assert.deepEqual(picked.map(name=>after[name].value),['RUN-787 & REVIEW','South route']);
  for(const [name,field] of Object.entries(prior))if(!picked.includes(name)){
    assert.deepEqual({...after[name],handle:undefined},{...field,handle:undefined});
    const key=field.ref.replace(':',' ');
    assert.deepEqual(next.model.objects.get(key).value,original.model.objects.get(key).value);
  }
  s.apply(formEdit(data,picked));assert.equal(s.ast(),next);
  const xml=serialize(Object.values(after),next.model);
  assert.ok(xml.includes('<ids original=')&&!xml.includes('name="route"'));
  writeFileSync(join(out,'fields.xfdf'),xml);
  for(const [cmd,error] of [
    [formEdit(data,['destination','other.unknown']),/不存在/],
    [formEdit(data,['destination','destination']),/重复/],
    [formEdit(xml.replace(/original="[^"]+"/u,'original="00"')),/标识/],
    [formEdit(xml.replace(/modified="[^"]+"/u,'modified="00"')),/版本/],
    [formEdit(xml.replace('UTF-8','UTF-16')),/编码/],
    [formEdit(xml.replace('</fields>','<field name="destination"><value>YY</value></field></fields>')),/Duplicate/],
    [formEdit(data.toString().replace('South route','No such choice')),/choice|option/iu],
    [{...formEdit(data),dataBase64:'%%%///'},/encoding/],
  ])blocked(s,cmd,error);
  const {ast,digest}=reopen(s,'subset');
  assert.equal(fields(ast).destination.value,'South route');
  const legacy=source('pdf-73-saved-calculated-fields.pdf');
  const file=sample('form-73-harbor-exchange.fdf');
  const bad=file.toString('latin1').replace('/Fields','/ID [<4321> <1234>] /Fields');
  blocked(legacy,formEdit(Buffer.from(bad,'latin1')),/标识/);
  const locked=sample('form-73-harbor-exchange.xfdf').toString().replace('</fields>','<field name="cachedTotal"><value>100</value></field></fields>');
  const frozen=planFields(legacy.ast().model,formEdit(locked));
  assert.equal(frozen.rows.at(-1).result,'unavailable');
  blocked(legacy,formEdit(locked,['quantity','cachedTotal']),/不可编辑/);
  apply(legacy,formEdit(file,['quantity']));
  const actual=reopen(legacy,'legacy');
  const result=fields(actual.ast);
  assert.deepEqual([result.quantity.value,result.rate.value,result.cachedTotal.value],['7','7.25','18.30']);
  save('imports',{digest,legacy:actual.digest,repeat:true,selection:picked,plan:plan.rows.map(r=>[r.name,r.result])});
});
test('PDF-K-160 select annotation and link flattening, isolate copies, preserve remaining actions and input',()=>setup(async({open,send})=>{
  const {id,path}=await open(atlas);
  const before=readFileSync(path);
  const original=parse(before),annotations=ann(original,1);
  const status=async()=>(await send('document.status',{id})).revision;
  const rev=await status();
  const samples=[];
  for(const selected of [['Line','Square'],['Link']]){
    const ids=annotations.filter(a=>selected.includes(a.subtype)).map(a=>a.id);
    const {content}=await send('document.preview',{id,view:'annotation-flatten-copy',pageNumber:1,annotationIds:ids,includeLinkBorder:true});
    const file=join(out,'flattened-'+selected[0]+'.pdf');
    const bytes=Buffer.from(content.base64,'base64');
    writeFileSync(file,bytes);
    const copy=parse(readFileSync(file));
    assert.equal(await status(),rev);assert.deepEqual(before,readFileSync(path));
    assert.deepEqual(ann(copy,1).map(a=>a.name),annotations.filter(a=>!ids.includes(a.id)).map(a=>a.name));
    assert.deepEqual(ann(copy,2).map(a=>a.name),ann(original,2).map(a=>a.name));
    const regions=annotations.filter(a=>ids.includes(a.id)).map(a=>a.rect);
    const paints=inspect(file,`
import subprocess
def bitmap(file):
 return subprocess.check_output(['pdftoppm','-singlefile','-f','1','-l','1','-r','72',file]).split(bytes([10]),3)[-1]
src=bitmap(${JSON.stringify(path)})
dst=bitmap(sys.argv[1])
assert len(src)==len(dst)==612*792*3
ratios=[]
for l,b,r,t in ${JSON.stringify(regions)}:
 indices=[3*(y*612+x) for y in range(792-t,792-b) for x in range(l,r)]
 colored=[i for i in indices if min(src[i:i+3])<230]
 assert colored
 ratios.append(sum(all(abs(a-b)<20 for a,b in zip(src[i:i+3],dst[i:i+3])) for i in colored)/len(colored))
print(json.dumps(ratios))`);
    assert.ok(paints.every(r=>r>.97),String(paints));
    samples.push({selected,paints,sha:sha(bytes)});
  }
  const idLink=annotations.find(a=>a.subtype==='Link').id;
  const ap=await send('document.preview',{id,view:'annotation-flatten-copy',pageNumber:1,annotationIds:[idLink]});
  const normals=Buffer.from(ap.content.base64,'base64');
  const check=join(out,'normal-only.pdf');writeFileSync(check,normals);
  assert.ok(!ann(parse(normals),1).some(a=>a.subtype==='Link'));
  const compared=inspect(check,`
with p.open(${JSON.stringify(path)}) as base:
 normal=next(a for a in base.pages[0].Annots if str(a.Subtype)=='/Link').AP.N.read_bytes()
 page=d.pages[0]
 stream=page.Resources.XObject.MokrewFlatten1.read_bytes()
 assert stream==normal
 assert b're' not in page.Contents[-1].read_bytes().split(b'Do')[-1]
print('true')`);
  assert.equal(compared,true);
  samples.push({selected:['Link'],includeLinkBorder:false,sameNormalAppearance:compared,sha:sha(normals)});
  const user=await open(form),orig=readFileSync(user.path);
  const input=fields(parse(orig));
  const {content}=await send('document.preview',{id:user.id,view:'form-fields-copy',fieldIds:[input['intake.manifestRef'].id,input.sealed.id]});
  const reopenForm=localOpen('flattened.pdf',Buffer.from(content.base64,'base64'));
  const left=fields(reopenForm.ast());
  assert.ok(!left['intake.manifestRef']&&!left.sealed&&left.destination);
  apply(reopenForm,fill('destination','South route'));
  const modified=reopen(reopenForm,'remaining');
  assert.equal(fields(modified.ast).destination.value,'South route');
  assert.deepEqual(orig,readFileSync(user.path));
  save('flattening',{samples,modified:modified.digest});
}));
