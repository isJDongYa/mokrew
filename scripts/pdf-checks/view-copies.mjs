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
import assert from 'node:assert/strict';
import test from 'node:test';
import {execFileSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { verifier, out, save, setup, sha, parse, read } from './support/runtime.mjs';
import {ready,png} from './support/views.mjs';

function reopen(label,base64,check,path) {
  const file=join(out,label+'.pdf');
  writeFileSync(file,Buffer.from(base64,'base64'),{flag:'wx'});
  const bytes=readFileSync(file);
  const document=parse(bytes);
  assert.deepEqual(document.model.objectReferences.unresolved,[]);
  const independent=JSON.parse(execFileSync(verifier,['-c',
    'import json,sys,hashlib,pikepdf as p,pymupdf as mu\nd=p.open(sys.argv[1],attempt_recovery=False)\n'+
    'assert not d.check_pdf_syntax(),d.check_pdf_syntax()\nrender=mu.open(sys.argv[1])\nassert not render.is_repaired\n'+check,
    file,path],{encoding:'utf8'}));
  const q=(scope,page=1)=>read(document,{scope,page,limit:100});
  return {q,proof:{digest:sha(bytes),revisions:document.model.xref.revisions.length,independent}};
}
test('PDF-KV4-001/002 one attachment group removed, retained names and scopes checked independently',()=>setup(async ctx=>{
  await ready(ctx,44,async({name,path,source,view,call,q,status})=>{
    const before=await status(),prior=await q('attachments');
    const options=await view('clean-copy-options');
    assert.deepEqual(options.attachments.map(n=>[n.names,n.streams]),[
      [['mirror.csv','manifest.csv'],2],[['page-auxiliary.txt'],1],[['object-note.txt'],1]]);
    assert.deepEqual(options.scopes,{hiddenLayers:0,discussion:0,javascript:0,formValues:0});
    const attachmentIds=[options.attachments[1].id];
    await assert.rejects(view('clean-copy',{attachmentIds:['embedded-99']}),/stale/);
    const {content:{base64,coverage,digest},pdfOutput}=await call('preview',{
      revision:before.revision,view:'clean-copy',attachmentIds});
    assert.ok(coverage.verified);assert.equal(coverage.remainingAttachments,2);
    assert.equal(pdfOutput.digest,digest);
    const copy=reopen('KV4-001',base64,`
def assets(file):
 return {str(obj.get('/F')):hashlib.sha256(obj.EF.F.read_bytes()).hexdigest()
  for obj in file.objects if isinstance(obj,p.Dictionary) and '/EF' in obj and '/F' in obj.EF}
with p.open(sys.argv[2]) as orig:
 a,b=assets(orig),assets(d)
 missing=a.pop('page-auxiliary.txt')
 assert a==b and len(b)==3,(a,b)
 assert not any(isinstance(obj,p.Stream) and hashlib.sha256(obj.read_bytes()).hexdigest()==missing for obj in d.objects)
 print(json.dumps(b))
`,path);
    assert.equal(copy.proof.digest,digest);
    assert.equal(copy.q('attachments').items.length,3);
    assert.deepEqual(await status(),before);assert.deepEqual(await q('attachments'),prior);
    assert.equal(sha(readFileSync(path)),source);
    save('KV4-001',{name,source,pdfOutput,options,coverage,attachmentIds,...copy.proof});
  });
}));

test('PDF-KV4-007/008 flatten only a selected field or authored annotation and preserve the active document',()=>setup(async ctx=>{
  for (const file of [17,74]) await ready(ctx,file,async({name,path,source,status,q,view})=>{
    const before=await status();
    const field=file===17,scope=field?'fields':'annotations',page=field?2:1;
    const original=await q(scope,{page});
    const {base64}=field?await view('form-fields-copy',{fieldIds:['field:11:0']}):
      await view('annotation-flatten-copy',{pageNumber:1,annotationIds:['annot:11:0']});
    const id=field?'KV4-007':'KV4-008';
    const copy=reopen(id,base64,field?`
text=render[1].get_text()
assert 'RUN-200' in text,text
widgets=[w.field_name for page in render for w in page.widgets()]
assert 'intake.manifestRef' not in widgets and 'destination' in widgets,widgets
print(json.dumps(dict(text=text,widgets=widgets)))
`:`
with p.open(sys.argv[2]) as orig:
 ref=next(a for a in orig.pages[0].Annots if str(a.Subtype)=='/Text')
 old=ref.AP.N.read_bytes()
 forms=[v for v in d.pages[0].Resources.XObject.values() if str(v.Subtype)=='/Form']
 assert any(f.read_bytes()==old for f in forms)
 assert not any(str(a.Subtype)=='/Text' or a.get('/IRT')==ref for a in d.pages[0].Annots)
 assert len(d.pages[0].Annots)==len(orig.pages[0].Annots)-1
 print(json.dumps(dict(remaining=len(d.pages[0].Annots),appearance=hashlib.sha256(old).hexdigest())))
`,path);
    const retained=copy.q(scope,page).items;
    assert.equal(retained.length,original.items.length-1);
    assert.equal(sha(readFileSync(path)),source);assert.deepEqual(await status(),before);
    assert.deepEqual(await q(scope,{page}),original);
    save(id,{name,source,scope,before:original.items.length,after:retained.length,...copy.proof});
  });
}));

test('PDF-KV4-009 explicit omission affects a private copy only, retained destinations follow their pages',()=>setup(async ctx=>{
  await ready(ctx,9,async({name,path,source,status,view,q})=>{
    const before=await status(),outline=await q('outline'),original=await q('overview');
    assert.equal(outline.items[0].pageNumber,4);
    await assert.rejects(view('page-copy',{pageNumbers:[1,3,6]}),/引用|referenced/);
    for(const pageNumbers of [[1,3,6],[6,1,3],[4,2,1]]){
      const {base64}=await view('page-copy',{pageNumbers,omitUnselectedBookmarks:true});
      const id='KV4-009-'+pageNumbers.join('-');
      const copy=reopen(id,base64,`
pages=${JSON.stringify(pageNumbers)}
with mu.open(sys.argv[2]) as orig:
 assert len(render)==len(pages)
 evidence=[]
 for page,num in zip(render,pages):
  source=orig[num-1]
  assert page.get_label()==source.get_label()
  raw=page.get_pixmap().samples
  assert raw==source.get_pixmap().samples
  evidence.append([page.get_label(),hashlib.sha256(raw).hexdigest()])
 with p.open(sys.argv[2]) as source:
  if 4 in pages:
   assert d.Root.Outlines.First.A.D[0].objgen==d.pages[pages.index(4)].objgen
   assert d.pages[pages.index(2)].Annots[0].Dest[0].objgen==d.pages[pages.index(4)].objgen
  else:
   assert not render.get_toc()
 print(json.dumps(evidence))
`,path);
      const pages=copy.q('overview').pages;
      assert.deepEqual(pages.map(p=>p.label),pageNumbers.map(n=>original.pages[n-1].label));
      assert.deepEqual(copy.q('outline').items.map(n=>n.pageNumber),pageNumbers.includes(4)?[1]:[]);
      assert.deepEqual(await status(),before);assert.deepEqual(await q('outline'),outline);
      assert.equal(sha(readFileSync(path)),source);
      save(id,{name,source,pageNumbers,...copy.proof});
    }
  });
}));
