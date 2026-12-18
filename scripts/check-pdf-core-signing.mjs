import {test,after} from 'node:test';
import assert from 'node:assert/strict';
import {registerHooks} from 'node:module';
import {readFileSync,writeFileSync,existsSync,unlinkSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {join} from 'node:path';
import {createCanvas} from '@napi-rs/canvas';

// Pause only after the real compiled signer has returned its complete candidate.
const gate=Symbol.for('mokrew.verify.late-signing');
const hooks=registerHooks({load(url,c,next){
  const result=next(url,c);
  if(!url.endsWith('/growth.documents/dist/documents.js')||result.format!=='module') return result;
  const source=Buffer.from(result.source).toString();
  const call='signed = await this.pdfSigningEngine().signPdf(bytes, pfx, password, plan, context.signal);';
  assert.equal(source.split(call).length,2);
  return {...result,source:source.replace(call,call+'await globalThis[Symbol.for("mokrew.verify.late-signing")]?.(bytes,signed);')};
}});
after(()=>{delete globalThis[gate];hooks.deregister()});
const {setup,sample,parse,engine,read,save,sha,out,compile}=await import('./pdf-core-runtime.mjs');
const signer=process.env.MOKREW_TEST_SIGNING_DIR;
const password='local-fixture-only-185';
const fixture='pdf-30-signature-fields-and-appearances.pdf';
const forbidden='pdf-ui-form-action-signature-restriction-20261211.pdf';
const scratch=join(out,'appearance.pdf');
const check=(...paths)=>JSON.parse(execFileSync(process.env.MOKREW_PDF_PYTHON??'python3',['-c',`
source=open("scripts/check-pdf-core-outputs.py").read()
exec(source[:source.index("def text_redaction(")])
for target in sys.argv[4:]:
 path=Path(target)
 check_file(path)
 rows=signatures(path)
 with pymupdf.open(path) as doc:
  evidence[path.name]['text']=doc[0].get_text()[:90]
print(json.dumps(evidence))`,process.argv[2],out,out,...paths],{encoding:'utf8'}));
const bitmap=createCanvas(72,28);
const ink=bitmap.getContext('2d');
ink.lineWidth=3;
ink.strokeStyle='#2154bc';
ink.beginPath();ink.moveTo(4,24);ink.lineTo(22,4);ink.lineTo(26,19);ink.lineTo(65,6);ink.stroke();
const appearance=(field,widgetId=field.widgets[0].id)=>({operation:'setSignatureAppearance',fieldId:field.id,
  widgetId,dataBase64:bitmap.toBuffer('image/png').toString('base64'),mimeType:'image/png'});

test('PDF-K-184 blank field, visible appearance, history, restrictions and unsigned output',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(fixture);
  const fields=async doc=>(await ctx.query(doc,'fields')).items.filter(f=>f.type==='Sig');
  const [one,two]=await fields(id);
  const state=doc=>ctx.send('document.status',{id:doc});
  const apply=async(doc,edit)=>ctx.tool('document_edit',{id:doc,revision:(await state(doc)).revision,edit});
  const visual=async()=> (await fields(id))[1].widgets[0].appearance.normal[0].ref;
  const baseline=await visual();
  await assert.rejects(apply(id,appearance(two,one.widgets[0].id)),/widget/);
  assert.equal((await state(id)).cursor,0);
  await apply(id,appearance(two));
  const added=await visual();
  assert.notEqual(baseline,added);
  const sibling=(await fields(id))[0];
  assert.ok(sibling.handle.revision>one.handle.revision);
  assert.deepEqual(sibling,{...one,handle:{...one.handle,revision:sibling.handle.revision}});
  await ctx.send('document.command',{id,direction:'undo'});
  assert.equal(await visual(),baseline);
  await ctx.send('document.command',{id,direction:'redo'});
  assert.equal(await visual(),added);
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const current=await ctx.send('document.open',{path,editor:true});
  const after=(await fields(current.id))[1];
  assert.equal(after.widgets[0].appearance.normal[0].ref,added);
  assert.ok(!after.value);
  writeFileSync(scratch,readFileSync(path));
  const receipt=check(scratch);
  assert.deepEqual(receipt['appearance.pdf'].signatures,[]);
  const restricted=await ctx.open(forbidden);
  const [locked]=await fields(restricted.id);
  await assert.rejects(apply(restricted.id,appearance(locked)),/writable PDF signature field/);
  const denied=await state(restricted.id);
  assert.equal(denied.cursor,0);
  assert.deepEqual((await ctx.send('document.pdfSigningTargets',{id:restricted.id,revision:denied.revision})).fields,[]);
  assert.deepEqual(readFileSync(restricted.path),sample(forbidden));
  save('appearance',{baseline,added,receipt,locked:locked.id});
}));

test('PDF-K-185 real signer output is bound to selected field, source hash and active revision',()=>setup(async ctx=>{
  const source=sample(fixture);
  const {id,path}=await ctx.open(fixture);
  const cert=await identity(ctx);
  const status=()=>ctx.send('document.status',{id});
  const target=join(ctx.project,'approved.pdf');
  const select=async()=>ctx.send('document.pdfSigningTargets',{id,revision:(await status()).revision});
  const sign=(result,extra={})=>ctx.send('document.pdfSign',{id,revision:result.source.revision,sourceSha256:result.source.sha256,
    path:target,certificate:cert.id,password,kind:'approval',field:result.fields[1].id,...extra});
  const edit=async text=>{
    const first=(await ctx.query(id,'text',{page:1})).items[0];
    await ctx.send('document.pdfEdit',{id,revision:(await status()).revision,edit:{operation:'replaceText',pageNumber:1,target:first.editTarget,text}});
  };
  const untouched=await select();
  assert.equal(untouched.source.sha256,sha(source));
  assert.equal(untouched.source.dirty,false);
  const v1='Instrument calibration',v2='Instrument verification';
  await edit(v1);
  const binding=await select();
  assert.ok(binding.source.dirty && binding.source.sha256!==untouched.source.sha256);
  await assert.rejects(sign(binding,{sourceSha256:untouched.source.sha256}),/待签/);
  await assert.rejects(sign(binding,{field:'field:9999:0'}),/field/);
  assert.equal(existsSync(target),false);
  let dropped;
  globalThis[gate]=async(bytes,signed)=>{
    delete globalThis[gate];
    assert.equal(sha(bytes),binding.source.sha256);
    assert.ok(Buffer.from(signed).subarray(0,bytes.length).equals(bytes));
    dropped={candidate:sha(signed),length:signed.length};
    await edit(v2);
  };
  await assert.rejects(sign(binding),/变更/);
  assert.ok(dropped?.candidate);
  assert.equal(existsSync(target),false);
  assert.deepEqual(readFileSync(path),source);
  const active=await select();
  assert.ok(active.source.dirty && active.source.sha256!==binding.source.sha256);
  const diskChange=Buffer.concat([source,Buffer.from('\n% external revision\n')]);
  globalThis[gate]=async()=>{delete globalThis[gate];writeFileSync(path,diskChange)};
  await assert.rejects(sign(active),/磁盘/);
  assert.deepEqual(readFileSync(path),diskChange);
  assert.equal(existsSync(target),false);
  writeFileSync(path,source);
  await sign(active);
  const bytes=readFileSync(target);
  assert.equal(sha(bytes.subarray(0,active.source.size)),active.source.sha256);
  assert.equal(sha(bytes.subarray(0,source.length)),sha(source));
  assert.deepEqual(readFileSync(path),source);
  const saved=join(out,'approved.pdf');
  writeFileSync(saved,bytes);
  const report=check(saved)['approved.pdf'];
  assert.equal(report.signatures.length,1);
  assert.ok(report.signatures[0].signedFields.includes('OperationsApproval'));
  assert.equal(report.signatures[0].end,bytes.length);
  assert.match(report.text,/Instrument verification/);
  const reopened=await ctx.send('document.open',{path:target,editor:true});
  const hits=(await ctx.query(reopened.id,'text',{page:1})).items;
  assert.equal(hits[0].text,v2);
  assert.ok(hits.every(i=>!i.editTarget));
  await assert.rejects(sign(active),/存在/);
  assert.equal(sha(readFileSync(target)),sha(bytes));
  const after=await status();
  assert.equal(after.dirty,true);
  assert.equal(after.revision,active.source.revision);
  save('approval',{original:untouched.source,first:binding.source,submitted:active.source,field:active.fields[1],report,dropped});
}));

test('PDF-KD-014 discard a complete candidate if a physical replacement races approval of 31',()=>setup(async ctx=>{
  const name='pdf-31-control-room-signoff.pdf';
  const {id,path}=await ctx.open(name);
  const {previewPdfDocumentAstCommand:stage}=await engine('editing/pdfDocumentSession');
  const original=sample(name);
  const external=compile(stage(parse(original),{operation:'setMetadata',values:{Title:'Revised by the other editor'}}));
  assert.notEqual(sha(original),sha(external));
  const status=()=>ctx.send('document.status',{id});
  const before=await status();
  const targets=await ctx.send('document.pdfSigningTargets',{id,revision:before.revision});
  assert.equal(targets.source.sha256,sha(original));
  const field=targets.fields.find(n=>n.label==='Electrical approval');
  assert.ok(field);
  const certificate=await identity(ctx);
  const target=join(ctx.project,'approved-31.pdf');
  const request={id,revision:before.revision,sourceSha256:targets.source.sha256,path:target,
    certificate:certificate.id,password,kind:'approval',field:field.id,reason:'Test approval'};
  let rejected;
  globalThis[gate]=async(bytes,signed)=>{
    delete globalThis[gate];
    assert.equal(sha(bytes),sha(original));
    assert.ok(signed.length>bytes.length);
    assert.equal(sha(signed.subarray(0,bytes.length)),sha(original));
    rejected={digest:sha(signed),bytes:signed.length};
    writeFileSync(path,external);
  };
  try {
    await assert.rejects(ctx.send('document.pdfSign',request),/磁盘/);
  } finally {
    delete globalThis[gate];
  }
  assert.ok(rejected);
  assert.equal(existsSync(target),false);
  assert.deepEqual(readFileSync(path),external);
  const refreshed=await status();
  assert.equal(refreshed.version,sha(external));
  assert.ok(refreshed.revision>before.revision);
  assert.equal(refreshed.dirty,false);
  assert.equal(refreshed.cursor,before.cursor);
  await assert.rejects(ctx.send('document.pdfSign',request),/版本|变更|重新/);
  assert.equal(existsSync(target),false);
  writeFileSync(join(out,'external-31.pdf'),readFileSync(path));
  const rebound=await ctx.send('document.pdfSigningTargets',{id,revision:refreshed.revision});
  assert.equal(rebound.source.sha256,sha(external));
  await ctx.send('document.pdfSign',{...request,revision:refreshed.revision,sourceSha256:rebound.source.sha256});
  const delivered=readFileSync(target);
  assert.equal(sha(delivered.subarray(0,external.length)),sha(external));
  assert.deepEqual(readFileSync(path),external);
  const saved=join(out,'approved-31.pdf');
  writeFileSync(saved,delivered);
  const receipt=check(saved)['approved-31.pdf'];
  assert.equal(receipt.signatures.length,1);
  const reopened=await ctx.send('document.open',{path:target,editor:true});
  const available=await ctx.send('document.pdfSigningTargets',{id:reopened.id,
    revision:(await ctx.send('document.status',{id:reopened.id})).revision});
  assert.ok(!available.fields.some(n=>n.id===field.id));
  save('KD-014',{name,field,source:targets.source,external:sha(external),rejected,
    delivered:sha(delivered),receipt,available:available.fields});
}));

async function identity(ctx) {
  const pfx=join(ctx.project,'test-identity.p12');
  execFileSync(process.env.MOKREW_TEST_OPENSSL??'openssl',['pkcs12','-export','-in',join(signer,'fixture-signer.pem'),
    '-inkey',join(signer,'fixture-signer.key'),'-certfile',join(signer,'test-root.pem'),'-passout','pass:'+password,'-out',pfx]);
  const [cert]=await ctx.send('document.pdfSigningImport',{path:pfx,password});
  unlinkSync(pfx);
  return cert;
}

test('PDF-K-186/187 FieldMDP preserves the held field, both signed byte ranges and read-only historical views',()=>setup(async ctx=>{
  const name='arlington-field-lock-signing/pdf20-release-workflow-field-mdp.pdf';
  const before=sample(name);
  const path=join(ctx.project,'lead.pdf');
  writeFileSync(path,before);
  const {id}=await ctx.send('document.open',{path,editor:true});
  const state=await ctx.send('document.status',{id});
  const options=await ctx.send('document.pdfSigningTargets',{id,revision:state.revision});
  assert.deepEqual(options.fields.map(f=>f.label),['DispatchApproval']);
  const fields=(await ctx.query(id,'fields')).items;
  const seal=fields.find(f=>f.name==='Release.Seal');
  const cert=await identity(ctx);
  const target=join(ctx.project,'approved-again.pdf');
  const apply=field=>ctx.send('document.pdfSign',{id,path:target,field,kind:'approval',certificate:cert.id,password,
    revision:state.revision,sourceSha256:options.source.sha256});
  await assert.rejects(apply(seal.id),/field/);
  assert.equal(existsSync(target),false);
  await assert.rejects(ctx.tool('document_edit',{id,revision:state.revision,edit:{operation:'setFormFieldValue',
    fieldName:'Release.Account',value:'RL-888'}}));
  await apply(options.fields[0].id);
  const bytes=readFileSync(target);
  assert.ok(bytes.subarray(0,before.length).equals(before));
  assert.deepEqual(readFileSync(path),before);
  const saved=join(out,'dispatch-approved.pdf');
  writeFileSync(saved,bytes);
  const verified=check(saved)['dispatch-approved.pdf'];
  assert.deepEqual(verified.signatures.map(r=>r.end),[before.length,bytes.length]);
  assert.ok(verified.signatures.every(r=>r.integrity && r.tamperRejected));
  const next=(await ctx.send('document.open',{path:target,editor:true})).id;
  const project=async args=>(await ctx.send('document.preview',{id:next,...args})).content;
  const report=await project({view:'signatures'});
  const original=(await ctx.query(next,'fields')).items;
  assert.equal(original.find(f=>f.name==='Release.Account').value,'RL-204');
  const signed=report.entries.filter(r=>r.integrity==='valid').sort((a,b)=>a.revision-b.revision);
  assert.equal(signed.length,2);
  assert.deepEqual(signed[0].fieldLocks,[{action:'Include',fields:['Release.Seal','Release.Account']}]);
  const views=[];
  for (const [i,entry] of signed.entries()) {
    const params={view:'signed-revision',reference:entry.reference,signedRevision:entry.revision,page:1};
    const view=await project(params);
    const expected=i?bytes:before;
    assert.equal(view.readOnly,true);
    assert.equal(view.sha256,sha(expected));
    assert.equal(view.end,expected.length);
    assert.ok(Buffer.from(view.image,'base64').length>200);
    writeFileSync(join(out,'revision-'+i+'.png'),Buffer.from(view.image,'base64'));
    const rev=(await ctx.send('document.status',{id:next})).revision;
    await assert.rejects(ctx.send('document.command',{id:next,revision:rev,
      signedRevision:view.signedRevision,command:{kind:'pdf.setMetadata',values:{Title:'forged'}}}),/只允许查看/);
    await assert.rejects(project({...params,signedRevision:entry.revision+1}),/verified/u);
    views.push({revision:view.signedRevision,sha:view.sha256,end:view.end,reference:view.reference});
  }
  assert.deepEqual(readFileSync(target),bytes);
  assert.deepEqual((await ctx.query(next,'fields')).items,original);
  save('field-lock',{name,views,locked:signed[0].fieldLocks,available:options.fields,verified});
}));

test('PDF-K-187 P1 and P3 enforce different object changes, including mixed commands',async()=>{
  const {openPdf2CertifiedAnnotationSession:certified,createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
  const {inspectPdfSignatures:inspect}=await engine('document/pdfSignatureInspection');
  const {pdfSigningTargets:targets}=await engine('editing/pdfSigning');
  const p1='comparison-30-certified-no-changes.pdf';
  const name='arlington-certified-annotations/pdf20-certified-release-inspection.pdf';
  const bytes=sample(name);
  const trust={trustAnchors:[sample('arlington-certified-annotations/fixture-signing-root.pem').toString('utf8')]};
  const strict=sample(p1);
  assert.throws(()=>open(p1,strict),/Signed PDF editing is blocked/);
  assert.equal(await certified(p1,strict,{trustAnchors:[sample('test-30-signature-root.pem').toString()]}),undefined);
  assert.equal((await targets(strict)).fields.length,0);
  const info=await inspect(parse(strict).model,{includeValidationEvidence:false});
  assert.ok(info.entries.some(e=>e.permission===1 && e.integrity==='valid'));
  assert.equal(await certified(name,bytes,{trustAnchors:[]}),undefined);
  const doc=await certified(name,bytes,trust);
  assert.ok(doc?.certifiedAnnotationsOnly);
  const initial=doc.ast();
  const target=read(initial,{scope:'text',page:1}).items[0].editTarget;
  const ink={operation:'addInkAnnotation',pageNumber:1,inkList:[[308,121,329,159,347,144,386,198,431,149]],width:6,
    color:[.86,.095,.16],text:'Gate review'};
  await setup(async ctx=>{
    const path=join(ctx.project,p1);
    writeFileSync(path,strict);
    const {id}=await ctx.send('document.open',{path,editor:true});
    const status=()=>ctx.send('document.status',{id});
    const before=await status();
    await assert.rejects(ctx.send('document.mode',{id,edit:true}),/仅可预览/);
    const [row]=(await ctx.query(id,'text',{page:1})).items;
    const names=(await ctx.query(id,'fields')).items.map(f=>f.name);
    assert.ok(names.includes('OperationsApproval'));
    const denied=[];
    for(const edit of [ink,{operation:'replaceText',pageNumber:1,target:row.editTarget,text:'Updated'},
        {operation:'setFormFieldValue',fieldName:'OperationsApproval',value:'test'}]) {
      await assert.rejects(ctx.send('document.pdfEdit',{id,revision:before.revision,edit}),e=>{
        assert.match(e.message,/只读/);
        denied.push({operation:edit.operation,reason:e.message});return true;
      });
      assert.deepEqual(await status(),before);
      assert.deepEqual(readFileSync(path),strict);
    }
    await ctx.send('document.discard',{id});
    save('certified-no-changes',{p1,names,denied,source:sha(strict),result:sha(readFileSync(path))});
  });
  const legacy=({operation,...args})=>({kind:'pdf.'+operation,...args});
  const invalid=[{operation:'replaceText',pageNumber:1,target,text:'Changed release'},
    {operation:'setFormFieldValue',fieldName:'Inspection certification',value:'yes'},
    {operation:'setMetadata',values:{Title:'backdoor'}}];
  for(const edit of invalid) {
    for(const command of [edit,legacy(edit),{operation:'batch',edits:[ink,edit]},{kind:'document.batch',commands:[legacy(ink),legacy(edit)]}]) {
      assert.throws(()=>doc.apply(command),/认证签名/);
      assert.equal(doc.ast(),initial);
    }
  }
  assert.ok(doc.apply(ink).changed);
  doc.undo();
  assert.deepEqual(Buffer.from(doc.serialize()),bytes);
  doc.redo();
  const file=join(out,'certified-review.pdf');
  writeFileSync(file,doc.save());
  doc.close();
  const signed=readFileSync(file);
  assert.ok(signed.subarray(0,bytes.length).equals(bytes));
  const after=await certified(name,signed,trust);
  assert.ok(after?.certifiedAnnotationsOnly);
  const inspected=await inspect(after.ast().model,{...trust,includeValidationEvidence:false});
  const row=inspected.entries.find(e=>e.permission===3);
  assert.equal(row.integrity,'valid');
  assert.equal(row.trust,'trusted');
  assert.equal(row.changeScope.status,'permitted-annotations');
  assert.ok(read(after.ast(),{scope:'annotations'}).items.some(i=>i.annotation.contents==='Gate review'));
  after.close();
  const receipt=check(file)['certified-review.pdf'];
  assert.equal(receipt.signatures[0].end,bytes.length);
  save('certified',{name,p1,allowed:row.changeScope,integrity:row.integrity,trust:row.trust,receipt,denied:12});
});

test('PDF-KD-016 30 exposes independent eligible signature fields and filters locks and mandatory seeds',()=>setup(async ctx=>{
  const {applyPdfDocumentAstMutation:mutate}=await engine('document/pdfDocumentAst');
  const {pdfDict:dict,pdfName:name,pdfRef:ref}=await engine('editing/pdfSessionMutationValues');
  const source=sample(fixture),document=parse(source),target=ref(14,0);
  const field=document.model.resolve(target);
  const checks=[];
  const inspect=async(file,bytes,expected)=>{
    const path=join(ctx.project,file);
    writeFileSync(path,bytes);
    const {id}=await ctx.send('document.open',{path,editor:true});
    const status=()=>ctx.send('document.status',{id});
    const before=await status();
    const targets=await ctx.send('document.pdfSigningTargets',{id,revision:before.revision});
    assert.deepEqual(targets.fields.map(n=>n.id),expected);
    assert.equal(targets.source.sha256,sha(bytes));
    assert.deepEqual(readFileSync(path),bytes);
    assert.deepEqual(await status(),before);
    writeFileSync(join(out,file),bytes);
    checks.push({file,targets});
  };
  await inspect('30-before.pdf',source,['field:12:0','field:14:0']);
  for(const [file,values] of [
    ['30-read-only.pdf',{Ff:1}],
    ['30-required-filter.pdf',{SV:dict({Type:name('SV'),Ff:1,Filter:name('UnsupportedSigner')})}],
  ]){
    const candidate=mutate(document,{objects:[{ref:target,value:dict({...field.entries,...values})}]});
    await inspect(file,compile(candidate),['field:12:0']);
  }
  save('KD-016',{fixture,original:sha(source),checks});
}));
