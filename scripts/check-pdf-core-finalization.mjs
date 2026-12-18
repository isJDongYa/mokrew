import {approvalEdits,value} from './pdf-finalization-edits.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import {copyFileSync,existsSync,readFileSync,unlinkSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import {sample,save,setup,sha,out} from './pdf-core-runtime.mjs';

const source='pdf-31-control-room-signoff.pdf';
const pwd='temporary-local-pdf-approval';
const inspect=(...paths)=>JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`
source=open('scripts/check-pdf-core-outputs.py').read()
exec(source[:source.index('def text_redaction(')])
for given in sys.argv[4:]:
 path=Path(given)
 check_file(path)
 signatures(path)
 with pymupdf.open(path) as doc:
  evidence[path.name].update(fields=[(w.field_name,w.field_type_string)for p in doc for w in p.widgets()],
    notes=[a.type[1]for p in doc for a in p.annots()],
    text=doc[0].get_text(),pixels=[sha(p.get_pixmap().samples)for p in doc])
print(json.dumps(evidence))`,process.argv[2],out,out,...paths],{encoding:'utf8'}));
async function signer(ctx){
  const dir=process.env.MOKREW_TEST_SIGNING_DIR;
  const key=join(ctx.project,'qa.p12');
  execFileSync(process.env.MOKREW_TEST_OPENSSL??'openssl',['pkcs12','-export','-inkey',join(dir,'fixture-signer.key'),
    '-in',join(dir,'fixture-signer.pem'),'-certfile',join(dir,'test-root.pem'),'-out',key,'-passout','pass:'+pwd]);
  try{return (await ctx.send('document.pdfSigningImport',{path:key,password:pwd}))[0]}finally{unlinkSync(key)}
}
test('PDF-K-LOCAL-027 stage only selected fields and notes, preserve editability, verify signed copy independently',()=>setup(async ctx=>{
  const {open,send,project,query}=ctx;
  const {id,path}=await open(source);
  const status=id=>send('document.status',{id});
  const apply=async(id,edit)=>send('document.pdfEdit',{id,revision:(await status(id)).revision,edit});
  const review=async(id,plan)=>(await send('document.preview',{id,view:'finalization-review',plan})).content;
  const write=async(id,name,plan,options={})=>send('document.save',{id,revision:(await status(id)).revision,
    copy:'pdf-finalized',confirmed:true,path:join(project,name),plan,...options});
  await apply(id,{operation:'batch',edits:approvalEdits});
  const inventory=await review(id);
  assert.equal(inventory.fields.length,5);assert.equal(inventory.signed,false);
  assert.equal(inventory.fields.filter(f=>f.type==='Sig'&&!f.selectable).length,3);
  await send('document.command',{id,direction:'undo'});
  assert.equal((await review(id)).fields.length,3);
  await send('document.command',{id,direction:'redo'});
  assert.equal((await review(id)).annotations.length,2);
  assert.equal(sha(readFileSync(path)),sha(sample(source)));
  await send('document.save',{id});
  await send('document.discard',{id});
  const fresh=await send('document.open',{path,editor:true});
  await send('document.mode',{id:fresh.id,edit:true});
  const baseline=await status(fresh.id);
  const {documentId,revision,digest,fields,annotations}=await review(fresh.id);
  const plan={policy:'flatten',documentId,revision,digest,
    fieldIds:[fields.find(f=>f.name==='Released').id],annotationIds:[annotations.find(a=>a.subtype==='Square').id]};
  const rejected=[];
  for(const [spec,opts] of [[plan,{confirmed:false}],[{...plan,revision:revision+1}],[{...plan,fieldIds:['missing']}],
    [{...plan,fieldIds:[fields.find(f=>f.type==='Sig').id]}],[plan,{path}],[plan,{replaceVersion:digest}]]){
    await assert.rejects(write(fresh.id,'prohibited.pdf',spec,opts),e=>{rejected.push(e.message);return true});
    assert.ok(!existsSync(join(project,'prohibited.pdf')));
    assert.deepEqual(await status(fresh.id),baseline);
  }
  const report=await review(fresh.id,plan);
  assert.equal(report.after.fields.length,4);
  assert.deepEqual(report.after.annotations.map(a=>a.subtype),['Text']);
  assert.deepEqual(await status(fresh.id),baseline);
  assert.equal(sha(readFileSync(path)),digest);
  const result=await write(fresh.id,'release.pdf',plan);
  await assert.rejects(write(fresh.id,'release.pdf',plan),/已存在/u);
  assert.equal(sha(readFileSync(result.path)),result.version);
  assert.deepEqual(await status(fresh.id),baseline);
  const copy=await send('document.open',{path:result.path,editor:true});
  await send('document.mode',{id:copy.id,edit:true});
  const retained=await review(copy.id);
  assert.equal(retained.fields.find(f=>f.name==='Released'),undefined);
  assert.equal(retained.fields.find(f=>f.name==='Further notes').readOnly,false);
  assert.equal(retained.annotations[0].subtype,'Text');
  const contents=async id=>(await query(id,'annotations',{page:2})).items.find(a=>a.annotation.subtype==='Text').annotation.contents;
  const changed=async (id,applied)=>{
    assert.equal((await query(id,'fields')).items.find(f=>f.name==='Further notes').value,applied?'still editable':'review later');
    assert.equal(await contents(id),applied?'Later note':'Retain note');
  };
  await changed(copy.id,false);
  await apply(copy.id,{operation:'batch',edits:[value('Further notes','still editable'),
    {operation:'updateTextAnnotation',pageNumber:2,annotationId:retained.annotations[0].id,text:'Later note'}]});
  await changed(copy.id,true);
  await send('document.command',{id:copy.id,direction:'undo'});await changed(copy.id,false);
  await send('document.command',{id:copy.id,direction:'redo'});await changed(copy.id,true);
  await send('document.save',{id:copy.id});
  await send('document.discard',{id:copy.id});
  const after=await send('document.open',{path:result.path,editor:true});
  await changed(after.id,true);
  await changed(fresh.id,false);
  const candidate=await write(fresh.id,'proof.pdf',plan);
  const targets=await send('document.pdfSigningTargets',{id:fresh.id,revision:baseline.revision});
  const cert=await signer(ctx);
  const signedPath=join(project,'signed.pdf');
  await send('document.pdfSign',{id:fresh.id,revision:baseline.revision,sourceSha256:targets.source.sha256,
    certificate:cert.id,password:pwd,kind:'approval',field:targets.fields.find(f=>f.label==='Electrical approval').id,
    path:signedPath,reason:'Local finalization test'});
  const signed=await send('document.open',{path:signedPath,editor:true});
  const snap=await review(signed.id);
  assert.ok(snap.signed);
  assert.equal(snap.fields.length,5);
  assert.equal(snap.annotations.length,2);
  assert.ok(snap.annotations.every(a=>!a.selectable)&&snap.fields.every(f=>!f.selectable));
  const preserve={documentId:snap.documentId,revision:snap.revision,digest:snap.digest,fieldIds:[],annotationIds:[],policy:'preserve-signatures'};
  await assert.rejects(write(signed.id,'unsafe.pdf',{...preserve,policy:'flatten'}),/签名/u);
  assert.ok(!existsSync(join(project,'unsafe.pdf')));
  const preserved=await write(signed.id,'preserved.pdf',preserve);
  assert.deepEqual(readFileSync(signedPath),readFileSync(preserved.path));
  const external=inspect(path,candidate.path,signedPath,preserved.path);
  assert.deepEqual(external['proof.pdf'].pixels,external[source].pixels);
  assert.equal(external['proof.pdf'].signatures.length,0);
  assert.deepEqual(external['proof.pdf'].notes,['Text']);
  assert.match(external['proof.pdf'].text,/FINAL 31/u);
  assert.equal(external['proof.pdf'].fields.length,4);
  assert.equal(external['signed.pdf'].signatures.length,1);
  assert.deepEqual(external['signed.pdf'].signatures,external['preserved.pdf'].signatures);
  for(const [label,input] of [['original-31',path],['frozen',candidate.path],['signed',signedPath],['preserved',preserved.path],['later-edit',result.path]])
    copyFileSync(input,join(out,label+'.pdf'));
  assert.equal(sha(readFileSync(path)),digest);
  save('finalization',{inventory,plan,report,rejected,retained,snap,preserve,external});
}));
