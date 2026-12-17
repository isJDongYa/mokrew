import {test,after} from 'node:test';
import assert from 'node:assert/strict';
import {registerHooks} from 'node:module';
import {execFileSync} from 'node:child_process';
import {existsSync,readFileSync,writeFileSync,unlinkSync,readdirSync} from 'node:fs';
import {join} from 'node:path';

// Count the real writer entries, and permit an isolated short-reservation test.
const probe=Symbol.for('mokrew.verify.pdf.query.revisions');
const counts={compile:0,materialize:0,serialize:0};
const observation=globalThis[probe]={counts};
const hooks=registerHooks({load(url,context,next){
  const result=next(url,context);
  if(result.format!=='module')return result;
  const wrapper='globalThis[Symbol.for("mokrew.verify.pdf.query.revisions")]';
  if(url.endsWith('/growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentCompiler.js')){
    let source=Buffer.from(result.source).toString();
    for(const name in counts) {
      const fn='export function '+name+'PdfDocumentAst(';
      assert.equal(source.split(fn).length,2);
      const index=source.indexOf(') {',source.indexOf(fn))+3;
      assert.ok(index>2);
      source=source.slice(0,index)+wrapper+'.counts.'+name+'++;'+source.slice(index);
    }
    return {...result,source};
  }
  if(url.endsWith('/growth.document.pdf/dist/engine/pdfRuntime/editing/pdfSigning.js')){
    const source=Buffer.from(result.source).toString(),match='const capacity = material.chain.reduce(';
    assert.equal(source.split(match).length,2);
    return {...result,source:source.replace(match,'const capacity = '+wrapper+'.reservation ?? material.chain.reduce(')};
  }
  return result;
}});
after(()=>{delete globalThis[probe];hooks.deregister()});
const {setup,out,parse,engine,sample,sha,save}=await import('./pdf-core-runtime.mjs');
const signer=process.env.MOKREW_TEST_SIGNING_DIR,openssl=process.env.MOKREW_TEST_OPENSSL??'openssl';
const password='local-fixture-only-185';
const fixture='pdf-31-control-room-signoff.pdf';
const tagged='pdf-08-tagged-incremental.pdf';
const photo='pdf-57-canal-shared-image-occurrences.pdf';
const archive='pdf-33-offline-signature-validation.pdf';
const restricted='pdf-34-calibration-packet-protection.pdf';
const status=(ctx,id)=>ctx.send('document.status',{id});
const version=async(ctx,id)=>(await status(ctx,id)).revision;
async function identity(ctx) {
  const pfx=join(ctx.project,'test-identity.p12');
  execFileSync(openssl,['pkcs12','-export','-in',join(signer,'fixture-signer.pem'),
    '-inkey',join(signer,'fixture-signer.key'),'-certfile',join(signer,'test-root.pem'),'-passout','pass:'+password,'-out',pfx]);
  try {
    const [cert]=await ctx.send('document.pdfSigningImport',{path:pfx,password});
    return cert.id;
  } finally {unlinkSync(pfx)}
}

async function protectedFile(ctx) {
  const path=join(ctx.project,'restricted.pdf');
  writeFileSync(path,sample(restricted));
  return (await ctx.send('document.open',{path,editor:true,password:'synthetic-reader-34'})).id;
}

async function readSeries(ctx,id,scope,options,foreign) {
  const key=scope==='compilation'?'objects':'items';
  const source=await ctx.query(id,scope,options);
  const expected=source[key],actual=[];
  assert.equal(source.total,expected.length);
  assert.equal(source.origin.id,id);
  assert.equal(source.origin.revision,await version(ctx,id));
  let cursor;
  do {
    const part=await ctx.query(id,scope,{...options,limit:1,...(cursor?{cursor}:{})});
    assert.equal(part.documentId,source.documentId);
    assert.equal(part.revision,source.revision);
    assert.equal(part.snapshot,source.snapshot);
    assert.ok(part[key].length<=1);
    actual.push(...part[key]);
    assert.ok(actual.length<=source.total);
    if(part.nextCursor) {
      assert.equal(part[key].length,1);
      assert.notEqual(part.nextCursor,cursor);
      if(!cursor)await assert.rejects(ctx.query(foreign,scope,{...options,limit:1,cursor:part.nextCursor}),/游标/u);
    }
    cursor=part.nextCursor;
  } while(cursor);
  assert.deepEqual(actual,expected);
  const wrong=(await ctx.query(foreign,'overview')).snapshot;
  await assert.rejects(ctx.query(id,scope,{...options,snapshot:wrong}),/快照/u);
  return source;
}

test('PDF-KQ-022/004 paged plans never call a writer and clipped streams always retain exact source boundaries',()=>setup(async ctx=>{
  const {id,path}=await ctx.open(tagged),other=await ctx.open(photo);
  const locked=await protectedFile(ctx);
  await assert.rejects(ctx.query(locked,'compilation'),/权限/u);
  const initial=await ctx.query(id,'compilation');
  assert.equal(initial.strategy,'original');
  assert.equal(initial.total,0);
  for(const [pageNumber,rotation] of [[1,270],[2,180]]) {
    await ctx.tool('document_edit',{id,revision:await version(ctx,id),edit:{operation:'setPageGeometry',pageNumber,rotation}});
  }
  const before={...counts},state=await status(ctx,id),files=readdirSync(ctx.project).sort();
  await assert.rejects(ctx.query(id,'compilation',{snapshot:initial.snapshot}),/快照/u);
  const plan=await readSeries(ctx,id,'compilation',{},other.id);
  assert.equal(plan.strategy,'incremental');
  assert.equal(plan.canCompile,true);
  assert.equal(plan.preservePrefix,true);
  assert.equal(plan.sourceBytes,sample(tagged).length);
  assert.deepEqual(plan.objects.map(e=>e.key),['3 0','8 0']);
  const inventory=await readSeries(ctx,id,'compilation',{inventory:true,mode:'incremental'},other.id);
  assert.equal(inventory.total,21);
  assert.deepEqual(inventory.objects.filter(e=>e.disposition==='encode').map(e=>e.key),['3 0','8 0']);
  assert.equal(inventory.objects.filter(e=>e.disposition==='reuse').length,19);
  const rewrite=await readSeries(ctx,id,'compilation',{inventory:true,mode:'full'},other.id);
  assert.equal(rewrite.strategy,'full');
  assert.equal(rewrite.preservePrefix,false);
  assert.ok(rewrite.objects.some(e=>e.disposition==='encode'));
  const after={...counts};
  assert.deepEqual(after,before);
  assert.deepEqual(await status(ctx,id),state);
  assert.deepEqual(readdirSync(ctx.project).sort(),files);
  assert.deepEqual(readFileSync(path),sample(tagged));
  await ctx.send('document.command',{id,direction:'undo'});
  assert.deepEqual((await ctx.query(id,'compilation')).objects.map(e=>e.key),['3 0']);
  await ctx.send('document.command',{id,direction:'redo'});
  assert.deepEqual((await ctx.query(id,'compilation')).objects,plan.objects);
  await ctx.send('document.save',{id});
  assert.ok(counts.compile>after.compile);
  await ctx.send('document.discard',{id});
  const disk=readFileSync(path),fresh=await ctx.send('document.open',{path,editor:true});
  assert.deepEqual(disk.subarray(0,plan.sourceBytes),sample(tagged));
  assert.deepEqual([1,2].map(n=>parse(disk).model.getPageTree().pages[n-1].rotation),[270,180]);
  const saved=await ctx.query(fresh.id,'compilation');
  assert.equal(saved.total,0);
  assert.equal(saved.strategy,'original');
  const latest=parse(disk).model.xref.revisions[0];
  const changed=[...latest.sections[0].entries].filter(([,entry])=>entry.kind!=='free').map(([key])=>key);
  assert.deepEqual(changed.sort(),['3 0','8 0']);
  writeFileSync(join(out,'planned.pdf'),disk);
  save('plans',{input:sha(sample(tagged)),output:sha(disk),before,after,afterSave:{...counts},initial,plan,inventory,rewrite,saved,changed});

  const source=sample(photo),segments=[];
  let cursor;
  const joined=[];
  do {
    const response=await ctx.query(other.id,'object',{objectNumber:7,path:['data'],limit:100,maxBytes:1200,...(cursor?{cursor}:{})});
    const {items,source:bytes}=response.section;
    assert.equal(bytes.start,joined.length);
    assert.equal(bytes.end,bytes.start+items.length);
    assert.equal(bytes.fileSpan.end-bytes.fileSpan.start,items.length);
    assert.deepEqual(Buffer.from(items),source.subarray(bytes.fileSpan.start,bytes.fileSpan.end));
    joined.push(...items);
    segments.push({count:items.length,reason:response.reason,bytes});
    cursor=response.nextCursor;
    assert.ok(segments.length<=116);
  }while(cursor);
  assert.equal(segments[0].reason,'byte-limit');
  assert.equal(joined.length,116);
  assert.deepEqual(Buffer.from(joined),source.subarray(906,1022));
  save('segments',{input:sha(source),segments});
}));

async function sign(ctx,id,certificate,kind,index=0) {
  const revision=await version(ctx,id);
  const available=await ctx.send('document.pdfSigningTargets',{id,revision});
  assert.equal(available.fields[index].label,kind==='certification'?'Operations certification':'Electrical approval');
  const path=join(ctx.project,kind+'.pdf');
  await ctx.send('document.pdfSign',{id,revision,sourceSha256:available.source.sha256,path,certificate,password,
    kind,reason:kind==='certification'?'Test certification':'Test approval',
    field:available.fields[index].id,...(kind==='certification'?{permission:2}:{})});
  const bytes=readFileSync(path);
  if(index===0) writeFileSync(join(out,kind+'.pdf'),bytes);
  return {id:(await ctx.send('document.open',{path,editor:true})).id,path,bytes};
}

async function projection(ctx,id,request) {
  const revision=await version(ctx,id);
  const run=(version,signal)=>ctx.runtime.dispatch('document.preview',{workspace:ctx.workspace,id,revision:version,...request},signal);
  await assert.rejects(run(revision+1),/当前 PDF 版本|过期/u);
  const cancel=new AbortController();
  cancel.abort();
  await assert.rejects(run(revision,cancel.signal),/abort|取消/iu);
  const {document,content}=await run(revision);
  assert.equal(document.id,id);
  assert.equal(document.revision,revision);
  return content;
}

async function historical(ctx,id,entry,bytes,label) {
  const request={view:'signed-revision',reference:entry.reference,signedRevision:entry.revision,page:1};
  const view=await projection(ctx,id,request);
  assert.equal(view.readOnly,true);
  assert.equal(view.sha256,sha(bytes));
  assert.equal(view.end,bytes.length);
  assert.ok(Buffer.from(view.image,'base64').length>200);
  assert.doesNotMatch(JSON.stringify(view),/"(?:editTarget|editTargets|blockTarget|replacementTarget)":/u);
  writeFileSync(join(out,label+'.png'),Buffer.from(view.image,'base64'));
  writeFileSync(join(out,label+'.pdf'),bytes);
  const revision=await version(ctx,id);
  await assert.rejects(ctx.send('document.command',{id,revision,signedRevision:view.signedRevision,
    command:{kind:'pdf.setMetadata',values:{Title:'alter view'}}}),/只允许查看/u);
  await assert.rejects(ctx.send('document.preview',{id,revision,...request,signedRevision:entry.revision+1}),/verified/u);
  assert.equal(await version(ctx,id),revision);
  return {revision:view.signedRevision,length:view.end,hash:view.sha256,reference:view.reference,page:view.page,
    readOnly:view.readOnly,staleRejected:true,cancelled:true,editRejected:true};
}
function checkCms(bytes,row,valid=true,prefix='') {
  const [start,left,right,length]=row.byteRange,end=right+length;
  assert.equal(start,0);
  assert.ok(left>0 && right>left && length>0 && end<=bytes.length);
  assert.equal(bytes[left],60);
  assert.equal(bytes[right-1],62);
  assert.ok(/\/Contents\s*$/u.test(bytes.subarray(left-13,left).toString('ascii')));
  const encoded=bytes.subarray(left+1,right-1).toString('ascii');
  assert.match(encoded,/^(?:[\da-f]{2})+$/iu);
  const covered=Buffer.concat([bytes.subarray(0,left),bytes.subarray(right,end)]);
  const path=join(out,prefix+'covered-'+(valid?'valid':'invalid')+'-'+row.revision+'.bin');
  writeFileSync(path,covered);
  const verify=()=>execFileSync(openssl,['cms','-verify','-binary','-inform','DER','-content',path,'-noverify','-out','/dev/null'],
    {input:Buffer.from(encoded,'hex'),stdio:'pipe'});
  if(valid)verify();
  else assert.throws(verify,/verification failure|content verify error/iu);
  return {revision:row.revision,reference:row.reference,range:row.byteRange,end,covered:sha(covered),integrity:valid,
    verifier:'OpenSSL CMS detached content without trust evaluation'};
}

test('PDF-KQ-016/KV1-013/S05-007..011 inspect two independent signed revisions, staged capacity and actual protected bytes',()=>setup(async ctx=>{
  const origin=await ctx.open(fixture);
  const certificate=await identity(ctx);
  const source=sample(fixture),start=await status(ctx,origin.id);
  const prior=await ctx.query(origin.id,'signatures');
  assert.ok(prior.items.every(row=>row.integrity==='unsigned'));
  const baseline=readdirSync(ctx.project).sort();
  observation.reservation=64;
  try {
    await assert.rejects(sign(ctx,origin.id,certificate,'certification'),/reserved PDF signature space/u);
  } finally {delete observation.reservation}
  assert.deepEqual(readdirSync(ctx.project).sort(),baseline);
  assert.equal(existsSync(join(ctx.project,'certification.pdf')),false);
  assert.deepEqual(readFileSync(origin.path),source);
  assert.deepEqual(await status(ctx,origin.id),start);
  save('overflow',{reservation:64,rejected:true,directoryUnchanged:true,sessionUnchanged:true,source:sha(source)});
  const first=await sign(ctx,origin.id,certificate,'certification');
  assert.deepEqual(first.bytes.subarray(0,source.length),source);
  assert.equal(parse(source).source.effectiveVersion,'1.3');
  const declared=parse(first.bytes).source;
  assert.deepEqual([declared.headerVersion,declared.catalogVersion,declared.effectiveVersion],['1.3','1.7','1.7']);
  assert.ok(declared.extensions.some(e=>e.prefix==='ESIC' && e.baseVersion==='1.7' && e.level===2 && e.versionMatches));
  const signed=await ctx.query(first.id,'signatures');
  assert.equal(signed.items[0].permission,2);
  assert.equal(signed.items[0].changeScope.status,'unchanged');
  assert.equal(signed.items[0].integrity,'valid');
  assert.equal(signed.items[0].trust,'untrusted');
  const initialCms=checkCms(first.bytes,signed.items[0]);
  assert.equal(initialCms.end,first.bytes.length);
  const edit={operation:'setPageGeometry',pageNumber:1,rotation:90};
  const initial=await status(ctx,first.id);
  await assert.rejects(ctx.tool('document_edit',{id:first.id,revision:initial.revision,edit}),/当前文档仅可预览，原生编辑不可用/u);
  assert.deepEqual(await status(ctx,first.id),initial);
  assert.deepEqual(readFileSync(first.path),first.bytes);

  // An independently constructed non-conforming revision must not be
  // confused with the authorised approval below. Never replace the source.
  const {applyPdfDocumentAstMutation,compilePdfDocumentAst}=await engine('document/pdfDocumentAst');
  const base=parse(first.bytes),page=base.model.getPageTree().pages[0];
  const candidate=applyPdfDocumentAstMutation(base,{objects:[{
    ref:page.pageRef,value:{kind:'dict',entries:{...page.dict.entries,Rotate:90}},
  }]});
  const forbidden=compilePdfDocumentAst(candidate);
  assert.deepEqual(forbidden.subarray(0,first.bytes.length),first.bytes);
  const negative=join(ctx.project,'forbidden.pdf');
  writeFileSync(negative,forbidden);
  writeFileSync(join(out,'forbidden.pdf'),forbidden);
  const wrongPage=(await ctx.tool('document_read',{path:negative,pdf:{scope:'signatures'}})).content.items[0];
  assert.deepEqual(checkCms(forbidden,wrongPage),initialCms);
  assert.deepEqual([wrongPage.permission,wrongPage.integrity,wrongPage.changeScope],
    [2,'valid',{status:'forbidden-page-content',pages:[1]}]);
  save('forbidden',{source:sha(first.bytes),revision:sha(forbidden),permission:wrongPage.permission,
    scope:wrongPage.changeScope,integrity:wrongPage.integrity});

  const second=await sign(ctx,first.id,certificate,'approval');
  assert.deepEqual(second.bytes.subarray(0,first.bytes.length),first.bytes);
  assert.deepEqual(parse(second.bytes).source.extensions,declared.extensions);
  save('declarations',{before:parse(source).source,certified:declared,approved:parse(second.bytes).source});
  const locked=await protectedFile(ctx);
  await assert.rejects(ctx.query(locked,'signatures'),/权限/u);
  await assert.rejects(ctx.query(second.id,'signatures',{snapshot:signed.snapshot}),/快照/u);
  const report=await readSeries(ctx,second.id,'signatures',{},first.id);
  const signedFile=(await ctx.tool('document_read',{path:second.path,pdf:{scope:'signatures'}})).content;
  assert.equal(report.source.sha256,sha(second.bytes));
  assert.equal(report.network,'offline');
  assert.equal(report.revisions,3);
  assert.deepEqual(signedFile.items,report.items);
  const shown=await projection(ctx,second.id,{view:'signatures'});
  assert.deepEqual(JSON.parse(JSON.stringify(shown.entries)),report.items);
  const [one,two,empty]=report.items;
  assert.deepEqual([one.kind,one.revision,one.laterRevisions,one.permission],['certification',2,1,2]);
  assert.deepEqual([two.kind,two.revision,two.laterRevisions],['approval',3,0]);
  assert.equal(one.changeScope.status,'approval-signatures');
  assert.equal(empty.integrity,'unsigned');
  const {inspectPdfSignatures}=await engine('document/pdfSignatureInspection');
  const explicit=await inspectPdfSignatures(parse(second.bytes).baseModel,{trustAnchors:[readFileSync(join(signer,'test-root.pem'),'utf8')]});
  const history=[];
  for(const [i,row] of [one,two].entries()) {
    assert.equal(row.integrity,'valid');
    assert.equal(row.rangeStatus,'covered');
    assert.equal(row.trust,'untrusted');
    assert.equal(explicit.entries[i].integrity,'valid');
    assert.equal(explicit.entries[i].trust,'trusted');
    const bytes=i?second.bytes:first.bytes;
    const cms=checkCms(second.bytes,row);
    assert.equal(cms.end,bytes.length);
    if(!i)assert.deepEqual(cms,initialCms);
    history.push({cms,view:await historical(ctx,second.id,row,bytes,'revision-'+row.revision)});
  }
  const changed=Buffer.from(second.bytes),at=changed.indexOf('Test approval',first.bytes.length);
  assert.ok(at>=first.bytes.length && at<two.byteRange[1]);
  changed[at]^=32;
  assert.deepEqual(changed.subarray(0,first.bytes.length),first.bytes);
  const modified=join(ctx.project,'changed.pdf');
  writeFileSync(modified,changed);
  writeFileSync(join(out,'changed.pdf'),changed);
  const session=await ctx.send('document.open',{path:modified,editor:true});
  const altered=await ctx.query(session.id,'signatures');
  assert.deepEqual(altered.items.map(e=>e.integrity),['valid','invalid','unsigned']);
  assert.notEqual(altered.items[0].changeScope.status,'approval-signatures');
  const tamper=checkCms(changed,altered.items[1],false);
  assert.deepEqual(checkCms(changed,altered.items[0]),initialCms);
  for(const [file,bytes] of [[origin,source],[first,first.bytes],[second,second.bytes]])
    assert.deepEqual(readFileSync(file.path),bytes);
  save('signatures',{source:sha(source),first:sha(first.bytes),second:sha(second.bytes),signed,report,history,
    trustWithExplicitLocalRoot:explicit.entries.map(e=>e.trust),altered,at,tamper,protectedEditRejected:true,
    projection:{staleRejected:true,cancelled:true,entries:shown.entries}});
}));

test('PDF-KV1-014 only the covered source bytes are rendered in an isolated signed revision',()=>setup(async ctx=>{
  const path=join(ctx.project,archive);
  writeFileSync(path,sample(archive));
  const file={path,...await ctx.send('document.open',{path,editor:true})};
  const prior=await status(ctx,file.id);
  const report=await ctx.query(file.id,'signatures');
  const row=report.items.find(e=>e.revision===2);
  assert.equal(row.integrity,'valid');
  const end=row.byteRange[2]+row.byteRange[3];
  const bytes=sample(archive);
  assert.ok(end<bytes.length);
  const inspect=await historical(ctx,file.id,row,bytes.subarray(0,end),'archive-history');
  assert.deepEqual(await status(ctx,file.id),prior);
  assert.deepEqual(readFileSync(file.path),bytes);
  save('archive',{source:sha(bytes),coveredEnd:end,size:bytes.length,inspect});
}));

test('PDF-S05-012 an Include lock binds DispatchWitness while the unlocked field remains eligible only for approval',()=>setup(async ctx=>{
  const name='comparison-31-locked-dispatch-field.pdf';
  const origin=await ctx.open(name),certificate=await identity(ctx);
  const initial=await ctx.send('document.pdfSigningTargets',{id:origin.id,revision:await version(ctx,origin.id)});
  assert.equal(initial.canCertify,true);
  assert.deepEqual(initial.fields.map(f=>f.id),['field:14:0','field:16:0','field:19:0']);
  const opened=await sign(ctx,origin.id,certificate,'approval',1);
  const {id}=opened,revision=await version(ctx,id);
  const current=await ctx.send('document.pdfSigningTargets',{id,revision});
  assert.equal(current.canCertify,false);
  assert.deepEqual(current.fields.map(f=>f.id),['field:14:0']);
  const report=await ctx.query(id,'signatures'),locked=report.items.find(f=>f.name==='ElectricalApproval');
  assert.deepEqual(locked.fieldLocks,[{action:'Include',fields:['DispatchWitness']}]);
  const path=join(ctx.project,'permitted.pdf');
  const submit=(field,kind)=>ctx.send('document.pdfSign',{id,revision,sourceSha256:current.source.sha256,
    path,certificate,password,kind,field,...(kind==='certification'?{permission:2}:{})});
  for(const [field,kind] of [['field:19:0','approval'],['field:14:0','certification']]){
    await assert.rejects(submit(field,kind),/field|certification|lock|签名域|不允许|签署/iu);
    assert.equal(existsSync(path),false);
    assert.deepEqual(readFileSync(opened.path),opened.bytes);
  }
  await submit('field:14:0','approval');
  const bytes=readFileSync(path);
  assert.deepEqual(bytes.subarray(0,opened.bytes.length),opened.bytes);
  const final=(await ctx.tool('document_read',{path,pdf:{scope:'signatures'}})).content;
  assert.deepEqual(final.items.map(e=>[e.name,e.integrity]),
    [['OperationsCertification','valid'],['ElectricalApproval','valid'],['DispatchWitness','unsigned']]);
  const checks=final.items.filter(e=>e.integrity==='valid').map(row=>checkCms(bytes,row,true,'lock-'));
  assert.deepEqual(readFileSync(origin.path),sample(name));
  writeFileSync(join(out,'lock-only.pdf'),opened.bytes);
  writeFileSync(join(out,'lock-approved.pdf'),bytes);
  save('field-lock',{source:sha(sample(name)),first:sha(opened.bytes),second:sha(bytes),
    lock:locked.fieldLocks,allowed:current.fields,certify:current.canCertify,checks,final:final.items});
}));

test('PDF-S05-007 first-signature extension merge preserves siblings, refuses conflicts and leaves PDF 2.0 untouched',async()=>{
  const {applyPdfDocumentAstMutation,compilePdfDocumentAst}=await engine('document/pdfDocumentAst');
  const {pdfDict,pdfName}=await engine('editing/pdfSessionMutationValues');
  const {pdfSigningTargets}=await engine('editing/pdfSigning');
  const {pdfSigningPlan}=await engine('editing/pdfSigningPolicy');
  const base=parse(sample(fixture)),catalog=base.model.catalog;
  const source=(version,extensions)=>{
    const value=pdfDict({...catalog.entries,Version:pdfName(version),Extensions:pdfDict(extensions)});
    return compilePdfDocumentAst(applyPdfDocumentAstMutation(base,{objects:[{ref:base.model.trailer.entries.Root,value}]}));
  };
  const profile=level=>pdfDict({BaseVersion:pdfName('1.7'),ExtensionLevel:level});
  const other=profile(3);
  const input=source('1.7',{ADBE:other,ESIC:profile(1)});
  const prepared=await pdfSigningPlan(input);
  const updates=prepared.signingExtensions;
  assert.equal(updates.Version,undefined);
  assert.equal(updates.Extensions.entries.ESIC.entries.ExtensionLevel,2);
  assert.deepEqual(updates.Extensions.entries.ADBE,other);
  assert.equal(prepared.model.catalog.entries.Extensions.entries.ESIC.entries.ExtensionLevel,1);
  const declared=await pdfSigningPlan(source('1.7',{ADBE:other,ESIC:profile(2)}));
  assert.equal(declared.signingExtensions,undefined);
  const native=await pdfSigningPlan(source('2.0',{ADBE:other}));
  assert.equal(native.signingExtensions,undefined);
  const conflict=source('1.7',{ADBE:other,ESIC:profile(777)}),before=sha(conflict);
  const refused=await pdfSigningTargets(conflict);
  assert.deepEqual(refused.fields,[]);
  assert.match(refused.reason,/扩展声明/u);
  assert.equal(sha(conflict),before);
  save('extensions',{increment:updates,preservedExisting:declared.signingExtensions===undefined,
    nativePreserved:native.signingExtensions===undefined,refused,source:before});
});
