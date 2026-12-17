import test from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync,existsSync,unlinkSync} from 'node:fs';
import {join} from 'node:path';
import {engine,sample,setup,save,sha} from './pdf-core-runtime.mjs';

const input='pdf-04-annotations-and-attachment.pdf';
const stamp='pdf-30-signature-fields-and-appearances.pdf';
const userPassword='restricted-read-test',ownerPassword='restricted-owner-test';
async function protect(ctx,id,name,permissions) {
  const path=join(ctx.project,name+'.pdf');
  await ctx.send('document.pdfProtect',{id,path,method:'password',permissions,userPassword,ownerPassword,
    encryptMetadata:true,revision:(await ctx.send('document.status',{id})).revision});
  return path;
}

test('PDF-K-033/181 separate local assistive reading, printing and agent extraction by source, file and session',()=>setup(async ctx=>{
  const {send,tool,open,query}=ctx;
  const source=await open(input);
  const resource=(await query(source.id,'attachments')).items[0].resourceId;
  const all=[];
  for (const [key,permissions] of [['low',['print']],['none',[]],['high',['print','printHigh']],['copy',['copy','form','annotations','assembly','content']]]) {
    const path=await protect(ctx,source.id,key,permissions);
    const digest=sha(readFileSync(path));
    const copy=permissions.includes('copy');
    await assert.rejects(send('document.open',{path,editor:true,password:'wrong'}),{code:'pdf-password-required'});
    const {id}=await send('document.open',{path,editor:true,password:userPassword});
    const status=()=>send('document.status',{id});
    const before=await status();
    const project=async args=>(await send('document.preview',{id,...args})).content;
    const {access,policy}=await project({view:'security',policy:true});
    assert.equal(policy.source,'authorized-session-required');
    assert.equal(policy.file,'user');
    assert.equal(policy.mode,'read-only');
    assert.deepEqual(policy.actions,{open:true,display:true,copy,assistive:true,agentRead:copy,extract:copy,
      editContent:false,annotate:false,fill:false,assemble:false,reorder:false,
      print:permissions.includes('print'),printHigh:permissions.includes('printHigh'),sign:'denied'});
    assert.equal(access.modify,copy);
    const page=await project({page:1}), assist=await project({view:'pdf-accessible-page',page:1});
    assert.deepEqual(assist.astRevision,page.astRevision);
    assert.ok(assist.pages[0].textItems.some(t=>t.text==='NORTH BAY FIELD TEST'));
    assert.equal(page.pages[0].textItems.length>0,copy);
    assert.doesNotMatch(JSON.stringify(assist),/editTarget|embedded-file:|renderResources|streamId|password|fixture-reading.csv/iu);
    await assert.rejects(project({view:'pdf-accessible-page',page:0}),/页码/);
    if (policy.actions.print) {
      const printed=await project({page:1,print:true});
      assert.equal(printed.pages.length,1);
      assert.equal(printed.pdfAccess.printHigh,policy.actions.printHigh);
      assert.equal(printed.pages[0].textItems.length,0);
    } else await assert.rejects(project({page:1,print:true}),/打印/);
    const rejected=[];
    const deny=async (name,run,reason=/权限|不允许|未授权|只读|编辑|保护|密码|授权|拷贝|限制|复制|读取|permission|protected|encrypted|read.only/iu)=>{
      await assert.rejects(run(),error=>{
        assert.doesNotMatch(error.message,/NORTH BAY|fixture-reading.csv|FIELD TEST/);
        rejected.push({name,reason:error.message});
        return reason.test(error.message);
      });
    };
    if (!copy) {
      for(const scope of ['overview','page','text','objects','annotations','fields','attachments','signatures','layers','paragraphs','tables','search','outline','diagnostics','compilation']) {
        await deny(scope,()=>query(id,scope,scope==='page'?{page:1}:scope==='search'?{query:'BAY'}:{}));
      }
      await deny('default',()=>tool('document_read',{id}));
      await deny('render',()=>tool('document_render',{id,page:1}));
      for (const view of ['text','page-copy','page-image','form-data','annotation-data','scan-export','pdf-image-export','pdf-docx-conversion'])
        await deny(view,()=>project({view,page:1,pages:[1]}));
      for (const item of [resource,'attachment-thumbnail:17:0:F','embedded-media:17:0:F','pdf-image:17:0'])
        await deny(item,()=>send('document.resource',{id,resource:item}));
    } else {
      assert.ok((await query(id,'text')).items.some(t=>t.text==='NORTH BAY FIELD TEST'));
      await assert.rejects(send('document.resource',{id,resource}),/附件引用已过期/u);
      const current=(await query(id,'attachments')).items[0].resourceId;
      assert.notEqual(current,resource);
      assert.ok((await send('document.resource',{id,resource:current})).base64);
    }
    const edits=[{operation:'moveAnnotation',pageNumber:1,annotationId:'annot:14:0',x:80,y:400},
      {operation:'deletePage',pageNumber:1}];
    for(const [actor,apply] of [['desktop',args=>send('document.pdfEdit',args)],['agent',args=>tool('document_edit',args)]]) {
      for (const edit of [...edits,{operation:'batch',edits}]) {
        await deny(actor+'-'+edit.operation,()=>apply({id,revision:before.revision,edit}));
      }
    }
    assert.deepEqual(await status(),before);
    assert.equal(sha(readFileSync(path)),digest);
    all.push({key,digest,permissions,policy,rejected,display:page.pages[0].textItems.length,assistive:assist.pages[0].textItems.length});
  }
  assert.deepEqual(readFileSync(source.path),sample(input));
  save('access',all);
}));

test('PDF-K-181 signing is unavailable for a protected approval field',()=>setup(async ctx=>{
  const source=await ctx.open(stamp);
  const path=await protect(ctx,source.id,'protected-sign',['form']);
  const {id}=await ctx.send('document.open',{path,editor:true,password:userPassword});
  const state=await ctx.send('document.status',{id});
  const {policy}= (await ctx.send('document.preview',{id,view:'security',policy:true})).content;
  assert.equal(policy.actions.sign,'denied');
  const args={id,revision:state.revision};
  const out=join(ctx.project,'should-not-sign.pdf');
  const blocked=await ctx.send('document.pdfSigningTargets',args);
  assert.deepEqual(blocked.fields,[]);
  assert.equal(blocked.canCertify,false);
  assert.equal(blocked.canTimestamp,false);
  const valid=await ctx.send('document.pdfSigningTargets',{id:source.id,revision:(await ctx.send('document.status',{id:source.id})).revision});
  const signer=process.env.MOKREW_TEST_SIGNING_DIR,pfx=join(ctx.project,'test-permissions.p12');
  const password='local-only-permissions-181';
  execFileSync(process.env.MOKREW_TEST_OPENSSL??'openssl',['pkcs12','-export','-in',join(signer,'fixture-signer.pem'),
    '-inkey',join(signer,'fixture-signer.key'),'-certfile',join(signer,'test-root.pem'),'-passout','pass:'+password,'-out',pfx]);
  const [cert]=await ctx.send('document.pdfSigningImport',{path:pfx,password});
  unlinkSync(pfx);
  await assert.rejects(ctx.send('document.pdfSign',{...args,sourceSha256:blocked.source.sha256,path:out,
    certificate:cert.id,password,kind:'approval',field:valid.fields[1].id}),/保护|加密|encrypted|password|permission/iu);
  save('denied-signature',{source:blocked.source,reason:blocked.reason,field:valid.fields[1].id});
  assert.equal(existsSync(out),false);
  assert.deepEqual(await ctx.send('document.status',{id}),state);
}));

test('PDF-K-181 revision two does not grant reading using the later accessibility bit',async()=>{
  const {summarizePdfAccess}=await engine('document/pdfDocumentAccess');
  const check=(revision,permissions)=>summarizePdfAccess({security:{revision,encrypted:true,permissions,
    decryption:{status:'authenticated',authenticatedAs:'user'}}}).assistive;
  assert.equal(check(2,512),false);
  assert.equal(check(3,512),true);
  assert.equal(check(3,0),false);
  assert.equal(check(2,16),true);
});
