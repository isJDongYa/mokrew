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
import { exportTestIdentity } from './pdf-checks/support/identity.mjs';
import {copyFileSync,existsSync,mkdirSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {basename,join} from 'node:path';

const certified='comparison-38-certified-with-later-annotation.pdf';
const modified='comparison-30-modified-signed-bytes.pdf';
const changedContent='comparison-38-certified-with-later-page-content.pdf';
export const pdfSignedRevisionFixtures=[certified,modified];
export const pdfCertificationScopeFixtures=[certified,changedContent];
export const pdfStaticQualityFixtures=['arlington-static-signature-quality/pdf17-static-signature-quality.pdf'];
export const pdfCertificateSeedFixtures=['arlington-certificate-seed/pdf20-depot-certificate-seed-policy.pdf'];
export const pdfExplicitSigningPolicyFixtures=['arlington-v002-signature-policy/pdf20-inspection-signature-policy.pdf'];

export async function checkPdfExplicitSigningPolicyDesktop({ openOffice, activeDocument, host, until, evaluate, valueOf, ui,
  hit, shot, project, resize, passed, savedChecklistSamples }) {
  const file = basename(pdfExplicitSigningPolicyFixtures[0]);
  const savedName = 'pdf20-inspection-signature-policy-desktop-signed.pdf';
  const identityName = 'synthetic-policy-fixture.p12';
  const password = 'Synthetic mokrew desktop signing fixture';
  const signatureDialog = '.pdf-signatures-dialog[open]';
  const signing = '.pdf-signing-dialog[open]';
  const picker = '.path-picker[open]';
  const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const passField = label => 'input[aria-label=' + JSON.stringify(label) + ']';
  const save = button('保存签名副本');
  const approval = signing + ' ' + passField('我已核对并接受此签名策略');
  const commitment = signing + ' select[aria-label="承诺类型"]';
  const page = '.pdf-stage[data-page="1"] canvas.pdf-page';
  const address = ui(picker + ' .path-picker-toolbar input');
  async function chooseProject() {
    await until(() => evaluate('Boolean(' + address + ')'), 'open the signing path picker');
    await evaluate(`(() => { const field = ${address}; field.value = ${JSON.stringify(project)}; field.form.requestSubmit(); })()`);
    await until(() => evaluate(`${address}?.value === ${JSON.stringify(project)} &&
      Boolean(${ui(picker + ' .path-picker-list[aria-busy=false]')})`), 'show the fixture workspace in the picker');
  }
  await resize(1450, 940);
  await openOffice(file, page);
  await hit('open digital signatures', button('数字签名'));
  await hit('open the explicit policy signature setup', signatureDialog + ' ' + button('签署 PDF'));
  await until(() => evaluate(ui(signing + ' fieldset:not([hidden]) code') + '?.textContent==="1.3.6.1.4.1.32473.107.1"'),
    'show the policy OID from the signed field seed');
  assert.match(await evaluate(ui(signing + ' fieldset:not([hidden])') + '.textContent'), /SHA384 [0-9a-f]{96}/u);
  const beforeCancel=readFileSync(join(project,file));
  const current=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const status=await current();
  await shot('pdf-certificate-policy-before-cancel');
  await hit('cancel before selecting an identity',signing+' '+button('关闭'));
  await until(()=>evaluate('!'+ui(signing)),'leave the signer without a candidate');
  assert.deepEqual(await current(),status);
  assert.deepEqual(readFileSync(join(project,file)),beforeCancel);
  assert.equal(existsSync(join(project,savedName)),false);
  const unsigned=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'signatures'});
  assert.deepEqual(unsigned.content.entries.map(s=>[s.name,s.integrity]),[['inspection-approval','unsigned']]);
  await shot('pdf-certificate-policy-cancelled');
  await hit('inspect the field policy again',button('数字签名'));
  await hit('reopen the signing plan',signatureDialog+' '+button('签署 PDF'));
  await hit('open local signing identities', signing + ' ' + button('证书管理'));
  const identity = join(project, identityName);
  try {
    exportTestIdentity(identity, password);
    await hit('import the fixture PKCS #12 identity', signing + ' ' + button('导入 PKCS #12'));
    await chooseProject();
    await hit('choose the synthetic signing identity', picker + ' .path-picker-row[data-path=' + JSON.stringify(identity) + ']');
    await valueOf(picker + ' ' + passField('PKCS #12 文件密码'), password);
    await hit('import the signer', picker + ' ' + button('导入证书') + ':not(:disabled)');
    await until(() => evaluate('!' + ui(picker)), 'the imported identity is ready');
  } finally {
    rmSync(identity, { force: true });
  }
  await hit('return to signature setup', signing + ' ' + button('签名设置'));
  const saveDisabled = () => evaluate(ui(signing + ' ' + save) + '.disabled');
  assert.equal(await saveDisabled(), true);
  await hit('confirm the displayed policy', approval);
  assert.equal(await saveDisabled(), true);
  await valueOf(commitment, '1.2.840.113549.1.9.16.6.5');
  await until(async () => !(await saveDisabled()), 'an accepted policy and eligible commitment enable saving');
  await shot('pdf-explicit-signature-policy');
  await valueOf(signing + ' ' + passField('签名证书密码'), password);
  await hit('open the signed copy path picker', signing + ' ' + save);
  await chooseProject();
  await evaluate(`(() => {
    const field = ${ui(picker + ' .path-picker-details input')};
    field.value = ${JSON.stringify(savedName)};
    field.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await hit('create the policy-bound signed copy', picker + ' ' + save + ':not(:disabled)');
  const saved = join(project, savedName);
  const savedTab = '.tab[data-active=true] button[aria-label=' + JSON.stringify(savedName) + ']';
  await until(async () => existsSync(saved) && await evaluate('Boolean(' + ui(savedTab) + ' && ' + ui(page) + ')'),
    'the signed PDF reopens and renders in the active tab');
  const report = (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'signatures' })).content;
  assert.deepEqual([report.entries[0].integrity, report.entries[0].scheme], ['valid', 'cades']);
  const original = readFileSync(join(project, file));
  assert.deepEqual(readFileSync(saved).subarray(0, original.length), original);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(saved, join(savedChecklistSamples, savedName));
  }
  passed('PDF explicit policy confirmation, eligible commitment, and native signed-copy reopen');
}

export async function checkPdfCertificateSeedDesktop({openOffice,until,evaluate,ui,hit,shot,toggleMax}) {
  const file=basename(pdfCertificateSeedFixtures[0]);
  const address='https://credential-enrollment.example.test/depot';
  const inspector='.pdf-signatures-dialog[open]';
  const signing='.pdf-signing-dialog[open]';
  const panel=signing+' .pdf-signing-enrollment:not([hidden])';
  await openOffice(file,'.pdf-stage[data-page="1"] canvas.pdf-page');
  await evaluate(`(() => {
    const original=window.open;
    const requests=[];
    window.open=(...args)=>{ requests.push(args); return null; };
    window.pdfSeedFixture={requests,restore:()=>{ window.open=original; delete window.pdfSeedFixture; }};
  })()`);
  try {
    await hit('open seeded PDF signature inspection','button[aria-label="数字签名"]');
    await hit('open the signer and enrollment hints',inspector+' button[aria-label="签署 PDF"]');
    await until(()=>evaluate(`${ui(panel)}?.open===false`),'offer a collapsed document credential enrollment hint');
    await hit('reveal the signature field enrollment address',panel+' summary');
    await until(()=>evaluate(`${ui(panel+'[open]')}?.textContent.includes(${JSON.stringify(address)})`),
      'display the validated address before any browser action');
    assert.deepEqual(await evaluate('window.pdfSeedFixture.requests'),[]);
    assert.deepEqual(await evaluate(`performance.getEntriesByName(${JSON.stringify(address)}).map(item=>item.name)`),[]);
    await shot('pdf20-certificate-seed-enrollment');
    await hit('explicitly open the enrollment site',panel+' button[aria-label="打开证书注册网站"]');
    assert.deepEqual(await evaluate('window.pdfSeedFixture.requests'),[[address,'_blank','noopener,noreferrer']]);
  } finally { await evaluate('window.pdfSeedFixture?.restore()'); }
  await hit('close certificate setup',signing+' button[aria-label="关闭"]');
  if (await evaluate(`Boolean(${ui(inspector)})`)) await hit('close the signature inspector',inspector+' button[aria-label="关闭"]');
  await toggleMax(false);
  console.log('PDF certificate seed displays an HTTPS enrollment hint and requests a browser only after activation.');
}

export async function checkPdfStaticQualityDesktop({openOffice,activeDocument,until,evaluate,ui,host,hit,shot,project,toggleMax,passed}) {
  const file=basename(pdfStaticQualityFixtures[0]);
  const readonly='.pdf-stage[data-page="1"] canvas.pdf-page';
  const dialog='.pdf-signatures-dialog[open]';
  const detail=dialog+' [data-signature-detail="declared-quality"]';
  const original=readFileSync(join(project,file));
  await openOffice(file,readonly);
  await hit('inspect the authenticated PDF/SigQ build descriptor','button[aria-label="数字签名"]');
  await until(()=>evaluate(`(() => {
    const result=${ui(detail)}?.textContent ?? '';
    return result.includes('PDF/SigQ 1') && result.includes('Mokrew.StaticSigQ') && result.includes('Darwin');
  })()`),'show the checker identity, profile and OS from the signed bytes');
  const {content:report}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'signatures'});
  const [signature]=report.entries;
  assert.equal(signature.integrity,'valid');
  assert.deepEqual(signature.declaredQuality,{
    profileVersion:1,checkerRevision:1,name:'Mokrew.StaticSigQ',operatingSystems:['Darwin'],
  });
  assert.deepEqual(readFileSync(join(project,file)),original);
  await shot('pdf17-static-signature-quality-covered-build-data');
  await hit('close the signature inspector',dialog+' button[aria-label="关闭"]');
  await toggleMax(false);
  passed('PDF authenticated SigQ build descriptor in the native signature inspector');
}

export async function checkPdfSignedRevisionDesktop(context) {
  const {openOffice,activeDocument,until,evaluate,ui,host,hit,shot,project,toggleMax,passed}=context;
  const readonly = '.pdf-stage[data-page="1"] canvas.pdf-page';
  const signature = '.pdf-signatures-dialog[open]';
  const history = '.pdf-signed-revision-dialog[open]';
  const open='button[aria-label="数字签名"]';
  const examine=signature+' button[aria-label="查看签名修订"]';
  const before=readFileSync(join(project,certified));
  await openOffice(certified,readonly);
  await until(()=>evaluate(`(() => {
    const canvas=${ui(readonly)};
    if(!canvas?.width) return false;
    const pixel=canvas.getContext('2d').getImageData(Math.floor(520/612*canvas.width),Math.floor((792-122)/792*canvas.height),1,1).data;
    return pixel[0]>238 && pixel[1]>165 && pixel[1]<180 && pixel[2]<57;
  })()`),'the current native canvas paints its later orange annotation');
  await hit('open certification report',open);
  await until(()=>evaluate('Boolean('+ui(examine)+')'),'the valid certification has a signed revision control');
  const {content:report}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'signatures'});
  const [certification]=report.entries;
  assert.equal(certification.permission,3);
  assert.equal(certification.integrity,'valid');
  assert.equal(certification.laterRevisions,1);
  assert.equal(certification.offlineVerification.time,'missing');
  assert.equal(certification.offlineVerification.revocationNow,'unknown');
  assert.match(await evaluate(ui(signature+' [data-signature-detail="time-evidence"]')+'?.textContent'),/缺少可验证的时间证据/);
  assert.match(await evaluate(ui(signature+' [data-signature-detail="offline-revocation"]')+'?.textContent'),/状态未知/);
  const trustMessage=process.env.MOKREW_TEST_SIGNATURE_TRUST==='1'
    ? '证书链受本机或启动配置的根证书信任' : '证书未获准用于 PDF 签名';
  assert.equal(await evaluate(ui(signature+' [data-signature-detail="trust"]')+'?.textContent'),trustMessage);
  if(process.env.MOKREW_TEST_SIGNATURE_TRUST!=='1') await shot('checklist-pdf-signature-untrusted');
  await hit('view exact signed historical revision',examine);
  const page=history+' img';
  const counter=history+' output';
  await until(()=>evaluate(`Boolean(${ui(page)}?.naturalWidth) && ${ui(counter)}?.textContent==="1 / 2"`),
    'the certified revision opens as a readable two-page document');
  assert.equal(await evaluate(`(() => {
    const image=${ui(page)};
    const c=document.createElement('canvas');
    c.width=image.naturalWidth; c.height=image.naturalHeight;
    const ctx=c.getContext('2d'); ctx.drawImage(image,0,0);
    return Array.from(ctx.getImageData(Math.floor(520/612*c.width),Math.floor((792-122)/792*c.height),1,1).data).join(',');
  })()`),'255,255,255,255','the independently signed revision has no later orange annotation');
  await shot('checklist-pdf-signed-revision-2-page-1');
  await hit('read the second page of the signed revision',history+' button[aria-label="下一页"]');
  await until(()=>evaluate(`Boolean(${ui(page)}?.naturalWidth) && ${ui(counter)}?.textContent==="2 / 2"`),'page two of the same signed revision renders');
  assert.equal(await evaluate(ui(history+' button[aria-label="下一页"]')+'?.disabled'),true);
  await shot('checklist-pdf-signed-revision-2-page-2');
  await hit('return to certification report',history+' button[aria-label="关闭"]');
  await hit('close the certification report',signature+' button[aria-label="关闭"]');
  assert.deepEqual(readFileSync(join(project,certified)),before);
  await toggleMax(false);
  await openOffice(modified,readonly);
  await hit('inspect deliberately altered signed bytes',open);
  await until(()=>evaluate(ui(signature+' [data-integrity="invalid"] .pdf-signature-integrity')+'?.textContent==="签名校验失败"'),
    'the signature report identifies the altered signature');
  assert.equal(await evaluate('Boolean('+ui(examine)+')'),false);
  await shot('checklist-pdf-signature-invalid');
  await hit('close the altered signature report',signature+' button[aria-label="关闭"]');
  passed(...(process.env.MOKREW_TEST_SIGNATURE_TRUST==='1' ? [] : ['PDF-R079']),'PDF-R080','PDF-V016');
}

export async function checkPdfCertificationScopeDesktop(context) {
  const {openOffice,activeDocument,until,evaluate,ui,host,hit,shot,project,toggleMax,passed}=context;
  const page = '.pdf-stage[data-page="1"] canvas.pdf-page';
  const signature = '.pdf-signatures-dialog[open]';
  const scope = signature+' [data-signature-detail="change-scope"]';
  for (const [file,status,message] of [
    [certified,'permitted-annotations','签名后只改动了允许编辑的批注'],
    [changedContent,'forbidden-page-content','签名后的页面内容修改超出认证允许范围'],
  ]) {
    const before=readFileSync(join(project,file));
    await openOffice(file,page);
    await until(()=>evaluate(`(() => {
      const canvas=${ui(page)};
      if(!canvas?.width) return false;
      const ctx=canvas.getContext('2d');
      if(${JSON.stringify(file)}===${JSON.stringify(certified)}) {
        const pixel=ctx.getImageData(Math.floor(520/612*canvas.width),Math.floor((792-122)/792*canvas.height),1,1).data;
        return pixel[0]>238 && pixel[1]>165 && pixel[1]<180 && pixel[2]<57;
      }
      const band=ctx.getImageData(Math.floor(410/612*canvas.width),Math.floor((792-123)/792*canvas.height),
        Math.ceil(195/612*canvas.width),Math.ceil(16/792*canvas.height)).data;
      return band.filter((value,index)=>index%4===0 && value<90).length>20;
    })()`),'the native canvas paints the later '+status);
    await hit('open certification scopes','button[aria-label="数字签名"]');
    await until(()=>evaluate(`${ui(scope)}?.textContent===${JSON.stringify(message)}`),'certification dialog shows '+status);
    assert.equal(await evaluate(`${ui(signature+' [data-signature-detail="change-pages"]')}?.textContent`),'1');
    const {content:report}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'signatures'});
    assert.deepEqual([report.entries[0].integrity,report.entries[0].permission,report.entries[0].changeScope.status],['valid',3,status]);
    await shot('checklist-pdf-certification-'+status);
    await hit('close certification scopes',signature+' button[aria-label="关闭"]');
    assert.deepEqual(readFileSync(join(project,file)),before);
    await toggleMax(false);
  }
  passed('PDF-V014');
}

const webSource='pdf-38-linearized-first-window-and-hints.pdf';
const trustedAnnotation='arlington-certified-annotations/pdf20-certified-release-inspection.pdf';
export const pdfHistoryScopeFixtures=process.env.MOKREW_TEST_SIGNATURE_TRUST==='1' ? [trustedAnnotation] : [certified,webSource];
export async function checkPdfHistoryScope(ctx){
  const name=basename(pdfHistoryScopeFixtures[0]);
  const {createHash}=await import('node:crypto');
  const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
  const {hit,openOffice,project,evaluate,ui,shot,host,activeDocument,until,valueOf,waitForForm,savedChecklistSamples}=ctx;
  const {historyStep}=await import('./check-pdf-local-desktop.mjs');
  const state=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const get=async(view,details={})=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view,...details})).content;
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const action=text=>'button[aria-label="'+text+'"]';
  const modal='.pdf-signed-revision-dialog[open] ',report='.pdf-signatures-dialog[open] ';
  const original=readFileSync(join(project,name));
  const source=async()=>{
    const {entries}=await get('signatures');
    const entry=entries[0];
    assert.equal(entry.integrity,'valid');
    const {revision:signedRevision,reference,byteRange}=entry;
    const copy=async page=>{
      const data=await get('signed-revision',{reference,signedRevision,page});
      assert.equal(data.readOnly,true);assert.equal(data.reference,reference);
      assert.equal(data.end,byteRange[2]+byteRange[3]);
      assert.equal(data.sha256,sha(original.subarray(0,data.end)));
      return {page,revision:signedRevision,reference,end:data.end,sha256:data.sha256,image:sha(Buffer.from(data.image,'base64'))};
    };
    console.log('signature history',entry.permission,entry.trust,entry.laterRevisions,entry.changeScope?.status);
    return name===certified ? [await copy(1),await copy(2)] : [await copy(1)];
  };
  const inspect=async phase=>{
    const before=await source();
    await hit('open current signature report',action('数字签名'));
    await hit('open the read-only signed revision',report+action('查看签名修订'));
    for(const [i,row] of before.entries()){
      if(i)await hit('inspect signed page two',modal+action('下一页'));
      const url=await until(()=>evaluate('(()=>{const img='+ui(modal+'img')+';return img?.naturalWidth && '+ui(modal+'output')+'?.textContent==="'+row.page+' / '+before.length+'" && img.src})()'),'read signed page '+row.page);
      assert.equal(sha(Buffer.from(url.split(',')[1],'base64')),row.image);
      const title=await evaluate(ui(modal+'.pdf-signatures-heading')+'.innerText');
      assert.ok(title.includes(name)&&title.includes('只读')&&title.includes('0–'+(row.end-1)));
      assert.equal(await evaluate(ui(modal+'.pdf-signed-revision-origin')+'.dataset.sha256'),row.sha256);
      await shot('pdf-signed-'+phase+'-'+row.page);
    }
    await hit('close signed revision',modal+action('关闭'));
    await hit('close report',report+action('关闭'));
    return before;
  };
  await ctx.resize(1460,980);
  await openOffice(name,canvas);
  const old=await inspect('before');
  const blocked=async()=>{
    for (const view of ['fast-web-options','fast-web-copy']){
      await assert.rejects(get(view),/签名|signature|未加密/u);
    }
    assert.ok(!await evaluate('!!'+ui(action('快速 Web 查看')+':enabled')));
  };
  await blocked();
  await shot('pdf-certified-web-copy-disabled');
  if(process.env.MOKREW_TEST_SIGNATURE_TRUST==='1'){
    console.log('certification edit mode',await evaluate('document.querySelector("button.document-mode")?.outerHTML'),(await state()).mode);
    await hit('edit the explicitly trusted P3 certificate copy','button.document-mode:enabled');
    await hit('add a permitted comment','.document-ribbon '+action('便笺')+':enabled');
    await valueOf('.form-popover textarea[aria-label="内容"]','Independent revision probe');
    await hit('apply annotation','.form-popover button[type=submit]');await waitForForm();
    await until(async()=> (await state()).cursor===1,'one permitted live change');
    assert.deepEqual(await source(),old);
    await historyStep(ctx,'撤销',0);assert.deepEqual(await source(),old);
    await historyStep(ctx,'重做',1);assert.deepEqual(await source(),old);
    assert.deepEqual(readFileSync(join(project,name)),original);
    await ctx.saveDocument();
    const bytes=readFileSync(join(project,name));
    assert.ok(bytes.length>original.length);
    assert.deepEqual(bytes.subarray(0,original.length),original);
    writeFileSync(join(savedChecklistSamples,'pdf-certified-plus-annotation.pdf'),bytes);
    await ctx.reopenSavedOffice(name,canvas);
    const after=await inspect('after');
    assert.deepEqual(after,old);
    assert.equal((await get('signatures')).entries[0].laterRevisions,1);
    await blocked();
    writeFileSync(join(savedChecklistSamples,'signed-revision-proof.json'),JSON.stringify({old,after},null,2));
  } else {
    await ctx.toggleMax(false);
    await openOffice(webSource,canvas);
    const bytes=readFileSync(join(project,webSource));
    const status=await state();
    const options=await get('fast-web-options');
    console.log('unsigned 38 web options',options);
    assert.equal(typeof options.available,'boolean');
    await hit('show the original 38 editing panel','button.document-mode[aria-label="编辑"]:enabled');
    await hit('show PDF conversion tools','.document-ribbon [role=tab][aria-label="转换"]');
    await hit('inspect fast Web copy','.document-ribbon '+action('快速 Web 查看'));
    const dialog='dialog[data-pdf-fast-web][open]';
    await until(()=>evaluate('!!'+ui(dialog)),'web-download dialog');
    assert.equal(await evaluate(ui(dialog+' '+action('下载优化的 PDF'))+'?.disabled'),!options.available);
    assert.ok(!await evaluate(ui(dialog)+'.textContent.includes("覆盖原件")'));
    assert.deepEqual(readFileSync(join(project,webSource)),bytes);
    assert.equal((await state()).cursor,status.cursor);
    await shot('pdf-38-only-separate-web-copy');
  }
}
