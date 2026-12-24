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
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { canvas as surfaceKit } from './support/raster.mjs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out as output, sample, sha as digest, verifier } from './support/runtime.mjs';
import { archive } from './support/arlington-fixtures.mjs';
import { openssl, withSigningFixture } from './support/identity.mjs';

const { createCanvas, DOMMatrix, Image, loadImage } = surfaceKit;
const fixtures = archive('arlington-field-lock-signing', 'manifest.json', 'pdf20-release-workflow-before-signing.pdf', 'pdf20-release-workflow-field-mdp.pdf');
const { create: createFormat } = await installed('growth.document.pdf/dist/format.js');
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { createPdfIncrementalUpdate, writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { extractPdfAcroFormFields } = await engine('document/pdfAcroformStructure');
const { inspectPdfSignatures } = await engine('document/pdfSignatureInspection');
const { pdfSignatureCoverage } = await engine('document/pdfSignatureCoverage');
const { derContents } = await engine('document/pdfSignatureAsn1');
const { pdfSigningTargets, signPdf } = await engine('editing/pdfSigning');
const { inspectPdfSigningIdentities } = await engine('editing/pdfSigningIdentity');
const { pdfDict: d, pdfName: n, pdfRef: r, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');

const qpdf = process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
await withSigningFixture(async (scratch, root) => {
  const rootPem=join(scratch,'trusted.pem');
  const anchors = [sample('test-30-signature-root.pem').toString('utf8'),root];
  writeFileSync(rootPem,anchors.join('\n'));
  const options = { trustAnchors: anchors, includeValidationEvidence: false };
  const password = 'synthetic-field-lock-signature-100';
  const declaredLocks = ['Release.Seal', 'Release.Account'];
  const unsignedName = 'pdf20-release-workflow-before-signing.pdf';
  const signedName = 'pdf20-release-workflow-field-mdp.pdf';
  const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');

  function run(exe, args) {
    return execFileSync(exe,args,{timeout:30000,stdio:['ignore','pipe','pipe'],maxBuffer:10 * 1024 * 1024});
  }

  function stream(content, entries) { return pdfStream(Buffer.from(content,'ascii'),entries); }

  function fixture() {
    const fontResources = d({ Font: d({ F: r(5) }) });
    const header = 'q 1 g 0 0 460 330 re f .12 .21 .32 rg 0 246 460 84 re f 1 g '
      + 'BT /F 22 Tf 24 280 Td (Release sign-off) Tj ET .14 .24 .38 rg BT /F 12 Tf 24 220 Td '
      + '(Confirm the watched fields before dispatch.) Tj 0 -24 Td (Independent countersignature remains available.) Tj ET Q';
    const signatureLock = d({ Type:n('SigFieldLock'), Action:n('Include'), Fields:declaredLocks });
    const widget = (label, rect, appearance, extra={})=>d({ Type:n('Annot'),Subtype:n('Widget'),FT:n('Sig'),T:label,
      P:r(3),Rect:rect,F:4,AP:d({N:r(appearance)}), ...extra });
    const appearance = (label, back=' .89 .92 .97')=>stream(`q ${back} rg 0 0 180 32 re f .16 .25 .4 rg BT /F 10 Tf 10 12 Td (${label}) Tj ET Q`,
      { Type:n('XObject'),Subtype:n('Form'),BBox:[0,0,180,32],Resources:fontResources });
    const values = [
      d({ Type:n('Catalog'),Pages:r(2),AcroForm:r(6),Lang:'en' }),
      d({ Type:n('Pages'),Count:1,Kids:[r(3)] }),
      d({ Type:n('Page'),Parent:r(2),MediaBox:[0,0,460,330],Resources:fontResources,Contents:[r(4),r(14)],Annots:[r(7),r(8),r(9),r(10)] }),
      stream(header),
      d({ Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Courier'),Encoding:n('WinAnsiEncoding'),FirstChar:32,LastChar:126,
        Widths:Array(95).fill(600),FontDescriptor:r(16) }),
      d({ Fields:[r(7),r(11),r(10)],SigFlags:1,DR:fontResources,DA:'/F 11 Tf 0 g' }),
      widget('LeadApproval',[24,132,204,164],12,{Lock:signatureLock}),
      widget('Seal',[240,132,420,164],13,{Parent:r(11)}),
      d({ Type:n('Annot'),Subtype:n('Widget'),FT:n('Tx'),T:'Account',V:'RL-204',Parent:r(11),F:2,P:r(3),Rect:[0,0,0,0] }),
      widget('DispatchApproval',[240,78,420,110],15),
      d({ T:'Release',Kids:[r(8),r(9)] }),
      appearance('Lead approval','.79 .87 .96'), appearance('Watched release seal'),
      stream('q .89 .92 .97 rg 24 78 180 32 re f .16 .25 .4 rg BT /F 10 Tf 34 90 Td (Watched account RL-204) Tj ET Q'),
      appearance('Dispatch approval','.77 .92 .84'),
      d({ Type:n('FontDescriptor'),FontName:n('Courier'),Flags:33,FontBBox:[-23,-250,715,805],ItalicAngle:0,
        Ascent:629,Descent:-157,CapHeight:562,StemV:51 }),
    ];
    const fileIdentity = {kind:'hex-bytes',data:Buffer.from('7383f9f4e8384719b318774f71a713e8','hex')};
    return writePdfWithFullCrossReference(values.map((value,index)=>({ ref:r(index+1),value })),{Root:r(1),ID:[fileIdentity,fileIdentity]},'2.0');
  }

  async function verifiedFirst(bytes,label) {
    const model = parsePdfDocumentModel(bytes);
    assert.equal(model.header.version,'2.0');
    const report = await inspectPdfSignatures(model,options);
    const lead = report.entries.find(item=>item.name==='LeadApproval');
    assert.deepEqual([lead.kind,lead.integrity,lead.trust,lead.rangeStatus],['approval','valid','trusted','covered']);
    assert.deepEqual(lead.fieldLocks,[{action:'Include',fields:declaredLocks}]);
    const signed = model.objects.get(lead.reference).value;
    const [reference] = signed.entries.Reference;
    assert.deepEqual(reference, d({ Type:n('SigRef'), TransformMethod:n('FieldMDP'),
      TransformParams:d({ Type:n('TransformParams'), V:n('1.2'), Action:n('Include'), Fields:declaredLocks }), Data:r(1) }));
    assert.equal(model.resolve(reference.entries.Data),model.catalog);
    const fields=extractPdfAcroFormFields(model);
    assert.equal(fields.find(entry=>entry.name==='Release.Account').value,'RL-204');
    const coverage = pdfSignatureCoverage(model,lead.reference,lead.byteRange);
    assert.ok(coverage);
    const signedBytes = Buffer.concat([bytes.subarray(0,coverage.byteRange[1]),bytes.subarray(coverage.byteRange[2],coverage.end)]);
    assert.ok(signedBytes.includes(Buffer.from('/TransformMethod /FieldMDP')));
    const cms=derContents(coverage.contents);
    assert.ok(cms?.length);
    const cmsPath=join(output,`${label}.cms`);
    const content=join(output,`${label}.byte-range`);
    writeFileSync(cmsPath,cms);
    writeFileSync(content,signedBytes);
    run(openssl,['cms','-verify','-binary','-inform','DER','-in',cmsPath,'-content',content,'-CAfile',rootPem,'-purpose','any','-out','/dev/null']);
    return { model, report, lead, signedRevision:sha256(bytes.subarray(0,coverage.end)), signedBytes:sha256(signedBytes) };
  }

  async function raster(driver,path,id) {
    await driver.open({ id,name:basename(path),bytes:readFileSync(path),history:[],cursor:0,cleanCursor:0 });
    try {
      const echo=Buffer.from((await driver.render(id,1,new AbortController().signal)).bytes);
      const poppler=run(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',path]);
      for (const [renderer,png] of Object.entries({ echo,poppler })) {
        assert.ok(png.length>1500);
        const image=await loadImage(png);
        const canvas=createCanvas(image.width,image.height);
        const context=canvas.getContext('2d');
        context.drawImage(image,0,0);
        const pixels=context.getImageData(0,0,image.width,image.height).data;
        assert.ok(pixels.filter((value,index)=>index%4===2 && value<200).length>1000);
        writeFileSync(join(output,`${id}-${renderer}.png`),png);
      }
      return { echo:sha256(echo),poppler:sha256(poppler) };
    } finally { driver.close(id); }
  }

  const pfx=join(scratch,'signer.p12');
  run(openssl,['pkcs12','-export','-in',join(scratch,'signer.pem'),'-inkey',join(scratch,'signer.key'),
    '-certfile',join(scratch,'root.pem'),'-out',pfx,'-passout','pass:'+password]);
  const credentials=readFileSync(pfx);
  const [identity]=await inspectPdfSigningIdentities(credentials,password);
  const approval={ fingerprint:identity.fingerprint,kind:'approval' };
  const unsigned=fixture();
  const initial=await pdfSigningTargets(unsigned);
  const watched=initial.fields.find(field=>field.label==='Release.Seal');
  const selected=initial.fields.find(field=>field.label==='LeadApproval');
  assert.ok(watched && selected);
  const source=join(fixtures,signedName);
  const original=readFileSync(source);
  const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json')));
  assert.equal(sha256(readFileSync(join(fixtures,unsignedName))),manifest.unsigned);
  assert.equal(sha256(unsigned),manifest.unsigned);
  assert.equal(sha256(original),manifest.signed);
  assert.ok(original.subarray(0,unsigned.length).equals(unsigned));
  run(qpdf,['--check',source]);
  const lead=await verifiedFirst(original,'original-lead');
  const { fields }=await pdfSigningTargets(original);
  assert.deepEqual(fields.map(field=>field.label),['DispatchApproval']);
  await assert.rejects(signPdf(original,credentials,password,{ ...approval,fieldId:watched.id }),/signature field is unavailable/u);
  const fresh=await signPdf(unsigned,credentials,password,{ ...approval,fieldId:selected.id });
  await verifiedFirst(Buffer.from(fresh),'fresh-lead');
  const native=Buffer.from(await signPdf(original,credentials,password,{ ...approval,fieldId:fields[0].id }));
  const saved=join(output,'pdf20-release-workflow-field-mdp-reopened.pdf');
  writeFileSync(saved,native);
  run(qpdf,['--check',saved]);
  const reopened=await verifiedFirst(readFileSync(saved),'reopened-lead');
  assert.ok(native.subarray(0,original.length).equals(original));
  assert.equal(reopened.signedRevision,lead.signedRevision);
  assert.equal(reopened.signedBytes,lead.signedBytes);
  assert.equal(reopened.lead.laterRevisions,1);
  const dispatch=reopened.report.entries.find(entry=>entry.name==='DispatchApproval');
  assert.deepEqual([dispatch.integrity,dispatch.trust,dispatch.rangeStatus,dispatch.laterRevisions],['valid','trusted','covered',0]);
  assert.deepEqual((await pdfSigningTargets(native)).fields,[]);
  const watchedChange=createPdfIncrementalUpdate(lead.model,{objects:[{ref:r(9),value:d({ ...lead.model.resolve(r(9)).entries,V:'Change outside workflow' })}]});
  const negativeTargets=await pdfSigningTargets(watchedChange);
  assert.deepEqual(negativeTargets.fields,[]);
  assert.match(negativeTargets.reason,/unsigned update/u);
  const negative=join(output,'negative-locked-account-revision.pdf');
  writeFileSync(negative,watchedChange);
  const interop = fileURLToPath(new URL('./support/field-locks.py',import.meta.url));
  const independent = JSON.parse(run(verifier,[interop,rootPem,source,saved,negative]));
  writeFileSync(join(output,'independent-field-policy.json'),JSON.stringify(independent,null,2)+'\n');
  const driver=createFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const before=await raster(driver,source,'original');
  const after=await raster(driver,saved,'reopened');
  await driver.release();
  assert.deepEqual(before,after);
  const proof={source,sourceSha256:sha256(original),reopened:saved,reopenedSha256:sha256(native),pages:1,status:'verified',version:'2.0',
    leadByteRangeSha256:lead.signedBytes,leadRevisionSha256:lead.signedRevision,watchedFields:declaredLocks,
    permittedLaterSignature:dispatch.name,renderers:Object.keys(before),beforeRender:before,afterRender:after,independent};
  const treeLock=buildId();
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},results:[proof]},null,2)+'\n');
});
