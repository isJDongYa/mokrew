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
import { createHash, X509Certificate } from 'node:crypto';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { canvas as surfaceKit } from './support/raster.mjs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out as output, sample, sha as digest } from './support/runtime.mjs';
import { original as registered, archive } from './support/arlington-fixtures.mjs';
import { openssl, withSigningFixture } from './support/identity.mjs';

const { createCanvas, DOMMatrix, Image } = surfaceKit;
const input = archive('arlington-certificate-seed', 'certificate-seed-source.json', 'pdf20-depot-certificate-seed-policy.pdf');
const {create}=await installed('growth.document.pdf/dist/format.js');
const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
const {createPdfFile}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {effectivePdfVersion}=await installed('document/dist/pdf/document/pdfVersion.js');
const {inspectPdfSignatures}=await engine('document/pdfSignatureInspection');
const {pdfSignatureCoverage}=await engine('document/pdfSignatureCoverage');
const {derContents}=await engine('document/pdfSignatureAsn1');
const {pdfSigningTargets,signPdf}=await engine('editing/pdfSigning');
const {inspectPdfSigningIdentities}=await engine('editing/pdfSigningIdentity');
const {pdfDict:d,pdfName:n,pdfRef:r,pdfStream}=await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const qpdf=process.env.MOKREW_TEST_QPDF??packageFile('sand.process/qpdf/bin/qpdf');
await withSigningFixture(async (stage) => {
  const rootPem=join(stage,'root.pem');
  const root=new X509Certificate(readFileSync(rootPem));
  const url='https://credential-enrollment.example.test/depot';
  const allowed=['1.3.6.1.4.1.32473.106.1','1.3.6.1.4.1.32473.106.2'];
  const filename='pdf20-depot-certificate-seed-policy.pdf';
  const secret='PDF certificate seed synthetic test 106';
  const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
  const blob=data=>({kind:'hex-bytes',data:Buffer.from(data)});
  const stream=(text,entries)=>pdfStream(Buffer.from(text,'ascii'),entries);
  const run=(bin,args)=>execFileSync(bin,args,{stdio:['ignore','pipe','pipe'],timeout:25000,maxBuffer:8*1024*1024});

  function authored(changes={},authority=root,creator="mokrew synthetic X.509 test fixture") {
    const seedEntries={Type:n('SVCert'),Ff:70,Issuer:[blob(authority.raw)],OID:allowed.map(oid=>blob(oid)),
      URL:url,URLType:n('Browser'),...changes};
    if (seedEntries.URLType===undefined) delete seedEntries.URLType;
    const seed=d(seedEntries);
    const resources=d({Font:d({F1:r(5)})});
    const values=[
      d({Type:n('Catalog'),Pages:r(2),AcroForm:r(9),Lang:'en'}),
      d({Type:n('Pages'),Kids:[r(3)],Count:1}),
      d({Type:n('Page'),Parent:r(2),MediaBox:[0,0,464,302],Resources:resources,Contents:r(4),Annots:[r(6)]}),
      stream('q 1 g 0 0 464 302 re f .15 .26 .36 rg 25 210 414 63 re f 1 g BT /F1 18 Tf 39 234 Td (Depot credential verification) Tj ET '+
        '.16 .23 .37 rg BT /F1 12 Tf 39 169 Td (Sign with the approved depot credential) Tj ET Q'),
      d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Courier'),Encoding:n('WinAnsiEncoding'),FirstChar:32,LastChar:126,
        Widths:Array(95).fill(600),FontDescriptor:r(11)}),
      d({Type:n('Annot'),Subtype:n('Widget'),FT:n('Sig'),T:'depot-signature',TU:'Approved credential signature',P:r(3),
        Rect:[39,58,425,120],F:4,SV:r(8),AP:d({N:r(7)})}),
      stream('q .91 .94 .98 rg 0 0 386 62 re f .22 .33 .46 rg BT /F1 12 Tf 14 26 Td (Depot signature) Tj ET Q',
        {Type:n('XObject'),Subtype:n('Form'),BBox:[0,0,386,62],Resources:resources}),
      d({Type:n('SV'),Ff:2,SubFilter:[n('ETSI.CAdES.detached')],Cert:seed,MDP:d({P:0})}),
      d({Fields:[r(6)],SigFlags:1}),
      d({Title:'Depot credential verification',Creator:creator}),
      d({Type:n('FontDescriptor'),FontName:n('Courier'),Flags:33,FontBBox:[-23,-250,715,805],ItalicAngle:0,
        Ascent:629,Descent:-157,CapHeight:562,StemV:51}),
    ];
    return createPdfFile(values.map((value,index)=>({ref:r(index+1),value})),r(1),r(10),'2.0');
  }

  const archived=join(input,filename);
  const manifest=JSON.parse(readFileSync(join(input,'certificate-seed-source.json'),'utf8'));
  const original=readFileSync(archived);
  assert.equal(sha(original),manifest.sha256);
  const originalRoot=new X509Certificate(sample('test-30-signature-root.pem'));
  assert.equal(manifest.issuerFingerprint,originalRoot.fingerprint256);
  const originalModel=parsePdfDocumentModel(original);
  const creator=originalModel.resolve(originalModel.trailer.entries.Info).entries.Creator;
  assert.deepEqual(original,authored({},originalRoot,creator));
  assert.deepEqual(manifest.allowed,allowed);
  assert.equal(manifest.url,url);
  // The registered issuer is public only. A fresh test hierarchy signs its own independent specimen.
  const source=join(output,'generated.pdf');
  const bytes=authored();
  writeFileSync(source,bytes);
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const signal=new AbortController().signal;
  let networkCalls=0;
  const forbidNetwork=()=>{networkCalls++;throw new Error('Signing shall never contact a credential enrollment URL');};

  async function render(id,path,documentBytes) {
    await driver.open({id,name:filename,bytes:documentBytes,history:[],cursor:0,cleanCursor:0});
    try {
      const echo=Buffer.from((await driver.render(id,1,signal)).bytes);
      const poppler=run(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-r','72','-singlefile','-png',path]);
      for (const [engine,png] of [['echo',echo],['poppler',poppler]]) {
        assert.ok(png.length>2500);
        writeFileSync(join(output,id+'-'+engine+'.png'),png);
      }
      return {echo:sha(echo),poppler:sha(poppler)};
    } finally { driver.close(id); }
  }

  try {
    const rootKey=join(stage,'root.key');
    const leafKey=join(stage,'signer.key');
    const intermediateKey=join(stage,'intermediate.key');
    const intermediatePem=join(stage,'intermediate.pem');
    const intermediateReq=join(stage,'intermediate.csr');
    const intermediateExtensions=join(stage,'ca.cnf');
    writeFileSync(intermediateExtensions,'basicConstraints=critical,CA:TRUE,pathlen:0\nkeyUsage=critical,keyCertSign,cRLSign\nsubjectKeyIdentifier=hash\nauthorityKeyIdentifier=keyid,issuer\n');
    run(openssl,['req','-new','-newkey','rsa:2048','-noenc','-subj','/CN=mokrew Depot Intermediate/O=Test Documents',
      '-keyout',intermediateKey,'-out',intermediateReq]);
    run(openssl,['x509','-req','-in',intermediateReq,'-CA',rootPem,'-CAkey',rootKey,'-set_serial','10601','-sha256','-days','20',
      '-extfile',intermediateExtensions,'-out',intermediatePem]);
    const intermediate=new X509Certificate(readFileSync(intermediatePem));
    const leafReq=join(stage,'leaf.csr');
    run(openssl,['req','-new','-key',leafKey,'-subj','/CN=Depot Signing Holder/O=Test Documents','-out',leafReq]);
    const storedChain=join(stage,'attached.pem');
    writeFileSync(storedChain,Buffer.concat([readFileSync(intermediatePem),readFileSync(rootPem)]));
    async function mint(label,serial,policies,includeChain) {
      const extensions=join(stage,label+'.cnf'), pem=join(stage,label+'.pem'), pfx=join(stage,label+'.p12');
      const certPolicies=policies.length ? 'certificatePolicies='+policies.join(',')+'\n' : '';
      writeFileSync(extensions,'basicConstraints=critical,CA:FALSE\nkeyUsage=critical,digitalSignature\nsubjectKeyIdentifier=hash\n'+
        'authorityKeyIdentifier=keyid,issuer\n'+certPolicies);
      run(openssl,['x509','-req','-in',leafReq,'-CA',intermediatePem,'-CAkey',intermediateKey,'-set_serial',serial,
        '-extfile',extensions,'-sha256','-days','15','-out',pem]);
      run(openssl,['verify','-purpose','any','-CAfile',rootPem,'-untrusted',intermediatePem,pem]);
      run(openssl,['pkcs12','-export','-in',pem,'-inkey',leafKey,...(includeChain?['-certfile',storedChain]:[]),'-out',pfx,
        '-passout','pass:'+secret]);
      const content=readFileSync(pfx);
      const [identity]=await inspectPdfSigningIdentities(content,secret,signal);
      return {pfx:content,identity};
    }
    const accepted=await mint('both-policies','10602',allowed,true);
    const wrongPolicy=await mint('one-policy','10603',[allowed[0]],true);
    const direct=await mint('no-bag-chain','10604',allowed,false);
    const targets=await pdfSigningTargets(bytes,signal);
    assert.deepEqual(targets.fields[0].seed,{certification:0,credentialEnrollment:url});
    const sign=(data,material)=>signPdf(data,material.pfx,secret,{fieldId:targets.fields[0].id,
      fingerprint:material.identity.fingerprint,kind:'approval'},signal,forbidNetwork);
    const archivedTargets=await pdfSigningTargets(original,signal);
    assert.deepEqual(archivedTargets.fields[0].seed,targets.fields[0].seed);
    await assert.rejects(sign(original,accepted),/签发链/u);
    await assert.rejects(sign(bytes,wrongPolicy),/证书策略/u);
    await assert.rejects(sign(bytes,direct),/签发链/u);
    const wrongIssuer=new X509Certificate(readFileSync(join(stage,'signer.pem')));
    await assert.rejects(sign(authored({Issuer:[blob(wrongIssuer.raw)]}),accepted),/签发链/u);
    const directProof=await sign(authored({Issuer:[blob(intermediate.raw)]}),direct);
    assert.equal((await inspectPdfSignatures(parsePdfDocumentModel(directProof))).entries[0].integrity,'valid');
    const advisory=await sign(authored({Ff:64}),wrongPolicy);
    assert.equal((await inspectPdfSignatures(parsePdfDocumentModel(advisory))).entries[0].integrity,'valid');
    assert.equal((await pdfSigningTargets(authored({URLType:undefined}),signal)).fields[0].seed.credentialEnrollment,url);
    assert.equal((await pdfSigningTargets(authored({URL:'javascript:alert(1)'}),signal)).fields[0].seed.credentialEnrollment,undefined);
    assert.equal((await pdfSigningTargets(authored({Ff:6,URLType:n('Example.Custom')}),signal)).fields[0].seed.credentialEnrollment,undefined);
    assert.match((await pdfSigningTargets(authored({URLType:n('Example.Custom')}),signal)).reason,/Cert.URLType/u);
    assert.match((await pdfSigningTargets(authored({Issuer:[]}),signal)).reason,/Cert.Issuer/u);
    assert.match((await pdfSigningTargets(authored({SignaturePolicyOID:'not-an-oid'}),signal)).reason,/Cert.SignaturePolicyOID/u);
    const orphan=await sign(authored({SignaturePolicyHashValue:blob(Buffer.alloc(32)),SignaturePolicyHashAlgorithm:n('ETSI.CAdES.detached'),
      SignaturePolicyCommitmentType:['']}),accepted);
    assert.equal((await inspectPdfSignatures(parsePdfDocumentModel(orphan))).entries[0].integrity,'valid');
    const signed=Buffer.from(await sign(bytes,accepted));
    assert.equal(networkCalls,0);
    assert.deepEqual(signed.subarray(0,bytes.length),bytes);
    const reopened=join(output,filename.replace('.pdf','-native-reopened.pdf'));
    writeFileSync(reopened,signed);
    run(qpdf,['--check',source]);
    run(qpdf,['--check',reopened]);
    const generatedModel=parsePdfDocumentModel(bytes);
    const reopenedModel=parsePdfDocumentModel(readFileSync(reopened));
    const [entry]=(await inspectPdfSignatures(reopenedModel,{trustAnchors:[readFileSync(rootPem,'utf8')]})).entries;
    assert.equal(entry.integrity,'valid');
    assert.equal(entry.certificate.fingerprint,accepted.identity.fingerprint);
    assert.deepEqual(reopenedModel.resolve(r(8)),generatedModel.resolve(r(8)));
    const coverage=pdfSignatureCoverage(reopenedModel,entry.reference,entry.byteRange);
    assert.equal(coverage.end,signed.length);
    const cms=join(output,'signed-cades.der'), covered=join(output,'covered-byte-range.bin');
    writeFileSync(cms,Buffer.from(derContents(coverage.contents)));
    writeFileSync(covered,Buffer.concat([signed.subarray(0,entry.byteRange[1]),signed.subarray(entry.byteRange[2],coverage.end)]));
    run(openssl,['cms','-verify','-binary','-inform','DER','-in',cms,'-content',covered,'-CAfile',rootPem,'-purpose','any','-out','/dev/null']);
    const sourceRender=await render('source',source,bytes);
    const reopenedRender=await render('native-reopened',reopened,signed);
    assert.deepEqual(sourceRender,reopenedRender);
    assert.deepEqual(await render('registered',archived,original),sourceRender);
    const treeLock=buildId();
    assert.match(treeLock,/^[a-f0-9]{64}$/u);
    const version=effectivePdfVersion(reopenedModel);
    assert.equal(version,'2.0');
    const pages=reopenedModel.getPages().length;
    assert.equal(pages,originalModel.getPages().length);
    writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},
      results:[{status:'verified',source,sourceSha256:sha(bytes),reopened,reopenedSha256:sha(signed),version,pages,
        edit:'pdf.sign',renderers:['echo','poppler'],sourceRender,reopenedRender}],
    },null,2)+'\n');
    writeFileSync(join(output,'certificate-seed-evidence.json'),JSON.stringify({archived,originalSha256:sha(original),registeredIssuer:manifest.issuerFingerprint,keys:manifest.keys,allowed,url,networkCalls,
      issuerFingerprint:root.fingerprint256,signerFingerprint:entry.certificate.fingerprint,orphanPolicyEntriesIgnored:true,
      invalidSignaturePolicyRejected:true,independentOpenSslVerified:true,directIssuerVerified:true,indirectIssuerVerified:true,
      separateAdvisoryBehaviorVerified:true,sourceSha256:sha(bytes),reopenedSha256:sha(signed),sourceRender,reopenedRender,
    },null,2)+'\n');
    console.log('Verified PDF 2.0 certificate issuer and policies, passive enrollment, real signed byte range and native reopen.');
  } finally {
    await driver.release();
  }
});
