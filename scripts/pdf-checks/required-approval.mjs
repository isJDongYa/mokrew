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
import { X509Certificate } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { canvas as surfaceKit } from './support/raster.mjs';
import { ContentInfo, SignedData } from 'pkijs';
import { installed, buildId } from '../document-check.mjs';
import { engine, out as output, sample, sha as digest } from './support/runtime.mjs';
import { archive } from './support/arlington-fixtures.mjs';
import { openssl } from './support/identity.mjs';
import { withTimestampFixture } from './support/timestamp-fixture.mjs';

const { createCanvas, DOMMatrix, Image } = surfaceKit;
const {create:pdfFormat} = await installed('growth.document.pdf/dist/format.js');
const {parsePdfDocumentModel} = await engine('document/pdfDocumentModel');
const {writePdfWithFullCrossReference} = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {pdfSignatureCoverage} = await engine('document/pdfSignatureCoverage');
const {inspectPdfSignatures} = await engine('document/pdfSignatureInspection');
const {derContents} = await engine('document/pdfSignatureAsn1');
const {pdfSigningTargets,signPdf} = await engine('editing/pdfSigning');
const {inspectPdfSigningIdentities} = await engine('editing/pdfSigningIdentity');
const {pdfDict:d,pdfName:n,pdfRef:r,pdfStream} = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
await withTimestampFixture(async ({ directory:stage, root:issuerPath, issue, localService }) => {
  const subject = '/CN=Mokrew Test Signer/O=Test Documents';
  const { pem:certificatePath, key:fixtureKey } = issue('dispatcher',subject,'keyUsage=critical,digitalSignature');
  const certificate = new X509Certificate(readFileSync(certificatePath));
  const roots = [readFileSync(issuerPath,'utf8')];
  const endpoint = 'https://timestamp.example.test/signature';
  const reason = 'Approved for depot dispatch';
  const password = 'synthetic-seed-test-97';
  const stream = (drawing,entries) => pdfStream(Buffer.from(drawing,'ascii'),entries);
  const profiles = [
    {file:'pdf20-seeded-timestamp-approval.pdf',version:'2.0',allowApproval:true},
    {file:'pdf17-seeded-dispatch-certification.pdf',version:'1.7',allowApproval:false},
  ];

  function run(binary,args) {
    return execFileSync(binary,args,{stdio:['ignore','pipe','pipe'],maxBuffer:8*1024*1024,timeout:30000});
  }

  const archived = archive('arlington-required-signing-seed','manifest.json',...profiles.map(record=>record.file));
  const stored = JSON.parse(readFileSync(join(archived,'manifest.json')));
  const recordedRoot = new X509Certificate(sample('test-30-signature-root.pem'));
  assert.equal(recordedRoot.fingerprint256,stored.rootFingerprint);
  const fixtures=join(output,'generated');

  function authored(profile, overrides = {}, proof=certificate, creator='mokrew PDF test fixture') {
    const {version,allowApproval} = profile;
    const cert = d({Type:n('SVCert'),Ff:41,Subject:[{kind:'hex-bytes',data:proof.raw}],
      SubjectDN:[d({cn:proof.subject.split('\n')[0].slice(3)}),d({'2.5.4.10':'Test Documents'})],
      KeyUsage:['0XXXXXXXX','1XXXXXXXX'],...overrides.certificate});
    const seed = d({Type:n('SV'),Ff:111,Filter:n('Adobe.PPKLite'),SubFilter:[n('ETSI.CAdES.detached')],
      V:allowApproval?3:2,Reasons:[allowApproval?reason:'.'],DigestMethod:[n('SHA384'),n('SHA256')],Cert:cert,
      MDP:d({P:allowApproval?0:2}),AddRevInfo:false,...(allowApproval?{TimeStamp:d({URL:endpoint,Ff:1})}:{}),...overrides.seed});
    const resources = d({Font:d({F1:r(5)})});
    const extensions = version==='1.7' ? {Extensions:d({ESIC:d({BaseVersion:n('1.7'),ExtensionLevel:2})})} : {};
    const values = [
      d({Type:n('Catalog'),Pages:r(2),AcroForm:r(9),Lang:'en',...extensions}),
      d({Type:n('Pages'),Kids:[r(3)],Count:1}),
      d({Type:n('Page'),Parent:r(2),MediaBox:[0,0,464,302],Resources:resources,Contents:r(4),Annots:[r(6)]}),
      stream('q 1 g 0 0 464 302 re f .16 .23 .37 rg 25 210 414 63 re f 1 g BT /F1 19 Tf 39 235 Td (Depot dispatch register) Tj ET ' +
        '.16 .23 .37 rg BT /F1 12 Tf 39 168 Td (Prepared for authorized depot dispatch) Tj ET Q'),
      d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Courier'),Encoding:n('WinAnsiEncoding'),FirstChar:32,LastChar:126,
        Widths:Array(95).fill(600),FontDescriptor:r(11)}),
      d({Type:n('Annot'),Subtype:n('Widget'),FT:n('Sig'),T:'dispatch-signature',TU:'Depot dispatch signature',P:r(3),
        Rect:[39,58,425,120],F:4,SV:r(8),AP:d({N:r(7)})}),
      stream('q .91 .94 .98 rg 0 0 386 62 re f .22 .33 .46 rg BT /F1 12 Tf 14 26 Td (Depot dispatch authorization) Tj ET Q',
        {Type:n('XObject'),Subtype:n('Form'),BBox:[0,0,386,62],Resources:resources}),
      seed,
      d({Fields:[r(6)],SigFlags:1}),
      d({Title:'Depot dispatch register',Creator:creator}),
      d({Type:n('FontDescriptor'),FontName:n('Courier'),Flags:33,FontBBox:[-23,-250,715,805],ItalicAngle:0,
        Ascent:629,Descent:-157,CapHeight:562,StemV:51}),
    ];
    const identifier = {kind:'hex-bytes',data:Buffer.from(digest(profile.file).slice(0,32),'hex')};
    return writePdfWithFullCrossReference(values.map((value,index)=>({ref:r(index+1),value})),
      {Root:r(1),Info:r(10),ID:[identifier,identifier]},version);
  }

  function generate() {
    mkdirSync(fixtures,{recursive:true});
    const samples = profiles.map(profile=>{
      const bytes = authored(profile);
      writeFileSync(join(fixtures,profile.file),bytes);
      return {...profile,sha256:digest(bytes)};
    });
    writeFileSync(join(fixtures,'manifest.json'),JSON.stringify({samples,rootFingerprint:new X509Certificate(roots[0]).fingerprint256,
      signerFingerprint:certificate.fingerprint256},null,2)+'\n');
  }

  async function render(driver,id,path,bytes,outputPrefix) {
    await driver.open({id,name:basename(path),bytes,history:[],cursor:0,cleanCursor:0});
    const echo = Buffer.from((await driver.render(id,1,new AbortController().signal)).bytes);
    const poppler = run(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',path]);
    assert.ok(echo.length>2500 && poppler.length>2500);
    writeFileSync(outputPrefix+'-echo.png',echo);
    writeFileSync(outputPrefix+'-poppler.png',poppler);
    driver.close(id);
    return {echo:digest(echo),poppler:digest(poppler)};
  }

  async function verify() {
    mkdirSync(output,{recursive:true});
    const driver = pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
    const manifest = JSON.parse(readFileSync(join(fixtures,'manifest.json')));
    const {request:localTsa,claims}=localService(endpoint);
    try {
      const pfx = join(stage,'signer.p12');
      run(openssl,['pkcs12','-export','-in',certificatePath,'-inkey',fixtureKey,'-certfile',issuerPath,
        '-out',pfx,'-passout','pass:'+password]);
      const identity = readFileSync(pfx);
      const alternatePem = join(stage,'same-dn-different.pem');
      const alternatePfx = join(stage,'same-dn-different.p12');
      const alternateRequest = join(stage,'same-dn-different.csr');
      const alternateExtensions = join(stage,'same-dn-extensions.cnf');
      writeFileSync(alternateExtensions,'basicConstraints=critical,CA:FALSE\nkeyUsage=critical,digitalSignature\n');
      run(openssl,['req','-new','-key',fixtureKey,'-subj',subject,'-out',alternateRequest]);
      run(openssl,['x509','-req','-in',alternateRequest,'-signkey',fixtureKey,'-days','7','-sha256','-extfile',alternateExtensions,'-out',alternatePem]);
      run(openssl,['pkcs12','-export','-in',alternatePem,'-inkey',fixtureKey,'-out',alternatePfx,'-passout','pass:'+password]);
      const alternate = readFileSync(alternatePfx);
      const [eligibleAlternate] = await inspectPdfSigningIdentities(alternate,password);
      assert.equal(eligibleAlternate.subject,certificate.subject);
      assert.notEqual(eligibleAlternate.fingerprint,certificate.fingerprint256);

      const results = [];
      for (const profile of profiles) {
        const source = join(fixtures,profile.file);
        const sourceBytes = readFileSync(source);
        assert.equal(digest(sourceBytes),manifest.samples.find(item=>item.file===profile.file).sha256);
        const before = parsePdfDocumentModel(sourceBytes);
        assert.equal(before.header.version,profile.version);
        const targets = await pdfSigningTargets(sourceBytes);
        assert.equal(targets.fields.length,1);
        assert.equal(targets.canCertify,!profile.allowApproval);
        assert.deepEqual(targets.fields[0].seed,profile.allowApproval
          ? {certification:0,reasons:[reason],timestampAuthority:endpoint} : {certification:2,reasons:[]});
        const request = {fieldId:targets.fields[0].id,fingerprint:certificate.fingerprint256,
          ...(profile.allowApproval?{kind:'approval',reason,timestampAuthority:endpoint}:{kind:'certification',permission:2})};
        const attempt = (bytes,changes={},other=identity) => signPdf(bytes,other,password,{...request,...changes},undefined,localTsa);
        const countBefore = claims.length;
        const originalFile = join(archived,profile.file);
        const original = readFileSync(originalFile);
        const recorded = parsePdfDocumentModel(original);
        const seed = recorded.resolve(r(8)).entries.Cert.entries;
        const holder = new X509Certificate(Buffer.from(seed.Subject[0],'latin1'));
        assert.equal(holder.fingerprint256,stored.signerFingerprint);
        assert.ok(holder.verify(recordedRoot.publicKey));
        assert.deepEqual(stored.samples.find(row=>row.file===profile.file),{...profile,sha256:digest(original)});
        assert.deepEqual(original,authored(profile,{},holder,recorded.resolve(r(10)).entries.Creator));
        const frozenTargets = await pdfSigningTargets(original);
        assert.deepEqual(frozenTargets.fields[0].seed,targets.fields[0].seed);
        assert.equal(frozenTargets.canCertify,targets.canCertify);
        await assert.rejects(attempt(original),/许可列表/u);
        await assert.rejects(attempt(sourceBytes,{reason:'Unlisted signature reason'}),/签名理由/u);
        await assert.rejects(attempt(sourceBytes,{fingerprint:eligibleAlternate.fingerprint},alternate),/许可列表/u);
        if (profile.allowApproval) {
          await assert.rejects(attempt(sourceBytes,{timestampAuthority:undefined}),/时间戳服务/u);
          await assert.rejects(attempt(sourceBytes,{timestampAuthority:'https://other.example.test/tsa'}),/时间戳服务/u);
          await assert.rejects(attempt(authored(profile,{certificate:{SubjectDN:[d({o:'Other Entity'})]}})),/主题名称/u);
          await assert.rejects(attempt(authored(profile,{certificate:{KeyUsage:['0XXXXXXXX']}})),/密钥用途/u);
          for (const [change,error] of [[{Filter:n('UnknownHandler')},/SV.Filter/u],
            [{DigestMethod:[n('SHA1')]},/SV.DigestMethod/u],[{AddRevInfo:true},/SV.AddRevInfo/u]]) {
            assert.equal((await pdfSigningTargets(authored(profile,{seed:change}))).fields.length,0);
            assert.match((await pdfSigningTargets(authored(profile,{seed:change}))).reason,error);
          }
        } else {
          await assert.rejects(attempt(sourceBytes,{kind:'approval'}),/认证签名/u);
          await assert.rejects(attempt(sourceBytes,{permission:3}),/权限级别/u);
        }
        assert.equal(claims.length,countBefore);
        const signed = await attempt(sourceBytes);
        assert.equal(claims.length,countBefore+(profile.allowApproval?1:0));
        assert.deepEqual(signed.subarray(0,sourceBytes.length),sourceBytes);
        assert.deepEqual(readFileSync(source),sourceBytes);
        const reopened = join(output,basename(profile.file,'.pdf')+'-native-reopened.pdf');
        writeFileSync(reopened,signed);
        const reopenedModel = parsePdfDocumentModel(readFileSync(reopened));
        assert.equal(reopenedModel.header.version,profile.version);
        assert.deepEqual(reopenedModel.objects.get('8 0').value,before.objects.get('8 0').value);
        assert.equal(reopenedModel.xref.revisions.length,before.xref.revisions.length+1);
        const report = await inspectPdfSignatures(reopenedModel,{trustAnchors:roots});
        const [entry] = report.entries;
        assert.equal(entry.integrity,'valid');
        assert.equal(entry.rangeStatus,'covered');
        assert.equal(entry.kind,profile.allowApproval?'approval':'certification');
        assert.equal(entry.certificate.fingerprint,certificate.fingerprint256);
        const signature = reopenedModel.objects.get(entry.reference).value.entries;
        assert.equal(signature.Reason,profile.allowApproval?reason:undefined);
        const coverage = pdfSignatureCoverage(reopenedModel,entry.reference,entry.byteRange);
        assert.equal(coverage.end,signed.length);
        const stem = basename(profile.file,'.pdf');
        const detached = join(output,stem+'.der');
        const covered = join(output,stem+'-covered.bin');
        const cms = Buffer.from(derContents(coverage.contents));
        writeFileSync(detached,cms);
        writeFileSync(covered,Buffer.concat([signed.subarray(0,entry.byteRange[1]),signed.subarray(entry.byteRange[2],coverage.end)]));
        run(openssl,['cms','-verify','-binary','-inform','DER','-in',detached,'-content',covered,'-noverify','-out','/dev/null']);
        if (profile.allowApproval) {
          assert.equal(entry.timestamp.status,'trusted');
          const signedCms = new SignedData({schema:ContentInfo.fromBER(cms).content});
          const signer = signedCms.signerInfos[0];
          const timestamp = signer.unsignedAttrs.attributes.find(item=>item.type==='1.2.840.113549.1.9.16.2.14');
          const token = join(output,stem+'-timestamp.der');
          const stampedValue = join(output,stem+'-signature-value.bin');
          writeFileSync(token,Buffer.from(timestamp.values[0].toBER(false)));
          writeFileSync(stampedValue,Buffer.from(signer.signature.getValue()));
          run(openssl,['ts','-verify','-token_in','-in',token,'-data',stampedValue,'-CAfile',issuerPath]);
        } else assert.equal(reopenedModel.resolve(signature.Reference[0]).entries.TransformParams.entries.P,2);
        const beforeRender = await render(driver,stem+'-source',source,sourceBytes,join(output,stem+'-source'));
        const reopenedRender = await render(driver,stem+'-reopened',reopened,signed,join(output,stem+'-reopened'));
        assert.deepEqual(reopenedRender,beforeRender);
        assert.deepEqual(await render(driver,stem+'-registered',originalFile,original,join(output,stem+'-registered')),beforeRender);
        results.push({registered:originalFile,registeredSha256:digest(original),source,sourceSha256:digest(sourceBytes),reopened,reopenedSha256:digest(signed),version:profile.version,
          pages:1,kind:entry.kind,sourceRender:[beforeRender],reopenedRender:[reopenedRender],status:'verified'});
      }
      const treeLock = buildId();
      writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:results.length,
        verified:results.length,unverified:0},results,verifiedTimestampRequests:claims},null,2)+'\n');
      console.log('Verified seeded approval and certification signatures with independent CMS, timestamp and rendering checks.');
    } finally {
      await driver.release();
    }
  }

  generate();
  await verify();
});
