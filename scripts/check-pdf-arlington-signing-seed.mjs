import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash,X509Certificate} from 'node:crypto';
import {existsSync,mkdirSync,mkdtempSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {basename,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';
import {ContentInfo,SignedData,TimeStampReq,TimeStampResp} from 'pkijs';

const [action,fixtureArgument,outputArgument] = process.argv.slice(2);
assert.ok(['generate','verify'].includes(action) && fixtureArgument && outputArgument,'Provide mode, source fixture folder and output folder.');
const fixtures = resolve(fixtureArgument), output = resolve(outputArgument);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const component = join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load = path => import(pathToFileURL(join(component,path)).href);
const core = path => load('engine/pdfRuntime/'+path);
const {create:pdfFormat} = await load('format.js');
const {parsePdfDocumentModel} = await core('document/pdfDocumentModel.js');
const {writePdfWithFullCrossReference} = await core('document/pdfIncrementalUpdate.js');
const {pdfSignatureCoverage} = await core('document/pdfSignatureCoverage.js');
const {inspectPdfSignatures} = await core('document/pdfSignatureInspection.js');
const {derContents} = await core('document/pdfSignatureAsn1.js');
const {pdfSigningTargets,signPdf} = await core('editing/pdfSigning.js');
const {inspectPdfSigningIdentities} = await core('editing/pdfSigningIdentity.js');
const {pdfDict:d,pdfName:n,pdfRef:r,pdfStream} = await core('editing/pdfSessionMutationValues.js');
const signerDirectory = resolve(process.env.MOKREW_TEST_SIGNING_DIR ?? '/private/tmp/mokrew-pdf-signature30');
const tsaDirectory = resolve(process.env.MOKREW_TEST_TSA_DIR ?? '/private/tmp/mokrew-pdf-timestamp32');
const openssl = process.env.MOKREW_TEST_OPENSSL ?? '/opt/homebrew/bin/openssl';
const certificatePath = join(signerDirectory,'fixture-signer.pem');
const issuerPath = join(signerDirectory,'test-root.pem');
const certificate = new X509Certificate(readFileSync(certificatePath));
const roots = [readFileSync(issuerPath,'utf8')];
const endpoint = 'https://timestamp.example.test/signature';
const reason = 'Approved for depot dispatch';
const password = 'synthetic-seed-test-97';
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const stream = (drawing,entries) => pdfStream(Buffer.from(drawing,'ascii'),entries);
const profiles = [
  {file:'pdf20-seeded-timestamp-approval.pdf',version:'2.0',allowApproval:true},
  {file:'pdf17-seeded-dispatch-certification.pdf',version:'1.7',allowApproval:false},
];

function run(binary,args) {
  return execFileSync(binary,args,{stdio:['ignore','pipe','pipe'],maxBuffer:8*1024*1024,timeout:30000});
}

function authored(profile, overrides = {}) {
  const {version,allowApproval} = profile;
  const cert = d({Type:n('SVCert'),Ff:41,Subject:[{kind:'hex-bytes',data:certificate.raw}],
    SubjectDN:[d({cn:'Echo Ink Fixture Signer'}),d({'2.5.4.10':'Test Documents'})],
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
    d({Title:'Depot dispatch register',Creator:'mokrew PDF test fixture'}),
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
  const poppler = run('pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',path]);
  assert.ok(echo.length>2500 && poppler.length>2500);
  writeFileSync(outputPrefix+'-echo.png',echo);
  writeFileSync(outputPrefix+'-poppler.png',poppler);
  driver.close(id);
  return {echo:digest(echo),poppler:digest(poppler)};
}

async function verify() {
  mkdirSync(output,{recursive:true});
  const stage = mkdtempSync(join(tmpdir(),'mokrew-pdf-seed-97-'));
  const driver = pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const manifest = JSON.parse(readFileSync(join(fixtures,'manifest.json')));
  const fixtureKey = join(signerDirectory,'fixture-signer.key');
  const tsaPem = join(tsaDirectory,'fixture-tsa.pem');
  const serial = join(stage,'serial');
  const timestampConfig = join(stage,'ts.cnf');
  writeFileSync(serial,'1900\n');
  writeFileSync(timestampConfig,'[ tsa ]\ndefault_tsa = local\n[ local ]\nserial = '+serial+'\nsigner_cert = '+tsaPem+
    '\ncerts = '+issuerPath+'\nsigner_key = '+join(tsaDirectory,'fixture-tsa.key')+
    '\nsigner_digest = sha256\ndefault_policy = 1.3.6.1.4.1.32473.97.1\ndigests = sha256\ness_cert_id_alg = sha256\n');
  const claims = [];
  const localTsa = async (address,request) => {
    assert.equal(address,endpoint);
    assert.equal(request.method,'POST');
    const bytes = Buffer.from(request.body);
    assert.ok(bytes.length<150);
    const parsed = TimeStampReq.fromBER(bytes);
    assert.ok(parsed.nonce && parsed.certReq);
    const query = join(stage,'stamp-request.tsq');
    writeFileSync(query,bytes);
    const reply = run(openssl,['ts','-reply','-config',timestampConfig,'-queryfile',query]);
    assert.equal(TimeStampResp.fromBER(reply).status.status,0);
    claims.push(digest(bytes));
    return new Response(reply,{headers:{'content-type':'application/timestamp-reply'}});
  };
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
    run(openssl,['req','-new','-key',fixtureKey,'-subj','/CN=Echo Ink Fixture Signer/O=Test Documents','-out',alternateRequest]);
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
      results.push({source,sourceSha256:digest(sourceBytes),reopened,reopenedSha256:digest(signed),version:profile.version,
        pages:1,kind:entry.kind,sourceRender:[beforeRender],reopenedRender:[reopenedRender],status:'verified'});
    }
    const lockPath = join(tree,'tree-lock.sha256');
    const treeLock = existsSync(lockPath) ? readFileSync(lockPath,'utf8').trim() : null;
    writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:results.length,
      verified:results.length,unverified:0},results,verifiedTimestampRequests:claims},null,2)+'\n');
    console.log('Verified seeded approval and certification signatures with independent CMS, timestamp and rendering checks.');
  } finally {
    await driver.release();
    rmSync(stage,{recursive:true,force:true});
  }
}

if (action==='generate') generate();
else await verify();
