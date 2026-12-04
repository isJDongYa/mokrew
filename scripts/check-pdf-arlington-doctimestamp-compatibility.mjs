import assert from 'node:assert/strict';
import {execFile,execFileSync} from 'node:child_process';
import {createHash,X509Certificate} from 'node:crypto';
import {existsSync,mkdirSync,mkdtempSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {createServer} from 'node:http';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {promisify} from 'node:util';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';
import {build} from 'esbuild';
import {TimeStampReq,TimeStampResp} from 'pkijs';

const [mode,inputArg,outputArg]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode)&&inputArg);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixture=resolve(inputArg), output=resolve(outputArg??'dist/test-results/pdf-arlington-timestamp-compat');
const packages=join(tree,'node_modules/@mokrew');
const pdf=join(packages,'growth.document.pdf/dist');
const runtime=join(pdf,'engine/pdfRuntime');
const load=(base,file)=>import(pathToFileURL(join(base,file)).href);
const {create}=await load(pdf,'format.js');
const {parsePdfDocumentModel,createPdfIncrementalUpdate}=await load(runtime,'document/pdfDocumentModel.js');
const {writePdfWithFullCrossReference}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {inspectPdfSignatures}=await load(runtime,'document/pdfSignatureInspection.js');
const {pdfSignatureCoverage}=await load(runtime,'document/pdfSignatureCoverage.js');
const {derContents}=await load(runtime,'document/pdfSignatureAsn1.js');
const {appendPdfDocumentTimestamp}=await load(runtime,'editing/pdfDocumentTimestamp.js');
const {pdfSigningTargets,signPdf}=await load(runtime,'editing/pdfSigning.js');
const {preparePdfSigningDraft,signingByteRangePlaceholders}=await load(runtime,'editing/pdfSigningDraft.js');
const {maxPdfObjectNumber,pdfDict:dict,pdfName:name,pdfRef:ref,pdfStream}=await load(runtime,'editing/pdfSessionMutationValues.js');
const {requestPdfTimestamp}=await load(runtime,'editing/pdfTimestampAuthority.js');
const {signingTrailerEntries}=await load(runtime,'editing/pdfSigningPolicy.js');
const stream=(data,entries)=>pdfStream(Buffer.from(data),entries);
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const signKeys=resolve(process.env.MOKREW_TEST_SIGNING_DIR??'/private/tmp/mokrew-pdf-signature30');
const stampKeys=resolve(process.env.MOKREW_TEST_TSA_DIR??'/private/tmp/mokrew-pdf-timestamp32');
const signer=join(signKeys,'fixture-signer.pem');
const openssl=process.env.MOKREW_TEST_OPENSSL??'/opt/homebrew/bin/openssl';
const qpdf=join(packages,'sand.process/qpdf/bin/qpdf');
const serials=mkdtempSync(join(tmpdir(),'mokrew-timestamp-compat-serial-'));
const root=join(signKeys,'test-root.pem');
const filename='pdf20-doctimestamp-outer-compatibility-fields.pdf';
const fixtureRoot=join(fixture,'fixture-timestamp-root.pem');
const source=join(fixture,filename);
const manifestFile=join(fixture,'timestamp-compatibility-source.json');
const compatibility={Name:'Compatibility outer signer name',M:'D:19910713082045Z',Location:'Compatibility outer location',
  Reason:'Compatibility outer signing reason',ContactInfo:'compatibility-outer@example.invalid'};
const reasons={certification:'Reviewed quality record',approval:'Approved retention of the archive'};
const endpoint='https://127.0.0.1/timestamp-fixture';
const run=(bin,args)=>execFileSync(bin,args,{stdio:['ignore','pipe','pipe'],timeout:15000});
const format=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn:undefined});
let requests=0;

function localTsa(url,options) {
  assert.equal(url,endpoint);
  assert.equal(options.method,'POST');
  assert.equal(options.headers['content-type'],'application/timestamp-query');
  const query=join(serials,'query-'+ ++requests);
  const raw=Buffer.from(options.body);
  assert.ok(raw.length<150);
  const request=TimeStampReq.fromBER(raw);
  assert.ok(request.nonce&&request.certReq);
  writeFileSync(query,raw);
  const bytes=run(openssl,['ts','-reply','-config',join(serials,'tsa.cnf'),'-queryfile',query]);
  assert.equal(TimeStampResp.fromBER(bytes).status.status,0);
  return Promise.resolve(new Response(bytes,{headers:{'content-type':'application/timestamp-reply'}}));
}

function sourcePage() {
  const marker=(rgb,label)=>stream(`q ${rgb} rg 0 0 95 32 re f 1 g 11 8 ${label} 4 re f Q`,{
    Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,95,32],Resources:dict({}),
  });
  const objects=[
    dict({Type:name('Catalog'),Pages:ref(2),AcroForm:ref(8)}),
    dict({Type:name('Pages'),Count:1,Kids:[ref(3)]}),
    dict({Type:name('Page'),Parent:ref(2),MediaBox:[0,0,300,190],Contents:ref(4),Resources:dict({}),Annots:[ref(5),ref(6)]}),
    stream('q .94 .97 .98 rg 0 0 300 190 re f .19 .37 .59 rg 24 119 252 43 re f Q'),
    dict({Type:name('Annot'),Subtype:name('Widget'),FT:name('Sig'),T:'Certification review',F:4,P:ref(3),Rect:[24,34,119,66],AP:dict({N:ref(7)})}),
    dict({Type:name('Annot'),Subtype:name('Widget'),FT:name('Sig'),T:'Approval review',F:4,P:ref(3),Rect:[170,34,265,66],AP:dict({N:ref(9)})}),
    marker('.17 .52 .41',35),
    dict({Fields:[ref(5),ref(6)],SigFlags:3}),
    marker('.52 .29 .60',49),
    dict({Title:'Authenticated harbor inspection record'}),
  ];
  return writePdfWithFullCrossReference(objects.map((value,index)=>({ref:ref(index+1),value})),{Root:ref(1),Info:ref(10)},'2.0');
}

async function addCompatibilityStamp(signed) {
  const model=parsePdfDocumentModel(Buffer.from(signed));
  const first=maxPdfObjectNumber(model)+1;
  const stamp=ref(first), field=ref(first+1);
  const acroRef=model.catalog.entries.AcroForm;
  const current=model.resolve(acroRef).entries;
  const capacity=8192;
  const objects=[
    {ref:stamp,value:dict({Type:name('DocTimeStamp'),Filter:name('Adobe.PPKLite'),SubFilter:name('ETSI.RFC3161'),V:0,
      ByteRange:signingByteRangePlaceholders,Contents:{kind:'hex-bytes',data:Buffer.alloc(capacity)},...compatibility})},
    {ref:field,value:dict({FT:name('Sig'),T:'Compatibility archive timestamp',V:stamp})},
    {ref:acroRef,value:dict({...current,Fields:[...model.resolve(current.Fields),field],SigFlags:3})},
  ];
  const {ID,...trailerEntries}=signingTrailerEntries(model);
  const result=createPdfIncrementalUpdate(model,{objects,trailerEntries});
  const draft=preparePdfSigningDraft(parsePdfDocumentModel(result),`${first} 0`,capacity);
  const token=await requestPdfTimestamp(localTsa,endpoint,Buffer.concat(draft.parts));
  draft.write(Buffer.from(token.toSchema().toBER(false)));
  return result;
}

async function generate() {
  mkdirSync(fixture,{recursive:true});
  const password='synthetic-only-fixture-certificate';
  const p12=join(serials,'fixture-signer.p12');
  run(openssl,['pkcs12','-export','-in',signer,'-inkey',join(signKeys,'fixture-signer.key'),'-certfile',root,
    '-out',p12,'-passout','pass:'+password]);
  const identity=new X509Certificate(readFileSync(signer)).fingerprint256;
  const privateFixture=readFileSync(p12);
  let signed=sourcePage();
  try {
    for (const kind of ['certification','approval']) {
      const target=await pdfSigningTargets(signed);
      const expected=kind==='certification'?'Certification review':'Approval review';
      const field=target.fields.find(item=>item.label===expected);
      assert.ok(field);
      signed=await signPdf(signed,privateFixture,password,{fieldId:field.id,fingerprint:identity,kind,
        ...(kind==='certification'?{permission:2}:{}),reason:reasons[kind]});
    }
  } finally {privateFixture.fill(0);}
  const bytes=Buffer.from(await addCompatibilityStamp(signed));
  writeFileSync(source,bytes);
  writeFileSync(fixtureRoot,readFileSync(root));
  writeFileSync(manifestFile,JSON.stringify({filename,version:'2.0',sha256:hash(bytes),rootSha256:hash(readFileSync(root)),
    purpose:'A synthetic compatibility read case with valid RFC 3161 token coverage and deliberately present outer fields that should be ignored.',
    norm:'ISO 32000-2 §12.8.5.2 Table 255 and ETSI EN 319 142-1 §5.4.3'},null,2)+'\n');
}

function verifyExternal(model,row,tag) {
  const cover=pdfSignatureCoverage(model,row.reference,row.byteRange);
  assert.ok(cover);
  const [,prefix,suffix]=row.byteRange;
  const covered=Buffer.concat([model.originalBytes.subarray(0,prefix),model.originalBytes.subarray(suffix,cover.end)]);
  const signed=join(output,tag+'.pdf-byterange'), der=join(output,tag+'.der');
  writeFileSync(signed,covered);
  writeFileSync(der,derContents(cover.contents));
  if (row.kind==='timestamp') {
    run(openssl,['ts','-verify','-token_in','-in',der,'-data',signed,'-CAfile',fixtureRoot]);
    const tokenDescription=run(openssl,['ts','-reply','-token_in','-in',der,'-text']).toString('utf8');
    const time=tokenDescription.match(/^Time stamp: (.+)$/mu)?.[1];
    assert.ok(time);
    assert.equal(new Date(time).toISOString(),row.timestamp.date);
  } else run(openssl,['cms','-verify','-binary','-inform','DER','-in',der,'-content',signed,'-CAfile',fixtureRoot,'-purpose','any']);
  return {hash:hash(covered),date:row.timestamp?.date,subject:row.timestamp?.subject};
}

async function renderBeforeAndAfter(sourceBytes,saved,reopened) {
  for (const [id,file,bytes] of [['source',source,sourceBytes],['reopened',reopened,saved]]) {
    await format.open({id,name:filename,bytes,history:[],cursor:0,cleanCursor:0});
    const painted=await format.render(id,1,new AbortController().signal);
    writeFileSync(join(output,id+'-echo.png'),painted.bytes);
    const independent=run('pdftoppm',['-r','72','-singlefile','-png',file]);
    writeFileSync(join(output,id+'-poppler.png'),independent);
  }
  for (const renderer of ['echo','poppler']) {
    const before=readFileSync(join(output,'source-'+renderer+'.png'));
    assert.equal(hash(readFileSync(join(output,'reopened-'+renderer+'.png'))),hash(before));
  }
}

async function verify() {
  const manifest=JSON.parse(readFileSync(manifestFile,'utf8'));
  const bytes=readFileSync(source);
  assert.equal(hash(bytes),manifest.sha256);
  const publicRoot=readFileSync(fixtureRoot,'utf8');
  assert.equal(hash(publicRoot),manifest.rootSha256);
  const options={trustAnchors:[publicRoot]};
  const original=parsePdfDocumentModel(bytes);
  const before=await inspectPdfSignatures(original,options);
  const stamp=before.entries.find(row=>row.kind==='timestamp');
  const raw=original.objects.get(stamp.reference).value.entries;
  assert.deepEqual(Object.fromEntries(Object.keys(compatibility).map(key=>[key,raw[key]])),compatibility);
  const saved=Buffer.from(await appendPdfDocumentTimestamp(bytes,endpoint,localTsa));
  assert.equal(requests,1);
  const reopened=join(output,'doctimestamp-compat-native-reopened.pdf');
  writeFileSync(reopened,saved);
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const afterModel=parsePdfDocumentModel(saved);
  const after=await inspectPdfSignatures(afterModel,options);
  assert.deepEqual(afterModel.objects.get(stamp.reference).value.entries,raw);
  assert.equal(afterModel.header.version,original.header.version);
  assert.equal(after.entries.length,4);
  for (const [report,model,phase,count] of [[before,original,'original',1],[after,afterModel,'reopened',2]]) {
    assert.ok(report.entries.every(row=>row.integrity==='valid'));
    assert.equal(report.entries.filter(row=>row.kind==='timestamp').length,count);
    for(const row of report.entries) {
      if(row.kind==='timestamp') {
        assert.equal(row.timestamp.status,'trusted');
        assert.match(row.timestamp.subject,/Synthetic Time Stamp Authority/u);
        for(const field of ['declaredSigner','declaredDate','reason','location','contactInfo']) assert.equal(row[field],undefined);
      } else {
        assert.equal(row.trust,'trusted');
        assert.match(row.declaredSigner,/Echo Ink Fixture Signer/u);
        assert.match(row.declaredDate,/^D:\d{14}Z$/u);
        assert.equal(row.reason,reasons[row.kind]);
      }
      verifyExternal(model,row,phase+'-'+row.revision);
    }
  }
  assert.deepEqual(after.entries.find(row=>row.reference===stamp.reference).timestamp,stamp.timestamp);
  const damaged=Buffer.from(bytes);
  const offset=damaged.indexOf(compatibility.Name,original.objectSources.get(stamp.reference).offset);
  const [,prefix,suffix,tail]=stamp.byteRange;
  assert.ok(offset>0 && (offset<prefix || offset>=suffix && offset<suffix+tail));
  damaged[offset]^=1;
  const invalid=await inspectPdfSignatures(parsePdfDocumentModel(damaged),options);
  assert.equal(invalid.entries.find(row=>row.reference===stamp.reference).integrity,'invalid');
  assert.equal(invalid.entries.find(row=>row.reference===stamp.reference).declaredDate,undefined);
  execFileSync(qpdf,['--check',source]);
  execFileSync(qpdf,['--check',reopened]);
  await renderBeforeAndAfter(bytes,saved,reopened);
  await browserProof(before,after,invalid);
  const lock=join(tree,'tree-lock.json');
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock:existsSync(lock)?hash(readFileSync(lock)):undefined,fixtures:1,verified:1},
    results:[{status:'verified',source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),pages:1,version:'2.0',
      operation:'native-additional-archive-timestamp-and-authenticated-inspector-display'}],
    timestamp:{date:stamp.timestamp.date,subject:stamp.timestamp.subject},
  },null,2)+'\n');
  console.log('Verified document timestamps display the authenticated token and ignore outer compatibility fields.');
}

async function browserProof(before,after,invalid) {
  const bundle=await build({entryPoints:[join(packages,'growth.web/dist/ui/pdf-signatures.js')],
    bundle:true,format:'esm',platform:'browser',write:false,nodePaths:[join(tree,'node_modules')]});
  const browser=String.raw`
import {showPdfSignatures} from '/signatures.js';
const evidence=await fetch('/evidence').then(response=>response.json());
const assert=(ok,message)=>{if(!ok)throw new Error(message);};
window.run=()=>{
  for (const [phase,report] of Object.entries(evidence.reports)) {
    showPdfSignatures({language:'en-US'},'Compatibility witness',report,new AbortController().signal);
    const dialog=document.querySelector('dialog[open]');
    const sections=[...dialog.querySelectorAll('.pdf-signature-entry')];
    assert(sections.length===report.entries.length,'Missing signature rows');
    for(const [index,row] of report.entries.entries()) {
      const section=sections[index];
      const stamp=row.kind==='timestamp'||row.subFilter==='ETSI.RFC3161';
      if(stamp) {
        for(const value of evidence.outer) assert(!section.textContent.includes(value),'Leaked timestamp compatibility field: '+value);
        for(const title of ['Declared signer','Declared signing time','Reason']) assert(![...section.querySelectorAll('dt')].some(node=>node.textContent===title),'Outer field label shown: '+title);
        const signedTime=section.querySelector('[data-signature-detail="timestamp-time"]')?.textContent;
        const timestampAuthority=section.querySelector('[data-signature-detail="timestamp-authority"]')?.textContent;
        assert(signedTime===row.timestamp?.date,phase+': incorrect authenticated timestamp');
        assert(timestampAuthority===row.timestamp?.subject,phase+': incorrect timestamp authority');
      } else {
        for(const value of [row.declaredSigner,row.declaredDate,row.reason].filter(Boolean)) assert(section.textContent.includes(value),'Missing regular signature property');
      }
    }
    dialog.close();
  }
  return true;
};`;
  const routes={
    '/':['text/html','<!doctype html><script type="module" src="/test.js"></script>'],
    '/test.js':['text/javascript',browser],
    '/signatures.js':['text/javascript',bundle.outputFiles[0].text],
    '/evidence':['application/json',JSON.stringify({reports:{before,after,invalid},outer:Object.values(compatibility)})],
  };
  const server=createServer((request,response)=>{
    const route=routes[request.url];
    if(!route) {response.writeHead(404).end();return;}
    response.writeHead(200,{'Content-Type':route[0]}).end(route[1]);
  });
  await new Promise(done=>server.listen(0,'127.0.0.1',done));
  try {
    const child=join(output,'timestamp-compat-electron.cjs');
    writeFileSync(child,`const {app,BrowserWindow}=require('electron');
app.setPath('userData',${JSON.stringify(join(output,'timestamp-profile'))});
app.whenReady().then(async()=>{
  const window=new BrowserWindow({show:false,webPreferences:{backgroundThrottling:false}});
  try {
    await window.loadURL('http://127.0.0.1:${server.address().port}/');
    const result=await window.webContents.executeJavaScript('(async()=>{try{for(let i=0;!window.run&&i<120;i++)await new Promise(r=>setTimeout(r,20));return window.run();}catch(error){return error.stack;}})()');
    if(result!==true)throw new Error(result);
    app.exit(0);
  } catch(error){console.error(error);app.exit(1);}
});`);
    const electron=process.env.MOKREW_ELECTRON??resolve('node_modules/electron/dist/Electron.app/Contents/MacOS/Electron');
    await promisify(execFile)(electron,[child,'--headless','--disable-gpu'],{timeout:18000});
  } finally {server.close();}
}

try {
  mkdirSync(output,{recursive:true});
  writeFileSync(join(serials,'serial'),'00E10501\n');
  writeFileSync(join(serials,'tsa.cnf'),`[tsa]\ndefault_tsa = synthetic\n[synthetic]\nserial = ${join(serials,'serial')}\n`+
    `signer_cert = ${join(stampKeys,'fixture-tsa.pem')}\ncerts = ${root}\nsigner_key = ${join(stampKeys,'fixture-tsa.key')}\n`+
    'signer_digest = sha256\ndefault_policy = 1.3.6.1.4.1.55555.32.1\ndigests = sha256\ness_cert_id_alg = sha256\n');
  if (mode==='generate') await generate();
  else await verify();
} finally {rmSync(serials,{recursive:true,force:true});}
