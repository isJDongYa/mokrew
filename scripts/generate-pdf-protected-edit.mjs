import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const [fixturesArgument, destinationArgument] = process.argv.slice(2);
const fixtures = resolve(fixturesArgument ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const destination = resolve(destinationArgument ?? join(fixtures,'arlington-authored-protected-edit'));
const qpdf = process.env.MOKREW_QPDF ?? resolve('release/mokrew.app/Contents/Resources/app/node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? '.');
const runtime = join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = part=>import(pathToFileURL(join(runtime,part)).href);
const {parsePdfDocumentModel,createPdfIncrementalUpdate} = await load('document/pdfDocumentModel.js');
const {loadProtectedPdfForReading} = await load('document/pdfDocumentAccess.js');
const {createPdfProtectedIncrementalUpdate} = await load('document/pdfProtectedIncrementalUpdate.js');
const {writePdfWithFullCrossReference} = await load('document/pdfIncrementalUpdate.js');
const name = value=>({kind:'name',value});
const dict = entries=>({kind:'dict',entries});
const ref = objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const stream = (data,entries={})=>({kind:'stream',data,dict:dict(entries)});
const user = 'synthetic-protected-edit-reader';
const owner = 'synthetic-protected-edit-owner';
const date = 'D:20261203000000Z';
const sha = bytes=>createHash('sha256').update(bytes).digest('hex');
const source = join(fixtures,'comparison-34-unprotected-calibration-packet.pdf');
const temporary = mkdtempSync(join(tmpdir(),'mokrew-pdf-protected-fixtures-'));
const records = [];

function save(filename, bytes, checks) {
  writeFileSync(join(destination,filename),bytes);
  records.push({filename,sha256:sha(bytes),checks});
}

function addEncryptionRequirement(bytes) {
  const locked = parsePdfDocumentModel(bytes);
  const model = loadProtectedPdfForReading(bytes,owner);
  const protection = createPdfProtectedIncrementalUpdate(locked,model,owner);
  assert.ok(protection);
  const requirement = dict({Type:name('Requirement'),S:name('Encryption'),V:name('2.0'),Penalty:30,
    RH:[dict({Type:name('ReqHandler'),S:name('NoOp')})],Encrypt:model.trailer.entries.Encrypt});
  const value = dict({...model.catalog.entries,Requirements:[requirement]});
  try {
    return createPdfIncrementalUpdate(model,{objects:[{ref:model.trailer.entries.Root,value}]},protection);
  } finally { protection.close() }
}

function wrapper(payload) {
  const alias = 'dispatch-payload.pdf';
  const documentId = Buffer.from(sha(payload).slice(0,32),'hex').toString('latin1');
  const objects = [
    dict({Type:name('Catalog'),Pages:ref(2),Collection:dict({Type:name('Collection'),View:name('H'),D:alias}),
      Names:dict({EmbeddedFiles:dict({Names:[alias,ref(6)]})}),AF:[ref(6)]}),
    dict({Type:name('Pages'),Count:1,Kids:[ref(3)]}),
    dict({Type:name('Page'),Parent:ref(2),MediaBox:[0,0,520,280],Resources:dict({Font:dict({F1:ref(5)})}),Contents:ref(4)}),
    stream(Buffer.from('.11 .25 .44 rg 0 210 520 70 re f 1 1 1 rg BT /F1 25 Tf 30 235 Td (Calibration dispatch) Tj ET '+
      '.12 .17 .22 rg BT /F1 14 Tf 30 172 Td (The calibration packet is attached as an encrypted PDF.) Tj '+
      '0 -28 Td (Open the attachment with the dispatch password.) Tj 0 -40 Td (Reference R6-2026) Tj ET','latin1')),
    dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}),
    dict({Type:name('Filespec'),F:alias,UF:alias,Desc:'Password-protected calibration dispatch',AFRelationship:name('EncryptedPayload'),
      EP:dict({Type:name('EncryptedPayload'),Subtype:name('Standard'),Version:name('2.0')}),EF:dict({F:ref(7),UF:ref(7)})}),
    stream(payload,{Type:name('EmbeddedFile'),Subtype:name('application/pdf'),Params:dict({Size:payload.length,ModDate:date,
      CheckSum:{kind:'hex-bytes',data:createHash('md5').update(payload).digest()}})}),
    dict({Title:'Calibration dispatch',CreationDate:date}),
  ];
  return writePdfWithFullCrossReference(objects.map((value,index)=>({ref:ref(index+1),value})),
    {Root:ref(1),Info:ref(8),ID:[documentId,documentId]},'2.0');
}

mkdirSync(destination,{recursive:true});
try {
  for (const cleartext of [false,true]) {
    const encrypted = join(temporary,cleartext?'clear-xmp.pdf':'encrypted.pdf');
    execFileSync(qpdf,['--force-version=2.0','--object-streams=generate','--encrypt',
      '--user-password='+user,'--owner-password='+owner,'--bits=256','--modify=none','--extract=n','--print=low',
      ...(cleartext ? ['--cleartext-metadata'] : []),'--',source,encrypted],{stdio:'pipe'});
    const bytes = readFileSync(encrypted);
    save(cleartext?'pdf20-aes-r6-clear-metadata.pdf':'pdf20-aes-r6-object-stream.pdf',bytes,
      [cleartext?'clear XMP policy':'encrypted XMP policy','actual AESV3 streams','R6 permissions','compressed source objects']);
    if (!cleartext) {
      const withRequirement = addEncryptionRequirement(bytes);
      save('pdf20-aes-r6-requirement.pdf',withRequirement,['actual AESV3 protection','Catalog Requirements /Encryption']);
      save('pdf20-encrypted-payload-wrapper.pdf',wrapper(withRequirement),['renderable cover page','hidden collection',
        'real encrypted PDF resource','non-disclosing attachment alias','EncryptedPayload dictionary']);
    }
  }
  writeFileSync(join(destination,'manifest.json'),JSON.stringify({qpdf:execFileSync(qpdf,['--version'],{encoding:'utf8'}).split('\n')[0],
    source:'../comparison-34-unprotected-calibration-packet.pdf',sourceSha256:sha(readFileSync(source)),records},null,2)+'\n');
} finally { rmSync(temporary,{recursive:true,force:true}) }
