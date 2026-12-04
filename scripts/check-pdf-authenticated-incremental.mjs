import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image } from '@napi-rs/canvas';

const [action, rootArgument, outputArgument] = process.argv.slice(2);
const root = resolve(rootArgument ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const fixtures = join(root,'arlington-authored-authenticated-incremental-clean');
const output = resolve(outputArgument ?? 'dist/test-results/pdf-authenticated-incremental');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packageRoot = join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load = path => import(pathToFileURL(join(packageRoot,path)).href);
const { create:pdfFormat } = await load('format.js');
const { parsePdfDocumentModel } = await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const { loadProtectedPdfForReading,summarizePdfAccess } = await load('engine/pdfRuntime/document/pdfDocumentAccess.js');
const { objectKey } = await load('engine/pdfRuntime/syntax/pdfValues.js');
const owner = 'synthetic-v001-v002-increment-owner';
const reader = 'synthetic-v001-v002-increment-reader';
const metadata = '已认证的调度更改 19';
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const profiles = [
    {file:'pdf20-cbc-standalone-mac.pdf',mac:true,gcm:false,revision:6,method:'AESV3'},
    {file:'pdf20-gcm-standalone-mac.pdf',mac:true,gcm:true,revision:7,method:'AESV4'},
    {file:'pdf20-gcm-object-authentication.pdf',mac:false,gcm:true,revision:7,method:'AESV4'},
];
const python = (code,args) => execFileSync('uv',['run','--with','pyhanko==0.38.2','python','-c',code,...args],{
    encoding:'utf8',maxBuffer:32*1024*1024,timeout:30000,stdio:['ignore','pipe','pipe'],
});
const manifestPath = join(fixtures,'manifest.json');
const createIndependentFixture = `
import sys
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import copy_into_new_writer
from pyhanko.pdf_utils.crypt.permissions import StandardPermissions
source, output, owner, reader, mac, gcm = sys.argv[1:]
with open(source, 'rb') as source_pdf:
    writer = copy_into_new_writer(PdfFileReader(source_pdf))
    writer.output_version = (2, 0)
    policy = StandardPermissions.ALLOW_PRINTING | StandardPermissions.ALLOW_ASSISTIVE_TECHNOLOGY
    if mac == 'false':
        policy |= StandardPermissions.TOLERATE_MISSING_PDF_MAC
    writer.encrypt(owner, reader, pdf_mac=mac=='true', use_gcm=gcm=='true',
        perms=policy)
    with open(output, 'wb') as target:
        writer.write(target)
`;
// Only these synthetic fixtures are passed to this independent reader. Its
// authenticated layout copy is piped straight to Poppler and never saved to disk.
const independentRead = `
import base64, io, json, sys
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import copy_into_new_writer
filename, password, layout = sys.argv[1:]
with open(filename, 'rb') as source:
    reader = PdfFileReader(source)
    auth = reader.decrypt(password)
    result = {'status':auth.status.name, 'mac':auth.mac_status.name, 'permissions':auth.permission_flags.value}
    if layout == 'true':
        target = io.BytesIO()
        writer = copy_into_new_writer(reader)
        writer.write(target)
        result['layout'] = base64.b64encode(target.getvalue()).decode('ascii')
    print(json.dumps(result))
`;
const foreign = (file,password,layout=false) => JSON.parse(python(independentRead,[file,password,String(layout)]));

function generate() {
    mkdirSync(fixtures,{recursive:true});
    const source = join(root,'arlington-authored-dpart-attachment','pdf20-distribution-parts-with-csv.pdf');
    const records = profiles.map(profile=>{
        const file = join(fixtures,profile.file);
        python(createIndependentFixture,[source,file,owner,reader,String(profile.mac),String(profile.gcm)]);
        return {...profile,sha256:hash(readFileSync(file))};
    });
    writeFileSync(manifestPath,JSON.stringify({generator:'PyHanko 0.38.2',source:source.slice(root.length+1),records,
        specifications:['ISO 32000-2:2020, 7.6.4','ISO/TS 32003:2023, 5.2','ISO/TS 32004:2024, 6 and 7']},null,2)+'\n');
    writeFileSync(join(fixtures,'fixture-credentials.json'),JSON.stringify(Object.fromEntries(records.map(({sha256})=>[sha256,owner])),null,2)+'\n');
}

function openSource(id,bytes,password) {
    return {id,name:id,bytes,password,history:[],cursor:0,cleanCursor:0};
}

async function render(driver,id,page) {
    const image = await driver.render(id,page,new AbortController().signal);
    assert.equal(image.mimeType,'image/png');
    assert.ok(image.bytes.length>3000);
    return image.bytes;
}

function referenceRender(layout,page) {
    const image = execFileSync('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png','-'],{
        input:Buffer.from(layout,'base64'),maxBuffer:16*1024*1024,timeout:15000,stdio:['pipe','pipe','pipe'],
    });
    assert.ok(image.length>3000);
    return image;
}

function latestPageStream(locked,savedPrefix) {
    // The catalog can be encrypted inside an object stream. The first uncompressed
    // changed shape stream in the newest revision was created by native vector editing.
    return [...locked.objects.entries()].filter(([key,{value}]) => value.kind==='stream'
        && value.dict.entries.EchoInkVectorShape?.value==='rectangle' && locked.objectSources.get(key).offset>=savedPrefix)
        .map(([, {value}])=>value).at(-1);
}

async function verifyOne(profile) {
    const path = join(fixtures,profile.file);
    const destination = join(output,profile.file.replace('.pdf','-native-reopened.pdf'));
    const original = readFileSync(path);
    assert.equal(hash(original),profile.sha256);
    const driver = pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{});
    const fresh = profile.file, reopened = 'reopened-'+fresh, second = 'second-'+fresh, viewer = 'viewer-'+fresh;
    try {
        const beforeForeign = foreign(path,owner,true);
        assert.equal(beforeForeign.status,'OWNER');
        assert.equal(beforeForeign.mac,profile.mac?'SUCCESSFUL':'NOT_APPLICABLE');
        await driver.open(openSource(fresh,original,owner));
        driver.editable(fresh);
        assert.deepEqual(await driver.serialize(fresh,true),original);
        const pageCount = (await driver.project(fresh,{pageLimit:0})).pageCount;
        const before = [];
        for (let page=1; page<=pageCount; page++) {
            before.push({page,echo:hash(await render(driver,fresh,page)),poppler:hash(referenceRender(beforeForeign.layout,page))});
        }
        driver.apply(fresh,{kind:'pdf.setMetadata',values:{Title:metadata}});
        driver.apply(fresh,{kind:'pdf.addVectorShape',pageNumber:1,shape:'rectangle',x:43,y:43,width:113,height:18,fillColor:[0.2,0.4,0.8]});
        assert.equal(driver.undo(fresh),true);
        assert.equal(driver.redo(fresh),true);
        const saved = Buffer.from(await driver.serialize(fresh,false));
        assert.deepEqual(saved.subarray(0,original.length),original);
        assert.equal(saved.subarray(original.length).includes(Buffer.from(metadata,'utf16le').swap16()),false);
        writeFileSync(destination,saved);
        const beforeModel=loadProtectedPdfForReading(original,owner), after=loadProtectedPdfForReading(saved,owner);
        assert.equal(beforeModel.header.version,'2.0');
        assert.equal(after.security.revision,profile.revision);
        assert.equal(after.security.decryption.method,profile.method);
        assert.equal(after.xref.revisions.length,beforeModel.xref.revisions.length+1);
        assert.deepEqual(after.trailer.entries.Encrypt,beforeModel.trailer.entries.Encrypt);
        assert.deepEqual(after.resolve(after.trailer.entries.Encrypt),beforeModel.resolve(beforeModel.trailer.entries.Encrypt));
        assert.equal(after.security.fileIds[0],beforeModel.security.fileIds[0]);
        assert.notEqual(after.security.fileIds[1],beforeModel.security.fileIds[1]);
        assert.deepEqual(summarizePdfAccess(after),summarizePdfAccess(beforeModel));
        assert.equal(after.security.integrity?.status,profile.mac?'validated':undefined);
        if (profile.gcm) assert.ok(after.security.extensionAlgorithms.includes('AES-GCM'));
        if (profile.mac) {
            const [start,length,tail,tailLength] = after.security.integrity.byteRange;
            assert.equal(start,0);
            assert.ok(length>=original.length);
            assert.equal(tail+tailLength,saved.length);
            assert.notEqual(saved.subarray(length,tail).toString(),original.subarray(
                beforeModel.security.integrity.byteRange[1],beforeModel.security.integrity.byteRange[2]).toString());
        }

        const afterForeign = foreign(destination,owner,true);
        assert.equal(afterForeign.status,'OWNER');
        assert.equal(afterForeign.mac,beforeForeign.mac);
        assert.equal(afterForeign.permissions,beforeForeign.permissions);
        const denied = foreign(destination,reader);
        assert.equal(denied.status,'USER');
        assert.equal(denied.permissions & 16,0);
        assert.equal(denied.mac,beforeForeign.mac);
        assert.throws(()=>loadProtectedPdfForReading(saved,'incorrect synthetic password'),{code:'pdf-password-required'});
        await driver.open(openSource(viewer,saved,reader));
        assert.throws(()=>driver.editable(viewer),/仅可预览/u);
        await assert.rejects(driver.project(viewer,{view:'text'}),/不允许复制/u);
        await driver.open(openSource(reopened,saved,owner));
        const projection = await driver.project(reopened,{page:1});
        assert.equal(projection.documentInfo.Title,metadata);
        const afterRender = [];
        for (const {page,...old} of before) {
            const echo = await render(driver,reopened,page), poppler = referenceRender(afterForeign.layout,page);
            const row = {page,echo:hash(echo),poppler:hash(poppler)};
            for (const engine of ['echo','poppler']) {
                if (page===1) assert.notEqual(row[engine],old[engine]);
                else assert.equal(row[engine],old[engine]);
            }
            afterRender.push(row);
            if (page===1) {
                writeFileSync(destination+'.echo.png',echo);
                writeFileSync(destination+'.poppler.png',poppler);
            }
        }

        const latestStream = latestPageStream(parsePdfDocumentModel(saved),original.length);
        assert.ok(latestStream);
        const corrupted = Buffer.from(saved);
        const corruptAt = saved.indexOf(latestStream.data,original.length)+latestStream.data.length-1;
        assert.ok(corruptAt>original.length);
        corrupted[corruptAt] ^= 1;
        assert.throws(()=>loadProtectedPdfForReading(corrupted,owner),profile.mac?/integrity MAC/u:/authenticate|auth tag|bad decrypt/iu);
        if (profile.mac) {
            // A change to a cleartext trailer key must be detected even if no
            // encrypted object or authentication tag changed.
            const trailerTamper = Buffer.from(saved);
            const rootKey = trailerTamper.lastIndexOf(Buffer.from('/Root'));
            assert.ok(rootKey>original.length);
            trailerTamper[rootKey+1] = 0x72;
            assert.throws(()=>loadProtectedPdfForReading(trailerTamper,owner),/integrity MAC/u);
        }

        await driver.open(openSource(second,saved,owner));
        driver.apply(second,{kind:'pdf.setMetadata',values:{Title:'Authenticated history revision 20'}});
        driver.apply(second,{kind:'pdf.addVectorShape',pageNumber:1,shape:'rectangle',x:165,y:43,width:97,height:18,fillColor:[0.7,0.3,0.1]});
        const twice = Buffer.from(await driver.serialize(second,false));
        assert.deepEqual(twice.subarray(0,saved.length),saved);
        const history = loadProtectedPdfForReading(twice,owner);
        assert.equal(history.security.integrity?.status,profile.mac?'validated':undefined);
        assert.equal(history.xref.revisions.length,after.xref.revisions.length+1);
        const newest = latestPageStream(parsePdfDocumentModel(twice),saved.length);
        assert.ok(newest);
        const parameterSize = profile.gcm ? 12 : 16;
        assert.notDeepEqual(newest.data.subarray(0,parameterSize),latestStream.data.subarray(0,parameterSize));
        const resolvedInfo = history.objects.get(objectKey(history.trailer.entries.Info.objectNumber,history.trailer.entries.Info.generationNumber));
        assert.equal(resolvedInfo.value.entries.Title,'Authenticated history revision 20');
        const twicePath = destination.replace('.pdf','-second.pdf');
        writeFileSync(twicePath,twice);
        const twiceForeign = foreign(twicePath,owner,true);
        assert.equal(twiceForeign.mac,beforeForeign.mac);
        assert.notEqual(hash(referenceRender(twiceForeign.layout,1)),afterRender[0].poppler);
        assert.deepEqual(readFileSync(path),original);
        return {source:path,sourceSha256:profile.sha256,reopened:destination,reopenedSha256:hash(saved),status:'verified',
            version:after.header.version,standardRevision:profile.revision,
            pages:pageCount,sourceRender:before,reopenedRender:afterRender,security:profile.method,
            integrity:after.security.integrity?.status,originalRevisionPreserved:true,secondRevisionVerified:true};
    } finally { await driver.release(); }
}

if (action==='generate') generate();
else if (action==='verify') {
    mkdirSync(output,{recursive:true});
    const {records} = JSON.parse(readFileSync(manifestPath,'utf8'));
    const results=[];
    for (const record of records) results.push(await verifyOne(record));
    const lock=join(tree,'tree-lock.sha256');
    const summary={treeLock:existsSync(lock)?readFileSync(lock,'utf8').trim():undefined,
        files:records.length,verified:results.length,unverified:0,reference:'PyHanko 0.38.2 and Poppler'};
    writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary,results},null,2)+'\n');
    console.log(JSON.stringify({verified:results.length,pageRastersCompared:results.reduce((count,row)=>count+row.pages*4,0)}));
} else throw new Error('Use generate or verify.');
