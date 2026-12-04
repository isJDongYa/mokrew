import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-soft-mask-attachments');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-soft-mask-attachments');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const shared=join(tree,'node_modules/@mokrew/document/dist/canvas');
const load=(file,base=runtime)=>import(pathToFileURL(join(base,file)).href);
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load('pdfEngine.js');
const {decodePdfEmbeddedStreamData}=await load('filters/pdfEmbeddedStreamData.js');
const {extractPdfAttachments,readPdfAttachmentResource}=await load('document/pdfAttachmentStructure.js');
const {renderPdfPageToCanvas}=await load('pdfCanvasDevice.js',shared);
const {replacePdfImageUrls}=await load('images.js',shared);
const require=createRequire(join(runtime,'pdfEngine.js'));
const {createCanvas,DOMMatrix,Image,ImageData,Path2D,loadImage}=require('@napi-rs/canvas');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const python=process.env.MOKREW_PDF_VERIFY_PYTHON??'python3';
const sha=data=>createHash('sha256').update(data).digest('hex');
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])};
Object.assign(globalThis,{DOMMatrix,ImageData,Path2D});
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
mkdirSync(output,{recursive:true});

function checkGraph(model,record,updated) {
    assert.equal(model.header.version,record.version);
    assert.equal(model.getPages().length,1);
    const resources=model.getPages()[0].resources.entries;
    const image=model.resolve(model.resolve(resources.XObject).entries.Detector);
    const ref=image.dict.entries.SMask;
    const mask=model.resolve(ref);
    const entries=mask.dict.entries;
    assert.equal(entries.ColorSpace.value,'DeviceGray');
    assert.deepEqual(entries.Matte,record.matte);
    assert.deepEqual([entries.Width,entries.Height,entries.BitsPerComponent],[record.width,record.height,8]);
    const metadata=model.resolve(entries.Metadata);
    assert.equal(metadata.dict.entries.Type.value,'Metadata');
    assert.equal(metadata.dict.entries.Subtype.value,'XML');
    assert.equal(sha(metadata.data),record.metadataSha256);
    assert.ok(metadata.data.toString('utf8').includes(record.metadataTitle));
    const filter=model.resolve(record.external?entries.FFilter:entries.Filter);
    const params=model.resolve(record.external?entries.FDecodeParms:entries.DecodeParms);
    assert.deepEqual(filter.map(item=>item.value),['FlateDecode']);
    assert.deepEqual(model.resolve(params[0]).entries,{Predictor:2,Colors:1,BitsPerComponent:8,Columns:record.width});
    if (record.external) {
        assert.equal(mask.data.length,0);
        const external=model.resolve(entries.F);
        const file=model.resolve(external.entries.EF);
        assert.equal(sha(model.resolve(file.entries.F).data),record.storedSha256);
    } else {
        assert.equal(entries.F,undefined);
        assert.equal(sha(mask.data),record.storedSha256);
    }
    const alpha=sha(decodePdfEmbeddedStreamData(model.objects,mask,{environmentBonds}));
    assert.equal(alpha,record.alphaSha256);
    const attachments=extractPdfAttachments(model);
    if (record.attachedName) {
        const note=attachments.find(item=>item.filename===record.attachedName);
        assert.ok(note);
        assert.equal(note.association,'Supplement');
        assert.equal(note.associations[0].scope,'object');
        assert.equal(note.associations[0].ownerSubtype,'Image');
        assert.equal(note.associations[0].ownerRef,`${ref.objectNumber}:${ref.generationNumber}`);
        assert.equal(sha(readPdfAttachmentResource(model,note.resourceId).bytes),record.noteSha256);
    } else assert.equal(attachments.length,0);
    if (updated) {
        const states=model.resolve(resources.ExtGState).entries;
        assert.equal(model.resolve(states.EchoInkImageAlpha500000).entries.ca,.5);
    }
    return {alpha,maskedRgb:sha(image.data),metadata:sha(metadata.data),attachments};
}

function verifyIndependentMask(path,record) {
    return JSON.parse(execFileSync(python,['-c',`
import hashlib, json, sys, zlib
import xml.etree.ElementTree as ET
import pikepdf
record = json.loads(sys.argv[2])
digest = lambda data: hashlib.sha256(data).hexdigest()
with pikepdf.Pdf.open(sys.argv[1]) as document:
    assert document.pdf_version == record['version']
    mask = document.pages[0].Resources.XObject.Detector.SMask
    assert tuple(float(sample) for sample in mask.Matte) == tuple(record['matte'])
    xml = mask.Metadata.read_bytes()
    assert digest(xml) == record['metadataSha256']
    item = ET.fromstring(xml).find('.//{http://purl.org/dc/elements/1.1/}title//{http://www.w3.org/1999/02/22-rdf-syntax-ns#}li')
    assert item is not None and item.text == record['metadataTitle']
    if 'attachedName' in record:
        file = mask.AF[0]
        assert str(file.F) == record['attachedName']
        assert str(file.AFRelationship) == '/Supplement'
        assert digest(file.EF.F.read_bytes()) == record['noteSha256']
    if record['external']:
        assert len(mask.read_raw_bytes()) == 0
        assert list(map(str, mask.FFilter)) == ['/FlateDecode']
        parms = mask.FDecodeParms[0]
        stored = mask.F.EF.F.read_bytes()
        assert digest(stored) == record['storedSha256']
        assert parms.Predictor == 2 and parms.BitsPerComponent == 8 and parms.Colors == 1
        alpha = bytearray(zlib.decompress(stored))
        columns = int(parms.Columns)
        for offset in range(len(alpha)):
            if offset % columns:
                alpha[offset] = (alpha[offset] + alpha[offset-1]) % 256
    else:
        alpha = mask.read_bytes()
    alpha_hash = digest(alpha)
    assert alpha_hash == record['alphaSha256']
    print(json.dumps({'alpha':alpha_hash,'samples':len(alpha),'metadata':item.text}))
`,path,JSON.stringify(record)],{encoding:'utf8'}));
}

async function echo(path,bytes) {
    const document=createPdfPreviewDocumentSource(path,bytes,{environmentBonds});
    const snapshot=await document.createPreviewSnapshot((_,id)=>'echo-resource:'+id,{pageLimit:1});
    const page=await replacePdfImageUrls(snapshot.pages[0],async id=>{
        const resource=await document.readImageResourceBuffer(id);
        assert.equal(resource.mimeType,'image/png');
        return 'data:'+resource.mimeType+';base64,'+resource.buffer.toString('base64');
    });
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page,renderResources:snapshot.renderResources,scale:1,browserRuntime});
    return {page,canvas,bytes:canvas.toBuffer('image/png')};
}

async function popplerInline(path) {
    const bytes=execFileSync(poppler,['-r','72','-singlefile','-png',path]);
    const image=await loadImage(bytes),canvas=createCanvas(image.width,image.height);
    canvas.getContext('2d').drawImage(image,0,0);
    return {canvas,bytes};
}

function pixelProbes(canvas,record,updated) {
    const context=canvas.getContext('2d');
    const result=record.alphaProfile.map((sample,index)=>{
        const alpha=(sample/255)*(updated?.5:1);
        const expected=record.subject.map((value,channel)=>Math.round(value*alpha+record.background[channel]*(1-alpha)));
        const actual=[...context.getImageData(60+76*index,canvas.height-76,1,1).data].slice(0,3);
        assert.ok(actual.every((value,channel)=>Math.abs(value-expected[channel])<=3),JSON.stringify({index,actual,expected}));
        return actual;
    });
    assert.equal(new Set(result.map(item=>item.join(','))).size,4);
    return result;
}

async function inspect(path,input,record,label,updated=false) {
    execFileSync(qpdf,['--check',path]);
    const model=parsePdfDocumentModel(input);
    const graphs=checkGraph(model,record,updated);
    const external=verifyIndependentMask(path,record);
    const native=await echo(path,input);
    const stem=join(output,label+'-'+record.filename.replace(/\.pdf$/u,''));
    writeFileSync(stem+'-echo.png',native.bytes);
    const echoPixels=pixelProbes(native.canvas,record,updated);
    const reference=record.external?undefined:await popplerInline(path);
    if (reference) writeFileSync(stem+'-poppler.png',reference.bytes);
    const images={echo:sha(native.bytes),...(reference?{poppler:sha(reference.bytes)}:{})};
    const referencePixels=reference?pixelProbes(reference.canvas,record,updated):undefined;
    const image=native.page.images.find(item=>item.name==='Detector');
    assert.ok(image?.editTarget);
    return {graphs,external,echoPixels,referencePixels,images,target:image.editTarget};
}

const results=[];
for (const record of manifest) {
    const source=join(fixtures,record.filename),input=readFileSync(source);
    assert.equal(sha(input),record.sha256);
    const {target,...sourceRender}=await inspect(source,input,record,'original');
    const session=createPdf2DocumentSession(source,input,{environmentBonds});
    const command={kind:'pdf.setImageOpacity',pageNumber:1,imageName:'Detector',target,opacity:.5};
    assert.equal(session.apply(command).changed,true);
    assert.equal(session.undo(),true);
    assert.equal(session.redo(),true);
    const saved=Buffer.from(session.save());
    session.close();
    const reopened=join(output,'reopened-'+record.filename);
    writeFileSync(reopened,saved);
    const {target:resultingTarget,...reopenedRender}=await inspect(reopened,readFileSync(reopened),record,'native-saved',true);
    assert.ok(resultingTarget);
    assert.deepEqual(sourceRender.graphs,reopenedRender.graphs);
    for (const renderer of Object.keys(sourceRender.images)) assert.notEqual(reopenedRender.images[renderer],sourceRender.images[renderer]);
    assert.deepEqual(readFileSync(source),input);
    results.push({status:'verified',source,sourceSha256:sha(input),reopened,reopenedSha256:sha(saved),version:record.version,pages:1,
        command:command.kind,sourceRender,reopenedRender,renderers:Object.keys(sourceRender.images),
        independentStreamDecoder:'pikepdf and zlib TIFF predictor'});
}
const portable=results.find(result=>result.source.endsWith('pdf20-detector-mask-inline.pdf'));
const stored=results.find(result=>result.source.endsWith('pdf20-detector-mask-embedded-file.pdf'));
for (const phase of ['sourceRender','reopenedRender']) {
    assert.equal(portable[phase].images.echo,stored[phase].images.echo);
    assert.ok(portable[phase].images.poppler);
    stored[phase].inlineEquivalentPoppler=portable[phase].images.poppler;
}
const treeLock=process.env.MOKREW_EXACT_CANDIDATE==='1'?readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim():undefined;
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:results.length,
    verified:results.length,unverified:0},results},null,2)+'\n');
console.log('Verified alpha samples, XMP and associated files in three PDFs across native opacity editing and reopen.');
