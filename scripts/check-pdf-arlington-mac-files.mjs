import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image } from '@napi-rs/canvas';

const [action, fixtureArgument, outputArgument] = process.argv.slice(2);
const fixtures = resolve(fixtureArgument ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored-mac-files');
const output = resolve(outputArgument ?? 'dist/test-results/pdf-arlington-mac-files');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = (base, path) => import(pathToFileURL(join(base,path)).href);
const { writePdfWithFullCrossReference } = await load(runtime,'document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await load(runtime,'document/pdfDocumentModel.js');
const { extractPdfAttachments } = await load(runtime,'document/pdfAttachmentStructure.js');
const { createPdf2DocumentSession } = await load(runtime,'editing/pdfDocumentSession.js');
const { createPdfPreviewDocumentSource } = await load(runtime,'pdfEngine.js');
const { renderPdfPageToCanvas } = await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');

const fixtureName = 'pdf17-classic-mac-dispatch.pdf';
const name = value => ({kind:'name',value});
const dict = entries => ({kind:'dict',entries});
const stream = (data, entries={}) => ({kind:'stream',dict:dict(entries),data:Buffer.from(data,'latin1')});
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const fourCC = label => Buffer.from(label,'ascii').readUInt32BE(0);
const dispatch = Buffer.from('Dispatch board, route 04, 09:15\n','ascii');
const dispatchRevised = Buffer.from('Dispatch board, route 04, 10:00\n','ascii');
const index = Buffer.from('route,line\n04,1\n','ascii');
const receipt = Buffer.from('received_route,station\n04,North\n','ascii');
const resourceText = Buffer.from('Classic TEXT template for route 04','ascii');

// A classic resource fork containing one unnamed TEXT resource with ID 128.
function resourceFork() {
    const dataOffset = 256;
    const dataLength = 4 + resourceText.length;
    const mapOffset = dataOffset + dataLength;
    const mapLength = 50;
    const bytes = Buffer.alloc(mapOffset + mapLength);
    [dataOffset,mapOffset,dataLength,mapLength].forEach((value,index)=>bytes.writeUInt32BE(value,index*4));
    bytes.writeUInt32BE(resourceText.length,dataOffset);
    resourceText.copy(bytes,dataOffset+4);
    bytes.copy(bytes,mapOffset,0,16);
    const typeOffset = mapOffset+28;
    bytes.writeUInt16BE(28,mapOffset+24);
    bytes.writeUInt16BE(mapLength,mapOffset+26);
    bytes.write('TEXT',typeOffset+2,'ascii');
    bytes.writeUInt16BE(10,typeOffset+8);
    bytes.writeInt16BE(128,typeOffset+10);
    bytes.writeInt16BE(-1,typeOffset+12);
    return bytes;
}

function makeFixture() {
    const objects = [];
    const add = value => {
        const ref = {kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value});
        return ref;
    };
    const put = (ref,value) => { objects[ref.objectNumber-1].value=value; };
    const root = add(null), pages = add(null), page = add(null);
    const font = add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
    const contents = add(stream('.92 .95 .98 rg 0 0 500 286 re f .11 .19 .29 rg '+
        'BT /F1 24 Tf 30 229 Td (Archive dispatch board) Tj /F1 12 Tf 0 -42 Td (Route 04 - North station) Tj '+
        '0 -34 Td (The dispatch includes an index and a receipt.) Tj 0 -24 Td (The Macintosh template is stored in its resource fork.) Tj ET'));
    const fork = add(stream(resourceFork()));
    const mac = dict({Subtype:fourCC('TEXT'),Creator:fourCC('ttxt'),ResFork:fork});
    const embedded = (bytes,type,params={}) => add(stream(bytes,{Type:name('EmbeddedFile'),Subtype:name(type),
        Params:dict({Size:bytes.length,...params})}));
    const main = embedded(dispatch,'text/plain',{Mac:mac});
    const indexRef = embedded(index,'text/csv');
    const receiptRef = embedded(receipt,'text/csv');
    const standard = add(['route-index.csv',indexRef,'north-receipt.csv',receiptRef]);
    const unicode = add(['route-index.csv',indexRef,'north-receipt.csv',receiptRef]);
    const filename = 'route04.txt';
    const filespec = add(dict({Type:name('Filespec'),F:filename,UF:filename,Mac:filename,
        Desc:'North station dispatch',EF:dict({F:main,UF:main,Mac:main}),RF:dict({F:standard,UF:unicode})}));
    put(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,500,286],Resources:dict({Font:dict({F1:font})}),Contents:contents}));
    put(pages,dict({Type:name('Pages'),Kids:[page],Count:1}));
    put(root,dict({Type:name('Catalog'),Pages:pages,Names:dict({EmbeddedFiles:dict({Names:[filename,filespec]})})}));
    const info = add(dict({Title:'Archive dispatch board'}));
    return writePdfWithFullCrossReference(objects,{Root:root,Info:info},'1.7');
}

async function render(path, bytes, phase) {
    const environmentBonds = {requireById:id=>({
        'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
        'mokrew.trait.environment.module':{createRequire},
    }[id])};
    const browserRuntime = {window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
    const source = createPdfPreviewDocumentSource(path,bytes,{environmentBonds});
    const preview = await source.createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
    const canvas = createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime});
    const echo = canvas.toBuffer('image/png');
    const poppler = execFileSync('pdftoppm',['-r','72','-singlefile','-png',path],{stdio:['ignore','pipe','pipe']});
    const text = source.readTextPages()[0].text;
    assert.match(text,/Archive dispatch board/u);
    for (const [engine,png] of [['echo',echo],['poppler',poppler]]) {
        assert.ok(png.length>4000);
        writeFileSync(join(output,phase+'-'+engine+'.png'),png);
    }
    return {echo:digest(echo),poppler:digest(poppler),text:text.trim()};
}

function inspect(pdfPath,bytes,expected) {
    const pdf = parsePdfDocumentModel(bytes);
    assert.equal(pdf.header.version,'1.7');
    const [attachment] = extractPdfAttachments(pdf);
    const session = createPdf2DocumentSession(pdfPath,bytes);
    try {
        assert.equal(attachment.filename,'route04.txt');
        assert.equal(attachment.size,expected.length);
        assert.deepEqual(session.readPreviewResource(attachment.resourceId).bytes,expected);
        assert.equal(attachment.macintosh.subtype,fourCC('TEXT'));
        assert.equal(attachment.macintosh.creator,fourCC('ttxt'));
        assert.equal(attachment.relatedFiles.length,4);
        for (const {filename,resourceId,variant} of attachment.relatedFiles) {
            assert.ok(['F','UF'].includes(variant));
            const resource = session.readPreviewResource(resourceId);
            assert.equal(resource.mimeType,'text/csv');
            assert.deepEqual(resource.bytes,filename==='route-index.csv'?index:receipt);
        }
        const fork = session.readPreviewResource(attachment.macintosh.resourceForkId).bytes;
        const dataOffset = fork.readUInt32BE(0), mapOffset = fork.readUInt32BE(4);
        const typeTable = mapOffset+fork.readUInt16BE(mapOffset+24);
        const references = typeTable+fork.readUInt16BE(typeTable+8);
        assert.equal(fork.subarray(typeTable+2,typeTable+6).toString('ascii'),'TEXT');
        assert.equal(fork.readInt16BE(references),128);
        assert.deepEqual(fork.subarray(dataOffset+4,dataOffset+4+fork.readUInt32BE(dataOffset)),resourceText);
        return {attachment,resourceFork:digest(fork),relatedFiles:attachment.relatedFiles.map(({filename,variant})=>({filename,variant}))};
    } finally { session.close(); }
}

if (action==='generate') {
    mkdirSync(fixtures,{recursive:true});
    const bytes = makeFixture();
    writeFileSync(join(fixtures,fixtureName),bytes);
    writeFileSync(join(fixtures,'manifest.json'),JSON.stringify({filename:fixtureName,sha256:digest(bytes),version:'1.7',
        specification:{url:'https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf',
            clause:'7.11.4.2',tables:[43,46,47]},classes:['Mac','FileSpecRF','RelatedFilesArray']},null,2)+'\n');
} else if (action==='verify') {
    mkdirSync(output,{recursive:true});
    const path = join(fixtures,fixtureName);
    const original = readFileSync(path);
    const manifest = JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
    assert.equal(digest(original),manifest.sha256);
    const before = inspect(path,original,dispatch);
    const session = createPdf2DocumentSession(path,original);
    let saved;
    try {
        assert.equal(session.apply({kind:'pdf.updateAttachment',attachmentId:before.attachment.id,dataBase64:dispatchRevised.toString('base64')}).changed,true);
        assert.equal(session.apply({kind:'pdf.appendText',pageNumber:1,x:30,y:61,fontSize:12,text:'Revised departure 10:00'}).changed,true);
        saved=Buffer.from(session.save());
    } finally { session.close(); }
    assert.deepEqual(saved.subarray(0,original.length),original);
    const reopened = join(output,'native-reopened.pdf');
    writeFileSync(reopened,saved);
    const after = inspect(reopened,saved,dispatchRevised);
    assert.equal(before.resourceFork,after.resourceFork);
    assert.deepEqual(before.relatedFiles,after.relatedFiles);
    const [originalRender,reopenedRender] = await Promise.all([render(path,original,'original'),render(reopened,saved,'reopened')]);
    assert.doesNotMatch(originalRender.text,/Revised departure 10:00/u);
    assert.match(reopenedRender.text,/Revised departure 10:00/u);
    for (const engine of ['echo','poppler']) assert.notEqual(originalRender[engine],reopenedRender[engine]);
    const result = {version:'1.7',deprecatedIn:'2.0',originalSha256:digest(original),reopenedSha256:digest(saved),
        classes:manifest.classes,originalRender,reopenedRender,resourceFork:before.resourceFork,relatedFiles:before.relatedFiles};
    writeFileSync(join(output,'results.json'),JSON.stringify(result,null,2)+'\n');
    const lock=join(tree,'tree-lock.sha256');
    const summary={treeLock:existsSync(lock)?readFileSync(lock,'utf8').trim():undefined,files:1,verified:1,unverified:0};
    const {echo:originalEcho,poppler:originalPoppler}=originalRender;
    const {echo:reopenedEcho,poppler:reopenedPoppler}=reopenedRender;
    const roundtrip={source:path,sourceSha256:result.originalSha256,reopened,reopenedSha256:result.reopenedSha256,
        version:result.version,status:'verified',pages:1,sourceRender:[{page:1,echo:originalEcho,poppler:originalPoppler}],
        reopenedRender:[{page:1,echo:reopenedEcho,poppler:reopenedPoppler}],resourceFork:result.resourceFork};
    writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary,results:[roundtrip]},null,2)+'\n');
    console.log(JSON.stringify(result));
} else throw new Error('Use generate or verify.');
